package com.example.ExcelToWord.service;

import com.example.ExcelToWord.dto.ChartDataDto;
import com.example.ExcelToWord.dto.PictureDto;
import com.example.ExcelToWord.dto.TableCellDto;
import com.example.ExcelToWord.dto.TableDataDto;
import com.example.ExcelToWord.dto.TableRowDto;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.*;
import org.openxmlformats.schemas.drawingml.x2006.chart.*;
import org.openxmlformats.schemas.drawingml.x2006.main.CTSolidColorFillProperties;
import org.springframework.stereotype.Service;

import java.io.IOException;
import java.io.InputStream;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.Map;

@Service
public class ExcelReaderService {

    public List<TableDataDto> extractData(InputStream excelInputStream, int startRow, int endRow) throws IOException {
        try (Workbook workbook = new XSSFWorkbook(excelInputStream)) {
            Sheet sheet = workbook.getSheetAt(0);
            DataFormatter dataFormatter = new DataFormatter();

            int startRowIdx = Math.max(0, startRow - 1);
            int endRowIdx = Math.min(sheet.getLastRowNum(), endRow - 1);

            Map<String, CellRangeAddress> mergedRegionsMap = new HashMap<>();
            for (int i = 0; i < sheet.getNumMergedRegions(); i++) {
                CellRangeAddress region = sheet.getMergedRegion(i);
                if (region.getFirstRow() >= startRowIdx && region.getFirstRow() <= endRowIdx) {
                    mergedRegionsMap.put(region.getFirstRow() + "-" + region.getFirstColumn(), region);
                }
            }

            // ==========================================
            // CALCULATE GLOBAL GRID BEFORE SPLITTING
            // ==========================================
            int rawMaxCols = 0;
            for (int i = startRowIdx; i <= endRowIdx; i++) {
                Row row = sheet.getRow(i);
                if (row != null && row.getLastCellNum() > rawMaxCols) {
                    rawMaxCols = row.getLastCellNum();
                }
            }

            boolean[] columnHasData = new boolean[rawMaxCols];
            List<Long> masterGridWidths = new ArrayList<>();

            for (int j = 0; j < rawMaxCols; j++) {
                boolean hasData = false;
                for (int i = startRowIdx; i <= endRowIdx; i++) {
                    Row row = sheet.getRow(i);
                    if (row != null && row.getCell(j) != null && !dataFormatter.formatCellValue(row.getCell(j)).trim().isEmpty()) {
                        hasData = true;
                        break;
                    }
                }
                columnHasData[j] = hasData;

                if (hasData) {
                    float pixels = sheet.getColumnWidthInPixels(j);
                    long twips = (long) (pixels * 15);
                    if (twips < 1500) twips = 2500;
                    masterGridWidths.add(twips);
                }
            }

            // ==========================================
            // EXTRACT TABLES USING THE GLOBAL GRID
            // ==========================================
            List<TableDataDto> allTables = new ArrayList<>();
            int currentTableStartRow = -1;

            for (int i = startRowIdx; i <= endRowIdx; i++) {
                Row row = sheet.getRow(i);
                boolean rowHasData = !isRowEmpty(row, dataFormatter);

                if (rowHasData) {
                    if (currentTableStartRow == -1) {
                        currentTableStartRow = i;
                    }
                } else {
                    if (currentTableStartRow != -1) {
                        allTables.add(extractSingleTable(sheet, currentTableStartRow, i - 1, dataFormatter, mergedRegionsMap, rawMaxCols, columnHasData, masterGridWidths));
                        currentTableStartRow = -1;
                    }
                }
            }

            if (currentTableStartRow != -1) {
                allTables.add(extractSingleTable(sheet, currentTableStartRow, endRowIdx, dataFormatter, mergedRegionsMap, rawMaxCols, columnHasData, masterGridWidths));
            }

            // ==========================================
            // EXTRACT PICTURES AND REAL CHARTS DYNAMICALLY
            // ==========================================
            List<PictureDto> sheetPictures = extractPictures(sheet, startRowIdx, endRowIdx);
            List<ChartDataDto> sheetCharts = extractCharts(sheet); // RESTORED!

            if (!sheetPictures.isEmpty() || !sheetCharts.isEmpty()) {
                if (allTables.isEmpty()) {
                    allTables.add(new TableDataDto(new ArrayList<>(), sheetPictures, sheetCharts, masterGridWidths));
                } else {
                    allTables.get(allTables.size() - 1).getPictures().addAll(sheetPictures);
                    allTables.get(allTables.size() - 1).getCharts().addAll(sheetCharts);
                }
            }

            return allTables;
        }
    }

    private boolean isRowEmpty(Row row, DataFormatter formatter) {
        if (row == null) return true;
        for (int c = 0; c < row.getLastCellNum(); c++) {
            Cell cell = row.getCell(c);
            if (cell != null && !formatter.formatCellValue(cell).trim().isEmpty()) {
                return false;
            }
        }
        return true;
    }

    private TableDataDto extractSingleTable(Sheet sheet, int startIdx, int endIdx, DataFormatter dataFormatter, Map<String, CellRangeAddress> mergedRegionsMap, int rawMaxCols, boolean[] columnHasData, List<Long> masterGridWidths) {
        List<TableRowDto> tableData = new ArrayList<>();

        for (int i = startIdx; i <= endIdx; i++) {
            Row row = sheet.getRow(i);
            List<TableCellDto> rowCells = new ArrayList<>();
            int cellsToSkip = 0;
            int activeColIdx = 0;

            for (int j = 0; j < rawMaxCols; j++) {
                if (cellsToSkip > 0) {
                    cellsToSkip--;
                    continue;
                }

                CellRangeAddress mergedRegion = mergedRegionsMap.get(i + "-" + j);

                if (mergedRegion != null) {
                    int rawSpan = mergedRegion.getLastColumn() - mergedRegion.getFirstColumn() + 1;
                    int colSpan = 0;
                    long cellWidthTwips = 0;

                    int tempIdx = activeColIdx;
                    for (int c = j; c < j + rawSpan; c++) {
                        if (c < rawMaxCols && columnHasData[c]) {
                            colSpan++;
                            cellWidthTwips += masterGridWidths.get(tempIdx);
                            tempIdx++;
                        }
                    }

                    cellsToSkip = rawSpan - 1;

                    if (colSpan > 0) {
                        String cellValue = (row != null && row.getCell(j) != null) ? dataFormatter.formatCellValue(row.getCell(j)).trim() : "";
                        rowCells.add(new TableCellDto(cellValue, colSpan, cellWidthTwips));
                        activeColIdx += colSpan;
                    }
                } else {
                    if (!columnHasData[j]) continue;
                    String cellValue = (row != null && row.getCell(j) != null) ? dataFormatter.formatCellValue(row.getCell(j)).trim() : "";
                    rowCells.add(new TableCellDto(cellValue, 1, masterGridWidths.get(activeColIdx)));
                    activeColIdx++;
                }
            }
            tableData.add(new TableRowDto(rowCells));
        }
        return new TableDataDto(tableData, new ArrayList<>(), new ArrayList<>(), masterGridWidths);
    }

    private List<PictureDto> extractPictures(Sheet sheet, int startRowIdx, int endRowIdx) {
        List<PictureDto> extractedPictures = new ArrayList<>();
        if (!(sheet instanceof XSSFSheet)) return extractedPictures;
        XSSFDrawing drawing = ((XSSFSheet) sheet).getDrawingPatriarch();
        if (drawing == null) return extractedPictures;

        for (XSSFShape shape : drawing.getShapes()) {
            if (shape instanceof XSSFPicture) {
                XSSFPicture picture = (XSSFPicture) shape;
                org.apache.poi.xssf.usermodel.XSSFAnchor anchor = picture.getAnchor();

                if (anchor instanceof org.apache.poi.xssf.usermodel.XSSFClientAnchor) {
                    org.apache.poi.xssf.usermodel.XSSFClientAnchor clientAnchor = (org.apache.poi.xssf.usermodel.XSSFClientAnchor) anchor;
                    int picStartRow = clientAnchor.getRow1();
                    int picEndRow = clientAnchor.getRow2();

                    if (picStartRow <= endRowIdx && picEndRow >= startRowIdx) {
                        XSSFPictureData pictureData = picture.getPictureData();
                        java.awt.Dimension dim = picture.getImageDimension();
                        double width = dim != null ? dim.getWidth() : 400;
                        double height = dim != null ? dim.getHeight() : 300;

                        if (width < 50 || height < 50) continue;

                        byte[] bytes = pictureData.getData();
                        int type = pictureData.getPictureType();
                        String ext = pictureData.suggestFileExtension();
                        extractedPictures.add(new PictureDto(bytes, type, ext, width, height));
                    }
                }
            }
        }
        return extractedPictures;
    }

    // ==========================================
    // RESTORED: DYNAMIC REAL CHART EXTRACTION
    // ==========================================
    public List<ChartDataDto> extractCharts(Sheet sheet) {
        List<ChartDataDto> extractedCharts = new ArrayList<>();

        if (!(sheet instanceof XSSFSheet)) return extractedCharts;

        XSSFDrawing drawing = ((XSSFSheet) sheet).getDrawingPatriarch();
        if (drawing == null) return extractedCharts;

        for (XSSFChart excelChart : drawing.getCharts()) {
            try {
                String title = excelChart.getTitleText() != null ? excelChart.getTitleText().getString() : "Extracted Chart";
                List<String> categories = new ArrayList<>();
                List<Double> values = new ArrayList<>();
                List<String> hexColors = new ArrayList<>();
                String chartType = "";

                CTChart ctChart = excelChart.getCTChart();
                CTPlotArea plotArea = ctChart.getPlotArea();
                CTPieSer series = null;

                // 1. Detect Chart Type
                if (plotArea.sizeOfPieChartArray() > 0) {
                    chartType = "PIE";
                    series = plotArea.getPieChartArray(0).getSerArray(0);
                } else if (plotArea.sizeOfDoughnutChartArray() > 0) {
                    chartType = "DOUGHNUT";
                    series = plotArea.getDoughnutChartArray(0).getSerArray(0);
                }

                // 2. Extract Data and Colors
                if (series != null) {
                    // Extract Categories (Labels)
                    if (series.isSetCat() && series.getCat().isSetStrRef()) {
                        CTStrData strData = series.getCat().getStrRef().getStrCache();
                        for (CTStrVal strVal : strData.getPtArray()) {
                            categories.add(strVal.getV());
                        }
                    }

                    // Extract Values (Numbers)
                    if (series.isSetVal() && series.getVal().isSetNumRef()) {
                        CTNumData numData = series.getVal().getNumRef().getNumCache();
                        for (CTNumVal numVal : numData.getPtArray()) {
                            values.add(Double.parseDouble(numVal.getV()));
                        }
                    }

                    // Extract EXACT Colors for each slice
                    for (CTDPt dataPoint : series.getDPtArray()) {
                        String hex = "5B9BD5"; // Default POI Blue if no color is found

                        if (dataPoint.isSetSpPr() && dataPoint.getSpPr().isSetSolidFill()) {
                            CTSolidColorFillProperties fill = dataPoint.getSpPr().getSolidFill();
                            if (fill.isSetSrgbClr()) {
                                // Extract the raw RGB byte array from Excel
                                byte[] rgb = fill.getSrgbClr().getVal();
                                hex = String.format("%02x%02x%02x", rgb[0], rgb[1], rgb[2]);
                            }
                        }
                        hexColors.add(hex);
                    }

                    // Package it all into the DTO
                    if (!categories.isEmpty() && !values.isEmpty()) {
                        extractedCharts.add(new ChartDataDto(title, chartType, categories, values, hexColors));
                    }
                }
            } catch (Exception e) {
                System.err.println("Could not extract chart styling: " + e.getMessage());
            }
        }
        return extractedCharts;
    }
}





//package com.example.ExcelToWord.service;
//
//import com.example.ExcelToWord.dto.*;
//import org.apache.poi.ss.usermodel.*;
//import org.apache.poi.ss.util.CellRangeAddress;
//import org.apache.poi.xssf.usermodel.*;
//import org.openxmlformats.schemas.drawingml.x2006.chart.*;
//import org.openxmlformats.schemas.drawingml.x2006.main.CTSolidColorFillProperties;
//import org.springframework.stereotype.Service;
//
//import java.io.IOException;
//import java.io.InputStream;
//import java.util.ArrayList;
//import java.util.HashMap;
//import java.util.List;
//import java.util.Map;
//
//@Service
//public class ExcelReaderService {
//
//    public List<TableDataDto> extractData(InputStream excelInputStream, int startRow, int endRow) throws IOException {
//        try (Workbook workbook = new XSSFWorkbook(excelInputStream)) {
//            Sheet sheet = workbook.getSheetAt(0);
//            DataFormatter dataFormatter = new DataFormatter();
//
//            int startRowIdx = Math.max(0, startRow - 1);
//            int endRowIdx = Math.min(sheet.getLastRowNum(), endRow - 1);
//
//            Map<String, CellRangeAddress> mergedRegionsMap = new HashMap<>();
//            for (int i = 0; i < sheet.getNumMergedRegions(); i++) {
//                CellRangeAddress region = sheet.getMergedRegion(i);
//                if (region.getFirstRow() >= startRowIdx && region.getFirstRow() <= endRowIdx) {
//                    mergedRegionsMap.put(region.getFirstRow() + "-" + region.getFirstColumn(), region);
//                }
//            }
//
//            List<TableDataDto> allTables = new ArrayList<>();
//            int currentTableStartRow = -1;
//
//            for (int i = startRowIdx; i <= endRowIdx; i++) {
//                Row row = sheet.getRow(i);
//                boolean rowHasData = !isRowEmpty(row, dataFormatter);
//
//                if (rowHasData) {
//                    if (currentTableStartRow == -1) {
//                        currentTableStartRow = i;
//                    }
//                } else {
//                    if (currentTableStartRow != -1) {
//                        allTables.add(extractSingleTable(sheet, currentTableStartRow, i - 1, dataFormatter, mergedRegionsMap));
//                        currentTableStartRow = -1;
//                    }
//                }
//            }
//
//            if (currentTableStartRow != -1) {
//                allTables.add(extractSingleTable(sheet, currentTableStartRow, endRowIdx, dataFormatter, mergedRegionsMap));
//            }
//
//            // ==========================================
//            // NEW: Extract Pictures and attach them to the last table
//            // ==========================================
//            // ==========================================
//            // NEW: Extract Pictures AND Charts
//            // ==========================================
//            List<PictureDto> sheetPictures = extractPictures(sheet, startRowIdx, endRowIdx);
//            List<ChartDataDto> sheetCharts = extractCharts(sheet); // <-- NOW WE ARE CALLING IT!
//
//            // Check if we found either pictures OR charts
//            if (!sheetPictures.isEmpty() || !sheetCharts.isEmpty()) {
//                if (allTables.isEmpty()) {
//                    // FIX: Pass all 4 arguments! (Empty Rows, Pictures, Charts, Empty Widths)
//                    allTables.add(new TableDataDto(new ArrayList<>(), sheetPictures, sheetCharts, new ArrayList<>()));
//                } else {
//                    // Attach BOTH to the very last table so they print at the bottom
//                    allTables.get(allTables.size() - 1).getPictures().addAll(sheetPictures);
//                    allTables.get(allTables.size() - 1).getCharts().addAll(sheetCharts);
//                }
//            }
//
//            return allTables;
//        }
//    }
//
//    private boolean isRowEmpty(Row row, DataFormatter formatter) {
//        if (row == null) return true;
//        for (int c = 0; c < row.getLastCellNum(); c++) {
//            Cell cell = row.getCell(c);
//            if (cell != null && !formatter.formatCellValue(cell).trim().isEmpty()) {
//                return false;
//            }
//        }
//        return true;
//    }
//
//    private TableDataDto extractSingleTable(Sheet sheet, int startIdx, int endIdx, DataFormatter dataFormatter, Map<String, CellRangeAddress> mergedRegionsMap) {
//        int rawMaxCols = 0;
//        for (int i = startIdx; i <= endIdx; i++) {
//            Row row = sheet.getRow(i);
//            if (row != null && row.getLastCellNum() > rawMaxCols) {
//                rawMaxCols = row.getLastCellNum();
//            }
//        }
//
//        boolean[] columnHasData = new boolean[rawMaxCols];
//        List<Long> masterGridWidths = new ArrayList<>();
//
//        for (int j = 0; j < rawMaxCols; j++) {
//            boolean hasData = false;
//            for (int i = startIdx; i <= endIdx; i++) {
//                Row row = sheet.getRow(i);
//                if (row != null && row.getCell(j) != null && !dataFormatter.formatCellValue(row.getCell(j)).trim().isEmpty()) {
//                    hasData = true;
//                    break;
//                }
//            }
//            columnHasData[j] = hasData;
//
//            if (hasData) {
//                float pixels = sheet.getColumnWidthInPixels(j);
//                long twips = (long) (pixels * 15);
//                if (twips < 1500) twips = 2500;
//                masterGridWidths.add(twips);
//            }
//        }
//
//        List<TableRowDto> tableData = new ArrayList<>();
//
//        for (int i = startIdx; i <= endIdx; i++) {
//            Row row = sheet.getRow(i);
//            List<TableCellDto> rowCells = new ArrayList<>();
//            int cellsToSkip = 0;
//            int activeColIdx = 0;
//
//            for (int j = 0; j < rawMaxCols; j++) {
//                if (cellsToSkip > 0) {
//                    cellsToSkip--;
//                    continue;
//                }
//
//                CellRangeAddress mergedRegion = mergedRegionsMap.get(i + "-" + j);
//
//                if (mergedRegion != null) {
//                    int rawSpan = mergedRegion.getLastColumn() - mergedRegion.getFirstColumn() + 1;
//                    int colSpan = 0;
//                    long cellWidthTwips = 0;
//
//                    int tempIdx = activeColIdx;
//                    for (int c = j; c < j + rawSpan; c++) {
//                        if (c < rawMaxCols && columnHasData[c]) {
//                            colSpan++;
//                            cellWidthTwips += masterGridWidths.get(tempIdx);
//                            tempIdx++;
//                        }
//                    }
//
//                    cellsToSkip = rawSpan - 1;
//
//                    if (colSpan > 0) {
//                        String cellValue = (row != null && row.getCell(j) != null) ? dataFormatter.formatCellValue(row.getCell(j)).trim() : "";
//                        rowCells.add(new TableCellDto(cellValue, colSpan, cellWidthTwips));
//                        activeColIdx += colSpan;
//                    }
//                } else {
//                    if (!columnHasData[j]) continue;
//                    String cellValue = (row != null && row.getCell(j) != null) ? dataFormatter.formatCellValue(row.getCell(j)).trim() : "";
//                    rowCells.add(new TableCellDto(cellValue, 1, masterGridWidths.get(activeColIdx)));
//                    activeColIdx++;
//                }
//            }
//            tableData.add(new TableRowDto(rowCells));
//        }
//
//        // Added an extra new ArrayList<>() for the charts parameter
//        return new TableDataDto(tableData, new ArrayList<>(), new ArrayList<>(), masterGridWidths);
//    }
//
//    // ==========================================
//    // NEW: Picture Extraction Method
//    // ==========================================
//    private List<PictureDto> extractPictures(Sheet sheet, int startRowIdx, int endRowIdx) {
//        List<PictureDto> extractedPictures = new ArrayList<>();
//
//        if (!(sheet instanceof XSSFSheet)) return extractedPictures;
//
//        XSSFDrawing drawing = ((XSSFSheet) sheet).getDrawingPatriarch();
//        if (drawing == null) return extractedPictures;
//
//        for (XSSFShape shape : drawing.getShapes()) {
//            if (shape instanceof XSSFPicture) {
//                XSSFPicture picture = (XSSFPicture) shape;
//                org.apache.poi.xssf.usermodel.XSSFAnchor anchor = picture.getAnchor();
//
//                if (anchor instanceof org.apache.poi.xssf.usermodel.XSSFClientAnchor) {
//                    org.apache.poi.xssf.usermodel.XSSFClientAnchor clientAnchor = (org.apache.poi.xssf.usermodel.XSSFClientAnchor) anchor;
//
//                    int picStartRow = clientAnchor.getRow1();
//                    int picEndRow = clientAnchor.getRow2();
//
//                    if (picStartRow <= endRowIdx && picEndRow >= startRowIdx) {
//                        XSSFPictureData pictureData = picture.getPictureData();
//
//                        // Get the REAL dimensions of the image from Excel
//                        java.awt.Dimension dim = picture.getImageDimension();
//                        double width = dim != null ? dim.getWidth() : 400;
//                        double height = dim != null ? dim.getHeight() : 300;
//
//                        // JUNK FILTER: If the image is smaller than 50x50 pixels, it's not a chart. Skip it!
//                        if (width < 50 || height < 50) {
//                            continue;
//                        }
//
//                        byte[] bytes = pictureData.getData();
//                        int type = pictureData.getPictureType();
//                        String ext = pictureData.suggestFileExtension();
//
//                        extractedPictures.add(new PictureDto(bytes, type, ext, width, height));
//                    }
//                }
//            }
//        }
//        return extractedPictures;
//    }
//
//
//    public List<ChartDataDto> extractCharts(Sheet sheet) {
//        List<ChartDataDto> extractedCharts = new ArrayList<>();
//
//        if (!(sheet instanceof XSSFSheet)) return extractedCharts;
//
//        XSSFDrawing drawing = ((XSSFSheet) sheet).getDrawingPatriarch();
//        if (drawing == null) return extractedCharts;
//
//        for (XSSFChart excelChart : drawing.getCharts()) {
//            try {
//                String title = excelChart.getTitleText() != null ? excelChart.getTitleText().getString() : "Extracted Chart";
//                List<String> categories = new ArrayList<>();
//                List<Double> values = new ArrayList<>();
//                List<String> hexColors = new ArrayList<>();
//                String chartType = "";
//
//                CTChart ctChart = excelChart.getCTChart();
//                CTPlotArea plotArea = ctChart.getPlotArea();
//                CTPieSer series = null;
//
//                // 1. Detect Chart Type
//                if (plotArea.sizeOfPieChartArray() > 0) {
//                    chartType = "PIE";
//                    series = plotArea.getPieChartArray(0).getSerArray(0);
//                } else if (plotArea.sizeOfDoughnutChartArray() > 0) {
//                    chartType = "DOUGHNUT";
//                    series = plotArea.getDoughnutChartArray(0).getSerArray(0);
//                }
//
//                // 2. Extract Data and Colors
//                if (series != null) {
//                    // Extract Categories (Labels)
//                    if (series.isSetCat() && series.getCat().isSetStrRef()) {
//                        CTStrData strData = series.getCat().getStrRef().getStrCache();
//                        for (CTStrVal strVal : strData.getPtArray()) {
//                            categories.add(strVal.getV());
//                        }
//                    }
//
//                    // Extract Values (Numbers)
//                    if (series.isSetVal() && series.getVal().isSetNumRef()) {
//                        CTNumData numData = series.getVal().getNumRef().getNumCache();
//                        for (CTNumVal numVal : numData.getPtArray()) {
//                            values.add(Double.parseDouble(numVal.getV()));
//                        }
//                    }
//
//                    // Extract EXACT Colors for each slice
//                    for (CTDPt dataPoint : series.getDPtArray()) {
//                        String hex = "5B9BD5"; // Default POI Blue if no color is found
//
//                        if (dataPoint.isSetSpPr() && dataPoint.getSpPr().isSetSolidFill()) {
//                            CTSolidColorFillProperties fill = dataPoint.getSpPr().getSolidFill();
//                            if (fill.isSetSrgbClr()) {
//                                // Extract the raw RGB byte array from Excel
//                                byte[] rgb = fill.getSrgbClr().getVal();
//                                hex = String.format("%02x%02x%02x", rgb[0], rgb[1], rgb[2]);
//                            }
//                        }
//                        hexColors.add(hex);
//                    }
//
//                    // Package it all into the DTO
//                    if (!categories.isEmpty() && !values.isEmpty()) {
//                        extractedCharts.add(new ChartDataDto(title, chartType, categories, values, hexColors));
//                    }
//                }
//            } catch (Exception e) {
//                System.err.println("Could not extract chart styling: " + e.getMessage());
//            }
//        }
//        return extractedCharts;
//    }
//}





























/*
*
* package com.example.ExcelToWord.service;

import com.example.ExcelToWord.dto.TableCellDto;
import com.example.ExcelToWord.dto.TableDataDto;
import com.example.ExcelToWord.dto.TableRowDto;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.springframework.stereotype.Service;

import java.io.IOException;
import java.io.InputStream;
import java.util.ArrayList;
import java.util.List;

@Service
public class ExcelReaderService {

    public TableDataDto extractData(InputStream excelInputStream) throws IOException {
        try (Workbook workbook = new XSSFWorkbook(excelInputStream)) {
            Sheet sheet = workbook.getSheetAt(0);
            DataFormatter dataFormatter = new DataFormatter();

            int numRows = sheet.getLastRowNum() + 1;
            int rawMaxCols = 0;

            // 1. Find absolute max columns
            for (int i = 0; i < numRows; i++) {
                Row row = sheet.getRow(i);
                if (row != null && row.getLastCellNum() > rawMaxCols) {
                    rawMaxCols = row.getLastCellNum();
                }
            }

            // 2. Identify entirely empty columns & calculate pixel widths
            boolean[] columnHasData = new boolean[rawMaxCols];
            List<Long> masterGridWidths = new ArrayList<>();

            for (int j = 0; j < rawMaxCols; j++) {
                boolean hasData = false;
                for (int i = 0; i < numRows; i++) {
                    Row row = sheet.getRow(i);
                    if (row != null && row.getCell(j) != null) {
                        if (!dataFormatter.formatCellValue(row.getCell(j)).trim().isEmpty()) {
                            hasData = true;
                            break;
                        }
                    }
                }
                columnHasData[j] = hasData;

                if (hasData) {
                    float pixels = sheet.getColumnWidthInPixels(j);
                    long twips = (long) (pixels * 15); // 1 pixel = 15 Twips
                    if (twips < 1500) twips = 2500; // Fallback
                    masterGridWidths.add(twips);
                }
            }

            // 3. Extract Data safely (Bug Fixed Here)
            List<TableRowDto> tableData = new ArrayList<>();

            for (int i = 0; i < numRows; i++) {
                Row row = sheet.getRow(i);
                List<TableCellDto> rowCells = new ArrayList<>();
                boolean rowHasData = false;
                int cellsToSkip = 0;
                int activeColIdx = 0;

                for (int j = 0; j < rawMaxCols; j++) {
                    // If we are inside a merge, skip the physical cell
                    if (cellsToSkip > 0) {
                        cellsToSkip--;
                        continue;
                    }

                    CellRangeAddress mergedRegion = getMergedRegion(sheet, i, j);

                    if (mergedRegion != null) {
                        int rawSpan = mergedRegion.getLastColumn() - mergedRegion.getFirstColumn() + 1;
                        int colSpan = 0;
                        long cellWidthTwips = 0;

                        // Only sum widths of ACTIVE columns inside the merge
                        int tempIdx = activeColIdx;
                        for (int c = j; c < j + rawSpan; c++) {
                            if (c < rawMaxCols && columnHasData[c]) {
                                colSpan++;
                                cellWidthTwips += masterGridWidths.get(tempIdx);
                                tempIdx++;
                            }
                        }

                        cellsToSkip = rawSpan - 1;

                        // Add cell ONLY if it covers at least 1 active column
                        if (colSpan > 0) {
                            String cellValue = "";
                            if (row != null && row.getCell(j) != null) {
                                cellValue = dataFormatter.formatCellValue(row.getCell(j)).trim();
                                if (!cellValue.isEmpty()) rowHasData = true;
                            }
                            rowCells.add(new TableCellDto(cellValue, colSpan, cellWidthTwips));
                            activeColIdx += colSpan; // Advance index by the amount of active columns consumed
                        }
                    } else {
                        // Not a merged cell. Skip if empty.
                        if (!columnHasData[j]) continue;

                        String cellValue = "";
                        if (row != null && row.getCell(j) != null) {
                            cellValue = dataFormatter.formatCellValue(row.getCell(j)).trim();
                            if (!cellValue.isEmpty()) rowHasData = true;
                        }

                        long cellWidthTwips = masterGridWidths.get(activeColIdx);
                        rowCells.add(new TableCellDto(cellValue, 1, cellWidthTwips));
                        activeColIdx++;
                    }
                }

                // Add row only if it contains visible text
                if (rowHasData) {
                    tableData.add(new TableRowDto(rowCells));
                }
            }

            return new TableDataDto(tableData, masterGridWidths);
        }
    }

    private CellRangeAddress getMergedRegion(Sheet sheet, int rowIdx, int colIdx) {
        for (int i = 0; i < sheet.getNumMergedRegions(); i++) {
            CellRangeAddress region = sheet.getMergedRegion(i);
            if (region.getFirstRow() == rowIdx && region.getFirstColumn() == colIdx) {
                return region;
            }
        }
        return null;
    }
}*/