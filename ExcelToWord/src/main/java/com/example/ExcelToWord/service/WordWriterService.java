package com.example.ExcelToWord.service;

import com.example.ExcelToWord.dto.ChartDataDto;
import com.example.ExcelToWord.dto.PictureDto;
import com.example.ExcelToWord.dto.TableCellDto;
import com.example.ExcelToWord.dto.TableDataDto;
import com.example.ExcelToWord.dto.TableRowDto;
import org.apache.poi.xwpf.usermodel.*;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.*;
import org.springframework.stereotype.Service;
import org.apache.poi.util.Units;
import org.apache.poi.xddf.usermodel.chart.*;
import org.apache.poi.xddf.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Cell;
import org.openxmlformats.schemas.drawingml.x2006.chart.*;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.math.BigInteger;
import java.util.ArrayList;
import java.util.List;

@Service
public class WordWriterService {

    public byte[] generateWordTables(List<TableDataDto> tables) throws Exception {
        try (XWPFDocument wordDoc = new XWPFDocument();
             ByteArrayOutputStream out = new ByteArrayOutputStream()) {

            CTDocument1 document = wordDoc.getDocument();
            CTBody body = document.getBody();
            CTSectPr section = body.isSetSectPr() ? body.getSectPr() : body.addNewSectPr();

            CTPageSz pageSize = section.isSetPgSz() ? section.getPgSz() : section.addNewPgSz();
            pageSize.setW(BigInteger.valueOf(11906));
            pageSize.setH(BigInteger.valueOf(16838));

            CTPageMar pageMar = section.isSetPgMar() ? section.getPgMar() : section.addNewPgMar();
            pageMar.setLeft(BigInteger.valueOf(720));
            pageMar.setRight(BigInteger.valueOf(720));
            pageMar.setTop(BigInteger.valueOf(720));
            pageMar.setBottom(BigInteger.valueOf(720));

            long MAX_USABLE_PAGE_WIDTH_TWIPS = 11906 - 720 - 720;

            for (int t = 0; t < tables.size(); t++) {
                TableDataDto dataDto = tables.get(t);
                List<TableRowDto> rows = dataDto.getRows();
                List<Long> originalWidths = dataDto.getMasterGridWidths();

                int numRows = rows.size();
                int maxCols = originalWidths.size();

                // 1. DRAW THE TABLE
                if (numRows > 0 && maxCols > 0) {
                    long totalTableWidth = 0;
                    for (Long w : originalWidths) {
                        totalTableWidth += w;
                    }

                    double scaleFactor = 1.0;
                    if (totalTableWidth > MAX_USABLE_PAGE_WIDTH_TWIPS) {
                        scaleFactor = (double) MAX_USABLE_PAGE_WIDTH_TWIPS / totalTableWidth;
                    }

                    List<Long> scaledGridWidths = new ArrayList<>();
                    for (Long originalWidth : originalWidths) {
                        scaledGridWidths.add((long) (originalWidth * scaleFactor));
                    }

                    XWPFTable wordTable = wordDoc.createTable(numRows, maxCols);
                    CTTbl tbl = wordTable.getCTTbl();
                    CTTblGrid grid = tbl.getTblGrid();
                    if (grid == null) { grid = tbl.addNewTblGrid(); }
                    while (grid.sizeOfGridColArray() > 0) { grid.removeGridCol(0); }

                    for (Long w : scaledGridWidths) {
                        grid.addNewGridCol().setW(BigInteger.valueOf(w));
                    }

                    wordTable.getCTTbl().getTblPr().addNewTblLayout().setType(STTblLayoutType.FIXED);
                    wordTable.setCellMargins(0, 50, 0, 50);

                    wordTable.setTopBorder(XWPFTable.XWPFBorderType.SINGLE, 4, 0, "000000");
                    wordTable.setBottomBorder(XWPFTable.XWPFBorderType.SINGLE, 4, 0, "000000");
                    wordTable.setLeftBorder(XWPFTable.XWPFBorderType.SINGLE, 4, 0, "000000");
                    wordTable.setRightBorder(XWPFTable.XWPFBorderType.SINGLE, 4, 0, "000000");
                    wordTable.setInsideHBorder(XWPFTable.XWPFBorderType.SINGLE, 4, 0, "000000");
                    wordTable.setInsideVBorder(XWPFTable.XWPFBorderType.SINGLE, 4, 0, "000000");

                    for (int i = 0; i < numRows; i++) {
                        TableRowDto rowDto = rows.get(i);
                        XWPFTableRow wordRow = wordTable.getRow(i);
                        int physicalWordCellIndex = 0;

                        for (TableCellDto cellDto : rowDto.getCells()) {
                            if (physicalWordCellIndex >= wordRow.getTableCells().size()) break;

                            XWPFTableCell wordCell = wordRow.getCell(physicalWordCellIndex);

                            CTTcPr tcpr = wordCell.getCTTc().isSetTcPr() ? wordCell.getCTTc().getTcPr() : wordCell.getCTTc().addNewTcPr();
                            CTTblWidth cellw = tcpr.isSetTcW() ? tcpr.getTcW() : tcpr.addNewTcW();
                            cellw.setType(STTblWidth.DXA);

                            long scaledCellWidth = (long) (cellDto.getWidthInTwips() * scaleFactor);
                            cellw.setW(BigInteger.valueOf(scaledCellWidth));

                            if (cellDto.getColSpan() > 1) {
                                tcpr.addNewGridSpan().setVal(BigInteger.valueOf(cellDto.getColSpan()));
                                for (int k = 1; k < cellDto.getColSpan(); k++) {
                                    if (wordRow.getTableCells().size() > physicalWordCellIndex + 1) {
                                        wordRow.removeCell(physicalWordCellIndex + 1);
                                    }
                                }
                            }

                            if (!wordCell.getParagraphs().isEmpty()) {
                                wordCell.removeParagraph(0);
                            }
                            XWPFParagraph para = wordCell.addParagraph();
                            XWPFRun run = para.createRun();
                            run.setText(cellDto.getText());

                            if (scaleFactor < 0.6) {
                                run.setFontSize(7);
                            } else if (scaleFactor < 0.8) {
                                run.setFontSize(8);
                            } else {
                                run.setFontSize(10);
                            }
                            if (i == 0 || i == 1) { run.setBold(true); }
                            physicalWordCellIndex++;
                        }
                    }
                }

                // 2. DRAW THE PICTURES
                List<PictureDto> pictures = dataDto.getPictures();
                if (pictures != null && !pictures.isEmpty()) {
                    for (int pIndex = 0; pIndex < pictures.size(); pIndex++) {
                        PictureDto pic = pictures.get(pIndex);
                        XWPFParagraph p = wordDoc.createParagraph();
                        p.setAlignment(ParagraphAlignment.CENTER);
                        XWPFRun r = p.createRun();
                        try (ByteArrayInputStream is = new ByteArrayInputStream(pic.getPictureBytes())) {
                            int widthEMU = Units.pixelToEMU((int) pic.getWidthPixels());
                            int heightEMU = Units.pixelToEMU((int) pic.getHeightPixels());
                            r.addPicture(is, pic.getPictureType(), "pic_" + pIndex + "." + pic.getExtension(), widthEMU, heightEMU);
                        }
                    }
                }

                // ==========================================
                // 2.5 DRAW DYNAMIC CHARTS (The ones you actually built in Excel!)
                // ==========================================
                List<ChartDataDto> extractedCharts = dataDto.getCharts();
                if (extractedCharts != null && !extractedCharts.isEmpty()) {
                    for (ChartDataDto chart : extractedCharts) {
                        wordDoc.createParagraph(); // Add some breathing room
                        try {
                            appendChartToWord(wordDoc, chart);
                        } catch (Exception e) {
                            System.err.println("Failed to draw your custom chart: " + e.getMessage());
                        }
                    }
                }

                // ==========================================
                // 3. THE ROCK-SOLID HARVESTER (Fallback for old files)
                // ==========================================
                List<String> chartCategories = new ArrayList<>();
                List<Double> chartValues = new ArrayList<>();
                List<String> chartColors = new ArrayList<>();

                try {
                    for (TableRowDto rowDto : rows) {
                        List<TableCellDto> cells = rowDto.getCells();

                        // Look for the "Expired KYC" table row
                        if (cells.size() >= 5) {
                            String rowTitle = cells.get(0).getText().trim();

                            // Use the row title that WORKED previously
                            if (rowTitle.equals("Without Dependencies")) {

                                // Category 1: L1
                                chartCategories.add("L1");
                                String l1Value = cells.get(2).getText().trim().replace(",", "");
                                chartValues.add(Double.parseDouble(l1Value));
                                chartColors.add("00B050"); // Exact Green

                                // Category 2: L2
                                chartCategories.add("L2");
                                String l2Value = cells.get(3).getText().trim().replace(",", "");
                                chartValues.add(Double.parseDouble(l2Value));
                                chartColors.add("FFC000"); // Exact Yellow

                                // Category 3: L3
                                chartCategories.add("L3");
                                String l3Value = cells.get(4).getText().trim().replace(",", "");
                                chartValues.add(Double.parseDouble(l3Value));
                                chartColors.add("FF0000"); // Exact Red
                            }
                        }
                    }

                    // If we successfully found the data, draw the PIE chart!
                    if (!chartCategories.isEmpty() && !chartValues.isEmpty()) {
                        wordDoc.createParagraph(); // Add spacing

                        ChartDataDto generatedChart = new ChartDataDto(
                                "Expired KYC Portfolio Status Net Cases",
                                "PIE",
                                chartCategories,
                                chartValues,
                                chartColors
                        );

                        appendChartToWord(wordDoc, generatedChart);
                    }
                } catch (Exception e) {
                    System.err.println("Could not generate chart from table data: " + e.getMessage());
                }

                if (t < tables.size() - 1) {
                    wordDoc.createParagraph();
                }
            }

            wordDoc.write(out);
            return out.toByteArray();
        }
    }

    // ==========================================
    // CHART BUILDER + EXCEL OVERRIDE FIX
    // ==========================================
    private void appendChartToWord(XWPFDocument wordDoc, ChartDataDto chartDto) throws Exception {
        int chartWidth = (int) (5.0 * Units.EMU_PER_INCH);
        int chartHeight = (int) (3.5 * Units.EMU_PER_INCH);

        XWPFChart wordChart = wordDoc.createChart(chartWidth, chartHeight);
        wordChart.setTitleText(chartDto.getTitle());
        wordChart.setTitleOverlay(false);

        XDDFChartLegend legend = wordChart.getOrAddLegend();
        legend.setPosition(LegendPosition.BOTTOM);

        String[] categoryArray = chartDto.getCategories().toArray(new String[0]);
        Double[] valueArray = chartDto.getValues().toArray(new Double[0]);

        XDDFDataSource<String> categories = XDDFDataSourcesFactory.fromArray(categoryArray);
        XDDFNumericalDataSource<Double> values = XDDFDataSourcesFactory.fromArray(valueArray);

        XDDFPieChartData chartData;
        boolean isDoughnut = "DOUGHNUT".equals(chartDto.getChartType());

        if (isDoughnut) {
            chartData = (XDDFPieChartData) wordChart.createData(ChartTypes.DOUGHNUT, null, null);
        } else {
            chartData = (XDDFPieChartData) wordChart.createData(ChartTypes.PIE, null, null);
        }

        XDDFPieChartData.Series series = (XDDFPieChartData.Series) chartData.addSeries(categories, values);
        series.setTitle(chartDto.getTitle(), null);

        // Plot the chart so the XML exists
        wordChart.plot(chartData);

        // ==========================================
        // MAGIC FIX: OVERWRITE THE HIDDEN EXCEL FILE
        // This stops Word from using "1, 2, 3" for slice sizes!
        // ==========================================
        try {
            for (org.apache.poi.ooxml.POIXMLDocumentPart part : wordChart.getRelations()) {
                if (part.getPackagePart().getContentType().equals("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")) {

                    // 1. Read the dummy excel file into memory
                    java.io.InputStream is = part.getPackagePart().getInputStream();
                    XSSFWorkbook embeddedWb = new XSSFWorkbook(is);
                    is.close(); // Close stream before writing

                    XSSFSheet embeddedSheet = embeddedWb.getSheetAt(0);

                    // 2. Overwrite the "1, 2, 3" with our real numbers
                    for (int i = 0; i < categoryArray.length; i++) {
                        Row row = embeddedSheet.getRow(i + 1); // Row 0 is the header
                        if (row == null) row = embeddedSheet.createRow(i + 1);

                        Cell catCell = row.getCell(0);
                        if (catCell == null) catCell = row.createCell(0);
                        catCell.setCellValue(categoryArray[i]);

                        Cell valCell = row.getCell(1);
                        if (valCell == null) valCell = row.createCell(1);
                        valCell.setCellValue(valueArray[i]);
                    }

                    // 3. Save the new numbers back into the Word document
                    java.io.OutputStream os = part.getPackagePart().getOutputStream();
                    embeddedWb.write(os);
                    embeddedWb.close();
                    os.close();
                    break;
                }
            }
        } catch (Exception e) {
            System.err.println("Failed to update embedded Excel: " + e.getMessage());
        }

        // ==========================================
        // APPLY EXACT HEX COLORS
        // ==========================================
        List<String> colors = chartDto.getHexColors();
        if (colors != null && !colors.isEmpty()) {
            CTPieSer ctSer;
            if (isDoughnut) {
                ctSer = wordChart.getCTChart().getPlotArea().getDoughnutChartArray(0).getSerArray(0);
            } else {
                ctSer = wordChart.getCTChart().getPlotArea().getPieChartArray(0).getSerArray(0);
            }

            for (int i = 0; i < colors.size(); i++) {
                String hex = colors.get(i);
                try {
                    if (hex != null && hex.length() >= 6) {
                        if (hex.length() > 6) hex = hex.substring(hex.length() - 6);
                        byte[] rgb = new byte[]{
                                (byte) Integer.parseInt(hex.substring(0, 2), 16),
                                (byte) Integer.parseInt(hex.substring(2, 4), 16),
                                (byte) Integer.parseInt(hex.substring(4, 6), 16)
                        };
                        CTDPt dPt = ctSer.addNewDPt();
                        dPt.addNewIdx().setVal(i);
                        dPt.addNewSpPr().addNewSolidFill().addNewSrgbClr().setVal(rgb);
                    }
                } catch (Exception ignored) {}
            }
        }
    }
}

//package com.example.ExcelToWord.service;
//
//import com.example.ExcelToWord.dto.ChartDataDto;
//import com.example.ExcelToWord.dto.PictureDto;
//import com.example.ExcelToWord.dto.TableCellDto;
//import com.example.ExcelToWord.dto.TableDataDto;
//import com.example.ExcelToWord.dto.TableRowDto;
//import org.apache.poi.xwpf.usermodel.*;
//import org.openxmlformats.schemas.wordprocessingml.x2006.main.*;
//import org.springframework.stereotype.Service;
//import org.apache.poi.util.Units;
//import org.apache.poi.xddf.usermodel.chart.*;
//import org.apache.poi.xddf.usermodel.*;
//
//import org.openxmlformats.schemas.drawingml.x2006.chart.*;
//import org.openxmlformats.schemas.drawingml.x2006.main.*;
//
//import java.io.ByteArrayInputStream;
//import java.io.ByteArrayOutputStream;
//import java.math.BigInteger;
//import java.util.ArrayList;
//import java.util.List;
//
//@Service
//public class WordWriterService {
//
//    public byte[] generateWordTables(List<TableDataDto> tables) throws Exception {
//        try (XWPFDocument wordDoc = new XWPFDocument();
//             ByteArrayOutputStream out = new ByteArrayOutputStream()) {
//
//            CTDocument1 document = wordDoc.getDocument();
//            CTBody body = document.getBody();
//            CTSectPr section = body.isSetSectPr() ? body.getSectPr() : body.addNewSectPr();
//
//            CTPageSz pageSize = section.isSetPgSz() ? section.getPgSz() : section.addNewPgSz();
//            pageSize.setW(BigInteger.valueOf(11906));
//            pageSize.setH(BigInteger.valueOf(16838));
//
//            CTPageMar pageMar = section.isSetPgMar() ? section.getPgMar() : section.addNewPgMar();
//            pageMar.setLeft(BigInteger.valueOf(720));
//            pageMar.setRight(BigInteger.valueOf(720));
//            pageMar.setTop(BigInteger.valueOf(720));
//            pageMar.setBottom(BigInteger.valueOf(720));
//
//            long MAX_USABLE_PAGE_WIDTH_TWIPS = 11906 - 720 - 720;
//
//            for (int t = 0; t < tables.size(); t++) {
//                TableDataDto dataDto = tables.get(t);
//                List<TableRowDto> rows = dataDto.getRows();
//                List<Long> originalWidths = dataDto.getMasterGridWidths();
//
//                int numRows = rows.size();
//                int maxCols = originalWidths.size();
//
//                // 1. DRAW THE TABLE
//                if (numRows > 0 && maxCols > 0) {
//                    long totalTableWidth = 0;
//                    for (Long w : originalWidths) {
//                        totalTableWidth += w;
//                    }
//
//                    double scaleFactor = 1.0;
//                    if (totalTableWidth > MAX_USABLE_PAGE_WIDTH_TWIPS) {
//                        scaleFactor = (double) MAX_USABLE_PAGE_WIDTH_TWIPS / totalTableWidth;
//                    }
//
//                    List<Long> scaledGridWidths = new ArrayList<>();
//                    for (Long originalWidth : originalWidths) {
//                        scaledGridWidths.add((long) (originalWidth * scaleFactor));
//                    }
//
//                    XWPFTable wordTable = wordDoc.createTable(numRows, maxCols);
//
//                    CTTbl tbl = wordTable.getCTTbl();
//                    CTTblGrid grid = tbl.getTblGrid();
//                    if (grid == null) { grid = tbl.addNewTblGrid(); }
//                    while (grid.sizeOfGridColArray() > 0) { grid.removeGridCol(0); }
//
//                    for (Long w : scaledGridWidths) {
//                        grid.addNewGridCol().setW(BigInteger.valueOf(w));
//                    }
//
//                    wordTable.getCTTbl().getTblPr().addNewTblLayout().setType(STTblLayoutType.FIXED);
//                    wordTable.setCellMargins(0, 50, 0, 50);
//
//                    wordTable.setTopBorder(XWPFTable.XWPFBorderType.SINGLE, 4, 0, "000000");
//                    wordTable.setBottomBorder(XWPFTable.XWPFBorderType.SINGLE, 4, 0, "000000");
//                    wordTable.setLeftBorder(XWPFTable.XWPFBorderType.SINGLE, 4, 0, "000000");
//                    wordTable.setRightBorder(XWPFTable.XWPFBorderType.SINGLE, 4, 0, "000000");
//                    wordTable.setInsideHBorder(XWPFTable.XWPFBorderType.SINGLE, 4, 0, "000000");
//                    wordTable.setInsideVBorder(XWPFTable.XWPFBorderType.SINGLE, 4, 0, "000000");
//
//                    for (int i = 0; i < numRows; i++) {
//                        TableRowDto rowDto = rows.get(i);
//                        XWPFTableRow wordRow = wordTable.getRow(i);
//                        int physicalWordCellIndex = 0;
//
//                        for (TableCellDto cellDto : rowDto.getCells()) {
//                            if (physicalWordCellIndex >= wordRow.getTableCells().size()) break;
//
//                            XWPFTableCell wordCell = wordRow.getCell(physicalWordCellIndex);
//
//                            CTTcPr tcpr = wordCell.getCTTc().isSetTcPr() ? wordCell.getCTTc().getTcPr() : wordCell.getCTTc().addNewTcPr();
//                            CTTblWidth cellw = tcpr.isSetTcW() ? tcpr.getTcW() : tcpr.addNewTcW();
//                            cellw.setType(STTblWidth.DXA);
//
//                            long scaledCellWidth = (long) (cellDto.getWidthInTwips() * scaleFactor);
//                            cellw.setW(BigInteger.valueOf(scaledCellWidth));
//
//                            if (cellDto.getColSpan() > 1) {
//                                tcpr.addNewGridSpan().setVal(BigInteger.valueOf(cellDto.getColSpan()));
//                                for (int k = 1; k < cellDto.getColSpan(); k++) {
//                                    if (wordRow.getTableCells().size() > physicalWordCellIndex + 1) {
//                                        wordRow.removeCell(physicalWordCellIndex + 1);
//                                    }
//                                }
//                            }
//
//                            if (!wordCell.getParagraphs().isEmpty()) {
//                                wordCell.removeParagraph(0);
//                            }
//                            XWPFParagraph para = wordCell.addParagraph();
//                            XWPFRun run = para.createRun();
//                            run.setText(cellDto.getText());
//
//                            if (scaleFactor < 0.6) {
//                                run.setFontSize(7);
//                            } else if (scaleFactor < 0.8) {
//                                run.setFontSize(8);
//                            } else {
//                                run.setFontSize(10);
//                            }
//
//                            if (i == 0 || i == 1) { run.setBold(true); }
//
//                            physicalWordCellIndex++;
//                        }
//                    }
//                }
//
//                // 2. DRAW THE PICTURES (If any exist)
//                List<PictureDto> pictures = dataDto.getPictures();
//                if (pictures != null && !pictures.isEmpty()) {
//                    for (int pIndex = 0; pIndex < pictures.size(); pIndex++) {
//                        PictureDto pic = pictures.get(pIndex);
//
//                        XWPFParagraph p = wordDoc.createParagraph();
//                        p.setAlignment(ParagraphAlignment.CENTER);
//                        XWPFRun r = p.createRun();
//
//                        try (ByteArrayInputStream is = new ByteArrayInputStream(pic.getPictureBytes())) {
//                            int widthEMU = Units.pixelToEMU((int) pic.getWidthPixels());
//                            int heightEMU = Units.pixelToEMU((int) pic.getHeightPixels());
//                            r.addPicture(is, pic.getPictureType(), "extracted_image_" + pIndex + "." + pic.getExtension(), widthEMU, heightEMU);
//                        }
//                    }
//                }
//
//                // ==========================================
//                // 3. DRAW THE CHARTS WITH EXACT COLORS
//                // ==========================================
//                List<ChartDataDto> charts = dataDto.getCharts();
//                if (charts != null && !charts.isEmpty()) {
//                    for (ChartDataDto chart : charts) {
//                        wordDoc.createParagraph(); // Add spacing before chart
//                        try {
//                            appendChartToWord(wordDoc, chart);
//                        } catch (Exception e) {
//                            System.err.println("Failed to draw colored chart: " + e.getMessage());
//                        }
//                    }
//                }
//
//                // Add space between structural blocks
//                if (t < tables.size() - 1) {
//                    wordDoc.createParagraph();
//                }
//            }
//
//            wordDoc.write(out);
//            return out.toByteArray();
//        }
//    }
//
//    // ==========================================
//    // DYNAMIC CHART & COLOR BUILDER HELPER
//    // ==========================================
//    private void appendChartToWord(XWPFDocument wordDoc, ChartDataDto chartDto) throws Exception {
//        // Set dimensions (5 inches wide, 3.5 inches tall)
//        int chartWidth = (int) (5.0 * Units.EMU_PER_INCH);
//        int chartHeight = (int) (3.5 * Units.EMU_PER_INCH);
//
//        XWPFChart wordChart = wordDoc.createChart(chartWidth, chartHeight);
//        wordChart.setTitleText(chartDto.getTitle());
//        wordChart.setTitleOverlay(false);
//
//        XDDFChartLegend legend = wordChart.getOrAddLegend();
//        legend.setPosition(LegendPosition.BOTTOM);
//
//        String[] categoryArray = chartDto.getCategories().toArray(new String[0]);
//        Double[] valueArray = chartDto.getValues().toArray(new Double[0]);
//
//        XDDFDataSource<String> categories = XDDFDataSourcesFactory.fromArray(categoryArray);
//        XDDFNumericalDataSource<Double> values = XDDFDataSourcesFactory.fromArray(valueArray);
//
//        // 1. Set Chart Type Dynamically (Pie vs Doughnut)
//        XDDFPieChartData chartData;
//        boolean isDoughnut = "DOUGHNUT".equals(chartDto.getChartType());
//
//        if (isDoughnut) {
//            chartData = (XDDFPieChartData) wordChart.createData(ChartTypes.DOUGHNUT, null, null);
//        } else {
//            chartData = (XDDFPieChartData) wordChart.createData(ChartTypes.PIE, null, null);
//        }
//
//        XDDFPieChartData.Series series = (XDDFPieChartData.Series) chartData.addSeries(categories, values);
//        series.setTitle(chartDto.getTitle(), null);
//
//        // PLOT FIRST: We must plot the chart so POI generates the underlying XML structure!
//        wordChart.plot(chartData);
//
//        // 2. Apply Exact Hex Colors using Low-Level XML (Bypassing XDDF limitations)
//        List<String> colors = chartDto.getHexColors();
//
//        if (colors != null && !colors.isEmpty()) {
//
//            // Reach into the raw XML to get the Pie/Doughnut series
//            CTPieSer ctSer;
//            if (isDoughnut) {
//                ctSer = wordChart.getCTChart().getPlotArea().getDoughnutChartArray(0).getSerArray(0);
//            } else {
//                ctSer = wordChart.getCTChart().getPlotArea().getPieChartArray(0).getSerArray(0);
//            }
//
//            // Loop through our extracted colors
//            for (int i = 0; i < colors.size(); i++) {
//                String hex = colors.get(i);
//
//                try {
//                    if (hex != null && hex.length() >= 6) {
//                        if (hex.length() > 6) {
//                            hex = hex.substring(hex.length() - 6);
//                        }
//
//                        byte[] rgb = new byte[]{
//                                (byte) Integer.parseInt(hex.substring(0, 2), 16),
//                                (byte) Integer.parseInt(hex.substring(2, 4), 16),
//                                (byte) Integer.parseInt(hex.substring(4, 6), 16)
//                        };
//
//                        // Create a Data Point (DPt) in the XML for this specific slice index
//                        CTDPt dPt = ctSer.addNewDPt();
//                        dPt.addNewIdx().setVal(i);
//
//                        // Inject the Solid Fill Color into the XML
//                        dPt.addNewSpPr().addNewSolidFill().addNewSrgbClr().setVal(rgb);
//                    }
//                } catch (Exception colorEx) {
//                    System.err.println("Could not parse hex color: " + hex + ". Skipping color for slice " + i);
//                }
//            }
//        }
//    }
//}


//package com.example.ExcelToWord.service;
//
//import com.example.ExcelToWord.dto.TableCellDto;
//import com.example.ExcelToWord.dto.TableDataDto;
//import com.example.ExcelToWord.dto.TableRowDto;
//import org.apache.poi.xwpf.usermodel.*;
//import org.openxmlformats.schemas.wordprocessingml.x2006.main.*;
//import org.springframework.stereotype.Service;
//
//import java.io.ByteArrayOutputStream;
//import java.io.IOException;
//import java.math.BigInteger;
//import java.util.ArrayList;
//import java.util.List;
//
//@Service
//public class WordWriterService {
//
//    public byte[] generateWordTables(List<TableDataDto> tables) throws IOException {
//        try (XWPFDocument wordDoc = new XWPFDocument();
//             ByteArrayOutputStream out = new ByteArrayOutputStream()) {
//
//            // ==========================================
//            // STEP 1: Configure A4 Landscape & Narrow Margins
//            // ==========================================
//            CTDocument1 document = wordDoc.getDocument();
//            CTBody body = document.getBody();
//            CTSectPr section = body.isSetSectPr() ? body.getSectPr() : body.addNewSectPr();
//
//            // Set A4 Landscape dimensions (16838 x 11906 Twips)
//            CTPageSz pageSize = section.isSetPgSz() ? section.getPgSz() : section.addNewPgSz();
//            pageSize.setOrient(STPageOrientation.LANDSCAPE);
//            pageSize.setW(BigInteger.valueOf(16838));
//            pageSize.setH(BigInteger.valueOf(11906));
//
//            // Set 0.5 Inch (720 Twips) margins on all sides
//            CTPageMar pageMar = section.isSetPgMar() ? section.getPgMar() : section.addNewPgMar();
//            pageMar.setLeft(BigInteger.valueOf(720));
//            pageMar.setRight(BigInteger.valueOf(720));
//            pageMar.setTop(BigInteger.valueOf(720));
//            pageMar.setBottom(BigInteger.valueOf(720));
//
//            // Calculate exact usable width: A4 Width (16838) - Left Mar (720) - Right Mar (720)
//            long MAX_USABLE_PAGE_WIDTH_TWIPS = 16838 - 720 - 720;
//
//            for (int t = 0; t < tables.size(); t++) {
//                TableDataDto dataDto = tables.get(t);
//                List<TableRowDto> rows = dataDto.getRows();
//                List<Long> originalWidths = dataDto.getMasterGridWidths();
//
//                int numRows = rows.size();
//                int maxCols = originalWidths.size();
//
//                if (numRows == 0 || maxCols == 0) continue;
//
//                // ==========================================
//                // STEP 2: The "Fit to Page" Scaling Algorithm
//                // ==========================================
//                long totalTableWidth = 0;
//                for (Long w : originalWidths) {
//                    totalTableWidth += w;
//                }
//
//                double scaleFactor = 1.0;
//                // If the table is wider than the page, calculate how much to shrink it
//                if (totalTableWidth > MAX_USABLE_PAGE_WIDTH_TWIPS) {
//                    scaleFactor = (double) MAX_USABLE_PAGE_WIDTH_TWIPS / totalTableWidth;
//                }
//
//                // Apply the scale factor to create a new, perfectly sized grid
//                List<Long> scaledGridWidths = new ArrayList<>();
//                for (Long originalWidth : originalWidths) {
//                    scaledGridWidths.add((long) (originalWidth * scaleFactor));
//                }
//
//                // ==========================================
//                // STEP 3: Draw the Scaled Table
//                // ==========================================
//                XWPFTable wordTable = wordDoc.createTable(numRows, maxCols);
//
//                CTTbl tbl = wordTable.getCTTbl();
//                CTTblGrid grid = tbl.getTblGrid();
//                if (grid == null) { grid = tbl.addNewTblGrid(); }
//                while (grid.sizeOfGridColArray() > 0) { grid.removeGridCol(0); }
//
//                // Inject our NEW dynamically scaled widths into the Master Grid
//                for (Long w : scaledGridWidths) {
//                    grid.addNewGridCol().setW(BigInteger.valueOf(w));
//                }
//
//                wordTable.getCTTbl().getTblPr().addNewTblLayout().setType(STTblLayoutType.FIXED);
//                wordTable.setCellMargins(0, 50, 0, 50); // Slightly smaller padding for tight fits
//
//                wordTable.setTopBorder(XWPFTable.XWPFBorderType.SINGLE, 4, 0, "000000");
//                wordTable.setBottomBorder(XWPFTable.XWPFBorderType.SINGLE, 4, 0, "000000");
//                wordTable.setLeftBorder(XWPFTable.XWPFBorderType.SINGLE, 4, 0, "000000");
//                wordTable.setRightBorder(XWPFTable.XWPFBorderType.SINGLE, 4, 0, "000000");
//                wordTable.setInsideHBorder(XWPFTable.XWPFBorderType.SINGLE, 4, 0, "000000");
//                wordTable.setInsideVBorder(XWPFTable.XWPFBorderType.SINGLE, 4, 0, "000000");
//
//                for (int i = 0; i < numRows; i++) {
//                    TableRowDto rowDto = rows.get(i);
//                    XWPFTableRow wordRow = wordTable.getRow(i);
//                    int physicalWordCellIndex = 0;
//
//                    for (TableCellDto cellDto : rowDto.getCells()) {
//                        if (physicalWordCellIndex >= wordRow.getTableCells().size()) break;
//
//                        XWPFTableCell wordCell = wordRow.getCell(physicalWordCellIndex);
//
//                        CTTcPr tcpr = wordCell.getCTTc().isSetTcPr() ? wordCell.getCTTc().getTcPr() : wordCell.getCTTc().addNewTcPr();
//                        CTTblWidth cellw = tcpr.isSetTcW() ? tcpr.getTcW() : tcpr.addNewTcW();
//                        cellw.setType(STTblWidth.DXA);
//
//                        // Scale individual cell widths so merged cells shrink proportionally too
//                        long scaledCellWidth = (long) (cellDto.getWidthInTwips() * scaleFactor);
//                        cellw.setW(BigInteger.valueOf(scaledCellWidth));
//
//                        if (cellDto.getColSpan() > 1) {
//                            tcpr.addNewGridSpan().setVal(BigInteger.valueOf(cellDto.getColSpan()));
//                            for (int k = 1; k < cellDto.getColSpan(); k++) {
//                                if (wordRow.getTableCells().size() > physicalWordCellIndex + 1) {
//                                    wordRow.removeCell(physicalWordCellIndex + 1);
//                                }
//                            }
//                        }
//
//                        if (!wordCell.getParagraphs().isEmpty()) {
//                            wordCell.removeParagraph(0);
//                        }
//                        XWPFParagraph para = wordCell.addParagraph();
//                        XWPFRun run = para.createRun();
//                        run.setText(cellDto.getText());
//
//                        // Dynamically reduce font size if we had to shrink the table heavily
//                        if (scaleFactor < 0.8) {
//                            run.setFontSize(8);
//                        } else {
//                            run.setFontSize(10);
//                        }
//
//                        if (i == 0 || i == 1) { run.setBold(true); }
//
//                        physicalWordCellIndex++;
//                    }
//                }
//
//                // Add space between tables
//                if (t < tables.size() - 1) {
//                    wordDoc.createParagraph();
//                }
//            }
//
//            wordDoc.write(out);
//            return out.toByteArray();
//        }
//    }
//}

//package com.example.ExcelToWord.service;
//
//import com.example.ExcelToWord.dto.TableCellDto;
//import com.example.ExcelToWord.dto.TableDataDto;
//import com.example.ExcelToWord.dto.TableRowDto;
//import org.apache.poi.xwpf.usermodel.*;
//import org.openxmlformats.schemas.wordprocessingml.x2006.main.*;
//import org.springframework.stereotype.Service;
//
//import java.io.ByteArrayOutputStream;
//import java.io.IOException;
//import java.math.BigInteger;
//import java.util.List;
//
//@Service
//public class WordWriterService {
//
//    // Now accepts a List of Tables
//    public byte[] generateWordTables(List<TableDataDto> tables) throws IOException {
//        try (XWPFDocument wordDoc = new XWPFDocument();
//             ByteArrayOutputStream out = new ByteArrayOutputStream()) {
//
//            for (int t = 0; t < tables.size(); t++) {
//                TableDataDto dataDto = tables.get(t);
//                List<TableRowDto> rows = dataDto.getRows();
//                List<Long> masterGridWidths = dataDto.getMasterGridWidths();
//
//                int numRows = rows.size();
//                int maxCols = masterGridWidths.size();
//
//                if (numRows == 0 || maxCols == 0) continue;
//
//                XWPFTable wordTable = wordDoc.createTable(numRows, maxCols);
//
//                CTTbl tbl = wordTable.getCTTbl();
//                CTTblGrid grid = tbl.getTblGrid();
//                if (grid == null) { grid = tbl.addNewTblGrid(); }
//                while (grid.sizeOfGridColArray() > 0) { grid.removeGridCol(0); }
//
//                for (Long w : masterGridWidths) {
//                    grid.addNewGridCol().setW(BigInteger.valueOf(w));
//                }
//
//                wordTable.getCTTbl().getTblPr().addNewTblLayout().setType(STTblLayoutType.FIXED);
//                wordTable.setCellMargins(0, 70, 0, 70);
//
//                wordTable.setTopBorder(XWPFTable.XWPFBorderType.SINGLE, 4, 0, "000000");
//                wordTable.setBottomBorder(XWPFTable.XWPFBorderType.SINGLE, 4, 0, "000000");
//                wordTable.setLeftBorder(XWPFTable.XWPFBorderType.SINGLE, 4, 0, "000000");
//                wordTable.setRightBorder(XWPFTable.XWPFBorderType.SINGLE, 4, 0, "000000");
//                wordTable.setInsideHBorder(XWPFTable.XWPFBorderType.SINGLE, 4, 0, "000000");
//                wordTable.setInsideVBorder(XWPFTable.XWPFBorderType.SINGLE, 4, 0, "000000");
//
//                for (int i = 0; i < numRows; i++) {
//                    TableRowDto rowDto = rows.get(i);
//                    XWPFTableRow wordRow = wordTable.getRow(i);
//                    int physicalWordCellIndex = 0;
//
//                    for (TableCellDto cellDto : rowDto.getCells()) {
//                        if (physicalWordCellIndex >= wordRow.getTableCells().size()) break;
//
//                        XWPFTableCell wordCell = wordRow.getCell(physicalWordCellIndex);
//
//                        CTTcPr tcpr = wordCell.getCTTc().isSetTcPr() ? wordCell.getCTTc().getTcPr() : wordCell.getCTTc().addNewTcPr();
//                        CTTblWidth cellw = tcpr.isSetTcW() ? tcpr.getTcW() : tcpr.addNewTcW();
//                        cellw.setType(STTblWidth.DXA);
//                        cellw.setW(BigInteger.valueOf(cellDto.getWidthInTwips()));
//
//                        if (cellDto.getColSpan() > 1) {
//                            tcpr.addNewGridSpan().setVal(BigInteger.valueOf(cellDto.getColSpan()));
//                            for (int k = 1; k < cellDto.getColSpan(); k++) {
//                                if (wordRow.getTableCells().size() > physicalWordCellIndex + 1) {
//                                    wordRow.removeCell(physicalWordCellIndex + 1);
//                                }
//                            }
//                        }
//
//                        if (!wordCell.getParagraphs().isEmpty()) {
//                            wordCell.removeParagraph(0);
//                        }
//                        XWPFParagraph para = wordCell.addParagraph();
//                        XWPFRun run = para.createRun();
//                        run.setText(cellDto.getText());
//
//                        if (i == 0 || i == 1) { run.setBold(true); }
//
//                        physicalWordCellIndex++;
//                    }
//                }
//
//                // ADDED: Create a blank paragraph (space) between tables
//                if (t < tables.size() - 1) {
//                    wordDoc.createParagraph();
//                }
//            }
//
//            wordDoc.write(out);
//            return out.toByteArray();
//        }
//    }
//}




//package com.example.ExcelToWord.service;
//
//import com.example.ExcelToWord.dto.TableCellDto;
//import com.example.ExcelToWord.dto.TableDataDto;
//import com.example.ExcelToWord.dto.TableRowDto;
//import org.apache.poi.xwpf.usermodel.*;
//import org.openxmlformats.schemas.wordprocessingml.x2006.main.*;
//import org.springframework.stereotype.Service;
//
//import java.io.ByteArrayOutputStream;
//import java.io.IOException;
//import java.math.BigInteger;
//import java.util.List;
//
//@Service
//public class WordWriterService {
//
//    public byte[] generateWordTable(TableDataDto dataDto) throws IOException {
//        try (XWPFDocument wordDoc = new XWPFDocument();
//             ByteArrayOutputStream out = new ByteArrayOutputStream()) {
//
//            List<TableRowDto> rows = dataDto.getRows();
//            List<Long> masterGridWidths = dataDto.getMasterGridWidths();
//
//            int numRows = rows.size();
//            int maxCols = masterGridWidths.size();
//
//            if (numRows == 0 || maxCols == 0) {
//                wordDoc.write(out);
//                return out.toByteArray();
//            }
//
//            XWPFTable wordTable = wordDoc.createTable(numRows, maxCols);
//
//            // ==========================================
//            // FIX: Inject Master Grid Widths into XML
//            // ==========================================
//            CTTbl tbl = wordTable.getCTTbl();
//            CTTblGrid grid = tbl.getTblGrid();
//            if (grid == null) {
//                grid = tbl.addNewTblGrid();
//            }
//// Clear any default dummy columns Word generated
//            while (grid.sizeOfGridColArray() > 0) {
//                grid.removeGridCol(0);
//            }
//
//            for (Long w : masterGridWidths) {
//                grid.addNewGridCol().setW(BigInteger.valueOf(w));
//            }
//
//            wordTable.getCTTbl().getTblPr().addNewTblLayout().setType(STTblLayoutType.FIXED);
//            wordTable.setCellMargins(0, 70, 0, 70);
//
//            // Apply Borders
//            wordTable.setTopBorder(XWPFTable.XWPFBorderType.SINGLE, 4, 0, "000000");
//            wordTable.setBottomBorder(XWPFTable.XWPFBorderType.SINGLE, 4, 0, "000000");
//            wordTable.setLeftBorder(XWPFTable.XWPFBorderType.SINGLE, 4, 0, "000000");
//            wordTable.setRightBorder(XWPFTable.XWPFBorderType.SINGLE, 4, 0, "000000");
//            wordTable.setInsideHBorder(XWPFTable.XWPFBorderType.SINGLE, 4, 0, "000000");
//            wordTable.setInsideVBorder(XWPFTable.XWPFBorderType.SINGLE, 4, 0, "000000");
//
//            // 2. Map DTO data to Word Table
//            for (int i = 0; i < numRows; i++) {
//                TableRowDto rowDto = rows.get(i);
//                XWPFTableRow wordRow = wordTable.getRow(i);
//
//                int physicalWordCellIndex = 0;
//
//                for (TableCellDto cellDto : rowDto.getCells()) {
//                    // SAFETY CHECK: Prevent index out of bounds if merges go wrong
//                    if (physicalWordCellIndex >= wordRow.getTableCells().size()) break;
//
//                    XWPFTableCell wordCell = wordRow.getCell(physicalWordCellIndex);
//
//                    CTTcPr tcpr = wordCell.getCTTc().isSetTcPr() ? wordCell.getCTTc().getTcPr() : wordCell.getCTTc().addNewTcPr();
//                    CTTblWidth cellw = tcpr.isSetTcW() ? tcpr.getTcW() : tcpr.addNewTcW();
//                    cellw.setType(STTblWidth.DXA);
//                    cellw.setW(BigInteger.valueOf(cellDto.getWidthInTwips()));
//
//                    // Apply Merged Cells (GridSpan)
//                    if (cellDto.getColSpan() > 1) {
//                        tcpr.addNewGridSpan().setVal(BigInteger.valueOf(cellDto.getColSpan()));
//
//                        for (int k = 1; k < cellDto.getColSpan(); k++) {
//                            if (wordRow.getTableCells().size() > physicalWordCellIndex + 1) {
//                                wordRow.removeCell(physicalWordCellIndex + 1);
//                            }
//                        }
//                    }
//
//                    if (!wordCell.getParagraphs().isEmpty()) {
//                        wordCell.removeParagraph(0);
//                    }
//                    XWPFParagraph para = wordCell.addParagraph();
//                    XWPFRun run = para.createRun();
//                    run.setText(cellDto.getText());
//
//                    if (i == 0 || i == 1) { run.setBold(true); }
//
//                    physicalWordCellIndex++;
//                }
//            }
//
//            wordDoc.write(out);
//            return out.toByteArray();
//        }
//    }
//}