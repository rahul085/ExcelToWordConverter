package com.example.ExcelToWord.dto;

import java.util.List;

public class TableDataDto {
    private List<TableRowDto> rows; // all row data
    private List<PictureDto> pictures;// Holds the extracted images
    public List<ChartDataDto> charts;
    private List<Long> masterGridWidths; // Holds the exact Twip width for every active column

    public TableDataDto(List<TableRowDto> rows, List<PictureDto> pictures, List<ChartDataDto> charts, List<Long> masterGridWidths) {
        this.rows = rows;
        this.pictures = pictures;
        this.charts=charts;
        this.masterGridWidths = masterGridWidths;
    }

    public List<TableRowDto> getRows() { return rows; }
    public List<PictureDto> getPictures() { return pictures; }
    public List<ChartDataDto> getCharts() { return charts; }
    public List<Long> getMasterGridWidths() { return masterGridWidths; }
}