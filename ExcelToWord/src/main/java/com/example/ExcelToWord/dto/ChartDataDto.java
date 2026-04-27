package com.example.ExcelToWord.dto;

import java.util.List;

public class ChartDataDto {
    private String title;
    private String chartType; // "PIE" or "DOUGHNUT"
    private List<String> categories;
    private List<Double> values;
    private List<String> hexColors; // Stores extracted RGB colors like "FF5733"

    public ChartDataDto(String title, String chartType, List<String> categories, List<Double> values, List<String> hexColors) {
        this.title = title;
        this.chartType = chartType;
        this.categories = categories;
        this.values = values;
        this.hexColors = hexColors;
    }

    public String getTitle() { return title; }
    public String getChartType() { return chartType; }
    public List<String> getCategories() { return categories; }
    public List<Double> getValues() { return values; }
    public List<String> getHexColors() { return hexColors; }
}