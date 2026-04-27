package com.example.ExcelToWord.dto;

public class TableCellDto {
    private String text; // Text of the cell
    private int colSpan; //how many columns it spans (for merged cells)
    private long widthInTwips; //exact width (Word uses Twips)

    public TableCellDto(String text, int colSpan, long widthInTwips) {
        this.text = text;
        this.colSpan = colSpan;
        this.widthInTwips = widthInTwips;
    }

    public String getText() { return text; }
    public int getColSpan() { return colSpan; }
    public long getWidthInTwips() { return widthInTwips; }
}