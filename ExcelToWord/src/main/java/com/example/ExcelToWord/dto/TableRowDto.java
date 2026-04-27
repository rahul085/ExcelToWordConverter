package com.example.ExcelToWord.dto;
import java.util.List;
public class TableRowDto {
    private List<TableCellDto> cells; // Represents a row in table

    public TableRowDto(List<TableCellDto> cells) {
        this.cells = cells;
    }

    public List<TableCellDto> getCells() { return cells; }
}
