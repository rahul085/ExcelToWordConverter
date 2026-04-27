package com.example.ExcelToWord.dto;

public class PictureDto {
    private byte[] pictureBytes;
    private int pictureType;
    private String extension;
    private double widthPixels;  // NEW
    private double heightPixels; // NEW

    public PictureDto(byte[] pictureBytes, int pictureType, String extension, double widthPixels, double heightPixels) {
        this.pictureBytes = pictureBytes;
        this.pictureType = pictureType;
        this.extension = extension;
        this.widthPixels = widthPixels;
        this.heightPixels = heightPixels;
    }

    public byte[] getPictureBytes() { return pictureBytes; }
    public int getPictureType() { return pictureType; }
    public String getExtension() { return extension; }
    public double getWidthPixels() { return widthPixels; }
    public double getHeightPixels() { return heightPixels; }
}