package com.example.ExcelToWord.controller;

import com.example.ExcelToWord.dto.TableDataDto;
import com.example.ExcelToWord.service.ExcelReaderService;
import com.example.ExcelToWord.service.WordWriterService;
import org.springframework.http.ContentDisposition;
import org.springframework.http.HttpHeaders;
import org.springframework.http.HttpStatus;
import org.springframework.http.MediaType;
import org.springframework.http.ResponseEntity;
import org.springframework.web.bind.annotation.*;
import org.springframework.web.multipart.MultipartFile;

import java.util.List;

@RestController
@RequestMapping("/api/v1/documents")
public class DocumentController {

    private final ExcelReaderService excelReader;
    private final WordWriterService wordWriter;

    public DocumentController(ExcelReaderService excelReader, WordWriterService wordWriter) {
        this.excelReader = excelReader;
        this.wordWriter = wordWriter;
    }

    @PostMapping(value = "/convert-dashboard", consumes = MediaType.MULTIPART_FORM_DATA_VALUE)
    public ResponseEntity<?> convertDashboardToWord(
            @RequestParam("file") MultipartFile file,
            @RequestParam(value = "startRow", defaultValue = "74") int startRow,
            @RequestParam(value = "endRow", defaultValue = "153") int endRow) {

        if (file.isEmpty()) {
            return ResponseEntity.badRequest().body("File is empty");
        }

        try {
            // Returns a List of tables now
            List<TableDataDto> allTables = excelReader.extractData(file.getInputStream(), startRow, endRow);

            // Pass the list to the writer
            byte[] wordDocumentBytes = wordWriter.generateWordTables(allTables);

            ContentDisposition contentDisposition = ContentDisposition.attachment()
                    .filename("Converted_Dashboard.docx")
                    .build();

            return ResponseEntity.ok()
                    .header(HttpHeaders.CONTENT_DISPOSITION, contentDisposition.toString())
                    .contentType(MediaType.valueOf("application/vnd.openxmlformats-officedocument.wordprocessingml.document"))
                    .body(wordDocumentBytes);

        } catch (Exception e) {
            e.printStackTrace();
            return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR)
                    .contentType(MediaType.TEXT_PLAIN)
                    .body(("Server crashed during conversion: " + e.getMessage()).getBytes());
        }
    }
}

























//package com.example.ExcelToWord.controller;
//
//import com.example.ExcelToWord.dto.TableDataDto;
//import com.example.ExcelToWord.service.ExcelReaderService;
//import com.example.ExcelToWord.service.WordWriterService;
//import org.springframework.http.HttpHeaders;
//import org.springframework.http.HttpStatus;
//import org.springframework.http.MediaType;
//import org.springframework.http.ResponseEntity;
//import org.springframework.web.bind.annotation.*;
//import org.springframework.web.multipart.MultipartFile;
//
//@RestController
//@RequestMapping("/api/v1/documents")
//public class DocumentController {
//
//    private final ExcelReaderService excelReader;
//    private final WordWriterService wordWriter;
//
//    public DocumentController(ExcelReaderService excelReader, WordWriterService wordWriter) {
//        this.excelReader = excelReader;
//        this.wordWriter = wordWriter;
//    }
//
//    @PostMapping(value = "/convert-dashboard", consumes = MediaType.MULTIPART_FORM_DATA_VALUE)
//    public ResponseEntity<?> convertDashboardToWord(@RequestParam("file") MultipartFile file) {
//        if (file.isEmpty()) {
//            return ResponseEntity.badRequest().body("File is empty");
//        }
//
//        try {
//            TableDataDto dashboardData = excelReader.extractData(file.getInputStream());
//            byte[] wordDocumentBytes = wordWriter.generateWordTable(dashboardData);
//
//            return ResponseEntity.ok()
//                    .header(HttpHeaders.CONTENT_DISPOSITION, "attachment; filename=Converted_Dashboard.docx")
//                    .contentType(MediaType.valueOf("application/vnd.openxmlformats-officedocument.wordprocessingml.document"))
//                    .body(wordDocumentBytes);
//
//        } catch (Exception e) {
//            e.printStackTrace();
//            // This ensures you see the EXACT error in Postman instead of a blank screen
//            return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR)
//                    .contentType(MediaType.TEXT_PLAIN)
//                    .body(("Server crashed during conversion: " + e.getMessage()).getBytes());
//        }
//    }
//}