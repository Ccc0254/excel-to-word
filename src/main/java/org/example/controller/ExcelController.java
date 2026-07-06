package org.example.controller;

import org.example.service.ExcelToWordService;
import org.example.service.LineReportService;
import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.core.io.InputStreamResource;
import org.springframework.http.HttpHeaders;
import org.springframework.http.MediaType;
import org.springframework.http.ResponseEntity;
import org.springframework.stereotype.Controller;
import org.springframework.web.bind.annotation.*;
import org.springframework.web.multipart.MultipartFile;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;

@Controller
public class ExcelController {

    @Autowired
    private ExcelToWordService excelToWordService;

    @Autowired
    private LineReportService lineReportService;

    @GetMapping("/")
    public String index() {
        return "redirect:/index.html";
    }

    // 主变负荷报表转换
    @PostMapping("/convert")
    @ResponseBody
    public ResponseEntity<InputStreamResource> convert(
            @RequestParam("file") MultipartFile file) throws Exception {

        ByteArrayOutputStream out = excelToWordService.convert(file.getInputStream());

        String originalName = file.getOriginalFilename();
        String downloadName = (originalName != null ? originalName.replaceFirst("\\.(xls|xlsx)$", "") : "主变负荷报表") + ".docx";

        byte[] bytes = out.toByteArray();
        ByteArrayInputStream in = new ByteArrayInputStream(bytes);

        HttpHeaders headers = new HttpHeaders();
        headers.add(HttpHeaders.CONTENT_DISPOSITION, "attachment; filename=" + downloadName);

        return ResponseEntity.ok()
                .headers(headers)
                .contentLength(bytes.length)
                .contentType(MediaType.APPLICATION_OCTET_STREAM)
                .body(new InputStreamResource(in));
    }

    // 线路负荷报表转换
    @PostMapping("/convert/line")
    @ResponseBody
    public ResponseEntity<InputStreamResource> convertLine(
            @RequestParam("file") MultipartFile file) throws Exception {

        ByteArrayOutputStream out = lineReportService.convert(file.getInputStream());

        String originalName = file.getOriginalFilename();
        String downloadName = (originalName != null ? originalName.replaceFirst("\\.(xls|xlsx)$", "") : "线路负荷报表") + ".docx";

        byte[] bytes = out.toByteArray();
        ByteArrayInputStream in = new ByteArrayInputStream(bytes);

        HttpHeaders headers = new HttpHeaders();
        headers.add(HttpHeaders.CONTENT_DISPOSITION, "attachment; filename=" + downloadName);

        return ResponseEntity.ok()
                .headers(headers)
                .contentLength(bytes.length)
                .contentType(MediaType.APPLICATION_OCTET_STREAM)
                .body(new InputStreamResource(in));
    }
}
