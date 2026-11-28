package com.weeklysync.portal.controller;

import com.weeklysync.portal.model.SheetPayload;
import com.weeklysync.portal.model.SheetRows;
import com.weeklysync.portal.service.ExcelParserService;
import org.springframework.http.HttpHeaders;
import org.springframework.http.MediaType;
import org.springframework.http.ResponseEntity;
import org.springframework.web.bind.annotation.*;
import org.springframework.web.multipart.MultipartFile;

import java.io.IOException;
import java.time.Instant;
import java.util.Map;
import java.util.concurrent.atomic.AtomicReference;

@RestController
@RequestMapping("/api/reports")
@CrossOrigin(origins = "*")
public class ReportController {

    private final ExcelParserService parserService;
    private final AtomicReference<SheetPayload> latestReport = new AtomicReference<>();

    public ReportController(ExcelParserService parserService) {
        this.parserService = parserService;
    }

    @PostMapping(value = "/upload", consumes = MediaType.MULTIPART_FORM_DATA_VALUE)
    public ResponseEntity<SheetPayload> uploadExcel(
            @RequestParam("file") MultipartFile file,
            @RequestHeader(value = "X-User-Role", defaultValue = "Team Member") String role,
            @RequestHeader(value = "X-User-Name", defaultValue = "Unknown") String userName) throws IOException {

        if (!"Admin".equalsIgnoreCase(role)) {
            return ResponseEntity.status(403).build();
        }

        Map<String, SheetRows> parsedSheets = parserService.parseWorkbook(file);
        SheetPayload payload = new SheetPayload(userName, Instant.now(), parsedSheets);
        latestReport.set(payload);
        return ResponseEntity.ok(payload);
    }

    @GetMapping("/latest")
    public ResponseEntity<SheetPayload> getLatestReport() {
        SheetPayload current = latestReport.get();
        return current != null ? ResponseEntity.ok(current) : ResponseEntity.noContent().build();
    }

    @PostMapping("/export")
    public ResponseEntity<byte[]> exportExcel(
            @RequestBody Map<String, SheetRows> sheets) throws IOException {

        byte[] xlsxBytes = parserService.buildWorkbookBytes(sheets);
        return ResponseEntity.ok()
                .header(HttpHeaders.CONTENT_DISPOSITION, "attachment; filename=WeeklySync_Export.xlsx")
                .contentType(MediaType.APPLICATION_OCTET_STREAM)
                .body(xlsxBytes);
    }
}
