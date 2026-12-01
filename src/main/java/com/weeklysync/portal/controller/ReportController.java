package com.weeklysync.portal.controller;

import com.weeklysync.portal.model.SheetPayload;
import com.weeklysync.portal.model.SheetRows;
import com.weeklysync.portal.service.ExcelParserService;
import com.weeklysync.portal.service.MppParserService;
import org.springframework.http.HttpHeaders;
import org.springframework.http.MediaType;
import org.springframework.http.ResponseEntity;
import org.springframework.web.bind.annotation.*;
import org.springframework.web.multipart.MultipartFile;

import java.io.IOException;
import java.time.Instant;
import java.util.LinkedHashMap;
import java.util.Map;
import java.util.concurrent.atomic.AtomicReference;

@RestController
@CrossOrigin(
    origins = "*",
    allowedHeaders = "*",
    methods = {RequestMethod.GET, RequestMethod.POST, RequestMethod.PUT, RequestMethod.DELETE, RequestMethod.OPTIONS}
)
public class ReportController {

    private final ExcelParserService parserService;
    private final MppParserService mppParserService;
    private final AtomicReference<SheetPayload> latestReport = new AtomicReference<>();

    public ReportController(ExcelParserService parserService, MppParserService mppParserService) {
        this.parserService = parserService;
        this.mppParserService = mppParserService;
    }

    private boolean canEdit(String role) {
        return "Admin".equalsIgnoreCase(role)
                || "Developer".equalsIgnoreCase(role)
                || "Manager".equalsIgnoreCase(role);
    }

    @RequestMapping(value = "/api/reports/**", method = RequestMethod.OPTIONS)
    public ResponseEntity<Void> handlePreflight() {
        return ResponseEntity.ok().build();
    }

    @GetMapping("/")
    public Map<String, String> health() {
        return Map.of(
            "service", "WeeklySync Portal API",
            "status", "UP",
            "portal", "https://cbs-portal.onrender.com"
        );
    }

    @PostMapping("/api/reports")
    public ResponseEntity<SheetPayload> publishReport(
            @RequestBody SheetPayload incoming,
            @RequestHeader(value = "X-User-Role", defaultValue = "Team Member") String role,
            @RequestHeader(value = "X-User-Name", defaultValue = "Unknown") String userName) {

        if (!canEdit(role)) {
            return ResponseEntity.status(403).build();
        }

        SheetPayload payload = new SheetPayload(userName, Instant.now(), incoming.sheets());
        latestReport.set(payload);
        return ResponseEntity.ok(payload);
    }

    @PostMapping(value = "/api/reports/upload", consumes = MediaType.MULTIPART_FORM_DATA_VALUE)
    public ResponseEntity<SheetPayload> uploadExcel(
            @RequestParam("file") MultipartFile file,
            @RequestHeader(value = "X-User-Role", defaultValue = "Team Member") String role,
            @RequestHeader(value = "X-User-Name", defaultValue = "Unknown") String userName) throws IOException {

        if (!canEdit(role)) {
            return ResponseEntity.status(403).build();
        }

        Map<String, SheetRows> parsedSheets = parserService.parseWorkbook(file);
        Map<String, SheetRows> merged = new LinkedHashMap<>();
        SheetPayload existing = latestReport.get();
        if (existing != null && existing.sheets() != null) {
            merged.putAll(existing.sheets());
        }
        merged.putAll(parsedSheets);

        SheetPayload payload = new SheetPayload(userName, Instant.now(), merged);
        latestReport.set(payload);
        return ResponseEntity.ok(payload);
    }

    @PostMapping(value = "/api/reports/upload-mpp", consumes = MediaType.MULTIPART_FORM_DATA_VALUE)
    public ResponseEntity<SheetPayload> uploadMpp(
            @RequestParam("file") MultipartFile file,
            @RequestHeader(value = "X-User-Role", defaultValue = "Team Member") String role,
            @RequestHeader(value = "X-User-Name", defaultValue = "Unknown") String userName) throws Exception {

        if (!canEdit(role)) {
            return ResponseEntity.status(403).build();
        }

        Map<String, SheetRows> mppSheetMap = mppParserService.parseMppFile(file);
        Map<String, SheetRows> merged = new LinkedHashMap<>();
        SheetPayload existing = latestReport.get();
        if (existing != null && existing.sheets() != null) {
            merged.putAll(existing.sheets());
        }
        merged.putAll(mppSheetMap);

        SheetPayload payload = new SheetPayload(userName, Instant.now(), merged);
        latestReport.set(payload);
        return ResponseEntity.ok(payload);
    }

    @GetMapping("/api/reports/latest")
    public ResponseEntity<SheetPayload> getLatestReport() {
        SheetPayload current = latestReport.get();
        return current != null ? ResponseEntity.ok(current) : ResponseEntity.noContent().build();
    }

    @PostMapping("/api/reports/export")
    public ResponseEntity<byte[]> exportExcel(
            @RequestBody Map<String, SheetRows> sheets) throws IOException {

        byte[] xlsxBytes = parserService.buildWorkbookBytes(sheets);
        return ResponseEntity.ok()
                .header(HttpHeaders.CONTENT_DISPOSITION, "attachment; filename=WeeklySync_Export.xlsx")
                .contentType(MediaType.APPLICATION_OCTET_STREAM)
                .body(xlsxBytes);
    }
}
