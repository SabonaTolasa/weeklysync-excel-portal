package com.weeklysync.portal;

import org.springframework.http.HttpStatus;
import org.springframework.http.MediaType;
import org.springframework.http.ResponseEntity;
import org.springframework.web.bind.annotation.*;
import org.springframework.web.multipart.MultipartFile;

import java.time.Instant;
import java.util.Map;
import java.util.concurrent.atomic.AtomicReference;

@RestController
@CrossOrigin(origins = "*")
public class ReportController {

    private final ExcelParserService excelParserService;
    private final AtomicReference<SheetPayload> latestWorkbook = new AtomicReference<>();

    public ReportController(ExcelParserService excelParserService) {
        this.excelParserService = excelParserService;
    }

    @GetMapping("/")
    public Map<String, String> health() {
        return Map.of(
            "service", "WeeklySync Portal API",
            "status", "UP",
            "portal", "https://cbs-portal.onrender.com"
        );
    }

    @GetMapping("/api/reports/latest")
    public ResponseEntity<SheetPayload> getLatestReport() {
        SheetPayload current = latestWorkbook.get();
        if (current == null || current.getSheets() == null || current.getSheets().isEmpty()) {
            return ResponseEntity.noContent().build();
        }
        return ResponseEntity.ok(current);
    }

    @PostMapping("/api/reports")
    public ResponseEntity<SheetPayload> publishReport(
            @RequestBody SheetPayload payload,
            @RequestHeader(value = "X-User-Role", defaultValue = "Admin") String role,
            @RequestHeader(value = "X-User-Name", defaultValue = "Admin") String userName) {

        if (!"Admin".equalsIgnoreCase(role)) {
            return ResponseEntity.status(HttpStatus.FORBIDDEN).build();
        }

        payload.setUpdatedBy(userName);
        payload.setUpdatedAt(Instant.now().toString());
        latestWorkbook.set(payload);
        return ResponseEntity.ok(payload);
    }

    @PostMapping(value = "/api/reports/upload", consumes = MediaType.MULTIPART_FORM_DATA_VALUE)
    public ResponseEntity<SheetPayload> uploadExcel(
            @RequestParam("file") MultipartFile file,
            @RequestHeader(value = "X-User-Role", defaultValue = "Admin") String role,
            @RequestHeader(value = "X-User-Name", defaultValue = "Admin") String userName) throws Exception {

        if (!"Admin".equalsIgnoreCase(role)) {
            return ResponseEntity.status(HttpStatus.FORBIDDEN).build();
        }

        SheetPayload parsed = excelParserService.parseWorkbook(file);
        parsed.setUpdatedBy(userName);
        parsed.setUpdatedAt(Instant.now().toString());
        latestWorkbook.set(parsed);
        return ResponseEntity.ok(parsed);
    }
}
