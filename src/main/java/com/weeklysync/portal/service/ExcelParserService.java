package com.weeklysync.portal.service;

import com.weeklysync.portal.model.SheetRow;
import com.weeklysync.portal.model.SheetRows;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.springframework.stereotype.Service;
import org.springframework.web.multipart.MultipartFile;

import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.util.*;

@Service
public class ExcelParserService {

    public Map<String, SheetRows> parseWorkbook(MultipartFile file) throws IOException {
        Map<String, SheetRows> result = new LinkedHashMap<>();

        try (InputStream is = file.getInputStream(); Workbook workbook = WorkbookFactory.create(is)) {
            DataFormatter formatter = new DataFormatter();

            for (int s = 0; s < workbook.getNumberOfSheets(); s++) {
                Sheet sheet = workbook.getSheetAt(s);
                Iterator<Row> rowIterator = sheet.iterator();
                if (!rowIterator.hasNext()) continue;

                Row headerRow = rowIterator.next();
                List<String> headers = new ArrayList<>();
                for (Cell cell : headerRow) {
                    headers.add(formatter.formatCellValue(cell).trim());
                }

                SheetRows rowsList = new SheetRows();
                while (rowIterator.hasNext()) {
                    Row dataRow = rowIterator.next();
                    SheetRow rowMap = new SheetRow();
                    for (int c = 0; c < headers.size(); c++) {
                        Cell cell = dataRow.getCell(c, Row.MissingCellPolicy.CREATE_NULL_AS_BLANK);
                        rowMap.put(headers.get(c), extractTypedValue(cell, formatter));
                    }
                    rowsList.add(rowMap);
                }
                result.put(sheet.getSheetName(), rowsList);
            }
        }
        return result;
    }

    public byte[] buildWorkbookBytes(Map<String, SheetRows> sheets) throws IOException {
        try (Workbook workbook = new XSSFWorkbook(); ByteArrayOutputStream out = new ByteArrayOutputStream()) {
            for (Map.Entry<String, SheetRows> entry : sheets.entrySet()) {
                Sheet sheet = workbook.createSheet(entry.getKey());
                SheetRows rows = entry.getValue();
                if (rows == null || rows.isEmpty()) continue;

                List<String> headers = new ArrayList<>(rows.get(0).keySet());
                Row headerRow = sheet.createRow(0);
                for (int i = 0; i < headers.size(); i++) {
                    headerRow.createCell(i).setCellValue(headers.get(i));
                }

                for (int r = 0; r < rows.size(); r++) {
                    Row row = sheet.createRow(r + 1);
                    SheetRow rowData = rows.get(r);
                    for (int c = 0; c < headers.size(); c++) {
                        Object val = rowData.get(headers.get(c));
                        Cell cell = row.createCell(c);
                        if (val instanceof Number num) {
                            cell.setCellValue(num.doubleValue());
                        } else {
                            cell.setCellValue(val != null ? val.toString() : "");
                        }
                    }
                }
            }
            workbook.write(out);
            return out.toByteArray();
        }
    }

    private Object extractTypedValue(Cell cell, DataFormatter formatter) {
        if (cell.getCellType() == CellType.NUMERIC && !DateUtil.isCellDateFormatted(cell)) {
            return cell.getNumericCellValue();
        }
        return formatter.formatCellValue(cell);
    }
}