export async function parseExcelFile(file) {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: "array" });

  const sheets = {};
  workbook.SheetNames.forEach((sheetName) => {
    const worksheet = workbook.Sheets[sheetName];
    const rows = XLSX.utils.sheet_to_json(worksheet, { defval: "" });
    sheets[sheetName] = rows.length > 0 ? rows : [{ Column1: "", Column2: "" }];
  });

  return sheets;
}

export function exportWorkbookToXlsx(sheetsMap, filename = "WeeklySync_Report.xlsx") {
  const workbook = XLSX.utils.book_new();

  Object.entries(sheetsMap).forEach(([sheetName, rows]) => {
    const safeRows = rows.length > 0 ? rows : [{}];
    const worksheet = XLSX.utils.json_to_sheet(safeRows);
    const sanitizedName = sheetName.slice(0, 31);
    XLSX.utils.book_append_sheet(workbook, worksheet, sanitizedName);
  });

  XLSX.writeFile(workbook, filename);
}

export function getDefaultStarterWorkbook() {
  return {
    "Integration Metrics": [
      { Channel: "CBE SuperApp", Endpoint: "FundsTransfer", "Peak TPS": 420, "Success Rate (%)": 99.94, Status: "Onboarded" },
      { Channel: "CBE Birr", Endpoint: "MerchantPay", "Peak TPS": 315, "Success Rate (%)": 99.89, Status: "Onboarded" },
      { Channel: "CBE Next", Endpoint: "AccountInquiry", "Peak TPS": 280, "Success Rate (%)": 99.97, Status: "In Review" }
    ],
    "Upgrade Readiness": [
      { Component: "TAFJ Runtime", Target: "R26 / JDK 21", Owner: "Core Integration", Status: "Completed" },
      { Component: "WildFly App Server", Target: "31.0.1.Final", Owner: "Middleware", Status: "Verified" },
      { Component: "SQL Server DB", Target: "MBR26 / TAFJR26", Owner: "DBA Team", Status: "Backed Up" }
    ]
  };
}