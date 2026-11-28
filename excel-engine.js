export function getDefaultStarterWorkbook() {
  return {
    "Program Plan": [
      { "Task Name": "1 CBE Implementation Program Plan", "Duration": "475 days", "Start": "Fri 10/16/26", "Finish": "Thu 8/10/28", "% Compl": "4%", "%Plan complete": "5.3%" },
      { "Task Name": "1.1 Transact Upgrade Plan R17 & R16 TAFC- R24 TAFJ", "Duration": "342 days", "Start": "Fri 10/16/26", "Finish": "Mon 2/7/28", "% Compl": "6%", "%Plan complete": "7.3%" },
      { "Task Name": "1.1.1 Transact Main", "Duration": "342 days", "Start": "Fri 10/16/26", "Finish": "Mon 2/7/28", "% Compl": "3%", "%Plan complete": "7.3%" },
      { "Task Name": "1.1.1.1 Project Initiation", "Duration": "5 days", "Start": "Fri 10/16/26", "Finish": "Thu 10/22/26", "% Compl": "100%", "%Plan complete": "100%" },
      { "Task Name": "1.1.1.2 Familiarization Training", "Duration": "12 days", "Start": "Fri 10/23/26", "Finish": "Mon 11/9/26", "% Compl": "100%", "%Plan complete": "100%" },
      { "Task Name": "1.1.1.3 Test Design", "Duration": "10 days", "Start": "Fri 10/23/26", "Finish": "Thu 11/5/26", "% Compl": "100%", "%Plan complete": "100%" },
      { "Task Name": "1.1.1.4 Environment Preparation", "Duration": "10 days", "Start": "Fri 10/23/26", "Finish": "Thu 11/5/26", "% Compl": "15%", "%Plan complete": "100%" },
      { "Task Name": "1.1.1.5 Technical Upgrade from T24 version R17 to R26 (Iteration 1)", "Duration": "45 days", "Start": "Fri 11/6/26", "Finish": "Thu 1/7/27", "% Compl": "0%", "%Plan complete": "22.2%" },
      { "Task Name": "1.1.1.6 Technical Upgrade from T24 version R17 to R26 (Iteration 2)", "Duration": "45 days", "Start": "Fri 1/8/27", "Finish": "Thu 3/11/27", "% Compl": "0%", "%Plan complete": "0%" },
      { "Task Name": "1.1.1.7 Technical Upgrade from T24 version R17 to R26 (Iteration 3)", "Duration": "20 days", "Start": "Fri 3/12/27", "Finish": "Thu 4/8/27", "% Compl": "0%", "%Plan complete": "0%" },
      { "Task Name": "1.1.1.8 Resolution of Upgrade Identified Issues", "Duration": "20 days", "Start": "Fri 4/9/27", "Finish": "Thu 5/6/27", "% Compl": "0%", "%Plan complete": "0%" },
      { "Task Name": "1.1.1.9 Channels & interface Integration & Adaptation", "Duration": "45 days", "Start": "Fri 5/7/27", "Finish": "Thu 7/8/27", "% Compl": "0%", "%Plan complete": "0%" },
      { "Task Name": "1.1.1.10 Developer Testing & QA", "Duration": "10 days", "Start": "Fri 3/12/27", "Finish": "Thu 3/25/27", "% Compl": "0%", "%Plan complete": "0%" },
      { "Task Name": "1.1.1.11 SIT (3 Cycles)", "Duration": "45 days", "Start": "Fri 7/9/27", "Finish": "Thu 9/9/27", "% Compl": "0%", "%Plan complete": "0%" },
      { "Task Name": "1.1.1.12 UAT (3 Cycles)", "Duration": "45 days", "Start": "Fri 9/10/27", "Finish": "Thu 11/11/27", "% Compl": "0%", "%Plan complete": "0%" },
      { "Task Name": "1.1.1.13 Training (Train-the-Trainer)", "Duration": "5 days", "Start": "Fri 11/12/27", "Finish": "Thu 11/18/27", "% Compl": "0%", "%Plan complete": "0%" },
      { "Task Name": "1.1.1.14 End User Training", "Duration": "5 days", "Start": "Fri 11/19/27", "Finish": "Thu 11/25/27", "% Compl": "0%", "%Plan complete": "0%" },
      { "Task Name": "1.1.1.15 Dress Rehearsals", "Duration": "35 days", "Start": "Fri 11/26/27", "Finish": "Thu 1/13/28", "% Compl": "0%", "%Plan complete": "0%" },
      { "Task Name": "1.1.1.16 Performance Tuning", "Duration": "10 days", "Start": "Fri 12/17/27", "Finish": "Thu 12/30/27", "% Compl": "0%", "%Plan complete": "0%" },
      { "Task Name": "1.1.1.17 Go-Live", "Duration": "7 days", "Start": "Fri 12/31/27", "Finish": "Mon 1/10/28", "% Compl": "0%", "%Plan complete": "0%" }
    ]
  };
}

export async function parseExcelFile(file) {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: "array", raw: false });
  const parsedSheets = {};

  workbook.SheetNames.forEach((sheetName) => {
    const worksheet = workbook.Sheets[sheetName];
    // raw: false preserves formatted percentage strings ("5.3%") and MS Project dates ("Fri 10/16/26")
    const rows = XLSX.utils.sheet_to_json(worksheet, { defval: "", raw: false });
    if (rows.length > 0) {
      parsedSheets[sheetName] = rows.map((row) => {
        const cleaned = {};
        for (const [k, v] of Object.entries(row)) {
          const cleanKey = String(k).replace(/\s+/g, " ").trim();
          cleaned[cleanKey] = typeof v === "string" ? v.replace(/\u00A0/g, " ").trimEnd() : v;
        }
        return cleaned;
      });
    }
  });

  return Object.keys(parsedSheets).length > 0 ? parsedSheets : getDefaultStarterWorkbook();
}

export function exportWorkbookToXlsx(sheetsMap, filename = "WeeklySync_Report.xlsx") {
  const wb = XLSX.utils.book_new();
  Object.entries(sheetsMap).forEach(([sheetName, rows]) => {
    const ws = XLSX.utils.json_to_sheet(rows && rows.length > 0 ? rows : [{}]);
    XLSX.utils.book_append_sheet(wb, ws, sheetName.slice(0, 31));
  });
  XLSX.writeFile(wb, filename);
}

export function analyzeWbsRows(rows) {
  if (!rows || rows.length === 0) return [];

  const firstRowKeys = Object.keys(rows[0]);
  const taskCol =
    firstRowKeys.find((k) => /task|activity|milestone|wbs|item|name/i.test(k)) || firstRowKeys[0];
  const actualCol = firstRowKeys.find((k) => /%\s*compl|actual/i.test(k));
  const planCol = firstRowKeys.find((k) => /%\s*plan|planned/i.test(k));

  const parsed = rows.map((row, idx) => {
    const rawTitle = String(row[taskCol] ?? "");
    const trimmed = rawTitle.trim();
    const wbsMatch = trimmed.match(/^(\d+(?:\.\d+)*)\b/);
    let level = 0;
    let wbsCode = "";

    if (wbsMatch) {
      wbsCode = wbsMatch[1];
      level = wbsCode.split(".").length - 1;
    } else {
      const leadingSpaces = rawTitle.match(/^(\s+)/)?.[1]?.length || 0;
      level = Math.min(5, Math.floor(leadingSpaces / 2));
    }

    const actualNum = actualCol ? parseFloat(String(row[actualCol]).replace("%", "")) : NaN;
    const planNum = planCol ? parseFloat(String(row[planCol]).replace("%", "")) : NaN;
    const variance = !isNaN(actualNum) && !isNaN(planNum) ? +(actualNum - planNum).toFixed(1) : null;

    return {
      index: idx,
      row,
      taskCol,
      actualCol,
      planCol,
      wbsCode,
      level,
      actualNum,
      planNum,
      variance,
      hasChildren: false,
      parentIndex: -1
    };
  });

  // Link each node to its nearest preceding parent with level - 1
  for (let i = 0; i < parsed.length; i++) {
    for (let j = i - 1; j >= 0; j--) {
      if (parsed[j].level < parsed[i].level) {
        parsed[i].parentIndex = j;
        parsed[j].hasChildren = true;
        break;
      }
    }
  }

  return parsed;
}
