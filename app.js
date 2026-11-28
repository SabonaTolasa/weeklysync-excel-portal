import {
  parseExcelFile,
  exportWorkbookToXlsx,
  getDefaultStarterWorkbook,
  analyzeWbsRows
} from "./excel-engine.js";
import { publishWorkbookToFirestore, subscribeToWorkbookUpdates } from "./firebase-config.js";

const JAVA_API_BASE = "https://cbs-upgrade.onrender.com/api/reports";
const DEFAULT_TEMP_PASSWORD = "2026";
const USERS_SHEET_KEY = "__WEEKLYSYNC_USERS__";
const META_SHEET_KEY = "__WEEKLYSYNC_META__";
const COMMENTS_SHEET_KEY = "__WEEKLYSYNC_COMMENTS__";

const INITIAL_USERS = [
  {
    username: "Sabona Tolasa",
    role: "Developer",
    password: DEFAULT_TEMP_PASSWORD,
    mustChangePassword: true
  }
];

const state = {
  user: JSON.parse(localStorage.getItem("weeklysync_session") || "null"),
  usersRegistry: JSON.parse(localStorage.getItem("weeklysync_users_registry") || "null") || [...INITIAL_USERS],
  execBrief:
    localStorage.getItem("weeklysync_exec_brief") ||
    "Foundation milestones (Initiation, Training, Test Design) are 100% complete. Focus this week: accelerating Environment Preparation (15% vs 100% plan) ahead of Technical Upgrade Iteration 1.",
  meeting: JSON.parse(localStorage.getItem("weeklysync_meeting") || "null"),
  comments: JSON.parse(localStorage.getItem("weeklysync_comments") || "[]"),
  sheets: getDefaultStarterWorkbook(),
  activeSheet: "Program Plan",
  searchQuery: "",
  viewFilter: "all", // "all" | "summary" | "delayed"
  collapsedNodes: new Set(),
  hasUnsavedChanges: false
};

let authModalInstance = null;
let autoRefreshTimer = null;
let countdownTimer = null;

async function init() {
  registerServiceWorker();
  evaluateApkBannerVisibility();
  upgradeAuthModalUI();
  injectHeaderRefreshButton();
  injectAdminStructureButtons();
  injectMeetingCountdownCard();
  injectWbsFilterBar();
  injectPreparePowerPointButton();
  injectCommentsSection();
  renderExecBrief();
  renderMeetingCard();
  renderCommentsList();
  bindEvents();

  const modalEl = document.getElementById("authModal");
  if (modalEl && window.bootstrap) {
    authModalInstance = bootstrap.Modal.getOrCreateInstance(modalEl);
  }

  await fetchLatestFromJavaBackend(true);

  if (state.user) {
    const matched = findRegisteredUser(state.user.name);
    if (!matched) {
      state.user = null;
      localStorage.removeItem("weeklysync_session");
      authModalInstance?.show();
    } else {
      state.user = { name: matched.username, role: matched.role };
      applySessionUI();
    }
  } else if (authModalInstance) {
    authModalInstance.show();
  }

  startMobileAutoRefresh();
  startMeetingCountdownLoop();

  subscribeToWorkbookUpdates((remotePayload) => {
    if (remotePayload && remotePayload.sheets && Object.keys(remotePayload.sheets).length > 0) {
      applyRemoteWorkbook(remotePayload);
    }
  });

  renderWorkspace();
}

/* ==================== 1. POWERPOINT EXECUTIVE REPORT GENERATOR ==================== */

function injectPreparePowerPointButton() {
  const exportExcelBtn = document.getElementById("exportExcelBtn");
  const container = exportExcelBtn?.parentElement;
  if (!container || document.getElementById("exportPptBtn")) return;

  const pptBtn = document.createElement("button");
  pptBtn.type = "button";
  pptBtn.id = "exportPptBtn";
  pptBtn.className = "btn btn-sm btn-warning fw-semibold text-dark";
  pptBtn.title = "Generate executive PowerPoint presentation from current report";
  pptBtn.innerHTML = '<i class="bi bi-file-earmark-slides-fill"></i> Prepare PowerPoint';
  pptBtn.addEventListener("click", generateExecutivePowerPoint);

  exportExcelBtn.insertAdjacentElement("afterend", pptBtn);
}

async function generateExecutivePowerPoint() {
  if (!window.PptxGenJS) {
    alert("PowerPoint generator library is still loading. Please try again in 2 seconds.");
    return;
  }

  const pptx = new window.PptxGenJS();
  pptx.layout = "LAYOUT_WIDE";
  pptx.author = state.user?.name || "Commercial Bank of Ethiopia";
  pptx.company = "Commercial Bank of Ethiopia";
  pptx.subject = "Core Banking System (CBS) R26 Upgrade Weekly Report";

  const CBE_PURPLE = "842580";
  const CBE_DARK = "221C24";
  const CBE_GOLD = "C99A1E";
  const CBE_LIGHT = "F6EEF6";

  const rawRows = state.sheets[state.activeSheet] || [];
  const wbsNodes = recalculateMainTaskRollups(rawRows);
  const mainTasks = wbsNodes.filter((n) => n.level === 0 && !isNaN(n.actualNum));
  const delayedNodes = wbsNodes.filter((n) => !n.hasChildren && n.variance !== null && n.variance < 0);
  const completedNodes = wbsNodes.filter((n) => !n.hasChildren && n.actualNum === 100);
  const reportDate = new Date().toLocaleDateString([], { year: "numeric", month: "long", day: "numeric" });

  // ---------- SLIDE 1: TITLE SLIDE ----------
  const slide1 = pptx.addSlide();
  slide1.background = { color: CBE_PURPLE };
  slide1.addShape(pptx.ShapeType.rect, { x: 0, y: 6.95, w: 13.33, h: 0.55, fill: { color: CBE_GOLD } });
  slide1.addText("COMMERCIAL BANK OF ETHIOPIA", {
    x: 0.8,
    y: 1.5,
    w: 11.5,
    h: 0.5,
    fontSize: 16,
    bold: true,
    color: "F2C94C"
  });
  slide1.addText("Core Banking System (CBS) R26 Upgrade\nWeekly Executive Status Report", {
    x: 0.8,
    y: 2.2,
    w: 11.5,
    h: 1.8,
    fontSize: 34,
    bold: true,
    color: "FFFFFF"
  });
  slide1.addText(
    `Workbook: ${state.activeSheet}   |   Report Date: ${reportDate}   |   Prepared by: ${state.user?.name || "CBE Upgrade Team"}`,
    {
      x: 0.8,
      y: 4.3,
      w: 11.5,
      h: 0.5,
      fontSize: 14,
      color: "F3E5F5"
    }
  );

  // ---------- SLIDE 2: EXECUTIVE KPI & WEEKLY HIGHLIGHT ----------
  const slide2 = pptx.addSlide();
  slide2.background = { color: "FFFFFF" };
  slide2.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: 13.33, h: 0.9, fill: { color: CBE_PURPLE } });
  slide2.addText("Executive Program Summary & Weekly Highlight", {
    x: 0.6,
    y: 0.2,
    w: 12,
    h: 0.5,
    fontSize: 20,
    bold: true,
    color: "FFFFFF"
  });

  const kpiText = document.getElementById("kpiNumericSum")?.textContent?.trim() || "N/A";
  const kpis = [
    { label: "Overall Program Progress", value: kpiText, accent: CBE_PURPLE },
    { label: "Completed Activities", value: `${completedNodes.length} Milestones`, accent: "198754" },
    { label: "Behind Schedule Items", value: `${delayedNodes.length} Flagged`, accent: "DC3545" },
    { label: "Total Tracked WBS Items", value: `${rawRows.length} Rows`, accent: CBE_GOLD }
  ];

  kpis.forEach((k, idx) => {
    const xPos = 0.6 + idx * 3.1;
    slide2.addShape(pptx.ShapeType.rect, {
      x: xPos,
      y: 1.25,
      w: 2.85,
      h: 1.45,
      fill: { color: CBE_LIGHT },
      line: { color: k.accent, width: 1.5 }
    });
    slide2.addText(k.label, { x: xPos + 0.15, y: 1.4, w: 2.55, h: 0.4, fontSize: 11, color: "555555" });
    slide2.addText(k.value, {
      x: xPos + 0.15,
      y: 1.85,
      w: 2.55,
      h: 0.6,
      fontSize: 18,
      bold: true,
      color: k.accent
    });
  });

  slide2.addShape(pptx.ShapeType.rect, {
    x: 0.6,
    y: 3.1,
    w: 12.1,
    h: 1.65,
    fill: { color: "FFFDF5" },
    line: { color: CBE_GOLD, width: 1.5 }
  });
  slide2.addText("Weekly Executive Highlight & Management Focus", {
    x: 0.85,
    y: 3.25,
    w: 11.5,
    h: 0.4,
    fontSize: 14,
    bold: true,
    color: CBE_PURPLE
  });
  slide2.addText(state.execBrief, {
    x: 0.85,
    y: 3.7,
    w: 11.5,
    h: 0.9,
    fontSize: 13,
    color: CBE_DARK
  });

  if (mainTasks.length > 0) {
    const mainSummaryLines = mainTasks.map(
      (m) => `• ${String(m.row[m.taskCol]).trim()} — Actual: ${m.actualNum}%${!isNaN(m.planNum) ? ` (Plan: ${m.planNum}%)` : ""}`
    );
    slide2.addText("Main Workstream Rollup:\n" + mainSummaryLines.join("\n"), {
      x: 0.6,
      y: 5.05,
      w: 12.1,
      h: 1.8,
      fontSize: 12,
      color: CBE_DARK
    });
  }

  // ---------- SLIDE 3: WORKSTREAM SUMMARY TABLE (L1-L3) ----------
  const slide3 = pptx.addSlide();
  slide3.background = { color: "FFFFFF" };
  slide3.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: 13.33, h: 0.9, fill: { color: CBE_PURPLE } });
  slide3.addText(`Workstream Summary — ${state.activeSheet} (Levels 1–3)`, {
    x: 0.6,
    y: 0.2,
    w: 12,
    h: 0.5,
    fontSize: 20,
    bold: true,
    color: "FFFFFF"
  });

  const summaryNodes = wbsNodes.filter((n) => n.level <= 2).slice(0, 14);
  const tableRows = [
    [
      { text: "WBS / Task Name", options: { bold: true, color: "FFFFFF", fill: CBE_PURPLE } },
      { text: "Days", options: { bold: true, color: "FFFFFF", fill: CBE_PURPLE } },
      { text: "Start", options: { bold: true, color: "FFFFFF", fill: CBE_PURPLE } },
      { text: "Finish", options: { bold: true, color: "FFFFFF", fill: CBE_PURPLE } },
      { text: "Actual %", options: { bold: true, color: "FFFFFF", fill: CBE_PURPLE } },
      { text: "Plan %", options: { bold: true, color: "FFFFFF", fill: CBE_PURPLE } },
      { text: "Status", options: { bold: true, color: "FFFFFF", fill: CBE_PURPLE } }
    ]
  ];

  const durCol = Object.keys(rawRows[0] || {}).find((k) => /duration/i.test(k));
  const startCol = Object.keys(rawRows[0] || {}).find((k) => /start/i.test(k));
  const finishCol = Object.keys(rawRows[0] || {}).find((k) => /finish|end/i.test(k));

  summaryNodes.forEach((n) => {
    const statusLabel =
      n.actualNum === 100 && n.planNum === 100
        ? "Completed"
        : n.variance !== null && n.variance < 0
        ? `Behind (${n.variance}%)`
        : "On Track";
    tableRows.push([
      { text: `${"  ".repeat(n.level)}${String(n.row[n.taskCol] || "").trim()}`, options: { bold: n.hasChildren } },
      { text: durCol ? formatDurationNumber(n.row[durCol]) : "-" },
      { text: startCol ? String(n.row[startCol] || "-") : "-" },
      { text: finishCol ? String(n.row[finishCol] || "-") : "-" },
      { text: n.actualCol ? String(n.row[n.actualCol] || "-") : "-" },
      { text: n.planCol ? String(n.row[n.planCol] || "-") : "-" },
      {
        text: statusLabel,
        options: {
          bold: true,
          color: statusLabel.startsWith("Behind") ? "DC3545" : statusLabel === "Completed" ? "198754" : "333333"
        }
      }
    ]);
  });

  slide3.addTable(tableRows, {
    x: 0.5,
    y: 1.15,
    w: 12.3,
    fontSize: 10,
    border: { pt: 0.5, color: "CCCCCC" },
    colW: [4.8, 0.8, 1.4, 1.4, 1.1, 1.1, 1.7]
  });

  // ---------- SLIDE 4: BEHIND-PLAN / ACTION ITEMS ----------
  const slide4 = pptx.addSlide();
  slide4.background = { color: "FFFFFF" };
  slide4.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: 13.33, h: 0.9, fill: { color: CBE_PURPLE } });
  slide4.addText("Schedule Variance & Action Items Requiring Attention", {
    x: 0.6,
    y: 0.2,
    w: 12,
    h: 0.5,
    fontSize: 20,
    bold: true,
    color: "FFFFFF"
  });

  if (delayedNodes.length === 0) {
    slide4.addText("All active milestones are currently on or ahead of planned schedule.", {
      x: 0.8,
      y: 2.2,
      w: 11.5,
      h: 0.8,
      fontSize: 18,
      bold: true,
      color: "198754"
    });
  } else {
    const delayedTable = [
      [
        { text: "Delayed Activity / Milestone", options: { bold: true, color: "FFFFFF", fill: "DC3545" } },
        { text: "Finish Date", options: { bold: true, color: "FFFFFF", fill: "DC3545" } },
        { text: "Actual %", options: { bold: true, color: "FFFFFF", fill: "DC3545" } },
        { text: "Plan %", options: { bold: true, color: "FFFFFF", fill: "DC3545" } },
        { text: "Variance", options: { bold: true, color: "FFFFFF", fill: "DC3545" } }
      ]
    ];
    delayedNodes.forEach((d) => {
      delayedTable.push([
        { text: String(d.row[d.taskCol] || "").trim(), options: { bold: true } },
        { text: finishCol ? String(d.row[finishCol] || "-") : "-" },
        { text: String(d.row[d.actualCol] || "-") },
        { text: String(d.row[d.planCol] || "-") },
        { text: `${d.variance}%`, options: { bold: true, color: "DC3545" } }
      ]);
    });
    slide4.addTable(delayedTable, {
      x: 0.6,
      y: 1.3,
      w: 12.1,
      fontSize: 12,
      border: { pt: 0.5, color: "DDDDDD" },
      colW: [5.7, 1.8, 1.5, 1.5, 1.6]
    });
  }

  const filename = `CBE_CBS_Executive_Report_${new Date().toISOString().slice(0, 10)}.pptx`;
  await pptx.writeFile({ fileName: filename });
}

/* ==================== 2. DATE PICKER, DURATION & AUTO-CLEAR HELPERS ==================== */

function formatDurationNumber(val) {
  const str = String(val ?? "").trim();
  const num = parseFloat(str.replace(/[^0-9.]/g, ""));
  return !isNaN(num) ? String(num) : str;
}

function parseMsProjectDateToIso(dateStr) {
  const s = String(dateStr || "").trim();
  if (!s) return "";
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;

  // Match "Fri 10/16/26" or "10/16/2026"
  const m = s.match(/(\d{1,2})\/(\d{1,2})\/(\d{2,4})/);
  if (m) {
    const mm = m[1].padStart(2, "0");
    const dd = m[2].padStart(2, "0");
    const yyyy = m[3].length === 2 ? `20${m[3]}` : m[3];
    return `${yyyy}-${mm}-${dd}`;
  }

  const parsed = new Date(s);
  if (!isNaN(parsed)) {
    return parsed.toISOString().slice(0, 10);
  }
  return "";
}

function formatIsoToMsProjectDate(isoStr) {
  if (!isoStr || !/^\d{4}-\d{2}-\d{2}$/.test(isoStr)) return isoStr;
  const [y, m, d] = isoStr.split("-").map(Number);
  const dt = new Date(y, m - 1, d);
  const days = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"];
  const yy = String(y).slice(-2);
  return `${days[dt.getDay()]} ${m}/${d}/${yy}`;
}

function attachZeroAutoClear(el) {
  el.addEventListener("focus", () => {
    const raw = el.textContent.trim();
    if (raw === "0" || raw === "0%" || raw === "0.0%") {
      el.textContent = "";
    } else {
      // Select existing text so typing immediately replaces it
      const range = document.createRange();
      range.selectNodeContents(el);
      const sel = window.getSelection();
      sel.removeAllRanges();
      sel.addRange(range);
    }
  });
}

/* ==================== 3. MANUAL EXCEL, SHEET PROTECTION & FLEXIBLE COLUMNS ==================== */

function injectAdminStructureButtons() {
  const addRowBtn = document.getElementById("addRowBtn");
  const addSheetBtn = document.getElementById("addSheetBtn");
  const leftControls = addSheetBtn?.parentElement;
  if (!leftControls || document.getElementById("manualExcelBtn")) return;

  if (addRowBtn) {
    addRowBtn.innerHTML = '<i class="bi bi-plus-circle"></i> + Add Main Task';
    addRowBtn.title = "Add a new top-level WBS task (e.g. 2 TAFJ)";
  }

  const manualExcelBtn = document.createElement("button");
  manualExcelBtn.type = "button";
  manualExcelBtn.id = "manualExcelBtn";
  manualExcelBtn.className = "btn btn-sm btn-outline-cbe fw-semibold";
  manualExcelBtn.innerHTML = '<i class="bi bi-file-earmark-spreadsheet"></i> Create Manual Excel';
  manualExcelBtn.addEventListener("click", openManualExcelBuilderModal);

  const delSheetBtn = document.createElement("button");
  delSheetBtn.type = "button";
  delSheetBtn.id = "deleteSheetBtn";
  delSheetBtn.className = "btn btn-sm btn-outline-danger";
  delSheetBtn.innerHTML = '<i class="bi bi-folder-x"></i> Delete Sheet';
  delSheetBtn.addEventListener("click", () => {
    if (!canCurrentUserEdit()) {
      alert("Only Manager or Developer can delete an existing Excel sheet.");
      return;
    }
    const sheetNames = Object.keys(state.sheets);
    if (sheetNames.length <= 1) {
      alert("Cannot delete the last remaining sheet in the workbook.");
      return;
    }
    if (!confirm(`Are you sure you want to permanently delete the sheet "${state.activeSheet}"?`)) return;

    delete state.sheets[state.activeSheet];
    state.activeSheet = Object.keys(state.sheets)[0];
    state.collapsedNodes.clear();
    markUnsaved(true);
    renderWorkspace();
  });

  const addColBtn = document.createElement("button");
  addColBtn.type = "button";
  addColBtn.id = "addColumnBtn";
  addColBtn.className = "btn btn-sm btn-outline-secondary";
  addColBtn.innerHTML = '<i class="bi bi-layout-three-columns"></i> + Add Column';
  addColBtn.addEventListener("click", openAddColumnModal);

  const delColBtn = document.createElement("button");
  delColBtn.type = "button";
  delColBtn.id = "delColumnBtn";
  delColBtn.className = "btn btn-sm btn-outline-danger";
  delColBtn.innerHTML = '<i class="bi bi-dash-square"></i> Delete Column';
  delColBtn.addEventListener("click", () => {
    const rows = state.sheets[state.activeSheet] || [];
    const cols = rows.length > 0 ? Object.keys(rows[0]) : [];
    if (cols.length <= 1) {
      alert("Cannot delete the last remaining column on a sheet.");
      return;
    }
    const target = prompt(`Enter the exact column name to delete:\n\nAvailable columns:\n• ${cols.join("\n• ")}`);
    if (!target || !target.trim()) return;
    const matchedCol = cols.find((c) => c.toLowerCase() === target.trim().toLowerCase());
    if (!matchedCol) {
      alert(`Column "${target.trim()}" not found.`);
      return;
    }
    if (!confirm(`Delete column "${matchedCol}" from "${state.activeSheet}"?`)) return;

    rows.forEach((r) => {
      delete r[matchedCol];
    });
    markUnsaved(true);
    renderWorkspace();
  });

  const manageUsersBtn = document.createElement("button");
  manageUsersBtn.type = "button";
  manageUsersBtn.id = "manageUsersBtn";
  manageUsersBtn.className = "btn btn-sm btn-warning fw-semibold";
  manageUsersBtn.innerHTML = '<i class="bi bi-people-fill"></i> Manage Users';
  manageUsersBtn.addEventListener("click", openUserManagementModal);

  leftControls.appendChild(manualExcelBtn);
  leftControls.appendChild(delSheetBtn);
  leftControls.appendChild(addColBtn);
  leftControls.appendChild(delColBtn);
  leftControls.appendChild(manageUsersBtn);
}

function openAddColumnModal() {
  const rows = state.sheets[state.activeSheet] || [];
  const existingCols = rows.length > 0 ? Object.keys(rows[0]) : [];

  let modal = document.getElementById("addColumnModal");
  if (!modal) {
    modal = document.createElement("div");
    modal.id = "addColumnModal";
    modal.className = "modal fade";
    modal.tabIndex = -1;
    modal.innerHTML = `
      <div class="modal-dialog modal-dialog-centered">
        <div class="modal-content">
          <div class="modal-header" style="background-color: #842580; color: #ffffff;">
            <h5 class="modal-title fw-bold"><i class="bi bi-layout-three-columns me-2" style="color: #f2c94c;"></i>Insert New Column</h5>
            <button type="button" class="btn-close btn-close-white" data-bs-dismiss="modal"></button>
          </div>
          <div class="modal-body">
            <form id="insertColumnForm" class="vstack gap-3">
              <div>
                <label class="form-label small text-muted fw-semibold">Column Name</label>
                <input type="text" id="newColNameInput" class="form-control" placeholder="e.g. Owner, Remarks, Status, Blocker" required />
              </div>
              <div>
                <label class="form-label small text-muted fw-semibold">Where should this column be placed?</label>
                <select id="newColPositionSelect" class="form-select"></select>
              </div>
              <div>
                <label class="form-label small text-muted fw-semibold">Default Cell Value (Optional)</label>
                <input type="text" id="newColDefaultInput" class="form-control" placeholder="Leave blank or enter default text" />
              </div>
              <button type="submit" class="btn btn-cbe-primary w-100 fw-semibold">Insert Column</button>
            </form>
          </div>
        </div>
      </div>
    `;
    document.body.appendChild(modal);

    document.getElementById("insertColumnForm").addEventListener("submit", (e) => {
      e.preventDefault();
      const cleanCol = document.getElementById("newColNameInput").value.trim();
      const positionVal = document.getElementById("newColPositionSelect").value;
      const defaultVal = document.getElementById("newColDefaultInput").value;
      if (!cleanCol) return;

      const currentRows = state.sheets[state.activeSheet] || [];
      if (currentRows.length === 0) {
        state.sheets[state.activeSheet] = [{ [cleanCol]: defaultVal }];
      } else {
        const cols = Object.keys(currentRows[0]);
        if (cols.some((c) => c.toLowerCase() === cleanCol.toLowerCase())) {
          alert(`Column "${cleanCol}" already exists on this sheet.`);
          return;
        }

        let insertIndex = cols.length;
        if (positionVal === "__START__") {
          insertIndex = 0;
        } else if (positionVal !== "__END__") {
          const afterIdx = cols.indexOf(positionVal);
          insertIndex = afterIdx !== -1 ? afterIdx + 1 : cols.length;
        }

        const updatedCols = [...cols];
        updatedCols.splice(insertIndex, 0, cleanCol);

        state.sheets[state.activeSheet] = currentRows.map((oldRow) => {
          const rebuilt = {};
          updatedCols.forEach((c) => {
            rebuilt[c] = c === cleanCol ? defaultVal : (oldRow[c] ?? "");
          });
          return rebuilt;
        });
      }

      markUnsaved(true);
      bootstrap.Modal.getInstance(modal)?.hide();
      renderWorkspace();
    });
  }

  const posSelect = document.getElementById("newColPositionSelect");
  posSelect.innerHTML = `
    <option value="__END__">At the End (After last column)</option>
    <option value="__START__">At the Beginning (First column)</option>
  `;
  existingCols.forEach((col) => {
    const opt = document.createElement("option");
    opt.value = col;
    opt.textContent = `After "${col}"`;
    posSelect.appendChild(opt);
  });

  document.getElementById("newColNameInput").value = "";
  document.getElementById("newColDefaultInput").value = "";
  bootstrap.Modal.getOrCreateInstance(modal).show();
}

function openManualExcelBuilderModal() {
  let modal = document.getElementById("manualExcelModal");
  if (!modal) {
    modal = document.createElement("div");
    modal.id = "manualExcelModal";
    modal.className = "modal fade";
    modal.tabIndex = -1;
    modal.innerHTML = `
      <div class="modal-dialog modal-dialog-centered">
        <div class="modal-content">
          <div class="modal-header" style="background-color: #842580; color: #ffffff;">
            <h5 class="modal-title fw-bold"><i class="bi bi-file-earmark-plus me-2" style="color: #f2c94c;"></i>Add New Manual Excel Tab</h5>
            <button type="button" class="btn-close btn-close-white" data-bs-dismiss="modal"></button>
          </div>
          <div class="modal-body">
            <form id="manualExcelForm" class="vstack gap-3">
              <div class="alert alert-light border small mb-0">
                Existing Excel tabs are preserved safely. Only a <strong>Manager</strong> or <strong>Developer</strong> can delete an existing tab.
              </div>
              <div>
                <label class="form-label small text-muted fw-semibold">New Excel Tab Name</label>
                <input type="text" id="manualSheetNameInput" class="form-control" placeholder="e.g. TAFJ Upgrade or Week 48 Status" required />
              </div>
              <div>
                <label class="form-label small text-muted fw-semibold">Columns (Comma-Separated)</label>
                <input type="text" id="manualColsInput" class="form-control" value="Task Name, Duration, Start, Finish, % Compl, %Plan complete, Owner" required />
                <div class="form-text">Include <strong>Task Name</strong>, <strong>% Compl</strong>, and <strong>%Plan complete</strong> to enable WBS tree &amp; variance tracking.</div>
              </div>
              <button type="submit" class="btn btn-cbe-primary w-100 fw-semibold">Add Tab &amp; Start Editing</button>
            </form>
          </div>
        </div>
      </div>
    `;
    document.body.appendChild(modal);

    document.getElementById("manualExcelForm").addEventListener("submit", (e) => {
      e.preventDefault();
      let sheetName = document.getElementById("manualSheetNameInput").value.trim();
      const rawCols = document.getElementById("manualColsInput").value;

      const cols = rawCols
        .split(",")
        .map((c) => c.trim())
        .filter(Boolean);

      if (!sheetName || cols.length === 0) return;

      if (state.sheets[sheetName]) {
        alert(`A sheet named "${sheetName}" already exists. Choose a different tab name.`);
        return;
      }

      const starterRow = {};
      cols.forEach((c, i) => {
        if (i === 0) starterRow[c] = "1 Main Program / Workstream";
        else if (/%\s*compl|%\s*plan/i.test(c)) starterRow[c] = "0%";
        else if (/duration/i.test(c)) starterRow[c] = "0";
        else starterRow[c] = "";
      });

      state.sheets[sheetName] = [starterRow];
      state.activeSheet = sheetName;
      state.collapsedNodes.clear();
      markUnsaved(true);
      bootstrap.Modal.getInstance(modal)?.hide();
      renderWorkspace();
    });
  }

  document.getElementById("manualSheetNameInput").value = "";
  bootstrap.Modal.getOrCreateInstance(modal).show();
}

/* ==================== 4. TOP-LEVEL TASK & HIERARCHICAL SUB-ACTIVITY INSERTION ==================== */

function addTopLevelTaskRow() {
  const rows = state.sheets[state.activeSheet];
  const template =
    rows.length > 0
      ? Object.keys(rows[0])
      : ["Task Name", "Duration", "Start", "Finish", "% Compl", "%Plan complete"];

  const taskCol = template.find((k) => /task|activity|milestone|wbs|item|name/i.test(k)) || template[0];

  let maxRootNum = 0;
  rows.forEach((r) => {
    const val = String(r[taskCol] || "").trim();
    const m = val.match(/^(\d+)\b/);
    if (m) {
      maxRootNum = Math.max(maxRootNum, parseInt(m[1], 10));
    }
  });

  const suggestedTitle = `${maxRootNum + 1} TAFJ`;
  const titleInput = prompt(
    `Enter new top-level Task / Workstream Name (e.g. "2 TAFJ"):`,
    suggestedTitle
  );
  if (!titleInput || !titleInput.trim()) return;

  const durationInput = prompt("Duration in days (e.g. 30):", "30") || "0";

  const newRow = {};
  template.forEach((k) => {
    if (k === taskCol) newRow[k] = titleInput.trim();
    else if (/duration/i.test(k)) newRow[k] = formatDurationNumber(durationInput);
    else if (/%\s*compl|%\s*plan/i.test(k)) newRow[k] = "0%";
    else newRow[k] = "";
  });

  rows.push(newRow);
  markUnsaved(true);
  renderWorkspace();
}

function addSubActivityUnderNode(parentNode, allNodes) {
  const rows = state.sheets[state.activeSheet];
  if (!rows || rows.length === 0) return;

  const parentTitle = String(parentNode.row[parentNode.taskCol] || "").trim();
  const wbsMatch = parentTitle.match(/^(\d+(?:\.\d+)*)\b/);
  let suggestedPrefix = "";

  if (wbsMatch) {
    const baseCode = wbsMatch[1];
    let maxChildNum = 0;
    const childRegex = new RegExp(`^${baseCode.replace(/\./g, "\\.")}\\.(\\d+)\\b`);
    allNodes.forEach((n) => {
      const t = String(n.row[n.taskCol] || "").trim();
      const m = t.match(childRegex);
      if (m) {
        maxChildNum = Math.max(maxChildNum, parseInt(m[1], 10));
      }
    });
    suggestedPrefix = `${baseCode}.${maxChildNum + 1} `;
  }

  const subTitle = prompt(
    `Add sub-activity under:\n"${parentTitle}"\n\nEnter sub-activity WBS & title:`,
    `${suggestedPrefix}New Sub-Activity`
  );
  if (!subTitle || !subTitle.trim()) return;

  const duration = prompt("Duration in days (e.g. 5):", "5") || "0";

  let insertAt = parentNode.index + 1;
  while (insertAt < allNodes.length && allNodes[insertAt].level > parentNode.level) {
    insertAt++;
  }

  const templateKeys = Object.keys(rows[0]);
  const newRow = {};
  templateKeys.forEach((k) => {
    if (k === parentNode.taskCol) {
      newRow[k] = wbsMatch ? subTitle.trim() : `${"  ".repeat(parentNode.level + 1)}${subTitle.trim()}`;
    } else if (/duration/i.test(k)) {
      newRow[k] = formatDurationNumber(duration);
    } else if (/start|finish/i.test(k)) {
      newRow[k] = parentNode.row[k] || "";
    } else if (/%\s*compl|%\s*plan/i.test(k)) {
      newRow[k] = "0%";
    } else {
      newRow[k] = "";
    }
  });

  rows.splice(insertAt, 0, newRow);
  state.collapsedNodes.delete(parentNode.index);
  markUnsaved(true);
  renderWorkspace();
}

/* ==================== 5. MEETING SCHEDULER, COUNTDOWN, ZOOM & DELETE ==================== */

function injectMeetingCountdownCard() {
  const homeSec = document.getElementById("homeSection");
  const adminToolbar = document.getElementById("adminToolbar");
  if (!homeSec || document.getElementById("meetingCountdownCard")) return;

  const card = document.createElement("div");
  card.id = "meetingCountdownCard";
  card.className = "card mb-3 shadow-sm";
  card.style.borderLeft = "4px solid #842580";
  card.innerHTML = `
    <div class="card-body py-2 px-3">
      <div class="row g-2 align-items-center">
        <div class="col-lg-5">
          <div class="d-flex align-items-center gap-2 mb-1">
            <span class="badge" style="background-color: #842580; color: #fff;">
              <i class="bi bi-camera-video-fill me-1"></i> Next Zoom Review
            </span>
            <span id="meetingDateDisplay" class="small text-muted fw-semibold"></span>
          </div>
          <div id="meetingTitleDisplay" class="fw-bold text-dark"></div>
          <div id="meetingAgendaDisplay" class="small text-muted text-truncate"></div>
        </div>

        <div class="col-lg-4 text-lg-center">
          <div id="meetingCountdownBoxes" class="d-inline-flex align-items-center gap-2"></div>
        </div>

        <div class="col-lg-3 d-flex flex-wrap justify-content-lg-end align-items-center gap-2">
          <a id="joinZoomBtn" href="#" target="_blank" rel="noopener noreferrer" class="btn btn-sm btn-cbe-primary fw-semibold disabled">
            <i class="bi bi-camera-video"></i> Join Zoom Meeting
          </a>
          <button id="copyZoomBtn" type="button" class="btn btn-sm btn-outline-secondary d-none" title="Copy Zoom Link">
            <i class="bi bi-clipboard"></i>
          </button>
          <button id="scheduleMeetingBtn" type="button" class="btn btn-sm btn-outline-cbe d-none" title="Schedule or Edit Zoom Meeting">
            <i class="bi bi-calendar-plus"></i> Schedule
          </button>
          <button id="deleteMeetingBtn" type="button" class="btn btn-sm btn-outline-danger d-none" title="Cancel / Delete Scheduled Meeting">
            <i class="bi bi-calendar-x"></i>
          </button>
        </div>
      </div>
    </div>
  `;

  if (adminToolbar) {
    homeSec.insertBefore(card, adminToolbar);
  } else {
    homeSec.appendChild(card);
  }

  document.getElementById("scheduleMeetingBtn")?.addEventListener("click", openScheduleMeetingModal);
  document.getElementById("deleteMeetingBtn")?.addEventListener("click", cancelScheduledMeeting);
  document.getElementById("copyZoomBtn")?.addEventListener("click", () => {
    if (state.meeting?.zoomUrl) {
      navigator.clipboard?.writeText(state.meeting.zoomUrl);
      alert("Zoom meeting link copied to clipboard.");
    }
  });
}

async function cancelScheduledMeeting() {
  if (!state.meeting) return;
  if (!confirm(`Cancel and delete the scheduled meeting "${state.meeting.title}"?`)) return;

  state.meeting = null;
  localStorage.removeItem("weeklysync_meeting");
  renderMeetingCard();
  markUnsaved(true);
  try {
    await syncWorkbookToJavaBackend();
    markUnsaved(false);
  } catch (_) {}
}

function openScheduleMeetingModal() {
  let modal = document.getElementById("scheduleMeetingModal");
  if (!modal) {
    modal = document.createElement("div");
    modal.id = "scheduleMeetingModal";
    modal.className = "modal fade";
    modal.tabIndex = -1;
    modal.innerHTML = `
      <div class="modal-dialog modal-dialog-centered">
        <div class="modal-content">
          <div class="modal-header" style="background-color: #842580; color: #ffffff;">
            <h5 class="modal-title fw-bold"><i class="bi bi-camera-video-fill me-2" style="color: #f2c94c;"></i>Schedule Zoom Review Meeting</h5>
            <button type="button" class="btn-close btn-close-white" data-bs-dismiss="modal"></button>
          </div>
          <div class="modal-body">
            <form id="meetingSetupForm" class="vstack gap-3">
              <div>
                <label class="form-label small text-muted fw-semibold">Meeting Title</label>
                <input type="text" id="mtgTitleInput" class="form-control" placeholder="e.g. CBE R26 Weekly Steering & WBS Review" required />
              </div>
              <div>
                <label class="form-label small text-muted fw-semibold">Date &amp; Time (Local)</label>
                <input type="datetime-local" id="mtgDateTimeInput" class="form-control" required />
              </div>
              <div>
                <label class="form-label small text-muted fw-semibold">Zoom Meeting Link (URL)</label>
                <input type="url" id="mtgZoomUrlInput" class="form-control" placeholder="https://us06web.zoom.us/j/1234567890?pwd=..." required />
              </div>
              <div>
                <label class="form-label small text-muted fw-semibold">Agenda / Focus Topics</label>
                <input type="text" id="mtgAgendaInput" class="form-control" placeholder="e.g. Review WBS delays &amp; Iteration 1 readiness" />
              </div>
              <div class="d-flex gap-2">
                <button type="submit" class="btn btn-cbe-primary flex-grow-1 fw-semibold">Save &amp; Sync Meeting</button>
                <button type="button" id="modalDeleteMeetingBtn" class="btn btn-outline-danger fw-semibold">
                  <i class="bi bi-trash"></i> Delete Meeting
                </button>
              </div>
            </form>
          </div>
        </div>
      </div>
    `;
    document.body.appendChild(modal);

    document.getElementById("meetingSetupForm").addEventListener("submit", async (e) => {
      e.preventDefault();
      state.meeting = {
        title: document.getElementById("mtgTitleInput").value.trim(),
        dateTime: document.getElementById("mtgDateTimeInput").value,
        zoomUrl: document.getElementById("mtgZoomUrlInput").value.trim(),
        agenda: document.getElementById("mtgAgendaInput").value.trim()
      };
      localStorage.setItem("weeklysync_meeting", JSON.stringify(state.meeting));
      renderMeetingCard();
      bootstrap.Modal.getInstance(modal)?.hide();
      markUnsaved(true);
      try {
        await syncWorkbookToJavaBackend();
        markUnsaved(false);
      } catch (_) {}
    });

    document.getElementById("modalDeleteMeetingBtn").addEventListener("click", async () => {
      await cancelScheduledMeeting();
      bootstrap.Modal.getInstance(modal)?.hide();
    });
  }

  const defaultDt = new Date(Date.now() + 24 * 60 * 60 * 1000).toISOString().slice(0, 16);
  document.getElementById("mtgTitleInput").value = state.meeting?.title || "CBE R26 Weekly Steering & WBS Review";
  document.getElementById("mtgDateTimeInput").value = state.meeting?.dateTime || defaultDt;
  document.getElementById("mtgZoomUrlInput").value = state.meeting?.zoomUrl || "";
  document.getElementById("mtgAgendaInput").value = state.meeting?.agenda || "";
  document.getElementById("modalDeleteMeetingBtn").classList.toggle("d-none", !state.meeting);

  bootstrap.Modal.getOrCreateInstance(modal).show();
}

function renderMeetingCard() {
  const titleEl = document.getElementById("meetingTitleDisplay");
  const dateEl = document.getElementById("meetingDateDisplay");
  const agendaEl = document.getElementById("meetingAgendaDisplay");
  const joinBtn = document.getElementById("joinZoomBtn");
  const copyBtn = document.getElementById("copyZoomBtn");
  const delBtn = document.getElementById("deleteMeetingBtn");
  const boxesEl = document.getElementById("meetingCountdownBoxes");

  const editable = canCurrentUserEdit();

  if (!state.meeting) {
    if (titleEl) titleEl.textContent = "No Upcoming Meeting Scheduled";
    if (dateEl) dateEl.textContent = "";
    if (agendaEl) agendaEl.textContent = "Manager or Developer can click Schedule to set the next Zoom review.";
    if (boxesEl) boxesEl.innerHTML = `<span class="badge text-bg-light border text-muted px-3 py-2">No Active Countdown</span>`;
    if (joinBtn) {
      joinBtn.href = "#";
      joinBtn.classList.add("disabled");
      joinBtn.innerHTML = '<i class="bi bi-camera-video"></i> No Meeting Scheduled';
    }
    copyBtn?.classList.add("d-none");
    delBtn?.classList.add("d-none");
    return;
  }

  if (titleEl) titleEl.textContent = state.meeting.title || "CBE R26 Weekly Review";
  if (agendaEl) agendaEl.textContent = state.meeting.agenda || "";
  if (dateEl && state.meeting.dateTime) {
    const dt = new Date(state.meeting.dateTime);
    dateEl.textContent = isNaN(dt) ? "" : dt.toLocaleString([], { dateStyle: "medium", timeStyle: "short" });
  }

  delBtn?.classList.toggle("d-none", !editable);

  if (joinBtn) {
    if (state.meeting.zoomUrl) {
      joinBtn.href = state.meeting.zoomUrl;
      joinBtn.classList.remove("disabled");
      joinBtn.innerHTML = '<i class="bi bi-camera-video-fill"></i> Join Zoom Meeting';
      copyBtn?.classList.remove("d-none");
    } else {
      joinBtn.href = "#";
      joinBtn.classList.add("disabled");
      joinBtn.innerHTML = '<i class="bi bi-camera-video"></i> Zoom Link Pending';
      copyBtn?.classList.add("d-none");
    }
  }
  updateCountdownTick();
}

function updateCountdownTick() {
  const boxesEl = document.getElementById("meetingCountdownBoxes");
  if (!boxesEl || !state.meeting?.dateTime) return;

  const targetMs = new Date(state.meeting.dateTime).getTime();
  const diff = targetMs - Date.now();
  if (isNaN(targetMs)) return;

  if (diff <= 0 && diff > -2 * 60 * 60 * 1000) {
    boxesEl.innerHTML = `<span class="badge text-bg-success px-3 py-2 fs-6"><i class="bi bi-broadcast me-1"></i> Meeting Live Now — Click Join Zoom</span>`;
    return;
  }

  if (diff <= -2 * 60 * 60 * 1000) {
    boxesEl.innerHTML = `<span class="badge text-bg-secondary px-3 py-2">Session Completed — Awaiting Next Schedule</span>`;
    return;
  }

  if (!document.getElementById("cdDays")) {
    boxesEl.innerHTML = `
      <div class="px-2 py-1 rounded bg-light border text-center" style="min-width: 52px;">
        <div id="cdDays" class="fw-bold cbe-purple-text fs-6">00</div>
        <div class="text-muted" style="font-size: 0.65rem;">DAYS</div>
      </div>
      <span class="fw-bold text-muted">:</span>
      <div class="px-2 py-1 rounded bg-light border text-center" style="min-width: 52px;">
        <div id="cdHours" class="fw-bold cbe-purple-text fs-6">00</div>
        <div class="text-muted" style="font-size: 0.65rem;">HRS</div>
      </div>
      <span class="fw-bold text-muted">:</span>
      <div class="px-2 py-1 rounded bg-light border text-center" style="min-width: 52px;">
        <div id="cdMins" class="fw-bold cbe-purple-text fs-6">00</div>
        <div class="text-muted" style="font-size: 0.65rem;">MIN</div>
      </div>
      <span class="fw-bold text-muted">:</span>
      <div class="px-2 py-1 rounded bg-light border text-center" style="min-width: 52px;">
        <div id="cdSecs" class="fw-bold text-danger fs-6">00</div>
        <div class="text-muted" style="font-size: 0.65rem;">SEC</div>
      </div>
    `;
  }

  const days = Math.floor(diff / (1000 * 60 * 60 * 24));
  const hours = Math.floor((diff / (1000 * 60 * 60)) % 24);
  const mins = Math.floor((diff / (1000 * 60)) % 60);
  const secs = Math.floor((diff / 1000) % 60);

  document.getElementById("cdDays").textContent = String(days).padStart(2, "0");
  document.getElementById("cdHours").textContent = String(hours).padStart(2, "0");
  document.getElementById("cdMins").textContent = String(mins).padStart(2, "0");
  document.getElementById("cdSecs").textContent = String(secs).padStart(2, "0");
}

function startMeetingCountdownLoop() {
  if (countdownTimer) clearInterval(countdownTimer);
  countdownTimer = setInterval(updateCountdownTick, 1000);
}

/* ==================== 6. VP / DIRECTOR / TEAM COMMENTS BOARD ==================== */

function injectCommentsSection() {
  const homeSec = document.getElementById("homeSection");
  if (!homeSec || document.getElementById("stakeholderCommentsCard")) return;

  const card = document.createElement("div");
  card.id = "stakeholderCommentsCard";
  card.className = "card mt-3 shadow-sm";
  card.innerHTML = `
    <div class="card-header bg-white py-2 px-3 d-flex align-items-center justify-content-between">
      <div class="fw-bold cbe-purple-text">
        <i class="bi bi-chat-left-text-fill me-2"></i>Executive &amp; Team Comments / Action Notes
      </div>
      <span id="commentsCountBadge" class="badge rounded-pill" style="background-color: #f6eef6; color: #842580;">0 Notes</span>
    </div>
    <div class="card-body p-3">
      <form id="postCommentForm" class="row g-2 mb-3">
        <div class="col-12 col-md-4">
          <select id="commentWbsRefSelect" class="form-select form-select-sm">
            <option value="General Program">General Program / All Workstreams</option>
          </select>
        </div>
        <div class="col-9 col-md-6">
          <input type="text" id="commentTextInput" class="form-control form-control-sm" placeholder="Write executive directive, review note, or blocker update..." required />
        </div>
        <div class="col-3 col-md-2">
          <button type="submit" class="btn btn-sm btn-cbe-primary w-100 fw-semibold">
            <i class="bi bi-send-fill"></i> Post
          </button>
        </div>
      </form>
      <div id="commentsFeedList" class="vstack gap-2" style="max-height: 280px; overflow-y: auto;"></div>
    </div>
  `;

  homeSec.appendChild(card);

  document.getElementById("postCommentForm").addEventListener("submit", async (e) => {
    e.preventDefault();
    if (!state.user) {
      alert("Please sign in first to post a comment.");
      return;
    }
    const text = document.getElementById("commentTextInput").value.trim();
    const wbsRef = document.getElementById("commentWbsRefSelect").value;
    if (!text) return;

    const newComment = {
      id: Date.now().toString(),
      author: state.user.name,
      role: state.user.role,
      wbsRef,
      text,
      createdAt: new Date().toISOString()
    };

    state.comments.unshift(newComment);
    localStorage.setItem("weeklysync_comments", JSON.stringify(state.comments));
    document.getElementById("commentTextInput").value = "";
    renderCommentsList();

    try {
      await syncWorkbookToJavaBackend();
    } catch (_) {}
  });
}

function populateCommentWbsDropdown() {
  const select = document.getElementById("commentWbsRefSelect");
  if (!select) return;
  const currentVal = select.value;
  const rawRows = state.sheets[state.activeSheet] || [];
  const taskCol = rawRows[0] ? Object.keys(rawRows[0])[0] : null;

  select.innerHTML = `<option value="General Program">General Program / Steering Review</option>`;
  if (taskCol) {
    rawRows.forEach((r) => {
      const title = String(r[taskCol] || "").trim();
      if (title) {
        const opt = document.createElement("option");
        opt.value = title;
        opt.textContent = title.length > 48 ? title.slice(0, 48) + "…" : title;
        select.appendChild(opt);
      }
    });
  }
  if ([...select.options].some((o) => o.value === currentVal)) {
    select.value = currentVal;
  }
}

function renderCommentsList() {
  const listEl = document.getElementById("commentsFeedList");
  const countBadge = document.getElementById("commentsCountBadge");
  if (!listEl) return;

  if (countBadge) {
    countBadge.textContent = `${state.comments.length} ${state.comments.length === 1 ? "Note" : "Notes"}`;
  }

  if (state.comments.length === 0) {
    listEl.innerHTML = `<div class="text-muted small text-center py-3">No executive or team comments posted yet. VPs, Directors, Managers, and Team Members can add notes above.</div>`;
    return;
  }

  listEl.innerHTML = "";
  state.comments.forEach((c, idx) => {
    const roleBadgeClass =
      c.role === "VP"
        ? "text-bg-warning text-dark"
        : c.role === "Manager"
        ? "text-bg-primary"
        : c.role === "Developer"
        ? "text-bg-dark"
        : "text-bg-secondary";

    const item = document.createElement("div");
    item.className = "p-2 px-3 rounded border bg-light";
    const canDelete = isDeveloperAdmin() || state.user?.name === c.author;

    item.innerHTML = `
      <div class="d-flex flex-wrap align-items-center justify-content-between gap-1 mb-1">
        <div class="d-flex flex-wrap align-items-center gap-2">
          <strong class="small text-dark">${c.author}</strong>
          <span class="badge ${roleBadgeClass}" style="font-size: 0.7rem;">${c.role}</span>
          <span class="badge bg-white text-dark border" style="font-size: 0.7rem;">${c.wbsRef || "General"}</span>
        </div>
        <div class="d-flex align-items-center gap-2">
          <span class="text-muted" style="font-size: 0.72rem;">${new Date(c.createdAt).toLocaleString([], { dateStyle: "short", timeStyle: "short" })}</span>
          ${
            canDelete
              ? `<button type="button" class="btn btn-link btn-sm text-danger p-0" data-del-comment="${idx}" title="Delete comment"><i class="bi bi-x-circle"></i></button>`
              : ""
          }
        </div>
      </div>
      <div class="small text-dark">${c.text}</div>
    `;

    item.querySelector("[data-del-comment]")?.addEventListener("click", async () => {
      state.comments.splice(idx, 1);
      localStorage.setItem("weeklysync_comments", JSON.stringify(state.comments));
      renderCommentsList();
      try {
        await syncWorkbookToJavaBackend();
      } catch (_) {}
    });

    listEl.appendChild(item);
  });
}

/* ==================== 7. AUTH, USER REGISTRY, WBS GRID & SYNC ==================== */

function renderExecBrief() {
  const briefEl = document.getElementById("execBriefText");
  if (briefEl) briefEl.textContent = state.execBrief;
}

function findRegisteredUser(usernameInput) {
  const clean = String(usernameInput || "").trim().toLowerCase();
  return state.usersRegistry.find((u) => u.username.trim().toLowerCase() === clean);
}

function saveUsersRegistryLocal() {
  localStorage.setItem("weeklysync_users_registry", JSON.stringify(state.usersRegistry));
}

function upgradeAuthModalUI() {
  const roleSelect = document.getElementById("loginRoleSelect");
  const pinGroup = document.getElementById("adminPinGroup");
  const nameInput = document.getElementById("loginNameInput");
  const pinInput = document.getElementById("adminPinInput");

  const roleWrapper = roleSelect?.closest("div");
  if (roleWrapper) roleWrapper.classList.add("d-none");

  if (nameInput) {
    nameInput.value = "";
    nameInput.placeholder = "Enter your Admin-assigned username (e.g. Sabona Tolasa)";
  }

  if (pinGroup) {
    pinGroup.classList.remove("d-none");
    const label = pinGroup.querySelector("label");
    if (label) label.textContent = `Password (Default initial password: ${DEFAULT_TEMP_PASSWORD})`;
  }

  if (pinInput) {
    pinInput.value = "";
    pinInput.placeholder = "Enter your password...";
    pinInput.required = true;
  }
}

function injectHeaderRefreshButton() {
  const switchBtn = document.getElementById("switchUserBtn");
  const container = switchBtn?.parentElement;
  if (!container || document.getElementById("mobileRefreshBtn")) return;

  switchBtn.innerHTML = '<i class="bi bi-box-arrow-right"></i> Switch User';

  const refreshBtn = document.createElement("button");
  refreshBtn.type = "button";
  refreshBtn.id = "mobileRefreshBtn";
  refreshBtn.className = "btn btn-sm btn-outline-cbe";
  refreshBtn.title = "Fetch latest published report, meeting & comments from cloud";
  refreshBtn.innerHTML = '<i class="bi bi-arrow-clockwise"></i> <span class="d-none d-sm-inline">Refresh</span>';
  refreshBtn.addEventListener("click", async () => {
    refreshBtn.disabled = true;
    refreshBtn.innerHTML = '<span class="spinner-border spinner-border-sm"></span>';
    await fetchLatestFromJavaBackend(true);
    refreshBtn.disabled = false;
    refreshBtn.innerHTML = '<i class="bi bi-arrow-clockwise"></i> <span class="d-none d-sm-inline">Refresh</span>';
  });

  container.insertBefore(refreshBtn, switchBtn);
}

function openUserManagementModal() {
  let modal = document.getElementById("userAdminModal");
  if (!modal) {
    modal = document.createElement("div");
    modal.id = "userAdminModal";
    modal.className = "modal fade";
    modal.tabIndex = -1;
    modal.innerHTML = `
      <div class="modal-dialog modal-lg modal-dialog-centered">
        <div class="modal-content">
          <div class="modal-header" style="background-color: #842580; color: #ffffff;">
            <h5 class="modal-title fw-bold"><i class="bi bi-people-fill me-2" style="color: #f2c94c;"></i>Authorized CBE Portal Users</h5>
            <button type="button" class="btn-close btn-close-white" data-bs-dismiss="modal"></button>
          </div>
          <div class="modal-body vstack gap-3">
            <div class="alert alert-light border small mb-0">
              Only users listed below can log in. All new accounts start with default password <strong>${DEFAULT_TEMP_PASSWORD}</strong> and are warned to change it on first login. Click <strong>Publish to Cloud</strong> after updating users.
            </div>
            <form id="createUserForm" class="row g-2 align-items-end">
              <div class="col-12 col-md-5">
                <label class="form-label small text-muted fw-semibold mb-1">Full Name / Username</label>
                <input type="text" id="newUsernameInput" class="form-control form-control-sm" placeholder="e.g. Netsi or Manager Name" required />
              </div>
              <div class="col-8 col-md-4">
                <label class="form-label small text-muted fw-semibold mb-1">Assigned Role</label>
                <select id="newUserRoleSelect" class="form-select form-select-sm">
                  <option value="Manager">Manager (Upload & Publish)</option>
                  <option value="VP">VP / Director (Executive Summary)</option>
                  <option value="Team Member">Team Member (Read-Only)</option>
                  <option value="Developer">Developer (Full Admin)</option>
                </select>
              </div>
              <div class="col-4 col-md-3">
                <button type="submit" class="btn btn-sm btn-cbe-primary w-100 fw-semibold">
                  <i class="bi bi-person-plus-fill"></i> Create User
                </button>
              </div>
            </form>
            <div class="table-responsive">
              <table class="table table-sm table-bordered align-middle mb-0">
                <thead class="table-light">
                  <tr>
                    <th>Username</th>
                    <th>Role</th>
                    <th>Password Status</th>
                    <th style="width: 150px;">Actions</th>
                  </tr>
                </thead>
                <tbody id="usersRegistryTableBody"></tbody>
              </table>
            </div>
          </div>
        </div>
      </div>
    `;
    document.body.appendChild(modal);

    document.getElementById("createUserForm").addEventListener("submit", (e) => {
      e.preventDefault();
      const username = document.getElementById("newUsernameInput").value.trim();
      const role = document.getElementById("newUserRoleSelect").value;
      if (!username) return;

      if (findRegisteredUser(username)) {
        alert("A user with that name already exists.");
        return;
      }

      state.usersRegistry.push({
        username,
        role,
        password: DEFAULT_TEMP_PASSWORD,
        mustChangePassword: true
      });
      saveUsersRegistryLocal();
      markUnsaved(true);
      document.getElementById("newUsernameInput").value = "";
      renderUsersRegistryTable();
    });
  }

  renderUsersRegistryTable();
  bootstrap.Modal.getOrCreateInstance(modal).show();
}

function renderUsersRegistryTable() {
  const tbody = document.getElementById("usersRegistryTableBody");
  if (!tbody) return;

  tbody.innerHTML = "";
  state.usersRegistry.forEach((u, idx) => {
    const tr = document.createElement("tr");
    const statusBadge = u.mustChangePassword
      ? `<span class="badge text-bg-warning">Default (${DEFAULT_TEMP_PASSWORD})</span>`
      : `<span class="badge text-bg-success">Custom Password Set</span>`;

    tr.innerHTML = `
      <td class="fw-semibold">${u.username}</td>
      <td>${u.role}</td>
      <td>${statusBadge}</td>
      <td class="d-flex gap-1">
        <button type="button" class="btn btn-sm btn-outline-cbe py-0 px-2" data-reset-idx="${idx}" title="Reset to ${DEFAULT_TEMP_PASSWORD}">Reset</button>
        ${
          u.username.toLowerCase() !== "sabona tolasa"
            ? `<button type="button" class="btn btn-sm btn-outline-danger py-0 px-2" data-del-idx="${idx}" title="Remove User"><i class="bi bi-trash"></i></button>`
            : ""
        }
      </td>
    `;

    tr.querySelector("[data-reset-idx]")?.addEventListener("click", () => {
      state.usersRegistry[idx].password = DEFAULT_TEMP_PASSWORD;
      state.usersRegistry[idx].mustChangePassword = true;
      saveUsersRegistryLocal();
      markUnsaved(true);
      renderUsersRegistryTable();
    });

    tr.querySelector("[data-del-idx]")?.addEventListener("click", () => {
      if (confirm(`Remove access for ${u.username}?`)) {
        state.usersRegistry.splice(idx, 1);
        saveUsersRegistryLocal();
        markUnsaved(true);
        renderUsersRegistryTable();
      }
    });

    tbody.appendChild(tr);
  });
}

function startMobileAutoRefresh() {
  if (autoRefreshTimer) clearInterval(autoRefreshTimer);
  autoRefreshTimer = setInterval(() => {
    if (!state.hasUnsavedChanges && document.visibilityState === "visible") {
      fetchLatestFromJavaBackend(true);
    }
  }, 30000);

  document.addEventListener("visibilitychange", () => {
    if (document.visibilityState === "visible" && !state.hasUnsavedChanges) {
      fetchLatestFromJavaBackend(true);
    }
  });
}

function injectWbsFilterBar() {
  const searchInput = document.getElementById("tableSearchInput");
  const toolbarContainer = searchInput?.closest(".d-flex.flex-wrap.align-items-center.gap-2");
  if (!toolbarContainer || document.getElementById("wbsFilterGroup")) return;

  const group = document.createElement("div");
  group.id = "wbsFilterGroup";
  group.className = "btn-group btn-group-sm";
  group.setAttribute("role", "group");
  group.innerHTML = `
    <button type="button" class="btn btn-outline-cbe active" data-wbs-filter="all">All</button>
    <button type="button" class="btn btn-outline-cbe" data-wbs-filter="summary">Summary (L1–L3)</button>
    <button type="button" class="btn btn-outline-danger" data-wbs-filter="delayed">Behind Plan</button>
  `;

  group.querySelectorAll("button").forEach((btn) => {
    btn.addEventListener("click", () => {
      group.querySelectorAll("button").forEach((b) => b.classList.remove("active"));
      btn.classList.add("active");
      state.viewFilter = btn.dataset.wbsFilter;
      renderActiveTable();
    });
  });

  const loadSampleBtn = document.createElement("button");
  loadSampleBtn.type = "button";
  loadSampleBtn.id = "loadSampleBtn";
  loadSampleBtn.className = "btn btn-sm btn-outline-secondary";
  loadSampleBtn.innerHTML = '<i class="bi bi-arrow-counterclockwise"></i> Load Sample Plan';
  loadSampleBtn.addEventListener("click", () => {
    state.sheets["Program Plan"] = getDefaultStarterWorkbook()["Program Plan"];
    state.activeSheet = "Program Plan";
    state.collapsedNodes.clear();
    markUnsaved(true);
    renderWorkspace();
  });

  toolbarContainer.prepend(loadSampleBtn);
  toolbarContainer.prepend(group);
}

function showPasswordWarningBanner() {
  let banner = document.getElementById("passwordChangeBanner");
  const homeSec = document.getElementById("homeSection");
  if (!homeSec || !state.user) return;

  const account = findRegisteredUser(state.user.name);
  if (!account || !account.mustChangePassword) {
    banner?.remove();
    return;
  }

  if (!banner) {
    banner = document.createElement("div");
    banner.id = "passwordChangeBanner";
    banner.className =
      "alert alert-warning d-flex flex-wrap align-items-center justify-content-between gap-2 py-2 px-3 mb-3 border-warning shadow-sm";
    homeSec.prepend(banner);
  }

  banner.innerHTML = `
    <div class="d-flex align-items-center gap-2 small">
      <i class="bi bi-shield-exclamation fs-5 text-warning"></i>
      <span><strong>Security Warning:</strong> You are using the default password (<code>${DEFAULT_TEMP_PASSWORD}</code>). Change your password now so others cannot access your account.</span>
    </div>
    <button type="button" id="changePasswordNowBtn" class="btn btn-sm btn-warning fw-semibold">
      <i class="bi bi-key-fill"></i> Change Password Now
    </button>
  `;

  document.getElementById("changePasswordNowBtn")?.addEventListener("click", async () => {
    const newPass = prompt(`Enter a new personal password for ${account.username} (minimum 4 characters):`);
    if (!newPass || newPass.trim().length < 4) {
      alert("Password must be at least 4 characters.");
      return;
    }
    if (newPass.trim() === DEFAULT_TEMP_PASSWORD) {
      alert("New password must be different from the default password.");
      return;
    }
    account.password = newPass.trim();
    account.mustChangePassword = false;
    saveUsersRegistryLocal();
    banner.remove();

    try {
      await syncWorkbookToJavaBackend();
    } catch (_) {}
    alert("Your password has been updated and synced.");
  });
}

function normalizeSheetsMap(rawSheets) {
  const normalized = {};
  for (const [sheetName, sheetVal] of Object.entries(rawSheets || {})) {
    const rows = Array.isArray(sheetVal) ? sheetVal : (sheetVal?.rows || []);
    if (sheetName === USERS_SHEET_KEY) {
      if (rows.length > 0) {
        state.usersRegistry = rows;
        saveUsersRegistryLocal();
      }
      continue;
    }
    if (sheetName === META_SHEET_KEY) {
      if (rows[0]) {
        if (rows[0].execBrief) {
          state.execBrief = rows[0].execBrief;
          localStorage.setItem("weeklysync_exec_brief", state.execBrief);
          renderExecBrief();
        }
        if ("meeting" in rows[0]) {
          state.meeting = rows[0].meeting;
          if (state.meeting) {
            localStorage.setItem("weeklysync_meeting", JSON.stringify(state.meeting));
          } else {
            localStorage.removeItem("weeklysync_meeting");
          }
          renderMeetingCard();
        }
      }
      continue;
    }
    if (sheetName === COMMENTS_SHEET_KEY) {
      state.comments = rows;
      localStorage.setItem("weeklysync_comments", JSON.stringify(state.comments));
      renderCommentsList();
      continue;
    }
    normalized[sheetName] = rows;
  }
  return normalized;
}

function setSyncStatus(label, variantClass = "text-bg-secondary") {
  const badge = document.getElementById("syncStatusBadge");
  const text = document.getElementById("syncStatusText");
  if (badge) badge.className = `badge rounded-pill ${variantClass} d-flex align-items-center gap-1`;
  if (text) text.textContent = label;
}

function applyRemoteWorkbook(remotePayload) {
  const normalized = normalizeSheetsMap(remotePayload.sheets);
  if (Object.keys(normalized).length === 0) return;

  state.sheets = normalized;
  if (!state.sheets[state.activeSheet]) {
    state.activeSheet = Object.keys(state.sheets)[0];
  }
  const updatedEl = document.getElementById("kpiUpdated");
  if (updatedEl && remotePayload.updatedAt) {
    updatedEl.textContent = new Date(remotePayload.updatedAt).toLocaleString();
  }
  markUnsaved(false);
  renderWorkspace();
}

async function fetchLatestFromJavaBackend(bustCache = false) {
  try {
    setSyncStatus("Syncing...", "text-bg-warning");
    const url = bustCache ? `${JAVA_API_BASE}/latest?t=${Date.now()}` : `${JAVA_API_BASE}/latest`;
    const res = await fetch(url, { cache: "no-store" });
    if (res.status === 200) {
      const data = await res.json();
      if (data && data.sheets && Object.keys(data.sheets).length > 0) {
        applyRemoteWorkbook(data);
      }
    }
    setSyncStatus("Synced", "text-bg-success");
  } catch (err) {
    console.warn("Java backend waking up or unreachable; using local/Firestore state.", err);
    setSyncStatus("Offline / Local", "text-bg-secondary");
  }
}

async function syncWorkbookToJavaBackend(file = null) {
  const headers = {
    "X-User-Role": state.user?.role || "Developer",
    "X-User-Name": state.user?.name || "Sabona Tolasa"
  };

  if (file) {
    const formData = new FormData();
    formData.append("file", file);
    const res = await fetch(`${JAVA_API_BASE}/upload`, {
      method: "POST",
      headers,
      body: formData
    });
    if (!res.ok) throw new Error(`Backend upload failed: ${res.status}`);
    const data = await res.json();
    return { ...data, sheets: normalizeSheetsMap(data.sheets) };
  }

  const wrappedSheets = {};
  for (const [sheetName, rows] of Object.entries(state.sheets)) {
    wrappedSheets[sheetName] = { rows };
  }
  wrappedSheets[USERS_SHEET_KEY] = { rows: state.usersRegistry };
  wrappedSheets[META_SHEET_KEY] = { rows: [{ execBrief: state.execBrief, meeting: state.meeting }] };
  wrappedSheets[COMMENTS_SHEET_KEY] = { rows: state.comments };

  const res = await fetch(JAVA_API_BASE, {
    method: "POST",
    headers: {
      ...headers,
      "Content-Type": "application/json"
    },
    body: JSON.stringify({
      updatedBy: state.user?.name || "Sabona Tolasa",
      updatedAt: new Date().toISOString(),
      sheets: wrappedSheets
    })
  });
  if (!res.ok) throw new Error(`Backend publish failed: ${res.status}`);
  const data = await res.json();
  return { ...data, sheets: normalizeSheetsMap(data.sheets) };
}

function canCurrentUserEdit() {
  return state.user?.role === "Developer" || state.user?.role === "Manager";
}

function isDeveloperAdmin() {
  return state.user?.role === "Developer";
}

function applySessionUI() {
  if (authModalInstance) authModalInstance.hide();

  const userBadge = document.getElementById("currentUserBadge");
  if (userBadge) userBadge.textContent = `${state.user.name} (${state.user.role})`;

  const editable = canCurrentUserEdit();
  document.getElementById("adminToolbar")?.classList.toggle("d-none", !editable);
  document.getElementById("editBriefBtn")?.classList.toggle("d-none", !editable);
  document.getElementById("scheduleMeetingBtn")?.classList.toggle("d-none", !editable);
  document.getElementById("deleteMeetingBtn")?.classList.toggle("d-none", !editable || !state.meeting);
  document.getElementById("manageUsersBtn")?.classList.toggle("d-none", !isDeveloperAdmin());
  document.getElementById("loadSampleBtn")?.classList.toggle("d-none", !editable);

  if (state.user.role === "VP") {
    state.viewFilter = "summary";
  } else {
    state.viewFilter = "all";
  }
  document.querySelectorAll("#wbsFilterGroup button").forEach((b) => {
    b.classList.toggle("active", b.dataset.wbsFilter === state.viewFilter);
  });

  const roleHint = document.getElementById("roleHintText");
  if (roleHint) {
    roleHint.textContent = editable
      ? `${state.user.role} mode — click cells to edit, pick Start/Finish dates from calendar, or "+ Sub" to nest sub-activities.`
      : `${state.user.role} read-only view — click "Click to See Details" on any summary row to inspect milestones and activities.`;
  }

  showPasswordWarningBanner();
  renderWorkspace();
}

function markUnsaved(flag) {
  state.hasUnsavedChanges = flag;
  if (flag) {
    setSyncStatus("Unsaved changes", "text-bg-warning");
  } else {
    setSyncStatus("Synced", "text-bg-success");
  }
}

function renderWorkspace() {
  renderSheetTabs();
  renderActiveTable();
  updateKpiCards();
  populateCommentWbsDropdown();
}

function renderSheetTabs() {
  const sheetTabsList = document.getElementById("sheetTabsList");
  if (!sheetTabsList) return;

  sheetTabsList.innerHTML = "";
  Object.keys(state.sheets).forEach((sheetName) => {
    const li = document.createElement("li");
    li.className = "nav-item";

    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = `nav-link btn-sm ${sheetName === state.activeSheet ? "active" : ""}`;
    btn.textContent = sheetName;
    btn.onclick = () => {
      state.activeSheet = sheetName;
      state.collapsedNodes.clear();
      renderWorkspace();
    };

    li.appendChild(btn);
    sheetTabsList.appendChild(li);
  });
}

function isAncestorCollapsed(node, allNodes) {
  let p = node.parentIndex;
  while (p !== -1) {
    if (state.collapsedNodes.has(p)) return true;
    p = allNodes[p].parentIndex;
  }
  return false;
}

function countDirectChildren(parentIdx, allNodes) {
  return allNodes.filter((n) => n.parentIndex === parentIdx).length;
}

function parseDurationDays(durText) {
  const num = parseFloat(String(durText || "").replace(/[^0-9.]/g, ""));
  return !isNaN(num) && num > 0 ? num : 1;
}

function recalculateMainTaskRollups(rawRows) {
  const wbsNodes = analyzeWbsRows(rawRows);
  if (wbsNodes.length === 0) return wbsNodes;

  const durCol = Object.keys(rawRows[0] || {}).find((k) => /duration/i.test(k));

  for (let i = wbsNodes.length - 1; i >= 0; i--) {
    const node = wbsNodes[i];
    if (!node.hasChildren || !node.actualCol) continue;

    const directChildren = wbsNodes.filter((c) => c.parentIndex === i);
    if (directChildren.length === 0) continue;

    let totalWeight = 0;
    let weightedActual = 0;
    let weightedPlan = 0;
    let hasPlan = false;

    directChildren.forEach((child) => {
      const w = durCol ? parseDurationDays(child.row[durCol]) : 1;
      const act = !isNaN(child.actualNum) ? child.actualNum : 0;
      weightedActual += act * w;
      totalWeight += w;

      if (!isNaN(child.planNum)) {
        weightedPlan += child.planNum * w;
        hasPlan = true;
      }
    });

    if (totalWeight > 0) {
      const computedActual = +(weightedActual / totalWeight).toFixed(1);
      node.actualNum = computedActual;
      node.row[node.actualCol] = `${computedActual}%`;

      if (hasPlan && node.planCol) {
        const computedPlan = +(weightedPlan / totalWeight).toFixed(1);
        node.planNum = computedPlan;
        node.row[node.planCol] = `${computedPlan}%`;
        node.variance = +(computedActual - computedPlan).toFixed(1);
      }
    }
  }

  return wbsNodes;
}

function renderActiveTable() {
  const gridHead = document.getElementById("gridHead");
  const gridBody = document.getElementById("gridBody");
  if (!gridHead || !gridBody) return;

  const rawRows = state.sheets[state.activeSheet] || [];
  const wbsNodes = recalculateMainTaskRollups(rawRows);
  const editable = canCurrentUserEdit();
  const columns = rawRows.length > 0 ? Object.keys(rawRows[0]) : [];
  const hasVarianceData = wbsNodes.some((n) => n.variance !== null);

  const durCol = columns.find((k) => /duration/i.test(k));
  const startCol = columns.find((k) => /^start/i.test(k));
  const finishCol = columns.find((k) => /^finish|^end/i.test(k));

  gridHead.innerHTML = "";
  const headRow = document.createElement("tr");
  columns.forEach((col) => {
    const th = document.createElement("th");
    // Display "Duration (Days)" at top when column is Duration
    th.textContent = col === durCol && !/days/i.test(col) ? `${col} (Days)` : col;
    headRow.appendChild(th);
  });
  if (hasVarianceData) {
    const varTh = document.createElement("th");
    varTh.textContent = "Status / Variance";
    headRow.appendChild(varTh);
  }
  if (editable) {
    const actionTh = document.createElement("th");
    actionTh.textContent = "Actions";
    actionTh.style.width = "115px";
    headRow.appendChild(actionTh);
  }
  gridHead.appendChild(headRow);

  gridBody.innerHTML = "";
  const query = state.searchQuery.toLowerCase().trim();
  let visibleCount = 0;

  wbsNodes.forEach((node) => {
    const rowObj = node.row;
    const rowValues = Object.values(rowObj).map((v) => String(v).toLowerCase());

    if (query && !rowValues.some((val) => val.includes(query))) return;
    if (!query && state.viewFilter === "summary" && node.level > 2) return;
    if (!query && state.viewFilter === "delayed" && !(node.variance !== null && node.variance < 0)) return;
    if (!query && state.viewFilter === "all" && isAncestorCollapsed(node, wbsNodes)) return;

    visibleCount++;
    const tr = document.createElement("tr");

    if (node.hasChildren) {
      tr.classList.add("wbs-parent-row");
    } else if (node.variance !== null && node.variance < 0) {
      tr.classList.add("wbs-delayed-row");
    }

    columns.forEach((col) => {
      const td = document.createElement("td");
      const cellText = rowObj[col] ?? "";

      if (col === node.taskCol) {
        const wrapper = document.createElement("div");
        wrapper.className = "d-flex flex-wrap align-items-center justify-content-between gap-2";
        wrapper.style.paddingLeft = `${node.level * 16}px`;

        const leftGroup = document.createElement("div");
        leftGroup.className = "d-flex align-items-center gap-1";

        const isCollapsed = state.collapsedNodes.has(node.index);
        const childCount = node.hasChildren ? countDirectChildren(node.index, wbsNodes) : 0;

        if (node.hasChildren) {
          const arrowSpan = document.createElement("span");
          arrowSpan.className = "cbe-purple-text fw-bold";
          arrowSpan.style.width = "16px";
          arrowSpan.textContent = isCollapsed || state.viewFilter === "summary" ? "▸" : "▾";
          leftGroup.appendChild(arrowSpan);
        } else {
          const spacer = document.createElement("span");
          spacer.style.display = "inline-block";
          spacer.style.width = "16px";
          spacer.className = "text-muted small";
          spacer.textContent = node.level > 0 ? "•" : "";
          leftGroup.appendChild(spacer);
        }

        const textSpan = document.createElement("span");
        textSpan.textContent = String(cellText).trim();
        if (editable) {
          textSpan.contentEditable = "true";
          textSpan.addEventListener("blur", () => {
            const updatedText = textSpan.textContent.trim();
            if (state.sheets[state.activeSheet][node.index][col] !== updatedText) {
              state.sheets[state.activeSheet][node.index][col] = updatedText;
              markUnsaved(true);
              renderWorkspace();
            }
          });
        }
        leftGroup.appendChild(textSpan);
        wrapper.appendChild(leftGroup);

        if (node.hasChildren && !query) {
          const detailBtn = document.createElement("button");
          detailBtn.type = "button";
          const showingDetails = state.viewFilter === "all" && !isCollapsed;
          detailBtn.className = `btn btn-sm py-0 px-2 ${
            showingDetails ? "btn-outline-secondary" : "btn-cbe-primary"
          }`;
          detailBtn.style.fontSize = "0.75rem";
          detailBtn.title = "Click here if you want to see child milestones and activities";
          detailBtn.innerHTML = showingDetails
            ? `<i class="bi bi-chevron-up"></i> Hide Details`
            : `<i class="bi bi-eye"></i> Click to See Details (${childCount})`;

          detailBtn.onclick = () => {
            if (state.viewFilter !== "all") {
              state.viewFilter = "all";
              document.querySelectorAll("#wbsFilterGroup button").forEach((b) => {
                b.classList.toggle("active", b.dataset.wbsFilter === "all");
              });
              state.collapsedNodes.delete(node.index);
            } else if (isCollapsed) {
              state.collapsedNodes.delete(node.index);
            } else {
              state.collapsedNodes.add(node.index);
            }
            renderActiveTable();
          };
          wrapper.appendChild(detailBtn);
        }

        td.appendChild(wrapper);
      } else if (col === node.actualCol && !isNaN(node.actualNum)) {
        const barColor =
          node.actualNum === 100
            ? "bg-success"
            : node.variance !== null && node.variance < 0
            ? "bg-danger"
            : "bg-primary";

        const wrap = document.createElement("div");
        wrap.className = "d-flex align-items-center gap-2";
        wrap.style.minWidth = "105px";

        const pctSpan = document.createElement("span");
        pctSpan.className = `fw-semibold ${node.actualNum === 100 ? "text-success" : ""}`;
        pctSpan.textContent = cellText;

        if (editable) {
          pctSpan.contentEditable = "true";
          pctSpan.style.minWidth = "38px";
          pctSpan.style.cursor = "text";
          pctSpan.title = "Click to edit completion %";
          attachZeroAutoClear(pctSpan);

          pctSpan.addEventListener("keydown", (e) => {
            if (e.key === "Enter") {
              e.preventDefault();
              pctSpan.blur();
            }
          });
          pctSpan.addEventListener("blur", () => {
            const raw = pctSpan.textContent.trim().replace("%", "");
            const num = raw === "" ? 0 : parseFloat(raw);
            const formatted = !isNaN(num) ? `${Math.min(100, Math.max(0, num))}%` : "0%";
            pctSpan.textContent = formatted;
            if (state.sheets[state.activeSheet][node.index][col] !== formatted) {
              state.sheets[state.activeSheet][node.index][col] = formatted;
              markUnsaved(true);
              renderWorkspace();
            }
          });
        }

        const progWrap = document.createElement("div");
        progWrap.className = "progress flex-grow-1";
        progWrap.style.height = "6px";
        progWrap.innerHTML = `<div class="progress-bar ${barColor}" style="width: ${Math.min(100, Math.max(0, node.actualNum))}%"></div>`;

        wrap.appendChild(pctSpan);
        wrap.appendChild(progWrap);
        td.appendChild(wrap);
      } else if (editable && (col === startCol || col === finishCol)) {
        // Calendar / Local Date Picker for Start & Finish
        const isoVal = parseMsProjectDateToIso(cellText);
        const dateWrap = document.createElement("div");
        dateWrap.className = "d-flex align-items-center gap-1";

        const labelSpan = document.createElement("span");
        labelSpan.className = "text-nowrap";
        labelSpan.textContent = cellText || "Pick date";
        labelSpan.style.cursor = "pointer";

        const dateInput = document.createElement("input");
        dateInput.type = "date";
        dateInput.value = isoVal;
        dateInput.className = "form-control form-control-sm py-0 px-1";
        dateInput.style.width = "128px";
        dateInput.style.fontSize = "0.78rem";
        dateInput.title = "Select date from calendar";

        dateInput.addEventListener("change", () => {
          const formattedDate = formatIsoToMsProjectDate(dateInput.value);
          state.sheets[state.activeSheet][node.index][col] = formattedDate;

          // Auto-calculate Duration (Days) if both Start and Finish are valid dates
          if (durCol && startCol && finishCol) {
            const sIso = parseMsProjectDateToIso(state.sheets[state.activeSheet][node.index][startCol]);
            const fIso = parseMsProjectDateToIso(state.sheets[state.activeSheet][node.index][finishCol]);
            if (sIso && fIso) {
              const diffDays = Math.max(1, Math.round((new Date(fIso) - new Date(sIso)) / (1000 * 60 * 60 * 24)) + 1);
              state.sheets[state.activeSheet][node.index][durCol] = String(diffDays);
            }
          }

          markUnsaved(true);
          renderWorkspace();
        });

        dateWrap.appendChild(dateInput);
        td.appendChild(dateWrap);
      } else if (col === durCol) {
        // Show pure numeric days (since "Duration (Days)" is in the header)
        const cleanDays = formatDurationNumber(cellText);
        td.textContent = cleanDays;
        if (editable) {
          td.contentEditable = "true";
          attachZeroAutoClear(td);
          td.addEventListener("keydown", (e) => {
            if (e.key === "Enter") {
              e.preventDefault();
              td.blur();
            }
          });
          td.addEventListener("blur", () => {
            const cleaned = formatDurationNumber(td.textContent) || "0";
            td.textContent = cleaned;
            if (String(state.sheets[state.activeSheet][node.index][col]) !== cleaned) {
              state.sheets[state.activeSheet][node.index][col] = cleaned;
              markUnsaved(true);
              renderWorkspace();
            }
          });
        }
      } else {
        td.textContent = cellText;
        if (col === node.planCol) {
          td.classList.add("fw-semibold");
          if (node.variance !== null && node.variance < 0) td.classList.add("text-danger");
        }

        if (editable) {
          td.contentEditable = "true";
          attachZeroAutoClear(td);
          td.addEventListener("keydown", (e) => {
            if (e.key === "Enter") {
              e.preventDefault();
              td.blur();
            }
          });
          td.addEventListener("blur", () => {
            const rawVal = td.textContent.trim();
            let parsedVal =
              rawVal !== "" && !rawVal.endsWith("%") && !isNaN(Number(rawVal)) ? Number(rawVal) : rawVal;
            if (col === node.planCol) {
              const num = rawVal === "" ? 0 : parseFloat(rawVal.replace("%", ""));
              parsedVal = !isNaN(num) ? `${Math.min(100, Math.max(0, num))}%` : "0%";
            }
            if (state.sheets[state.activeSheet][node.index][col] !== parsedVal) {
              state.sheets[state.activeSheet][node.index][col] = parsedVal;
              markUnsaved(true);
              renderWorkspace();
            }
          });
        }
      }

      tr.appendChild(td);
    });

    if (hasVarianceData) {
      const statusTd = document.createElement("td");
      if (node.actualNum === 100 && node.planNum === 100) {
        statusTd.innerHTML = `<span class="badge text-bg-success">Completed</span>`;
      } else if (node.variance !== null && node.variance < 0) {
        statusTd.innerHTML = `<span class="badge text-bg-danger">Behind (${node.variance}%)</span>`;
      } else if (node.variance !== null && node.variance > 0) {
        statusTd.innerHTML = `<span class="badge text-bg-info">Ahead (+${node.variance}%)</span>`;
      } else {
        statusTd.innerHTML = `<span class="badge text-bg-secondary">Scheduled</span>`;
      }
      tr.appendChild(statusTd);
    }

    if (editable) {
      const actionTd = document.createElement("td");
      actionTd.className = "text-nowrap";

      const subBtn = document.createElement("button");
      subBtn.type = "button";
      subBtn.className = "btn btn-sm btn-outline-cbe py-0 px-1 me-1";
      subBtn.style.fontSize = "0.72rem";
      subBtn.title = "Add child sub-activity directly underneath this milestone";
      subBtn.innerHTML = '<i class="bi bi-node-plus"></i> Sub';
      subBtn.onclick = () => addSubActivityUnderNode(node, wbsNodes);

      const delBtn = document.createElement("button");
      delBtn.type = "button";
      delBtn.className = "btn btn-sm btn-outline-danger py-0 px-1";
      delBtn.title = "Delete row";
      delBtn.innerHTML = '<i class="bi bi-trash"></i>';
      delBtn.onclick = () => {
        state.sheets[state.activeSheet].splice(node.index, 1);
        markUnsaved(true);
        renderWorkspace();
      };

      actionTd.appendChild(subBtn);
      actionTd.appendChild(delBtn);
      tr.appendChild(actionTd);
    }

    gridBody.appendChild(tr);
  });

  const metaEl = document.getElementById("activeSheetMeta");
  if (metaEl) {
    metaEl.textContent = `Showing ${visibleCount} of ${rawRows.length} WBS items`;
  }
}

function updateKpiCards() {
  const sheetNames = Object.keys(state.sheets);
  const rawRows = state.sheets[state.activeSheet] || [];
  const wbsNodes = recalculateMainTaskRollups(rawRows);

  const kpiSheets = document.getElementById("kpiSheets");
  const kpiRows = document.getElementById("kpiRows");
  if (kpiSheets) kpiSheets.textContent = sheetNames.length;
  if (kpiRows) kpiRows.textContent = rawRows.length;

  const kpiNumericSum = document.getElementById("kpiNumericSum");
  const kpiLabel = kpiNumericSum?.previousElementSibling;

  const mainTasks = wbsNodes.filter((n) => n.level === 0 && !isNaN(n.actualNum));
  if (mainTasks.length > 0 && kpiNumericSum) {
    const durCol = Object.keys(rawRows[0] || {}).find((k) => /duration/i.test(k));
    let totalWeight = 0;
    let weightedActual = 0;
    let weightedPlan = 0;
    let hasPlan = false;

    mainTasks.forEach((task) => {
      const w = durCol ? parseDurationDays(task.row[durCol]) : 1;
      weightedActual += task.actualNum * w;
      totalWeight += w;

      if (!isNaN(task.planNum)) {
        weightedPlan += task.planNum * w;
        hasPlan = true;
      }
    });

    const overallActual = +(weightedActual / totalWeight).toFixed(1);
    const overallPlan = hasPlan ? +(weightedPlan / totalWeight).toFixed(1) : NaN;
    const delayedCount = wbsNodes.filter((n) => !n.hasChildren && n.variance !== null && n.variance < 0).length;

    if (kpiLabel) {
      kpiLabel.textContent = `Program Progress (${mainTasks.length} Main ${mainTasks.length === 1 ? "Task" : "Tasks"})`;
    }
    const planPart = !isNaN(overallPlan) ? `<span class="fs-6 text-muted">/ ${overallPlan}%</span>` : "";
    const behindBadge =
      delayedCount > 0 ? `<span class="badge text-bg-danger fs-6 ms-1">${delayedCount} Behind</span>` : "";
    kpiNumericSum.innerHTML = `${overallActual}% ${planPart} ${behindBadge}`;
    return;
  }

  let sum = 0;
  if (rawRows.length > 0) {
    const numericCol = Object.keys(rawRows[0]).find((k) => typeof rawRows[0][k] === "number");
    if (numericCol) {
      sum = rawRows.reduce((acc, r) => acc + (Number(r[numericCol]) || 0), 0);
      if (kpiLabel) kpiLabel.textContent = `Total ${numericCol}`;
    }
  }
  if (kpiNumericSum) kpiNumericSum.textContent = sum.toLocaleString();
}

function bindEvents() {
  document.querySelectorAll("[data-nav-target]").forEach((navEl) => {
    navEl.addEventListener("click", (e) => {
      e.preventDefault();
      const targetId = navEl.getAttribute("data-nav-target");
      document.querySelectorAll(".portal-view").forEach((sec) => {
        sec.classList.toggle("d-none", sec.id !== targetId);
      });
      document.querySelectorAll(".cbe-nav-link").forEach((link) => {
        link.classList.toggle("active", link.getAttribute("data-nav-target") === targetId);
      });
    });
  });

  document.getElementById("editBriefBtn")?.addEventListener("click", () => {
    const updated = prompt("Enter weekly executive summary / blocker note for VPs & Directors:", state.execBrief);
    if (updated && updated.trim()) {
      state.execBrief = updated.trim();
      localStorage.setItem("weeklysync_exec_brief", state.execBrief);
      renderExecBrief();
      markUnsaved(true);
    }
  });

  const loginForm = document.getElementById("loginForm");
  loginForm?.addEventListener("submit", (e) => {
    e.preventDefault();
    const enteredName = document.getElementById("loginNameInput").value.trim();
    const enteredPass = document.getElementById("adminPinInput")?.value.trim() || "";

    const matchedUser = findRegisteredUser(enteredName);
    if (!matchedUser) {
      alert("Access Denied: Your username has not been created by the Admin yet.");
      return;
    }

    if (enteredPass !== matchedUser.password) {
      alert(`Incorrect password. If this is your first login, use the default password: ${DEFAULT_TEMP_PASSWORD}`);
      return;
    }

    state.user = { name: matchedUser.username, role: matchedUser.role };
    localStorage.setItem("weeklysync_session", JSON.stringify(state.user));
    applySessionUI();
  });

  document.getElementById("excelFileInput")?.addEventListener("change", async (e) => {
    const file = e.target.files[0];
    if (!file) return;
    const uploadedSheets = await parseExcelFile(file);
    state.sheets = { ...state.sheets, ...uploadedSheets };
    state.activeSheet = Object.keys(uploadedSheets)[0];
    state.collapsedNodes.clear();
    markUnsaved(true);
    renderWorkspace();

    try {
      const apiRes = await syncWorkbookToJavaBackend(file);
      if (apiRes && apiRes.sheets) {
        applyRemoteWorkbook(apiRes);
      }
    } catch (err) {
      console.warn("Local parse succeeded; click Publish to Cloud to sync.", err);
    }
    e.target.value = "";
  });

  document.getElementById("addRowBtn")?.addEventListener("click", addTopLevelTaskRow);

  document.getElementById("addSheetBtn")?.addEventListener("click", () => {
    const name = prompt("Enter new sheet tab name:");
    if (!name || !name.trim()) return;
    const cleanName = name.trim();
    if (state.sheets[cleanName]) {
      alert(`Sheet "${cleanName}" already exists.`);
      return;
    }
    state.sheets[cleanName] = [
      {
        "Task Name": "1 New Workstream",
        "Duration": "10",
        "Start": "Mon 12/1/26",
        "Finish": "Fri 12/12/26",
        "% Compl": "0%",
        "%Plan complete": "0%"
      }
    ];
    state.activeSheet = cleanName;
    markUnsaved(true);
    renderWorkspace();
  });

  document.getElementById("publishCloudBtn")?.addEventListener("click", async () => {
    const btn = document.getElementById("publishCloudBtn");
    btn.disabled = true;
    btn.innerHTML = '<span class="spinner-border spinner-border-sm me-1"></span> Publishing...';
    try {
      let updatedAt = new Date().toISOString();
      let synced = false;

      try {
        const apiRes = await syncWorkbookToJavaBackend();
        if (apiRes?.updatedAt) updatedAt = apiRes.updatedAt;
        synced = true;
      } catch (apiErr) {
        console.warn("Java backend sync failed:", apiErr);
      }

      try {
        const fbRes = await publishWorkbookToFirestore(state, state.user.name);
        if (fbRes?.updatedAt) updatedAt = fbRes.updatedAt;
        synced = true;
      } catch (fbErr) {
        console.warn("Firestore sync skipped:", fbErr);
      }

      if (synced) {
        const updatedEl = document.getElementById("kpiUpdated");
        if (updatedEl) updatedEl.textContent = new Date(updatedAt).toLocaleString();
        markUnsaved(false);
      } else {
        alert("Cloud server is waking up. Wait 30 seconds and click Publish to Cloud again.");
      }
    } finally {
      btn.disabled = false;
      btn.innerHTML = '<i class="bi bi-cloud-arrow-up-fill"></i> Publish to Cloud';
    }
  });

  document.getElementById("tableSearchInput")?.addEventListener("input", (e) => {
    state.searchQuery = e.target.value;
    renderActiveTable();
  });

  document.getElementById("exportExcelBtn")?.addEventListener("click", () => {
    exportWorkbookToXlsx(state.sheets, `CBE_CBS_Report_${new Date().toISOString().slice(0, 10)}.xlsx`);
  });

  document.getElementById("dismissApkBannerBtn")?.addEventListener("click", () => {
    sessionStorage.setItem("weeklysync_apk_dismissed", "1");
    document.getElementById("apkBanner")?.classList.add("d-none");
  });
}

function evaluateApkBannerVisibility() {
  const isStandalone =
    window.matchMedia("(display-mode: standalone)").matches || window.navigator.standalone === true;
  const isDismissed = sessionStorage.getItem("weeklysync_apk_dismissed") === "1";

  if (!isStandalone && !isDismissed) {
    document.getElementById("apkBanner")?.classList.remove("d-none");
  }
}

function registerServiceWorker() {
  if ("serviceWorker" in navigator) {
    navigator.serviceWorker.register("./sw.js").then((reg) => reg.update()).catch(console.error);
  }
}

init();
