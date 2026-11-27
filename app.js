import { parseExcelFile, exportWorkbookToXlsx, getDefaultStarterWorkbook } from "./excel-engine.js";
import { publishWorkbookToFirestore, subscribeToWorkbookUpdates } from "./firebase-config.js";

const state = {
  user: JSON.parse(localStorage.getItem("weeklysync_session") || "null"),
  sheets: getDefaultStarterWorkbook(),
  activeSheet: "Integration Metrics",
  searchQuery: "",
  hasUnsavedChanges: false
};

const loginOverlay = document.getElementById("loginOverlay");
const loginForm = document.getElementById("loginForm");
const adminToolbar = document.getElementById("adminToolbar");
const sheetTabsList = document.getElementById("sheetTabsList");
const sheetTableHead = document.getElementById("sheetTableHead");
const sheetTableBody = document.getElementById("sheetTableBody");
const unsavedIndicator = document.getElementById("unsavedIndicator");

function init() {
  registerServiceWorker();
  evaluateApkBannerVisibility();
  bindEvents();

  if (state.user) {
    applySessionUI();
  }

  subscribeToWorkbookUpdates((remotePayload) => {
    if (remotePayload && remotePayload.sheets && Object.keys(remotePayload.sheets).length > 0) {
      state.sheets = remotePayload.sheets;
      if (!state.sheets[state.activeSheet]) {
        state.activeSheet = Object.keys(state.sheets)[0];
      }
      document.getElementById("kpiLastSync").textContent =
        new Date(remotePayload.updatedAt).toLocaleString();
      markUnsaved(false);
      renderWorkspace();
    }
  });

  renderWorkspace();
}

function applySessionUI() {
  loginOverlay.classList.add("d-none");
  document.getElementById("activeRoleBadge").textContent = state.user.role;
  document.getElementById("activeUserLabel").textContent = state.user.name;

  if (state.user.role === "Admin") {
    adminToolbar.classList.remove("d-none");
  } else {
    adminToolbar.classList.add("d-none");
  }
  renderWorkspace();
}

function markUnsaved(flag) {
  state.hasUnsavedChanges = flag;
  unsavedIndicator.classList.toggle("d-none", !flag);
}

function renderWorkspace() {
  renderSheetTabs();
  renderActiveTable();
  updateKpiCards();
}

function renderSheetTabs() {
  sheetTabsList.innerHTML = "";
  Object.keys(state.sheets).forEach((sheetName) => {
    const li = document.createElement("li");
    li.className = "nav-item";

    const btn = document.createElement("button");
    btn.className = `nav-link btn-sm ${sheetName === state.activeSheet ? "active" : "text-secondary"}`;
    btn.textContent = sheetName;
    btn.onclick = () => {
      state.activeSheet = sheetName;
      renderWorkspace();
    };

    li.appendChild(btn);
    sheetTabsList.appendChild(li);
  });
}

function renderActiveTable() {
  const rows = state.sheets[state.activeSheet] || [];
  const isAdmin = state.user?.role === "Admin";
  const columns = rows.length > 0 ? Object.keys(rows[0]) : [];

  sheetTableHead.innerHTML = "";
  const headRow = document.createElement("tr");
  columns.forEach((col) => {
    const th = document.createElement("th");
    th.textContent = col;
    headRow.appendChild(th);
  });
  if (isAdmin) {
    const actionTh = document.createElement("th");
    actionTh.textContent = "Action";
    actionTh.style.width = "70px";
    headRow.appendChild(actionTh);
  }
  sheetTableHead.appendChild(headRow);

  sheetTableBody.innerHTML = "";
  const query = state.searchQuery.toLowerCase().trim();

  rows.forEach((rowObj, rowIndex) => {
    const rowValues = Object.values(rowObj).map((v) => String(v).toLowerCase());
    if (query && !rowValues.some((val) => val.includes(query))) return;

    const tr = document.createElement("tr");
    columns.forEach((col) => {
      const td = document.createElement("td");
      td.textContent = rowObj[col] ?? "";

      if (isAdmin) {
        td.contentEditable = "true";
        td.addEventListener("blur", () => {
          const rawVal = td.textContent.trim();
          const parsedVal = rawVal !== "" && !isNaN(Number(rawVal)) ? Number(rawVal) : rawVal;
          if (state.sheets[state.activeSheet][rowIndex][col] !== parsedVal) {
            state.sheets[state.activeSheet][rowIndex][col] = parsedVal;
            markUnsaved(true);
            updateKpiCards();
          }
        });
      }
      tr.appendChild(td);
    });

    if (isAdmin) {
      const delTd = document.createElement("td");
      const delBtn = document.createElement("button");
      delBtn.className = "btn btn-sm btn-outline-danger py-0 px-2";
      delBtn.innerHTML = '<i class="bi bi-trash"></i>';
      delBtn.onclick = () => {
        state.sheets[state.activeSheet].splice(rowIndex, 1);
        markUnsaved(true);
        renderWorkspace();
      };
      delTd.appendChild(delBtn);
      tr.appendChild(delTd);
    }

    sheetTableBody.appendChild(tr);
  });
}

function updateKpiCards() {
  const sheetNames = Object.keys(state.sheets);
  const rows = state.sheets[state.activeSheet] || [];

  document.getElementById("kpiSheetCount").textContent = sheetNames.length;
  document.getElementById("kpiRowCount").textContent = rows.length;

  let numericCol = null;
  let sum = 0;
  if (rows.length > 0) {
    numericCol = Object.keys(rows[0]).find((k) => typeof rows[0][k] === "number");
    if (numericCol) {
      sum = rows.reduce((acc, r) => acc + (Number(r[numericCol]) || 0), 0);
    }
  }

  document.getElementById("kpiNumericLabel").textContent = numericCol ? `Total ${numericCol}` : "Numeric Metric";
  document.getElementById("kpiNumericSum").textContent = sum.toLocaleString();
}

function bindEvents() {
  loginForm.addEventListener("submit", (e) => {
    e.preventDefault();
    state.user = {
      name: document.getElementById("userNameInput").value.trim(),
      role: document.getElementById("roleSelect").value
    };
    localStorage.setItem("weeklysync_session", JSON.stringify(state.user));
    applySessionUI();
  });

  document.getElementById("switchRoleBtn").addEventListener("click", () => {
    loginOverlay.classList.remove("d-none");
  });

  document.getElementById("excelFileInput").addEventListener("change", async (e) => {
    const file = e.target.files[0];
    if (!file) return;
    state.sheets = await parseExcelFile(file);
    state.activeSheet = Object.keys(state.sheets)[0];
    markUnsaved(true);
    renderWorkspace();
    e.target.value = "";
  });

  document.getElementById("addRowBtn").addEventListener("click", () => {
    const rows = state.sheets[state.activeSheet];
    const template = rows.length > 0 ? Object.keys(rows[0]) : ["Item", "Value", "Status"];
    const newRow = {};
    template.forEach((k) => (newRow[k] = ""));
    rows.push(newRow);
    markUnsaved(true);
    renderWorkspace();
  });

  document.getElementById("addSheetBtn").addEventListener("click", () => {
    const name = prompt("Enter new sheet name:");
    if (!name || !name.trim()) return;
    const cleanName = name.trim();
    if (!state.sheets[cleanName]) {
      state.sheets[cleanName] = [{ Item: "Sample Entry", Metric: 0, Status: "Pending" }];
    }
    state.activeSheet = cleanName;
    markUnsaved(true);
    renderWorkspace();
  });

  document.getElementById("publishCloudBtn").addEventListener("click", async () => {
    const btn = document.getElementById("publishCloudBtn");
    btn.disabled = true;
    btn.innerHTML = '<span class="spinner-border spinner-border-sm me-1"></span> Publishing...';
    try {
      const res = await publishWorkbookToFirestore(state, state.user.name);
      document.getElementById("kpiLastSync").textContent = new Date(res.updatedAt).toLocaleString();
      markUnsaved(false);
    } finally {
      btn.disabled = false;
      btn.innerHTML = '<i class="bi bi-cloud-upload me-1"></i> Publish to Cloud';
    }
  });

  document.getElementById("tableSearchInput").addEventListener("input", (e) => {
    state.searchQuery = e.target.value;
    renderActiveTable();
  });

  document.getElementById("exportExcelBtn").addEventListener("click", () => {
    exportWorkbookToXlsx(state.sheets, `WeeklySync_${new Date().toISOString().slice(0, 10)}.xlsx`);
  });

  document.getElementById("dismissApkBtn").addEventListener("click", () => {
    sessionStorage.setItem("weeklysync_apk_dismissed", "1");
    document.getElementById("apkBanner").classList.add("d-none");
  });
}

function evaluateApkBannerVisibility() {
  const isStandalone =
    window.matchMedia("(display-mode: standalone)").matches || window.navigator.standalone === true;
  const isDismissed = sessionStorage.getItem("weeklysync_apk_dismissed") === "1";

  if (!isStandalone && !isDismissed) {
    document.getElementById("apkBanner").classList.remove("d-none");
  }
}

function registerServiceWorker() {
  if ("serviceWorker" in navigator) {
    navigator.serviceWorker.register("./sw.js").catch(console.error);
  }
}

init();