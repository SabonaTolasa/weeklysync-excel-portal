import { parseExcelFile, exportWorkbookToXlsx, getDefaultStarterWorkbook } from "./excel-engine.js";
import { publishWorkbookToFirestore, subscribeToWorkbookUpdates } from "./firebase-config.js";

const JAVA_API_BASE = "https://cbs-upgrade.onrender.com/api/reports";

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

async function init() {
  registerServiceWorker();
  evaluateApkBannerVisibility();
  bindEvents();

  if (state.user) {
    applySessionUI();
  }

  await fetchLatestFromJavaBackend();

  subscribeToWorkbookUpdates((remotePayload) => {
    if (remotePayload && remotePayload.sheets && Object.keys(remotePayload.sheets).length > 0) {
      applyRemoteWorkbook(remotePayload);
    }
  });

  renderWorkspace();
}

function normalizeSheetsMap(rawSheets) {
  const normalized = {};
  for (const [sheetName, sheetVal] of Object.entries(rawSheets || {})) {
    normalized[sheetName] = Array.isArray(sheetVal) ? sheetVal : (sheetVal?.rows || []);
  }
  return normalized;
}

function applyRemoteWorkbook(remotePayload) {
  const normalized = normalizeSheetsMap(remotePayload.sheets);
  if (Object.keys(normalized).length === 0) return;

  state.sheets = normalized;
  if (!state.sheets[state.activeSheet]) {
    state.activeSheet = Object.keys(state.sheets)[0];
  }
  const syncEl = document.getElementById("kpiLastSync");
  if (syncEl && remotePayload.updatedAt) {
    syncEl.textContent = new Date(remotePayload.updatedAt).toLocaleString();
  }
  markUnsaved(false);
  renderWorkspace();
}

async function fetchLatestFromJavaBackend() {
  try {
    const res = await fetch(`${JAVA_API_BASE}/latest`);
    if (res.status === 200) {
      const data = await res.json();
      if (data && data.sheets && Object.keys(data.sheets).length > 0) {
        applyRemoteWorkbook(data);
      }
    }
  } catch (err) {
    console.warn("Java backend waking up or unreachable; using local/Firestore state.", err);
  }
}

async function syncWorkbookToJavaBackend(file = null) {
  const headers = {
    "X-User-Role": state.user?.role || "Admin",
    "X-User-Name": state.user?.name || "Admin"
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

  const res = await fetch(JAVA_API_BASE, {
    method: "POST",
    headers: {
      ...headers,
      "Content-Type": "application/json"
    },
    body: JSON.stringify({
      updatedBy: state.user?.name || "Admin",
      updatedAt: new Date().toISOString(),
      sheets: wrappedSheets
    })
  });
  if (!res.ok) throw new Error(`Backend publish failed: ${res.status}`);
  const data = await res.json();
  return { ...data, sheets: normalizeSheetsMap(data.sheets) };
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
  if (unsavedIndicator) {
    unsavedIndicator.classList.toggle("d-none", !flag);
  }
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

    try {
      const apiRes = await syncWorkbookToJavaBackend(file);
      if (apiRes && apiRes.sheets) {
        applyRemoteWorkbook(apiRes);
      }
    } catch (err) {
      console.warn("Local parse succeeded; cloud upload queued for Publish.", err);
    }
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
        const syncEl = document.getElementById("kpiLastSync");
        if (syncEl) syncEl.textContent = new Date(updatedAt).toLocaleString();
        markUnsaved(false);
      } else {
        alert("Could not reach the cloud server yet. Wait 30 seconds for Render to wake up and try again.");
      }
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
    navigator.serviceWorker.register("./sw.js").then((reg) => reg.update()).catch(console.error);
  }
}

init();
