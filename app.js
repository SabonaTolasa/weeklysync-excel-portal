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

const byId = (id) => document.getElementById(id);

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
  const syncEl = byId("kpiLastSync") || byId("lastPublishedValue");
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
  const overlay = byId("loginOverlay") || byId("authModal") || document.querySelector(".modal-backdrop, [id*='Overlay'], [id*='Modal']");
  if (overlay) overlay.classList.add("d-none");

  const roleBadge = byId("activeRoleBadge") || byId("roleBadge");
  if (roleBadge) roleBadge.textContent = `Role: ${state.user.role}`;

  const userLabel = byId("activeUserLabel") || byId("userLabel");
  if (userLabel) userLabel.textContent = state.user.name;

  const adminToolbar = byId("adminToolbar");
  if (adminToolbar) {
    adminToolbar.classList.toggle("d-none", state.user.role !== "Admin");
  }
  renderWorkspace();
}

function markUnsaved(flag) {
  state.hasUnsavedChanges = flag;
  const unsaved = byId("unsavedIndicator");
  if (unsaved) unsaved.classList.toggle("d-none", !flag);
}

function renderWorkspace() {
  renderSheetTabs();
  renderActiveTable();
  updateKpiCards();
}

function renderSheetTabs() {
  const tabsList = byId("sheetTabsList");
  if (!tabsList) return;
  tabsList.innerHTML = "";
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
    tabsList.appendChild(li);
  });
}

function renderActiveTable() {
  const head = byId("sheetTableHead");
  const body = byId("sheetTableBody");
  if (!head || !body) return;

  const rows = state.sheets[state.activeSheet] || [];
  const isAdmin = state.user?.role === "Admin";
  const columns = rows.length > 0 ? Object.keys(rows[0]) : [];

  head.innerHTML = "";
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
  head.appendChild(headRow);

  body.innerHTML = "";
  const searchInput = byId("tableSearchInput") || document.querySelector("input[placeholder*='Filter']");
  const query = (state.searchQuery || searchInput?.value || "").toLowerCase().trim();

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

    body.appendChild(tr);
  });
}

function updateKpiCards() {
  const sheetNames = Object.keys(state.sheets);
  const rows = state.sheets[state.activeSheet] || [];

  const sheetCountEl = byId("kpiSheetCount");
  const rowCountEl = byId("kpiRowCount");
  if (sheetCountEl) sheetCountEl.textContent = sheetNames.length;
  if (rowCountEl) rowCountEl.textContent = rows.length;

  let numericCol = null;
  let sum = 0;
  if (rows.length > 0) {
    numericCol = Object.keys(rows[0]).find((k) => typeof rows[0][k] === "number");
    if (numericCol) {
      sum = rows.reduce((acc, r) => acc + (Number(r[numericCol]) || 0), 0);
    }
  }

  const numLabel = byId("kpiNumericLabel");
  const numSum = byId("kpiNumericSum");
  if (numLabel) numLabel.textContent = numericCol ? `Total ${numericCol}` : "Numeric Metric";
  if (numSum) numSum.textContent = sum.toLocaleString();
}

function bindEvents() {
  const loginForm = byId("loginForm") || document.querySelector("form");
  loginForm?.addEventListener("submit", (e) => {
    e.preventDefault();
    const nameEl = byId("userNameInput") || loginForm.querySelector("input[type='text']");
    const roleEl = byId("roleSelect") || loginForm.querySelector("select");
    const passEl = byId("adminPasscodeInput") || loginForm.querySelector("input[type='password']");

    const selectedRole = roleEl?.value?.includes("Admin") ? "Admin" : (roleEl?.value || "Admin");
    if (selectedRole === "Admin" && passEl && passEl.value.trim() !== "2026") {
      alert("Invalid Admin Passcode (Default: 2026)");
      return;
    }

    state.user = {
      name: (nameEl?.value || "Sabona Tolasa").trim(),
      role: selectedRole
    };
    localStorage.setItem("weeklysync_session", JSON.stringify(state.user));
    applySessionUI();
  });

  byId("switchRoleBtn")?.addEventListener("click", () => {
    const overlay = byId("loginOverlay") || byId("authModal") || document.querySelector("[id*='Overlay'], [id*='Modal']");
    overlay?.classList.remove("d-none");
  });

  byId("excelFileInput")?.addEventListener("change", async (e) => {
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

  byId("addRowBtn")?.addEventListener("click", () => {
    const rows = state.sheets[state.activeSheet];
    const template = rows.length > 0 ? Object.keys(rows[0]) : ["Item", "Value", "Status"];
    const newRow = {};
    template.forEach((k) => (newRow[k] = ""));
    rows.push(newRow);
    markUnsaved(true);
    renderWorkspace();
  });

  byId("addSheetBtn")?.addEventListener("click", () => {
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

  byId("publishCloudBtn")?.addEventListener("click", async () => {
    const btn = byId("publishCloudBtn");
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
        const syncEl = byId("kpiLastSync") || byId("lastPublishedValue");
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

  const searchEl = byId("tableSearchInput") || document.querySelector("input[placeholder*='Filter']");
  searchEl?.addEventListener("input", (e) => {
    state.searchQuery = e.target.value;
    renderActiveTable();
  });

  const exportBtn = byId("exportExcelBtn") || document.querySelector("button.btn-primary");
  exportBtn?.addEventListener("click", () => {
    exportWorkbookToXlsx(state.sheets, `WeeklySync_${new Date().toISOString().slice(0, 10)}.xlsx`);
  });

  byId("dismissApkBtn")?.addEventListener("click", () => {
    sessionStorage.setItem("weeklysync_apk_dismissed", "1");
    byId("apkBanner")?.classList.add("d-none");
  });
}

function evaluateApkBannerVisibility() {
  const isStandalone =
    window.matchMedia("(display-mode: standalone)").matches || window.navigator.standalone === true;
  const isDismissed = sessionStorage.getItem("weeklysync_apk_dismissed") === "1";

  if (!isStandalone && !isDismissed) {
    byId("apkBanner")?.classList.remove("d-none");
  }
}

function registerServiceWorker() {
  if ("serviceWorker" in navigator) {
    navigator.serviceWorker.register("./sw.js").then((reg) => reg.update()).catch(console.error);
  }
}

init();
