import {
  parseExcelFile,
  exportWorkbookToXlsx,
  getDefaultStarterWorkbook,
  analyzeWbsRows
} from "./excel-engine.js";
import { publishWorkbookToFirestore, subscribeToWorkbookUpdates } from "./firebase-config.js";

const JAVA_API_BASE = "https://cbs-upgrade.onrender.com/api/reports";

const DEFAULT_ACCOUNTS = {
  Developer: { defaultUser: "Sabona Tolasa", tempPass: "Dev@2026", canEdit: true },
  Manager: { defaultUser: "manager", tempPass: "Mgr@2026", canEdit: true },
  VP: { defaultUser: "vp", tempPass: "Vp@2026", canEdit: false },
  "Team Member": { defaultUser: "team", tempPass: "Team@2026", canEdit: false }
};

const state = {
  user: JSON.parse(localStorage.getItem("weeklysync_session") || "null"),
  customPasswords: JSON.parse(localStorage.getItem("weeklysync_custom_passwords") || "{}"),
  sheets: getDefaultStarterWorkbook(),
  activeSheet: "Program Plan",
  searchQuery: "",
  viewFilter: "all", // "all" | "summary" | "delayed"
  collapsedNodes: new Set(),
  hasUnsavedChanges: false
};

let authModalInstance = null;
let autoRefreshTimer = null;

async function init() {
  registerServiceWorker();
  evaluateApkBannerVisibility();
  upgradeAuthModalUI();
  injectHeaderRefreshButton();
  injectWbsFilterBar();
  bindEvents();

  const modalEl = document.getElementById("authModal");
  if (modalEl && window.bootstrap) {
    authModalInstance = bootstrap.Modal.getOrCreateInstance(modalEl);
  }

  if (state.user) {
    applySessionUI();
  } else if (authModalInstance) {
    authModalInstance.show();
  }

  await fetchLatestFromJavaBackend(true);
  startMobileAutoRefresh();

  subscribeToWorkbookUpdates((remotePayload) => {
    if (remotePayload && remotePayload.sheets && Object.keys(remotePayload.sheets).length > 0) {
      applyRemoteWorkbook(remotePayload);
    }
  });

  renderWorkspace();
}

function upgradeAuthModalUI() {
  const roleSelect = document.getElementById("loginRoleSelect");
  const pinGroup = document.getElementById("adminPinGroup");
  const nameInput = document.getElementById("loginNameInput");
  const pinInput = document.getElementById("adminPinInput");

  if (roleSelect) {
    roleSelect.innerHTML = `
      <option value="Manager">Manager (Upload Weekly Excel & Publish)</option>
      <option value="VP">VP / Director (Executive Summary & Details)</option>
      <option value="Team Member">Team Member (View Schedule & Details)</option>
      <option value="Developer">Developer (Full System Admin)</option>
    `;
  }

  if (pinGroup) {
    pinGroup.classList.remove("d-none");
    const label = pinGroup.querySelector("label");
    if (label) {
      label.textContent = "Role Password (Temp: Mgr@2026 | Vp@2026 | Team@2026 | Dev@2026)";
    }
  }

  if (pinInput) {
    pinInput.value = "";
    pinInput.placeholder = "Enter your role password...";
    pinInput.required = true;
  }

  const syncDefaultsForRole = () => {
    const selected = roleSelect?.value || "Manager";
    const acct = DEFAULT_ACCOUNTS[selected];
    if (acct && nameInput && !nameInput.dataset.userTyped) {
      nameInput.value = acct.defaultUser;
    }
  };

  nameInput?.addEventListener("input", () => {
    nameInput.dataset.userTyped = "1";
  });

  roleSelect?.addEventListener("change", syncDefaultsForRole);
  syncDefaultsForRole();
}

function injectHeaderRefreshButton() {
  const switchBtn = document.getElementById("switchUserBtn");
  const container = switchBtn?.parentElement;
  if (!container || document.getElementById("mobileRefreshBtn")) return;

  const refreshBtn = document.createElement("button");
  refreshBtn.type = "button";
  refreshBtn.id = "mobileRefreshBtn";
  refreshBtn.className = "btn btn-sm btn-outline-info";
  refreshBtn.title = "Fetch latest published report from cloud";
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

function startMobileAutoRefresh() {
  // Poll every 30 seconds so phones stay synced automatically
  if (autoRefreshTimer) clearInterval(autoRefreshTimer);
  autoRefreshTimer = setInterval(() => {
    if (!state.hasUnsavedChanges && document.visibilityState === "visible") {
      fetchLatestFromJavaBackend(true);
    }
  }, 30000);

  // Immediately refresh whenever the user unlocks or switches back to the phone app
  document.addEventListener("visibilitychange", () => {
    if (document.visibilityState === "visible" && !state.hasUnsavedChanges) {
      fetchLatestFromJavaBackend(true);
    }
  });
}

function injectWbsFilterBar() {
  const searchInput = document.getElementById("tableSearchInput");
  const toolbarContainer = searchInput?.closest(".d-flex.align-items-center.gap-2");
  if (!toolbarContainer || document.getElementById("wbsFilterGroup")) return;

  const group = document.createElement("div");
  group.id = "wbsFilterGroup";
  group.className = "btn-group btn-group-sm";
  group.setAttribute("role", "group");
  group.innerHTML = `
    <button type="button" class="btn btn-outline-secondary active" data-wbs-filter="all">All</button>
    <button type="button" class="btn btn-outline-secondary" data-wbs-filter="summary">Summary (L1–L3)</button>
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
  loadSampleBtn.className = "btn btn-sm btn-outline-warning";
  loadSampleBtn.innerHTML = '<i class="bi bi-arrow-counterclockwise"></i> Load Sample Plan';
  loadSampleBtn.addEventListener("click", () => {
    state.sheets = getDefaultStarterWorkbook();
    state.activeSheet = Object.keys(state.sheets)[0];
    state.collapsedNodes.clear();
    markUnsaved(true);
    renderWorkspace();
  });

  toolbarContainer.prepend(loadSampleBtn);
  toolbarContainer.prepend(group);
}

function showPasswordWarningBanner() {
  let banner = document.getElementById("passwordChangeBanner");
  const mainEl = document.querySelector("main");
  if (!mainEl) return;

  const accountKey = `${state.user.role}:${state.user.name.toLowerCase()}`;
  const isUsingTempPassword = !state.customPasswords[accountKey];

  if (!isUsingTempPassword) {
    banner?.remove();
    return;
  }

  if (!banner) {
    banner = document.createElement("div");
    banner.id = "passwordChangeBanner";
    banner.className =
      "alert alert-warning d-flex flex-wrap align-items-center justify-content-between gap-2 py-2 px-3 mb-3 border-warning";
    mainEl.prepend(banner);
  }

  banner.innerHTML = `
    <div class="d-flex align-items-center gap-2 small">
      <i class="bi bi-shield-exclamation fs-5 text-warning"></i>
      <span><strong>Security Warning:</strong> You signed in with a default temporary password. Please change your password now to protect your account.</span>
    </div>
    <button type="button" id="changePasswordNowBtn" class="btn btn-sm btn-warning fw-semibold">
      <i class="bi bi-key-fill"></i> Change Password Now
    </button>
  `;

  document.getElementById("changePasswordNowBtn")?.addEventListener("click", () => {
    const newPass = prompt(`Enter a new personal password for ${state.user.name} (${state.user.role}):`);
    if (!newPass || newPass.trim().length < 4) {
      alert("Password must be at least 4 characters.");
      return;
    }
    state.customPasswords[accountKey] = newPass.trim();
    localStorage.setItem("weeklysync_custom_passwords", JSON.stringify(state.customPasswords));
    banner.remove();
    alert("Password updated successfully for this device.");
  });
}

function normalizeSheetsMap(rawSheets) {
  const normalized = {};
  for (const [sheetName, sheetVal] of Object.entries(rawSheets || {})) {
    normalized[sheetName] = Array.isArray(sheetVal) ? sheetVal : (sheetVal?.rows || []);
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
    "X-User-Role": state.user?.role || "Manager",
    "X-User-Name": state.user?.name || "Manager"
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
      updatedBy: state.user?.name || "Manager",
      updatedAt: new Date().toISOString(),
      sheets: wrappedSheets
    })
  });
  if (!res.ok) throw new Error(`Backend publish failed: ${res.status}`);
  const data = await res.json();
  return { ...data, sheets: normalizeSheetsMap(data.sheets) };
}

function canCurrentUserEdit() {
  return Boolean(state.user && DEFAULT_ACCOUNTS[state.user.role]?.canEdit);
}

function applySessionUI() {
  if (authModalInstance) {
    authModalInstance.hide();
  }

  const userBadge = document.getElementById("currentUserBadge");
  if (userBadge) {
    userBadge.textContent = `${state.user.name} (${state.user.role})`;
  }

  const editable = canCurrentUserEdit();
  const adminToolbar = document.getElementById("adminToolbar");
  if (adminToolbar) {
    adminToolbar.classList.toggle("d-none", !editable);
  }

  const loadSampleBtn = document.getElementById("loadSampleBtn");
  if (loadSampleBtn) {
    loadSampleBtn.classList.toggle("d-none", !editable);
  }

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
      ? `${state.user.role} mode — edit cells or upload weekly .xlsx, then click Publish to Cloud.`
      : `${state.user.role} read-only view — click "Show Details" on any summary row to expand milestones and activities.`;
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
    btn.className = `nav-link btn-sm ${sheetName === state.activeSheet ? "active" : "text-secondary"}`;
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

function renderActiveTable() {
  const gridHead = document.getElementById("gridHead");
  const gridBody = document.getElementById("gridBody");
  if (!gridHead || !gridBody) return;

  const rawRows = state.sheets[state.activeSheet] || [];
  const wbsNodes = analyzeWbsRows(rawRows);
  const editable = canCurrentUserEdit();
  const columns = rawRows.length > 0 ? Object.keys(rawRows[0]) : [];
  const hasVarianceData = wbsNodes.some((n) => n.variance !== null);

  gridHead.innerHTML = "";
  const headRow = document.createElement("tr");
  columns.forEach((col) => {
    const th = document.createElement("th");
    th.textContent = col;
    headRow.appendChild(th);
  });
  if (hasVarianceData) {
    const varTh = document.createElement("th");
    varTh.textContent = "Status / Variance";
    headRow.appendChild(varTh);
  }
  if (editable) {
    const actionTh = document.createElement("th");
    actionTh.textContent = "Action";
    actionTh.style.width = "70px";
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
      tr.classList.add("table-active", "fw-semibold");
    } else if (node.variance !== null && node.variance < 0) {
      tr.classList.add("table-danger");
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
          arrowSpan.className = "text-info fw-bold";
          arrowSpan.style.width = "16px";
          arrowSpan.textContent = isCollapsed || state.viewFilter === "summary" ? "▸" : "▾";
          leftGroup.appendChild(arrowSpan);
        } else {
          const spacer = document.createElement("span");
          spacer.style.display = "inline-block";
          spacer.style.width = "16px";
          spacer.className = "text-secondary small";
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

        // Explicit visible button on every parent dropdown row telling users to click for details
        if (node.hasChildren && !query) {
          const detailBtn = document.createElement("button");
          detailBtn.type = "button";
          const showingDetails = state.viewFilter === "all" && !isCollapsed;
          detailBtn.className = `btn btn-sm py-0 px-2 ${
            showingDetails ? "btn-outline-secondary" : "btn-outline-info"
          }`;
          detailBtn.style.fontSize = "0.75rem";
          detailBtn.title = "Click to expand or collapse sub-activities and milestones";
          detailBtn.innerHTML = showingDetails
            ? `<i class="bi bi-chevron-up"></i> Hide Details`
            : `<i class="bi bi-list-nested"></i> Click for Details (${childCount})`;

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
      } else {
        td.textContent = cellText;
        if (col === node.actualCol || col === node.planCol) {
          td.classList.add("fw-semibold");
          if (node.actualNum === 100) td.classList.add("text-success");
          else if (col === node.planCol && node.variance !== null && node.variance < 0) td.classList.add("text-danger");
        }

        if (editable) {
          td.contentEditable = "true";
          td.addEventListener("blur", () => {
            const rawVal = td.textContent.trim();
            const parsedVal =
              rawVal !== "" && !rawVal.endsWith("%") && !isNaN(Number(rawVal)) ? Number(rawVal) : rawVal;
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
      const delTd = document.createElement("td");
      const delBtn = document.createElement("button");
      delBtn.type = "button";
      delBtn.className = "btn btn-sm btn-outline-danger py-0 px-2";
      delBtn.innerHTML = '<i class="bi bi-trash"></i>';
      delBtn.onclick = () => {
        state.sheets[state.activeSheet].splice(node.index, 1);
        markUnsaved(true);
        renderWorkspace();
      };
      delTd.appendChild(delBtn);
      tr.appendChild(delTd);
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
  const wbsNodes = analyzeWbsRows(rawRows);

  const kpiSheets = document.getElementById("kpiSheets");
  const kpiRows = document.getElementById("kpiRows");
  if (kpiSheets) kpiSheets.textContent = sheetNames.length;
  if (kpiRows) kpiRows.textContent = rawRows.length;

  const kpiNumericSum = document.getElementById("kpiNumericSum");
  const kpiLabel = kpiNumericSum?.previousElementSibling;

  const rootNode = wbsNodes.find((n) => n.level === 0 && !isNaN(n.actualNum));
  if (rootNode && kpiNumericSum) {
    const delayedCount = wbsNodes.filter((n) => !n.hasChildren && n.variance !== null && n.variance < 0).length;
    if (kpiLabel) kpiLabel.textContent = "Program Progress (Actual / Plan)";
    kpiNumericSum.innerHTML = `${rootNode.actualNum}% <span class="fs-6 text-secondary">/ ${rootNode.planNum}%</span> <span class="badge text-bg-danger fs-6 ms-1">${delayedCount} Behind</span>`;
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
  const loginForm = document.getElementById("loginForm");
  loginForm?.addEventListener("submit", (e) => {
    e.preventDefault();
    const name = document.getElementById("loginNameInput").value.trim();
    const role = document.getElementById("loginRoleSelect").value;
    const enteredPass = document.getElementById("adminPinInput")?.value.trim() || "";

    const acct = DEFAULT_ACCOUNTS[role];
    const accountKey = `${role}:${name.toLowerCase()}`;
    const expectedPass = state.customPasswords[accountKey] || acct?.tempPass;

    if (!acct || enteredPass !== expectedPass) {
      alert(`Invalid password for ${role}. Temporary default password is: ${acct?.tempPass}`);
      return;
    }

    state.user = { name, role };
    localStorage.setItem("weeklysync_session", JSON.stringify(state.user));
    applySessionUI();
  });

  document.getElementById("excelFileInput")?.addEventListener("change", async (e) => {
    const file = e.target.files[0];
    if (!file) return;
    state.sheets = await parseExcelFile(file);
    state.activeSheet = Object.keys(state.sheets)[0];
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

  document.getElementById("addRowBtn")?.addEventListener("click", () => {
    const rows = state.sheets[state.activeSheet];
    const template =
      rows.length > 0
        ? Object.keys(rows[0])
        : ["Task Name", "Duration", "Start", "Finish", "% Compl", "%Plan complete"];
    const newRow = {};
    template.forEach((k) => (newRow[k] = ""));
    rows.push(newRow);
    markUnsaved(true);
    renderWorkspace();
  });

  document.getElementById("addSheetBtn")?.addEventListener("click", () => {
    const name = prompt("Enter new sheet name:");
    if (!name || !name.trim()) return;
    const cleanName = name.trim();
    if (!state.sheets[cleanName]) {
      state.sheets[cleanName] = [
        {
          "Task Name": "1 New Workstream",
          "Duration": "10 days",
          "Start": "Mon 12/1/26",
          "Finish": "Fri 12/12/26",
          "% Compl": "0%",
          "%Plan complete": "0%"
        }
      ];
    }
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
    exportWorkbookToXlsx(state.sheets, `WeeklySync_${new Date().toISOString().slice(0, 10)}.xlsx`);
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
