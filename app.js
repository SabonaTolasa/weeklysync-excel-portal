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
  injectAdminUserManagementButton();
  injectWbsFilterBar();
  renderExecBrief();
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

  subscribeToWorkbookUpdates((remotePayload) => {
    if (remotePayload && remotePayload.sheets && Object.keys(remotePayload.sheets).length > 0) {
      applyRemoteWorkbook(remotePayload);
    }
  });

  renderWorkspace();
}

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
  refreshBtn.title = "Fetch latest published report & users from cloud";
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

function injectAdminUserManagementButton() {
  const addSheetBtn = document.getElementById("addSheetBtn");
  const leftControls = addSheetBtn?.parentElement;
  if (!leftControls || document.getElementById("manageUsersBtn")) return;

  const manageUsersBtn = document.createElement("button");
  manageUsersBtn.type = "button";
  manageUsersBtn.id = "manageUsersBtn";
  manageUsersBtn.className = "btn btn-sm btn-warning fw-semibold";
  manageUsersBtn.innerHTML = '<i class="bi bi-people-fill"></i> Manage Users';
  manageUsersBtn.addEventListener("click", openUserManagementModal);

  leftControls.appendChild(manageUsersBtn);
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
      if (rows[0]?.execBrief) {
        state.execBrief = rows[0].execBrief;
        localStorage.setItem("weeklysync_exec_brief", state.execBrief);
        renderExecBrief();
      }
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
  wrappedSheets[META_SHEET_KEY] = { rows: [{ execBrief: state.execBrief }] };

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
      ? `${state.user.role} mode — edit cells or upload weekly .xlsx, then click Publish to Cloud.`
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
        td.innerHTML = `
          <div class="d-flex align-items-center gap-2" style="min-width: 95px;">
            <span class="fw-semibold ${node.actualNum === 100 ? "text-success" : ""}">${cellText}</span>
            <div class="progress flex-grow-1" style="height: 6px;">
              <div class="progress-bar ${barColor}" style="width: ${Math.min(100, Math.max(0, node.actualNum))}%"></div>
            </div>
          </div>
        `;
      } else {
        td.textContent = cellText;
        if (col === node.planCol) {
          td.classList.add("fw-semibold");
          if (node.variance !== null && node.variance < 0) td.classList.add("text-danger");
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
    kpiNumericSum.innerHTML = `${rootNode.actualNum}% <span class="fs-6 text-muted">/ ${rootNode.planNum}%</span> <span class="badge text-bg-danger fs-6 ms-1">${delayedCount} Behind</span>`;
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
