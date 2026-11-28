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
const PROJECT_SLIDES_KEY = "__WEEKLYSYNC_PROJECT_SLIDES__";

const INITIAL_USERS = [
  {
    username: "Sabona Tolasa",
    role: "Developer",
    password: DEFAULT_TEMP_PASSWORD,
    mustChangePassword: true
  }
];

function getDefaultProjectSlides() {
  return [
    {
      id: "cbs-upgrade",
      projectName: "Core Banking System Upgrade",
      vendorLine: "Vendor: Temenos | Implementer: Inlaks | PM: Habtamu Tassew",
      weekPeriod: "Weekly Nov 16 to Nov 19, 2026",
      contractSigned: "Oct 07, 2026",
      kickOff: "Oct 16, 2026",
      statusBanner: "FORMAL PROJECT KICK-OFF HELD",
      contractDetails: "Contract Period: 20 months (Oct 16, 2026 to July 15, 2028) | Value: USD 3,260,316.00",
      weeklyActivities: [
        "Environment preparation for subsidiaries and main bank",
        "Validate the prepared environment by INLAKS team"
      ],
      plannedActivities: [
        { activity: "Environment Preparation Main", weight: "0.28", actual: "0.08", remark: "In progress" },
        { activity: "Environment Preparation subsidiaries", weight: "0.11", actual: "0.11", remark: "COMPLETED" },
        { activity: "Environment Refresh Subsidiaries", weight: "0.57", actual: "0.57", remark: "COMPLETED" }
      ],
      issueLog: [
        { issue: "Database resource availability challenges for main bank, LIVEDB and RODB", date: "Nov 16, 2026", owner: "CBE DBA / Infra", status: "In progress" }
      ],
      nextWeekPlan: ["Main bank Environment preparation (Schedule variance: 12 days behind plan)"],
      reasonForDeviation: ["Database resource availability challenges for main bank, LIVEDB and RODB"],
      escalations: ["Database resource provisioning for LIVEDB and RODB"],
      keyBlockers: ["Database resource availability challenges for main bank, LIVEDB and RODB"],
      kpis: {
        cumPlan: "5 %",
        cumActual: "4 %",
        cumDeviation: "-1 %",
        weeklyPlan: "2 %",
        weeklyActual: "1 %",
        weeklyDeviation: "-1 %"
      }
    },
    {
      id: "cicd",
      projectName: "Continuous Integration/Continuous Deployment (CICD)",
      vendorLine: "Vendor: CloudBees International SA and Kvaliteta Systems and Solution FZC | Partner: Copycat | PM: Muluneh Seid",
      weekPeriod: "Weekly Nov 9 to Nov 14, 2026",
      contractSigned: "27 Jul 2026",
      kickOff: "5 Aug 2026",
      statusBanner: "OVERALL: Green",
      contractDetails: "Contract Period: 6 months (Aug 05, 2026 to Feb 05, 2027) | Value: USD 745,000.00",
      weeklyActivities: [
        "Complete the integration of all CI/CD toolchain components",
        "Conduct comprehensive end-to-end UAT testing and address identified issues"
      ],
      plannedActivities: [
        { activity: "SCA & SAST INTEGRATION", weight: "2", actual: "1", remark: "IN PROGRESS" },
        { activity: "PMS", weight: "1", actual: "0.5", remark: "IN PROGRESS" }
      ],
      issueLog: [
        { issue: "Network connectivity restrictions", date: "12/11/2026", owner: "IS Security (Muse)", status: "In Progress" }
      ],
      nextWeekPlan: ["Ensure production readiness for deployment"],
      reasonForDeviation: ["Network connectivity restrictions affecting tool integration and testing"],
      escalations: ["Infrastructure and security dependencies impacting end-to-end UAT"],
      keyBlockers: ["Network connectivity restrictions affecting tool integration and testing"],
      kpis: {
        cumPlan: "33.53%",
        cumActual: "33.53%",
        cumDeviation: "00 %",
        weeklyPlan: "3 %",
        weeklyActual: "1.5 %",
        weeklyDeviation: "-1.5 %"
      }
    },
    {
      id: "siebel-crm",
      projectName: "Oracle Siebel CRM Upgrade",
      vendorLine: "Vendor: Oracle | PM: Belayneh Merhay",
      weekPeriod: "Weekly Nov 9 to Nov 14, 2026",
      contractSigned: "AUG 29, 2026",
      kickOff: "OCT 7, 2026",
      statusBanner: "DELAYED",
      contractDetails: "Contract Period: 12 months (Aug 31, 2026 to Aug 30, 2027) | Value: USD 2,281,116.37",
      weeklyActivities: [
        "Finish DEV and SIT handover; start Siebel 26.x install by 17 Nov",
        "Group 1 technical admin training, 16 to 20 Nov (10 people)",
        "Oracle sizing document; start DB 12c to 19c readiness (1.2.2)"
      ],
      plannedActivities: [
        { activity: "1.1.5 VPN, PAM and server access", weight: "0.35%", actual: "0.35%", remark: "Resolved" },
        { activity: "1.1.17 Sizing inputs to Oracle", weight: "1.06%", actual: "1.06%", remark: "Inputs sent" },
        { activity: "1.1.13 Legacy repository encryption (CBE-029)", weight: "0.21%", actual: "0.21%", remark: "Completed" },
        { activity: "1.1.10, 1.2.1, 1.3.1 DEV and SIT handover", weight: "2.02%", actual: "1.00%", remark: "In progress" }
      ],
      issueLog: [
        { issue: "Siebel DEV readiness (3 TB migration)", date: "2 Nov", owner: "CBE IT / DBA; Amare", status: "Open: 3 working days" },
        { issue: "Email reception (project mailbox)", date: "10 Nov", owner: "CBE mail support", status: "Open: fix due 16 Nov" },
        { issue: "Oracle invoice 280030666 overdue", date: "30 Oct", owner: "CBE Finance", status: "Open: payment pending" }
      ],
      nextWeekPlan: ["DEV readiness: 3 more working days (to 17 Nov)", "Siebel 26.x installation (waits on DEV)"],
      reasonForDeviation: ["DEV environment not ready: 3 TB migration still under way"],
      escalations: ["Release (CBE-030) and cutover (CBE-020) decisions still open"],
      keyBlockers: ["DEV environment not ready: 3 TB migration still under way"],
      kpis: {
        cumPlan: "8.5 %",
        cumActual: "3.4 %",
        cumDeviation: "-5.1 %",
        weeklyPlan: "2.0 %",
        weeklyActual: "0.0 %",
        weeklyDeviation: "-2.0 %"
      }
    },
    {
      id: "cx-feedback",
      projectName: "CX Feedback",
      vendorLine: "Vendor: Xebo.ai | PM: Getasew Mequanint",
      weekPeriod: "Weekly Nov 9 to Nov 14, 2026",
      contractSigned: "Jan 05, 2026",
      kickOff: "Feb 04, 2026",
      statusBanner: "DELAYED",
      contractDetails: "Contract Period: 9 MONTHS (04 Feb To Nov 04, 2026 / Extended to 4 Feb 2027) | Value: USD 359,935.00",
      weeklyActivities: [
        "CBE-Next Integration UAT of MVP-2",
        "Customization of MVP-3 & Develop and Implement Phase 2"
      ],
      plannedActivities: [
        { activity: "Conduct UAT for social listing module", weight: "1%", actual: "1%", remark: "COMPLETED" },
        { activity: "Prepare ticketing model BRD", weight: "1%", actual: "0%", remark: "In progress" }
      ],
      issueLog: [
        { issue: "Delay on connectivity request", date: "11 Nov 2026", owner: "Security team", status: "Closed" },
        { issue: "CBE Next integration method not accepted by DF team", date: "July 2, 2026", owner: "DF", status: "Blocked" }
      ],
      nextWeekPlan: ["CBE-Next Integration", "GPU Infrastructure and LLM Development"],
      reasonForDeviation: ["Vendor unresponsive and limited engagement following project kick-off"],
      escalations: ["CBE-Next Integration alignment with DF team"],
      keyBlockers: ["Delays in GPU infrastructure readiness"],
      kpis: {
        cumPlan: "100 %",
        cumActual: "75 %",
        cumDeviation: "-25 %",
        weeklyPlan: "1 %",
        weeklyActual: "1 %",
        weeklyDeviation: "0 %"
      }
    },
    {
      id: "datalake-solution",
      projectName: "DataLake House - Solution",
      vendorLine: "Vendor: Cloudera | Implementer: Raras Technologies | PM: Romhay Haile",
      weekPeriod: "Weekly Nov 9 to Nov 14, 2026",
      contractSigned: "June 26, 2026",
      kickOff: "AUG 10, 2026",
      statusBanner: "ON TRACK (+0.38% AHEAD)",
      contractDetails: "Contract Period: 12 months (Aug 3, 2026 to Jun 18, 2027) | Value: 2,157.8 M ETB (39.1 M paid, 1.8%)",
      weeklyActivities: [
        "Finish Kerberos & Ranger (Dev, Prod), due 13 Nov",
        "LDAP/AD (Prod); Security, Streaming, CDF, ECS, CAI config, 16-17 Nov",
        "Start MS3: Draft SRS and UAT plan, 16 Nov"
      ],
      plannedActivities: [
        { activity: "Install CM & Deploy CDP Base (Dev, Prod)", weight: "1.00%", actual: "1.00%", remark: "COMPLETED" },
        { activity: "Configure Kerberos, Ranger (Dev, Prod)", weight: "1.00%", actual: "0.75%", remark: "ON TRACK" },
        { activity: "Configure LDAP/AD Integration (Dev)", weight: "0.50%", actual: "0.75%", remark: "AHEAD" }
      ],
      issueLog: [
        { issue: "Licence entitlement (CCU/DUM) vs BOM and procured storage", date: "04-Nov-26", owner: "Raras / Cloudera", status: "OPEN" },
        { issue: "Licence activation: admin portal access pending", date: "29-Oct-26", owner: "Raras / Cloudera", status: "OPEN" }
      ],
      nextWeekPlan: ["Ranger policies, encryption zones, Atlas governance (17-19 Nov)", "Integration Workshop (16 Nov)"],
      reasonForDeviation: ["+0.38% ahead: Dev LDAP/AD integration started early (75% vs 0% planned)"],
      escalations: ["Cloudera Sales: confirm licence entitlement vs procured storage and activate"],
      keyBlockers: ["License admin portal access pending until activation"],
      kpis: {
        cumPlan: "10.96 %",
        cumActual: "11.34 %",
        cumDeviation: "+0.38 %",
        weeklyPlan: "1.75 %",
        weeklyActual: "2.13 %",
        weeklyDeviation: "+0.38 %"
      }
    },
    {
      id: "datalake-hardware",
      projectName: "DataLake House - Hardware",
      vendorLine: "Vendor: Dell | Implementer: Toosharp Engineering PLC | PM: Romhay Haile",
      weekPeriod: "Weekly Nov 9 to Nov 14, 2026",
      contractSigned: "JULY 07, 2026",
      kickOff: "AUG 14, 2026",
      statusBanner: "DELAYED",
      contractDetails: "Contract Period: 4 Months (Jul 7, 2026 to Nov 6, 2026 / Extended to Dec 19, 2026) | Value: ETB 427,506,048.45",
      weeklyActivities: [
        "Integration, SAT & UAT handover, Prod & Dev (backlog)",
        "Integration, SAT & UAT handover, DR (backlog)",
        "Agree committed handover dates with vendor"
      ],
      plannedActivities: [
        { activity: "Milestones completed (10 of 13)", weight: "90.59%", actual: "90.59%", remark: "COMPLETED" },
        { activity: "Integration, SAT, UAT Handover (Prod, Dev)", weight: "5.00%", actual: "0%", remark: "OVERDUE" },
        { activity: "Integration, SAT, UAT Handover (DR)", weight: "3.41%", actual: "0%", remark: "OVERDUE" },
        { activity: "Project Closure & Sign-off", weight: "1.00%", actual: "0%", remark: "OVERDUE" }
      ],
      issueLog: [
        { issue: "Integration, SAT, UAT handover (Prod, Dev) not done", date: "30-Oct-26", owner: "Too Sharp Eng.", status: "OVERDUE" },
        { issue: "Integration, SAT, UAT handover (DR) not done", date: "31-Oct-26", owner: "Too Sharp Eng.", status: "OVERDUE" }
      ],
      nextWeekPlan: ["Project closure & sign-off (backlog)", "Complete dark fiber link installation"],
      reasonForDeviation: ["Dark fiber link installation runs past 4 Nov; earlier Prod/Dev and DR power-up slips"],
      escalations: ["Vendor handover commitment and dark fiber completion"],
      keyBlockers: ["Dark fiber link installation and security clearance"],
      kpis: {
        cumPlan: "100.00 %",
        cumActual: "90.59 %",
        cumDeviation: "-9.41 %",
        weeklyPlan: "0.00 %",
        weeklyActual: "0.00 %",
        weeklyDeviation: "0.00 %"
      }
    },
    {
      id: "kmt",
      projectName: "Knowledge Management Tool",
      vendorLine: "Vendor: Inspur with AWO Trading | PM: Tigist Chane",
      weekPeriod: "Weekly Nov 9 to Nov 14, 2026",
      contractSigned: "MAY 2026",
      kickOff: "JUNE 2, 2026",
      statusBanner: "DELAYED",
      contractDetails: "Contract Period: 12 months (May 23, 2026 to May 22, 2027) | Value: USD 1,689,516.00",
      weeklyActivities: [
        "DB team completes DB installation; vendor stabilizes production and DR",
        "Vendor completes (8) integrations; CBE continuous integration tests",
        "Complete CV2 E2E testing and finalize UAT test cases"
      ],
      plannedActivities: [
        { activity: "DB/FILE SERVER SEGREGATION", weight: "-", actual: "-", remark: "COMPLETED" },
        { activity: "CV2 RELEASE AND TESTING", weight: "10 %", actual: "10 %", remark: "IN TEST" },
        { activity: "3RD PARTY INTEGRATION", weight: "11 %", actual: "4 %", remark: "ONGOING" },
        { activity: "INTERNAL E2E TESTING", weight: "5 %", actual: "1 %", remark: "ONGOING" },
        { activity: "UAT TEST CASE PREPARATION", weight: "2 %", actual: "1 %", remark: "IN REVIEW" }
      ],
      issueLog: [
        { issue: "DB/FILE SERVER SEGREGATION", date: "OCT 28, 2026", owner: "KMT TEAM", status: "IN PROGRESS" },
        { issue: "HLD & LLD NOT COMPLETED", date: "OCT 20, 2026", owner: "INSPUR / CBE", status: "OPEN" },
        { issue: "DLS AND EDRMS INTEGRATION DELAYED", date: "NOV 02, 2026", owner: "EDRMS TEAM", status: "IN PROGRESS" }
      ],
      nextWeekPlan: ["Complete CV2 E2E testing and fix issues for UAT readiness"],
      reasonForDeviation: ["Integration behind plan: endpoints and HLD/LLD approvals pending"],
      escalations: ["Vendor on-site resource engagement and KMS-side endpoints"],
      keyBlockers: ["KMS-side endpoints needed for CBE integration tests"],
      kpis: {
        cumPlan: "72 %",
        cumActual: "64.5 %",
        cumDeviation: "-7.5 %",
        weeklyPlan: "7 %",
        weeklyActual: "3.0 %",
        weeklyDeviation: "-4 %"
      }
    },
    {
      id: "sca-sast",
      projectName: "SCA/SAST",
      vendorLine: "Vendor: I Solution Associates Ltd | PM: Samsom Berhane",
      weekPeriod: "WEEK 06 TO 12 NOVEMBER 2026",
      contractSigned: "Sept 21, 2026",
      kickOff: "Oct 06, 2026",
      statusBanner: "OVERALL: Green",
      contractDetails: "Contract Period: 6 months (21 Sep 2026 - 21 Mar 2027) | Value: USD 1,140,420.20",
      weeklyActivities: [
        "IAM SSO integration & testing completed on UAT Env't",
        "Sample project SAST scan done on UAT env't",
        "Production Deployment architecture shared to security architecture team for approval"
      ],
      plannedActivities: [
        { activity: "IAM SSO integration & testing completed on UAT Env't", weight: "2", actual: "2", remark: "COMPLETED" }
      ],
      issueLog: [
        { issue: "SAST manager web portal loading issue", date: "11/02/2026", owner: "Vendor", status: "Resolved" },
        { issue: "SAST manager direct internet connectivity", date: "11/09/2026", owner: "CBE", status: "In progress (proxy)" }
      ],
      nextWeekPlan: ["Production deployment architecture approval and rollout"],
      reasonForDeviation: ["On schedule"],
      escalations: ["None"],
      keyBlockers: ["Proxy configuration for SAST manager internet connectivity"],
      kpis: {
        cumPlan: "36 %",
        cumActual: "36 %",
        cumDeviation: "00 %",
        weeklyPlan: "2 %",
        weeklyActual: "2 %",
        weeklyDeviation: "00 %"
      }
    }
  ];
}

const cloneData = (obj) => JSON.parse(JSON.stringify(obj));

const initialPublishedSlides =
  JSON.parse(localStorage.getItem("weeklysync_published_slides") || "null") || getDefaultProjectSlides();
const initialDraftSlides =
  JSON.parse(localStorage.getItem("weeklysync_draft_slides") || "null") || cloneData(initialPublishedSlides);

const state = {
  user: JSON.parse(localStorage.getItem("weeklysync_session") || "null"),
  usersRegistry: JSON.parse(localStorage.getItem("weeklysync_users_registry") || "null") || [...INITIAL_USERS],
  execBrief:
    localStorage.getItem("weeklysync_exec_brief") ||
    "Foundation milestones (Initiation, Training, Test Design) are 100% complete. Focus this week: accelerating Environment Preparation (15% vs 100% plan) ahead of Technical Upgrade Iteration 1.",
  meeting: JSON.parse(localStorage.getItem("weeklysync_meeting") || "null"),
  comments: JSON.parse(localStorage.getItem("weeklysync_comments") || "[]"),
  publishedProjectSlides: initialPublishedSlides,
  draftProjectSlides: initialDraftSlides,
  slidesApprovalMeta: JSON.parse(localStorage.getItem("weeklysync_slides_approval") || "null") || {
    approvedBy: "Habtamu Tassew / Sabona Tolasa",
    approvedAt: new Date().toISOString()
  },
  cbeLogoDataUrl: localStorage.getItem("weeklysync_cbe_logo") || "./cbe-logo.png",
  hasUnpublishedSlideDraft: localStorage.getItem("weeklysync_slides_dirty") === "1",
  activeProjectIndex: 0,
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
  injectProjectStatusSlideSection();
  injectAdminStructureButtons();
  injectMeetingCountdownCard();
  injectWbsFilterBar();
  injectPreparePowerPointButton();
  injectCommentsSection();
  applyCbeLogoAcrossPortal();
  renderExecBrief();
  renderMeetingCard();
  renderCommentsList();
  renderProjectSlideDeck();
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

/* ==================== 1. DRAFT -> APPROVE & PUBLISH SLIDE WORKFLOW ==================== */

function getCbeLogoHtml(sizePx = 30) {
  return `<img src="${state.cbeLogoDataUrl}" alt="CBE Logo" style="width: ${sizePx}px; height: ${sizePx}px; object-fit: contain; border-radius: 50%;" onerror="this.outerHTML='<svg width=\'24\' height=\'24\' viewBox=\'0 0 36 36\' fill=\'none\'><circle cx=\'18\' cy=\'18\' r=\'15\' stroke=\'#c99a1e\' stroke-width=\'2.2\'/><circle cx=\'18\' cy=\'18\' r=\'6\' fill=\'#c99a1e\'/></svg>'" />`;
}

function applyCbeLogoAcrossPortal() {
  document.querySelectorAll(".cbe-logo-badge, .cbe-logo-wrap").forEach((badge) => {
    badge.innerHTML = getCbeLogoHtml(32);
  });
}

function getVisibleSlidesForCurrentUser() {
  // Managers & Developers work in their private draft until approved; VPs/Directors/Team ONLY see approved slides
  return canCurrentUserEdit() ? state.draftProjectSlides : state.publishedProjectSlides;
}

function saveSlideDraftLocally(isDirty = true) {
  state.hasUnpublishedSlideDraft = isDirty;
  localStorage.setItem("weeklysync_draft_slides", JSON.stringify(state.draftProjectSlides));
  localStorage.setItem("weeklysync_slides_dirty", isDirty ? "1" : "0");
}

async function approveAndPublishSlides() {
  if (!canCurrentUserEdit()) return;
  const btn = document.getElementById("approveSlidesBtn");
  if (btn) {
    btn.disabled = true;
    btn.innerHTML = '<span class="spinner-border spinner-border-sm me-1"></span> Approving...';
  }

  try {
    state.publishedProjectSlides = cloneData(state.draftProjectSlides);
    state.slidesApprovalMeta = {
      approvedBy: `${state.user.name} (${state.user.role})`,
      approvedAt: new Date().toISOString()
    };

    localStorage.setItem("weeklysync_published_slides", JSON.stringify(state.publishedProjectSlides));
    localStorage.setItem("weeklysync_slides_approval", JSON.stringify(state.slidesApprovalMeta));
    saveSlideDraftLocally(false);

    let synced = false;
    try {
      await syncWorkbookToJavaBackend();
      synced = true;
    } catch (e) {
      console.warn("Java backend sync skipped:", e);
    }

    try {
      await publishWorkbookToFirestore(state, state.user.name);
      synced = true;
    } catch (e) {
      console.warn("Firestore sync skipped:", e);
    }

    renderProjectSlideDeck();
    if (synced) {
      markUnsaved(false);
      alert("Slides approved and published! VPs, Directors, and Team Members can now view this updated report.");
    } else {
      alert("Slides approved locally, but cloud server is waking up. Click Publish to Cloud in 20 seconds.");
    }
  } finally {
    if (btn) {
      btn.disabled = false;
      btn.innerHTML = '<i class="bi bi-check2-circle"></i> Approve &amp; Publish to Stakeholders';
    }
  }
}

function discardSlideDraft() {
  if (!canCurrentUserEdit()) return;
  if (!confirm("Discard your unapproved draft edits and revert to the last published version?")) return;

  state.draftProjectSlides = cloneData(state.publishedProjectSlides);
  if (state.activeProjectIndex >= state.draftProjectSlides.length) {
    state.activeProjectIndex = 0;
  }
  saveSlideDraftLocally(false);
  renderProjectSlideDeck();
}

function injectProjectStatusSlideSection() {
  const navUl = document.querySelector("#cbeNavbarMenu .navbar-nav");
  const mainEl = document.querySelector("main");
  if (!navUl || !mainEl || document.getElementById("projectSlidesSection")) return;

  const li = document.createElement("li");
  li.className = "nav-item";
  li.innerHTML = `
    <a class="nav-link cbe-nav-link" data-nav-target="projectSlidesSection">
      <i class="bi bi-easel2-fill me-1"></i> Weekly Project Status Slides
    </a>
  `;
  navUl.insertBefore(li, navUl.children[1] || null);

  if (!window.JSZip) {
    const s = document.createElement("script");
    s.src = "https://cdn.jsdelivr.net/npm/jszip@3.10.1/dist/jszip.min.js";
    document.head.appendChild(s);
  }

  const sec = document.createElement("section");
  sec.id = "projectSlidesSection";
  sec.className = "portal-view d-none";
  sec.innerHTML = `
    <!-- Manager / Developer Draft & Approval Control Banner -->
    <div id="slideApprovalBar" class="card mb-3 border-warning shadow-sm d-none">
      <div class="card-body py-2 px-3 d-flex flex-wrap align-items-center justify-content-between gap-2">
        <div class="d-flex flex-wrap align-items-center gap-2 small">
          <span id="slideDraftStatusBadge" class="badge text-bg-success">Published &amp; Live</span>
          <span id="slideApprovalInfoText" class="text-muted"></span>
        </div>
        <div class="d-flex flex-wrap align-items-center gap-2">
          <button type="button" id="discardSlideDraftBtn" class="btn btn-sm btn-outline-secondary d-none">
            <i class="bi bi-arrow-counterclockwise"></i> Discard Draft
          </button>
          <button type="button" id="approveSlidesBtn" class="btn btn-sm btn-success fw-semibold">
            <i class="bi bi-check2-circle"></i> Approve &amp; Publish to Stakeholders
          </button>
        </div>
      </div>
    </div>

    <div class="d-flex flex-wrap align-items-center justify-content-between gap-2 mb-3">
      <div id="projectSlideTabs" class="d-flex flex-wrap gap-1"></div>
      <div class="d-flex flex-wrap align-items-center gap-2">
        <label for="importPptxInput" id="importPptxLabel" class="btn btn-sm btn-warning fw-semibold text-dark mb-0 d-none" title="Import an already prepared .pptx presentation into Private Draft">
          <i class="bi bi-upload"></i> Import .pptx Slides
        </label>
        <input type="file" id="importPptxInput" accept=".pptx" class="d-none" />
        <button type="button" id="addProjectSlideBtn" class="btn btn-sm btn-outline-cbe d-none">
          <i class="bi bi-plus-circle"></i> + Add Project Slide
        </button>
        <button type="button" id="deleteProjectSlideBtn" class="btn btn-sm btn-outline-danger d-none">
          <i class="bi bi-trash"></i> Delete Slide
        </button>
        <button type="button" id="exportOfficialDeckBtn" class="btn btn-sm btn-cbe-primary fw-semibold">
          <i class="bi bi-file-earmark-slides-fill"></i> Download Official CBE .pptx
        </button>
      </div>
    </div>
    <div id="activeProjectSlideCanvas"></div>
  `;

  mainEl.appendChild(sec);

  document.getElementById("approveSlidesBtn")?.addEventListener("click", approveAndPublishSlides);
  document.getElementById("discardSlideDraftBtn")?.addEventListener("click", discardSlideDraft);
  document.getElementById("exportOfficialDeckBtn")?.addEventListener("click", exportOfficialCbeSlidesPptx);

  document.getElementById("addProjectSlideBtn")?.addEventListener("click", () => {
    if (!canCurrentUserEdit()) return;
    const name = prompt("Enter new CBE Project Title:");
    if (!name || !name.trim()) return;
    state.draftProjectSlides.push({
      id: `proj-${Date.now()}`,
      projectName: name.trim(),
      vendorLine: "Vendor: TBD | Implementer: TBD | PM: TBD",
      weekPeriod: "Weekly Status Update",
      contractSigned: "TBD",
      kickOff: "TBD",
      statusBanner: "IN PROGRESS",
      contractDetails: "Contract Period: TBD | Value: TBD",
      weeklyActivities: ["Enter weekly activity..."],
      plannedActivities: [{ activity: "Milestone 1", weight: "10%", actual: "0%", remark: "In progress" }],
      issueLog: [{ issue: "No issues logged", date: "-", owner: "-", status: "Open" }],
      nextWeekPlan: ["Enter next week plan..."],
      reasonForDeviation: ["On schedule"],
      escalations: ["None"],
      keyBlockers: ["None"],
      kpis: { cumPlan: "0%", cumActual: "0%", cumDeviation: "0%", weeklyPlan: "0%", weeklyActual: "0%", weeklyDeviation: "0%" }
    });
    state.activeProjectIndex = state.draftProjectSlides.length - 1;
    saveSlideDraftLocally(true);
    renderProjectSlideDeck();
  });

  document.getElementById("deleteProjectSlideBtn")?.addEventListener("click", () => {
    if (!canCurrentUserEdit()) return;
    if (state.draftProjectSlides.length <= 1) {
      alert("At least one project slide must remain.");
      return;
    }
    const target = state.draftProjectSlides[state.activeProjectIndex];
    if (!confirm(`Delete slide "${target.projectName}" from your draft?`)) return;
    state.draftProjectSlides.splice(state.activeProjectIndex, 1);
    state.activeProjectIndex = Math.max(0, state.activeProjectIndex - 1);
    saveSlideDraftLocally(true);
    renderProjectSlideDeck();
  });

  document.getElementById("importPptxInput")?.addEventListener("change", async (e) => {
    const file = e.target.files[0];
    if (!file || !canCurrentUserEdit()) return;
    try {
      const importedSlides = await parseUploadedPptxSlides(file);
      if (!importedSlides || importedSlides.length === 0) {
        alert("No readable slides found in the uploaded .pptx file.");
        return;
      }
      const replaceExisting = confirm(
        `Extracted ${importedSlides.length} project slide(s) from "${file.name}".\n\nClick OK to replace current draft slides with these imported slides, or Cancel to append them.`
      );
      if (replaceExisting) {
        state.draftProjectSlides = importedSlides;
        state.activeProjectIndex = 0;
      } else {
        state.draftProjectSlides.push(...importedSlides);
        state.activeProjectIndex = state.draftProjectSlides.length - importedSlides.length;
      }
      saveSlideDraftLocally(true);
      renderProjectSlideDeck();
      alert(
        `Imported ${importedSlides.length} slide(s) into your Private Draft. Review or tweak any field, then click "Approve & Publish to Stakeholders".`
      );
    } catch (err) {
      console.error("PPTX import error:", err);
      alert("Could not parse .pptx file: " + err.message);
    } finally {
      e.target.value = "";
    }
  });
}

async function parseUploadedPptxSlides(file) {
  if (!window.JSZip) {
    throw new Error("ZIP parser is still loading. Please try again in 2 seconds.");
  }
  const arrayBuf = await file.arrayBuffer();
  const zip = await window.JSZip.loadAsync(arrayBuf);

  // Extract official CBE logo image from ppt/media/
  const mediaFiles = Object.keys(zip.files)
    .filter((name) => /^ppt\/media\/image\d+\.(png|jpg|jpeg)$/i.test(name))
    .sort((a, b) => {
      const nA = parseInt(a.match(/image(\d+)/i)[1], 10);
      const nB = parseInt(b.match(/image(\d+)/i)[1], 10);
      return nA - nB;
    });
  if (mediaFiles.length > 0) {
    const ext = mediaFiles[0].split(".").pop().toLowerCase();
    const mime = ext === "png" ? "image/png" : "image/jpeg";
    const base64Logo = await zip.files[mediaFiles[0]].async("base64");
    state.cbeLogoDataUrl = `data:${mime};base64,${base64Logo}`;
    localStorage.setItem("weeklysync_cbe_logo", state.cbeLogoDataUrl);
    applyCbeLogoAcrossPortal();
  }

  const slideFiles = Object.keys(zip.files)
    .filter((name) => /^ppt\/slides\/slide\d+\.xml$/i.test(name))
    .sort((a, b) => {
      const numA = parseInt(a.match(/slide(\d+)/i)[1], 10);
      const numB = parseInt(b.match(/slide(\d+)/i)[1], 10);
      return numA - numB;
    });

  const parser = new DOMParser();
  const parsedSlides = [];

  for (let i = 0; i < slideFiles.length; i++) {
    const xmlStr = await zip.files[slideFiles[i]].async("string");
    const doc = parser.parseFromString(xmlStr, "application/xml");

    const shapeTexts = [];
    doc.querySelectorAll("sp").forEach((sp) => {
      const paras = [];
      sp.querySelectorAll("p").forEach((pEl) => {
        const runs = Array.from(pEl.querySelectorAll("t")).map((t) => t.textContent).join("");
        if (runs.trim()) paras.push(runs.trim());
      });
      if (paras.length > 0) shapeTexts.push(paras);
    });

    const tables = [];
    doc.querySelectorAll("tbl").forEach((tbl) => {
      const rows = [];
      tbl.querySelectorAll("tr").forEach((tr) => {
        const cells = [];
        tr.querySelectorAll("tc").forEach((tc) => {
          const cellText = Array.from(tc.querySelectorAll("t"))
            .map((t) => t.textContent)
            .join(" ")
            .replace(/\s+/g, " ")
            .trim();
          cells.push(cellText);
        });
        if (cells.some(Boolean)) rows.push(cells);
      });
      if (rows.length > 0) tables.push(rows);
    });

    const allFlatLines = shapeTexts.flat().map((s) => s.replace(/\s+/g, " ").trim());

    // Separate Vendor/PM from Weekly Period even if they share a single shape line
    const rawVendorWeekLine = allFlatLines.find((l) => /vendor:|implementer:|pm:/i.test(l)) || "";
    const weekMatch = rawVendorWeekLine.match(/((?:weekly|week)\s+[a-z0-9\s,-]+202\d)/i)
      || allFlatLines.map((l) => l.match(/^((?:weekly|week)\s+[a-z0-9\s,-]+202\d)$/i)).find(Boolean);

    const weekPeriod = weekMatch ? weekMatch[1].trim() : "Weekly Status Update";
    const vendorLine = rawVendorWeekLine
      ? rawVendorWeekLine.replace(weekPeriod, "").replace(/\s+/g, " ").trim()
      : "Vendor: TBD | PM: TBD";

    const contractDetails =
      allFlatLines.find((l) => /contract period|value\s*:/i.test(l)) || "Contract Period: TBD | Value: TBD";

    // Filter out structural labels so Slide 6 picks "DataLake House - Hardware" instead of "PROJECT ASSIGNED"
    const ignoreTitleRegex = /^(vendor:|implementer:|pm:|weekly|week\s*\d|contract|project assigned|kick-off|formal|issue log|weekly activities|planned activities|cumulative|weekly plan|weekly actual|ytd|deviation|escalations|key blockers|next week|reason for|on track|delayed|overall:)/i;
    const knownProjectCandidates = allFlatLines.filter(
      (l) => l.length > 2 && l.length < 75 && !ignoreTitleRegex.test(l) && !/^\d+(\.\d+)?\s*%$/.test(l)
    );
    const projectName = knownProjectCandidates[0] || `Project Slide ${i + 1}`;

    const signedShape = shapeTexts.find((paras) => /contract signed|project assigned/i.test(paras[0] || ""));
    const contractSigned = signedShape && signedShape[1] ? signedShape[1] : "TBD";

    const kickShape = shapeTexts.find((paras) => /^kick-off/i.test(paras[0] || ""));
    const kickOff = kickShape && kickShape[1] ? kickShape[1] : "TBD";
    const kickSubNote = kickShape && kickShape[2] ? kickShape[2] : "FORMAL PROJECT KICK-OFF HELD";

    const statusBanner =
      allFlatLines.find((l) => /^(on track|delayed|overall:\s*green|at risk)/i.test(l)) || "On track";

    // Separate Planned Activities table vs Issue Log table
    let plannedActivities = [];
    let issueLog = [];

    tables.forEach((tbl) => {
      const headerStr = (tbl[0] || []).join(" ").toLowerCase();
      if (/weight|actual|remark|planned/i.test(headerStr)) {
        plannedActivities = tbl.slice(1).map((r) => ({
          activity: r[0] || "-",
          weight: r[1] || "-",
          actual: r[2] || "-",
          remark: r[3] || "In progress"
        }));
      } else if (/issue|date|responsible|status/i.test(headerStr)) {
        issueLog = tbl.slice(1).map((r) => ({
          issue: r[0] || "-",
          date: r[1] || "-",
          owner: r[2] || "-",
          status: r[3] || "Open"
        }));
      }
    });

    if (plannedActivities.length === 0) {
      plannedActivities = [{ activity: "No planned activities listed", weight: "-", actual: "-", remark: "-" }];
    }
    if (issueLog.length === 0) {
      issueLog = [{ issue: "No issues reported", date: "-", owner: "-", status: "-" }];
    }

    const headingGuard = /^(issue log|weekly activities|planned activities|next week plan|reason for deviation|escalations|key blockers|cumulative|weekly plan|weekly actual|deviation)/i;
    const extractSectionBullets = (headingRegex, fallback) => {
      const matchingShape = shapeTexts.find((paras) => headingRegex.test(paras[0] || ""));
      if (matchingShape && matchingShape.length > 1) {
        const items = matchingShape.slice(1).filter((line) => !headingGuard.test(line));
        if (items.length > 0) return items;
      }
      return fallback;
    };

    const weeklyActivities = extractSectionBullets(/weekly activities/i, ["Review weekly activities"]);
    const nextWeekPlan = extractSectionBullets(/next week plan/i, ["Continue planned milestones"]);
    const reasonForDeviation = extractSectionBullets(/reason for deviation/i, ["See deviation notes"]);
    const escalations = extractSectionBullets(/escalations/i, ["None"]);
    const keyBlockers = extractSectionBullets(/key blockers|challenges/i, ["None"]);

    // Extract KPI numbers from the 3 summary boxes (Plan box, Actual box, Deviation box)
    const extractValueByLabel = (labelRegex, fallback = "0%") => {
      for (const paras of shapeTexts) {
        for (let idx = 0; idx < paras.length; idx++) {
          if (labelRegex.test(paras[idx])) {
            // Check same line after label or next line
            const inlineVal = paras[idx].replace(labelRegex, "").trim();
            if (inlineVal) return inlineVal;
            if (paras[idx + 1] && !/^(cumulative|weekly|ytd|deviation)/i.test(paras[idx + 1])) {
              return paras[idx + 1];
            }
          }
        }
      }
      return fallback;
    };

    const devShape = shapeTexts.find((paras) => /^deviation/i.test(paras[0] || ""));
    const deviationDetail =
      devShape && devShape.length > 1 ? devShape.slice(1).join(" ") : extractValueByLabel(/^deviation/i, "0%");

    parsedSlides.push({
      id: `imported-${Date.now()}-${i}`,
      projectName,
      vendorLine,
      weekPeriod,
      contractSigned,
      kickOff,
      kickSubNote,
      statusBanner,
      contractDetails,
      weeklyActivities,
      plannedActivities,
      issueLog,
      nextWeekPlan,
      reasonForDeviation,
      escalations,
      keyBlockers,
      kpis: {
        cumPlan: extractValueByLabel(/cumulative plan/i, "0%"),
        cumActual: extractValueByLabel(/cumulative actual/i, "0%"),
        cumDeviation: deviationDetail,
        weeklyPlan: extractValueByLabel(/weekly plan/i, "0%"),
        weeklyActual: extractValueByLabel(/weekly actual/i, "0%"),
        weeklyDeviation: extractValueByLabel(/weekly deviation/i, "0%")
      }
    });
  }

  return parsedSlides;
}

function renderProjectSlideDeck() {
  const tabsEl = document.getElementById("projectSlideTabs");
  const canvasEl = document.getElementById("activeProjectSlideCanvas");
  if (!tabsEl || !canvasEl) return;

  const editable = canCurrentUserEdit();
  const slidesList = getVisibleSlidesForCurrentUser();

  const approvalBar = document.getElementById("slideApprovalBar");
  const statusBadge = document.getElementById("slideDraftStatusBadge");
  const infoText = document.getElementById("slideApprovalInfoText");
  const discardBtn = document.getElementById("discardSlideDraftBtn");

  if (approvalBar) approvalBar.classList.toggle("d-none", !editable);
  document.getElementById("importPptxLabel")?.classList.toggle("d-none", !editable);
  document.getElementById("addProjectSlideBtn")?.classList.toggle("d-none", !editable);
  document.getElementById("deleteProjectSlideBtn")?.classList.toggle("d-none", !editable);

  if (editable && statusBadge && infoText) {
    if (state.hasUnpublishedSlideDraft) {
      statusBadge.className = "badge text-bg-warning text-dark";
      statusBadge.innerHTML = '<i class="bi bi-eye-slash-fill me-1"></i> Private Draft (Not Yet Visible to Stakeholders)';
      infoText.textContent = "Edit any field below, then click Approve & Publish to release to VPs, Directors, and Team.";
      discardBtn?.classList.remove("d-none");
    } else {
      statusBadge.className = "badge text-bg-success";
      statusBadge.innerHTML = '<i class="bi bi-check-circle-fill me-1"></i> Approved &amp; Live';
      const approvedDate = state.slidesApprovalMeta?.approvedAt
        ? new Date(state.slidesApprovalMeta.approvedAt).toLocaleString([], { dateStyle: "medium", timeStyle: "short" })
        : "";
      infoText.textContent = `Last approved by ${state.slidesApprovalMeta?.approvedBy || "Manager"} (${approvedDate})`;
      discardBtn?.classList.add("d-none");
    }
  }

  if (state.activeProjectIndex >= slidesList.length) {
    state.activeProjectIndex = 0;
  }

  tabsEl.innerHTML = "";
  slidesList.forEach((proj, idx) => {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = `btn btn-sm ${idx === state.activeProjectIndex ? "btn-cbe-primary fw-semibold" : "btn-outline-cbe"}`;
    btn.textContent = proj.projectName;
    btn.onclick = () => {
      state.activeProjectIndex = idx;
      renderProjectSlideDeck();
    };
    tabsEl.appendChild(btn);
  });

  const p = slidesList[state.activeProjectIndex] || slidesList[0];
  if (!p) return;

  const isDelayed = /delayed|overdue|blocked|risk/i.test(p.statusBanner);
  const statusBg = isDelayed ? "#dc3545" : "#a3d977";
  const statusFg = isDelayed ? "#ffffff" : "#143601";
  const approvedStamp = state.slidesApprovalMeta?.approvedAt
    ? `Approved by ${state.slidesApprovalMeta.approvedBy} • ${new Date(state.slidesApprovalMeta.approvedAt).toLocaleDateString()}`
    : "Approved Executive Report";

  // 1-to-1 Visual Layout matching official CBE Weekly Project Status Slide
  canvasEl.innerHTML = `
    <div class="card shadow border-0 overflow-hidden bg-white">
      <!-- Official Solid Purple Header Banner with Gold Bottom Line -->
      <div class="p-3 text-white d-flex flex-wrap align-items-center justify-content-between gap-3"
           style="background-color: #6f1d6c; border-bottom: 4px solid #c99a1e;">
        <div class="d-flex align-items-center gap-3 flex-grow-1">
          <div class="cbe-logo-badge bg-white">
            ${getCbeLogoHtml(34)}
          </div>
          <div class="flex-grow-1">
            <h4 class="fw-bold mb-1 text-white" data-slide-field="projectName">${p.projectName}</h4>
            <div class="d-flex flex-wrap align-items-center justify-content-between gap-2 small">
              <span class="opacity-90" data-slide-field="vendorLine">${p.vendorLine}</span>
              <span class="fw-semibold" style="color: #f2c94c;" data-slide-field="weekPeriod">${p.weekPeriod}</span>
            </div>
          </div>
        </div>

        <div class="d-flex flex-column align-items-end gap-1">
          <div class="px-4 py-2 rounded fw-bold text-center"
               style="background-color: ${statusBg}; color: ${statusFg}; min-width: 140px;"
               data-slide-field="statusBanner">${p.statusBanner}</div>
          <span class="small opacity-75">
            ${editable ? '<i class="bi bi-pencil-square"></i> Click any field to edit draft' : `<i class="bi bi-patch-check-fill"></i> ${approvedStamp}`}
          </span>
        </div>
      </div>

      <!-- Contract Period & Value Sub-bar -->
      <div class="px-3 py-1 bg-light border-bottom d-flex flex-wrap justify-content-between align-items-center small text-muted">
        <span class="fw-semibold" data-slide-field="contractDetails">${p.contractDetails}</span>
      </div>

      <!-- 5 Lavender & Gold Top Metric Cards (Matches Official Slide Row 2) -->
      <div class="p-3 bg-white">
        <div class="row g-2 mb-3">
          <!-- Card 1: Contract Signed -->
          <div class="col-6 col-lg">
            <div class="h-100 p-2 px-3 rounded" style="background-color: #f3e8f5; border-left: 5px solid #a88938;">
              <div class="small fw-bold text-muted mb-1">CONTRACT SIGNED</div>
              <div class="fs-5 fw-bold cbe-purple-text" data-slide-field="contractSigned">${p.contractSigned}</div>
            </div>
          </div>

          <!-- Card 2: Kick-Off -->
          <div class="col-6 col-lg">
            <div class="h-100 p-2 px-3 rounded" style="background-color: #f3e8f5; border-left: 5px solid #a88938;">
              <div class="small fw-bold text-muted mb-1">KICK-OFF</div>
              <div class="fs-5 fw-bold cbe-purple-text" data-slide-field="kickOff">${p.kickOff}</div>
              <div class="fw-bold text-muted mt-1" style="font-size: 0.7rem;" data-slide-field="kickSubNote">${p.kickSubNote || "FORMAL PROJECT KICK-OFF HELD"}</div>
            </div>
          </div>

          <!-- Card 3: Cumulative Plan & Weekly Plan -->
          <div class="col-6 col-lg">
            <div class="h-100 p-2 px-3 rounded vstack justify-content-between" style="background-color: #f3e8f5; border-left: 5px solid #a88938;">
              <div class="d-flex justify-content-between align-items-center">
                <span class="small fw-bold text-muted">CUMULATIVE PLAN</span>
                <span class="fs-5 fw-bold cbe-purple-text" data-kpi-key="cumPlan">${p.kpis.cumPlan}</span>
              </div>
              <div class="d-flex justify-content-between align-items-center mt-1">
                <span class="small fw-bold text-muted">WEEKLY PLAN</span>
                <span class="fs-5 fw-bold cbe-purple-text" data-kpi-key="weeklyPlan">${p.kpis.weeklyPlan}</span>
              </div>
            </div>
          </div>

          <!-- Card 4: Cumulative Actual & Weekly Actual -->
          <div class="col-6 col-lg">
            <div class="h-100 p-2 px-3 rounded vstack justify-content-between" style="background-color: #f3e8f5; border-left: 5px solid #a88938;">
              <div class="d-flex justify-content-between align-items-center">
                <span class="small fw-bold text-muted">CUMULATIVE ACTUAL</span>
                <span class="fs-5 fw-bold cbe-purple-text" data-kpi-key="cumActual">${p.kpis.cumActual}</span>
              </div>
              <div class="d-flex justify-content-between align-items-center mt-1">
                <span class="small fw-bold text-muted">WEEKLY ACTUAL</span>
                <span class="fs-5 fw-bold cbe-purple-text" data-kpi-key="weeklyActual">${p.kpis.weeklyActual}</span>
              </div>
            </div>
          </div>

          <!-- Card 5: Deviation Callout -->
          <div class="col-12 col-lg">
            <div class="h-100 p-2 px-3 rounded" style="background-color: #f3e8f5; border-left: 5px solid #a88938;">
              <div class="small fw-bold text-muted mb-1">DEVIATION</div>
              <div class="small fw-bold text-danger" data-kpi-key="cumDeviation">${p.kpis.cumDeviation}</div>
            </div>
          </div>
        </div>

        <!-- Two-Column Main Tables & Notes -->
        <div class="row g-3">
          <!-- LEFT COLUMN: WEEKLY ACTIVITIES + PLANNED ACTIVITIES TABLE -->
          <div class="col-lg-6 vstack gap-3">
            <div>
              <div class="d-flex justify-content-between align-items-center mb-1">
                <h6 class="fw-bold mb-0" style="color: #b85d19;">WEEKLY ACTIVITIES</h6>
                ${editable ? `<button type="button" class="btn btn-sm btn-outline-cbe py-0 px-2" id="addWeeklyActBtn">+ Add Activity</button>` : ""}
              </div>
              <div class="p-2 px-3 rounded border bg-light mb-2">
                <ul class="small mb-0 ps-3 vstack gap-1">
                  ${p.weeklyActivities
                    .map(
                      (act, i) => `
                    <li class="d-flex justify-content-between align-items-start gap-2">
                      <span class="flex-grow-1" data-arr="weeklyActivities" data-idx="${i}">${act}</span>
                      ${editable ? `<button type="button" class="btn btn-link btn-sm text-danger p-0" data-del-arr="weeklyActivities" data-idx="${i}" title="Remove"><i class="bi bi-x"></i></button>` : ""}
                    </li>`
                    )
                    .join("")}
                </ul>
              </div>

              <div class="d-flex justify-content-between align-items-center mb-1">
                <span class="small fw-bold text-muted">PLANNED ACTIVITIES BREAKDOWN</span>
                ${editable ? `<button type="button" class="btn btn-sm btn-outline-cbe py-0 px-2" id="addPlannedActBtn">+ Add Row</button>` : ""}
              </div>
              <div class="table-responsive">
                <table class="table table-sm table-bordered align-middle mb-0 small bg-white">
                  <thead style="background-color: #6f1d6c; color: #fff;">
                    <tr>
                      <th>PLANNED ACTIVITIES</th>
                      <th style="width: 75px;">WEIGHT</th>
                      <th style="width: 75px;">ACTUAL</th>
                      <th style="width: 115px;">REMARK</th>
                      ${editable ? `<th style="width: 34px;"></th>` : ""}
                    </tr>
                  </thead>
                  <tbody>
                    ${p.plannedActivities
                      .map(
                        (row, i) => `
                      <tr>
                        <td data-plan-idx="${i}" data-plan-key="activity">${row.activity}</td>
                        <td data-plan-idx="${i}" data-plan-key="weight">${row.weight}</td>
                        <td data-plan-idx="${i}" data-plan-key="actual">${row.actual}</td>
                        <td class="fw-semibold" data-plan-idx="${i}" data-plan-key="remark">${row.remark}</td>
                        ${editable ? `<td class="text-center"><button type="button" class="btn btn-link btn-sm text-danger p-0" data-del-plan="${i}"><i class="bi bi-trash"></i></button></td>` : ""}
                      </tr>`
                      )
                      .join("")}
                  </tbody>
                </table>
              </div>
            </div>
          </div>

          <!-- RIGHT COLUMN: ISSUE LOG + QUADRANT BOXES -->
          <div class="col-lg-6 vstack gap-3">
            <div>
              <div class="d-flex justify-content-between align-items-center mb-1">
                <h6 class="fw-bold mb-0" style="color: #b85d19;">ISSUE LOG</h6>
                ${editable ? `<button type="button" class="btn btn-sm btn-outline-danger py-0 px-2" id="addIssueRowBtn">+ Add Issue</button>` : ""}
              </div>
              <div class="table-responsive">
                <table class="table table-sm table-bordered align-middle mb-0 small bg-white">
                  <thead style="background-color: #6f1d6c; color: #fff;">
                    <tr>
                      <th>LIST OF ISSUE</th>
                      <th style="width: 95px;">DATE REPORTED</th>
                      <th style="width: 120px;">RESPONSIBLE PERSON</th>
                      <th style="width: 95px;">STATUS</th>
                      ${editable ? `<th style="width: 34px;"></th>` : ""}
                    </tr>
                  </thead>
                  <tbody>
                    ${p.issueLog
                      .map(
                        (iss, i) => `
                      <tr>
                        <td data-iss-idx="${i}" data-iss-key="issue">${iss.issue}</td>
                        <td data-iss-idx="${i}" data-iss-key="date">${iss.date}</td>
                        <td data-iss-idx="${i}" data-iss-key="owner">${iss.owner}</td>
                        <td class="fw-semibold" data-iss-idx="${i}" data-iss-key="status">${iss.status}</td>
                        ${editable ? `<td class="text-center"><button type="button" class="btn btn-link btn-sm text-danger p-0" data-del-iss="${i}"><i class="bi bi-trash"></i></button></td>` : ""}
                      </tr>`
                      )
                      .join("")}
                  </tbody>
                </table>
              </div>
            </div>

            <div class="row g-2">
              ${[
                { arr: "nextWeekPlan", title: "NEXT WEEK PLAN (INCLUDING BACK-LOG)", border: "border-primary", titleCls: "cbe-purple-text" },
                { arr: "reasonForDeviation", title: "REASON FOR DEVIATION", border: "border-warning", titleCls: "cbe-purple-text" },
                { arr: "escalations", title: "ESCALATIONS", border: "border-info", titleCls: "cbe-purple-text" },
                { arr: "keyBlockers", title: "KEY BLOCKERS / CHALLENGES", border: "border-danger", titleCls: "text-danger" }
              ]
                .map(
                  (q) => `
                <div class="col-md-6">
                  <div class="card p-2 px-3 h-100 border-start border-4 ${q.border}">
                    <div class="d-flex justify-content-between align-items-center mb-1">
                      <div class="fw-bold small ${q.titleCls}">${q.title}</div>
                      ${editable ? `<button type="button" class="btn btn-link btn-sm p-0 text-decoration-none" data-add-arr="${q.arr}">+ Add</button>` : ""}
                    </div>
                    <ul class="small mb-0 ps-3">
                      ${p[q.arr]
                        .map(
                          (x, i) => `
                        <li class="d-flex justify-content-between align-items-start gap-1">
                          <span class="flex-grow-1" data-arr="${q.arr}" data-idx="${i}">${x}</span>
                          ${editable ? `<button type="button" class="btn btn-link btn-sm text-danger p-0" data-del-arr="${q.arr}" data-idx="${i}"><i class="bi bi-x"></i></button>` : ""}
                        </li>`
                        )
                        .join("")}
                    </ul>
                  </div>
                </div>`
                )
                .join("")}
            </div>
          </div>
        </div>
      </div>
    </div>
  `;

  if (editable) {
    const markDraftModified = () => {
      saveSlideDraftLocally(true);
      if (statusBadge && infoText) {
        statusBadge.className = "badge text-bg-warning text-dark";
        statusBadge.innerHTML = '<i class="bi bi-eye-slash-fill me-1"></i> Private Draft (Not Yet Visible to Stakeholders)';
        infoText.textContent = "Edit any field below, then click Approve & Publish to release to VPs, Directors, and Team.";
        discardBtn?.classList.remove("d-none");
      }
    };

    canvasEl.querySelectorAll("[data-slide-field]").forEach((el) => {
      el.contentEditable = "true";
      el.addEventListener("blur", () => {
        if (p[el.dataset.slideField] !== el.textContent.trim()) {
          p[el.dataset.slideField] = el.textContent.trim();
          markDraftModified();
        }
      });
    });

    canvasEl.querySelectorAll("[data-arr]").forEach((el) => {
      el.contentEditable = "true";
      el.addEventListener("blur", () => {
        const idx = Number(el.dataset.idx);
        if (p[el.dataset.arr][idx] !== el.textContent.trim()) {
          p[el.dataset.arr][idx] = el.textContent.trim();
          markDraftModified();
        }
      });
    });

    canvasEl.querySelectorAll("[data-plan-idx]").forEach((el) => {
      el.contentEditable = "true";
      el.addEventListener("blur", () => {
        const idx = Number(el.dataset.planIdx);
        if (p.plannedActivities[idx][el.dataset.planKey] !== el.textContent.trim()) {
          p.plannedActivities[idx][el.dataset.planKey] = el.textContent.trim();
          markDraftModified();
        }
      });
    });

    canvasEl.querySelectorAll("[data-iss-idx]").forEach((el) => {
      el.contentEditable = "true";
      el.addEventListener("blur", () => {
        const idx = Number(el.dataset.issIdx);
        if (p.issueLog[idx][el.dataset.issKey] !== el.textContent.trim()) {
          p.issueLog[idx][el.dataset.issKey] = el.textContent.trim();
          markDraftModified();
        }
      });
    });

    canvasEl.querySelectorAll("[data-kpi-key]").forEach((el) => {
      el.contentEditable = "true";
      el.addEventListener("blur", () => {
        if (p.kpis[el.dataset.kpiKey] !== el.textContent.trim()) {
          p.kpis[el.dataset.kpiKey] = el.textContent.trim();
          markDraftModified();
        }
      });
    });

    canvasEl.querySelectorAll("[data-add-arr]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const txt = prompt("Add new item:");
        if (txt && txt.trim()) {
          p[btn.dataset.addArr].push(txt.trim());
          saveSlideDraftLocally(true);
          renderProjectSlideDeck();
        }
      });
    });

    canvasEl.querySelectorAll("[data-del-arr]").forEach((btn) => {
      btn.addEventListener("click", () => {
        p[btn.dataset.delArr].splice(Number(btn.dataset.idx), 1);
        saveSlideDraftLocally(true);
        renderProjectSlideDeck();
      });
    });

    canvasEl.querySelectorAll("[data-del-plan]").forEach((btn) => {
      btn.addEventListener("click", () => {
        p.plannedActivities.splice(Number(btn.dataset.delPlan), 1);
        saveSlideDraftLocally(true);
        renderProjectSlideDeck();
      });
    });

    canvasEl.querySelectorAll("[data-del-iss]").forEach((btn) => {
      btn.addEventListener("click", () => {
        p.issueLog.splice(Number(btn.dataset.delIss), 1);
        saveSlideDraftLocally(true);
        renderProjectSlideDeck();
      });
    });

    document.getElementById("addWeeklyActBtn")?.addEventListener("click", () => {
      const txt = prompt("Enter new Weekly Activity:");
      if (txt && txt.trim()) {
        p.weeklyActivities.push(txt.trim());
        saveSlideDraftLocally(true);
        renderProjectSlideDeck();
      }
    });

    document.getElementById("addPlannedActBtn")?.addEventListener("click", () => {
      const activity = prompt("Planned Activity Name:");
      if (!activity || !activity.trim()) return;
      const weight = prompt("Weight (e.g. 0.25 or 10%):", "0.10") || "-";
      const actual = prompt("Actual (e.g. 0.10 or 5%):", "0.00") || "-";
      const remark = prompt("Remark (e.g. In progress / COMPLETED):", "In progress") || "In progress";
      p.plannedActivities.push({ activity: activity.trim(), weight, actual, remark });
      saveSlideDraftLocally(true);
      renderProjectSlideDeck();
    });

    document.getElementById("addIssueRowBtn")?.addEventListener("click", () => {
      const issue = prompt("Issue Description:");
      if (!issue || !issue.trim()) return;
      const date = prompt("Date Reported:", new Date().toLocaleDateString([], { month: "short", day: "2-digit", year: "numeric" })) || "-";
      const owner = prompt("Responsible Person / Team:", "CBE Team") || "-";
      const status = prompt("Status (Open / In progress / Resolved):", "Open") || "Open";
      p.issueLog.push({ issue: issue.trim(), date, owner, status });
      saveSlideDraftLocally(true);
      renderProjectSlideDeck();
    });
  }
}

function renderProjectSlideDeck() {
  const tabsEl = document.getElementById("projectSlideTabs");
  const canvasEl = document.getElementById("activeProjectSlideCanvas");
  if (!tabsEl || !canvasEl) return;

  const editable = canCurrentUserEdit();
  const slidesList = getVisibleSlidesForCurrentUser();

  const approvalBar = document.getElementById("slideApprovalBar");
  const statusBadge = document.getElementById("slideDraftStatusBadge");
  const infoText = document.getElementById("slideApprovalInfoText");
  const discardBtn = document.getElementById("discardSlideDraftBtn");

  if (approvalBar) approvalBar.classList.toggle("d-none", !editable);
  document.getElementById("importPptxLabel")?.classList.toggle("d-none", !editable);
  document.getElementById("addProjectSlideBtn")?.classList.toggle("d-none", !editable);
  document.getElementById("deleteProjectSlideBtn")?.classList.toggle("d-none", !editable);

  if (editable && statusBadge && infoText) {
    if (state.hasUnpublishedSlideDraft) {
      statusBadge.className = "badge text-bg-warning text-dark";
      statusBadge.innerHTML = '<i class="bi bi-eye-slash-fill me-1"></i> Private Draft (Not Yet Visible to Stakeholders)';
      infoText.textContent = "Edit any field below, then click Approve & Publish to release to VPs, Directors, and Team.";
      discardBtn?.classList.remove("d-none");
    } else {
      statusBadge.className = "badge text-bg-success";
      statusBadge.innerHTML = '<i class="bi bi-check-circle-fill me-1"></i> Approved &amp; Live';
      const approvedDate = state.slidesApprovalMeta?.approvedAt
        ? new Date(state.slidesApprovalMeta.approvedAt).toLocaleString([], { dateStyle: "medium", timeStyle: "short" })
        : "";
      infoText.textContent = `Last approved by ${state.slidesApprovalMeta?.approvedBy || "Manager"} (${approvedDate})`;
      discardBtn?.classList.add("d-none");
    }
  }

  if (state.activeProjectIndex >= slidesList.length) {
    state.activeProjectIndex = 0;
  }

  tabsEl.innerHTML = "";
  slidesList.forEach((proj, idx) => {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = `btn btn-sm ${idx === state.activeProjectIndex ? "btn-cbe-primary fw-semibold" : "btn-outline-cbe"}`;
    btn.textContent = proj.projectName;
    btn.onclick = () => {
      state.activeProjectIndex = idx;
      renderProjectSlideDeck();
    };
    tabsEl.appendChild(btn);
  });

  const p = slidesList[state.activeProjectIndex] || slidesList[0];
  if (!p) return;

  const isDelayed = /delayed|overdue|blocked/i.test(p.statusBanner);
  const bannerColor = isDelayed ? "#dc3545" : "#198754";
  const approvedStamp = state.slidesApprovalMeta?.approvedAt
    ? `Approved by ${state.slidesApprovalMeta.approvedBy} • ${new Date(state.slidesApprovalMeta.approvedAt).toLocaleDateString()}`
    : "Approved Executive Report";

  canvasEl.innerHTML = `
    <div class="card shadow border-0 overflow-hidden" style="border-top: 5px solid #842580 !important;">
      <div class="p-3 bg-white border-bottom d-flex flex-wrap align-items-center justify-content-between gap-2">
        <div class="d-flex align-items-center gap-3">
          <div class="cbe-logo-badge">
            <svg width="26" height="26" viewBox="0 0 36 36" fill="none">
              <circle cx="18" cy="18" r="15" stroke="#c99a1e" stroke-width="2.2" />
              <polygon points="18,5 29,11.5 29,24.5 18,31 7,24.5 7,11.5" stroke="#842580" stroke-width="2" fill="rgba(201,154,30,0.18)" />
              <circle cx="18" cy="18" r="5" fill="#c99a1e" />
            </svg>
          </div>
          <div>
            <h4 class="fw-bold mb-0 cbe-purple-text" data-slide-field="projectName">${p.projectName}</h4>
            <div class="small text-muted fw-semibold" data-slide-field="vendorLine">${p.vendorLine}</div>
          </div>
        </div>
        <div class="text-end">
          <span class="badge px-3 py-2 fs-6" style="background-color: #842580; color: #f2c94c;" data-slide-field="weekPeriod">${p.weekPeriod}</span>
          ${
            !editable
              ? `<div class="small text-success fw-semibold mt-1"><i class="bi bi-patch-check-fill"></i> ${approvedStamp}</div>`
              : `<div class="small text-muted mt-1"><i class="bi bi-pencil-square"></i> Click any field to prepare draft before publishing</div>`
          }
        </div>
      </div>

      <div class="px-3 py-2 d-flex flex-wrap align-items-center justify-content-between gap-2 text-white" style="background-color: #842580;">
        <div class="small fw-semibold" data-slide-field="contractDetails">${p.contractDetails}</div>
        <div class="d-flex flex-wrap align-items-center gap-2 small">
          <span class="badge bg-light text-dark">CONTRACT SIGNED: <strong data-slide-field="contractSigned">${p.contractSigned}</strong></span>
          <span class="badge bg-light text-dark">KICK-OFF: <strong data-slide-field="kickOff">${p.kickOff}</strong></span>
          <span class="badge fw-bold" style="background-color: ${bannerColor};" data-slide-field="statusBanner">${p.statusBanner}</span>
        </div>
      </div>

      <div class="card-body p-3 bg-light">
        <div class="row g-3">
          <div class="col-lg-6 vstack gap-3">
            <div class="card p-3">
              <div class="d-flex justify-content-between align-items-center mb-2">
                <h6 class="fw-bold cbe-purple-text mb-0"><i class="bi bi-check2-square me-1"></i> WEEKLY ACTIVITIES</h6>
                ${editable ? `<button type="button" class="btn btn-sm btn-outline-cbe py-0 px-2" id="addWeeklyActBtn">+ Add</button>` : ""}
              </div>
              <ul class="small mb-0 ps-3 vstack gap-1">
                ${p.weeklyActivities
                  .map(
                    (act, i) => `
                  <li class="d-flex justify-content-between align-items-start gap-2">
                    <span class="flex-grow-1" data-arr="weeklyActivities" data-idx="${i}">${act}</span>
                    ${editable ? `<button type="button" class="btn btn-link btn-sm text-danger p-0" data-del-arr="weeklyActivities" data-idx="${i}" title="Remove"><i class="bi bi-x"></i></button>` : ""}
                  </li>`
                  )
                  .join("")}
              </ul>
            </div>

            <div class="card p-3">
              <div class="d-flex justify-content-between align-items-center mb-2">
                <h6 class="fw-bold cbe-purple-text mb-0"><i class="bi bi-table me-1"></i> PLANNED ACTIVITIES</h6>
                ${editable ? `<button type="button" class="btn btn-sm btn-outline-cbe py-0 px-2" id="addPlannedActBtn">+ Add Row</button>` : ""}
              </div>
              <div class="table-responsive">
                <table class="table table-sm table-bordered align-middle mb-0 small bg-white">
                  <thead style="background-color: #842580; color: #fff;">
                    <tr>
                      <th>PLANNED ACTIVITIES</th>
                      <th style="width: 75px;">WEIGHT</th>
                      <th style="width: 75px;">ACTUAL</th>
                      <th style="width: 110px;">REMARK</th>
                      ${editable ? `<th style="width: 34px;"></th>` : ""}
                    </tr>
                  </thead>
                  <tbody>
                    ${p.plannedActivities
                      .map(
                        (row, i) => `
                      <tr>
                        <td data-plan-idx="${i}" data-plan-key="activity">${row.activity}</td>
                        <td data-plan-idx="${i}" data-plan-key="weight">${row.weight}</td>
                        <td data-plan-idx="${i}" data-plan-key="actual">${row.actual}</td>
                        <td class="fw-semibold" data-plan-idx="${i}" data-plan-key="remark">${row.remark}</td>
                        ${editable ? `<td class="text-center"><button type="button" class="btn btn-link btn-sm text-danger p-0" data-del-plan="${i}"><i class="bi bi-trash"></i></button></td>` : ""}
                      </tr>`
                      )
                      .join("")}
                  </tbody>
                </table>
              </div>
            </div>
          </div>

          <div class="col-lg-6 vstack gap-3">
            <div class="card p-3">
              <div class="d-flex justify-content-between align-items-center mb-2">
                <h6 class="fw-bold text-danger mb-0"><i class="bi bi-exclamation-triangle-fill me-1"></i> ISSUE LOG</h6>
                ${editable ? `<button type="button" class="btn btn-sm btn-outline-danger py-0 px-2" id="addIssueRowBtn">+ Add Issue</button>` : ""}
              </div>
              <div class="table-responsive">
                <table class="table table-sm table-bordered align-middle mb-0 small bg-white">
                  <thead class="table-dark">
                    <tr>
                      <th>LIST OF ISSUE</th>
                      <th style="width: 90px;">DATE</th>
                      <th style="width: 115px;">RESPONSIBLE</th>
                      <th style="width: 95px;">STATUS</th>
                      ${editable ? `<th style="width: 34px;"></th>` : ""}
                    </tr>
                  </thead>
                  <tbody>
                    ${p.issueLog
                      .map(
                        (iss, i) => `
                      <tr>
                        <td data-iss-idx="${i}" data-iss-key="issue">${iss.issue}</td>
                        <td data-iss-idx="${i}" data-iss-key="date">${iss.date}</td>
                        <td data-iss-idx="${i}" data-iss-key="owner">${iss.owner}</td>
                        <td class="fw-semibold" data-iss-idx="${i}" data-iss-key="status">${iss.status}</td>
                        ${editable ? `<td class="text-center"><button type="button" class="btn btn-link btn-sm text-danger p-0" data-del-iss="${i}"><i class="bi bi-trash"></i></button></td>` : ""}
                      </tr>`
                      )
                      .join("")}
                  </tbody>
                </table>
              </div>
            </div>

            <div class="row g-2">
              ${[
                { arr: "nextWeekPlan", title: "NEXT WEEK PLAN (INCLUDING BACK-LOG)", border: "border-primary", titleCls: "cbe-purple-text" },
                { arr: "reasonForDeviation", title: "REASON FOR DEVIATION", border: "border-warning", titleCls: "cbe-purple-text" },
                { arr: "escalations", title: "ESCALATIONS", border: "border-info", titleCls: "cbe-purple-text" },
                { arr: "keyBlockers", title: "KEY BLOCKERS / CHALLENGES", border: "border-danger", titleCls: "text-danger" }
              ]
                .map(
                  (q) => `
                <div class="col-md-6">
                  <div class="card p-2 px-3 h-100 border-start border-4 ${q.border}">
                    <div class="d-flex justify-content-between align-items-center mb-1">
                      <div class="fw-bold small ${q.titleCls}">${q.title}</div>
                      ${editable ? `<button type="button" class="btn btn-link btn-sm p-0 text-decoration-none" data-add-arr="${q.arr}">+ Add</button>` : ""}
                    </div>
                    <ul class="small mb-0 ps-3">
                      ${p[q.arr]
                        .map(
                          (x, i) => `
                        <li class="d-flex justify-content-between align-items-start gap-1">
                          <span class="flex-grow-1" data-arr="${q.arr}" data-idx="${i}">${x}</span>
                          ${editable ? `<button type="button" class="btn btn-link btn-sm text-danger p-0" data-del-arr="${q.arr}" data-idx="${i}"><i class="bi bi-x"></i></button>` : ""}
                        </li>`
                        )
                        .join("")}
                    </ul>
                  </div>
                </div>`
                )
                .join("")}
            </div>
          </div>
        </div>

        <div class="row g-2 mt-3">
          ${[
            { key: "cumPlan", label: "CUMULATIVE PLAN" },
            { key: "cumActual", label: "CUMULATIVE ACTUAL" },
            { key: "cumDeviation", label: "DEVIATION" },
            { key: "weeklyPlan", label: "WEEKLY PLAN" },
            { key: "weeklyActual", label: "WEEKLY ACTUAL" },
            { key: "weeklyDeviation", label: "WEEKLY DEVIATION" }
          ]
            .map(
              (box) => `
            <div class="col-6 col-md-2">
              <div class="card text-center p-2 border-top border-3" style="border-color: #c99a1e !important;">
                <div class="text-muted fw-bold" style="font-size: 0.68rem;">${box.label}</div>
                <div class="fs-5 fw-bold cbe-purple-text" data-kpi-key="${box.key}">${p.kpis[box.key]}</div>
              </div>
            </div>`
            )
            .join("")}
        </div>
      </div>
    </div>
  `;

  if (editable) {
    const markDraftModified = () => {
      saveSlideDraftLocally(true);
      if (statusBadge && infoText) {
        statusBadge.className = "badge text-bg-warning text-dark";
        statusBadge.innerHTML = '<i class="bi bi-eye-slash-fill me-1"></i> Private Draft (Not Yet Visible to Stakeholders)';
        infoText.textContent = "Edit any field below, then click Approve & Publish to release to VPs, Directors, and Team.";
        discardBtn?.classList.remove("d-none");
      }
    };

    canvasEl.querySelectorAll("[data-slide-field]").forEach((el) => {
      el.contentEditable = "true";
      el.addEventListener("blur", () => {
        if (p[el.dataset.slideField] !== el.textContent.trim()) {
          p[el.dataset.slideField] = el.textContent.trim();
          markDraftModified();
        }
      });
    });

    canvasEl.querySelectorAll("[data-arr]").forEach((el) => {
      el.contentEditable = "true";
      el.addEventListener("blur", () => {
        const idx = Number(el.dataset.idx);
        if (p[el.dataset.arr][idx] !== el.textContent.trim()) {
          p[el.dataset.arr][idx] = el.textContent.trim();
          markDraftModified();
        }
      });
    });

    canvasEl.querySelectorAll("[data-plan-idx]").forEach((el) => {
      el.contentEditable = "true";
      el.addEventListener("blur", () => {
        const idx = Number(el.dataset.planIdx);
        if (p.plannedActivities[idx][el.dataset.planKey] !== el.textContent.trim()) {
          p.plannedActivities[idx][el.dataset.planKey] = el.textContent.trim();
          markDraftModified();
        }
      });
    });

    canvasEl.querySelectorAll("[data-iss-idx]").forEach((el) => {
      el.contentEditable = "true";
      el.addEventListener("blur", () => {
        const idx = Number(el.dataset.issIdx);
        if (p.issueLog[idx][el.dataset.issKey] !== el.textContent.trim()) {
          p.issueLog[idx][el.dataset.issKey] = el.textContent.trim();
          markDraftModified();
        }
      });
    });

    canvasEl.querySelectorAll("[data-kpi-key]").forEach((el) => {
      el.contentEditable = "true";
      el.addEventListener("blur", () => {
        if (p.kpis[el.dataset.kpiKey] !== el.textContent.trim()) {
          p.kpis[el.dataset.kpiKey] = el.textContent.trim();
          markDraftModified();
        }
      });
    });

    canvasEl.querySelectorAll("[data-add-arr]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const txt = prompt("Add new item:");
        if (txt && txt.trim()) {
          p[btn.dataset.addArr].push(txt.trim());
          saveSlideDraftLocally(true);
          renderProjectSlideDeck();
        }
      });
    });

    canvasEl.querySelectorAll("[data-del-arr]").forEach((btn) => {
      btn.addEventListener("click", () => {
        p[btn.dataset.delArr].splice(Number(btn.dataset.idx), 1);
        saveSlideDraftLocally(true);
        renderProjectSlideDeck();
      });
    });

    canvasEl.querySelectorAll("[data-del-plan]").forEach((btn) => {
      btn.addEventListener("click", () => {
        p.plannedActivities.splice(Number(btn.dataset.delPlan), 1);
        saveSlideDraftLocally(true);
        renderProjectSlideDeck();
      });
    });

    canvasEl.querySelectorAll("[data-del-iss]").forEach((btn) => {
      btn.addEventListener("click", () => {
        p.issueLog.splice(Number(btn.dataset.delIss), 1);
        saveSlideDraftLocally(true);
        renderProjectSlideDeck();
      });
    });

    document.getElementById("addWeeklyActBtn")?.addEventListener("click", () => {
      const txt = prompt("Enter new Weekly Activity:");
      if (txt && txt.trim()) {
        p.weeklyActivities.push(txt.trim());
        saveSlideDraftLocally(true);
        renderProjectSlideDeck();
      }
    });

    document.getElementById("addPlannedActBtn")?.addEventListener("click", () => {
      const activity = prompt("Planned Activity Name:");
      if (!activity || !activity.trim()) return;
      const weight = prompt("Weight (e.g. 0.25 or 10%):", "0.10") || "-";
      const actual = prompt("Actual (e.g. 0.10 or 5%):", "0.00") || "-";
      const remark = prompt("Remark (e.g. In progress / COMPLETED):", "In progress") || "In progress";
      p.plannedActivities.push({ activity: activity.trim(), weight, actual, remark });
      saveSlideDraftLocally(true);
      renderProjectSlideDeck();
    });

    document.getElementById("addIssueRowBtn")?.addEventListener("click", () => {
      const issue = prompt("Issue Description:");
      if (!issue || !issue.trim()) return;
      const date = prompt("Date Reported:", new Date().toLocaleDateString([], { month: "short", day: "2-digit", year: "numeric" })) || "-";
      const owner = prompt("Responsible Person / Team:", "CBE Team") || "-";
      const status = prompt("Status (Open / In progress / Resolved):", "Open") || "Open";
      p.issueLog.push({ issue: issue.trim(), date, owner, status });
      saveSlideDraftLocally(true);
      renderProjectSlideDeck();
    });
  }
}

async function exportOfficialCbeSlidesPptx() {
  if (!window.PptxGenJS) {
    alert("PowerPoint library is still loading. Please try again in 2 seconds.");
    return;
  }

  const slidesToExport = getVisibleSlidesForCurrentUser();
  const pptx = new window.PptxGenJS();
  pptx.layout = "LAYOUT_WIDE";
  const CBE_PURPLE = "842580";
  const CBE_GOLD = "C99A1E";
  const CBE_LIGHT = "F6EEF6";

  slidesToExport.forEach((p) => {
    const slide = pptx.addSlide();
    slide.background = { color: "FFFFFF" };

    slide.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: 13.33, h: 0.85, fill: { color: CBE_PURPLE }, line: { color: CBE_GOLD, width: 1.5 } });
    if (state.cbeLogoDataUrl && state.cbeLogoDataUrl.startsWith("data:image")) {
      slide.addImage({ data: state.cbeLogoDataUrl, x: 0.25, y: 0.1, w: 0.65, h: 0.65 });
    }
    slide.addText(p.projectName, { x: 1.05, y: 0.08, w: 8.0, h: 0.4, fontSize: 18, bold: true, color: "FFFFFF" });
    slide.addText(p.vendorLine, { x: 1.05, y: 0.46, w: 8.0, h: 0.3, fontSize: 10, color: "F3E5F5" });
    slide.addShape(pptx.ShapeType.rect, { x: 9.2, y: 0.15, w: 3.8, h: 0.52, fill: { color: CBE_PURPLE } });
    slide.addText(p.weekPeriod, { x: 9.25, y: 0.2, w: 3.7, h: 0.4, fontSize: 11, bold: true, color: "F2C94C", align: "center" });

    slide.addShape(pptx.ShapeType.rect, { x: 0, y: 0.85, w: 13.33, h: 0.42, fill: { color: CBE_PURPLE } });
    slide.addText(p.contractDetails, { x: 0.4, y: 0.9, w: 7.2, h: 0.32, fontSize: 9.5, bold: true, color: "FFFFFF" });
    slide.addText(
      `CONTRACT SIGNED: ${p.contractSigned}  |  KICK-OFF: ${p.kickOff}  |  ${p.statusBanner}`,
      { x: 7.5, y: 0.9, w: 5.5, h: 0.32, fontSize: 9.5, bold: true, color: "F2C94C", align: "right" }
    );

    slide.addShape(pptx.ShapeType.rect, { x: 0.35, y: 1.4, w: 6.1, h: 1.65, fill: { color: CBE_LIGHT }, line: { color: CBE_PURPLE, width: 0.75 } });
    slide.addText("WEEKLY ACTIVITIES", { x: 0.48, y: 1.46, w: 5.8, h: 0.3, fontSize: 11, bold: true, color: CBE_PURPLE });
    slide.addText(p.weeklyActivities.map((a) => `• ${a}`).join("\n"), { x: 0.48, y: 1.78, w: 5.8, h: 1.2, fontSize: 9.5, color: "222222" });

    const planRows = [
      [
        { text: "PLANNED ACTIVITIES", options: { bold: true, color: "FFFFFF", fill: CBE_PURPLE } },
        { text: "WEIGHT", options: { bold: true, color: "FFFFFF", fill: CBE_PURPLE } },
        { text: "ACTUAL", options: { bold: true, color: "FFFFFF", fill: CBE_PURPLE } },
        { text: "REMARK", options: { bold: true, color: "FFFFFF", fill: CBE_PURPLE } }
      ],
      ...p.plannedActivities.map((r) => [r.activity, r.weight, r.actual, r.remark])
    ];
    slide.addTable(planRows, {
      x: 0.35,
      y: 3.18,
      w: 6.1,
      fontSize: 9,
      border: { pt: 0.5, color: "CCCCCC" },
      colW: [3.1, 0.85, 0.85, 1.3]
    });

    const issRows = [
      [
        { text: "LIST OF ISSUE", options: { bold: true, color: "FFFFFF", fill: "333333" } },
        { text: "DATE", options: { bold: true, color: "FFFFFF", fill: "333333" } },
        { text: "RESPONSIBLE", options: { bold: true, color: "FFFFFF", fill: "333333" } },
        { text: "STATUS", options: { bold: true, color: "FFFFFF", fill: "333333" } }
      ],
      ...p.issueLog.map((i) => [i.issue, i.date, i.owner, i.status])
    ];
    slide.addTable(issRows, {
      x: 6.7,
      y: 1.4,
      w: 6.25,
      fontSize: 8.5,
      border: { pt: 0.5, color: "CCCCCC" },
      colW: [2.85, 1.0, 1.3, 1.1]
    });

    const boxes = [
      { title: "NEXT WEEK PLAN (INCLUDING BACK-LOG)", items: p.nextWeekPlan, x: 6.7, y: 3.75 },
      { title: "REASON FOR DEVIATION", items: p.reasonForDeviation, x: 9.9, y: 3.75 },
      { title: "ESCALATIONS", items: p.escalations, x: 6.7, y: 5.05 },
      { title: "KEY BLOCKERS / CHALLENGES", items: p.keyBlockers, x: 9.9, y: 5.05 }
    ];
    boxes.forEach((b) => {
      slide.addShape(pptx.ShapeType.rect, { x: b.x, y: b.y, w: 3.05, h: 1.2, fill: { color: "FAFAFA" }, line: { color: CBE_GOLD, width: 0.75 } });
      slide.addText(b.title, { x: b.x + 0.1, y: b.y + 0.05, w: 2.85, h: 0.25, fontSize: 8, bold: true, color: CBE_PURPLE });
      slide.addText(b.items.map((it) => `• ${it}`).join("\n"), { x: b.x + 0.1, y: b.y + 0.3, w: 2.85, h: 0.85, fontSize: 8, color: "222222" });
    });

    const kpiItems = [
      { label: "CUMULATIVE PLAN", val: p.kpis.cumPlan },
      { label: "CUMULATIVE ACTUAL", val: p.kpis.cumActual },
      { label: "DEVIATION", val: p.kpis.cumDeviation },
      { label: "WEEKLY PLAN", val: p.kpis.weeklyPlan },
      { label: "WEEKLY ACTUAL", val: p.kpis.weeklyActual },
      { label: "WEEKLY DEVIATION", val: p.kpis.weeklyDeviation }
    ];
    kpiItems.forEach((k, i) => {
      const kx = 0.35 + i * 2.13;
      slide.addShape(pptx.ShapeType.rect, { x: kx, y: 6.45, w: 2.0, h: 0.85, fill: { color: CBE_LIGHT }, line: { color: CBE_GOLD, width: 1 } });
      slide.addText(k.label, { x: kx + 0.05, y: 6.5, w: 1.9, h: 0.25, fontSize: 7.5, bold: true, color: "555555", align: "center" });
      slide.addText(k.val, { x: kx + 0.05, y: 6.78, w: 1.9, h: 0.4, fontSize: 14, bold: true, color: CBE_PURPLE, align: "center" });
    });
  });

  await pptx.writeFile({ fileName: `Final_Projects_Status_Update_Weekly_${new Date().toISOString().slice(0, 10)}.pptx` });
}

/* ==================== 2. POWERPOINT BUTTON BESIDE EXCEL ==================== */

function switchToPortalTab(targetId) {
  document.querySelectorAll(".portal-view").forEach((sec) => {
    sec.classList.toggle("d-none", sec.id !== targetId);
  });
  document.querySelectorAll(".cbe-nav-link").forEach((link) => {
    link.classList.toggle("active", link.getAttribute("data-nav-target") === targetId);
  });
}

function updateRolePowerPointButtons() {
  const pptBtn = document.getElementById("exportPptBtn");
  if (!pptBtn) return;
  const editable = canCurrentUserEdit();
  if (editable) {
    pptBtn.className = "btn btn-sm btn-warning fw-semibold text-dark";
    pptBtn.title = "Open Draft Slide Editor to modify and approve weekly PowerPoint report";
    pptBtn.innerHTML = '<i class="bi bi-pencil-square"></i> Prepare PowerPoint';
  } else {
    pptBtn.className = "btn btn-sm btn-outline-cbe fw-semibold";
    pptBtn.title = "View Manager-approved Weekly Project Status Slides";
    pptBtn.innerHTML = '<i class="bi bi-easel2-fill"></i> View PowerPoint';
  }
}

function injectPreparePowerPointButton() {
  const exportExcelBtn = document.getElementById("exportExcelBtn");
  const container = exportExcelBtn?.parentElement;
  if (!container || document.getElementById("exportPptBtn")) return;

  const pptBtn = document.createElement("button");
  pptBtn.type = "button";
  pptBtn.id = "exportPptBtn";
  pptBtn.className = "btn btn-sm btn-outline-cbe fw-semibold";
  pptBtn.innerHTML = '<i class="bi bi-easel2-fill"></i> View PowerPoint';
  pptBtn.addEventListener("click", () => {
    renderProjectSlideDeck();
    switchToPortalTab("projectSlidesSection");
    window.scrollTo({ top: 0, behavior: "smooth" });
  });

  exportExcelBtn.insertAdjacentElement("afterend", pptBtn);
  updateRolePowerPointButtons();
}

/* ==================== 3. DATE PICKER, DURATION & AUTO-CLEAR HELPERS ==================== */

function formatDurationNumber(val) {
  const str = String(val ?? "").trim();
  const num = parseFloat(str.replace(/[^0-9.]/g, ""));
  return !isNaN(num) ? String(num) : str;
}

function parseMsProjectDateToIso(dateStr) {
  const s = String(dateStr || "").trim();
  if (!s) return "";
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;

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
      const range = document.createRange();
      range.selectNodeContents(el);
      const sel = window.getSelection();
      sel.removeAllRanges();
      sel.addRange(range);
    }
  });
}

/* ==================== 4. MANUAL EXCEL, SHEET PROTECTION & FLEXIBLE COLUMNS ==================== */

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

/* ==================== 5. TOP-LEVEL TASK & HIERARCHICAL SUB-ACTIVITY INSERTION ==================== */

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

/* ==================== 6. MEETING SCHEDULER, COUNTDOWN, ZOOM & DELETE ==================== */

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

/* ==================== 7. VP / DIRECTOR / TEAM COMMENTS BOARD ==================== */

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

/* ==================== 8. AUTH, USER REGISTRY, WBS GRID & SYNC ==================== */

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
                <input type="text" id="newUsernameInput" class="form-control form-control-sm" placeholder="e.g. Habtamu Tassew or Netsi" required />
              </div>
              <div class="col-8 col-md-4">
                <label class="form-label small text-muted fw-semibold mb-1">Assigned Role</label>
                <select id="newUserRoleSelect" class="form-select form-select-sm">
                  <option value="Manager">Manager (Modify & Approve)</option>
                  <option value="VP">VP / Director (View Only)</option>
                  <option value="Team Member">Team Member (View Only)</option>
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
    if (!state.hasUnsavedChanges && !state.hasUnpublishedSlideDraft && document.visibilityState === "visible") {
      fetchLatestFromJavaBackend(true);
    }
  }, 30000);

  document.addEventListener("visibilitychange", () => {
    if (document.visibilityState === "visible" && !state.hasUnsavedChanges && !state.hasUnpublishedSlideDraft) {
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
        if (rows[0].slidesApprovalMeta) {
          state.slidesApprovalMeta = rows[0].slidesApprovalMeta;
          localStorage.setItem("weeklysync_slides_approval", JSON.stringify(state.slidesApprovalMeta));
        }
        if (rows[0].cbeLogoDataUrl) {
          state.cbeLogoDataUrl = rows[0].cbeLogoDataUrl;
          localStorage.setItem("weeklysync_cbe_logo", state.cbeLogoDataUrl);
          applyCbeLogoAcrossPortal();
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
    if (sheetName === PROJECT_SLIDES_KEY) {
      if (rows.length > 0) {
        state.publishedProjectSlides = rows;
        localStorage.setItem("weeklysync_published_slides", JSON.stringify(state.publishedProjectSlides));
        if (!state.hasUnpublishedSlideDraft) {
          state.draftProjectSlides = cloneData(rows);
          localStorage.setItem("weeklysync_draft_slides", JSON.stringify(state.draftProjectSlides));
        }
        renderProjectSlideDeck();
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
  wrappedSheets[META_SHEET_KEY] = {
    rows: [
      {
        execBrief: state.execBrief,
        meeting: state.meeting,
        slidesApprovalMeta: state.slidesApprovalMeta,
        cbeLogoDataUrl: state.cbeLogoDataUrl.startsWith("data:image") ? state.cbeLogoDataUrl : ""
      }
    ]
  };
  wrappedSheets[COMMENTS_SHEET_KEY] = { rows: state.comments };
  wrappedSheets[PROJECT_SLIDES_KEY] = { rows: state.publishedProjectSlides };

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
      ? `${state.user.role} mode — edit WBS rows or prepare Weekly Project Status Slides in draft before clicking Approve & Publish.`
      : `${state.user.role} read-only view — viewing Manager-approved WBS schedule and Weekly Project Status Slides.`;
  }

  updateRolePowerPointButtons();
  showPasswordWarningBanner();
  renderProjectSlideDeck();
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
        const isoVal = parseMsProjectDateToIso(cellText);
        const dateWrap = document.createElement("div");
        dateWrap.className = "d-flex align-items-center gap-1";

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
      switchToPortalTab(navEl.getAttribute("data-nav-target"));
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
