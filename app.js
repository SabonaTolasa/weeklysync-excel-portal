import {
  parseExcelFile,
  exportWorkbookToXlsx,
  getDefaultStarterWorkbook,
  analyzeWbsRows
} from "./excel-engine.js";
import { publishWorkbookToFirestore, subscribeToWorkbookUpdates, fetchPortalStateFromFirestore } from "./firebase-config.js";
const JAVA_API_BASE = "https://cbs-upgrade.onrender.com/api/reports";
const DEFAULT_TEMP_PASSWORD = "2026";
const USERS_SHEET_KEY = "__WEEKLYSYNC_USERS__";
const META_SHEET_KEY = "WEEKLYSYNC_META";
const COMMENTS_SHEET_KEY = "__WEEKLYSYNC_COMMENTS__";
const PROJECT_SLIDES_KEY = "__WEEKLYSYNC_PROJECT_SLIDES__";
const INITIAL_USERS = [
  {
    username: "Sabona",
    role: "Developer",
    password: DEFAULT_TEMP_PASSWORD,
    mustChangePassword: true
  }
];
let _stateInitialized = false;
function getDefaultProjectSlides() {
  return [
    {
      id: "cbs-upgrade",
      scopeName: "Transact Main",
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
      kpiRows: [
        { planLabel: "CUMULATIVE PLAN", planVal: "100 %", actualLabel: "CUMULATIVE ACTUAL", actualVal: "75 %", devLabel: "DEVIATION", devVal: "25 %" },
        { planLabel: "YTD PLAN", planVal: "53.89%", actualLabel: "YTD ACTUAL", actualVal: "28.89%", devLabel: "DEVIATION", devVal: "25 %" },
        { planLabel: "WEEKLY PLAN", planVal: "1%", actualLabel: "WEEKLY ACTUAL", actualVal: "1%", devLabel: "DEVIATION", devVal: "0 %" }
      ],
      kpis: {
        cumPlan: "100 %",
        cumActual: "75 %",
        cumDeviation: "25 %",
        weeklyPlan: "1%",
        weeklyActual: "1%",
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
const DEFAULT_CBS_SLIDE_SCOPES = [
  "Transact Main",
  "Transact Subs",
  "AC to AA",
  "MM to AD",
  "TPH",
  "OCP Main",
  "OCP Subs"
];
function getCustomSlideScopes() {
  try {
    const saved = JSON.parse(localStorage.getItem("weeklysync_custom_slide_scopes") || "[]");
    return Array.isArray(saved) ? saved.map((s) => String(s || "").trim()).filter(Boolean) : [];
  } catch (_) {
    return [];
  }
}
function getDefaultScopeListFallback() {
  const seen = new Set();
  const out = [];
  [...DEFAULT_CBS_SLIDE_SCOPES, ...getCustomSlideScopes()].forEach((sc) => {
    const key = sc.toLowerCase();
    if (!seen.has(key)) {
      seen.add(key);
      out.push(sc);
    }
  });
  return out;
}
function getPublishedSlideScopesList() {
  if (Array.isArray(state.publishedSlideScopesList) && state.publishedSlideScopesList.length > 0) {
    return state.publishedSlideScopesList;
  }
  try {
    const saved = JSON.parse(localStorage.getItem("weeklysync_published_slide_scopes_list") || "null");
    if (Array.isArray(saved) && saved.length > 0) {
      state.publishedSlideScopesList = saved.map((s) => String(s || "").trim()).filter(Boolean);
      return state.publishedSlideScopesList;
    }
  } catch (_) {}
  try {
    const legacy = JSON.parse(localStorage.getItem("weeklysync_slide_scopes_list") || "null");
    if (Array.isArray(legacy) && legacy.length > 0) {
      state.publishedSlideScopesList = legacy.map((s) => String(s || "").trim()).filter(Boolean);
      return state.publishedSlideScopesList;
    }
  } catch (_) {}
  state.publishedSlideScopesList = getDefaultScopeListFallback();
  return state.publishedSlideScopesList;
}
function getDraftSlideScopesList() {
  if (Array.isArray(state.draftSlideScopesList) && state.draftSlideScopesList.length > 0) {
    return state.draftSlideScopesList;
  }
  try {
    const saved = JSON.parse(localStorage.getItem("weeklysync_draft_slide_scopes_list") || "null");
    if (Array.isArray(saved) && saved.length > 0) {
      state.draftSlideScopesList = saved.map((s) => String(s || "").trim()).filter(Boolean);
      return state.draftSlideScopesList;
    }
  } catch (_) {}
  state.draftSlideScopesList = [...getPublishedSlideScopesList()];
  return state.draftSlideScopesList;
}
function getSlideScopesList() {
  if (!_stateInitialized) return getDefaultScopeListFallback();
  return canCurrentUserEdit() ? getDraftSlideScopesList() : getPublishedSlideScopesList();
}
function saveDraftSlideScopesList(list) {
  const cleanList = [];
  const seen = new Set();
  (list || []).forEach((s) => {
    const t = String(s || "").trim();
    if (t && !seen.has(t.toLowerCase())) {
      seen.add(t.toLowerCase());
      cleanList.push(t);
    }
  });
  state.draftSlideScopesList = cleanList;
  localStorage.setItem("weeklysync_draft_slide_scopes_list", JSON.stringify(cleanList));
}
function savePublishedSlideScopesList(list) {
  const cleanList = [];
  const seen = new Set();
  (list || []).forEach((s) => {
    const t = String(s || "").trim();
    if (t && !seen.has(t.toLowerCase())) {
      seen.add(t.toLowerCase());
      cleanList.push(t);
    }
  });
  state.publishedSlideScopesList = cleanList;
  localStorage.setItem("weeklysync_published_slide_scopes_list", JSON.stringify(cleanList));
  localStorage.setItem("weeklysync_slide_scopes_list", JSON.stringify(cleanList));
}
function registerCustomSlideScope(scopeName) {
  const clean = String(scopeName || "").trim();
  if (!clean) return;
  const current = getDraftSlideScopesList();
  if (!current.some((s) => s.toLowerCase() === clean.toLowerCase())) {
    saveDraftSlideScopesList([...current, clean]);
  }
}
function renameSlideScope(oldName, newName) {
  const oldClean = String(oldName || "").trim();
  const newClean = String(newName || "").trim();
  if (!oldClean || !newClean || oldClean === newClean) return;
  const list = getDraftSlideScopesList().map((sc) =>
    sc.toLowerCase() === oldClean.toLowerCase() ? newClean : sc
  );
  saveDraftSlideScopesList(list);
  // Migrate draft status entry to new scope name (leaving published status untouched until Publish)
  const draftMap = getDraftScopeStatusesMap();
  if (draftMap[oldClean]) {
    draftMap[newClean] = draftMap[oldClean];
    delete draftMap[oldClean];
    saveDraftScopeStatusesMap(draftMap);
  }
  // Update draft slides referencing old scope name
  (state.draftProjectSlides || []).forEach((sl) => {
    if (String(sl.scopeName || "").trim().toLowerCase() === oldClean.toLowerCase()) {
      sl.scopeName = newClean;
    }
  });
  if (state.activeSlideScope && state.activeSlideScope.toLowerCase() === oldClean.toLowerCase()) {
    state.activeSlideScope = newClean;
  }
  saveSlideDraftLocally(true);
}
function deleteSlideScope(scopeName) {
  if (!canCurrentUserEdit()) return;
  const clean = String(scopeName || "").trim();
  if (!clean) return;
  const currentList = getDraftSlideScopesList();
  if (currentList.length <= 1) {
    alert("At least one scope must remain.");
    return;
  }
  if (!confirm(`Delete scope "${clean}"?`)) return;
  const nextList = currentList.filter((sc) => sc.toLowerCase() !== clean.toLowerCase());
  saveDraftSlideScopesList(nextList);
  const draftMap = getDraftScopeStatusesMap();
  delete draftMap[clean];
  saveDraftScopeStatusesMap(draftMap);
  const fallbackScope = nextList[0] || "Transact Main";
  (state.draftProjectSlides || []).forEach((sl) => {
    if (String(sl.scopeName || "").trim().toLowerCase() === clean.toLowerCase()) {
      sl.scopeName = fallbackScope;
    }
  });
  if (state.activeSlideScope && state.activeSlideScope.toLowerCase() === clean.toLowerCase()) {
    state.activeSlideScope = "__ALL__";
  }
  saveSlideDraftLocally(true);
  renderProjectSlideDeck();
}
function getAllowedSlideScopes() {
  return getSlideScopesList();
}
function normalizeToAllowedScope(rawScope) {
  const clean = String(rawScope || "").trim();
  const allowed = getAllowedSlideScopes();
  const exact = allowed.find((s) => s.toLowerCase() === clean.toLowerCase());
  if (exact) return exact;
  if (/transact.*sub/i.test(clean)) return "Transact Subs";
  if (/ocp.*sub/i.test(clean)) return "OCP Subs";
  if (/ocp/i.test(clean)) return "OCP Main";
  if (/tph|payment/i.test(clean)) return "TPH";
  if (/ac.*aa/i.test(clean)) return "AC to AA";
  if (/mm.*ad/i.test(clean)) return "MM to AD";
  return "Transact Main";
}
function getSlideScopeName(p) {
  if (!p) return "Transact Main";
  return normalizeToAllowedScope(p.scopeName);
}
function getUniqueSlideScopes(slidesList, includePredefined = true) {
  return getAllowedSlideScopes();
}
function normalizeProjectSlide(p) {
  if (!p) return p;
  if (!p.scopeName) {
    p.scopeName = getSlideScopeName(p);
  }
  if (!Array.isArray(p.kpiRows) || p.kpiRows.length === 0) {
    const k = p.kpis || {};
    p.kpiRows = [
      {
        planLabel: "CUMULATIVE PLAN",
        planVal: k.cumPlan || "0%",
        actualLabel: "CUMULATIVE ACTUAL",
        actualVal: k.cumActual || "0%",
        devLabel: "DEVIATION",
        devVal: k.cumDeviation || "0%"
      },
      {
        planLabel: "WEEKLY PLAN",
        planVal: k.weeklyPlan || "0%",
        actualLabel: "WEEKLY ACTUAL",
        actualVal: k.weeklyActual || "0%",
        devLabel: "DEVIATION",
        devVal: k.weeklyDeviation || "0%"
      }
    ];
  }
  return p;
}
const cloneData = (obj) => JSON.parse(JSON.stringify(obj));
const rawSavedPublished = JSON.parse(localStorage.getItem("weeklysync_published_slides") || "null");
const initialPublishedSlides = (Array.isArray(rawSavedPublished) && rawSavedPublished.length > 0
  ? rawSavedPublished
  : [getDefaultProjectSlides()[0]]
).map((sl) => ({ ...sl, scopeName: normalizeToAllowedScope(sl.scopeName) }));
const rawSavedDraft = JSON.parse(localStorage.getItem("weeklysync_draft_slides") || "null");
const initialDraftSlides = (Array.isArray(rawSavedDraft) && rawSavedDraft.length > 0
  ? rawSavedDraft
  : cloneData(initialPublishedSlides)
).map((sl) => ({ ...sl, scopeName: normalizeToAllowedScope(sl.scopeName) }));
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
    approvedBy: "Habtamu Tassew / Sabona",
    approvedAt: new Date().toISOString()
  },
  cbeLogoDataUrl: localStorage.getItem("weeklysync_cbe_logo") || "./cbe-logo.png",
  hasUnpublishedSlideDraft: localStorage.getItem("weeklysync_slides_dirty") === "1",
  activeSlideScope: "__ALL__",
  activeProjectIndex: 0,
  deletedSheets: JSON.parse(localStorage.getItem("weeklysync_deleted_sheets") || "[]"),
  sheets: getDefaultStarterWorkbook(),
  activeSheet: "Program Plan",
  searchQuery: "",
  viewFilter: "all", // "all" | "summary" | "delayed"
  collapsedNodes: new Set(),
  hasUnsavedChanges: false
};
_stateInitialized = true;
let authModalInstance = null;
let deferredInstallPrompt = null;
window.addEventListener("beforeinstallprompt", (e) => {
  e.preventDefault();
  deferredInstallPrompt = e;
});
function forceUnblockPageOverlay() {
  document.querySelectorAll(".modal-backdrop").forEach((el) => el.remove());
  document.body.classList.remove("modal-open");
  document.body.style.removeProperty("overflow");
  document.body.style.removeProperty("padding-right");
  document.body.style.pointerEvents = "auto";
  const mainEl = document.querySelector("main");
  if (mainEl) {
    mainEl.style.pointerEvents = "auto";
    mainEl.style.filter = "none";
    mainEl.style.opacity = "1";
  }
}
function injectAlwaysClickableMobileBar() {
  document.getElementById("alwaysClickableMobileBar")?.remove();
}
let autoRefreshTimer = null;
let countdownTimer = null;
function enforceStrictLoginGate() {
  ensureInitialUsersPresent();
  const authenticated = Boolean(state.user && state.user.name);
  const topStrip = document.querySelector(".cbe-top-strip");
  const navEl = document.querySelector("nav.cbe-main-navbar");
  const mainEl = document.querySelector("main");
  const footerEl = document.querySelector("footer");
  const apkBox = document.getElementById("footerApkDownloadBox");
  if (!authenticated) {
    if (topStrip) topStrip.style.display = "none";
    if (navEl) navEl.style.display = "none";
    if (mainEl) mainEl.style.display = "none";
    if (footerEl) footerEl.style.display = "none";
    if (apkBox) apkBox.style.display = "none";
  } else {
    if (topStrip) topStrip.style.display = "";
    if (navEl) navEl.style.display = "";
    if (mainEl) {
      mainEl.style.display = "";
      mainEl.style.pointerEvents = "auto";
      mainEl.style.filter = "none";
      mainEl.style.opacity = "1";
    }
    if (footerEl) footerEl.style.display = "";
    if (apkBox) apkBox.style.display = "";
  }
}
function renderCustomLoginCardUI() {
  const modalEl = document.getElementById("authModal");
  if (!modalEl) return;
  modalEl.setAttribute("data-bs-backdrop", "static");
  modalEl.setAttribute("data-bs-keyboard", "false");
  const isLoggedOut = !(state.user && state.user.name);
  if (isLoggedOut) {
    modalEl.classList.add("show");
    modalEl.style.setProperty("display", "block", "important");
    modalEl.style.setProperty("opacity", "1", "important");
    modalEl.style.setProperty("visibility", "visible", "important");
    modalEl.style.setProperty("pointer-events", "auto", "important");
    modalEl.style.setProperty("z-index", "1090", "important");
    modalEl.style.setProperty("background-color", "#ffffff", "important");
  } else {
    modalEl.classList.remove("show");
    modalEl.style.removeProperty("display");
    modalEl.style.removeProperty("opacity");
    modalEl.style.removeProperty("visibility");
    modalEl.style.removeProperty("background-color");
  }
  const dialog = modalEl.querySelector(".modal-dialog");
  if (dialog) {
    dialog.className = "modal-dialog m-0 p-0";
    dialog.style.cssText = `
      width: 100vw !important;
      max-width: 100vw !important;
      min-height: 100dvh !important;
      margin: 0 !important;
      padding: 0 !important;
      transform: none !important;
      display: flex !important;
      align-items: center !important;
      justify-content: center !important;
      opacity: 1 !important;
      visibility: visible !important;
      pointer-events: auto !important;
    `;
  }
  const content = modalEl.querySelector(".modal-content");
  if (!content) return;
  content.className = "modal-content border-0 rounded-0";
  content.style.cssText = `
    width: 100vw !important;
    max-width: 100vw !important;
    min-height: 100dvh !important;
    background-color: #ffffff !important;
    box-shadow: none !important;
    border-radius: 0 !important;
    padding: 24px 16px !important;
    display: flex !important;
    flex-direction: column !important;
    align-items: center !important;
    justify-content: center !important;
    opacity: 1 !important;
    visibility: visible !important;
    pointer-events: auto !important;
  `;
  content.innerHTML = `
    <div id="wsFullDeviceLoginBox" class="w-100" style="max-width: 380px; opacity: 1; visibility: visible;">
      <div class="text-center mb-3">
        <div class="mx-auto mb-2 d-flex align-items-center justify-content-center rounded-3 shadow-sm border"
             style="width: 56px; height: 56px; background: #f6eef6;">
          <img src="${state.cbeLogoDataUrl || "./cbe-logo.png"}" alt="CBE Logo"
               style="width: 44px; height: 44px; object-fit: contain; border-radius: 50%;"
               onerror="this.style.display='none'" />
        </div>
        <h4 class="fw-bold mb-1" style="color: #0f172a; letter-spacing: -0.02em;">CBS Portal</h4>
        <div class="small text-secondary mb-2">Core Banking Upgrade &amp; WBS Execution</div>
        <span class="badge rounded-pill px-3 py-1 fw-semibold"
              style="background-color: #eef4ff; color: #2563eb; border: 1px solid #bfdbfe; font-size: 0.75rem;">
          <i class="bi bi-shield-check me-1"></i> Enterprise Access Control
        </span>
      </div>
      <div id="loginSessionNotice" class="p-2 px-3 rounded-3 mb-3 d-none"
           style="background-color: #fffbeb; border: 1px solid #fde68a; color: #78350f;"></div>
      <form id="loginForm" class="vstack gap-3">
        <div>
          <label for="loginNameInput" class="form-label fw-semibold small mb-1" style="color: #1e293b;">
            Username
          </label>
          <div class="input-group">
            <span class="input-group-text bg-white text-muted"><i class="bi bi-person"></i></span>
            <input type="text" id="loginNameInput" class="form-control"
                   placeholder="Enter username" required autocomplete="username" />
          </div>
        </div>
        <div id="adminPinGroup">
          <label for="adminPinInput" class="form-label fw-semibold small mb-1" style="color: #1e293b;">
            Password
          </label>
          <div class="input-group">
            <span class="input-group-text bg-white text-muted"><i class="bi bi-lock"></i></span>
            <input type="password" id="adminPinInput" class="form-control"
                   placeholder="••••••••" required autocomplete="current-password" />
            <button type="button" id="toggleLoginPasswordBtn" class="btn btn-outline-secondary bg-white text-muted"
                    title="Show or hide password" tabindex="-1">
              <i class="bi bi-eye"></i>
            </button>
          </div>
          <div class="d-flex align-items-center justify-content-end mt-1">
            <button type="button" id="forgotPasswordBtn" class="btn btn-link p-0 fw-semibold text-decoration-none"
                    style="font-size: 0.78rem; color: #2563eb;">
              <i class="bi bi-key me-1"></i>Forgot / Reset Password
            </button>
          </div>
        </div>
        <button type="submit" class="btn btn-primary w-100 py-2.5 fw-semibold rounded-3 shadow-sm mt-1"
                style="background-color: #2563eb; border-color: #2563eb;">
          <i class="bi bi-person-check me-1"></i> Sign In to My Account
        </button>
      </form>
      <div id="resetPasswordPanel" class="mt-3 p-3 rounded-3 border bg-light d-none">
        <div class="fw-bold small mb-2" style="color: #6f1d6c;">
          <i class="bi bi-arrow-repeat me-1"></i> Reset Account Password
        </div>
        <div class="vstack gap-2">
          <input type="text" id="resetUserTargetInput" class="form-control form-control-sm"
                 placeholder="Enter username to reset" />
          <input type="password" id="resetNewPasswordInput" class="form-control form-control-sm"
                 placeholder="New password" />
          <div class="d-flex gap-2">
            <button type="button" id="confirmResetPasswordBtn" class="btn btn-sm btn-success fw-semibold flex-grow-1">
              Save New Password
            </button>
            <button type="button" id="cancelResetPasswordBtn" class="btn btn-sm btn-outline-secondary">
              Cancel
            </button>
          </div>
        </div>
      </div>
    </div>
  `;
  document.getElementById("toggleLoginPasswordBtn")?.addEventListener("click", () => {
    const passInput = document.getElementById("adminPinInput");
    const icon = document.querySelector("#toggleLoginPasswordBtn i");
    if (!passInput) return;
    const nextType = passInput.type === "password" ? "text" : "password";
    passInput.type = nextType;
    if (icon) {
      icon.className = nextType === "password" ? "bi bi-eye" : "bi bi-eye-slash";
    }
  });
  document.getElementById("forgotPasswordBtn")?.addEventListener("click", () => {
    const panel = document.getElementById("resetPasswordPanel");
    const currentTypedName = document.getElementById("loginNameInput")?.value.trim() || "Sabona";
    const targetInput = document.getElementById("resetUserTargetInput");
    if (targetInput && !targetInput.value.trim()) {
      targetInput.value = currentTypedName;
    }
    panel?.classList.toggle("d-none");
  });
  document.getElementById("cancelResetPasswordBtn")?.addEventListener("click", () => {
    document.getElementById("resetPasswordPanel")?.classList.add("d-none");
  });
  document.getElementById("confirmResetPasswordBtn")?.addEventListener("click", async () => {
    const targetName = (document.getElementById("resetUserTargetInput")?.value || "").trim();
    const customPass = (document.getElementById("resetNewPasswordInput")?.value || "").trim();
    if (!targetName) {
      alert("Please enter a username to reset.");
      return;
    }
    ensureInitialUsersPresent();
    let account = state.usersRegistry.find(
      (u) => u.username.trim().toLowerCase() === targetName.toLowerCase()
    );
    if (!account) {
      const initMatch = INITIAL_USERS.find(
        (u) => u.username.trim().toLowerCase() === targetName.toLowerCase()
      );
      if (initMatch) {
        account = { ...initMatch };
        state.usersRegistry.unshift(account);
      } else {
        alert(`No user account found matching "${targetName}".`);
        return;
      }
    }
    const nextPass = customPass || DEFAULT_TEMP_PASSWORD;
    if (nextPass.length < 4) {
      alert("Password must be at least 4 characters.");
      return;
    }
    account.password = nextPass;
    account.mustChangePassword = nextPass === DEFAULT_TEMP_PASSWORD;
    account.passwordUpdatedAt = Date.now();
    saveUsersRegistryLocal();
    const loginNameEl = document.getElementById("loginNameInput");
    const loginPassEl = document.getElementById("adminPinInput");
    if (loginNameEl) loginNameEl.value = account.username;
    if (loginPassEl) loginPassEl.value = nextPass;
    document.getElementById("resetPasswordPanel")?.classList.add("d-none");
    document.getElementById("resetNewPasswordInput").value = "";
    try {
      await publishPortalStateToCloud( account.username);
    } catch (_) {}
    alert(`Password for "${account.username}" has been reset to "${nextPass}". You can now sign in.`);
  });
}
let inactivityCheckTimer = null;
const SESSION_IDLE_TIMEOUT_MS = 10 * 60 * 1000;
function recordUserActivityTimestamp() {
  if (state.user && state.user.name) {
    localStorage.setItem("weeklysync_last_active", String(Date.now()));
  }
}
function triggerAutoLogoutDueToInactivity() {
  state.user = null;
  localStorage.removeItem("weeklysync_session");
  localStorage.removeItem("weeklysync_last_active");
  enforceStrictLoginGate();
  renderCustomLoginCardUI();
  const notice = document.getElementById("loginSessionNotice");
  if (notice) {
    notice.classList.remove("d-none");
    notice.innerHTML = `<div class="small fw-semibold">Session expired due to inactivity. Please sign in again.</div>`;
  }
  bindEvents();
  forceUnblockPageOverlay();
  const modalEl = document.getElementById("authModal");
  if (modalEl && window.bootstrap) {
    authModalInstance = bootstrap.Modal.getOrCreateInstance(modalEl);
    authModalInstance.show();
  }
}
function startTenMinuteInactivityWatcher() {
  ["pointerdown", "keydown", "scroll", "touchstart", "mousemove"].forEach((evtName) => {
    window.addEventListener(evtName, recordUserActivityTimestamp, { passive: true });
  });
  if (inactivityCheckTimer) clearInterval(inactivityCheckTimer);
  inactivityCheckTimer = setInterval(() => {
    if (!state.user || !state.user.name) return;
    const lastActive = Number(localStorage.getItem("weeklysync_last_active") || "0");
    if (lastActive && (Date.now() - lastActive >= SESSION_IDLE_TIMEOUT_MS)) {
      triggerAutoLogoutDueToInactivity();
    }
  }, 15000);
}
/* ==================== 10. EXECUTIVE MILESTONE PROGRESS TRACKER (BEFORE WBS REPORT) ==================== */
const MILESTONE_TOTAL_PROJECT_DAYS = 14342;
const MILESTONE_TRACKER_KEY = "__WEEKLYSYNC_MILESTONE_TRACKER__";
let milestoneBarChartInstance = null;
let milestonePieChartInstance = null;
function getDefaultMilestoneTrackerData() {
  return {
    totalProjectDays: MILESTONE_TOTAL_PROJECT_DAYS,
    scopes: [
      {
        id: "scope-main-bank",
        title: "Main Bank",
        milestones: [
          { sno: 1, name: "Project Initiation", durationDays: 5, activities: 9, start: "2026-10-16", finish: "2026-10-22", finishSoFar: "2026-10-22", today: "2026-10-22" },
          { sno: 2, name: "Familiarization Training", durationDays: 12, activities: 4, start: "2026-10-23", finish: "2026-11-09", finishSoFar: "2026-11-09", today: "2026-11-09" },
          { sno: 3, name: "Test Design", durationDays: 10, activities: 5, start: "2026-10-23", finish: "2026-11-05", finishSoFar: "2026-11-05", today: "2026-11-05" },
          { sno: 4, name: "Environment Preparation", durationDays: 10, activities: 4, start: "2026-10-23", finish: "2026-11-05", finishSoFar: "2026-11-05", today: "2026-11-05", actualDayOverride: 5 },
          { sno: 5, name: "Technical Upgrade from T24 version R17 to R26 (Iteration 1)", durationDays: 45, activities: 37, start: "2026-11-06", finish: "2027-01-07", finishSoFar: "2026-11-27", today: "2026-11-27", actualDayOverride: 0 }
        ]
      },
      {
        id: "scope-subsidiary-bank",
        title: "Subsidiary Bank",
        milestones: [
          { sno: 1, name: "Project Initiation", durationDays: 10, activities: 9, start: "2026-10-16", finish: "2026-10-29", finishSoFar: "2026-10-29", today: "2026-10-29" },
          { sno: 2, name: "Monthly Program Management", durationDays: 100, activities: 6, start: "2026-10-30", finish: "2027-03-18", finishSoFar: "2026-11-27", today: "2026-11-27" },
          { sno: 3, name: "Familiarization Training", durationDays: 25, activities: 4, start: "2026-10-30", finish: "2026-12-03", finishSoFar: "2026-11-27", today: "2026-12-03" },
          { sno: 4, name: "Environment Preparation", durationDays: 15, activities: 1, start: "2026-10-30", finish: "2026-11-19", finishSoFar: "2026-11-19", today: "2026-11-19" },
          { sno: 5, name: "Test Design", durationDays: 20, activities: 5, start: "2026-10-30", finish: "2026-11-26", finishSoFar: "2026-11-26", today: "2026-11-26" },
          { sno: 6, name: "Environment Refresh", durationDays: 20, activities: 4, start: "2026-10-16", finish: "2026-11-12", finishSoFar: "2026-11-12", today: "2026-11-12" },
          { sno: 7, name: "Technical Upgrade from T24 version R16 to R26 (Iteration 1)", durationDays: 30, activities: 37, start: "2026-11-20", finish: "2026-12-31", finishSoFar: "2026-11-27", today: "2026-11-25" }
        ]
      }
    ]
  };
}
const _savedMt = JSON.parse(localStorage.getItem("weeklysync_milestone_tracker") || "null") || getDefaultMilestoneTrackerData();
if (!_savedMt.reportingCutoffDate) {
  _savedMt.reportingCutoffDate = toLocalIsoDate(new Date());
}
state.milestoneTracker = _savedMt;
function saveMilestoneTrackerLocal() {
  localStorage.setItem("weeklysync_milestone_tracker", JSON.stringify(state.milestoneTracker));
}
function countWorkingDaysMonToFri(startIso, endIso) {
  if (!startIso || !endIso) return 0;
  const [sy, sm, sd] = startIso.split("-").map(Number);
  const [ey, em, ed] = endIso.split("-").map(Number);
  if (!sy || !ey) return 0;
  const start = new Date(sy, sm - 1, sd);
  const end = new Date(ey, em - 1, ed);
  if (isNaN(start) || isNaN(end) || end < start) return 0;
  let count = 0;
  const cur = new Date(start);
  while (cur <= end) {
    const day = cur.getDay(); // 0 = Sun, 6 = Sat
    if (day >= 1 && day <= 5) count++;
    cur.setDate(cur.getDate() + 1);
  }
  return count;
}
function formatUsShortDate(isoStr) {
  if (!isoStr || !/^\d{4}-\d{2}-\d{2}$/.test(isoStr)) return isoStr || "";
  const [y, m, d] = isoStr.split("-").map(Number);
  return `${m}/${d}/${y}`;
}
function getLastWorkingDayBeforeTodayIso(refDate = new Date()) {
  const d = new Date(refDate.getFullYear(), refDate.getMonth(), refDate.getDate());
  d.setDate(d.getDate() - 1);
  while (d.getDay() === 0 || d.getDay() === 6) {
    d.setDate(d.getDate() - 1);
  }
  return toLocalIsoDate(d);
}
function getEffectiveReportingCutoffIso() {
  const saved = state.milestoneTracker?.reportingCutoffDate;
  if (saved && /^\d{4}-\d{2}-\d{2}$/.test(saved)) return saved;
  const fallback = toLocalIsoDate(new Date());
  if (state.milestoneTracker) {
    state.milestoneTracker.reportingCutoffDate = fallback;
  }
  return fallback;
}
function refreshReportingCutoffOnActualUpdate(customIso = "") {
  if (!state.milestoneTracker) return;
  const nextIso = (customIso && /^\d{4}-\d{2}-\d{2}$/.test(customIso))
    ? customIso
    : toLocalIsoDate(new Date());
  state.milestoneTracker.reportingCutoffDate = nextIso;
  (state.milestoneTracker.scopes || []).forEach((sc) => {
    (sc.milestones || []).forEach((ms) => {
      ms.finishSoFar = resolveFinishSoFarIso(ms.finish, ms.finishSoFar, nextIso);
    });
  });
  saveMilestoneTrackerLocal();
}
function resolveFinishSoFarIso(finishIso, fallbackIso = "", anchorIso = "") {
  if (!finishIso || !/^\d{4}-\d{2}-\d{2}$/.test(finishIso)) return fallbackIso || "";
  const [fy, fm, fd] = finishIso.split("-").map(Number);
  const finishDt = new Date(fy, fm - 1, fd);
  const refStr = anchorIso && /^\d{4}-\d{2}-\d{2}$/.test(anchorIso) ? anchorIso : getEffectiveReportingCutoffIso();
  const [ry, rm, rd] = refStr.split("-").map(Number);
  const refDt = new Date(ry, rm - 1, rd);
  if (finishDt > refDt) {
    return toLocalIsoDate(refDt);
  }
  return finishIso;
}
function computeMilestoneRowMetrics(m, denominatorDays) {
  const denom = Number(denominatorDays) || MILESTONE_TOTAL_PROJECT_DAYS;
  const activities = Number(m.activities) || 0;
  const anchorIso = getEffectiveReportingCutoffIso();
  const effectiveFinishSoFar = resolveFinishSoFarIso(m.finish, m.finishSoFar, anchorIso);
  if (effectiveFinishSoFar) m.finishSoFar = effectiveFinishSoFar;
  const effectiveCutoffIso = m._draftFinishSoFar || m.finishSoFar || m.finish;
  const planDay = countWorkingDaysMonToFri(m.start, effectiveCutoffIso);
  const actualDay =
    typeof m.actualDayOverride === "number" && !isNaN(m.actualDayOverride)
      ? m.actualDayOverride
      : countWorkingDaysMonToFri(m.start, m.today);
  const totalPlannedDate = planDay * activities;
  const totalActualDate = actualDay * activities;
  const formulaPlannedPct = Number((((totalPlannedDate) / denom) * 100).toFixed(2));
  m._committedPlannedPct = formulaPlannedPct;
  if (typeof m._draftPlannedPct === "number" && !isNaN(m._draftPlannedPct)) {
    m._draftPlannedPct = formulaPlannedPct;
  }
  const plannedCompleted = formulaPlannedPct;
  const plannedCompletedRaw = (plannedCompleted / 100) * denom;
  const actualCompletedRaw = ((actualDay * activities) / denom) * 100;
  const actualCompleted = Number(actualCompletedRaw.toFixed(2));
  const deviationRaw = plannedCompleted - actualCompleted;
  return {
    effectiveCutoffIso,
    planDay,
    actualDay,
    totalPlannedDate,
    totalActualDate,
    plannedCompletedRaw,
    actualCompletedRaw,
    deviationRaw,
    plannedCompleted,
    actualCompleted,
    deviation: Number(deviationRaw.toFixed(2))
  };
}
function computePlannedUpToChosenDate(startVal, finishVal, chosenIso, activitiesCount = 1, denomDays = MILESTONE_TOTAL_PROJECT_DAYS, isMilestoneMode = false) {
  const cleanChosen = (chosenIso && /^\d{4}-\d{2}-\d{2}$/.test(chosenIso))
    ? chosenIso
    : toLocalIsoDate(new Date());
  const [cy, cm, cd] = cleanChosen.split("-").map(Number);
  const chosenDt = new Date(cy, cm - 1, cd);
  const sDt = parseMainExcelDate(startVal);
  const fDt = parseMainExcelDate(finishVal);
  if (!sDt || !fDt || fDt < sDt) return null;
  const effectiveCutoffDt = fDt <= chosenDt ? fDt : chosenDt;
  const effectiveCutoffIso = toLocalIsoDate(effectiveCutoffDt);
  if (isMilestoneMode) {
    const planDay = countWorkingDaysMonToFri(toLocalIsoDate(sDt), effectiveCutoffIso);
    const denom = Number(denomDays) || MILESTONE_TOTAL_PROJECT_DAYS;
    const acts = Number(activitiesCount) || 0;
    return {
      cutoffIso: effectiveCutoffIso,
      plannedPct: Number((((planDay * acts) / denom) * 100).toFixed(2))
    };
  }
  const totalDays = Math.max(1, countMainExcelWorkDays(sDt, fDt));
  if (effectiveCutoffDt < sDt) return { cutoffIso: effectiveCutoffIso, plannedPct: 0 };
  if (effectiveCutoffDt >= fDt) return { cutoffIso: effectiveCutoffIso, plannedPct: 100 };
  const elapsedDays = countMainExcelWorkDays(sDt, effectiveCutoffDt);
  return {
    cutoffIso: effectiveCutoffIso,
    plannedPct: Number(((elapsedDays / totalDays) * 100).toFixed(2))
  };
}
function applyCalcPlannedDraftForDate(chosenIso) {
  if (!canCurrentUserEdit()) return;
  const cleanChosen = (chosenIso && /^\d{4}-\d{2}-\d{2}$/.test(chosenIso))
    ? chosenIso
    : toLocalIsoDate(new Date());
  const denom = Number(state.milestoneTracker?.totalProjectDays) || MILESTONE_TOTAL_PROJECT_DAYS;
  if (state.milestoneTracker) {
    state.milestoneTracker.pendingPlannedCutoffDate = cleanChosen;
  }
  // 1) Summary milestones
  (state.milestoneTracker?.scopes || []).forEach((sc) => {
    (sc.milestones || []).forEach((m) => {
      const res = computePlannedUpToChosenDate(m.start, m.finish, cleanChosen, m.activities, denom, true);
      if (res) {
        m._draftPlannedPct = res.plannedPct;
        m._draftFinishSoFar = res.cutoffIso;
      }
    });
  });
  saveMilestoneTrackerLocal();
  // 2) Main Excel rows across all sheets (% Planned only; % Actual stays strictly manual/distributed)
  Object.values(state.sheets || {}).forEach((sheetRows) => {
    if (!Array.isArray(sheetRows) || sheetRows.length === 0) return;
    const cols = Object.keys(sheetRows[0]);
    const startCol = cols.find((k) => /^start/i.test(k));
    const finishCol = cols.find((k) => /^finish|^end/i.test(k));
    sheetRows.forEach((r) => {
      const res = computePlannedUpToChosenDate(
        startCol && r[startCol],
        finishCol && r[finishCol],
        cleanChosen,
        1,
        denom,
        false
      );
      if (res) {
        r._draftPlanPct = res.plannedPct;
      }
    });
  });
  (state.milestoneTracker?.scopes || []).forEach((sc) => {
    (sc.milestones || []).forEach((m) => {
      syncSummaryMilestoneToMainExcel(sc.title, m);
    });
  });
  markUnsaved(true);
  renderMilestoneTracker();
  renderWorkspace();
  warnManagerIfSummaryMainMismatch(false);
}
function commitPlannedOnSuccessfulPublish(cutoffIso = "") {
  const chosenPending = state.milestoneTracker?.pendingPlannedCutoffDate;
  const preservedCutoff = (chosenPending && /^\d{4}-\d{2}-\d{2}$/.test(chosenPending))
    ? chosenPending
    : (state.milestoneTracker?.reportingCutoffDate && /^\d{4}-\d{2}-\d{2}$/.test(state.milestoneTracker.reportingCutoffDate))
    ? state.milestoneTracker.reportingCutoffDate
    : (cutoffIso && /^\d{4}-\d{2}-\d{2}$/.test(cutoffIso))
    ? cutoffIso
    : toLocalIsoDate(new Date());
  if (state.milestoneTracker) {
    state.milestoneTracker.reportingCutoffDate = preservedCutoff;
  }
  const denom = Number(state.milestoneTracker?.totalProjectDays) || MILESTONE_TOTAL_PROJECT_DAYS;
  const anchorIso = preservedCutoff;
  const [ry, rm, rd] = anchorIso.split("-").map(Number);
  const today = new Date(ry || 2026, (rm || 12) - 1, rd || 1);
  // 1) Commit Summary milestone planned % and lock finishSoFar to the chosen cutoff date
  (state.milestoneTracker?.scopes || []).forEach((sc) => {
    (sc.milestones || []).forEach((m) => {
      const targetFinishSoFar = m._draftFinishSoFar || resolveFinishSoFarIso(m.finish, m.finishSoFar, preservedCutoff);
      if (targetFinishSoFar) {
        m.finishSoFar = targetFinishSoFar;
      }
      const planDay = countWorkingDaysMonToFri(m.start, m.finishSoFar || m.finish);
      const acts = Number(m.activities) || 0;
      const rawPlan = ((planDay * acts) / denom) * 100;
      m._committedPlannedPct = Number(rawPlan.toFixed(2));
      delete m._draftPlannedPct;
      delete m._draftFinishSoFar;
      delete m._actualChangedByEditor;
    });
  });
  if (state.milestoneTracker) delete state.milestoneTracker.pendingPlannedCutoffDate;
  saveMilestoneTrackerLocal();
  // 2) Commit Main Excel WBS planned %
  Object.values(state.sheets || {}).forEach((rows) => {
    if (!Array.isArray(rows) || rows.length === 0) return;
    const cols = Object.keys(rows[0]);
    const startCol = cols.find((k) => /^start/i.test(k));
    const finishCol = cols.find((k) => /^finish|^end/i.test(k));
    const planCol = cols.find((k) => /%\s*plan/i.test(k));
    rows.forEach((r) => {
      if (typeof r._draftPlanPct === "number" && !isNaN(r._draftPlanPct)) {
        r._committedPlanPct = Number(r._draftPlanPct.toFixed(2));
        delete r._draftPlanPct;
        delete r._actualChangedByEditor;
      } else if (r._actualChangedByEditor || typeof r._committedPlanPct !== "number") {
        const autoPlan = calcMainExcelPlannedPct(startCol && r[startCol], finishCol && r[finishCol], today);
        const rawPlanCol = planCol ? parseFloat(String(r[planCol] || "").replace(/[^0-9.-]/g, "")) : NaN;
        if (autoPlan !== null) {
          r._committedPlanPct = Number(autoPlan);
        } else if (!isNaN(rawPlanCol)) {
          r._committedPlanPct = Number(rawPlanCol);
        } else {
          r._committedPlanPct = 0;
        }
        delete r._actualChangedByEditor;
      }
    });
  });
}
function injectMilestoneTrackerSection() {
  const homeSec = document.getElementById("homeSection");
  const kpiRow = document.getElementById("kpiRow");
  if (!homeSec || document.getElementById("milestoneTrackerCard")) return;
  // Rename ONLY the primary nav link and keep all nav links single-line
  document.querySelectorAll('.cbe-nav-link[data-nav-target="homeSection"]').forEach((el) => {
    el.classList.add("text-nowrap");
    el.innerHTML = '<i class="bi bi-grid-1x2-fill me-1"></i> WBS &amp; Summary';
  });
  document.querySelectorAll('.cbe-nav-link').forEach((el) => {
    el.classList.add("text-nowrap");
    const target = el.getAttribute("data-nav-target");
    if (target === "aboutCbsSection" || /about cbs/i.test(el.textContent)) {
      el.innerHTML = '<i class="bi bi-cpu-fill me-1"></i> About Upgrade';
    } else if (target === "aboutUsSection" || /about us/i.test(el.textContent)) {
      el.innerHTML = '<i class="bi bi-bank2 me-1"></i> About Us';
    }
  });
  const card = document.createElement("div");
  card.id = "milestoneTrackerCard";
  card.className = "card ws-mt-card mb-3 overflow-hidden bg-white";
  card.innerHTML = `
    <div class="card-header ws-mt-header text-white py-2 px-3 d-flex flex-wrap align-items-center justify-content-between gap-2">
      <div class="d-flex flex-wrap align-items-center gap-2">
        <i class="bi bi-calculator-fill" style="color: #f2c94c;"></i>
        <span class="fw-bold">Scope &amp; Milestone Tracker</span>
        <span id="milestoneViewModeBadge" class="badge rounded-pill bg-warning text-dark"></span>
      </div>
      <div id="milestoneAdminControls" class="ws-hscroll-toolbar align-items-center">
        <div class="input-group input-group-sm" style="min-width: 165px; max-width: 205px;" title="Total project sum of days denominator">
          <span class="input-group-text bg-light fw-semibold">Total Days</span>
          <input type="number" id="milestoneTotalDaysInput" class="form-control fw-bold" min="1" step="1" />
        </div>
        <button type="button" id="calcSummaryPlanBtn" class="btn btn-sm btn-outline-light rounded-pill px-3">
          <i class="bi bi-calendar-check"></i> Calc % Plan
        </button>
        <button type="button" id="addMilestoneScopeBtn" class="btn btn-sm btn-outline-light rounded-pill px-3">
          <i class="bi bi-folder-plus"></i> + Scope
        </button>
        <button type="button" id="exportMilestoneExcelBtn" class="btn btn-sm btn-warning rounded-pill px-3 fw-semibold text-dark shadow-sm">
          <i class="bi bi-file-earmark-spreadsheet"></i> Export
        </button>
      </div>
    </div>
    <div class="card-body p-3 bg-white">
      <!-- Top Bar Graph & Pie Chart for Scope & Milestone Completion -->
      <div class="row g-3 mb-3 align-items-center">
        <div class="col-lg-7">
          <div class="p-2 border rounded bg-light" style="height: 265px; position: relative;">
            <canvas id="milestoneBarChartCanvas"></canvas>
          </div>
        </div>
        <div class="col-lg-5">
          <div class="p-2 border rounded bg-light" style="height: 265px; position: relative;">
            <canvas id="milestonePieChartCanvas"></canvas>
          </div>
        </div>
      </div>
      <!-- Scope & Milestone Calculation Grid (Full for Manager/Admin, Filtered for VP/Director/Team) -->
      <div class="table-responsive">
        <table id="milestoneTrackerTable" class="table table-bordered table-sm align-middle mb-0 small">
          <thead id="milestoneTrackerHead"></thead>
          <tbody id="milestoneTrackerBody"></tbody>
        </table>
      </div>
      <div class="mt-2 d-flex flex-wrap justify-content-between align-items-center gap-2 text-muted" style="font-size: 0.75rem;">
        <span id="milestoneFormulaNote">Formula: <strong>%Planned = ((Plan Day × Activities) / Total Days) × 100</strong> • <strong>%Actual = ((Actual Day × Activities) / Total Days) × 100</strong> • Working days Mon–Fri counted from Start Date.</span>
        <span id="milestoneDeviationNote" class="fw-semibold text-danger"></span>
      </div>
    </div>
  `;
  if (kpiRow) {
    homeSec.insertBefore(card, kpiRow);
  } else {
    homeSec.prepend(card);
  }
  document.getElementById("milestoneTotalDaysInput")?.addEventListener("change", (e) => {
    const val = parseInt(e.target.value, 10);
    if (val > 0) {
      state.milestoneTracker.totalProjectDays = val;
      saveMilestoneTrackerLocal();
      markUnsaved(true);
      renderWorkspace();
    }
  });
  document.getElementById("addMilestoneScopeBtn")?.addEventListener("click", () => {
    if (!canCurrentUserEdit()) return;
    const title = prompt("Enter new Scope header (e.g. Digital Channels / Interfaces):");
    if (!title || !title.trim()) return;
    state.milestoneTracker.scopes.push({
      id: `scope-${Date.now()}`,
      title: title.trim(),
      milestones: [
        {
          sno: 1,
          name: "New Milestone",
          durationDays: 10,
          activities: 1,
          start: "2026-11-01",
          finish: "2026-11-13",
          finishSoFar: "2026-11-13",
          today: "2026-11-13"
        }
      ]
    });
    saveMilestoneTrackerLocal();
    markUnsaved(true);
    renderMilestoneTracker();
  });
  document.getElementById("exportMilestoneExcelBtn")?.addEventListener("click", exportMilestoneTrackerExcel);
}
function renderMilestoneTracker() {
  const headEl = document.getElementById("milestoneTrackerHead");
  const bodyEl = document.getElementById("milestoneTrackerBody");
  if (!headEl || !bodyEl) return;
  const editable = canCurrentUserEdit();
  const denom = Number(state.milestoneTracker?.totalProjectDays) || MILESTONE_TOTAL_PROJECT_DAYS;
  const modeBadge = document.getElementById("milestoneViewModeBadge");
  if (modeBadge) {
    modeBadge.classList.toggle("d-none", !editable);
    modeBadge.textContent = editable ? "Admin Page" : "";
  }
  const totalDaysInput = document.getElementById("milestoneTotalDaysInput");
  const totalDaysGroup = totalDaysInput?.closest(".input-group");
  if (totalDaysGroup) {
    totalDaysGroup.classList.toggle("d-none", !editable);
  }
  if (totalDaysInput) {
    totalDaysInput.value = denom;
    totalDaysInput.disabled = !editable;
  }
  document.getElementById("calcSummaryPlanBtn")?.classList.toggle("d-none", !editable);
  document.getElementById("addMilestoneScopeBtn")?.classList.toggle("d-none", !editable);
  if (editable) {
    headEl.innerHTML = `
      <tr style="background-color: #2f2f2f; color: #ffffff;" class="text-center text-nowrap">
        <th style="background-color: #2f2f2f; color: #fff; width: 44px;">#</th>
        <th class="text-start" style="background-color: #2f2f2f; color: #fff; min-width: 210px;">Task Name</th>
        <th style="background-color: #2f2f2f; color: #fff; width: 72px;">Days</th>
        <th style="background-color: #2f2f2f; color: #fff; width: 64px;">Acts</th>
        <th style="background-color: #2f2f2f; color: #fff; width: 116px;">Start</th>
        <th style="background-color: #2f2f2f; color: #fff; width: 116px;">Finish</th>
        <th style="background-color: #2f2f2f; color: #fff; width: 102px;" title="Cutoff date (Finish if past, or last working day before today)">Cutoff</th>
        <th style="background-color: #2f2f2f; color: #fff; width: 78px;">Plan Day</th>
        <th style="background-color: #2f2f2f; color: #fff; width: 82px;">Tot Plan</th>
        <th style="background-color: #2f2f2f; color: #fff; width: 116px;">TODAY</th>
        <th style="background-color: #2f2f2f; color: #fff; width: 84px;">Actual Day</th>
        <th style="background-color: #2f2f2f; color: #fff; width: 86px;">Tot Actual</th>
        <th style="background-color: #2f2f2f; color: #fff; width: 88px;">% Planned</th>
        <th style="background-color: #2f2f2f; color: #fff; width: 86px;">% Actual</th>
        <th style="background-color: #c00000; color: #fff; width: 84px;">Deviation</th>
        <th style="background-color: #2f2f2f; color: #fff; width: 40px;"></th>
      </tr>
    `;
  } else {
    // Filtered executive view for VP, Directors, and Team
    headEl.innerHTML = `
      <tr style="background-color: #2f2f2f; color: #ffffff;" class="text-center text-nowrap">
        <th style="background-color: #2f2f2f; color: #fff; width: 48px;">#</th>
        <th class="text-start" style="background-color: #2f2f2f; color: #fff; min-width: 240px;">Task Name</th>
        <th style="background-color: #2f2f2f; color: #fff; width: 85px;">Days</th>
        <th style="background-color: #2f2f2f; color: #fff; width: 105px;">Start</th>
        <th style="background-color: #2f2f2f; color: #fff; width: 105px;">Finish</th>
        <th style="background-color: #2f2f2f; color: #fff; width: 96px;">% Planned</th>
        <th style="background-color: #2f2f2f; color: #fff; width: 96px;">% Actual</th>
        <th style="background-color: #c00000; color: #fff; width: 96px;">Deviation</th>
      </tr>
    `;
  }
  bodyEl.innerHTML = "";
  let grandPlannedRaw = 0;
  let grandActualRaw = 0;
  const chartLabels = [];
  const chartPlannedSeries = [];
  const chartActualSeries = [];
  (state.milestoneTracker?.scopes || []).forEach((scope, sIdx) => {
    // Scope Header Row (e.g., Main Bank, Subsidiary Bank)
    const scopeTr = document.createElement("tr");
    scopeTr.className = "ws-mt-scope-row";
    if (editable) {
      scopeTr.innerHTML = `
        <td></td>
        <td colspan="13" class="fw-bold" data-scope-title="${sIdx}">${scope.title}</td>
        <td class="ws-mt-dev-cell"></td>
        <td class="text-center text-nowrap">
          <button type="button" class="btn btn-sm btn-outline-dark py-0 px-2 me-1 rounded-pill" style="font-size: 0.7rem;" data-add-ms="${sIdx}" title="Add Milestone under ${scope.title}">+ MS</button>
          <button type="button" class="btn btn-sm btn-outline-danger py-0 px-1 rounded-pill" style="font-size: 0.7rem;" data-del-scope="${sIdx}" title="Delete Scope ${scope.title}"><i class="bi bi-trash"></i></button>
        </td>
      `;
    } else {
      scopeTr.innerHTML = `
        <td></td>
        <td colspan="6" class="fw-bold">${scope.title}</td>
        <td class="ws-mt-dev-cell"></td>
      `;
    }
    bodyEl.appendChild(scopeTr);
    (scope.milestones || []).forEach((m, mIdx) => {
      const calc = computeMilestoneRowMetrics(m, denom);
      grandPlannedRaw += calc.plannedCompleted;
      grandActualRaw += calc.actualCompleted;
      const shortScope = scope.title.replace(/\s*Bank\s*/i, "").trim();
      const shortName = m.name.length > 22 ? m.name.slice(0, 22) + "…" : m.name;
      chartLabels.push(`${shortScope}: ${shortName}`);
      chartPlannedSeries.push(calc.plannedCompleted);
      chartActualSeries.push(calc.actualCompleted);
      const tr = document.createElement("tr");
      const actualBehind = calc.actualCompleted < calc.plannedCompleted;
      if (editable) {
        tr.innerHTML = `
          <td class="text-center fw-semibold">${m.sno || mIdx + 1}</td>
          <td class="fw-medium" data-s="${sIdx}" data-m="${mIdx}" data-k="name">${m.name}</td>
          <td class="text-center" data-s="${sIdx}" data-m="${mIdx}" data-k="durationDays">${m.durationDays} days</td>
          <td class="text-center fw-semibold" data-s="${sIdx}" data-m="${mIdx}" data-k="activities">${m.activities}</td>
          <td class="p-1 ws-mt-date-cell"><input type="date" class="form-control form-control-sm ws-mt-date-input py-0 px-1" style="font-size: 0.74rem; min-width: 112px;" value="${m.start || ""}" data-date-s="${sIdx}" data-date-m="${mIdx}" data-date-k="start" /></td>
          <td class="p-1 ws-mt-date-cell"><input type="date" class="form-control form-control-sm ws-mt-date-input py-0 px-1" style="font-size: 0.74rem; min-width: 112px;" value="${m.finish || ""}" data-date-s="${sIdx}" data-date-m="${mIdx}" data-date-k="finish" /></td>
          <td class="text-center fw-semibold ws-mt-plan-cell" title="Cutoff date (Finish if on/before selected date, else selected date)">${formatUsShortDate(calc.effectiveCutoffIso)}</td>
          <td class="text-center fw-bold ws-mt-plan-cell" title="Auto-counted Mon–Fri working days from Start to Cutoff">${calc.planDay}</td>
          <td class="text-center fw-bold ws-mt-plan-cell">${calc.totalPlannedDate}</td>
          <td class="p-1 ws-mt-actual-cell"><input type="date" class="form-control form-control-sm ws-mt-date-input py-0 px-1" style="font-size: 0.74rem; min-width: 112px;" value="${m.today || ""}" data-date-s="${sIdx}" data-date-m="${mIdx}" data-date-k="today" /></td>
          <td class="text-center fw-bold ws-mt-actual-cell" data-s="${sIdx}" data-m="${mIdx}" data-k="actualDayOverride" title="Auto-counted Mon–Fri from Start to TODAY (click to override)">${calc.actualDay}</td>
          <td class="text-center fw-bold ws-mt-actual-cell">${calc.totalActualDate}</td>
          <td class="text-end fw-bold ws-mt-plan-cell">${calc.plannedCompleted.toFixed(2)}</td>
          <td class="text-end fw-bold ws-mt-actual-cell ${actualBehind ? "text-danger" : "text-success"}" data-s="${sIdx}" data-m="${mIdx}" data-k="actualPctDirect" title="Click to edit % Actual directly (or edit TODAY / Actual Day)">${calc.actualCompleted.toFixed(2)}</td>
          <td class="ws-mt-dev-cell"></td>
          <td class="text-center">
            <button type="button" class="btn btn-link btn-sm text-danger p-0" data-del-ms-s="${sIdx}" data-del-ms-m="${mIdx}" title="Delete milestone"><i class="bi bi-trash"></i></button>
          </td>
        `;
      } else {
        tr.innerHTML = `
          <td class="text-center fw-semibold">${m.sno || mIdx + 1}</td>
          <td class="fw-medium">${m.name}</td>
          <td class="text-center">${m.durationDays} days</td>
          <td class="text-center ws-mt-date-cell">${formatUsShortDate(m.start)}</td>
          <td class="text-center ws-mt-date-cell">${formatUsShortDate(m.finish)}</td>
          <td class="text-end fw-bold ws-mt-plan-cell">${calc.plannedCompleted.toFixed(2)}</td>
          <td class="text-end fw-bold ws-mt-actual-cell ${actualBehind ? "text-danger" : "text-success"}">${calc.actualCompleted.toFixed(2)}</td>
          <td class="ws-mt-dev-cell"></td>
        `;
      }
      bodyEl.appendChild(tr);
    });
  });
  const totalPlannedPct = Number(grandPlannedRaw.toFixed(2));
  const totalActualPct = Number(grandActualRaw.toFixed(2));
  const totalDeviationPct = Number((grandPlannedRaw - grandActualRaw).toFixed(2));
  // Status Summary Footer Row
  const statusTr = document.createElement("tr");
  statusTr.className = "ws-mt-status-row";
  if (editable) {
    statusTr.innerHTML = `
      <td></td>
      <td colspan="11" class="fw-bold" style="color: #4a1047;">Status</td>
      <td class="text-end fw-bold text-danger">${totalPlannedPct.toFixed(2)}</td>
      <td class="text-end fw-bold text-success">${totalActualPct.toFixed(2)}</td>
      <td class="text-end fw-bold text-danger">${totalDeviationPct.toFixed(2)}</td>
      <td></td>
    `;
  } else {
    statusTr.innerHTML = `
      <td></td>
      <td colspan="4" class="fw-bold" style="color: #4a1047;">Status</td>
      <td class="text-end fw-bold text-danger">${totalPlannedPct.toFixed(2)}</td>
      <td class="text-end fw-bold text-success">${totalActualPct.toFixed(2)}</td>
      <td class="text-end fw-bold text-danger">${totalDeviationPct.toFixed(2)}</td>
    `;
  }
  bodyEl.appendChild(statusTr);
  const formulaNote = document.getElementById("milestoneFormulaNote");
  if (formulaNote) formulaNote.classList.toggle("d-none", !editable);
  const devNote = document.getElementById("milestoneDeviationNote");
  if (devNote) {
    devNote.textContent = `Overall Planned: ${totalPlannedPct.toFixed(2)}% | Actual: ${totalActualPct.toFixed(2)}% | Deviation: ${totalDeviationPct.toFixed(2)}%`;
  }
  // Bind inline edits for Manager & Developer
  if (editable) {
    bodyEl.querySelectorAll("[data-scope-title]").forEach((el) => {
      el.contentEditable = "true";
      el.addEventListener("blur", () => {
        const sIdx = Number(el.dataset.scopeTitle);
        const txt = el.textContent.trim();
        if (txt && state.milestoneTracker.scopes[sIdx].title !== txt) {
          state.milestoneTracker.scopes[sIdx].title = txt;
          saveMilestoneTrackerLocal();
          markUnsaved(true);
          renderMilestoneTracker();
        }
      });
    });
    bodyEl.querySelectorAll("[data-s][data-m][data-k]").forEach((el) => {
      el.contentEditable = "true";
      el.addEventListener("keydown", (e) => {
        if (e.key === "Enter") {
          e.preventDefault();
          el.blur();
        }
      });
      el.addEventListener("blur", () => {
        const sIdx = Number(el.dataset.s);
        const mIdx = Number(el.dataset.m);
        const key = el.dataset.k;
        const ms = state.milestoneTracker.scopes[sIdx]?.milestones[mIdx];
        if (!ms) return;
        const raw = el.textContent.trim();
        if (key === "name") {
          ms.name = raw || ms.name;
        } else if (key === "durationDays" || key === "activities") {
          const num = parseFloat(raw.replace(/[^0-9.]/g, ""));
          if (!isNaN(num)) {
            ms[key] = num;
            delete ms._draftPlannedPct;
            delete ms._committedPlannedPct;
          }
        } else if (key === "actualDayOverride") {
          if (raw === "") {
            delete ms[key];
          } else {
            const num = parseFloat(raw.replace(/[^0-9.]/g, ""));
            if (!isNaN(num)) ms[key] = num;
          }
          ms._actualChangedByEditor = true;
        } else if (key === "actualPctDirect") {
          if (raw === "") {
            delete ms.actualDayOverride;
          } else {
            const pctNum = parseFloat(raw.replace(/[^0-9.]/g, ""));
            const acts = Number(ms.activities) || 1;
            if (!isNaN(pctNum) && acts > 0) {
              ms.actualDayOverride = Number(((pctNum / 100) * denom / acts).toFixed(2));
            }
          }
          ms._actualChangedByEditor = true;
        }
        syncSummaryMilestoneToMainExcel(state.milestoneTracker.scopes[sIdx]?.title, ms);
        saveMilestoneTrackerLocal();
        markUnsaved(true);
        renderWorkspace();
        warnManagerIfSummaryMainMismatch(false);
      });
    });
    bodyEl.querySelectorAll("[data-date-s]").forEach((inp) => {
      inp.addEventListener("change", () => {
        const sIdx = Number(inp.dataset.dateS);
        const mIdx = Number(inp.dataset.dateM);
        const key = inp.dataset.dateK;
        const ms = state.milestoneTracker.scopes[sIdx]?.milestones[mIdx];
        if (!ms) return;
        ms[key] = inp.value;
        if (key === "finish") {
          ms.finishSoFar = resolveFinishSoFarIso(ms.finish, ms.finishSoFar);
          delete ms.planDayOverride;
        }
        if (key === "start" || key === "finishSoFar") delete ms.planDayOverride;
        if (key === "start" || key === "today") {
          delete ms.actualDayOverride;
          if (key === "today" && inp.value) {
            ms._actualChangedByEditor = true;
          }
        }
        syncSummaryMilestoneToMainExcel(state.milestoneTracker.scopes[sIdx]?.title, ms);
        saveMilestoneTrackerLocal();
        markUnsaved(true);
        renderWorkspace();
        warnManagerIfSummaryMainMismatch(false);
      });
    });
    bodyEl.querySelectorAll("[data-del-scope]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const sIdx = Number(btn.dataset.delScope);
        const targetScope = state.milestoneTracker.scopes[sIdx];
        if (!targetScope) return;
        if (state.milestoneTracker.scopes.length <= 1) {
          alert("At least one scope must remain in the tracker.");
          return;
        }
        if (!confirm(`Delete scope "${targetScope.title}" and all of its milestones?`)) return;
        state.milestoneTracker.scopes.splice(sIdx, 1);
        saveMilestoneTrackerLocal();
        markUnsaved(true);
        renderMilestoneTracker();
      });
    });
    bodyEl.querySelectorAll("[data-add-ms]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const sIdx = Number(btn.dataset.addMs);
        const scope = state.milestoneTracker.scopes[sIdx];
        if (!scope) return;
        const name = prompt(`Add Milestone under "${scope.title}":`);
        if (!name || !name.trim()) return;
        const durationDays = parseInt(prompt("Duration (working days):", "10") || "10", 10) || 10;
        const activities = parseInt(prompt("Number of Activities:", "1") || "1", 10) || 1;
        scope.milestones.push({
          sno: scope.milestones.length + 1,
          name: name.trim(),
          durationDays,
          activities,
          start: "2026-11-01",
          finish: "2026-11-13",
          finishSoFar: "2026-11-13",
          today: "2026-11-13"
        });
        saveMilestoneTrackerLocal();
        markUnsaved(true);
        renderMilestoneTracker();
      });
    });
    bodyEl.querySelectorAll("[data-del-ms-s]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const sIdx = Number(btn.dataset.delMsS);
        const mIdx = Number(btn.dataset.delMsM);
        const scope = state.milestoneTracker.scopes[sIdx];
        if (!scope) return;
        scope.milestones.splice(mIdx, 1);
        scope.milestones.forEach((item, idx) => {
          item.sno = idx + 1;
        });
        saveMilestoneTrackerLocal();
        markUnsaved(true);
        renderMilestoneTracker();
      });
    });
  }
  renderMilestoneTrackerCharts(chartLabels, chartPlannedSeries, chartActualSeries, totalPlannedPct, totalActualPct, totalDeviationPct);
}
const wsDecimalValueLabelsPlugin = {
  id: "wsDecimalValueLabelsPlugin",
  afterDatasetsDraw(chart) {
    const { ctx, config } = chart;
    const isPieLike = config.type === "pie" || config.type === "doughnut";
    ctx.save();
    ctx.font = "700 12px system-ui, -apple-system, Segoe UI, Roboto, sans-serif";
    ctx.textAlign = "center";
    ctx.textBaseline = "middle";
    chart.data.datasets.forEach((dataset, dsIndex) => {
      const meta = chart.getDatasetMeta(dsIndex);
      if (!meta || meta.hidden) return;
      meta.data.forEach((element, index) => {
        const rawVal = Number(dataset.data[index]);
        if (isNaN(rawVal)) return;
        const decimalText = `${rawVal.toFixed(2)}%`;
        const bgColors = Array.isArray(dataset.backgroundColor)
          ? dataset.backgroundColor
          : [dataset.backgroundColor];
        const sliceColor = bgColors[index] || bgColors[0] || "#4a1047";
        if (isPieLike) {
          if (Math.abs(rawVal) < 0.01) return;
          const props = element.getProps(["x", "y", "startAngle", "endAngle", "innerRadius", "outerRadius"], true);
          const midAngle = (props.startAngle + props.endAngle) / 2;
          const r = props.innerRadius + (props.outerRadius - props.innerRadius) * 0.62;
          const tx = props.x + Math.cos(midAngle) * r;
          const ty = props.y + Math.sin(midAngle) * r;
          ctx.font = "800 12px system-ui, -apple-system, Segoe UI, Roboto, sans-serif";
          ctx.fillStyle = "#ffffff";
          ctx.strokeStyle = "rgba(17, 24, 39, 0.72)";
          ctx.lineWidth = 3;
          ctx.strokeText(decimalText, tx, ty);
          ctx.fillText(decimalText, tx, ty);
        } else {
          if (chart.width < 460 && chart.data.labels.length > 2) return;
          const pos = element.tooltipPosition();
          const isNegative = rawVal < 0;
          const ty = isNegative ? pos.y + 13 : Math.max(14, pos.y - 10);
          ctx.lineWidth = 3;
          ctx.strokeStyle = "rgba(255, 255, 255, 0.92)";
          ctx.strokeText(decimalText, pos.x, ty);
          ctx.fillStyle = sliceColor;
          ctx.fillText(decimalText, pos.x, ty);
        }
      });
    });
    ctx.restore();
  }
};
function renderMilestoneTrackerCharts(labels, plannedSeries, actualSeries, totalPlannedPct, totalActualPct, totalDeviationPct) {
  if (!window.Chart) return;
  const barCanvas = document.getElementById("milestoneBarChartCanvas");
  const pieCanvas = document.getElementById("milestonePieChartCanvas");
  if (!barCanvas || !pieCanvas) return;
  if (milestoneBarChartInstance) milestoneBarChartInstance.destroy();
  milestoneBarChartInstance = new window.Chart(barCanvas, {
    plugins: [wsDecimalValueLabelsPlugin],
    type: "bar",
    data: {
      labels: ["Program Completion"],
      datasets: [
        {
          label: "%Planned Completed",
          data: [totalPlannedPct],
          backgroundColor: "#d946ef",
          borderRadius: 6,
          barPercentage: 0.45,
          categoryPercentage: 0.55
        },
        {
          label: "%Actual Completed",
          data: [totalActualPct],
          backgroundColor: "#10b981",
          borderRadius: 6,
          barPercentage: 0.45,
          categoryPercentage: 0.55
        },
        {
          label: "Deviation",
          data: [Number(Math.abs(totalDeviationPct).toFixed(2))],
          backgroundColor: "#dc3545",
          borderRadius: 6,
          barPercentage: 0.45,
          categoryPercentage: 0.55
        }
      ]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      layout: { padding: { top: 18 } },
      plugins: {
        title: {
          display: true,
          text: "%Planned Completed vs. %Actual Completed",
          color: "#6f1d6c",
          font: { weight: "bold", size: 13 }
        },
        legend: { position: "bottom" }
      },
      scales: {
        x: {
          ticks: { display: false },
          grid: { display: false }
        },
        y: {
          beginAtZero: true,
          ticks: { callback: (v) => `${v}%` }
        }
      }
    }
  });
  const remainingPct = Math.max(0, Number((100 - totalActualPct).toFixed(2)));
  if (milestonePieChartInstance) milestonePieChartInstance.destroy();
  milestonePieChartInstance = new window.Chart(pieCanvas, {
    plugins: [wsDecimalValueLabelsPlugin],
    type: "pie",
    data: {
      labels: [
        `Actual Completed (${totalActualPct.toFixed(2)}%)`,
        `Remaining (${remainingPct.toFixed(2)}%)`
      ],
      datasets: [
        {
          data: [totalActualPct, remainingPct],
          backgroundColor: ["#10b981", "#6f1d6c"],
          borderWidth: 2,
          borderColor: "#ffffff"
        }
      ]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        title: {
          display: true,
          text: `Overall Program Completion (%)`,
          color: "#6f1d6c",
          font: { weight: "bold", size: 12 }
        },
        legend: { position: "bottom" }
      }
    }
  });
}
async function exportMilestoneTrackerExcel() {
  const filename = `CBS_Scope_Milestone_Status_${new Date().toISOString().slice(0, 10)}.xlsx`;
  const denom = Number(state.milestoneTracker?.totalProjectDays) || MILESTONE_TOTAL_PROJECT_DAYS;
  if (!window.ExcelJS) {
    alert("Excel formatter is still loading. Please try again in 2 seconds.");
    return;
  }
  const wb = new window.ExcelJS.Workbook();
  const ws = wb.addWorksheet("Scope & Milestone Status");
  const headers = [
    "S.No", "Task Name", "Duration", "Activities", "Start", "Finish",
    "Finish So Far", "Plan Day", "Total Planned Date", "TODAY",
    "Actual Day", "Total Actual Date", "%Planned Completed", "%Actual Completed", "Deviation"
  ];
  const hRow = ws.getRow(1);
  hRow.height = 26;
  headers.forEach((h, i) => {
    const cell = hRow.getCell(i + 1);
    cell.value = h;
    cell.font = { bold: true, color: { argb: "FFFFFFFF" } };
    cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: i === 14 ? "FFFF0000" : "FF2F2F2F" } };
    cell.alignment = { vertical: "middle", horizontal: i === 1 ? "left" : "center", wrapText: true };
  });
  let rowCursor = 2;
  const pctPlanCells = [];
  const pctActualCells = [];
  (state.milestoneTracker?.scopes || []).forEach((scope) => {
    const sRow = ws.getRow(rowCursor++);
    sRow.getCell(2).value = scope.title;
    sRow.getCell(2).font = { bold: true };
    for (let c = 1; c <= 14; c++) {
      sRow.getCell(c).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFA6A6A6" } };
    }
    sRow.getCell(15).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFF0000" } };
    (scope.milestones || []).forEach((m) => {
      const rIdx = rowCursor++;
      const r = ws.getRow(rIdx);
      const calc = computeMilestoneRowMetrics(m, denom);
      r.getCell(1).value = m.sno;
      r.getCell(2).value = m.name;
      r.getCell(3).value = `${m.durationDays} days`;
      r.getCell(4).value = m.activities;
      r.getCell(5).value = formatUsShortDate(m.start);
      r.getCell(6).value = formatUsShortDate(m.finish);
      r.getCell(7).value = formatUsShortDate(m.finishSoFar);
      r.getCell(8).value = calc.planDay;
      r.getCell(9).value = { formula: `H${rIdx}*D${rIdx}`, result: calc.totalPlannedDate };
      r.getCell(10).value = formatUsShortDate(m.today);
      r.getCell(11).value = calc.actualDay;
      r.getCell(12).value = { formula: `K${rIdx}*D${rIdx}`, result: calc.totalActualDate };
      r.getCell(13).value = { formula: `((H${rIdx}*D${rIdx})/${denom})*100`, result: calc.plannedCompleted };
      r.getCell(14).value = { formula: `((K${rIdx}*D${rIdx})/${denom})*100`, result: calc.actualCompleted };
      r.getCell(13).numFmt = "0.00";
      r.getCell(14).numFmt = "0.00";
      [5, 6].forEach((c) => (r.getCell(c).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFCE4D6" } }));
      [7, 8, 9, 13].forEach((c) => (r.getCell(c).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFF4B6E6" } }));
      [10, 11, 12, 14].forEach((c) => (r.getCell(c).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF9AE5C3" } }));
      r.getCell(15).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFF0000" } };
      pctPlanCells.push(`M${rIdx}`);
      pctActualCells.push(`N${rIdx}`);
    });
  });
  const statusRowIdx = rowCursor;
  const stRow = ws.getRow(statusRowIdx);
  stRow.getCell(2).value = "Status";
  stRow.getCell(2).font = { bold: true };
  for (let c = 1; c <= 12; c++) {
    stRow.getCell(c).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF00B0F0" } };
  }
  const planSumFormula = pctPlanCells.length ? `SUM(${pctPlanCells.join(",")})` : "0";
  const actualSumFormula = pctActualCells.length ? `SUM(${pctActualCells.join(",")})` : "0";
  stRow.getCell(13).value = { formula: planSumFormula };
  stRow.getCell(14).value = { formula: actualSumFormula };
  stRow.getCell(15).value = { formula: `M${statusRowIdx}-N${statusRowIdx}` };
  [13, 14, 15].forEach((c) => {
    stRow.getCell(c).numFmt = "0.00";
    stRow.getCell(c).font = { bold: true, color: { argb: c === 14 ? "FF008000" : "FFFF0000" } };
  });
  ws.columns = [
    { width: 7 }, { width: 42 }, { width: 12 }, { width: 10 }, { width: 13 }, { width: 13 },
    { width: 14 }, { width: 10 }, { width: 16 }, { width: 13 }, { width: 11 }, { width: 16 },
    { width: 18 }, { width: 18 }, { width: 14 }
  ];
  const buffer = await wb.xlsx.writeBuffer();
  const blob = new Blob([buffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 5000);
}
async function init() {
  ensureInitialUsersPresent();
  const INACTIVITY_LIMIT_MS = 10 * 60 * 1000;
  const earlySession = JSON.parse(localStorage.getItem("weeklysync_session") || "null");
  const earlyLastActive = Number(localStorage.getItem("weeklysync_last_active") || "0");
  if (earlySession && earlyLastActive && (Date.now() - earlyLastActive > INACTIVITY_LIMIT_MS)) {
    state.user = null;
    localStorage.removeItem("weeklysync_session");
    localStorage.removeItem("weeklysync_last_active");
  } else if (earlySession && earlySession.name) {
    const matchedEarly = findRegisteredUser(earlySession.name) || earlySession;
    state.user = { name: matchedEarly.username || earlySession.name, role: matchedEarly.role || earlySession.role };
    localStorage.setItem("weeklysync_last_active", String(Date.now()));
  } else {
    state.user = null;
  }
  enforceStrictLoginGate();
  registerServiceWorker();
  evaluateApkBannerVisibility();
  // Ensure bottom footer displays clean copyright text
  const footerEl = document.querySelector("footer");
  if (footerEl) {
    const fWalker = document.createTreeWalker(footerEl, NodeFilter.SHOW_TEXT);
    let fNode;
    let foundCopyright = false;
    while ((fNode = fWalker.nextNode())) {
      if (fNode.nodeValue && /commercial bank of ethiopia/i.test(fNode.nodeValue)) {
        fNode.nodeValue = "© 2026 Commercial Bank of Ethiopia. All rights reserved.";
        foundCopyright = true;
      }
    }
    if (!foundCopyright) {
      const span = document.createElement("div");
      span.className = "small fw-semibold text-center py-1";
      span.style.color = "#f2c94c";
      span.textContent = "© 2026 Commercial Bank of Ethiopia. All rights reserved.";
      footerEl.prepend(span);
    }
  }
  // Safely replace any "Modernization" text nodes across the DOM without breaking Bootstrap modals
  const walker = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT);
  let textNode;
  while ((textNode = walker.nextNode())) {
    if (textNode.nodeValue && textNode.nodeValue.includes("Modernization")) {
      textNode.nodeValue = textNode.nodeValue.replace(/Modernization/g, "Upgrade");
    }
  }
  forceUnblockPageOverlay();
  injectAlwaysClickableMobileBar();
  upgradeAuthModalUI();
  injectHeaderRefreshButton();
  injectProjectStatusSlideSection();
  injectAdminStructureButtons();
  document.getElementById("adminToolbar")?.classList.add("ws-hscroll-toolbar");
  injectMeetingCountdownCard();
  injectWbsFilterBar();
  injectPreparePowerPointButton();
  ensureExternalVisualLibraries();
  injectCommentsSection();
  injectMilestoneTrackerSection();
  injectDashboardStatusCharts();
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
  let fbInitial = null;
  try {
    fbInitial = await fetchPortalStateFromFirestore();
    if (fbInitial) applyRemoteWorkbook(fbInitial);
  } catch (e) {
    console.warn("Initial Firestore fetch skipped:", e);
  }
  await fetchLatestFromJavaBackend(true, 1);
  if (state.user && state.user.name) {
    const matched = findRegisteredUser(state.user.name) || state.user;
    state.user = { name: matched.username || state.user.name, role: matched.role || state.user.role };
    localStorage.setItem("weeklysync_session", JSON.stringify(state.user));
    localStorage.setItem("weeklysync_last_active", String(Date.now()));
    applySessionUI();
  } else {
    state.user = null;
    enforceStrictLoginGate();
    if (authModalInstance) {
      authModalInstance.show();
      document.querySelectorAll(".modal-backdrop").forEach((el) => el.remove());
    }
  }
  startMobileAutoRefresh();
  startTenMinuteInactivityWatcher();
  startMeetingCountdownLoop();
  subscribeToWorkbookUpdates((remotePayload) => {
    if (remotePayload && remotePayload.sheets && Object.keys(remotePayload.sheets).length > 0) {
      applyRemoteWorkbook(remotePayload);
    }
  });
  renderWorkspace();
}
/* ==================== 1. CBE LOGO + DRAFT -> APPROVE & PUBLISH WORKFLOW ==================== */
function getCbeLogoHtml(sizePx = 32) {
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
    savePublishedSlideScopesList(getDraftSlideScopesList());
    savePublishedScopeStatusesMap(getSevenScopeStatuses(state.draftProjectSlides));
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
      await publishPortalStateToCloud( state.user.name);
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
      btn.innerHTML = '<i class="bi bi-check2-circle"></i> Publish';
    }
  }
}
function discardSlideDraft() {
  if (!canCurrentUserEdit()) return;
  if (!confirm("Discard your unapproved draft edits and revert to the last published version?")) return;
  state.draftProjectSlides = cloneData(state.publishedProjectSlides);
  saveDraftSlideScopesList(getPublishedSlideScopesList());
  saveDraftScopeStatusesMap(getPublishedScopeStatusesMap());
  if (state.activeProjectIndex >= state.draftProjectSlides.length) {
    state.activeProjectIndex = 0;
  }
  saveSlideDraftLocally(false);
  renderProjectSlideDeck();
}
function injectStatusSlidesStyles() {
  if (document.getElementById("statusSlidesThemeStyle")) return;
  const st = document.createElement("style");
  st.id = "statusSlidesThemeStyle";
  st.textContent = `
    .ws-slide-approval-bar {
      background: linear-gradient(135deg, #faf5fc 0%, #fffdf7 100%);
      border: 1px solid #e2cfe8;
      border-left: 4px solid #a88938;
      border-radius: 12px;
    }
    .ws-slide-tabs-rail {
      background-color: #f4eff6;
      border: 1px solid #e3d6e8;
      border-radius: 12px;
      padding: 5px;
      gap: 6px;
    }
    .ws-slide-tab-pill {
      border: 1px solid transparent;
      border-radius: 8px;
      padding: 6px 12px;
      font-size: 0.82rem;
      font-weight: 500;
      color: #4a1047;
      background: transparent;
      transition: all 0.16s ease;
    }
    .ws-slide-tab-pill:hover {
      background-color: #ffffff;
      border-color: #d6c0de;
      transform: translateY(-1px);
    }
    .ws-slide-tab-pill.is-active {
      background: linear-gradient(135deg, #6f1d6c 0%, #4a1047 100%);
      color: #ffffff;
      font-weight: 600;
      box-shadow: 0 3px 10px rgba(111, 29, 108, 0.24);
    }
    .ws-status-dot {
      width: 8px;
      height: 8px;
      border-radius: 50%;
      display: inline-block;
      flex-shrink: 0;
    }
    .ws-slide-deck-shell {
      border-radius: 14px;
      border: 1px solid #e4d8e8;
      box-shadow: 0 10px 28px rgba(42, 10, 41, 0.08);
      transition: box-shadow 0.2s ease;
      width: 1140px;
      min-width: 1140px;
      max-width: none;
      margin: 0 auto;
    }
    .ws-slide-scroll-frame {
      width: 100%;
      overflow-x: auto;
      overflow-y: visible;
      -webkit-overflow-scrolling: touch;
      scrollbar-width: auto;
      scrollbar-color: #842580 #f1eaf4;
      padding-bottom: 8px;
    }
    .ws-slide-scroll-frame::-webkit-scrollbar {
      height: 8px;
    }
    .ws-slide-scroll-frame::-webkit-scrollbar-track {
      background: #f1eaf4;
      border-radius: 999px;
    }
    .ws-slide-scroll-frame::-webkit-scrollbar-thumb {
      background: #842580;
      border-radius: 999px;
    }
    .ws-slide-scroll-frame::-webkit-scrollbar-thumb:hover {
      background: #4a1047;
    }
    .ws-slide-kpi-grid {
      display: grid;
      grid-template-columns: repeat(5, minmax(0, 1fr));
      gap: 0.6rem;
      align-items: stretch;
    }
    .ws-slide-tables-grid {
      display: grid;
      grid-template-columns: repeat(2, minmax(0, 1fr));
      gap: 0.9rem;
      align-items: start;
    }
    .ws-slide-quads-grid {
      display: grid;
      grid-template-columns: repeat(4, minmax(0, 1fr));
      gap: 0.65rem;
      align-items: stretch;
    }
    .ws-slide-hero-banner {
      background: linear-gradient(125deg, #6f1d6c 0%, #521350 62%, #3c0b3b 100%);
      border-bottom: 3px solid #c99a1e;
    }
    .ws-seven-scopes-strip {
      display: flex;
      flex-wrap: wrap;
      gap: 0.3rem;
      margin-bottom: 0.6rem;
    }
    .ws-scope-pill-card {
      border-radius: 6px;
      padding: 0.24rem 0.42rem;
      text-align: center;
      border: 1px solid rgba(0, 0, 0, 0.08);
      box-shadow: 0 1px 4px rgba(0, 0, 0, 0.05);
      cursor: pointer;
      user-select: none;
      line-height: 1.1;
    }
    .ws-scope-pill-card:hover {
      transform: translateY(-1px);
      box-shadow: 0 4px 10px rgba(0, 0, 0, 0.1);
    }
    .ws-slide-kpi-card {
      background: linear-gradient(180deg, #f8f1fa 0%, #f1e6f5 100%);
      border-left: 5px solid #a88938;
      border-radius: 8px;
      transition: transform 0.15s ease, box-shadow 0.15s ease;
    }
    .ws-slide-kpi-card:hover {
      transform: translateY(-2px);
      box-shadow: 0 4px 12px rgba(111, 29, 108, 0.08);
    }
    .ws-slide-editable [data-slide-field]:hover,
    .ws-slide-editable [data-arr]:hover,
    .ws-slide-editable [data-plan-idx]:hover,
    .ws-slide-editable [data-iss-idx]:hover,
    .ws-slide-editable [data-krow-idx]:hover {
      outline: 1px dashed rgba(111, 29, 108, 0.45);
      border-radius: 4px;
      cursor: text;
    }
    .ws-active-slide-pill {
      background: linear-gradient(135deg, #6f1d6c 0%, #4a1047 100%);
      color: #ffffff;
      border-radius: 10px;
      padding: 6px 12px;
      font-size: 0.84rem;
      font-weight: 600;
      box-shadow: 0 3px 10px rgba(111, 29, 108, 0.24);
      min-width: 170px;
      max-width: 250px;
    }
    .ws-slide-jump-select {
      border: none;
      background: transparent;
      color: #ffffff;
      font-weight: 600;
      font-size: 0.85rem;
      outline: none;
      cursor: pointer;
      width: 100%;
    }
    .ws-slide-jump-select option {
      color: #1f2937;
      background: #ffffff;
    }
    .ws-rearrange-item {
      border: 1px solid #e2d5e7;
      border-radius: 10px;
      background: #ffffff;
      transition: background-color 0.15s ease, box-shadow 0.15s ease;
    }
    .ws-rearrange-item:hover {
      background: #faf5fc;
      box-shadow: 0 2px 8px rgba(111, 29, 108, 0.08);
    }
    .ws-mt-card {
      border-radius: 14px;
      border: 1px solid #e4d8e8;
      box-shadow: 0 10px 28px rgba(42, 10, 41, 0.08);
    }
    .ws-mt-header {
      background: linear-gradient(125deg, #6f1d6c 0%, #521350 62%, #3c0b3b 100%);
      border-bottom: 3px solid #c99a1e;
    }
    .ws-mt-scope-row td {
      background-color: #f1eaf4 !important;
      color: #3c0b3b !important;
      border-top: 1.5px solid #c9b5d1 !important;
      border-bottom: 1.5px solid #c9b5d1 !important;
    }
    .ws-mt-date-cell {
      background-color: rgba(252, 228, 214, 0.55) !important;
    }
    .ws-mt-plan-cell {
      background-color: rgba(244, 182, 230, 0.24) !important;
    }
    .ws-mt-actual-cell {
      background-color: rgba(154, 229, 195, 0.28) !important;
    }
    .ws-mt-dev-cell {
      background-color: rgba(220, 53, 69, 0.14) !important;
    }
    .ws-mt-date-input {
      border: 1px solid #d5c7dc;
      border-radius: 6px;
      background-color: #ffffff;
      color: #1f2937;
      transition: border-color 0.15s ease, box-shadow 0.15s ease;
    }
    .ws-mt-date-input:focus {
      border-color: #6f1d6c;
      box-shadow: 0 0 0 0.18rem rgba(111, 29, 108, 0.16);
    }
    .ws-mt-status-row td {
      background-color: #f6eef9 !important;
      border-top: 2px solid #6f1d6c !important;
    }
    .ws-pc-phone-card {
      border-radius: 14px;
      border: 1px solid #e4d8e8;
      box-shadow: 0 8px 24px rgba(42, 10, 41, 0.07);
      overflow: hidden;
    }
    .ws-pc-phone-header {
      background: linear-gradient(125deg, #6f1d6c 0%, #521350 62%, #3c0b3b 100%);
      border-bottom: 3px solid #c99a1e;
    }
    #kpiRow > div > .card {
      border-radius: 12px;
      border: 1px solid #e4d8e8;
      border-left: 5px solid #6f1d6c;
      box-shadow: 0 4px 14px rgba(42, 10, 41, 0.06);
      height: 100%;
    }
    @media (min-width: 992px) {
      #homeSection .table-responsive {
        max-height: 520px;
        overflow-y: auto;
      }
      #homeSection thead th {
        position: sticky;
        top: 0;
        z-index: 2;
      }
    }
    .btn, .form-control, .form-select, .card {
      transition: transform 0.14s ease, box-shadow 0.16s ease, background-color 0.15s ease, border-color 0.15s ease;
    }
    .btn:active:not(:disabled) {
      transform: scale(0.97);
    }
    .ws-hscroll-toolbar:not(.d-none) {
      display: flex !important;
      flex-direction: row !important;
      flex-wrap: nowrap !important;
      overflow-x: auto !important;
      overflow-y: visible;
      -webkit-overflow-scrolling: touch;
      scrollbar-width: auto;
      scrollbar-color: #842580 #f1eaf4;
      gap: 0.45rem;
      padding-bottom: 6px;
      max-width: 100%;
    }
    .d-none {
      display: none !important;
    }
    .dropdown-menu.show {
      z-index: 1080 !important;
    }
    .ws-hscroll-toolbar::-webkit-scrollbar,
    .table-responsive::-webkit-scrollbar {
      height: 8px;
      width: 8px;
    }
    .ws-hscroll-toolbar::-webkit-scrollbar-track,
    .table-responsive::-webkit-scrollbar-track {
      background: #f1eaf4;
      border-radius: 999px;
    }
    .ws-hscroll-toolbar::-webkit-scrollbar-thumb,
    .table-responsive::-webkit-scrollbar-thumb {
      background: #842580;
      border-radius: 999px;
    }
    .ws-hscroll-toolbar::-webkit-scrollbar-thumb:hover,
    .table-responsive::-webkit-scrollbar-thumb:hover {
      background: #4a1047;
    }
    .table-responsive {
      -webkit-overflow-scrolling: touch;
      scrollbar-width: auto;
      scrollbar-color: #842580 #f1eaf4;
    }
    .ws-hscroll-toolbar > .btn,
    .ws-hscroll-toolbar > .btn-group,
    .ws-hscroll-toolbar > .input-group,
    .ws-hscroll-toolbar > label.btn,
    .ws-hscroll-toolbar > div {
      flex: 0 0 auto !important;
      white-space: nowrap;
    }
    .ws-slide-kpi-card {
      min-height: 112px;
      justify-content: center !important;
      padding-left: 0.7rem !important;
      padding-right: 0.7rem !important;
    }
    .ws-slide-kpi-row {
      line-height: 1.35;
      padding: 2px 0;
    }
    /* Unified CBE Button Hierarchy & Single-Line Toolbars */
    .ws-btn-pill {
      border-radius: 999px !important;
      height: 34px;
      padding: 0 14px !important;
      font-size: 0.82rem !important;
      font-weight: 600 !important;
      display: inline-flex !important;
      align-items: center !important;
      justify-content: center !important;
      gap: 6px;
      white-space: nowrap !important;
      flex: 0 0 auto !important;
    }
    .ws-btn-soft-cbe {
      background-color: #f6eef6 !important;
      color: #6f1d6c !important;
      border: 1px solid #d8bfd8 !important;
    }
    .ws-btn-soft-cbe:hover {
      background-color: #ebdbeb !important;
      color: #4a1047 !important;
      border-color: #842580 !important;
    }
    .ws-btn-soft-danger {
      background-color: #fdf3f2 !important;
      color: #c00000 !important;
      border: 1px solid #f1c0bd !important;
    }
    .ws-btn-soft-danger:hover:not(:disabled) {
      background-color: #fbe2e0 !important;
      color: #990000 !important;
      border-color: #dc3545 !important;
    }
    .ws-btn-gold {
      background-color: #f2c94c !important;
      color: #2b092a !important;
      border: 1px solid #d4aa2a !important;
    }
    .ws-btn-gold:hover {
      background-color: #eab925 !important;
      color: #1f061e !important;
    }
    .ws-hscroll-toolbar > .btn-group > .btn {
      height: 34px;
      font-size: 0.82rem !important;
      font-weight: 600 !important;
      display: inline-flex;
      align-items: center;
      white-space: nowrap;
    }
    .ws-hscroll-toolbar > .btn-group > .btn:first-child {
      border-top-left-radius: 999px !important;
      border-bottom-left-radius: 999px !important;
      padding-left: 14px !important;
    }
    .ws-hscroll-toolbar > .btn-group > .btn:last-child {
      border-top-right-radius: 999px !important;
      border-bottom-right-radius: 999px !important;
      padding-right: 14px !important;
    }
    .ws-hscroll-toolbar .input-group-sm > .form-control,
    .ws-hscroll-toolbar .input-group-sm > .input-group-text {
      height: 34px;
      font-size: 0.82rem;
    }
    .ws-user-pill-btn {
      background-color: #f6eef6 !important;
      color: #4a1047 !important;
      border: 1px solid #d5b9d5 !important;
      border-radius: 999px !important;
      height: 34px;
      padding: 0 12px !important;
      font-size: 0.82rem !important;
      font-weight: 600 !important;
      display: inline-flex !important;
      align-items: center !important;
      gap: 6px;
      white-space: nowrap !important;
    }
    .ws-user-pill-btn:hover {
      background-color: #ebdbeb !important;
    }
    #passwordChangeBanner {
      margin-top: 4px;
      border-radius: 12px;
    }
    .ws-exec-marquee-viewport {
      overflow: hidden !important;
      white-space: nowrap !important;
      position: relative;
      display: block !important;
      width: 100%;
      flex: 1 1 auto;
      min-width: 0;
      padding: 2px 0;
    }
    .ws-exec-marquee-track {
      display: inline-flex !important;
      align-items: center;
      gap: 3.5rem;
      width: max-content !important;
      font-weight: 700 !important;
      font-size: 0.92rem !important;
      color: #4a1047 !important;
      opacity: 1 !important;
      visibility: visible !important;
      animation: wsExecHighlightMarquee 22s linear infinite !important;
      will-change: transform;
    }
    .ws-exec-marquee-viewport:hover .ws-exec-marquee-track,
    .ws-exec-marquee-viewport:active .ws-exec-marquee-track {
      animation-play-state: paused;
    }
    @keyframes wsExecHighlightMarquee {
      0% {
        transform: translateX(0%);
      }
      100% {
        transform: translateX(-50%);
      }
    }
    @media (min-width: 992px) {
      nav.cbe-main-navbar .navbar-collapse {
        display: flex !important;
        flex-wrap: nowrap !important;
        align-items: center !important;
        justify-content: space-between !important;
        gap: 0.5rem;
      }
      nav.cbe-main-navbar .navbar-nav {
        flex-wrap: nowrap !important;
        flex-shrink: 0 !important;
      }
      nav.cbe-main-navbar .cbe-nav-link {
        white-space: nowrap !important;
        flex-shrink: 0 !important;
      }
    }
    @media (max-width: 575.98px) {
      .ws-active-slide-pill {
        min-width: 175px;
        max-width: 240px;
      }
      #milestoneBarChartCanvas,
      #milestonePieChartCanvas,
      #wbsBarChartCanvas,
      #wbsPieChartCanvas {
        max-height: 225px;
      }
    }
  `;
  document.head.appendChild(st);
}
function injectProjectStatusSlideSection() {
  injectStatusSlidesStyles();
  const navUl = document.querySelector("#cbeNavbarMenu .navbar-nav");
  const mainEl = document.querySelector("main");
  if (!navUl || !mainEl || document.getElementById("projectSlidesSection")) return;
  const li = document.createElement("li");
  li.className = "nav-item";
  li.innerHTML = `
    <a class="nav-link cbe-nav-link text-nowrap" data-nav-target="projectSlidesSection">
      <i class="bi bi-easel2-fill me-1"></i> Status Slides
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
    <div id="slideApprovalBar" class="ws-slide-approval-bar mb-3 shadow-sm d-none">
      <div class="py-2 px-3 d-flex flex-wrap align-items-center justify-content-between gap-2">
        <div class="d-flex flex-wrap align-items-center gap-2 small">
          <span id="slideDraftStatusBadge" class="badge rounded-pill text-bg-success px-3 py-1">Live</span>
          <span id="slideApprovalInfoText" class="text-muted fw-medium"></span>
        </div>
        <div class="d-flex flex-wrap align-items-center gap-2">
          <button type="button" id="discardSlideDraftBtn" class="btn btn-sm btn-outline-danger rounded-pill px-3 d-none">
            <i class="bi bi-arrow-counterclockwise"></i> Discard
          </button>
          <button type="button" id="approveSlidesBtn" class="btn btn-sm btn-success rounded-pill px-3 fw-semibold shadow-sm">
            <i class="bi bi-check2-circle"></i> Publish
          </button>
        </div>
      </div>
    </div>
    <div id="slideControlsUnifiedBar" class="ws-hscroll-toolbar align-items-center justify-content-between mb-3">
      <div id="projectSlideTabs" class="ws-slide-tabs-rail d-inline-flex flex-nowrap align-items-center flex-shrink-0">
        <div class="ws-active-slide-pill d-inline-flex align-items-center gap-2">
          <span id="activeSlideStatusDot" class="ws-status-dot" style="background-color: #9fd674;"></span>
          <select id="projectSlideJumpSelect" class="ws-slide-jump-select" title="Jump directly to any page in this scope"></select>
        </div>
        <div class="d-inline-flex align-items-center gap-1 bg-white border rounded-pill px-2 py-1">
          <button type="button" id="prevProjectSlideBtn" class="btn btn-sm btn-link text-dark p-0 px-1" title="Previous page">
            <i class="bi bi-chevron-left"></i>
          </button>
          <span id="slideDeckCounterBadge" class="small fw-semibold px-1 text-nowrap" style="color: #4a1047;">1 / 1</span>
          <button type="button" id="nextProjectSlideBtn" class="btn btn-sm btn-link text-dark p-0 px-1" title="Next page">
            <i class="bi bi-chevron-right"></i>
          </button>
        </div>
      </div>
      <div class="d-inline-flex flex-nowrap align-items-center gap-2 flex-shrink-0 ms-auto">
        <label for="importPptxInput" id="importPptxLabel" class="btn btn-sm btn-warning fw-semibold text-dark mb-0 rounded-pill px-3 d-none" title="Import .pptx presentation into Draft">
          <i class="bi bi-upload"></i> Import
        </label>
        <input type="file" id="importPptxInput" accept=".pptx" class="d-none" />
        <div id="addSlideOrScopeDropdownWrap" class="dropdown d-inline-flex d-none">
          <button type="button" id="addProjectSlideBtn" class="btn btn-sm btn-outline-cbe rounded-pill px-3 dropdown-toggle" data-bs-toggle="dropdown" aria-expanded="false" title="Add Scope or Add Slide">
            <i class="bi bi-plus-circle"></i> Add
          </button>
          <ul class="dropdown-menu shadow-lg border rounded-3 py-1" style="min-width: 175px; font-size: 0.83rem; z-index: 1080 !important;">
            <li>
              <button type="button" id="menuAddScopeBtn" class="dropdown-item d-flex align-items-center gap-2 py-1 fw-semibold">
                <i class="bi bi-tag-fill" style="color: #6f1d6c;"></i> Add Scope
              </button>
            </li>
            <li>
              <button type="button" id="menuAddSlideBtn" class="dropdown-item d-flex align-items-center gap-2 py-1 fw-semibold">
                <i class="bi bi-easel2-fill" style="color: #6f1d6c;"></i> Add Slide
              </button>
            </li>
          </ul>
        </div>
        <button type="button" id="rearrangeSlidesBtn" class="btn btn-sm btn-outline-cbe rounded-pill px-3 d-none" title="Reorder slides">
          <i class="bi bi-arrow-down-up"></i> Order
        </button>
        <button type="button" id="deleteProjectSlideBtn" class="btn btn-sm btn-outline-danger rounded-pill px-3 d-none" title="Delete current slide">
          <i class="bi bi-trash"></i> Delete
        </button>
        <button type="button" id="exportOfficialDeckBtn" class="btn btn-sm btn-cbe-primary rounded-pill px-3 fw-semibold shadow-sm" title="Export Official .pptx">
          <i class="bi bi-file-earmark-slides-fill"></i> Export
        </button>
      </div>
    </div>
    <div id="activeProjectSlideCanvas"></div>
  `;
  mainEl.appendChild(sec);
  document.getElementById("approveSlidesBtn")?.addEventListener("click", approveAndPublishSlides);
  document.getElementById("projectSlideJumpSelect")?.addEventListener("change", (e) => {
    const idx = parseInt(e.target.value, 10);
    if (!isNaN(idx)) {
      state.activeProjectIndex = idx;
      renderProjectSlideDeck();
    }
  });
  document.getElementById("prevProjectSlideBtn")?.addEventListener("click", () => {
    const slides = getVisibleSlidesForCurrentUser();
    if (!slides.length) return;
    const scopedIndices = slides
      .map((s, idx) => ({ s, idx }))
      .filter(({ s }) => state.activeSlideScope === "__ALL__" || getSlideScopeName(s) === state.activeSlideScope)
      .map(({ idx }) => idx);
    if (!scopedIndices.length) return;
    const posInScope = scopedIndices.indexOf(state.activeProjectIndex);
    const nextPos = posInScope === -1 ? 0 : (posInScope - 1 + scopedIndices.length) % scopedIndices.length;
    state.activeProjectIndex = scopedIndices[nextPos];
    renderProjectSlideDeck();
  });
  document.getElementById("nextProjectSlideBtn")?.addEventListener("click", () => {
    const slides = getVisibleSlidesForCurrentUser();
    if (!slides.length) return;
    const scopedIndices = slides
      .map((s, idx) => ({ s, idx }))
      .filter(({ s }) => state.activeSlideScope === "__ALL__" || getSlideScopeName(s) === state.activeSlideScope)
      .map(({ idx }) => idx);
    if (!scopedIndices.length) return;
    const posInScope = scopedIndices.indexOf(state.activeProjectIndex);
    const nextPos = posInScope === -1 ? 0 : (posInScope + 1) % scopedIndices.length;
    state.activeProjectIndex = scopedIndices[nextPos];
    renderProjectSlideDeck();
  });
  document.getElementById("rearrangeSlidesBtn")?.addEventListener("click", openRearrangeSlidesModal);
  document.getElementById("discardSlideDraftBtn")?.addEventListener("click", discardSlideDraft);
  document.getElementById("exportOfficialDeckBtn")?.addEventListener("click", exportOfficialCbeSlidesPptx);
  const addMenuTrigger = document.getElementById("addProjectSlideBtn");
  if (addMenuTrigger && window.bootstrap?.Dropdown) {
    window.bootstrap.Dropdown.getOrCreateInstance(addMenuTrigger, { popperConfig: { strategy: "fixed" } });
  }
  document.getElementById("menuAddScopeBtn")?.addEventListener("click", () => {
    if (!canCurrentUserEdit()) return;
    const rawName = prompt("Enter Scope Name to display on the slide (e.g. Digital, Integration, Core):");
    if (!rawName || !rawName.trim()) return;
    const scopeName = rawName.trim();
    const statusChoice = prompt(
      "Select initial status (Pending, On Track, At Risk, Off Track):",
      "Pending"
    );
    const stNorm = String(statusChoice || "Pending").trim().toLowerCase();
    const statusObj = /on\s*track|green/i.test(stNorm)
      ? { label: "On Track", bg: "#9fd674", fg: "#162908", pptFill: "9FD674", pptColor: "162908" }
      : /at\s*risk|progress|amber|yellow/i.test(stNorm)
      ? { label: "At Risk", bg: "#ffc107", fg: "#212529", pptFill: "FFC107", pptColor: "212529" }
      : /off\s*track|delay|red/i.test(stNorm)
      ? { label: "Off Track", bg: "#ff0000", fg: "#ffffff", pptFill: "FF0000", pptColor: "FFFFFF" }
      : { label: "Pending", bg: "#e2e8f0", fg: "#334155", pptFill: "E2E8F0", pptColor: "334155" };
    registerCustomSlideScope(scopeName);
    const draftMap = getDraftScopeStatusesMap();
    draftMap[scopeName] = statusObj;
    saveDraftScopeStatusesMap(draftMap);
    saveSlideDraftLocally(true);
    renderProjectSlideDeck();
  });
  document.getElementById("menuAddSlideBtn")?.addEventListener("click", openAddScopedSlideModal);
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
      const existingScopes = getUniqueSlideScopes(state.draftProjectSlides);
      const defaultImpScope =
        state.activeSlideScope && state.activeSlideScope !== "__ALL__"
          ? state.activeSlideScope
          : file.name.replace(/\.pptx$/i, "").trim() || existingScopes[0] || "Main Bank";
      const chosenScope = prompt(
        `Extracted ${importedSlides.length} page(s) from "${file.name}".\n\nEnter Scope Name for these slides (existing scopes: ${existingScopes.join(", ")}):`,
        defaultImpScope
      );
      const finalScope = (chosenScope && chosenScope.trim()) ? chosenScope.trim() : defaultImpScope;
      registerCustomSlideScope(finalScope);
      importedSlides.forEach((sl) => {
        sl.scopeName = finalScope;
      });
      state.draftProjectSlides.push(...importedSlides);
      state.activeSlideScope = finalScope;
      state.activeProjectIndex = state.draftProjectSlides.length - importedSlides.length;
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
  // Extract official CBE logo image from ppt/media/ if present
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
    const rawVendorWeekLine = allFlatLines.find((l) => /vendor:|implementer:|pm:/i.test(l)) || "";
    const weekMatch = rawVendorWeekLine.match(/((?:weekly|week)\s+[a-z0-9\s,-]+202\d)/i)
      || allFlatLines.map((l) => l.match(/^((?:weekly|week)\s+[a-z0-9\s,-]+202\d)$/i)).find(Boolean);
    const weekPeriod = weekMatch ? weekMatch[1].trim() : "Weekly Status Update";
    const vendorLine = rawVendorWeekLine
      ? rawVendorWeekLine.replace(weekPeriod, "").replace(/\s+/g, " ").trim()
      : "Vendor: TBD | PM: TBD";
    const contractDetails =
      allFlatLines.find((l) => /contract period|value\s*:/i.test(l)) || "Contract Period: TBD | Value: TBD";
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
    const splitBulletItems = (rawList) => {
      const out = [];
      rawList.forEach((line) => {
        const parts = String(line || "")
          .split(/[\n•§▪▸]+/)
          .map((s) => s.replace(/^[-*•§▪▸\s]+/, "").trim())
          .filter((s) => s && !headingGuard.test(s));
        out.push(...parts);
      });
      return out;
    };
    const extractSectionBullets = (headingRegex, fallback) => {
      const matchingShape = shapeTexts.find((paras) => headingRegex.test(paras[0] || ""));
      if (matchingShape && matchingShape.length > 1) {
        const items = splitBulletItems(matchingShape.slice(1));
        if (items.length > 0) return items;
      }
      return fallback;
    };
    const nextWeekPlan = extractSectionBullets(/next week plan/i, ["Continue planned milestones"]);
    const rawWeeklyActs = extractSectionBullets(/weekly activities/i, []);
    const weeklyActivities =
      rawWeeklyActs.length > 0
        ? rawWeeklyActs
        : nextWeekPlan.length > 0
        ? [...nextWeekPlan]
        : ["Review weekly activities"];
    const reasonForDeviation = extractSectionBullets(/reason for deviation/i, ["See deviation notes"]);
    const escalations = extractSectionBullets(/escalations/i, ["None"]);
    const keyBlockers = extractSectionBullets(/key blockers|challenges/i, ["None"]);
    const extractMetricPairsFromShape = (shapeFilterRegex) => {
      const targetShape = shapeTexts.find((paras) => shapeFilterRegex.test(paras[0] || ""));
      if (!targetShape) return [];
      const pairs = [];
      for (let idx = 0; idx < targetShape.length; idx++) {
        const line = targetShape[idx];
        const mInline = line.match(/^([A-Z\s/-]+?)\s+([+-]?\d+(?:\.\d+)?\s*%.*)$/i);
        if (mInline && /(plan|actual|deviation|ytd|cumulative|weekly)/i.test(mInline[1])) {
          pairs.push({ label: mInline[1].trim(), val: mInline[2].trim() });
        } else if (/(cumulative|ytd|weekly|plan|actual|deviation)/i.test(line)) {
          const nextLine = targetShape[idx + 1];
          if (nextLine && !/^(cumulative|ytd|weekly|plan|actual|deviation)/i.test(nextLine)) {
            pairs.push({ label: line.trim(), val: nextLine.trim() });
            idx++;
          } else {
            pairs.push({ label: line.trim(), val: "" });
          }
        }
      }
      return pairs;
    };
    const planPairs = extractMetricPairsFromShape(/cumulative plan|ytd plan|weekly plan/i);
    const actualPairs = extractMetricPairsFromShape(/cumulative actual|ytd actual|weekly actual/i);
    const devShape = shapeTexts.find((paras) => /^deviation/i.test(paras[0] || ""));
    let devPairs = extractMetricPairsFromShape(/^deviation/i);
    if (devShape && devPairs.length <= 1 && devShape.length > 1) {
      const fullCallout = devShape.slice(1).join(" ").trim();
      devPairs = [{ label: "DEVIATION", val: fullCallout }];
    }
    const rowCount = Math.max(2, planPairs.length, actualPairs.length, devPairs.length);
    const kpiRows = [];
    for (let r = 0; r < rowCount; r++) {
      kpiRows.push({
        planLabel: planPairs[r]?.label || (r === 0 ? "CUMULATIVE PLAN" : r === rowCount - 1 ? "WEEKLY PLAN" : "YTD PLAN"),
        planVal: planPairs[r]?.val || "",
        actualLabel: actualPairs[r]?.label || (r === 0 ? "CUMULATIVE ACTUAL" : r === rowCount - 1 ? "WEEKLY ACTUAL" : "YTD ACTUAL"),
        actualVal: actualPairs[r]?.val || "",
        devLabel: devPairs[r]?.label || (r === 0 || devPairs.length > 1 ? "DEVIATION" : ""),
        devVal: devPairs[r]?.val || ""
      });
    }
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
      kpiRows,
      kpis: {
        cumPlan: kpiRows[0]?.planVal || "0%",
        cumActual: kpiRows[0]?.actualVal || "0%",
        cumDeviation: kpiRows[0]?.devVal || "0%",
        weeklyPlan: kpiRows[kpiRows.length - 1]?.planVal || "0%",
        weeklyActual: kpiRows[kpiRows.length - 1]?.actualVal || "0%",
        weeklyDeviation: kpiRows[kpiRows.length - 1]?.devVal || "0%"
      }
    });
  }
  return parsedSlides;
}
function getPublishedScopeStatusesMap() {
  if (!state.publishedSevenScopeStatuses || typeof state.publishedSevenScopeStatuses !== "object" || Array.isArray(state.publishedSevenScopeStatuses)) {
    const savedPub = JSON.parse(localStorage.getItem("weeklysync_published_seven_scope_statuses") || "null");
    const legacySaved = JSON.parse(localStorage.getItem("weeklysync_seven_scope_statuses") || "null");
    state.publishedSevenScopeStatuses = savedPub || legacySaved || {};
  }
  return state.publishedSevenScopeStatuses;
}
function savePublishedScopeStatusesMap(mapObj) {
  state.publishedSevenScopeStatuses = cloneData(mapObj || {});
  localStorage.setItem("weeklysync_published_seven_scope_statuses", JSON.stringify(state.publishedSevenScopeStatuses));
  localStorage.setItem("weeklysync_seven_scope_statuses", JSON.stringify(state.publishedSevenScopeStatuses));
}
function getDraftScopeStatusesMap() {
  if (!state.draftSevenScopeStatuses || typeof state.draftSevenScopeStatuses !== "object" || Array.isArray(state.draftSevenScopeStatuses)) {
    const savedDraft = JSON.parse(localStorage.getItem("weeklysync_draft_seven_scope_statuses") || "null");
    state.draftSevenScopeStatuses = savedDraft || cloneData(getPublishedScopeStatusesMap());
  }
  return state.draftSevenScopeStatuses;
}
function saveDraftScopeStatusesMap(mapObj) {
  state.draftSevenScopeStatuses = cloneData(mapObj || {});
  localStorage.setItem("weeklysync_draft_seven_scope_statuses", JSON.stringify(state.draftSevenScopeStatuses));
}
function normalizeScopeStatusObj(stObj) {
  if (!stObj || typeof stObj !== "object") {
    return { label: "Pending", bg: "#e2e8f0", fg: "#334155", pptFill: "E2E8F0", pptColor: "334155" };
  }
  const lbl = String(stObj.label || "").trim();
  if (/^in\s*progress$/i.test(lbl) || /^at\s*risk$/i.test(lbl)) {
    return { label: "At Risk", bg: "#ffc107", fg: "#212529", pptFill: "FFC107", pptColor: "212529" };
  }
  if (/^delayed$/i.test(lbl) || /^off\s*track$/i.test(lbl)) {
    return { label: "Off Track", bg: "#ff0000", fg: "#ffffff", pptFill: "FF0000", pptColor: "FFFFFF" };
  }
  if (/^on\s*track$/i.test(lbl)) {
    return { label: "On Track", bg: "#9fd674", fg: "#162908", pptFill: "9FD674", pptColor: "162908" };
  }
  return { label: "Pending", bg: "#e2e8f0", fg: "#334155", pptFill: "E2E8F0", pptColor: "334155" };
}
function getSevenScopeStatuses(slidesList, currentSlideObj) {
  const activeMap = canCurrentUserEdit() ? getDraftScopeStatusesMap() : getPublishedScopeStatusesMap();
  const scopesList = getSlideScopesList();
  const result = {};
  scopesList.forEach((sc) => {
    if (activeMap[sc]) {
      result[sc] = normalizeScopeStatusObj(activeMap[sc]);
      return;
    }
    const matching = (slidesList || []).filter((s) => getSlideScopeName(s) === sc);
    if (matching.length > 0) {
      const st = matching[0].statusBanner || "On track";
      const colors = getStatusBadgeStyle(st);
      const shortLabel = /pending|not started/i.test(st)
        ? "Pending"
        : /off\s*track|delayed|overdue|blocked|behind/i.test(st)
        ? "Off Track"
        : /at\s*risk|progress|risk|warning|amber/i.test(st) && !/green|on track/i.test(st)
        ? "At Risk"
        : "On Track";
      result[sc] = { label: shortLabel, bg: colors.bg, fg: colors.fg, pptFill: colors.pptFill, pptColor: colors.pptColor };
    } else {
      result[sc] = { label: "Pending", bg: "#e2e8f0", fg: "#334155", pptFill: "E2E8F0", pptColor: "334155" };
    }
  });
  return result;
}
function cycleSevenScopeStatus(scopeName) {
  if (!canCurrentUserEdit()) return;
  const statesCycle = [
    { label: "Pending", bg: "#e2e8f0", fg: "#334155", pptFill: "E2E8F0", pptColor: "334155" },
    { label: "On Track", bg: "#9fd674", fg: "#162908", pptFill: "9FD674", pptColor: "162908" },
    { label: "At Risk", bg: "#ffc107", fg: "#212529", pptFill: "FFC107", pptColor: "212529" },
    { label: "Off Track", bg: "#ff0000", fg: "#ffffff", pptFill: "FF0000", pptColor: "FFFFFF" }
  ];
  const map = getSevenScopeStatuses(state.draftProjectSlides);
  const cur = map[scopeName] || statesCycle[0];
  const curIdx = statesCycle.findIndex((x) => x.label === cur.label);
  const next = statesCycle[(curIdx + 1) % statesCycle.length];
  const draftMap = getDraftScopeStatusesMap();
  draftMap[scopeName] = next;
  saveDraftScopeStatusesMap(draftMap);
  saveSlideDraftLocally(true);
  renderProjectSlideDeck();
}
function getStatusBadgeStyle(statusText) {
  const s = String(statusText || "").trim();
  if (/^pending$|not started/i.test(s)) {
    return { bg: "#e2e8f0", fg: "#334155", pptFill: "E2E8F0", pptColor: "334155" };
  }
  if (/off\s*track|delayed|overdue|blocked|critical|behind/i.test(s)) {
    return { bg: "#ff0000", fg: "#ffffff", pptFill: "FF0000", pptColor: "FFFFFF" };
  }
  if (/at\s*risk|risk|warning|amber|progress/i.test(s) && !/green|on track|held|completed/i.test(s)) {
    return { bg: "#ffc107", fg: "#212529", pptFill: "FFC107", pptColor: "212529" };
  }
  return { bg: "#9fd674", fg: "#162908", pptFill: "9FD674", pptColor: "162908" };
}
function openAddScopedSlideModal() {
  if (!canCurrentUserEdit()) return;
  const currentActiveSlide = state.draftProjectSlides[state.activeProjectIndex];
  const defaultScope =
    state.activeSlideScope && state.activeSlideScope !== "__ALL__"
      ? state.activeSlideScope
      : getSlideScopeName(currentActiveSlide) || getSlideScopesList()[0] || "Transact Main";
  let modal = document.getElementById("addScopedSlideModal");
  if (!modal) {
    modal = document.createElement("div");
    modal.id = "addScopedSlideModal";
    modal.className = "modal fade";
    modal.tabIndex = -1;
    modal.innerHTML = `
      <div class="modal-dialog modal-dialog-centered" style="max-width: 420px;">
        <div class="modal-content border-0 shadow-lg rounded-4 overflow-hidden">
          <div class="modal-header py-2 px-3 text-white" style="background: linear-gradient(125deg, #6f1d6c 0%, #4a1047 100%); border-bottom: 3px solid #c99a1e;">
            <h6 class="modal-title fw-bold mb-0">
              <i class="bi bi-easel2-fill me-2" style="color: #f2c94c;"></i>Add Slide Page(s)
            </h6>
            <button type="button" class="btn-close btn-close-white" data-bs-dismiss="modal"></button>
          </div>
          <div class="modal-body p-3">
            <form id="addScopedSlideForm" class="vstack gap-3">
              <div class="row g-2">
                <div class="col-8">
                  <label class="form-label small fw-semibold mb-1">Slide Title</label>
                  <input type="text" id="newSlidePageTitleInput" class="form-control form-control-sm" placeholder="e.g. Weekly Integration Status" required />
                </div>
                <div class="col-4">
                  <label class="form-label small fw-semibold mb-1">Pages Count</label>
                  <input type="number" id="newSlidePageCountInput" class="form-control form-control-sm fw-bold" min="1" max="50" value="1" required />
                </div>
              </div>
              <button type="submit" class="btn btn-sm btn-cbe-primary w-100 fw-semibold rounded-pill py-2">
                <i class="bi bi-check2-circle me-1"></i>Create Slide Page(s)
              </button>
            </form>
          </div>
        </div>
      </div>
    `;
    document.body.appendChild(modal);
    document.getElementById("addScopedSlideForm")?.addEventListener("submit", (e) => {
      e.preventDefault();
      const targetScope =
        state.activeSlideScope && state.activeSlideScope !== "__ALL__"
          ? state.activeSlideScope
          : getSlideScopeName(state.draftProjectSlides[state.activeProjectIndex]) || getSlideScopesList()[0] || "Transact Main";
      const baseTitle = (document.getElementById("newSlidePageTitleInput").value || "").trim() || targetScope;
      const pageCount = Math.min(50, Math.max(1, parseInt(document.getElementById("newSlidePageCountInput").value, 10) || 1));
      const existingInScope = state.draftProjectSlides.filter((s) => getSlideScopeName(s) === targetScope);
      const templateSlide = existingInScope[existingInScope.length - 1] || state.draftProjectSlides[state.activeProjectIndex];
      const startPageNum = existingInScope.length + 1;
      const createdBatch = [];
      for (let k = 0; k < pageCount; k++) {
        const pageLabel = pageCount > 1 ? `${baseTitle} (Page ${startPageNum + k})` : baseTitle;
        createdBatch.push({
          id: `proj-${Date.now()}-${k}`,
          scopeName: targetScope,
          projectName: pageLabel,
          vendorLine: templateSlide?.vendorLine || "Vendor: TBD | Implementer: TBD | PM: TBD",
          weekPeriod: templateSlide?.weekPeriod || "Weekly Status Update",
          contractSigned: templateSlide?.contractSigned || "TBD",
          kickOff: templateSlide?.kickOff || "TBD",
          kickSubNote: templateSlide?.kickSubNote || "FORMAL PROJECT KICK-OFF HELD",
          statusBanner: templateSlide?.statusBanner || "On track",
          contractDetails: templateSlide?.contractDetails || "Contract Period: TBD | Value: TBD",
          weeklyActivities: ["Enter weekly activity..."],
          plannedActivities: [{ activity: "Milestone 1", weight: "10%", actual: "0%", remark: "In progress" }],
          issueLog: [{ issue: "No issues logged", date: "-", owner: "-", status: "Open" }],
          nextWeekPlan: ["Enter next week plan..."],
          reasonForDeviation: ["On schedule"],
          escalations: ["None"],
          keyBlockers: ["None"],
          kpis: { cumPlan: "0%", cumActual: "0%", cumDeviation: "0%", weeklyPlan: "0%", weeklyActual: "0%", weeklyDeviation: "0%" }
        });
      }
      let insertIdx = state.draftProjectSlides.length;
      for (let i = state.draftProjectSlides.length - 1; i >= 0; i--) {
        if (getSlideScopeName(state.draftProjectSlides[i]) === targetScope) {
          insertIdx = i + 1;
          break;
        }
      }
      state.draftProjectSlides.splice(insertIdx, 0, ...createdBatch);
      state.activeProjectIndex = insertIdx;
      saveSlideDraftLocally(true);
      bootstrap.Modal.getInstance(modal)?.hide();
      renderProjectSlideDeck();
    });
  }
  const titleInp = document.getElementById("newSlidePageTitleInput");
  if (titleInp) {
    titleInp.value = defaultScope;
  }
  const countInp = document.getElementById("newSlidePageCountInput");
  if (countInp) {
    countInp.value = "1";
  }
  bootstrap.Modal.getOrCreateInstance(modal).show();
}
function renderProjectSlideDeck() {
  const tabsEl = document.getElementById("projectSlideTabs");
  const canvasEl = document.getElementById("activeProjectSlideCanvas");
  if (!tabsEl || !canvasEl) return;
  const editable = canCurrentUserEdit();
  const slidesList = getVisibleSlidesForCurrentUser();
  slidesList.forEach((sl) => normalizeProjectSlide(sl));
  const approvalBar = document.getElementById("slideApprovalBar");
  const statusBadge = document.getElementById("slideDraftStatusBadge");
  const infoText = document.getElementById("slideApprovalInfoText");
  const discardBtn = document.getElementById("discardSlideDraftBtn");
  if (approvalBar) approvalBar.classList.toggle("d-none", !editable);
  document.getElementById("importPptxLabel")?.classList.toggle("d-none", !editable);
  document.getElementById("addSlideOrScopeDropdownWrap")?.classList.toggle("d-none", !editable);
  document.getElementById("rearrangeSlidesBtn")?.classList.toggle("d-none", !editable || slidesList.length < 2);
  document.getElementById("deleteProjectSlideBtn")?.classList.toggle("d-none", !editable);
  if (editable && statusBadge && infoText) {
    if (state.hasUnpublishedSlideDraft) {
      statusBadge.className = "badge text-bg-warning text-dark";
      statusBadge.innerHTML = '<i class="bi bi-eye-slash-fill me-1"></i> Draft';
      infoText.textContent = "Unpublished edits — click Publish when ready.";
      discardBtn?.classList.remove("d-none");
    } else {
      statusBadge.className = "badge text-bg-success";
      statusBadge.innerHTML = '<i class="bi bi-check-circle-fill me-1"></i> Live';
      const approvedDate = state.slidesApprovalMeta?.approvedAt
        ? new Date(state.slidesApprovalMeta.approvedAt).toLocaleString([], { dateStyle: "short", timeStyle: "short" })
        : "";
      infoText.textContent = `Published (${approvedDate})`;
      discardBtn?.classList.add("d-none");
    }
  }
  if (state.activeProjectIndex >= slidesList.length) {
    state.activeProjectIndex = 0;
  }
  const allScopes = getUniqueSlideScopes(slidesList);
  if (state.activeSlideScope !== "__ALL__" && !allScopes.includes(state.activeSlideScope)) {
    state.activeSlideScope = "__ALL__";
  }
  // Populate Scope Dropdown Selector ("Scopes" short label)
  const scopeSelect = document.getElementById("projectSlideScopeSelect");
  if (scopeSelect) {
    scopeSelect.style.maxWidth = "155px";
    scopeSelect.innerHTML = "";
    const allOpt = document.createElement("option");
    allOpt.value = "__ALL__";
    allOpt.textContent = "Scopes";
    if (state.activeSlideScope === "__ALL__") allOpt.selected = true;
    scopeSelect.appendChild(allOpt);
    allScopes.forEach((scName) => {
      const count = slidesList.filter((s) => getSlideScopeName(s) === scName).length;
      const opt = document.createElement("option");
      opt.value = scName;
      opt.textContent = count > 0 ? `${scName} (${count}p)` : scName;
      if (state.activeSlideScope === scName) opt.selected = true;
      scopeSelect.appendChild(opt);
    });
  }
  // Build filtered page list for the active scope
  const scopedEntries = slidesList
    .map((proj, globalIdx) => ({ proj, globalIdx }))
    .filter(({ proj }) => state.activeSlideScope === "__ALL__" || getSlideScopeName(proj) === state.activeSlideScope);
  if (scopedEntries.length > 0 && !scopedEntries.some((e) => e.globalIdx === state.activeProjectIndex)) {
    state.activeProjectIndex = scopedEntries[0].globalIdx;
  }
  const posInScope = Math.max(0, scopedEntries.findIndex((e) => e.globalIdx === state.activeProjectIndex));
  const counterBadge = document.getElementById("slideDeckCounterBadge");
  if (counterBadge) {
    counterBadge.textContent = scopedEntries.length ? `Page ${posInScope + 1} / ${scopedEntries.length}` : "0 / 0";
  }
  const jumpSelect = document.getElementById("projectSlideJumpSelect");
  const activeDot = document.getElementById("activeSlideStatusDot");
  if (jumpSelect) {
    jumpSelect.innerHTML = "";
    scopedEntries.forEach(({ proj, globalIdx }, localIdx) => {
      const opt = document.createElement("option");
      opt.value = String(globalIdx);
      opt.textContent = `${localIdx + 1}. ${proj.projectName}`;
      if (globalIdx === state.activeProjectIndex) opt.selected = true;
      jumpSelect.appendChild(opt);
    });
  }
  if (activeDot && slidesList[state.activeProjectIndex]) {
    const activeColors = getStatusBadgeStyle(slidesList[state.activeProjectIndex].statusBanner);
    activeDot.style.backgroundColor = activeColors.bg;
  }
  const p = normalizeProjectSlide(slidesList[state.activeProjectIndex] || slidesList[0]);
  if (!p) return;
  const currentScopeName = getSlideScopeName(p);
  const pagesInCurrentScope = slidesList.filter((s) => getSlideScopeName(s) === currentScopeName);
  const pageNumInScope = Math.max(1, pagesInCurrentScope.indexOf(p) + 1);
  const totalScopesCount = allScopes.length;
  const badgeColors = getStatusBadgeStyle(p.statusBanner);
  const paddedPlanned = [...p.plannedActivities];
  while (paddedPlanned.length < 4) {
    paddedPlanned.push({ activity: "", weight: "", actual: "", remark: "", _empty: true });
  }
  const paddedIssues = [...p.issueLog];
  while (paddedIssues.length < 4) {
    paddedIssues.push({ issue: "", date: "", owner: "", status: "", _empty: true });
  }
  const hasMultiRowDev = p.kpiRows.filter((r) => r.devVal).length > 1;
  canvasEl.innerHTML = `
    <div class="ws-slide-scroll-frame">
    <div class="card ws-slide-deck-shell border-0 overflow-hidden bg-white ${editable ? "ws-slide-editable" : ""}">
      <div class="ws-slide-hero-banner px-4 py-3 text-white d-flex flex-nowrap align-items-center justify-content-between gap-3">
        <div class="d-flex align-items-center gap-3 flex-grow-1" style="min-width: 0;">
          <div class="cbe-logo-badge bg-white flex-shrink-0">
            ${getCbeLogoHtml(38)}
          </div>
          <div class="flex-grow-1" style="min-width: 0;">
            <div class="d-flex flex-nowrap align-items-center justify-content-between gap-3">
              <h4 class="fw-bold mb-0 text-white text-truncate" data-slide-field="projectName">${p.projectName}</h4>
            </div>
            <div class="d-flex flex-nowrap align-items-center justify-content-between gap-3 small mt-1">
              <span class="text-white-50 fw-medium" data-slide-field="vendorLine">${p.vendorLine}</span>
              <span class="text-white fw-medium text-nowrap flex-shrink-0" data-slide-field="weekPeriod">${p.weekPeriod}</span>
            </div>
          </div>
        </div>
        <div class="d-flex flex-column align-items-end gap-1" style="max-width: 58%;">
          <div class="ws-seven-scopes-strip mb-0 justify-content-end" id="sevenScopesStatusStrip">
            ${getSlideScopesList().map((scName) => {
              const stInfo = getSevenScopeStatuses(slidesList, p)[scName] || { label: "Pending", bg: "#e2e8f0", fg: "#334155" };
              const isCurrent = scName === currentScopeName;
              return `
                <div class="ws-scope-pill-card position-relative"
                     data-seven-scope="${scName}"
                     style="background-color: ${stInfo.bg}; color: ${stInfo.fg}; ${isCurrent ? "outline: 2px solid #f2c94c;" : ""}"
                     title="${editable ? `${scName}: ${stInfo.label} (click status to cycle Pending / On Track / At Risk / Off Track; click pencil to rename)` : `${scName}: ${stInfo.label}`}">
                  <div class="d-flex align-items-center justify-content-center gap-1">
                    <span class="fw-bold text-truncate" style="font-size: 0.68rem; max-width: 96px;" data-scope-label-text="${scName}">${String(scName || "").replace(/\s*\([^)]*\)/g, "").trim() || scName}</span>
                    ${editable ? `<i class="bi bi-pencil-fill opacity-75" data-rename-scope="${scName}" style="font-size: 0.54rem; cursor: pointer;" title="Rename scope"></i>` : ""}
                    ${editable ? `<i class="bi bi-x-circle-fill opacity-75" data-delete-scope="${scName}" style="font-size: 0.56rem; cursor: pointer;" title="Delete scope"></i>` : ""}
                  </div>
                  <div class="fw-semibold" style="font-size: 0.58rem; opacity: 0.92;">${stInfo.label}</div>
                </div>
              `;
            }).join("")}
          </div>
          ${
            editable
              ? `<span class="small opacity-75"><i class="bi bi-pencil-square"></i> Click any field to edit draft</span>`
              : ""
          }
        </div>
      </div>
      <div class="p-3 bg-white">
        ${
          editable
            ? `<div class="d-flex justify-content-end align-items-center gap-2 mb-2">
                <span class="small text-muted">Metric Rows (${p.kpiRows.length}):</span>
                <button type="button" id="addKpiMetricRowBtn" class="btn btn-sm btn-outline-cbe py-0 px-2" style="font-size: 0.75rem;">
                  <i class="bi bi-plus-lg"></i> Add Metric Row (e.g. YTD)
                </button>
                ${
                  p.kpiRows.length > 2
                    ? `<button type="button" id="removeKpiMetricRowBtn" class="btn btn-sm btn-outline-danger py-0 px-2" style="font-size: 0.75rem;">
                        <i class="bi bi-dash-lg"></i> Remove Last Row
                      </button>`
                    : ""
                }
              </div>`
            : ""
        }
        <div class="ws-slide-kpi-grid mb-3">
          <div class="h-100 p-2 px-3 d-flex flex-column justify-content-center ws-slide-kpi-card">
            <div class="small text-secondary fw-semibold mb-2">CONTRACT SIGNED</div>
            <div class="fs-5 fw-bold" style="color: #6f1d6c;" data-slide-field="contractSigned">${p.contractSigned}</div>
          </div>
          <div class="h-100 p-2 px-3 d-flex flex-column justify-content-center ws-slide-kpi-card">
            <div class="small text-secondary fw-semibold mb-1">KICK-OFF</div>
            <div class="fs-5 fw-bold" style="color: #6f1d6c;" data-slide-field="kickOff">${p.kickOff}</div>
            <div class="fw-bold text-secondary mt-1" style="font-size: 0.72rem;" data-slide-field="kickSubNote">${p.kickSubNote || "FORMAL PROJECT KICK-OFF HELD"}</div>
          </div>
          <div class="h-100 p-2 px-3 d-flex flex-column justify-content-center gap-1 ws-slide-kpi-card">
            ${p.kpiRows
              .map(
                (r, idx) => `
              <div class="ws-slide-kpi-row d-flex justify-content-between align-items-center gap-2">
                <span class="text-secondary fw-semibold" style="font-size: 0.72rem; line-height: 1.15; min-width: 0;" data-krow-idx="${idx}" data-krow-key="planLabel">${r.planLabel}</span>
                <span class="fw-bold text-nowrap" style="font-size: 0.92rem; color: #6f1d6c; flex-shrink: 0;" data-krow-idx="${idx}" data-krow-key="planVal">${r.planVal}</span>
              </div>`
              )
              .join("")}
          </div>
          <div class="h-100 p-2 px-3 d-flex flex-column justify-content-center gap-1 ws-slide-kpi-card">
            ${p.kpiRows
              .map(
                (r, idx) => `
              <div class="ws-slide-kpi-row d-flex justify-content-between align-items-center gap-2">
                <span class="text-secondary fw-semibold" style="font-size: 0.72rem; line-height: 1.15; min-width: 0;" data-krow-idx="${idx}" data-krow-key="actualLabel">${r.actualLabel}</span>
                <span class="fw-bold text-nowrap" style="font-size: 0.92rem; color: #6f1d6c; flex-shrink: 0;" data-krow-idx="${idx}" data-krow-key="actualVal">${r.actualVal}</span>
              </div>`
              )
              .join("")}
          </div>
          <div class="h-100 p-2 px-3 d-flex flex-column justify-content-center gap-1 ws-slide-kpi-card">
            ${
              hasMultiRowDev
                ? p.kpiRows
                    .map(
                      (r, idx) => `
                    <div class="ws-slide-kpi-row d-flex justify-content-between align-items-center gap-2">
                      <span class="text-secondary fw-semibold" style="font-size: 0.72rem; line-height: 1.15; min-width: 0;" data-krow-idx="${idx}" data-krow-key="devLabel">${r.devLabel || "DEVIATION"}</span>
                      <span class="fw-bold text-end" style="font-size: 0.84rem; line-height: 1.15; color: #6f1d6c; max-width: 115px;" data-krow-idx="${idx}" data-krow-key="devVal">${r.devVal}</span>
                    </div>`
                    )
                    .join("")
                : `
                  <div class="ws-slide-kpi-row d-flex justify-content-between align-items-center gap-2">
                    <span class="text-secondary fw-semibold" style="font-size: 0.72rem;" data-krow-idx="0" data-krow-key="devLabel">${p.kpiRows[0]?.devLabel || "DEVIATION"}</span>
                    <span class="fw-bold text-danger text-end" style="font-size: 0.84rem; line-height: 1.2; max-width: 120px;" data-krow-idx="0" data-krow-key="devVal">${p.kpiRows[0]?.devVal || ""}</span>
                  </div>
                `
            }
          </div>
        </div>
        <div class="ws-slide-tables-grid mb-3">
          <div>
            <div class="d-flex justify-content-between align-items-center mb-1">
              <h6 class="fw-bold mb-0" style="color: #d96b00;">WEEKLY ACTIVITIES</h6>
              ${editable ? `<button type="button" class="btn btn-sm btn-outline-cbe py-0 px-2" id="addPlannedActBtn">+ Add Row</button>` : ""}
            </div>
            <table class="table table-bordered align-middle mb-0 small bg-white" style="border-color: #c8b6d0;">
              <thead style="background-color: #6f1d6c; color: #ffffff;">
                <tr>
                  <th class="py-2" style="background-color: #6f1d6c; color: #ffffff;">PLANNED ACTIVITIES</th>
                  <th class="py-2 text-center" style="width: 78px; background-color: #6f1d6c; color: #ffffff;">WEIGHT</th>
                  <th class="py-2 text-center" style="width: 78px; background-color: #6f1d6c; color: #ffffff;">ACTUAL</th>
                  <th class="py-2" style="width: 108px; background-color: #6f1d6c; color: #ffffff;">REMARK</th>
                  ${editable ? `<th class="py-2" style="width: 32px; background-color: #6f1d6c; color: #ffffff;"></th>` : ""}
                </tr>
              </thead>
              <tbody>
                ${paddedPlanned
                  .map(
                    (row, i) => `
                  <tr style="height: 36px;">
                    <td data-plan-idx="${i}" data-plan-key="activity">${row.activity}</td>
                    <td class="text-center" data-plan-idx="${i}" data-plan-key="weight">${row.weight}</td>
                    <td class="text-center" data-plan-idx="${i}" data-plan-key="actual">${row.actual}</td>
                    <td data-plan-idx="${i}" data-plan-key="remark">${row.remark}</td>
                    ${
                      editable
                        ? `<td class="text-center">${
                            i < p.plannedActivities.length
                              ? `<button type="button" class="btn btn-link btn-sm text-danger p-0" data-del-plan="${i}"><i class="bi bi-trash"></i></button>`
                              : ""
                          }</td>`
                        : ""
                    }
                  </tr>`
                  )
                  .join("")}
              </tbody>
            </table>
          </div>
          <div>
            <div class="d-flex justify-content-between align-items-center mb-1">
              <h6 class="fw-bold mb-0" style="color: #d96b00;">ISSUE LOG</h6>
              ${editable ? `<button type="button" class="btn btn-sm btn-outline-danger py-0 px-2" id="addIssueRowBtn">+ Add Issue</button>` : ""}
            </div>
            <table class="table table-bordered align-middle mb-0 small bg-white text-center" style="border-color: #c8b6d0;">
              <thead style="background-color: #6f1d6c; color: #ffffff;">
                <tr>
                  <th class="py-2 text-start" style="background-color: #6f1d6c; color: #ffffff;">LIST OF ISSUE</th>
                  <th class="py-2" style="width: 105px; background-color: #6f1d6c; color: #ffffff;">DATE REPORTED</th>
                  <th class="py-2" style="width: 112px; background-color: #6f1d6c; color: #ffffff;">RESPONSIBLE PERSON</th>
                  <th class="py-2" style="width: 90px; background-color: #6f1d6c; color: #ffffff;">STATUS</th>
                  ${editable ? `<th class="py-2" style="width: 32px; background-color: #6f1d6c; color: #ffffff;"></th>` : ""}
                </tr>
              </thead>
              <tbody>
                ${paddedIssues
                  .map(
                    (iss, i) => `
                  <tr style="height: 36px;">
                    <td class="text-start" data-iss-idx="${i}" data-iss-key="issue">${iss.issue}</td>
                    <td data-iss-idx="${i}" data-iss-key="date">${iss.date}</td>
                    <td data-iss-idx="${i}" data-iss-key="owner">${iss.owner}</td>
                    <td data-iss-idx="${i}" data-iss-key="status">${iss.status}</td>
                    ${
                      editable
                        ? `<td class="text-center">${
                            i < p.issueLog.length
                              ? `<button type="button" class="btn btn-link btn-sm text-danger p-0" data-del-iss="${i}"><i class="bi bi-trash"></i></button>`
                              : ""
                          }</td>`
                        : ""
                    }
                  </tr>`
                  )
                  .join("")}
              </tbody>
            </table>
          </div>
        </div>
        <div class="ws-slide-quads-grid">
          <div class="p-2 px-3 h-100" style="background-color: #fdf3f2; border: 1px solid #e5b8b5; min-height: 150px;">
            <div class="d-flex justify-content-between align-items-center mb-2">
              <div class="fw-bold small" style="color: #8c2d7a;">REASON FOR DEVIATION</div>
              ${editable ? `<button type="button" class="btn btn-link btn-sm p-0 text-decoration-none" data-add-arr="reasonForDeviation">+ Add</button>` : ""}
            </div>
            <ul class="small mb-0 ps-3 vstack gap-1">
              ${p.reasonForDeviation
                .map(
                  (x, i) => `
                <li class="d-flex justify-content-between align-items-start gap-1">
                  <span class="flex-grow-1" data-arr="reasonForDeviation" data-idx="${i}">${x}</span>
                  ${editable ? `<button type="button" class="btn btn-link btn-sm text-danger p-0" data-del-arr="reasonForDeviation" data-idx="${i}"><i class="bi bi-x"></i></button>` : ""}
                </li>`
                )
                .join("")}
            </ul>
          </div>
          <div class="p-2 px-3 h-100" style="background-color: #f2f8f1; border: 1px solid #b7d7b4; min-height: 150px;">
            <div class="d-flex justify-content-between align-items-center mb-2">
              <div class="fw-bold small" style="color: #8c2d7a;">KEY BLOCKERS /CHALLENGES</div>
              ${editable ? `<button type="button" class="btn btn-link btn-sm p-0 text-decoration-none" data-add-arr="keyBlockers">+ Add</button>` : ""}
            </div>
            <ul class="small mb-0 ps-3 vstack gap-1">
              ${p.keyBlockers
                .map(
                  (x, i) => `
                <li class="d-flex justify-content-between align-items-start gap-1">
                  <span class="flex-grow-1" data-arr="keyBlockers" data-idx="${i}">${x}</span>
                  ${editable ? `<button type="button" class="btn btn-link btn-sm text-danger p-0" data-del-arr="keyBlockers" data-idx="${i}"><i class="bi bi-x"></i></button>` : ""}
                </li>`
                )
                .join("")}
            </ul>
          </div>
          <div class="p-2 px-3 h-100" style="background-color: #fdf3f2; border: 1px solid #e5b8b5; min-height: 150px;">
            <div class="d-flex justify-content-between align-items-center mb-2">
              <div class="fw-bold small" style="color: #8c2d7a;">ESCALATIONS</div>
              ${editable ? `<button type="button" class="btn btn-link btn-sm p-0 text-decoration-none" data-add-arr="escalations">+ Add</button>` : ""}
            </div>
            <ul class="small mb-0 ps-3 vstack gap-1">
              ${p.escalations
                .map(
                  (x, i) => `
                <li class="d-flex justify-content-between align-items-start gap-1">
                  <span class="flex-grow-1" data-arr="escalations" data-idx="${i}">${x}</span>
                  ${editable ? `<button type="button" class="btn btn-link btn-sm text-danger p-0" data-del-arr="escalations" data-idx="${i}"><i class="bi bi-x"></i></button>` : ""}
                </li>`
                )
                .join("")}
            </ul>
          </div>
          <div class="p-2 px-3 h-100" style="background-color: #f2f8f1; border: 1px solid #b7d7b4; min-height: 150px;">
            <div class="d-flex justify-content-between align-items-center mb-2">
              <div class="fw-bold small" style="color: #8c2d7a;">NEXT WEEK PLAN(INCLUDING BACK-LOG)</div>
              ${editable ? `<button type="button" class="btn btn-link btn-sm p-0 text-decoration-none" data-add-arr="nextWeekPlan">+ Add</button>` : ""}
            </div>
            <ul class="small mb-0 ps-3 vstack gap-1">
              ${p.nextWeekPlan
                .map(
                  (x, i) => `
                <li class="d-flex justify-content-between align-items-start gap-1">
                  <span class="flex-grow-1" data-arr="nextWeekPlan" data-idx="${i}">${x}</span>
                  ${editable ? `<button type="button" class="btn btn-link btn-sm text-danger p-0" data-del-arr="nextWeekPlan" data-idx="${i}"><i class="bi bi-x"></i></button>` : ""}
                </li>`
                )
                .join("")}
            </ul>
          </div>
        </div>
      </div>
      <div class="px-3 py-2 text-white small fw-medium" style="background-color: #6f1d6c;" data-slide-field="contractDetails">
        ${p.contractDetails}
      </div>
    </div>
    </div>
  `;
  if (editable) {
    const markDraftModified = () => {
      saveSlideDraftLocally(true);
      if (statusBadge && infoText) {
        statusBadge.className = "badge text-bg-warning text-dark";
        statusBadge.innerHTML = '<i class="bi bi-eye-slash-fill me-1"></i> Draft';
        infoText.textContent = "Unpublished edits — click Publish when ready.";
        discardBtn?.classList.remove("d-none");
      }
    };
    canvasEl.querySelectorAll("[data-rename-scope]")?.forEach((penEl) => {
      penEl.addEventListener("click", (e) => {
        e.stopPropagation();
        if (!editable) return;
        const oldSc = penEl.dataset.renameScope;
        const nextSc = prompt("Rename scope:", oldSc);
        if (nextSc && nextSc.trim() && nextSc.trim() !== oldSc) {
          renameSlideScope(oldSc, nextSc.trim());
          renderProjectSlideDeck();
        }
      });
    });
    canvasEl.querySelectorAll("[data-delete-scope]")?.forEach((delEl) => {
      delEl.addEventListener("click", (e) => {
        e.stopPropagation();
        if (!editable) return;
        deleteSlideScope(delEl.dataset.deleteScope);
      });
    });
    canvasEl.querySelectorAll("[data-seven-scope]")?.forEach((cardEl) => {
      cardEl.addEventListener("click", () => {
        const sc = cardEl.dataset.sevenScope;
        if (!sc) return;
        if (editable) {
          cycleSevenScopeStatus(sc);
        }
      });
    });
    document.getElementById("addKpiMetricRowBtn")?.addEventListener("click", () => {
      const labelSuffix = prompt("Metric row label (e.g. YTD or Q4):", "YTD");
      if (!labelSuffix || !labelSuffix.trim()) return;
      const clean = labelSuffix.trim().toUpperCase();
      p.kpiRows.splice(Math.max(1, p.kpiRows.length - 1), 0, {
        planLabel: `${clean} PLAN`,
        planVal: "0%",
        actualLabel: `${clean} ACTUAL`,
        actualVal: "0%",
        devLabel: "DEVIATION",
        devVal: "0%"
      });
      saveSlideDraftLocally(true);
      renderProjectSlideDeck();
    });
    document.getElementById("removeKpiMetricRowBtn")?.addEventListener("click", () => {
      if (p.kpiRows.length <= 2) return;
      p.kpiRows.splice(p.kpiRows.length - 2, 1);
      saveSlideDraftLocally(true);
      renderProjectSlideDeck();
    });
    canvasEl.querySelectorAll("[data-slide-field]").forEach((el) => {
      el.contentEditable = "true";
      el.addEventListener("blur", () => {
        const field = el.dataset.slideField;
        let val = el.textContent.trim();
        if (field === "statusBanner") {
          val = val.replace(/^OVERALL\s*\n?\s*/i, "").trim() || "ON TRACK";
        }
        if (p[field] !== val) {
          p[field] = val;
          if (field === "statusBanner" || field === "scopeName") {
            if (field === "scopeName") {
              registerCustomSlideScope(val);
              if (state.activeSlideScope !== "__ALL__") state.activeSlideScope = val || "Transact Main";
            }
            saveSlideDraftLocally(true);
            renderProjectSlideDeck();
          } else {
            markDraftModified();
          }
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
        while (p.plannedActivities.length <= idx) {
          p.plannedActivities.push({ activity: "", weight: "", actual: "", remark: "" });
        }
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
        while (p.issueLog.length <= idx) {
          p.issueLog.push({ issue: "", date: "", owner: "", status: "" });
        }
        if (p.issueLog[idx][el.dataset.issKey] !== el.textContent.trim()) {
          p.issueLog[idx][el.dataset.issKey] = el.textContent.trim();
          markDraftModified();
        }
      });
    });
    canvasEl.querySelectorAll("[data-krow-idx]").forEach((el) => {
      el.contentEditable = "true";
      el.addEventListener("blur", () => {
        const idx = Number(el.dataset.krowIdx);
        const key = el.dataset.krowKey;
        if (p.kpiRows[idx] && p.kpiRows[idx][key] !== el.textContent.trim()) {
          p.kpiRows[idx][key] = el.textContent.trim();
          p.kpis = {
            cumPlan: p.kpiRows[0]?.planVal || "0%",
            cumActual: p.kpiRows[0]?.actualVal || "0%",
            cumDeviation: p.kpiRows[0]?.devVal || "0%",
            weeklyPlan: p.kpiRows[p.kpiRows.length - 1]?.planVal || "0%",
            weeklyActual: p.kpiRows[p.kpiRows.length - 1]?.actualVal || "0%",
            weeklyDeviation: p.kpiRows[p.kpiRows.length - 1]?.devVal || "0%"
          };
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
    document.getElementById("addPlannedActBtn")?.addEventListener("click", () => {
      const activity = prompt("Planned Activity Name:");
      if (!activity || !activity.trim()) return;
      const weight = prompt("Weight (e.g. 0.28):", "0.10") || "";
      const actual = prompt("Actual (e.g. 0.08):", "0.00") || "";
      const remark = prompt("Remark (e.g. In progress / COMPLETED):", "In progress") || "In progress";
      p.plannedActivities.push({ activity: activity.trim(), weight, actual, remark });
      saveSlideDraftLocally(true);
      renderProjectSlideDeck();
    });
    document.getElementById("addIssueRowBtn")?.addEventListener("click", () => {
      const issue = prompt("Issue Description:");
      if (!issue || !issue.trim()) return;
      const date = prompt("Date Reported:", new Date().toLocaleDateString([], { month: "short", day: "2-digit", year: "numeric" })) || "";
      const owner = prompt("Responsible Person:", "CBE Team") || "";
      const status = prompt("Status (Open / In progress / Resolved):", "Open") || "Open";
      p.issueLog.push({ issue: issue.trim(), date, owner, status });
      saveSlideDraftLocally(true);
      renderProjectSlideDeck();
    });
  }
}
function openRearrangeSlidesModal() {
  if (!canCurrentUserEdit()) return;
  let modal = document.getElementById("rearrangeSlidesModal");
  if (!modal) {
    modal = document.createElement("div");
    modal.id = "rearrangeSlidesModal";
    modal.className = "modal fade";
    modal.tabIndex = -1;
    modal.innerHTML = `
      <div class="modal-dialog modal-lg modal-dialog-centered modal-dialog-scrollable">
        <div class="modal-content border-0 shadow-lg rounded-4 overflow-hidden">
          <div class="modal-header text-white" style="background: linear-gradient(125deg, #6f1d6c 0%, #4a1047 100%); border-bottom: 3px solid #c99a1e;">
            <h5 class="modal-title fw-bold">
              <i class="bi bi-arrow-down-up me-2" style="color: #f2c94c;"></i>Rearrange Status Slides
            </h5>
            <button type="button" class="btn-close btn-close-white" data-bs-dismiss="modal"></button>
          </div>
          <div class="modal-body p-3">
            <div class="d-flex flex-wrap align-items-center justify-content-between gap-2 mb-3 small text-muted">
              <span>Drag or use controls to reorder slide pages.</span>
              <button type="button" id="reverseAllSlidesOrderBtn" class="btn btn-sm btn-outline-cbe rounded-pill px-3">
                <i class="bi bi-arrow-repeat"></i> Reverse All Order
              </button>
            </div>
            <div id="rearrangeSlidesList" class="vstack gap-2"></div>
          </div>
          <div class="modal-footer bg-light py-2">
            <button type="button" class="btn btn-sm btn-cbe-primary rounded-pill px-4 fw-semibold" data-bs-dismiss="modal">
              Done
            </button>
          </div>
        </div>
      </div>
    `;
    document.body.appendChild(modal);
    document.getElementById("reverseAllSlidesOrderBtn")?.addEventListener("click", () => {
      const activeObj = state.draftProjectSlides[state.activeProjectIndex];
      state.draftProjectSlides.reverse();
      state.activeProjectIndex = Math.max(0, state.draftProjectSlides.indexOf(activeObj));
      saveSlideDraftLocally(true);
      renderRearrangeSlidesList();
      renderProjectSlideDeck();
    });
  }
  renderRearrangeSlidesList();
  bootstrap.Modal.getOrCreateInstance(modal).show();
}
function renderRearrangeSlidesList() {
  const listEl = document.getElementById("rearrangeSlidesList");
  if (!listEl) return;
  const slides = state.draftProjectSlides;
  const total = slides.length;
  let dragFromIdx = null;
  const moveSlide = (fromIdx, toIdx) => {
    if (fromIdx === toIdx || fromIdx < 0 || toIdx < 0 || fromIdx >= total || toIdx >= total) return;
    const activeObj = slides[state.activeProjectIndex];
    const [moved] = slides.splice(fromIdx, 1);
    slides.splice(toIdx, 0, moved);
    state.activeProjectIndex = Math.max(0, slides.indexOf(activeObj));
    saveSlideDraftLocally(true);
    renderRearrangeSlidesList();
    renderProjectSlideDeck();
  };
  listEl.innerHTML = "";
  slides.forEach((proj, idx) => {
    const stColors = getStatusBadgeStyle(proj.statusBanner);
    const row = document.createElement("div");
    row.className = "ws-rearrange-item p-2 px-3 d-flex flex-wrap align-items-center justify-content-between gap-2";
    row.draggable = true;
    row.addEventListener("dragstart", () => {
      dragFromIdx = idx;
      row.style.opacity = "0.5";
    });
    row.addEventListener("dragend", () => {
      row.style.opacity = "1";
    });
    row.addEventListener("dragover", (e) => {
      e.preventDefault();
    });
    row.addEventListener("drop", (e) => {
      e.preventDefault();
      if (dragFromIdx !== null && dragFromIdx !== idx) {
        moveSlide(dragFromIdx, idx);
      }
    });
    const posOptions = Array.from({ length: total }, (_, i) =>
      `<option value="${i}" ${i === idx ? "selected" : ""}>#${i + 1}</option>`
    ).join("");
    row.innerHTML = `
      <div class="d-flex align-items-center gap-2 flex-grow-1" style="min-width: 220px;">
        <i class="bi bi-grip-vertical text-muted" style="cursor: grab;" title="Drag to reorder"></i>
        <select class="form-select form-select-sm fw-bold" style="width: 72px;" data-pos-select="${idx}" title="Move directly to position">
          ${posOptions}
        </select>
        <span class="ws-status-dot" style="background-color: ${stColors.bg};"></span>
        <div class="fw-semibold small text-dark text-truncate flex-grow-1">${proj.projectName}</div>
      </div>
      <div class="d-flex align-items-center gap-1 flex-shrink-0">
        <button type="button" class="btn btn-sm btn-outline-secondary py-0 px-2" data-move-first="${idx}" ${idx === 0 ? "disabled" : ""} title="Move to First (#1)">
          First
        </button>
        <button type="button" class="btn btn-sm btn-outline-secondary py-0 px-2" data-move-up="${idx}" ${idx === 0 ? "disabled" : ""} title="Move Up">
          <i class="bi bi-arrow-up"></i>
        </button>
        <button type="button" class="btn btn-sm btn-outline-secondary py-0 px-2" data-move-down="${idx}" ${idx === total - 1 ? "disabled" : ""} title="Move Down">
          <i class="bi bi-arrow-down"></i>
        </button>
        <button type="button" class="btn btn-sm btn-outline-secondary py-0 px-2" data-move-last="${idx}" ${idx === total - 1 ? "disabled" : ""} title="Move to Last (#${total})">
          Last
        </button>
      </div>
    `;
    row.querySelector("[data-pos-select]")?.addEventListener("change", (e) => {
      moveSlide(idx, parseInt(e.target.value, 10));
    });
    row.querySelector("[data-move-first]")?.addEventListener("click", () => moveSlide(idx, 0));
    row.querySelector("[data-move-up]")?.addEventListener("click", () => moveSlide(idx, idx - 1));
    row.querySelector("[data-move-down]")?.addEventListener("click", () => moveSlide(idx, idx + 1));
    row.querySelector("[data-move-last]")?.addEventListener("click", () => moveSlide(idx, total - 1));
    listEl.appendChild(row);
  });
}
async function getLogoDataUrlForPptx() {
  if (state.cbeLogoDataUrl && state.cbeLogoDataUrl.startsWith("data:image")) {
    return state.cbeLogoDataUrl;
  }
  try {
    const res = await fetch("./cbe-logo.png");
    if (!res.ok) return null;
    const blob = await res.blob();
    return await new Promise((resolve) => {
      const reader = new FileReader();
      reader.onloadend = () => resolve(reader.result);
      reader.readAsDataURL(blob);
    });
  } catch (_) {
    return null;
  }
}
async function exportOfficialCbeSlidesPptx() {
  if (!window.PptxGenJS) {
    alert("PowerPoint library is still loading. Please try again in 2 seconds.");
    return;
  }
  const slidesToExport = getVisibleSlidesForCurrentUser();
  const logoData = await getLogoDataUrlForPptx();
  const pptx = new window.PptxGenJS();
  pptx.layout = "LAYOUT_WIDE";
  const CBE_PURPLE = "6F1D6C";
  const CBE_GOLD = "A88938";
  const CBE_LAVENDER = "EFE4F2";
  const CBE_ORANGE = "D96B00";
  const ROSE_BG = "FDF3F2";
  const ROSE_BORDER = "E5B8B5";
  const MINT_BG = "F2F8F1";
  const MINT_BORDER = "B7D7B4";
  slidesToExport.forEach((rawSlide) => {
    const p = normalizeProjectSlide(rawSlide);
    const slide = pptx.addSlide();
    slide.background = { color: "FFFFFF" };
    const currentScopeName = getSlideScopeName(p);
    // Purple hero banner + gold bottom rule
    slide.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: 13.333, h: 0.96, fill: { color: CBE_PURPLE } });
    slide.addShape(pptx.ShapeType.rect, { x: 0, y: 0.96, w: 13.333, h: 0.06, fill: { color: CBE_GOLD } });
    if (logoData) {
      slide.addImage({ data: logoData, x: 0.28, y: 0.12, w: 0.72, h: 0.72 });
    }
    // Scope status pills on the right side of the purple hero banner (matching portal view)
    const sevenMap = getSevenScopeStatuses(slidesToExport, p);
    const allSlideScopes = getSlideScopesList();
    const totalScopeBoxes = Math.max(1, allSlideScopes.length);
    const maxStripW = 6.35;
    const scopeGap = 0.08;
    const scopeBoxW = Math.min(1.38, Math.max(0.76, (maxStripW - scopeGap * (totalScopeBoxes - 1)) / totalScopeBoxes));
    const stripTotalW = totalScopeBoxes * scopeBoxW + (totalScopeBoxes - 1) * scopeGap;
    const stripStartX = 13.333 - 0.28 - stripTotalW;
    const leftTitleMaxW = Math.max(4.4, stripStartX - 1.25);
    slide.addText(p.projectName || "", {
      x: 1.12,
      y: 0.10,
      w: leftTitleMaxW,
      h: 0.44,
      fontSize: 19,
      bold: true,
      color: "FFFFFF",
      margin: 0
    });
    const vendorClean = String(p.vendorLine || "").replace(/\s+/g, " ").trim();
    const weekClean = String(p.weekPeriod || "").replace(/\s+/g, " ").trim();
    const subMetaLine = weekClean ? `${vendorClean}   |   ${weekClean}` : vendorClean;
    slide.addText(subMetaLine, {
      x: 1.12,
      y: 0.56,
      w: leftTitleMaxW,
      h: 0.30,
      fontSize: 9.8,
      color: "F3E5F5",
      margin: 0
    });
    allSlideScopes.forEach((scName, sIdx) => {
      const sInfo = sevenMap[scName] || { label: "Pending", pptFill: "E2E8F0", pptColor: "334155" };
      const sx = stripStartX + sIdx * (scopeBoxW + scopeGap);
      const cleanScopeLabel = String(scName || "").replace(/\s*\([^)]*\)/g, "").trim() || scName;
      const isCurrent = scName === currentScopeName;
      slide.addShape(pptx.ShapeType.rect, {
        x: sx,
        y: 0.21,
        w: scopeBoxW,
        h: 0.54,
        fill: { color: sInfo.pptFill },
        line: isCurrent ? { color: "F2C94C", width: 1.5 } : { color: sInfo.pptFill, width: 0 }
      });
      slide.addText(
        [
          { text: cleanScopeLabel + "\n", options: { fontSize: totalScopeBoxes > 5 ? 7.5 : 8.5, bold: true, color: sInfo.pptColor } },
          { text: sInfo.label || "Pending", options: { fontSize: totalScopeBoxes > 5 ? 6.8 : 7.5, bold: false, color: sInfo.pptColor } }
        ],
        {
          x: sx,
          y: 0.21,
          w: scopeBoxW,
          h: 0.54,
          align: "center",
          valign: "middle",
          margin: 1
        }
      );
    });
    const rowsCount = p.kpiRows.length;
    const cardY = 1.16;
    const cardH = rowsCount >= 3 ? 1.40 : 1.28;
    const cardsSpec = [
      { x: 0.28, w: 2.34 },
      { x: 2.74, w: 2.40 },
      { x: 5.26, w: 2.58 },
      { x: 7.96, w: 2.58 },
      { x: 10.66, w: 2.39 }
    ];
    cardsSpec.forEach((c) => {
      slide.addShape(pptx.ShapeType.rect, {
        x: c.x,
        y: cardY,
        w: c.w,
        h: cardH,
        fill: { color: CBE_LAVENDER }
      });
      slide.addShape(pptx.ShapeType.rect, {
        x: c.x,
        y: cardY,
        w: 0.11,
        h: cardH,
        fill: { color: CBE_GOLD }
      });
    });
    slide.addText("CONTRACT SIGNED", { x: 0.48, y: cardY + 0.10, w: 2.05, h: 0.24, fontSize: 9.2, bold: true, color: "555555", margin: 0 });
    slide.addText(p.contractSigned || "TBD", { x: 0.48, y: cardY + 0.44, w: 2.05, h: 0.42, fontSize: 15.5, bold: true, color: CBE_PURPLE, margin: 0 });
    slide.addText("KICK-OFF", { x: 2.94, y: cardY + 0.10, w: 2.12, h: 0.24, fontSize: 9.2, bold: true, color: "555555", margin: 0 });
    slide.addText(p.kickOff || "TBD", { x: 2.94, y: cardY + 0.38, w: 2.12, h: 0.40, fontSize: 15.5, bold: true, color: CBE_PURPLE, margin: 0 });
    slide.addText(p.kickSubNote || "FORMAL PROJECT KICK-OFF HELD", {
      x: 2.94,
      y: cardY + 0.84,
      w: 2.12,
      h: 0.32,
      fontSize: 8.0,
      bold: true,
      color: "555555",
      margin: 0
    });
    const rowStep = cardH / rowsCount;
    const labelFontSize = rowsCount >= 3 ? 8.0 : 8.8;
    const valFontSize = rowsCount >= 3 ? 12.0 : 14.0;
    const hasMultiRowDev = p.kpiRows.filter((r) => r.devVal).length > 1;
    p.kpiRows.forEach((r, idx) => {
      const ry = cardY + idx * rowStep + 0.06;
      slide.addText(r.planLabel || "", { x: 5.44, y: ry, w: 1.32, h: rowStep - 0.08, fontSize: labelFontSize, bold: true, color: "555555", valign: "middle", margin: 0 });
      slide.addText(r.planVal || "", { x: 6.76, y: ry, w: 1.00, h: rowStep - 0.08, fontSize: valFontSize, bold: true, color: CBE_PURPLE, align: "right", valign: "middle", margin: 0 });
      slide.addText(r.actualLabel || "", { x: 8.14, y: ry, w: 1.32, h: rowStep - 0.08, fontSize: labelFontSize, bold: true, color: "555555", valign: "middle", margin: 0 });
      slide.addText(r.actualVal || "", { x: 9.46, y: ry, w: 1.00, h: rowStep - 0.08, fontSize: valFontSize, bold: true, color: CBE_PURPLE, align: "right", valign: "middle", margin: 0 });
      if (hasMultiRowDev) {
        slide.addText(r.devLabel || "DEVIATION", { x: 10.84, y: ry, w: 1.22, h: rowStep - 0.08, fontSize: labelFontSize, bold: true, color: "555555", valign: "middle", margin: 0 });
        slide.addText(r.devVal || "", { x: 12.06, y: ry, w: 0.92, h: rowStep - 0.08, fontSize: valFontSize, bold: true, color: CBE_PURPLE, align: "right", valign: "middle", margin: 0 });
      }
    });
    if (!hasMultiRowDev) {
      slide.addText(p.kpiRows[0]?.devLabel || "DEVIATION", { x: 10.84, y: cardY + 0.10, w: 2.12, h: 0.26, fontSize: 9.2, bold: true, color: "555555", margin: 0 });
      slide.addText(p.kpiRows[0]?.devVal || "0%", {
        x: 10.84,
        y: cardY + 0.42,
        w: 2.12,
        h: 0.82,
        fontSize: 10.0,
        bold: true,
        color: "D90000",
        valign: "top",
        margin: 0
      });
    }
    const titleY = cardY + cardH + 0.14;
    const tableY = titleY + 0.30;
    slide.addText("WEEKLY ACTIVITIES", { x: 0.28, y: titleY, w: 5.8, h: 0.28, fontSize: 11.5, bold: true, color: CBE_ORANGE, margin: 0 });
    slide.addText("ISSUE LOG", { x: 6.38, y: titleY, w: 6.6, h: 0.28, fontSize: 11.5, bold: true, color: CBE_ORANGE, margin: 0 });
    const normalizeCellText = (txt) => String(txt || "").replace(/\s+/g, " ").trim();
    const paddedPlanned = [...p.plannedActivities];
    while (paddedPlanned.length < 4) {
      paddedPlanned.push({ activity: "", weight: "", actual: "", remark: "" });
    }
    const planTableRows = [
      [
        { text: "PLANNED ACTIVITIES", options: { bold: true, color: "FFFFFF", fill: CBE_PURPLE, align: "left" } },
        { text: "WEIGHT", options: { bold: true, color: "FFFFFF", fill: CBE_PURPLE, align: "center" } },
        { text: "ACTUAL", options: { bold: true, color: "FFFFFF", fill: CBE_PURPLE, align: "center" } },
        { text: "REMARK", options: { bold: true, color: "FFFFFF", fill: CBE_PURPLE, align: "left" } }
      ],
      ...paddedPlanned.slice(0, 6).map((r) => [
        { text: normalizeCellText(r.activity), options: { align: "left" } },
        { text: normalizeCellText(r.weight), options: { align: "center" } },
        { text: normalizeCellText(r.actual), options: { align: "center" } },
        { text: normalizeCellText(r.remark), options: { align: "left" } }
      ])
    ];
    slide.addTable(planTableRows, {
      x: 0.28,
      y: tableY,
      w: 5.9,
      rowH: 0.35,
      fontSize: 8.8,
      color: "222222",
      border: { pt: 0.5, color: "C8B6D0" },
      colW: [2.75, 0.9, 0.9, 1.35]
    });
    const paddedIssues = [...p.issueLog];
    while (paddedIssues.length < 4) {
      paddedIssues.push({ issue: "", date: "", owner: "", status: "" });
    }
    const issueTableRows = [
      [
        { text: "LIST OF ISSUE", options: { bold: true, color: "FFFFFF", fill: CBE_PURPLE, align: "center" } },
        { text: "DATE REPORTED", options: { bold: true, color: "FFFFFF", fill: CBE_PURPLE, align: "center" } },
        { text: "RESPONSIBLE PERSON", options: { bold: true, color: "FFFFFF", fill: CBE_PURPLE, align: "center" } },
        { text: "STATUS", options: { bold: true, color: "FFFFFF", fill: CBE_PURPLE, align: "center" } }
      ],
      ...paddedIssues.slice(0, 6).map((iss) => [
        { text: normalizeCellText(iss.issue), options: { align: "left" } },
        { text: normalizeCellText(iss.date), options: { align: "center" } },
        { text: normalizeCellText(iss.owner), options: { align: "center" } },
        { text: normalizeCellText(iss.status), options: { align: "center" } }
      ])
    ];
    slide.addTable(issueTableRows, {
      x: 6.38,
      y: tableY,
      w: 6.67,
      rowH: 0.35,
      fontSize: 8.8,
      color: "222222",
      border: { pt: 0.5, color: "C8B6D0" },
      colW: [2.57, 1.35, 1.55, 1.2]
    });
    const cleanBullets = (arr) =>
      (arr || [])
        .map((s) => String(s || "").replace(/^[•§▪▸\s]+/, "").replace(/\s+/g, " ").trim())
        .filter(Boolean)
        .map((s) => `•  ${s}`)
        .join("\n");
    const quadY = 5.14;
    const quadH = 1.74;
    const quads = [
      { title: "REASON FOR DEVIATION", items: p.reasonForDeviation, x: 0.28, w: 3.12, fill: ROSE_BG, border: ROSE_BORDER },
      { title: "KEY BLOCKERS /CHALLENGES", items: p.keyBlockers, x: 3.52, w: 3.05, fill: MINT_BG, border: MINT_BORDER },
      { title: "ESCALATIONS", items: p.escalations, x: 6.69, w: 3.05, fill: ROSE_BG, border: ROSE_BORDER },
      { title: "NEXT WEEK PLAN(INCLUDING BACK-LOG)", items: p.nextWeekPlan, x: 9.86, w: 3.19, fill: MINT_BG, border: MINT_BORDER }
    ];
    quads.forEach((q) => {
      slide.addShape(pptx.ShapeType.rect, {
        x: q.x,
        y: quadY,
        w: q.w,
        h: quadH,
        fill: { color: q.fill },
        line: { color: q.border, width: 1 }
      });
      slide.addText(q.title, {
        x: q.x + 0.12,
        y: quadY + 0.08,
        w: q.w - 0.24,
        h: 0.28,
        fontSize: 9,
        bold: true,
        color: "8C2D7A",
        margin: 0
      });
      slide.addText(cleanBullets(q.items), {
        x: q.x + 0.12,
        y: quadY + 0.38,
        w: q.w - 0.24,
        h: quadH - 0.46,
        fontSize: 8.8,
        color: "111111",
        valign: "top",
        margin: 0
      });
    });
    slide.addShape(pptx.ShapeType.rect, {
      x: 0,
      y: 7.05,
      w: 13.333,
      h: 0.45,
      fill: { color: CBE_PURPLE }
    });
    slide.addText(normalizeCellText(p.contractDetails), {
      x: 0.28,
      y: 7.1,
      w: 12.7,
      h: 0.34,
      fontSize: 10.5,
      bold: true,
      color: "FFFFFF",
      margin: 0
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
    pptBtn.className = "btn btn-sm ws-btn-pill ws-btn-gold shadow-sm";
    pptBtn.title = "Open Draft Slide Editor to modify and approve weekly PowerPoint report";
    pptBtn.innerHTML = '<i class="bi bi-pencil-square"></i> Slides';
  } else {
    pptBtn.className = "btn btn-sm ws-btn-pill ws-btn-soft-cbe";
    pptBtn.title = "View Manager-approved Weekly Project Status Slides";
    pptBtn.innerHTML = '<i class="bi bi-easel2-fill"></i> Slides';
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
  pptBtn.innerHTML = '<i class="bi bi-easel2-fill"></i> Slides';
  pptBtn.addEventListener("click", () => {
    renderProjectSlideDeck();
    switchToPortalTab("projectSlidesSection");
    window.scrollTo({ top: 0, behavior: "smooth" });
  });
  exportExcelBtn.insertAdjacentElement("afterend", pptBtn);
  exportExcelBtn.classList.add("d-none");
  exportExcelBtn.style.setProperty("display", "none", "important");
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
  const adminBar = document.getElementById("adminToolbar");
  const addRowBtn = document.getElementById("addRowBtn");
  const addSheetBtn = document.getElementById("addSheetBtn");
  const uploadLabel = document.querySelector('label[for="excelFileInput"]');
  const publishBtn = document.getElementById("publishCloudBtn");
  if (!adminBar || !publishBtn || document.getElementById("sheetsColumnsMenuWrap")) return;
  if (addRowBtn) addRowBtn.classList.add("d-none");
  if (addSheetBtn) addSheetBtn.classList.add("d-none");
  // Ensure #adminToolbar stays one clean horizontal scroll row on both PC and phone
  adminBar.classList.remove("flex-wrap");
  adminBar.classList.add("ws-hscroll-toolbar", "align-items-center");
  // Unwrap any inner flex wrapper divs inside #adminToolbar so all buttons/menus are direct flex children
  Array.from(adminBar.querySelectorAll("div")).forEach((innerDiv) => {
    if (innerDiv.id === "sheetsColumnsMenuWrap" || innerDiv.closest("#sheetsColumnsMenuWrap")) return;
    while (innerDiv.firstChild) {
      adminBar.insertBefore(innerDiv.firstChild, innerDiv);
    }
    innerDiv.remove();
  });
  if (uploadLabel) {
    uploadLabel.className = "btn btn-sm ws-btn-pill ws-btn-soft-cbe mb-0";
    adminBar.insertBefore(uploadLabel, adminBar.firstChild);
  }
  const menuWrap = document.createElement("div");
  menuWrap.id = "sheetsColumnsMenuWrap";
  menuWrap.className = "dropdown d-inline-flex";
  menuWrap.innerHTML = `
    <button type="button" class="btn btn-sm ws-btn-pill ws-btn-soft-cbe dropdown-toggle" data-bs-toggle="dropdown" aria-expanded="false">
      <i class="bi bi-table"></i> Sheets &amp; Columns
    </button>
    <ul class="dropdown-menu shadow-lg border rounded-3 py-1" style="min-width: 220px; max-height: 260px; overflow-y: auto; font-size: 0.83rem; z-index: 1080 !important;">
      <li>
        <button type="button" id="menuNewSheetBtn" class="dropdown-item d-flex align-items-center gap-2 py-1">
          <i class="bi bi-folder-plus" style="color: #6f1d6c;"></i> New Sheet Tab
        </button>
      </li>
      <li>
        <button type="button" id="manualExcelBtn" class="dropdown-item d-flex align-items-center gap-2 py-1">
          <i class="bi bi-file-earmark-spreadsheet" style="color: #6f1d6c;"></i> Create Manual Excel
        </button>
      </li>
      <li>
        <button type="button" id="addColumnBtn" class="dropdown-item d-flex align-items-center gap-2 py-1">
          <i class="bi bi-layout-three-columns" style="color: #6f1d6c;"></i> + Add Column
        </button>
      </li>
      <li>
        <button type="button" id="loadSampleBtn" class="dropdown-item d-flex align-items-center gap-2 py-1">
          <i class="bi bi-arrow-counterclockwise text-secondary"></i> Load Sample Plan
        </button>
      </li>
      <li><hr class="dropdown-divider my-1"></li>
      <li>
        <button type="button" id="delColumnBtn" class="dropdown-item d-flex align-items-center gap-2 py-1 text-danger">
          <i class="bi bi-dash-square"></i> Delete Column
        </button>
      </li>
      <li>
        <button type="button" id="deleteSheetBtn" class="dropdown-item d-flex align-items-center gap-2 py-1 text-danger">
          <i class="bi bi-folder-x"></i> Delete Current Sheet
        </button>
      </li>
    </ul>
  `;
  if (uploadLabel) {
    uploadLabel.insertAdjacentElement("afterend", menuWrap);
  } else {
    adminBar.prepend(menuWrap);
  }
  const menuBtnEl = menuWrap.querySelector('[data-bs-toggle="dropdown"]');
  if (menuBtnEl && window.bootstrap?.Dropdown) {
    window.bootstrap.Dropdown.getOrCreateInstance(menuBtnEl, { popperConfig: { strategy: "fixed" } });
  }
  document.getElementById("menuNewSheetBtn")?.addEventListener("click", () => {
    document.getElementById("addSheetBtn")?.click();
  });
  document.getElementById("manualExcelBtn")?.addEventListener("click", openManualExcelBuilderModal);
  document.getElementById("addColumnBtn")?.addEventListener("click", openAddColumnModal);
  document.getElementById("loadSampleBtn")?.addEventListener("click", () => {
    state.sheets["Program Plan"] = getDefaultStarterWorkbook()["Program Plan"];
    state.activeSheet = "Program Plan";
    state.collapsedNodes.clear();
    _defaultCollapsedSheets.delete(state.activeSheet);
    markUnsaved(true);
    renderWorkspace();
  });
  document.getElementById("deleteSheetBtn")?.addEventListener("click", () => {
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
    const deletedName = state.activeSheet;
    if (!Array.isArray(state.deletedSheets)) state.deletedSheets = [];
    if (!state.deletedSheets.some((d) => d.toLowerCase() === deletedName.toLowerCase())) {
      state.deletedSheets.push(deletedName);
      localStorage.setItem("weeklysync_deleted_sheets", JSON.stringify(state.deletedSheets));
    }
    delete state.sheets[deletedName];
    state.activeSheet = Object.keys(state.sheets)[0];
    state.collapsedNodes.clear();
    _defaultCollapsedSheets.delete(state.activeSheet);
    markUnsaved(true);
    renderWorkspace();
  });
  document.getElementById("delColumnBtn")?.addEventListener("click", () => {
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
  publishBtn.className = "btn btn-sm btn-success ws-btn-pill shadow-sm ms-auto";
  if (!document.getElementById("discardWorkspaceChangesBtn")) {
    const discardBtn = document.createElement("button");
    discardBtn.type = "button";
    discardBtn.id = "discardWorkspaceChangesBtn";
    discardBtn.className = "btn btn-sm ws-btn-pill ws-btn-soft-danger";
    discardBtn.disabled = !state.hasUnsavedChanges;
    discardBtn.title = "Discard unsaved edits and revert to last published cloud state";
    discardBtn.innerHTML = '<i class="bi bi-arrow-counterclockwise"></i> Discard';
    discardBtn.addEventListener("click", discardUnsavedWorkspaceChanges);
    publishBtn.insertAdjacentElement("beforebegin", discardBtn);
  }
}
async function discardUnsavedWorkspaceChanges() {
  if (!canCurrentUserEdit()) return;
  if (!confirm("Discard all unsaved edits and revert to the last published version?")) return;
  const btn = document.getElementById("discardWorkspaceChangesBtn");
  if (btn) {
    btn.disabled = true;
    btn.innerHTML = '<span class="spinner-border spinner-border-sm me-1"></span> Reverting...';
  }
  try {
    state.hasUnsavedChanges = false;
    state.collapsedNodes.clear();
    _defaultCollapsedSheets.clear();
    let restored = false;
    try {
      const fbState = await fetchPortalStateFromFirestore();
      if (fbState && fbState.sheets && Object.keys(fbState.sheets).length > 0) {
        applyRemoteWorkbook(fbState);
        restored = true;
      }
    } catch (e) {
      console.warn("Firestore revert fallback:", e);
    }
    if (!restored) {
      restored = await fetchLatestFromJavaBackend(true, 1);
    }
    if (!restored && state.lastPublishedSnapshot) {
      state.sheets = cloneData(state.lastPublishedSnapshot.sheets);
      state.milestoneTracker = cloneData(state.lastPublishedSnapshot.milestoneTracker);
      state.execBrief = state.lastPublishedSnapshot.execBrief;
      state.meeting = cloneData(state.lastPublishedSnapshot.meeting);
      saveMilestoneTrackerLocal();
      localStorage.setItem("weeklysync_exec_brief", state.execBrief);
      if (state.meeting) localStorage.setItem("weeklysync_meeting", JSON.stringify(state.meeting));
      else localStorage.removeItem("weeklysync_meeting");
      renderExecBrief();
      renderMeetingCard();
      if (!state.sheets[state.activeSheet]) {
        state.activeSheet = Object.keys(state.sheets)[0];
      }
      renderWorkspace();
    }
    markUnsaved(false);
  } finally {
    if (btn) {
      btn.innerHTML = '<i class="bi bi-arrow-counterclockwise"></i> Discard Changes';
      btn.disabled = !state.hasUnsavedChanges;
    }
  }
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
                <input type="text" id="manualColsInput" class="form-control" value="Task Name, Duration, Start, Finish, % Actual Complete, %Plan complete, Owner" required />
                <div class="form-text">Include <strong>Task Name</strong>, <strong>% Actual Complete</strong>, and <strong>%Plan complete</strong> to enable WBS tree &amp; variance tracking.</div>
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
      state.collapsedNodes.clear(); _defaultCollapsedSheets.delete(state.activeSheet);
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
      : ["Task Name", "Duration", "Start", "Finish", "% Actual Complete", "%Plan complete"];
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
      <div class="d-flex flex-wrap align-items-center justify-content-between gap-3">
        <div class="flex-grow-1" style="min-width: 240px;">
          <div class="d-flex align-items-center gap-2 mb-1">
            <span class="badge" style="background-color: #842580; color: #fff;">
              <i class="bi bi-camera-video-fill me-1"></i> Next Zoom Review
            </span>
            <span id="meetingDateDisplay" class="small text-muted fw-semibold"></span>
          </div>
          <div id="meetingTitleDisplay" class="fw-bold text-dark"></div>
          <div id="meetingAgendaDisplay" class="small text-muted text-truncate"></div>
        </div>
        <div class="d-flex flex-wrap align-items-center gap-2 ms-auto">
          <div id="meetingCountdownBoxes" class="d-inline-flex align-items-center gap-2 flex-shrink-0"></div>
          <div class="ws-hscroll-toolbar align-items-center mb-0 pb-0 flex-shrink-0">
            <a id="joinZoomBtn" href="#" target="_blank" rel="noopener noreferrer" class="btn btn-sm btn-cbe-primary ws-btn-pill disabled">
              <i class="bi bi-camera-video"></i> Join Zoom
            </a>
          </div>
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
                <input type="text" id="mtgTitleInput" class="form-control" placeholder="e.g. CBE R26 Weekly Review" required />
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
  document.getElementById("mtgTitleInput").value = state.meeting?.title || "CBE R26 Weekly Review";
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
  const mtgCard = document.getElementById("meetingCountdownCard");
  const schedBtn = document.getElementById("scheduleMeetingBtn");
  if (schedBtn) {
    schedBtn.classList.toggle("d-none", !editable);
    schedBtn.style.display = editable ? "" : "none";
  }
  if (!state.meeting) {
    if (mtgCard) {
      mtgCard.classList.toggle("d-none", !editable);
      mtgCard.style.display = editable ? "" : "none";
    }
    if (titleEl) titleEl.textContent = "No Upcoming Meeting Scheduled";
    if (dateEl) dateEl.textContent = "";
    if (agendaEl) agendaEl.textContent = "";
    if (boxesEl) boxesEl.innerHTML = `<span class="badge text-bg-light border text-muted px-3 py-2">No Active Countdown</span>`;
    if (joinBtn) {
      joinBtn.href = "#";
      joinBtn.classList.add("disabled");
      joinBtn.classList.toggle("d-none", !editable);
      joinBtn.style.display = editable ? "" : "none";
      joinBtn.innerHTML = '<i class="bi bi-camera-video"></i> No Meeting Scheduled';
    }
    if (copyBtn) {
      copyBtn.classList.add("d-none");
      copyBtn.style.display = "none";
    }
    syncZoomActionButtonsVisibility(editable);
    return;
  }
  if (mtgCard) {
    mtgCard.classList.remove("d-none");
    mtgCard.style.display = "";
  }
  if (titleEl) titleEl.textContent = state.meeting.title || "CBE R26 Weekly Review";
  if (agendaEl) agendaEl.textContent = state.meeting.agenda || "";
  if (dateEl && state.meeting.dateTime) {
    const dt = new Date(state.meeting.dateTime);
    dateEl.textContent = isNaN(dt) ? "" : dt.toLocaleString([], { dateStyle: "medium", timeStyle: "short" });
  }
  if (delBtn) {
    delBtn.classList.toggle("d-none", !editable);
    delBtn.style.display = editable ? "" : "none";
  }
  if (joinBtn) {
    joinBtn.style.display = "";
    if (state.meeting.zoomUrl) {
      joinBtn.href = state.meeting.zoomUrl;
      joinBtn.classList.remove("disabled", "d-none");
      joinBtn.innerHTML = '<i class="bi bi-camera-video-fill"></i> Join Zoom';
      if (copyBtn) {
        copyBtn.classList.toggle("d-none", !editable);
        copyBtn.style.display = editable ? "" : "none";
      }
    } else {
      joinBtn.href = "#";
      joinBtn.classList.add("disabled");
      joinBtn.classList.remove("d-none");
      joinBtn.innerHTML = '<i class="bi bi-camera-video"></i> Zoom Link Pending';
      if (copyBtn) {
        copyBtn.classList.add("d-none");
        copyBtn.style.display = "none";
      }
    }
  }
  syncZoomActionButtonsVisibility(editable);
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
    boxesEl.innerHTML = `<span class="badge text-bg-secondary px-3 py-2">Session Completed</span>`;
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
/* ==================== 7. VP / DIRECTOR / TEAM COMMENTS, REPLIES & REACTIONS BOARD ==================== */
async function persistCommentsToCloud() {
  localStorage.setItem("weeklysync_comments", JSON.stringify(state.comments));
  try {
    await publishPortalStateToCloud( state.user?.name || "Member");
  } catch (_) {}
  try {
    await syncWorkbookToJavaBackend();
  } catch (_) {}
}
function canDeleteCommentOrReply(authorName) {
  if (isDeveloperAdmin() || state.user?.role === "Manager") return true;
  const cur = String(state.user?.name || "").trim().toLowerCase();
  const aut = String(authorName || "").trim().toLowerCase();
  return Boolean(cur && aut && cur === aut);
}
function injectCommentsSection() {
  const homeSec = document.getElementById("homeSection");
  if (!homeSec || document.getElementById("stakeholderCommentsCard")) return;
  const card = document.createElement("div");
  card.id = "stakeholderCommentsCard";
  card.className = "card mt-3 shadow-sm";
  card.innerHTML = `
    <div class="card-header bg-white py-2 px-3 d-flex align-items-center justify-content-between">
      <div class="fw-bold cbe-purple-text">
        <i class="bi bi-chat-left-text-fill me-2"></i>Executive &amp; Team Comments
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
          <input type="text" id="commentTextInput" class="form-control form-control-sm" placeholder="Write comment, review note, or blocker update..." required />
        </div>
        <div class="col-3 col-md-2">
          <button type="submit" class="btn btn-sm btn-cbe-primary w-100 fw-semibold">
            <i class="bi bi-send-fill"></i> Post
          </button>
        </div>
      </form>
      <div id="commentsFeedList" class="vstack gap-2" style="max-height: 360px; overflow-y: auto;"></div>
    </div>
  `;
  homeSec.appendChild(card);
  document.getElementById("postCommentForm").addEventListener("submit", async (e) => {
    e.preventDefault();
    const authorName = state.user?.name || "Team Member";
    const authorRole = state.user?.role || "Team Member";
    const text = document.getElementById("commentTextInput").value.trim();
    const wbsRef = document.getElementById("commentWbsRefSelect").value;
    if (!text) return;
    const newComment = {
      id: Date.now().toString(),
      author: authorName,
      role: authorRole,
      wbsRef,
      text,
      createdAt: new Date().toISOString(),
      reactions: { "👍": [], "👏": [], "✅": [], "⚠️": [] },
      replies: []
    };
    state.comments.unshift(newComment);
    document.getElementById("commentTextInput").value = "";
    renderCommentsList();
    await persistCommentsToCloud();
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
    listEl.innerHTML = `<div class="text-muted small text-center py-3">No comments posted yet. Everyone can post notes, reply, and react above.</div>`;
    return;
  }
  const currentUserName = state.user?.name || "Member";
  const currentUserRole = state.user?.role || "Team Member";
  const reactionEmojis = ["👍", "👏", "✅", "⚠️"];
  listEl.innerHTML = "";
  state.comments.forEach((c, idx) => {
    if (!c.reactions || typeof c.reactions !== "object") c.reactions = {};
    if (!Array.isArray(c.replies)) c.replies = [];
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
    const canDelete = canDeleteCommentOrReply(c.author);
    const reactionsHtml = reactionEmojis
      .map((emoji) => {
        const users = Array.isArray(c.reactions[emoji]) ? c.reactions[emoji] : [];
        const reacted = users.includes(currentUserName);
        return `<button type="button" class="btn btn-sm py-0 px-2 ${reacted ? "btn-cbe-primary" : "btn-outline-secondary bg-white"}" style="font-size: 0.74rem;" data-react-idx="${idx}" data-emoji="${emoji}" title="${users.join(", ") || "React"}">${emoji} ${users.length}</button>`;
      })
      .join("");
    const repliesHtml = c.replies
      .map((rep, rIdx) => {
        const canDelReply = canDeleteCommentOrReply(rep.author);
        return `
          <div class="ps-3 py-1 mt-1 border-start border-2 border-secondary-subtle bg-white rounded-end px-2">
            <div class="d-flex align-items-center justify-content-between gap-1">
              <div class="d-flex align-items-center gap-1 flex-wrap">
                <strong class="small text-dark">${rep.author}</strong>
                <span class="badge text-bg-light border text-dark" style="font-size: 0.65rem;">${rep.role || "Member"}</span>
                <span class="text-muted" style="font-size: 0.68rem;">${new Date(rep.createdAt).toLocaleString([], { dateStyle: "short", timeStyle: "short" })}</span>
              </div>
              ${canDelReply ? `<button type="button" class="btn btn-link btn-sm text-danger p-0" data-del-reply-c="${idx}" data-del-reply-r="${rIdx}" title="Delete your reply"><i class="bi bi-trash"></i></button>` : ""}
            </div>
            <div class="small text-dark">${rep.text}</div>
          </div>
        `;
      })
      .join("");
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
              ? `<button type="button" class="btn btn-link btn-sm text-danger p-0" data-del-comment="${idx}" title="Delete comment"><i class="bi bi-trash"></i></button>`
              : ""
          }
        </div>
      </div>
      <div class="small text-dark mb-2">${c.text}</div>
      <div class="d-flex flex-wrap align-items-center gap-1 mb-1">
        ${reactionsHtml}
        <button type="button" class="btn btn-link btn-sm text-decoration-none py-0 px-2 fw-semibold" style="font-size: 0.75rem; color: #6f1d6c;" data-toggle-reply="${idx}">
          <i class="bi bi-reply-fill"></i> Reply (${c.replies.length})
        </button>
      </div>
      <div class="vstack gap-1">${repliesHtml}</div>
      <form class="d-flex gap-1 mt-2 d-none" data-reply-form="${idx}">
        <input type="text" class="form-control form-control-sm" placeholder="Write a reply..." required />
        <button type="submit" class="btn btn-sm btn-cbe-primary px-2">Reply</button>
      </form>
    `;
    item.querySelectorAll("[data-react-idx]").forEach((btn) => {
      btn.addEventListener("click", async () => {
        const emoji = btn.dataset.emoji;
        if (!Array.isArray(c.reactions[emoji])) c.reactions[emoji] = [];
        const pos = c.reactions[emoji].indexOf(currentUserName);
        if (pos === -1) c.reactions[emoji].push(currentUserName);
        else c.reactions[emoji].splice(pos, 1);
        renderCommentsList();
        await persistCommentsToCloud();
      });
    });
    item.querySelector("[data-toggle-reply]")?.addEventListener("click", () => {
      const form = item.querySelector(`[data-reply-form="${idx}"]`);
      if (form) {
        form.classList.toggle("d-none");
        if (!form.classList.contains("d-none")) form.querySelector("input")?.focus();
      }
    });
    item.querySelector(`[data-reply-form="${idx}"]`)?.addEventListener("submit", async (e) => {
      e.preventDefault();
      const inp = e.target.querySelector("input");
      const replyText = inp?.value.trim();
      if (!replyText) return;
      c.replies.push({
        id: Date.now().toString(),
        author: currentUserName,
        role: currentUserRole,
        text: replyText,
        createdAt: new Date().toISOString()
      });
      renderCommentsList();
      await persistCommentsToCloud();
    });
    item.querySelectorAll("[data-del-reply-r]").forEach((btn) => {
      btn.addEventListener("click", async () => {
        const rIdx = Number(btn.dataset.delReplyR);
        c.replies.splice(rIdx, 1);
        renderCommentsList();
        await persistCommentsToCloud();
      });
    });
    item.querySelector("[data-del-comment]")?.addEventListener("click", async () => {
      state.comments.splice(idx, 1);
      renderCommentsList();
      await persistCommentsToCloud();
    });
    listEl.appendChild(item);
  });
}
/* ==================== 8. AUTH, USER REGISTRY, WBS GRID & SYNC ==================== */
function renderExecBrief() {
  const briefEl = document.getElementById("execBriefText");
  if (!briefEl) return;
  const homeSec = document.getElementById("homeSection");
  const execCard = briefEl.closest(".card") || briefEl.closest(".alert") || briefEl.parentElement?.parentElement;
  const summaryCard = document.getElementById("milestoneTrackerCard");
  const mainExcelHdr = document.getElementById("mainExcelSectionHeader") || document.getElementById("kpiRow");
  if (homeSec && execCard && execCard.parentElement === homeSec) {
    if (summaryCard && summaryCard.parentElement === homeSec) {
      if (summaryCard.nextElementSibling !== execCard) {
        summaryCard.insertAdjacentElement("afterend", execCard);
      }
    } else if (mainExcelHdr && mainExcelHdr.parentElement === homeSec && mainExcelHdr.previousElementSibling !== execCard) {
      homeSec.insertBefore(execCard, mainExcelHdr);
    }
  }
  const text = String(state.execBrief || "").trim();
  const parent = briefEl.parentElement;
  if (parent) {
    parent.style.minWidth = "0";
    parent.style.overflow = "hidden";
    parent.style.flex = "1 1 auto";
  }
  briefEl.classList.remove("text-muted", "text-secondary", "text-truncate");
  briefEl.classList.add("ws-exec-marquee-viewport", "d-block", "fw-bold");
  briefEl.style.color = "#4a1047";
  briefEl.style.opacity = "1";
  briefEl.innerHTML = "";
  const track = document.createElement("span");
  track.className = "ws-exec-marquee-track fw-bold";
  const copy1 = document.createElement("span");
  copy1.className = "fw-bold";
  copy1.textContent = text;
  const copy2 = document.createElement("span");
  copy2.className = "fw-bold";
  copy2.setAttribute("aria-hidden", "true");
  copy2.textContent = text;
  const durationSec = Math.max(16, Math.min(48, Math.round(text.length * 0.15)));
  track.style.animationDuration = `${durationSec}s`;
  track.appendChild(copy1);
  track.appendChild(copy2);
  briefEl.appendChild(track);
}
function ensureInitialUsersPresent() {
  if (!Array.isArray(state.usersRegistry)) {
    state.usersRegistry = [...INITIAL_USERS];
  }
  INITIAL_USERS.forEach((initUser) => {
    const exists = state.usersRegistry.some(
      (u) => u.username.trim().toLowerCase() === initUser.username.trim().toLowerCase()
    );
    if (!exists) {
      state.usersRegistry.unshift({ ...initUser });
    }
  });
}
function findRegisteredUser(usernameInput) {
  ensureInitialUsersPresent();
  const clean = String(usernameInput || "").trim().toLowerCase();
  if (!clean) return null;
  const fromRegistry = state.usersRegistry.find(
    (u) => u.username.trim().toLowerCase() === clean
  );
  if (fromRegistry) return fromRegistry;
  return INITIAL_USERS.find((u) => u.username.trim().toLowerCase() === clean) || null;
}
function saveUsersRegistryLocal() {
  localStorage.setItem("weeklysync_users_registry", JSON.stringify(state.usersRegistry));
}
function upgradeAuthModalUI() {
  renderCustomLoginCardUI();
}
function injectHeaderRefreshButton() {
  const switchBtn = document.getElementById("switchUserBtn");
  const userBadge = document.getElementById("currentUserBadge");
  const rightCluster = switchBtn?.parentElement;
  if (!rightCluster || document.getElementById("userAccountMenuWrap")) return;
  // Hide legacy separate badge & switch button in favor of a single clean User Account Pill Dropdown
  if (userBadge) userBadge.classList.add("d-none");
  if (switchBtn) switchBtn.classList.add("d-none");
  const wrap = document.createElement("div");
  wrap.id = "userAccountMenuWrap";
  wrap.className = "dropdown d-inline-flex align-items-center";
  wrap.innerHTML = `
    <button type="button" id="userAccountDropdownBtn" class="btn btn-sm ws-user-pill-btn dropdown-toggle" data-bs-toggle="dropdown" aria-expanded="false" title="Account">
      <i class="bi bi-person-circle fs-6" style="color: #6f1d6c;"></i>
      <span id="userAccountPillLabel" class="d-none"></span>
    </button>
    <ul class="dropdown-menu dropdown-menu-end shadow-lg border rounded-3 py-1" style="min-width: 195px; font-size: 0.84rem; z-index: 1080 !important;">
      <li id="menuManageUsersItem" class="d-none">
        <button type="button" id="topNavManageUsersBtn" class="dropdown-item d-flex align-items-center gap-2 py-1 fw-semibold">
          <i class="bi bi-people-fill text-warning"></i> Manage Users
        </button>
      </li>
      <li>
        <button type="button" id="mobileQuickRefreshBtn" class="dropdown-item d-flex align-items-center gap-2 py-1">
          <i class="bi bi-arrow-clockwise" style="color: #6f1d6c;"></i> Refresh
        </button>
      </li>
      <li><hr class="dropdown-divider my-1"></li>
      <li>
        <button type="button" id="menuLogoutBtn" class="dropdown-item d-flex align-items-center gap-2 py-1 text-danger fw-semibold">
          <i class="bi bi-box-arrow-right"></i> Logout
        </button>
      </li>
    </ul>
  `;
  rightCluster.appendChild(wrap);
  document.getElementById("topNavManageUsersBtn")?.addEventListener("click", openUserManagementModal);
  document.getElementById("mobileQuickRefreshBtn")?.addEventListener("click", async () => {
    const refBtn = document.getElementById("mobileQuickRefreshBtn");
    forceUnblockPageOverlay();
    if (refBtn) {
      refBtn.disabled = true;
      refBtn.innerHTML = '<span class="spinner-border spinner-border-sm"></span> Refreshing...';
    }
    try {
      const fbState = await fetchPortalStateFromFirestore();
      if (fbState) applyRemoteWorkbook(fbState);
      await fetchLatestFromJavaBackend(true, 1);
    } finally {
      if (refBtn) {
        refBtn.disabled = false;
        refBtn.innerHTML = '<i class="bi bi-arrow-clockwise" style="color: #6f1d6c;"></i> Refresh';
      }
    }
  });
  document.getElementById("menuLogoutBtn")?.addEventListener("click", () => {
    document.getElementById("switchUserBtn")?.click();
  });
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
    document.getElementById("createUserForm").addEventListener("submit", async (e) => {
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
      document.getElementById("newUsernameInput").value = "";
      renderUsersRegistryTable();
      markUnsaved(true);
      try {
        await publishPortalStateToCloud( state.user?.name || "Sabona");
        await syncWorkbookToJavaBackend();
        markUnsaved(false);
      } catch (err) {
        alert("Saved locally, but cloud sync failed. Click 'Publish to Cloud' once the server wakes up.");
      }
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
          u.username.toLowerCase() !== "sabona"
            ? `<button type="button" class="btn btn-sm btn-outline-danger py-0 px-2" data-del-idx="${idx}" title="Remove User"><i class="bi bi-trash"></i></button>`
            : ""
        }
      </td>
    `;
    tr.querySelector("[data-reset-idx]")?.addEventListener("click", async () => {
      state.usersRegistry[idx].password = DEFAULT_TEMP_PASSWORD;
      state.usersRegistry[idx].mustChangePassword = true;
      saveUsersRegistryLocal();
      markUnsaved(true);
      renderUsersRegistryTable();
      try {
        await syncWorkbookToJavaBackend();
        markUnsaved(false);
      } catch (_) {}
    });
    tr.querySelector("[data-del-idx]")?.addEventListener("click", async () => {
      if (confirm(`Remove access for ${u.username}?`)) {
        state.usersRegistry.splice(idx, 1);
        saveUsersRegistryLocal();
        markUnsaved(true);
        renderUsersRegistryTable();
        try {
          await syncWorkbookToJavaBackend();
          markUnsaved(false);
        } catch (_) {}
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
  toolbarContainer.classList.remove("flex-wrap");
  toolbarContainer.classList.add("ws-hscroll-toolbar", "align-items-center");
  const searchGroup = searchInput.closest(".input-group");
  if (searchGroup) {
    searchGroup.style.minWidth = "175px";
    searchGroup.style.maxWidth = "230px";
  }
  const exportExcelBtn = document.getElementById("exportExcelBtn");
  if (exportExcelBtn) {
    exportExcelBtn.classList.add("d-none");
    exportExcelBtn.style.setProperty("display", "none", "important");
  }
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
  toolbarContainer.prepend(group);
}
function showPasswordWarningBanner() {
  document.getElementById("passwordChangeBanner")?.remove();
  if (!state.user) return;
  const account = findRegisteredUser(state.user.name);
  const accountBtn = document.getElementById("userAccountDropdownBtn");
  // Add/remove a compact Change Password option inside the top-right Account dropdown
  let menuChangePwdLi = document.getElementById("menuChangePwdItem");
  const accountMenuUl = document.querySelector("#userAccountMenuWrap ul");
  if (accountMenuUl && !menuChangePwdLi) {
    menuChangePwdLi = document.createElement("li");
    menuChangePwdLi.id = "menuChangePwdItem";
    menuChangePwdLi.innerHTML = `
      <button type="button" id="menuChangePwdBtn" class="dropdown-item d-flex align-items-center gap-2 py-1 fw-semibold">
        <i class="bi bi-key-fill text-warning"></i> Change Password
      </button>
    `;
    accountMenuUl.insertBefore(menuChangePwdLi, accountMenuUl.firstChild);
  }
  if (!account || !account.mustChangePassword) {
    accountBtn?.querySelector(".ws-pwd-warn-dot")?.remove();
    return;
  }
  // Show a small gold/red dot on the Account icon while default password is active
  if (accountBtn && !accountBtn.querySelector(".ws-pwd-warn-dot")) {
    const dot = document.createElement("span");
    dot.className = "ws-pwd-warn-dot rounded-circle bg-warning border border-dark";
    dot.style.cssText = "width: 8px; height: 8px; display: inline-block;";
    dot.title = "Default password active — click Change Password";
    accountBtn.appendChild(dot);
  }
  let modal = document.getElementById("defaultPasswordPopupModal");
  if (!modal) {
    modal = document.createElement("div");
    modal.id = "defaultPasswordPopupModal";
    modal.className = "modal fade";
    modal.tabIndex = -1;
    modal.innerHTML = `
      <div class="modal-dialog modal-dialog-centered" style="max-width: 400px;">
        <div class="modal-content border-0 shadow-lg rounded-4 overflow-hidden">
          <div class="modal-header py-2 px-3 text-white" style="background: linear-gradient(125deg, #6f1d6c 0%, #4a1047 100%); border-bottom: 3px solid #c99a1e;">
            <h6 class="modal-title fw-bold mb-0">
              <i class="bi bi-shield-exclamation me-2" style="color: #f2c94c;"></i>Security Reminder
            </h6>
            <button type="button" class="btn-close btn-close-white" data-bs-dismiss="modal" aria-label="Close"></button>
          </div>
          <div class="modal-body p-3">
            <p class="small text-dark mb-3">
              You are signed in with the default password (<code>${DEFAULT_TEMP_PASSWORD}</code>). Set a personal password now to keep your account secure.
            </p>
            <form id="popupChangePwdForm" class="vstack gap-2">
              <input type="password" id="popupNewPwdInput" class="form-control form-control-sm" placeholder="Enter new password (min 4 characters)" minlength="4" required />
              <div class="d-flex gap-2 mt-1">
                <button type="submit" class="btn btn-sm btn-warning fw-semibold text-dark flex-grow-1">
                  <i class="bi bi-key-fill me-1"></i>Update Password
                </button>
                <button type="button" class="btn btn-sm btn-outline-secondary" data-bs-dismiss="modal">
                  Later
                </button>
              </div>
            </form>
          </div>
        </div>
      </div>
    `;
    document.body.appendChild(modal);
    document.getElementById("popupChangePwdForm")?.addEventListener("submit", async (e) => {
      e.preventDefault();
      const curAcc = findRegisteredUser(state.user?.name);
      if (!curAcc) return;
      const newPass = (document.getElementById("popupNewPwdInput")?.value || "").trim();
      if (newPass.length < 4) {
        alert("Password must be at least 4 characters.");
        return;
      }
      if (newPass === DEFAULT_TEMP_PASSWORD) {
        alert("New password must be different from the default password.");
        return;
      }
      curAcc.password = newPass;
      curAcc.mustChangePassword = false;
      curAcc.passwordUpdatedAt = Date.now();
      saveUsersRegistryLocal();
      accountBtn?.querySelector(".ws-pwd-warn-dot")?.remove();
      document.getElementById("popupNewPwdInput").value = "";
      bootstrap.Modal.getInstance(modal)?.hide();
      try {
        await publishPortalStateToCloud( curAcc.username);
      } catch (_) {}
      try {
        await syncWorkbookToJavaBackend();
      } catch (_) {}
      alert("Your password has been updated and synced to cloud.");
    });
  }
  document.getElementById("menuChangePwdBtn")?.addEventListener("click", () => {
    bootstrap.Modal.getOrCreateInstance(modal).show();
  });
  // Show popup once per login session so it stays clean and unobtrusive
  const warnSessionKey = `weeklysync_pwd_popup_shown_${account.username}`;
  if (!sessionStorage.getItem(warnSessionKey) && window.bootstrap) {
    sessionStorage.setItem(warnSessionKey, "1");
    setTimeout(() => {
      bootstrap.Modal.getOrCreateInstance(modal).show();
    }, 350);
  }
}
function normalizeSheetsMap(rawSheets) {
  const normalized = {};
  for (const [sheetName, sheetVal] of Object.entries(rawSheets || {})) {
    const rows = Array.isArray(sheetVal) ? sheetVal : (sheetVal?.rows || []);
    if (sheetName === USERS_SHEET_KEY) {
      if (rows.length > 0) {
        const merged = [...rows];
        state.usersRegistry.forEach((localU) => {
          if (!merged.some((r) => r.username.trim().toLowerCase() === localU.username.trim().toLowerCase())) {
            merged.push(localU);
          }
        });
        state.usersRegistry = merged;
        saveUsersRegistryLocal();
      }
      continue;
    }
    if (sheetName === META_SHEET_KEY || sheetName === "__WEEKLYSYNC_META__") {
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
        if (Array.isArray(rows[0].deletedSheets) && rows[0].deletedSheets.length > 0) {
          state.deletedSheets = Array.from(new Set([...(state.deletedSheets || []), ...rows[0].deletedSheets]));
          localStorage.setItem("weeklysync_deleted_sheets", JSON.stringify(state.deletedSheets));
        }
        if (Array.isArray(rows[0].slideScopesList) && rows[0].slideScopesList.length > 0) {
          savePublishedSlideScopesList(rows[0].slideScopesList);
          if (!state.hasUnpublishedSlideDraft) {
            saveDraftSlideScopesList(rows[0].slideScopesList);
          }
        }
        if (rows[0].sevenScopeStatuses && typeof rows[0].sevenScopeStatuses === "object") {
          savePublishedScopeStatusesMap(rows[0].sevenScopeStatuses);
          if (!state.hasUnpublishedSlideDraft) {
            saveDraftScopeStatusesMap(rows[0].sevenScopeStatuses);
          }
        }
        if (rows[0].milestoneTracker) {
          state.milestoneTracker = rows[0].milestoneTracker;
          saveMilestoneTrackerLocal();
          renderMilestoneTracker();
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
      if (rows.length > 0 || state.comments.length === 0) {
        state.comments = rows;
        localStorage.setItem("weeklysync_comments", JSON.stringify(state.comments));
        renderCommentsList();
      }
      continue;
    }
    if (sheetName === PROJECT_SLIDES_KEY) {
      if (rows.length > 0) {
        state.publishedProjectSlides = rows.map((sl) => ({ ...sl, scopeName: normalizeToAllowedScope(sl.scopeName) }));
        localStorage.setItem("weeklysync_published_slides", JSON.stringify(state.publishedProjectSlides));
        if (!state.hasUnpublishedSlideDraft) {
          state.draftProjectSlides = cloneData(rows);
          localStorage.setItem("weeklysync_draft_slides", JSON.stringify(state.draftProjectSlides));
        }
        renderProjectSlideDeck();
      }
      continue;
    }
    const isDeleted = Array.isArray(state.deletedSheets) &&
      state.deletedSheets.some((d) => String(d || "").trim().toLowerCase() === String(sheetName || "").trim().toLowerCase());
    if (isDeleted) {
      continue;
    }
    normalized[sheetName] = (rows || []).map((r) => {
      if (!r || typeof r !== "object") return r;
      const cleanRow = {};
      Object.keys(r).forEach((k) => {
        if (!String(k).startsWith("_")) cleanRow[k] = r[k];
      });
      return cleanRow;
    });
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
  if (Array.isArray(remotePayload.usersRegistry) && remotePayload.usersRegistry.length > 0) {
    const merged = remotePayload.usersRegistry.map((remU) => {
      const localU = state.usersRegistry.find(
        (l) => l.username.trim().toLowerCase() === String(remU.username || "").trim().toLowerCase()
      );
      if (localU && (localU.passwordUpdatedAt || 0) > (remU.passwordUpdatedAt || 0)) {
        return { ...remU, password: localU.password, mustChangePassword: localU.mustChangePassword, passwordUpdatedAt: localU.passwordUpdatedAt };
      }
      if (remU.password && remU.password !== DEFAULT_TEMP_PASSWORD) {
        return { ...remU, mustChangePassword: false };
      }
      return { ...remU };
    });
    state.usersRegistry.forEach((localU) => {
      if (!merged.some((r) => String(r.username || "").trim().toLowerCase() === localU.username.trim().toLowerCase())) {
        merged.push(localU);
      }
    });
    state.usersRegistry = merged;
    saveUsersRegistryLocal();
  }
  if (remotePayload.execBrief) {
    state.execBrief = remotePayload.execBrief;
    localStorage.setItem("weeklysync_exec_brief", state.execBrief);
    renderExecBrief();
  }
  if ("meeting" in remotePayload) {
    state.meeting = remotePayload.meeting;
    if (state.meeting) {
      localStorage.setItem("weeklysync_meeting", JSON.stringify(state.meeting));
    } else {
      localStorage.removeItem("weeklysync_meeting");
    }
    renderMeetingCard();
  }
  if (Array.isArray(remotePayload.comments) && (remotePayload.comments.length > 0 || state.comments.length === 0)) {
    state.comments = remotePayload.comments;
    localStorage.setItem("weeklysync_comments", JSON.stringify(state.comments));
    renderCommentsList();
  }
  if (remotePayload.milestoneTracker && Array.isArray(remotePayload.milestoneTracker.scopes)) {
    state.milestoneTracker = remotePayload.milestoneTracker;
    saveMilestoneTrackerLocal();
    renderMilestoneTracker();
  }
  if (Array.isArray(remotePayload.publishedProjectSlides) && remotePayload.publishedProjectSlides.length > 0) {
    state.publishedProjectSlides = remotePayload.publishedProjectSlides.map((sl) => ({ ...sl, scopeName: normalizeToAllowedScope(sl.scopeName) }));
    localStorage.setItem("weeklysync_published_slides", JSON.stringify(state.publishedProjectSlides));
    if (remotePayload.slidesApprovalMeta) {
      state.slidesApprovalMeta = remotePayload.slidesApprovalMeta;
      localStorage.setItem("weeklysync_slides_approval", JSON.stringify(state.slidesApprovalMeta));
    }
    if (!state.hasUnpublishedSlideDraft) {
      state.draftProjectSlides = cloneData(remotePayload.publishedProjectSlides);
      localStorage.setItem("weeklysync_draft_slides", JSON.stringify(state.draftProjectSlides));
    }
    renderProjectSlideDeck();
  }
  if (Array.isArray(remotePayload.deletedSheets) && remotePayload.deletedSheets.length > 0) {
    const mergedDeleted = Array.from(new Set([
      ...(Array.isArray(state.deletedSheets) ? state.deletedSheets : []),
      ...remotePayload.deletedSheets
    ]));
    state.deletedSheets = mergedDeleted;
    localStorage.setItem("weeklysync_deleted_sheets", JSON.stringify(state.deletedSheets));
  }
  const normalized = normalizeSheetsMap(remotePayload.sheets);
  if (Array.isArray(state.deletedSheets) && state.deletedSheets.length > 0) {
    state.deletedSheets.forEach((dName) => {
      const matchKey = Object.keys(normalized).find(
        (k) => String(k || "").trim().toLowerCase() === String(dName || "").trim().toLowerCase()
      );
      if (matchKey) delete normalized[matchKey];
    });
  }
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
async function fetchLatestFromJavaBackend(bustCache = false, retries = 2) {
  for (let attempt = 0; attempt <= retries; attempt++) {
    try {
      setSyncStatus(attempt > 0 ? "Waking Cloud Server..." : "Syncing...", "text-bg-warning");
      const url = bustCache ? `${JAVA_API_BASE}/latest?t=${Date.now()}` : `${JAVA_API_BASE}/latest`;
      const controller = new AbortController();
      const timeoutId = setTimeout(() => controller.abort(), 25000);
      const res = await fetch(url, { cache: "no-store", signal: controller.signal });
      clearTimeout(timeoutId);
      if (res.status === 200) {
        const data = await res.json();
        if (data) {
          if (Array.isArray(data.usersRegistry) && data.usersRegistry.length > 0) {
            const merged = data.usersRegistry.map((remU) => {
              const localU = state.usersRegistry.find(
                (l) => String(l.username || "").trim().toLowerCase() === String(remU.username || "").trim().toLowerCase()
              );
              if (localU && (localU.passwordUpdatedAt || 0) > (remU.passwordUpdatedAt || 0)) {
                return { ...remU, password: localU.password, mustChangePassword: localU.mustChangePassword, passwordUpdatedAt: localU.passwordUpdatedAt };
              }
              return { ...remU };
            });
            state.usersRegistry.forEach((localU) => {
              if (!merged.some((r) => String(r.username || "").trim().toLowerCase() === localU.username.trim().toLowerCase())) {
                merged.push(localU);
              }
            });
            state.usersRegistry = merged;
            saveUsersRegistryLocal();
          }
          if ((data.sheets && Object.keys(data.sheets).length > 0) || data.milestoneTracker) {
            applyRemoteWorkbook(data);
          }
        }
        setSyncStatus("Synced", "text-bg-success");
        return true;
      }
    } catch (err) {
      console.warn(`Java backend attempt ${attempt + 1} waking up...`, err);
      if (attempt < retries) {
        await new Promise((r) => setTimeout(r, 4000));
      }
    }
  }
  setSyncStatus("Offline", "text-bg-secondary");
  return false;
}
async function syncWorkbookToJavaBackend(file = null) {
  const headers = {
    "X-User-Role": state.user?.role || "Developer",
    "X-User-Name": state.user?.name || "Sabona"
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
        milestoneTracker: state.milestoneTracker,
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
      updatedBy: state.user?.name || "Sabona",
      updatedAt: new Date().toISOString(),
      usersRegistry: state.usersRegistry,
      deletedSheets: state.deletedSheets || [],
      sheets: wrappedSheets
    })
  });
  if (!res.ok) throw new Error(`Backend publish failed: ${res.status}`);
  const data = await res.json();
  return { ...data, sheets: normalizeSheetsMap(data.sheets) };
}
async function publishPortalStateToCloud(publisherName) {
  const safeLogo =
    state.cbeLogoDataUrl &&
    state.cbeLogoDataUrl.startsWith("data:image") &&
    state.cbeLogoDataUrl.length < 100000
      ? state.cbeLogoDataUrl
      : "";
  const sheetsWithMeta = {
    ...(state.sheets || {}),
    [META_SHEET_KEY]: [
      {
        execBrief: state.execBrief,
        meeting: state.meeting,
        slidesApprovalMeta: state.slidesApprovalMeta,
        milestoneTracker: state.milestoneTracker,
        slideScopesList: getPublishedSlideScopesList(),
        sevenScopeStatuses: getPublishedScopeStatusesMap(),
        deletedSheets: state.deletedSheets || [],
        cbeLogoDataUrl: safeLogo
      }
    ]
  };
  return await publishWorkbookToFirestore(
    {
      ...state,
      sheets: sheetsWithMeta
    },
    publisherName
  );
}
function canCurrentUserEdit() {
  let role = "";
  if (_stateInitialized && state && state.user) {
    role = state.user.role || "";
  } else {
    try {
      const savedSession = JSON.parse(localStorage.getItem("weeklysync_session") || "null");
      role = savedSession?.role || "";
    } catch (_) {}
  }
  return role === "Developer" || role === "Manager";
}
function isDeveloperAdmin() {
  return state.user?.role === "Developer";
}
function syncZoomActionButtonsVisibility(editable) {
  const canEdit = typeof editable === "boolean" ? editable : canCurrentUserEdit();
  const joinBtn = document.getElementById("joinZoomBtn");
  const toolbar = joinBtn?.parentElement;
  if (!toolbar) return;
  if (!canEdit) {
    ["copyZoomBtn", "scheduleMeetingBtn", "deleteMeetingBtn"].forEach((id) => {
      document.getElementById(id)?.remove();
    });
    return;
  }
  let copyBtn = document.getElementById("copyZoomBtn");
  if (!copyBtn) {
    copyBtn = document.createElement("button");
    copyBtn.id = "copyZoomBtn";
    copyBtn.type = "button";
    copyBtn.className = "btn btn-sm ws-btn-pill ws-btn-soft-cbe";
    copyBtn.title = "Copy Zoom Link";
    copyBtn.innerHTML = '<i class="bi bi-clipboard"></i>';
    copyBtn.addEventListener("click", () => {
      if (state.meeting?.zoomUrl) {
        navigator.clipboard?.writeText(state.meeting.zoomUrl);
        alert("Zoom meeting link copied to clipboard.");
      }
    });
    toolbar.appendChild(copyBtn);
  }
  const showCopy = Boolean(state.meeting?.zoomUrl);
  copyBtn.classList.toggle("d-none", !showCopy);
  let schedBtn = document.getElementById("scheduleMeetingBtn");
  if (!schedBtn) {
    schedBtn = document.createElement("button");
    schedBtn.id = "scheduleMeetingBtn";
    schedBtn.type = "button";
    schedBtn.className = "btn btn-sm ws-btn-pill ws-btn-soft-cbe";
    schedBtn.title = "Schedule or Edit Zoom Meeting";
    schedBtn.innerHTML = '<i class="bi bi-calendar-plus"></i> Schedule';
    schedBtn.addEventListener("click", openScheduleMeetingModal);
    toolbar.appendChild(schedBtn);
  }
  schedBtn.classList.remove("d-none");
  let delBtn = document.getElementById("deleteMeetingBtn");
  if (!delBtn) {
    delBtn = document.createElement("button");
    delBtn.id = "deleteMeetingBtn";
    delBtn.type = "button";
    delBtn.className = "btn btn-sm ws-btn-pill ws-btn-soft-danger";
    delBtn.title = "Cancel / Delete Scheduled Meeting";
    delBtn.innerHTML = '<i class="bi bi-calendar-x"></i>';
    delBtn.addEventListener("click", cancelScheduledMeeting);
    toolbar.appendChild(delBtn);
  }
  const showDel = Boolean(state.meeting);
  delBtn.classList.toggle("d-none", !showDel);
}
function applySessionUI() {
  if (authModalInstance) authModalInstance.hide();
  const _authEl = document.getElementById("authModal");
  if (_authEl) {
    _authEl.classList.remove("show");
    _authEl.style.removeProperty("display");
    _authEl.style.removeProperty("opacity");
    _authEl.style.removeProperty("visibility");
    _authEl.style.removeProperty("background-color");
  }
  forceUnblockPageOverlay();
  enforceStrictLoginGate();
  const userBadge = document.getElementById("currentUserBadge");
  if (userBadge) userBadge.textContent = `${state.user.name} (${state.user.role})`;
  const pillLabel = document.getElementById("userAccountPillLabel");
  const accountBtn = document.getElementById("userAccountDropdownBtn");
  const fullIdentity = `${state.user.name} (${state.user.role})`;
  if (pillLabel) pillLabel.textContent = "";
  if (accountBtn) {
    accountBtn.setAttribute("title", fullIdentity);
    accountBtn.setAttribute("aria-label", fullIdentity);
  }
  const editable = canCurrentUserEdit();
  const adminBarEl = document.getElementById("adminToolbar");
  if (adminBarEl) {
    adminBarEl.classList.toggle("d-none", !editable);
    adminBarEl.style.display = editable ? "" : "none";
  }
  document.getElementById("editBriefBtn")?.classList.toggle("d-none", !editable);
  syncZoomActionButtonsVisibility(editable);
  document.getElementById("menuManageUsersItem")?.classList.toggle("d-none", !editable);
  document.getElementById("topNavManageUsersBtn")?.classList.toggle("d-none", !editable);
  document.getElementById("discardWorkspaceChangesBtn")?.classList.toggle("d-none", !editable);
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
    roleHint.textContent = "";
    roleHint.classList.add("d-none");
  }
  renderMeetingCard();
  updateRolePowerPointButtons();
  showPasswordWarningBanner();
  renderProjectSlideDeck();
  renderWorkspace();
}
function capturePublishedSnapshot() {
  state.lastPublishedSnapshot = {
    sheets: cloneData(state.sheets),
    milestoneTracker: cloneData(state.milestoneTracker),
    execBrief: state.execBrief,
    meeting: cloneData(state.meeting)
  };
}
function markUnsaved(flag) {
  state.hasUnsavedChanges = flag;
  const discardBtn = document.getElementById("discardWorkspaceChangesBtn");
  if (discardBtn) {
    discardBtn.disabled = !flag;
  }
  if (flag) {
    setSyncStatus("Unsaved changes", "text-bg-warning");
  } else {
    capturePublishedSnapshot();
    setSyncStatus("Synced", "text-bg-success");
  }
}
function renderWorkspace() {
  syncZoomActionButtonsVisibility(canCurrentUserEdit());
  const adminBarCheck = document.getElementById("adminToolbar");
  if (adminBarCheck) {
    const canEdit = canCurrentUserEdit();
    adminBarCheck.classList.toggle("d-none", !canEdit);
    adminBarCheck.style.display = canEdit ? "" : "none";
  }
  const homeSec = document.getElementById("homeSection");
  const kpiRow = document.getElementById("kpiRow");
  if (homeSec && kpiRow && !document.getElementById("mainExcelSectionHeader")) {
    const hdr = document.createElement("div");
    hdr.id = "mainExcelSectionHeader";
    hdr.className = "card ws-pc-phone-card mb-3 bg-white";
    hdr.innerHTML = `
      <div class="card-header ws-pc-phone-header text-white py-2 px-3 d-flex flex-wrap align-items-center justify-content-between gap-2">
        <div class="fw-bold text-uppercase" style="letter-spacing: 0.03em;">
          <i class="bi bi-file-earmark-spreadsheet-fill me-2" style="color: #f2c94c;"></i>
          MAIN EXCEL REPORT
        </div>
        <div class="d-flex flex-wrap align-items-center gap-2">
          <span id="overallActivityDaysBadge" class="badge bg-light text-dark fw-bold d-none">Overall Act Days: 0</span>
          <button type="button" id="mainHeaderExportExcelBtn" class="btn btn-sm btn-warning rounded-pill px-3 fw-semibold text-dark shadow-sm" title="Export Excel Workbook">
            <i class="bi bi-file-earmark-spreadsheet"></i> Export
          </button>
        </div>
      </div>
    `;
    homeSec.insertBefore(hdr, kpiRow);
  }
  const mainHdrExportBtn = document.getElementById("mainHeaderExportExcelBtn");
  if (mainHdrExportBtn && !mainHdrExportBtn.dataset.bound) {
    mainHdrExportBtn.dataset.bound = "1";
    mainHdrExportBtn.addEventListener("click", exportExactCbsWorkbookWithDropdowns);
  }
  const actDaysBadge = document.getElementById("overallActivityDaysBadge");
  if (actDaysBadge) {
    actDaysBadge.classList.toggle("d-none", !canCurrentUserEdit());
    actDaysBadge.textContent = `Overall Act Days: ${state.overallProjectActivityDays || 0}`;
  }
  const activeWbCol = document.getElementById("kpiSheets")?.closest(".col-6, .col-md-3, .col-md-4, .col-md-6");
  if (activeWbCol) activeWbCol.classList.add("d-none");
  const totalMilestonesCol = document.getElementById("kpiRows")?.closest(".col-6, .col-md-3, .col-md-4, .col-md-6");
  if (totalMilestonesCol) totalMilestonesCol.classList.add("d-none");
  kpiRow?.querySelectorAll(":scope > div:not(.d-none)").forEach((col) => {
    col.classList.remove("col-md-3", "col-md-4");
    col.classList.add("col-md-6");
  });
  const prevWinX = window.scrollX;
  const prevWinY = window.scrollY;
  const gridContainer = document.getElementById("gridBody")?.closest(".table-responsive");
  const prevGridTop = gridContainer ? gridContainer.scrollTop : 0;
  const prevGridLeft = gridContainer ? gridContainer.scrollLeft : 0;
  renderSheetTabs();
  renderActiveTable();
  updateKpiCards();
  populateCommentWbsDropdown();
  renderMilestoneTracker();
  renderDashboardStatusCharts();
  requestAnimationFrame(() => {
    if (gridContainer) {
      gridContainer.scrollTop = prevGridTop;
      gridContainer.scrollLeft = prevGridLeft;
    }
    window.scrollTo({ left: prevWinX, top: prevWinY, behavior: "instant" });
  });
}
function renderSheetTabs() {
  const sheetTabsList = document.getElementById("sheetTabsList");
  if (!sheetTabsList) return;
  const sheetNames = Object.keys(state.sheets);
  if (sheetNames.length === 0) {
    sheetTabsList.innerHTML = "";
    return;
  }
  if (!state.sheets[state.activeSheet]) {
    state.activeSheet = sheetNames[0];
  }
  const activeIdx = Math.max(0, sheetNames.indexOf(state.activeSheet));
  const totalSheets = sheetNames.length;
  sheetTabsList.className = "nav nav-pills align-items-center flex-nowrap mb-0";
  sheetTabsList.innerHTML = `
    <li class="nav-item">
      <div class="ws-slide-tabs-rail d-inline-flex flex-nowrap align-items-center">
        <div class="ws-active-slide-pill d-inline-flex align-items-center gap-2">
          <i class="bi bi-file-earmark-spreadsheet-fill" style="color: #f2c94c; flex-shrink: 0;"></i>
          <select id="sheetJumpSelect" class="ws-slide-jump-select" title="Switch active Excel sheet"></select>
        </div>
        <div class="d-inline-flex align-items-center gap-1 bg-white border rounded-pill px-2 py-1">
          <button type="button" id="prevSheetTabBtn" class="btn btn-sm btn-link text-dark p-0 px-1" title="Previous sheet" ${totalSheets <= 1 ? "disabled" : ""}>
            <i class="bi bi-chevron-left"></i>
          </button>
          <span id="sheetCounterBadge" class="small fw-semibold px-1 text-nowrap" style="color: #4a1047;">${activeIdx + 1} / ${totalSheets}</span>
          <button type="button" id="nextSheetTabBtn" class="btn btn-sm btn-link text-dark p-0 px-1" title="Next sheet" ${totalSheets <= 1 ? "disabled" : ""}>
            <i class="bi bi-chevron-right"></i>
          </button>
        </div>
      </div>
    </li>
  `;
  const jumpSelect = document.getElementById("sheetJumpSelect");
  if (jumpSelect) {
    sheetNames.forEach((name, idx) => {
      const opt = document.createElement("option");
      opt.value = name;
      opt.textContent = `${idx + 1}. ${name}`;
      if (name === state.activeSheet) opt.selected = true;
      jumpSelect.appendChild(opt);
    });
    jumpSelect.addEventListener("change", (e) => {
      state.activeSheet = e.target.value;
      state.collapsedNodes.clear();
      _defaultCollapsedSheets.delete(state.activeSheet);
      renderWorkspace();
    });
  }
  document.getElementById("prevSheetTabBtn")?.addEventListener("click", () => {
    if (totalSheets <= 1) return;
    const prevIdx = (activeIdx - 1 + totalSheets) % totalSheets;
    state.activeSheet = sheetNames[prevIdx];
    state.collapsedNodes.clear();
    _defaultCollapsedSheets.delete(state.activeSheet);
    renderWorkspace();
  });
  document.getElementById("nextSheetTabBtn")?.addEventListener("click", () => {
    if (totalSheets <= 1) return;
    const nextIdx = (activeIdx + 1) % totalSheets;
    state.activeSheet = sheetNames[nextIdx];
    state.collapsedNodes.clear();
    _defaultCollapsedSheets.delete(state.activeSheet);
    renderWorkspace();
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
function toLocalIsoDate(dt) {
  if (!dt || isNaN(dt)) return "";
  const y = dt.getFullYear();
  const m = String(dt.getMonth() + 1).padStart(2, "0");
  const d = String(dt.getDate()).padStart(2, "0");
  return `${y}-${m}-${d}`;
}
function parseMainExcelDate(val) {
  if (!val) return null;
  if (val instanceof Date && !isNaN(val)) return new Date(val.getFullYear(), val.getMonth(), val.getDate());
  const s = String(val).trim();
  if (!s) return null;
  const iso = parseMsProjectDateToIso(s);
  if (iso && /^\d{4}-\d{2}-\d{2}$/.test(iso)) {
    const [y, m, d] = iso.split("-").map(Number);
    return new Date(y, m - 1, d);
  }
  const dt = new Date(s);
  if (!isNaN(dt)) return new Date(dt.getFullYear(), dt.getMonth(), dt.getDate());
  return null;
}
function countMainExcelWorkDays(startDt, endDt) {
  if (!startDt || !endDt || isNaN(startDt) || isNaN(endDt) || endDt < startDt) return 0;
  let count = 0;
  const cur = new Date(startDt.getFullYear(), startDt.getMonth(), startDt.getDate());
  const last = new Date(endDt.getFullYear(), endDt.getMonth(), endDt.getDate());
  while (cur <= last) {
    const day = cur.getDay();
    if (day >= 1 && day <= 5) count++;
    cur.setDate(cur.getDate() + 1);
  }
  return count;
}
function calcMainExcelPlannedPct(startVal, finishVal, todayDate = new Date()) {
  const sDt = parseMainExcelDate(startVal);
  const fDt = parseMainExcelDate(finishVal);
  if (!sDt || !fDt || fDt < sDt) return null;
  const totalDays = Math.max(1, countMainExcelWorkDays(sDt, fDt));
  const tDt = new Date(todayDate.getFullYear(), todayDate.getMonth(), todayDate.getDate());
  if (tDt < sDt) return 0;
  const effFinishDt = fDt <= tDt ? fDt : tDt;
  if (!effFinishDt || effFinishDt < sDt) return 0;
  const elapsedDays = countMainExcelWorkDays(sDt, effFinishDt);
  return Number(((elapsedDays / totalDays) * 100).toFixed(2));
}
function distributePlannedToLeafSubActivities(parentNode, allNodes, targetPlanPct) {
  if (!parentNode || !parentNode.hasChildren || !Array.isArray(allNodes)) return false;
  const rows = state.sheets[state.activeSheet] || [];
  const cols = rows.length > 0 ? Object.keys(rows[0]).filter((k) => !String(k).startsWith("_")) : [];
  const durCol = cols.find((k) => /duration/i.test(k));
  const planCol = parentNode.planCol || cols.find((k) => /%\s*plan/i.test(k));
  const directChildren = allNodes.filter((c) => c.parentIndex === parentNode.index);
  const descendants = [];
  const queue = [...directChildren];
  while (queue.length > 0) {
    const curr = queue.shift();
    descendants.push(curr);
    allNodes.filter((c) => c.parentIndex === curr.index).forEach((gc) => queue.push(gc));
  }
  const leafDescendants = descendants.filter((d) => !d.hasChildren);
  if (leafDescendants.length === 0) return false;
  const parsedTarget = parseFloat(String(targetPlanPct ?? "").replace(/[^0-9.-]/g, ""));
  const targetPct = !isNaN(parsedTarget) ? Math.max(0, parsedTarget) : 0;
  const programTotalDays = Number(state.milestoneTracker?.totalProjectDays) || MILESTONE_TOTAL_PROJECT_DAYS;
  const totalPlanDaysNeeded = (targetPct / 100) * programTotalDays;
  const durations = leafDescendants.map((leaf) => {
    const dVal = durCol ? parseFloat(String(leaf.row[durCol] || "").replace(/[^0-9.]/g, "")) : NaN;
    return !isNaN(dVal) && dVal > 0 ? dVal : 1;
  });
  const totalDurSum = durations.reduce((acc, d) => acc + d, 0) || leafDescendants.length;
  let runningPlanDays = 0;
  leafDescendants.forEach((leaf, idx) => {
    const leafDur = durations[idx];
    let leafPlanDays;
    if (idx === leafDescendants.length - 1) {
      leafPlanDays = Math.max(0, totalPlanDaysNeeded - runningPlanDays);
    } else {
      leafPlanDays = totalPlanDaysNeeded * (leafDur / totalDurSum);
      runningPlanDays += leafPlanDays;
    }
    const leafPct = leafDur > 0 ? Number(Math.min(100, Math.max(0, (leafPlanDays / leafDur) * 100)).toFixed(4)) : 0;
    leaf.row._committedPlanPct = leafPct;
    leaf.row._draftPlanPct = leafPct;
    if (planCol) leaf.row[planCol] = String(leafPct);
  });
  return true;
}
function matchSummaryScopeToMainExcelRegex(scopeTitle) {
  const clean = String(scopeTitle || "").trim();
  if (/main\s*bank|transact\s*main/i.test(clean)) return /^1\.1\.1\b|transact\s*main/i;
  if (/subsidiar|transact\s*sub/i.test(clean)) return /^1\.1\.2\b|transact\s*sub/i;
  if (/ac.*aa/i.test(clean)) return /^1\.2\.1\b|ac\s*(?:to|->|-)\s*aa/i;
  if (/mm.*ad/i.test(clean)) return /^1\.2\.2\b|mm\s*(?:to|->|-)\s*ad/i;
  if (/tph|payment/i.test(clean)) return /^1\.3\b|\btph\b|payment\s*hub/i;
  if (/ocp.*sub/i.test(clean)) return /^1\.4\.2\b|ocp\s*sub/i;
  if (/ocp/i.test(clean)) return /^1\.4\.1\b|ocp\s*main/i;
  const escaped = clean.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  return escaped ? new RegExp(escaped, "i") : null;
}
function normalizeMilestoneLabelForMatch(rawTitle) {
  return String(rawTitle || "")
    .replace(/^\d+(?:\.\d+)*\s+/, "")
    .replace(/\s+/g, " ")
    .trim()
    .toLowerCase();
}
function findMatchingMainExcelMilestoneNode(wbsNodes, scopeTitle, milestoneName) {
  if (!Array.isArray(wbsNodes) || wbsNodes.length === 0) return null;
  const scopeRegex = matchSummaryScopeToMainExcelRegex(scopeTitle);
  const scopeRoot = scopeRegex
    ? wbsNodes.find((n) => scopeRegex.test(String(n.row?.[n.taskCol] || "").trim()))
    : null;
  const targetNorm = normalizeMilestoneLabelForMatch(milestoneName);
  if (!targetNorm) return null;
  const isDescendantOf = (candidateIdx, ancestorIdx) => {
    let p = wbsNodes[candidateIdx]?.parentIndex ?? -1;
    while (p !== -1) {
      if (p === ancestorIdx) return true;
      p = wbsNodes[p]?.parentIndex ?? -1;
    }
    return false;
  };
  const pool = scopeRoot
    ? wbsNodes.filter((n) => isDescendantOf(n.index, scopeRoot.index))
    : wbsNodes;
  // Exact normalized title match first
  let hit = pool.find((n) => normalizeMilestoneLabelForMatch(n.row?.[n.taskCol]) === targetNorm);
  if (hit) return hit;
  // Partial containment fallback (e.g., "Technical Upgrade from T24 version R17 to R26 (Iteration 1)")
  hit = pool.find((n) => {
    const cand = normalizeMilestoneLabelForMatch(n.row?.[n.taskCol]);
    return cand && (cand.includes(targetNorm) || targetNorm.includes(cand));
  });
  return hit || null;
}
function syncSummaryMilestoneToMainExcel(scopeTitle, milestoneObj) {
  const rawRows = state.sheets[state.activeSheet] || [];
  if (!Array.isArray(rawRows) || rawRows.length === 0 || !milestoneObj) return false;
  const denom = Number(state.milestoneTracker?.totalProjectDays) || MILESTONE_TOTAL_PROJECT_DAYS;
  const calc = computeMilestoneRowMetrics(milestoneObj, denom);
  const wbsNodes = recalculateMainTaskRollups(rawRows);
  const targetNode = findMatchingMainExcelMilestoneNode(wbsNodes, scopeTitle, milestoneObj.name);
  if (!targetNode) return false;
  const actualCol = targetNode.actualCol || Object.keys(rawRows[0] || {}).find((k) => /%\s*compl|actual/i.test(k));
  const planCol = targetNode.planCol || Object.keys(rawRows[0] || {}).find((k) => /%\s*plan/i.test(k));
  if (targetNode.hasChildren) {
    if (actualCol) {
      distributeValueToLeafSubActivities(targetNode, wbsNodes, actualCol, String(calc.actualCompleted));
    }
    distributePlannedToLeafSubActivities(targetNode, wbsNodes, calc.plannedCompleted);
  } else {
    const dur = Number(targetNode.durDays) || 1;
    const targetActDays = (calc.actualCompleted / 100) * denom;
    const targetPlanDays = (calc.plannedCompleted / 100) * denom;
    const leafActPct = Number(Math.min(100, Math.max(0, (targetActDays / dur) * 100)).toFixed(4));
    const leafPlanPct = Number(Math.min(100, Math.max(0, (targetPlanDays / dur) * 100)).toFixed(4));
    if (actualCol) targetNode.row[actualCol] = String(leafActPct);
    targetNode.row._actualChangedByEditor = true;
    targetNode.row._committedPlanPct = leafPlanPct;
    targetNode.row._draftPlanPct = leafPlanPct;
    if (planCol) targetNode.row[planCol] = String(leafPlanPct);
  }
  return true;
}
function syncAllSummaryMilestonesToMainExcel() {
  (state.milestoneTracker?.scopes || []).forEach((sc) => {
    (sc.milestones || []).forEach((ms) => {
      syncSummaryMilestoneToMainExcel(sc.title, ms);
    });
  });
}
function findSummaryVsMainDiscrepancies() {
  const rawRows = state.sheets[state.activeSheet] || [];
  if (!Array.isArray(rawRows) || rawRows.length === 0) return { hasGap: false, items: [] };
  const denom = Number(state.milestoneTracker?.totalProjectDays) || MILESTONE_TOTAL_PROJECT_DAYS;
  const wbsNodes = recalculateMainTaskRollups(rawRows);
  let sumPlanned = 0;
  let sumActual = 0;
  const discrepancies = [];
  (state.milestoneTracker?.scopes || []).forEach((sc) => {
    (sc.milestones || []).forEach((ms) => {
      const calc = computeMilestoneRowMetrics(ms, denom);
      sumPlanned += calc.plannedCompleted;
      sumActual += calc.actualCompleted;
      const mainNode = findMatchingMainExcelMilestoneNode(wbsNodes, sc.title, ms.name);
      if (!mainNode) {
        discrepancies.push({
          scope: sc.title,
          milestone: ms.name,
          reason: "Milestone not found under matching Main Excel scope",
          sumPlan: calc.plannedCompleted.toFixed(2),
          mainPlan: "N/A",
          sumAct: calc.actualCompleted.toFixed(2),
          mainAct: "N/A"
        });
      } else {
        const mainPlan = Number((mainNode.planNum || 0).toFixed(2));
        const mainAct = Number((mainNode.actualNum || 0).toFixed(2));
        const planDiff = Math.abs(calc.plannedCompleted - mainPlan);
        const actDiff = Math.abs(calc.actualCompleted - mainAct);
        if (planDiff > 0.05 || actDiff > 0.05) {
          discrepancies.push({
            scope: sc.title,
            milestone: `${ms.name} (${String(mainNode.row?.[mainNode.taskCol] || "").trim()})`,
            reason: planDiff > 0.05 && actDiff > 0.05
              ? "% Planned & % Actual differ"
              : planDiff > 0.05
              ? "% Planned differs"
              : "% Actual differs",
            sumPlan: calc.plannedCompleted.toFixed(2),
            mainPlan: mainPlan.toFixed(2),
            sumAct: calc.actualCompleted.toFixed(2),
            mainAct: mainAct.toFixed(2)
          });
        }
      }
    });
  });
  const rootNode = wbsNodes.find((n) => n.level === 0) || wbsNodes[0];
  const mainTotalPlan = Number((rootNode?.planNum || 0).toFixed(2));
  const mainTotalAct = Number((rootNode?.actualNum || 0).toFixed(2));
  const sumTotalPlan = Number(sumPlanned.toFixed(2));
  const sumTotalAct = Number(sumActual.toFixed(2));
  const overallGap = Math.abs(sumTotalPlan - mainTotalPlan) > 0.05 || Math.abs(sumTotalAct - mainTotalAct) > 0.05;
  return {
    hasGap: overallGap || discrepancies.length > 0,
    sumTotalPlan: sumTotalPlan.toFixed(2),
    sumTotalAct: sumTotalAct.toFixed(2),
    mainTotalPlan: mainTotalPlan.toFixed(2),
    mainTotalAct: mainTotalAct.toFixed(2),
    items: discrepancies
  };
}
let _lastMismatchSignature = "";
function warnManagerIfSummaryMainMismatch(forceShow = false) {
  if (!canCurrentUserEdit()) return;
  const report = findSummaryVsMainDiscrepancies();
  if (!report.hasGap) {
    _lastMismatchSignature = "";
    return;
  }
  const sig = `${report.sumTotalPlan}|${report.sumTotalAct}|${report.mainTotalPlan}|${report.mainTotalAct}|${report.items.length}`;
  if (!forceShow && sig === _lastMismatchSignature) return;
  _lastMismatchSignature = sig;
  let modal = document.getElementById("syncMismatchWarningModal");
  if (!modal) {
    modal = document.createElement("div");
    modal.id = "syncMismatchWarningModal";
    modal.className = "modal fade";
    modal.tabIndex = -1;
    modal.innerHTML = `
      <div class="modal-dialog modal-lg modal-dialog-centered modal-dialog-scrollable">
        <div class="modal-content border-0 shadow-lg rounded-4 overflow-hidden">
          <div class="modal-header py-2 px-3 text-white" style="background: linear-gradient(125deg, #b91c1c 0%, #6f1d6c 100%); border-bottom: 3px solid #f2c94c;">
            <h6 class="modal-title fw-bold mb-0">
              <i class="bi bi-exclamation-triangle-fill me-2" style="color: #f2c94c;"></i>Summary vs. Main Excel Gap Warning
            </h6>
            <button type="button" class="btn-close btn-close-white" data-bs-dismiss="modal"></button>
          </div>
          <div class="modal-body p-3">
            <div id="syncMismatchOverviewBox" class="alert alert-warning border-warning small mb-3"></div>
            <div class="fw-bold small mb-2" style="color: #4a1047;">Where the Gap Occurred (By Scope &amp; Milestone):</div>
            <div class="table-responsive" style="max-height: 260px;">
              <table class="table table-sm table-bordered align-middle small mb-0">
                <thead class="table-dark text-center">
                  <tr>
                    <th class="text-start">Scope</th>
                    <th class="text-start">Milestone</th>
                    <th>Summary %Plan</th>
                    <th>Main %Plan</th>
                    <th>Summary %Act</th>
                    <th>Main %Act</th>
                  </tr>
                </thead>
                <tbody id="syncMismatchTableBody"></tbody>
              </table>
            </div>
          </div>
          <div class="modal-footer bg-light py-2 d-flex flex-wrap justify-content-between gap-2">
            <button type="button" class="btn btn-sm btn-outline-secondary rounded-pill px-3" data-bs-dismiss="modal">
              Keep Manual Edit
            </button>
            <button type="button" id="autoAlignMainToSummaryBtn" class="btn btn-sm btn-cbe-primary rounded-pill px-3 fw-semibold">
              <i class="bi bi-arrow-repeat me-1"></i>Sync Main Excel to Match Summary
            </button>
          </div>
        </div>
      </div>
    `;
    document.body.appendChild(modal);
    document.getElementById("autoAlignMainToSummaryBtn")?.addEventListener("click", () => {
      syncAllSummaryMilestonesToMainExcel();
      markUnsaved(true);
      bootstrap.Modal.getInstance(modal)?.hide();
      renderWorkspace();
    });
  }
  const overviewBox = document.getElementById("syncMismatchOverviewBox");
  if (overviewBox) {
    overviewBox.innerHTML = `
      <strong>Totals Mismatch Detected:</strong>
      Summary shows <strong>${report.sumTotalPlan}% Planned</strong> / <strong>${report.sumTotalAct}% Actual</strong>,
      while Main Excel shows <strong>${report.mainTotalPlan}% Planned</strong> / <strong>${report.mainTotalAct}% Actual</strong>.
      Review the exact scope &amp; milestone gaps below or sync Main Excel automatically.
    `;
  }
  const tbody = document.getElementById("syncMismatchTableBody");
  if (tbody) {
    tbody.innerHTML = "";
    if (report.items.length === 0) {
      tbody.innerHTML = `
        <tr>
          <td colspan="6" class="text-center text-muted py-2">
            Overall program rollup differs due to other scopes/rows outside the Summary milestones.
          </td>
        </tr>
      `;
    } else {
      report.items.forEach((it) => {
        const tr = document.createElement("tr");
        tr.innerHTML = `
          <td class="fw-semibold text-nowrap">${it.scope}</td>
          <td>${it.milestone}</td>
          <td class="text-end fw-bold">${it.sumPlan}%</td>
          <td class="text-end fw-bold text-danger">${it.mainPlan}%</td>
          <td class="text-end fw-bold text-success">${it.sumAct}%</td>
          <td class="text-end fw-bold text-danger">${it.mainAct}%</td>
        `;
        tbody.appendChild(tr);
      });
    }
  }
  if (window.bootstrap) {
    bootstrap.Modal.getOrCreateInstance(modal).show();
  }
}
function distributeValueToLeafSubActivities(parentNode, allNodes, colName, targetVal) {
  if (!parentNode || !parentNode.hasChildren || !Array.isArray(allNodes)) return false;
  if (colName !== parentNode.actualCol) return false;
  const rows = state.sheets[state.activeSheet] || [];
  const cols = rows.length > 0 ? Object.keys(rows[0]).filter((k) => !String(k).startsWith("_")) : [];
  const durCol = cols.find((k) => /duration/i.test(k));
  const directChildren = allNodes.filter((c) => c.parentIndex === parentNode.index);
  const descendants = [];
  const queue = [...directChildren];
  while (queue.length > 0) {
    const curr = queue.shift();
    descendants.push(curr);
    allNodes.filter((c) => c.parentIndex === curr.index).forEach((gc) => queue.push(gc));
  }
  const leafDescendants = descendants.filter((d) => !d.hasChildren);
  if (leafDescendants.length === 0) return false;
  const parsedTarget = parseFloat(String(targetVal ?? "").replace(/[^0-9.-]/g, ""));
  const targetPct = !isNaN(parsedTarget) ? Math.max(0, parsedTarget) : 0;
  const programTotalDays = Number(state.milestoneTracker?.totalProjectDays) || MILESTONE_TOTAL_PROJECT_DAYS;
  const totalActDaysNeeded = (targetPct / 100) * programTotalDays;
  const durations = leafDescendants.map((leaf) => {
    const dVal = durCol ? parseFloat(String(leaf.row[durCol] || "").replace(/[^0-9.]/g, "")) : NaN;
    return !isNaN(dVal) && dVal > 0 ? dVal : 1;
  });
  const totalDurSum = durations.reduce((acc, d) => acc + d, 0) || leafDescendants.length;
  let runningActDays = 0;
  leafDescendants.forEach((leaf, idx) => {
    const leafDur = durations[idx];
    let leafActDays;
    if (idx === leafDescendants.length - 1) {
      leafActDays = Math.max(0, totalActDaysNeeded - runningActDays);
    } else {
      leafActDays = totalActDaysNeeded * (leafDur / totalDurSum);
      runningActDays += leafActDays;
    }
    const leafPct = leafDur > 0 ? Number(((leafActDays / leafDur) * 100).toFixed(4)) : 0;
    leaf.row[colName] = String(leafPct);
    leaf.row._actualChangedByEditor = true;
  });
  return true;
}
function recalculateMainTaskRollups(rawRows) {
  const wbsNodes = analyzeWbsRows(rawRows);
  if (!Array.isArray(wbsNodes) || wbsNodes.length === 0) return wbsNodes;
  const cols = Object.keys(rawRows[0] || {}).filter((k) => !String(k).startsWith("_"));
  const durCol = cols.find((k) => /duration/i.test(k));
  const startCol = cols.find((k) => /^start/i.test(k));
  const finishCol = cols.find((k) => /^finish|^end/i.test(k));
  const [ry, rm, rd] = getEffectiveReportingCutoffIso().split("-").map(Number);
  const today = new Date(ry || 2026, (rm || 12) - 1, rd || 5);
  let overallActivityDays = 0;
  // Step 1: Process leaf rows (!node.hasChildren)
  wbsNodes.forEach((node) => {
    if (node.hasChildren) return;
    const sDt = startCol ? parseMainExcelDate(node.row[startCol]) : null;
    const fDt = finishCol ? parseMainExcelDate(node.row[finishCol]) : null;
    const existingDur = durCol ? parseFloat(String(node.row[durCol] || "").replace(/[^0-9.]/g, "")) : NaN;
    let durDays = 0;
    if (node.row._manualDur && !isNaN(existingDur) && existingDur >= 0) {
      durDays = existingDur;
    } else if (sDt && fDt && fDt >= sDt) {
      durDays = Math.max(1, countMainExcelWorkDays(sDt, fDt));
      if (durCol) node.row[durCol] = String(durDays);
    } else if (!isNaN(existingDur) && existingDur > 0) {
      durDays = existingDur;
    }
    if (typeof node.row._committedPlanPct !== "number" || isNaN(node.row._committedPlanPct)) {
      const autoPlan = calcMainExcelPlannedPct(startCol && node.row[startCol], finishCol && node.row[finishCol], today);
      node.row._committedPlanPct = autoPlan !== null ? autoPlan : (!isNaN(node.planNum) ? Number(node.planNum) : 0);
    }
    const planPct = (typeof node.row._draftPlanPct === "number" && !isNaN(node.row._draftPlanPct))
      ? Number(node.row._draftPlanPct)
      : Number(node.row._committedPlanPct);
    const actualPct = !isNaN(node.actualNum) ? Math.min(100, Math.max(0, node.actualNum)) : 0;
    node.durDays = durDays;
    node.planNum = planPct;
    node.actualNum = actualPct;
    node.plannedActDays = (durDays * planPct) / 100;
    node.actualActDays = (durDays * actualPct) / 100;
    node.variance = Number((actualPct - planPct).toFixed(2));
    if (node.planCol) node.row[node.planCol] = String(planPct);
    if (node.actualCol) node.row[node.actualCol] = String(actualPct);
    overallActivityDays += durDays;
  });
  state.overallProjectActivityDays = overallActivityDays;
  // Step 2: Bottom-up parent & activity-with-subactivities rollups
  for (let i = wbsNodes.length - 1; i >= 0; i--) {
    const node = wbsNodes[i];
    if (!node.hasChildren) continue;
    const directChildren = wbsNodes.filter((c) => c.parentIndex === i);
    const descendants = [];
    const queue = [...directChildren];
    while (queue.length > 0) {
      const curr = queue.shift();
      descendants.push(curr);
      wbsNodes.filter((c) => c.parentIndex === curr.index).forEach((gc) => queue.push(gc));
    }
    const leafDescendants = descendants.filter((d) => !d.hasChildren);
    const hasSubActivities = leafDescendants.length > 0;
    if (!hasSubActivities) {
      node.totalActivityDays = 0;
      continue;
    }
    let minStart = null;
    let maxFinish = null;
    let sumPlannedDays = 0;
    let sumActualDays = 0;
    let totalActDaysUnderParent = 0;
    leafDescendants.forEach((act) => {
      const sDt = startCol ? parseMainExcelDate(act.row[startCol]) : null;
      const fDt = finishCol ? parseMainExcelDate(act.row[finishCol]) : null;
      if (sDt && (!minStart || sDt < minStart)) minStart = sDt;
      if (fDt && (!maxFinish || fDt > maxFinish)) maxFinish = fDt;
      sumPlannedDays += act.plannedActDays || 0;
      sumActualDays += act.actualActDays || 0;
      totalActDaysUnderParent += act.durDays || 0;
    });
    node.totalActivityDays = totalActDaysUnderParent;
    // Update Start and Finish based on sub-activities' date range when sub-activities exist
    if (minStart && startCol) {
      node.row[startCol] = formatIsoToMsProjectDate(toLocalIsoDate(minStart));
    }
    if (maxFinish && finishCol) {
      node.row[finishCol] = formatIsoToMsProjectDate(toLocalIsoDate(maxFinish));
    }
    // Parent DURATION (DAYS) is always the working-day range from earliest Start to latest Finish
    if (durCol && minStart && maxFinish && maxFinish >= minStart) {
      node.row[durCol] = String(Math.max(1, countMainExcelWorkDays(minStart, maxFinish)));
    }
    const programTotalDays = Number(state.milestoneTracker?.totalProjectDays) || MILESTONE_TOTAL_PROJECT_DAYS;
    const planShare = programTotalDays > 0 ? Number(((sumPlannedDays / programTotalDays) * 100).toFixed(2)) : 0;
    const actualShare = programTotalDays > 0 ? Number(((sumActualDays / programTotalDays) * 100).toFixed(2)) : 0;
    node.planNum = planShare;
    node.actualNum = actualShare;
    node.variance = Number((actualShare - planShare).toFixed(2));
    if (node.planCol) node.row[node.planCol] = String(planShare);
    if (node.actualCol) node.row[node.actualCol] = String(actualShare);
  }
  return wbsNodes;
}
let _defaultCollapsedSheets = new Set();
function renderActiveTable() {
  const gridHead = document.getElementById("gridHead");
  const gridBody = document.getElementById("gridBody");
  if (!gridHead || !gridBody) return;
  const _winX = window.scrollX;
  const _winY = window.scrollY;
  const _tableWrap = gridBody.closest(".table-responsive");
  const _tblTop = _tableWrap ? _tableWrap.scrollTop : 0;
  const _tblLeft = _tableWrap ? _tableWrap.scrollLeft : 0;
  const rawRows = state.sheets[state.activeSheet] || [];
  const wbsNodes = recalculateMainTaskRollups(rawRows);
  if (!_defaultCollapsedSheets.has(state.activeSheet)) {
    const sevenScopeIndices = new Set();
    MAIN_EXCEL_SEVEN_SCOPES.forEach((sc) => {
      const hit = wbsNodes.find((n) => sc.matchRegex.test(String(n.row?.[n.taskCol] || "").trim()));
      if (hit) sevenScopeIndices.add(hit.index);
    });
    const ancestorOfSevenScope = new Set();
    sevenScopeIndices.forEach((idx) => {
      let p = wbsNodes[idx]?.parentIndex ?? -1;
      while (p !== -1) {
        ancestorOfSevenScope.add(p);
        p = wbsNodes[p]?.parentIndex ?? -1;
      }
    });
    const isAtOrUnderSevenScope = (idx) => {
      const title = String(wbsNodes[idx]?.row?.[wbsNodes[idx]?.taskCol] || "").trim();
      const isGroupHeader = /^1(?:\.(?:1|2|4))?\s+(?!\d)/i.test(title) && !sevenScopeIndices.has(idx);
      if (isGroupHeader || ancestorOfSevenScope.has(idx)) return false;
      let cur = idx;
      while (cur !== -1) {
        if (sevenScopeIndices.has(cur)) return true;
        cur = wbsNodes[cur]?.parentIndex ?? -1;
      }
      return false;
    };
    wbsNodes.forEach((n) => {
      if (!n.hasChildren) return;
      const title = String(n.row?.[n.taskCol] || "").trim();
      const isGroupHeader = /^1(?:\.(?:1|2|4))?\s+(?!\d)/i.test(title) && !sevenScopeIndices.has(n.index);
      if (isGroupHeader || ancestorOfSevenScope.has(n.index)) {
        state.collapsedNodes.delete(n.index);
      } else if (sevenScopeIndices.size > 0) {
        if (isAtOrUnderSevenScope(n.index)) {
          state.collapsedNodes.add(n.index);
        }
      } else if (n.level >= 2) {
        state.collapsedNodes.add(n.index);
      }
    });
    _defaultCollapsedSheets.add(state.activeSheet);
  }
  const editable = canCurrentUserEdit();
  const denom = Number(state.milestoneTracker?.totalProjectDays) || MILESTONE_TOTAL_PROJECT_DAYS;
  const modeBadge = document.getElementById("milestoneViewModeBadge");
  if (modeBadge) {
    modeBadge.classList.toggle("d-none", !editable);
    modeBadge.textContent = editable ? "Admin Page" : "";
  }
  const totalDaysInput = document.getElementById("milestoneTotalDaysInput");
  const totalDaysGroup = totalDaysInput?.closest(".input-group");
  if (totalDaysGroup) {
    totalDaysGroup.classList.toggle("d-none", !editable);
  }
  if (totalDaysInput) {
    totalDaysInput.value = denom;
    totalDaysInput.disabled = !editable;
  }
  document.getElementById("calcSummaryPlanBtn")?.classList.toggle("d-none", !editable);
  document.getElementById("addMilestoneScopeBtn")?.classList.toggle("d-none", !editable);
  if (editable) {
    headEl.innerHTML = `
      <tr style="background-color: #2f2f2f; color: #ffffff;" class="text-center text-nowrap">
        <th style="background-color: #2f2f2f; color: #fff; width: 44px;">#</th>
        <th class="text-start" style="background-color: #2f2f2f; color: #fff; min-width: 210px;">Task Name</th>
        <th style="background-color: #2f2f2f; color: #fff; width: 72px;">Days</th>
        <th style="background-color: #2f2f2f; color: #fff; width: 64px;">Acts</th>
        <th style="background-color: #2f2f2f; color: #fff; width: 116px;">Start</th>
        <th style="background-color: #2f2f2f; color: #fff; width: 116px;">Finish</th>
        <th style="background-color: #2f2f2f; color: #fff; width: 102px;" title="Cutoff date (Finish if past, or last working day before today)">Cutoff</th>
        <th style="background-color: #2f2f2f; color: #fff; width: 78px;">Plan Day</th>
        <th style="background-color: #2f2f2f; color: #fff; width: 82px;">Tot Plan</th>
        <th style="background-color: #2f2f2f; color: #fff; width: 116px;">TODAY</th>
        <th style="background-color: #2f2f2f; color: #fff; width: 84px;">Actual Day</th>
        <th style="background-color: #2f2f2f; color: #fff; width: 86px;">Tot Actual</th>
        <th style="background-color: #2f2f2f; color: #fff; width: 88px;">% Planned</th>
        <th style="background-color: #2f2f2f; color: #fff; width: 86px;">% Actual</th>
        <th style="background-color: #c00000; color: #fff; width: 84px;">Deviation</th>
        <th style="background-color: #2f2f2f; color: #fff; width: 40px;"></th>
      </tr>
    `;
  } else {
    // Filtered executive view for VP, Directors, and Team
    headEl.innerHTML = `
      <tr style="background-color: #2f2f2f; color: #ffffff;" class="text-center text-nowrap">
        <th style="background-color: #2f2f2f; color: #fff; width: 48px;">#</th>
        <th class="text-start" style="background-color: #2f2f2f; color: #fff; min-width: 240px;">Task Name</th>
        <th style="background-color: #2f2f2f; color: #fff; width: 85px;">Days</th>
        <th style="background-color: #2f2f2f; color: #fff; width: 105px;">Start</th>
        <th style="background-color: #2f2f2f; color: #fff; width: 105px;">Finish</th>
        <th style="background-color: #2f2f2f; color: #fff; width: 96px;">% Planned</th>
        <th style="background-color: #2f2f2f; color: #fff; width: 96px;">% Actual</th>
        <th style="background-color: #c00000; color: #fff; width: 96px;">Deviation</th>
      </tr>
    `;
  }
  bodyEl.innerHTML = "";
  let grandPlannedRaw = 0;
  let grandActualRaw = 0;
  const chartLabels = [];
  const chartPlannedSeries = [];
  const chartActualSeries = [];
  (state.milestoneTracker?.scopes || []).forEach((scope, sIdx) => {
    // Scope Header Row (e.g., Main Bank, Subsidiary Bank)
    const scopeTr = document.createElement("tr");
    scopeTr.className = "ws-mt-scope-row";
    if (editable) {
      scopeTr.innerHTML = `
        <td></td>
        <td colspan="13" class="fw-bold" data-scope-title="${sIdx}">${scope.title}</td>
        <td class="ws-mt-dev-cell"></td>
        <td class="text-center text-nowrap">
          <button type="button" class="btn btn-sm btn-outline-dark py-0 px-2 me-1 rounded-pill" style="font-size: 0.7rem;" data-add-ms="${sIdx}" title="Add Milestone under ${scope.title}">+ MS</button>
          <button type="button" class="btn btn-sm btn-outline-danger py-0 px-1 rounded-pill" style="font-size: 0.7rem;" data-del-scope="${sIdx}" title="Delete Scope ${scope.title}"><i class="bi bi-trash"></i></button>
        </td>
      `;
    } else {
      scopeTr.innerHTML = `
        <td></td>
        <td colspan="6" class="fw-bold">${scope.title}</td>
        <td class="ws-mt-dev-cell"></td>
      `;
    }
    bodyEl.appendChild(scopeTr);
    (scope.milestones || []).forEach((m, mIdx) => {
      const calc = computeMilestoneRowMetrics(m, denom);
      grandPlannedRaw += calc.plannedCompleted;
      grandActualRaw += calc.actualCompleted;
      const shortScope = scope.title.replace(/\s*Bank\s*/i, "").trim();
      const shortName = m.name.length > 22 ? m.name.slice(0, 22) + "…" : m.name;
      chartLabels.push(`${shortScope}: ${shortName}`);
      chartPlannedSeries.push(calc.plannedCompleted);
      chartActualSeries.push(calc.actualCompleted);
      const tr = document.createElement("tr");
      const actualBehind = calc.actualCompleted < calc.plannedCompleted;
      if (editable) {
        tr.innerHTML = `
          <td class="text-center fw-semibold">${m.sno || mIdx + 1}</td>
          <td class="fw-medium" data-s="${sIdx}" data-m="${mIdx}" data-k="name">${m.name}</td>
          <td class="text-center" data-s="${sIdx}" data-m="${mIdx}" data-k="durationDays">${m.durationDays} days</td>
          <td class="text-center fw-semibold" data-s="${sIdx}" data-m="${mIdx}" data-k="activities">${m.activities}</td>
          <td class="p-1 ws-mt-date-cell"><input type="date" class="form-control form-control-sm ws-mt-date-input py-0 px-1" style="font-size: 0.74rem; min-width: 112px;" value="${m.start || ""}" data-date-s="${sIdx}" data-date-m="${mIdx}" data-date-k="start" /></td>
          <td class="p-1 ws-mt-date-cell"><input type="date" class="form-control form-control-sm ws-mt-date-input py-0 px-1" style="font-size: 0.74rem; min-width: 112px;" value="${m.finish || ""}" data-date-s="${sIdx}" data-date-m="${mIdx}" data-date-k="finish" /></td>
          <td class="text-center fw-semibold ws-mt-plan-cell" title="Cutoff date (Finish if on/before selected date, else selected date)">${formatUsShortDate(calc.effectiveCutoffIso)}</td>
          <td class="text-center fw-bold ws-mt-plan-cell" title="Auto-counted Mon–Fri working days from Start to Cutoff">${calc.planDay}</td>
          <td class="text-center fw-bold ws-mt-plan-cell">${calc.totalPlannedDate}</td>
          <td class="p-1 ws-mt-actual-cell"><input type="date" class="form-control form-control-sm ws-mt-date-input py-0 px-1" style="font-size: 0.74rem; min-width: 112px;" value="${m.today || ""}" data-date-s="${sIdx}" data-date-m="${mIdx}" data-date-k="today" /></td>
          <td class="text-center fw-bold ws-mt-actual-cell" data-s="${sIdx}" data-m="${mIdx}" data-k="actualDayOverride" title="Auto-counted Mon–Fri from Start to TODAY (click to override)">${calc.actualDay}</td>
          <td class="text-center fw-bold ws-mt-actual-cell">${calc.totalActualDate}</td>
          <td class="text-end fw-bold ws-mt-plan-cell">${calc.plannedCompleted.toFixed(2)}</td>
          <td class="text-end fw-bold ws-mt-actual-cell ${actualBehind ? "text-danger" : "text-success"}" data-s="${sIdx}" data-m="${mIdx}" data-k="actualPctDirect" title="Click to edit % Actual directly (or edit TODAY / Actual Day)">${calc.actualCompleted.toFixed(2)}</td>
          <td class="ws-mt-dev-cell"></td>
          <td class="text-center">
            <button type="button" class="btn btn-link btn-sm text-danger p-0" data-del-ms-s="${sIdx}" data-del-ms-m="${mIdx}" title="Delete milestone"><i class="bi bi-trash"></i></button>
          </td>
        `;
      } else {
        tr.innerHTML = `
          <td class="text-center fw-semibold">${m.sno || mIdx + 1}</td>
          <td class="fw-medium">${m.name}</td>
          <td class="text-center">${m.durationDays} days</td>
          <td class="text-center ws-mt-date-cell">${formatUsShortDate(m.start)}</td>
          <td class="text-center ws-mt-date-cell">${formatUsShortDate(m.finish)}</td>
          <td class="text-end fw-bold ws-mt-plan-cell">${calc.plannedCompleted.toFixed(2)}</td>
          <td class="text-end fw-bold ws-mt-actual-cell ${actualBehind ? "text-danger" : "text-success"}">${calc.actualCompleted.toFixed(2)}</td>
          <td class="ws-mt-dev-cell"></td>
        `;
      }
      bodyEl.appendChild(tr);
    });
  });
  const totalPlannedPct = Number(grandPlannedRaw.toFixed(2));
  const totalActualPct = Number(grandActualRaw.toFixed(2));
  const totalDeviationPct = Number((grandPlannedRaw - grandActualRaw).toFixed(2));
  // Status Summary Footer Row
  const statusTr = document.createElement("tr");
  statusTr.className = "ws-mt-status-row";
  if (editable) {
    statusTr.innerHTML = `
      <td></td>
      <td colspan="11" class="fw-bold" style="color: #4a1047;">Status</td>
      <td class="text-end fw-bold text-danger">${totalPlannedPct.toFixed(2)}</td>
      <td class="text-end fw-bold text-success">${totalActualPct.toFixed(2)}</td>
      <td class="text-end fw-bold text-danger">${totalDeviationPct.toFixed(2)}</td>
      <td></td>
    `;
  } else {
    statusTr.innerHTML = `
      <td></td>
      <td colspan="4" class="fw-bold" style="color: #4a1047;">Status</td>
      <td class="text-end fw-bold text-danger">${totalPlannedPct.toFixed(2)}</td>
      <td class="text-end fw-bold text-success">${totalActualPct.toFixed(2)}</td>
      <td class="text-end fw-bold text-danger">${totalDeviationPct.toFixed(2)}</td>
    `;
  }
  bodyEl.appendChild(statusTr);
  const formulaNote = document.getElementById("milestoneFormulaNote");
  if (formulaNote) formulaNote.classList.toggle("d-none", !editable);
  const devNote = document.getElementById("milestoneDeviationNote");
  if (devNote) {
    devNote.textContent = `Overall Planned: ${totalPlannedPct.toFixed(2)}% | Actual: ${totalActualPct.toFixed(2)}% | Deviation: ${totalDeviationPct.toFixed(2)}%`;
  }
  // Bind inline edits for Manager & Developer
  if (editable) {
    bodyEl.querySelectorAll("[data-scope-title]").forEach((el) => {
      el.contentEditable = "true";
      el.addEventListener("blur", () => {
        const sIdx = Number(el.dataset.scopeTitle);
        const txt = el.textContent.trim();
        if (txt && state.milestoneTracker.scopes[sIdx].title !== txt) {
          state.milestoneTracker.scopes[sIdx].title = txt;
          saveMilestoneTrackerLocal();
          markUnsaved(true);
          renderMilestoneTracker();
        }
      });
    });
    bodyEl.querySelectorAll("[data-s][data-m][data-k]").forEach((el) => {
      el.contentEditable = "true";
      el.addEventListener("keydown", (e) => {
        if (e.key === "Enter") {
          e.preventDefault();
          el.blur();
        }
      });
      el.addEventListener("blur", () => {
        const sIdx = Number(el.dataset.s);
        const mIdx = Number(el.dataset.m);
        const key = el.dataset.k;
        const ms = state.milestoneTracker.scopes[sIdx]?.milestones[mIdx];
        if (!ms) return;
        const raw = el.textContent.trim();
        if (key === "name") {
          ms.name = raw || ms.name;
        } else if (key === "durationDays" || key === "activities") {
          const num = parseFloat(raw.replace(/[^0-9.]/g, ""));
          if (!isNaN(num)) {
            ms[key] = num;
            delete ms._draftPlannedPct;
            delete ms._committedPlannedPct;
          }
        } else if (key === "actualDayOverride") {
          if (raw === "") {
            delete ms[key];
          } else {
            const num = parseFloat(raw.replace(/[^0-9.]/g, ""));
            if (!isNaN(num)) ms[key] = num;
          }
          ms._actualChangedByEditor = true;
        } else if (key === "actualPctDirect") {
          if (raw === "") {
            delete ms.actualDayOverride;
          } else {
            const pctNum = parseFloat(raw.replace(/[^0-9.]/g, ""));
            const acts = Number(ms.activities) || 1;
            if (!isNaN(pctNum) && acts > 0) {
              ms.actualDayOverride = Number(((pctNum / 100) * denom / acts).toFixed(2));
            }
          }
          ms._actualChangedByEditor = true;
        }
        syncSummaryMilestoneToMainExcel(state.milestoneTracker.scopes[sIdx]?.title, ms);
        saveMilestoneTrackerLocal();
        markUnsaved(true);
        renderWorkspace();
        warnManagerIfSummaryMainMismatch(false);
      });
    });
    bodyEl.querySelectorAll("[data-date-s]").forEach((inp) => {
      inp.addEventListener("change", () => {
        const sIdx = Number(inp.dataset.dateS);
        const mIdx = Number(inp.dataset.dateM);
        const key = inp.dataset.dateK;
        const ms = state.milestoneTracker.scopes[sIdx]?.milestones[mIdx];
        if (!ms) return;
        ms[key] = inp.value;
        if (key === "finish") {
          ms.finishSoFar = resolveFinishSoFarIso(ms.finish, ms.finishSoFar);
          delete ms.planDayOverride;
        }
        if (key === "start" || key === "finishSoFar") delete ms.planDayOverride;
        if (key === "start" || key === "today") {
          delete ms.actualDayOverride;
          if (key === "today" && inp.value) {
            ms._actualChangedByEditor = true;
          }
        }
        syncSummaryMilestoneToMainExcel(state.milestoneTracker.scopes[sIdx]?.title, ms);
        saveMilestoneTrackerLocal();
        markUnsaved(true);
        renderWorkspace();
        warnManagerIfSummaryMainMismatch(false);
      });
    });
    bodyEl.querySelectorAll("[data-del-scope]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const sIdx = Number(btn.dataset.delScope);
        const targetScope = state.milestoneTracker.scopes[sIdx];
        if (!targetScope) return;
        if (state.milestoneTracker.scopes.length <= 1) {
          alert("At least one scope must remain in the tracker.");
          return;
        }
        if (!confirm(`Delete scope "${targetScope.title}" and all of its milestones?`)) return;
        state.milestoneTracker.scopes.splice(sIdx, 1);
        saveMilestoneTrackerLocal();
        markUnsaved(true);
        renderMilestoneTracker();
      });
    });
    bodyEl.querySelectorAll("[data-add-ms]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const sIdx = Number(btn.dataset.addMs);
        const scope = state.milestoneTracker.scopes[sIdx];
        if (!scope) return;
        const name = prompt(`Add Milestone under "${scope.title}":`);
        if (!name || !name.trim()) return;
        const durationDays = parseInt(prompt("Duration (working days):", "10") || "10", 10) || 10;
        const activities = parseInt(prompt("Number of Activities:", "1") || "1", 10) || 1;
        scope.milestones.push({
          sno: scope.milestones.length + 1,
          name: name.trim(),
          durationDays,
          activities,
          start: "2026-11-01",
          finish: "2026-11-13",
          finishSoFar: "2026-11-13",
          today: "2026-11-13"
        });
        saveMilestoneTrackerLocal();
        markUnsaved(true);
        renderMilestoneTracker();
      });
    });
    bodyEl.querySelectorAll("[data-del-ms-s]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const sIdx = Number(btn.dataset.delMsS);
        const mIdx = Number(btn.dataset.delMsM);
        const scope = state.milestoneTracker.scopes[sIdx];
        if (!scope) return;
        scope.milestones.splice(mIdx, 1);
        scope.milestones.forEach((item, idx) => {
          item.sno = idx + 1;
        });
        saveMilestoneTrackerLocal();
        markUnsaved(true);
        renderMilestoneTracker();
      });
    });
  }
  renderMilestoneTrackerCharts(chartLabels, chartPlannedSeries, chartActualSeries, totalPlannedPct, totalActualPct, totalDeviationPct);
}
const wsDecimalValueLabelsPlugin = {
  id: "wsDecimalValueLabelsPlugin",
  afterDatasetsDraw(chart) {
    const { ctx, config } = chart;
    const isPieLike = config.type === "pie" || config.type === "doughnut";
    ctx.save();
    ctx.font = "700 12px system-ui, -apple-system, Segoe UI, Roboto, sans-serif";
    ctx.textAlign = "center";
    ctx.textBaseline = "middle";
    chart.data.datasets.forEach((dataset, dsIndex) => {
      const meta = chart.getDatasetMeta(dsIndex);
      if (!meta || meta.hidden) return;
      meta.data.forEach((element, index) => {
        const rawVal = Number(dataset.data[index]);
        if (isNaN(rawVal)) return;
        const decimalText = `${rawVal.toFixed(2)}%`;
        const bgColors = Array.isArray(dataset.backgroundColor)
          ? dataset.backgroundColor
          : [dataset.backgroundColor];
        const sliceColor = bgColors[index] || bgColors[0] || "#4a1047";
        if (isPieLike) {
          if (Math.abs(rawVal) < 0.01) return;
          const props = element.getProps(["x", "y", "startAngle", "endAngle", "innerRadius", "outerRadius"], true);
          const midAngle = (props.startAngle + props.endAngle) / 2;
          const r = props.innerRadius + (props.outerRadius - props.innerRadius) * 0.62;
          const tx = props.x + Math.cos(midAngle) * r;
          const ty = props.y + Math.sin(midAngle) * r;
          ctx.font = "800 12px system-ui, -apple-system, Segoe UI, Roboto, sans-serif";
          ctx.fillStyle = "#ffffff";
          ctx.strokeStyle = "rgba(17, 24, 39, 0.72)";
          ctx.lineWidth = 3;
          ctx.strokeText(decimalText, tx, ty);
          ctx.fillText(decimalText, tx, ty);
        } else {
          if (chart.width < 460 && chart.data.labels.length > 2) return;
          const pos = element.tooltipPosition();
          const isNegative = rawVal < 0;
          const ty = isNegative ? pos.y + 13 : Math.max(14, pos.y - 10);
          ctx.lineWidth = 3;
          ctx.strokeStyle = "rgba(255, 255, 255, 0.92)";
          ctx.strokeText(decimalText, pos.x, ty);
          ctx.fillStyle = sliceColor;
          ctx.fillText(decimalText, pos.x, ty);
        }
      });
    });
    ctx.restore();
  }
};
function renderMilestoneTrackerCharts(labels, plannedSeries, actualSeries, totalPlannedPct, totalActualPct, totalDeviationPct) {
  if (!window.Chart) return;
  const barCanvas = document.getElementById("milestoneBarChartCanvas");
  const pieCanvas = document.getElementById("milestonePieChartCanvas");
  if (!barCanvas || !pieCanvas) return;
  if (milestoneBarChartInstance) milestoneBarChartInstance.destroy();
  milestoneBarChartInstance = new window.Chart(barCanvas, {
    plugins: [wsDecimalValueLabelsPlugin],
    type: "bar",
    data: {
      labels: ["Program Completion"],
      datasets: [
        {
          label: "%Planned Completed",
          data: [totalPlannedPct],
          backgroundColor: "#d946ef",
          borderRadius: 6,
          barPercentage: 0.45,
          categoryPercentage: 0.55
        },
        {
          label: "%Actual Completed",
          data: [totalActualPct],
          backgroundColor: "#10b981",
          borderRadius: 6,
          barPercentage: 0.45,
          categoryPercentage: 0.55
        },
        {
          label: "Deviation",
          data: [Number(Math.abs(totalDeviationPct).toFixed(2))],
          backgroundColor: "#dc3545",
          borderRadius: 6,
          barPercentage: 0.45,
          categoryPercentage: 0.55
        }
      ]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      layout: { padding: { top: 18 } },
      plugins: {
        title: {
          display: true,
          text: "%Planned Completed vs. %Actual Completed",
          color: "#6f1d6c",
          font: { weight: "bold", size: 13 }
        },
        legend: { position: "bottom" }
      },
      scales: {
        x: {
          ticks: { display: false },
          grid: { display: false }
        },
        y: {
          beginAtZero: true,
          ticks: { callback: (v) => `${v}%` }
        }
      }
    }
  });
  const remainingPct = Math.max(0, Number((100 - totalActualPct).toFixed(2)));
  if (milestonePieChartInstance) milestonePieChartInstance.destroy();
  milestonePieChartInstance = new window.Chart(pieCanvas, {
    plugins: [wsDecimalValueLabelsPlugin],
    type: "pie",
    data: {
      labels: [
        `Actual Completed (${totalActualPct.toFixed(2)}%)`,
        `Remaining (${remainingPct.toFixed(2)}%)`
      ],
      datasets: [
        {
          data: [totalActualPct, remainingPct],
          backgroundColor: ["#10b981", "#6f1d6c"],
          borderWidth: 2,
          borderColor: "#ffffff"
        }
      ]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        title: {
          display: true,
          text: `Overall Program Completion (%)`,
          color: "#6f1d6c",
          font: { weight: "bold", size: 12 }
        },
        legend: { position: "bottom" }
      }
    }
  });
}
async function exportMilestoneTrackerExcel() {
  const filename = `CBS_Scope_Milestone_Status_${new Date().toISOString().slice(0, 10)}.xlsx`;
  const denom = Number(state.milestoneTracker?.totalProjectDays) || MILESTONE_TOTAL_PROJECT_DAYS;
  if (!window.ExcelJS) {
    alert("Excel formatter is still loading. Please try again in 2 seconds.");
    return;
  }
  const wb = new window.ExcelJS.Workbook();
  const ws = wb.addWorksheet("Scope & Milestone Status");
  const headers = [
    "S.No", "Task Name", "Duration", "Activities", "Start", "Finish",
    "Finish So Far", "Plan Day", "Total Planned Date", "TODAY",
    "Actual Day", "Total Actual Date", "%Planned Completed", "%Actual Completed", "Deviation"
  ];
  const hRow = ws.getRow(1);
  hRow.height = 26;
  headers.forEach((h, i) => {
    const cell = hRow.getCell(i + 1);
    cell.value = h;
    cell.font = { bold: true, color: { argb: "FFFFFFFF" } };
    cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: i === 14 ? "FFFF0000" : "FF2F2F2F" } };
    cell.alignment = { vertical: "middle", horizontal: i === 1 ? "left" : "center", wrapText: true };
  });
  let rowCursor = 2;
  const pctPlanCells = [];
  const pctActualCells = [];
  (state.milestoneTracker?.scopes || []).forEach((scope) => {
    const sRow = ws.getRow(rowCursor++);
    sRow.getCell(2).value = scope.title;
    sRow.getCell(2).font = { bold: true };
    for (let c = 1; c <= 14; c++) {
      sRow.getCell(c).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFA6A6A6" } };
    }
    sRow.getCell(15).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFF0000" } };
    (scope.milestones || []).forEach((m) => {
      const rIdx = rowCursor++;
      const r = ws.getRow(rIdx);
      const calc = computeMilestoneRowMetrics(m, denom);
      r.getCell(1).value = m.sno;
      r.getCell(2).value = m.name;
      r.getCell(3).value = `${m.durationDays} days`;
      r.getCell(4).value = m.activities;
      r.getCell(5).value = formatUsShortDate(m.start);
      r.getCell(6).value = formatUsShortDate(m.finish);
      r.getCell(7).value = formatUsShortDate(m.finishSoFar);
      r.getCell(8).value = calc.planDay;
      r.getCell(9).value = { formula: `H${rIdx}*D${rIdx}`, result: calc.totalPlannedDate };
      r.getCell(10).value = formatUsShortDate(m.today);
      r.getCell(11).value = calc.actualDay;
      r.getCell(12).value = { formula: `K${rIdx}*D${rIdx}`, result: calc.totalActualDate };
      r.getCell(13).value = { formula: `((H${rIdx}*D${rIdx})/${denom})*100`, result: calc.plannedCompleted };
      r.getCell(14).value = { formula: `((K${rIdx}*D${rIdx})/${denom})*100`, result: calc.actualCompleted };
      r.getCell(13).numFmt = "0.00";
      r.getCell(14).numFmt = "0.00";
      [5, 6].forEach((c) => (r.getCell(c).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFCE4D6" } }));
      [7, 8, 9, 13].forEach((c) => (r.getCell(c).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFF4B6E6" } }));
      [10, 11, 12, 14].forEach((c) => (r.getCell(c).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF9AE5C3" } }));
      r.getCell(15).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFF0000" } };
      pctPlanCells.push(`M${rIdx}`);
      pctActualCells.push(`N${rIdx}`);
    });
  });
  const statusRowIdx = rowCursor;
  const stRow = ws.getRow(statusRowIdx);
  stRow.getCell(2).value = "Status";
  stRow.getCell(2).font = { bold: true };
  for (let c = 1; c <= 12; c++) {
    stRow.getCell(c).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF00B0F0" } };
  }
  const planSumFormula = pctPlanCells.length ? `SUM(${pctPlanCells.join(",")})` : "0";
  const actualSumFormula = pctActualCells.length ? `SUM(${pctActualCells.join(",")})` : "0";
  stRow.getCell(13).value = { formula: planSumFormula };
  stRow.getCell(14).value = { formula: actualSumFormula };
  stRow.getCell(15).value = { formula: `M${statusRowIdx}-N${statusRowIdx}` };
  [13, 14, 15].forEach((c) => {
    stRow.getCell(c).numFmt = "0.00";
    stRow.getCell(c).font = { bold: true, color: { argb: c === 14 ? "FF008000" : "FFFF0000" } };
  });
  ws.columns = [
    { width: 7 }, { width: 42 }, { width: 12 }, { width: 10 }, { width: 13 }, { width: 13 },
    { width: 14 }, { width: 10 }, { width: 16 }, { width: 13 }, { width: 11 }, { width: 16 },
    { width: 18 }, { width: 18 }, { width: 14 }
  ];
  const buffer = await wb.xlsx.writeBuffer();
  const blob = new Blob([buffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 5000);
}
async function init() {
  ensureInitialUsersPresent();
  const INACTIVITY_LIMIT_MS = 10 * 60 * 1000;
  const earlySession = JSON.parse(localStorage.getItem("weeklysync_session") || "null");
  const earlyLastActive = Number(localStorage.getItem("weeklysync_last_active") || "0");
  if (earlySession && earlyLastActive && (Date.now() - earlyLastActive > INACTIVITY_LIMIT_MS)) {
    state.user = null;
    localStorage.removeItem("weeklysync_session");
    localStorage.removeItem("weeklysync_last_active");
  } else if (earlySession && earlySession.name) {
    const matchedEarly = findRegisteredUser(earlySession.name) || earlySession;
    state.user = { name: matchedEarly.username || earlySession.name, role: matchedEarly.role || earlySession.role };
    localStorage.setItem("weeklysync_last_active", String(Date.now()));
  } else {
    state.user = null;
  }
  enforceStrictLoginGate();
  registerServiceWorker();
  evaluateApkBannerVisibility();
  // Ensure bottom footer displays clean copyright text
  const footerEl = document.querySelector("footer");
  if (footerEl) {
    const fWalker = document.createTreeWalker(footerEl, NodeFilter.SHOW_TEXT);
    let fNode;
    let foundCopyright = false;
    while ((fNode = fWalker.nextNode())) {
      if (fNode.nodeValue && /commercial bank of ethiopia/i.test(fNode.nodeValue)) {
        fNode.nodeValue = "© 2026 Commercial Bank of Ethiopia. All rights reserved.";
        foundCopyright = true;
      }
    }
    if (!foundCopyright) {
      const span = document.createElement("div");
      span.className = "small fw-semibold text-center py-1";
      span.style.color = "#f2c94c";
      span.textContent = "© 2026 Commercial Bank of Ethiopia. All rights reserved.";
      footerEl.prepend(span);
    }
  }
  // Safely replace any "Modernization" text nodes across the DOM without breaking Bootstrap modals
  const walker = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT);
  let textNode;
  while ((textNode = walker.nextNode())) {
    if (textNode.nodeValue && textNode.nodeValue.includes("Modernization")) {
      textNode.nodeValue = textNode.nodeValue.replace(/Modernization/g, "Upgrade");
    }
  }
  forceUnblockPageOverlay();
  injectAlwaysClickableMobileBar();
  upgradeAuthModalUI();
  injectHeaderRefreshButton();
  injectProjectStatusSlideSection();
  injectAdminStructureButtons();
  document.getElementById("adminToolbar")?.classList.add("ws-hscroll-toolbar");
  injectMeetingCountdownCard();
  injectWbsFilterBar();
  injectPreparePowerPointButton();
  ensureExternalVisualLibraries();
  injectCommentsSection();
  injectMilestoneTrackerSection();
  injectDashboardStatusCharts();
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
  let fbInitial = null;
  try {
    fbInitial = await fetchPortalStateFromFirestore();
    if (fbInitial) applyRemoteWorkbook(fbInitial);
  } catch (e) {
    console.warn("Initial Firestore fetch skipped:", e);
  }
  await fetchLatestFromJavaBackend(true, 1);
  if (state.user && state.user.name) {
    const matched = findRegisteredUser(state.user.name) || state.user;
    state.user = { name: matched.username || state.user.name, role: matched.role || state.user.role };
    localStorage.setItem("weeklysync_session", JSON.stringify(state.user));
    localStorage.setItem("weeklysync_last_active", String(Date.now()));
    applySessionUI();
  } else {
    state.user = null;
    enforceStrictLoginGate();
    if (authModalInstance) {
      authModalInstance.show();
      document.querySelectorAll(".modal-backdrop").forEach((el) => el.remove());
    }
  }
  startMobileAutoRefresh();
  startTenMinuteInactivityWatcher();
  startMeetingCountdownLoop();
  subscribeToWorkbookUpdates((remotePayload) => {
    if (remotePayload && remotePayload.sheets && Object.keys(remotePayload.sheets).length > 0) {
      applyRemoteWorkbook(remotePayload);
    }
  });
  renderWorkspace();
}
/* ==================== 1. CBE LOGO + DRAFT -> APPROVE & PUBLISH WORKFLOW ==================== */
function getCbeLogoHtml(sizePx = 32) {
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
    savePublishedSlideScopesList(getDraftSlideScopesList());
    savePublishedScopeStatusesMap(getSevenScopeStatuses(state.draftProjectSlides));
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
      await publishPortalStateToCloud( state.user.name);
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
      btn.innerHTML = '<i class="bi bi-check2-circle"></i> Publish';
    }
  }
}
function discardSlideDraft() {
  if (!canCurrentUserEdit()) return;
  if (!confirm("Discard your unapproved draft edits and revert to the last published version?")) return;
  state.draftProjectSlides = cloneData(state.publishedProjectSlides);
  saveDraftSlideScopesList(getPublishedSlideScopesList());
  saveDraftScopeStatusesMap(getPublishedScopeStatusesMap());
  if (state.activeProjectIndex >= state.draftProjectSlides.length) {
    state.activeProjectIndex = 0;
  }
  saveSlideDraftLocally(false);
  renderProjectSlideDeck();
}
function injectStatusSlidesStyles() {
  if (document.getElementById("statusSlidesThemeStyle")) return;
  const st = document.createElement("style");
  st.id = "statusSlidesThemeStyle";
  st.textContent = `
    .ws-slide-approval-bar {
      background: linear-gradient(135deg, #faf5fc 0%, #fffdf7 100%);
      border: 1px solid #e2cfe8;
      border-left: 4px solid #a88938;
      border-radius: 12px;
    }
    .ws-slide-tabs-rail {
      background-color: #f4eff6;
      border: 1px solid #e3d6e8;
      border-radius: 12px;
      padding: 5px;
      gap: 6px;
    }
    .ws-slide-tab-pill {
      border: 1px solid transparent;
      border-radius: 8px;
      padding: 6px 12px;
      font-size: 0.82rem;
      font-weight: 500;
      color: #4a1047;
      background: transparent;
      transition: all 0.16s ease;
    }
    .ws-slide-tab-pill:hover {
      background-color: #ffffff;
      border-color: #d6c0de;
      transform: translateY(-1px);
    }
    .ws-slide-tab-pill.is-active {
      background: linear-gradient(135deg, #6f1d6c 0%, #4a1047 100%);
      color: #ffffff;
      font-weight: 600;
      box-shadow: 0 3px 10px rgba(111, 29, 108, 0.24);
    }
    .ws-status-dot {
      width: 8px;
      height: 8px;
      border-radius: 50%;
      display: inline-block;
      flex-shrink: 0;
    }
    .ws-slide-deck-shell {
      border-radius: 14px;
      border: 1px solid #e4d8e8;
      box-shadow: 0 10px 28px rgba(42, 10, 41, 0.08);
      transition: box-shadow 0.2s ease;
      width: 1140px;
      min-width: 1140px;
      max-width: none;
      margin: 0 auto;
    }
    .ws-slide-scroll-frame {
      width: 100%;
      overflow-x: auto;
      overflow-y: visible;
      -webkit-overflow-scrolling: touch;
      scrollbar-width: auto;
      scrollbar-color: #842580 #f1eaf4;
      padding-bottom: 8px;
    }
    .ws-slide-scroll-frame::-webkit-scrollbar {
      height: 8px;
    }
    .ws-slide-scroll-frame::-webkit-scrollbar-track {
      background: #f1eaf4;
      border-radius: 999px;
    }
    .ws-slide-scroll-frame::-webkit-scrollbar-thumb {
      background: #842580;
      border-radius: 999px;
    }
    .ws-slide-scroll-frame::-webkit-scrollbar-thumb:hover {
      background: #4a1047;
    }
    .ws-slide-kpi-grid {
      display: grid;
      grid-template-columns: repeat(5, minmax(0, 1fr));
      gap: 0.6rem;
      align-items: stretch;
    }
    .ws-slide-tables-grid {
      display: grid;
      grid-template-columns: repeat(2, minmax(0, 1fr));
      gap: 0.9rem;
      align-items: start;
    }
    .ws-slide-quads-grid {
      display: grid;
      grid-template-columns: repeat(4, minmax(0, 1fr));
      gap: 0.65rem;
      align-items: stretch;
    }
    .ws-slide-hero-banner {
      background: linear-gradient(125deg, #6f1d6c 0%, #521350 62%, #3c0b3b 100%);
      border-bottom: 3px solid #c99a1e;
    }
    .ws-seven-scopes-strip {
      display: flex;
      flex-wrap: wrap;
      gap: 0.3rem;
      margin-bottom: 0.6rem;
    }
    .ws-scope-pill-card {
      border-radius: 6px;
      padding: 0.24rem 0.42rem;
      text-align: center;
      border: 1px solid rgba(0, 0, 0, 0.08);
      box-shadow: 0 1px 4px rgba(0, 0, 0, 0.05);
      cursor: pointer;
      user-select: none;
      line-height: 1.1;
    }
    .ws-scope-pill-card:hover {
      transform: translateY(-1px);
      box-shadow: 0 4px 10px rgba(0, 0, 0, 0.1);
    }
    .ws-slide-kpi-card {
      background: linear-gradient(180deg, #f8f1fa 0%, #f1e6f5 100%);
      border-left: 5px solid #a88938;
      border-radius: 8px;
      transition: transform 0.15s ease, box-shadow 0.15s ease;
    }
    .ws-slide-kpi-card:hover {
      transform: translateY(-2px);
      box-shadow: 0 4px 12px rgba(111, 29, 108, 0.08);
    }
    .ws-slide-editable [data-slide-field]:hover,
    .ws-slide-editable [data-arr]:hover,
    .ws-slide-editable [data-plan-idx]:hover,
    .ws-slide-editable [data-iss-idx]:hover,
    .ws-slide-editable [data-krow-idx]:hover {
      outline: 1px dashed rgba(111, 29, 108, 0.45);
      border-radius: 4px;
      cursor: text;
    }
    .ws-active-slide-pill {
      background: linear-gradient(135deg, #6f1d6c 0%, #4a1047 100%);
      color: #ffffff;
      border-radius: 10px;
      padding: 6px 12px;
      font-size: 0.84rem;
      font-weight: 600;
      box-shadow: 0 3px 10px rgba(111, 29, 108, 0.24);
      min-width: 170px;
      max-width: 250px;
    }
    .ws-slide-jump-select {
      border: none;
      background: transparent;
      color: #ffffff;
      font-weight: 600;
      font-size: 0.85rem;
      outline: none;
      cursor: pointer;
      width: 100%;
    }
    .ws-slide-jump-select option {
      color: #1f2937;
      background: #ffffff;
    }
    .ws-rearrange-item {
      border: 1px solid #e2d5e7;
      border-radius: 10px;
      background: #ffffff;
      transition: background-color 0.15s ease, box-shadow 0.15s ease;
    }
    .ws-rearrange-item:hover {
      background: #faf5fc;
      box-shadow: 0 2px 8px rgba(111, 29, 108, 0.08);
    }
    .ws-mt-card {
      border-radius: 14px;
      border: 1px solid #e4d8e8;
      box-shadow: 0 10px 28px rgba(42, 10, 41, 0.08);
    }
    .ws-mt-header {
      background: linear-gradient(125deg, #6f1d6c 0%, #521350 62%, #3c0b3b 100%);
      border-bottom: 3px solid #c99a1e;
    }
    .ws-mt-scope-row td {
      background-color: #f1eaf4 !important;
      color: #3c0b3b !important;
      border-top: 1.5px solid #c9b5d1 !important;
      border-bottom: 1.5px solid #c9b5d1 !important;
    }
    .ws-mt-date-cell {
      background-color: rgba(252, 228, 214, 0.55) !important;
    }
    .ws-mt-plan-cell {
      background-color: rgba(244, 182, 230, 0.24) !important;
    }
    .ws-mt-actual-cell {
      background-color: rgba(154, 229, 195, 0.28) !important;
    }
    .ws-mt-dev-cell {
      background-color: rgba(220, 53, 69, 0.14) !important;
    }
    .ws-mt-date-input {
      border: 1px solid #d5c7dc;
      border-radius: 6px;
      background-color: #ffffff;
      color: #1f2937;
      transition: border-color 0.15s ease, box-shadow 0.15s ease;
    }
    .ws-mt-date-input:focus {
      border-color: #6f1d6c;
      box-shadow: 0 0 0 0.18rem rgba(111, 29, 108, 0.16);
    }
    .ws-mt-status-row td {
      background-color: #f6eef9 !important;
      border-top: 2px solid #6f1d6c !important;
    }
    .ws-pc-phone-card {
      border-radius: 14px;
      border: 1px solid #e4d8e8;
      box-shadow: 0 8px 24px rgba(42, 10, 41, 0.07);
      overflow: hidden;
    }
    .ws-pc-phone-header {
      background: linear-gradient(125deg, #6f1d6c 0%, #521350 62%, #3c0b3b 100%);
      border-bottom: 3px solid #c99a1e;
    }
    #kpiRow > div > .card {
      border-radius: 12px;
      border: 1px solid #e4d8e8;
      border-left: 5px solid #6f1d6c;
      box-shadow: 0 4px 14px rgba(42, 10, 41, 0.06);
      height: 100%;
    }
    @media (min-width: 992px) {
      #homeSection .table-responsive {
        max-height: 520px;
        overflow-y: auto;
      }
      #homeSection thead th {
        position: sticky;
        top: 0;
        z-index: 2;
      }
    }
    .btn, .form-control, .form-select, .card {
      transition: transform 0.14s ease, box-shadow 0.16s ease, background-color 0.15s ease, border-color 0.15s ease;
    }
    .btn:active:not(:disabled) {
      transform: scale(0.97);
    }
    .ws-hscroll-toolbar:not(.d-none) {
      display: flex !important;
      flex-direction: row !important;
      flex-wrap: nowrap !important;
      overflow-x: auto !important;
      overflow-y: visible;
      -webkit-overflow-scrolling: touch;
      scrollbar-width: auto;
      scrollbar-color: #842580 #f1eaf4;
      gap: 0.45rem;
      padding-bottom: 6px;
      max-width: 100%;
    }
    .d-none {
      display: none !important;
    }
    .dropdown-menu.show {
      z-index: 1080 !important;
    }
    .ws-hscroll-toolbar::-webkit-scrollbar,
    .table-responsive::-webkit-scrollbar {
      height: 8px;
      width: 8px;
    }
    .ws-hscroll-toolbar::-webkit-scrollbar-track,
    .table-responsive::-webkit-scrollbar-track {
      background: #f1eaf4;
      border-radius: 999px;
    }
    .ws-hscroll-toolbar::-webkit-scrollbar-thumb,
    .table-responsive::-webkit-scrollbar-thumb {
      background: #842580;
      border-radius: 999px;
    }
    .ws-hscroll-toolbar::-webkit-scrollbar-thumb:hover,
    .table-responsive::-webkit-scrollbar-thumb:hover {
      background: #4a1047;
    }
    .table-responsive {
      -webkit-overflow-scrolling: touch;
      scrollbar-width: auto;
      scrollbar-color: #842580 #f1eaf4;
    }
    .ws-hscroll-toolbar > .btn,
    .ws-hscroll-toolbar > .btn-group,
    .ws-hscroll-toolbar > .input-group,
    .ws-hscroll-toolbar > label.btn,
    .ws-hscroll-toolbar > div {
      flex: 0 0 auto !important;
      white-space: nowrap;
    }
    .ws-slide-kpi-card {
      min-height: 112px;
      justify-content: center !important;
      padding-left: 0.7rem !important;
      padding-right: 0.7rem !important;
    }
    .ws-slide-kpi-row {
      line-height: 1.35;
      padding: 2px 0;
    }
    /* Unified CBE Button Hierarchy & Single-Line Toolbars */
    .ws-btn-pill {
      border-radius: 999px !important;
      height: 34px;
      padding: 0 14px !important;
      font-size: 0.82rem !important;
      font-weight: 600 !important;
      display: inline-flex !important;
      align-items: center !important;
      justify-content: center !important;
      gap: 6px;
      white-space: nowrap !important;
      flex: 0 0 auto !important;
    }
    .ws-btn-soft-cbe {
      background-color: #f6eef6 !important;
      color: #6f1d6c !important;
      border: 1px solid #d8bfd8 !important;
    }
    .ws-btn-soft-cbe:hover {
      background-color: #ebdbeb !important;
      color: #4a1047 !important;
      border-color: #842580 !important;
    }
    .ws-btn-soft-danger {
      background-color: #fdf3f2 !important;
      color: #c00000 !important;
      border: 1px solid #f1c0bd !important;
    }
    .ws-btn-soft-danger:hover:not(:disabled) {
      background-color: #fbe2e0 !important;
      color: #990000 !important;
      border-color: #dc3545 !important;
    }
    .ws-btn-gold {
      background-color: #f2c94c !important;
      color: #2b092a !important;
      border: 1px solid #d4aa2a !important;
    }
    .ws-btn-gold:hover {
      background-color: #eab925 !important;
      color: #1f061e !important;
    }
    .ws-hscroll-toolbar > .btn-group > .btn {
      height: 34px;
      font-size: 0.82rem !important;
      font-weight: 600 !important;
      display: inline-flex;
      align-items: center;
      white-space: nowrap;
    }
    .ws-hscroll-toolbar > .btn-group > .btn:first-child {
      border-top-left-radius: 999px !important;
      border-bottom-left-radius: 999px !important;
      padding-left: 14px !important;
    }
    .ws-hscroll-toolbar > .btn-group > .btn:last-child {
      border-top-right-radius: 999px !important;
      border-bottom-right-radius: 999px !important;
      padding-right: 14px !important;
    }
    .ws-hscroll-toolbar .input-group-sm > .form-control,
    .ws-hscroll-toolbar .input-group-sm > .input-group-text {
      height: 34px;
      font-size: 0.82rem;
    }
    .ws-user-pill-btn {
      background-color: #f6eef6 !important;
      color: #4a1047 !important;
      border: 1px solid #d5b9d5 !important;
      border-radius: 999px !important;
      height: 34px;
      padding: 0 12px !important;
      font-size: 0.82rem !important;
      font-weight: 600 !important;
      display: inline-flex !important;
      align-items: center !important;
      gap: 6px;
      white-space: nowrap !important;
    }
    .ws-user-pill-btn:hover {
      background-color: #ebdbeb !important;
    }
    #passwordChangeBanner {
      margin-top: 4px;
      border-radius: 12px;
    }
    .ws-exec-marquee-viewport {
      overflow: hidden !important;
      white-space: nowrap !important;
      position: relative;
      display: block !important;
      width: 100%;
      flex: 1 1 auto;
      min-width: 0;
      padding: 2px 0;
    }
    .ws-exec-marquee-track {
      display: inline-flex !important;
      align-items: center;
      gap: 3.5rem;
      width: max-content !important;
      font-weight: 700 !important;
      font-size: 0.92rem !important;
      color: #4a1047 !important;
      opacity: 1 !important;
      visibility: visible !important;
      animation: wsExecHighlightMarquee 22s linear infinite !important;
      will-change: transform;
    }
    .ws-exec-marquee-viewport:hover .ws-exec-marquee-track,
    .ws-exec-marquee-viewport:active .ws-exec-marquee-track {
      animation-play-state: paused;
    }
    @keyframes wsExecHighlightMarquee {
      0% {
        transform: translateX(0%);
      }
      100% {
        transform: translateX(-50%);
      }
    }
    @media (min-width: 992px) {
      nav.cbe-main-navbar .navbar-collapse {
        display: flex !important;
        flex-wrap: nowrap !important;
        align-items: center !important;
        justify-content: space-between !important;
        gap: 0.5rem;
      }
      nav.cbe-main-navbar .navbar-nav {
        flex-wrap: nowrap !important;
        flex-shrink: 0 !important;
      }
      nav.cbe-main-navbar .cbe-nav-link {
        white-space: nowrap !important;
        flex-shrink: 0 !important;
      }
    }
    @media (max-width: 575.98px) {
      .ws-active-slide-pill {
        min-width: 175px;
        max-width: 240px;
      }
      #milestoneBarChartCanvas,
      #milestonePieChartCanvas,
      #wbsBarChartCanvas,
      #wbsPieChartCanvas {
        max-height: 225px;
      }
    }
  `;
  document.head.appendChild(st);
}
function injectProjectStatusSlideSection() {
  injectStatusSlidesStyles();
  const navUl = document.querySelector("#cbeNavbarMenu .navbar-nav");
  const mainEl = document.querySelector("main");
  if (!navUl || !mainEl || document.getElementById("projectSlidesSection")) return;
  const li = document.createElement("li");
  li.className = "nav-item";
  li.innerHTML = `
    <a class="nav-link cbe-nav-link text-nowrap" data-nav-target="projectSlidesSection">
      <i class="bi bi-easel2-fill me-1"></i> Status Slides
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
    <div id="slideApprovalBar" class="ws-slide-approval-bar mb-3 shadow-sm d-none">
      <div class="py-2 px-3 d-flex flex-wrap align-items-center justify-content-between gap-2">
        <div class="d-flex flex-wrap align-items-center gap-2 small">
          <span id="slideDraftStatusBadge" class="badge rounded-pill text-bg-success px-3 py-1">Live</span>
          <span id="slideApprovalInfoText" class="text-muted fw-medium"></span>
        </div>
        <div class="d-flex flex-wrap align-items-center gap-2">
          <button type="button" id="discardSlideDraftBtn" class="btn btn-sm btn-outline-danger rounded-pill px-3 d-none">
            <i class="bi bi-arrow-counterclockwise"></i> Discard
          </button>
          <button type="button" id="approveSlidesBtn" class="btn btn-sm btn-success rounded-pill px-3 fw-semibold shadow-sm">
            <i class="bi bi-check2-circle"></i> Publish
          </button>
        </div>
      </div>
    </div>
    <div id="slideControlsUnifiedBar" class="ws-hscroll-toolbar align-items-center justify-content-between mb-3">
      <div id="projectSlideTabs" class="ws-slide-tabs-rail d-inline-flex flex-nowrap align-items-center flex-shrink-0">
        <div class="ws-active-slide-pill d-inline-flex align-items-center gap-2">
          <span id="activeSlideStatusDot" class="ws-status-dot" style="background-color: #9fd674;"></span>
          <select id="projectSlideJumpSelect" class="ws-slide-jump-select" title="Jump directly to any page in this scope"></select>
        </div>
        <div class="d-inline-flex align-items-center gap-1 bg-white border rounded-pill px-2 py-1">
          <button type="button" id="prevProjectSlideBtn" class="btn btn-sm btn-link text-dark p-0 px-1" title="Previous page">
            <i class="bi bi-chevron-left"></i>
          </button>
          <span id="slideDeckCounterBadge" class="small fw-semibold px-1 text-nowrap" style="color: #4a1047;">1 / 1</span>
          <button type="button" id="nextProjectSlideBtn" class="btn btn-sm btn-link text-dark p-0 px-1" title="Next page">
            <i class="bi bi-chevron-right"></i>
          </button>
        </div>
      </div>
      <div class="d-inline-flex flex-nowrap align-items-center gap-2 flex-shrink-0 ms-auto">
        <label for="importPptxInput" id="importPptxLabel" class="btn btn-sm btn-warning fw-semibold text-dark mb-0 rounded-pill px-3 d-none" title="Import .pptx presentation into Draft">
          <i class="bi bi-upload"></i> Import
        </label>
        <input type="file" id="importPptxInput" accept=".pptx" class="d-none" />
        <div id="addSlideOrScopeDropdownWrap" class="dropdown d-inline-flex d-none">
          <button type="button" id="addProjectSlideBtn" class="btn btn-sm btn-outline-cbe rounded-pill px-3 dropdown-toggle" data-bs-toggle="dropdown" aria-expanded="false" title="Add Scope or Add Slide">
            <i class="bi bi-plus-circle"></i> Add
          </button>
          <ul class="dropdown-menu shadow-lg border rounded-3 py-1" style="min-width: 175px; font-size: 0.83rem; z-index: 1080 !important;">
            <li>
              <button type="button" id="menuAddScopeBtn" class="dropdown-item d-flex align-items-center gap-2 py-1 fw-semibold">
                <i class="bi bi-tag-fill" style="color: #6f1d6c;"></i> Add Scope
              </button>
            </li>
            <li>
              <button type="button" id="menuAddSlideBtn" class="dropdown-item d-flex align-items-center gap-2 py-1 fw-semibold">
                <i class="bi bi-easel2-fill" style="color: #6f1d6c;"></i> Add Slide
              </button>
            </li>
          </ul>
        </div>
        <button type="button" id="rearrangeSlidesBtn" class="btn btn-sm btn-outline-cbe rounded-pill px-3 d-none" title="Reorder slides">
          <i class="bi bi-arrow-down-up"></i> Order
        </button>
        <button type="button" id="deleteProjectSlideBtn" class="btn btn-sm btn-outline-danger rounded-pill px-3 d-none" title="Delete current slide">
          <i class="bi bi-trash"></i> Delete
        </button>
        <button type="button" id="exportOfficialDeckBtn" class="btn btn-sm btn-cbe-primary rounded-pill px-3 fw-semibold shadow-sm" title="Export Official .pptx">
          <i class="bi bi-file-earmark-slides-fill"></i> Export
        </button>
      </div>
    </div>
    <div id="activeProjectSlideCanvas"></div>
  `;
  mainEl.appendChild(sec);
  document.getElementById("approveSlidesBtn")?.addEventListener("click", approveAndPublishSlides);
  document.getElementById("projectSlideJumpSelect")?.addEventListener("change", (e) => {
    const idx = parseInt(e.target.value, 10);
    if (!isNaN(idx)) {
      state.activeProjectIndex = idx;
      renderProjectSlideDeck();
    }
  });
  document.getElementById("prevProjectSlideBtn")?.addEventListener("click", () => {
    const slides = getVisibleSlidesForCurrentUser();
    if (!slides.length) return;
    const scopedIndices = slides
      .map((s, idx) => ({ s, idx }))
      .filter(({ s }) => state.activeSlideScope === "__ALL__" || getSlideScopeName(s) === state.activeSlideScope)
      .map(({ idx }) => idx);
    if (!scopedIndices.length) return;
    const posInScope = scopedIndices.indexOf(state.activeProjectIndex);
    const nextPos = posInScope === -1 ? 0 : (posInScope - 1 + scopedIndices.length) % scopedIndices.length;
    state.activeProjectIndex = scopedIndices[nextPos];
    renderProjectSlideDeck();
  });
  document.getElementById("nextProjectSlideBtn")?.addEventListener("click", () => {
    const slides = getVisibleSlidesForCurrentUser();
    if (!slides.length) return;
    const scopedIndices = slides
      .map((s, idx) => ({ s, idx }))
      .filter(({ s }) => state.activeSlideScope === "__ALL__" || getSlideScopeName(s) === state.activeSlideScope)
      .map(({ idx }) => idx);
    if (!scopedIndices.length) return;
    const posInScope = scopedIndices.indexOf(state.activeProjectIndex);
    const nextPos = posInScope === -1 ? 0 : (posInScope + 1) % scopedIndices.length;
    state.activeProjectIndex = scopedIndices[nextPos];
    renderProjectSlideDeck();
  });
  document.getElementById("rearrangeSlidesBtn")?.addEventListener("click", openRearrangeSlidesModal);
  document.getElementById("discardSlideDraftBtn")?.addEventListener("click", discardSlideDraft);
  document.getElementById("exportOfficialDeckBtn")?.addEventListener("click", exportOfficialCbeSlidesPptx);
  const addMenuTrigger = document.getElementById("addProjectSlideBtn");
  if (addMenuTrigger && window.bootstrap?.Dropdown) {
    window.bootstrap.Dropdown.getOrCreateInstance(addMenuTrigger, { popperConfig: { strategy: "fixed" } });
  }
  document.getElementById("menuAddScopeBtn")?.addEventListener("click", () => {
    if (!canCurrentUserEdit()) return;
    const rawName = prompt("Enter Scope Name to display on the slide (e.g. Digital, Integration, Core):");
    if (!rawName || !rawName.trim()) return;
    const scopeName = rawName.trim();
    const statusChoice = prompt(
      "Select initial status (Pending, On Track, At Risk, Off Track):",
      "Pending"
    );
    const stNorm = String(statusChoice || "Pending").trim().toLowerCase();
    const statusObj = /on\s*track|green/i.test(stNorm)
      ? { label: "On Track", bg: "#9fd674", fg: "#162908", pptFill: "9FD674", pptColor: "162908" }
      : /at\s*risk|progress|amber|yellow/i.test(stNorm)
      ? { label: "At Risk", bg: "#ffc107", fg: "#212529", pptFill: "FFC107", pptColor: "212529" }
      : /off\s*track|delay|red/i.test(stNorm)
      ? { label: "Off Track", bg: "#ff0000", fg: "#ffffff", pptFill: "FF0000", pptColor: "FFFFFF" }
      : { label: "Pending", bg: "#e2e8f0", fg: "#334155", pptFill: "E2E8F0", pptColor: "334155" };
    registerCustomSlideScope(scopeName);
    const draftMap = getDraftScopeStatusesMap();
    draftMap[scopeName] = statusObj;
    saveDraftScopeStatusesMap(draftMap);
    saveSlideDraftLocally(true);
    renderProjectSlideDeck();
  });
  document.getElementById("menuAddSlideBtn")?.addEventListener("click", openAddScopedSlideModal);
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
      const existingScopes = getUniqueSlideScopes(state.draftProjectSlides);
      const defaultImpScope =
        state.activeSlideScope && state.activeSlideScope !== "__ALL__"
          ? state.activeSlideScope
          : file.name.replace(/\.pptx$/i, "").trim() || existingScopes[0] || "Main Bank";
      const chosenScope = prompt(
        `Extracted ${importedSlides.length} page(s) from "${file.name}".\n\nEnter Scope Name for these slides (existing scopes: ${existingScopes.join(", ")}):`,
        defaultImpScope
      );
      const finalScope = (chosenScope && chosenScope.trim()) ? chosenScope.trim() : defaultImpScope;
      registerCustomSlideScope(finalScope);
      importedSlides.forEach((sl) => {
        sl.scopeName = finalScope;
      });
      state.draftProjectSlides.push(...importedSlides);
      state.activeSlideScope = finalScope;
      state.activeProjectIndex = state.draftProjectSlides.length - importedSlides.length;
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
  // Extract official CBE logo image from ppt/media/ if present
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
    const rawVendorWeekLine = allFlatLines.find((l) => /vendor:|implementer:|pm:/i.test(l)) || "";
    const weekMatch = rawVendorWeekLine.match(/((?:weekly|week)\s+[a-z0-9\s,-]+202\d)/i)
      || allFlatLines.map((l) => l.match(/^((?:weekly|week)\s+[a-z0-9\s,-]+202\d)$/i)).find(Boolean);
    const weekPeriod = weekMatch ? weekMatch[1].trim() : "Weekly Status Update";
    const vendorLine = rawVendorWeekLine
      ? rawVendorWeekLine.replace(weekPeriod, "").replace(/\s+/g, " ").trim()
      : "Vendor: TBD | PM: TBD";
    const contractDetails =
      allFlatLines.find((l) => /contract period|value\s*:/i.test(l)) || "Contract Period: TBD | Value: TBD";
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
    const splitBulletItems = (rawList) => {
      const out = [];
      rawList.forEach((line) => {
        const parts = String(line || "")
          .split(/[\n•§▪▸]+/)
          .map((s) => s.replace(/^[-*•§▪▸\s]+/, "").trim())
          .filter((s) => s && !headingGuard.test(s));
        out.push(...parts);
      });
      return out;
    };
    const extractSectionBullets = (headingRegex, fallback) => {
      const matchingShape = shapeTexts.find((paras) => headingRegex.test(paras[0] || ""));
      if (matchingShape && matchingShape.length > 1) {
        const items = splitBulletItems(matchingShape.slice(1));
        if (items.length > 0) return items;
      }
      return fallback;
    };
    const nextWeekPlan = extractSectionBullets(/next week plan/i, ["Continue planned milestones"]);
    const rawWeeklyActs = extractSectionBullets(/weekly activities/i, []);
    const weeklyActivities =
      rawWeeklyActs.length > 0
        ? rawWeeklyActs
        : nextWeekPlan.length > 0
        ? [...nextWeekPlan]
        : ["Review weekly activities"];
    const reasonForDeviation = extractSectionBullets(/reason for deviation/i, ["See deviation notes"]);
    const escalations = extractSectionBullets(/escalations/i, ["None"]);
    const keyBlockers = extractSectionBullets(/key blockers|challenges/i, ["None"]);
    const extractMetricPairsFromShape = (shapeFilterRegex) => {
      const targetShape = shapeTexts.find((paras) => shapeFilterRegex.test(paras[0] || ""));
      if (!targetShape) return [];
      const pairs = [];
      for (let idx = 0; idx < targetShape.length; idx++) {
        const line = targetShape[idx];
        const mInline = line.match(/^([A-Z\s/-]+?)\s+([+-]?\d+(?:\.\d+)?\s*%.*)$/i);
        if (mInline && /(plan|actual|deviation|ytd|cumulative|weekly)/i.test(mInline[1])) {
          pairs.push({ label: mInline[1].trim(), val: mInline[2].trim() });
        } else if (/(cumulative|ytd|weekly|plan|actual|deviation)/i.test(line)) {
          const nextLine = targetShape[idx + 1];
          if (nextLine && !/^(cumulative|ytd|weekly|plan|actual|deviation)/i.test(nextLine)) {
            pairs.push({ label: line.trim(), val: nextLine.trim() });
            idx++;
          } else {
            pairs.push({ label: line.trim(), val: "" });
          }
        }
      }
      return pairs;
    };
    const planPairs = extractMetricPairsFromShape(/cumulative plan|ytd plan|weekly plan/i);
    const actualPairs = extractMetricPairsFromShape(/cumulative actual|ytd actual|weekly actual/i);
    const devShape = shapeTexts.find((paras) => /^deviation/i.test(paras[0] || ""));
    let devPairs = extractMetricPairsFromShape(/^deviation/i);
    if (devShape && devPairs.length <= 1 && devShape.length > 1) {
      const fullCallout = devShape.slice(1).join(" ").trim();
      devPairs = [{ label: "DEVIATION", val: fullCallout }];
    }
    const rowCount = Math.max(2, planPairs.length, actualPairs.length, devPairs.length);
    const kpiRows = [];
    for (let r = 0; r < rowCount; r++) {
      kpiRows.push({
        planLabel: planPairs[r]?.label || (r === 0 ? "CUMULATIVE PLAN" : r === rowCount - 1 ? "WEEKLY PLAN" : "YTD PLAN"),
        planVal: planPairs[r]?.val || "",
        actualLabel: actualPairs[r]?.label || (r === 0 ? "CUMULATIVE ACTUAL" : r === rowCount - 1 ? "WEEKLY ACTUAL" : "YTD ACTUAL"),
        actualVal: actualPairs[r]?.val || "",
        devLabel: devPairs[r]?.label || (r === 0 || devPairs.length > 1 ? "DEVIATION" : ""),
        devVal: devPairs[r]?.val || ""
      });
    }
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
      kpiRows,
      kpis: {
        cumPlan: kpiRows[0]?.planVal || "0%",
        cumActual: kpiRows[0]?.actualVal || "0%",
        cumDeviation: kpiRows[0]?.devVal || "0%",
        weeklyPlan: kpiRows[kpiRows.length - 1]?.planVal || "0%",
        weeklyActual: kpiRows[kpiRows.length - 1]?.actualVal || "0%",
        weeklyDeviation: kpiRows[kpiRows.length - 1]?.devVal || "0%"
      }
    });
  }
  return parsedSlides;
}
function getPublishedScopeStatusesMap() {
  if (!state.publishedSevenScopeStatuses || typeof state.publishedSevenScopeStatuses !== "object" || Array.isArray(state.publishedSevenScopeStatuses)) {
    const savedPub = JSON.parse(localStorage.getItem("weeklysync_published_seven_scope_statuses") || "null");
    const legacySaved = JSON.parse(localStorage.getItem("weeklysync_seven_scope_statuses") || "null");
    state.publishedSevenScopeStatuses = savedPub || legacySaved || {};
  }
  return state.publishedSevenScopeStatuses;
}
function savePublishedScopeStatusesMap(mapObj) {
  state.publishedSevenScopeStatuses = cloneData(mapObj || {});
  localStorage.setItem("weeklysync_published_seven_scope_statuses", JSON.stringify(state.publishedSevenScopeStatuses));
  localStorage.setItem("weeklysync_seven_scope_statuses", JSON.stringify(state.publishedSevenScopeStatuses));
}
function getDraftScopeStatusesMap() {
  if (!state.draftSevenScopeStatuses || typeof state.draftSevenScopeStatuses !== "object" || Array.isArray(state.draftSevenScopeStatuses)) {
    const savedDraft = JSON.parse(localStorage.getItem("weeklysync_draft_seven_scope_statuses") || "null");
    state.draftSevenScopeStatuses = savedDraft || cloneData(getPublishedScopeStatusesMap());
  }
  return state.draftSevenScopeStatuses;
}
function saveDraftScopeStatusesMap(mapObj) {
  state.draftSevenScopeStatuses = cloneData(mapObj || {});
  localStorage.setItem("weeklysync_draft_seven_scope_statuses", JSON.stringify(state.draftSevenScopeStatuses));
}
function normalizeScopeStatusObj(stObj) {
  if (!stObj || typeof stObj !== "object") {
    return { label: "Pending", bg: "#e2e8f0", fg: "#334155", pptFill: "E2E8F0", pptColor: "334155" };
  }
  const lbl = String(stObj.label || "").trim();
  if (/^in\s*progress$/i.test(lbl) || /^at\s*risk$/i.test(lbl)) {
    return { label: "At Risk", bg: "#ffc107", fg: "#212529", pptFill: "FFC107", pptColor: "212529" };
  }
  if (/^delayed$/i.test(lbl) || /^off\s*track$/i.test(lbl)) {
    return { label: "Off Track", bg: "#ff0000", fg: "#ffffff", pptFill: "FF0000", pptColor: "FFFFFF" };
  }
  if (/^on\s*track$/i.test(lbl)) {
    return { label: "On Track", bg: "#9fd674", fg: "#162908", pptFill: "9FD674", pptColor: "162908" };
  }
  return { label: "Pending", bg: "#e2e8f0", fg: "#334155", pptFill: "E2E8F0", pptColor: "334155" };
}
function getSevenScopeStatuses(slidesList, currentSlideObj) {
  const activeMap = canCurrentUserEdit() ? getDraftScopeStatusesMap() : getPublishedScopeStatusesMap();
  const scopesList = getSlideScopesList();
  const result = {};
  scopesList.forEach((sc) => {
    if (activeMap[sc]) {
      result[sc] = normalizeScopeStatusObj(activeMap[sc]);
      return;
    }
    const matching = (slidesList || []).filter((s) => getSlideScopeName(s) === sc);
    if (matching.length > 0) {
      const st = matching[0].statusBanner || "On track";
      const colors = getStatusBadgeStyle(st);
      const shortLabel = /pending|not started/i.test(st)
        ? "Pending"
        : /off\s*track|delayed|overdue|blocked|behind/i.test(st)
        ? "Off Track"
        : /at\s*risk|progress|risk|warning|amber/i.test(st) && !/green|on track/i.test(st)
        ? "At Risk"
        : "On Track";
      result[sc] = { label: shortLabel, bg: colors.bg, fg: colors.fg, pptFill: colors.pptFill, pptColor: colors.pptColor };
    } else {
      result[sc] = { label: "Pending", bg: "#e2e8f0", fg: "#334155", pptFill: "E2E8F0", pptColor: "334155" };
    }
  });
  return result;
}
function cycleSevenScopeStatus(scopeName) {
  if (!canCurrentUserEdit()) return;
  const statesCycle = [
    { label: "Pending", bg: "#e2e8f0", fg: "#334155", pptFill: "E2E8F0", pptColor: "334155" },
    { label: "On Track", bg: "#9fd674", fg: "#162908", pptFill: "9FD674", pptColor: "162908" },
    { label: "At Risk", bg: "#ffc107", fg: "#212529", pptFill: "FFC107", pptColor: "212529" },
    { label: "Off Track", bg: "#ff0000", fg: "#ffffff", pptFill: "FF0000", pptColor: "FFFFFF" }
  ];
  const map = getSevenScopeStatuses(state.draftProjectSlides);
  const cur = map[scopeName] || statesCycle[0];
  const curIdx = statesCycle.findIndex((x) => x.label === cur.label);
  const next = statesCycle[(curIdx + 1) % statesCycle.length];
  const draftMap = getDraftScopeStatusesMap();
  draftMap[scopeName] = next;
  saveDraftScopeStatusesMap(draftMap);
  saveSlideDraftLocally(true);
  renderProjectSlideDeck();
}
function getStatusBadgeStyle(statusText) {
  const s = String(statusText || "").trim();
  if (/^pending$|not started/i.test(s)) {
    return { bg: "#e2e8f0", fg: "#334155", pptFill: "E2E8F0", pptColor: "334155" };
  }
  if (/off\s*track|delayed|overdue|blocked|critical|behind/i.test(s)) {
    return { bg: "#ff0000", fg: "#ffffff", pptFill: "FF0000", pptColor: "FFFFFF" };
  }
  if (/at\s*risk|risk|warning|amber|progress/i.test(s) && !/green|on track|held|completed/i.test(s)) {
    return { bg: "#ffc107", fg: "#212529", pptFill: "FFC107", pptColor: "212529" };
  }
  return { bg: "#9fd674", fg: "#162908", pptFill: "9FD674", pptColor: "162908" };
}
function openAddScopedSlideModal() {
  if (!canCurrentUserEdit()) return;
  const currentActiveSlide = state.draftProjectSlides[state.activeProjectIndex];
  const defaultScope =
    state.activeSlideScope && state.activeSlideScope !== "__ALL__"
      ? state.activeSlideScope
      : getSlideScopeName(currentActiveSlide) || getSlideScopesList()[0] || "Transact Main";
  let modal = document.getElementById("addScopedSlideModal");
  if (!modal) {
    modal = document.createElement("div");
    modal.id = "addScopedSlideModal";
    modal.className = "modal fade";
    modal.tabIndex = -1;
    modal.innerHTML = `
      <div class="modal-dialog modal-dialog-centered" style="max-width: 420px;">
        <div class="modal-content border-0 shadow-lg rounded-4 overflow-hidden">
          <div class="modal-header py-2 px-3 text-white" style="background: linear-gradient(125deg, #6f1d6c 0%, #4a1047 100%); border-bottom: 3px solid #c99a1e;">
            <h6 class="modal-title fw-bold mb-0">
              <i class="bi bi-easel2-fill me-2" style="color: #f2c94c;"></i>Add Slide Page(s)
            </h6>
            <button type="button" class="btn-close btn-close-white" data-bs-dismiss="modal"></button>
          </div>
          <div class="modal-body p-3">
            <form id="addScopedSlideForm" class="vstack gap-3">
              <div class="row g-2">
                <div class="col-8">
                  <label class="form-label small fw-semibold mb-1">Slide Title</label>
                  <input type="text" id="newSlidePageTitleInput" class="form-control form-control-sm" placeholder="e.g. Weekly Integration Status" required />
                </div>
                <div class="col-4">
                  <label class="form-label small fw-semibold mb-1">Pages Count</label>
                  <input type="number" id="newSlidePageCountInput" class="form-control form-control-sm fw-bold" min="1" max="50" value="1" required />
                </div>
              </div>
              <button type="submit" class="btn btn-sm btn-cbe-primary w-100 fw-semibold rounded-pill py-2">
                <i class="bi bi-check2-circle me-1"></i>Create Slide Page(s)
              </button>
            </form>
          </div>
        </div>
      </div>
    `;
    document.body.appendChild(modal);
    document.getElementById("addScopedSlideForm")?.addEventListener("submit", (e) => {
      e.preventDefault();
      const targetScope =
        state.activeSlideScope && state.activeSlideScope !== "__ALL__"
          ? state.activeSlideScope
          : getSlideScopeName(state.draftProjectSlides[state.activeProjectIndex]) || getSlideScopesList()[0] || "Transact Main";
      const baseTitle = (document.getElementById("newSlidePageTitleInput").value || "").trim() || targetScope;
      const pageCount = Math.min(50, Math.max(1, parseInt(document.getElementById("newSlidePageCountInput").value, 10) || 1));
      const existingInScope = state.draftProjectSlides.filter((s) => getSlideScopeName(s) === targetScope);
      const templateSlide = existingInScope[existingInScope.length - 1] || state.draftProjectSlides[state.activeProjectIndex];
      const startPageNum = existingInScope.length + 1;
      const createdBatch = [];
      for (let k = 0; k < pageCount; k++) {
        const pageLabel = pageCount > 1 ? `${baseTitle} (Page ${startPageNum + k})` : baseTitle;
        createdBatch.push({
          id: `proj-${Date.now()}-${k}`,
          scopeName: targetScope,
          projectName: pageLabel,
          vendorLine: templateSlide?.vendorLine || "Vendor: TBD | Implementer: TBD | PM: TBD",
          weekPeriod: templateSlide?.weekPeriod || "Weekly Status Update",
          contractSigned: templateSlide?.contractSigned || "TBD",
          kickOff: templateSlide?.kickOff || "TBD",
          kickSubNote: templateSlide?.kickSubNote || "FORMAL PROJECT KICK-OFF HELD",
          statusBanner: templateSlide?.statusBanner || "On track",
          contractDetails: templateSlide?.contractDetails || "Contract Period: TBD | Value: TBD",
          weeklyActivities: ["Enter weekly activity..."],
          plannedActivities: [{ activity: "Milestone 1", weight: "10%", actual: "0%", remark: "In progress" }],
          issueLog: [{ issue: "No issues logged", date: "-", owner: "-", status: "Open" }],
          nextWeekPlan: ["Enter next week plan..."],
          reasonForDeviation: ["On schedule"],
          escalations: ["None"],
          keyBlockers: ["None"],
          kpis: { cumPlan: "0%", cumActual: "0%", cumDeviation: "0%", weeklyPlan: "0%", weeklyActual: "0%", weeklyDeviation: "0%" }
        });
      }
      let insertIdx = state.draftProjectSlides.length;
      for (let i = state.draftProjectSlides.length - 1; i >= 0; i--) {
        if (getSlideScopeName(state.draftProjectSlides[i]) === targetScope) {
          insertIdx = i + 1;
          break;
        }
      }
      state.draftProjectSlides.splice(insertIdx, 0, ...createdBatch);
      state.activeProjectIndex = insertIdx;
      saveSlideDraftLocally(true);
      bootstrap.Modal.getInstance(modal)?.hide();
      renderProjectSlideDeck();
    });
  }
  const titleInp = document.getElementById("newSlidePageTitleInput");
  if (titleInp) {
    titleInp.value = defaultScope;
  }
  const countInp = document.getElementById("newSlidePageCountInput");
  if (countInp) {
    countInp.value = "1";
  }
  bootstrap.Modal.getOrCreateInstance(modal).show();
}
function renderProjectSlideDeck() {
  const tabsEl = document.getElementById("projectSlideTabs");
  const canvasEl = document.getElementById("activeProjectSlideCanvas");
  if (!tabsEl || !canvasEl) return;
  const editable = canCurrentUserEdit();
  const slidesList = getVisibleSlidesForCurrentUser();
  slidesList.forEach((sl) => normalizeProjectSlide(sl));
  const approvalBar = document.getElementById("slideApprovalBar");
  const statusBadge = document.getElementById("slideDraftStatusBadge");
  const infoText = document.getElementById("slideApprovalInfoText");
  const discardBtn = document.getElementById("discardSlideDraftBtn");
  if (approvalBar) approvalBar.classList.toggle("d-none", !editable);
  document.getElementById("importPptxLabel")?.classList.toggle("d-none", !editable);
  document.getElementById("addSlideOrScopeDropdownWrap")?.classList.toggle("d-none", !editable);
  document.getElementById("rearrangeSlidesBtn")?.classList.toggle("d-none", !editable || slidesList.length < 2);
  document.getElementById("deleteProjectSlideBtn")?.classList.toggle("d-none", !editable);
  if (editable && statusBadge && infoText) {
    if (state.hasUnpublishedSlideDraft) {
      statusBadge.className = "badge text-bg-warning text-dark";
      statusBadge.innerHTML = '<i class="bi bi-eye-slash-fill me-1"></i> Draft';
      infoText.textContent = "Unpublished edits — click Publish when ready.";
      discardBtn?.classList.remove("d-none");
    } else {
      statusBadge.className = "badge text-bg-success";
      statusBadge.innerHTML = '<i class="bi bi-check-circle-fill me-1"></i> Live';
      const approvedDate = state.slidesApprovalMeta?.approvedAt
        ? new Date(state.slidesApprovalMeta.approvedAt).toLocaleString([], { dateStyle: "short", timeStyle: "short" })
        : "";
      infoText.textContent = `Published (${approvedDate})`;
      discardBtn?.classList.add("d-none");
    }
  }
  if (state.activeProjectIndex >= slidesList.length) {
    state.activeProjectIndex = 0;
  }
  const allScopes = getUniqueSlideScopes(slidesList);
  if (state.activeSlideScope !== "__ALL__" && !allScopes.includes(state.activeSlideScope)) {
    state.activeSlideScope = "__ALL__";
  }
  // Populate Scope Dropdown Selector ("Scopes" short label)
  const scopeSelect = document.getElementById("projectSlideScopeSelect");
  if (scopeSelect) {
    scopeSelect.style.maxWidth = "155px";
    scopeSelect.innerHTML = "";
    const allOpt = document.createElement("option");
    allOpt.value = "__ALL__";
    allOpt.textContent = "Scopes";
    if (state.activeSlideScope === "__ALL__") allOpt.selected = true;
    scopeSelect.appendChild(allOpt);
    allScopes.forEach((scName) => {
      const count = slidesList.filter((s) => getSlideScopeName(s) === scName).length;
      const opt = document.createElement("option");
      opt.value = scName;
      opt.textContent = count > 0 ? `${scName} (${count}p)` : scName;
      if (state.activeSlideScope === scName) opt.selected = true;
      scopeSelect.appendChild(opt);
    });
  }
  // Build filtered page list for the active scope
  const scopedEntries = slidesList
    .map((proj, globalIdx) => ({ proj, globalIdx }))
    .filter(({ proj }) => state.activeSlideScope === "__ALL__" || getSlideScopeName(proj) === state.activeSlideScope);
  if (scopedEntries.length > 0 && !scopedEntries.some((e) => e.globalIdx === state.activeProjectIndex)) {
    state.activeProjectIndex = scopedEntries[0].globalIdx;
  }
  const posInScope = Math.max(0, scopedEntries.findIndex((e) => e.globalIdx === state.activeProjectIndex));
  const counterBadge = document.getElementById("slideDeckCounterBadge");
  if (counterBadge) {
    counterBadge.textContent = scopedEntries.length ? `Page ${posInScope + 1} / ${scopedEntries.length}` : "0 / 0";
  }
  const jumpSelect = document.getElementById("projectSlideJumpSelect");
  const activeDot = document.getElementById("activeSlideStatusDot");
  if (jumpSelect) {
    jumpSelect.innerHTML = "";
    scopedEntries.forEach(({ proj, globalIdx }, localIdx) => {
      const opt = document.createElement("option");
      opt.value = String(globalIdx);
      opt.textContent = `${localIdx + 1}. ${proj.projectName}`;
      if (globalIdx === state.activeProjectIndex) opt.selected = true;
      jumpSelect.appendChild(opt);
    });
  }
  if (activeDot && slidesList[state.activeProjectIndex]) {
    const activeColors = getStatusBadgeStyle(slidesList[state.activeProjectIndex].statusBanner);
    activeDot.style.backgroundColor = activeColors.bg;
  }
  const p = normalizeProjectSlide(slidesList[state.activeProjectIndex] || slidesList[0]);
  if (!p) return;
  const currentScopeName = getSlideScopeName(p);
  const pagesInCurrentScope = slidesList.filter((s) => getSlideScopeName(s) === currentScopeName);
  const pageNumInScope = Math.max(1, pagesInCurrentScope.indexOf(p) + 1);
  const totalScopesCount = allScopes.length;
  const badgeColors = getStatusBadgeStyle(p.statusBanner);
  const paddedPlanned = [...p.plannedActivities];
  while (paddedPlanned.length < 4) {
    paddedPlanned.push({ activity: "", weight: "", actual: "", remark: "", _empty: true });
  }
  const paddedIssues = [...p.issueLog];
  while (paddedIssues.length < 4) {
    paddedIssues.push({ issue: "", date: "", owner: "", status: "", _empty: true });
  }
  const hasMultiRowDev = p.kpiRows.filter((r) => r.devVal).length > 1;
  canvasEl.innerHTML = `
    <div class="ws-slide-scroll-frame">
    <div class="card ws-slide-deck-shell border-0 overflow-hidden bg-white ${editable ? "ws-slide-editable" : ""}">
      <div class="ws-slide-hero-banner px-4 py-3 text-white d-flex flex-nowrap align-items-center justify-content-between gap-3">
        <div class="d-flex align-items-center gap-3 flex-grow-1" style="min-width: 0;">
          <div class="cbe-logo-badge bg-white flex-shrink-0">
            ${getCbeLogoHtml(38)}
          </div>
          <div class="flex-grow-1" style="min-width: 0;">
            <div class="d-flex flex-nowrap align-items-center justify-content-between gap-3">
              <h4 class="fw-bold mb-0 text-white text-truncate" data-slide-field="projectName">${p.projectName}</h4>
            </div>
            <div class="d-flex flex-nowrap align-items-center justify-content-between gap-3 small mt-1">
              <span class="text-white-50 fw-medium" data-slide-field="vendorLine">${p.vendorLine}</span>
              <span class="text-white fw-medium text-nowrap flex-shrink-0" data-slide-field="weekPeriod">${p.weekPeriod}</span>
            </div>
          </div>
        </div>
        <div class="d-flex flex-column align-items-end gap-1" style="max-width: 58%;">
          <div class="ws-seven-scopes-strip mb-0 justify-content-end" id="sevenScopesStatusStrip">
            ${getSlideScopesList().map((scName) => {
              const stInfo = getSevenScopeStatuses(slidesList, p)[scName] || { label: "Pending", bg: "#e2e8f0", fg: "#334155" };
              const isCurrent = scName === currentScopeName;
              return `
                <div class="ws-scope-pill-card position-relative"
                     data-seven-scope="${scName}"
                     style="background-color: ${stInfo.bg}; color: ${stInfo.fg}; ${isCurrent ? "outline: 2px solid #f2c94c;" : ""}"
                     title="${editable ? `${scName}: ${stInfo.label} (click status to cycle Pending / On Track / At Risk / Off Track; click pencil to rename)` : `${scName}: ${stInfo.label}`}">
                  <div class="d-flex align-items-center justify-content-center gap-1">
                    <span class="fw-bold text-truncate" style="font-size: 0.68rem; max-width: 96px;" data-scope-label-text="${scName}">${String(scName || "").replace(/\s*\([^)]*\)/g, "").trim() || scName}</span>
                    ${editable ? `<i class="bi bi-pencil-fill opacity-75" data-rename-scope="${scName}" style="font-size: 0.54rem; cursor: pointer;" title="Rename scope"></i>` : ""}
                    ${editable ? `<i class="bi bi-x-circle-fill opacity-75" data-delete-scope="${scName}" style="font-size: 0.56rem; cursor: pointer;" title="Delete scope"></i>` : ""}
                  </div>
                  <div class="fw-semibold" style="font-size: 0.58rem; opacity: 0.92;">${stInfo.label}</div>
                </div>
              `;
            }).join("")}
          </div>
          ${
            editable
              ? `<span class="small opacity-75"><i class="bi bi-pencil-square"></i> Click any field to edit draft</span>`
              : ""
          }
        </div>
      </div>
      <div class="p-3 bg-white">
        ${
          editable
            ? `<div class="d-flex justify-content-end align-items-center gap-2 mb-2">
                <span class="small text-muted">Metric Rows (${p.kpiRows.length}):</span>
                <button type="button" id="addKpiMetricRowBtn" class="btn btn-sm btn-outline-cbe py-0 px-2" style="font-size: 0.75rem;">
                  <i class="bi bi-plus-lg"></i> Add Metric Row (e.g. YTD)
                </button>
                ${
                  p.kpiRows.length > 2
                    ? `<button type="button" id="removeKpiMetricRowBtn" class="btn btn-sm btn-outline-danger py-0 px-2" style="font-size: 0.75rem;">
                        <i class="bi bi-dash-lg"></i> Remove Last Row
                      </button>`
                    : ""
                }
              </div>`
            : ""
        }
        <div class="ws-slide-kpi-grid mb-3">
          <div class="h-100 p-2 px-3 d-flex flex-column justify-content-center ws-slide-kpi-card">
            <div class="small text-secondary fw-semibold mb-2">CONTRACT SIGNED</div>
            <div class="fs-5 fw-bold" style="color: #6f1d6c;" data-slide-field="contractSigned">${p.contractSigned}</div>
          </div>
          <div class="h-100 p-2 px-3 d-flex flex-column justify-content-center ws-slide-kpi-card">
            <div class="small text-secondary fw-semibold mb-1">KICK-OFF</div>
            <div class="fs-5 fw-bold" style="color: #6f1d6c;" data-slide-field="kickOff">${p.kickOff}</div>
            <div class="fw-bold text-secondary mt-1" style="font-size: 0.72rem;" data-slide-field="kickSubNote">${p.kickSubNote || "FORMAL PROJECT KICK-OFF HELD"}</div>
          </div>
          <div class="h-100 p-2 px-3 d-flex flex-column justify-content-center gap-1 ws-slide-kpi-card">
            ${p.kpiRows
              .map(
                (r, idx) => `
              <div class="ws-slide-kpi-row d-flex justify-content-between align-items-center gap-2">
                <span class="text-secondary fw-semibold" style="font-size: 0.72rem; line-height: 1.15; min-width: 0;" data-krow-idx="${idx}" data-krow-key="planLabel">${r.planLabel}</span>
                <span class="fw-bold text-nowrap" style="font-size: 0.92rem; color: #6f1d6c; flex-shrink: 0;" data-krow-idx="${idx}" data-krow-key="planVal">${r.planVal}</span>
              </div>`
              )
              .join("")}
          </div>
          <div class="h-100 p-2 px-3 d-flex flex-column justify-content-center gap-1 ws-slide-kpi-card">
            ${p.kpiRows
              .map(
                (r, idx) => `
              <div class="ws-slide-kpi-row d-flex justify-content-between align-items-center gap-2">
                <span class="text-secondary fw-semibold" style="font-size: 0.72rem; line-height: 1.15; min-width: 0;" data-krow-idx="${idx}" data-krow-key="actualLabel">${r.actualLabel}</span>
                <span class="fw-bold text-nowrap" style="font-size: 0.92rem; color: #6f1d6c; flex-shrink: 0;" data-krow-idx="${idx}" data-krow-key="actualVal">${r.actualVal}</span>
              </div>`
              )
              .join("")}
          </div>
          <div class="h-100 p-2 px-3 d-flex flex-column justify-content-center gap-1 ws-slide-kpi-card">
            ${
              hasMultiRowDev
                ? p.kpiRows
                    .map(
                      (r, idx) => `
                    <div class="ws-slide-kpi-row d-flex justify-content-between align-items-center gap-2">
                      <span class="text-secondary fw-semibold" style="font-size: 0.72rem; line-height: 1.15; min-width: 0;" data-krow-idx="${idx}" data-krow-key="devLabel">${r.devLabel || "DEVIATION"}</span>
                      <span class="fw-bold text-end" style="font-size: 0.84rem; line-height: 1.15; color: #6f1d6c; max-width: 115px;" data-krow-idx="${idx}" data-krow-key="devVal">${r.devVal}</span>
                    </div>`
                    )
                    .join("")
                : `
                  <div class="ws-slide-kpi-row d-flex justify-content-between align-items-center gap-2">
                    <span class="text-secondary fw-semibold" style="font-size: 0.72rem;" data-krow-idx="0" data-krow-key="devLabel">${p.kpiRows[0]?.devLabel || "DEVIATION"}</span>
                    <span class="fw-bold text-danger text-end" style="font-size: 0.84rem; line-height: 1.2; max-width: 120px;" data-krow-idx="0" data-krow-key="devVal">${p.kpiRows[0]?.devVal || ""}</span>
                  </div>
                `
            }
          </div>
        </div>
        <div class="ws-slide-tables-grid mb-3">
          <div>
            <div class="d-flex justify-content-between align-items-center mb-1">
              <h6 class="fw-bold mb-0" style="color: #d96b00;">WEEKLY ACTIVITIES</h6>
              ${editable ? `<button type="button" class="btn btn-sm btn-outline-cbe py-0 px-2" id="addPlannedActBtn">+ Add Row</button>` : ""}
            </div>
            <table class="table table-bordered align-middle mb-0 small bg-white" style="border-color: #c8b6d0;">
              <thead style="background-color: #6f1d6c; color: #ffffff;">
                <tr>
                  <th class="py-2" style="background-color: #6f1d6c; color: #ffffff;">PLANNED ACTIVITIES</th>
                  <th class="py-2 text-center" style="width: 78px; background-color: #6f1d6c; color: #ffffff;">WEIGHT</th>
                  <th class="py-2 text-center" style="width: 78px; background-color: #6f1d6c; color: #ffffff;">ACTUAL</th>
                  <th class="py-2" style="width: 108px; background-color: #6f1d6c; color: #ffffff;">REMARK</th>
                  ${editable ? `<th class="py-2" style="width: 32px; background-color: #6f1d6c; color: #ffffff;"></th>` : ""}
                </tr>
              </thead>
              <tbody>
                ${paddedPlanned
                  .map(
                    (row, i) => `
                  <tr style="height: 36px;">
                    <td data-plan-idx="${i}" data-plan-key="activity">${row.activity}</td>
                    <td class="text-center" data-plan-idx="${i}" data-plan-key="weight">${row.weight}</td>
                    <td class="text-center" data-plan-idx="${i}" data-plan-key="actual">${row.actual}</td>
                    <td data-plan-idx="${i}" data-plan-key="remark">${row.remark}</td>
                    ${
                      editable
                        ? `<td class="text-center">${
                            i < p.plannedActivities.length
                              ? `<button type="button" class="btn btn-link btn-sm text-danger p-0" data-del-plan="${i}"><i class="bi bi-trash"></i></button>`
                              : ""
                          }</td>`
                        : ""
                    }
                  </tr>`
                  )
                  .join("")}
              </tbody>
            </table>
          </div>
          <div>
            <div class="d-flex justify-content-between align-items-center mb-1">
              <h6 class="fw-bold mb-0" style="color: #d96b00;">ISSUE LOG</h6>
              ${editable ? `<button type="button" class="btn btn-sm btn-outline-danger py-0 px-2" id="addIssueRowBtn">+ Add Issue</button>` : ""}
            </div>
            <table class="table table-bordered align-middle mb-0 small bg-white text-center" style="border-color: #c8b6d0;">
              <thead style="background-color: #6f1d6c; color: #ffffff;">
                <tr>
                  <th class="py-2 text-start" style="background-color: #6f1d6c; color: #ffffff;">LIST OF ISSUE</th>
                  <th class="py-2" style="width: 105px; background-color: #6f1d6c; color: #ffffff;">DATE REPORTED</th>
                  <th class="py-2" style="width: 112px; background-color: #6f1d6c; color: #ffffff;">RESPONSIBLE PERSON</th>
                  <th class="py-2" style="width: 90px; background-color: #6f1d6c; color: #ffffff;">STATUS</th>
                  ${editable ? `<th class="py-2" style="width: 32px; background-color: #6f1d6c; color: #ffffff;"></th>` : ""}
                </tr>
              </thead>
              <tbody>
                ${paddedIssues
                  .map(
                    (iss, i) => `
                  <tr style="height: 36px;">
                    <td class="text-start" data-iss-idx="${i}" data-iss-key="issue">${iss.issue}</td>
                    <td data-iss-idx="${i}" data-iss-key="date">${iss.date}</td>
                    <td data-iss-idx="${i}" data-iss-key="owner">${iss.owner}</td>
                    <td data-iss-idx="${i}" data-iss-key="status">${iss.status}</td>
                    ${
                      editable
                        ? `<td class="text-center">${
                            i < p.issueLog.length
                              ? `<button type="button" class="btn btn-link btn-sm text-danger p-0" data-del-iss="${i}"><i class="bi bi-trash"></i></button>`
                              : ""
                          }</td>`
                        : ""
                    }
                  </tr>`
                  )
                  .join("")}
              </tbody>
            </table>
          </div>
        </div>
        <div class="ws-slide-quads-grid">
          <div class="p-2 px-3 h-100" style="background-color: #fdf3f2; border: 1px solid #e5b8b5; min-height: 150px;">
            <div class="d-flex justify-content-between align-items-center mb-2">
              <div class="fw-bold small" style="color: #8c2d7a;">REASON FOR DEVIATION</div>
              ${editable ? `<button type="button" class="btn btn-link btn-sm p-0 text-decoration-none" data-add-arr="reasonForDeviation">+ Add</button>` : ""}
            </div>
            <ul class="small mb-0 ps-3 vstack gap-1">
              ${p.reasonForDeviation
                .map(
                  (x, i) => `
                <li class="d-flex justify-content-between align-items-start gap-1">
                  <span class="flex-grow-1" data-arr="reasonForDeviation" data-idx="${i}">${x}</span>
                  ${editable ? `<button type="button" class="btn btn-link btn-sm text-danger p-0" data-del-arr="reasonForDeviation" data-idx="${i}"><i class="bi bi-x"></i></button>` : ""}
                </li>`
                )
                .join("")}
            </ul>
          </div>
          <div class="p-2 px-3 h-100" style="background-color: #f2f8f1; border: 1px solid #b7d7b4; min-height: 150px;">
            <div class="d-flex justify-content-between align-items-center mb-2">
              <div class="fw-bold small" style="color: #8c2d7a;">KEY BLOCKERS /CHALLENGES</div>
              ${editable ? `<button type="button" class="btn btn-link btn-sm p-0 text-decoration-none" data-add-arr="keyBlockers">+ Add</button>` : ""}
            </div>
            <ul class="small mb-0 ps-3 vstack gap-1">
              ${p.keyBlockers
                .map(
                  (x, i) => `
                <li class="d-flex justify-content-between align-items-start gap-1">
                  <span class="flex-grow-1" data-arr="keyBlockers" data-idx="${i}">${x}</span>
                  ${editable ? `<button type="button" class="btn btn-link btn-sm text-danger p-0" data-del-arr="keyBlockers" data-idx="${i}"><i class="bi bi-x"></i></button>` : ""}
                </li>`
                )
                .join("")}
            </ul>
          </div>
          <div class="p-2 px-3 h-100" style="background-color: #fdf3f2; border: 1px solid #e5b8b5; min-height: 150px;">
            <div class="d-flex justify-content-between align-items-center mb-2">
              <div class="fw-bold small" style="color: #8c2d7a;">ESCALATIONS</div>
              ${editable ? `<button type="button" class="btn btn-link btn-sm p-0 text-decoration-none" data-add-arr="escalations">+ Add</button>` : ""}
            </div>
            <ul class="small mb-0 ps-3 vstack gap-1">
              ${p.escalations
                .map(
                  (x, i) => `
                <li class="d-flex justify-content-between align-items-start gap-1">
                  <span class="flex-grow-1" data-arr="escalations" data-idx="${i}">${x}</span>
                  ${editable ? `<button type="button" class="btn btn-link btn-sm text-danger p-0" data-del-arr="escalations" data-idx="${i}"><i class="bi bi-x"></i></button>` : ""}
                </li>`
                )
                .join("")}
            </ul>
          </div>
          <div class="p-2 px-3 h-100" style="background-color: #f2f8f1; border: 1px solid #b7d7b4; min-height: 150px;">
            <div class="d-flex justify-content-between align-items-center mb-2">
              <div class="fw-bold small" style="color: #8c2d7a;">NEXT WEEK PLAN(INCLUDING BACK-LOG)</div>
              ${editable ? `<button type="button" class="btn btn-link btn-sm p-0 text-decoration-none" data-add-arr="nextWeekPlan">+ Add</button>` : ""}
            </div>
            <ul class="small mb-0 ps-3 vstack gap-1">
              ${p.nextWeekPlan
                .map(
                  (x, i) => `
                <li class="d-flex justify-content-between align-items-start gap-1">
                  <span class="flex-grow-1" data-arr="nextWeekPlan" data-idx="${i}">${x}</span>
                  ${editable ? `<button type="button" class="btn btn-link btn-sm text-danger p-0" data-del-arr="nextWeekPlan" data-idx="${i}"><i class="bi bi-x"></i></button>` : ""}
                </li>`
                )
                .join("")}
            </ul>
          </div>
        </div>
      </div>
      <div class="px-3 py-2 text-white small fw-medium" style="background-color: #6f1d6c;" data-slide-field="contractDetails">
        ${p.contractDetails}
      </div>
    </div>
    </div>
  `;
  if (editable) {
    const markDraftModified = () => {
      saveSlideDraftLocally(true);
      if (statusBadge && infoText) {
        statusBadge.className = "badge text-bg-warning text-dark";
        statusBadge.innerHTML = '<i class="bi bi-eye-slash-fill me-1"></i> Draft';
        infoText.textContent = "Unpublished edits — click Publish when ready.";
        discardBtn?.classList.remove("d-none");
      }
    };
    canvasEl.querySelectorAll("[data-rename-scope]")?.forEach((penEl) => {
      penEl.addEventListener("click", (e) => {
        e.stopPropagation();
        if (!editable) return;
        const oldSc = penEl.dataset.renameScope;
        const nextSc = prompt("Rename scope:", oldSc);
        if (nextSc && nextSc.trim() && nextSc.trim() !== oldSc) {
          renameSlideScope(oldSc, nextSc.trim());
          renderProjectSlideDeck();
        }
      });
    });
    canvasEl.querySelectorAll("[data-delete-scope]")?.forEach((delEl) => {
      delEl.addEventListener("click", (e) => {
        e.stopPropagation();
        if (!editable) return;
        deleteSlideScope(delEl.dataset.deleteScope);
      });
    });
    canvasEl.querySelectorAll("[data-seven-scope]")?.forEach((cardEl) => {
      cardEl.addEventListener("click", () => {
        const sc = cardEl.dataset.sevenScope;
        if (!sc) return;
        if (editable) {
          cycleSevenScopeStatus(sc);
        }
      });
    });
    document.getElementById("addKpiMetricRowBtn")?.addEventListener("click", () => {
      const labelSuffix = prompt("Metric row label (e.g. YTD or Q4):", "YTD");
      if (!labelSuffix || !labelSuffix.trim()) return;
      const clean = labelSuffix.trim().toUpperCase();
      p.kpiRows.splice(Math.max(1, p.kpiRows.length - 1), 0, {
        planLabel: `${clean} PLAN`,
        planVal: "0%",
        actualLabel: `${clean} ACTUAL`,
        actualVal: "0%",
        devLabel: "DEVIATION",
        devVal: "0%"
      });
      saveSlideDraftLocally(true);
      renderProjectSlideDeck();
    });
    document.getElementById("removeKpiMetricRowBtn")?.addEventListener("click", () => {
      if (p.kpiRows.length <= 2) return;
      p.kpiRows.splice(p.kpiRows.length - 2, 1);
      saveSlideDraftLocally(true);
      renderProjectSlideDeck();
    });
    canvasEl.querySelectorAll("[data-slide-field]").forEach((el) => {
      el.contentEditable = "true";
      el.addEventListener("blur", () => {
        const field = el.dataset.slideField;
        let val = el.textContent.trim();
        if (field === "statusBanner") {
          val = val.replace(/^OVERALL\s*\n?\s*/i, "").trim() || "ON TRACK";
        }
        if (p[field] !== val) {
          p[field] = val;
          if (field === "statusBanner" || field === "scopeName") {
            if (field === "scopeName") {
              registerCustomSlideScope(val);
              if (state.activeSlideScope !== "__ALL__") state.activeSlideScope = val || "Transact Main";
            }
            saveSlideDraftLocally(true);
            renderProjectSlideDeck();
          } else {
            markDraftModified();
          }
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
        while (p.plannedActivities.length <= idx) {
          p.plannedActivities.push({ activity: "", weight: "", actual: "", remark: "" });
        }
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
        while (p.issueLog.length <= idx) {
          p.issueLog.push({ issue: "", date: "", owner: "", status: "" });
        }
        if (p.issueLog[idx][el.dataset.issKey] !== el.textContent.trim()) {
          p.issueLog[idx][el.dataset.issKey] = el.textContent.trim();
          markDraftModified();
        }
      });
    });
    canvasEl.querySelectorAll("[data-krow-idx]").forEach((el) => {
      el.contentEditable = "true";
      el.addEventListener("blur", () => {
        const idx = Number(el.dataset.krowIdx);
        const key = el.dataset.krowKey;
        if (p.kpiRows[idx] && p.kpiRows[idx][key] !== el.textContent.trim()) {
          p.kpiRows[idx][key] = el.textContent.trim();
          p.kpis = {
            cumPlan: p.kpiRows[0]?.planVal || "0%",
            cumActual: p.kpiRows[0]?.actualVal || "0%",
            cumDeviation: p.kpiRows[0]?.devVal || "0%",
            weeklyPlan: p.kpiRows[p.kpiRows.length - 1]?.planVal || "0%",
            weeklyActual: p.kpiRows[p.kpiRows.length - 1]?.actualVal || "0%",
            weeklyDeviation: p.kpiRows[p.kpiRows.length - 1]?.devVal || "0%"
          };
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
    document.getElementById("addPlannedActBtn")?.addEventListener("click", () => {
      const activity = prompt("Planned Activity Name:");
      if (!activity || !activity.trim()) return;
      const weight = prompt("Weight (e.g. 0.28):", "0.10") || "";
      const actual = prompt("Actual (e.g. 0.08):", "0.00") || "";
      const remark = prompt("Remark (e.g. In progress / COMPLETED):", "In progress") || "In progress";
      p.plannedActivities.push({ activity: activity.trim(), weight, actual, remark });
      saveSlideDraftLocally(true);
      renderProjectSlideDeck();
    });
    document.getElementById("addIssueRowBtn")?.addEventListener("click", () => {
      const issue = prompt("Issue Description:");
      if (!issue || !issue.trim()) return;
      const date = prompt("Date Reported:", new Date().toLocaleDateString([], { month: "short", day: "2-digit", year: "numeric" })) || "";
      const owner = prompt("Responsible Person:", "CBE Team") || "";
      const status = prompt("Status (Open / In progress / Resolved):", "Open") || "Open";
      p.issueLog.push({ issue: issue.trim(), date, owner, status });
      saveSlideDraftLocally(true);
      renderProjectSlideDeck();
    });
  }
}
function openRearrangeSlidesModal() {
  if (!canCurrentUserEdit()) return;
  let modal = document.getElementById("rearrangeSlidesModal");
  if (!modal) {
    modal = document.createElement("div");
    modal.id = "rearrangeSlidesModal";
    modal.className = "modal fade";
    modal.tabIndex = -1;
    modal.innerHTML = `
      <div class="modal-dialog modal-lg modal-dialog-centered modal-dialog-scrollable">
        <div class="modal-content border-0 shadow-lg rounded-4 overflow-hidden">
          <div class="modal-header text-white" style="background: linear-gradient(125deg, #6f1d6c 0%, #4a1047 100%); border-bottom: 3px solid #c99a1e;">
            <h5 class="modal-title fw-bold">
              <i class="bi bi-arrow-down-up me-2" style="color: #f2c94c;"></i>Rearrange Status Slides
            </h5>
            <button type="button" class="btn-close btn-close-white" data-bs-dismiss="modal"></button>
          </div>
          <div class="modal-body p-3">
            <div class="d-flex flex-wrap align-items-center justify-content-between gap-2 mb-3 small text-muted">
              <span>Drag or use controls to reorder slide pages.</span>
              <button type="button" id="reverseAllSlidesOrderBtn" class="btn btn-sm btn-outline-cbe rounded-pill px-3">
                <i class="bi bi-arrow-repeat"></i> Reverse All Order
              </button>
            </div>
            <div id="rearrangeSlidesList" class="vstack gap-2"></div>
          </div>
          <div class="modal-footer bg-light py-2">
            <button type="button" class="btn btn-sm btn-cbe-primary rounded-pill px-4 fw-semibold" data-bs-dismiss="modal">
              Done
            </button>
          </div>
        </div>
      </div>
    `;
    document.body.appendChild(modal);
    document.getElementById("reverseAllSlidesOrderBtn")?.addEventListener("click", () => {
      const activeObj = state.draftProjectSlides[state.activeProjectIndex];
      state.draftProjectSlides.reverse();
      state.activeProjectIndex = Math.max(0, state.draftProjectSlides.indexOf(activeObj));
      saveSlideDraftLocally(true);
      renderRearrangeSlidesList();
      renderProjectSlideDeck();
    });
  }
  renderRearrangeSlidesList();
  bootstrap.Modal.getOrCreateInstance(modal).show();
}
function renderRearrangeSlidesList() {
  const listEl = document.getElementById("rearrangeSlidesList");
  if (!listEl) return;
  const slides = state.draftProjectSlides;
  const total = slides.length;
  let dragFromIdx = null;
  const moveSlide = (fromIdx, toIdx) => {
    if (fromIdx === toIdx || fromIdx < 0 || toIdx < 0 || fromIdx >= total || toIdx >= total) return;
    const activeObj = slides[state.activeProjectIndex];
    const [moved] = slides.splice(fromIdx, 1);
    slides.splice(toIdx, 0, moved);
    state.activeProjectIndex = Math.max(0, slides.indexOf(activeObj));
    saveSlideDraftLocally(true);
    renderRearrangeSlidesList();
    renderProjectSlideDeck();
  };
  listEl.innerHTML = "";
  slides.forEach((proj, idx) => {
    const stColors = getStatusBadgeStyle(proj.statusBanner);
    const row = document.createElement("div");
    row.className = "ws-rearrange-item p-2 px-3 d-flex flex-wrap align-items-center justify-content-between gap-2";
    row.draggable = true;
    row.addEventListener("dragstart", () => {
      dragFromIdx = idx;
      row.style.opacity = "0.5";
    });
    row.addEventListener("dragend", () => {
      row.style.opacity = "1";
    });
    row.addEventListener("dragover", (e) => {
      e.preventDefault();
    });
    row.addEventListener("drop", (e) => {
      e.preventDefault();
      if (dragFromIdx !== null && dragFromIdx !== idx) {
        moveSlide(dragFromIdx, idx);
      }
    });
    const posOptions = Array.from({ length: total }, (_, i) =>
      `<option value="${i}" ${i === idx ? "selected" : ""}>#${i + 1}</option>`
    ).join("");
    row.innerHTML = `
      <div class="d-flex align-items-center gap-2 flex-grow-1" style="min-width: 220px;">
        <i class="bi bi-grip-vertical text-muted" style="cursor: grab;" title="Drag to reorder"></i>
        <select class="form-select form-select-sm fw-bold" style="width: 72px;" data-pos-select="${idx}" title="Move directly to position">
          ${posOptions}
        </select>
        <span class="ws-status-dot" style="background-color: ${stColors.bg};"></span>
        <div class="fw-semibold small text-dark text-truncate flex-grow-1">${proj.projectName}</div>
      </div>
      <div class="d-flex align-items-center gap-1 flex-shrink-0">
        <button type="button" class="btn btn-sm btn-outline-secondary py-0 px-2" data-move-first="${idx}" ${idx === 0 ? "disabled" : ""} title="Move to First (#1)">
          First
        </button>
        <button type="button" class="btn btn-sm btn-outline-secondary py-0 px-2" data-move-up="${idx}" ${idx === 0 ? "disabled" : ""} title="Move Up">
          <i class="bi bi-arrow-up"></i>
        </button>
        <button type="button" class="btn btn-sm btn-outline-secondary py-0 px-2" data-move-down="${idx}" ${idx === total - 1 ? "disabled" : ""} title="Move Down">
          <i class="bi bi-arrow-down"></i>
        </button>
        <button type="button" class="btn btn-sm btn-outline-secondary py-0 px-2" data-move-last="${idx}" ${idx === total - 1 ? "disabled" : ""} title="Move to Last (#${total})">
          Last
        </button>
      </div>
    `;
    row.querySelector("[data-pos-select]")?.addEventListener("change", (e) => {
      moveSlide(idx, parseInt(e.target.value, 10));
    });
    row.querySelector("[data-move-first]")?.addEventListener("click", () => moveSlide(idx, 0));
    row.querySelector("[data-move-up]")?.addEventListener("click", () => moveSlide(idx, idx - 1));
    row.querySelector("[data-move-down]")?.addEventListener("click", () => moveSlide(idx, idx + 1));
    row.querySelector("[data-move-last]")?.addEventListener("click", () => moveSlide(idx, total - 1));
    listEl.appendChild(row);
  });
}
async function getLogoDataUrlForPptx() {
  if (state.cbeLogoDataUrl && state.cbeLogoDataUrl.startsWith("data:image")) {
    return state.cbeLogoDataUrl;
  }
  try {
    const res = await fetch("./cbe-logo.png");
    if (!res.ok) return null;
    const blob = await res.blob();
    return await new Promise((resolve) => {
      const reader = new FileReader();
      reader.onloadend = () => resolve(reader.result);
      reader.readAsDataURL(blob);
    });
  } catch (_) {
    return null;
  }
}
async function exportOfficialCbeSlidesPptx() {
  if (!window.PptxGenJS) {
    alert("PowerPoint library is still loading. Please try again in 2 seconds.");
    return;
  }
  const slidesToExport = getVisibleSlidesForCurrentUser();
  const logoData = await getLogoDataUrlForPptx();
  const pptx = new window.PptxGenJS();
  pptx.layout = "LAYOUT_WIDE";
  const CBE_PURPLE = "6F1D6C";
  const CBE_GOLD = "A88938";
  const CBE_LAVENDER = "EFE4F2";
  const CBE_ORANGE = "D96B00";
  const ROSE_BG = "FDF3F2";
  const ROSE_BORDER = "E5B8B5";
  const MINT_BG = "F2F8F1";
  const MINT_BORDER = "B7D7B4";
  slidesToExport.forEach((rawSlide) => {
    const p = normalizeProjectSlide(rawSlide);
    const slide = pptx.addSlide();
    slide.background = { color: "FFFFFF" };
    const currentScopeName = getSlideScopeName(p);
    // Purple hero banner + gold bottom rule
    slide.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: 13.333, h: 0.96, fill: { color: CBE_PURPLE } });
    slide.addShape(pptx.ShapeType.rect, { x: 0, y: 0.96, w: 13.333, h: 0.06, fill: { color: CBE_GOLD } });
    if (logoData) {
      slide.addImage({ data: logoData, x: 0.28, y: 0.12, w: 0.72, h: 0.72 });
    }
    // Scope status pills on the right side of the purple hero banner (matching portal view)
    const sevenMap = getSevenScopeStatuses(slidesToExport, p);
    const allSlideScopes = getSlideScopesList();
    const totalScopeBoxes = Math.max(1, allSlideScopes.length);
    const maxStripW = 6.35;
    const scopeGap = 0.08;
    const scopeBoxW = Math.min(1.38, Math.max(0.76, (maxStripW - scopeGap * (totalScopeBoxes - 1)) / totalScopeBoxes));
    const stripTotalW = totalScopeBoxes * scopeBoxW + (totalScopeBoxes - 1) * scopeGap;
    const stripStartX = 13.333 - 0.28 - stripTotalW;
    const leftTitleMaxW = Math.max(4.4, stripStartX - 1.25);
    slide.addText(p.projectName || "", {
      x: 1.12,
      y: 0.10,
      w: leftTitleMaxW,
      h: 0.44,
      fontSize: 19,
      bold: true,
      color: "FFFFFF",
      margin: 0
    });
    const vendorClean = String(p.vendorLine || "").replace(/\s+/g, " ").trim();
    const weekClean = String(p.weekPeriod || "").replace(/\s+/g, " ").trim();
    const subMetaLine = weekClean ? `${vendorClean}   |   ${weekClean}` : vendorClean;
    slide.addText(subMetaLine, {
      x: 1.12,
      y: 0.56,
      w: leftTitleMaxW,
      h: 0.30,
      fontSize: 9.8,
      color: "F3E5F5",
      margin: 0
    });
    allSlideScopes.forEach((scName, sIdx) => {
      const sInfo = sevenMap[scName] || { label: "Pending", pptFill: "E2E8F0", pptColor: "334155" };
      const sx = stripStartX + sIdx * (scopeBoxW + scopeGap);
      const cleanScopeLabel = String(scName || "").replace(/\s*\([^)]*\)/g, "").trim() || scName;
      const isCurrent = scName === currentScopeName;
      slide.addShape(pptx.ShapeType.rect, {
        x: sx,
        y: 0.21,
        w: scopeBoxW,
        h: 0.54,
        fill: { color: sInfo.pptFill },
        line: isCurrent ? { color: "F2C94C", width: 1.5 } : { color: sInfo.pptFill, width: 0 }
      });
      slide.addText(
        [
          { text: cleanScopeLabel + "\n", options: { fontSize: totalScopeBoxes > 5 ? 7.5 : 8.5, bold: true, color: sInfo.pptColor } },
          { text: sInfo.label || "Pending", options: { fontSize: totalScopeBoxes > 5 ? 6.8 : 7.5, bold: false, color: sInfo.pptColor } }
        ],
        {
          x: sx,
          y: 0.21,
          w: scopeBoxW,
          h: 0.54,
          align: "center",
          valign: "middle",
          margin: 1
        }
      );
    });
    const rowsCount = p.kpiRows.length;
    const cardY = 1.16;
    const cardH = rowsCount >= 3 ? 1.40 : 1.28;
    const cardsSpec = [
      { x: 0.28, w: 2.34 },
      { x: 2.74, w: 2.40 },
      { x: 5.26, w: 2.58 },
      { x: 7.96, w: 2.58 },
      { x: 10.66, w: 2.39 }
    ];
    cardsSpec.forEach((c) => {
      slide.addShape(pptx.ShapeType.rect, {
        x: c.x,
        y: cardY,
        w: c.w,
        h: cardH,
        fill: { color: CBE_LAVENDER }
      });
      slide.addShape(pptx.ShapeType.rect, {
        x: c.x,
        y: cardY,
        w: 0.11,
        h: cardH,
        fill: { color: CBE_GOLD }
      });
    });
    slide.addText("CONTRACT SIGNED", { x: 0.48, y: cardY + 0.10, w: 2.05, h: 0.24, fontSize: 9.2, bold: true, color: "555555", margin: 0 });
    slide.addText(p.contractSigned || "TBD", { x: 0.48, y: cardY + 0.44, w: 2.05, h: 0.42, fontSize: 15.5, bold: true, color: CBE_PURPLE, margin: 0 });
    slide.addText("KICK-OFF", { x: 2.94, y: cardY + 0.10, w: 2.12, h: 0.24, fontSize: 9.2, bold: true, color: "555555", margin: 0 });
    slide.addText(p.kickOff || "TBD", { x: 2.94, y: cardY + 0.38, w: 2.12, h: 0.40, fontSize: 15.5, bold: true, color: CBE_PURPLE, margin: 0 });
    slide.addText(p.kickSubNote || "FORMAL PROJECT KICK-OFF HELD", {
      x: 2.94,
      y: cardY + 0.84,
      w: 2.12,
      h: 0.32,
      fontSize: 8.0,
      bold: true,
      color: "555555",
      margin: 0
    });
    const rowStep = cardH / rowsCount;
    const labelFontSize = rowsCount >= 3 ? 8.0 : 8.8;
    const valFontSize = rowsCount >= 3 ? 12.0 : 14.0;
    const hasMultiRowDev = p.kpiRows.filter((r) => r.devVal).length > 1;
    p.kpiRows.forEach((r, idx) => {
      const ry = cardY + idx * rowStep + 0.06;
      slide.addText(r.planLabel || "", { x: 5.44, y: ry, w: 1.32, h: rowStep - 0.08, fontSize: labelFontSize, bold: true, color: "555555", valign: "middle", margin: 0 });
      slide.addText(r.planVal || "", { x: 6.76, y: ry, w: 1.00, h: rowStep - 0.08, fontSize: valFontSize, bold: true, color: CBE_PURPLE, align: "right", valign: "middle", margin: 0 });
      slide.addText(r.actualLabel || "", { x: 8.14, y: ry, w: 1.32, h: rowStep - 0.08, fontSize: labelFontSize, bold: true, color: "555555", valign: "middle", margin: 0 });
      slide.addText(r.actualVal || "", { x: 9.46, y: ry, w: 1.00, h: rowStep - 0.08, fontSize: valFontSize, bold: true, color: CBE_PURPLE, align: "right", valign: "middle", margin: 0 });
      if (hasMultiRowDev) {
        slide.addText(r.devLabel || "DEVIATION", { x: 10.84, y: ry, w: 1.22, h: rowStep - 0.08, fontSize: labelFontSize, bold: true, color: "555555", valign: "middle", margin: 0 });
        slide.addText(r.devVal || "", { x: 12.06, y: ry, w: 0.92, h: rowStep - 0.08, fontSize: valFontSize, bold: true, color: CBE_PURPLE, align: "right", valign: "middle", margin: 0 });
      }
    });
    if (!hasMultiRowDev) {
      slide.addText(p.kpiRows[0]?.devLabel || "DEVIATION", { x: 10.84, y: cardY + 0.10, w: 2.12, h: 0.26, fontSize: 9.2, bold: true, color: "555555", margin: 0 });
      slide.addText(p.kpiRows[0]?.devVal || "0%", {
        x: 10.84,
        y: cardY + 0.42,
        w: 2.12,
        h: 0.82,
        fontSize: 10.0,
        bold: true,
        color: "D90000",
        valign: "top",
        margin: 0
      });
    }
    const titleY = cardY + cardH + 0.14;
    const tableY = titleY + 0.30;
    slide.addText("WEEKLY ACTIVITIES", { x: 0.28, y: titleY, w: 5.8, h: 0.28, fontSize: 11.5, bold: true, color: CBE_ORANGE, margin: 0 });
    slide.addText("ISSUE LOG", { x: 6.38, y: titleY, w: 6.6, h: 0.28, fontSize: 11.5, bold: true, color: CBE_ORANGE, margin: 0 });
    const normalizeCellText = (txt) => String(txt || "").replace(/\s+/g, " ").trim();
    const paddedPlanned = [...p.plannedActivities];
    while (paddedPlanned.length < 4) {
      paddedPlanned.push({ activity: "", weight: "", actual: "", remark: "" });
    }
    const planTableRows = [
      [
        { text: "PLANNED ACTIVITIES", options: { bold: true, color: "FFFFFF", fill: CBE_PURPLE, align: "left" } },
        { text: "WEIGHT", options: { bold: true, color: "FFFFFF", fill: CBE_PURPLE, align: "center" } },
        { text: "ACTUAL", options: { bold: true, color: "FFFFFF", fill: CBE_PURPLE, align: "center" } },
        { text: "REMARK", options: { bold: true, color: "FFFFFF", fill: CBE_PURPLE, align: "left" } }
      ],
      ...paddedPlanned.slice(0, 6).map((r) => [
        { text: normalizeCellText(r.activity), options: { align: "left" } },
        { text: normalizeCellText(r.weight), options: { align: "center" } },
        { text: normalizeCellText(r.actual), options: { align: "center" } },
        { text: normalizeCellText(r.remark), options: { align: "left" } }
      ])
    ];
    slide.addTable(planTableRows, {
      x: 0.28,
      y: tableY,
      w: 5.9,
      rowH: 0.35,
      fontSize: 8.8,
      color: "222222",
      border: { pt: 0.5, color: "C8B6D0" },
      colW: [2.75, 0.9, 0.9, 1.35]
    });
    const paddedIssues = [...p.issueLog];
    while (paddedIssues.length < 4) {
      paddedIssues.push({ issue: "", date: "", owner: "", status: "" });
    }
    const issueTableRows = [
      [
        { text: "LIST OF ISSUE", options: { bold: true, color: "FFFFFF", fill: CBE_PURPLE, align: "center" } },
        { text: "DATE REPORTED", options: { bold: true, color: "FFFFFF", fill: CBE_PURPLE, align: "center" } },
        { text: "RESPONSIBLE PERSON", options: { bold: true, color: "FFFFFF", fill: CBE_PURPLE, align: "center" } },
        { text: "STATUS", options: { bold: true, color: "FFFFFF", fill: CBE_PURPLE, align: "center" } }
      ],
      ...paddedIssues.slice(0, 6).map((iss) => [
        { text: normalizeCellText(iss.issue), options: { align: "left" } },
        { text: normalizeCellText(iss.date), options: { align: "center" } },
        { text: normalizeCellText(iss.owner), options: { align: "center" } },
        { text: normalizeCellText(iss.status), options: { align: "center" } }
      ])
    ];
    slide.addTable(issueTableRows, {
      x: 6.38,
      y: tableY,
      w: 6.67,
      rowH: 0.35,
      fontSize: 8.8,
      color: "222222",
      border: { pt: 0.5, color: "C8B6D0" },
      colW: [2.57, 1.35, 1.55, 1.2]
    });
    const cleanBullets = (arr) =>
      (arr || [])
        .map((s) => String(s || "").replace(/^[•§▪▸\s]+/, "").replace(/\s+/g, " ").trim())
        .filter(Boolean)
        .map((s) => `•  ${s}`)
        .join("\n");
    const quadY = 5.14;
    const quadH = 1.74;
    const quads = [
      { title: "REASON FOR DEVIATION", items: p.reasonForDeviation, x: 0.28, w: 3.12, fill: ROSE_BG, border: ROSE_BORDER },
      { title: "KEY BLOCKERS /CHALLENGES", items: p.keyBlockers, x: 3.52, w: 3.05, fill: MINT_BG, border: MINT_BORDER },
      { title: "ESCALATIONS", items: p.escalations, x: 6.69, w: 3.05, fill: ROSE_BG, border: ROSE_BORDER },
      { title: "NEXT WEEK PLAN(INCLUDING BACK-LOG)", items: p.nextWeekPlan, x: 9.86, w: 3.19, fill: MINT_BG, border: MINT_BORDER }
    ];
    quads.forEach((q) => {
      slide.addShape(pptx.ShapeType.rect, {
        x: q.x,
        y: quadY,
        w: q.w,
        h: quadH,
        fill: { color: q.fill },
        line: { color: q.border, width: 1 }
      });
      slide.addText(q.title, {
        x: q.x + 0.12,
        y: quadY + 0.08,
        w: q.w - 0.24,
        h: 0.28,
        fontSize: 9,
        bold: true,
        color: "8C2D7A",
        margin: 0
      });
      slide.addText(cleanBullets(q.items), {
        x: q.x + 0.12,
        y: quadY + 0.38,
        w: q.w - 0.24,
        h: quadH - 0.46,
        fontSize: 8.8,
        color: "111111",
        valign: "top",
        margin: 0
      });
    });
    slide.addShape(pptx.ShapeType.rect, {
      x: 0,
      y: 7.05,
      w: 13.333,
      h: 0.45,
      fill: { color: CBE_PURPLE }
    });
    slide.addText(normalizeCellText(p.contractDetails), {
      x: 0.28,
      y: 7.1,
      w: 12.7,
      h: 0.34,
      fontSize: 10.5,
      bold: true,
      color: "FFFFFF",
      margin: 0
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
    pptBtn.className = "btn btn-sm ws-btn-pill ws-btn-gold shadow-sm";
    pptBtn.title = "Open Draft Slide Editor to modify and approve weekly PowerPoint report";
    pptBtn.innerHTML = '<i class="bi bi-pencil-square"></i> Slides';
  } else {
    pptBtn.className = "btn btn-sm ws-btn-pill ws-btn-soft-cbe";
    pptBtn.title = "View Manager-approved Weekly Project Status Slides";
    pptBtn.innerHTML = '<i class="bi bi-easel2-fill"></i> Slides';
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
  pptBtn.innerHTML = '<i class="bi bi-easel2-fill"></i> Slides';
  pptBtn.addEventListener("click", () => {
    renderProjectSlideDeck();
    switchToPortalTab("projectSlidesSection");
    window.scrollTo({ top: 0, behavior: "smooth" });
  });
  exportExcelBtn.insertAdjacentElement("afterend", pptBtn);
  exportExcelBtn.classList.add("d-none");
  exportExcelBtn.style.setProperty("display", "none", "important");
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
  const adminBar = document.getElementById("adminToolbar");
  const addRowBtn = document.getElementById("addRowBtn");
  const addSheetBtn = document.getElementById("addSheetBtn");
  const uploadLabel = document.querySelector('label[for="excelFileInput"]');
  const publishBtn = document.getElementById("publishCloudBtn");
  if (!adminBar || !publishBtn || document.getElementById("sheetsColumnsMenuWrap")) return;
  if (addRowBtn) addRowBtn.classList.add("d-none");
  if (addSheetBtn) addSheetBtn.classList.add("d-none");
  // Ensure #adminToolbar stays one clean horizontal scroll row on both PC and phone
  adminBar.classList.remove("flex-wrap");
  adminBar.classList.add("ws-hscroll-toolbar", "align-items-center");
  // Unwrap any inner flex wrapper divs inside #adminToolbar so all buttons/menus are direct flex children
  Array.from(adminBar.querySelectorAll("div")).forEach((innerDiv) => {
    if (innerDiv.id === "sheetsColumnsMenuWrap" || innerDiv.closest("#sheetsColumnsMenuWrap")) return;
    while (innerDiv.firstChild) {
      adminBar.insertBefore(innerDiv.firstChild, innerDiv);
    }
    innerDiv.remove();
  });
  if (uploadLabel) {
    uploadLabel.className = "btn btn-sm ws-btn-pill ws-btn-soft-cbe mb-0";
    adminBar.insertBefore(uploadLabel, adminBar.firstChild);
  }
  const menuWrap = document.createElement("div");
  menuWrap.id = "sheetsColumnsMenuWrap";
  menuWrap.className = "dropdown d-inline-flex";
  menuWrap.innerHTML = `
    <button type="button" class="btn btn-sm ws-btn-pill ws-btn-soft-cbe dropdown-toggle" data-bs-toggle="dropdown" aria-expanded="false">
      <i class="bi bi-table"></i> Sheets &amp; Columns
    </button>
    <ul class="dropdown-menu shadow-lg border rounded-3 py-1" style="min-width: 220px; max-height: 260px; overflow-y: auto; font-size: 0.83rem; z-index: 1080 !important;">
      <li>
        <button type="button" id="menuNewSheetBtn" class="dropdown-item d-flex align-items-center gap-2 py-1">
          <i class="bi bi-folder-plus" style="color: #6f1d6c;"></i> New Sheet Tab
        </button>
      </li>
      <li>
        <button type="button" id="manualExcelBtn" class="dropdown-item d-flex align-items-center gap-2 py-1">
          <i class="bi bi-file-earmark-spreadsheet" style="color: #6f1d6c;"></i> Create Manual Excel
        </button>
      </li>
      <li>
        <button type="button" id="addColumnBtn" class="dropdown-item d-flex align-items-center gap-2 py-1">
          <i class="bi bi-layout-three-columns" style="color: #6f1d6c;"></i> + Add Column
        </button>
      </li>
      <li>
        <button type="button" id="loadSampleBtn" class="dropdown-item d-flex align-items-center gap-2 py-1">
          <i class="bi bi-arrow-counterclockwise text-secondary"></i> Load Sample Plan
        </button>
      </li>
      <li><hr class="dropdown-divider my-1"></li>
      <li>
        <button type="button" id="delColumnBtn" class="dropdown-item d-flex align-items-center gap-2 py-1 text-danger">
          <i class="bi bi-dash-square"></i> Delete Column
        </button>
      </li>
      <li>
        <button type="button" id="deleteSheetBtn" class="dropdown-item d-flex align-items-center gap-2 py-1 text-danger">
          <i class="bi bi-folder-x"></i> Delete Current Sheet
        </button>
      </li>
    </ul>
  `;
  if (uploadLabel) {
    uploadLabel.insertAdjacentElement("afterend", menuWrap);
  } else {
    adminBar.prepend(menuWrap);
  }
  const menuBtnEl = menuWrap.querySelector('[data-bs-toggle="dropdown"]');
  if (menuBtnEl && window.bootstrap?.Dropdown) {
    window.bootstrap.Dropdown.getOrCreateInstance(menuBtnEl, { popperConfig: { strategy: "fixed" } });
  }
  document.getElementById("menuNewSheetBtn")?.addEventListener("click", () => {
    document.getElementById("addSheetBtn")?.click();
  });
  document.getElementById("manualExcelBtn")?.addEventListener("click", openManualExcelBuilderModal);
  document.getElementById("addColumnBtn")?.addEventListener("click", openAddColumnModal);
  document.getElementById("loadSampleBtn")?.addEventListener("click", () => {
    state.sheets["Program Plan"] = getDefaultStarterWorkbook()["Program Plan"];
    state.activeSheet = "Program Plan";
    state.collapsedNodes.clear();
    _defaultCollapsedSheets.delete(state.activeSheet);
    markUnsaved(true);
    renderWorkspace();
  });
  document.getElementById("deleteSheetBtn")?.addEventListener("click", () => {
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
    const deletedName = state.activeSheet;
    if (!Array.isArray(state.deletedSheets)) state.deletedSheets = [];
    if (!state.deletedSheets.some((d) => d.toLowerCase() === deletedName.toLowerCase())) {
      state.deletedSheets.push(deletedName);
      localStorage.setItem("weeklysync_deleted_sheets", JSON.stringify(state.deletedSheets));
    }
    delete state.sheets[deletedName];
    state.activeSheet = Object.keys(state.sheets)[0];
    state.collapsedNodes.clear();
    _defaultCollapsedSheets.delete(state.activeSheet);
    markUnsaved(true);
    renderWorkspace();
  });
  document.getElementById("delColumnBtn")?.addEventListener("click", () => {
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
  publishBtn.className = "btn btn-sm btn-success ws-btn-pill shadow-sm ms-auto";
  if (!document.getElementById("discardWorkspaceChangesBtn")) {
    const discardBtn = document.createElement("button");
    discardBtn.type = "button";
    discardBtn.id = "discardWorkspaceChangesBtn";
    discardBtn.className = "btn btn-sm ws-btn-pill ws-btn-soft-danger";
    discardBtn.disabled = !state.hasUnsavedChanges;
    discardBtn.title = "Discard unsaved edits and revert to last published cloud state";
    discardBtn.innerHTML = '<i class="bi bi-arrow-counterclockwise"></i> Discard';
    discardBtn.addEventListener("click", discardUnsavedWorkspaceChanges);
    publishBtn.insertAdjacentElement("beforebegin", discardBtn);
  }
}
async function discardUnsavedWorkspaceChanges() {
  if (!canCurrentUserEdit()) return;
  if (!confirm("Discard all unsaved edits and revert to the last published version?")) return;
  const btn = document.getElementById("discardWorkspaceChangesBtn");
  if (btn) {
    btn.disabled = true;
    btn.innerHTML = '<span class="spinner-border spinner-border-sm me-1"></span> Reverting...';
  }
  try {
    state.hasUnsavedChanges = false;
    state.collapsedNodes.clear();
    _defaultCollapsedSheets.clear();
    let restored = false;
    try {
      const fbState = await fetchPortalStateFromFirestore();
      if (fbState && fbState.sheets && Object.keys(fbState.sheets).length > 0) {
        applyRemoteWorkbook(fbState);
        restored = true;
      }
    } catch (e) {
      console.warn("Firestore revert fallback:", e);
    }
    if (!restored) {
      restored = await fetchLatestFromJavaBackend(true, 1);
    }
    if (!restored && state.lastPublishedSnapshot) {
      state.sheets = cloneData(state.lastPublishedSnapshot.sheets);
      state.milestoneTracker = cloneData(state.lastPublishedSnapshot.milestoneTracker);
      state.execBrief = state.lastPublishedSnapshot.execBrief;
      state.meeting = cloneData(state.lastPublishedSnapshot.meeting);
      saveMilestoneTrackerLocal();
      localStorage.setItem("weeklysync_exec_brief", state.execBrief);
      if (state.meeting) localStorage.setItem("weeklysync_meeting", JSON.stringify(state.meeting));
      else localStorage.removeItem("weeklysync_meeting");
      renderExecBrief();
      renderMeetingCard();
      if (!state.sheets[state.activeSheet]) {
        state.activeSheet = Object.keys(state.sheets)[0];
      }
      renderWorkspace();
    }
    markUnsaved(false);
  } finally {
    if (btn) {
      btn.innerHTML = '<i class="bi bi-arrow-counterclockwise"></i> Discard Changes';
      btn.disabled = !state.hasUnsavedChanges;
    }
  }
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
                <input type="text" id="manualColsInput" class="form-control" value="Task Name, Duration, Start, Finish, % Actual Complete, %Plan complete, Owner" required />
                <div class="form-text">Include <strong>Task Name</strong>, <strong>% Actual Complete</strong>, and <strong>%Plan complete</strong> to enable WBS tree &amp; variance tracking.</div>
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
      state.collapsedNodes.clear(); _defaultCollapsedSheets.delete(state.activeSheet);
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
      : ["Task Name", "Duration", "Start", "Finish", "% Actual Complete", "%Plan complete"];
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
      <div class="d-flex flex-wrap align-items-center justify-content-between gap-3">
        <div class="flex-grow-1" style="min-width: 240px;">
          <div class="d-flex align-items-center gap-2 mb-1">
            <span class="badge" style="background-color: #842580; color: #fff;">
              <i class="bi bi-camera-video-fill me-1"></i> Next Zoom Review
            </span>
            <span id="meetingDateDisplay" class="small text-muted fw-semibold"></span>
          </div>
          <div id="meetingTitleDisplay" class="fw-bold text-dark"></div>
          <div id="meetingAgendaDisplay" class="small text-muted text-truncate"></div>
        </div>
        <div class="d-flex flex-wrap align-items-center gap-2 ms-auto">
          <div id="meetingCountdownBoxes" class="d-inline-flex align-items-center gap-2 flex-shrink-0"></div>
          <div class="ws-hscroll-toolbar align-items-center mb-0 pb-0 flex-shrink-0">
            <a id="joinZoomBtn" href="#" target="_blank" rel="noopener noreferrer" class="btn btn-sm btn-cbe-primary ws-btn-pill disabled">
              <i class="bi bi-camera-video"></i> Join Zoom
            </a>
          </div>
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
                <input type="text" id="mtgTitleInput" class="form-control" placeholder="e.g. CBE R26 Weekly Review" required />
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
  document.getElementById("mtgTitleInput").value = state.meeting?.title || "CBE R26 Weekly Review";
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
  const mtgCard = document.getElementById("meetingCountdownCard");
  const schedBtn = document.getElementById("scheduleMeetingBtn");
  if (schedBtn) {
    schedBtn.classList.toggle("d-none", !editable);
    schedBtn.style.display = editable ? "" : "none";
  }
  if (!state.meeting) {
    if (mtgCard) {
      mtgCard.classList.toggle("d-none", !editable);
      mtgCard.style.display = editable ? "" : "none";
    }
    if (titleEl) titleEl.textContent = "No Upcoming Meeting Scheduled";
    if (dateEl) dateEl.textContent = "";
    if (agendaEl) agendaEl.textContent = "";
    if (boxesEl) boxesEl.innerHTML = `<span class="badge text-bg-light border text-muted px-3 py-2">No Active Countdown</span>`;
    if (joinBtn) {
      joinBtn.href = "#";
      joinBtn.classList.add("disabled");
      joinBtn.classList.toggle("d-none", !editable);
      joinBtn.style.display = editable ? "" : "none";
      joinBtn.innerHTML = '<i class="bi bi-camera-video"></i> No Meeting Scheduled';
    }
    if (copyBtn) {
      copyBtn.classList.add("d-none");
      copyBtn.style.display = "none";
    }
    syncZoomActionButtonsVisibility(editable);
    return;
  }
  if (mtgCard) {
    mtgCard.classList.remove("d-none");
    mtgCard.style.display = "";
  }
  if (titleEl) titleEl.textContent = state.meeting.title || "CBE R26 Weekly Review";
  if (agendaEl) agendaEl.textContent = state.meeting.agenda || "";
  if (dateEl && state.meeting.dateTime) {
    const dt = new Date(state.meeting.dateTime);
    dateEl.textContent = isNaN(dt) ? "" : dt.toLocaleString([], { dateStyle: "medium", timeStyle: "short" });
  }
  if (delBtn) {
    delBtn.classList.toggle("d-none", !editable);
    delBtn.style.display = editable ? "" : "none";
  }
  if (joinBtn) {
    joinBtn.style.display = "";
    if (state.meeting.zoomUrl) {
      joinBtn.href = state.meeting.zoomUrl;
      joinBtn.classList.remove("disabled", "d-none");
      joinBtn.innerHTML = '<i class="bi bi-camera-video-fill"></i> Join Zoom';
      if (copyBtn) {
        copyBtn.classList.toggle("d-none", !editable);
        copyBtn.style.display = editable ? "" : "none";
      }
    } else {
      joinBtn.href = "#";
      joinBtn.classList.add("disabled");
      joinBtn.classList.remove("d-none");
      joinBtn.innerHTML = '<i class="bi bi-camera-video"></i> Zoom Link Pending';
      if (copyBtn) {
        copyBtn.classList.add("d-none");
        copyBtn.style.display = "none";
      }
    }
  }
  syncZoomActionButtonsVisibility(editable);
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
    boxesEl.innerHTML = `<span class="badge text-bg-secondary px-3 py-2">Session Completed</span>`;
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
/* ==================== 7. VP / DIRECTOR / TEAM COMMENTS, REPLIES & REACTIONS BOARD ==================== */
async function persistCommentsToCloud() {
  localStorage.setItem("weeklysync_comments", JSON.stringify(state.comments));
  try {
    await publishPortalStateToCloud( state.user?.name || "Member");
  } catch (_) {}
  try {
    await syncWorkbookToJavaBackend();
  } catch (_) {}
}
function canDeleteCommentOrReply(authorName) {
  if (isDeveloperAdmin() || state.user?.role === "Manager") return true;
  const cur = String(state.user?.name || "").trim().toLowerCase();
  const aut = String(authorName || "").trim().toLowerCase();
  return Boolean(cur && aut && cur === aut);
}
function injectCommentsSection() {
  const homeSec = document.getElementById("homeSection");
  if (!homeSec || document.getElementById("stakeholderCommentsCard")) return;
  const card = document.createElement("div");
  card.id = "stakeholderCommentsCard";
  card.className = "card mt-3 shadow-sm";
  card.innerHTML = `
    <div class="card-header bg-white py-2 px-3 d-flex align-items-center justify-content-between">
      <div class="fw-bold cbe-purple-text">
        <i class="bi bi-chat-left-text-fill me-2"></i>Executive &amp; Team Comments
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
          <input type="text" id="commentTextInput" class="form-control form-control-sm" placeholder="Write comment, review note, or blocker update..." required />
        </div>
        <div class="col-3 col-md-2">
          <button type="submit" class="btn btn-sm btn-cbe-primary w-100 fw-semibold">
            <i class="bi bi-send-fill"></i> Post
          </button>
        </div>
      </form>
      <div id="commentsFeedList" class="vstack gap-2" style="max-height: 360px; overflow-y: auto;"></div>
    </div>
  `;
  homeSec.appendChild(card);
  document.getElementById("postCommentForm").addEventListener("submit", async (e) => {
    e.preventDefault();
    const authorName = state.user?.name || "Team Member";
    const authorRole = state.user?.role || "Team Member";
    const text = document.getElementById("commentTextInput").value.trim();
    const wbsRef = document.getElementById("commentWbsRefSelect").value;
    if (!text) return;
    const newComment = {
      id: Date.now().toString(),
      author: authorName,
      role: authorRole,
      wbsRef,
      text,
      createdAt: new Date().toISOString(),
      reactions: { "👍": [], "👏": [], "✅": [], "⚠️": [] },
      replies: []
    };
    state.comments.unshift(newComment);
    document.getElementById("commentTextInput").value = "";
    renderCommentsList();
    await persistCommentsToCloud();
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
    listEl.innerHTML = `<div class="text-muted small text-center py-3">No comments posted yet. Everyone can post notes, reply, and react above.</div>`;
    return;
  }
  const currentUserName = state.user?.name || "Member";
  const currentUserRole = state.user?.role || "Team Member";
  const reactionEmojis = ["👍", "👏", "✅", "⚠️"];
  listEl.innerHTML = "";
  state.comments.forEach((c, idx) => {
    if (!c.reactions || typeof c.reactions !== "object") c.reactions = {};
    if (!Array.isArray(c.replies)) c.replies = [];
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
    const canDelete = canDeleteCommentOrReply(c.author);
    const reactionsHtml = reactionEmojis
      .map((emoji) => {
        const users = Array.isArray(c.reactions[emoji]) ? c.reactions[emoji] : [];
        const reacted = users.includes(currentUserName);
        return `<button type="button" class="btn btn-sm py-0 px-2 ${reacted ? "btn-cbe-primary" : "btn-outline-secondary bg-white"}" style="font-size: 0.74rem;" data-react-idx="${idx}" data-emoji="${emoji}" title="${users.join(", ") || "React"}">${emoji} ${users.length}</button>`;
      })
      .join("");
    const repliesHtml = c.replies
      .map((rep, rIdx) => {
        const canDelReply = canDeleteCommentOrReply(rep.author);
        return `
          <div class="ps-3 py-1 mt-1 border-start border-2 border-secondary-subtle bg-white rounded-end px-2">
            <div class="d-flex align-items-center justify-content-between gap-1">
              <div class="d-flex align-items-center gap-1 flex-wrap">
                <strong class="small text-dark">${rep.author}</strong>
                <span class="badge text-bg-light border text-dark" style="font-size: 0.65rem;">${rep.role || "Member"}</span>
                <span class="text-muted" style="font-size: 0.68rem;">${new Date(rep.createdAt).toLocaleString([], { dateStyle: "short", timeStyle: "short" })}</span>
              </div>
              ${canDelReply ? `<button type="button" class="btn btn-link btn-sm text-danger p-0" data-del-reply-c="${idx}" data-del-reply-r="${rIdx}" title="Delete your reply"><i class="bi bi-trash"></i></button>` : ""}
            </div>
            <div class="small text-dark">${rep.text}</div>
          </div>
        `;
      })
      .join("");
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
              ? `<button type="button" class="btn btn-link btn-sm text-danger p-0" data-del-comment="${idx}" title="Delete comment"><i class="bi bi-trash"></i></button>`
              : ""
          }
        </div>
      </div>
      <div class="small text-dark mb-2">${c.text}</div>
      <div class="d-flex flex-wrap align-items-center gap-1 mb-1">
        ${reactionsHtml}
        <button type="button" class="btn btn-link btn-sm text-decoration-none py-0 px-2 fw-semibold" style="font-size: 0.75rem; color: #6f1d6c;" data-toggle-reply="${idx}">
          <i class="bi bi-reply-fill"></i> Reply (${c.replies.length})
        </button>
      </div>
      <div class="vstack gap-1">${repliesHtml}</div>
      <form class="d-flex gap-1 mt-2 d-none" data-reply-form="${idx}">
        <input type="text" class="form-control form-control-sm" placeholder="Write a reply..." required />
        <button type="submit" class="btn btn-sm btn-cbe-primary px-2">Reply</button>
      </form>
    `;
    item.querySelectorAll("[data-react-idx]").forEach((btn) => {
      btn.addEventListener("click", async () => {
        const emoji = btn.dataset.emoji;
        if (!Array.isArray(c.reactions[emoji])) c.reactions[emoji] = [];
        const pos = c.reactions[emoji].indexOf(currentUserName);
        if (pos === -1) c.reactions[emoji].push(currentUserName);
        else c.reactions[emoji].splice(pos, 1);
        renderCommentsList();
        await persistCommentsToCloud();
      });
    });
    item.querySelector("[data-toggle-reply]")?.addEventListener("click", () => {
      const form = item.querySelector(`[data-reply-form="${idx}"]`);
      if (form) {
        form.classList.toggle("d-none");
        if (!form.classList.contains("d-none")) form.querySelector("input")?.focus();
      }
    });
    item.querySelector(`[data-reply-form="${idx}"]`)?.addEventListener("submit", async (e) => {
      e.preventDefault();
      const inp = e.target.querySelector("input");
      const replyText = inp?.value.trim();
      if (!replyText) return;
      c.replies.push({
        id: Date.now().toString(),
        author: currentUserName,
        role: currentUserRole,
        text: replyText,
        createdAt: new Date().toISOString()
      });
      renderCommentsList();
      await persistCommentsToCloud();
    });
    item.querySelectorAll("[data-del-reply-r]").forEach((btn) => {
      btn.addEventListener("click", async () => {
        const rIdx = Number(btn.dataset.delReplyR);
        c.replies.splice(rIdx, 1);
        renderCommentsList();
        await persistCommentsToCloud();
      });
    });
    item.querySelector("[data-del-comment]")?.addEventListener("click", async () => {
      state.comments.splice(idx, 1);
      renderCommentsList();
      await persistCommentsToCloud();
    });
    listEl.appendChild(item);
  });
}
/* ==================== 8. AUTH, USER REGISTRY, WBS GRID & SYNC ==================== */
function renderExecBrief() {
  const briefEl = document.getElementById("execBriefText");
  if (!briefEl) return;
  const homeSec = document.getElementById("homeSection");
  const execCard = briefEl.closest(".card") || briefEl.closest(".alert") || briefEl.parentElement?.parentElement;
  const summaryCard = document.getElementById("milestoneTrackerCard");
  const mainExcelHdr = document.getElementById("mainExcelSectionHeader") || document.getElementById("kpiRow");
  if (homeSec && execCard && execCard.parentElement === homeSec) {
    if (summaryCard && summaryCard.parentElement === homeSec) {
      if (summaryCard.nextElementSibling !== execCard) {
        summaryCard.insertAdjacentElement("afterend", execCard);
      }
    } else if (mainExcelHdr && mainExcelHdr.parentElement === homeSec && mainExcelHdr.previousElementSibling !== execCard) {
      homeSec.insertBefore(execCard, mainExcelHdr);
    }
  }
  const text = String(state.execBrief || "").trim();
  const parent = briefEl.parentElement;
  if (parent) {
    parent.style.minWidth = "0";
    parent.style.overflow = "hidden";
    parent.style.flex = "1 1 auto";
  }
  briefEl.classList.remove("text-muted", "text-secondary", "text-truncate");
  briefEl.classList.add("ws-exec-marquee-viewport", "d-block", "fw-bold");
  briefEl.style.color = "#4a1047";
  briefEl.style.opacity = "1";
  briefEl.innerHTML = "";
  const track = document.createElement("span");
  track.className = "ws-exec-marquee-track fw-bold";
  const copy1 = document.createElement("span");
  copy1.className = "fw-bold";
  copy1.textContent = text;
  const copy2 = document.createElement("span");
  copy2.className = "fw-bold";
  copy2.setAttribute("aria-hidden", "true");
  copy2.textContent = text;
  const durationSec = Math.max(16, Math.min(48, Math.round(text.length * 0.15)));
  track.style.animationDuration = `${durationSec}s`;
  track.appendChild(copy1);
  track.appendChild(copy2);
  briefEl.appendChild(track);
}
function ensureInitialUsersPresent() {
  if (!Array.isArray(state.usersRegistry)) {
    state.usersRegistry = [...INITIAL_USERS];
  }
  INITIAL_USERS.forEach((initUser) => {
    const exists = state.usersRegistry.some(
      (u) => u.username.trim().toLowerCase() === initUser.username.trim().toLowerCase()
    );
    if (!exists) {
      state.usersRegistry.unshift({ ...initUser });
    }
  });
}
function findRegisteredUser(usernameInput) {
  ensureInitialUsersPresent();
  const clean = String(usernameInput || "").trim().toLowerCase();
  if (!clean) return null;
  const fromRegistry = state.usersRegistry.find(
    (u) => u.username.trim().toLowerCase() === clean
  );
  if (fromRegistry) return fromRegistry;
  return INITIAL_USERS.find((u) => u.username.trim().toLowerCase() === clean) || null;
}
function saveUsersRegistryLocal() {
  localStorage.setItem("weeklysync_users_registry", JSON.stringify(state.usersRegistry));
}
function upgradeAuthModalUI() {
  renderCustomLoginCardUI();
}
function injectHeaderRefreshButton() {
  const switchBtn = document.getElementById("switchUserBtn");
  const userBadge = document.getElementById("currentUserBadge");
  const rightCluster = switchBtn?.parentElement;
  if (!rightCluster || document.getElementById("userAccountMenuWrap")) return;
  // Hide legacy separate badge & switch button in favor of a single clean User Account Pill Dropdown
  if (userBadge) userBadge.classList.add("d-none");
  if (switchBtn) switchBtn.classList.add("d-none");
  const wrap = document.createElement("div");
  wrap.id = "userAccountMenuWrap";
  wrap.className = "dropdown d-inline-flex align-items-center";
  wrap.innerHTML = `
    <button type="button" id="userAccountDropdownBtn" class="btn btn-sm ws-user-pill-btn dropdown-toggle" data-bs-toggle="dropdown" aria-expanded="false" title="Account">
      <i class="bi bi-person-circle fs-6" style="color: #6f1d6c;"></i>
      <span id="userAccountPillLabel" class="d-none"></span>
    </button>
    <ul class="dropdown-menu dropdown-menu-end shadow-lg border rounded-3 py-1" style="min-width: 195px; font-size: 0.84rem; z-index: 1080 !important;">
      <li id="menuManageUsersItem" class="d-none">
        <button type="button" id="topNavManageUsersBtn" class="dropdown-item d-flex align-items-center gap-2 py-1 fw-semibold">
          <i class="bi bi-people-fill text-warning"></i> Manage Users
        </button>
      </li>
      <li>
        <button type="button" id="mobileQuickRefreshBtn" class="dropdown-item d-flex align-items-center gap-2 py-1">
          <i class="bi bi-arrow-clockwise" style="color: #6f1d6c;"></i> Refresh
        </button>
      </li>
      <li><hr class="dropdown-divider my-1"></li>
      <li>
        <button type="button" id="menuLogoutBtn" class="dropdown-item d-flex align-items-center gap-2 py-1 text-danger fw-semibold">
          <i class="bi bi-box-arrow-right"></i> Logout
        </button>
      </li>
    </ul>
  `;
  rightCluster.appendChild(wrap);
  document.getElementById("topNavManageUsersBtn")?.addEventListener("click", openUserManagementModal);
  document.getElementById("mobileQuickRefreshBtn")?.addEventListener("click", async () => {
    const refBtn = document.getElementById("mobileQuickRefreshBtn");
    forceUnblockPageOverlay();
    if (refBtn) {
      refBtn.disabled = true;
      refBtn.innerHTML = '<span class="spinner-border spinner-border-sm"></span> Refreshing...';
    }
    try {
      const fbState = await fetchPortalStateFromFirestore();
      if (fbState) applyRemoteWorkbook(fbState);
      await fetchLatestFromJavaBackend(true, 1);
    } finally {
      if (refBtn) {
        refBtn.disabled = false;
        refBtn.innerHTML = '<i class="bi bi-arrow-clockwise" style="color: #6f1d6c;"></i> Refresh';
      }
    }
  });
  document.getElementById("menuLogoutBtn")?.addEventListener("click", () => {
    document.getElementById("switchUserBtn")?.click();
  });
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
    document.getElementById("createUserForm").addEventListener("submit", async (e) => {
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
      document.getElementById("newUsernameInput").value = "";
      renderUsersRegistryTable();
      markUnsaved(true);
      try {
        await publishPortalStateToCloud( state.user?.name || "Sabona");
        await syncWorkbookToJavaBackend();
        markUnsaved(false);
      } catch (err) {
        alert("Saved locally, but cloud sync failed. Click 'Publish to Cloud' once the server wakes up.");
      }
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
          u.username.toLowerCase() !== "sabona"
            ? `<button type="button" class="btn btn-sm btn-outline-danger py-0 px-2" data-del-idx="${idx}" title="Remove User"><i class="bi bi-trash"></i></button>`
            : ""
        }
      </td>
    `;
    tr.querySelector("[data-reset-idx]")?.addEventListener("click", async () => {
      state.usersRegistry[idx].password = DEFAULT_TEMP_PASSWORD;
      state.usersRegistry[idx].mustChangePassword = true;
      saveUsersRegistryLocal();
      markUnsaved(true);
      renderUsersRegistryTable();
      try {
        await syncWorkbookToJavaBackend();
        markUnsaved(false);
      } catch (_) {}
    });
    tr.querySelector("[data-del-idx]")?.addEventListener("click", async () => {
      if (confirm(`Remove access for ${u.username}?`)) {
        state.usersRegistry.splice(idx, 1);
        saveUsersRegistryLocal();
        markUnsaved(true);
        renderUsersRegistryTable();
        try {
          await syncWorkbookToJavaBackend();
          markUnsaved(false);
        } catch (_) {}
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
  toolbarContainer.classList.remove("flex-wrap");
  toolbarContainer.classList.add("ws-hscroll-toolbar", "align-items-center");
  const searchGroup = searchInput.closest(".input-group");
  if (searchGroup) {
    searchGroup.style.minWidth = "175px";
    searchGroup.style.maxWidth = "230px";
  }
  const exportExcelBtn = document.getElementById("exportExcelBtn");
  if (exportExcelBtn) {
    exportExcelBtn.classList.add("d-none");
    exportExcelBtn.style.setProperty("display", "none", "important");
  }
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
  toolbarContainer.prepend(group);
}
function showPasswordWarningBanner() {
  document.getElementById("passwordChangeBanner")?.remove();
  if (!state.user) return;
  const account = findRegisteredUser(state.user.name);
  const accountBtn = document.getElementById("userAccountDropdownBtn");
  // Add/remove a compact Change Password option inside the top-right Account dropdown
  let menuChangePwdLi = document.getElementById("menuChangePwdItem");
  const accountMenuUl = document.querySelector("#userAccountMenuWrap ul");
  if (accountMenuUl && !menuChangePwdLi) {
    menuChangePwdLi = document.createElement("li");
    menuChangePwdLi.id = "menuChangePwdItem";
    menuChangePwdLi.innerHTML = `
      <button type="button" id="menuChangePwdBtn" class="dropdown-item d-flex align-items-center gap-2 py-1 fw-semibold">
        <i class="bi bi-key-fill text-warning"></i> Change Password
      </button>
    `;
    accountMenuUl.insertBefore(menuChangePwdLi, accountMenuUl.firstChild);
  }
  if (!account || !account.mustChangePassword) {
    accountBtn?.querySelector(".ws-pwd-warn-dot")?.remove();
    return;
  }
  // Show a small gold/red dot on the Account icon while default password is active
  if (accountBtn && !accountBtn.querySelector(".ws-pwd-warn-dot")) {
    const dot = document.createElement("span");
    dot.className = "ws-pwd-warn-dot rounded-circle bg-warning border border-dark";
    dot.style.cssText = "width: 8px; height: 8px; display: inline-block;";
    dot.title = "Default password active — click Change Password";
    accountBtn.appendChild(dot);
  }
  let modal = document.getElementById("defaultPasswordPopupModal");
  if (!modal) {
    modal = document.createElement("div");
    modal.id = "defaultPasswordPopupModal";
    modal.className = "modal fade";
    modal.tabIndex = -1;
    modal.innerHTML = `
      <div class="modal-dialog modal-dialog-centered" style="max-width: 400px;">
        <div class="modal-content border-0 shadow-lg rounded-4 overflow-hidden">
          <div class="modal-header py-2 px-3 text-white" style="background: linear-gradient(125deg, #6f1d6c 0%, #4a1047 100%); border-bottom: 3px solid #c99a1e;">
            <h6 class="modal-title fw-bold mb-0">
              <i class="bi bi-shield-exclamation me-2" style="color: #f2c94c;"></i>Security Reminder
            </h6>
            <button type="button" class="btn-close btn-close-white" data-bs-dismiss="modal" aria-label="Close"></button>
          </div>
          <div class="modal-body p-3">
            <p class="small text-dark mb-3">
              You are signed in with the default password (<code>${DEFAULT_TEMP_PASSWORD}</code>). Set a personal password now to keep your account secure.
            </p>
            <form id="popupChangePwdForm" class="vstack gap-2">
              <input type="password" id="popupNewPwdInput" class="form-control form-control-sm" placeholder="Enter new password (min 4 characters)" minlength="4" required />
              <div class="d-flex gap-2 mt-1">
                <button type="submit" class="btn btn-sm btn-warning fw-semibold text-dark flex-grow-1">
                  <i class="bi bi-key-fill me-1"></i>Update Password
                </button>
                <button type="button" class="btn btn-sm btn-outline-secondary" data-bs-dismiss="modal">
                  Later
                </button>
              </div>
            </form>
          </div>
        </div>
      </div>
    `;
    document.body.appendChild(modal);
    document.getElementById("popupChangePwdForm")?.addEventListener("submit", async (e) => {
      e.preventDefault();
      const curAcc = findRegisteredUser(state.user?.name);
      if (!curAcc) return;
      const newPass = (document.getElementById("popupNewPwdInput")?.value || "").trim();
      if (newPass.length < 4) {
        alert("Password must be at least 4 characters.");
        return;
      }
      if (newPass === DEFAULT_TEMP_PASSWORD) {
        alert("New password must be different from the default password.");
        return;
      }
      curAcc.password = newPass;
      curAcc.mustChangePassword = false;
      curAcc.passwordUpdatedAt = Date.now();
      saveUsersRegistryLocal();
      accountBtn?.querySelector(".ws-pwd-warn-dot")?.remove();
      document.getElementById("popupNewPwdInput").value = "";
      bootstrap.Modal.getInstance(modal)?.hide();
      try {
        await publishPortalStateToCloud( curAcc.username);
      } catch (_) {}
      try {
        await syncWorkbookToJavaBackend();
      } catch (_) {}
      alert("Your password has been updated and synced to cloud.");
    });
  }
  document.getElementById("menuChangePwdBtn")?.addEventListener("click", () => {
    bootstrap.Modal.getOrCreateInstance(modal).show();
  });
  // Show popup once per login session so it stays clean and unobtrusive
  const warnSessionKey = `weeklysync_pwd_popup_shown_${account.username}`;
  if (!sessionStorage.getItem(warnSessionKey) && window.bootstrap) {
    sessionStorage.setItem(warnSessionKey, "1");
    setTimeout(() => {
      bootstrap.Modal.getOrCreateInstance(modal).show();
    }, 350);
  }
}
function normalizeSheetsMap(rawSheets) {
  const normalized = {};
  for (const [sheetName, sheetVal] of Object.entries(rawSheets || {})) {
    const rows = Array.isArray(sheetVal) ? sheetVal : (sheetVal?.rows || []);
    if (sheetName === USERS_SHEET_KEY) {
      if (rows.length > 0) {
        const merged = [...rows];
        state.usersRegistry.forEach((localU) => {
          if (!merged.some((r) => r.username.trim().toLowerCase() === localU.username.trim().toLowerCase())) {
            merged.push(localU);
          }
        });
        state.usersRegistry = merged;
        saveUsersRegistryLocal();
      }
      continue;
    }
    if (sheetName === META_SHEET_KEY || sheetName === "__WEEKLYSYNC_META__") {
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
        if (Array.isArray(rows[0].deletedSheets) && rows[0].deletedSheets.length > 0) {
          state.deletedSheets = Array.from(new Set([...(state.deletedSheets || []), ...rows[0].deletedSheets]));
          localStorage.setItem("weeklysync_deleted_sheets", JSON.stringify(state.deletedSheets));
        }
        if (Array.isArray(rows[0].slideScopesList) && rows[0].slideScopesList.length > 0) {
          savePublishedSlideScopesList(rows[0].slideScopesList);
          if (!state.hasUnpublishedSlideDraft) {
            saveDraftSlideScopesList(rows[0].slideScopesList);
          }
        }
        if (rows[0].sevenScopeStatuses && typeof rows[0].sevenScopeStatuses === "object") {
          savePublishedScopeStatusesMap(rows[0].sevenScopeStatuses);
          if (!state.hasUnpublishedSlideDraft) {
            saveDraftScopeStatusesMap(rows[0].sevenScopeStatuses);
          }
        }
        if (rows[0].milestoneTracker) {
          state.milestoneTracker = rows[0].milestoneTracker;
          saveMilestoneTrackerLocal();
          renderMilestoneTracker();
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
      if (rows.length > 0 || state.comments.length === 0) {
        state.comments = rows;
        localStorage.setItem("weeklysync_comments", JSON.stringify(state.comments));
        renderCommentsList();
      }
      continue;
    }
    if (sheetName === PROJECT_SLIDES_KEY) {
      if (rows.length > 0) {
        state.publishedProjectSlides = rows.map((sl) => ({ ...sl, scopeName: normalizeToAllowedScope(sl.scopeName) }));
        localStorage.setItem("weeklysync_published_slides", JSON.stringify(state.publishedProjectSlides));
        if (!state.hasUnpublishedSlideDraft) {
          state.draftProjectSlides = cloneData(rows);
          localStorage.setItem("weeklysync_draft_slides", JSON.stringify(state.draftProjectSlides));
        }
        renderProjectSlideDeck();
      }
      continue;
    }
    const isDeleted = Array.isArray(state.deletedSheets) &&
      state.deletedSheets.some((d) => String(d || "").trim().toLowerCase() === String(sheetName || "").trim().toLowerCase());
    if (isDeleted) {
      continue;
    }
    normalized[sheetName] = (rows || []).map((r) => {
      if (!r || typeof r !== "object") return r;
      const cleanRow = {};
      Object.keys(r).forEach((k) => {
        if (!String(k).startsWith("_")) cleanRow[k] = r[k];
      });
      return cleanRow;
    });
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
  if (Array.isArray(remotePayload.usersRegistry) && remotePayload.usersRegistry.length > 0) {
    const merged = remotePayload.usersRegistry.map((remU) => {
      const localU = state.usersRegistry.find(
        (l) => l.username.trim().toLowerCase() === String(remU.username || "").trim().toLowerCase()
      );
      if (localU && (localU.passwordUpdatedAt || 0) > (remU.passwordUpdatedAt || 0)) {
        return { ...remU, password: localU.password, mustChangePassword: localU.mustChangePassword, passwordUpdatedAt: localU.passwordUpdatedAt };
      }
      if (remU.password && remU.password !== DEFAULT_TEMP_PASSWORD) {
        return { ...remU, mustChangePassword: false };
      }
      return { ...remU };
    });
    state.usersRegistry.forEach((localU) => {
      if (!merged.some((r) => String(r.username || "").trim().toLowerCase() === localU.username.trim().toLowerCase())) {
        merged.push(localU);
      }
    });
    state.usersRegistry = merged;
    saveUsersRegistryLocal();
  }
  if (remotePayload.execBrief) {
    state.execBrief = remotePayload.execBrief;
    localStorage.setItem("weeklysync_exec_brief", state.execBrief);
    renderExecBrief();
  }
  if ("meeting" in remotePayload) {
    state.meeting = remotePayload.meeting;
    if (state.meeting) {
      localStorage.setItem("weeklysync_meeting", JSON.stringify(state.meeting));
    } else {
      localStorage.removeItem("weeklysync_meeting");
    }
    renderMeetingCard();
  }
  if (Array.isArray(remotePayload.comments) && (remotePayload.comments.length > 0 || state.comments.length === 0)) {
    state.comments = remotePayload.comments;
    localStorage.setItem("weeklysync_comments", JSON.stringify(state.comments));
    renderCommentsList();
  }
  if (remotePayload.milestoneTracker && Array.isArray(remotePayload.milestoneTracker.scopes)) {
    state.milestoneTracker = remotePayload.milestoneTracker;
    saveMilestoneTrackerLocal();
    renderMilestoneTracker();
  }
  if (Array.isArray(remotePayload.publishedProjectSlides) && remotePayload.publishedProjectSlides.length > 0) {
    state.publishedProjectSlides = remotePayload.publishedProjectSlides.map((sl) => ({ ...sl, scopeName: normalizeToAllowedScope(sl.scopeName) }));
    localStorage.setItem("weeklysync_published_slides", JSON.stringify(state.publishedProjectSlides));
    if (remotePayload.slidesApprovalMeta) {
      state.slidesApprovalMeta = remotePayload.slidesApprovalMeta;
      localStorage.setItem("weeklysync_slides_approval", JSON.stringify(state.slidesApprovalMeta));
    }
    if (!state.hasUnpublishedSlideDraft) {
      state.draftProjectSlides = cloneData(remotePayload.publishedProjectSlides);
      localStorage.setItem("weeklysync_draft_slides", JSON.stringify(state.draftProjectSlides));
    }
    renderProjectSlideDeck();
  }
  if (Array.isArray(remotePayload.deletedSheets) && remotePayload.deletedSheets.length > 0) {
    const mergedDeleted = Array.from(new Set([
      ...(Array.isArray(state.deletedSheets) ? state.deletedSheets : []),
      ...remotePayload.deletedSheets
    ]));
    state.deletedSheets = mergedDeleted;
    localStorage.setItem("weeklysync_deleted_sheets", JSON.stringify(state.deletedSheets));
  }
  const normalized = normalizeSheetsMap(remotePayload.sheets);
  if (Array.isArray(state.deletedSheets) && state.deletedSheets.length > 0) {
    state.deletedSheets.forEach((dName) => {
      const matchKey = Object.keys(normalized).find(
        (k) => String(k || "").trim().toLowerCase() === String(dName || "").trim().toLowerCase()
      );
      if (matchKey) delete normalized[matchKey];
    });
  }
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
async function fetchLatestFromJavaBackend(bustCache = false, retries = 2) {
  for (let attempt = 0; attempt <= retries; attempt++) {
    try {
      setSyncStatus(attempt > 0 ? "Waking Cloud Server..." : "Syncing...", "text-bg-warning");
      const url = bustCache ? `${JAVA_API_BASE}/latest?t=${Date.now()}` : `${JAVA_API_BASE}/latest`;
      const controller = new AbortController();
      const timeoutId = setTimeout(() => controller.abort(), 25000);
      const res = await fetch(url, { cache: "no-store", signal: controller.signal });
      clearTimeout(timeoutId);
      if (res.status === 200) {
        const data = await res.json();
        if (data) {
          if (Array.isArray(data.usersRegistry) && data.usersRegistry.length > 0) {
            const merged = data.usersRegistry.map((remU) => {
              const localU = state.usersRegistry.find(
                (l) => String(l.username || "").trim().toLowerCase() === String(remU.username || "").trim().toLowerCase()
              );
              if (localU && (localU.passwordUpdatedAt || 0) > (remU.passwordUpdatedAt || 0)) {
                return { ...remU, password: localU.password, mustChangePassword: localU.mustChangePassword, passwordUpdatedAt: localU.passwordUpdatedAt };
              }
              return { ...remU };
            });
            state.usersRegistry.forEach((localU) => {
              if (!merged.some((r) => String(r.username || "").trim().toLowerCase() === localU.username.trim().toLowerCase())) {
                merged.push(localU);
              }
            });
            state.usersRegistry = merged;
            saveUsersRegistryLocal();
          }
          if ((data.sheets && Object.keys(data.sheets).length > 0) || data.milestoneTracker) {
            applyRemoteWorkbook(data);
          }
        }
        setSyncStatus("Synced", "text-bg-success");
        return true;
      }
    } catch (err) {
      console.warn(`Java backend attempt ${attempt + 1} waking up...`, err);
      if (attempt < retries) {
        await new Promise((r) => setTimeout(r, 4000));
      }
    }
  }
  setSyncStatus("Offline", "text-bg-secondary");
  return false;
}
async function syncWorkbookToJavaBackend(file = null) {
  const headers = {
    "X-User-Role": state.user?.role || "Developer",
    "X-User-Name": state.user?.name || "Sabona"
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
        milestoneTracker: state.milestoneTracker,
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
      updatedBy: state.user?.name || "Sabona",
      updatedAt: new Date().toISOString(),
      usersRegistry: state.usersRegistry,
      deletedSheets: state.deletedSheets || [],
      sheets: wrappedSheets
    })
  });
  if (!res.ok) throw new Error(`Backend publish failed: ${res.status}`);
  const data = await res.json();
  return { ...data, sheets: normalizeSheetsMap(data.sheets) };
}
async function publishPortalStateToCloud(publisherName) {
  const safeLogo =
    state.cbeLogoDataUrl &&
    state.cbeLogoDataUrl.startsWith("data:image") &&
    state.cbeLogoDataUrl.length < 100000
      ? state.cbeLogoDataUrl
      : "";
  const sheetsWithMeta = {
    ...(state.sheets || {}),
    [META_SHEET_KEY]: [
      {
        execBrief: state.execBrief,
        meeting: state.meeting,
        slidesApprovalMeta: state.slidesApprovalMeta,
        milestoneTracker: state.milestoneTracker,
        slideScopesList: getPublishedSlideScopesList(),
        sevenScopeStatuses: getPublishedScopeStatusesMap(),
        deletedSheets: state.deletedSheets || [],
        cbeLogoDataUrl: safeLogo
      }
    ]
  };
  return await publishWorkbookToFirestore(
    {
      ...state,
      sheets: sheetsWithMeta
    },
    publisherName
  );
}
function canCurrentUserEdit() {
  let role = "";
  if (_stateInitialized && state && state.user) {
    role = state.user.role || "";
  } else {
    try {
      const savedSession = JSON.parse(localStorage.getItem("weeklysync_session") || "null");
      role = savedSession?.role || "";
    } catch (_) {}
  }
  return role === "Developer" || role === "Manager";
}
function isDeveloperAdmin() {
  return state.user?.role === "Developer";
}
function syncZoomActionButtonsVisibility(editable) {
  const canEdit = typeof editable === "boolean" ? editable : canCurrentUserEdit();
  const joinBtn = document.getElementById("joinZoomBtn");
  const toolbar = joinBtn?.parentElement;
  if (!toolbar) return;
  if (!canEdit) {
    ["copyZoomBtn", "scheduleMeetingBtn", "deleteMeetingBtn"].forEach((id) => {
      document.getElementById(id)?.remove();
    });
    return;
  }
  let copyBtn = document.getElementById("copyZoomBtn");
  if (!copyBtn) {
    copyBtn = document.createElement("button");
    copyBtn.id = "copyZoomBtn";
    copyBtn.type = "button";
    copyBtn.className = "btn btn-sm ws-btn-pill ws-btn-soft-cbe";
    copyBtn.title = "Copy Zoom Link";
    copyBtn.innerHTML = '<i class="bi bi-clipboard"></i>';
    copyBtn.addEventListener("click", () => {
      if (state.meeting?.zoomUrl) {
        navigator.clipboard?.writeText(state.meeting.zoomUrl);
        alert("Zoom meeting link copied to clipboard.");
      }
    });
    toolbar.appendChild(copyBtn);
  }
  const showCopy = Boolean(state.meeting?.zoomUrl);
  copyBtn.classList.toggle("d-none", !showCopy);
  let schedBtn = document.getElementById("scheduleMeetingBtn");
  if (!schedBtn) {
    schedBtn = document.createElement("button");
    schedBtn.id = "scheduleMeetingBtn";
    schedBtn.type = "button";
    schedBtn.className = "btn btn-sm ws-btn-pill ws-btn-soft-cbe";
    schedBtn.title = "Schedule or Edit Zoom Meeting";
    schedBtn.innerHTML = '<i class="bi bi-calendar-plus"></i> Schedule';
    schedBtn.addEventListener("click", openScheduleMeetingModal);
    toolbar.appendChild(schedBtn);
  }
  schedBtn.classList.remove("d-none");
  let delBtn = document.getElementById("deleteMeetingBtn");
  if (!delBtn) {
    delBtn = document.createElement("button");
    delBtn.id = "deleteMeetingBtn";
    delBtn.type = "button";
    delBtn.className = "btn btn-sm ws-btn-pill ws-btn-soft-danger";
    delBtn.title = "Cancel / Delete Scheduled Meeting";
    delBtn.innerHTML = '<i class="bi bi-calendar-x"></i>';
    delBtn.addEventListener("click", cancelScheduledMeeting);
    toolbar.appendChild(delBtn);
  }
  const showDel = Boolean(state.meeting);
  delBtn.classList.toggle("d-none", !showDel);
}
function applySessionUI() {
  if (authModalInstance) authModalInstance.hide();
  const _authEl = document.getElementById("authModal");
  if (_authEl) {
    _authEl.classList.remove("show");
    _authEl.style.removeProperty("display");
    _authEl.style.removeProperty("opacity");
    _authEl.style.removeProperty("visibility");
    _authEl.style.removeProperty("background-color");
  }
  forceUnblockPageOverlay();
  enforceStrictLoginGate();
  const userBadge = document.getElementById("currentUserBadge");
  if (userBadge) userBadge.textContent = `${state.user.name} (${state.user.role})`;
  const pillLabel = document.getElementById("userAccountPillLabel");
  const accountBtn = document.getElementById("userAccountDropdownBtn");
  const fullIdentity = `${state.user.name} (${state.user.role})`;
  if (pillLabel) pillLabel.textContent = "";
  if (accountBtn) {
    accountBtn.setAttribute("title", fullIdentity);
    accountBtn.setAttribute("aria-label", fullIdentity);
  }
  const editable = canCurrentUserEdit();
  const adminBarEl = document.getElementById("adminToolbar");
  if (adminBarEl) {
    adminBarEl.classList.toggle("d-none", !editable);
    adminBarEl.style.display = editable ? "" : "none";
  }
  document.getElementById("editBriefBtn")?.classList.toggle("d-none", !editable);
  syncZoomActionButtonsVisibility(editable);
  document.getElementById("menuManageUsersItem")?.classList.toggle("d-none", !editable);
  document.getElementById("topNavManageUsersBtn")?.classList.toggle("d-none", !editable);
  document.getElementById("discardWorkspaceChangesBtn")?.classList.toggle("d-none", !editable);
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
    roleHint.textContent = "";
    roleHint.classList.add("d-none");
  }
  renderMeetingCard();
  updateRolePowerPointButtons();
  showPasswordWarningBanner();
  renderProjectSlideDeck();
  renderWorkspace();
}
function capturePublishedSnapshot() {
  state.lastPublishedSnapshot = {
    sheets: cloneData(state.sheets),
    milestoneTracker: cloneData(state.milestoneTracker),
    execBrief: state.execBrief,
    meeting: cloneData(state.meeting)
  };
}
function markUnsaved(flag) {
  state.hasUnsavedChanges = flag;
  const discardBtn = document.getElementById("discardWorkspaceChangesBtn");
  if (discardBtn) {
    discardBtn.disabled = !flag;
  }
  if (flag) {
    setSyncStatus("Unsaved changes", "text-bg-warning");
  } else {
    capturePublishedSnapshot();
    setSyncStatus("Synced", "text-bg-success");
  }
}
function renderWorkspace() {
  syncZoomActionButtonsVisibility(canCurrentUserEdit());
  const adminBarCheck = document.getElementById("adminToolbar");
  if (adminBarCheck) {
    const canEdit = canCurrentUserEdit();
    adminBarCheck.classList.toggle("d-none", !canEdit);
    adminBarCheck.style.display = canEdit ? "" : "none";
  }
  const homeSec = document.getElementById("homeSection");
  const kpiRow = document.getElementById("kpiRow");
  if (homeSec && kpiRow && !document.getElementById("mainExcelSectionHeader")) {
    const hdr = document.createElement("div");
    hdr.id = "mainExcelSectionHeader";
    hdr.className = "card ws-pc-phone-card mb-3 bg-white";
    hdr.innerHTML = `
      <div class="card-header ws-pc-phone-header text-white py-2 px-3 d-flex flex-wrap align-items-center justify-content-between gap-2">
        <div class="fw-bold text-uppercase" style="letter-spacing: 0.03em;">
          <i class="bi bi-file-earmark-spreadsheet-fill me-2" style="color: #f2c94c;"></i>
          MAIN EXCEL REPORT
        </div>
        <div class="d-flex flex-wrap align-items-center gap-2">
          <span id="overallActivityDaysBadge" class="badge bg-light text-dark fw-bold d-none">Overall Act Days: 0</span>
          <button type="button" id="mainHeaderExportExcelBtn" class="btn btn-sm btn-warning rounded-pill px-3 fw-semibold text-dark shadow-sm" title="Export Excel Workbook">
            <i class="bi bi-file-earmark-spreadsheet"></i> Export
          </button>
        </div>
      </div>
    `;
    homeSec.insertBefore(hdr, kpiRow);
  }
  const mainHdrExportBtn = document.getElementById("mainHeaderExportExcelBtn");
  if (mainHdrExportBtn && !mainHdrExportBtn.dataset.bound) {
    mainHdrExportBtn.dataset.bound = "1";
    mainHdrExportBtn.addEventListener("click", exportExactCbsWorkbookWithDropdowns);
  }
  const actDaysBadge = document.getElementById("overallActivityDaysBadge");
  if (actDaysBadge) {
    actDaysBadge.classList.toggle("d-none", !canCurrentUserEdit());
    actDaysBadge.textContent = `Overall Act Days: ${state.overallProjectActivityDays || 0}`;
  }
  const activeWbCol = document.getElementById("kpiSheets")?.closest(".col-6, .col-md-3, .col-md-4, .col-md-6");
  if (activeWbCol) activeWbCol.classList.add("d-none");
  const totalMilestonesCol = document.getElementById("kpiRows")?.closest(".col-6, .col-md-3, .col-md-4, .col-md-6");
  if (totalMilestonesCol) totalMilestonesCol.classList.add("d-none");
  kpiRow?.querySelectorAll(":scope > div:not(.d-none)").forEach((col) => {
    col.classList.remove("col-md-3", "col-md-4");
    col.classList.add("col-md-6");
  });
  const prevWinX = window.scrollX;
  const prevWinY = window.scrollY;
  const gridContainer = document.getElementById("gridBody")?.closest(".table-responsive");
  const prevGridTop = gridContainer ? gridContainer.scrollTop : 0;
  const prevGridLeft = gridContainer ? gridContainer.scrollLeft : 0;
  renderSheetTabs();
  renderActiveTable();
  updateKpiCards();
  populateCommentWbsDropdown();
  renderMilestoneTracker();
  renderDashboardStatusCharts();
  requestAnimationFrame(() => {
    if (gridContainer) {
      gridContainer.scrollTop = prevGridTop;
      gridContainer.scrollLeft = prevGridLeft;
    }
    window.scrollTo({ left: prevWinX, top: prevWinY, behavior: "instant" });
  });
}
function renderSheetTabs() {
  const sheetTabsList = document.getElementById("sheetTabsList");
  if (!sheetTabsList) return;
  const sheetNames = Object.keys(state.sheets);
  if (sheetNames.length === 0) {
    sheetTabsList.innerHTML = "";
    return;
  }
  if (!state.sheets[state.activeSheet]) {
    state.activeSheet = sheetNames[0];
  }
  const activeIdx = Math.max(0, sheetNames.indexOf(state.activeSheet));
  const totalSheets = sheetNames.length;
  sheetTabsList.className = "nav nav-pills align-items-center flex-nowrap mb-0";
  sheetTabsList.innerHTML = `
    <li class="nav-item">
      <div class="ws-slide-tabs-rail d-inline-flex flex-nowrap align-items-center">
        <div class="ws-active-slide-pill d-inline-flex align-items-center gap-2">
          <i class="bi bi-file-earmark-spreadsheet-fill" style="color: #f2c94c; flex-shrink: 0;"></i>
          <select id="sheetJumpSelect" class="ws-slide-jump-select" title="Switch active Excel sheet"></select>
        </div>
        <div class="d-inline-flex align-items-center gap-1 bg-white border rounded-pill px-2 py-1">
          <button type="button" id="prevSheetTabBtn" class="btn btn-sm btn-link text-dark p-0 px-1" title="Previous sheet" ${totalSheets <= 1 ? "disabled" : ""}>
            <i class="bi bi-chevron-left"></i>
          </button>
          <span id="sheetCounterBadge" class="small fw-semibold px-1 text-nowrap" style="color: #4a1047;">${activeIdx + 1} / ${totalSheets}</span>
          <button type="button" id="nextSheetTabBtn" class="btn btn-sm btn-link text-dark p-0 px-1" title="Next sheet" ${totalSheets <= 1 ? "disabled" : ""}>
            <i class="bi bi-chevron-right"></i>
          </button>
        </div>
      </div>
    </li>
  `;
  const jumpSelect = document.getElementById("sheetJumpSelect");
  if (jumpSelect) {
    sheetNames.forEach((name, idx) => {
      const opt = document.createElement("option");
      opt.value = name;
      opt.textContent = `${idx + 1}. ${name}`;
      if (name === state.activeSheet) opt.selected = true;
      jumpSelect.appendChild(opt);
    });
    jumpSelect.addEventListener("change", (e) => {
      state.activeSheet = e.target.value;
      state.collapsedNodes.clear();
      _defaultCollapsedSheets.delete(state.activeSheet);
      renderWorkspace();
    });
  }
  document.getElementById("prevSheetTabBtn")?.addEventListener("click", () => {
    if (totalSheets <= 1) return;
    const prevIdx = (activeIdx - 1 + totalSheets) % totalSheets;
    state.activeSheet = sheetNames[prevIdx];
    state.collapsedNodes.clear();
    _defaultCollapsedSheets.delete(state.activeSheet);
    renderWorkspace();
  });
  document.getElementById("nextSheetTabBtn")?.addEventListener("click", () => {
    if (totalSheets <= 1) return;
    const nextIdx = (activeIdx + 1) % totalSheets;
    state.activeSheet = sheetNames[nextIdx];
    state.collapsedNodes.clear();
    _defaultCollapsedSheets.delete(state.activeSheet);
    renderWorkspace();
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
function toLocalIsoDate(dt) {
  if (!dt || isNaN(dt)) return "";
  const y = dt.getFullYear();
  const m = String(dt.getMonth() + 1).padStart(2, "0");
  const d = String(dt.getDate()).padStart(2, "0");
  return `${y}-${m}-${d}`;
}
function parseMainExcelDate(val) {
  if (!val) return null;
  if (val instanceof Date && !isNaN(val)) return new Date(val.getFullYear(), val.getMonth(), val.getDate());
  const s = String(val).trim();
  if (!s) return null;
  const iso = parseMsProjectDateToIso(s);
  if (iso && /^\d{4}-\d{2}-\d{2}$/.test(iso)) {
    const [y, m, d] = iso.split("-").map(Number);
    return new Date(y, m - 1, d);
  }
  const dt = new Date(s);
  if (!isNaN(dt)) return new Date(dt.getFullYear(), dt.getMonth(), dt.getDate());
  return null;
}
function countMainExcelWorkDays(startDt, endDt) {
  if (!startDt || !endDt || isNaN(startDt) || isNaN(endDt) || endDt < startDt) return 0;
  let count = 0;
  const cur = new Date(startDt.getFullYear(), startDt.getMonth(), startDt.getDate());
  const last = new Date(endDt.getFullYear(), endDt.getMonth(), endDt.getDate());
  while (cur <= last) {
    const day = cur.getDay();
    if (day >= 1 && day <= 5) count++;
    cur.setDate(cur.getDate() + 1);
  }
  return count;
}
function calcMainExcelPlannedPct(startVal, finishVal, todayDate = new Date()) {
  const sDt = parseMainExcelDate(startVal);
  const fDt = parseMainExcelDate(finishVal);
  if (!sDt || !fDt || fDt < sDt) return null;
  const totalDays = Math.max(1, countMainExcelWorkDays(sDt, fDt));
  const tDt = new Date(todayDate.getFullYear(), todayDate.getMonth(), todayDate.getDate());
  if (tDt < sDt) return 0;
  const effFinishDt = fDt <= tDt ? fDt : tDt;
  if (!effFinishDt || effFinishDt < sDt) return 0;
  const elapsedDays = countMainExcelWorkDays(sDt, effFinishDt);
  return Number(((elapsedDays / totalDays) * 100).toFixed(2));
}
function distributePlannedToLeafSubActivities(parentNode, allNodes, targetPlanPct) {
  if (!parentNode || !parentNode.hasChildren || !Array.isArray(allNodes)) return false;
  const rows = state.sheets[state.activeSheet] || [];
  const cols = rows.length > 0 ? Object.keys(rows[0]).filter((k) => !String(k).startsWith("_")) : [];
  const durCol = cols.find((k) => /duration/i.test(k));
  const planCol = parentNode.planCol || cols.find((k) => /%\s*plan/i.test(k));
  const directChildren = allNodes.filter((c) => c.parentIndex === parentNode.index);
  const descendants = [];
  const queue = [...directChildren];
  while (queue.length > 0) {
    const curr = queue.shift();
    descendants.push(curr);
    allNodes.filter((c) => c.parentIndex === curr.index).forEach((gc) => queue.push(gc));
  }
  const leafDescendants = descendants.filter((d) => !d.hasChildren);
  if (leafDescendants.length === 0) return false;
  const parsedTarget = parseFloat(String(targetPlanPct ?? "").replace(/[^0-9.-]/g, ""));
  const targetPct = !isNaN(parsedTarget) ? Math.max(0, parsedTarget) : 0;
  const programTotalDays = Number(state.milestoneTracker?.totalProjectDays) || MILESTONE_TOTAL_PROJECT_DAYS;
  const totalPlanDaysNeeded = (targetPct / 100) * programTotalDays;
  const durations = leafDescendants.map((leaf) => {
    const dVal = durCol ? parseFloat(String(leaf.row[durCol] || "").replace(/[^0-9.]/g, "")) : NaN;
    return !isNaN(dVal) && dVal > 0 ? dVal : 1;
  });
  const totalDurSum = durations.reduce((acc, d) => acc + d, 0) || leafDescendants.length;
  let runningPlanDays = 0;
  leafDescendants.forEach((leaf, idx) => {
    const leafDur = durations[idx];
    let leafPlanDays;
    if (idx === leafDescendants.length - 1) {
      leafPlanDays = Math.max(0, totalPlanDaysNeeded - runningPlanDays);
    } else {
      leafPlanDays = totalPlanDaysNeeded * (leafDur / totalDurSum);
      runningPlanDays += leafPlanDays;
    }
    const leafPct = leafDur > 0 ? Number(Math.min(100, Math.max(0, (leafPlanDays / leafDur) * 100)).toFixed(4)) : 0;
    leaf.row._committedPlanPct = leafPct;
    leaf.row._draftPlanPct = leafPct;
    if (planCol) leaf.row[planCol] = String(leafPct);
  });
  return true;
}
function matchSummaryScopeToMainExcelRegex(scopeTitle) {
  const clean = String(scopeTitle || "").trim();
  if (/main\s*bank|transact\s*main/i.test(clean)) return /^1\.1\.1\b|transact\s*main/i;
  if (/subsidiar|transact\s*sub/i.test(clean)) return /^1\.1\.2\b|transact\s*sub/i;
  if (/ac.*aa/i.test(clean)) return /^1\.2\.1\b|ac\s*(?:to|->|-)\s*aa/i;
  if (/mm.*ad/i.test(clean)) return /^1\.2\.2\b|mm\s*(?:to|->|-)\s*ad/i;
  if (/tph|payment/i.test(clean)) return /^1\.3\b|\btph\b|payment\s*hub/i;
  if (/ocp.*sub/i.test(clean)) return /^1\.4\.2\b|ocp\s*sub/i;
  if (/ocp/i.test(clean)) return /^1\.4\.1\b|ocp\s*main/i;
  const escaped = clean.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  return escaped ? new RegExp(escaped, "i") : null;
}
function normalizeMilestoneLabelForMatch(rawTitle) {
  return String(rawTitle || "")
    .replace(/^\d+(?:\.\d+)*\s+/, "")
    .replace(/\s+/g, " ")
    .trim()
    .toLowerCase();
}
function findMatchingMainExcelMilestoneNode(wbsNodes, scopeTitle, milestoneName) {
  if (!Array.isArray(wbsNodes) || wbsNodes.length === 0) return null;
  const scopeRegex = matchSummaryScopeToMainExcelRegex(scopeTitle);
  const scopeRoot = scopeRegex
    ? wbsNodes.find((n) => scopeRegex.test(String(n.row?.[n.taskCol] || "").trim()))
    : null;
  const targetNorm = normalizeMilestoneLabelForMatch(milestoneName);
  if (!targetNorm) return null;
  const isDescendantOf = (candidateIdx, ancestorIdx) => {
    let p = wbsNodes[candidateIdx]?.parentIndex ?? -1;
    while (p !== -1) {
      if (p === ancestorIdx) return true;
      p = wbsNodes[p]?.parentIndex ?? -1;
    }
    return false;
  };
  const pool = scopeRoot
    ? wbsNodes.filter((n) => isDescendantOf(n.index, scopeRoot.index))
    : wbsNodes;
  // Exact normalized title match first
  let hit = pool.find((n) => normalizeMilestoneLabelForMatch(n.row?.[n.taskCol]) === targetNorm);
  if (hit) return hit;
  // Partial containment fallback (e.g., "Technical Upgrade from T24 version R17 to R26 (Iteration 1)")
  hit = pool.find((n) => {
    const cand = normalizeMilestoneLabelForMatch(n.row?.[n.taskCol]);
    return cand && (cand.includes(targetNorm) || targetNorm.includes(cand));
  });
  return hit || null;
}
function syncSummaryMilestoneToMainExcel(scopeTitle, milestoneObj) {
  const rawRows = state.sheets[state.activeSheet] || [];
  if (!Array.isArray(rawRows) || rawRows.length === 0 || !milestoneObj) return false;
  const denom = Number(state.milestoneTracker?.totalProjectDays) || MILESTONE_TOTAL_PROJECT_DAYS;
  const calc = computeMilestoneRowMetrics(milestoneObj, denom);
  const wbsNodes = recalculateMainTaskRollups(rawRows);
  const targetNode = findMatchingMainExcelMilestoneNode(wbsNodes, scopeTitle, milestoneObj.name);
  if (!targetNode) return false;
  const actualCol = targetNode.actualCol || Object.keys(rawRows[0] || {}).find((k) => /%\s*compl|actual/i.test(k));
  const planCol = targetNode.planCol || Object.keys(rawRows[0] || {}).find((k) => /%\s*plan/i.test(k));
  if (targetNode.hasChildren) {
    if (actualCol) {
      distributeValueToLeafSubActivities(targetNode, wbsNodes, actualCol, String(calc.actualCompleted));
    }
    distributePlannedToLeafSubActivities(targetNode, wbsNodes, calc.plannedCompleted);
  } else {
    const dur = Number(targetNode.durDays) || 1;
    const targetActDays = (calc.actualCompleted / 100) * denom;
    const targetPlanDays = (calc.plannedCompleted / 100) * denom;
    const leafActPct = Number(Math.min(100, Math.max(0, (targetActDays / dur) * 100)).toFixed(4));
    const leafPlanPct = Number(Math.min(100, Math.max(0, (targetPlanDays / dur) * 100)).toFixed(4));
    if (actualCol) targetNode.row[actualCol] = String(leafActPct);
    targetNode.row._actualChangedByEditor = true;
    targetNode.row._committedPlanPct = leafPlanPct;
    targetNode.row._draftPlanPct = leafPlanPct;
    if (planCol) targetNode.row[planCol] = String(leafPlanPct);
  }
  return true;
}
function syncAllSummaryMilestonesToMainExcel() {
  (state.milestoneTracker?.scopes || []).forEach((sc) => {
    (sc.milestones || []).forEach((ms) => {
      syncSummaryMilestoneToMainExcel(sc.title, ms);
    });
  });
}
function findSummaryVsMainDiscrepancies() {
  const rawRows = state.sheets[state.activeSheet] || [];
  if (!Array.isArray(rawRows) || rawRows.length === 0) return { hasGap: false, items: [] };
  const denom = Number(state.milestoneTracker?.totalProjectDays) || MILESTONE_TOTAL_PROJECT_DAYS;
  const wbsNodes = recalculateMainTaskRollups(rawRows);
  let sumPlanned = 0;
  let sumActual = 0;
  const discrepancies = [];
  (state.milestoneTracker?.scopes || []).forEach((sc) => {
    (sc.milestones || []).forEach((ms) => {
      const calc = computeMilestoneRowMetrics(ms, denom);
      sumPlanned += calc.plannedCompleted;
      sumActual += calc.actualCompleted;
      const mainNode = findMatchingMainExcelMilestoneNode(wbsNodes, sc.title, ms.name);
      if (!mainNode) {
        discrepancies.push({
          scope: sc.title,
          milestone: ms.name,
          reason: "Milestone not found under matching Main Excel scope",
          sumPlan: calc.plannedCompleted.toFixed(2),
          mainPlan: "N/A",
          sumAct: calc.actualCompleted.toFixed(2),
          mainAct: "N/A"
        });
      } else {
        const mainPlan = Number((mainNode.planNum || 0).toFixed(2));
        const mainAct = Number((mainNode.actualNum || 0).toFixed(2));
        const planDiff = Math.abs(calc.plannedCompleted - mainPlan);
        const actDiff = Math.abs(calc.actualCompleted - mainAct);
        if (planDiff > 0.05 || actDiff > 0.05) {
          discrepancies.push({
            scope: sc.title,
            milestone: `${ms.name} (${String(mainNode.row?.[mainNode.taskCol] || "").trim()})`,
            reason: planDiff > 0.05 && actDiff > 0.05
              ? "% Planned & % Actual differ"
              : planDiff > 0.05
              ? "% Planned differs"
              : "% Actual differs",
            sumPlan: calc.plannedCompleted.toFixed(2),
            mainPlan: mainPlan.toFixed(2),
            sumAct: calc.actualCompleted.toFixed(2),
            mainAct: mainAct.toFixed(2)
          });
        }
      }
    });
  });
  const rootNode = wbsNodes.find((n) => n.level === 0) || wbsNodes[0];
  const mainTotalPlan = Number((rootNode?.planNum || 0).toFixed(2));
  const mainTotalAct = Number((rootNode?.actualNum || 0).toFixed(2));
  const sumTotalPlan = Number(sumPlanned.toFixed(2));
  const sumTotalAct = Number(sumActual.toFixed(2));
  const overallGap = Math.abs(sumTotalPlan - mainTotalPlan) > 0.05 || Math.abs(sumTotalAct - mainTotalAct) > 0.05;
  return {
    hasGap: overallGap || discrepancies.length > 0,
    sumTotalPlan: sumTotalPlan.toFixed(2),
    sumTotalAct: sumTotalAct.toFixed(2),
    mainTotalPlan: mainTotalPlan.toFixed(2),
    mainTotalAct: mainTotalAct.toFixed(2),
    items: discrepancies
  };
}
let _lastMismatchSignature = "";
function warnManagerIfSummaryMainMismatch(forceShow = false) {
  if (!canCurrentUserEdit()) return;
  const report = findSummaryVsMainDiscrepancies();
  if (!report.hasGap) {
    _lastMismatchSignature = "";
    return;
  }
  const sig = `${report.sumTotalPlan}|${report.sumTotalAct}|${report.mainTotalPlan}|${report.mainTotalAct}|${report.items.length}`;
  if (!forceShow && sig === _lastMismatchSignature) return;
  _lastMismatchSignature = sig;
  let modal = document.getElementById("syncMismatchWarningModal");
  if (!modal) {
    modal = document.createElement("div");
    modal.id = "syncMismatchWarningModal";
    modal.className = "modal fade";
    modal.tabIndex = -1;
    modal.innerHTML = `
      <div class="modal-dialog modal-lg modal-dialog-centered modal-dialog-scrollable">
        <div class="modal-content border-0 shadow-lg rounded-4 overflow-hidden">
          <div class="modal-header py-2 px-3 text-white" style="background: linear-gradient(125deg, #b91c1c 0%, #6f1d6c 100%); border-bottom: 3px solid #f2c94c;">
            <h6 class="modal-title fw-bold mb-0">
              <i class="bi bi-exclamation-triangle-fill me-2" style="color: #f2c94c;"></i>Summary vs. Main Excel Gap Warning
            </h6>
            <button type="button" class="btn-close btn-close-white" data-bs-dismiss="modal"></button>
          </div>
          <div class="modal-body p-3">
            <div id="syncMismatchOverviewBox" class="alert alert-warning border-warning small mb-3"></div>
            <div class="fw-bold small mb-2" style="color: #4a1047;">Where the Gap Occurred (By Scope &amp; Milestone):</div>
            <div class="table-responsive" style="max-height: 260px;">
              <table class="table table-sm table-bordered align-middle small mb-0">
                <thead class="table-dark text-center">
                  <tr>
                    <th class="text-start">Scope</th>
                    <th class="text-start">Milestone</th>
                    <th>Summary %Plan</th>
                    <th>Main %Plan</th>
                    <th>Summary %Act</th>
                    <th>Main %Act</th>
                  </tr>
                </thead>
                <tbody id="syncMismatchTableBody"></tbody>
              </table>
            </div>
          </div>
          <div class="modal-footer bg-light py-2 d-flex flex-wrap justify-content-between gap-2">
            <button type="button" class="btn btn-sm btn-outline-secondary rounded-pill px-3" data-bs-dismiss="modal">
              Keep Manual Edit
            </button>
            <button type="button" id="autoAlignMainToSummaryBtn" class="btn btn-sm btn-cbe-primary rounded-pill px-3 fw-semibold">
              <i class="bi bi-arrow-repeat me-1"></i>Sync Main Excel to Match Summary
            </button>
          </div>
        </div>
      </div>
    `;
    document.body.appendChild(modal);
    document.getElementById("autoAlignMainToSummaryBtn")?.addEventListener("click", () => {
      syncAllSummaryMilestonesToMainExcel();
      markUnsaved(true);
      bootstrap.Modal.getInstance(modal)?.hide();
      renderWorkspace();
    });
  }
  const overviewBox = document.getElementById("syncMismatchOverviewBox");
  if (overviewBox) {
    overviewBox.innerHTML = `
      <strong>Totals Mismatch Detected:</strong>
      Summary shows <strong>${report.sumTotalPlan}% Planned</strong> / <strong>${report.sumTotalAct}% Actual</strong>,
      while Main Excel shows <strong>${report.mainTotalPlan}% Planned</strong> / <strong>${report.mainTotalAct}% Actual</strong>.
      Review the exact scope &amp; milestone gaps below or sync Main Excel automatically.
    `;
  }
  const tbody = document.getElementById("syncMismatchTableBody");
  if (tbody) {
    tbody.innerHTML = "";
    if (report.items.length === 0) {
      tbody.innerHTML = `
        <tr>
          <td colspan="6" class="text-center text-muted py-2">
            Overall program rollup differs due to other scopes/rows outside the Summary milestones.
          </td>
        </tr>
      `;
    } else {
      report.items.forEach((it) => {
        const tr = document.createElement("tr");
        tr.innerHTML = `
          <td class="fw-semibold text-nowrap">${it.scope}</td>
          <td>${it.milestone}</td>
          <td class="text-end fw-bold">${it.sumPlan}%</td>
          <td class="text-end fw-bold text-danger">${it.mainPlan}%</td>
          <td class="text-end fw-bold text-success">${it.sumAct}%</td>
          <td class="text-end fw-bold text-danger">${it.mainAct}%</td>
        `;
        tbody.appendChild(tr);
      });
    }
  }
  if (window.bootstrap) {
    bootstrap.Modal.getOrCreateInstance(modal).show();
  }
}
function distributeValueToLeafSubActivities(parentNode, allNodes, colName, targetVal) {
  if (!parentNode || !parentNode.hasChildren || !Array.isArray(allNodes)) return false;
  if (colName !== parentNode.actualCol) return false;
  const rows = state.sheets[state.activeSheet] || [];
  const cols = rows.length > 0 ? Object.keys(rows[0]).filter((k) => !String(k).startsWith("_")) : [];
  const durCol = cols.find((k) => /duration/i.test(k));
  const directChildren = allNodes.filter((c) => c.parentIndex === parentNode.index);
  const descendants = [];
  const queue = [...directChildren];
  while (queue.length > 0) {
    const curr = queue.shift();
    descendants.push(curr);
    allNodes.filter((c) => c.parentIndex === curr.index).forEach((gc) => queue.push(gc));
  }
  const leafDescendants = descendants.filter((d) => !d.hasChildren);
  if (leafDescendants.length === 0) return false;
  const parsedTarget = parseFloat(String(targetVal ?? "").replace(/[^0-9.-]/g, ""));
  const targetPct = !isNaN(parsedTarget) ? Math.max(0, parsedTarget) : 0;
  const programTotalDays = Number(state.milestoneTracker?.totalProjectDays) || MILESTONE_TOTAL_PROJECT_DAYS;
  const totalActDaysNeeded = (targetPct / 100) * programTotalDays;
  const durations = leafDescendants.map((leaf) => {
    const dVal = durCol ? parseFloat(String(leaf.row[durCol] || "").replace(/[^0-9.]/g, "")) : NaN;
    return !isNaN(dVal) && dVal > 0 ? dVal : 1;
  });
  const totalDurSum = durations.reduce((acc, d) => acc + d, 0) || leafDescendants.length;
  let runningActDays = 0;
  leafDescendants.forEach((leaf, idx) => {
    const leafDur = durations[idx];
    let leafActDays;
    if (idx === leafDescendants.length - 1) {
      leafActDays = Math.max(0, totalActDaysNeeded - runningActDays);
    } else {
      leafActDays = totalActDaysNeeded * (leafDur / totalDurSum);
      runningActDays += leafActDays;
    }
    const leafPct = leafDur > 0 ? Number(((leafActDays / leafDur) * 100).toFixed(4)) : 0;
    leaf.row[colName] = String(leafPct);
    leaf.row._actualChangedByEditor = true;
  });
  return true;
}
function recalculateMainTaskRollups(rawRows) {
  const wbsNodes = analyzeWbsRows(rawRows);
  if (!Array.isArray(wbsNodes) || wbsNodes.length === 0) return wbsNodes;
  const cols = Object.keys(rawRows[0] || {}).filter((k) => !String(k).startsWith("_"));
  const durCol = cols.find((k) => /duration/i.test(k));
  const startCol = cols.find((k) => /^start/i.test(k));
  const finishCol = cols.find((k) => /^finish|^end/i.test(k));
  const [ry, rm, rd] = getEffectiveReportingCutoffIso().split("-").map(Number);
  const today = new Date(ry || 2026, (rm || 12) - 1, rd || 5);
  let overallActivityDays = 0;
  // Step 1: Process leaf rows (!node.hasChildren)
  wbsNodes.forEach((node) => {
    if (node.hasChildren) return;
    const sDt = startCol ? parseMainExcelDate(node.row[startCol]) : null;
    const fDt = finishCol ? parseMainExcelDate(node.row[finishCol]) : null;
    const existingDur = durCol ? parseFloat(String(node.row[durCol] || "").replace(/[^0-9.]/g, "")) : NaN;
    let durDays = 0;
    if (node.row._manualDur && !isNaN(existingDur) && existingDur >= 0) {
      durDays = existingDur;
    } else if (sDt && fDt && fDt >= sDt) {
      durDays = Math.max(1, countMainExcelWorkDays(sDt, fDt));
      if (durCol) node.row[durCol] = String(durDays);
    } else if (!isNaN(existingDur) && existingDur > 0) {
      durDays = existingDur;
    }
    if (typeof node.row._committedPlanPct !== "number" || isNaN(node.row._committedPlanPct)) {
      const autoPlan = calcMainExcelPlannedPct(startCol && node.row[startCol], finishCol && node.row[finishCol], today);
      node.row._committedPlanPct = autoPlan !== null ? autoPlan : (!isNaN(node.planNum) ? Number(node.planNum) : 0);
    }
    const planPct = (typeof node.row._draftPlanPct === "number" && !isNaN(node.row._draftPlanPct))
      ? Number(node.row._draftPlanPct)
      : Number(node.row._committedPlanPct);
    const actualPct = !isNaN(node.actualNum) ? Math.min(100, Math.max(0, node.actualNum)) : 0;
    node.durDays = durDays;
    node.planNum = planPct;
    node.actualNum = actualPct;
    node.plannedActDays = (durDays * planPct) / 100;
    node.actualActDays = (durDays * actualPct) / 100;
    node.variance = Number((actualPct - planPct).toFixed(2));
    if (node.planCol) node.row[node.planCol] = String(planPct);
    if (node.actualCol) node.row[node.actualCol] = String(actualPct);
    overallActivityDays += durDays;
  });
  state.overallProjectActivityDays = overallActivityDays;
  // Step 2: Bottom-up parent & activity-with-subactivities rollups
  for (let i = wbsNodes.length - 1; i >= 0; i--) {
    const node = wbsNodes[i];
    if (!node.hasChildren) continue;
    const directChildren = wbsNodes.filter((c) => c.parentIndex === i);
    const descendants = [];
    const queue = [...directChildren];
    while (queue.length > 0) {
      const curr = queue.shift();
      descendants.push(curr);
      wbsNodes.filter((c) => c.parentIndex === curr.index).forEach((gc) => queue.push(gc));
    }
    const leafDescendants = descendants.filter((d) => !d.hasChildren);
    const hasSubActivities = leafDescendants.length > 0;
    if (!hasSubActivities) {
      node.totalActivityDays = 0;
      continue;
    }
    let minStart = null;
    let maxFinish = null;
    let sumPlannedDays = 0;
    let sumActualDays = 0;
    let totalActDaysUnderParent = 0;
    leafDescendants.forEach((act) => {
      const sDt = startCol ? parseMainExcelDate(act.row[startCol]) : null;
      const fDt = finishCol ? parseMainExcelDate(act.row[finishCol]) : null;
      if (sDt && (!minStart || sDt < minStart)) minStart = sDt;
      if (fDt && (!maxFinish || fDt > maxFinish)) maxFinish = fDt;
      sumPlannedDays += act.plannedActDays || 0;
      sumActualDays += act.actualActDays || 0;
      totalActDaysUnderParent += act.durDays || 0;
    });
    node.totalActivityDays = totalActDaysUnderParent;
    // Update Start and Finish based on sub-activities' date range when sub-activities exist
    if (minStart && startCol) {
      node.row[startCol] = formatIsoToMsProjectDate(toLocalIsoDate(minStart));
    }
    if (maxFinish && finishCol) {
      node.row[finishCol] = formatIsoToMsProjectDate(toLocalIsoDate(maxFinish));
    }
    // Parent DURATION (DAYS) is always the working-day range from earliest Start to latest Finish
    if (durCol && minStart && maxFinish && maxFinish >= minStart) {
      node.row[durCol] = String(Math.max(1, countMainExcelWorkDays(minStart, maxFinish)));
    }
    const programTotalDays = Number(state.milestoneTracker?.totalProjectDays) || MILESTONE_TOTAL_PROJECT_DAYS;
    const planShare = programTotalDays > 0 ? Number(((sumPlannedDays / programTotalDays) * 100).toFixed(2)) : 0;
    const actualShare = programTotalDays > 0 ? Number(((sumActualDays / programTotalDays) * 100).toFixed(2)) : 0;
    node.planNum = planShare;
    node.actualNum = actualShare;
    node.variance = Number((actualShare - planShare).toFixed(2));
    if (node.planCol) node.row[node.planCol] = String(planShare);
    if (node.actualCol) node.row[node.actualCol] = String(actualShare);
  }
  return wbsNodes;
}
let _defaultCollapsedSheets = new Set();
function renderActiveTable() {
  const gridHead = document.getElementById("gridHead");
  const gridBody = document.getElementById("gridBody");
  if (!gridHead || !gridBody) return;
  const _winX = window.scrollX;
  const _winY = window.scrollY;
  const _tableWrap = gridBody.closest(".table-responsive");
  const _tblTop = _tableWrap ? _tableWrap.scrollTop : 0;
  const _tblLeft = _tableWrap ? _tableWrap.scrollLeft : 0;
  const rawRows = state.sheets[state.activeSheet] || [];
  const wbsNodes = recalculateMainTaskRollups(rawRows);
  if (!_defaultCollapsedSheets.has(state.activeSheet)) {
    const sevenScopeIndices = new Set();
    MAIN_EXCEL_SEVEN_SCOPES.forEach((sc) => {
      const hit = wbsNodes.find((n) => sc.matchRegex.test(String(n.row?.[n.taskCol] || "").trim()));
      if (hit) sevenScopeIndices.add(hit.index);
    });
    const ancestorOfSevenScope = new Set();
    sevenScopeIndices.forEach((idx) => {
      let p = wbsNodes[idx]?.parentIndex ?? -1;
      while (p !== -1) {
        ancestorOfSevenScope.add(p);
        p = wbsNodes[p]?.parentIndex ?? -1;
      }
    });
    const isAtOrUnderSevenScope = (idx) => {
      if (ancestorOfSevenScope.has(idx)) return false;
      let cur = idx;
      while (cur !== -1) {
        if (sevenScopeIndices.has(cur)) return true;
        cur = wbsNodes[cur]?.parentIndex ?? -1;
      }
      return false;
    };
    wbsNodes.forEach((n) => {
      if (!n.hasChildren) return;
      if (sevenScopeIndices.size > 0) {
        if (isAtOrUnderSevenScope(n.index)) {
          state.collapsedNodes.add(n.index);
        }
      } else if (n.level >= 2) {
        state.collapsedNodes.add(n.index);
      }
    });
    _defaultCollapsedSheets.add(state.activeSheet);
  }
  const editable = canCurrentUserEdit();
  const columns = rawRows.length > 0 ? Object.keys(rawRows[0]).filter((k) => !String(k).startsWith("_")) : [];
  const hasVarianceData = wbsNodes.some((n) => n.variance !== null);
  const durCol = columns.find((k) => /duration/i.test(k));
  const startCol = columns.find((k) => /^start/i.test(k));
  const finishCol = columns.find((k) => /^finish|^end/i.test(k));
  const sampleActualCol = wbsNodes[0]?.actualCol || null;
  const samplePlanCol = wbsNodes[0]?.planCol || null;
  gridHead.innerHTML = "";
  const headRow = document.createElement("tr");
  columns.forEach((col) => {
    const th = document.createElement("th");
    th.className = "text-nowrap";
    let headerLabel = col === durCol ? "Days" : col;
    if (col === samplePlanCol) {
      headerLabel = "% Planned";
    } else if (col === sampleActualCol) {
      headerLabel = "% Actual";
    }
    th.textContent = headerLabel;
    headRow.appendChild(th);
  });
  if (hasVarianceData) {
    const varTh = document.createElement("th");
    varTh.className = "text-nowrap";
    varTh.textContent = "Status";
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
        const toggleNodeExpansion = (e) => {
          if (e) e.stopPropagation();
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
        if (node.hasChildren) {
          const arrowSpan = document.createElement("span");
          arrowSpan.className = "cbe-purple-text fw-bold user-select-none";
          arrowSpan.style.display = "inline-flex";
          arrowSpan.style.alignItems = "center";
          arrowSpan.style.justifyContent = "center";
          arrowSpan.style.width = "22px";
          arrowSpan.style.height = "22px";
          arrowSpan.style.cursor = "pointer";
          arrowSpan.title = isCollapsed || state.viewFilter === "summary" ? "Expand sub-items" : "Collapse sub-items";
          arrowSpan.textContent = isCollapsed || state.viewFilter === "summary" ? "▸" : "▾";
          arrowSpan.onclick = toggleNodeExpansion;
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
        pctSpan.textContent = String(cellText).replace(/%$/, "");
  if (editable) {
          pctSpan.contentEditable = "true";
          pctSpan.style.minWidth = "38px";
          pctSpan.style.cursor = "text";
          pctSpan.title = node.hasChildren
            ? "Click to enter milestone % Actual (distributed by duration across child activities)"
            : "Click to edit completion %";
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
            const formatted = !isNaN(num) ? String(Math.min(100, Math.max(0, num))) : "0";
            pctSpan.textContent = formatted;
            if (node.hasChildren) {
              if (distributeValueToLeafSubActivities(node, wbsNodes, col, formatted)) {
                markUnsaved(true);
                renderWorkspace();
                warnManagerIfSummaryMainMismatch(false);
              }
            } else if (state.sheets[state.activeSheet][node.index][col] !== formatted) {
              state.sheets[state.activeSheet][node.index][col] = formatted;
              state.sheets[state.activeSheet][node.index]._actualChangedByEditor = true;
              markUnsaved(true);
              renderWorkspace();
              warnManagerIfSummaryMainMismatch(false);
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
      } else if (editable && !node.hasChildren && (col === startCol || col === finishCol)) {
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
          delete state.sheets[state.activeSheet][node.index]._manualDur;
          if (durCol && startCol && finishCol) {
            const sDt = parseMainExcelDate(state.sheets[state.activeSheet][node.index][startCol]);
            const fDt = parseMainExcelDate(state.sheets[state.activeSheet][node.index][finishCol]);
            if (sDt && fDt && fDt >= sDt) {
              const workDays = Math.max(1, countMainExcelWorkDays(sDt, fDt));
              state.sheets[state.activeSheet][node.index][durCol] = String(workDays);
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
        if (editable && !node.hasChildren) {
          td.contentEditable = "true";
          td.style.cursor = "text";
          td.title = "Click to edit activity duration (days)";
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
              state.sheets[state.activeSheet][node.index]._manualDur = true;
              markUnsaved(true);
              renderWorkspace();
            }
          });
        }
      } else {
        td.textContent = String(cellText).replace(/%$/, "");
        if (col === node.planCol) {
          td.classList.add("fw-semibold");
          if (node.variance !== null && node.variance < 0) td.classList.add("text-danger");
        }
  if (editable && col !== node.planCol && col !== node.actualCol && !node.hasChildren) {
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
              parsedVal = !isNaN(num) ? String(Math.min(100, Math.max(0, num))) : "0";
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
  if (_tableWrap) {
    _tableWrap.scrollTop = _tblTop;
    _tableWrap.scrollLeft = _tblLeft;
  }
  window.scrollTo({ left: _winX, top: _winY, behavior: "instant" });
}
function updateKpiCards() {
  const sheetNames = Object.keys(state.sheets);
  const rawRows = state.sheets[state.activeSheet] || [];
  const wbsNodes = recalculateMainTaskRollups(rawRows);
  const kpiSheets = document.getElementById("kpiSheets");
  if (kpiSheets) kpiSheets.textContent = sheetNames.length;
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
    const overallActual = +(weightedActual / totalWeight).toFixed(2);
    if (kpiLabel) {
      kpiLabel.textContent = "Overall Progress";
    }
    kpiNumericSum.textContent = `${overallActual}%`;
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
  if (loginForm && !loginForm.dataset.bound) {
    loginForm.dataset.bound = "1";
    loginForm.addEventListener("submit", async (e) => {
    e.preventDefault();
    const submitBtn = loginForm.querySelector('button[type="submit"]');
    const origBtnHtml = submitBtn?.innerHTML;
    const enteredName = document.getElementById("loginNameInput").value.trim();
    const enteredPass = document.getElementById("adminPinInput")?.value.trim() || "";
    if (submitBtn) {
      submitBtn.disabled = true;
      submitBtn.innerHTML = '<span class="spinner-border spinner-border-sm me-1"></span> Syncing Cloud Credentials...';
    }
    try {
      const fbState = await fetchPortalStateFromFirestore();
      if (fbState) applyRemoteWorkbook(fbState);
    } catch (_) {}
    let matchedUser = findRegisteredUser(enteredName);
    if (!matchedUser) {
      await fetchLatestFromJavaBackend(true, 0);
      matchedUser = findRegisteredUser(enteredName);
    }
    if (submitBtn) {
      submitBtn.disabled = false;
      submitBtn.innerHTML = origBtnHtml;
    }
    if (!matchedUser) {
      alert("Access Denied: Your username has not been created by the Admin yet (or Admin has not clicked 'Publish to Cloud' on desktop).");
      return;
    }
    if (enteredPass !== matchedUser.password) {
      // Double-check backend / Firestore in case password was updated on another device just moments ago
      try {
        const fbLatest = await fetchPortalStateFromFirestore();
        if (fbLatest) applyRemoteWorkbook(fbLatest);
      } catch (_) {}
      try {
        await fetchLatestFromJavaBackend(true, 0);
      } catch (_) {}
      matchedUser = findRegisteredUser(enteredName) || matchedUser;
    }
    if (enteredPass !== matchedUser.password) {
      alert(`Incorrect password for ${matchedUser.username}. Make sure the updated password was published to Cloud from the other device, or use default password: ${DEFAULT_TEMP_PASSWORD}`);
      return;
    }
    state.user = { name: matchedUser.username, role: matchedUser.role };
    localStorage.setItem("weeklysync_session", JSON.stringify(state.user));
    localStorage.setItem("weeklysync_last_active", String(Date.now()));
    applySessionUI();
    });
  }
  document.getElementById("excelFileInput")?.addEventListener("change", async (e) => {
    const file = e.target.files[0];
    if (!file) return;
    const isMppOrXml = /\.(mpp|xml)$/i.test(file.name);
    if (isMppOrXml) {
      setSyncStatus("Parsing MS Project (.mpp)...", "text-bg-warning");
      try {
        const formData = new FormData();
        formData.append("file", file);
        const res = await fetch(`${JAVA_API_BASE}/upload-mpp`, {
          method: "POST",
          headers: {
            "X-User-Role": state.user?.role || "Developer",
            "X-User-Name": state.user?.name || "Sabona"
          },
          body: formData
        });
        if (!res.ok) {
          throw new Error(`Server returned status ${res.status}`);
        }
        const apiRes = await res.json();
        const normalizedNew = normalizeSheetsMap(apiRes?.sheets || {});
        const newTabNames = Object.keys(normalizedNew);
        if (newTabNames.length === 0) {
          throw new Error("No tasks were extracted from the MS Project file.");
        }
        const targetTab =
          newTabNames.find((name) => !state.sheets[name]) ||
          newTabNames[newTabNames.length - 1];
        state.sheets = { ...state.sheets, ...normalizedNew };
        state.activeSheet = targetTab;
        state.collapsedNodes.clear();
        _defaultCollapsedSheets.delete(state.activeSheet);
        markUnsaved(true);
        renderWorkspace();
        setSyncStatus("Synced", "text-bg-success");
      } catch (err) {
        console.error("MS Project (.mpp) upload failed:", err);
        setSyncStatus("Upload Failed", "text-bg-danger");
        alert("Could not parse .mpp file on server: " + err.message);
      } finally {
        e.target.value = "";
      }
      return;
    }
    const uploadedSheets = await parseExcelFile(file);
    if (Array.isArray(state.deletedSheets)) {
      const uploadedLower = new Set(Object.keys(uploadedSheets).map((k) => k.toLowerCase()));
      state.deletedSheets = state.deletedSheets.filter((d) => !uploadedLower.has(d.toLowerCase()));
      localStorage.setItem("weeklysync_deleted_sheets", JSON.stringify(state.deletedSheets));
    }
    state.sheets = { ...state.sheets, ...uploadedSheets };
    state.activeSheet = Object.keys(uploadedSheets)[0];
    state.collapsedNodes.clear();
    _defaultCollapsedSheets.delete(state.activeSheet);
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
    if (Array.isArray(state.deletedSheets)) {
      state.deletedSheets = state.deletedSheets.filter((d) => d.toLowerCase() !== cleanName.toLowerCase());
      localStorage.setItem("weeklysync_deleted_sheets", JSON.stringify(state.deletedSheets));
    }
    state.sheets[cleanName] = [
      {
        "Task Name": "1 New Workstream",
        "Duration": "10",
        "Start": "Mon 12/1/26",
        "Finish": "Fri 12/12/26",
        "% Actual Complete": "0%",
        "%Plan complete": "0%"
      }
    ];
    state.activeSheet = cleanName;
    markUnsaved(true);
    renderWorkspace();
  });
  document.getElementById("publishCloudBtn")?.addEventListener("click", async () => {
    const btn = document.getElementById("publishCloudBtn");
    if (canCurrentUserEdit()) {
      const gapReport = findSummaryVsMainDiscrepancies();
      if (gapReport.hasGap) {
        const proceed = await new Promise((resolve) => {
          warnManagerIfSummaryMainMismatch(true);
          const modalEl = document.getElementById("syncMismatchWarningModal");
          const alignBtn = document.getElementById("autoAlignMainToSummaryBtn");
          let decided = false;
          const cleanupAndResolve = (val) => {
            if (decided) return;
            decided = true;
            alignBtn?.removeEventListener("click", onAlignClick);
            modalEl?.removeEventListener("hidden.bs.modal", onHidden);
            resolve(val);
          };
          const onAlignClick = () => {
            syncAllSummaryMilestonesToMainExcel();
            markUnsaved(true);
            renderWorkspace();
            if (modalEl && window.bootstrap) {
              bootstrap.Modal.getInstance(modalEl)?.hide();
            }
            cleanupAndResolve(true);
          };
          const onHidden = () => {
            cleanupAndResolve(true);
          };
          alignBtn?.addEventListener("click", onAlignClick);
          modalEl?.addEventListener("hidden.bs.modal", onHidden);
        });
        if (!proceed) return;
      }
    }
    btn.disabled = true;
    btn.innerHTML = '<span class="spinner-border spinner-border-sm me-1"></span> Publishing...';
    try {
      let updatedAt = new Date().toISOString();
      let synced = false;
      let lastFbError = null;
      let lastApiError = null;
      const publisher = state.user?.name || "Sabona";
      try {
        const fbRes = await publishPortalStateToCloud(publisher);
        if (fbRes?.updatedAt) updatedAt = fbRes.updatedAt;
        synced = true;
      } catch (fbErr) {
        lastFbError = fbErr;
        console.warn("Firestore sync failed:", fbErr);
      }
      try {
        const apiRes = await syncWorkbookToJavaBackend();
        if (apiRes?.updatedAt) updatedAt = apiRes.updatedAt;
        synced = true;
      } catch (apiErr) {
        lastApiError = apiErr;
        console.warn("Java backend sync waking up:", apiErr);
      }
      if (synced) {
        commitPlannedOnSuccessfulPublish(toLocalIsoDate(new Date(updatedAt)));
        renderMilestoneTracker();
        renderWorkspace();
        const updatedEl = document.getElementById("kpiUpdated");
        if (updatedEl) updatedEl.textContent = new Date(updatedAt).toLocaleString();
        markUnsaved(false);
      } else {
        const detail = lastFbError?.message || lastApiError?.message || "Network unavailable";
        alert(`Sync failed (${detail}). Please check your internet connection or Firebase rules and click Publish again.`);
      }
    } finally {
      btn.disabled = false;
      btn.innerHTML = '<i class="bi bi-cloud-arrow-up-fill"></i> Publish';
    }
  });
  document.getElementById("tableSearchInput")?.addEventListener("input", (e) => {
    state.searchQuery = e.target.value;
    renderActiveTable();
  });
  document.getElementById("exportExcelBtn")?.addEventListener("click", exportExactCbsWorkbookWithDropdowns);
  document.getElementById("switchUserBtn")?.addEventListener("click", () => {
    forceUnblockPageOverlay();
    state.user = null;
    localStorage.removeItem("weeklysync_session");
    enforceStrictLoginGate();
    renderCustomLoginCardUI();
    bindEvents();
    document.querySelectorAll(".modal-backdrop").forEach((el) => el.remove());
    document.body.classList.remove("modal-open");
    document.body.style.removeProperty("overflow");
    document.body.style.removeProperty("padding-right");
    const modalEl = document.getElementById("authModal");
    if (modalEl && window.bootstrap) {
      authModalInstance = bootstrap.Modal.getOrCreateInstance(modalEl);
      authModalInstance.show();
    }
  });
  document.getElementById("dismissApkBannerBtn")?.addEventListener("click", () => {
    sessionStorage.setItem("weeklysync_apk_dismissed", "1");
    document.getElementById("apkBanner")?.classList.add("d-none");
    document.getElementById("footerApkDownloadBox")?.classList.add("d-none");
  });
}
function evaluateApkBannerVisibility() {
  const isStandalone =
    window.matchMedia("(display-mode: standalone)").matches || window.navigator.standalone === true;
  // Hide any floating popup banner so the screen stays clean and buttons are never covered
  const popupBanner = document.getElementById("apkBanner");
  if (popupBanner) {
    popupBanner.classList.add("d-none");
    popupBanner.style.display = "none";
  }
  if (isStandalone || document.getElementById("footerApkDownloadBox")) return;
  const box = document.createElement("div");
  box.id = "footerApkDownloadBox";
  box.className = "card my-3 border-0 shadow-sm";
  box.style.backgroundColor = "#f6eef6";
  box.innerHTML = `
    <div class="card-body py-3 px-3 d-flex flex-wrap align-items-center justify-content-between gap-2">
      <div>
        <div class="fw-bold cbe-purple-text small">
          <i class="bi bi-phone-fill me-1"></i> Install App
        </div>
        <div class="small text-muted">Install for instant full-screen access.</div>
      </div>
      <button type="button" id="footerInstallAppBtn" class="btn btn-sm btn-cbe-primary fw-semibold">
        <i class="bi bi-download me-1"></i> Install App
      </button>
    </div>
  `;
  const footerEl = document.querySelector("footer");
  const mainEl = document.querySelector("main");
  if (footerEl && footerEl.parentNode) {
    footerEl.parentNode.insertBefore(box, footerEl);
  } else if (mainEl) {
    mainEl.appendChild(box);
  } else {
    document.body.appendChild(box);
  }
  document.getElementById("footerInstallAppBtn")?.addEventListener("click", async () => {
    if (deferredInstallPrompt) {
      deferredInstallPrompt.prompt();
      const choice = await deferredInstallPrompt.userChoice;
      if (choice?.outcome === "accepted") {
        box.remove();
      }
      deferredInstallPrompt = null;
      return;
    }
    // Fallback: check if weeklysync.apk exists on the server before downloading
    try {
      const headRes = await fetch("./weeklysync.apk", { method: "HEAD" });
      if (headRes.ok) {
        const a = document.createElement("a");
        a.href = "./weeklysync.apk";
        a.download = "WeeklySync.apk";
        a.click();
        return;
      }
    } catch (_) {}
    alert(
      "To install WeeklySync on your device:\n\n" +
      "• Android (Chrome): Tap the 3-dot menu (⋮) at the top-right and select 'Add to Home screen' or 'Install app'.\n" +
      "• iPhone (Safari): Tap the Share icon and select 'Add to Home Screen'.\n" +
      "• Desktop (Chrome/Edge): Click the Install icon in the right side of the address bar."
    );
  });
}
function registerServiceWorker() {
  if ("serviceWorker" in navigator) {
    navigator.serviceWorker.register("./sw.js").then((reg) => reg.update()).catch(console.error);
  }
}
/* ==================== 9. EXACT CBS EXCEL EXPORT (OUTLINE GROUPING + DROPDOWNS) & CHARTS ==================== */
let statusBarChartInstance = null;
let statusPieChartInstance = null;
function ensureExternalVisualLibraries() {
  if (!window.Chart && !document.getElementById("chartjsCdnScript")) {
    const c = document.createElement("script");
    c.id = "chartjsCdnScript";
    c.src = "https://cdn.jsdelivr.net/npm/chart.js@4.4.3/dist/chart.umd.min.js";
    c.onload = () => {
      renderMilestoneTracker();
      renderDashboardStatusCharts();
        };
    document.head.appendChild(c);
  }
  if (!window.JSZip && !document.getElementById("jszipCdnScript")) {
    const z = document.createElement("script");
    z.id = "jszipCdnScript";
    z.src = "https://cdn.jsdelivr.net/npm/jszip@3.10.1/dist/jszip.min.js";
    document.head.appendChild(z);
  }
  if (!window.ExcelJS && !document.getElementById("exceljsCdnScript")) {
    const e = document.createElement("script");
    e.id = "exceljsCdnScript";
    e.src = "https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js";
    document.head.appendChild(e);
  }
}
function colIndexToExcelLetter(colIdxZeroBased) {
  let n = colIdxZeroBased + 1;
  let s = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}
async function exportExactCbsWorkbookWithDropdowns() {
  const filename = `CBE_CBS_Upgrade_Report_${new Date().toISOString().slice(0, 10)}.xlsx`;
  // Use ExcelJS if loaded so we get exact CBE purple/gold styling, WBS outline (+/-) collapse groups, AND native Excel Data Validation dropdowns
  if (window.ExcelJS) {
    try {
      const wb = new window.ExcelJS.Workbook();
      wb.creator = "Commercial Bank of Ethiopia - CBS Portal";
      wb.created = new Date();
      for (const [sheetName, rawRows] of Object.entries(state.sheets)) {
        const safeSheetName = sheetName.replace(/[\\/?*[\]:]/g, " ").slice(0, 31) || "Sheet1";
        const ws = wb.addWorksheet(safeSheetName, {
          views: [{ state: "frozen", ySplit: 4 }],
          properties: { outlineLevelRow: 7 }
        });
        const wbsNodes = recalculateMainTaskRollups(rawRows);
        const baseCols = rawRows.length > 0 ? Object.keys(rawRows[0]) : ["Task Name", "Duration", "Start", "Finish", "% Actual Complete", "%Plan complete"];
        const hasStatusCol = baseCols.some((c) => /status|variance/i.test(c));
        const exportCols = hasStatusCol ? [...baseCols] : [...baseCols, "Status / Variance"];
        const totalCols = exportCols.length;
        const lastColLetter = colIndexToExcelLetter(totalCols - 1);
        // Title Banner Row 1 & Row 2
        ws.mergeCells(`A1:${lastColLetter}1`);
        const r1 = ws.getCell("A1");
        r1.value = "COMMERCIAL BANK OF ETHIOPIA — CORE BANKING SYSTEM (CBS) R26 UPGRADE";
        r1.font = { name: "Calibri", size: 13, bold: true, color: { argb: "FFFFFFFF" } };
        r1.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF6F1D6C" } };
        r1.alignment = { vertical: "middle", horizontal: "left", indent: 1 };
        ws.getRow(1).height = 26;
        ws.mergeCells(`A2:${lastColLetter}2`);
        const r2 = ws.getCell("A2");
        r2.value = `Sheet: ${sheetName}   |   Exported: ${new Date().toLocaleString()}   |   Use left outline (+/-) to expand/collapse WBS tasks`;
        r2.font = { name: "Calibri", size: 9.5, italic: true, color: { argb: "FF3B0D39" } };
        r2.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFF2C94C" } };
        r2.alignment = { vertical: "middle", horizontal: "left", indent: 1 };
        ws.getRow(2).height = 20;
        ws.getRow(3).height = 8;
        // Header Row 4
        const headerRow = ws.getRow(4);
        headerRow.height = 24;
        exportCols.forEach((colName, cIdx) => {
          const cell = headerRow.getCell(cIdx + 1);
          cell.value = colName;
          cell.font = { name: "Calibri", size: 10.5, bold: true, color: { argb: "FFFFFFFF" } };
          cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF842580" } };
          cell.alignment = {
            vertical: "middle",
            horizontal: cIdx === 0 ? "left" : "center",
            wrapText: true
          };
          cell.border = {
            top: { style: "thin", color: { argb: "FFA88938" } },
            bottom: { style: "medium", color: { argb: "FFA88938" } },
            left: { style: "thin", color: { argb: "FFD9C6D8" } },
            right: { style: "thin", color: { argb: "FFD9C6D8" } }
          };
        });
        // AutoFilter on header row
        ws.autoFilter = `A4:${lastColLetter}4`;
        const statusColIdx = exportCols.findIndex((c) => /status|variance/i.test(c));
        const actualColIdx = exportCols.findIndex((c) => /%\s*compl|actual/i.test(c));
        const planColIdx = exportCols.findIndex((c) => /%\s*plan/i.test(c));
        const ownerColIdx = exportCols.findIndex((c) => /owner|responsible|assigned/i.test(c));
        const uniqueOwners = [
          ...new Set(
            rawRows
              .map((r) => (ownerColIdx !== -1 ? String(r[exportCols[ownerColIdx]] || "").trim() : ""))
              .filter(Boolean)
          )
        ];
        // In Excel outline view, child rows under a parent have outlineLevel >= 1 and summaryBelow = false puts +/- on the parent row
        ws.properties.outlineProperties = { summaryBelow: false, summaryRight: false };
        // Data Rows starting at Row 5
        wbsNodes.forEach((node, rIdx) => {
          const excelRowNum = rIdx + 5;
          const row = ws.getRow(excelRowNum);
          row.height = 21;
          const effectiveLevel = node.hasChildren ? Math.max(0, (node.level || 0)) : Math.max(1, (node.level || 0) + 1);
          row.outlineLevel = Math.min(7, effectiveLevel);
          const derivedStatus =
            node.actualNum === 100 && (isNaN(node.planNum) || node.planNum === 100)
              ? "Completed"
              : node.variance !== null && node.variance < 0
              ? "Behind Plan"
              : node.variance !== null && node.variance > 0
              ? "Ahead of Plan"
              : node.actualNum > 0
              ? "In Progress"
              : "Scheduled";
          exportCols.forEach((colName, cIdx) => {
            const cell = row.getCell(cIdx + 1);
            let val = colName === "Status / Variance" && !hasStatusCol ? derivedStatus : (node.row[colName] ?? "");
            if (cIdx === 0) {
              val = `${"   ".repeat(node.level || 0)}${String(val).trim()}`;
              cell.alignment = { vertical: "middle", horizontal: "left" };
            } else {
              cell.alignment = { vertical: "middle", horizontal: "center" };
            }
            cell.value = val;
            cell.font = {
              name: "Calibri",
              size: 10,
              bold: Boolean(node.hasChildren),
              color: { argb: node.hasChildren ? "FF4A1047" : "FF1F2937" }
            };
            if (node.hasChildren) {
              cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFF3E8F3" } };
            } else if (derivedStatus === "Behind Plan") {
              cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFDECEC" } };
            }
            cell.border = {
              top: { style: "thin", color: { argb: "FFE5E7EB" } },
              bottom: { style: "thin", color: { argb: "FFE5E7EB" } },
              left: { style: "thin", color: { argb: "FFE5E7EB" } },
              right: { style: "thin", color: { argb: "FFE5E7EB" } }
            };
          });
          // Native Excel Dropdown on Status column
          if (statusColIdx !== -1) {
            const statusCell = row.getCell(statusColIdx + 1);
            statusCell.dataValidation = {
              type: "list",
              allowBlank: true,
              formulae: ['"Completed,In Progress,Scheduled,Behind Plan,Ahead of Plan,Blocked"'],
              showErrorMessage: true,
              errorTitle: "Invalid Status",
              error: "Select a valid status from the dropdown list."
            };
          }
          // Native Excel Dropdown on % Actual Complete & %Plan complete columns
          [actualColIdx, planColIdx].forEach((pIdx) => {
            if (pIdx !== -1) {
              row.getCell(pIdx + 1).dataValidation = {
                type: "list",
                allowBlank: true,
                formulae: ['"0%,10%,20%,25%,30%,40%,50%,60%,70%,75%,80%,90%,100%"']
              };
            }
          });
          // Native Excel Dropdown on Owner / Responsible column if present
          if (ownerColIdx !== -1 && uniqueOwners.length > 0) {
            const ownerList = uniqueOwners.join(",").slice(0, 240);
            row.getCell(ownerColIdx + 1).dataValidation = {
              type: "list",
              allowBlank: true,
              formulae: [`"${ownerList}"`]
            };
          }
        });
        // Auto-fit column widths
        exportCols.forEach((colName, cIdx) => {
          const col = ws.getColumn(cIdx + 1);
          if (cIdx === 0) {
            col.width = 56;
          } else if (/start|finish/i.test(colName)) {
            col.width = 16;
          } else if (/status/i.test(colName)) {
            col.width = 18;
          } else {
            col.width = Math.max(14, colName.length + 4);
          }
        });
      }
      // Also include Executive Project Status Slides summary tab with Status dropdown
      const slidesSheet = wb.addWorksheet("Executive Project Slides");
      const slideHeaders = ["Project Name", "Vendor / PM", "Period", "Status", "Cumulative Plan", "Cumulative Actual", "Deviation", "Contract Details"];
      const sHead = slidesSheet.getRow(1);
      sHead.height = 24;
      slideHeaders.forEach((h, i) => {
        const c = sHead.getCell(i + 1);
        c.value = h;
        c.font = { bold: true, color: { argb: "FFFFFFFF" } };
        c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF6F1D6C" } };
        c.alignment = { vertical: "middle", horizontal: i === 0 ? "left" : "center" };
      });
      getVisibleSlidesForCurrentUser().forEach((rawProj, idx) => {
        const p = normalizeProjectSlide(rawProj);
        const r = slidesSheet.getRow(idx + 2);
        r.values = [
          p.projectName,
          p.vendorLine,
          p.weekPeriod,
          p.statusBanner,
          p.kpiRows[0]?.planVal || "",
          p.kpiRows[0]?.actualVal || "",
          p.kpiRows[0]?.devVal || "",
          p.contractDetails
        ];
        r.getCell(4).dataValidation = {
          type: "list",
          allowBlank: true,
          formulae: ['"On track,OVERALL: Green,IN PROGRESS,DELAYED,FORMAL PROJECT KICK-OFF HELD"']
        };
      });
      slidesSheet.columns = [
        { width: 34 }, { width: 42 }, { width: 24 }, { width: 24 }, { width: 16 }, { width: 16 }, { width: 16 }, { width: 48 }
      ];
      const buffer = await wb.xlsx.writeBuffer();
      const blob = new Blob([buffer], {
        type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
      });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = filename;
      a.click();
      setTimeout(() => URL.revokeObjectURL(url), 5000);
      return;
    } catch (err) {
      console.warn("ExcelJS formatted export fallback to SheetJS:", err);
    }
  }
  // Fallback to SheetJS if ExcelJS hasn't finished loading
  exportWorkbookToXlsx(state.sheets, filename);
}
const MAIN_EXCEL_SEVEN_SCOPES = [
  { code: "1.1.1", label: "1.1.1 Transact Main", shortLabel: "1.1.1 Transact Main", matchRegex: /^1\.1\.1\b|transact\s*main/i },
  { code: "1.1.2", label: "1.1.2 Transact Subsidiaries", shortLabel: "1.1.2 Transact Subs", matchRegex: /^1\.1\.2\b|transact\s*sub/i },
  { code: "1.2.1", label: "1.2.1 AC to AA Conversion & Migration", shortLabel: "1.2.1 AC to AA", matchRegex: /^1\.2\.1\b|ac\s*(?:to|->|-)\s*aa/i },
  { code: "1.2.2", label: "1.2.2 MM to AD Data Migration & Extraction", shortLabel: "1.2.2 MM to AD", matchRegex: /^1\.2\.2\b|mm\s*(?:to|->|-)\s*ad/i },
  { code: "1.3", label: "1.3 Temenos Payment Hub (TPH) Implementation", shortLabel: "1.3 TPH", matchRegex: /^1\.3\b|\btph\b|payment\s*hub/i },
  { code: "1.4.1", label: "1.4.1 OCP Main", shortLabel: "1.4.1 OCP Main", matchRegex: /^1\.4\.1\b|ocp\s*main/i },
  { code: "1.4.2", label: "1.4.2 OCP Subsidiaries", shortLabel: "1.4.2 OCP Subs", matchRegex: /^1\.4\.2\b|ocp\s*sub/i }
];
function computeSevenScopesPlannedVsActual(wbsNodes) {
  return MAIN_EXCEL_SEVEN_SCOPES.map((sc) => {
    const matched = (wbsNodes || []).find((n) => {
      const title = String(n.row?.[n.taskCol] || "").trim();
      return sc.matchRegex.test(title);
    });
    const plannedPct = matched && !isNaN(matched.planNum) ? Number(Number(matched.planNum).toFixed(2)) : 0;
    const actualPct = matched && !isNaN(matched.actualNum) ? Number(Number(matched.actualNum).toFixed(2)) : 0;
    return {
      code: sc.code,
      label: sc.label,
      shortLabel: sc.shortLabel,
      plannedPct,
      actualPct
    };
  });
}
function injectDashboardStatusCharts() {
  const homeSec = document.getElementById("homeSection");
  const kpiRow = document.getElementById("kpiRow");
  if (!homeSec || document.getElementById("wbsVisualChartsCard")) return;
  const card = document.createElement("div");
  card.id = "wbsVisualChartsCard";
  card.className = "card ws-pc-phone-card mt-3 bg-white";
  card.innerHTML = `
    <div class="card-header ws-pc-phone-header text-white py-2 px-3 d-flex flex-wrap align-items-center justify-content-between gap-2">
      <div class="fw-bold text-white" style="color: #ffffff !important;">
        <i class="bi bi-bar-chart-line-fill me-2" style="color: #f2c94c;"></i>Project Status Analytics
      </div>
      <span class="small text-white" style="opacity: 0.9;">%Planned vs. %Actual across all 7 main scopes</span>
    </div>
    <div class="card-body p-3">
      <div class="row g-3 align-items-center">
        <div class="col-lg-8">
          <div class="p-2 border rounded bg-light" style="height: 295px; position: relative;">
            <canvas id="wbsBarChartCanvas"></canvas>
          </div>
        </div>
        <div class="col-lg-4">
          <div class="p-2 border rounded bg-light" style="height: 295px; position: relative;">
            <canvas id="wbsPieChartCanvas"></canvas>
          </div>
        </div>
      </div>
    </div>
  `;
  if (kpiRow && kpiRow.nextSibling) {
    homeSec.insertBefore(card, kpiRow.nextSibling);
  } else {
    homeSec.prepend(card);
  }
}
function renderDashboardStatusCharts() {
  if (!window.Chart) return;
  const barCanvas = document.getElementById("wbsBarChartCanvas");
  const pieCanvas = document.getElementById("wbsPieChartCanvas");
  if (!barCanvas || !pieCanvas) return;
  const rawRows = state.sheets[state.activeSheet] || [];
  const wbsNodes = recalculateMainTaskRollups(rawRows);
  const scopeMetrics = computeSevenScopesPlannedVsActual(wbsNodes);
  const scopeLabels = scopeMetrics.map((m) => m.shortLabel);
  const scopePlannedVals = scopeMetrics.map((m) => m.plannedPct);
  const scopeActualVals = scopeMetrics.map((m) => m.actualPct);
  const rootNode = wbsNodes.find((n) => n.level === 0 && !isNaN(n.actualNum)) || wbsNodes.find((n) => n.level === 0);
  const actualPct = rootNode && !isNaN(rootNode.actualNum) ? Number(rootNode.actualNum.toFixed(2)) : 0;
  const planPct = rootNode && !isNaN(rootNode.planNum) ? Number(rootNode.planNum.toFixed(2)) : 0;
  const deviationPct = Number((actualPct - planPct).toFixed(2));
  const remainingPct = Math.max(0, Number((100 - actualPct).toFixed(2)));
  if (statusBarChartInstance) statusBarChartInstance.destroy();
  statusBarChartInstance = new window.Chart(barCanvas, {
    plugins: [wsDecimalValueLabelsPlugin],
    type: "bar",
    data: {
      labels: scopeLabels,
      datasets: [
        {
          label: "% Planned",
          data: scopePlannedVals,
          backgroundColor: "#6f1d6c",
          borderRadius: 4,
          barPercentage: 0.82,
          categoryPercentage: 0.72
        },
        {
          label: "% Actual",
          data: scopeActualVals,
          backgroundColor: "#10b981",
          borderRadius: 4,
          barPercentage: 0.82,
          categoryPercentage: 0.72
        }
      ]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      layout: { padding: { top: 20, bottom: 8 } },
      plugins: {
        title: {
          display: true,
          text: "%Planned vs. %Actual by Scope (7 Main Scopes)",
          color: "#6f1d6c",
          font: { weight: "bold", size: 12 }
        },
        legend: { position: "bottom" },
        tooltip: {
          callbacks: {
            label: (ctx) => `${ctx.dataset.label}: ${Number(ctx.parsed.y || 0).toFixed(2)}%`
          }
        }
      },
      scales: {
        x: {
          ticks: {
            autoSkip: false,
            maxRotation: window.innerWidth < 576 ? 45 : 22,
            minRotation: window.innerWidth < 576 ? 35 : 0,
            font: { size: window.innerWidth < 576 ? 9 : 10 },
            callback: function(val) {
              const lbl = this.getLabelForValue(val) || "";
              if (window.innerWidth < 576) {
                return lbl.split(" ")[0];
              }
              return lbl;
            }
          }
        },
        y: {
          beginAtZero: true,
          suggestedMax: 100,
          ticks: { callback: (v) => `${v}%` }
        }
      }
    }
  });
  if (statusPieChartInstance) statusPieChartInstance.destroy();
  statusPieChartInstance = new window.Chart(pieCanvas, {
    plugins: [wsDecimalValueLabelsPlugin],
    type: "doughnut",
    data: {
      labels: [
        `%Actual Completed (${actualPct.toFixed(2)}%)`,
        `Remaining (${remainingPct.toFixed(2)}%)`
      ],
      datasets: [
        {
          data: [actualPct, remainingPct],
          backgroundColor: ["#10b981", "#6f1d6c"],
          borderWidth: 2,
          borderColor: "#ffffff"
        }
      ]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        title: {
          display: true,
          text: `Overall Program Status Breakdown (%)`,
          color: "#6f1d6c",
          font: { weight: "bold", size: 12 }
        },
        legend: { position: "bottom" },
        tooltip: {
          callbacks: {
            label: (ctx) => `${ctx.label}`
          }
        }
      }
    }
  });
}
function openCalcPlannedCalendarModal() {
  if (!canCurrentUserEdit()) return;
  let modal = document.getElementById("calcPlannedDateModal");
  if (!modal) {
    modal = document.createElement("div");
    modal.id = "calcPlannedDateModal";
    modal.className = "modal fade";
    modal.tabIndex = -1;
    modal.innerHTML = `
      <div class="modal-dialog modal-dialog-centered" style="max-width: 390px;">
        <div class="modal-content border-0 shadow-lg rounded-4 overflow-hidden">
          <div class="modal-header py-2 px-3 text-white" style="background: linear-gradient(125deg, #6f1d6c 0%, #4a1047 100%); border-bottom: 3px solid #c99a1e;">
            <h6 class="modal-title fw-bold mb-0">
              <i class="bi bi-calendar-check me-2" style="color: #f2c94c;"></i>Calculate % Planned Up To Date
            </h6>
            <button type="button" class="btn-close btn-close-white" data-bs-dismiss="modal"></button>
          </div>
          <div class="modal-body p-3">
            <form id="calcPlannedDateForm" class="vstack gap-3">
              <div>
                <label for="calcPlannedCalendarInput" class="form-label small fw-semibold mb-1">Select Target Date</label>
                <input type="date" id="calcPlannedCalendarInput" class="form-control form-control-sm fw-semibold" required />
                <div class="form-text" style="font-size: 0.74rem;">
                  If Finish is on or before selected date, cutoff is Finish; if Finish is after selected date, cutoff is the selected date.
                </div>
              </div>
              <button type="submit" class="btn btn-sm btn-cbe-primary w-100 fw-semibold rounded-pill py-2">
                <i class="bi bi-calculator me-1"></i>Apply % Planned (Draft)
              </button>
            </form>
          </div>
        </div>
      </div>
    `;
    document.body.appendChild(modal);
    document.getElementById("calcPlannedDateForm")?.addEventListener("submit", (e) => {
      e.preventDefault();
      const chosenIso = document.getElementById("calcPlannedCalendarInput")?.value || "";
      if (!/^\d{4}-\d{2}-\d{2}$/.test(chosenIso)) return;
      applyCalcPlannedDraftForDate(chosenIso);
      bootstrap.Modal.getInstance(modal)?.hide();
    });
  }
  const calInp = document.getElementById("calcPlannedCalendarInput");
  if (calInp) {
    calInp.value =
      state.milestoneTracker?.pendingPlannedCutoffDate ||
      state.milestoneTracker?.reportingCutoffDate ||
      toLocalIsoDate(new Date());
  }
  bootstrap.Modal.getOrCreateInstance(modal).show();
}
document.addEventListener("click", (e) => {
  if (e.target.closest("#calcSummaryPlanBtn")) {
    openCalcPlannedCalendarModal();
  }
});
init();
