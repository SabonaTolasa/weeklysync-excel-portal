import { initializeApp } from "https://www.gstatic.com/firebasejs/10.14.1/firebase-app.js";
import {
  getFirestore,
  doc,
  setDoc,
  getDoc,
  onSnapshot,
  collection,
  getDocs,
  deleteDoc
} from "https://www.gstatic.com/firebasejs/10.14.1/firebase-firestore.js";

const firebaseConfig = {
  apiKey: "AIzaSyCPYfZ_kQ7tu2fT-Q6tgrrT4HhNxUiCXTU",
  authDomain: "weeklysync-portal.firebaseapp.com",
  projectId: "weeklysync-portal",
  storageBucket: "weeklysync-portal.firebasestorage.app",
  messagingSenderId: "454857606212",
  appId: "1:454857606212:web:478a693a372e4e7402e811",
  measurementId: "G-YG5VD9QL67"
};

let db = null;
const isConfigured = firebaseConfig.apiKey && firebaseConfig.apiKey !== "YOUR_FIREBASE_API_KEY";

if (isConfigured) {
  const app = initializeApp(firebaseConfig);
  db = getFirestore(app);
}

const REPORT_DOC_ID = "active_weekly_report";

export async function publishWorkbookToFirestore(workbookState, publisherName) {
  const timestamp = new Date().toISOString();

  const portalMeta = {
    usersRegistry: workbookState.usersRegistry || [],
    execBrief: workbookState.execBrief || "",
    meeting: workbookState.meeting || null,
    comments: workbookState.comments || [],
    publishedProjectSlides: workbookState.publishedProjectSlides || [],
    slidesApprovalMeta: workbookState.slidesApprovalMeta || null,
    milestoneTracker: workbookState.milestoneTracker || null
  };

  if (!db) {
    localStorage.setItem(
      "weeklysync_local_snapshot",
      JSON.stringify({
        updatedAt: timestamp,
        publishedBy: publisherName,
        sheets: workbookState.sheets,
        ...portalMeta
      })
    );
    return { updatedAt: timestamp, mode: "local" };
  }

  const reportRef = doc(db, "reports", REPORT_DOC_ID);
  const sheetsColRef = collection(reportRef, "sheets");

  const existingSnap = await getDocs(sheetsColRef);
  const currentNames = new Set(Object.keys(workbookState.sheets || {}));
  for (const existingDoc of existingSnap.docs) {
    if (!currentNames.has(existingDoc.id)) {
      await deleteDoc(existingDoc.ref);
    }
  }

  const sheetOrder = Object.keys(workbookState.sheets || {});
  for (const sheetName of sheetOrder) {
    const safeId = sheetName.replace(/\//g, "_");
    await setDoc(doc(sheetsColRef, safeId), {
      name: sheetName,
      rows: JSON.stringify(workbookState.sheets[sheetName])
    });
  }

  await setDoc(reportRef, {
    sheetOrder,
    updatedAt: timestamp,
    publishedBy: publisherName,
    usersRegistryJson: JSON.stringify(portalMeta.usersRegistry),
    execBrief: portalMeta.execBrief,
    meetingJson: JSON.stringify(portalMeta.meeting),
    commentsJson: JSON.stringify(portalMeta.comments),
    publishedProjectSlidesJson: JSON.stringify(portalMeta.publishedProjectSlides),
    slidesApprovalMetaJson: JSON.stringify(portalMeta.slidesApprovalMeta),
    milestoneTrackerJson: JSON.stringify(portalMeta.milestoneTracker)
  });

  return { updatedAt: timestamp, mode: "cloud" };
}

function parseMetaPayload(meta, orderedSheets) {
  return {
    updatedAt: meta.updatedAt,
    publishedBy: meta.publishedBy,
    sheets: orderedSheets,
    usersRegistry: meta.usersRegistryJson ? JSON.parse(meta.usersRegistryJson) : [],
    execBrief: meta.execBrief || "",
    meeting: meta.meetingJson ? JSON.parse(meta.meetingJson) : null,
    comments: meta.commentsJson ? JSON.parse(meta.commentsJson) : [],
    publishedProjectSlides: meta.publishedProjectSlidesJson
      ? JSON.parse(meta.publishedProjectSlidesJson)
      : [],
    slidesApprovalMeta: meta.slidesApprovalMetaJson
      ? JSON.parse(meta.slidesApprovalMetaJson)
      : null,
    milestoneTracker: meta.milestoneTrackerJson
      ? JSON.parse(meta.milestoneTrackerJson)
      : null
  };
}

export async function fetchPortalStateFromFirestore() {
  if (!db) return null;
  const reportRef = doc(db, "reports", REPORT_DOC_ID);
  const metaSnap = await getDoc(reportRef);
  if (!metaSnap.exists()) return null;

  const meta = metaSnap.data();
  const sheetsSnap = await getDocs(collection(reportRef, "sheets"));
  const sheetMap = {};
  sheetsSnap.forEach((d) => {
    const data = d.data();
    sheetMap[data.name] = JSON.parse(data.rows || "[]");
  });

  const orderedSheets = {};
  (meta.sheetOrder || Object.keys(sheetMap)).forEach((name) => {
    if (sheetMap[name]) orderedSheets[name] = sheetMap[name];
  });

  return parseMetaPayload(meta, orderedSheets);
}

export function subscribeToWorkbookUpdates(onUpdateCallback) {
  if (!db) {
    const saved = localStorage.getItem("weeklysync_local_snapshot");
    if (saved) {
      onUpdateCallback(JSON.parse(saved));
    }
    return () => {};
  }

  const reportRef = doc(db, "reports", REPORT_DOC_ID);
  return onSnapshot(reportRef, async (metaSnap) => {
    if (!metaSnap.exists()) return;
    const meta = metaSnap.data();
    const sheetsSnap = await getDocs(collection(reportRef, "sheets"));

    const sheetMap = {};
    sheetsSnap.forEach((d) => {
      const data = d.data();
      sheetMap[data.name] = JSON.parse(data.rows || "[]");
    });

    const orderedSheets = {};
    (meta.sheetOrder || Object.keys(sheetMap)).forEach((name) => {
      if (sheetMap[name]) orderedSheets[name] = sheetMap[name];
    });

    onUpdateCallback(parseMetaPayload(meta, orderedSheets));
  });
}
