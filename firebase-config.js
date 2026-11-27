import { initializeApp } from "https://www.gstatic.com/firebasejs/10.14.1/firebase-app.js";
import {
  getFirestore,
  doc,
  setDoc,
  onSnapshot,
  collection,
  getDocs,
  deleteDoc
} from "https://www.gstatic.com/firebasejs/10.14.1/firebase-firestore.js";

const firebaseConfig = {
  apiKey: "YOUR_FIREBASE_API_KEY",
  authDomain: "weeklysync-portal.firebaseapp.com",
  projectId: "weeklysync-portal",
  storageBucket: "weeklysync-portal.appspot.com",
  messagingSenderId: "000000000000",
  appId: "1:000000000000:web:0000000000000000"
};

let db = null;
const isConfigured = firebaseConfig.apiKey !== "YOUR_FIREBASE_API_KEY";

if (isConfigured) {
  const app = initializeApp(firebaseConfig);
  db = getFirestore(app);
}

const REPORT_DOC_ID = "active_weekly_report";

export async function publishWorkbookToFirestore(workbookState, publisherName) {
  const timestamp = new Date().toISOString();

  if (!db) {
    localStorage.setItem("weeklysync_local_snapshot", JSON.stringify({
      updatedAt: timestamp,
      publishedBy: publisherName,
      sheets: workbookState.sheets
    }));
    return { updatedAt: timestamp, mode: "local" };
  }

  const reportRef = doc(db, "reports", REPORT_DOC_ID);
  const sheetsColRef = collection(reportRef, "sheets");

  const existingSnap = await getDocs(sheetsColRef);
  const currentNames = new Set(Object.keys(workbookState.sheets));
  for (const existingDoc of existingSnap.docs) {
    if (!currentNames.has(existingDoc.id)) {
      await deleteDoc(existingDoc.ref);
    }
  }

  const sheetOrder = Object.keys(workbookState.sheets);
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
    publishedBy: publisherName
  });

  return { updatedAt: timestamp, mode: "cloud" };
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

    onUpdateCallback({
      updatedAt: meta.updatedAt,
      publishedBy: meta.publishedBy,
      sheets: orderedSheets
    });
  });
}