/**
 * Local-Only Browser IndexedDB Workpaper Session History (`crossfoot_workpapers_v1`).
 *
 * 100% client-side persistence: stores up to 10 recent audit sessions (PDF/XLSX binaries <= 12 MB,
 * sign-offs, manual snips, table scale overrides, and KPI snapshot) strictly inside the user's
 * browser IndexedDB — zero server sync, 1-click resume or complete local wipe!
 */

import type { PdfBBox, ReviewerSignOff, RoundingMode } from "../../../packages/core/src/index.ts";

const DB_NAME = "crossfoot_workpapers_v1";
const STORE_NAME = "sessions";
const MAX_STORED_SESSIONS = 10;
const MAX_SESSION_BYTES = 12 * 1024 * 1024; // 12 MB cap per stored session

export interface StoredWorkpaperSession {
  id: string;
  savedAtIso: string;
  pdfFileName: string;
  xlsxFileName: string;
  redBreaks: number;
  amberReviews: number;
  greenVerified: number;
  roundingMode: RoundingMode;
  materialityMicroStr: string;
  tableScaleOverrides: Array<[string, string]>;
  signOffs: ReviewerSignOff[];
  manualSnips: Array<{
    id: string;
    label: string;
    pdfPage: number;
    pdfRaw: string;
    pdfBBox: PdfBBox;
    pdfScaleStr?: string;
    excelSheet: string;
    excelAddress: string;
  }>;
  pdfBytes: Uint8Array;
  xlsxBytes: Uint8Array;
}

export type StoredWorkpaperSummary = Omit<StoredWorkpaperSession, "pdfBytes" | "xlsxBytes">;

function openHistoryDb(): Promise<IDBDatabase | null> {
  if (typeof indexedDB === "undefined") return Promise.resolve(null);
  return new Promise((resolve) => {
    try {
      const req = indexedDB.open(DB_NAME, 1);
      req.onupgradeneeded = () => {
        const db = req.result;
        if (!db.objectStoreNames.contains(STORE_NAME)) {
          db.createObjectStore(STORE_NAME, { keyPath: "id" });
        }
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => resolve(null);
    } catch {
      resolve(null);
    }
  });
}

export async function saveWorkpaperSession(session: StoredWorkpaperSession): Promise<boolean> {
  if (session.pdfBytes.byteLength + session.xlsxBytes.byteLength > MAX_SESSION_BYTES) {
    return false;
  }
  const db = await openHistoryDb();
  if (!db) return false;

  return new Promise((resolve) => {
    try {
      const tx = db.transaction(STORE_NAME, "readwrite");
      const store = tx.objectStore(STORE_NAME);
      store.put(session);

      const getAllReq = store.getAll();
      getAllReq.onsuccess = () => {
        const all = (getAllReq.result as StoredWorkpaperSession[]).sort((a, b) =>
          b.savedAtIso.localeCompare(a.savedAtIso),
        );
        for (let i = MAX_STORED_SESSIONS; i < all.length; i++) {
          store.delete(all[i]!.id);
        }
      };
      tx.oncomplete = () => {
        db.close();
        resolve(true);
      };
      tx.onerror = () => {
        db.close();
        resolve(false);
      };
    } catch {
      db.close();
      resolve(false);
    }
  });
}

export async function listWorkpaperSessions(): Promise<StoredWorkpaperSummary[]> {
  const db = await openHistoryDb();
  if (!db) return [];

  return new Promise((resolve) => {
    try {
      const tx = db.transaction(STORE_NAME, "readonly");
      const req = tx.objectStore(STORE_NAME).getAll();
      req.onsuccess = () => {
        const all = (req.result as StoredWorkpaperSession[])
          .sort((a, b) => b.savedAtIso.localeCompare(a.savedAtIso))
          .map(({ pdfBytes: _p, xlsxBytes: _x, ...summary }) => summary);
        db.close();
        resolve(all);
      };
      req.onerror = () => {
        db.close();
        resolve([]);
      };
    } catch {
      db.close();
      resolve([]);
    }
  });
}

export async function loadWorkpaperSession(id: string): Promise<StoredWorkpaperSession | null> {
  const db = await openHistoryDb();
  if (!db) return null;

  return new Promise((resolve) => {
    try {
      const tx = db.transaction(STORE_NAME, "readonly");
      const req = tx.objectStore(STORE_NAME).get(id);
      req.onsuccess = () => {
        db.close();
        resolve((req.result as StoredWorkpaperSession | undefined) ?? null);
      };
      req.onerror = () => {
        db.close();
        resolve(null);
      };
    } catch {
      db.close();
      resolve(null);
    }
  });
}

export async function clearWorkpaperHistory(): Promise<void> {
  const db = await openHistoryDb();
  if (!db) return;
  await new Promise<void>((resolve) => {
    try {
      const tx = db.transaction(STORE_NAME, "readwrite");
      tx.objectStore(STORE_NAME).clear();
      tx.oncomplete = () => {
        db.close();
        resolve();
      };
      tx.onerror = () => {
        db.close();
        resolve();
      };
    } catch {
      db.close();
      resolve();
    }
  });
}
