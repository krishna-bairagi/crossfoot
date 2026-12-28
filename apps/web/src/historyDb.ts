/**
 * Local-Only Browser IndexedDB Workpaper Session History (`crossfoot_workpapers_v2`).
 *
 * Hardened against RT2-10:
 *  - Split schema (`session_meta` + `session_blobs`) so listing/counting `History (N)` NEVER
 *    deserializes up to 120 MB of binary PDF/XLSX blobs into RAM on every page load!
 *  - Evicts oldest sessions BEFORE `put()` to prevent `QuotaExceededError`!
 *  - Handles `onblocked`, `db.onversionchange`, `tx.onabort`, and inner `try/catch` around `onsuccess`!
 *  - Returns structured `{ ok, reason, message }` so UI never mislabels private-browsing/quota errors as `>12MB`!
 */

import type { PdfBBox, ReviewerSignOff, RoundingMode } from "../../../packages/core/src/index.ts";

const DB_NAME = "crossfoot_workpapers_v2";
const DB_VERSION = 1;
const META_STORE = "session_meta";
const BLOB_STORE = "session_blobs";
const MAX_STORED_SESSIONS = 10;
const MAX_SESSION_BYTES = 12 * 1024 * 1024; // 12 MB cap per stored session

export interface StoredWorkpaperSummary {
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
}

export interface StoredWorkpaperSession extends StoredWorkpaperSummary {
  pdfBytes: Uint8Array;
  xlsxBytes: Uint8Array;
}

export type SaveSessionResult =
  | { ok: true }
  | { ok: false; reason: "TOO_LARGE" | "QUOTA_EXCEEDED" | "UNAVAILABLE" | "ERROR"; message: string };

function openHistoryDb(): Promise<IDBDatabase | null> {
  if (typeof indexedDB === "undefined") return Promise.resolve(null);
  return new Promise((resolve) => {
    let settled = false;
    const finish = (db: IDBDatabase | null) => {
      if (settled) return;
      settled = true;
      resolve(db);
    };
    try {
      const req = indexedDB.open(DB_NAME, DB_VERSION);
      req.onupgradeneeded = () => {
        const db = req.result;
        if (!db.objectStoreNames.contains(META_STORE)) {
          const meta = db.createObjectStore(META_STORE, { keyPath: "id" });
          meta.createIndex("savedAtIso", "savedAtIso", { unique: false });
        }
        if (!db.objectStoreNames.contains(BLOB_STORE)) {
          db.createObjectStore(BLOB_STORE, { keyPath: "id" });
        }
      };
      req.onsuccess = () => {
        const db = req.result;
        db.onversionchange = () => db.close();
        finish(db);
      };
      req.onerror = () => finish(null);
      req.onblocked = () => finish(null);
    } catch {
      finish(null);
    }
  });
}

function isValidSummary(v: unknown): v is StoredWorkpaperSummary {
  if (!v || typeof v !== "object") return false;
  const o = v as Record<string, unknown>;
  return (
    typeof o["id"] === "string" &&
    typeof o["savedAtIso"] === "string" &&
    typeof o["pdfFileName"] === "string" &&
    typeof o["xlsxFileName"] === "string" &&
    typeof o["redBreaks"] === "number" &&
    Array.isArray(o["signOffs"]) &&
    Array.isArray(o["manualSnips"])
  );
}

export async function saveWorkpaperSession(session: StoredWorkpaperSession): Promise<SaveSessionResult> {
  const totalBytes = session.pdfBytes.byteLength + session.xlsxBytes.byteLength;
  if (totalBytes > MAX_SESSION_BYTES) {
    return {
      ok: false,
      reason: "TOO_LARGE",
      message: `Pack size (${(totalBytes / 1048576).toFixed(1)} MB) exceeds 12 MB local IndexedDB cap.`,
    };
  }
  const db = await openHistoryDb();
  if (!db) {
    return {
      ok: false,
      reason: "UNAVAILABLE",
      message: "Local IndexedDB unavailable (private browsing or blocked storage).",
    };
  }

  const { pdfBytes, xlsxBytes, ...meta } = session;

  return new Promise((resolve) => {
    let settled = false;
    const finish = (res: SaveSessionResult) => {
      if (settled) return;
      settled = true;
      try {
        db.close();
      } catch {
        /* ignore */
      }
      resolve(res);
    };

    try {
      const tx = db.transaction([META_STORE, BLOB_STORE], "readwrite");
      const metaStore = tx.objectStore(META_STORE);
      const blobStore = tx.objectStore(BLOB_STORE);

      // RT2-10: Evict oldest sessions FIRST before calling put() to prevent QuotaExceededError!
      const listReq = metaStore.getAll();
      listReq.onsuccess = () => {
        try {
          const existing = (listReq.result as unknown[])
            .filter(isValidSummary)
            .filter((item) => item.id !== meta.id)
            .sort((a, b) => b.savedAtIso.localeCompare(a.savedAtIso));

          for (let i = MAX_STORED_SESSIONS - 1; i < existing.length; i++) {
            const evictId = existing[i]!.id;
            metaStore.delete(evictId);
            blobStore.delete(evictId);
          }

          metaStore.put(meta);
          blobStore.put({ id: meta.id, pdfBytes, xlsxBytes });
        } catch (err) {
          try {
            tx.abort();
          } catch {
            /* ignore */
          }
          finish({
            ok: false,
            reason: "ERROR",
            message: err instanceof Error ? err.message : "Failed writing session",
          });
        }
      };

      tx.oncomplete = () => finish({ ok: true });
      tx.onabort = () => {
        const isQuota = tx.error?.name === "QuotaExceededError";
        finish({
          ok: false,
          reason: isQuota ? "QUOTA_EXCEEDED" : "ERROR",
          message: isQuota
            ? "Browser local storage quota exceeded; clear older history sessions."
            : tx.error?.message || "IndexedDB transaction aborted.",
        });
      };
      tx.onerror = () => {
        const isQuota = tx.error?.name === "QuotaExceededError";
        finish({
          ok: false,
          reason: isQuota ? "QUOTA_EXCEEDED" : "ERROR",
          message: isQuota
            ? "Browser local storage quota exceeded."
            : tx.error?.message || "IndexedDB write error.",
        });
      };
    } catch (err) {
      finish({
        ok: false,
        reason: "ERROR",
        message: err instanceof Error ? err.message : "IndexedDB error",
      });
    }
  });
}

/** Fast metadata-only listing — NEVER touches binary blobs! */
export async function listWorkpaperSessions(): Promise<StoredWorkpaperSummary[]> {
  const db = await openHistoryDb();
  if (!db) return [];

  return new Promise((resolve) => {
    let settled = false;
    const finish = (rows: StoredWorkpaperSummary[]) => {
      if (settled) return;
      settled = true;
      try {
        db.close();
      } catch {
        /* ignore */
      }
      resolve(rows);
    };

    try {
      const tx = db.transaction(META_STORE, "readonly");
      const req = tx.objectStore(META_STORE).getAll();
      req.onsuccess = () => {
        try {
          const all = (req.result as unknown[])
            .filter(isValidSummary)
            .sort((a, b) => b.savedAtIso.localeCompare(a.savedAtIso));
          finish(all);
        } catch {
          finish([]);
        }
      };
      req.onerror = () => finish([]);
      tx.onabort = () => finish([]);
    } catch {
      finish([]);
    }
  });
}

export async function loadWorkpaperSession(id: string): Promise<StoredWorkpaperSession | null> {
  const db = await openHistoryDb();
  if (!db) return null;

  return new Promise((resolve) => {
    let settled = false;
    const finish = (sess: StoredWorkpaperSession | null) => {
      if (settled) return;
      settled = true;
      try {
        db.close();
      } catch {
        /* ignore */
      }
      resolve(sess);
    };

    try {
      const tx = db.transaction([META_STORE, BLOB_STORE], "readonly");
      const metaReq = tx.objectStore(META_STORE).get(id);
      const blobReq = tx.objectStore(BLOB_STORE).get(id);

      tx.oncomplete = () => {
        try {
          const meta = metaReq.result as unknown;
          const blobs = blobReq.result as { pdfBytes?: Uint8Array; xlsxBytes?: Uint8Array } | undefined;
          if (!isValidSummary(meta) || !(blobs?.pdfBytes instanceof Uint8Array) || !(blobs?.xlsxBytes instanceof Uint8Array)) {
            finish(null);
            return;
          }
          finish({ ...meta, pdfBytes: blobs.pdfBytes, xlsxBytes: blobs.xlsxBytes });
        } catch {
          finish(null);
        }
      };
      tx.onerror = () => finish(null);
      tx.onabort = () => finish(null);
    } catch {
      finish(null);
    }
  });
}

export async function clearWorkpaperHistory(): Promise<void> {
  const db = await openHistoryDb();
  if (!db) return;
  await new Promise<void>((resolve) => {
    let settled = false;
    const finish = () => {
      if (settled) return;
      settled = true;
      try {
        db.close();
      } catch {
        /* ignore */
      }
      resolve();
    };
    try {
      const tx = db.transaction([META_STORE, BLOB_STORE], "readwrite");
      tx.objectStore(META_STORE).clear();
      tx.objectStore(BLOB_STORE).clear();
      tx.oncomplete = finish;
      tx.onerror = finish;
      tx.onabort = finish;
    } catch {
      finish();
    }
  });
}
