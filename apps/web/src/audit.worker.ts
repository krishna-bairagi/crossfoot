/**
 * Crossfoot Dedicated Audit Web Worker (`audit.worker.js`).
 *
 * Hardened against RT2-06, RT2-07, RT2-08:
 *  - RT2-06: Imports `pdfjs-dist/build/pdf.worker.mjs` directly and binds `globalThis.pdfjsWorker`,
 *            so PDF.js runs natively inside this off-main-thread Dedicated Worker with ZERO
 *            `ReferenceError: window is not defined` and ZERO nested sub-worker or dynamic `import()`!
 *  - RT2-08: Accepts zero-copy Transferred ArrayBuffers (`[pdfCopy.buffer, xlsxCopy.buffer]`) and
 *            returns only `{ pdfModel, xlsxModel }` (eliminating duplicate `runCrossfootAudit` work!).
 */

import * as pdfjsLib from "pdfjs-dist";
import * as pdfjsWorkerModule from "pdfjs-dist/build/pdf.worker.mjs";
import {
  type NumberLocale,
  type PdfExtractionResult,
  type RoundingMode,
  type XlsxWorkbookModel,
} from "../../../packages/core/src/index.ts";
import { parseCsvWorkbook, parseXlsxBytes } from "../../../packages/xlsx/src/index.ts";
import { extractPdfFinancials, type PdfJsModuleLike } from "../../../packages/pdf/src/index.ts";

// RT2-06: Register bundled PDF.js worker message handler in-worker (no window access, no nested import!)
(globalThis as unknown as { pdfjsWorker?: unknown }).pdfjsWorker = pdfjsWorkerModule;

export interface AuditWorkerRequest {
  reqId: number;
  pdfBytes: Uint8Array;
  xlsxBytes: Uint8Array;
  pdfFileName: string;
  xlsxFileName: string;
  locale: NumberLocale;
  roundingMode: RoundingMode;
}

export type AuditWorkerResponse =
  | { type: "progress"; reqId: number; step: string; pct: number }
  | {
      type: "result";
      reqId: number;
      pdfModel: PdfExtractionResult;
      xlsxModel: XlsxWorkbookModel;
    }
  | { type: "error"; reqId: number; message: string };

const workerSelf = globalThis as unknown as {
  onmessage: ((ev: MessageEvent<AuditWorkerRequest>) => void) | null;
  postMessage: (msg: AuditWorkerResponse) => void;
};

workerSelf.onmessage = async (ev: MessageEvent<AuditWorkerRequest>) => {
  const req = ev.data;
  try {
    workerSelf.postMessage({
      type: "progress",
      reqId: req.reqId,
      step: `Extracting PDF spatial geometry (${req.pdfFileName})…`,
      pct: 25,
    });

    const pdfModel = await extractPdfFinancials(
      req.pdfBytes,
      pdfjsLib as unknown as PdfJsModuleLike,
      { fileName: req.pdfFileName, locale: req.locale, roundingMode: req.roundingMode },
    );

    workerSelf.postMessage({
      type: "progress",
      reqId: req.reqId,
      step: `Evaluating Excel formula AST (${req.xlsxFileName})…`,
      pct: 72,
    });

    const isCsv =
      req.xlsxFileName.toLowerCase().endsWith(".csv") ||
      req.xlsxFileName.toLowerCase().endsWith(".tsv");
    const xlsxModel = isCsv
      ? await parseCsvWorkbook(new TextDecoder("utf-8").decode(req.xlsxBytes), req.xlsxFileName)
      : await parseXlsxBytes(req.xlsxBytes, req.xlsxFileName);

    workerSelf.postMessage({
      type: "result",
      reqId: req.reqId,
      pdfModel,
      xlsxModel,
    });
  } catch (err) {
    workerSelf.postMessage({
      type: "error",
      reqId: req.reqId,
      message: err instanceof Error ? err.message : String(err),
    });
  }
};
