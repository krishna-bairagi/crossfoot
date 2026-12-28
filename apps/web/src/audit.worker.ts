/**
 * Crossfoot Dedicated Audit Web Worker (`audit.worker.js`).
 *
 * Offloads heavy PDF spatial geometry extraction (`pdfjs-dist`), OOXML `.xlsx` / `.csv`
 * formula AST evaluation, and BigInt rounding-interval tie-out off the browser main thread
 * so 100-200 page SEC 10-K filings NEVER freeze UI scrolling or animations!
 */

import * as pdfjsLib from "pdfjs-dist";
import {
  runCrossfootAudit,
  type CrossfootReport,
  type NumberLocale,
  type PdfExtractionResult,
  type RoundingMode,
  type XlsxWorkbookModel,
} from "../../../packages/core/src/index.ts";
import { parseCsvWorkbook, parseXlsxBytes } from "../../../packages/xlsx/src/index.ts";
import { extractPdfFinancials, type PdfJsModuleLike } from "../../../packages/pdf/src/index.ts";

// Inside a dedicated Web Worker, disable nested sub-worker spawning cleanly (we are already off-main-thread!)
pdfjsLib.GlobalWorkerOptions.workerSrc = "./pdf.worker.min.mjs";

export interface AuditWorkerRequest {
  reqId: number;
  pdfBytes: Uint8Array;
  xlsxBytes: Uint8Array;
  pdfFileName: string;
  xlsxFileName: string;
  locale: NumberLocale;
  roundingMode: RoundingMode;
  materialityMicro: bigint;
}

export type AuditWorkerResponse =
  | { type: "progress"; reqId: number; step: string; pct: number }
  | {
      type: "result";
      reqId: number;
      pdfModel: PdfExtractionResult;
      xlsxModel: XlsxWorkbookModel;
      report: CrossfootReport;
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
      pct: 22,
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
      pct: 64,
    });

    const isCsv =
      req.xlsxFileName.toLowerCase().endsWith(".csv") ||
      req.xlsxFileName.toLowerCase().endsWith(".tsv");
    const xlsxModel = isCsv
      ? await parseCsvWorkbook(new TextDecoder("utf-8").decode(req.xlsxBytes), req.xlsxFileName)
      : await parseXlsxBytes(req.xlsxBytes, req.xlsxFileName);

    workerSelf.postMessage({
      type: "progress",
      reqId: req.reqId,
      step: "Computing BigInt rounding-interval proofs & accounting identities…",
      pct: 88,
    });

    const report = runCrossfootAudit(pdfModel, xlsxModel, {
      roundingMode: req.roundingMode,
      materialityMicro: req.materialityMicro,
    });

    workerSelf.postMessage({
      type: "result",
      reqId: req.reqId,
      pdfModel,
      xlsxModel,
      report,
    });
  } catch (err) {
    workerSelf.postMessage({
      type: "error",
      reqId: req.reqId,
      message: err instanceof Error ? err.message : String(err),
    });
  }
};
