/**
 * Crossfoot v1.9.0 Test Suite — 100 Institutional Financial/Date/Bond/Statistical Excel Functions,
 * SARIF 2.1.0 & JUnit XML Enterprise CI/CD Exporters, Financial Ratio Cross-Check Engine & CLI flags.
 */

import { describe, expect, test } from "bun:test";
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import * as pdfjsLib from "pdfjs-dist/legacy/build/pdf.mjs";
import {
  buildAuditJunitXml,
  buildAuditSarif210Json,
  computeFinancialRatioCrossChecks,
  parseFinancialNumber,
  runCrossfootAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  parseXlsxBytes,
  prefixOoxmlFutureFunctions,
} from "../../packages/xlsx/src/index.ts";
import {
  extractPdfFinancials,
  generateSamplePackBinary,
  type PdfJsModuleLike,
} from "../../packages/pdf/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

const pdfjs = pdfjsLib as unknown as PdfJsModuleLike;

describe("Crossfoot v1.9.0 — 100 Excel Functions, SARIF 2.1.0, JUnit XML & Financial Ratio Engine", () => {
  test("SARIF 2.1.0 & JUnit XML exporters produce valid, deterministic CI outputs + CLI --out-sarif / --out-junit", async () => {
    const pack = await generateSamplePackBinary("meridian-board-pack");
    const pdf = await extractPdfFinancials(pack.pdfBytes, pdfjs, { fileName: pack.pdfFileName });
    const xlsx = await parseXlsxBytes(pack.xlsxBytes, pack.xlsxFileName);
    const rep = runCrossfootAudit(pdf, xlsx);

    const sarifStr = buildAuditSarif210Json(rep);
    const sarif = JSON.parse(sarifStr);
    expect(sarif.version).toBe("2.1.0");
    expect(sarif.runs[0].tool.driver.name).toBe("Crossfoot");
    expect(sarif.runs[0].results.length).toBeGreaterThanOrEqual(rep.summary.redBreaks);
    expect(sarif.runs[0].results.every((r: { partialFingerprints: { crossfootFindingId: string } }) => !!r.partialFingerprints.crossfootFindingId)).toBe(true);

    const junitXml = buildAuditJunitXml(rep);
    expect(junitXml).toContain('<?xml version="1.0" encoding="UTF-8"?>');
    expect(junitXml).toContain("<testsuites ");
    expect(junitXml).toContain("<failure ");
    expect(junitXml).toContain("</testsuites>");

    const dir = mkdtempSync(join(tmpdir(), "cf-v19-ci-"));
    try {
      const pPath = join(dir, "deck.pdf");
      const xPath = join(dir, "model.xlsx");
      const sPath = join(dir, "report.sarif");
      const jPath = join(dir, "junit.xml");
      writeFileSync(pPath, pack.pdfBytes);
      writeFileSync(xPath, pack.xlsxBytes);
      const origLog = console.log;
      console.log = () => {};
      let code = -1;
      try {
        code = await runCli(["audit", pPath, xPath, "--out-sarif", sPath, "--out-junit", jPath]);
      } finally {
        console.log = origLog;
      }
      expect(code).toBe(0);
      expect(existsSync(sPath)).toBe(true);
      expect(existsSync(jPath)).toBe(true);
      expect(JSON.parse(readFileSync(sPath, "utf-8")).version).toBe("2.1.0");
      expect(readFileSync(jPath, "utf-8")).toContain("<testsuites ");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("computeFinancialRatioCrossChecks verifies consistent margins & catches RED RATIO BREAKS", () => {
    const mkRow = (rowIdx: number, rowLabel: string, raw: string, colHeader: string) => ({
      rowIndex: rowIdx,
      label: rowLabel,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      cells: [
        {
          id: `${rowLabel}-${colHeader}`,
          page: 1,
          rowIndex: rowIdx,
          colIndex: 0,
          rowLabel,
          colHeader,
          bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
          rawText: raw,
          parsed: parseFinancialNumber(raw, { locale: "US" })!,
          appliedScale: 1n,
          scaleSource: "none" as const,
          isSubtotal: false,
          isTotal: false,
          underlineKind: "none" as const,
          extractionConfidence: "EXACT" as const,
        },
      ],
    });

    const mockPdf: PdfExtractionResult = {
      fileName: "ratios.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      warnings: [],
      narrativeClaims: [],
      allNumericCells: [],
      tables: [
        {
          id: "t1",
          page: 1,
          title: "Income Statement",
          bannerScale: 1n,
          headers: ["FY 2025"],
          rows: [
            mkRow(0, "Total Revenue", "$1,000,000", "FY 2025"),
            mkRow(1, "Gross Profit", "$725,000", "FY 2025"),
            mkRow(2, "Gross Margin %", "72.5%", "FY 2025"), // Exact match -> GREEN!
            mkRow(3, "Operating Income", "$200,000", "FY 2025"),
            mkRow(4, "Operating Margin %", "28.0%", "FY 2025"), // Implied 20.0% vs reported 28.0% -> RED BREAK!
            mkRow(5, "Current Assets", "$500,000", "FY 2025"),
            mkRow(6, "Current Liabilities", "$250,000", "FY 2025"),
          ],
        },
      ],
    };

    const ratios = computeFinancialRatioCrossChecks(mockPdf);
    const gm = ratios.find((r) => r.id.startsWith("RATIO-GROSS_MARGIN"));
    const om = ratios.find((r) => r.id.startsWith("RATIO-OPERATING_MARGIN"));
    const cr = ratios.find((r) => r.id.startsWith("RATIO-CURRENT_RATIO"));

    expect(gm?.severity).toBe("GREEN");
    expect(gm?.impliedRatio).toBeCloseTo(0.725, 6);
    expect(om?.severity).toBe("RED");
    expect(om?.summary).toContain("RATIO BREAK");
    expect(cr?.severity).toBe("GREEN");
    expect(cr?.impliedRatio).toBeCloseTo(2.0, 6);
  });

  test("100-function edge cases: DATE overflow roll, EOMONTH/EDATE leap clamping, IFNA non-#N/A propagation & _xlfn. prefixes", async () => {
    expect(prefixOoxmlFutureFunctions("IFNA(A1,0)")).toBe("_xlfn.IFNA(A1,0)");
    expect(prefixOoxmlFutureFunctions("FORECAST.LINEAR(5,B2:B5,A2:A5)")).toBe("_xlfn.FORECAST.LINEAR(5,B2:B5,A2:A5)");

    const wbBytes = buildCleanXlsxBytes([
      {
        name: "Fns100",
        rows: [
          ["Case", "Formula"],
          ["DateRollover", { formula: "=DATE(2025,13,1)" }], // 2026-01-01 = 46023
          ["DateZeroDay", { formula: "=DATE(2025,3,0)" }], // 2025-02-28 = 45716
          ["EdateClampFeb", { formula: "=EDATE(45688,1)" }], // 2025-01-31 + 1m -> 2025-02-28 (45716)
          ["EomonthLeap", { formula: "=EOMONTH(45292,1)" }], // 2024-01-01 + 1m -> 2024-02-29 (45351)
          ["IfnaPropagatesDiv0", { formula: "=IFNA(1/0,999)" }], // MUST stay #DIV/0! (EVAL_ERROR), NOT 999!
          ["IfnaCatchesNA", { formula: '=IFNA(MATCH("nope",A2:A4,0),42)' }], // MUST catch #N/A -> 42!
          ["Days360SignedNeg", { formula: "=DAYS360(45839,45658,FALSE)" }], // Signed: -180!
        ],
      },
    ]);
    const wb = await parseXlsxBytes(wbBytes, "fns100.xlsx");
    const s = wb.sheets[0]!;
    expect(s.cells.get("B2")?.evaluatedValue).toBe(46023);
    expect(s.cells.get("B3")?.evaluatedValue).toBe(45716);
    expect(s.cells.get("B4")?.evaluatedValue).toBe(45716);
    expect(s.cells.get("B5")?.evaluatedValue).toBe(45351);
    expect(s.cells.get("B6")?.staleCheckStatus).toBe("EVAL_ERROR");
    expect(s.cells.get("B7")?.evaluatedValue).toBe(42);
    expect(s.cells.get("B8")?.evaluatedValue).toBe(-180);
  });
});
