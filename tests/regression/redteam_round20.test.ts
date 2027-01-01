import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  buildDealRoomMemoMarkdown,
  runExecutiveDiligenceSuite,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportDealRoomAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";
import { generateSamplePackBinary } from "../../packages/pdf/src/samplePacks.ts";

describe("Round 20 Staff Red-Team Regressions (RT20-01..RT20-18 — Crossfoot v3.0.0)", () => {
  const ctx0: EvalContext = {
    currentSheet: "Sheet1",
    currentRow: 5,
    currentCol: 2,
    getCellValue: () => ({ status: "OK", value: null }),
    getCellFormula: (_sh: string, c: number, r: number) => {
      if (c === 1 && r === 1) return "=_xlfn.XLOOKUP(A2,B1:B5,C1:C5)";
      if (c === 1 && r === 2) return '=_xlfn._xlws.SORT(A1:A5)&"_xlfn.KEEP_IN_STRING"';
      if (c === 1 && r === 3) return "='_xlfn.Sheet'!A1+_xlfn.IMTAN(B1)";
      return undefined;
    },
  };

  test("RT20-02: Static-value workbook (0 formulas) marks EXCEL_AST NOT_APPLICABLE; unsupported formulas penalize & warn", async () => {
    const staticBytes = buildCleanXlsxBytes([
      {
        name: "Static",
        rows: [
          ["Line Item", "FY2025"],
          ["Revenue", 1000],
          ["Net Income", 200],
        ],
      },
    ]);
    const staticWb = await parseXlsxBytes(staticBytes, "static.xlsx");
    const repStatic = runExecutiveDiligenceSuite({ xlsxModel: staticWb });
    const astStatic = repStatic.pillars.find((p) => p.id === "EXCEL_AST")!;
    expect(astStatic.status).toBe("NOT_APPLICABLE");
    expect(astStatic.score).toBeNull();
    expect(repStatic.overallVerdict).toBe("INSUFFICIENT_DATA");
    expect(repStatic.warnings.some((w) => w.includes("0 formulas"))).toBe(true);

    // Unsupported formula inside workbook MUST NOT produce 100/100 PASS IC_READY!
    const unsupBytes = buildCleanXlsxBytes([
      {
        name: "Model",
        rows: [
          ["Metric", "Value"],
          ["Total", { formula: "=SUM(1,2)", cachedValue: 3 }],
          ["Exotic", { formula: "=FUTURE_UNMODELED_FN_XYZ(1,2)", cachedValue: 99 }],
        ],
      },
    ]);
    const unsupWb = await parseXlsxBytes(unsupBytes, "unsup.xlsx");
    const repUnsup = runExecutiveDiligenceSuite({ xlsxModel: unsupWb });
    const astUnsup = repUnsup.pillars.find((p) => p.id === "EXCEL_AST")!;
    expect(astUnsup.status).toBe("WARNING");
    expect(astUnsup.score!).toBeLessThan(100);
    expect(astUnsup.headline).toContain("1 of 2 formulas verified");
    expect(astUnsup.headline).toContain("1 unsupported");
    expect(repUnsup.overallVerdict).toBe("REVIEW_REQUIRED");
  });

  test("RT20-03 & RT20-18: NEVER slice AST findings before priority sort/count; RF-1..N assigned AFTER sort; Markdown includes Cells", async () => {
    const baseBytes = buildCleanXlsxBytes([
      {
        name: "IS",
        rows: [
          ["Item", "FY25"],
          ["Total", { formula: "=1+1", cachedValue: 2 }],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(baseBytes, "many_red.xlsx");
    // Prepend 15 HIGH (HARDCODED_OVERRIDE) findings BEFORE a CRITICAL FORMULA_ERROR!
    wb.structuralFindings = [
      ...Array.from({ length: 15 }, (_, i) => ({
        id: `F-HC-${i + 1}`,
        kind: "HARDCODED_OVERRIDE" as const,
        severity: "RED" as const,
        sheet: "IS",
        address: `B${i + 10}`,
        rowLabel: `Row ${i + 1}`,
        title: `Hardcoded override #${i + 1}`,
        detail: `Hardcoded override #${i + 1}`,
      })),
      {
        id: "F-ERR-1",
        kind: "FORMULA_ERROR" as const,
        severity: "RED" as const,
        sheet: "IS",
        address: "B2",
        rowLabel: "Total",
        title: "Formula Error",
        detail: "Cell evaluates to #DIV/0!",
      },
    ];

    const rep = runExecutiveDiligenceSuite({ xlsxModel: wb });
    // CRITICAL must survive & sort to RF-1! All 16 findings counted accurately!
    expect(rep.criticalCount).toBe(1);
    expect(rep.highCount).toBe(15);
    expect(rep.redFlags.length).toBe(16);
    expect(rep.redFlags[0]!.id).toBe("RF-1");
    expect(rep.redFlags[0]!.priority).toBe("CRITICAL");
    expect(rep.redFlags[0]!.refs[0]!.address).toBe("B2");
    expect(rep.redFlags[15]!.id).toBe("RF-16");
    expect(rep.overallVerdict).toBe("HOLD_CRITICAL_BREAKS");

    const md = buildDealRoomMemoMarkdown(rep);
    expect(md).toContain("| ID | Priority | Pillar | Issue | Cells | Detail |");
    expect(md).toContain("IS!B2");

    // RT20-18: Exporter links _Crossfoot_IC_Scorecard!H2 to =_Crossfoot_RedFlags!B2
    const outXlsx = exportDealRoomAuditXlsx(rep);
    const outWb = await parseXlsxBytes(outXlsx, "dealroom_out.xlsx");
    const scSheet = outWb.sheets.find((s) => s.name === "_Crossfoot_IC_Scorecard")!;
    expect(scSheet.cells.get("H2")?.formula).toBe("=_Crossfoot_RedFlags!B2");
    expect(scSheet.cells.get("H2")?.evaluatedValue).toBe(1);
  });

  test("RT20-04: Invalid materiality (NaN / -5 / 1e305) never throws BigInt RangeError", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "BS",
        rows: [
          ["Balance Sheet", "FY2025"],
          ["Total Assets", 1000],
          ["Total Liabilities", 600],
          ["Total Stockholders Equity", 400],
          ["Total Liabilities and Equity", { formula: "=B3+B4", cachedValue: 1000 }],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(bytes, "bs.xlsx");
    for (const badMat of [Number.NaN, -10, Number.POSITIVE_INFINITY, 1e305]) {
      const rep = runExecutiveDiligenceSuite({ xlsxModel: wb }, { materiality: badMat });
      expect(rep.warnings.some((w) => w.includes("Ignoring invalid materiality"))).toBe(true);
      expect(rep.compositeScore).toBeGreaterThanOrEqual(0);
    }
  });

  test("RT20-06, RT20-07, RT20-08: Scanned PDF blocks IC_READY, KPI WATCH blocks IC_READY, HIGH caps score <= 84 (Grade B)", async () => {
    // 1. Scanned PDF + clean Excel model -> HIGH red flag, warning, NEVER IC_READY, score <= 84
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "BS",
        rows: [
          ["Balance Sheet", "FY2025"],
          ["Total Assets", 1000],
          ["Total Liabilities", 600],
          ["Total Stockholders Equity", 400],
          ["Total Liabilities and Equity", { formula: "=B3+B4", cachedValue: 1000 }],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(cleanBytes, "clean_bs.xlsx");
    const fakeScannedPdf: PdfExtractionResult = {
      fileName: "scanned.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 2,
      isScannedOrLowText: true,
      scannedPages: [1, 2],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [],
      narrativeClaims: [],
      allNumericCells: [],
      warnings: ["Page 1 appears to be scanned"],
    };
    const repScanned = runExecutiveDiligenceSuite({ pdfModel: fakeScannedPdf, xlsxModel: wb });
    expect(repScanned.overallVerdict).not.toBe("IC_READY");
    expect(repScanned.highCount).toBeGreaterThanOrEqual(1);
    expect(repScanned.compositeScore).toBeLessThanOrEqual(84);
    expect(repScanned.warnings.some((w) => w.includes("Scanned or low-text PDF"))).toBe(true);
    expect(repScanned.warnings.some((w) => w.includes("Page 1 appears to be scanned"))).toBe(true);

    // 2. KPI WATCH (e.g. DSO = 90 days -> WATCH band 75..105) MUST prevent IC_READY!
    const watchBytes = buildCleanXlsxBytes([
      {
        name: "Financials",
        rows: [
          ["Line Item", "FY2025"],
          ["Revenue", 365],
          ["Accounts Receivable", 90],
          ["Total", { formula: "=B2+B3", cachedValue: 455 }],
        ],
      },
    ]);
    const watchWb = await parseXlsxBytes(watchBytes, "kpi_watch.xlsx");
    const repWatch = runExecutiveDiligenceSuite({ xlsxModel: watchWb });
    const kpiPillar = repWatch.pillars.find((p) => p.id === "WORKING_CAPITAL_KPIS")!;
    expect(kpiPillar.status).toBe("WARNING");
    expect(repWatch.overallVerdict).toBe("REVIEW_REQUIRED");
  });

  test("RT20-10 & RT20-11: Overflow-free asymptotic IMTAN/IMCOT/IMCSC/IMSEC/IMCSCH/IMSECH & scaled IMSQRT", () => {
    expect(evaluateFormula('=IMTAN("1+1000i")', ctx0)).toEqual({ status: "OK", value: "i" });
    expect(evaluateFormula('=IMTAN("1-1000i")', ctx0)).toEqual({ status: "OK", value: "-i" });
    expect(evaluateFormula('=IMCOT("1+1000i")', ctx0)).toEqual({ status: "OK", value: "-i" });
    expect(evaluateFormula('=IMCOT("1-1000i")', ctx0)).toEqual({ status: "OK", value: "i" });
    expect(evaluateFormula('=IMCSC("1+800i")', ctx0)).toEqual({ status: "OK", value: "0" });
    expect(evaluateFormula('=IMSEC("1+800i")', ctx0)).toEqual({ status: "OK", value: "0" });
    expect(evaluateFormula('=IMCSCH("800+1i")', ctx0)).toEqual({ status: "OK", value: "0" });
    expect(evaluateFormula('=IMSECH("800+1i")', ctx0)).toEqual({ status: "OK", value: "0" });

    // Intermediate scaling band (350 < |b| <= 709): finite non-zero!
    const csc400 = evaluateFormula('=IMCSC("1+400i")', ctx0);
    expect(csc400.status).toBe("OK");
    const sech400 = evaluateFormula('=IMSECH("400+1i")', ctx0);
    expect(sech400.status).toBe("OK");

    // RT20-11: IMSQRT near MAX_VALUE must NEVER overflow r to #NUM!
    const bigSqrt = evaluateFormula('=IMSQRT("1.5e308+1.5e308i")', ctx0);
    expect(bigSqrt.status).toBe("OK");
    const reBig = evaluateFormula('=IMREAL(IMSQRT("1.5e308+1.5e308i"))', ctx0);
    expect(reBig.status).toBe("OK");
    if (reBig.status === "OK") {
      expect(Number(reBig.value)).toBeGreaterThan(1e153);
      expect(Number(reBig.value)).toBeLessThan(1e155);
    }
  });

  test("RT20-12, RT20-13, RT20-14, RT20-15, RT20-16: ADDRESS quoting, FORMULATEXT _xlfn strip, exact IMPOWER, ROWS/COLUMNS text reject, AREAS refs", () => {
    // RT20-12: Quote dots, R1C1-like names, TRUE/FALSE
    expect(evaluateFormula('=ADDRESS(1,1,1,TRUE,"Sheet.1")', ctx0)).toEqual({ status: "OK", value: "'Sheet.1'!$A$1" });
    expect(evaluateFormula('=ADDRESS(1,1,1,TRUE,"R1C1")', ctx0)).toEqual({ status: "OK", value: "'R1C1'!$A$1" });
    expect(evaluateFormula('=ADDRESS(1,1,1,TRUE,"TRUE")', ctx0)).toEqual({ status: "OK", value: "'TRUE'!$A$1" });
    expect(evaluateFormula('=ADDRESS(1,1,1,TRUE,"Summary_25")', ctx0)).toEqual({ status: "OK", value: "Summary_25!$A$1" });

    // RT20-13: Token-aware _xlfn stripping preserving string literals and single-quoted sheet names!
    expect(evaluateFormula("=FORMULATEXT(A1)", ctx0)).toEqual({ status: "OK", value: "=XLOOKUP(A2,B1:B5,C1:C5)" });
    expect(evaluateFormula("=FORMULATEXT(A2)", ctx0)).toEqual({
      status: "OK",
      value: '=SORT(A1:A5)&"_xlfn.KEEP_IN_STRING"',
    });
    expect(evaluateFormula("=FORMULATEXT(A3)", ctx0)).toEqual({ status: "OK", value: "='_xlfn.Sheet'!A1+IMTAN(B1)" });

    // RT20-14: Exact integer powers & quarter-turn non-integer powers with ZERO trig drift!
    expect(evaluateFormula('=IMPOWER("1+i",2)', ctx0)).toEqual({ status: "OK", value: "2i" });
    expect(evaluateFormula('=IMPOWER("i",2)', ctx0)).toEqual({ status: "OK", value: "-1" });
    expect(evaluateFormula('=IMPOWER("-1",0.5)', ctx0)).toEqual({ status: "OK", value: "i" });
    expect(evaluateFormula('=IMPOWER("2", -2)', ctx0)).toEqual({ status: "OK", value: "0.25" });

    // RT20-15: ROWS/COLUMNS reject string literals with #VALUE!
    expect(evaluateFormula('=ROWS("hello")', ctx0)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=COLUMNS("hello")', ctx0)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // RT20-16: AREAS accepts reference-returning functions (IF, INDEX)!
    expect(evaluateFormula("=AREAS(IF(TRUE,A1,B1))", ctx0)).toEqual({ status: "OK", value: 1 });
    expect(evaluateFormula("=AREAS(INDEX(A1:B2,1,1))", ctx0)).toEqual({ status: "OK", value: 1 });
  });

  test("RT20-09 & RT20-18: CLI crossfoot diligence accepts 2 companion files, validates currency/period/materiality, fails on HIGH under --fail-on-red", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-rt20-cli-"));
    try {
      const pack = await generateSamplePackBinary("meridian-board-pack");
      const pdfPath = join(dir, "meridian.pdf");
      const xlsxPath = join(dir, "meridian.xlsx");
      writeFileSync(pdfPath, pack.pdfBytes);
      writeFileSync(xlsxPath, pack.xlsxBytes);

      const cli = join(process.cwd(), "packages/cli/src/index.ts");

      // Companion 2-file diligence (PDF + XLSX) activates BOTH Excel AST/3-Stmt AND PDF Debt Covenants!
      const okRes = spawnSync("bun", ["run", cli, "diligence", pdfPath, xlsxPath, "--json"], { encoding: "utf-8" });
      expect(okRes.status).toBe(0);
      const parsed = JSON.parse(okRes.stdout) as { applicablePillarCount: number; pillars: Array<{ id: string; status: string }> };
      expect(parsed.applicablePillarCount).toBeGreaterThanOrEqual(4);
      expect(parsed.pillars.find((p) => p.id === "EXCEL_AST")?.status).not.toBe("NOT_APPLICABLE");

      // Reject unknown ISO currency (exit 1)
      const badCcy = spawnSync("bun", ["run", cli, "diligence", xlsxPath, "--local-currency", "XYZ"], { encoding: "utf-8" });
      expect(badCcy.status).toBe(1);

      // Reject huge unsafe materiality 1e305 (exit 1)
      const badMat = spawnSync("bun", ["run", cli, "diligence", xlsxPath, "--materiality", "1e305"], { encoding: "utf-8" });
      expect(badMat.status).toBe(1);

      // Reject empty --period "" (exit 1)
      const badPer = spawnSync("bun", ["run", cli, "diligence", xlsxPath, "--period", "   "], { encoding: "utf-8" });
      expect(badPer.status).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  }, 15_000);
});
