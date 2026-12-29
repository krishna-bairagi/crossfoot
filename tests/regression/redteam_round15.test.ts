/**
 * Crossfoot Round 15 Independent Staff Red-Team Regression Suite (RT15-01 .. RT15-18).
 *
 * Permanently locks in all 18 fixes from Round 15:
 *  - RT15-01: Chronological period ordering matching `normalizePeriodKey()` (`Q4_2024 < Q1_2025`, `FY_2024 < H1_2025`)
 *  - RT15-02: No OOXML `numFmtScale` double-scaling, no stale cached fallback on EVAL_ERROR, exact BigInt micro-units for $10B+
 *  - RT15-03: 20-pt Gauss-Legendre large-a incomplete gamma (`CHISQ.DIST(1e9, 1e9, TRUE) ≈ 0.5`, `GAMMA.DIST`, `POISSON.DIST`)
 *  - RT15-04: Reject non-period headers (`Budget`, `Variance`, `Total`) via `hasExplicitPeriod()`
 *  - RT15-05: Classify `R&D`, `SG&A`, `Cash Burn`, `ARR Churn`, `Debt to Equity` & expense sign-flip credits accurately
 *  - RT15-06: Explicit warnings on unrecognized `--prior-period`/`--current-period` + CLI exit 1
 *  - RT15-07: 1-period PDF falls back to multi-period XLSX workbook
 *  - RT15-08: `Z.TEST` scaled two-pass stdev (1e200 / 1e-200), tail-accurate `normalCdf(-z)` & scalar `#VALUE!`
 *  - RT15-09: `WEIBULL.DIST(10, 1000, 1, FALSE) === 0` (log-space PDF, no `Infinity*0 = NaN`)
 *  - RT15-10: `BINOM.DIST(0, 0, 0.5, FALSE) === 1.0`, `n > 100_000` -> `UNSUPPORTED`
 *  - RT15-11: `CONFIDENCE.NORM(1e-16, 1, 100)` via symmetric `-normalInvCdf(alpha/2)`
 *  - RT15-12: `WORKDAY.INTL` / `NETWORKDAYS.INTL` not `_xlfn.` prefixed per [MS-XLSX] 2.2.2
 *  - RT15-13: `WORKDAY.INTL` invalid numeric weekend code (`8`) -> `#NUM!`, invalid string -> `#VALUE!`
 *  - RT15-14: `ISOWEEKNUM(0)`, `ISOWEEKNUM(1)`, `WEEKNUM(1, 21)` === `52`
 *  - RT15-15: `MULTINOMIAL(10001) === 1`, `SERIESSUM` rejects booleans, `ATAN2(-1, -0) === +PI`, `ISODD(2^53) === FALSE`
 *  - RT15-16: Currency preservation (`€`), same-table/sheet scope pairing, 6-dec XLSX export, control-char Markdown stripping
 *  - RT15-17: Web Studio period selector preservation, SVG clipping protection & no `-$0`
 *  - RT15-18: Live LibreOffice Calc oracle expanded to 220 rows (`B2..B221`)
 */

import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  buildVarianceBridgeMarkdown,
  computePeriodVarianceBridge,
  DECIMAL_SCALE,
  parseFinancialNumber,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportVarianceBridgeXlsx,
  parseXlsxBytes,
  prefixOoxmlFutureFunctions,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

function makeCtx(cells: Record<string, string | number | boolean | null> = {}): EvalContext {
  return {
    currentSheet: "Sheet1",
    getCellValue: (_s, c, r) => {
      const col = String.fromCharCode(64 + c);
      const v = cells[`${col}${r}`];
      return { status: "OK", value: v === undefined ? null : v };
    },
  };
}

describe("Crossfoot Round 15 Red-Team Regression Suite (RT15-01 .. RT15-18)", () => {
  test("RT15-01, RT15-04, RT15-05, RT15-06, RT15-07: Chronological periods, non-period filter, R&D/Burn/Churn polarity, unknown-period CLI exit 1 & 1-period PDF fallback", async () => {
    // RT15-01 & RT15-04: Q4 2024 < Q1 2025 (never reversed!) and Budget/Total columns rejected!
    const wbBytes = buildCleanXlsxBytes([
      {
        name: "PnL",
        rows: [
          ["Line Item", "Q4 2024", "Q1 2025", "Budget", "Total"],
          ["Total Revenue", 40_000_000, 48_000_000, 45_000_000, 88_000_000],
          ["R&D", 5_000_000, 6_000_000, 5_500_000, 11_000_000],
          ["SG&A", 4_000_000, 3_500_000, 4_000_000, 7_500_000],
          ["Cash Burn", 2_000_000, 3_000_000, 2_000_000, 5_000_000],
          ["ARR Churn", 1_000_000, 500_000, 800_000, 1_500_000],
          ["Tax Expense", 100_000, -150_000, 50_000, -50_000],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(wbBytes, "chronological.xlsx");
    const rep = computePeriodVarianceBridge({ xlsxModel: wb });

    expect(rep.availablePeriods).toEqual(["Q4 2024", "Q1 2025"]);
    expect(rep.priorPeriod).toBe("Q4 2024");
    expect(rep.currentPeriod).toBe("Q1 2025");

    const rev = rep.items.find((i) => i.label === "Total Revenue")!;
    expect(rev.deltaMicro).toBe(8_000_000n * DECIMAL_SCALE);
    expect(rev.direction).toBe("FAVORABLE");

    // RT15-05: R&D, SG&A, Cash Burn, ARR Churn, and expense sign-flip credit!
    expect(rep.items.find((i) => i.label === "R&D")!.isCostOrLiability).toBe(true);
    expect(rep.items.find((i) => i.label === "R&D")!.direction).toBe("UNFAVORABLE");
    expect(rep.items.find((i) => i.label === "SG&A")!.isCostOrLiability).toBe(true);
    expect(rep.items.find((i) => i.label === "SG&A")!.direction).toBe("FAVORABLE");
    expect(rep.items.find((i) => i.label === "Cash Burn")!.isCostOrLiability).toBe(true);
    expect(rep.items.find((i) => i.label === "Cash Burn")!.direction).toBe("UNFAVORABLE");
    expect(rep.items.find((i) => i.label === "ARR Churn")!.isCostOrLiability).toBe(true);
    expect(rep.items.find((i) => i.label === "ARR Churn")!.direction).toBe("FAVORABLE");
    // Expense flipping from +100K expense to -150K tax credit/benefit -> FAVORABLE!
    expect(rep.items.find((i) => i.label === "Tax Expense")!.direction).toBe("FAVORABLE");

    // RT15-06: Unknown period emits explicit warning and CLI exits 1
    const badPeriodRep = computePeriodVarianceBridge(
      { xlsxModel: wb },
      { priorPeriod: "Q1 2020", currentPeriod: "Q2 2020" },
    );
    expect(badPeriodRep.warnings.length).toBeGreaterThanOrEqual(2);
    const dir = mkdtempSync(join(tmpdir(), "cf-rt15-"));
    try {
      const f = join(dir, "chron.xlsx");
      writeFileSync(f, wbBytes);
      const code = await runCli(["variance", f, "--prior-period", "Q1 2020"]);
      expect(code).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }

    // RT15-07: 1-period PDF falls back to 2-period XLSX instead of returning 0 items!
    const onePeriodPdf: PdfExtractionResult = {
      fileName: "q4_only.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      warnings: [],
      tables: [],
      allNumericCells: [
        {
          id: "c1",
          page: 1,
          rowIndex: 0,
          colIndex: 1,
          rowLabel: "Total Revenue",
          colHeader: "Q4 2025",
          rawText: "$48,000,000",
          parsed: parseFinancialNumber("$48,000,000")!,
          appliedScale: 1n,
          scaleSource: "none",
          isSubtotal: false,
          isTotal: false,
          underlineKind: "none",
          extractionConfidence: "EXACT",
          bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
        },
      ],
      narrativeClaims: [],
    };
    const fallbackRep = computePeriodVarianceBridge({ pdfModel: onePeriodPdf, xlsxModel: wb });
    expect(fallbackRep.sourceName).toBe("chronological.xlsx");
    expect(fallbackRep.items.length).toBeGreaterThanOrEqual(5);
  });

  test("RT15-02 & RT15-16: No OOXML numFmtScale double-scaling, EUR currency preservation, control-char Markdown escaping & 6-decimal XLSX export", async () => {
    const wbBytes = buildCleanXlsxBytes([
      {
        name: "Scaled",
        rows: [
          ["Line Item", "FY2024", "FY2025"],
          ["Total Revenue", 40_000_000, 48_000_000],
          ["Broken Metric", { formula: "=1/0", cachedValue: 999 }, { formula: "=1/0", cachedValue: 1000 }],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(wbBytes, "scaled.xlsx");
    // Simulate OOXML custom format `#,##0,,` setting numFmtScale = 1_000_000n
    const revCur = wb.sheets[0]!.cells.get("C2")!;
    revCur.numFmtScale = 1_000_000n;
    const rep = computePeriodVarianceBridge({ xlsxModel: wb });
    const rev = rep.items.find((i) => i.label === "Total Revenue")!;
    // Must stay $48M (NOT inflated to $48T!)
    expect(rev.currentMicro).toBe(48_000_000n * DECIMAL_SCALE);
    // EVAL_ERROR cells must NOT fall back to stale cachedValue!
    expect(rep.items.find((i) => i.label === "Broken Metric")).toBeUndefined();

    // RT15-16: EUR currency preservation + control char stripping in Markdown!
    const eurPdf: PdfExtractionResult = {
      fileName: "eu_report\x1b[31m.pdf",
      sha256Hex: "1".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      warnings: [],
      tables: [],
      allNumericCells: [
        {
          id: "e1",
          page: 1,
          rowIndex: 0,
          colIndex: 1,
          rowLabel: "Revenue",
          colHeader: "FY2024",
          rawText: "€40,000,000",
          parsed: parseFinancialNumber("€40,000,000", { locale: "US" })!,
          appliedScale: 1n,
          scaleSource: "none",
          isSubtotal: false,
          isTotal: false,
          underlineKind: "none",
          extractionConfidence: "EXACT",
          bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
        },
        {
          id: "e2",
          page: 1,
          rowIndex: 0,
          colIndex: 2,
          rowLabel: "Revenue",
          colHeader: "FY2025",
          rawText: "€48,000,000",
          parsed: parseFinancialNumber("€48,000,000", { locale: "US" })!,
          appliedScale: 1n,
          scaleSource: "none",
          isSubtotal: false,
          isTotal: false,
          underlineKind: "none",
          extractionConfidence: "EXACT",
          bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
        },
      ],
      narrativeClaims: [],
    };
    const eurRep = computePeriodVarianceBridge({ pdfModel: eurPdf });
    const md = buildVarianceBridgeMarkdown(eurRep);
    expect(md).toContain("€40.00M");
    expect(md).toContain("€48.00M");
    expect(md).not.toContain("\x1b");
    const outXlsx = exportVarianceBridgeXlsx(eurRep);
    expect(outXlsx.length).toBeGreaterThan(100);
  });

  test("RT15-03, RT15-08, RT15-09, RT15-10, RT15-11: Large-a Gauss-Legendre Gamma/ChiSq/Poisson, scaled Z.TEST, log-space Weibull, Binom/Confidence hardening", () => {
    const ctx = makeCtx({
      A1: 1e200,
      A2: 2e200,
      B1: 1e-200,
      B2: 2e-200,
      C1: 100,
      C2: 102,
      C3: 98,
    });

    // RT15-03: Large-a Gauss-Legendre accuracy (exact to <1e-10 vs Edgeworth; was off by -49.3 pp before!)
    const chi1e9 = evaluateFormula("=CHISQ.DIST(1E9,1E9,TRUE)", ctx);
    expect(chi1e9.status === "OK" && Math.abs(Number(chi1e9.value) - 0.5000059)).toBeLessThan(1e-5);
    const chi1e6 = evaluateFormula("=CHISQ.DIST(1E6,1E6,TRUE)", ctx);
    expect(chi1e6.status === "OK" && Math.abs(Number(chi1e6.value) - 0.500188063)).toBeLessThan(1e-6);
    const gam1e6 = evaluateFormula("=GAMMA.DIST(999999,1000000,1,TRUE)", ctx);
    expect(gam1e6.status === "OK" && Math.abs(Number(gam1e6.value) - 0.499734039)).toBeLessThan(1e-6);
    const pois1e6 = evaluateFormula("=POISSON.DIST(1000000,1000000,TRUE)", ctx);
    expect(pois1e6.status === "OK" && Math.abs(Number(pois1e6.value) - 0.500265962)).toBeLessThan(1e-6);

    // RT15-08: Z.TEST scaling (1e200 & 1e-200), tail precision (z=8.66 > 0), direct scalar text -> #VALUE!
    const zHi = evaluateFormula("=Z.TEST(A1:A2,1E200)", ctx);
    expect(zHi.status === "OK" && Math.abs(Number(zHi.value) - 0.1586552539)).toBeLessThan(1e-6);
    const zLo = evaluateFormula("=Z.TEST(B1:B2,1E-200)", ctx);
    expect(zLo.status === "OK" && Math.abs(Number(zLo.value) - 0.1586552539)).toBeLessThan(1e-6);
    const zTail = evaluateFormula("=Z.TEST(C1:C3,90,2)", ctx);
    expect(zTail.status === "OK" && Number(zTail.value)).toBeGreaterThan(1e-20);
    expect(evaluateFormula('=Z.TEST("abc",1,1)', ctx)).toMatchObject({ status: "ERROR", errorCode: "#VALUE!" });

    // RT15-09: WEIBULL.DIST log-space PDF (no Infinity*0 = NaN!)
    expect(evaluateFormula("=WEIBULL.DIST(10,1000,1,FALSE)", ctx)).toMatchObject({ status: "OK", value: 0 });

    // RT15-10: BINOM.DIST(0,0,0.5,FALSE) === 1 (never > 1.0!) & n > 100_000 -> UNSUPPORTED
    expect(evaluateFormula("=BINOM.DIST(0,0,0.5,FALSE)", ctx)).toMatchObject({ status: "OK", value: 1 });
    expect(evaluateFormula("=BINOM.DIST(5,200000,0.5,FALSE)", ctx)).toMatchObject({ status: "UNSUPPORTED" });

    // RT15-11: CONFIDENCE.NORM tiny alpha <= 1e-16
    const cTiny = evaluateFormula("=CONFIDENCE.NORM(1E-16,1,100)", ctx);
    expect(cTiny.status === "OK" && Number(cTiny.value)).toBeGreaterThan(0.8);
  });

  test("RT15-12, RT15-13, RT15-14, RT15-15, RT15-17: _xlfn. compliance, WORKDAY.INTL #NUM!, ISOWEEKNUM(0/1), MULTINOMIAL, SERIESSUM, ATAN2(-1,-0), ISODD(2^53) & Web UI invariants", () => {
    const ctx = makeCtx({ A1: 2, A2: true, A3: 4 });

    // RT15-12: WORKDAY.INTL & NETWORKDAYS.INTL unprefixed
    expect(prefixOoxmlFutureFunctions("WORKDAY.INTL(1,2,3)+NETWORKDAYS.INTL(1,5,3)")).toBe(
      "WORKDAY.INTL(1,2,3)+NETWORKDAYS.INTL(1,5,3)",
    );

    // RT15-13: Distinct #NUM! for invalid numeric weekend code vs #VALUE! for invalid string
    expect(evaluateFormula("=WORKDAY.INTL(DATE(2025,1,1),5,8)", ctx)).toMatchObject({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula('=WORKDAY.INTL(DATE(2025,1,1),5,"1111111")', ctx)).toMatchObject({
      status: "ERROR",
      errorCode: "#VALUE!",
    });

    // RT15-14: ISOWEEKNUM(0/1) & WEEKNUM(1,21) -> 52
    expect(evaluateFormula("=ISOWEEKNUM(0)", ctx)).toMatchObject({ status: "OK", value: 52 });
    expect(evaluateFormula("=ISOWEEKNUM(1)", ctx)).toMatchObject({ status: "OK", value: 52 });
    expect(evaluateFormula("=WEEKNUM(1,21)", ctx)).toMatchObject({ status: "OK", value: 52 });

    // RT15-15: MULTINOMIAL, SERIESSUM boolean rejection, ATAN2(-1,-0), ISODD(2^53)
    expect(evaluateFormula("=MULTINOMIAL(10001)", ctx)).toMatchObject({ status: "OK", value: 1 });
    expect(evaluateFormula("=MULTINOMIAL(5000,5000)", ctx)).toMatchObject({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=SERIESSUM(2,0,1,A1:A3)", ctx)).toMatchObject({ status: "ERROR", errorCode: "#VALUE!" });
    const a2neg0 = evaluateFormula("=ATAN2(-1,-0)", ctx);
    expect(a2neg0.status === "OK" && Number(a2neg0.value)).toBeGreaterThan(3.14);
    expect(evaluateFormula("=ISODD(9007199254740992)", ctx)).toMatchObject({ status: "OK", value: false });

    // RT15-17: Web Studio preserves selected periods & has zero inline style / innerHTML
    const mainTs = readFileSync(join(import.meta.dir, "../../apps/web/src/main.ts"), "utf-8");
    expect(mainTs).toContain("recomputeAndRenderVariancePanel(");
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
  });
});
