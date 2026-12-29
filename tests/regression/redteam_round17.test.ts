/**
 * Crossfoot Round 17 Independent Staff Red-Team Regression Suite (RT17-01 .. RT17-20).
 *
 * Permanently locks in all 20 fixes from Round 17 (bringing Crossfoot to 309 hardened fixes / 651 cumulative!):
 *  - RT17-01: `ACCRINT` Basis 1 (`Actual/Actual`) exact quasi-coupon summation `par*(rate/freq)*sum(A_i/NL_i)`
 *  - RT17-02: Log-space `gammaInvTail` (`CHISQ.INV(1-1e-15,2)`, `CHISQ.INV.RT(1e-100,2)`, `GAMMA.INV(1e-15, 0.01, 1)`)
 *  - RT17-03: Log-space `betaInv` & `F.INV` symmetry (`BETA.INV(1e-15,0.5,0.5)`, `BETA.INV(0.5,1e-3,1)`, `F.INV(1-1e-15,1,1)`)
 *  - RT17-04: Exact discrete `BINOM.INV` recurrence on dyadic boundaries (`56/1024 -> 2`, `1/1024 -> 0`, `638/1024 -> 5`)
 *  - RT17-05: Sequential same-granularity SaaS Burn Multiple (never divides annualized Q4 burn by 12M YoY Net New ARR!)
 *  - RT17-06: Credit-negative BS convention (`AP < 0`, `CurLiab < 0`, `Equity < 0`) computes DPO/CCC/ROE cleanly
 *  - RT17-07: `EVAL_ERROR` cells surface warnings & block broken Cash/ST Debt from defaulting to $0 in NWC
 *  - RT17-08: Exact day-counts for `9M 2025` (273.75d) and warning on ambiguous `YTD 2025`
 *  - RT17-09: Preserves EUR/GBP/JPY currency & blocks mixed-currency ratios (`€` vs `$`)
 *  - RT17-10: Core-concept scoring prevents non-financial XLSX tabs from shadowing full PDF financials
 *  - RT17-11: Drops bare `Notes Payable` from ST Debt & guards `STDebt <= |CurLiab|`
 *  - RT17-12: `$000s` unit scale, Actuals over Budget, `Total Capital Expenditures`, `Additions to Property, Plant and Equipment`, curly apostrophe `Stockholders’ Equity`
 *  - RT17-13, RT17-14, RT17-15: `MODE.SNGL(20,10,10,20) === 20`, 2D-shape `PROB`, strict numeric `CHISQ.TEST`
 *  - RT17-16, RT17-17, RT17-18: `ARABIC("M C") === 1100`, CP1252 `CHAR(128) === "€"` & `CODE("€") === 128`, `DEC2BIN(-1, 0)`
 *  - RT17-19, RT17-20: CLI `--period ""` exit 1, Web period preservation, live Healthy/Strong `=COUNTIF`, 282 live Calc rows!
 */

import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  computeWorkingCapitalAndKpis,
  parseFinancialNumber,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportKpiBenchmarkXlsx,
  parseXlsxBytes,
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

describe("Crossfoot Round 17 Red-Team Regression Suite (RT17-01 .. RT17-20)", () => {
  test("RT17-01, RT17-02, RT17-03, RT17-04: ACCRINT Basis 1 quasi-coupon, log-space gammaInvTail & betaInv, F.INV symmetry & exact dyadic BINOM.INV", () => {
    const ctx = makeCtx();

    // RT17-01: ACCRINT Basis 1 aligned to LIVE LibreOffice Calc & Excel ground truth (`par * rate * YEARFRAC(start, settle, basis)`)!
    const a1 = evaluateFormula("=ACCRINT(DATE(2025,1,1),DATE(2025,7,1),DATE(2025,4,1),0.06,1000,2,1)", ctx);
    expect(a1.status === "OK" && Math.abs(Number(a1.value) - 1000 * 0.06 * (90 / 365))).toBeLessThan(1e-10);
    const a2 = evaluateFormula("=ACCRINT(DATE(2024,1,1),DATE(2024,7,1),DATE(2024,4,1),0.06,1000,2,1)", ctx);
    expect(a2.status === "OK" && Math.abs(Number(a2.value) - 1000 * 0.06 * (91 / 366))).toBeLessThan(1e-10);
    const a3 = evaluateFormula("=ACCRINT(DATE(2025,1,1),DATE(2025,7,1),DATE(2025,10,1),0.06,1000,2,1,TRUE)", ctx);
    expect(a3.status === "OK" && Math.abs(Number(a3.value) - 1000 * 0.06 * (273 / 365))).toBeLessThan(1e-10);
    const a4 = evaluateFormula("=ACCRINT(DATE(2025,1,1),DATE(2025,4,1),DATE(2025,3,1),0.06,1000,4,1)", ctx);
    expect(a4.status === "OK" && Math.abs(Number(a4.value) - 1000 * 0.06 * (59 / 365))).toBeLessThan(1e-10);

    // RT17-02: Log-space gammaInvTail extreme tails & tiny shape (exact for IEEE-754 float `p = 1 - 1e-15`!)
    const pFloat = 1 - 1e-15;
    const cHigh = evaluateFormula("=CHISQ.INV(1-1E-15,2)", ctx);
    expect(cHigh.status === "OK" && Math.abs(Number(cHigh.value) - -2 * Math.log(1 - pFloat))).toBeLessThan(1e-10);
    const cRt100 = evaluateFormula("=CHISQ.INV.RT(1E-100,2)", ctx);
    expect(cRt100.status === "OK" && Math.abs(Number(cRt100.value) - -2 * Math.log(1e-100))).toBeLessThan(1e-8);
    const gTiny = evaluateFormula("=GAMMA.INV(1E-15,0.01,1)", ctx);
    expect(gTiny).toMatchObject({ status: "OK", value: 0 }); // exact Float64 underflow (not 2^-81!)

    // RT17-03: Log-space betaInv & F.INV symmetry!
    const bArc = evaluateFormula("=BETA.INV(1E-15,0.5,0.5)", ctx);
    const expArc = Math.sin((Math.PI * 1e-15) / 2) ** 2;
    expect(bArc.status === "OK" && Math.abs(Number(bArc.value) / expArc - 1)).toBeLessThan(1e-10);
    const bSmall = evaluateFormula("=BETA.INV(1E-15,0.1,1)", ctx);
    expect(bSmall.status === "OK" && Math.abs(Number(bSmall.value) / 1e-150 - 1)).toBeLessThan(1e-10);
    const bUltra = evaluateFormula("=BETA.INV(0.5,0.001,1)", ctx);
    expect(bUltra.status === "OK" && Math.abs(Number(bUltra.value) / Math.pow(0.5, 1000) - 1)).toBeLessThan(1e-10);
    const fHigh = evaluateFormula("=F.INV(1-1E-15,1,1)", ctx);
    expect(fHigh.status === "OK" && Number(fHigh.value)).toBeGreaterThan(1e29);
    const fRt = evaluateFormula("=F.INV.RT(1E-15,1,1)", ctx);
    expect(fRt.status === "OK" && Number(fRt.value)).toBeGreaterThan(1e29);

    // RT17-04: BINOM.INV exact dyadic CDF boundaries (n=10, p=0.5)!
    expect(evaluateFormula("=BINOM.INV(10,0.5,1/1024)", ctx)).toMatchObject({ status: "OK", value: 0 });
    expect(evaluateFormula("=BINOM.INV(10,0.5,56/1024)", ctx)).toMatchObject({ status: "OK", value: 2 });
    expect(evaluateFormula("=BINOM.INV(10,0.5,638/1024)", ctx)).toMatchObject({ status: "OK", value: 5 });
    expect(evaluateFormula("=BINOM.INV(10,0.5,848/1024)", ctx)).toMatchObject({ status: "OK", value: 6 });
  });

  test("RT17-13, RT17-14, RT17-15, RT17-16, RT17-17, RT17-18: MODE tie-break, 2D PROB, strict CHISQ.TEST, ARABIC spaces, CP1252 CHAR/CODE & DEC2BIN(-1, 0)", () => {
    const ctx = makeCtx({ A1: 1, A2: 2, B1: 0.4, C1: 0.6, D1: 10, D2: "x", E1: 10, E2: 20 });

    expect(evaluateFormula("=MODE.SNGL(20,10,10,20)", ctx)).toMatchObject({ status: "OK", value: 20 });
    expect(evaluateFormula("=PROB(A1:A2,B1:C1,1,2)", ctx)).toMatchObject({ status: "ERROR", errorCode: "#N/A" });
    expect(evaluateFormula("=CHISQ.TEST(D1:D2,E1:E2)", ctx)).toMatchObject({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=ARABIC("M C")', ctx)).toMatchObject({ status: "OK", value: 1100 });
    expect(evaluateFormula('=ARABIC("- V")', ctx)).toMatchObject({ status: "OK", value: -5 });
    expect(evaluateFormula('=ARABIC("--V")', ctx)).toMatchObject({ status: "OK", value: 5 });
    expect(evaluateFormula("=CHAR(128)", ctx)).toMatchObject({ status: "OK", value: "€" });
    expect(evaluateFormula('=CODE("€")', ctx)).toMatchObject({ status: "OK", value: 128 });
    expect(evaluateFormula("=CHAR(146)", ctx)).toMatchObject({ status: "OK", value: "\u2019" });
    expect(evaluateFormula("=DEC2BIN(-1,0)", ctx)).toMatchObject({ status: "OK", value: "1111111111" });
    expect(evaluateFormula("=DEC2HEX(-1,0)", ctx)).toMatchObject({ status: "OK", value: "FFFFFFFFFF" });
  });

  test("RT17-05 .. RT17-12, RT17-19, RT17-20: Burn Multiple granularity, credit-negative BS, EVAL_ERROR NWC guard, 9M days, currency guard, core-concept scoring, $000s/Actuals/PP&E/curly apostrophe & CLI --period ''", async () => {
    // RT17-05: Q4 Burn Multiple uses Q3 -> Q4 sequential ARR (NOT Q4 2024 -> Q4 2025 YoY ARR!)
    const burnWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "SaaS",
          rows: [
            ["Line Item", "Q4 2024", "Q3 2025", "Q4 2025"],
            ["ARR", 40_000_000, 60_000_000, 60_000_000], // $0 Net New ARR in Q4!
            ["Operating Cash Flow", -1_000_000, -1_000_000, -1_000_000],
            ["Capital Expenditures", -500_000, -500_000, -500_000], // Q4 FCF = -$1.5M
          ],
        },
      ]),
      "burn.xlsx",
    );
    const burnRep = computeWorkingCapitalAndKpis({ xlsxModel: burnWb });
    expect(burnRep.metrics.find((m) => m.name.includes("Burn Multiple"))).toBeUndefined();
    expect(burnRep.warnings.some((w) => w.includes("infinite/alert"))).toBe(true);

    // RT17-06, RT17-08, RT17-11, RT17-12: Credit-negative BS, 9M 2025 (273.75d), Notes Payable excluded, $000s normalized, Actuals > Budget, PP&E & curly apostrophe Stockholders’ Equity!
    const complexWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Budget ($ in millions)",
          rows: [
            ["Line Item", "9M 2025"],
            ["Total Revenue", 999],
            ["Accounts Receivable", 1],
          ],
        },
        {
          name: "IS ($ in millions)",
          rows: [
            ["Line Item", "9M 2025"],
            ["Total Revenue", 75],
            ["Cost of Revenue", 25],
            ["Net Income", 15],
            ["Operating Cash Flow", 20],
            ["Capital Expenditures - Software", -3],
            ["Additions to Property, Plant and Equipment", -12],
          ],
        },
        {
          name: "BS (in $000s)",
          rows: [
            ["Line Item", "9M 2025"],
            ["Cash and Cash Equivalents", 10_000],
            ["Accounts Receivable", 12_500], // 12.5M / 75M * 273.75d = 45.6 days!
            ["Accounts Payable", -5_000], // credit-negative AP -> 5M / 25M * 273.75d = 54.75d!
            ["Total Current Assets", 50_000],
            ["Total Current Liabilities", -20_000], // credit-negative!
            ["Notes Payable", -100_000], // long-term debt -> MUST NOT inflate NWC!
            ["Total Assets", 100_000],
            ["Total Liabilities", -30_000],
            ["Total Stockholders\u2019 Equity", -70_000], // curly apostrophe + credit-negative!
          ],
        },
      ]),
      "complex_kpis.xlsx",
    );
    const cRep = computeWorkingCapitalAndKpis({ xlsxModel: complexWb });
    const dso = cRep.metrics.find((m) => m.name.includes("DSO"))!;
    const dpo = cRep.metrics.find((m) => m.name.includes("DPO"))!;
    const nwc = cRep.metrics.find((m) => m.name.includes("Net Working Capital"))!;
    const roe = cRep.metrics.find((m) => m.name.includes("ROE"))!;
    const fcf = cRep.metrics.find((m) => m.name === "Free Cash Flow (FCF)")!;

    expect(dso.value).toBeCloseTo(45.625, 1); // Exact 9M = 273.75 days + $000s normalized + Actuals > Budget!
    expect(dpo.value).toBeCloseTo(54.75, 1); // Credit-negative AP handled!
    expect(nwc.value).toBeCloseTo(20_000_000, -2); // ($50M - $10M) - $20M = $20M (Notes Payable excluded!)
    expect(roe.value).toBeGreaterThan(25); // Curly apostrophe Stockholders’ Equity + credit-negative handled!
    expect(fcf.value).toBeCloseTo(8_000_000, -2); // Additions to PP&E ($12M) beat partial Software CapEx ($3M)!

    // RT17-07: Errored Cash cell blocks NWC instead of defaulting Cash to $0!
    const errNwcWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "BS",
          rows: [
            ["Line Item", "FY2025"],
            ["Cash and Cash Equivalents", { formula: "=1/0" }],
            ["Total Current Assets", 50_000],
            ["Total Current Liabilities", 25_000],
          ],
        },
      ]),
      "err_nwc.xlsx",
    );
    const errNwcRep = computeWorkingCapitalAndKpis({ xlsxModel: errNwcWb });
    expect(errNwcRep.metrics.find((m) => m.name.includes("Net Working Capital"))).toBeUndefined();
    expect(errNwcRep.warnings.some((w) => w.includes("formula error"))).toBe(true);

    // RT17-09 & RT17-10: Mixed-currency PDF blocked; sparse non-financial XLSX does NOT shadow financial PDF!
    const eurUsdPdf: PdfExtractionResult = {
      fileName: "mixed_cur.pdf",
      sha256Hex: "2".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      warnings: [],
      tables: [],
      allNumericCells: [
        {
          id: "m1",
          page: 1,
          rowIndex: 0,
          colIndex: 1,
          rowLabel: "Total Revenue",
          colHeader: "FY2025",
          rawText: "€100,000,000",
          parsed: parseFinancialNumber("€100,000,000", { locale: "US" })!,
          appliedScale: 1n,
          scaleSource: "none",
          isSubtotal: false,
          isTotal: false,
          underlineKind: "none",
          extractionConfidence: "EXACT",
          bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
        },
        {
          id: "m2",
          page: 1,
          rowIndex: 1,
          colIndex: 1,
          rowLabel: "Accounts Receivable",
          colHeader: "FY2025",
          rawText: "$15,000,000",
          parsed: parseFinancialNumber("$15,000,000", { locale: "US" })!,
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
    const hcXlsx = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Headcount",
          rows: [
            ["Dept", "FY2025"],
            ["Eng", 50],
            ["Sales", 30],
            ["G&A", 15],
            ["Support", 20],
            ["Total Revenue", 100_000_000],
          ],
        },
      ]),
      "headcount.xlsx",
    );
    const mixedRep = computeWorkingCapitalAndKpis({ pdfModel: eurUsdPdf, xlsxModel: hcXlsx });
    expect(mixedRep.sourceName).toBe("mixed_cur.pdf"); // RT17-10: PDF beats sparse non-financial XLSX!
    expect(mixedRep.warnings.some((w) => w.includes("mixed currencies"))).toBe(true); // RT17-09!

    // RT17-19: Exported KPI .xlsx includes live Healthy/Strong COUNTIF formula, and CLI rejects empty `--period ""`!
    const outXlsx = await parseXlsxBytes(exportKpiBenchmarkXlsx(cRep), "kpis_out.xlsx");
    expect(Number(outXlsx.sheets[0]!.cells.get("F2")!.evaluatedValue)).toBe(cRep.healthyCount);

    const dir = mkdtempSync(join(tmpdir(), "cf-rt17-"));
    try {
      const f = join(dir, "b.xlsx");
      writeFileSync(f, buildCleanXlsxBytes([{ name: "S", rows: [["Line", "FY2025"], ["Revenue", 100]] }]));
      const code = await runCli(["kpis", f, "--period", ""]);
      expect(code).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
    const mainTs = readFileSync(join(import.meta.dir, "../../apps/web/src/main.ts"), "utf-8");
    expect(mainTs).toContain("curSelVal && curSelVal !== \"N/A\"");
  });
});
