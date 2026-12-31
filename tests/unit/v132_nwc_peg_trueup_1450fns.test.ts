/**
 * Crossfoot v13.2.0 — 1,450 CANONICAL FUNCTIONS! (100-Pillar IC Deal-Room [100×1%=100%])
 * Platform Super-Engine #10: Institutional Net Working Capital (NWC) Peg,
 * Cash Conversion Cycle (DSO / DIO / DPO), Debt-Like Items & Closing Purchase Price True-Up Engine
 * + 10 Brand-New ODF/Calc `*_ADD` Hypothesis Test, Linear Forecast, Prob, Determinant & Date Handlers!
 */

import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  renderNwcPegTrueUpMarkdown,
  runNwcPegTrueUpAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportNwcPegTrueUpAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

function buildCleanNwcWorkbook() {
  // Clean M&A Buy-Side QoE NWC Peg & Closing Purchase Price True-Up ($ in millions)
  // Historical 4Q Adjusted NWC: Q1=$38M, Q2=$40M, Q3=$42M, Q4=$40M -> Trailing Avg Peg = $40.00M (Swing = $4M = 10% < 35%)
  // Closing Operating CA (ex-Cash): AR=$50M + Inventory=$30M + Prepaid Expenses=$10M = $90M
  // Closing Operating CL (ex-Debt): AP=$32M + Accrued Expenses=$13M = $45M
  // Unadjusted NWC = $90M - $45M = $45M
  // QoE Normalization Adjustments: Obsolete Inventory Reserve (-$2M) + Out-of-Period Accrual (-$1M) = -$3M
  // Adjusted Closing NWC = $45M + (-$3M) = $42M
  // Target NWC Peg = $40M -> Closing NWC Adjustment = +$2M
  // Debt-Like Items: Accrued Income Taxes=$4M + Unfunded Pension=$6M -> Total Debt-Like Items = $10M
  // Closing Bridge: Headline EV=$400M + Closing Cash=$25M - Closing Debt=$100M - Debt-Like=$10M - Tx Expenses=$7M + NWC Adj=$2M = $310M
  // Efficiency (LTM Rev = $365M, LTM COGS = $219M):
  //   DSO = (50 / 365) * 365 = 50.0d
  //   DIO = (30 / 219) * 365 = 50.0d
  //   DPO = (32 / 219) * 365 = 53.3d
  //   CCC = 50.0 + 50.0 - 53.3 = 46.7d
  //   NWC % of Revenue = 42 / 365 = 11.51%
  return buildCleanXlsxBytes([
    {
      name: "NWC Peg & True-Up",
      rows: [
        ["Apex Precision Manufacturing — NWC Peg & Closing True-Up ($ in millions)", "", "", "", "", "", ""],
        ["Line Item", "Q1 2025", "Q2 2025", "Q3 2025", "Q4 2025", "Target Peg", "Closing"],
        ["Operating Current Assets", "", "", "", "", "", ""],
        ["Accounts Receivable", 46, 48, 51, 49, "", 50],
        ["Inventory", 28, 29, 31, 30, "", 30],
        ["Prepaid Expenses", 9, 10, 10, 10, "", 10],
        ["Total Operating Current Assets (ex-Cash)", 83, 87, 92, 89, "", 90],
        ["Operating Current Liabilities", "", "", "", "", "", ""],
        ["Accounts Payable", 30, 31, 33, 32, "", 32],
        ["Accrued Expenses", 12, 13, 14, 14, "", 13],
        ["Total Operating Current Liabilities (ex-Debt)", 42, 44, 47, 46, "", 45],
        ["Unadjusted Net Working Capital", 41, 43, 45, 43, "", 45],
        ["QoE Normalization Adjustments", "", "", "", "", "", ""],
        ["Obsolete Inventory Reserve", -2, -2, -2, -2, "", -2],
        ["Out-of-Period Accrual Normalization", -1, -1, -1, -1, "", -1],
        ["Total Normalization Adjustments", -3, -3, -3, -3, "", -3],
        ["Adjusted Net Working Capital", 38, 40, 42, 40, 40, 42],
        ["Closing NWC Adjustment", "", "", "", "", "", 2],
        ["Debt-Like Items", "", "", "", "", "", ""],
        ["Accrued Income Taxes", "", "", "", "", "", 4],
        ["Unfunded Pension Obligation", "", "", "", "", "", 6],
        ["Total Debt-Like Items", "", "", "", "", "", 10],
        ["Purchase Price Bridge", "", "", "", "", "", ""],
        ["Headline Enterprise Value", "", "", "", "", "", 400],
        ["Closing Cash", "", "", "", "", "", 25],
        ["Closing Debt", "", "", "", "", "", 100],
        ["Seller Transaction Expenses", "", "", "", "", "", 7],
        ["Adjusted Closing Equity Purchase Price", "", "", "", "", "", 310],
        ["LTM Revenue", "", "", "", "", "", 365],
        ["LTM COGS", "", "", "", "", "", 219],
        ["DSO (Days Sales Outstanding)", 46, 48, 51, 49, "", 50.0],
        ["DIO (Days Inventory Outstanding)", "", "", "", "", "", 50.0],
        ["DPO (Days Payables Outstanding)", 50, 51, 52, 52, "", 53.3],
        ["Cash Conversion Cycle (CCC)", "", "", "", "", "", 46.7],
        ["Adjusted NWC % of Revenue", "", "", "", "", "", "11.51%"],
      ],
    },
  ]);
}

function buildBrokenNwcWorkbook() {
  // Catches Cash in Operating CA, ST Debt in Operating CL, NWC footing break, Peg break, High Seasonality Watch,
  // Closing True-Up break, Debt-Like footing break, EV-to-Equity break, DSO/CCC breaks & AP stretching window-dressing watch!
  return buildCleanXlsxBytes([
    {
      name: "NWC Stress",
      rows: [
        ["Broken Seller NWC Closing Statement ($ in millions)", "", "", "", "", "", ""],
        ["Line Item", "Q1 2025", "Q2 2025", "Q3 2025", "Q4 2025", "Target Peg", "Closing"],
        ["Operating Current Assets", "", "", "", "", "", ""],
        ["Cash and Cash Equivalents", "", "", "", "", "", 15], // RED: Cash inside NWC Assets!
        ["Accounts Receivable", "", "", "", "", "", 60],
        ["Inventory", "", "", "", "", "", 20],
        ["Total Operating Current Assets", "", "", "", "", "", 95], // RED: includes $15M Cash!
        ["Operating Current Liabilities", "", "", "", "", "", ""],
        ["Short-Term Debt", "", "", "", "", "", 10], // RED: ST Debt inside NWC Liabilities!
        ["Accounts Payable", "", "", "", "", "", 50],
        ["Total Operating Current Liabilities", "", "", "", "", "", 60],
        ["Adjusted Net Working Capital", 10, 50, 20, 40, 25, 20], // Avg=30 != Peg 25; Swing=40/25=160% Watch; Shortfall 20% Watch!
        ["Closing NWC Adjustment", "", "", "", "", "", 5], // RED: 20 - 25 = -5, NOT +5!
        ["Debt-Like Items", "", "", "", "", "", ""],
        ["Accrued Income Taxes", "", "", "", "", "", 12],
        ["Unfunded Pension", "", "", "", "", "", 8],
        ["Total Debt-Like Items", "", "", "", "", "", 15], // RED: 12+8=20 != 15!
        ["Purchase Price Bridge", "", "", "", "", "", ""],
        ["Headline Enterprise Value", "", "", "", "", "", 100],
        ["Closing Cash", "", "", "", "", "", 10],
        ["Closing Debt", "", "", "", "", "", 30],
        ["Adjusted Closing Equity Purchase Price", "", "", "", "", "", 90], // RED!
        ["LTM Revenue", "", "", "", "", "", 365],
        ["LTM COGS", "", "", "", "", "", 219],
        ["DSO (Days Sales Outstanding)", 40, 42, 41, 43, "", 60.0], // Watch: +18.5d spike!
        ["DPO (Days Payables Outstanding)", 45, 46, 47, 46, "", 83.3], // Watch: +37.3d AP stretching!
      ],
    },
  ]);
}

describe("Crossfoot v13.2.0 — 1,450 CANONICAL FUNCTIONS & Institutional NWC Peg / CCC / Closing True-Up Engine", () => {
  test("clean M&A NWC Peg schedule ties CFDF footing, QoE normalization, trailing peg, closing true-up, EV bridge, CCC & 2-tab live .xlsx", async () => {
    const wb = await parseXlsxBytes(buildCleanNwcWorkbook(), "apex_nwc_peg.xlsx");
    const rep = runNwcPegTrueUpAudit({ xlsxModel: wb });
    expect(rep.version).toMatch(/^(?:1[3-9]|[2-9]\d)\./);
    expect(CROSSFOOT_VERSION).toMatch(/^(?:1[3-9]|[2-9]\d)\./);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(12);
    expect(rep.metrics.nwcScore).toBe(100);
    expect(rep.metrics.nwcGrade).toBe("A+");
    expect(rep.metrics.targetNwcPeg).toBeCloseTo(40e6, 0);
    expect(rep.metrics.closingNwc).toBeCloseTo(42e6, 0);
    expect(rep.metrics.closingNwcAdjustment).toBeCloseTo(2e6, 0);
    expect(rep.metrics.impliedClosingEquityPrice).toBeCloseTo(310e6, 0);
    expect(rep.metrics.computedCccDays).toBeCloseTo(46.6667, 1);

    const md = renderNwcPegTrueUpMarkdown(rep, { clientName: "Apex Precision Manufacturing" });
    expect(md).toContain("Apex Precision Manufacturing");
    expect(md).toContain("100/100 (Grade A+)");
    expect(md).toContain("Historical Trailing NWC Peg Series");
    expect(md).toContain("Debt-Like Items Schedule");

    const xlsxOut = exportNwcPegTrueUpAuditXlsx(rep, { clientName: "Apex Precision Manufacturing" });
    const parsedOut = await parseXlsxBytes(xlsxOut, "nwc_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_NWC_Audit", "_Crossfoot_NWC_Schedule"]);
    const auditSheet = parsedOut.sheets[0]!;
    const formulas = [...auditSheet.cells.values()].map((c) => c.formula || "").join(" ");
    expect(formulas).toContain("=COUNTA(");
    expect(formulas).toContain("=COUNTIF(");
    const schedSheet = parsedOut.sheets[1]!;
    const schedFormulas = [...schedSheet.cells.values()].map((c) => c.formula || "").join(" ");
    expect(schedFormulas).toContain("=AVERAGE(");
    expect(schedFormulas).toContain("=SUM(");
  });

  test("broken seller NWC closing statement catches Cash/Debt contamination, Peg break, True-Up break, Debt-Like break, Seasonality & AP Stretching watches", async () => {
    const wb = await parseXlsxBytes(buildBrokenNwcWorkbook(), "broken_nwc.xlsx");
    const rep = runNwcPegTrueUpAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.failCount).toBeGreaterThanOrEqual(6);
    expect(rep.warningCount).toBeGreaterThanOrEqual(4);
    expect(rep.checks.some((c) => c.status === "FAIL" && /Cash Included Inside Working Capital/i.test(c.title))).toBe(true);
    expect(rep.checks.some((c) => c.status === "FAIL" && /Short-Term Debt.*Included Inside/i.test(c.title))).toBe(true);
    expect(rep.checks.some((c) => c.status === "FAIL" && /Trailing 4-Period Average NWC Peg/i.test(c.title))).toBe(true);
    expect(rep.checks.some((c) => c.status === "FAIL" && /Closing NWC Purchase Price Adjustment/i.test(c.title))).toBe(true);
    expect(rep.checks.some((c) => c.status === "FAIL" && /Debt-Like Items Schedule Footing/i.test(c.title))).toBe(true);
    expect(rep.checks.some((c) => c.status === "WARNING" && /AP Stretching Watch/i.test(c.title))).toBe(true);
    expect(rep.checks.some((c) => c.status === "WARNING" && /AR Channel-Stuffing/i.test(c.title))).toBe(true);
    expect(rep.checks.some((c) => c.status === "WARNING" && /Seasonality Swing/i.test(c.title))).toBe(true);
  });

  test("1,450 CANONICAL FUNCTIONS — all 10 new v13.2.0 *_ADD handlers + ARRAYFORMULA + strict guards + 1,450/1,450 unique oracle rows", () => {
    const colLetters = (c: number) => String.fromCharCode(64 + c);
    const vals: Record<string, number> = {
      A1: 1200, A2: 850, A3: 950, A4: 400,
      B1: 100, B2: 120, B3: 140, B4: 160,
      C1: 1, C2: 2, C3: 3, C4: 4,
      D1: 0.1, D2: 0.2, D3: 0.3, D4: 0.4,
      E1: 2, E2: 3, E3: 1, E4: 4,
      M1: 850, N1: 3, M2: 950, N2: 1,
    };
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: (_s: string, col: number, row: number) => {
        const key = `${colLetters(col)}${row}`;
        return { status: "OK" as const, value: vals[key] !== undefined ? vals[key]! : null };
      },
    };

    expect(Math.abs(Number(evaluateFormula("=Z.TEST_ADD(A1:A4,750,200)", ctx).value) - 0.15865525393145707)).toBeLessThan(1e-10);
    expect(Math.abs(Number(evaluateFormula("=T.TEST_ADD(A1:A4,B1:B4,2,3)", ctx).value) - Number(evaluateFormula("=T.TEST(A1:A4,B1:B4,2,3)", ctx).value))).toBeLessThan(1e-12);
    expect(Math.abs(Number(evaluateFormula("=F.TEST_ADD(A1:A4,B1:B4)", ctx).value) - Number(evaluateFormula("=F.TEST(A1:A4,B1:B4)", ctx).value))).toBeLessThan(1e-12);
    expect(Math.abs(Number(evaluateFormula("=CHISQ.TEST_ADD(E1:E4,C1:C4)", ctx).value) - Number(evaluateFormula("=CHISQ.TEST(E1:E4,C1:C4)", ctx).value))).toBeLessThan(1e-12);
    expect(Number(evaluateFormula("=FORECAST.LINEAR_ADD(7,B1:B4,C1:C4)", ctx).value)).toBeCloseTo(220, 10);
    expect(Number(evaluateFormula("=PROB_ADD(C1:C4,D1:D4,2,3)", ctx).value)).toBeCloseTo(0.5, 10);
    expect(Number(evaluateFormula("=ERROR.TYPE_ADD(SQRT(-1))", ctx).value)).toBe(6);
    expect(Number(evaluateFormula("=MDETERM_ADD(M1:N2)", ctx).value)).toBe(-2000);
    expect(Number(evaluateFormula('=DATEDIF_ADD(DATE(2023,5,10),DATE(2026,11,25),"M")', ctx).value)).toBe(42);
    expect(Number(evaluateFormula("=WEEKDAY_ADD(DATE(2026,10,15),2)", ctx).value)).toBe(4);

    // Strict empty_arg & boolean rejection on *_ADD
    expect(evaluateFormula("=Z.TEST_ADD(A1:A4,750,)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=T.TEST_ADD(A1:A4,B1:B4,TRUE,3)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=F.TEST_ADD(A1:A4,)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=CHISQ.TEST_ADD(E1:E4,)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=FORECAST.LINEAR_ADD(TRUE,B1:B4,C1:C4)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=PROB_ADD(C1:C4,D1:D4,2,)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=ERROR.TYPE_ADD()", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=MDETERM_ADD()", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula('=DATEDIF_ADD(DATE(2023,5,10),,"M")', ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=WEEKDAY_ADD(TRUE,2)", ctx).errorCode).toBe("#VALUE!");

    // ARRAYFORMULA broadcast on scalar *_ADD functions
    const arrWd = evaluateFormula("=ARRAYFORMULA(WEEKDAY_ADD(VSTACK(DATE(2026,10,15),DATE(2026,10,16)),2))", ctx);
    expect(arrWd.status).toBe("OK");
    expect(arrWd.matrix).toEqual([[4], [5]]);

    // Verify 1,450/1,450 strictly unique oracle rows in tests/oracle/libreoffice_xlsx_oracle.test.ts
    const oracleSrc = readFileSync(join(import.meta.dir, "../oracle/libreoffice_xlsx_oracle.test.ts"), "utf8");
    const formulas = [...oracleSrc.matchAll(/\{\s*formula:\s*(?:"([^"]+)"|'([^']+)')\s*\}/g)].map((m) => (m[1] ?? m[2])!);
    expect(formulas.length).toBeGreaterThanOrEqual(1450);
    expect(new Set(formulas).size).toBe(formulas.length);
  });

  test("CLI `crossfoot nwc` end-to-end + Web Studio v13.2.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v132-nwc-"));
    try {
      const cleanPath = join(dir, "clean_nwc.xlsx");
      const brokenPath = join(dir, "broken_nwc.xlsx");
      const outXlsx = join(dir, "out_nwc.xlsx");
      const outMemo = join(dir, "out_nwc.md");
      writeFileSync(cleanPath, buildCleanNwcWorkbook());
      writeFileSync(brokenPath, buildBrokenNwcWorkbook());

      const codeOk = await runCli(["nwc", cleanPath, "--out-xlsx", outXlsx, "--out-memo", outMemo, "--fail-on-red"]);
      expect(codeOk).toBe(0);
      expect(readFileSync(outMemo, "utf8")).toContain("Crossfoot Institutional Net Working Capital (NWC) Peg");

      const codeFail = await runCli(["nwc", brokenPath, "--fail-on-red"]);
      expect(codeFail).toBe(2);

      // Collar test: +/- $5M collar makes +$2M adjustment = $0 -> Stated $2M fails!
      const codeCollar = await runCli(["nwc", cleanPath, "--collar", "$5M", "--fail-on-red"]);
      expect(codeCollar).toBe(2);

      const html = readFileSync(join(import.meta.dir, "../../apps/web/public/index.html"), "utf8");
      expect(html).toMatch(/Crossfoot v(?:1[3-9]|[2-9]\d)\./);
      expect(html).toContain('id="open-nwc-btn"');
      expect(html).toContain('id="nwc-panel"');
      expect(html).not.toMatch(/style=/i);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
