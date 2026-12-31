import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  renderEndowmentSpendingMarkdown,
  runEndowmentSpendingAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportEndowmentSpendingAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot HISTORIC v15.7.0 — Enterprise Super-Engine #35 (SWF & Endowment Spending Policy) + 1,700 Canonical Functions", () => {
  const buildCleanSwfWorkbook = () =>
    buildCleanXlsxBytes([
      {
        name: "Endowment_Policy",
        rows: [
          ["Meridian University Endowment — FY2026 Spending Policy & Illiquidity Model ($ in millions)", "", ""],
          ["Metric", "FY2025", "FY2026"],
          ["Beginning Endowment NAV", 38_000, 40_000],
          ["Net Investment Return", 3_800, 4_200],
          ["New Gifts & Contributions", 300, 400],
          ["Annual Spending Distribution", 1_900, 1_900],
          ["Ending Endowment NAV", { formula: "=B3+B4+B5-B6", value: 40_200 }, { formula: "=C3+C4+C5-C6", value: 42_700 }],
          ["Trailing 12Q Average NAV", 37_500, 39_500],
          ["Effective Spending Rate (%)", { formula: "=B6/B3*100", value: 5.0 }, { formula: "=C6/C3*100", value: 4.75 }],
          ["University Operating Budget", 5_400, 5_600],
          ["Operating Budget Dependence (%)", { formula: "=B6/B10*100", value: 35.19 }, { formula: "=C6/C10*100", value: 33.93 }],
          ["Prior-Year Spending", 1_800, 1_845],
          ["Yale / Tobin Smoothing Weight (%)", 70, 70],
          ["Policy Target Spending Rate (%)", 4.85, 4.85],
          ["Spending Rate Floor (%)", 4.0, 4.0],
          ["Spending Rate Ceiling (%)", 5.5, 5.5],
          ["Nominal Investment Return (%)", 10.0, 10.5],
          ["CPI Inflation (%)", 2.5, 2.5],
          ["Admin & Management Fee (%)", 0.5, 0.5],
          ["Required Nominal Return Hurdle (%)", { formula: "=B9+B18+B19", value: 8.0 }, { formula: "=C9+C18+C19", value: 7.75 }],
          ["Real Investment Return (%)", { formula: "=B17-B18", value: 7.5 }, { formula: "=C17-C18", value: 8.0 }],
          ["Net Real Corpus Growth (%)", { formula: "=B21-B9", value: 2.5 }, { formula: "=C21-C9", value: 3.25 }],
          ["Liquid Assets", 22_000, 23_485],
          ["Illiquid Private Assets", 18_200, 19_215],
          ["Illiquid Allocation (%)", { formula: "=B24/B7*100", value: 45.27 }, { formula: "=C24/C7*100", value: 45.0 }],
          ["Unfunded Private Commitments", 7_500, 8_200],
          ["Unfunded-to-Liquid Ratio (%)", { formula: "=B26/B23*100", value: 34.09 }, { formula: "=C26/C23*100", value: 34.92 }],
          ["Annual Capital Calls", 2_400, 2_500],
          ["Annual Private Distributions", 2_800, 2_900],
          ["Net Private Markets Cash Flow", { formula: "=B29-B28", value: 400 }, { formula: "=C29-C28", value: 400 }],
          ["Liquid Buffer Coverage (x)", { formula: "=B23/(B6+B28)", value: 5.12 }, { formula: "=C23/(C6+C28)", value: 5.34 }],
        ],
      },
      {
        name: "Asset_Allocation",
        rows: [
          ["Endowment Asset Class & Liquidity Tier Book ($ in millions)", "", "", "", "", ""],
          ["Asset Class", "Liquidity Tier", "Market Value", "Target Weight (%)", "Actual Weight (%)", "Unfunded Commitments"],
          ["Public Equities", "Liquid", 14_945, 35.0, 35.0, 0],
          ["Fixed Income & Cash", "Liquid", 8_540, 20.0, 20.0, 0],
          ["Private Equity & Venture", "Illiquid", 11_529, 27.0, 27.0, 5_100],
          ["Real Assets & Infrastructure", "Illiquid", 4_270, 10.0, 10.0, 1_900],
          ["Absolute Return & Private Credit", "Illiquid", 3_416, 8.0, 8.0, 1_200],
          [
            "Total Portfolio",
            "—",
            { formula: "=SUM(C3:C7)", value: 42_700 },
            { formula: "=SUM(D3:D7)", value: 100.0 },
            { formula: "=SUM(E3:E7)", value: 100.0 },
            { formula: "=SUM(F3:F7)", value: 8_200 },
          ],
        ],
      },
    ]);

  test("1. Clean Institutional SWF & Endowment model scores 100/100 (A+) PASS with 2-tab live-formula .xlsx export", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const bytes = buildCleanSwfWorkbook();
    const wb = await parseXlsxBytes(bytes, "meridian_endowment_fy26.xlsx");
    const rep = runEndowmentSpendingAudit({ xlsxModel: wb });

    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.metrics.swfScore).toBe(100);
    expect(rep.metrics.swfGrade).toBe("A+");
    expect(rep.metrics.beginningNav).toBeCloseTo(40_000_000_000, -4);
    expect(rep.metrics.endingNav).toBeCloseTo(42_700_000_000, -4);
    expect(rep.metrics.effectiveSpendingRatePct).toBeCloseTo(4.75, 2);
    expect(rep.metrics.netRealCorpusGrowthPct).toBeCloseTo(3.25, 2);
    expect(rep.metrics.illiquidAllocationPct).toBeCloseTo(45.0, 2);
    expect(rep.metrics.liquidCoverageX).toBeCloseTo(5.34, 2);
    expect(rep.assetClasses.length).toBe(5);
    expect(rep.checks.length).toBeGreaterThanOrEqual(20);

    const outBytes = exportEndowmentSpendingAuditXlsx(rep, {
      clientName: "Meridian University Endowment",
      engagementPeriod: "FY2026",
      preparedBy: "JD",
      reviewer: "CIO",
    });
    const outWb = await parseXlsxBytes(outBytes, "swf_out.xlsx");
    expect(outWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_SWF_Endowment_Audit", "_Crossfoot_SWF_Asset_Book"]);
    const s1 = outWb.sheets[0]!;
    expect(s1.cells.get("B10")?.evaluatedValue).toBe(rep.checks.length);
    expect(s1.cells.get("B11")?.evaluatedValue).toBe(rep.passCount);
    expect(s1.cells.get("B13")?.evaluatedValue).toBe(0);
    expect(s1.cells.get("B14")?.evaluatedValue).toBe("PASS");
    const s2 = outWb.sheets[1]!;
    expect(s2.cells.get("C7")?.formula).toBe("=SUM(C2:C6)");
    expect(Number(s2.cells.get("C7")?.evaluatedValue)).toBeCloseTo(42_700_000_000, -4);

    const md = renderEndowmentSpendingMarkdown(rep, { clientName: "Meridian University Endowment" });
    expect(md).toContain(`Crossfoot v${CROSSFOOT_VERSION}`);
    expect(md).toContain("100/100 (A+)");
    expect(md).toContain("Public Equities");
  });

  test("2. Detects NAV roll-forward mismatch, overspending (>7.5% ceiling), negative real corpus erosion, illiquidity breach & unfunded overhang", async () => {
    const brokenBytes = buildCleanXlsxBytes([
      {
        name: "SWF_Stress",
        rows: [
          ["Stressed Sovereign Wealth Fund — FY2026 ($ in millions)", "FY2026"],
          ["Beginning Endowment NAV", 10_000],
          ["Net Investment Return", 200],
          ["New Gifts & Contributions", 0],
          ["Annual Spending Distribution", 850],
          ["Ending Endowment NAV", 9_900], // Expected 9,350 -> +550M MISMATCH!
          ["Effective Spending Rate (%)", 8.5], // > 7.5% hard ceiling FAIL!
          ["Spending Rate Floor (%)", 4.0],
          ["Spending Rate Ceiling (%)", 5.5],
          ["Nominal Investment Return (%)", 2.0],
          ["CPI Inflation (%)", 3.5],
          ["Real Investment Return (%)", -1.5],
          ["Net Real Corpus Growth (%)", -10.0], // < -2.5% real corpus erosion FAIL!
          ["Liquid Assets", 2_000],
          ["Illiquid Private Assets", 7_900],
          ["Illiquid Allocation (%)", 79.8], // > 75% FAIL!
          ["Unfunded Private Commitments", 2_200],
          ["Unfunded-to-Liquid Ratio (%)", 110.0], // > 85% FAIL!
          ["Annual Capital Calls", 900],
          ["Liquid Buffer Coverage (x)", 1.14], // < 1.5x FAIL!
        ],
      },
    ]);
    const wb = await parseXlsxBytes(brokenBytes, "stressed_swf.xlsx");
    const rep = runEndowmentSpendingAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    const failedIds = new Set(rep.checks.filter((c) => c.status === "FAIL").map((c) => c.id));
    expect(failedIds.has("SWF-NAV-ROLLFORWARD")).toBe(true);
    expect(failedIds.has("SWF-SPEND-RATE-GATE")).toBe(true);
    expect(failedIds.has("SWF-COLLAR-COMPLIANCE")).toBe(true);
    expect(failedIds.has("SWF-INTERGEN-EQUITY-GATE")).toBe(true);
    expect(failedIds.has("SWF-ILLIQ-BUDGET-GATE")).toBe(true);
    expect(failedIds.has("SWF-UNFUNDED-LIQ-GATE")).toBe(true);
    expect(failedIds.has("SWF-LIQ-COV-GATE")).toBe(true);
    expect(rep.metrics.swfScore).toBeLessThanOrEqual(45);
  });

  test("3. Rejects unrelated non-SWF corporate operating workbook as INCOMPLETE (zero false positives)", async () => {
    const corpBytes = buildCleanXlsxBytes([
      {
        name: "Income_Statement",
        rows: [
          ["Acme Manufacturing Inc. ($ in millions)", "FY2026"],
          ["Revenue", 1_500],
          ["Cost of Goods Sold", 900],
          ["Gross Profit", 600],
          ["SG&A Expenses", 250],
          ["Operating Income", 350],
          ["Net Income", 240],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(corpBytes, "acme_mfg.xlsx");
    const rep = runEndowmentSpendingAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("INCOMPLETE");
    expect(rep.checks.length).toBe(0);
  });

  test("4. CLI `crossfoot swf` runs end-to-end with --out-xlsx, --out-memo, --json, and --fail-on-red", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-swf-cli-"));
    try {
      const inPath = join(dir, "endowment.xlsx");
      const outXlsx = join(dir, "swf_audit.xlsx");
      const outMemo = join(dir, "swf_memo.md");
      writeFileSync(inPath, buildCleanSwfWorkbook());

      const rc = await runCli([
        "swf",
        inPath,
        "--max-spending-rate-pct",
        "5.5%",
        "--max-illiquid-pct",
        "55%",
        "--max-unfunded-to-liquid-pct",
        "50%",
        "--min-liquid-coverage-x",
        "3.0x",
        "--client",
        "Meridian Endowment",
        "--period",
        "FY2026",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--json",
        "--fail-on-red",
      ]);
      expect(rc).toBe(0);
      const parsedOut = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "swf_audit.xlsx");
      expect(parsedOut.sheets[0]?.cells.get("B14")?.evaluatedValue).toBe("PASS");
      expect(readFileSync(outMemo, "utf-8")).toContain("Meridian Endowment");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. HISTORIC 1,700 Canonical Functions: All +10 v15.7.0 *_ADD handlers + strict 3D/empty/ARRAYFORMULA edge cases", () => {
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: (sh: string, col: number, row: number) => {
        if (sh === "Sheet1" && col === 1 && row === 1) return { status: "OK" as const, value: 100 };
        if (sh === "Sheet1" && col === 1 && row === 2) return { status: "OK" as const, value: 200 };
        if (sh === "Sheet1" && col === 2 && row === 1) return { status: "OK" as const, value: 1 };
        if (sh === "Sheet1" && col === 2 && row === 2) return { status: "OK" as const, value: 3 };
        if (sh === "Sheet1" && col === 3 && row === 1) return { status: "OK" as const, value: 46204 };
        if (sh === "Sheet1" && col === 4 && row === 1) return { status: "OK" as const, value: "cio@yale.edu" };
        if (sh === "Sheet1" && col === 4 && row === 2) return { status: "OK" as const, value: "bad" };
        return { status: "OK" as const, value: null };
      },
      isDateCell: (sh: string, col: number, row: number) => sh === "Sheet1" && col === 3 && row === 1,
    };

    expect(evaluateFormula("=GTE_ADD(1700,1690)", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=GTE_ADD(1690,1700)", ctx)).toEqual({ status: "OK", value: false });
    expect(evaluateFormula("=LT_ADD(1690,1700)", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=LTE_ADD(1700,1700)", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=AVERAGE.WEIGHTED_ADD(A1:A2,B1:B2)", ctx)).toEqual({ status: "OK", value: 175 });
    expect(evaluateFormula("=ISBETWEEN_ADD(4.75,4,5.5)", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=ISBETWEEN_ADD(4,4,5.5,FALSE,TRUE)", ctx)).toEqual({ status: "OK", value: false });
    expect(evaluateFormula('=ISDATE_ADD("2026-06-30")', ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=ISDATE_ADD(C1:C1)", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=ISDATE_ADD(EPOCHTODATE_ADD(1782864000))", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula('=ISEMAIL_ADD("cio@yale.edu")', ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula('=ISEMAIL_ADD("not-an-email")', ctx)).toEqual({ status: "OK", value: false });
    expect(evaluateFormula('=ISURL_ADD("https://endowment.yale.edu")', ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula('=ISURL_ADD("not a url")', ctx)).toEqual({ status: "OK", value: false });
    expect(evaluateFormula("=PERCENTOF_ADD(A1,A1:A2)", ctx)).toEqual({ status: "OK", value: 1 / 3 });
    expect(evaluateFormula("=EPOCHTODATE_ADD(1782864000)", ctx)).toEqual({ status: "OK", value: 46204 });
    expect(evaluateFormula("=EPOCHTODATE_ADD(1782864000000,2)", ctx)).toEqual({ status: "OK", value: 46204 });

    // Strict _ADD guards: 3D refs, empty_arg, multi-cell scalar rejection, ARRAYFORMULA broadcast
    expect(evaluateFormula("=GTE_ADD(Sheet1:Sheet2!A1,10)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=AVERAGE.WEIGHTED_ADD(Sheet1:Sheet2!A1:A2,B1:B2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=PERCENTOF_ADD(Sheet1:Sheet2!A1,A1:A2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=ISBETWEEN_ADD(,1,5)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=ISDATE_ADD(A1:A2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=ISEMAIL_ADD(A1:A2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=ISURL_ADD(A1:A2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=EPOCHTODATE_ADD(A1:A2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    const arrGte = evaluateFormula("=ARRAYFORMULA(GTE_ADD(A1:A2,150))", ctx);
    expect(arrGte.status).toBe("OK");
    expect(arrGte.matrix).toEqual([[false], [true]]);
    const arrEmail = evaluateFormula("=ARRAYFORMULA(ISEMAIL_ADD(D1:D2))", ctx);
    expect(arrEmail.status).toBe("OK");
    expect(arrEmail.matrix).toEqual([[true], [false]]);
  });
});
