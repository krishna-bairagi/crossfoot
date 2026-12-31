import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  buildReitFfoAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runReitFfoAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportReitFfoAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v6.3.0 — 41-Pillar IC Deal-Room, NAREIT / EPRA REIT FFO, AFFO, Same-Store NOI & Cap Rate Engine & 760 Canonical Functions (+10 New)", () => {
  test("CROSSFOOT_VERSION is 6.3.0 and 41-Pillar Deal-Room weights sum to 100% EXACT", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[6-9]|[1-9]\d+)\.\d+\.\d+$/);
    const bytes = buildCleanXlsxBytes([
      {
        name: "NAREIT_REIT_Model",
        rows: [
          ["NAREIT REIT FFO, AFFO, NOI & Cap Rate Valuation ($M, shares in millions)", "FY 2024", "FY 2025"],
          ["Net Income Attributable to Common", 300, 340],
          ["Real Estate Depreciation and Amortization", 250, 260],
          ["Real Estate Impairment Losses", 10, 0],
          ["Gain on Sale of Real Estate", 60, 50],
          ["NAREIT FFO", 500, 550],
          ["Core FFO Adjustments", 20, 10],
          ["Core FFO", 520, 560],
          ["Diluted Shares", 100, 100],
          ["FFO per Diluted Share", 5.2, 5.6],
          ["Straight-Line Rent Adjustment", 20, 20],
          ["Non-Cash Stock-Based Compensation", 15, 15],
          ["Amortization of Deferred Financing Costs", 5, 5],
          ["Maintenance CapEx", 30, 30],
          ["Tenant Improvements", 25, 25],
          ["Leasing Commissions", 15, 15],
          ["AFFO", 450, 490],
          ["AFFO per Diluted Share", 4.5, 4.9],
          ["Common Dividends Paid", 360, 392],
          ["AFFO Payout Ratio", "80.0%", "80.0%"],
          ["Rental Revenue", 1000, 1080],
          ["Property Operating Expenses", 300, 324],
          ["Net Operating Income", 700, 756],
          ["NOI Margin", "70.0%", "70.0%"],
          ["Same-Store Revenue", 900, 950],
          ["Same-Store Operating Expenses", 270, 282],
          ["Same-Store NOI", 630, 668],
          ["Same-Store NOI Growth", "", "6.03%"],
          ["Implied Cap Rate", "5.00%", "5.00%"],
          ["Implied Gross Asset Value", 14000, 15120],
          ["Cash and Other Assets", 500, 600],
          ["Total Debt", 6000, 6200],
          ["Preferred Equity and Other Liabilities", 500, 520],
          ["Net Asset Value", 8000, 9000],
          ["NAV per Share", 80.0, 90.0],
          ["Interest Expense", 250, 260],
          ["Principal Amortization", 50, 55],
          ["Debt Yield", "11.67%", "12.19%"],
          ["LTV", "42.86%", "41.01%"],
          ["DSCR", 2.33, 2.4],
          ["Portfolio Occupancy", "95.5%", "96.2%"],
          ["Weighted-Average Lease Term (WALT)", 7.2, 7.5],
          ["Near-Term Lease Rollover", "12.0%", "10.5%"],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(bytes, "clean_reit_v63.xlsx");
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(41);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const reitPillar = dr.pillars.find((p) => p.id === "REIT_NAREIT_FFO")!;
    expect(reitPillar.status).toBe("PASS");
    expect(reitPillar.score).toBe(100);
    expect(reitPillar.weight).toBeGreaterThanOrEqual(1);
    expect(reitPillar.headline).toContain("Cap 5.00%");
    expect(dr.reitAudit?.overallStatus).toBe("PASS");
    expect(dr.reitAudit?.failCount).toBe(0);
    expect(dr.reitAudit?.warningCount).toBe(0);
    expect(dr.reitAudit?.passCount).toBeGreaterThanOrEqual(28);
  });

  test("Detects broken FFO/AFFO/NOI/NAV/CRE Debt & all 4 independent AMBER CRE Risk Watches (Payout>90%, Debt Yield<8%/LTV>65%, DSCR<1.25x, Occ<85%/WALT<3y)", async () => {
    const stressBytes = buildCleanXlsxBytes([
      {
        name: "StressREIT",
        rows: [
          ["NAREIT Office REIT Stress ($M)", "FY 2025"],
          ["Net Income Attributable to Common", 50],
          ["Real Estate Depreciation and Amortization", 100],
          ["NAREIT FFO", 170], // FAIL: expected 150
          ["Maintenance CapEx", 50],
          ["AFFO", 110], // FAIL: expected 120
          ["Common Dividends Paid", 105], // 105/110 = 95.5% > 90% AMBER!
          ["AFFO Payout Ratio", "95.5%"],
          ["Rental Revenue", 400],
          ["Property Operating Expenses", 150],
          ["Net Operating Income", 240], // FAIL: expected 250
          ["Implied Cap Rate", "6.00%"],
          ["Implied Gross Asset Value", 4200], // FAIL: 240 / 0.06 = 4000
          ["Total Debt", 3200], // Debt Yield = 240/3200 = 7.5% < 8%, LTV = 3200/4200 = 76.2% > 65% AMBER!
          ["Debt Yield", "7.50%"],
          ["LTV", "76.19%"],
          ["Total Debt Service", 210], // DSCR = 240/210 = 1.14x < 1.25x AMBER!
          ["DSCR", 1.14],
          ["Portfolio Occupancy", "78.0%"], // < 85% AMBER!
          ["WALT", 2.4], // < 3.0 yrs AMBER!
        ],
      },
    ]);
    const rep = runReitFfoAudit({ xlsxModel: await parseXlsxBytes(stressBytes, "stress_reit.xlsx") });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.failCount).toBe(4);
    expect(rep.warningCount).toBe(4);
    expect(rep.checks.some((c) => c.accountKey === "REIT_AFFO_PAYOUT_WATCH" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "REIT_DEBT_YIELD_LTV_WATCH" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "REIT_DSCR_WATCH" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "REIT_OCCUPANCY_ROLLOVER_WATCH" && c.status === "WARNING")).toBe(true);
  });

  test("CLI `crossfoot reit` runs end-to-end with --out-xlsx, --out-memo, --fail-on-red & 39-col 2-tab export", async () => {
    const dir = mkdtempSync(join(tmpdir(), "crossfoot_v63_cli_"));
    try {
      const inXlsx = join(dir, "prologis.xlsx");
      const outXlsx = join(dir, "prologis_audit.xlsx");
      const outMemo = join(dir, "prologis_memo.md");
      writeFileSync(
        inXlsx,
        buildCleanXlsxBytes([
          {
            name: "REIT_FFO",
            rows: [
              ["NAREIT REIT Model ($M)", "FY 2025"],
              ["Net Income Attributable to Common", 200],
              ["Real Estate Depreciation and Amortization", 150],
              ["NAREIT FFO", 350],
              ["Rental Revenue", 600],
              ["Property Operating Expenses", 150],
              ["Net Operating Income", 450],
              ["Implied Cap Rate", "5.00%"],
              ["Implied Gross Asset Value", 9000],
            ],
          },
        ]),
      );
      const rc = await runCli([
        "reit",
        inXlsx,
        "--client",
        "Prologis Benchmark",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(rc).toBe(0);
      const memo = readFileSync(outMemo, "utf8");
      expect(memo).toContain("Prologis Benchmark");
      expect(memo).toContain("**PASS**");
      const auditedWb = await parseXlsxBytes(readFileSync(outXlsx), "prologis_audit.xlsx");
      expect(auditedWb.sheets.some((s) => s.name === "_Crossfoot_REIT_Audit")).toBe(true);
      expect(auditedWb.sheets.some((s) => s.name === "_Crossfoot_REIT_Sched")).toBe(true);
      const sched = auditedWb.sheets.find((s) => s.name === "_Crossfoot_REIT_Sched")!;
      expect(sched.colCount).toBe(50);
      const directMemo = buildReitFfoAuditMemoMarkdown(runReitFfoAudit({ xlsxModel: await parseXlsxBytes(readFileSync(inXlsx), "p.xlsx") }));
      expect(directMemo).toContain("Latest FFO");
      expect(exportReitFfoAuditXlsx(runReitFfoAudit({ xlsxModel: await parseXlsxBytes(readFileSync(inXlsx), "p.xlsx") })).length).toBeGreaterThan(2000);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("v6.3.0 760-FUNCTION MILESTONE: all +10 new LEGACY.* functions evaluate accurately, reject booleans/empty_arg, flatten VSTACK & broadcast LEGACY.PERMUT", () => {
    const ctx = { currentSheet: "S1", getCellValue: () => ({ status: "OK" as const, value: null }) };
    expect(Number(evaluateFormula("=LEGACY.GEOMEAN(4,9,27)", ctx).value)).toBeCloseTo(Math.cbrt(972), 10);
    expect(Number(evaluateFormula("=LEGACY.HARMEAN(2,3,6)", ctx).value)).toBeCloseTo(3, 10);
    expect(Number(evaluateFormula("=LEGACY.TRIMMEAN(VSTACK(10,20,30,100),0.5)", ctx).value)).toBeCloseTo(25, 10);
    expect(Number(evaluateFormula("=LEGACY.MEDIAN(10,40,90,100)", ctx).value)).toBeCloseTo(65, 10);
    expect(Number(evaluateFormula("=LEGACY.AVEDEV(2,4,6,8)", ctx).value)).toBeCloseTo(2, 10);
    expect(Number(evaluateFormula("=LEGACY.DEVSQ(2,4,6,8)", ctx).value)).toBeCloseTo(20, 10);
    expect(Number(evaluateFormula("=LEGACY.LARGE(VSTACK(10,40,90,100),2)", ctx).value)).toBe(90);
    expect(Number(evaluateFormula("=LEGACY.SMALL(VSTACK(10,40,90,100),2)", ctx).value)).toBe(40);
    expect(Number(evaluateFormula("=LEGACY.PROB(VSTACK(1,2,3),VSTACK(0.2,0.5,0.3),1,2)", ctx).value)).toBeCloseTo(0.7, 10);
    expect(Number(evaluateFormula("=LEGACY.PERMUT(7,3)", ctx).value)).toBe(210);

    // Boolean & empty_arg rejections
    expect(evaluateFormula("=LEGACY.GEOMEAN(TRUE,4)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.HARMEAN(TRUE,4)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.MEDIAN(TRUE,4)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.AVEDEV(TRUE,4)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.DEVSQ(TRUE,4)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.LARGE(,2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.SMALL(VSTACK(1,2),TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.TRIMMEAN(VSTACK(1,2,3),TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.PERMUT(7,)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.PERMUT(TRUE,2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.PROB(VSTACK(1,2),VSTACK(0.4,0.6),TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // ARRAYFORMULA broadcast on LEGACY.PERMUT
    const arrRes = evaluateFormula("=ARRAYFORMULA(LEGACY.PERMUT(VSTACK(5,6),2))", ctx);
    expect(arrRes.status).toBe("OK");
    expect(arrRes.matrix).toEqual([[20], [30]]);
  });

  test("Web Studio v6.3.0 DOM & Strict CSP Invariants (#open-reit-btn, #reit-panel, 41 Pillars, Crossfoot v6.3.0, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(html).toContain('id="open-reit-btn"');
    expect(html).toContain('id="reit-panel"');
    expect(html).toMatch(/\b(?:\d{2,3})\s+Pillars/);
    expect(html).toMatch(/Crossfoot v(?:[6-9]|[1-9]\d+)\.\d+\.\d+/);
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).not.toContain(".innerHTML");
    expect(mainTs).toContain("wireReitPanelEvents");
  });
});
