import { describe, expect, test } from "bun:test";
import {
  buildFairValueAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runFairValueAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportFairValueAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot Round 40 Red-Team Regression Suite (RT40-01 .. RT40-18)", () => {
  test("RT40-01: Path A verifies intermediate category subtotals (Subtotal Debt Securities / Total Investments) without double-counting into Total Financial Assets & handles Net Assets", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "FV_Subtotals",
          rows: [
            ["ASC 820 Fair Value Measurement Hierarchy (USD in millions)", "", "", "", ""],
            ["Instrument", "Level 1", "Level 2", "Level 3", "Total Fair Value"],
            ["Financial Assets", "", "", "", ""],
            ["U.S. Treasuries", 100, 0, 0, 100],
            ["Corporate Bonds", 0, 200, 0, 200],
            ["Subtotal Debt Securities", 100, 200, 0, 300], // Category subtotal — MUST NOT double-count into Total Financial Assets!
            ["Private Credit", 0, 0, 50, 50],
            ["Total Financial Assets at Fair Value", 100, 200, 50, 350],
            ["Net Assets at Fair Value", 100, 200, 50, 350],
          ],
        },
      ]),
      "rt40_01.xlsx",
    );
    const rep = runFairValueAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.checks.some((c) => c.title.includes("Fair Value Category Subtotal: Subtotal Debt Securities") && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.title.includes("Fair Value Column Roll-Up: Total Financial Assets") && c.status === "PASS")).toBe(true);
    const netRow = rep.hierarchyRows.find((r) => r.label === "Net Assets at Fair Value");
    expect(netRow?.isTotalRow).toBe(true);
    expect(netRow?.section).toBe("GENERAL");
  });

  test("RT40-02: Path B handles combined SEC 10-K net lines (Purchases/Sales/Issuances/Settlements net & Transfers in/out net) without sign-flipping or dropping", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "L3_Net_Lines",
          rows: [
            ["ASC 820 Level 3 Rollforward (USD in millions)", "FY 2024", "FY 2025"],
            ["Beginning Level 3 Balance", 100, 165],
            ["Total Realized and Unrealized Gains in Earnings", 10, 5],
            ["Purchases, sales, issuances and settlements, net", 40, -10],
            ["Issuances and settlements, net", 10, 5],
            ["Transfers in and/or out of Level 3, net", 5, -5],
            ["Ending Level 3 Balance", 165, 160],
          ],
        },
      ]),
      "rt40_02.xlsx",
    );
    const rep = runFairValueAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.checks.some((c) => c.title.includes("ASC 820 Level 3 Rollforward Proof (FY 2024)") && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.title.includes("ASC 820 Level 3 Rollforward Proof (FY 2025)") && c.status === "PASS")).toBe(true);
  });

  test("RT40-03 & RT40-09: Stacked Level 3 Assets + Level 3 Liabilities rollforwards stay isolated & credit-negative Liabilities preserve signs", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "L3_Stacked_A_L",
          rows: [
            ["ASC 820 Level 3 Rollforwards (USD in millions)", "FY 2025"],
            ["Level 3 Assets", ""],
            ["Beginning Level 3 Balance", 100],
            ["Purchases", 20],
            ["Ending Level 3 Balance", 120],
            ["Level 3 Liabilities", ""],
            ["Beginning Level 3 Balance", -100],
            ["Issuances", -20], // Credit-negative liability increases from -100 to -120!
            ["Settlements", 5], // Reduces liability to -115!
            ["Ending Level 3 Balance", -115],
          ],
        },
      ]),
      "rt40_03_09.xlsx",
    );
    const rep = runFairValueAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.level3Schedule.length).toBe(2);
    expect(rep.checks.some((c) => c.title.includes("[Assets]") && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.title.includes("[Liabilities]") && c.status === "PASS")).toBe(true);
  });

  test("RT40-04, RT40-10, RT40-11 & RT40-15: Path C unit-faithful formatting (whole %, >250% Excel %, bps, $), explicit Unobservable Input column, non-FV error guard & multi-table scan", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "DCF_Sensitivity",
          rows: [
            ["Unit Economics Summary", "Min", "Max", "Average"],
            ["Widgets Sold", { formula: "=1/0" }, 100, 50], // Non-FV sheet error MUST NOT trigger FV_EVAL_ERROR!
          ],
        },
        {
          name: "Fair_Value_Portfolio",
          rows: [
            ["Fair Value Portfolio Summary", "Low Risk", "High Yield", "Average Yield"], // MUST NOT false-match Min/Max!
            ["Corporate Bonds", 250, 150, 200],
            ["", "", "", ""],
            ["Instrument", "Valuation Technique", "Unobservable Input", "Min", "Max", "Weighted Average"],
            ["Private Credit", "DCF", "Terminal Growth Rate (%)", -2, 3, 0.5], // Whole % uniformly!
            ["", "DCF", "Discount Rate (%)", 9.5, 14.5, 11.8], // Whole % -> exported as 0.095 with styleIdx 4!
            ["Venture Equity", "Option Pricing", "Expected Volatility", { value: 3.0, styleIdx: 4 }, { value: 4.0, styleIdx: 4 }, { value: 3.5, styleIdx: 4 }], // 300%..400%!
            ["Structured Credit", "Yield", "Credit Spread (bps)", 350, 650, 480],
            ["Private Equity", "Market", "Share Price ($)", 10.5, 14.5, 12.5],
          ],
        },
      ]),
      "rt40_04_10_11.xlsx",
    );
    const rep = runFairValueAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.checks.some((c) => c.kind === "FV_EVAL_ERROR")).toBe(false);
    expect(rep.inputBounds.length).toBe(5);

    const tg = rep.checks.find((c) => c.title.includes("Terminal Growth Rate"))!;
    expect(tg.formattedExpected).toBe("[-2.00%, 3.00%]");
    expect(tg.formattedActual).toBe("0.50%");

    const vol = rep.checks.find((c) => c.title.includes("Expected Volatility"))!;
    expect(vol.formattedExpected).toBe("[300.00%, 400.00%]");
    expect(vol.formattedActual).toBe("350.00%");

    const spr = rep.checks.find((c) => c.title.includes("Credit Spread (bps)"))!;
    expect(spr.formattedExpected).toBe("[350 bps, 650 bps]");
    expect(spr.formattedActual).toBe("480 bps");

    const px = rep.checks.find((c) => c.title.includes("Share Price ($)"))!;
    expect(px.formattedExpected).toBe("[$10.50, $14.50]");
    expect(px.formattedActual).toBe("$12.50");

    // Exporter normalizes PERCENT_WHOLE (9.5 -> 0.095) so Excel 0.00% displays 9.50%, NOT 950.00%!
    const expBytes = exportFairValueAuditXlsx(rep);
    const expModel = await parseXlsxBytes(expBytes, "exp_rt40.xlsx");
    const l3Sheet = expModel.sheets.find((s) => s.name === "_Crossfoot_FV_Level3")!;
    const drCell = Array.from(l3Sheet.cells.values()).find((c) => typeof c.cachedValue === "string" && c.cachedValue.includes("Discount Rate (%)"))!;
    const minExpCell = l3Sheet.cells.get(`B${drCell.row}`)!;
    expect(minExpCell.cachedValue).toBeCloseTo(0.095, 6);
  });

  test("RT40-05, RT40-06 & RT40-07: 2-row stacked 10-K headers, 'Fair Value' fallback, multi-table hierarchy on one sheet, Total Fair Value beats Total Carrying Value & Liabilities exempt from L3 concentration watch", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Multi_Table_Stacked",
          rows: [
            ["ASC 820 Fair Value Hierarchy (USD in millions)", "", "", "", "", ""],
            ["Instrument", "Quoted Prices", "Observable Inputs", "Unobservable Inputs", "Total", "Total Carrying Value"],
            ["", "(Level 1)", "(Level 2)", "(Level 3)", "Fair Value", ""],
            ["Financial Assets", "", "", "", "", ""],
            ["Treasuries", 300, 0, 0, 300, 290], // Carrying (290) != Fair Value (300) -> MUST use Fair Value!
            ["Private Credit", 0, 200, 50, 250, 240],
            ["Total Financial Assets", 300, 200, 50, 550, 530],
            ["Financial Liabilities", "", "", "", "", ""],
            ["Contingent Consideration", 0, 0, 40, 40, 40], // 100% Level 3 Liability -> MUST NOT trigger >25% warning!
            ["Total Financial Liabilities", 0, 0, 40, 40, 40],
            ["", "", "", "", "", ""],
            ["FY 2025 Comparative Hierarchy", "Level 1", "Level 2", "Level 3", "NAV Practical Expedient", "Fair Value"],
            ["Money Market & PE Funds", 400, 100, 50, 80, 630],
            ["Total Fair Value", 400, 100, 50, 80, 630],
          ],
        },
      ]),
      "rt40_05_06_07.xlsx",
    );
    const rep = runFairValueAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.metrics.latestTotalFairValue).toBe(630e6);
    expect(rep.checks.some((c) => c.kind === "FV_LEVEL3_CONCENTRATION_WATCH")).toBe(false);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    expect(dr.overallVerdict).toBe("IC_READY");
  });

  test("RT40-08, RT40-12 & RT40-14: Columnar Level 3 Asset-Class schedule, Path A <-> Path B Level 3 tie-out & Goodwill Fair Value non-activation", async () => {
    // 1. Non-L3 Goodwill Valuation sheet MUST NOT false-activate Path B!
    const gw = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Goodwill_Valuation",
          rows: [
            ["Fair Value Assessment Summary (USD in millions)", "FY 2025"],
            ["Beginning Balance", 500],
            ["Acquisitions", 50],
            ["Ending Balance", 550],
          ],
        },
      ]),
      "rt40_14.xlsx",
    );
    expect(runFairValueAudit({ xlsxModel: gw }).overallStatus).toBe("INCOMPLETE");

    // 2. Columnar Level 3 asset-class schedule + Path A <-> Path B mismatch detection!
    const colMismatch = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "FV_Hier",
          rows: [
            ["ASC 820 Fair Value Hierarchy (USD in millions)", "", "", "", ""],
            ["Instrument", "Level 1", "Level 2", "Level 3", "Total Fair Value"],
            ["Portfolio", 500, 330, 170, 1000],
            ["Total Financial Assets", 500, 330, 170, 1000],
          ],
        },
        {
          name: "L3_Columnar",
          rows: [
            ["ASC 820 Level 3 Rollforward — FY 2025 (USD in millions)", "", "", ""],
            ["Activity", "Corporate Debt", "Private Equity", "Total Level 3"],
            ["Beginning Level 3 Balance", 50, 150, 200],
            ["Purchases", 10, 40, 50],
            ["Ending Level 3 Balance", 60, 190, 250], // Ties internally, but 250 != Hierarchy 170 -> MUST FAIL Tie-Out!
          ],
        },
      ]),
      "rt40_08_12.xlsx",
    );
    const rep = runFairValueAudit({ xlsxModel: colMismatch });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.metrics.latestLevel3).toBe(250e6);
    expect(rep.metrics.latestLevel3SharePct).toBeCloseTo(25.0, 2); // Matches 250 / 1000 (consistent with displayed 250M!)
    expect(rep.checks.some((c) => c.title.includes("Level 3 Asset-Class Horizontal Cross-Foot") && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.title.includes("Hierarchy Level 3 <-> Rollforward Ending Mismatch") && c.status === "FAIL")).toBe(true);
    const memo = buildFairValueAuditMemoMarkdown(rep);
    expect(memo).toContain("$250.00M (25.0% of Total FV)");
  });

  test("RT40-13: Deal-Room Pillar 21 isolates Assets vs Liabilities horizontal cascade & cascades L3_EARNINGS_SPLIT -> L3_ROLLFORWARD", async () => {
    // 1. Assets horizontal break ($10M) MUST NOT suppress independent Liabilities Level 3 vertical break ($10M)!
    const wbCrossSec = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Cross_Sec",
          rows: [
            ["ASC 820 Fair Value Hierarchy (USD in millions)", "", "", "", ""],
            ["Instrument", "Level 1", "Level 2", "Level 3", "Total Fair Value"],
            ["Financial Assets", "", "", "", ""],
            ["Bond A", 100, 50, 0, 160], // Horizontal break (+10)
            ["Total Financial Assets", 100, 50, 0, 160],
            ["Financial Liabilities", "", "", "", ""],
            ["Liability A", 0, 0, 30, 30],
            ["Total Financial Liabilities", 0, 0, 40, 40], // Independent L3 vertical break (+10) -> MUST STAY CRITICAL!
          ],
        },
      ]),
      "rt40_13_sec.xlsx",
    );
    const drSec = runExecutiveDiligenceSuite({ xlsxModel: wbCrossSec });
    const liabCrit = drSec.redFlags.find(
      (f) => f.pillar === "FAIRVALUE_ASC820" && f.title.includes("Total Financial Liabilities (Level 3)"),
    );
    expect(liabCrit).toBeDefined();
    expect(liabCrit!.priority).toBe("CRITICAL");

    // 2. Single typo in Total P&L Gains (30 vs 10+15=25) cascades Level 3 Rollforward Break to HIGH (only 1 CRITICAL!)
    const wbSplit = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Split_Cascade",
          rows: [
            ["ASC 820 Level 3 Rollforward (USD in millions)", "FY 2025"],
            ["Beginning Level 3 Balance", 100],
            ["Realized Gains in Earnings", 10],
            ["Unrealized Gains in Earnings", 15],
            ["Total Realized and Unrealized Gains in Earnings", 30], // Single typo (+5)!
            ["Ending Level 3 Balance", 125],
          ],
        },
      ]),
      "rt40_13_split.xlsx",
    );
    const drSplit = runExecutiveDiligenceSuite({ xlsxModel: wbSplit });
    const crits = drSplit.redFlags.filter((f) => f.pillar === "FAIRVALUE_ASC820" && f.priority === "CRITICAL");
    const highs = drSplit.redFlags.filter((f) => f.pillar === "FAIRVALUE_ASC820" && f.priority === "HIGH");
    expect(crits.length).toBe(1); // Only L3 Earnings Split Break is CRITICAL!
    expect(highs.length).toBe(1); // L3 Rollforward Break cascaded to HIGH!
  });
});
