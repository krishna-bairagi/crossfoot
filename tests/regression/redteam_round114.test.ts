import { describe, expect, test } from "bun:test";
import { buildCleanXlsxBytes, evaluateFormula, parseXlsxBytes, type EvalContext } from "../../packages/xlsx/src/index.ts";
import { runQoeForensicsAudit } from "../../packages/core/src/index.ts";

describe("Red-Team Round 114 Regressions (RT114-01 .. RT114-24) — QoE Forensics, Beneish/Altman & 1,370 Canonical Fns", () => {
  test("RT114-01 & RT114-08 & RT114-09: FY-only Altman Z & Sloan Accruals, YoY-only Channel Stuffing & per-kind QoE score (no quarterly false DISTRESS or multi-column score collapse)", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "Healthy_MultiQ",
        rows: [
          ["Healthy SaaS & Industrial Corp ($ in millions)"],
          ["Line Item", "FY 2024", "FY 2025", "Q1 2025", "Q2 2025", "Q3 2025", "Q4 2025", "Q1 2026"],
          ["Total Revenue", 1000, 1100, 240, 260, 270, 330, 265],
          ["Cost of Goods Sold", 400, 440, 96, 104, 108, 132, 106],
          ["Gross Profit", 600, 660, 144, 156, 162, 198, 159],
          ["SG&A Expenses", 200, 210, 50, 52, 53, 55, 52],
          ["Operating Income", 240, 280, 60, 65, 70, 85, 68],
          ["Depreciation & Amortization", 80, 85, 21, 21, 21, 22, 22],
          ["Adj. EBITDA", 330, 375, 83, 88, 93, 111, 92],
          ["Net Income", 180, 210, 45, 50, 53, 62, 51],
          ["Operating Cash Flow", 270, 310, 68, 72, 78, 92, 75],
          ["Capital Expenditures", 75, 80, 19, 20, 20, 21, 20],
          // Seasonal Q4 AR spike (+60% QoQ from Q3->Q4!) must NOT trigger false QoQ channel stuffing!
          ["Accounts Receivable", 100, 108, 70, 72, 75, 120, 76],
          ["Total Current Assets", 500, 560, 520, 530, 540, 560, 570],
          ["Net PP&E", 400, 420, 405, 410, 415, 420, 425],
          ["Total Assets", 1100, 1200, 1120, 1150, 1170, 1200, 1220],
          ["Total Current Liabilities", 220, 230, 225, 225, 228, 230, 232],
          ["Long-Term Debt", 200, 190, 200, 198, 195, 190, 188],
          ["Total Liabilities", 440, 450, 445, 446, 448, 450, 452],
          ["Retained Earnings", 420, 510, 440, 460, 485, 510, 530],
          ["Total Stockholders Equity", 660, 750, 675, 704, 722, 750, 768],
          ["Market Capitalization", 2400, 2700, 2450, 2500, 2600, 2700, 2750],
        ],
      },
    ]);

    const rep = runQoeForensicsAudit({ xlsxModel: await parseXlsxBytes(rawBytes, "healthy_multiq.xlsx") });
    // Altman Z & Sloan Accruals MUST run on FY ONLY (2 periods, NEVER on Q1..Q4/Q1 2026!)
    expect(rep.altmanHistory.map((a) => a.period)).toEqual(["FY 2024", "FY 2025"]);
    expect(rep.checks.filter((c) => c.kind === "QOE_ALTMAN_ZSCORE").every((c) => c.status === "PASS")).toBe(true);
    expect(rep.checks.filter((c) => c.title.includes("Sloan Accruals")).map((c) => c.period)).toEqual(["FY 2024", "FY 2025"]);
    // Headline period prefers latest FY (FY 2025), not Q1 2026!
    expect(rep.metrics.primaryLatestPeriod).toBe("FY 2025");
    // No false QoQ Q3->Q4 channel stuffing!
    expect(rep.checks.some((c) => c.kind === "QOE_CHANNEL_STUFFING" && c.status === "FAIL")).toBe(false);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.qoeScore).toBe(100);
  });

  test("RT114-02, RT114-03 & RT114-14: Multi-sheet scale inheritance, mixed-currency warning, same-sheet-only additive DA (no IS+CF 2x double-count!), standalone Amortization & Sloan Avg TA", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "Income_Statement",
        rows: [
          ["Income Statement ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Total Revenue", 1000, 1100],
          ["Cost of Goods Sold", 500, 540],
          ["SG&A Expenses", 150, 160],
          ["Operating Income", 250, 290],
          ["Depreciation", 60, 65],
          ["Amortization of intangible assets", 20, 20],
          ["Adj. EBITDA", 340, 385],
          ["Net Income", 200, 230],
        ],
      },
      {
        // Intentionally NO scale banner -> inherits $ in millions from Income_Statement!
        // Also repeats "Depreciation" on CF -> must NOT double-count IS + CF Depreciation!
        name: "Cash_Flow_and_BS",
        rows: [
          ["Cash Flow & Balance Sheet"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Cash flows from operating activities", 290, 320],
          ["Depreciation", 60, 65],
          ["Purchase of property and equipment", -80, -85],
          ["Accounts receivable, net of allowance for doubtful accounts", 100, 108],
          ["Total Current Assets", 450, 500],
          ["Property and equipment, net", 350, 370],
          ["Total Assets", 1000, 1400], // Avg TA for FY25 = (1000+1400)/2 = 1200!
          ["Total Current Liabilities", 200, 210],
          ["Long-term borrowings", 150, 140],
          ["Total Liabilities", 400, 410],
          ["Retained Earnings", 400, 550],
          ["Total Stockholders Equity", 600, 990],
        ],
      },
    ]);

    const rep = runQoeForensicsAudit({ xlsxModel: await parseXlsxBytes(rawBytes, "multi_sheet_qoe.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    const fy25 = rep.schedule.find((s) => s.period === "FY 2025")!;
    // DA = 65M + 20M = 85M (NOT 65+20+65 = 150M double-count!)
    expect(fy25.depreciation).toBe(85_000_000);
    // CapEx / D&A = 85M / 85M = 1.00x (NOT 0.56x false starvation!)
    expect(fy25.capexToDaRatio).toBeCloseTo(1.0, 5);
    // Sloan Accruals FY25 uses Avg Total Assets = (1000M + 1400M)/2 = 1200M -> (230 - 320)/1200 = -7.50%!
    expect(fy25.sloanAccrualPct).toBeCloseTo(-7.5, 4);
    expect(rep.warnings.some((w) => w.includes("inherited workbook scale"))).toBe(true);

    // Mixed currency detection (EUR IS + USD BS) emits WARNING!
    const mixedBytes = buildCleanXlsxBytes([
      {
        name: "IS_EUR",
        rows: [
          ["Income Statement (€ millions)"],
          ["Metric", "FY 2025"],
          ["Total Revenue", 500],
          ["Adj. EBITDA", 150],
          ["Net Income", 90],
        ],
      },
      {
        name: "BS_USD",
        rows: [
          ["Balance Sheet (USD millions)"],
          ["Metric", "FY 2025"],
          ["Operating Cash Flow", 130],
          ["Total Assets", 900],
        ],
      },
    ]);
    const mixedRep = runQoeForensicsAudit({ xlsxModel: await parseXlsxBytes(mixedBytes, "mixed_ccy.xlsx") });
    expect(mixedRep.checks.some((c) => c.kind === "QOE_EVAL_ERROR" && c.status === "WARNING" && c.title.includes("Mixed Reporting Currencies"))).toBe(true);
  });

  test("RT114-04 & RT114-05 & RT114-07 & RT114-15 & RT114-21: SEC 10-K labels, false-positive guards, forecast exclusion, EU integer thousands & unparenthesized scale", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "SEC_10K",
        rows: [
          ["Consolidated Statements $ millions"],
          ["Metric", "Year Ended December 31, 2024", "Year Ended December 31, 2025", "FY 2026E"],
          ["Total Revenue", 800, 900, 2500],
          ["Selling, general, and administrative", 200, 220, 250],
          ["Income from operations", 120, 140, 900],
          ["Non-operating income", 9999, 9999, 9999], // MUST NOT hijack OP_INCOME!
          ["Depreciation & Amortization", 50, 55, 60],
          ["Adjusted EBITDA reconciliation", 9999, 9999, 9999], // MUST NOT hijack ADJ_EBITDA!
          ["Adjusted EBITDA", 180, 205, 980],
          ["Net loss", -40, -25, 400],
          ["Net cash used in operating activities", -30, -10, 500],
          ["(Increase) decrease in accounts receivable", -500, -500, -500], // CF working capital MUST NOT hijack AR!
          ["Accounts receivable, less allowance", 90, 98, 120],
          ["Property, plant and equipment, gross", 9999, 9999, 9999], // Gross PP&E MUST NOT hijack NET_PPE!
          ["Property and equipment, net", 300, 320, 350],
          ["Total Current Assets", 280, 300, 600],
          ["Total Assets", 900, 950, 1200],
          ["Total Current Liabilities", 250, 260, 270],
          ["Total Liabilities", 980, 1020, 900],
          ["Total liabilities and stockholders' deficit", 900, 950, 1200], // MUST NOT hijack TOTAL_LIAB or TOTAL_EQUITY!
          ["Accumulated deficit", -250, -275, 125],
          ["Total stockholders' deficit", -80, -70, 300],
        ],
      },
    ]);

    const rep = runQoeForensicsAudit({ xlsxModel: await parseXlsxBytes(rawBytes, "sec10k.xlsx") });
    // Forecast FY 2026E excluded from historical manipulation checks & latest FY is FY 2025!
    expect(rep.metrics.primaryLatestPeriod).toBe("FY 2025");
    expect(rep.warnings.some((w) => w.includes("Excluded 1 projected period"))).toBe(true);
    const fy25 = rep.schedule.find((s) => s.period === "FY 2025")!;
    expect(fy25.operatingIncome).toBe(140_000_000); // Not hijacked by Non-operating income (9999)!
    expect(fy25.adjEbitda).toBe(205_000_000); // Not hijacked by reconciliation header!
    expect(fy25.netIncome).toBe(-25_000_000);
    expect(fy25.cfo).toBe(-10_000_000);
    expect(fy25.accountsReceivable).toBe(98_000_000);
    expect(fy25.netPpe).toBe(320_000_000); // Not hijacked by gross PP&E!
    expect(fy25.totalLiabilities).toBe(1_020_000_000); // Not hijacked by Total liabilities & stockholders' deficit!
    expect(fy25.retainedEarnings).toBe(-275_000_000);
    expect(fy25.totalEquity).toBe(-70_000_000);

    // EU integer thousands (1.200, 4.500, 10.000) in EUR workbook
    const euBytes = buildCleanXlsxBytes([
      {
        name: "EU_EUR",
        rows: [
          ["Konzernabschluss in € thousands"],
          ["Position", "FY 2025"],
          ["Total Revenue", "12.500"],
          ["Operating Income", "2.500"],
          ["Adj. EBITDA", "3.200"],
          ["Operating Cash Flow", "2.800"],
          ["Total Assets", "18.000"],
        ],
      },
    ]);
    const euRep = runQoeForensicsAudit({ xlsxModel: await parseXlsxBytes(euBytes, "eu_int.xlsx") });
    expect(euRep.schedule[0]!.revenue).toBe(12_500_000);
    expect(euRep.schedule[0]!.adjEbitda).toBe(3_200_000);
  });

  test("RT114-06, RT114-10, RT114-11 & RT114-22: Contiguous recurring add-backs, negative add-back warning, non-positive Adj. EBITDA add-backs, Beneish clamping/full refs & Q1..Q4 vs FY tie", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "EdgeCases",
        rows: [
          ["Edge Cases Target ($ in millions)"],
          ["Metric", "FY 2021", "FY 2022", "FY 2023", "FY 2024", "FY 2025", "Q1 2025", "Q2 2025", "Q3 2025", "Q4 2025"],
          // FY21 has addback >5%, FY22 clean (0%), FY23/24 have >5% -> longest contiguous run = 2 (NOT 3!)
          ["Total Revenue", 1000, 1000, 1000, 1000, 1000, 200, 200, 200, 200], // Q1..Q4 sum = 800 vs FY 1000 -> 20% tie warning!
          ["Cost of Goods Sold", 500, 500, 500, 500, 1050, 100, 100, 100, 100], // FY25 Gross Margin collapses <= 0!
          ["SG&A Expenses", 200, 200, 200, 200, 200, 50, 50, 50, 50],
          ["Operating Income", 150, 150, 150, 150, -100, 10, 10, 10, 10],
          ["Depreciation & Amortization", 50, 50, 50, 50, 50, 12, 12, 12, 14],
          ["EBITDA Adjustments", 20, -25, 25, 25, 40, 0, 0, 0, 0], // FY22 negative add-back warning; FY25 positive add-backs on negative Adj. EBITDA (-10)!
          ["Adj. EBITDA", 220, 175, 225, 225, -10, 22, 22, 22, 24],
          ["Net Income", 100, 100, 100, 100, -120, 5, 5, 5, 5],
          ["Operating Cash Flow", 180, 160, 180, 180, -80, 15, 15, 15, 15],
          ["Accounts Receivable", 0, 0, 0, 0, 150, 50, 50, 50, 150], // 0 -> 150 triggers Beneish DSRI warning (not 1.0)!
          ["Total Current Assets", 400, 400, 400, 400, 400, 400, 400, 400, 400],
          ["Net PP&E", 400, 400, 400, 400, 400, 400, 400, 400, 400],
          ["Total Assets", 1000, 1000, 1000, 1000, 1000, 1000, 1000, 1000, 1000],
          ["Total Current Liabilities", 200, 200, 200, 200, 200, 200, 200, 200, 200],
          ["Long-Term Debt", 200, 200, 200, 200, 200, 200, 200, 200, 200],
        ],
      },
    ]);

    const rep = runQoeForensicsAudit({ xlsxModel: await parseXlsxBytes(rawBytes, "edge_cases.xlsx") });
    // Longest contiguous run is FY23-FY24 = 2 (NOT 3!)
    expect(rep.metrics.recurringAddBackPeriods).toBe(2);
    // Negative add-back warning on FY22
    expect(rep.checks.some((c) => c.period === "FY 2022" && c.kind === "QOE_ADD_BACK_CREEP" && c.status === "WARNING")).toBe(true);
    // Positive add-backs on non-positive Adj. EBITDA on FY25
    expect(rep.checks.some((c) => c.period === "FY 2025" && c.kind === "QOE_ADD_BACK_CREEP" && c.status === "FAIL")).toBe(true);
    // Q1..Q4 sum (800) vs FY 2025 (1000) reconciliation warning!
    expect(rep.checks.some((c) => c.title.includes("Quarterly Sum vs Full-Year Revenue Reconciliation") && c.status === "WARNING")).toBe(true);
    // Beneish DSRI 0->150 and GMI collapse flagged + full refs included!
    const fy25Beneish = rep.beneishHistory.find((b) => b.period === "FY 2025")!;
    expect(fy25Beneish.dsri).toBe(4.0);
    expect(fy25Beneish.gmi).toBe(4.0);
    const bCheck = rep.checks.find((c) => c.kind === "QOE_BENEISH_MSCORE" && c.period.includes("FY 2025"))!;
    expect(bCheck.refs.length).toBeGreaterThanOrEqual(10);
  });

  test("RT114-12, RT114-18, RT114-19 & RT114-23: Formula parity — CEILING_ADD/FLOOR_ADD Calc 24.2 opposite-sign #NUM!, 1/3-arg, tight snap tol, PRODUCT_ADD ref/overflow, defined-name MEDIAN/GEOMEAN & SUMX2MY2 mixed scalar+1x1", () => {
    const ctx: EvalContext = {
      currentSheet: "S1",
      getCellValue: (_sh, c, r) => {
        const g: Record<string, number | string | null> = {
          "1,1": null, // blank A1
          "1,2": "txt", // text A2
          "1,3": 5, // num A3
          "2,1": 1e200, // B1
          "2,2": 1e200, // B2
        };
        return { status: "OK", value: g[`${c},${r}`] ?? null };
      },
      resolveDefinedName: (name) => {
        if (name.toUpperCase() === "BLANK_CELL") return "S1!A1";
        if (name.toUpperCase() === "NUM_CELL") return "S1!A3";
        return undefined;
      },
    };

    // RT114-12: Strict ODF / Calc 24.2 opposite-sign rule + 1-arg + 3-arg mode!
    expect(evaluateFormula("=CEILING_ADD(-5,2)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=FLOOR_ADD(-5,2)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=CEILING_ADD(5,-2)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=CEILING_ADD(4.2)", ctx).value).toBe(5);
    expect(evaluateFormula("=FLOOR_ADD(4.8)", ctx).value).toBe(4);
    expect(evaluateFormula("=CEILING_ADD(-5,-2,0)", ctx).value).toBe(-6);
    expect(evaluateFormula("=CEILING_ADD(-5,-2,1)", ctx).value).toBe(-4);

    // RT114-23: Tight 1e-14 snap tolerance does NOT snap 1 + 5e-13 to 1!
    expect(evaluateFormula("=CEILING_ADD(1.0000000000005,1)", ctx).value).toBe(2);
    expect(evaluateFormula("=FLOOR_ADD(1.9999999999995,1)", ctx).value).toBe(1);
    expect(evaluateFormula("=CEILING_ADD(0.3,0.1)", ctx).value).toBeCloseTo(0.3, 12);

    // RT114-18 & RT114-23: PRODUCT_ADD single-cell ref skips blank/text + log-magnitude overflow protection!
    expect(evaluateFormula("=PRODUCT_ADD(A1,5)", ctx).value).toBe(5);
    expect(evaluateFormula("=PRODUCT_ADD(A2,5)", ctx).value).toBe(5);
    expect(evaluateFormula("=PRODUCT_ADD(BLANK_CELL,5)", ctx).value).toBe(5);
    const prodBig = Number(evaluateFormula("=PRODUCT_ADD(1E200,1E200,1E-200)", ctx).value);
    expect(Math.abs(prodBig - 1e200) / 1e200).toBeLessThan(1e-12);
    // Defined name single-cell ref skipped in MEDIAN_ADD / GEOMEAN_ADD / HARMEAN_ADD
    expect(evaluateFormula("=MEDIAN_ADD(BLANK_CELL,NUM_CELL,15)", ctx).value).toBe(10);
    expect(evaluateFormula("=GEOMEAN_ADD(BLANK_CELL,4,16)", ctx).value).toBeCloseTo(8, 10);
    expect(evaluateFormula("=HARMEAN_ADD(BLANK_CELL,6,12)", ctx).value).toBeCloseTo(8, 10);

    // RT114-19: SUMX2MY2_ADD mixed scalar + 1x1 range rejects non-numeric scalar AND avoids Infinity - Infinity on equal 1e200!
    expect(evaluateFormula('=SUMX2MY2_ADD("abc",A3:A3)', ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=SUMX2MY2_ADD(B1:B1,B2:B2)", ctx).value).toBe(0);
    expect(evaluateFormula("=SUMX2MY2_ADD(1E200,1E200)", ctx).value).toBe(0);
  });
});
