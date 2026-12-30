import { describe, expect, test } from "bun:test";
import {
  renderHomeImprovementAuditMarkdown,
  runExecutiveDiligenceSuite,
  runHomeImprovementHardlinesAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportHomeImprovementHardlinesAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { evaluateFormula, type EvalContext } from "../../packages/xlsx/src/formula.ts";

describe("Crossfoot Round 101 Red-Team Regression Suite (RT101-01 .. RT101-18)", () => {
  test("RT101-01..RT101-04: Comp Txn/Ticket regex, Adj. EBITDA, % boundary guards & COGS/NOPAT/Net-Debt-to-EBITDA priority", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "HD_ClassifierHardening",
          rows: [
            ["The Home Depot — Classifier Hardening ($ in millions)"],
            ["Metric", "FY 2024", "FY 2025"],
            ["Pro Contractor Sales", 76000, 81600],
            ["Pro Sales % Change", 4.1, 7.4], // MUST NOT add to PRO_SALES or become PRO_MIX_PCT!
            ["Pro Sales as % of Total", 50.0, 51.0],
            ["DIY Sales", 76000, 78400],
            ["Total Net Sales", 152000, 160000],
            ["Total Net Sales % Change", 3.1, 5.2], // MUST NOT overwrite TOTAL_NET_SALES!
            ["Online Sales", 22800, 25600],
            ["Online Sales % Change", 9.0, 12.3], // MUST NOT become ONLINE_PENETRATION_PCT!
            ["Online Sales as % of Total", 15.0, 16.0],
            ["Comparable Store Transactions %", 1.0, 2.0],
            ["Comparable Store Average Ticket %", 2.0, 3.0],
            ["Comparable Store Sales %", 3.02, 5.06],
            ["Cost of Net Sales", 101232, 106240], // MUST hit COGS, NOT TOTAL_NET_SALES!
            ["Gross Margin ($)", 50768, 53760], // MUST hit GROSS_PROFIT!
            ["Gross Margin %", 33.4, 33.6],
            ["SG&A Expense", 27360, 28800],
            ["SG&A (% of Sales)", 18.0, 18.0],
            ["Depreciation & Amortization", 3200, 3360],
            ["Operating Income", 20208, 21600],
            ["After-Tax Operating Income", 15358, 16416], // MUST hit NOPAT, NOT OP_INCOME!
            ["Invested Capital", 48000, 50000],
            ["ROIC %", 32.0, 33.5],
            ["Adj. EBITDA", 23408, 24960], // MUST NOT be killed by \badj\b!
            ["Adjusted EBITDA % of Sales", 15.4, 15.6], // MUST NOT overwrite ADJ_EBITDA!
            ["Total Debt", 44000, 45000],
            ["Cash and Cash Equivalents", 3000, 4000],
            ["Net Debt", 41000, 41000],
            ["Net Debt to EBITDA", 1.75, 1.64], // MUST match `to`!
          ],
        },
      ]),
      "rt101_classifier.xlsx",
    );

    const rep = runHomeImprovementHardlinesAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.metrics.latestTotalNetSales).toBeCloseTo(160e9, -6);
    expect(rep.metrics.latestProMixPct).toBeCloseTo(51.0, 2);
    expect(rep.metrics.latestOnlinePenetrationPct).toBeCloseTo(16.0, 2);
    expect(rep.metrics.latestNetDebtToEbitda).toBeCloseTo(1.64, 2);
    expect(rep.checks.filter((c) => c.kind === "HIMP_COMP_DECOMP_PROOF" && c.unit === "PCT" && c.status === "PASS").length).toBe(2);
    expect(rep.checks.filter((c) => c.kind === "HIMP_EBITDA_BRIDGE_PROOF" && c.unit === "MONEY" && c.status === "PASS").length).toBe(2);
    expect(rep.checks.filter((c) => c.kind === "HIMP_FCF_ROIC_PROOF" && c.title.includes("ROIC") && c.status === "PASS").length).toBe(2);
    expect(rep.checks.filter((c) => c.kind === "HIMP_LEVERAGE_PROOF" && c.status === "PASS").length).toBe(2);
  });

  test("RT101-05: Strict anti-hijack rejects Costco/AutoZone/Target/Domino's/DR Horton/Delta/United Rentals & Ferguson Wholesale Distribution", async () => {
    const peerSheets: Array<[string, string]> = [
      ["Costco_Grocery", "Costco Wholesale Grocery Supermarket ($ in millions)"],
      ["AutoZone_DIFM", "AutoZone Inc. Auto Parts & DIFM ($ in millions)"],
      ["Target_GenMerch", "Target Corp General Merchandise ($ in millions)"],
      ["Dominos_QSR", "Domino's Pizza Inc. Fast Casual ($ in millions)"],
      ["DHI_Homebuilder", "D.R. Horton Inc. Net Orders & Home Closings ($ in millions)"],
      ["DAL_Airlines", "Delta Air Lines Load Factor & RASM ($ in millions)"],
      ["URI_Equip", "United Rentals Fleet OEC & Dollar Utilization ($ in millions)"],
      ["FERG_Dist", "Ferguson Enterprises Wholesale Distribution ($ in millions)"],
    ];
    for (const [sheetName, banner] of peerSheets) {
      const wb = await parseXlsxBytes(
        buildCleanXlsxBytes([
          {
            name: sheetName,
            rows: [
              [banner],
              ["Metric", "FY 2025"],
              ["DIY Sales", 10000],
              ["Total Net Sales", 20000],
              ["Retail Selling SqFt (millions)", 50],
              ["Sales per Retail SqFt ($/sf)", 400],
              ["Cost of Merchandise Sold", 14000],
              ["Gross Profit", 6000],
              ["Gross Margin %", 30.0],
            ],
          },
        ]),
        `${sheetName}.xlsx`,
      );
      const rep = runHomeImprovementHardlinesAudit({ xlsxModel: wb });
      expect(rep.overallStatus).toBe("INCOMPLETE");
      expect(rep.checks.length).toBe(0);
    }
  });

  test("RT101-06 & RT101-07: Q1 FY25 / FY24/25 / 52 Weeks / HD May-Aug-Nov-Feb quarters, £'000, Txns (M) & footprint section-scale guard", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "KGF_UK_Thousands",
          rows: [
            ["Kingfisher plc — B&Q / Castorama (£'000)"],
            ["Metric", "FY24/25", "52 Weeks Ended Jan 31, 2026"],
            ["Store Footprint (in thousands)", "", ""], // Non-monetary section header MUST NOT override money scale!
            ["Total Net Sales", 12800000, 13200000],
            ["Customer Transactions (M)", 320, 330],
            ["Average Ticket (£)", 40.0, 40.0],
            ["Cost of Merchandise Sold", 8064000, 8316000],
            ["Gross Profit", 4736000, 4884000],
            ["Gross Margin %", 37.0, 37.0],
          ],
        },
        {
          name: "HD_FiscalQuarters",
          rows: [
            ["The Home Depot — Fiscal Quarterly Rollforward ($ in millions)"],
            ["Metric", "Three Months Ended May 4, 2025", "Three Months Ended Aug 3, 2025"],
            ["Pro Contractor Sales", 20000, 21000],
            ["DIY Sales", 20000, 21000],
            ["Total Net Sales", 40000, 42000],
            ["Beginning Stores", 2345, 2350],
            ["Stores Opened", 6, 4],
            ["Stores Closed", -1, -2], // Negative-formatted closure MUST PASS!
            ["Ending Stores", 2350, 2352],
          ],
        },
      ]),
      "rt101_scale_periods.xlsx",
    );

    const rep = runHomeImprovementHardlinesAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    const kgf = rep.schedule.filter((s) => s.sheetName === "KGF_UK_Thousands");
    expect(kgf.length).toBe(2);
    expect(kgf[1]!.totalNetSales).toBeCloseTo(13.2e9, -6);
    expect(kgf[1]!.currency).toBe("GBP");
    expect(rep.checks.some((c) => c.sheetName === "HD_FiscalQuarters" && c.kind === "HIMP_STORE_CARRYFORWARD_PROOF" && c.status === "PASS")).toBe(true);
  });

  test("RT101-08, RT101-09 & RT101-10: Strict store-count & Sales/Store tol, avg-SqFt Sales/SqFt, abs(DPO), Beg/End Inv, m2 guard, non-dollar Deal-Room cascade & Sales/Store cascade", async () => {
    // 1. 10-store rollforward break & $300M/store error on $B sheet MUST FAIL (no longer masked by wide tol!)
    const breakWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "HD_TolCheck",
          rows: [
            ["The Home Depot — Billions ($ in billions)"],
            ["Metric", "FY 2025"],
            ["Phase M2 Initiative Note", "Active"], // MUST NOT flip sf -> sqm!
            ["Pro Contractor Sales", 81.6],
            ["DIY Sales", 78.4],
            ["Total Net Sales", 160.0],
            ["Beginning Stores", 2345],
            ["Stores Opened", 15],
            ["Stores Closed", 0],
            ["Ending Stores", 2370], // 10-store break (2360 expected)!
            ["Sales per Store ($ in millions)", 300.0], // 4.4x error vs $67.87M!
            ["Beginning Merchandise Inventory", 20.0], // MUST NOT win over Ending Inventory!
            ["Ending Merchandise Inventory", 23.1],
            ["Accounts Receivable", 3.8],
            ["Accounts Payable", 12.0],
            ["Net Working Capital", 14.9],
            ["DSO (Days)", 8.7],
            ["DIO (Days)", 78.3],
            ["DPO (Days)", -41.2], // Negative DPO normalized via abs!
            ["Cash Conversion Cycle (Days)", 45.8],
            ["Beginning Selling SqFt (millions)", 240.0],
            ["Ending Selling SqFt (millions)", 244.0],
            ["Sales per Retail SqFt ($/sf)", 661.16], // 160B / 242M avg SqFt!
          ],
        },
      ]),
      "rt101_tol.xlsx",
    );
    const rep = runHomeImprovementHardlinesAudit({ xlsxModel: breakWb });
    expect(rep.metrics.areaUnit).toBe("sf");
    expect(rep.checks.some((c) => c.kind === "HIMP_STORE_ROLLFORWARD_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "HIMP_SALES_SQFT_PROOF" && c.unit === "MONEY" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "HIMP_SALES_SQFT_PROOF" && c.unit === "PER_UNIT" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "HIMP_CCC_NWC_PROOF" && c.unit === "DAYS" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "HIMP_CCC_NWC_PROOF" && c.unit === "MONEY" && c.status === "PASS")).toBe(true);

    // 2. Deal-Room: dollar materiality ($1M) MUST NOT suppress an independent 455-store carryforward break, AND a single Net Sales typo MUST cascade into Sales/Store!
    const drStoreWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "HD_StoreBreak",
          rows: [
            ["The Home Depot ($ in millions)"],
            ["Metric", "FY 2024", "FY 2025"],
            ["Pro Contractor Sales", 76000, 81600],
            ["DIY Sales", 76000, 78400],
            ["Total Net Sales", 152000, 165000], // Single $5B Net Sales typo in FY25!
            ["Beginning Stores", 2335, 2800], // Independent 455-store FY25 carryforward break!
            ["Stores Opened", 10, 10],
            ["Stores Closed", 0, 0],
            ["Ending Stores", 2340, 2810], // FY24 also has a 5-store rollforward break (2345 expected vs 2340 actual)!
            ["Sales per Store ($ in millions)", 64.96, 57.04], // 160000 / 2805 = 57.04 (consistent with true 160B, cascades from $5B Net Sales typo!)
          ],
        },
      ]),
      "rt101_dr_cascade.xlsx",
    );
    const dr = runExecutiveDiligenceSuite({ xlsxModel: drStoreWb }, { materiality: 1_000_000 });
    const himpPillar = dr.pillars.find((p) => p.id === "HOME_IMPROVEMENT_HARDLINES")!;
    // 3 distinct CRITICAL failures (FY24 Store Rollforward, FY25 Net Sales Mix, FY25 Store Carryforward 2800 vs 2345); FY25 Sales/Store is cascaded to HIGH!
    expect(himpPillar.score).toBe(25);
  });

  test("RT101-11..RT101-13: Formula LEGACY.* UNSUPPORTED propagation, ISDATE(LEGACY.TO_DATE), ARRAYFORMULA, multi-char currency, LAMBDA & optional matrix guards", () => {
    const grid: Record<string, number | string | null> = { A1: "hd", A2: 100 };
    const ctx: EvalContext = {
      currentSheet: "Model",
      getCellValue: (_s: string, col: number, row: number) => ({
        status: "OK",
        value: grid[`${String.fromCharCode(64 + col)}${row}`] ?? null,
      }),
    };

    // RT101-11: Oversized range returns UNSUPPORTED (NOT ERROR with undefined errorCode!)
    expect(evaluateFormula("=LEGACY.FLATTEN(A1:XFD100)", ctx).status).toBe("UNSUPPORTED");
    expect(evaluateFormula('=LEGACY.JOIN(",",A1:XFD100)', ctx).status).toBe("UNSUPPORTED");
    expect(evaluateFormula("=LEGACY.AVERAGE.WEIGHTED(A1:XFD100,A1:XFD100)", ctx).status).toBe("UNSUPPORTED");

    // RT101-12: ISDATE(LEGACY.TO_DATE(...)) and ARRAYFORMULA(LEGACY.TO_*)
    expect(evaluateFormula("=ISDATE(LEGACY.TO_DATE(46207))", ctx).value).toBe(true);
    expect(evaluateFormula("=ARRAYFORMULA(LEGACY.TO_TEXT(A1:A2))", ctx).matrix).toEqual([["hd"], ["100"]]);

    // RT101-13: Negative date serial, multi-char currency, LAMBDA rejection, optional arg matrix rejection
    expect(evaluateFormula("=LEGACY.TO_DATE(-5)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula('=LEGACY.TO_PURE_NUMBER("C$100.50")', ctx).value).toBe(100.5);
    expect(evaluateFormula('=LEGACY.TO_DOLLARS("CHF 250.25")', ctx).value).toBe(250.25);
    expect(evaluateFormula("=LEGACY.TO_TEXT(LAMBDA(x,x))", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.JOIN(LAMBDA(x,x),"a","b")', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.ISBETWEEN(5,1,10,VSTACK(TRUE,FALSE))", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.SPLIT("a,b",",",VSTACK(TRUE,FALSE))', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });

  test("RT101-14..RT101-16: Markdown injection escaping, EngagementMetadata in memo & 60-col exporter with Total Debt & Cash", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "HD_Export",
          rows: [
            ["The Home Depot ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Pro Contractor Sales", 81600],
            ["DIY Sales", 78400],
            ["Total Net Sales", 160000],
            ["Total Debt", 45000],
            ["Cash and Cash Equivalents", 4000],
            ["Net Debt", 41000],
          ],
        },
      ]),
      "bad`name|<script>\nbreak.xlsx",
    );
    const rep = runHomeImprovementHardlinesAudit({ xlsxModel: wb });
    const md = renderHomeImprovementAuditMarkdown(rep, {
      clientName: "Home Depot <IC>",
      engagementPeriod: "FY 2025",
      preparedBy: "Analyst | A",
      reviewer: "MD `R`",
    });
    expect(md).not.toContain("<script>");
    expect(md).toContain("&lt;script&gt;");
    expect(md).toContain("Home Depot &lt;IC&gt;");
    expect(md).toContain("Analyst \\| A");
    expect(md).toContain("MD \\`R\\`");

    const expWb = await parseXlsxBytes(exportHomeImprovementHardlinesAuditXlsx(rep), "rt101_60col.xlsx");
    const sched = expWb.sheets.find((s) => s.name === "_Crossfoot_HomeImp_Sched")!;
    const headers = [...sched.cells.values()]
      .filter((c) => c.row === 1)
      .sort((a, b) => a.col - b.col)
      .map((c) => String(c.cachedValue ?? ""));
    expect(headers.length).toBe(60);
    expect(headers).toContain("Total Debt");
    expect(headers).toContain("Cash & Equivalents");
  });
});
