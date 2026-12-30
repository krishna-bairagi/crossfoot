import { describe, expect, test } from "bun:test";
import { buildCleanXlsxBytes, parseXlsxBytes } from "../../packages/xlsx/src/index.ts";
import { runExecutiveDiligenceSuite, runWealthBrokerageAudit } from "../../packages/core/src/index.ts";

describe("Crossfoot Round 69 Red-Team Regression Suite (RT69-01 .. RT69-16)", () => {
  test("RT69-01, RT69-02, RT69-03, RT69-04: Parenthesized AUM/Sweep scales, ($M, AUM in $T), CAD/HKD numFmt currencies & AUM section headers never hijack P&L scale", async () => {
    // RT69-01: BlackRock parenthesized AUM ($ in trillions), P&L ($ in millions)
    const blkBytes = buildCleanXlsxBytes([
      {
        name: "BLK_Mixed_Scale",
        rows: [
          ["BlackRock Wealth Model — AUM ($ in trillions), P&L ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning AUM", 10.0],
          ["Net New Assets", 0.5],
          ["Market Appreciation", 1.0],
          ["Ending AUM", 11.5],
          ["Advisory Fees", 35000], // 35B / 10.75T = 32.56 bps
          ["Effective Advisory Fee Rate (bps)", 32.6],
        ],
      },
    ]);
    const rBlk = runWealthBrokerageAudit({ xlsxModel: await parseXlsxBytes(blkBytes, "blk.xlsx") });
    expect(rBlk.overallStatus).toBe("PASS");
    expect(rBlk.passCount).toBe(2);

    // RT69-01: RBC CAD in millions, AUM in CAD billions + Schwab Cash Sweep in billions
    const rbcBytes = buildCleanXlsxBytes([
      {
        name: "RBC_CAD_Schwab_Sweep",
        rows: [
          ["RBC Wealth Management (CAD in millions, AUM in CAD billions, Cash Sweep in billions)"],
          ["Metric", "FY 2025"],
          ["Beginning AUM", 1000],
          ["Ending AUM", 1150],
          ["Advisory Fees", 3500], // 3.5B / 1.075T = 32.6 bps
          ["Effective Advisory Fee Rate (bps)", 32.6],
          ["Client Cash Sweep Balances", 200], // CAD 200B
          ["Client Cash Sweep NII", 6000], // CAD 6B -> 3.00%
          ["Client Cash Sweep Yield (%)", 0.03],
        ],
      },
    ]);
    const rRbc = runWealthBrokerageAudit({ xlsxModel: await parseXlsxBytes(rbcBytes, "rbc.xlsx") });
    expect(rRbc.overallStatus).toBe("PASS");
    expect(rRbc.currency).toBe("CAD");
    expect(rRbc.schedule[0]!.endAum).toBe(1_150_000_000_000);
    expect(rRbc.schedule[0]!.clientCashSweep).toBe(200_000_000_000);

    // RT69-02 & RT69-03: ($M, AUM in $T) shorthand & AUM section header not hijacking P&L scale
    const msSecBytes = buildCleanXlsxBytes([
      {
        name: "MS_Section_Reset",
        rows: [
          ["Morgan Stanley Wealth ($M, AUM in $T)"],
          ["Metric", "FY 2025"],
          ["AUM Rollforward ($ in billions)"],
          ["Beginning AUM", 4000],
          ["Ending AUM", 4600],
          ["P&L (in millions)"],
          ["Advisory Fees", 15050],
          ["Effective Advisory Fee Rate (bps)", 35.0],
        ],
      },
    ]);
    const rMs = runWealthBrokerageAudit({ xlsxModel: await parseXlsxBytes(msSecBytes, "ms_sec.xlsx") });
    expect(rMs.overallStatus).toBe("PASS");

    // RT69-04: HKD numFmt [$HK$-C04] NOT misclassified as USD
    const hkdWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "HSBC_HK_Wealth",
          rows: [
            ["HSBC HK Wealth Management (HKD in billions)"],
            ["Metric", "FY 2025"],
            ["Beginning AUM", 500],
            ["Net New Assets", 30],
            ["Market Appreciation", 70],
            ["Ending AUM", 600],
          ],
        },
      ]),
      "hkd.xlsx",
    );
    for (const addr of ["B3", "B4", "B5", "B6"]) {
      const c = hkdWb.sheets[0]!.cells.get(addr);
      if (c) c.numFmt = "[$HK$-C04]#,##0.00";
    }
    const rHkd = runWealthBrokerageAudit({ xlsxModel: hkdWb });
    expect(rHkd.overallStatus).toBe("PASS");
    expect(rHkd.currency).toBe("HKD");
    expect(rHkd.warnings.length).toBe(0);
  });

  test("RT69-05, RT69-06, RT69-07: Revenue bridge with Aladdin/Tech Services + Sweep+Margin NII, low-fee ETF bps normalization, and Average Sweep/Margin balance yields", async () => {
    // RT69-05: BlackRock Aladdin unlisted rev row does NOT false-fail Total Revenue Bridge
    const aladdinBytes = buildCleanXlsxBytes([
      {
        name: "BLK_Aladdin",
        rows: [
          ["BlackRock Asset Management ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Advisory Fees", 15000],
          ["Total Net Interest Income", 1000],
          ["Technology Services Revenue", 1600],
          ["Total Wealth Management Revenue", 17600],
        ],
      },
    ]);
    expect(runWealthBrokerageAudit({ xlsxModel: await parseXlsxBytes(aladdinBytes, "aladdin.xlsx") }).failCount).toBe(0);

    // RT69-05: Schwab with Sweep NII + Margin NII (no Total NII row) sums cleanly!
    const schwabNiiBytes = buildCleanXlsxBytes([
      {
        name: "Schwab_Split_NII",
        rows: [
          ["Charles Schwab Brokerage ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Advisory Fees", 15000],
          ["Client Cash Sweep NII", 6000],
          ["Margin Loan Interest Income", 3000],
          ["Trading and Commission Revenue", 2000],
          ["Other Fee Revenue", 1000],
          ["Total Wealth Management Revenue", 27000],
        ],
      },
    ]);
    const rSn = runWealthBrokerageAudit({ xlsxModel: await parseXlsxBytes(schwabNiiBytes, "sn.xlsx") });
    expect(rSn.overallStatus).toBe("PASS");
    expect(rSn.checks.some((c) => c.accountKey === "WM_TOTAL_REV_BRIDGE_PROOF" && c.status === "PASS")).toBe(true);

    // RT69-06: Whole-pct sheet with low-fee ETF 0.08% (8 bps) + unlabeled 0.35 (35 bps)
    const etfBytes = buildCleanXlsxBytes([
      {
        name: "Vanguard_ETF_Bps",
        rows: [
          ["Vanguard Asset Management ($ in millions, AUM in billions)"],
          ["Metric", "FY 2025"],
          ["Ending AUM", 5000],
          ["Fee-Based AUM", 2500],
          ["Fee-Based AUM Mix (%)", 50],
          ["Advisory Fees", 4000], // 4B / 5T = 8.0 bps
          ["Effective Advisory Fee Rate (%)", 0.08],
        ],
      },
    ]);
    const rEtf = runWealthBrokerageAudit({ xlsxModel: await parseXlsxBytes(etfBytes, "etf.xlsx") });
    expect(rEtf.failCount).toBe(0);
    expect(rEtf.checks.some((c) => c.accountKey === "WM_FEE_RATE_BPS_PROOF" && c.status === "PASS")).toBe(true);

    // RT69-07: Contiguous FY24 -> FY25 Average Sweep & Average Margin Loan Yield proofs
    const avgBalBytes = buildCleanXlsxBytes([
      {
        name: "Schwab_Avg_Bal",
        rows: [
          ["Charles Schwab ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Client Cash Sweep Balances", 250000, 200000], // FY25 avg = 225,000
          ["Client Cash Sweep NII", 7500, 6750], // 6750 / 225000 = 3.00%
          ["Client Cash Sweep Yield (%)", 0.03, 0.03],
          ["Margin Loan Receivables", 50000, 70000], // FY25 avg = 60,000
          ["Margin Loan Interest Income", 3000, 3900], // 3900 / 60000 = 6.50%
          ["Margin Loan Yield (%)", 0.06, 0.065],
        ],
      },
    ]);
    const rAvg = runWealthBrokerageAudit({ xlsxModel: await parseXlsxBytes(avgBalBytes, "avg.xlsx") });
    expect(rAvg.overallStatus).toBe("PASS");
    expect(rAvg.passCount).toBe(4);
  });

  test("RT69-08, RT69-09, RT69-10, RT69-11: Bid-Ask & Parent-Bank Footnotes accepted; Non-Fee-Based / Sub-Advisory / Operating Margin / Generic Mgmt Fee / Freight Brokerage rejected; negative P&L/yield domain guards", async () => {
    // RT69-08: IBKR Bid-Ask Spread Revenue + JPM Wealth footnote with Parent Bank CET1
    const ibkrBytes = buildCleanXlsxBytes([
      {
        name: "IBKR_BidAsk",
        rows: [
          ["Interactive Brokers Retail Brokerage ($ in millions, DARTs in thousands)"],
          ["Metric", "FY 2025"],
          ["DARTs", 2000],
          ["Trading Days", 252],
          ["Revenue per Trade", 4.0],
          ["Trading and Commission Revenue", 2016],
          ["Bid-Ask Spread Revenue", 120],
          ["Note: Parent Bank CET1 ratio is 15.3%"],
        ],
      },
    ]);
    const rIb = runWealthBrokerageAudit({ xlsxModel: await parseXlsxBytes(ibkrBytes, "ibkr.xlsx") });
    expect(rIb.overallStatus).toBe("PASS");

    // RT69-09: Non-Fee-Based Assets, Sub-Advisory Fees, Fee-Based NNA priority & Operating Margin vs Pre-Tax Margin
    const guardBytes = buildCleanXlsxBytes([
      {
        name: "MS_Label_Guards",
        rows: [
          ["Morgan Stanley Wealth ($ in millions, AUM in billions)"],
          ["Metric", "FY 2025"],
          ["Beginning AUM", 4000],
          ["Fee-Based Net New Assets", 100],
          ["Net New Assets", 200],
          ["Market Appreciation", 400],
          ["Ending AUM", 4600],
          ["Fee-Based Client Assets", 2760],
          ["Non-Fee-Based Client Assets", 1840],
          ["Fee-Based AUM Mix (%)", 0.6],
          ["Advisory Fees", 16000],
          ["Sub-Advisory Fees", 2000],
          ["Effective Advisory Fee Rate (bps)", 37.2], // 16B / 4.3T = 37.21 bps
          ["Total Wealth Management Revenue", 20000],
          ["Pre-Tax Operating Income", 5000],
          ["Operating Margin (%)", 0.3], // MUST NOT hijack PRETAX_MARGIN!
          ["Pre-Tax Operating Margin (%)", 0.25],
        ],
      },
    ]);
    const rGuard = runWealthBrokerageAudit({ xlsxModel: await parseXlsxBytes(guardBytes, "guard.xlsx") });
    expect(rGuard.overallStatus).toBe("PASS");
    expect(rGuard.passCount).toBe(4);

    // RT69-10: Negative advisory fees, sweep yield, margin yield & trading rev FAIL domain guards (never silent PASS!)
    const negBytes = buildCleanXlsxBytes([
      {
        name: "Neg_Wealth",
        rows: [
          ["Stressed Brokerage ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Advisory Fees", -500],
          ["Client Cash Sweep Balances", 10000],
          ["Client Cash Sweep NII", -200],
          ["Client Cash Sweep Yield (%)", -0.02],
          ["Margin Loan Receivables", 5000],
          ["Margin Loan Interest Income", -250],
          ["Margin Loan Yield (%)", -0.05],
          ["Trading and Commission Revenue", -100],
        ],
      },
    ]);
    const rNeg = runWealthBrokerageAudit({ xlsxModel: await parseXlsxBytes(negBytes, "neg_wm.xlsx") });
    expect(rNeg.overallStatus).toBe("FAIL");
    expect(rNeg.failCount).toBe(4);
    expect(rNeg.passCount).toBe(0);

    // RT69-11: Generic corporate Management Fees & Freight Brokerage MUST return INCOMPLETE
    const acmeBytes = buildCleanXlsxBytes([
      {
        name: "Acme_Mfg",
        rows: [
          ["Acme Manufacturing Corp ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Revenue", 1000],
          ["Management Fees", 20],
          ["Total Operating Expenses", 800],
          ["Pre-Tax Income", 200],
          ["Pre-Tax Margin (%)", 0.2],
        ],
      },
    ]);
    expect(runWealthBrokerageAudit({ xlsxModel: await parseXlsxBytes(acmeBytes, "acme.xlsx") }).overallStatus).toBe("INCOMPLETE");

    const freightBytes = buildCleanXlsxBytes([
      {
        name: "CH_Robinson",
        rows: [
          ["C.H. Robinson Freight Brokerage ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Revenue", 15000],
          ["Total Operating Expenses", 14000],
          ["Pre-Tax Income", 1000],
          ["Pre-Tax Margin (%)", 0.0667],
        ],
      },
    ]);
    expect(runWealthBrokerageAudit({ xlsxModel: await parseXlsxBytes(freightBytes, "freight.xlsx") }).overallStatus).toBe("INCOMPLETE");
  });

  test("RT69-12, RT69-13, RT69-14, RT69-16: Real 10-K labels (UBS Invested Assets, BlackRock Base Fees, Schwab DATs/Bank Deposit Account Fees, MS Transactional Rev), 61-day Q1 DARTs tolerance, explicit quarter-end date annualization & Deal-Room cascade dedup", async () => {
    // RT69-12: Real-world 10-K labels (UBS/BlackRock/Schwab/Morgan Stanley)
    const real10kBytes = buildCleanXlsxBytes([
      {
        name: "UBS_Schwab_10K",
        rows: [
          ["UBS Wealth & Schwab 10-K ($ in millions, Invested Assets in billions, DATs in thousands)"],
          ["Metric", "Mar 31, 2025", "Jun 30, 2025"], // Explicit quarter-end dates -> 3 months inferred!
          ["Beginning Invested Assets", 4000, 4150],
          ["Net New Fee-Generating Assets", 50, 60],
          ["Market Appreciation", 100, 90],
          ["Ending Invested Assets", 4150, 4300],
          ["Base Fees", 3500, 3600], // Q2: 3.6B*4 / 4.225T = 34.08 bps
          ["Effective Advisory Fee Rate (bps)", 34.4, 34.1],
          ["Client Cash Sweep Balances", 200000, 200000],
          ["Bank Deposit Account Fees", 1500, 1500], // Annualized 6000 / 200000 = 3.00%
          ["Client Cash Sweep Yield (%)", 0.03, 0.03],
          ["Daily Average Trades (DATs)", 2000, 2000],
          ["Revenue per Trade", 4.5, 4.5],
          ["Transactional Revenues", 549, 558], // 61 trading days Q1 (2M*61*4.5=549M), 62 days Q2 (2M*62*4.5=558M)!
        ],
      },
    ]);
    const r10k = runWealthBrokerageAudit({ xlsxModel: await parseXlsxBytes(real10kBytes, "real10k.xlsx") });
    expect(r10k.overallStatus).toBe("PASS");
    expect(r10k.schedule[0]!.monthsInPeriod).toBe(3);
    expect(r10k.schedule[1]!.monthsInPeriod).toBe(3);
    expect(r10k.checks.filter((c) => c.accountKey === "WM_DARTS_REV_PROOF" && c.status === "PASS").length).toBe(2);

    // RT69-16: Deal-Room dedups WM_PRETAX_BRIDGE_PROOF when WM_TOTAL_REV_BRIDGE_PROOF fails
    const casBytes = buildCleanXlsxBytes([
      {
        name: "WM_Cascade",
        rows: [
          ["Morgan Stanley Wealth ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Advisory Fees", 10000],
          ["Total Net Interest Income", 5000],
          ["Trading and Commission Revenue", 2000],
          ["Total Wealth Management Revenue", 18000], // BREAK (+1000 plug)
          ["Total Operating Expenses", 12000],
          ["Pre-Tax Operating Income", 5000], // Cascades from Total Revenue break!
          ["Pre-Tax Operating Margin (%)", 0.2778],
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(casBytes, "cas.xlsx") });
    const wmFlags = dr.redFlags.filter((f) => f.pillar === "WEALTH_BROKERAGE");
    expect(wmFlags.some((f) => f.priority === "CRITICAL")).toBe(true);
    expect(wmFlags.some((f) => f.priority === "HIGH" && f.title.includes("Pre-Tax Operating Income Bridge"))).toBe(true);
  });
});
