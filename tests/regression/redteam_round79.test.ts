import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  buildPrivateCreditBdcAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runPrivateCreditBdcAudit,
} from "../../packages/core/src/index.ts";
import { buildCleanXlsxBytes, evaluateFormula, parseXlsxBytes } from "../../packages/xlsx/src/index.ts";

describe("Round 79 Red-Team Regression Suite (RT79-01 .. RT79-20)", () => {
  test("RT79-01 & RT79-07 & RT79-18: SEC 10-K split fees (Base + Part I + negative Part II reversal + Admin + G&A + Excise Tax) + split income rows + summary Total OpEx", async () => {
    // 1. Split 10-K fees with negative capital-gains incentive fee reversal (-15) & split income rows
    const split10k = buildCleanXlsxBytes([
      {
        name: "ARCC_10K_Split",
        rows: [
          ["Ares Capital Corp (ARCC) — 1940 Act BDC ($ in millions)"],
          ["Line Item", "FY 2025"],
          ["Total Interest Income ($M)", 2860],
          ["Dividend Income ($M)", 160],
          ["Capital Structuring Fee Income ($M)", 80],
          ["Total Investment Income ($M)", 3100],
          ["Interest and Credit Facility Expenses ($M)", 740],
          ["Base Management Fees ($M)", 390],
          ["Income-Based Incentive Fees ($M)", 285],
          ["Capital Gains Incentive Fees ($M)", -15], // Negative reversal reduces expenses!
          ["Administration Fees ($M)", 30],
          ["General and Administrative Expenses ($M)", 50],
          ["Excise Tax Expense ($M)", 40],
          ["Net Investment Income (NII) ($M)", 1580], // 3100 - (740 + 390 + 285 - 15 + 30 + 50 + 40) = 3100 - 1520 = 1580
          ["1940 Act Asset Coverage Ratio (%)", 1.95],
        ],
      },
    ]);
    const r1 = runPrivateCreditBdcAudit({ xlsxModel: await parseXlsxBytes(split10k, "arcc_split.xlsx") });
    expect(r1.overallStatus).toBe("PASS");
    expect(r1.checks.find((c) => c.accountKey === "BDC_INCOME_MIX_PROOF")?.status).toBe("PASS");
    expect(r1.checks.find((c) => c.accountKey === "BDC_NII_BRIDGE_PROOF")?.status).toBe("PASS");
    expect(r1.schedule[0]?.effectiveTotalExpenses).toBeCloseTo(1520e6, -2);
    expect(r1.schedule[0]?.expenseSignMode).toBe("POSITIVE");

    // 2. Summary Total Operating Expenses only
    const summaryOpex = buildCleanXlsxBytes([
      {
        name: "BXSL_Summary",
        rows: [
          ["Blackstone Secured Lending (BXSL) — BDC ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Investment Income ($M)", 1260],
          ["Total Operating Expenses ($M)", 560],
          ["Net Investment Income ($M)", 700],
          ["1940 Act Asset Coverage Ratio (%)", 1.90],
        ],
      },
    ]);
    const r2 = runPrivateCreditBdcAudit({ xlsxModel: await parseXlsxBytes(summaryOpex, "bxsl_sum.xlsx") });
    expect(r2.overallStatus).toBe("PASS");
    expect(r2.checks.find((c) => c.accountKey === "BDC_NII_BRIDGE_PROOF")?.status).toBe("PASS");
  });

  test("RT79-02: Zero cross-sector false positives on Commercial Banks (CET1/Net Interest Income), PE/VC (TVPI/MOIC), Insurance (Combined Ratio), mREITs (FFO), Consumer Cards (30+ DPD) & Closed-End Equity Funds", async () => {
    const bankBytes = buildCleanXlsxBytes([
      {
        name: "CommercialBank",
        rows: [
          ["JPMorgan Chase — Bank Call Report ($ in millions)"],
          ["Metric", "FY 2025"],
          ["CET1 Ratio (%)", 0.15],
          ["Net Interest Income (NII) ($M)", 90000],
          ["Non-Accrual Loans at Cost ($M)", 4500],
          ["Total Debt ($M)", 400000],
        ],
      },
    ]);
    const peBytes = buildCleanXlsxBytes([
      {
        name: "BuyoutFundIV",
        rows: [
          ["Summit Equity Partners Fund IV ($ in millions)"],
          ["Metric", "FY 2025"],
          ["TVPI (x)", 1.85],
          ["MOIC (x)", 2.1],
          ["Carried Interest ($M)", 240],
          ["Total Investment Income ($M)", 120],
          ["Net Investment Income ($M)", 90],
        ],
      },
    ]);
    const cefBytes = buildCleanXlsxBytes([
      {
        name: "CEF_Equity",
        rows: [
          ["Global Equity Closed-End Fund ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Investment Income ($M)", 180],
          ["Net Investment Income ($M)", 140],
          ["Total Net Assets (NAV) ($M)", 3200],
          ["Ending Common Shares Outstanding (M)", 160],
          ["NAV per Share ($)", 20.0],
        ],
      },
    ]);
    const mreitBytes = buildCleanXlsxBytes([
      {
        name: "MortgageREIT",
        rows: [
          ["Annaly Capital Mortgage REIT ($ in millions)"],
          ["Metric", "FY 2025"],
          ["FFO ($M)", 950],
          ["AFFO ($M)", 910],
          ["Net Investment Income ($M)", 880],
          ["Total Debt ($M)", 65000],
        ],
      },
    ]);
    const insBytes = buildCleanXlsxBytes([
      {
        name: "PC_Insurance",
        rows: [
          ["Chubb Property & Casualty ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Combined Ratio (%)", 0.87],
          ["Total Investment Income ($M)", 6000],
          ["Net Investment Income ($M)", 5800],
        ],
      },
    ]);
    const cardBytes = buildCleanXlsxBytes([
      {
        name: "CardIssuer",
        rows: [
          ["Capital One Credit Card Issuer ($ in millions)"],
          ["Metric", "FY 2025"],
          ["30+ DPD Rate (%)", 0.04],
          ["Merchant Discount Rate (MDR) (%)", 0.022],
          ["Non-Accrual Loans at Cost ($M)", 900],
        ],
      },
    ]);

    for (const [name, bytes] of [
      ["bank.xlsx", bankBytes],
      ["pe.xlsx", peBytes],
      ["cef.xlsx", cefBytes],
      ["mreit.xlsx", mreitBytes],
      ["ins.xlsx", insBytes],
      ["card.xlsx", cardBytes],
    ] as const) {
      const rep = runPrivateCreditBdcAudit({ xlsxModel: await parseXlsxBytes(bytes, name) });
      expect(rep.overallStatus).toBe("INCOMPLETE");
      expect(rep.checks.length).toBe(0);
    }
  });

  test("RT79-03: Mixed-format percentage sheets (AssetCov=185 with PIK=0.08; 1.85x with PIK=8.0; Non-Accrual=1.2 in (1.0,1.5] dead zone)", async () => {
    const mixed1 = buildCleanXlsxBytes([
      {
        name: "MixedBDC1",
        rows: [
          ["Direct Lending BDC ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Cash Interest Income ($M)", 920],
          ["PIK Interest Income ($M)", 80],
          ["Total Investment Income ($M)", 1000],
          ["PIK Income Share (%)", 0.08], // decimal
          ["Total Net Assets (NAV) ($M)", 4250],
          ["Total Debt ($M)", 5000],
          ["1940 Act Asset Coverage Ratio (%)", 185], // whole-percent!
        ],
      },
    ]);
    const r1 = runPrivateCreditBdcAudit({ xlsxModel: await parseXlsxBytes(mixed1, "mixed1.xlsx") });
    expect(r1.overallStatus).toBe("PASS");
    expect(r1.metrics.latestPikSharePct).toBeCloseTo(0.08, 4);
    expect(r1.metrics.latestAssetCoveragePct).toBeCloseTo(1.85, 4);

    const mixed2 = buildCleanXlsxBytes([
      {
        name: "MixedBDC2",
        rows: [
          ["Direct Lending BDC ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Ending Portfolio Amortized Cost ($M)", 10000],
          ["Non-Accrual Loans at Amortized Cost ($M)", 120],
          ["Non-Accrual % at Cost (%)", 1.2], // 1.2% in former (1.0, 1.5] dead zone!
          ["Cash Interest Income ($M)", 920],
          ["PIK Interest Income ($M)", 80],
          ["Total Investment Income ($M)", 1000],
          ["PIK Income Share (%)", 8.0],
          ["Total Net Assets (NAV) ($M)", 4250],
          ["Total Debt ($M)", 5000],
          ["1940 Act Asset Coverage Ratio (%)", "1.85x"], // multiple-x string must NOT vote as decimal %!
        ],
      },
    ]);
    const r2 = runPrivateCreditBdcAudit({ xlsxModel: await parseXlsxBytes(mixed2, "mixed2.xlsx") });
    expect(r2.overallStatus).toBe("PASS");
    expect(r2.metrics.latestNonAccrualCostPct).toBeCloseTo(0.012, 4);
    expect(r2.metrics.latestPikSharePct).toBeCloseTo(0.08, 4);
    expect(r2.metrics.latestAssetCoveragePct).toBeCloseTo(1.85, 4);
  });

  test("RT79-04, RT79-05, RT79-06, RT79-08, RT79-09 & RT79-13: SEC 10-K portfolio comma/cost-paren labels, split realized/unrealized gains, Non-Accrual parenthetical %, Debt net of issuance costs, Regular vs Supplemental/Total Div priority, unparenthesized Amounts in $ millions & Net-of-cash D/E exclusion", async () => {
    const sec10k = buildCleanXlsxBytes([
      {
        name: "SEC_10K_BDC",
        rows: [
          ["Main Street Capital — 1940 Act BDC — Amounts in $ millions"],
          ["Line Item", "FY 2025"],
          ["Beginning Investments, at fair value", 20000],
          ["Gross Investment Fundings", 5000],
          ["Investments sold and repaid", 3500],
          ["Net realized gains (losses)", 120],
          ["Net change in unrealized appreciation (depreciation)", 80],
          ["Total investments at fair value (amortized cost $21,500)", 21700],
          ["Investments, at amortized cost", 21500],
          ["Portfolio Fair Value / Cost (%)", 21700 / 21500],
          ["Non-accrual loans at amortized cost", 215],
          ["Non-accrual loans (% of total investments at cost)", 0.01],
          ["Non-accrual loans at fair value", 130.2],
          ["Non-accrual loans (at fair value) (%)", 130.2 / 21700],
          ["NII per Diluted Share ($)", 2.20],
          ["Regular Dividends Declared per Share ($)", 1.92],
          ["Supplemental Dividends per Share ($)", 0.20],
          ["Total Dividends Declared per Share ($)", 2.12],
          ["NII Dividend Coverage (%)", 2.20 / 1.92], // Must use Regular $1.92, not Total $2.12 or Supplemental $0.20!
          ["Total Net Assets (NAV)", 10000],
          ["Total debt, net of unamortized debt issuance costs ($M)", 11000],
          ["Debt-to-Equity (net of cash)", 0.95], // Excluded!
          ["Regulatory Debt-to-Equity", 1.10],
          ["1940 Act Asset Coverage Ratio (%)", (10000 + 11000) / 11000],
        ],
      },
    ]);
    const rep = runPrivateCreditBdcAudit({ xlsxModel: await parseXlsxBytes(sec10k, "sec_10k.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.checks.find((c) => c.accountKey === "BDC_PORTFOLIO_ROLLFORWARD_PROOF")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.accountKey === "BDC_FV_TO_COST_PROOF")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.accountKey === "BDC_NON_ACCRUAL_COST_PROOF")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.accountKey === "BDC_NON_ACCRUAL_FV_PROOF")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.accountKey === "BDC_DIV_COVERAGE_PROOF")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.accountKey === "BDC_DEBT_TO_EQUITY_PROOF")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.accountKey === "BDC_ASSET_COVERAGE_PROOF")?.status).toBe("PASS");
    expect(rep.metrics.latestPortfolioFv).toBe(21700e6);
    expect(rep.schedule[0]?.divPerShare).toBe(1.92);
    expect(rep.metrics.latestDebtToEquity).toBe(1.1);
  });

  test("RT79-10, RT79-14, RT79-15 & RT79-16: DivCov currency mismatch, $0 dividend no false warning, omitted Net Gain/Loss + Core NII warnings, and Watch max(reported, computed) anti-masking", async () => {
    const ccyMismatch = buildCleanXlsxBytes([
      {
        name: "BdcCcyDiv",
        rows: [
          ["European Direct Lending BDC"],
          ["Metric", "FY 2025"],
          ["NII per Diluted Share (EUR)", "€2.00"],
          ["Regular Dividends Declared per Share (USD)", "$1.80"],
          ["NII Dividend Coverage (%)", 1.111],
          ["1940 Act Asset Coverage Ratio (%)", 1.85],
        ],
      },
    ]);
    const rCcy = runPrivateCreditBdcAudit({ xlsxModel: await parseXlsxBytes(ccyMismatch, "ccy_div.xlsx") });
    expect(rCcy.checks.some((c) => c.accountKey === "BDC_CURRENCY_MISMATCH" && c.label.includes("Dividend Coverage"))).toBe(true);

    // RT79-14 ($0 dividend) + RT79-15 (missing gain/loss & Core NII warning) + RT79-16 (masked PIK & Non-Accrual watches!)
    const edgeBdc = buildCleanXlsxBytes([
      {
        name: "EdgeBDC",
        rows: [
          ["Direct Lending BDC ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning Portfolio Fair Value ($M)", 10000],
          ["Gross Investment Fundings ($M)", 2000],
          ["Sales and Repayments ($M)", 1500],
          ["Ending Portfolio Fair Value ($M)", 10700], // +200 implied gain, no gain row -> warn & skip!
          ["Ending Portfolio Amortized Cost ($M)", 10000],
          ["Cash Interest Income ($M)", 850],
          ["PIK Interest Income ($M)", 150], // True PIK = 15% > 10%
          ["Total Investment Income ($M)", 1000],
          ["PIK Income Share (%)", 0.05], // Stale/wrong reported 5% MUST NOT mask 15% watch!
          ["Interest Expense ($M)", 300],
          ["Core Net Investment Income ($M)", 700], // Non-GAAP Core NII bridged vs GAAP -> methodology warning
          ["Regular Dividends Declared per Share ($)", 0],
          ["NII Dividend Coverage (%)", 0], // $0 dividend MUST NOT trigger weak coverage watch!
          ["Non-Accrual Loans at Amortized Cost ($M)", 450], // True = 4.5% > 3%
          ["Non-Accrual % at Cost (%)", 0.01], // Stale/wrong 1% MUST NOT mask 4.5% watch!
          ["1940 Act Asset Coverage Ratio (%)", 1.9],
        ],
      },
    ]);
    const rEdge = runPrivateCreditBdcAudit({ xlsxModel: await parseXlsxBytes(edgeBdc, "edge_bdc.xlsx") });
    expect(rEdge.checks.some((c) => c.accountKey === "BDC_PORTFOLIO_ROLLFORWARD_PROOF")).toBe(false);
    expect(rEdge.warnings.some((w) => w.includes("Net Realized/Unrealized Gains"))).toBe(true);
    expect(rEdge.warnings.some((w) => w.includes("Non-GAAP/Core NII"))).toBe(true);
    expect(rEdge.checks.some((c) => c.accountKey === "BDC_WATCH_WEAK_DIV_COVERAGE")).toBe(false);
    expect(rEdge.checks.some((c) => c.accountKey === "BDC_WATCH_HIGH_PIK" && c.status === "WARNING")).toBe(true);
    expect(rEdge.checks.some((c) => c.accountKey === "BDC_WATCH_HIGH_NON_ACCRUAL" && c.status === "WARNING")).toBe(true);
  });

  test("RT79-11 & RT79-17: Direct scalar coercion/errors in SUM/AVERAGE/COUNT/MIN/MAX, COUNTA('') === 1 & clean error return, and COUNTBLANK circular reference propagation", () => {
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: (_s: string, col: number, row: number) => {
        if (col === 1 && row === 1) return { status: "ERROR" as const, errorCode: "#REF!", reason: "Circular reference detected at Sheet1!A1" };
        if (col === 2 && row === 1) return { status: "ERROR" as const, errorCode: "#DIV/0!" };
        return { status: "OK" as const, value: null };
      },
    };
    expect(evaluateFormula('=LEGACY.SUM(1,"5",TRUE)', ctx)).toEqual({ status: "OK", value: 7 });
    expect(evaluateFormula('=LEGACY.SUM(1,"abc")', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.AVERAGE(2,"4",FALSE)', ctx)).toEqual({ status: "OK", value: 2 });
    expect(evaluateFormula('=LEGACY.AVERAGE(2,"abc")', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.COUNT(1,"5",TRUE,"abc")', ctx)).toEqual({ status: "OK", value: 3 });
    expect(evaluateFormula('=LEGACY.MIN("10",TRUE,5)', ctx)).toEqual({ status: "OK", value: 1 });
    expect(evaluateFormula('=LEGACY.MAX("10",TRUE,"abc")', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.COUNTA("")', ctx)).toEqual({ status: "OK", value: 1 });
    const errCountA = evaluateFormula("=LEGACY.COUNTA(B1)", ctx);
    expect(errCountA.status).toBe("ERROR");
    expect("values" in errCountA).toBe(false);
    // Circular reference propagates in COUNTBLANK (both single ref & range), while normal #DIV/0! is non-blank (0)
    expect(evaluateFormula("=LEGACY.COUNTBLANK(A1)", ctx).status).toBe("ERROR");
    expect(evaluateFormula("=LEGACY.COUNTBLANK(A1:B1)", ctx).status).toBe("ERROR");
    expect(evaluateFormula("=LEGACY.COUNTBLANK(B1)", ctx)).toEqual({ status: "OK", value: 0 });
  });

  test("RT79-12: Deal-Room Pillar 60 deduplicates shared-root-cause Total Debt (D/E -> AssetCov) & Total NAV (NAV/sh -> D/E & AssetCov) cascades", async () => {
    // Typo in Total Debt ($12,000 instead of $10,000) causes D/E and AssetCov to both fail from ONE root cause!
    const debtTypo = buildCleanXlsxBytes([
      {
        name: "BdcDebtTypo",
        rows: [
          ["Ares Capital Corp (ARCC) — 1940 Act BDC ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Net Assets (NAV) ($M)", 10000],
          ["Total Debt ($M)", 12000], // Typo! Ratios were computed on true debt $10,000
          ["Debt-to-Equity (x)", 1.0],
          ["1940 Act Asset Coverage Ratio (%)", 2.0],
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(debtTypo, "debt_typo.xlsx") });
    const bdcFlags = dr.redFlags.filter((f) => f.pillar === "PRIVATE_CREDIT_BDC");
    expect(bdcFlags.filter((f) => f.priority === "CRITICAL").length).toBe(1);
    expect(bdcFlags.filter((f) => f.priority === "HIGH").length).toBe(1);
  });

  test("RT79-19 & RT79-20: CLI rejects hex --materiality 0x10, memo renders Total Investment Income & index.html tooltip updated to 67-Pillar", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-rt79-"));
    try {
      const inPath = join(dir, "bdc.xlsx");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "OBDC",
            rows: [
              ["Blue Owl Capital Corp (OBDC) — 1940 Act BDC ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Total Investment Income ($M)", 1500],
              ["1940 Act Asset Coverage Ratio (%)", 1.85],
            ],
          },
        ]),
      );
      const hexRes = spawnSync("bun", ["run", "packages/cli/src/index.ts", "bdc", inPath, "--materiality", "0x10"], {
        encoding: "utf-8",
      });
      expect(hexRes.status).toBe(1);
      expect(hexRes.stderr).toContain("--materiality");

      const rep = runPrivateCreditBdcAudit({ xlsxModel: await parseXlsxBytes(readFileSync(inPath), "bdc.xlsx") });
      const memo = buildPrivateCreditBdcAuditMemoMarkdown(rep);
      expect(memo).toContain("Total Investment Income:");
      expect(memo).toContain("$1.50B");

      const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
      expect(html).toMatch(/Run Unified (?:6[7-9]|[7-9]\d)-Pillar Institutional IC Deal-Room Diligence Suite/);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
