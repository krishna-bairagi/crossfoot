import { describe, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import {
  buildBankCapitalAuditMemoMarkdown,
  runBankCapitalAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportBankCapitalAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot Round 54 Red-Team Regression Suite (RT54-01 .. RT54-18)", () => {
  test("RT54-01, RT54-02, RT54-03, RT54-04: Separate SLR vs Tier 1 Leverage, strict Total Loans HFI anchor, no 'Car Loans'->CAR collision, reject Minimum/Buffer/Target rows & match CET1 Risk-Based Capital Ratio", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "JPM_Pillar3",
        rows: [
          ["Basel III / FFIEC Call Report Disclosure ($B)", "FY 2025"],
          ["CET1 Capital", 240],
          ["Additional Tier 1 Capital", 25],
          ["Tier 1 Capital", 265],
          ["Tier 2 Capital", 35],
          ["Total Regulatory Capital", 300],
          ["Risk-Weighted Assets (RWA)", 1600],
          ["Average Total Consolidated Assets", 3500],
          ["Total Leverage Exposure", 4400],
          ["Minimum CET1 Ratio", "4.50%"],
          ["CET1 Capital Conservation Buffer", "2.50%"],
          ["CET1 Risk-Based Capital Ratio", "15.00%"],
          ["Supplementary Leverage Ratio (SLR)", "6.02%"],
          ["Tier 1 Leverage Ratio", "7.57%"],
          ["Car Loans", 50],
          ["Total RBC Ratio", "18.75%"],
          ["Commercial and Industrial Loans", 400],
          ["Loans Held for Sale", 30],
          ["Interest and Fees on Loans", 60],
          ["Total Loans Held for Investment", 1300],
          ["Total Deposits", 2400],
          ["Loan-to-Deposit Ratio", "54.17%"],
          ["Non-Performing Loans", 13],
          ["NPL Ratio", "1.00%"],
        ],
      },
    ]);
    const rep = runBankCapitalAudit({ xlsxModel: await parseXlsxBytes(bytes, "jpm_p3.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.checks.some((c) => c.accountKey === "BANK_CET1_RATIO_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "BANK_TIER1_LEVERAGE_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "BANK_SLR_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "BANK_TOTAL_RBC_RATIO_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "BANK_LDR_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "BANK_NPL_RATIO_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.metrics.latestSlr).toBeCloseTo(0.0602, 4);
  });

  test("RT54-05, RT54-06: Sub-line exclusions, primary Total priority, NII after Provision excluded, separate FTE NII for NIM & plural Total Net Revenues", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Bank_Earnings",
        rows: [
          ["FFIEC Bank Earnings Schedule ($M)", "FY 2025"],
          ["Interest Income on Loans", 8000],
          ["Total Interest Income", 15000],
          ["Interest Expense on Deposits", 3000],
          ["Total Interest Expense", 5000],
          ["Net Interest Income", 10000],
          ["Net Interest Income (FTE)", 10400],
          ["Net Interest Income after Provision for Credit Losses", 9000],
          ["Average Earning Assets", 320000],
          ["Net Interest Margin (FTE)", "3.25%"],
          ["Investment Banking Fee Income", 1500],
          ["Total Non-Interest Income", 6000],
          ["Total Net Revenues", 16000],
          ["Salaries (Non-Interest Expense)", 4000],
          ["Total Non-Interest Expense", 9600],
          ["PPNR", 6400],
          ["Efficiency Ratio", "60.00%"],
          ["Allowance for Credit Losses on Unfunded Commitments", 100],
          ["Total Allowance for Credit Losses", 1500],
          ["Non-Performing Loans", 1000],
          ["NPL Coverage Ratio", "150.00%"],
        ],
      },
    ]);
    const rep = runBankCapitalAudit({ xlsxModel: await parseXlsxBytes(bytes, "bank_earn.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.checks.some((c) => c.accountKey === "BANK_NII_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "BANK_NIM_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "BANK_TOTAL_REV_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "BANK_PPNR_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "BANK_EFFICIENCY_RATIO_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "BANK_NPL_COVERAGE_PROOF" && c.status === "PASS")).toBe(true);
  });

  test("RT54-07, RT54-08, RT54-09, RT54-14: EBA CRR 3.0% Leverage floor, curly apostrophe + separate Goodwill/Other Intangibles + Tangible Assets proof, complete domain guards, small $B denominator & >1000% NPL Coverage", async () => {
    // RT54-07 + RT54-08 + RT54-09 (small NPL in $B) + RT54-14 (1200% unformatted NPL Coverage)
    const ebaBytes = buildCleanXlsxBytes([
      {
        name: "EBA_CRR_Bank",
        rows: [
          ["EBA CRR Basel III Disclosure (GBP in billions)", "FY 2025"],
          ["Tier 1 Capital", 45],
          ["Leverage Exposure", 1000],
          ["Tier 1 Leverage Ratio", "4.50%"],
          ["Common Stockholders\u2019 Equity", 60],
          ["Goodwill", 8],
          ["Other Intangible Assets", 2],
          ["Tangible Common Equity (TCE)", 50],
          ["Total Assets", 1010],
          ["Tangible Assets", 1000],
          ["TCE / TA", "5.00%"],
          ["Non-Performing Loans", 0.008],
          ["Allowance for Credit Losses", 0.096],
          ["NPL Reserve Coverage Ratio", 1200],
        ],
      },
    ]);
    const ebaRep = runBankCapitalAudit({ xlsxModel: await parseXlsxBytes(ebaBytes, "eba.xlsx") });
    expect(ebaRep.overallStatus).toBe("PASS");
    expect(ebaRep.warningCount).toBe(0);
    expect(ebaRep.failCount).toBe(0);
    expect(ebaRep.checks.some((c) => c.accountKey === "BANK_TCE_PROOF" && c.status === "PASS")).toBe(true);
    expect(ebaRep.checks.some((c) => c.accountKey === "BANK_TANGIBLE_ASSETS_PROOF" && c.status === "PASS")).toBe(true);
    expect(ebaRep.checks.some((c) => c.accountKey === "BANK_NPL_COVERAGE_PROOF" && c.status === "PASS")).toBe(true);

    // RT54-09: Domain guards catch negative Loans/ASF & zero Deposits/Tangible Assets/RSF/Net Cash Outflows
    const badDom = buildCleanXlsxBytes([
      {
        name: "BadDomain",
        rows: [
          ["Basel III Bank ($M)", "FY 2025"],
          ["CET1 Capital", 100],
          ["Total Loans", -5000],
          ["Total Deposits", 0],
          ["Tangible Assets", 0],
          ["30-Day Net Cash Outflows", 0],
          ["Available Stable Funding", -2000],
          ["Required Stable Funding", 0],
        ],
      },
    ]);
    const domRep = runBankCapitalAudit({ xlsxModel: await parseXlsxBytes(badDom, "bad_dom.xlsx") });
    expect(domRep.overallStatus).toBe("FAIL");
    expect(domRep.failCount).toBe(6);
  });

  test("RT54-10, RT54-11, RT54-15: Section money scale reset on actual USD, localScale in tol, comparative FY+Q1 bare dates no 4x mis-annualization, 9M/6M/3M/1H/YTD headers & SaaS sheet rejected", async () => {
    // RT54-10: section scale reset + row-level localScale in moneyTol
    const secBytes = buildCleanXlsxBytes([
      {
        name: "ScaleReset",
        rows: [
          ["Basel III Summary", "FY 2025"],
          ["Section A ($ in billions)", ""],
          ["CET1 Capital", 30],
          ["", ""],
          ["Section B (actual USD)", ""],
          ["Additional Tier 1 Capital", 10000000000],
          ["Tier 1 Capital", 40000000000],
        ],
      },
    ]);
    const secRep = runBankCapitalAudit({ xlsxModel: await parseXlsxBytes(secBytes, "sec.xlsx") });
    expect(secRep.overallStatus).toBe("PASS");
    expect(secRep.schedule[0]!.tier1Capital).toBe(40e9);

    const localScaleBytes = buildCleanXlsxBytes([
      {
        name: "LocalScale",
        rows: [
          ["Basel III Bank", "FY 2025"],
          ["CET1 Capital ($M)", 100.01],
          ["Additional Tier 1 Capital ($M)", 20.01],
          ["Tier 1 Capital ($M)", 120.03], // within 0.01M rounding tol!
        ],
      },
    ]);
    const localRep = runBankCapitalAudit({ xlsxModel: await parseXlsxBytes(localScaleBytes, "loc.xlsx") });
    expect(localRep.overallStatus).toBe("PASS");

    // RT54-11: Comparative bare dates Dec 31, 2024 + Mar 31, 2025 do NOT 4x mis-annualize FY 2024; 9M/1H/YTD parse cleanly
    const compBytes = buildCleanXlsxBytes([
      {
        name: "CompBank",
        rows: [
          ["FFIEC Bank ($M)", "Dec 31, 2024", "Mar 31, 2025", "9M 2025", "1H 2025", "Q3 2025 YTD"],
          ["Net Interest Income", 1000, 1000, 750, 500, 750],
          ["Average Earning Assets", 30000, 30000, 30000, 30000, 30000],
          ["NIM", "3.33%", "3.33%", "3.33%", "3.33%", "3.33%"],
        ],
      },
    ]);
    const compRep = runBankCapitalAudit({ xlsxModel: await parseXlsxBytes(compBytes, "comp.xlsx") });
    expect(compRep.overallStatus).toBe("PASS");
    expect(compRep.schedule.length).toBe(5);
    expect(compRep.passCount).toBe(5);

    // RT54-15: Non-bank SaaS sheet with Efficiency Ratio does NOT trigger bank audit
    const saasBytes = buildCleanXlsxBytes([
      {
        name: "SaaS Metrics",
        rows: [
          ["SaaS Unit Economics ($M)", "FY 2025"],
          ["Total Revenue", 100],
          ["Efficiency Analysis", ""],
          ["Operating Expenses", 60],
          ["Efficiency Ratio", "60.00%"],
        ],
      },
    ]);
    expect(runBankCapitalAudit({ xlsxModel: await parseXlsxBytes(saasBytes, "saas.xlsx") }).overallStatus).toBe("INCOMPLETE");
  });

  test("RT54-12, RT54-16, RT54-17: Deal-Room cascade dedup ($B tol + omitted Total Revenue NII->PPNR/Eff), TOTAL_REVENUE error halt, complete watch refs, fallback latest* metrics, independent memo bullets & 48-col export", async () => {
    // RT54-12: Omitted Total Revenue + single NII error -> 1 CRITICAL + 2 HIGH (score 76!)
    const niiOnlyBytes = buildCleanXlsxBytes([
      {
        name: "NiiCascade",
        rows: [
          ["Basel III Bank ($B)", "FY 2025"],
          ["Total Interest Income", 100],
          ["Total Interest Expense", 40],
          ["Net Interest Income", 62], // +2B error (true = 60B)
          ["Total Non-Interest Income", 40],
          ["Total Non-Interest Expense", 50],
          ["PPNR", 50], // True PPNR = 60+40-50 = 50 (fails vs 62+40-50=52 -> cascading!)
          ["Efficiency Ratio", "50.00%"], // True Eff = 50/100 = 50% (fails vs 50/102=49.02% -> cascading!)
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(niiOnlyBytes, "nii_cas.xlsx") });
    const bankPillar = dr.pillars.find((p) => p.id === "BANK_BASEL3_CAPITAL")!;
    expect(bankPillar.score).toBe(76);
    const bankFlags = dr.redFlags.filter((f) => f.pillar === "BANK_BASEL3_CAPITAL");
    expect(bankFlags.filter((f) => f.priority === "CRITICAL").length).toBe(1);
    expect(bankFlags.filter((f) => f.priority === "HIGH").length).toBe(2);

    // RT54-16: TOTAL_REVENUE error halts PPNR/Efficiency fallback + fallback latest* metrics + independent memo bullets
    const errAndFallback = buildCleanXlsxBytes([
      {
        name: "ErrFallback",
        rows: [
          ["Basel III Bank ($M)", "FY 2025"],
          ["CET1 Capital", 500],
          ["Net Interest Income", 200],
          ["Average Earning Assets", 20000], // NIM = 1.00% < 2.25% AMBER + fallback latestNim = 1.00%
          ["Total Non-Interest Income", 100],
          ["Total Revenue", { formula: "=1/0" }], // #DIV/0! MUST halt PPNR & Efficiency fallback!
          ["Total Non-Interest Expense", 150],
          ["PPNR", 150],
          ["Efficiency Ratio", "50.00%"],
          ["HQLA", 8000],
          ["30-Day Net Cash Outflows", 10000], // LCR = 80% < 100% AMBER + fallback latestLcr = 80%
          ["Total Loans", 10000],
          ["Non-Performing Loans", 300], // NPL = 3.00% > 2.0% AMBER + fallback latestNplRatio = 3.00%
        ],
      },
    ]);
    const rep = runBankCapitalAudit({ xlsxModel: await parseXlsxBytes(errAndFallback, "ef.xlsx") });
    expect(rep.checks.some((c) => c.accountKey === "TOTAL_REVENUE_ERR")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "BANK_PPNR_PROOF")).toBe(false);
    expect(rep.checks.some((c) => c.accountKey === "BANK_EFFICIENCY_RATIO_PROOF")).toBe(false);
    expect(rep.metrics.latestLcr).toBeCloseTo(0.8, 4);
    expect(rep.metrics.latestNim).toBeCloseTo(0.01, 4);
    expect(rep.metrics.latestNplRatio).toBeCloseTo(0.03, 4);
    const liqWatch = rep.checks.find((c) => c.accountKey === "BANK_LIQUIDITY_WATCH")!;
    expect(liqWatch.refs.some((r) => /outflows/i.test(r.label ?? ""))).toBe(true);
    const memo = buildBankCapitalAuditMemoMarkdown(rep);
    expect(memo).toContain("$500.00M");
    expect(memo).toContain("NPL Ratio 3.00%");

    // 48-col exporter round-trip
    const expWb = await parseXlsxBytes(exportBankCapitalAuditXlsx(rep), "exp48.xlsx");
    expect(expWb.sheets.find((s) => s.name === "_Crossfoot_Bank_Sched")!.colCount).toBe(48);

    // RT54-17: stale 40-pillar comment updated to 42-pillar
    const dealRoomSrc = readFileSync(join(process.cwd(), "packages/core/src/dealRoom.ts"), "utf8");
    expect(dealRoomSrc).toMatch(/full (?:4[2-9]|[5-9]\d)-pillar/);
  });

  test("RT54-13 & RT54-18: Uniform empty_arg -> #VALUE! across all LEGACY.* variadic math handlers while keeping Excel SUMSQ/GCD/LCM/MULTINOMIAL parity", () => {
    const ctx = { currentSheet: "S1", getCellValue: () => ({ status: "OK" as const, value: null }) };
    expect(evaluateFormula("=LEGACY.SUMSQ(3,,4)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.GCD(48,,180)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.LCM(12,,18)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.MULTINOMIAL(2,,3)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    // Excel standard functions keep empty_arg -> 0 parity!
    expect(evaluateFormula("=SUMSQ(3,,4)", ctx).value).toBe(25);
    expect(evaluateFormula("=GCD(48,,180)", ctx).value).toBe(12);
    expect(evaluateFormula("=LCM(12,,18)", ctx).value).toBe(0);
    expect(evaluateFormula("=MULTINOMIAL(2,,3)", ctx).value).toBe(10);
    // RT54-13: Oracle test has zero duplicate B769/B771 rows
    const oracleSrc = readFileSync(join(process.cwd(), "tests/oracle/libreoffice_xlsx_oracle.test.ts"), "utf8");
    expect(oracleSrc).toContain("MULTINOMIAL_3_2_1");
    expect(oracleSrc).toContain("FACTDOUBLE_11");
    expect(oracleSrc).toMatch(/(?:7[7-9]\d|[89]\d\d|\d{4}) oracle rows \(B2\.\.B(?:7[7-9]\d|[89]\d\d|\d{4})\)/);
  });
});
