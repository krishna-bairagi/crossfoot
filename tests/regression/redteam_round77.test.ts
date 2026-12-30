import { describe, expect, test } from "bun:test";
import {
  buildConsumerLendingAuditMemoMarkdown,
  runConsumerLendingAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportConsumerLendingAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot HISTORIC v8.7.0 — Round 77 Independent Staff Red-Team Regression Suite (RT77-01 .. RT77-19)", () => {
  test("RT77-01 & RT77-02: Non-Interest Expense never hijacks INTEREST_EXP; unprofitable Efficiency Ratio (1.65) never flips decimal sheet into whole-percent mode", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "COF_OpEx",
        rows: [
          ["Capital One Card Economics ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Loan Originations ($M)", 10000],
          ["Merchant Discount Rate (%)", 0.04],
          ["Merchant Network Revenue ($M)", 400],
          ["Ending Loan Receivables ($M)", 50000],
          ["30+ DPD Delinquent Loans ($M)", 2500],
          ["30+ Day Delinquency Rate (%)", 0.05],
          ["Funding Base ($M)", 100000],
          ["Interest Expense ($M)", 4500],
          ["Cost of Funds (%)", 0.045],
          ["Total Net Revenue ($M)", 12000],
          ["Total Non-Interest Expense ($M)", 19800],
          ["Efficiency Ratio (%)", 1.65],
        ],
      },
    ]);
    const rep = runConsumerLendingAudit({ xlsxModel: await parseXlsxBytes(xlsxBytes, "rt77_01_02.xlsx") });
    expect(rep.failCount).toBe(0);
    expect(rep.schedule[0]!.interestExpense).toBe(4500e6);
    expect(rep.schedule[0]!.nonIntOpex).toBe(19800e6);
    expect(rep.schedule[0]!.costOfFundsPct).toBeCloseTo(0.045, 5);
    expect(rep.schedule[0]!.mdrFeePct).toBeCloseTo(0.04, 5);
    expect(rep.schedule[0]!.delinq30Pct).toBeCloseTo(0.05, 5);
    expect(rep.schedule[0]!.efficiencyRatioPct).toBeCloseTo(1.65, 5);
    expect(rep.checks.some((c) => c.accountKey === "LEND_COF_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LEND_EFFICIENCY_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LEND_BNPL_MDR_PROOF" && c.status === "PASS")).toBe(true);
  });

  test("RT77-03, RT77-04 & RT77-08: END_LOANS rejects HFS/Sold/Count rows; trailing '%' labels match; US 10-K $(8,000) accounting negatives parse", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "CardRoll",
        rows: [
          ["Affirm Consumer Lending ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Number of Loans", 450000],
          ["Loans Held for Sale ($M)", 1500],
          ["Loans Sold ($M)", 4000],
          ["Beginning Loan Receivables ($M)", 20000],
          ["Loan Originations ($M)", 10000],
          ["Origination Fee %", 0.04],
          ["Origination Fee Revenue ($M)", 400],
          ["Principal Repayments ($M)", "$(8,000)"],
          ["Gross Principal Charge-Offs ($M)", 1000],
          ["Loans Held for Investment ($M)", 21000],
          ["30+ DPD Delinquent Loans ($M)", 840],
          ["30+ Day Delinquency %", 0.04],
          ["CECL Allowance for Credit Losses ($M)", 1680],
          ["ACL %", 0.08],
        ],
      },
    ]);
    const rep = runConsumerLendingAudit({ xlsxModel: await parseXlsxBytes(xlsxBytes, "rt77_03_04_08.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.schedule[0]!.endLoans).toBe(21000e6);
    expect(rep.schedule[0]!.repayments).toBe(-8000e6);
    expect(rep.checks.some((c) => c.accountKey === "LEND_BNPL_MDR_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LEND_LOAN_ROLLFORWARD_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LEND_DELINQ_30_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LEND_CECL_COVERAGE_PROOF" && c.status === "PASS")).toBe(true);
  });

  test("RT77-05: Quarter Ended 4x annualization, Three Months Ended consecutive carryforward, LTM never carryforwards FY, ambiguous YTD warns & skips annualization", async () => {
    const qBytes = buildCleanXlsxBytes([
      {
        name: "10Q_Card",
        rows: [
          ["Capital One Card 10-Q ($ in millions)"],
          ["Metric", "Three Months Ended March 31, 2025", "Quarter Ended June 30, 2025"],
          ["Beginning Loan Receivables ($M)", 20000, 25000],
          ["Ending Loan Receivables ($M)", 21000, 22000],
          ["Average Loan Receivables ($M)", 20000, 20000],
          ["Interest and Fee Income ($M)", 900, 900],
          ["Portfolio Yield (%)", 0.18, 0.18],
          ["Net Charge-Offs ($M)", 300, 300],
          ["Net Charge-Off Rate (%)", 0.06, 0.06],
        ],
      },
    ]);
    const qRep = runConsumerLendingAudit({ xlsxModel: await parseXlsxBytes(qBytes, "rt77_05_q.xlsx") });
    expect(qRep.schedule[0]!.monthsInPeriod).toBe(3);
    expect(qRep.schedule[1]!.monthsInPeriod).toBe(3);
    expect(qRep.checks.filter((c) => c.accountKey === "LEND_PORTFOLIO_YIELD_PROOF").every((c) => c.status === "PASS")).toBe(true);
    expect(qRep.checks.filter((c) => c.accountKey === "LEND_NCO_RATE_PROOF").every((c) => c.status === "PASS")).toBe(true);
    // Broken Q1->Q2 carryforward (21B vs 25B) MUST be caught!
    expect(qRep.checks.some((c) => c.accountKey === "LEND_LOAN_CARRYFORWARD_PROOF" && c.status === "FAIL")).toBe(true);

    // FY -> LTM must NOT trigger a bogus carryforward, and bare YTD 2025 must warn & skip annualization!
    const ltmBytes = buildCleanXlsxBytes([
      {
        name: "LTM_YTD",
        rows: [
          ["Affirm Metrics ($ in millions)"],
          ["Metric", "FY 2024", "LTM 2025", "YTD 2025"],
          ["Beginning Loan Receivables ($M)", 10000, 14000, 12000],
          ["Ending Loan Receivables ($M)", 12000, 15000, 13000],
          ["Average Loan Receivables ($M)", 10000, 14500, 10000],
          ["Interest and Fee Income ($M)", 1800, 2610, 900],
          ["Portfolio Yield (%)", 0.18, 0.18, 0.18],
        ],
      },
    ]);
    const ltmRep = runConsumerLendingAudit({ xlsxModel: await parseXlsxBytes(ltmBytes, "rt77_05_ltm.xlsx") });
    expect(ltmRep.checks.some((c) => c.accountKey === "LEND_LOAN_CARRYFORWARD_PROOF")).toBe(false);
    expect(ltmRep.failCount).toBe(0);
    expect(ltmRep.warnings.some((w) => /Ambiguous YTD/i.test(w))).toBe(true);
  });

  test("RT77-09: BHC card issuer with CET1 row is ACCEPTED; pure Commercial Bank, Mortgage REIT, Auto Floorplan & ASC 860 Trust are REJECTED", async () => {
    const cofWithCet1 = buildCleanXlsxBytes([
      {
        name: "COF_Supplement",
        rows: [
          ["Capital One Financial Card Supplement ($ in millions)"],
          ["Metric", "FY 2025"],
          ["CET1 Ratio (%)", 0.132],
          ["Ending Loan Receivables ($M)", 150000],
          ["30+ DPD Delinquent Loans ($M)", 6000],
          ["30+ Day Delinquency Rate (%)", 0.04],
        ],
      },
    ]);
    const cofRep = runConsumerLendingAudit({ xlsxModel: await parseXlsxBytes(cofWithCet1, "cof_cet1.xlsx") });
    expect(cofRep.overallStatus).toBe("PASS");

    const commBank = buildCleanXlsxBytes([
      {
        name: "CommercialBank",
        rows: [
          ["Regional Commercial Bank ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Commercial & Industrial Loans ($M)", 50000],
          ["Net Interest Margin (%)", 0.032],
          ["Non-Performing Loans ($M)", 400],
          ["Net Charge-Offs ($M)", 150],
          ["Net Charge-Off Rate (%)", 0.003],
        ],
      },
    ]);
    expect(runConsumerLendingAudit({ xlsxModel: await parseXlsxBytes(commBank, "comm.xlsx") }).overallStatus).toBe("INCOMPLETE");

    const mReit = buildCleanXlsxBytes([
      {
        name: "AgencyMBS",
        rows: [
          ["Agency RMBS Portfolio ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Agency RMBS Portfolio ($M)", 40000],
          ["Prepayment Speed CPR (%)", 0.08],
          ["Portfolio Yield (%)", 0.052],
          ["Cost of Funds (%)", 0.041],
        ],
      },
    ]);
    expect(runConsumerLendingAudit({ xlsxModel: await parseXlsxBytes(mReit, "mreit.xlsx") }).overallStatus).toBe("INCOMPLETE");

    const floorplan = buildCleanXlsxBytes([
      {
        name: "DealerFloorplan",
        rows: [
          ["Auto Captive Dealer Floorplan ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Dealer Floorplan Receivables ($M)", 30000],
          ["Net Charge-Offs ($M)", 90],
          ["Net Charge-Off Rate (%)", 0.003],
        ],
      },
    ]);
    expect(runConsumerLendingAudit({ xlsxModel: await parseXlsxBytes(floorplan, "floorplan.xlsx") }).overallStatus).toBe("INCOMPLETE");

    const asc860Trust = buildCleanXlsxBytes([
      {
        name: "SecuritizationTrust",
        rows: [
          ["Receivables Securitization Trust ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Securitization Trust Loans ($M)", 10000],
          ["Loss on Sale of Receivables ($M)", 80],
          ["Net Charge-Offs ($M)", 200],
          ["Net Charge-Off Rate (%)", 0.02],
        ],
      },
    ]);
    expect(runConsumerLendingAudit({ xlsxModel: await parseXlsxBytes(asc860Trust, "trust.xlsx") }).overallStatus).toBe("INCOMPLETE");
  });

  test("RT77-10, RT77-12, RT77-13, RT77-14, RT77-17 & RT77-18: GAAP Gross-CO rollforward, no $B->$K tol bleed, Discover/OMF/AXP labels, full domain guards, per-metric ccy, prio-aware errKeys & derived RAM refs", async () => {
    // RT77-10: Rollforward MUST enforce Gross Charge-Offs (not silently accept NCOs) and skip when Gross CO < 0!
    const gaapRollBytes = buildCleanXlsxBytes([
      {
        name: "GaapRoll",
        rows: [
          ["Card Rollforward ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning Loan Receivables ($M)", 20000],
          ["Loan Originations ($M)", 10000],
          ["Principal Repayments ($M)", 9000],
          ["Gross Charge-Offs ($M)", 1200],
          ["Recoveries ($M)", 200],
          ["Net Charge-Offs ($M)", 1000],
          ["Ending Loan Receivables ($M)", 20000], // Wrong! Deducted NCO (1000) instead of GAAP Gross CO (1200 -> 19800)!
        ],
      },
    ]);
    const gaapRollRep = runConsumerLendingAudit({ xlsxModel: await parseXlsxBytes(gaapRollBytes, "gaap_roll.xlsx") });
    expect(gaapRollRep.checks.some((c) => c.accountKey === "LEND_LOAN_ROLLFORWARD_PROOF" && c.status === "FAIL")).toBe(true);

    // RT77-12: $B banner must NOT bleed $15M tol into $K sub-section!
    const scaleBleedBytes = buildCleanXlsxBytes([
      {
        name: "ScaleBleed",
        rows: [
          ["Consumer Lending Summary ($ in billions)"],
          ["Metric", "FY 2025"],
          ["Small Portfolio ($ in thousands)"],
          ["Loan Originations", 1000],
          ["Merchant Discount Rate (%)", 0.05],
          ["Merchant Network Revenue", 10000], // $10M vs expected $50K -> MUST FAIL!
        ],
      },
    ]);
    const sbRep = runConsumerLendingAudit({ xlsxModel: await parseXlsxBytes(scaleBleedBytes, "scale_bleed.xlsx") });
    expect(sbRep.checks.some((c) => c.accountKey === "LEND_BNPL_MDR_PROOF" && c.status === "FAIL")).toBe(true);

    // RT77-13: Loan Interest Income beats Total Interest Income + OMF/AXP/COF labels
    const issuerLabelsBytes = buildCleanXlsxBytes([
      {
        name: "Discover_OMF",
        rows: [
          ["Discover & OneMain ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Card Purchase Volume ($M)", 10000],
          ["Merchant Discount Rate (%)", 0.03],
          ["Merchant Discount Revenue ($M)", 300],
          ["Average Finance Receivables ($M)", 100000],
          ["Ending Finance Receivables ($M)", 100000],
          ["Total Interest Income ($M)", 22000],
          ["Loan Interest Income ($M)", 18000],
          ["Gross Yield (%)", 0.18],
          ["Funding Base ($M)", 80000],
          ["Interest Expense ($M)", 3200],
          ["Cost of Deposits (%)", 0.04],
          ["30+ DPD Delinquent Loans ($M)", 3500],
          ["30+ Days Past Due Rate (%)", 0.035],
        ],
      },
    ]);
    const issRep = runConsumerLendingAudit({ xlsxModel: await parseXlsxBytes(issuerLabelsBytes, "issuers.xlsx") });
    expect(issRep.overallStatus).toBe("PASS");
    expect(issRep.checks.some((c) => c.accountKey === "LEND_PORTFOLIO_YIELD_PROOF" && c.status === "PASS")).toBe(true);
    expect(issRep.checks.some((c) => c.accountKey === "LEND_COF_PROOF" && c.status === "PASS")).toBe(true);
    expect(issRep.checks.some((c) => c.accountKey === "LEND_DELINQ_30_PROOF" && c.status === "PASS")).toBe(true);

    // RT77-14: Domain guards on Yield, CoF, Efficiency, Funding Base, Total Net Revenue
    const domainBytes = buildCleanXlsxBytes([
      {
        name: "BadDomains",
        rows: [
          ["Card Domains ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Loan Originations ($M)", 1000],
          ["Portfolio Yield (%)", -0.15],
          ["Cost of Funds (%)", 1.5],
          ["Funding Base ($M)", -500],
          ["Total Net Revenue ($M)", 0],
          ["Efficiency Ratio (%)", -0.45],
        ],
      },
    ]);
    const domRep = runConsumerLendingAudit({ xlsxModel: await parseXlsxBytes(domainBytes, "bad_domains.xlsx") });
    expect(domRep.checks.some((c) => c.accountKey === "LEND_YIELD_DOMAIN_ERR")).toBe(true);
    expect(domRep.checks.some((c) => c.accountKey === "LEND_COF_DOMAIN_ERR")).toBe(true);
    expect(domRep.checks.some((c) => c.accountKey === "LEND_FUNDING_BASE_DOMAIN_ERR")).toBe(true);
    expect(domRep.checks.some((c) => c.accountKey === "LEND_NET_REV_DOMAIN_ERR")).toBe(true);
    expect(domRep.checks.some((c) => c.accountKey === "LEND_EFF_DOMAIN_ERR")).toBe(true);

    // RT77-17 & RT77-18: Mixed EUR/USD period uses EUR on EUR proof; lower-prio error suppressed by higher-prio valid Total; derived RAM watch has non-empty refs!
    const mixedBytes = buildCleanXlsxBytes([
      {
        name: "MixedCcy_DerivedRam",
        rows: [
          ["Affirm EU/US ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Loan Originations (€M)", 10000],
          ["Merchant Discount Rate (%)", 0.04],
          ["Merchant Network Revenue (€M)", 400],
          ["Adjusted Ending Loan Receivables ($M)", { formula: "=1/0", value: "#DIV/0!" }],
          ["Total Ending Loan Receivables ($M)", 10000],
          ["Interest and Fee Income ($M)", 1200], // 12% yield
          ["Funding Base ($M)", 10000],
          ["Interest Expense ($M)", 500], // 5% CoF
          ["Net Charge-Offs ($M)", 500], // 5% NCO -> Derived RAM = 2% < 4% WARNING!
        ],
      },
    ]);
    const mixRep = runConsumerLendingAudit({ xlsxModel: await parseXlsxBytes(mixedBytes, "mixed_ram.xlsx") });
    const mdrCheck = mixRep.checks.find((c) => c.accountKey === "LEND_BNPL_MDR_PROOF")!;
    expect(mdrCheck.currency).toBe("EUR");
    expect(buildConsumerLendingAuditMemoMarkdown(mixRep)).toContain("€400.00M");
    // Lower-prio Adjusted #DIV/0! suppressed by higher-prio Total Ending Loan Receivables
    expect(mixRep.checks.some((c) => c.accountKey === "LEND_ERR_END_LOANS")).toBe(false);
    // Derived thin RAM watch MUST carry non-empty underlying dollar/denom refs!
    const ramWatch = mixRep.checks.find((c) => c.accountKey === "LEND_WATCH_THIN_RISK_ADJ_MARGIN")!;
    expect(ramWatch).toBeDefined();
    expect(ramWatch.refs.length).toBeGreaterThanOrEqual(4);
    const expXlsx = await parseXlsxBytes(exportConsumerLendingAuditXlsx(mixRep), "mix_exp.xlsx");
    expect(expXlsx.sheets.length).toBe(2);
  });

  test("RT77-11: Deal-Room Pillar 58 cascades LEND_NCO_BRIDGE_PROOF & LEND_LOAN_ROLLFORWARD_PROOF into LEND_RISK_ADJ_MARGIN_PROOF (even when intermediate % rows are absent)", async () => {
    const cascadeBytes = buildCleanXlsxBytes([
      {
        name: "CascadeNco",
        rows: [
          ["Capital One Cascade ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Average Loan Receivables ($M)", 10000],
          ["Interest and Fee Income ($M)", 1800], // 18% yield
          ["Funding Base ($M)", 10000],
          ["Interest Expense ($M)", 500], // 5% CoF
          ["Gross Charge-Offs ($M)", 900],
          ["Recoveries ($M)", 100],
          ["Net Charge-Offs ($M)", 600], // Broken bridge! Expected 800 (8% NCO)
          ["Risk-Adjusted Margin (%)", 0.05], // 18% - 5% - 8% = 5% (ties implied 800, breaks reported 600 -> 7%)!
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(cascadeBytes, "rt77_11.xlsx") });
    const ramFlag = dr.redFlags.find((f) => f.pillar === "CONSUMER_LENDING_BNPL" && /Risk-Adjusted Credit Margin/.test(f.title));
    expect(ramFlag).toBeDefined();
    expect(ramFlag!.priority).toBe("HIGH"); // Cascading -> HIGH (-8pt), NOT CRITICAL (-25pt)!
    const ncoFlag = dr.redFlags.find((f) => f.pillar === "CONSUMER_LENDING_BNPL" && /Net Charge-Off Bridge/.test(f.title));
    expect(ncoFlag!.priority).toBe("CRITICAL");
  });

  test("RT77-06, RT77-07, RT77-15, RT77-16 & RT77-19: Formula engine parity (IF text->#VALUE! & empty_arg->0, IFERROR/IFNA array broadcast, LEGACY.AND/OR scalar text->#VALUE!, ISREF(LEGACY.IF/CHOOSE), ISNUMBER(A1:A2) spill)", () => {
    const cells: Record<string, number | string | boolean | null> = { "1,1": 42, "1,2": "text", "2,1": 100 };
    const ctx = {
      currentSheet: "S",
      getCellValue: (_s: string, col: number, row: number) => ({ status: "OK" as const, value: cells[`${col},${row}`] ?? null }),
    };

    // RT77-06: Non-numeric text condition in IF / LEGACY.IF returns #VALUE! (never NaN !== 0 truthy!)
    expect(evaluateFormula('=LEGACY.IF("FALSE",1,2)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.IF("hello",1,2)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=IF("hello",1,2)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=INDEX(LEGACY.IF(VSTACK("bad",FALSE),1,2),1,1)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=INDEX(LEGACY.IF(VSTACK("bad",FALSE),1,2),2,1)', ctx)).toEqual({ status: "OK", value: 2 });

    // RT77-07: IFERROR / LEGACY.IFERROR & IFNA / LEGACY.IFNA elementwise matrix broadcast
    expect(evaluateFormula("=INDEX(ARRAYFORMULA(LEGACY.IFERROR(VSTACK(1,1/0),99)),2,1)", ctx)).toEqual({ status: "OK", value: 99 });
    expect(evaluateFormula("=INDEX(ARRAYFORMULA(LEGACY.IFNA(VSTACK(1,NA()),99)),2,1)", ctx)).toEqual({ status: "OK", value: 99 });
    expect(evaluateFormula("=INDEX(LEGACY.IFERROR(VSTACK(1,1/0),99),2,1)", ctx)).toEqual({ status: "OK", value: 99 });
    expect(evaluateFormula("=INDEX(LEGACY.IFNA(VSTACK(1,1/0),99),2,1)", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });

    // RT77-15: LEGACY.AND / LEGACY.OR reject direct non-logical strings while coercing "TRUE"/"FALSE"
    expect(evaluateFormula('=LEGACY.AND(TRUE,"abc")', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.OR(FALSE,"abc")', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.AND(TRUE,"")', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.AND(TRUE,"TRUE")', ctx)).toEqual({ status: "OK", value: true });

    // RT77-16: isAstReferenceExpr supports LEGACY.IF and CHOOSE
    expect(evaluateFormula("=LEGACY.ISREF(LEGACY.IF(TRUE,A1,B1))", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=LEGACY.ISREF(CHOOSE(1,A1,B1))", ctx)).toEqual({ status: "OK", value: true });

    // RT77-19: Bare range in LEGACY.ISNUMBER (1x1 deref & multi-cell spill) + IF empty_arg -> 0
    expect(evaluateFormula("=LEGACY.ISNUMBER(A1:A1)", ctx)).toEqual({ status: "OK", value: true });
    const spill = evaluateFormula("=LEGACY.ISNUMBER(A1:A2)", ctx);
    expect(spill.status).toBe("OK");
    expect(spill.matrix).toEqual([[true], [false]]);
    expect(evaluateFormula("=IF(FALSE,1,)", ctx)).toEqual({ status: "OK", value: 0 });
    expect(evaluateFormula("=LEGACY.IF(FALSE,1,)", ctx)).toEqual({ status: "OK", value: 0 });
  });
});
