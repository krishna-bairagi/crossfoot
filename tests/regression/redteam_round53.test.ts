import { describe, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import {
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

describe("Crossfoot Round 53 Red-Team Regression Suite (RT53-01 .. RT53-23)", () => {
  test("RT53-01 & RT53-02: Unbounded >150% Payout/LTV parsing (1.60=160%, 125=125%) & Debt-Funded Dividend Watch on non-positive AFFO", async () => {
    const highPayoutBytes = buildCleanXlsxBytes([
      {
        name: "HighPayout_LTV",
        rows: [
          ["NAREIT Distressed Office REIT ($M)", "FY 2025"],
          ["NAREIT FFO", 150],
          ["Maintenance CapEx", 50],
          ["AFFO", 100],
          ["Common Dividends Paid", 160],
          ["AFFO Payout Ratio", 1.6], // Unformatted 160% -> MUST stay 1.60 (NOT 1.60%!)
          ["Net Operating Income", 10],
          ["Implied Cap Rate", "10.0%"],
          ["Implied Gross Asset Value", 100],
          ["Total Debt", 155],
          ["LTV", 1.55], // Unformatted 155% underwater LTV -> MUST stay 1.55!
        ],
      },
    ]);
    const rep = runReitFfoAudit({ xlsxModel: await parseXlsxBytes(highPayoutBytes, "high_payout.xlsx") });
    expect(rep.checks.find((c) => c.accountKey === "REIT_AFFO_PAYOUT_PROOF")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.accountKey === "REIT_LTV_PROOF")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.accountKey === "REIT_AFFO_PAYOUT_WATCH")?.status).toBe("WARNING");
    expect(rep.checks.find((c) => c.accountKey === "REIT_DEBT_YIELD_LTV_WATCH")?.status).toBe("WARNING");

    // RT53-02: AFFO <= 0 with Dividends Paid > 0 MUST fire Debt-Funded Dividend Watch!
    const burnBytes = buildCleanXlsxBytes([
      {
        name: "CashBurn_REIT",
        rows: [
          ["NAREIT REIT ($M)", "FY 2025"],
          ["NAREIT FFO", -10],
          ["Maintenance CapEx", 15],
          ["AFFO", -25],
          ["Common Dividends Paid", 50],
        ],
      },
    ]);
    const burnRep = runReitFfoAudit({ xlsxModel: await parseXlsxBytes(burnBytes, "burn.xlsx") });
    expect(burnRep.overallStatus).toBe("WARNING");
    expect(burnRep.checks.find((c) => c.accountKey === "REIT_AFFO_PAYOUT_WATCH")?.title).toContain("Debt-Funded Dividend");
  });

  test("RT53-03 & RT53-05: YoY Same-Store NOI Growth across quarters (Q1 2024 -> Q1 2025), Annualized NOI not double-annualized 4x & Annual Debt Service DSCR alignment", async () => {
    const qBytes = buildCleanXlsxBytes([
      {
        name: "Quarterly_REIT",
        rows: [
          ["NAREIT Quarterly Supplemental ($M)", "Q1 2024", "Q2 2024", "Q3 2024", "Q4 2024", "Q1 2025"],
          ["Same-Store NOI", 100, 105, 110, 140, 106],
          ["Same-Store NOI Growth", "", "", "", "", "6.00%"], // True YoY (106-100)/100 = +6.00% (NOT Q4->Q1 -24.29%!)
          ["Annualized Net Operating Income", 400, 420, 440, 560, 424], // Already annualized -> must NOT multiply by 4!
          ["Implied Cap Rate", "5.00%", "5.00%", "5.00%", "5.00%", "5.00%"],
          ["Implied Gross Asset Value", 8000, 8400, 8800, 11200, 8480],
          ["Total Debt", 4000, 4000, 4000, 4000, 4000],
          ["Debt Yield", "10.00%", "10.50%", "11.00%", "14.00%", "10.60%"],
        ],
      },
    ]);
    const qRep = runReitFfoAudit({ xlsxModel: await parseXlsxBytes(qBytes, "q_reit.xlsx") });
    expect(qRep.overallStatus).toBe("PASS");
    expect(qRep.failCount).toBe(0);
    expect(qRep.checks.find((c) => c.accountKey === "REIT_SS_NOI_GROWTH_PROOF")?.status).toBe("PASS");

    // Quarterly NOI (100) vs Annual Debt Service (250) => Annualized NOI 400 / 250 = 1.60x!
    const dscrBytes = buildCleanXlsxBytes([
      {
        name: "Quarterly_DSCR",
        rows: [
          ["NAREIT Quarterly Credit ($M)", "Q1 2025"],
          ["Net Operating Income", 100],
          ["Annual Debt Service", 250],
          ["DSCR", 1.6],
        ],
      },
    ]);
    const dscrRep = runReitFfoAudit({ xlsxModel: await parseXlsxBytes(dscrBytes, "q_dscr.xlsx") });
    expect(dscrRep.overallStatus).toBe("PASS");
    expect(dscrRep.checks.find((c) => c.accountKey === "REIT_DSCR_PROOF")?.status).toBe("PASS");
  });

  test("RT53-04, RT53-06, RT53-07, RT53-08, RT53-09, RT53-12, RT53-13, RT53-14, RT53-15: Real-world 10-K/EPRA labels, NAREIT vs Core FFO/sh, NCI exclusion, signed Gain (loss), Goodwill exclusion, Net Debt exclusion, separate Cash/Pref NAV, banner shares in thousands & SL burn-off", async () => {
    const k10Bytes = buildCleanXlsxBytes([
      {
        name: "Prologis_10K",
        rows: [
          ["NAREIT REIT Supplemental ($ in millions, except per share data; shares in thousands)", "FY 2025"],
          ["Net income", 360], // Consolidated -> must be superseded by "Net income attributable to common stockholders"!
          ["Net income attributable to noncontrolling interests", -40], // Must be ignored!
          ["Net income attributable to common stockholders", 300],
          ["Real Estate-Related Depreciation and Amortization", 200],
          ["Goodwill impairment", 40], // Must NOT be added back to NAREIT FFO!
          ["Gain (loss) on sale of real estate", -30], // Negative = loss -> ADDS +30 to FFO!
          ["NAREIT FFO", 530], // 300 + 200 + 30 = 530!
          ["Core FFO Adjustments", 20],
          ["Core FFO", 550],
          ["Diluted Shares", 100000], // Banner "shares in thousands" => 100M shares!
          ["NAREIT FFO per Diluted Share", 5.3],
          ["Core FFO per Diluted Share", 5.5],
          ["Straight-Line Rent Burn-Off Adjustment", 15], // Positive cash > GAAP add-back!
          ["Recurring Capital Expenditures, TIs and LCs", 65],
          ["AFFO", 500], // 550 + 15 - 65 = 500!
          ["Gross Rental Income", 1000],
          ["Direct Property Expenses", 300],
          ["Annualized NOI", 700],
          ["Implied Cap Rate", "7.00%"],
          ["Implied Gross Asset Value", 10000],
          ["Cash and Equivalents", 300],
          ["Other Assets", 200],
          ["Net Debt", 3700], // Must NOT shadow Total Debt!
          ["Loss on Early Extinguishment of Debt", 15], // Must NOT shadow Total Debt!
          ["Total Debt", 4000],
          ["Preferred Equity", 400],
          ["Other Liabilities", 250],
          ["Discount to NAV", 10], // Must NOT shadow NAV!
          ["Net Asset Value", 5850], // 10000 + 300 + 200 - 4000 - 400 - 250 = 5850!
        ],
      },
    ]);
    const rep = runReitFfoAudit({ xlsxModel: await parseXlsxBytes(k10Bytes, "prologis_10k.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.checks.find((c) => c.accountKey === "REIT_NAREIT_FFO_PROOF")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.accountKey === "REIT_NAREIT_FFO_PER_SHARE_PROOF")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.accountKey === "REIT_CORE_FFO_PER_SHARE_PROOF")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.accountKey === "REIT_AFFO_PROOF")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.accountKey === "REIT_NAV_BRIDGE_PROOF")?.status).toBe("PASS");
  });

  test("RT53-10, RT53-11, RT53-16, RT53-18, RT53-19, RT53-20, RT53-22: CORE_FFO error halts downstream, Deal-Room NAREIT->Core & SS-NOI->Growth & AFFO/sh->Payout cascade dedup, multi-currency memo, DPS watch refs & 50-col export", async () => {
    // RT53-10: CORE_FFO = #REF! must NOT emit spurious FFO_PER_SHARE / AFFO FAILs!
    const errBytes = buildCleanXlsxBytes([
      {
        name: "Err_REIT",
        rows: [
          ["NAREIT REIT ($M)", "FY 2025"],
          ["NAREIT FFO", 500],
          ["Core FFO", { formula: "1/0", value: "#DIV/0!" }],
          ["Diluted Shares", 100],
          ["FFO per Diluted Share", 5.5],
          ["Maintenance CapEx", 30],
          ["AFFO", 520],
          ["Net Operating Income", 400],
          ["Total Debt Service", { formula: "1/0", value: "#DIV/0!" }],
          ["Interest Expense", 200],
          ["DSCR", 2.0], // RT53-22: Total Debt Service error must halt DSCR!
        ],
      },
    ]);
    const errRep = runReitFfoAudit({ xlsxModel: await parseXlsxBytes(errBytes, "err_reit.xlsx") });
    expect(errRep.checks.some((c) => c.accountKey === "REIT_FFO_PER_SHARE_PROOF")).toBe(false);
    expect(errRep.checks.some((c) => c.accountKey === "REIT_AFFO_PROOF")).toBe(false);
    expect(errRep.checks.some((c) => c.accountKey === "REIT_DSCR_PROOF")).toBe(false);

    // RT53-11: Deal-Room cascades NAREIT_FFO -> CORE_FFO & SS_NOI -> SS_NOI_GROWTH (2 root causes -> score 52!)
    const cascBytes = buildCleanXlsxBytes([
      {
        name: "Cascade_REIT",
        rows: [
          ["NAREIT REIT ($M)", "FY 2024", "FY 2025"],
          ["Net Income Attributable to Common", 200, 200],
          ["Real Estate Depreciation and Amortization", 100, 100],
          ["NAREIT FFO", 300, 320], // Root cause #1 (+20 error vs true 300)
          ["Core FFO Adjustments", 10, 10],
          ["Core FFO", 310, 310], // Cascading from NAREIT FFO!
          ["Same-Store Revenue", 500, 550],
          ["Same-Store Operating Expenses", 100, 110],
          ["Same-Store NOI", 400, 460], // Root cause #2 (+20 error vs true 440)
          ["Same-Store NOI Growth", "", "10.00%"], // Cascading from SS-NOI (true 440/400-1 = 10.00%)!
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(cascBytes, "casc.xlsx") });
    const reitPillar = dr.pillars.find((p) => p.id === "REIT_NAREIT_FFO")!;
    expect(reitPillar.score).toBe(52); // 100 - 2*24 = 52 (not 4!)

    // RT53-16: Multi-currency EU FFO (€) + US NAV ($) keeps separate currency symbols in Memo!
    const multiCcyBytes = buildCleanXlsxBytes([
      {
        name: "EU_FFO",
        rows: [
          ["EPRA REIT Earnings (€M)", "FY 2025"],
          ["Net Income Attributable to Common", 100],
          ["Real Estate Depreciation and Amortization", 50],
          ["EPRA Earnings", 150],
        ],
      },
      {
        name: "US_NAV",
        rows: [
          ["NAREIT US NAV ($M)", "FY 2025"],
          ["Rental Revenue", 300],
          ["Property Operating Expenses", 100],
          ["Net Operating Income", 200],
          ["Implied Cap Rate", "5.00%"],
          ["Implied Gross Asset Value", 4000],
          ["Total Debt", 1000],
          ["Net Asset Value", 3000],
          ["Diluted Shares", 100],
          ["NAV per Share", 30.0],
        ],
      },
    ]);
    const multiRep = runReitFfoAudit({ xlsxModel: await parseXlsxBytes(multiCcyBytes, "multi.xlsx") });
    const multiMemo = buildReitFfoAuditMemoMarkdown(multiRep);
    expect(multiMemo).toContain("Latest FFO:** €150.00M");
    expect(multiMemo).toContain("Latest Property NOI:** $200.00M");
    expect(multiMemo).toContain("Implied NAV per Share:** $30.00/sh");

    // RT53-18: DPS Payout watch includes divPs & affoPs cell refs!
    const dpsWatchBytes = buildCleanXlsxBytes([
      {
        name: "DpsWatch",
        rows: [
          ["NAREIT REIT ($M)", "FY 2025"],
          ["AFFO", 100],
          ["Diluted Shares", 100],
          ["AFFO per Diluted Share", 1.0],
          ["Dividends per Share", 0.95],
        ],
      },
    ]);
    const dpsRep = runReitFfoAudit({ xlsxModel: await parseXlsxBytes(dpsWatchBytes, "dps.xlsx") });
    const payoutWatch = dpsRep.checks.find((c) => c.accountKey === "REIT_AFFO_PAYOUT_WATCH")!;
    expect(payoutWatch.refs.some((r) => r.label === "Dividends per Share")).toBe(true);
    expect(payoutWatch.refs.some((r) => r.label === "AFFO per Diluted Share")).toBe(true);

    // RT53-19 & RT53-20: Tooltip says 41-Pillar & Exporter has 50 columns!
    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    expect(html).toMatch(/\b\d{2,3}-Pillar Institutional IC Deal-Room/);
    const outWb = await parseXlsxBytes(exportReitFfoAuditXlsx(multiRep), "out.xlsx");
    expect(outWb.sheets.find((s) => s.name === "_Crossfoot_REIT_Sched")!.colCount).toBe(50);
  });

  test("RT53-17: LEGACY.LARGE/SMALL reject matrix k & blank expr, LEGACY.PROB rejects scalar bool & invalid prob paired with text, LEGACY.* coerce empty_arg to 0 & reject Infinity", () => {
    const ctx = {
      currentSheet: "S1",
      getCellValue: (_s: string, _c: number, _r: number) => ({ status: "OK" as const, value: null }),
    };
    expect(evaluateFormula("=LEGACY.LARGE(VSTACK(10,20),VSTACK(1,2))", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.LARGE(IF(TRUE,A1,0),1)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=LEGACY.TRIMMEAN(IF(TRUE,A1,0),0.2)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=LEGACY.PROB(TRUE,1,1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.PROB(VSTACK(1,"x"),VSTACK(1,-0.5),1,2)', ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=LEGACY.GEOMEAN(4,)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=LEGACY.MEDIAN(10,)", ctx)).toEqual({ status: "OK", value: 5 });
    expect(evaluateFormula("=LEGACY.AVEDEV(10,)", ctx)).toEqual({ status: "OK", value: 5 });
    expect(evaluateFormula("=LEGACY.DEVSQ(10,)", ctx)).toEqual({ status: "OK", value: 50 });
    expect(evaluateFormula("=LEGACY.MEDIAN(1e309,10)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
  });
});
