import { describe, expect, test } from "bun:test";
import {
  runExecutiveDiligenceSuite,
  runFundNavAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot Round 51 Red-Team Regression Suite (RT51-01 .. RT51-18)", () => {
  test("RT51-01 & RT51-02: Total Fund PCAP carry reallocation, ASC 946 NII net of fees, negative carry clawback credits & signed waterfall tiers", async () => {
    // RT51-01: Total Fund PCAP (LP+GP) where Carried Interest is LP->GP reallocation (net 0 on Total Fund NAV) AND NII is already net of management fees!
    const totalFundBytes = buildCleanXlsxBytes([
      {
        name: "TotalFundPCAP",
        rows: [
          ["ASC 946 Total Fund PCAP ($M)", "FY 2025"],
          ["Beginning Net Asset Value", 400],
          ["Capital Calls", 100],
          ["Distributions", 60],
          ["Net Investment Income", 10], // already net of Management Fees (10)
          ["Net Realized Gain", 35],
          ["Change in Unrealized Appreciation", 25],
          ["Management Fees", 10],
          ["Carried Interest", 10], // LP->GP internal reallocation!
          ["Ending Net Asset Value", 510], // 400+100-60+10+35+25 = 510!
          ["LP Ending NAV", 480],
          ["GP Ending NAV", 30],
        ],
      },
    ]);
    const rTotal = runFundNavAudit({ xlsxModel: await parseXlsxBytes(totalFundBytes, "rt51_01.xlsx") });
    expect(rTotal.overallStatus).toBe("PASS");
    expect(rTotal.failCount).toBe(0);

    // RT51-02A: Negative Carried Interest reversal (clawback credit) in underwater year must PASS PCAP AND NOT fire false clawback watch!
    const revBytes = buildCleanXlsxBytes([
      {
        name: "CarryReversal",
        rows: [
          ["ASC 946 LP PCAP ($M)", "FY 2025"],
          ["Beginning Net Asset Value", 200],
          ["Change in Unrealized Appreciation", -50],
          ["Carried Interest", -5], // -$5M carry reversal credits LP NAV +$5M -> 200 - 50 - (-5) = 155!
          ["Ending Net Asset Value", 155],
          ["Cumulative Paid-In Capital", 200],
          ["Cumulative Distributions", 0],
          ["TVPI", 0.775],
        ],
      },
    ]);
    const rRev = runFundNavAudit({ xlsxModel: await parseXlsxBytes(revBytes, "rt51_02a.xlsx") });
    expect(rRev.failCount).toBe(0);
    expect(rRev.checks.some((c) => c.accountKey === "FUND_PCAP_NAV_ROLLFORWARD" && c.status === "PASS")).toBe(true);
    expect(rRev.checks.some((c) => c.accountKey === "FUND_GP_CLAWBACK_WATCH")).toBe(false);

    // RT51-02B: Signed waterfall tiers — ROC=-20 + Pref=40 = 20 != Total=60 MUST FAIL (never abs(-20)+abs(40)=60)!
    const wfSignBytes = buildCleanXlsxBytes([
      {
        name: "WfSign",
        rows: [
          ["ASC 946 Waterfall ($M)", "FY 2025"],
          ["Return of Capital", -20],
          ["Preferred Return", 40],
          ["Total Waterfall Distributions", 60],
        ],
      },
    ]);
    const rWf = runFundNavAudit({ xlsxModel: await parseXlsxBytes(wfSignBytes, "rt51_02b.xlsx") });
    expect(rWf.checks.some((c) => c.accountKey === "FUND_WATERFALL_SUM_PROOF" && c.status === "FAIL")).toBe(true);

    // RT51-02C: carry=0 while wfCarry=5 when TVPI < 1.0x MUST still trigger FUND_GP_CLAWBACK_WATCH!
    const wfCarryBytes = buildCleanXlsxBytes([
      {
        name: "WfClawback",
        rows: [
          ["ASC 946 ($M)", "FY 2025"],
          ["Carried Interest", 0],
          ["Waterfall Carried Interest", 5],
          ["Total Waterfall Distributions", 5],
          ["TVPI", 0.85],
        ],
      },
    ]);
    const rClaw = runFundNavAudit({ xlsxModel: await parseXlsxBytes(wfCarryBytes, "rt51_02c.xlsx") });
    expect(rClaw.checks.some((c) => c.accountKey === "FUND_GP_CLAWBACK_WATCH" && c.status === "WARNING")).toBe(true);
  });

  test("RT51-03 & RT51-04: Quarterly Management Fee scaling (÷4), annualized Fee Drag Watch (>2.5%) & inline % Waterfall tiers ('8% Preferred Return', '20% Carried Interest', '80% LP Split')", async () => {
    const qBytes = buildCleanXlsxBytes([
      {
        name: "QuarterlyFund",
        rows: [
          ["ASC 946 Quarterly PCAP ($M)", "Q1 2025", "Q2 2025"],
          ["Total Committed Capital", 500, 500],
          ["Annual Management Fee Rate", { value: 0.02, styleIdx: 4 }, { value: 0.03, styleIdx: 4 }],
          ["Management Fees", 2.5, 3.75], // Q1: 500*2%/4 = 2.5 (PASS, 2%<=2.5%); Q2: 500*3%/4 = 3.75 (PASS, 3% annualized > 2.5% AMBER!)
          [],
          ["Distribution Waterfall", "", ""],
          [],
          ["Return of Capital", 40, 50],
          ["8% Preferred Return", 10, 12],
          ["100% GP Catch-Up", 2, 3],
          ["20% Carried Interest", 4, 5],
          ["80% LP Split", 16, 20],
          ["Total Waterfall Distributions", 72, 90],
        ],
      },
    ]);
    const rQ = runFundNavAudit({ xlsxModel: await parseXlsxBytes(qBytes, "rt51_03_04.xlsx") });
    expect(rQ.failCount).toBe(0);
    expect(rQ.checks.filter((c) => c.accountKey === "FUND_MGMT_FEE_RATE_PROOF" && c.status === "PASS").length).toBe(2);
    expect(rQ.checks.filter((c) => c.accountKey === "FUND_WATERFALL_SUM_PROOF" && c.status === "PASS").length).toBe(2);
    // Q1 2.0% annualized -> NO drag watch; Q2 3.0% annualized -> AMBER drag watch!
    const dragChecks = rQ.checks.filter((c) => c.accountKey === "FUND_FEE_DRAG_WATCH");
    expect(dragChecks.length).toBe(1);
    expect(dragChecks[0]!.period).toBe("Q2 2025");
  });

  test("RT51-05, RT51-06, RT51-07, RT51-08, RT51-09: Beginning LP/GP guard, ILPA/Carta labels, blank-row section hygiene, quarterly/monthly dates & Share Class (B)/(M) non-scaling", async () => {
    const ilpaBytes = buildCleanXlsxBytes([
      {
        name: "Fund IV Class (B)",
        rows: [
          ["Acme Growth LP (M) — ILPA Quarterly PCAP", "2024-03-31", "2024-06-30", "2024-09-30"],
          ["Partners' Capital, Beginning", 1000, 1120, 1250],
          ["LP Capital Account, Beginning", 950, 1064, 1188],
          ["Contributions", 100, 80, 50],
          ["Total Distributions", 20, 30, 40],
          ["Net Appreciation", 40, 80, 90],
          ["Management Fee Offset", 5, 5, 5], // excluded from MGMT_FEES (no false deduction!)
          ["Partners' Capital, Ending", 1120, 1250, 1350],
          ["LP Ending Capital", 1064, 1188, 1282],
          ["GP Ending Capital", 56, 62, 68],
          ["Total Commitment", 2000, 2000, 2000],
          ["Cumulative Paid-In Capital", 1200, 1280, 1330],
          ["Distributions (Recallable)", 20, 20, 20],
          ["Ending Unfunded Commitment", 820, 740, 690],
          ["TVPI (Total Value to Paid-In)", 1.0, 1.05, 1.12],
        ],
      },
    ]);
    const rIlpa = runFundNavAudit({ xlsxModel: await parseXlsxBytes(ilpaBytes, "rt51_05_09.xlsx") });
    // RT51-09: Share Class "(B)" and "LP (M)" MUST NOT scale to 1e9 or 1e6 -> Ending NAV is raw 1350!
    expect(rIlpa.metrics.latestEndNav).toBe(1350);
    // RT51-05: LP Ending Capital (1064/1188/1282) + GP Ending Capital (56/62/68) ties to Ending NAV (NOT Beginning LP)!
    expect(rIlpa.checks.filter((c) => c.accountKey === "FUND_LP_GP_NAV_SPLIT" && c.status === "PASS").length).toBe(3);
    // RT51-08: Quarterly ISO dates 2024-03-31 -> 2024-06-30 -> 2024-09-30 run 2 consecutive carryforwards!
    expect(rIlpa.checks.filter((c) => c.accountKey === "FUND_NAV_CARRYFORWARD" && c.status === "PASS").length).toBe(2);
    expect(rIlpa.checks.filter((c) => c.accountKey === "FUND_UNFUNDED_COMMITMENT_TIE" && c.status === "PASS").length).toBe(3);

    // RT51-08: Monthly Hedge Fund NAV ("Jan 2025", "Feb 2025") + pickLatest orders FY 2025 over Q1 2024!
    const hfBytes = buildCleanXlsxBytes([
      {
        name: "HedgeFundMonthly",
        rows: [
          ["ASC 946 Hedge Fund NAV ($M)", "Jan 2025", "Feb 2025"],
          ["Net Assets, Beginning", 100, 105],
          ["Net Appreciation", 5, 8],
          ["Net Assets, Ending", 105, 113],
        ],
      },
    ]);
    const rHf = runFundNavAudit({ xlsxModel: await parseXlsxBytes(hfBytes, "rt51_08_hf.xlsx") });
    expect(rHf.overallStatus).toBe("PASS");
    expect(rHf.checks.some((c) => c.accountKey === "FUND_NAV_CARRYFORWARD" && c.status === "PASS")).toBe(true);
    expect(rHf.metrics.latestEndNav).toBe(113 * 1e6);
  });

  test("RT51-10, RT51-13, RT51-14: Deal-Room single-cell fan-out dedup (CUM_PAID_IN, END_NAV, carryforward with parens), tight negative domain guards & scoped hasErr", async () => {
    // RT51-10: Single typo in CUM_PAID_IN (280 vs true 250) fans out to Unfunded Tie, DPI & RVPI -> MUST dedup to 1 CRITICAL (score 76, NOT 28)!
    const fanBytes = buildCleanXlsxBytes([
      {
        name: "PaidInFanOut",
        rows: [
          ["ASC 946 ($M)", "FY 2024 (Est)", "FY 2025"],
          ["Total Committed Capital", 500, 500],
          ["Cumulative Paid-In Capital", 280, 300], // FY 2024 typo +30 (true 250)!
          ["Cumulative Distributions", 100, 150],
          ["Ending Net Asset Value", 300, 350],
          ["Ending Unfunded Commitment", 250, 200], // True 500 - 250 = 250
          ["DPI", 0.40, 0.50], // True 100/250 = 0.40
          ["RVPI", 1.20, 1.1667], // True 300/250 = 1.20
          ["TVPI", 1.60, 1.6667],
        ],
      },
    ]);
    const drFan = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(fanBytes, "rt51_10.xlsx") });
    const pFan = drFan.pillars.find((p) => p.id === "FUND_NAV_ASC946")!;
    expect(pFan.score).toBe(76); // Only 1 distinct root failure (-24), NOT 28!

    // RT51-13 & RT51-14: Negative DPI fails even under huge materiality; unused DISTRIBUTIONS #REF! does NOT block WF_TOTAL_DIST proof!
    const domBytes = buildCleanXlsxBytes([
      {
        name: "DomAndErr",
        rows: [
          ["ASC 946 ($M)", "FY 2025"],
          ["Distributions", { formula: "=1/0" }],
          ["Return of Capital", 40],
          ["Preferred Return", 10],
          ["Total Waterfall Distributions", 50], // Valid target even though PCAP Distributions is #DIV/0!
          ["DPI", -0.25], // Invalid negative DPI!
          ["Total Committed Capital", 500],
          ["Management Fee Rate", 1], // Literal unformatted `1` -> 1% (0.01) -> 500*1% = 5 PASS!
          ["Management Fees", 5],
        ],
      },
    ]);
    const rDom = runFundNavAudit({ xlsxModel: await parseXlsxBytes(domBytes, "rt51_13_14.xlsx") }, { materiality: 5_000_000 });
    expect(rDom.checks.some((c) => c.accountKey === "DPI_DOMAIN" && c.status === "FAIL")).toBe(true);
    expect(rDom.checks.some((c) => c.accountKey === "FUND_WATERFALL_SUM_PROOF" && c.status === "PASS")).toBe(true);
    expect(rDom.checks.some((c) => c.accountKey === "FUND_MGMT_FEE_RATE_PROOF" && c.status === "PASS")).toBe(true);
  });

  test("RT51-11 & RT51-16: ARRAYFORMULA blank cell preserves null (NOT empty_arg) in BETA.DIST.LT & required empty_arg returns #VALUE! on all 10 *.DIST.LT fns", async () => {
    const arrBytes = buildCleanXlsxBytes([
      {
        name: "ArrBlank",
        rows: [
          ["X", "BlankB", "Scalar", "Array"],
          [0.25, null, { formula: "=BETA.DIST.LT(A2,2,3,0,B2)" }, { formula: "=ARRAYFORMULA(BETA.DIST.LT(A2:A2,2,3,0,B2:B2))" }],
        ],
      },
    ]);
    const wbArr = await parseXlsxBytes(arrBytes, "rt51_11.xlsx");
    const sh = wbArr.sheets[0]!;
    // Both scalar and ARRAYFORMULA MUST return #NUM! (blank B2 coerces to 0 -> A=0 >= B=0), NEVER 0.2617!
    expect(sh.cells.get("C2")?.staleCheckStatus).toBe("EVAL_ERROR");
    expect(sh.cells.get("D2")?.staleCheckStatus).toBe("EVAL_ERROR");

    // RT51-16: Required syntactic empty_arg on all 10 *.DIST.LT fns returns #VALUE!
    const evalCtx = { currentSheet: "S", getCellValue: () => ({ status: "OK" as const, value: null }) };
    for (const f of [
      "=NORM.DIST.LT(1,,1)",
      "=LOGNORM.DIST.LT(,2,0.5)",
      "=GAMMA.DIST.LT(,2,2)",
      "=BINOM.DIST.LT(,10,0.4)",
      "=POISSON.DIST.LT(3,)",
      "=EXPON.DIST.LT(,0.5)",
      "=WEIBULL.DIST.LT(,2,2)",
      "=BETA.DIST.LT(,2,3)",
      "=T.DIST.LT(,8)",
      "=NEGBINOM.DIST.LT(,4,0.5)",
    ]) {
      const res = evaluateFormula(f, evalCtx);
      expect(res.status).toBe("ERROR");
      if (res.status === "ERROR") expect(res.errorCode).toBe("#VALUE!");
    }
    // Optional [A],[B] empty_arg in BETA.DIST.LT(0.25,2,3,,) MUST still default to [0,1] -> 0.26171875!
    const betaOpt = evaluateFormula("=BETA.DIST.LT(0.25,2,3,,)", evalCtx);
    expect(betaOpt.status).toBe("OK");
    if (betaOpt.status === "OK") expect(Number(betaOpt.value)).toBeCloseTo(0.26171875, 9);
  });
});
