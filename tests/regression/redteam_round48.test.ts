import { describe, expect, test } from "bun:test";
import {
  runExecutiveDiligenceSuite,
  runSecuritiesAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportSecuritiesAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot Round 48 Red-Team Regression Suite (RT48-01 .. RT48-12)", () => {
  test("RT48-01, RT48-02, RT48-10, RT48-11: VSTACK matrixErrors propagation, order-independent VSTACK text, scale-invariant STDEVA/VARA/STDEVPA (1e200 & 1e-200) & ARRAYFORMULA FORECAST broadcast", () => {
    const evalF = (f: string) =>
      evaluateFormula(f, {
        currentSheet: "RT48",
        getCellValue: () => ({ status: "OK" as const, value: null }),
      });

    // RT48-01: VSTACK error propagation across ALL regression/correlation handlers!
    expect(evalF("=LEGACY.RSQ(VSTACK(1200,1/0,950,400),VSTACK(2,3,1,4))").errorCode).toBe("#DIV/0!");
    expect(evalF("=LEGACY.CORREL(VSTACK(1200,1/0,950,400),VSTACK(2,3,1,4))").errorCode).toBe("#DIV/0!");
    expect(evalF("=LEGACY.PEARSON(VSTACK(1200,1/0,950,400),VSTACK(2,3,1,4))").errorCode).toBe("#DIV/0!");
    expect(evalF("=LEGACY.SLOPE(VSTACK(1200,1/0,950,400),VSTACK(2,3,1,4))").errorCode).toBe("#DIV/0!");
    expect(evalF("=LEGACY.INTERCEPT(VSTACK(1200,1/0,950,400),VSTACK(2,3,1,4))").errorCode).toBe("#DIV/0!");
    expect(evalF("=LEGACY.STEYX(VSTACK(1200,1/0,950,400),VSTACK(2,3,1,4))").errorCode).toBe("#DIV/0!");
    expect(evalF("=LEGACY.FORECAST(5,VSTACK(1200,1/0,950,400),VSTACK(2,3,1,4))").errorCode).toBe("#DIV/0!");
    expect(evalF("=LEGACY.FORECAST(VSTACK(5,1/0),VSTACK(1,2,3),VSTACK(1,2,3))").errorCode).toBe("#DIV/0!");

    // RT48-02: Order-independent text skipping in VSTACK inside RSQ/FORECAST while direct scalar "bad" still fails #VALUE!
    const rsq1 = evalF('=LEGACY.RSQ(VSTACK("bad",1200,950,400),VSTACK(2,3,1,4))');
    expect(rsq1.status).toBe("OK");
    expect(Number(rsq1.value)).toBeGreaterThan(0);
    expect(evalF('=LEGACY.RSQ("bad",VSTACK(2,3,1,4))').errorCode).toBe("#VALUE!");

    // RT48-10: Scale-invariant STDEVA/VARA/STDEVPA (1e200 & 1e-200)!
    expect(Number(evalF("=LEGACY.STDEVA(1e200,2e200,3e200)").value)).toBeCloseTo(1e200, -190);
    expect(Number(evalF("=LEGACY.STDEVPA(1e200,2e200,3e200)").value) / 1e200).toBeCloseTo(Math.sqrt(2 / 3), 10);
    expect(Number(evalF("=LEGACY.VARA(1e150,2e150,3e150)").value) / 1e300).toBeCloseTo(1, 10);
    expect(Number(evalF("=LEGACY.STDEVA(1e-200,2e-200,3e-200)").value) / 1e-200).toBeCloseTo(1, 10);

    // RT48-11: ARRAYFORMULA broadcasts LEGACY.FORECAST over matrix targetX!
    const af = evalF("=ARRAYFORMULA(LEGACY.FORECAST(VSTACK(5,6),VSTACK(1200,850,950,400),VSTACK(2,3,1,4)))");
    expect(af.matrix?.length).toBe(2);
    expect(Number(af.matrix![0]![0])).toBeCloseTo(350, 8);
    expect(Number(af.matrix![1]![0])).toBeCloseTo(150, 8);
  });

  test("RT48-03, RT48-04, RT48-05, RT48-06: Apple/Alphabet 10-K totals, gross HTM ACL fallback, additive sub-buckets, qualified ACL/AOCI section transitions, ASC 220 AOCI signs & reverse-chronological 10-K date headers", async () => {
    // RT48-03: Apple/Alphabet 10-K layout with Cash Equivalents + Money Market Funds + Trading + Equity + BOTH Total Marketable Securities (excl cash) & Total Cash and Marketable Securities + Gross HTM with ACL!
    const b10k = buildCleanXlsxBytes([
      {
        name: "Apple_Treasury_10K",
        rows: [
          ["ASC 320 Marketable Securities (USD in millions)", "December 31, 2025", "December 31, 2024"],
          ["Money Market Funds", 60, 50],
          ["Short-Term Deposits", 40, 30], // Sum Cash Equiv = 100, 80
          ["Available-for-Sale (AFS) Debt Securities", null, null],
          ["Amortized Cost", 500, 400],
          ["Gross Unrealized Gains", 10, 8],
          ["Gross Unrealized Losses", 10, 8],
          ["Fair Value", 500, 400],
          ["Held-to-Maturity (HTM) Debt Securities", null, null],
          ["Amortized Cost", 400, 300],
          ["Allowance for Credit Losses", 4, 3], // Net HTM = 396, 297 (no explicit Net CV row!)
          ["Trading Debt Securities", 30, 20],
          ["Marketable Equity Securities", 20, 10], // Sum Trading/Eq = 50, 30
          ["Total Marketable Securities", 946, 727], // 500 + 396 + 50 = 946; 400 + 297 + 30 = 727 (excludes cash equiv!)
          ["Total Cash Equivalents and Marketable Securities", 1046, 807], // +100, +80!
          // RT48-04 + RT48-05 + RT48-06: Reverse-chronological date headers + qualified AFS AOCI & ACL rollforwards + multi-line reclass/tax/FX!
          ["Beginning AOCI Unrealized Gain/(Loss) on AFS Securities", 20, 10],
          ["Unrealized Holding Gains/(Losses) on Available-for-Sale Securities", 15, 22],
          ["Reclassification adjustment for realized gains included in net income", 5, 4], // -5, -4
          ["Less: reclassification adjustment for losses included in net income", -3, -2], // -(-3)=+3, -(-2)=+2
          ["Income Tax Expense", 4, 6], // -4, -6
          ["Foreign Currency Translation", 1, -4], // +1, -4
          ["Ending AOCI Unrealized Gain/(Loss) on AFS Securities", 30, 20], // FY24: 10+22-4+2-6-4 = 20; FY25: 20+15-5+3-4+1 = 30!
          ["Beginning Allowance for Credit Losses on AFS Securities", 3, 2],
          ["Credit Loss Provision on AFS Securities", 2, 2],
          ["Recoveries", 1, 0],
          ["Write-offs on AFS Securities", 2, 1],
          ["Ending Allowance for Credit Losses on AFS Securities", 4, 3], // Matches HTM ACL 4, 3!
        ],
      },
    ]);
    const r10k = runSecuritiesAudit({ xlsxModel: await parseXlsxBytes(b10k, "apple10k.xlsx") });
    expect(r10k.overallStatus).toBe("PASS");
    expect(r10k.failCount).toBe(0);
    // RT48-06: Reverse-chronological date headers ("December 31, 2025", "December 31, 2024") run carryforward checks AND pick 2025 as latest!
    expect(r10k.checks.some((c) => c.accountKey === "AOCI_CARRYFORWARD" && c.status === "PASS")).toBe(true);
    expect(r10k.checks.some((c) => c.accountKey === "SEC_ACL_CARRYFORWARD" && c.status === "PASS")).toBe(true);
    expect(r10k.metrics.latestTotalPortfolioPeriod).toBe("December 31, 2025");
    expect(r10k.metrics.latestTotalPortfolio).toBe(1_046_000_000);
  });

  test("RT48-07, RT48-08, RT48-09, RT48-12: Parenthesized (AFS)/(HTM)/(Loss) labels, unsigned realized loss watch, ACL<=Cost & cross-tie, 7C rollforward fallback, Deal-Room delta cascade & multi-sheet metrics + ACL FX export", async () => {
    // RT48-07: Parenthesized (AFS)/(HTM)/(Loss) labels + unsigned Realized Loss on Sale of AFS Debt Securities!
    const bParen = buildCleanXlsxBytes([
      {
        name: "Paren_Sec",
        rows: [
          ["ASC 320 Marketable Securities (USD in millions)", "FY 2025"],
          ["Amortized Cost (AFS)", 500],
          ["Gross Unrealized (Losses)", 20],
          ["Gross Unrealized Gains", 10],
          ["Net Unrealized (Loss)", -10],
          ["Fair Value (AFS)", 490],
          ["Amortized Cost (HTM)", 300],
          ["Fair Value (HTM)", 290],
          ["Net Realized Loss on Sale of AFS Debt Securities", 25], // Unsigned positive 25 on loss-only label -> 25/790 = 3.16% > 2% AMBER!
        ],
      },
    ]);
    const rParen = runSecuritiesAudit({ xlsxModel: await parseXlsxBytes(bParen, "paren.xlsx") });
    expect(rParen.failCount).toBe(0);
    expect(rParen.checks.some((c) => c.accountKey === "AFS_FV_BRIDGE" && c.status === "PASS")).toBe(true);
    expect(rParen.checks.some((c) => c.accountKey === "AFS_NET_UNREAL_PROOF" && c.status === "PASS")).toBe(true);
    expect(rParen.checks.some((c) => c.accountKey === "SEC320_FORCED_LIQUIDATION_WATCH" && c.status === "WARNING")).toBe(true);

    // RT48-08: ACL > Cost domain failure + Bucket ACL != END_SEC_ACL cross-tie failure + 7C fallback to END_SEC_ACL!
    const bAcl = buildCleanXlsxBytes([
      {
        name: "ACL_Audit",
        rows: [
          ["ASC 320 / ASC 326-30 Debt Securities (USD in millions)", "FY 2025"],
          ["Available-for-Sale Debt Securities", null],
          ["Amortized Cost", 100],
          ["Allowance for Credit Losses", 150], // > 100 Cost!
          ["Fair Value", 0],
          ["Beginning Allowance for Credit Losses", 10],
          ["Credit Loss Provision", 5],
          ["Ending Allowance for Credit Losses", 15], // != 150 AFS ACL!
        ],
      },
    ]);
    const rAcl = runSecuritiesAudit({ xlsxModel: await parseXlsxBytes(bAcl, "acl.xlsx") });
    expect(rAcl.checks.some((c) => c.accountKey === "AFS_ACL_EXCEEDS_COST" && c.status === "FAIL")).toBe(true);
    expect(rAcl.checks.some((c) => c.accountKey === "SEC320_ACL_CROSS_TIE" && c.status === "FAIL")).toBe(true);

    const b7c = buildCleanXlsxBytes([
      {
        name: "ACL_7C_Fallback",
        rows: [
          ["ASC 320 Debt Securities (USD in millions)", "FY 2025"],
          ["Available-for-Sale Debt Securities", null],
          ["Amortized Cost", 500],
          ["Gross Unrealized Gains", 10],
          ["Fair Value", 510],
          ["Beginning Allowance for Credit Losses", 40],
          ["Credit Loss Provision", 10],
          ["FX Translation", 2],
          ["Ending Allowance for Credit Losses", 52], // 52 / 500 = 10.4% > 5% AMBER!
        ],
      },
    ]);
    const r7c = runSecuritiesAudit({ xlsxModel: await parseXlsxBytes(b7c, "acl7c.xlsx") });
    expect(r7c.checks.some((c) => c.accountKey === "SEC320_CREDIT_IMPAIRMENT_WATCH" && c.status === "WARNING")).toBe(true);
    // RT48-12: Export includes ACL FX / Other column!
    const exp7c = await parseXlsxBytes(exportSecuritiesAuditXlsx(r7c), "exp7c.xlsx");
    const sched7c = exp7c.sheets.find((s) => s.name === "_Crossfoot_Sec320_Sched")!;
    expect(sched7c.cells.get("AC3")?.cachedValue).toBe("ACL FX / Other");
    expect(Number(sched7c.cells.get("AC4")?.cachedValue)).toBe(2_000_000);

    // RT48-09: Deal-Room single typo in AFS_FV (+10) cascades into PORTFOLIO_TOTAL_SUM -> 76/100 (NOT 52/100)!
    const bCasc = buildCleanXlsxBytes([
      {
        name: "Casc_AFS",
        rows: [
          ["ASC 320 Marketable Securities (USD in millions)", "FY 2025"],
          ["Available-for-Sale Debt Securities", null],
          ["Amortized Cost", 500],
          ["Gross Unrealized Gains", 10],
          ["Fair Value", 520], // Typo +10 (exp 510)
          ["Marketable Equity Securities", 90],
          ["Total Marketable Securities", 600], // True sum 510+90=600, but 520+90=610 (delta 10 matches AFS_FV_BRIDGE!)
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(bCasc, "casc.xlsx") });
    const s320 = dr.pillars.find((p) => p.id === "SECURITIES_ASC320")!;
    expect(s320.status).toBe("FAIL");
    expect(s320.score).toBe(76);

    // RT48-12: Multi-sheet metrics populate HTM metrics from Sheet 2 even when Sheet 1 is AFS-only!
    const bMulti = buildCleanXlsxBytes([
      {
        name: "AFS_EUR",
        rows: [
          ["IFRS 9 FVOCI AFS Securities (EUR in millions)", "FY 2025"],
          ["Amortized Cost", 200],
          ["Gross Unrealized Gains", 10],
          ["Fair Value", 210],
        ],
      },
      {
        name: "HTM_USD",
        rows: [
          ["ASC 320 HTM Securities (USD in millions)", "FY 2025"],
          ["Amortized Cost", 400],
          ["Gross Unrecognized Losses", 20],
          ["Fair Value", 380],
        ],
      },
    ]);
    const rMulti = runSecuritiesAudit({ xlsxModel: await parseXlsxBytes(bMulti, "multi.xlsx") });
    expect(rMulti.overallStatus).toBe("PASS");
    expect(rMulti.metrics.latestAfsFairValue).toBe(210_000_000);
    expect(rMulti.metrics.latestAfsCurrency).toBe("EUR");
    expect(rMulti.metrics.latestHtmAmortizedCost).toBe(400_000_000);
    expect(rMulti.metrics.latestHtmFairValue).toBe(380_000_000);
    expect(rMulti.metrics.latestHtmCurrency).toBe("USD");
  });
});
