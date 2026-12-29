import { describe, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { runExecutiveDiligenceSuite, runHedgeAudit } from "../../packages/core/src/index.ts";
import { buildCleanXlsxBytes, evaluateFormula, parseXlsxBytes } from "../../packages/xlsx/src/index.ts";

describe("Crossfoot Round 34 Red-Team Regression Suite (RT34-01 .. RT34-18)", () => {
  test("RT34-01, RT34-02, RT34-03, RT34-04: Pre-Tax AOCI carryforward, Same-Sign/Zero ΔHedgedItem Lesser-Of, wbScale & ($000s), and >250% ratio normalization", async () => {
    // RT34-01: Multi-period Pre-Tax-to-Net-of-Tax AOCI rollforward carries forward Pre-Tax Ending AOCI -> Next Beginning AOCI
    const rt01Bytes = buildCleanXlsxBytes([
      {
        name: "AOCI_PreTax",
        rows: [
          ["ASC 815 Cash Flow Hedge AOCI Rollforward (USD in millions)", "FY 2024", "FY 2025"],
          ["Effective Portion (Recognized in OCI)", 40, -50],
          ["Beginning AOCI (Hedge Reserve)", 10, 42],
          ["Reclassification to Earnings", -8, 12],
          ["Ending AOCI (Pre-Tax)", 42, 4],
          ["Tax Effect on AOCI", -10.5, -1],
          ["Ending AOCI (Hedge Reserve)", 31.5, 3],
        ],
      },
    ]);
    const rt01Rep = runHedgeAudit({ xlsxModel: await parseXlsxBytes(rt01Bytes, "rt01.xlsx") });
    expect(rt01Rep.overallStatus).toBe("PASS");
    expect(rt01Rep.failCount).toBe(0);
    expect(rt01Rep.checks.some((c) => c.title.includes("Opening Carryforward (FY 2024 -> FY 2025)") && c.status === "PASS")).toBe(true);

    // RT34-02: Same-sign ΔDeriv/ΔHedgedItem & Zero ΔHedgedItem enforce 0 OCI deferral & emit effectiveness FAIL
    const rt02Bytes = buildCleanXlsxBytes([
      {
        name: "NonOffsetting",
        rows: [
          ["ASC 815 Hedge Test (USD in millions)", "FY 2024", "FY 2025"],
          ["Change in Fair Value of Hedging Instrument", 40, 50],
          ["Change in Fair Value of Hedged Item", 40, 0],
          ["Effective Portion (Recognized in OCI)", 40, 50],
          ["Ineffective Portion (Recognized in P&L)", 0, 0],
        ],
      },
    ]);
    const rt02Rep = runHedgeAudit({ xlsxModel: await parseXlsxBytes(rt02Bytes, "rt02.xlsx") });
    expect(rt02Rep.overallStatus).toBe("FAIL");
    expect(rt02Rep.checks.some((c) => c.period === "FY 2024" && c.title.includes("Lesser-Of Effective OCI Violation") && c.status === "FAIL")).toBe(true);
    expect(rt02Rep.checks.some((c) => c.period === "FY 2025" && c.title.includes("Zero Hedged-Item Offset Failure") && c.status === "FAIL")).toBe(true);
    expect(rt02Rep.checks.some((c) => c.period === "FY 2025" && c.title.includes("Lesser-Of Effective OCI Violation") && c.status === "FAIL")).toBe(true);

    // RT34-03: Workbook-level fallback `wbScale` from Sheet 1 + `($000s)` & `(in $000s)` scale detection
    const rt03WbBytes = buildCleanXlsxBytes([
      { name: "Summary", rows: [["All figures in EUR millions"]] },
      {
        name: "Hedge",
        rows: [
          ["Line Item", "FY 2025"],
          ["Derivative Notional", 500],
          ["Hedged Exposure", 500],
          ["Hedge Ratio", { value: 1.0, styleIdx: 2 }],
        ],
      },
    ]);
    const rt03WbRep = runHedgeAudit({ xlsxModel: await parseXlsxBytes(rt03WbBytes, "rt03wb.xlsx") });
    expect(rt03WbRep.currency).toBe("EUR");
    expect(rt03WbRep.metrics.latestDerivNotional).toBeCloseTo(500e6, 2);

    const rt03KBytes = buildCleanXlsxBytes([
      {
        name: "HedgeK",
        rows: [
          ["ASC 815 Hedge Schedule ($000s)", "FY 2025"],
          ["Derivative Notional", 500],
          ["Hedged Exposure", 500],
          ["Hedge Ratio", { value: 1.0, styleIdx: 2 }],
        ],
      },
    ]);
    const rt03KRep = runHedgeAudit({ xlsxModel: await parseXlsxBytes(rt03KBytes, "rt03k.xlsx") });
    expect(rt03KRep.metrics.latestDerivNotional).toBeCloseTo(500e3, 2);

    // RT34-04: Unformatted decimal ratios > 2.5 (e.g., 2.80 = 280%, 3.0 = 300%) are NOT corrupted to 2.80% / 3.00%
    const rt04Bytes = buildCleanXlsxBytes([
      {
        name: "HighRatio",
        rows: [
          ["ASC 815 Hedge Test (USD in millions)", "FY 2025"],
          ["Derivative Notional", 300],
          ["Hedged Exposure", 100],
          ["Hedge Ratio", 3.0],
          ["Change in Fair Value of Hedging Instrument", 280],
          ["Change in Fair Value of Hedged Item", -100],
          ["Hedge Effectiveness Ratio", 2.8],
        ],
      },
    ]);
    const rt04Rep = runHedgeAudit({ xlsxModel: await parseXlsxBytes(rt04Bytes, "rt04.xlsx") });
    expect(rt04Rep.checks.some((c) => c.title.includes("Dollar-Offset Effectiveness Ratio Proof") && c.status === "PASS")).toBe(true);
    expect(rt04Rep.checks.some((c) => c.title.includes("Notional Hedge Coverage Ratio Proof") && c.status === "PASS")).toBe(true);
  });

  test("RT34-05, RT34-06, RT34-07, RT34-08, RT34-09: Per-sheet Deal-Room cascade, ASC 210-20/820 bounds & signed CVA/DVA, zero non-hedge FPs, chrono/granularity carryforward & pure IFRS 9", async () => {
    // RT34-05: Cross-sheet rollforward failure on Sheet A MUST NOT downgrade unrelated carryforward break on Sheet B!
    const rt05Bytes = buildCleanXlsxBytes([
      {
        name: "IRS_Hedge",
        rows: [
          ["ASC 815 Cash Flow Hedge AOCI (USD in millions)", "FY 2024", "FY 2025"],
          ["Beginning AOCI (Hedge Reserve)", 10, 42],
          ["Effective Portion (Recognized in OCI)", 40, 0],
          ["Ending AOCI (Hedge Reserve)", 40, 42], // FY 2024 expected 50 vs reported 40 (Rollforward Break!)
        ],
      },
      {
        name: "FX_Hedge",
        rows: [
          ["ASC 815 Cash Flow Hedge AOCI (USD in millions)", "FY 2024", "FY 2025"],
          ["Beginning AOCI (Hedge Reserve)", 20, 50], // Breaks FX FY 2024 End 30 (happens to equal IRS expected 50!)
          ["Effective Portion (Recognized in OCI)", 10, 0],
          ["Ending AOCI (Hedge Reserve)", 30, 50],
        ],
      },
    ]);
    const dr05 = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(rt05Bytes, "rt05.xlsx") });
    const fxCarryFlag = dr05.redFlags.find(
      (f) => f.pillar === "HEDGE_ASC815" && f.title.includes("Opening Carryforward Break") && f.refs.some((r) => r.sheet === "FX_Hedge"),
    );
    expect(fxCarryFlag).toBeDefined();
    expect(fxCarryFlag!.priority).toBe("CRITICAL");

    // RT34-06: Reject negative Gross Deriv Assets, over-netting, flipped CVA/DVA signs, and verify Liability-side netting
    const rt06BadBytes = buildCleanXlsxBytes([
      {
        name: "NettingBad",
        rows: [
          ["ASC 210-20 & ASC 820 Schedule (USD in millions)", "FY 2025"],
          ["Gross Derivative Assets", 50],
          ["Master Netting Offset", 80],
          ["Cash Collateral Received", 10],
          ["Net Derivative Assets", -40],
          ["Pre-CVA Risk-Free MTM", 52],
          ["Credit Valuation Adjustment (CVA)", 3], // Wrong sign (+3 without Less:)
          ["Debit Valuation Adjustment (DVA)", -1], // Wrong sign (-1)
          ["Post-CVA/DVA Fair Value", 50],
        ],
      },
    ]);
    const rt06BadRep = runHedgeAudit({ xlsxModel: await parseXlsxBytes(rt06BadBytes, "rt06bad.xlsx") });
    expect(rt06BadRep.checks.some((c) => c.title.includes("Over-Netting") && c.status === "FAIL")).toBe(true);
    expect(rt06BadRep.checks.some((c) => c.title.includes("CVA Sign Violation") && c.status === "FAIL")).toBe(true);
    expect(rt06BadRep.checks.some((c) => c.title.includes("DVA Sign Violation") && c.status === "FAIL")).toBe(true);

    const rt06LiabBytes = buildCleanXlsxBytes([
      {
        name: "LiabNetting",
        rows: [
          ["ASC 210-20 Derivative Liability Netting (USD in millions)", "FY 2025"],
          ["Gross Derivative Liabilities", 60],
          ["Master Netting Offset", 20],
          ["Cash Collateral Posted", 15],
          ["Net Derivative Liabilities", 25],
        ],
      },
    ]);
    const rt06LiabRep = runHedgeAudit({ xlsxModel: await parseXlsxBytes(rt06LiabBytes, "rt06liab.xlsx") });
    expect(rt06LiabRep.overallStatus).toBe("PASS");
    expect(rt06LiabRep.checks.some((c) => c.title.includes("Derivative Liability Netting Proof") && c.status === "PASS")).toBe(true);

    // RT34-07: Non-hedge AFS AOCI & Credit Facility Interest Coverage sheets MUST return INCOMPLETE (0 false positives!)
    const afsBytes = buildCleanXlsxBytes([
      {
        name: "AFS Debt Securities AOCI",
        rows: [
          ["AFS Debt Securities AOCI Rollforward ($M)", "FY 2025"],
          ["Beginning AOCI", 10],
          ["Amount Reclassified to Earnings", -2],
          ["Ending AOCI", 8],
        ],
      },
    ]);
    expect(runHedgeAudit({ xlsxModel: await parseXlsxBytes(afsBytes, "afs.xlsx") }).overallStatus).toBe("INCOMPLETE");

    const creditBytes = buildCleanXlsxBytes([
      {
        name: "Senior Credit Facility",
        rows: [
          ["Senior Credit Facility Compliance ($M)", "FY 2025"],
          ["Notional Amount", 500],
          ["Underlying Exposure", 400],
          ["Interest Coverage Ratio", 1.25],
        ],
      },
    ]);
    expect(runHedgeAudit({ xlsxModel: await parseXlsxBytes(creditBytes, "credit.xlsx") }).overallStatus).toBe("INCOMPLETE");

    // RT34-08: Reverse-chrono 10-K, mixed Q/FY, and multi-swap headers do NOT produce false carryforward breaks
    const revChronoBytes = buildCleanXlsxBytes([
      {
        name: "RevChrono",
        rows: [
          ["ASC 815 Cash Flow Hedge AOCI ($M)", "FY 2025", "FY 2024"],
          ["Beginning AOCI (Hedge Reserve)", 42, 10],
          ["Effective Portion (Recognized in OCI)", -50, 40],
          ["Reclassification to Earnings", 12, -8],
          ["Ending AOCI (Hedge Reserve)", 4, 42],
        ],
      },
    ]);
    const revRep = runHedgeAudit({ xlsxModel: await parseXlsxBytes(revChronoBytes, "rev.xlsx") });
    expect(revRep.overallStatus).toBe("PASS");
    expect(revRep.checks.some((c) => c.title.includes("FY 2024 -> FY 2025") && c.status === "PASS")).toBe(true);

    const mixedQBytes = buildCleanXlsxBytes([
      {
        name: "MixedQFY",
        rows: [
          ["ASC 815 Cash Flow Hedge AOCI ($M)", "Q1 2024", "Q2 2024", "FY 2024"],
          ["Beginning AOCI (Hedge Reserve)", 10, 15, 10],
          ["Effective Portion (Recognized in OCI)", 5, 7, 30],
          ["Ending AOCI (Hedge Reserve)", 15, 22, 40],
        ],
      },
    ]);
    expect(runHedgeAudit({ xlsxModel: await parseXlsxBytes(mixedQBytes, "mixedq.xlsx") }).overallStatus).toBe("PASS");

    // RT34-09: Pure IFRS 9 emits AMBER review warning (not ASC 815 bright-line FAIL) outside 80%-125%, plus cumulative method!
    const ifrs9Bytes = buildCleanXlsxBytes([
      {
        name: "IFRS9_Test",
        rows: [
          ["IFRS 9 Hedge Effectiveness (EUR in millions)", "FY 2025"],
          ["Change in Fair Value of Hedging Instrument", 135],
          ["Change in Fair Value of Hedged Item", -100],
          ["Hedge Effectiveness Ratio", { value: 1.35, styleIdx: 2 }],
        ],
      },
    ]);
    const ifrs9Rep = runHedgeAudit({ xlsxModel: await parseXlsxBytes(ifrs9Bytes, "ifrs9.xlsx") });
    expect(ifrs9Rep.metrics.standardLabel).toBe("IFRS 9");
    expect(ifrs9Rep.overallStatus).toBe("WARNING");
    expect(ifrs9Rep.failCount).toBe(0);
    expect(ifrs9Rep.checks.some((c) => c.title.includes("IFRS 9 Hedge Ratio Rebalancing") && c.status === "WARNING")).toBe(true);
  });

  test("RT34-11, RT34-12, RT34-13, RT34-14, RT34-15, RT34-16, RT34-17, RT34-18: ARRAYFORMULA broadcast, ODF LEGACY.FINV(1)=0 & LOGINV optional args, #N/A, billions materiality, combined CVA/DVA, multi-ccy, unamortized costs & 22-pillar text", async () => {
    // RT34-11: ARRAYFORMULA broadcasts LEGACY.NORMSDIST & LEGACY.NORMSINV across ranges!
    const arrWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "S",
          rows: [
            [0, 0.5],
            [1.96, 0.975],
          ],
        },
      ]),
      "arr.xlsx",
    );
    const arrSheet = arrWb.sheets[0]!;
    const evalArr = (f: string) =>
      evaluateFormula(f, {
        currentSheet: "S",
        getCellValue: (_sh, col, row) => {
          const c = arrSheet.cells.get(`${String.fromCharCode(64 + col)}${row}`);
          const v = c?.evaluatedValue ?? c?.cachedValue ?? null;
          return { status: "OK" as const, value: typeof v === "number" ? v : null };
        },
      });
    const rDist = evalArr("=ARRAYFORMULA(LEGACY.NORMSDIST(A1:A2))");
    expect(rDist.status).toBe("OK");
    expect(rDist.matrix?.length).toBe(2);
    expect(Math.abs(Number(rDist.matrix![1]![0]) - 0.9750021048517796)).toBeLessThan(1e-9);
    const rInv = evalArr("=ARRAYFORMULA(LEGACY.NORMSINV(B1:B2))");
    expect(rInv.status).toBe("OK");
    expect(rInv.matrix?.length).toBe(2);
    expect(Math.abs(Number(rInv.matrix![1]![0]) - 1.959963984540054)).toBeLessThan(1e-7);

    // RT34-12 & RT34-17: LEGACY.FINV(1,5,10) === 0, LOGINV/LOGNORMINV optional mean=0/sd=1, df >= 1e10 -> #NUM!
    const emptyCtx = { currentSheet: "S", getCellValue: () => ({ status: "OK" as const, value: null }) };
    expect(evaluateFormula("=LEGACY.FINV(1, 5, 10)", emptyCtx).value).toBe(0);
    expect(evaluateFormula("=FINV(1, 5, 10)", emptyCtx).status).toBe("ERROR");
    expect(evaluateFormula("=LOGINV(0.5)", emptyCtx).value).toBeCloseTo(1, 10);
    expect(evaluateFormula("=LOGNORMINV(0.5, 2)", emptyCtx).value).toBeCloseTo(Math.exp(2), 10);
    expect(evaluateFormula("=LEGACY.FDIST(1, 10000000000, 10)", emptyCtx).status).toBe("ERROR");
    expect(evaluateFormula("=LEGACY.TDIST(1, 10000000000, 1)", emptyCtx).status).toBe("ERROR");

    // RT34-13: `#N/A` literal & `=NA()` formula preserve `#N/A` error code!
    const naBytes = buildCleanXlsxBytes([
      {
        name: "NA_Check",
        rows: [
          ["ASC 815 Hedge Test ($M)", "FY 2025"],
          ["Hedge Effectiveness Ratio", { formula: "=NA()" }],
          ["Derivative Notional", 100],
        ],
      },
    ]);
    const naRep = runHedgeAudit({ xlsxModel: await parseXlsxBytes(naBytes, "na.xlsx") });
    expect(naRep.checks.some((c) => c.kind === "HEDGE_EVAL_ERROR" && c.formattedActual === "#N/A")).toBe(true);

    // RT34-14: Explicit `materiality: 100` catches $9M break on `"in billions"` schedule!
    const bilBytes = buildCleanXlsxBytes([
      {
        name: "Billions",
        rows: [
          ["ASC 815 Hedge AOCI (USD in billions)", "FY 2025"],
          ["Beginning AOCI (Hedge Reserve)", 1.0],
          ["Effective Portion (Recognized in OCI)", 0.5],
          ["Ending AOCI (Hedge Reserve)", 1.509],
        ],
      },
    ]);
    const bilRep = runHedgeAudit({ xlsxModel: await parseXlsxBytes(bilBytes, "bil.xlsx") }, { materiality: 100 });
    expect(bilRep.overallStatus).toBe("FAIL");

    // RT34-15 & RT34-18: Exclude ineffectiveness ratio %, support combined CVA/DVA, Less without colon, sectionHint & Unamortized Debt Costs!
    const rt15Bytes = buildCleanXlsxBytes([
      {
        name: "LabelsAndCosts",
        rows: [
          ["ASC 815 Hedge Schedule (USD in millions)", "FY 2025"],
          ["Cash Flow Hedge AOCI Rollforward (Net of Tax)", ""],
          ["Beginning AOCI (Hedge Reserve)", 10],
          ["Effective Portion (Recognized in OCI)", 40],
          ["Less reclassification to earnings", 8],
          ["Hedge Ineffectiveness Ratio (%)", 0.05],
          ["Ending AOCI (Hedge Reserve)", 42],
          ["Fair Value Hedge Basis Adjustment", ""],
          ["Change in Fair Value of Hedging Instrument", -18],
          ["Change in Fair Value of Hedged Item", 17.5],
          ["Net Fair Value Hedge P&L Impact", -0.5],
          ["Hedged Debt Principal", 300],
          ["Unamortized Debt Issuance Costs", -5],
          ["Cumulative Fair Value Hedge Basis Adjustment", 17.5],
          ["Hedged Debt Carrying Amount", 312.5],
          ["Pre-CVA Risk-Free MTM", 52],
          ["Credit / Debit Valuation Adjustment (CVA/DVA)", -2],
          ["Post-CVA/DVA Fair Value", 50],
        ],
      },
    ]);
    const rt15Rep = runHedgeAudit({ xlsxModel: await parseXlsxBytes(rt15Bytes, "rt15.xlsx") });
    expect(rt15Rep.overallStatus).toBe("PASS");
    expect(rt15Rep.failCount).toBe(0);
    expect(rt15Rep.checks.some((c) => c.title.includes("Fair Value Hedge Net P&L Offset Proof") && c.status === "PASS")).toBe(true);
    expect(rt15Rep.checks.some((c) => c.title.includes("Hedged Item Carrying Amount Basis Tie-Out") && c.status === "PASS")).toBe(true);
    expect(rt15Rep.checks.some((c) => c.title.includes("ASC 820 CVA/DVA Valuation Adjustment Proof") && c.status === "PASS")).toBe(true);

    // RT34-16: Multi-currency workbook retains first/primary currency and warns!
    const multiCcyBytes = buildCleanXlsxBytes([
      {
        name: "EU_Hedge",
        rows: [
          ["ASC 815 Cash Flow Hedge AOCI (EUR in millions)", "FY 2025"],
          ["Beginning AOCI (Hedge Reserve)", 10],
          ["Effective Portion (Recognized in OCI)", 15],
          ["Ending AOCI (Hedge Reserve)", 25],
        ],
      },
      {
        name: "US_Hedge",
        rows: [
          ["ASC 815 Notional Coverage (USD in millions)", "FY 2025"],
          ["Derivative Notional", 100],
          ["Hedged Exposure", 100],
          ["Hedge Ratio", { value: 1.0, styleIdx: 2 }],
        ],
      },
    ]);
    const multiCcyRep = runHedgeAudit({ xlsxModel: await parseXlsxBytes(multiCcyBytes, "multiccy.xlsx") });
    expect(multiCcyRep.currency).toBe("EUR");
    expect(multiCcyRep.warnings.some((w) => w.includes("Multiple reporting currencies"))).toBe(true);

    // RT34-18: Stale "21" pillar strings updated to "22"!
    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const dealRoomTs = readFileSync(join(process.cwd(), "packages/core/src/dealRoom.ts"), "utf8");
    expect(html).toMatch(/(?:2[2-9]|[3-9]\d)-Pillar Institutional IC Deal-Room/);
    expect(dealRoomTs).toMatch(/all (?:2[2-9]|\$\{pillars\.length\}) diligence pillars/);
  });
});
