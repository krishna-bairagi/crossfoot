import { describe, expect, test } from "bun:test";
import {
  runExecutiveDiligenceSuite,
  runLifeAnnuityReinsuranceAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportLifeAnnuityReinsuranceAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Round 97 Red-Team Regression Suite (RT97-01 .. RT97-22)", () => {
  test("RT97-01, RT97-02, RT97-04, RT97-05, RT97-06, RT97-07: Strict CAL vs ACL RBC, IFRS 17 CSM Carryforward, sub-100bps spread, (bps) row & no-space 150bps, (0.5%) negative pct & row scale ($ in millions)", async () => {
    // RT97-01 (1): 2x RBC typo on CAL sheet MUST FAIL (never masked by ACL 200% multiplier!)
    const calTypoWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "MetLife_CAL_Typo",
          rows: [
            ["MetLife — Statutory RBC ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Total Adjusted Capital (TAC)", 21000],
            ["Company Action Level (CAL)", 5000],
            ["NAIC RBC Ratio (%)", { value: 8.4, styleIdx: 4 }], // 840% = 2x true 420%!
          ],
        },
      ]),
      "cal_typo.xlsx",
    );
    const calRep = runLifeAnnuityReinsuranceAudit({ xlsxModel: calTypoWb });
    expect(calRep.checks.find((c) => c.kind === "LIFE_RBC_RATIO_PROOF")?.status).toBe("FAIL");

    // RT97-01 (2): ACL-only sheet (TAC=3000, ACL=1000 -> true RBC = 600%!) MUST NOT fire <350% watch!
    const aclWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Prudential_ACL",
          rows: [
            ["Prudential Financial — Statutory RBC ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Total Adjusted Capital (TAC)", 3000],
            ["Authorized Control Level (ACL)", 1000],
            ["NAIC RBC Ratio (%)", { value: 6.0, styleIdx: 4 }],
          ],
        },
      ]),
      "acl.xlsx",
    );
    const aclRep = runLifeAnnuityReinsuranceAudit({ xlsxModel: aclWb });
    expect(aclRep.overallStatus).toBe("PASS");
    expect(aclRep.checks.some((c) => c.kind === "LIFE_CAPITAL_BUFFER_WATCH")).toBe(false);

    // RT97-02: Multi-period IFRS 17 CSM Carryforward catches FY24 End != FY25 Beg!
    const csmCfWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "AIA_CSM",
          rows: [
            ["AIA Group — IFRS 17 CSM ($ in millions)"],
            ["Metric", "FY 2024", "FY 2025"],
            ["Beginning CSM", 50000, 99999], // Break vs FY24 Ending 51000!
            ["New Business CSM", 4500, 4800],
            ["CSM Interest Accretion", 1500, 1600],
            ["CSM Release", 5000, 5100],
            ["Experience Adjustments & Unlocking", 0, -300], // RT97-08 AIA label!
            ["Ending CSM", 51000, 100999],
          ],
        },
      ]),
      "aia_csm.xlsx",
    );
    const csmRep = runLifeAnnuityReinsuranceAudit({ xlsxModel: csmCfWb });
    expect(csmRep.checks.find((c) => c.kind === "LIFE_CSM_CARRYFORWARD_PROOF")?.status).toBe("FAIL");

    // RT97-04, RT97-05, RT97-06, RT97-07: Sub-100bps spread (0.75), (bps) row (150), no-space "150bps", negative "(0.5%)" & ($ in millions) override on ($ in thousands) sheet!
    const spreadWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Corebridge_Spread",
          rows: [
            ["Corebridge Financial — Annuity Spread ($ in thousands)"],
            ["Metric", "FY 2024", "FY 2025"],
            ["Net Premiums Earned", 42000000, 44000000],
            ["Net Investment Income ($ in millions)", 21000, 23000], // RT97-07: overrides thousands -> millions!
            ["Total Revenue", 63000000, 67000000],
            ["Net Investment Yield (%)", 5.25, "4.5%"],
            ["Cost of Funds (%)", 4.50, "5.0%"],
            ["Base Spread (%)", 0.75, "(0.5%)"], // RT97-04 (0.75 -> 0.75%) & RT97-06 ("(0.5%)" -> -0.5%!)
          ],
        },
      ]),
      "crbg.xlsx",
    );
    const spRep = runLifeAnnuityReinsuranceAudit({ xlsxModel: spreadWb });
    expect(spRep.checks.filter((c) => c.kind === "LIFE_REV_MIX_PROOF").every((c) => c.status === "PASS")).toBe(true);
    expect(spRep.checks.filter((c) => c.kind === "LIFE_NET_SPREAD_PROOF").every((c) => c.status === "PASS")).toBe(true);
    expect(spRep.schedule[0]!.netInvestmentSpreadPct).toBeCloseTo(0.75, 4);
    expect(spRep.schedule[1]!.netInvestmentSpreadPct).toBeCloseTo(-0.5, 4);

    // RT97-05: (bps) row label + no-space "150bps"
    const bpsWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Athene_Bps",
          rows: [
            ["Apollo / Athene — Annuity Spread ($ in millions)"],
            ["Metric", "FY 2024", "FY 2025"],
            ["Net Investment Yield (%)", 5.5, 5.6],
            ["Cost of Funds (%)", 4.0, 4.1],
            ["Net Investment Spread (bps)", 150, "150bps"],
          ],
        },
      ]),
      "bps.xlsx",
    );
    const bpsRep = runLifeAnnuityReinsuranceAudit({ xlsxModel: bpsWb });
    expect(bpsRep.overallStatus).toBe("PASS");
    expect(bpsRep.schedule[0]!.netInvestmentSpreadPct).toBeCloseTo(1.5, 4);
    expect(bpsRep.schedule[1]!.netInvestmentSpreadPct).toBeCloseTo(1.5, 4);
  });

  test("RT97-08, RT97-09, RT97-10, RT97-11, RT97-12, RT97-14, RT97-15, RT97-16, RT97-18, RT97-20: Issuer vocab, Tax in Op Income, Invested Assets vs AUM, Alt NII exclusion, anti-hijack, negative domain guards & dual RBC+Solvency II", async () => {
    // RT97-09, RT97-10, RT97-11: After-Tax Operating Income w/ Income Tax, Ending Invested Assets doesn't hijack Ending AUM, Alternative NII doesn't hijack NII!
    const metWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "MetLife_10K",
          rows: [
            ["MetLife Inc. — Life Insurance ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Net Premiums Earned", 48000],
            ["Alternative Net Investment Income", 1500], // MUST NOT steal NII!
            ["Net Investment Income", 12000],
            ["Total Revenue", 60000],
            ["Policyholder Benefits & Claims", 38000],
            ["Operating Expenses", 10000],
            ["DAC Amortization", 2000],
            ["Income Tax Expense", 2000],
            ["After-Tax Adjusted Operating Income", 8000], // 60000 - 38000 - 10000 - 2000 - 2000 = 8000!
            ["Beginning AUM", 400000],
            ["Deposits", 45000],
            ["Surrenders & Withdrawals", 32000],
            ["Market Return", 7000],
            ["Ending Invested Assets", 435000], // MUST NOT steal Ending AUM!
            ["Ending AUM", 420000],
            ["Net Investment Yield (%)", { value: 12000 / 410000, styleIdx: 4 }], // Computed on avg AUM 410000!
          ],
        },
      ]),
      "met10k.xlsx",
    );
    const metRep = runLifeAnnuityReinsuranceAudit({ xlsxModel: metWb });
    expect(metRep.checks.find((c) => c.kind === "LIFE_REV_MIX_PROOF")?.status).toBe("PASS");
    expect(metRep.checks.find((c) => c.kind === "LIFE_OP_INCOME_BRIDGE_PROOF")?.status).toBe("PASS");
    expect(metRep.checks.find((c) => c.kind === "LIFE_AUM_ROLLFORWARD_PROOF")?.status).toBe("PASS");
    expect(metRep.checks.find((c) => c.kind === "LIFE_INV_YIELD_PROOF")?.status).toBe("PASS");

    // RT97-12: Pure Asset Manager & Pure P&C Insurer (even with Solvency II / NAIC RBC) REJECTED!
    const amWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Global_Asset_Mgmt",
          rows: [
            ["Global Asset Management ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Asset Management Fees", 5000],
            ["Other Revenue", 500],
            ["Total Revenue", 5500],
            ["Beginning AUM", 500000],
            ["Ending AUM", 550000],
            ["Adjusted Equity", 10000],
            ["Diluted Shares (M)", 200],
            ["Book Value per Share", 50],
          ],
        },
      ]),
      "am.xlsx",
    );
    expect(runLifeAnnuityReinsuranceAudit({ xlsxModel: amWb }).overallStatus).toBe("NOT_DETECTED");

    const pcSolvWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Euro_PC",
          rows: [
            ["European P&C Insurer (€ in millions)"],
            ["Metric", "FY 2025"],
            ["Combined Ratio (%)", 92.5],
            ["Catastrophe Losses", 800],
            ["Eligible Own Funds", 12000],
            ["Solvency Capital Requirement (SCR)", 6000],
            ["Solvency II Coverage Ratio (%)", 200],
          ],
        },
      ]),
      "europc.xlsx",
    );
    expect(runLifeAnnuityReinsuranceAudit({ xlsxModel: pcSolvWb }).overallStatus).toBe("NOT_DETECTED");

    // RT97-14, RT97-15, RT97-18, RT97-20: Unformatted decimal RBC/S2, Dual RBC+S2 watches, negative domain guards & 55-col schedule export
    const dualWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Dual_Insurer",
          rows: [
            ["MetLife Dual US/EU Operations ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Invested Assets", -50000], // Negative domain FAIL!
            ["NAIC RBC Ratio (%)", 3.0], // Unformatted 3.0 -> 300% < 350% WATCH!
            ["Solvency II Ratio (%)", 1.5], // Unformatted 1.5 -> 150% < 175% WATCH!
            ["Total Debt", -1000], // Negative domain FAIL!
          ],
        },
      ]),
      "dual.xlsx",
    );
    const dualRep = runLifeAnnuityReinsuranceAudit({ xlsxModel: dualWb });
    expect(dualRep.checks.some((c) => c.accountKey === "LIFE_INVESTED_ASSETS_DOMAIN" && c.status === "FAIL")).toBe(true);
    expect(dualRep.checks.some((c) => c.accountKey === "LIFE_DEBT_DOMAIN" && c.status === "FAIL")).toBe(true);
    expect(dualRep.checks.some((c) => c.accountKey === "LIFE_CAPITAL_BUFFER_RBC_WATCH")).toBe(true);
    expect(dualRep.checks.some((c) => c.accountKey === "LIFE_CAPITAL_BUFFER_S2_WATCH")).toBe(true);
    const expWb = await parseXlsxBytes(exportLifeAnnuityReinsuranceAuditXlsx(dualRep), "dual_exp.xlsx");
    expect(expWb.sheets[1]!.cells.get("AW1")?.cachedValue).toBe("Eligible Own Funds");
  });

  test("RT97-13: Pillar 78 Deal-Room single-typo cascade dedup (NII, Policyholder Benefits & Adjusted Equity ex-AOCI)", async () => {
    // Single Adjusted Equity ex-AOCI typo (60000 -> 70000) cascades ROE -> BVPS + Fin Leverage (1 distinct fail -> score 75, NOT 25!)
    const eqTypoWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "MetLife_EqTypo",
          rows: [
            ["MetLife — Life & Annuity ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Adjusted Operating Income", 9000],
            ["Adjusted Stockholders' Equity ex-AOCI", 70000], // SINGLE TYPO (true = 60000)
            ["Adjusted Operating ROE (%)", { value: 9000 / 60000, styleIdx: 4 }],
            ["Diluted Shares Outstanding (M)", 750],
            ["Book Value per Share ex-AOCI ($/sh)", 80.0],
            ["Total Corporate Debt", 15000],
            ["Financial Leverage Ratio (%)", { value: 15000 / 75000, styleIdx: 4 }],
          ],
        },
      ]),
      "eqtypo.xlsx",
    );
    const dr = runExecutiveDiligenceSuite({ xlsxModel: eqTypoWb });
    const p78 = dr.pillars.find((p) => p.id === "LIFE_ANNUITY_REINSURANCE")!;
    expect(p78.status).toBe("FAIL");
    expect(p78.score).toBe(75); // 100 - 1*25 = 75 (NOT 25!)
  });

  test("RT97-03 & RT97-19: VSTACK/HSTACK MAX_RANGE_CELLS cap, LEGACY.* boolean rejection, WRAPROWS trailing empty 3rd arg = 0 & CHOOSEROWS range index", () => {
    const ctx = {
      currentSheet: "Model",
      getCellValue: (_s: string, col: number, row: number) => {
        if (col === 4 && row === 1) return { status: "OK" as const, value: 1 };
        if (col === 4 && row === 2) return { status: "OK" as const, value: 3 };
        return { status: "OK" as const, value: row * 10 + col };
      },
    };

    // RT97-03: VSTACK / HSTACK cell cap prevents OOM DoS!
    expect(evaluateFormula("=LEGACY.VSTACK(A1:A15000,B1:B15000)", ctx).status).toBe("UNSUPPORTED");
    expect(evaluateFormula("=LEGACY.HSTACK(A1:GR1,A1:A200)", ctx).status).toBe("UNSUPPORTED");

    // RT97-19: Consistent boolean guards across LEGACY.TAKE/DROP/TOCOL/CHOOSEROWS
    expect(evaluateFormula("=LEGACY.TAKE(A1:B3,TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.TOCOL(A1:B3,TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.CHOOSEROWS(A1:B3,TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // RT97-19: WRAPROWS / WRAPCOLS trailing empty 3rd arg pads with 0!
    expect(evaluateFormula("=LEGACY.WRAPROWS(A1:C1,2,)", ctx).matrix).toEqual([[11, 12], [13, 0]]);
    expect(evaluateFormula("=LEGACY.WRAPCOLS(A1:C1,2,)", ctx).matrix).toEqual([[11, 13], [12, 0]]);

    // RT97-19: CHOOSEROWS supports 1D range index argument (D1:D2 = {1, 3})!
    expect(evaluateFormula("=LEGACY.CHOOSEROWS(A1:B3,D1:D2)", ctx).matrix).toEqual([[11, 12], [31, 32]]);
  });
});
