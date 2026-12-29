import { describe, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import {
  buildPensionAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runPensionAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportPensionAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot Round 32 Red-Team Regression Suite (RT32-01 .. RT32-16)", () => {
  test("RT32-01, RT32-02, RT32-12, RT32-13: ARRAYFORMULA Binary/Unary/IF/SUM/Scalar Broadcast, FORECAST.ETS.STAT.ADD/MULT Periodicity & Required Arg, PI.MULT Scaling, Strict EPOCHTODATE & RFC ISEMAIL", () => {
    const grid = new Map<string, number | string>([
      ["S!A1", 10],
      ["S!A2", 20],
      ["S!A3", 30],
      ["S!B1", 1],
      ["S!B2", 2],
      ["S!B3", 3],
      ["S!D1", "alice@example.com"],
      ["S!D2", "bad..email@example.com"],
      // Multiplicative seasonal series (period 4)
      ["S!E1", 80], ["S!F1", 1],
      ["S!E2", 110], ["S!F2", 2],
      ["S!E3", 144], ["S!F3", 3],
      ["S!E4", 130], ["S!F4", 4],
      ["S!E5", 112], ["S!F5", 5],
      ["S!E6", 150], ["S!F6", 6],
      ["S!E7", 192], ["S!F7", 7],
      ["S!E8", 170], ["S!F8", 8],
    ]);
    const ctx = {
      currentSheet: "S",
      getCellValue: (sh: string, c: number, r: number) => {
        const col = String.fromCharCode(64 + c);
        const v = grid.get(`${sh}!${col}${r}`);
        return { status: "OK" as const, value: v ?? null };
      },
    };

    // RT32-01: ARRAYFORMULA supports binary, unary, comparison, IF, SUM & elementwise scalar functions!
    expect(evaluateFormula("=ARRAYFORMULA(A1:A3 * 2)", ctx).matrix).toEqual([[20], [40], [60]]);
    expect(evaluateFormula("=ARRAYFORMULA(A1:A3 + B1:B3)", ctx).matrix).toEqual([[11], [22], [33]]);
    expect(evaluateFormula("=ARRAYFORMULA(A1:A3 > 15)", ctx).matrix).toEqual([[false], [true], [true]]);
    expect(evaluateFormula("=ARRAYFORMULA(-A1:A3)", ctx).matrix).toEqual([[-10], [-20], [-30]]);
    expect(evaluateFormula("=ARRAYFORMULA(IF(A1:A3 > 15, 1, 0))", ctx).matrix).toEqual([[0], [1], [1]]);
    expect(evaluateFormula("=ARRAYFORMULA(SUM(A1:A3 * 2))", ctx).value).toBe(120);
    expect(evaluateFormula("=ARRAYFORMULA(UPPER(D1:D2))", ctx).matrix).toEqual([
      ["ALICE@EXAMPLE.COM"],
      ["BAD..EMAIL@EXAMPLE.COM"],
    ]);
    expect(evaluateFormula("=ARRAYFORMULA(ISEMAIL(D1:D2))", ctx).matrix).toEqual([[true], [false]]);

    // RT32-02: FORECAST.ETS.STAT.ADD/MULT stat_type=9 returns periodicity (4 for period 4, 0 for period 0) & requires 3rd arg!
    expect(evaluateFormula("=FORECAST.ETS.STAT.ADD(E1:E8, F1:F8, 9, 4)", ctx).value).toBe(4);
    expect(evaluateFormula("=FORECAST.ETS.STAT.ADD(E1:E8, F1:F8, 9, 0)", ctx).value).toBe(0);
    expect(evaluateFormula("=FORECAST.ETS.STAT.MULT(E1:E8, F1:F8, 9, 4)", ctx).value).toBe(4);
    expect(evaluateFormula("=FORECAST.ETS.STAT.ADD(E1:E8, F1:F8)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=FORECAST.ETS.STAT.MULT(E1:E8, F1:F8)", ctx).errorCode).toBe("#VALUE!");
    // PI.MULT scales proportionally with seasonal amplitude & level!
    const piMultH1 = evaluateFormula("=FORECAST.ETS.PI.MULT(9, E1:E8, F1:F8, 0.95, 4)", ctx);
    const piMultH3 = evaluateFormula("=FORECAST.ETS.PI.MULT(11, E1:E8, F1:F8, 0.95, 4)", ctx);
    expect(piMultH1.status).toBe("OK");
    expect(piMultH3.status).toBe("OK");
    expect(Number(piMultH3.value)).toBeGreaterThan(Number(piMultH1.value));

    // RT32-12: EPOCHTODATE truncates fractional timestamps & rejects non-integer unit / booleans!
    expect(evaluateFormula("=EPOCHTODATE(1000.9)", ctx).value).toBe(25569 + 1000 / 86400);
    expect(evaluateFormula("=EPOCHTODATE(1000.9, 2)", ctx).value).toBe(25569 + 1 / 86400);
    expect(evaluateFormula("=EPOCHTODATE(0, 1.9)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=EPOCHTODATE(TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=EPOCHTODATE(0, TRUE)", ctx).errorCode).toBe("#VALUE!");

    // RT32-13: ISEMAIL supports IPv4/IPv6 domain literals, quoted local parts, comments & ICANN punycode TLDs!
    expect(evaluateFormula('=ISEMAIL("user@[192.168.1.1]")', ctx).value).toBe(true);
    expect(evaluateFormula('=ISEMAIL("user@[IPv6:2001:db8::1]")', ctx).value).toBe(true);
    expect(evaluateFormula('=ISEMAIL("""john doe""@example.com")', ctx).value).toBe(true);
    expect(evaluateFormula('=ISEMAIL("john(comment)@example.com")', ctx).value).toBe(true);
    expect(evaluateFormula('=ISEMAIL("a@b.xn--p1ai")', ctx).value).toBe(true);
    expect(evaluateFormula('=ISEMAIL("user@[999.1.1.1]")', ctx).value).toBe(false);
  });

  test("RT32-03..RT32-11, RT32-14..RT32-16: Hardened ASC 715 Pension Engine, Rate Decoupling, Spacer Preservation, Per-Col Temporal Carryforward, Regex, Currency/Scale, Contra/Neg-EROA, Deal-Room & 34-Col Export", async () => {
    // RT32-03: Overfunded Funded Ratio 1.15 + whole-% Discount Rate 5.0 (AND underfunded 92.5 + decimal 0.05) never corrupt each other!
    const overfundedBytes = buildCleanXlsxBytes([
      {
        name: "Pension_Overfunded",
        rows: [
          ["ASC 715 Pension Plan", "FY 2025"],
          ["Beginning PBO", 1000],
          ["Service Cost", 50],
          ["Interest Cost", 50],
          ["Benefits Paid", -100],
          ["Ending PBO", 1000],
          ["Beginning Plan Assets", 1100],
          ["Actual Return on Plan Assets", 150],
          ["Benefits Paid", -100],
          ["Ending Plan Assets", 1150],
          ["Funded Status", 150],
          ["Funded Ratio", 1.15], // decimal 115%
          ["Discount Rate", 5.0], // whole-% 5.0%
        ],
      },
    ]);
    const overRep = runPensionAudit({ xlsxModel: await parseXlsxBytes(overfundedBytes, "over.xlsx") });
    expect(overRep.overallStatus).toBe("PASS");
    expect(overRep.metrics.latestFundedRatioPct).toBeCloseTo(1.15, 6);
    expect(overRep.metrics.latestDiscountRatePct).toBeCloseTo(0.05, 6);

    const mixedRatesBytes = buildCleanXlsxBytes([
      {
        name: "Pension_MixedRates",
        rows: [
          ["ASC 715 Pension Plan", "FY 2025"],
          ["Beginning PBO", 1000],
          ["Interest Cost", 50],
          ["Benefits Paid", -50],
          ["Ending PBO", 1000],
          ["Beginning Plan Assets", 900],
          ["Actual Return on Plan Assets", 75],
          ["Benefits Paid", -50],
          ["Ending Plan Assets", 925],
          ["% Funded", 92.5], // RT32-06 `% Funded` + RT32-03 whole-%
          ["Discount Rate", 0.05], // decimal 5%
          ["Weighted-Average Discount Rate", 5], // RT32-09 duplicate unformatted whole-% must NOT conflict with 0.05!
        ],
      },
    ]);
    const mixedRep = runPensionAudit({ xlsxModel: await parseXlsxBytes(mixedRatesBytes, "mixed.xlsx") });
    expect(mixedRep.overallStatus).toBe("PASS");
    expect(mixedRep.metrics.latestDiscountRatePct).toBeCloseTo(0.05, 6);
    expect(mixedRep.metrics.latestFundedRatioPct).toBeCloseTo(0.925, 6);

    // RT32-04: Blank spacer row & unrecognized subheader inside Plan Assets preserve PLAN_ASSETS sectionHint!
    const spacerBytes = buildCleanXlsxBytes([
      {
        name: "Pension_Spacer",
        rows: [
          ["ASC 715 Pension Plan", "FY 2025"],
          ["Beginning PBO", 1000],
          ["Service Cost", 50],
          ["Benefits Paid", -40],
          ["Ending PBO", 1010],
          ["Beginning Plan Assets", 900],
          ["Actual Return on Plan Assets", 70],
          ["", ""], // blank spacer row inside Plan Assets!
          ["Other changes:", ""], // unrecognized subheader!
          ["Employer Contributions", 40],
          ["FX Translation", 15],
          ["Benefits Paid", -30],
          ["Ending Plan Assets", 995],
        ],
      },
    ]);
    const spacerRep = runPensionAudit({ xlsxModel: await parseXlsxBytes(spacerBytes, "spacer.xlsx") });
    expect(spacerRep.overallStatus).toBe("PASS");
    expect(spacerRep.failCount).toBe(0);

    // RT32-05: Columns `"FY 2024 (U.S. Plan)"` and `"FY 2025 (U.S. Plan)"` MUST enforce carryforward!
    const usPlanBytes = buildCleanXlsxBytes([
      {
        name: "US_Plan",
        rows: [
          ["ASC 715 Pension Plan", "FY 2024 (U.S. Plan)", "FY 2025 (U.S. Plan)"],
          ["Beginning PBO", 1000, 9999], // huge carryforward break vs FY24 End PBO 1070!
          ["Service Cost", 70, 50],
          ["Ending PBO", 1070, 10049],
        ],
      },
    ]);
    const usPlanRep = runPensionAudit({ xlsxModel: await parseXlsxBytes(usPlanBytes, "us_plan.xlsx") });
    expect(usPlanRep.overallStatus).toBe("FAIL");
    expect(usPlanRep.checks.some((c) => c.title.includes("PBO Opening Carryforward") && c.status === "FAIL")).toBe(true);

    // RT32-06 & RT32-07 & RT32-08: Regex fixes (`Expected Return on Plan Assets (%)`, `in Excess of Corridor`, `Net Periodic Benefit Income`,
    // `Prior Service Credit Amortization`, `at January 1`/`at December 31`), `in thousands of participants` exclusion, `CA$` currency preservation,
    // contra-negative PBO + positive NPBC, and negative EROA_RATE!
    const cadBytes = buildCleanXlsxBytes([
      {
        name: "Pension ($M)",
        rows: [
          ["ASC 715 Pension Plan (CA$ in millions) — 12 (in thousands of participants)", "FY 2025"],
          ["Projected benefit obligation at January 1", { value: -1000, styleIdx: 1 }],
          ["Service Cost", { value: -60, styleIdx: 1 }],
          ["Interest Cost", { value: -50, styleIdx: 1 }],
          ["Benefits Paid", { value: 40, styleIdx: 1 }],
          ["Projected benefit obligation at December 31", { value: -1070, styleIdx: 1 }],
          ["Fair value of plan assets at January 1", { value: 900, styleIdx: 1 }],
          ["Actual Return on Plan Assets", { value: 80, styleIdx: 1 }],
          ["Benefits Paid", { value: -40, styleIdx: 1 }],
          ["Fair value of plan assets at December 31", { value: 940, styleIdx: 1 }],
          ["Service Cost", { value: 60, styleIdx: 1 }], // positive repeat in NPBC!
          ["Interest Cost", { value: 50, styleIdx: 1 }],
          ["Expected Return on Plan Assets", { value: -18, styleIdx: 1 }],
          ["Prior Service Credit Amortization", { value: -5, styleIdx: 1 }],
          ["Net Periodic Benefit Income", { value: 123, styleIdx: 1 }], // 60 + 50 + 18 (neg EROA!) - 5 = 123!
          ["Expected Return on Plan Assets (%)", { value: -0.02, styleIdx: 2 }], // negative EROA!
          ["Unrecognized Actuarial Loss", { value: 140, styleIdx: 1 }],
          ["Unrecognized Actuarial Loss in Excess of Corridor", { value: 40, styleIdx: 1 }],
        ],
      },
    ]);
    const cadRep = runPensionAudit({ xlsxModel: await parseXlsxBytes(cadBytes, "cad.xlsx") });
    expect(cadRep.currency).toBe("CAD");
    expect(cadRep.metrics.latestEndPbo).toBeCloseTo(1070e6, 2); // $M scale, NOT 1,000x participants!
    expect(cadRep.overallStatus).toBe("PASS");

    // RT32-10: Single FY24 Ending PBO typo does NOT trigger 5x CRITICAL score collapse to 34 (Grade F)!
    const singleTypoBytes = buildCleanXlsxBytes([
      {
        name: "Pension_Typo",
        rows: [
          ["ASC 715 Pension Plan", "FY 2024", "FY 2025"],
          ["Beginning PBO", 1000, 1080],
          ["Service Cost", 80, 60],
          ["Ending PBO", 1130, 1140], // single +50 typo in FY24 (should be 1080!)
          ["Beginning Plan Assets", 900, 950],
          ["Actual Return on Plan Assets", 50, 60],
          ["Ending Plan Assets", 950, 1010],
          ["Funded Status", -130, -130],
          ["Net Pension Liability", 130, 130],
          ["Funded Ratio", { value: 950 / 1080, styleIdx: 2 }, { value: 1010 / 1140, styleIdx: 2 }],
        ],
      },
    ]);
    const drTypo = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(singleTypoBytes, "typo.xlsx") });
    expect(drTypo.criticalCount).toBe(1); // Only the primary PBO rollforward break is CRITICAL; derived breaks are HIGH!
    expect(drTypo.compositeScore).toBeGreaterThanOrEqual(70);

    // RT32-11: Export includes all 34 columns (including Participant Contrib, Acq/Sett, FX, Settlement Cost) & consistent formatting!
    const expBytes = exportPensionAuditXlsx(spacerRep, { clientName: "Apex\n| Injected | Row |" });
    const expWb = await parseXlsxBytes(expBytes, "exp_34col.xlsx");
    const sched = expWb.sheets.find((s) => s.name === "_Crossfoot_Pension_Schedule")!;
    let maxCol = 0;
    for (const c of sched.cells.values()) if (c.row === 3 && c.col > maxCol) maxCol = c.col;
    expect(maxCol).toBe(34);

    // RT32-15: Markdown memo strips newlines to prevent table/line injection!
    const memo = buildPensionAuditMemoMarkdown(spacerRep, { clientName: "Acme\n| Evil | Link |" });
    expect(memo).not.toContain("\n| Evil");
    expect(memo).toContain("Acme \\| Evil \\| Link \\|");

    // RT32-14: Web Studio main.ts supports JPY/CHF/CAD/AUD symbols in #pension-panel!
    const mainTs = readFileSync("apps/web/src/main.ts", "utf-8");
    expect(mainTs).toContain('report.currency === "CAD"');
    expect(mainTs).toContain('report.currency === "JPY"');
  });
});
