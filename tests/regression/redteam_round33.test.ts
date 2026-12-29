import { describe, expect, test } from "bun:test";
import {
  runExecutiveDiligenceSuite,
  runGoodwillAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot Round 33 Red-Team Regression Suite (RT33-01 .. RT33-18)", () => {
  test("RT33-03, RT33-14, RT33-17: Exact Jan-4 Sunday-start WEEKNUM_OOO, Strict WEEKNUM_ADD return_type & Exact Arity on G_DURATION / EFFECT_ADD / NOMINAL_ADD", () => {
    const ctx = {
      currentSheet: "S",
      getCellValue: () => ({ status: "OK" as const, value: null }),
    };

    // RT33-03: WEEKNUM_OOO(serial, 1) uses LibreOffice Calc's January-4th Sunday-start rule!
    expect(evaluateFormula("=WEEKNUM_OOO(DATE(2021,1,1), 1)", ctx).value).toBe(53);
    expect(evaluateFormula("=WEEKNUM_OOO(DATE(2021,1,3), 1)", ctx).value).toBe(1);
    expect(evaluateFormula("=WEEKNUM_OOO(DATE(2019,12,31), 1)", ctx).value).toBe(1);
    expect(evaluateFormula("=WEEKNUM_OOO(DATE(2026,1,4), 1)", ctx).value).toBe(1);
    expect(evaluateFormula("=WEEKNUM_OOO(DATE(2026,1,1), 1)", ctx).value).toBe(53);

    // RT33-14: WEEKNUM_ADD strictly allows only return_type 1 or 2!
    expect(evaluateFormula("=WEEKNUM_ADD(DATE(2025,1,1), 1)", ctx).value).toBe(1);
    expect(evaluateFormula("=WEEKNUM_ADD(DATE(2025,1,1), 2)", ctx).value).toBe(1);
    expect(evaluateFormula("=WEEKNUM_ADD(DATE(2025,1,1), 11)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=WEEKNUM_ADD(DATE(2025,1,1), 21)", ctx).errorCode).toBe("#NUM!");

    // RT33-17: Exact arity rejects extra args on G_DURATION, EFFECT_ADD & NOMINAL_ADD!
    expect(evaluateFormula("=G_DURATION(0.05, 1000, 2000, 99)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=EFFECT_ADD(0.08, 12, 99)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=NOMINAL_ADD(0.08, 12, 99)", ctx).errorCode).toBe("#VALUE!");
  });

  test("RT33-01, RT33-02, RT33-04..RT33-13, RT33-16, RT33-18: Hardened ASC 350 / IAS 36 Goodwill Engine & Deal-Room Non-Suppression", async () => {
    // RT33-01: Pre-impairment goodwill cap includes Acquisitions & Disposals (`500 + 200 - 50 = 650`)!
    const preImpBytes = buildCleanXlsxBytes([
      {
        name: "GW_PreImpCap",
        rows: [
          ["ASC 350-20 Goodwill Rollforward (USD in millions)", "FY 2025"],
          ["Beginning Goodwill", 500],
          ["Acquisitions", 200],
          ["Disposals", -50],
          ["Goodwill Impairment Loss", -650],
          ["Ending Goodwill", 0],
          ["Carrying Amount", 1000],
          ["Fair Value", 300],
        ],
      },
    ]);
    const preImpRep = runGoodwillAudit({ xlsxModel: await parseXlsxBytes(preImpBytes, "pre_imp.xlsx") });
    expect(preImpRep.overallStatus).toBe("PASS");

    // RT33-02: IAS 36 picks max(VIU, FVLCD) = 1150 even without an explicit Recoverable Amount row!
    const ias36Bytes = buildCleanXlsxBytes([
      {
        name: "GW_IAS36",
        rows: [
          ["IAS 36 CGU Test", "EMEA CGU"],
          ["Allocated Goodwill", 200],
          ["Carrying Amount", 1000],
          ["Value in Use", 900],
          ["Fair Value Less Costs of Disposal", 1150],
          ["Excess / (Deficit)", 150], // RT33-12 `Excess / (Deficit)` regex!
          ["Goodwill Impairment Loss", 0],
        ],
      },
    ]);
    const ias36Rep = runGoodwillAudit({ xlsxModel: await parseXlsxBytes(ias36Bytes, "ias36.xlsx") });
    expect(ias36Rep.overallStatus).toBe("PASS");
    expect(ias36Rep.metrics.latestHeadroomAmount).toBe(150);

    // RT33-04: Allocated Goodwill = 0 with FV < Carrying Amount does NOT trigger false Goodwill Impairment!
    const zeroGwBytes = buildCleanXlsxBytes([
      {
        name: "GW_ZeroAlloc",
        rows: [
          ["ASC 350-20 Test", "Unit A"],
          ["Allocated Goodwill", 0],
          ["Carrying Amount", 500],
          ["Fair Value", 400],
        ],
      },
    ]);
    const zeroGwRep = runGoodwillAudit({ xlsxModel: await parseXlsxBytes(zeroGwBytes, "zero_gw.xlsx") });
    expect(zeroGwRep.failCount).toBe(0);

    // RT33-05, RT33-06, RT33-07: Plural `Trademarks`, unrecorded ASC 350-30 intangible impairment, AND sectionHint reset on unrecognized subheader!
    const indefBytes = buildCleanXlsxBytes([
      {
        name: "GW_IndefIntang",
        rows: [
          ["ASC 350 Impairment", "FY 2025"],
          ["Indefinite-Lived Intangibles", ""],
          ["Indefinite-Lived Trademarks Carrying Amount", 100],
          ["Trade Names Fair Value", 70],
          ["", ""],
          ["Reporting Unit Summary", ""],
          ["Allocated Goodwill", 200],
          ["Carrying Amount", 1000],
          ["Fair Value", 1200],
        ],
      },
    ]);
    const indefRep = runGoodwillAudit({ xlsxModel: await parseXlsxBytes(indefBytes, "indef.xlsx") });
    expect(indefRep.checks.some((c) => c.title.includes("Unrecorded ASC 350-30 Indefinite-Lived Intangible Impairment") && c.status === "FAIL")).toBe(true);
    expect(indefRep.checks.some((c) => c.title.includes("Conflicting"))).toBe(false);

    // RT33-08: Granular error gating — `Accumulated Impairment = #REF!` does NOT suppress real Goodwill Rollforward break!
    const errGateBytes = buildCleanXlsxBytes([
      {
        name: "GW_ErrGate",
        rows: [
          ["ASC 350 Rollforward", "FY 2025"],
          ["Beginning Goodwill", 500],
          ["Acquisitions", 50],
          ["Ending Goodwill", 999], // real +449 rollforward break!
          ["Gross Goodwill", 1000],
          ["Accumulated Impairment", { formula: "=Missing!A1" }],
        ],
      },
    ]);
    const errGateRep = runGoodwillAudit({ xlsxModel: await parseXlsxBytes(errGateBytes, "err_gate.xlsx") });
    expect(errGateRep.checks.some((c) => c.title.includes("Goodwill Carrying Amount Rollforward") && c.status === "FAIL")).toBe(true);

    // RT33-09 & RT33-10 & RT33-18: Decimal WACC 0.095 + whole-% Terminal Growth 2.5 doesn't corrupt WACC; EV ties to PV(CF)+PV(TV); < -5% warning title!
    const dcfBridgeBytes = buildCleanXlsxBytes([
      {
        name: "GW_DcfBridge",
        rows: [
          ["ASC 350-20 Impairment Test", "Widgets", "Total Reporting Units"], // RT33-13 plain RU header + Total Reporting Units!
          ["Allocated Goodwill", 200, 200],
          ["Carrying Amount", 950, 950],
          ["PV of Projected Cash Flows", 600, 600],
          ["PV of Terminal Value", 700, 700],
          ["Enterprise Value", 1300, 1300],
          ["Fair Value", 1000, 1000], // Equity Fair Value after -300 Net Debt!
          ["WACC", 0.095, 0.095], // decimal
          ["Terminal Growth Rate", 2.5, -0.10], // whole-% 2.5 on Widgets, -10% contraction on Total
        ],
      },
    ]);
    const dcfRep = runGoodwillAudit({ xlsxModel: await parseXlsxBytes(dcfBridgeBytes, "dcf_bridge.xlsx") });
    expect(dcfRep.failCount).toBe(0);
    expect(dcfRep.checks.some((c) => c.title.includes("DCF Valuation") && c.status === "PASS")).toBe(true);
    expect(dcfRep.checks.some((c) => c.title.includes("Steep Perpetual Contraction"))).toBe(true);
    // RT33-13: Total Reporting Units does NOT emit Narrow Headroom warning (Widgets has 5.26% narrow headroom, Total skipped)!
    expect(dcfRep.checks.filter((c) => c.title.includes("Narrow Headroom")).length).toBe(1);
    expect(dcfRep.checks.find((c) => c.title.includes("Narrow Headroom"))!.period).toBe("Widgets");

    // RT33-11: Prohibited Goodwill Impairment Reversal explicitly triggers FAIL!
    const revBytes = buildCleanXlsxBytes([
      {
        name: "GW_Reversal",
        rows: [
          ["ASC 350-20 Rollforward", "FY 2025"],
          ["Beginning Goodwill", 500],
          ["Goodwill Impairment Reversal", 50],
          ["Ending Goodwill", 550],
        ],
      },
    ]);
    const revRep = runGoodwillAudit({ xlsxModel: await parseXlsxBytes(revBytes, "rev.xlsx") });
    expect(revRep.checks.some((c) => c.title.includes("Prohibited Goodwill Impairment Reversal") && c.status === "FAIL")).toBe(true);

    // RT33-16: Deal-Room does NOT downgrade independent Gross-to-Net break when Rollforward also fails!
    const indepFailBytes = buildCleanXlsxBytes([
      {
        name: "GW_IndepFails",
        rows: [
          ["ASC 350-20 Rollforward", "FY 2024", "FY 2025"],
          ["Beginning Goodwill", 100, 140], // FY25 Beg=140 matches NEITHER FY24 End=150 NOR expected=100!
          ["Ending Goodwill", 150, 140], // FY24 RF break (exp=100, act=150)
          ["Gross Goodwill", 200, 200],
          ["Accumulated Impairment", -20, -60], // FY24 Gross-Net exp=180 != 150 AND != 100 (independent break!)
        ],
      },
    ]);
    const drIndep = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(indepFailBytes, "indep.xlsx") });
    const gwCritFlags = drIndep.redFlags.filter((f) => f.pillar === "GOODWILL_ASC350" && f.priority === "CRITICAL");
    expect(gwCritFlags.length).toBe(3); // All 3 independent breaks stay CRITICAL!
  });
});
