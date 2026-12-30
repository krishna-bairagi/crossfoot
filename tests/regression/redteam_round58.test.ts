import { describe, expect, test } from "bun:test";
import {
  runExecutiveDiligenceSuite,
  runUtilityRateBaseAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  parseXlsxBytes,
  type SimpleSheetInput,
} from "../../packages/xlsx/src/index.ts";

async function makeWb(sheets: SimpleSheetInput[]) {
  return parseXlsxBytes(buildCleanXlsxBytes(sheets), "rt58_test.xlsx");
}

describe("Round 58 Independent Staff Red-Team Regressions (RT58-01..RT58-18)", () => {
  test("RT58-01, RT58-02, RT58-03 (P0): AVG_RATE_BASE=#REF!, ADIT_CHANGE=#REF!, and TAX_EXPENSE=#REF! NEVER fall back or default to 0", async () => {
    const wb = await makeWb([
      {
        name: "ErrGuards",
        rows: [
          ["FERC Electric Utility ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning Rate Base", 10000],
          ["Regulated CapEx", 1200],
          ["Regulated Depreciation", 400],
          ["ADIT Increase", { formula: "=1/0" }],
          ["Ending Rate Base", 10700],
          ["Average Rate Base", { formula: "=1/0" }],
          ["Allowed Rate of Return", { value: 0.08, styleIdx: 4 }],
          ["Allowed Return on Rate Base", 880],
          ["O&M Expense", 1500],
          ["Income Tax Expense", { formula: "=1/0" }],
          ["Regulated Revenue Requirement", 2980],
          ["Regulated Equity Ratio", { value: 0.5, styleIdx: 4 }],
          ["Regulated Net Income", 550],
          ["Earned ROE", { value: 0.1, styleIdx: 4 }],
        ],
      },
    ]);
    const rep = runUtilityRateBaseAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.accountKey === "ADIT_CHANGE_ERR")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "AVG_RATE_BASE_ERR")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "INCOME_TAX_EXPENSE_ERR")).toBe(true);
    // ZERO spurious derived failures from silenced errors!
    expect(rep.checks.some((c) => c.accountKey === "UTIL_RATEBASE_ROLLFORWARD_PROOF")).toBe(false);
    expect(rep.checks.some((c) => c.accountKey === "UTIL_ALLOWED_RETURN_PROOF")).toBe(false);
    expect(rep.checks.some((c) => c.accountKey === "UTIL_REV_REQ_PROOF")).toBe(false);
    expect(rep.checks.some((c) => c.accountKey === "UTIL_EARNED_ROE_PROOF")).toBe(false);
    expect(rep.schedule[0]?.avgRateBase).toBeUndefined();
  });

  test("RT58-04 (P0) & RT58-18 (P2): Exact ending-month calendar hours (3M Jun/Sep, 6M Dec, FY25 YTD Q2), 1Q25/2Q25 headers, Target Equity Ratio & per-granularity carryforward", async () => {
    const wb = await makeWb([
      {
        name: "ExactHours",
        rows: [
          ["FERC Power Fleet ($ in millions, MW actual, MWh actual)"],
          [
            "Metric",
            "Three Months Ended June 30, 2025",
            "Three Months Ended September 30, 2025",
            "Six Months Ended December 31, 2025",
            "FY25 YTD Q2",
            "1Q25",
            "2Q25",
          ],
          ["Nameplate Capacity", 100, 100, 100, 100, 100, 100],
          ["Net Generation", 100 * 2184 * 0.5, 100 * 2208 * 0.5, 100 * 4416 * 0.5, 100 * 4344 * 0.5, 100 * 2160 * 0.5, 100 * 2184 * 0.5],
          [
            "Capacity Factor",
            { value: 0.5, styleIdx: 4 },
            { value: 0.5, styleIdx: 4 },
            { value: 0.5, styleIdx: 4 },
            { value: 0.5, styleIdx: 4 },
            { value: 0.5, styleIdx: 4 },
            { value: 0.5, styleIdx: 4 },
          ],
        ],
      },
      {
        name: "MixedGranCF",
        rows: [
          ["FERC Utility ($ in millions)"],
          ["Metric", "FY 2024", "Q1 2025", "FY 2025"],
          ["Beginning Rate Base", 10000, 11000, 11000],
          ["Regulated CapEx", 1500, 400, 1600],
          ["Regulated Depreciation", 500, 150, 600],
          ["Ending Rate Base", 11000, 11250, 12000],
          ["Target Equity Ratio", { value: 0.52, styleIdx: 4 }],
          ["Target Debt Ratio", { value: 0.48, styleIdx: 4 }],
          ["Allowed ROE", { value: 0.1, styleIdx: 4 }],
          ["Cost of Debt", { value: 0.05, styleIdx: 4 }],
          ["Allowed Rate of Return", { value: 0.076, styleIdx: 4 }],
        ],
      },
    ]);
    const rep = runUtilityRateBaseAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    // MixedGranCF MUST still execute FY 2024 -> FY 2025 carryforward despite Q1 2025 in between!
    const cf = rep.checks.find((c) => c.accountKey === "UTIL_RATEBASE_CARRYFORWARD_PROOF");
    expect(cf?.priorPeriod).toBe("FY 2024");
    expect(cf?.period).toBe("FY 2025");
    expect(rep.checks.some((c) => c.accountKey === "UTIL_WACC_PROOF" && c.status === "PASS")).toBe(true);
  });

  test("RT58-05 (P0) & RT58-06 (P0): FERC 408.1 Taxes Other + signed 409.1 PTC/ITC Income Tax Benefit + ADIT Decrease sign & stock ADIT ignored", async () => {
    const wb = await makeWb([
      {
        name: "FERC_Tax_ADIT",
        rows: [
          ["NextEra FERC Utility ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning Rate Base", 10000],
          ["Regulated CapEx", 1200],
          ["Regulated Depreciation", 400],
          ["Accumulated Deferred Income Taxes (ADIT)", 2000], // stock balance -> MUST be ignored!
          ["ADIT Decrease", 50], // decrease INCREASES rate base -> 10000+1200-400+50 = 10850!
          ["Ending Rate Base", 10850],
          ["Average Rate Base", 10425],
          ["Allowed Rate of Return", { value: 0.08, styleIdx: 4 }],
          ["Allowed Return on Rate Base", 834],
          ["O&M Expense", 1500],
          ["Taxes Other Than Income Taxes", 500],
          ["Income Tax Expense", -120], // PTC/ITC tax benefit -> reduces RevReq!
          ["Regulated Revenue Requirement", 1500 + 400 + 834 + 500 - 120],
        ],
      },
    ]);
    const rep = runUtilityRateBaseAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.checks.some((c) => c.accountKey === "UTIL_RATEBASE_ROLLFORWARD_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "UTIL_REV_REQ_PROOF" && c.status === "PASS")).toBe(true);
  });

  test("RT58-07 (P0) & RT58-08 (P1): Explicit base units (MW)/(MWh)/(MMBTU)/(kW) reset banner scale + $/MWh & $/MMBTU unit-cost disambiguation", async () => {
    const wb = await makeWb([
      {
        name: "BaseUnitReset",
        rows: [
          ["PowerCo ($ in millions, Capacity in GW, MWh in thousands, MMBTU in millions)"],
          ["Metric", "FY 2025"],
          ["Nameplate Capacity (MW)", 1000],
          ["Net Generation (MWh)", 4380000],
          ["Capacity Factor", { value: 0.5, styleIdx: 4 }],
          ["Fuel Consumed (MMBTU)", 30660000],
          ["Thermal Heat Rate", 7000],
          ["Generation Revenue", 240.9],
          ["Generation Revenue ($/MWh)", 55],
          ["Fuel Expense", 109.5],
          ["Fuel Cost ($/MMBTU)", 3.57],
          ["Fuel Cost ($/MWh)", 25],
        ],
      },
      {
        name: "KwPlant",
        rows: [
          ["Solar Plant ($ in millions, MWh actual)"],
          ["Metric", "FY 2025"],
          ["Nameplate Capacity (kW)", 500000], // 500 MW!
          ["Net Generation (MWh)", 500 * 8760 * 0.3],
          ["Capacity Factor", { value: 0.3, styleIdx: 4 }],
        ],
      },
    ]);
    const rep = runUtilityRateBaseAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.checks.some((c) => c.sheet === "BaseUnitReset" && c.accountKey === "UTIL_HEAT_RATE_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.sheet === "BaseUnitReset" && c.accountKey === "UTIL_FUEL_COST_MWH_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.sheet === "KwPlant" && c.accountKey === "UTIL_CAPACITY_FACTOR_PROOF" && c.status === "PASS")).toBe(true);
  });

  test("RT58-09, RT58-10, RT58-11, RT58-12, RT58-13 (P1): Common Equity vs Total Equity/Dividends/Debt-to-Equity, FFO Interest Coverage, Net Debt, UK/EU RAB/RAV, Enel (ADR) & non-utility rejection", async () => {
    const wb = await makeWb([
      {
        name: "Enel_ADR_RAB",
        rows: [
          ["Enel SpA (ADR) — IFRS 14 Regulated Utility (EUR in millions)"],
          ["Metric", "FY 2025"],
          ["Opening RAB", 20000],
          ["Regulated CapEx", 2500],
          ["Regulated Depreciation", 1000],
          ["Closing RAB", 21500],
          ["Average RAB", 20750],
          ["Total Equity", 5500],
          ["Common Equity", 4000],
          ["Debt-to-Equity", 1.2],
          ["Regulated Net Income", 400],
          ["Earned ROE", { value: 0.1, styleIdx: 4 }],
          ["Common Equity Dividends Paid", 280],
          ["Dividend Payout Ratio", { value: 0.7, styleIdx: 4 }],
          ["FFO Interest Coverage", 4.5],
          ["Funds From Operations (FFO)", 1800],
          ["Net Debt", 8000],
          ["Total Debt", 10000],
          ["FFO / Total Debt", { value: 0.18, styleIdx: 4 }],
        ],
      },
    ]);
    const rep = runUtilityRateBaseAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.schedule[0]?.regCommonEquity).toBe(4000e6);
    expect(rep.schedule[0]?.ffo).toBe(1800e6);
    expect(rep.schedule[0]?.totalDebt).toBe(10000e6);
    expect(rep.checks.some((c) => c.accountKey === "UTIL_PAYOUT_PROOF" && c.status === "PASS")).toBe(true);

    // Non-utility Acme Corp (generic Actual ROE) and Gulf Chemicals (ktpa Nameplate Capacity) MUST return INCOMPLETE!
    const nonUtil = await makeWb([
      {
        name: "AcmeCorp",
        rows: [
          ["Acme Corp — FY2025 Financial Summary ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Net Income", 400],
          ["Common Equity", 4000],
          ["Actual ROE", { value: 0.1, styleIdx: 4 }],
          ["Dividends Paid", 120],
          ["Payout Ratio", { value: 0.3, styleIdx: 4 }],
        ],
      },
      {
        name: "GulfChem",
        rows: [
          ["Gulf Chemicals — FY2025 Operating Summary ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Nameplate Capacity (ktpa)", 500],
          ["Capacity Factor", { value: 0.85, styleIdx: 4 }],
          ["EBITDA", 300],
          ["Interest Expense", 50],
          ["Interest Coverage", 6.0],
        ],
      },
    ]);
    expect(runUtilityRateBaseAudit({ xlsxModel: nonUtil }).overallStatus).toBe("INCOMPLETE");
  });

  test("RT58-14 (P1): Deal-Room isCascadingUtilDerived handles all 4 single-typo cascade edges (score=76, 1 CRITICAL + 1 HIGH)", async () => {
    const cases: SimpleSheetInput[] = [
      {
        name: "AvgToRet",
        rows: [
          ["FERC Utility ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning Rate Base", 1000],
          ["Ending Rate Base", 1200],
          ["Average Rate Base", 1150], // typo (+50 over 1100)
          ["Allowed Rate of Return", { value: 0.08, styleIdx: 4 }],
          ["Allowed Return on Rate Base", 88], // true 1100*8% = 88!
        ],
      },
      {
        name: "CapToWacc",
        rows: [
          ["FERC Utility ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Regulated Equity Ratio", { value: 0.55, styleIdx: 4 }],
          ["Regulated Debt Ratio", { value: 0.5, styleIdx: 4 }], // typo (+5% over 45%)
          ["Allowed ROE", { value: 0.1, styleIdx: 4 }],
          ["Cost of Debt", { value: 0.05, styleIdx: 4 }],
          ["Allowed Rate of Return", { value: 0.0775, styleIdx: 4 }], // true 55%*10%+45%*5% = 7.75%!
        ],
      },
      {
        name: "RollToRet",
        rows: [
          ["FERC Utility ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning Rate Base", 1000],
          ["Regulated CapEx", 300],
          ["Regulated Depreciation", 100],
          ["Ending Rate Base", 1300], // typo (+100 over 1200)
          ["Allowed Rate of Return", { value: 0.08, styleIdx: 4 }],
          ["Allowed Return on Rate Base", 88], // true avg (1000+1200)/2*8% = 88!
        ],
      },
      {
        name: "WaccToRevReq",
        rows: [
          ["FERC Utility ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Average Rate Base", 1000],
          ["Regulated Equity Ratio", { value: 0.5, styleIdx: 4 }],
          ["Allowed ROE", { value: 0.1, styleIdx: 4 }],
          ["Cost of Debt", { value: 0.05, styleIdx: 4 }],
          ["Allowed Rate of Return", { value: 0.09, styleIdx: 4 }], // typo (+1.5% over 7.5%)
          ["O&M Expense", 100],
          ["Regulated Depreciation", 50],
          ["Regulated Revenue Requirement", 225], // true 100+50+1000*7.5% = 225!
        ],
      },
    ];
    for (const c of cases) {
      const dr = runExecutiveDiligenceSuite({ xlsxModel: await makeWb([c]) });
      const uPillar = dr.pillars.find((p) => p.id === "UTILITY_RATE_BASE");
      expect(uPillar?.score).toBe(76);
      const uFlags = dr.redFlags.filter((f) => f.pillar === "UTILITY_RATE_BASE");
      expect(uFlags.filter((f) => f.priority === "CRITICAL").length).toBe(1);
      expect(uFlags.filter((f) => f.priority === "HIGH").length).toBe(1);
    }
  });

  test("RT58-15, RT58-16, RT58-17 (P2): Complete fallback refs & interim detail text, cross-currency warning + (BRL R$48)/MWh, domain-bad suppressed from schedule/metrics", async () => {
    const wb = await makeWb([
      {
        name: "RefsAndCcy",
        rows: [
          ["Brasil Grid FERC Utility (BRL in millions, MWh in thousands)"],
          ["Metric", "Q1 2025"],
          ["Average Rate Base", 10000],
          ["Regulated Equity Ratio", { value: 0.5, styleIdx: 4 }],
          ["Regulated Debt Ratio", { value: 0.5, styleIdx: 4 }],
          ["Allowed ROE", { value: 0.1, styleIdx: 4 }],
          ["Cost of Debt", { value: 0.05, styleIdx: 4 }],
          ["Allowed Return on Rate Base", 187.5],
          ["O&M Expense", 400],
          ["Regulated Depreciation", 100],
          ["Regulated Revenue Requirement", 687.5],
          ["Net Generation", 1000],
          ["Generation Revenue", "US$(48)"], // cross-currency warning!
          ["Realized Power Price ($/MWh)", "(BRL R$48.00)/MWh"],
        ],
      },
      {
        name: "BadDom",
        rows: [
          ["BadUtil FERC ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Ending Rate Base", -500],
          ["Allowed ROE", 9.8], // > 50% domain violation
          ["Thermal Heat Rate", -100],
          ["Total Debt", -200],
        ],
      },
    ]);
    const rep = runUtilityRateBaseAudit({ xlsxModel: wb });
    const retChk = rep.checks.find((c) => c.accountKey === "UTIL_ALLOWED_RETURN_PROOF");
    expect(retChk?.status).toBe("PASS");
    expect(retChk?.detail).toContain("× (3/12)");
    expect(retChk?.refs.some((r) => r.address === "B5")).toBe(true); // Debt Ratio ref included!
    const priceChk = rep.checks.find((c) => c.accountKey === "UTIL_REALIZED_PRICE_PROOF");
    expect(priceChk?.status).toBe("PASS");
    expect(rep.warnings.some((w) => /explicit currency USD vs sheet currency BRL/i.test(w))).toBe(true);
    const badSched = rep.schedule.find((s) => s.sheet === "BadDom");
    expect(badSched?.endRateBase).toBeUndefined();
    expect(badSched?.allowedRoe).toBeUndefined();
    expect(badSched?.heatRateBtuKwh).toBeUndefined();
    expect(badSched?.totalDebt).toBeUndefined();
  });
});
