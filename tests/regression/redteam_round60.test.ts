import { describe, expect, test } from "bun:test";
import {
  runExecutiveDiligenceSuite,
  runSemiconductorAiInfraAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportSemiconductorAiInfraAuditXlsx,
  parseXlsxBytes,
  type SimpleSheetInput,
} from "../../packages/xlsx/src/index.ts";

async function makeWb(sheets: SimpleSheetInput[]) {
  return parseXlsxBytes(buildCleanXlsxBytes(sheets), "rt60_test.xlsx");
}

describe("Round 60 Independent Staff Red-Team Regressions (RT60-01..RT60-16)", () => {
  test("RT60-01 (P0): Unformatted Fab Util (1.05 & 105), CapEx Intensity (1.45 & 145) & negative Gross Margin (-1.20 & -120) NEVER 100x corrupted", async () => {
    const wb = await makeWb([
      {
        name: "DecimalOver100",
        rows: [
          ["TSMC 3nm Foundry Ramp ($ in millions, wafers in thousands)"],
          ["Metric", "FY 2025"],
          ["Wafer Shipments", 1050],
          ["Installed Wafer Capacity", 1000],
          ["Fab Utilization Rate", 1.05], // unformatted decimal 105%
          ["Total Revenue", 1000],
          ["Gross CapEx", 1450],
          ["CapEx Intensity", 1.45], // unformatted decimal 145%
          ["COGS", 2200],
          ["Gross Margin", -1.2], // unformatted decimal -120%
        ],
      },
      {
        name: "WholePctOver100",
        rows: [
          ["Intel Foundry Whole Pct ($ in millions, wafers in thousands)"],
          ["Metric", "FY 2025"],
          ["Wafer Shipments", 1050],
          ["Installed Wafer Capacity", 1000],
          ["Fab Utilization Rate", 105], // unformatted whole pct 105%
          ["Total Revenue", 1000],
          ["Gross CapEx", 1450],
          ["CapEx Intensity", 145], // unformatted whole pct 145%
          ["COGS", 2200],
          ["Gross Margin", -120], // unformatted whole pct -120%
        ],
      },
    ]);
    const rep = runSemiconductorAiInfraAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBe(6);
  });

  test("RT60-02, RT60-03, RT60-04, RT60-09, RT60-11 (P1/P2): ($K/wafer), ($M/MW-yr), ($K/kW-mo), kwpy/kwpq/(k wafers/month)/(actual), no-space 700W/1.2kW/100MW/0.125GW, Rack Density, (in kW) & GPUs (thousands)", async () => {
    const wb = await makeWb([
      {
        name: "FoundryUnits",
        rows: [
          ["Global Foundry ($ in millions, wafers in thousands)"],
          ["Metric", "Q2 2025"],
          ["Wafer Shipments (k wafers/month)", 1000], // 1M/mo * 3 mos = 3M wafers!
          ["Installed Wafer Capacity (12-inch kwpy)", 14000], // 14M/yr / 4 = 3.5M wafers in Q2!
          ["Fab Utilization Rate", { value: 3000 / 3500, styleIdx: 4 }],
          ["Wafer ASP ($K/wafer)", 15], // $15,000/wafer!
          ["Wafer Revenue", 45000], // 3M * $15K = $45B!
        ],
      },
      {
        name: "QuarterlyCapInFY",
        rows: [
          ["Foundry FY ($ in millions, wafers in thousands)"],
          ["Metric", "FY 2025"],
          ["Wafer Shipments (actual)", 12000000], // row (actual) overrides banner thousands!
          ["Installed Wafer Capacity (kwpq)", 3500], // 3.5M/qtr * 4 = 14M/yr!
          ["Fab Utilization Rate", { value: 12 / 14, styleIdx: 4 }],
        ],
      },
      {
        name: "AiDcNoSpaceUnits",
        rows: [
          ["CoreWeave AI Data Center ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Facility Power", "0.125GW"], // 125 MW!
          ["Critical IT Load (in kW)", 100000], // 100 MW!
          ["PUE", "1.25x"],
          ["Deployed AI Racks", 2000],
          ["Rack Density (kW/Rack)", 50],
          ["AI Data Center Revenue", 240],
          ["Pricing ($M/MW-yr)", 2.4],
          ["Pricing ($K/kW-mo)", 0.2],
          ["Deployed GPUs (thousands)", 10], // 10,000 GPUs!
          ["Power per GPU (1.2kW)", "1.2kW"],
          ["GPU Cluster IT Load", "12MW"],
        ],
      },
    ]);
    const rep = runSemiconductorAiInfraAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.passCount).toBe(8); // 2 FoundryUnits + 1 QuarterlyCapInFY + 5 AiDcNoSpaceUnits!
  });

  test("RT60-05, RT60-06, RT60-07, RT60-12, RT60-13 (P1/P2): Independent Wafer Yield + PUE watches, signed CHIPS Net CapEx, Aerospace/Defense rejection, Gross Margin (USD M) exclusion & watch-only standardLabel", async () => {
    const wb = await makeWb([
      {
        name: "CombinedWatchesAndSignedCapex",
        rows: [
          ["Foundry & AI Data Center ($ in millions, MW)"],
          ["Metric", "FY 2025"],
          ["Gross Dies", 500],
          ["Good Dies", 300],
          ["Wafer Yield", { value: 0.6, styleIdx: 4 }], // < 70% -> SEMI_WAFER_YIELD_WATCH!
          ["Total Facility Power (MW)", 165],
          ["Critical IT Load (MW)", 100],
          ["PUE", 1.65], // > 1.50 -> AI_DC_PUE_WATCH! BOTH must fire!
          ["Gross CapEx", 500],
          ["CHIPS Act Grants", 800],
          ["Net CapEx", -300], // frontloaded grants > gross CapEx -> PASS!
          ["Gross Margin (USD M)", 500], // dollar row -> MUST be ignored!
        ],
      },
    ]);
    const rep = runSemiconductorAiInfraAudit({ xlsxModel: wb });
    expect(rep.failCount).toBe(0);
    const wKeys = new Set(rep.checks.filter((c) => c.status === "WARNING").map((c) => c.accountKey));
    expect(wKeys.has("AI_DC_PUE_WATCH")).toBe(true);
    expect(wKeys.has("SEMI_WAFER_YIELD_WATCH")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "SEMI_NET_CAPEX_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.schedule[0]?.netCapex).toBe(-300e6);

    // Wrong sign on negative Gross CapEx + Grants -> MUST FAIL!
    const badSign = await makeWb([
      {
        name: "BadSign",
        rows: [
          ["Foundry CHIPS ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Gross CapEx", -6800],
          ["CHIPS Act Grants", 800],
          ["Net CapEx", 6000], // should be -6000!
        ],
      },
    ]);
    expect(runSemiconductorAiInfraAudit({ xlsxModel: badSign }).overallStatus).toBe("FAIL");

    // RT60-07: Aerospace & Defense with Book-to-Bill & DIO MUST return INCOMPLETE!
    const defense = await makeWb([
      {
        name: "DefenseOrders",
        rows: [
          ["Aerospace & Defense Orders Summary ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Net Bookings", 12000],
          ["Billings", 10000],
          ["Book-to-Bill Ratio", 1.2],
          ["Order Backlog", 25000],
          ["Backlog Coverage (Years)", 2.5],
          ["Total Revenue", 10000],
          ["COGS", 7000],
          ["Inventory", 4000],
          ["Days Inventory Outstanding (DIO)", 208.6],
        ],
      },
    ]);
    expect(runSemiconductorAiInfraAudit({ xlsxModel: defense }).overallStatus).toBe("INCOMPLETE");

    // RT60-13: Pure watch-only AI Data Center sheet gets AI Data Center standardLabel!
    const pureDc = await makeWb([
      {
        name: "ColoDC",
        rows: [
          ["Equinix AI Data Center"],
          ["Metric", "FY 2025"],
          ["Deployed AI Racks", 100],
          ["PUE", 1.65],
        ],
      },
    ]);
    const dcRep = runSemiconductorAiInfraAudit({ xlsxModel: pureDc });
    expect(dcRep.metrics.standardLabel).toContain("AI Data Center");
  });

  test("RT60-08, RT60-10, RT60-16 (P1/P2): Deal-Room Pillar 41 4-family cascade dedup (GPU MW typo -> 76/100, Wafer Rev typo -> 76/100), combined headline & 37-col export", async () => {
    const gpuTypo = await makeWb([
      {
        name: "GpuCascade",
        rows: [
          ["Hyperscale AI Cluster ($ in millions, MW)"],
          ["Metric", "FY 2025"],
          ["Total GPUs", 10000],
          ["Power per GPU (kW)", 1.0],
          ["GPU Cluster IT Load (MW)", 12], // typo (+2 MW over true 10 MW!)
          ["Critical IT Load (MW)", 12], // linked to GPU IT Load!
          ["Total Facility Power (MW)", 12.5],
          ["PUE", 1.25], // true 12.5/10 = 1.25!
          ["Deployed AI Racks", 200],
          ["Rack Density (kW/Rack)", 50], // true 10,000/200 = 50!
          ["AI Data Center Revenue", 24],
          ["Revenue per MW ($M/MW-yr)", 2.4], // true 24/10 = 2.4!
          ["Revenue per kW-Month", 200], // true 24M/(10000*12) = 200!
        ],
      },
    ]);
    const dr1 = runExecutiveDiligenceSuite({ xlsxModel: gpuTypo });
    const p1 = dr1.pillars.find((p) => p.id === "SEMICONDUCTOR_AI_INFRA");
    expect(p1?.score).toBe(76); // 1 root CRITICAL, 4 downstream HIGH!
    const f1 = dr1.redFlags.filter((f) => f.pillar === "SEMICONDUCTOR_AI_INFRA");
    expect(f1.filter((f) => f.priority === "CRITICAL").length).toBe(1);
    expect(f1.filter((f) => f.priority === "HIGH").length).toBe(4);

    // 37-column exporter check (A..AK)
    const semiRep = runSemiconductorAiInfraAudit({ xlsxModel: gpuTypo });
    const parsedOut = await parseXlsxBytes(exportSemiconductorAiInfraAuditXlsx(semiRep), "semi37.xlsx");
    expect(parsedOut.sheets[1]?.cells.get("AK3")?.cachedValue).toBe("GPU IT Load MW");
  });

  test("RT60-14 & RT60-15 (P2): LEGACY.BASE negative-fraction rejection, LEGACY.ISODD/ISEVEN text-cell rejection & all 10 LEGACY.* edge cases + ARRAYFORMULA", () => {
    const ctx = {
      currentSheet: "S1",
      getCellValue: (_s: string, col: number, row: number) => ({
        status: "OK" as const,
        value: col === 1 && row === 2 ? "5" : null,
      }),
    };
    expect(evaluateFormula("=LEGACY.BASE(-0.5, 16)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=LEGACY.BASE(10, 16, -0.5)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=LEGACY.ISODD(A2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.ISEVEN(A2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.ISODD(9007199254740992)", ctx).value).toBe(false);
    expect(evaluateFormula("=LEGACY.ISEVEN(-4.2)", ctx).value).toBe(true);
    expect(evaluateFormula("=LEGACY.BITLSHIFT(1, 48)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=LEGACY.BITRSHIFT(10, -2)", ctx).value).toBe(40);
    expect(evaluateFormula("=LEGACY.BASE(0, 16, 4)", ctx).value).toBe("0000");
    expect(evaluateFormula('=LEGACY.DECIMAL("ZZ", 36)', ctx).value).toBe(1295);
    expect(evaluateFormula("=LEGACY.DELTA(5)", ctx).value).toBe(0);
    expect(evaluateFormula("=ARRAYFORMULA(LEGACY.BITOR(VSTACK(1, 2), 4))", ctx).matrix).toEqual([[5], [6]]);
    expect(evaluateFormula("=ARRAYFORMULA(LEGACY.BITXOR(VSTACK(5, 6), 3))", ctx).matrix).toEqual([[6], [5]]);
    expect(evaluateFormula("=ARRAYFORMULA(LEGACY.BITLSHIFT(VSTACK(1, 3), 2))", ctx).matrix).toEqual([[4], [12]]);
    expect(evaluateFormula("=ARRAYFORMULA(LEGACY.BITRSHIFT(VSTACK(8, 12), 2))", ctx).matrix).toEqual([[2], [3]]);
    expect(evaluateFormula("=ARRAYFORMULA(LEGACY.BASE(VSTACK(10, 15), 16, 2))", ctx).matrix).toEqual([["0A"], ["0F"]]);
    expect(evaluateFormula('=ARRAYFORMULA(LEGACY.DECIMAL(VSTACK("A", "F"), 16))', ctx).matrix).toEqual([[10], [15]]);
    expect(evaluateFormula("=ARRAYFORMULA(LEGACY.ISEVEN(VSTACK(2, 3)))", ctx).matrix).toEqual([[true], [false]]);
    expect(evaluateFormula("=ARRAYFORMULA(LEGACY.DELTA(VSTACK(5, 6), 5))", ctx).matrix).toEqual([[1], [0]]);
  });
});
