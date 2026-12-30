import { describe, expect, test } from "bun:test";
import {
  buildDealRoomMemoMarkdown,
  runExecutiveDiligenceSuite,
  runWaterUtilitiesAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportWaterUtilitiesAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
  type SimpleCellInput,
} from "../../packages/xlsx/src/index.ts";

function makeCtx(grid: Record<string, number | string | boolean | { err: string }> = {}): EvalContext {
  return {
    currentSheet: "Sheet1",
    getCellValue: (_sh, col, row) => {
      const colL = String.fromCharCode(64 + col);
      const key = `${colL}${row}`;
      const v = grid[key];
      if (v === undefined) return { status: "OK", value: null };
      if (typeof v === "object" && "err" in v) return { status: "ERROR", errorCode: v.err };
      return { status: "OK", value: v };
    },
  };
}

async function makeWb(
  sheets: Array<{ name: string; rows: Array<Array<SimpleCellInput | string | number | boolean | null>> }>,
  fileName = "rt106_water.xlsx",
) {
  return parseXlsxBytes(buildCleanXlsxBytes(sheets), fileName);
}

describe("Red-Team Round 106 Regressions (RT106-01 .. RT106-22)", () => {
  test("RT106-01 + RT106-02 + RT106-05 + RT106-11: CCF tariff/volume parity, inline volume/tariff units, incompatible family warning & in-actual gallons override", async () => {
    // RT106-01: CCF volume (2,000 CCF) × $5.00/CCF = $10,000
    const wbCcf = await makeWb([
      {
        name: "CalWater_CCF",
        rows: [
          ["California Water Service — CCF Billing ($)"],
          ["Metric", "FY2025"],
          ["Water Supply Revenue", 10000],
          ["Billed Water Volume (CCF)", 2000],
          ["Effective Water Tariff ($/CCF)", 5.0],
        ],
      },
    ]);
    const repCcf = runWaterUtilitiesAudit({ xlsxModel: wbCcf });
    expect(repCcf.overallStatus).toBe("PASS");
    expect(repCcf.checks.find((c) => c.kind === "WATER_VOLUME_TARIFF_PROOF")?.status).toBe("PASS");

    // RT106-02: Inline cell multipliers ("420,000 Mgal", "$5.00 / 1,000 gal")
    const wbInline = await makeWb([
      {
        name: "AWK_Inline",
        rows: [
          ["American Water Works — Inline Units ($ in millions)"],
          ["Metric", "FY2025"],
          ["Water Supply Revenue", 2100],
          ["Billed Water Volume", "420,000 Mgal"],
          ["Effective Water Tariff", "$5.00 / 1,000 gal"],
        ],
      },
    ]);
    const repInline = runWaterUtilitiesAudit({ xlsxModel: wbInline });
    expect(repInline.overallStatus).toBe("PASS");
    expect(repInline.schedule[0]!.billedVolume).toBe(4.2e11);
    expect(repInline.schedule[0]!.effectiveTariff).toBeCloseTo(0.005, 8);

    // RT106-05: Incompatible volume (million m3) × tariff ($/kGal) -> skipped with warning (NOT false PASS!)
    const wbMismatch = await makeWb([
      {
        name: "Mismatch_Fam",
        rows: [
          ["American Water Works — Unit Mismatch ($ in millions)"],
          ["Metric", "FY2025"],
          ["Water Supply Revenue", 2.0],
          ["Billed Water Volume (million m3)", 1.0],
          ["Effective Water Tariff ($/kGal)", 2000.0],
        ],
      },
    ]);
    const repMis = runWaterUtilitiesAudit({ xlsxModel: wbMismatch });
    expect(repMis.checks.some((c) => c.kind === "WATER_VOLUME_TARIFF_PROOF")).toBe(false);
    expect(repMis.warnings.some((w) => w.includes("Incompatible volume (M3) and tariff (GAL)"))).toBe(true);

    // RT106-11: "in actual gallons" under Million Gallons section header
    const wbActual = await makeWb([
      {
        name: "Actual_Gal",
        rows: [
          ["American Water Works ($ in actual dollars)"],
          ["Metric", "FY2025"],
          ["Volumes (Million Gallons)", ""],
          ["Billed Water Volume (in actual gallons)", 800000],
          ["Effective Water Tariff ($/kGal)", 5.0],
          ["Water Supply Revenue", 4000],
        ],
      },
    ]);
    const repAct = runWaterUtilitiesAudit({ xlsxModel: wbActual });
    expect(repAct.overallStatus).toBe("PASS");
    expect(repAct.schedule[0]!.billedVolume).toBe(800000);
  });

  test("RT106-03 + RT106-06 + RT106-17: Combined revenue rows, DTL/Retirements/CIAC deductions & real-world AWK/Ofwat labels", async () => {
    const wb = await makeWb([
      {
        name: "Thames_RCV",
        rows: [
          ["Thames Water — AMP8 RCV Biogas Power Generation MWh (£ in millions)"],
          ["Metric", "FY2025"],
          ["Water Supply Revenue", 1200],
          ["Waste Water Treatment Revenue", 800],
          ["Water & Wastewater Revenue", 2000], // Combined subtotal — must NOT overwrite WASTEWATER_REV!
          ["Total Water and Wastewater Operating Revenues", 2000],
          ["Total Water Sales Volume (Mgal)", 300000],
          ["Leakage (Ml/d)", 600],
          ["Beginning RCV", 18000],
          ["RCV Additions", 2000],
          ["RCV Run-off", 700],
          ["RCV Indexation", 500],
          ["Rate Base Deferred Tax (DTL)", 150], // Deducted even when entered positive!
          ["Rate Base Retirements", 50], // Deducted even when entered positive!
          ["Contributions in Aid of Construction (CIAC)", 100], // Deducted even when entered positive!
          ["Ending RCV", 19500], // 18000 + 2000 - 700 + 500 - 150 - 50 - 100 = 19500!
          ["Operations & Maintenance Expense", 700],
          ["Operations & Maintenance % of Revenue", "35.0%"],
          ["Funds From Operations (FFO)", 1200],
          ["Total Debt", 8000],
          ["Funds From Operations / Total Debt", "15.0%"],
        ],
      },
    ]);
    const rep = runWaterUtilitiesAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    const fy = rep.schedule[0]!;
    expect(fy.waterSupplyRevenue).toBe(1200e6);
    expect(fy.wastewaterRevenue).toBe(800e6);
    expect(fy.totalRevenue).toBe(2000e6);
    expect(fy.endRateBase).toBe(19500e6);
    expect(fy.omEfficiencyPct).toBeCloseTo(35.0, 2);
    expect(fy.ffoToDebtPct).toBeCloseTo(15.0, 2);
    expect(rep.checks.find((c) => c.kind === "WATER_RATE_BASE_ROLLFORWARD_PROOF")?.status).toBe("PASS");
  });

  test("RT106-04: Non-water sheets (Atmos Gas, Permian Produced Water, Ecolab, Eversource peer Aquarion) rejected cleanly", async () => {
    for (const [title, rows] of [
      [
        "Atmos Energy Corporation ($ in millions)",
        [
          ["Metric", "FY2025"],
          ["Beginning Rate Base", 14000],
          ["Ending Rate Base", 15500],
          ["Authorized ROE %", "9.8%"],
          ["O&M Expense", 800],
          ["Total Revenue", 4200],
        ],
      ],
      [
        "Permian Produced Water Treatment ($ in millions)",
        [
          ["Metric", "FY2025"],
          ["Total Revenue", 500],
          ["Cost of Sales", 300],
          ["Gross Profit", 200],
          ["Adj. EBITDA", 150],
          ["Total Debt", 400],
        ],
      ],
      [
        "Ecolab Industrial Water Treatment ($ in millions)",
        [
          ["Metric", "FY2025"],
          ["Total Revenue", 15000],
          ["Cost of Sales", 8500],
          ["Gross Profit", 6500],
          ["Adj. EBITDA", 3200],
          ["Total Debt", 7500],
        ],
      ],
      [
        "Eversource Energy Rate Base — Note: peer Aquarion Water Utility ($ in millions)",
        [
          ["Metric", "FY2025"],
          ["Beginning Rate Base", 24000],
          ["Ending Rate Base", 26000],
          ["Authorized ROE %", "9.5%"],
          ["Total Revenue", 11000],
        ],
      ],
    ] as const) {
      const wb = await makeWb([{ name: "Sheet1", rows: [[title], ...rows.map((r) => [...r])] }]);
      const rep = runWaterUtilitiesAudit({ xlsxModel: wb });
      expect(rep.overallStatus).toBe("INCOMPLETE");
    }
  });

  test("RT106-08 + RT106-09 + RT106-10 + RT106-12 + RT106-13 + RT106-18 + RT106-19: Domain, NRW % promotion, banner scale, explicit bases, net-cash watch & sub-penny rate formatting", async () => {
    // RT106-08: Billed Volume > System Input Volume -> WATER_DOMAIN_PROOF FAIL even without NRW rows!
    const wbOvr = await makeWb([
      {
        name: "AWK_OverBilled",
        rows: [
          ["American Water Works ($ in millions)"],
          ["Metric", "FY2025"],
          ["System Input Volume (million gallons)", 1000],
          ["Billed Water Volume (million gallons)", 1100],
          ["Effective Water Tariff ($/gal)", -0.0045], // RT106-19: sub-penny negative tariff formatted with 6 decimals!
        ],
      },
    ]);
    const repOvr = runWaterUtilitiesAudit({ xlsxModel: wbOvr });
    expect(repOvr.overallStatus).toBe("FAIL");
    expect(repOvr.checks.some((c) => c.kind === "WATER_DOMAIN_PROOF" && c.title.includes("Exceeding System Input"))).toBe(true);
    const negTariffChk = repOvr.checks.find((c) => c.kind === "WATER_DOMAIN_PROOF" && c.title.includes("Tariff"))!;
    expect(negTariffChk.detail).toContain("-$0.004500");

    // RT106-09 + RT106-10 + RT106-12 + RT106-13: Percent-formatted NRW promotion, Revenue & Volumes banner scale, explicit FCF & Ending Equity ROE basis
    const wbAdv = await makeWb([
      {
        name: "Severn_Banner",
        rows: [
          ["Severn Trent Revenue & Volumes (in thousands)"],
          ["Metric", "FY2024", "FY2025"],
          ["Water Supply Revenue", 1200, 1300],
          ["Wastewater Revenue", 800, 900],
          ["Total Revenue", 2000, 2200],
          ["System Input Volume (million m3)", 1000, 1000],
          ["Billed Water Volume (million m3)", 800, 820],
          ["Non-Revenue Water", { value: 0.2, styleIdx: 4 }, { value: 0.18, styleIdx: 4 }], // Percent-formatted -> NRW_PCT!
          ["Net Income", 100, 100],
          ["Common Equity", 1000, 1200],
          ["Earned ROE % (Ending Common Equity)", "10.00%", "9.09%"], // FY2025 reports avg-eq 9.09% on Ending Equity label -> MUST FAIL vs 8.33%!
          ["Free Cash Flow", 2, 2],
          ["FCF Conversion % of EBITDA", 2.0, 2.0], // Missing Adj. EBITDA -> must SKIP with warning (NOT compare against NI!)
        ],
      },
    ]);
    const repAdv = runWaterUtilitiesAudit({ xlsxModel: wbAdv });
    expect(repAdv.metrics.latestTotalRevenue).toBe(2200e3); // RT106-10: money scale preserved!
    expect(repAdv.checks.find((c) => c.kind === "WATER_NRW_LOSS_PROOF" && c.period === "FY2025")?.status).toBe("PASS"); // RT106-09!
    expect(repAdv.checks.find((c) => c.kind === "WATER_ALLOWED_ROE_PROOF" && c.period === "FY2025")?.status).toBe("FAIL"); // RT106-13!
    expect(repAdv.checks.some((c) => c.kind === "WATER_FCF_CONV_PROOF" && c.unit === "PCT")).toBe(false); // RT106-12!
    expect(repAdv.warnings.some((w) => w.includes("requires Adj. EBITDA"))).toBe(true);

    // RT106-18: Net-cash Water Tech OEM does NOT trigger regulated utility FFO/Debt < 12% watch!
    const wbTech = await makeWb([
      {
        name: "Badger_Meter",
        rows: [
          ["Badger Meter — Smart Metering ($ in millions)"],
          ["Metric", "FY2025"],
          ["Water Treatment & Smart Metering Revenue", 850],
          ["Total Revenue", 850],
          ["FFO", 50],
          ["Total Debt", 500],
          ["Cash and Cash Equivalents", 600],
          ["Net Debt", -100],
          ["FFO / Total Debt %", "10.0%"],
        ],
      },
    ]);
    const repTech = runWaterUtilitiesAudit({ xlsxModel: wbTech });
    expect(repTech.checks.some((c) => c.kind === "WATER_WATCH_FFO_DEBT")).toBe(false);
  });

  test("RT106-14 + RT106-21 + RT106-22: Deal-Room 4 missing cascades, dynamic 94-Pillar memo header, 51-col export & multi-sheet sparse anchoring", async () => {
    // RT106-14: Single Total CapEx typo -> CapEx Intensity %, FCF, 2-hop FCF Conv % & Rate Base Rollforward -> exactly 1 distinct root failure (score 75)!
    const wbCasc = await makeWb([
      {
        name: "AWK_CapexTypo",
        rows: [
          ["American Water Works ($ in millions)"],
          ["Metric", "FY2025"],
          ["Water Supply Revenue", 1000],
          ["Total Revenue", 1000],
          ["Growth CapEx", 40],
          ["Maintenance CapEx", 60],
          ["Total CapEx", 120], // Typo (+20 vs 40+60=100)!
          ["CapEx Intensity %", "10.0%"], // Based on true 100
          ["Operating Cash Flow", 250],
          ["Free Cash Flow", 150], // Based on true 250-100=150
          ["Net Income", 150],
          ["FCF Conversion %", "100.0%"],
          ["Beginning Rate Base", 1000],
          ["Depreciation & Amortization", 50],
          ["Ending Rate Base", 1050], // Based on true 1000+100-50=1050
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wbCasc });
    const p87 = dr.pillars.find((p) => p.id === "WATER_UTILITIES_TREATMENT")!;
    expect(p87.status).toBe("FAIL");
    expect(p87.score).toBe(75);
    const memo = buildDealRoomMemoMarkdown(dr);
    expect(memo).toContain(`## ${dr.pillars.length}-Pillar Diligence Scorecard`);

    // Verify exporter generates 51 columns in _Crossfoot_Water_Sched
    const outBytes = exportWaterUtilitiesAuditXlsx(dr.waterAudit!);
    const parsedOut = await parseXlsxBytes(outBytes, "out.xlsx");
    const schedSheet = parsedOut.sheets.find((s) => s.name === "_Crossfoot_Water_Sched")!;
    const maxCol = Math.max(...[...schedSheet.cells.values()].map((c) => c.col));
    expect(maxCol).toBe(51);

    // RT106-22: Multi-sheet sparse preview sheet does not wipe out core regulated utility subsector & KPIs
    const wbMulti = await makeWb([
      {
        name: "Full_Model",
        rows: [
          ["American Water Works ($ in millions)"],
          ["Metric", "FY2025"],
          ["Water Supply Revenue", 3400],
          ["Wastewater Revenue", 650],
          ["Total Revenue", 4050],
          ["Ending Rate Base", 26000],
          ["FFO", 2000],
          ["Total Debt", 13500],
          ["FFO / Total Debt %", "14.81%"],
          ["Net Income", 1066],
          ["Common Equity", 10700],
          ["Earned ROE %", "9.96%"],
        ],
      },
      {
        name: "Q1_Preview",
        rows: [
          ["Xylem Water Tech — Q1 Preview ($ in millions)"],
          ["Metric", "Q1 2026"],
          ["Water Supply Revenue", 400],
          ["Water Treatment & Smart Metering Revenue", 1600],
          ["Total Revenue", 2000],
        ],
      },
    ]);
    const repMulti = runWaterUtilitiesAudit({ xlsxModel: wbMulti });
    expect(repMulti.metrics.subsector).toBe("REGULATED_WATER_UTILITIES");
    expect(repMulti.metrics.latestEndRateBase).toBe(26000e6);
    expect(repMulti.warnings.some((w) => w.includes("anchoring primary subsector"))).toBe(true);
  });

  test("RT106-07 + RT106-15 + RT106-16: Katakana voiced/semi-voiced HALFWIDTH round-trip, PIVOTBY header error propagation & HALFWIDTH/FULLWIDTH matrix/boolean/range guards", () => {
    const ctx = makeCtx({
      A1: { err: "#DIV/0!" },
      B1: "Reg",
      C1: "Amt",
      A2: "Eng",
      B2: "US",
      C2: 100,
      A3: "Ops",
      B3: "EU",
      C3: 200,
    });
    // RT106-07: Full voiced/semi-voiced Katakana round-trip
    expect(evaluateFormula('=FULLWIDTH("ｶﾞｷﾞｸﾞｹﾞｺﾞ ﾊﾟﾋﾟﾌﾟﾍﾟﾎﾟ ｳﾞ 123")', ctx).value).toBe("ガギグゲゴ　パピプペポ　ヴ　１２３");
    expect(evaluateFormula('=HALFWIDTH("ガギグゲゴ　パピプペポ　ヴ　１２３")', ctx).value).toBe("ｶﾞｷﾞｸﾞｹﾞｺﾞ ﾊﾟﾋﾟﾌﾟﾍﾟﾎﾟ ｳﾞ 123");

    // RT106-15: PIVOTBY / LEGACY.PIVOTBY propagates fieldHeaders=3 header cell errors!
    const pivErr = evaluateFormula("=LEGACY.PIVOTBY(A1:A3,B1:B3,C1:C3,SUM,3,0,0,0)", ctx);
    expect(pivErr.status).toBe("ERROR");
    expect(pivErr.errorCode).toBe("#DIV/0!");

    // RT106-16: HALFWIDTH / FULLWIDTH reject matrix, boolean & range args like LEGACY.ASC/LEGACY.JIS
    expect(evaluateFormula("=HALFWIDTH(TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=FULLWIDTH(FALSE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=HALFWIDTH(A2:A3)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=FULLWIDTH(TRANSPOSE(A2:A3))", ctx).errorCode).toBe("#VALUE!");
  });
});
