import { describe, expect, test } from "bun:test";
import {
  renderSpaceSatellitesAuditMarkdown,
  runExecutiveDiligenceSuite,
  runSpaceSatellitesAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportSpaceSatellitesAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
  type SimpleSheetInput,
} from "../../packages/xlsx/src/index.ts";

async function makeWb(sheets: SimpleSheetInput[], name = "rt107.xlsx") {
  return parseXlsxBytes(buildCleanXlsxBytes(sheets), name);
}

describe("Red-Team Round 107 Regressions (RT107-01 .. RT107-20) — Space/Satellites (#95), 95-Pillar Deal-Room & 1,300 Canonical Fns", () => {
  test("RT107-01 + RT107-02 + RT107-03: ARRAYFORMULA(NUMBERVALUE_ADD), boolean sep / numeric passthrough / empty grpSep & SUMSQ_ADD(LAMBDA)", () => {
    const ctx: EvalContext = {
      currentSheet: "S1",
      getCellValue: (_sh, c, r) => {
        const g: Record<string, string | number> = {
          "1,1": "4.850,75",
          "1,2": "1.200,50",
          "2,1": "100.5",
          "2,2": "200.25",
        };
        return { status: "OK", value: g[`${c},${r}`] ?? null };
      },
    };
    // RT107-01: Multi-arg & 1-arg ARRAYFORMULA broadcast on NUMBERVALUE_ADD
    const arrMulti = evaluateFormula('=ARRAYFORMULA(NUMBERVALUE_ADD(A1:A2,",","."))', ctx);
    expect(arrMulti.status).toBe("OK");
    expect(arrMulti.matrix).toEqual([[4850.75], [1200.5]]);
    expect(evaluateFormula('=SUM(ARRAYFORMULA(NUMBERVALUE_ADD(A1:A2,",",".")))', ctx).value).toBe(6051.25);
    const arrUnary = evaluateFormula("=ARRAYFORMULA(NUMBERVALUE_ADD(B1:B2))", ctx);
    expect(arrUnary.status).toBe("OK");
    expect(arrUnary.matrix).toEqual([[100.5], [200.25]]);

    // RT107-02: Boolean separators rejected, numeric passthrough intact, explicit "" disables grouping
    expect(evaluateFormula('=NUMBERVALUE_ADD("1234.5",TRUE,".")', ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula('=NUMBERVALUE_ADD("1234.5",".",TRUE)', ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula('=NUMBERVALUE_ADD("1234.5",LAMBDA(x,x),".")', ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula('=NUMBERVALUE_ADD(1234.5,",",".")', ctx).value).toBe(1234.5);
    expect(evaluateFormula('=NUMBERVALUE_ADD("1234,56",",","")', ctx).value).toBe(1234.56);

    // RT107-03: SUMSQ_ADD rejects LAMBDA with #VALUE! (not 0)
    expect(evaluateFormula("=SUMSQ_ADD(LAMBDA(x,x))", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=SUMSQ_ADD(3,LAMBDA(x,x))", ctx).errorCode).toBe("#VALUE!");
  });

  test("RT107-04 + RT107-06 + RT107-07 + RT107-08 + RT107-09: Annual ARPU ($/yr), Rocket Lab/Iridium additive rev splits, EU locale with floats, PDF count-table isolation & launch count scale", async () => {
    // RT107-04: Annual ARPU ($/yr) does NOT multiply by 12x
    const wbArpu = await makeWb([
      {
        name: "Iridium_AnnualArpu",
        rows: [
          ["Iridium Communications ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Satellite Service Revenue", 600],
          ["Total Revenue", 600],
          ["Active Billable Subscribers (thousands)", 2000],
          ["ARPU ($/yr)", 300],
        ],
      },
    ]);
    const repArpu = runSpaceSatellitesAudit({ xlsxModel: wbArpu });
    expect(repArpu.checks.find((c) => c.kind === "SPACE_SUBS_ARPU_PROOF")?.status).toBe("PASS");

    // RT107-06: Rocket Lab Launch Services + Space Systems AND Iridium Subscriber Equipment + Engineering & Support sum additively + Launch cadence uses Launch Services only!
    const wbRklb = await makeWb([
      {
        name: "RocketLab_10K",
        rows: [
          ["Rocket Lab USA — 10-K ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Launch Services Revenue", 120],
          ["Space Systems Revenue", 430],
          ["Geospatial & Earth Observation Revenue", 50],
          ["Total Revenue", 600],
          ["Total Launches", 15],
          ["Successful Launches", 15],
          ["Average Revenue per Launch ($ in millions)", 8.0],
        ],
      },
    ]);
    const repRklb = runSpaceSatellitesAudit({ xlsxModel: wbRklb });
    expect(repRklb.overallStatus).toBe("PASS");
    expect(repRklb.checks.find((c) => c.kind === "SPACE_REV_MIX_PROOF")?.status).toBe("PASS");
    expect(repRklb.checks.find((c) => c.kind === "SPACE_LAUNCH_CADENCE_PROOF" && c.unit === "MONEY")?.status).toBe("PASS");

    const wbIrdm = await makeWb([
      {
        name: "Iridium_10K",
        rows: [
          ["Iridium Communications — 10-K ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Satellite Service Revenue", 600],
          ["Subscriber Equipment Revenue", 100],
          ["Engineering & Support Revenue", 120],
          ["Total Revenue", 820],
        ],
      },
    ]);
    const repIrdm = runSpaceSatellitesAudit({ xlsxModel: wbIrdm });
    expect(repIrdm.overallStatus).toBe("PASS");
    expect(repIrdm.checks.find((c) => c.kind === "SPACE_REV_MIX_PROOF")?.status).toBe("PASS");

    // RT107-07: EU formatted string "1.200,50" alongside numeric Excel floats parses as 1200.50 (NOT 1.2005!)
    const wbEu = await makeWb([
      {
        name: "Eutelsat_EU",
        rows: [
          ["Eutelsat OneWeb (€ in millions)"],
          ["Metric", "FY 2025"],
          ["Satellite Service Revenue", "1.200,50"],
          ["Launch & Space Systems Revenue", 100.25],
          ["Geospatial & Earth Observation Revenue", 200.75],
          ["Total Revenue", 1501.5],
          ["Operating Income", 350.25],
          ["Depreciation & Amortization", 250.75],
          ["Adj. EBITDA", 601.0],
          ["Total Debt", 2000.5],
          ["Cash and Cash Equivalents", 500.5],
          ["Net Debt", 1500.0],
        ],
      },
    ]);
    const repEu = runSpaceSatellitesAudit({ xlsxModel: wbEu });
    expect(repEu.checks.find((c) => c.kind === "SPACE_REV_MIX_PROOF")?.status).toBe("PASS");
    expect(repEu.schedule[0]!.satServiceRevenue).toBeCloseTo(1200.5e6, -2);

    // RT107-08: PDF count-only table ("in thousands") does NOT corrupt Financial Summary moneyScale!
    const pdfMock = {
      fileName: "iridium_2025.pdf",
      pageCount: 2,
      detectedLocale: "US",
      tables: [
        {
          id: "t1",
          page: 1,
          title: "Iridium Subscribers (in thousands)",
          headers: ["Metric", "FY 2025"],
          rows: [
            { label: "Active Billable Subscribers", cells: [{ rawText: "2,160" }] },
            { label: "Monthly ARPU ($)", cells: [{ rawText: "25.00" }] },
          ],
        },
        {
          id: "t2",
          page: 2,
          title: "Iridium Communications — Financial Summary ($ in millions)",
          headers: ["Metric", "FY 2025"],
          rows: [
            { label: "Satellite Service Revenue", cells: [{ rawText: "648" }] },
            { label: "Total Revenue", cells: [{ rawText: "648" }] },
          ],
        },
      ],
    } as unknown as PdfExtractionResult;
    const repPdf = runSpaceSatellitesAudit({ pdfDoc: pdfMock });
    expect(repPdf.metrics.latestTotalRevenue).toBe(648e6);
    expect(repPdf.checks.find((c) => c.kind === "SPACE_SUBS_ARPU_PROOF")?.status).toBe("PASS");

    // RT107-09: Operational header "(in thousands)" does NOT scale Total Launches / Successful Launches by 1,000x!
    const wbLaunchCnt = await makeWb([
      {
        name: "RKLB_Ops",
        rows: [
          ["Rocket Lab USA ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Operational & Subscriber Metrics (in thousands)", ""],
          ["Active Billable Subscribers", 2000],
          ["Total Launches", 20],
          ["Successful Launches", 20],
          ["Launch Success Rate %", "100.0%"],
        ],
      },
    ]);
    const repLaunchCnt = runSpaceSatellitesAudit({ xlsxModel: wbLaunchCnt });
    expect(repLaunchCnt.metrics.latestActiveSubscribers).toBe(2_000_000);
    expect(repLaunchCnt.metrics.latestTotalLaunches).toBe(20);
  });

  test("RT107-05: Non-space false positives (General Dynamics, Equinix, Esri, Southwest Airlines, AT&T+Starlink partnership) rejected cleanly as INCOMPLETE", async () => {
    const nonSpaceCases: SimpleSheetInput[] = [
      {
        name: "GD_Defense",
        rows: [
          ["General Dynamics — Defense Systems ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Revenue", 45000],
          ["Funded Backlog", 70000],
          ["Unfunded Backlog", 20000],
          ["Ending Backlog", 90000],
          ["Capacity Utilization Rate", "88.0%"],
        ],
      },
      {
        name: "EQIX_DC",
        rows: [
          ["Equinix — Global Data Centers ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Data Subscriptions Revenue", 8500],
          ["Total Revenue", 8500],
          ["Capacity Utilization Rate", "81.0%"],
          ["Funded Backlog", 4000],
          ["Unfunded Backlog", 1000],
          ["Ending Backlog", 5000],
        ],
      },
      {
        name: "Esri_GIS",
        rows: [
          ["Esri — GIS Mapping Software ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Geospatial Revenue", 1800],
          ["Data Subscriptions Revenue", 400],
          ["Total Revenue", 2200],
          ["Gross Profit", 1760],
          ["Gross Margin %", "80.0%"],
        ],
      },
      {
        name: "LUV_Airline",
        rows: [
          ["Southwest Airlines — Passenger Carrier ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Revenue", 27000],
          ["Capacity Utilization Rate", "82.0%"],
          ["Funded Backlog", 1000],
          ["Unfunded Backlog", 500],
          ["Ending Backlog", 1500],
        ],
      },
      {
        name: "ATT_Partner",
        rows: [
          ["AT&T — Terrestrial Wireless (with Starlink Direct-to-Cell Partnership) ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Revenue", 122000],
          ["Active Subscribers (thousands)", 72000],
          ["Monthly ARPU ($)", 56.5],
          ["Adj. EBITDA", 44000],
          ["Adj. EBITDA Margin %", "36.1%"],
        ],
      },
    ];
    for (const sh of nonSpaceCases) {
      const wb = await makeWb([sh]);
      const rep = runSpaceSatellitesAudit({ xlsxModel: wb });
      expect(rep.overallStatus).toBe("INCOMPLETE");
    }
  });

  test("RT107-10 + RT107-16 + RT107-18 + RT107-19: Row hijack guards, aliases (COGS, standalone Amort, Annualized EBITDA, Satellites Added), negative CapEx Intensity & memo KPIs", async () => {
    // RT107-10 + RT107-16: Failed Launches, Total Funded & Unfunded Backlog, Beginning Funded Backlog, Satellite CapEx, Beginning/Churned Subs, COGS, standalone Amort, Annualized Lev, Satellites Added
    const wbAliased = await makeWb([
      {
        name: "Space_Aliases",
        rows: [
          ["Rocket Lab USA — Full Aliases ($ in millions)"],
          ["Metric", "Q1 2025"],
          ["Failed Launches", 2],
          ["Successful Launches", 18],
          ["Total Launches", 20],
          ["Launch Success Rate %", "90.0%"],
          ["Beginning Funded Backlog", 700],
          ["Funded Backlog", 900],
          ["Unfunded Backlog", 300],
          ["Total Funded and Unfunded Backlog", 1200],
          ["Beginning Subscribers (thousands)", 1800],
          ["Churned Subscribers (thousands)", 50],
          ["Ending Active Subscribers (thousands)", 2000],
          ["Monthly ARPU ($)", 25.0],
          ["Satellite Service Revenue", 150],
          ["Launch & Space Systems Revenue", 450],
          ["Total Revenue", 600],
          ["Total Orders & Space Systems Awards", 720],
          ["Book-to-Bill Ratio", 1.20],
          ["Beginning Active Satellites", 66],
          ["Satellites Added", 6],
          ["Deorbited Satellites", 2],
          ["Ending Active Satellites", 70],
          ["Cost of Satellite Services", 50],
          ["Cost of Launch Services", 250],
          ["Gross Profit", 300],
          ["Gross Margin %", "50.0%"],
          ["Operating Income", 100],
          ["Depreciation", 60],
          ["Amortization of Intangibles", 40],
          ["Adj. EBITDA", 200],
          ["Satellite CapEx", 60],
          ["Maintenance CapEx", 30],
          ["Total Capital Expenditures", 90],
          ["Operating Cash Flow", 180],
          ["Free Cash Flow", 90],
          ["Total Debt", 2600],
          ["Cash and Cash Equivalents", 200],
          ["Net Debt", 2400],
          ["Net Debt / Annualized Adj. EBITDA", 3.00],
        ],
      },
    ]);
    const repAliased = runSpaceSatellitesAudit({ xlsxModel: wbAliased });
    expect(repAliased.failCount).toBe(0);
    expect(repAliased.checks.find((c) => c.kind === "SPACE_BACKLOG_SPLIT_PROOF")?.status).toBe("PASS");
    expect(repAliased.checks.find((c) => c.kind === "SPACE_ORDERS_BTB_PROOF")?.status).toBe("PASS");
    expect(repAliased.checks.find((c) => c.kind === "SPACE_CONSTELLATION_ROLLFORWARD_PROOF")?.status).toBe("PASS");
    expect(repAliased.checks.find((c) => c.kind === "SPACE_GROSS_MARGIN_PROOF" && c.unit === "MONEY")?.status).toBe("PASS");
    expect(repAliased.checks.find((c) => c.kind === "SPACE_EBITDA_BRIDGE_PROOF" && c.unit === "MONEY")?.status).toBe("PASS");
    expect(repAliased.checks.find((c) => c.kind === "SPACE_FCF_CONV_PROOF" && c.unit === "MONEY")?.status).toBe("PASS");
    expect(repAliased.checks.find((c) => c.kind === "SPACE_LEVERAGE_PROOF")?.status).toBe("PASS");

    // RT107-18: Negative CapEx Intensity % triggers SPACE_DOMAIN_PROOF FAIL
    const wbNegCap = await makeWb([
      {
        name: "Iridium_NegCap",
        rows: [
          ["Iridium Communications ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Satellite Service Revenue", 600],
          ["Total Revenue", 600],
          ["CapEx Intensity %", "-10.0%"],
        ],
      },
    ]);
    const repNegCap = runSpaceSatellitesAudit({ xlsxModel: wbNegCap });
    expect(repNegCap.checks.some((c) => c.kind === "SPACE_DOMAIN_PROOF" && c.title.includes("Negative CapEx Intensity"))).toBe(true);

    // RT107-19: Markdown memo escapes backticks in sourceName & includes Gross Margin, R&D Intensity, and Free Cash Flow
    const md = renderSpaceSatellitesAuditMarkdown({ ...repAliased, sourceName: "iridium_`q1`.xlsx" });
    expect(md).toContain("`iridium_'q1'.xlsx`");
    expect(md).toContain("**Gross Margin:** 50.0%");
    expect(md).toContain("**R&D Intensity:**");
    expect(md).toContain("**Free Cash Flow:** $90.00M");
  });

  test("RT107-11 + RT107-12 + RT107-13 + RT107-14 + RT107-15 + RT107-17 + RT107-20: Deal-Room cascade dedup & multi-sheet exporter primaryLatestPeriod", async () => {
    // RT107-11: Single typo in FY2025 Operating Income -> score 75 (exactly 1 distinct root failure!)
    const wbOpInc = await makeWb([
      {
        name: "Iridium_OpIncTypo",
        rows: [
          ["Iridium Communications ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Satellite Service Revenue", 900],
          ["Total Revenue", 900],
          ["Operating Income", 338], // Typo (+50 vs 288)
          ["Operating Margin %", "32.0%"], // True 288/900
          ["Depreciation & Amortization", 207],
          ["Adj. EBITDA", 495], // True 288+207
          ["Adj. EBITDA Margin %", "55.0%"],
        ],
      },
    ]);
    const drOp = runExecutiveDiligenceSuite({ xlsxModel: wbOpInc });
    expect(drOp.pillars.find((p) => p.id === "SPACE_SATELLITES_GEOSPATIAL")?.score).toBe(75);

    // RT107-12: Single typo in FY2025 Beginning Satellites & Beginning Backlog -> each gives score 75!
    const wbBegSats = await makeWb([
      {
        name: "Iridium_BegSatTypo",
        rows: [
          ["Iridium Communications ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Beginning Active Satellites", 66, 75], // Typo (75 vs 70)
          ["Satellites Deployed", 6, 8],
          ["Satellites Deorbited", 2, 2],
          ["Ending Active Satellites", 70, 76],
        ],
      },
    ]);
    const drBegSats = runExecutiveDiligenceSuite({ xlsxModel: wbBegSats });
    expect(drBegSats.pillars.find((p) => p.id === "SPACE_SATELLITES_GEOSPATIAL")?.score).toBe(75);

    // RT107-13: Both prior SPLIT and ROLLFORWARD fail, carryforward matches ROLLFORWARD -> score 50 (2 distinct roots, NOT 3!)
    const wbDualBl = await makeWb([
      {
        name: "Space_DualBl",
        rows: [
          ["Rocket Lab USA ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Funded Backlog", 950, 900],
          ["Unfunded Backlog", 300, 300],
          ["Beginning Backlog", 1000, 1200],
          ["New Orders & Contract Awards", 700, 600],
          ["Backlog Revenue Recognized", 500, 600],
          ["Ending Backlog", 1300, 1200], // FY24 SPLIT exp=1250, RF exp=1200; FY25 Beg=1200 matches RF!
        ],
      },
    ]);
    const drDualBl = runExecutiveDiligenceSuite({ xlsxModel: wbDualBl });
    expect(drDualBl.pillars.find((p) => p.id === "SPACE_SATELLITES_GEOSPATIAL")?.score).toBe(50);

    // RT107-14: Omitted Backlog Revenue Recognized + single Total Revenue typo -> score 75!
    const wbRevBl = await makeWb([
      {
        name: "Iridium_RevBl",
        rows: [
          ["Iridium Communications ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Satellite Service Revenue", 648],
          ["Launch & Space Systems Revenue", 152],
          ["Geospatial & Earth Observation Revenue", 100],
          ["Total Revenue", 950], // Typo (+50 vs 900)
          ["Beginning Backlog", 1200],
          ["New Orders & Contract Awards", 1100],
          ["Ending Backlog", 1400], // True 1200 + 1100 - 900 = 1400
        ],
      },
    ]);
    const drRevBl = runExecutiveDiligenceSuite({ xlsxModel: wbRevBl });
    expect(drRevBl.pillars.find((p) => p.id === "SPACE_SATELLITES_GEOSPATIAL")?.score).toBe(75);

    // RT107-15: Rounded Book-to-Bill (1.22) with small Ending Backlog (300) + single New Orders typo -> score 75!
    const wbBtbSmall = await makeWb([
      {
        name: "Space_BtbSmall",
        rows: [
          ["Rocket Lab USA ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Launch & Space Systems Revenue", 900],
          ["Total Revenue", 900],
          ["Beginning Backlog", 100],
          ["New Orders & Contract Awards", 1250], // Typo (+150 vs 1100)
          ["Backlog Revenue Recognized", 900],
          ["Ending Backlog", 300], // True 100 + 1100 - 900 = 300
          ["Book-to-Bill Ratio", 1.22], // Rounded from 1100/900 = 1.2222
        ],
      },
    ]);
    const drBtb = runExecutiveDiligenceSuite({ xlsxModel: wbBtbSmall });
    expect(drBtb.pillars.find((p) => p.id === "SPACE_SATELLITES_GEOSPATIAL")?.score).toBe(75);

    // RT107-17: Multi-sheet sparse FY26_Flash does NOT override exporter Latest Period away from anchored FY24_25_Model!
    const wbMulti = await makeWb([
      {
        name: "FY24_25_Model",
        rows: [
          ["Eutelsat OneWeb (€ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Satellite Service Revenue", 1100, 1200],
          ["Launch & Space Systems Revenue", 100, 150],
          ["Total Revenue", 1200, 1350],
          ["Beginning Active Satellites", 600, 620],
          ["Satellites Deployed", 30, 40],
          ["Satellites Deorbited", 10, 10],
          ["Ending Active Satellites", 620, 650],
          ["Operating Income", 300, 350],
          ["Depreciation & Amortization", 300, 330],
          ["Adj. EBITDA", 600, 680],
          ["Total Debt", 2400, 2500],
          ["Cash and Cash Equivalents", 400, 450],
          ["Net Debt", 2000, 2050],
        ],
      },
      {
        name: "FY26_Flash",
        rows: [
          ["Rocket Lab USA — Flash ($ in millions)"],
          ["Metric", "FY 2026"],
          ["Launch & Space Systems Revenue", 700],
          ["Total Revenue", 700],
        ],
      },
    ]);
    const repMulti = runSpaceSatellitesAudit({ xlsxModel: wbMulti });
    expect(repMulti.metrics.primaryLatestPeriod).toBe("FY2025");
    const outXlsx = exportSpaceSatellitesAuditXlsx(repMulti);
    const parsedOut = await parseXlsxBytes(outXlsx, "space_multi.xlsx");
    const auditSheet = parsedOut.sheets[0]!;
    const latestPerCell = [...auditSheet.cells.values()].find((c) => c.row === 6 && c.col === 2);
    expect(latestPerCell?.cachedValue).toBe("FY2025");

    // RT107-20: Independent Net-Income FCF Conversion failure is NOT masked when EBITDA bridge fails!
    const wbNiGuard = await makeWb([
      {
        name: "Iridium_NiGuard",
        rows: [
          ["Iridium Communications ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Satellite Service Revenue", 1000],
          ["Total Revenue", 1000],
          ["Operating Income", 300],
          ["Depreciation & Amortization", 200],
          ["Adj. EBITDA", 400], // Bridge FAIL (exp 500)
          ["Free Cash Flow", 250],
          ["Adj. Net Income", 200],
          ["FCF Conversion % of Net Income", "50.0%"], // Independent FAIL (exp 125%; happens to equal 250/500 = 50%!)
        ],
      },
    ]);
    const drNi = runExecutiveDiligenceSuite({ xlsxModel: wbNiGuard });
    expect(drNi.pillars.find((p) => p.id === "SPACE_SATELLITES_GEOSPATIAL")?.score).toBe(50);
  });
});
