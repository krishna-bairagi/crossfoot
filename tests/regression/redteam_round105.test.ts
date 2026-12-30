import { describe, expect, test } from "bun:test";
import {
  runBuildingSystemsAudit,
  runExecutiveDiligenceSuite,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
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
  fileName = "rt105_bldg.xlsx",
) {
  const bytes = buildCleanXlsxBytes(sheets);
  return parseXlsxBytes(bytes, fileName);
}

describe("Red-Team Round 105 Regressions (RT105-01 .. RT105-24)", () => {
  test("RT105-01 + RT105-06: Combined revenue rows do not misclassify into single segments & real-world labels map cleanly", async () => {
    const wb = await makeWb([
      {
        name: "Otis_Schedule",
        rows: [
          ["Otis Worldwide — Building Systems ($ in millions)"],
          ["Metric", "FY2025"],
          ["Service & Repair Revenue", 7500],
          ["Modernization Revenue", 1500],
          ["Equipment & Installation Revenue", 5500],
          ["Service & Modernization Revenue", 9000], // Combined subtotal — must NOT overwrite MOD_REV!
          ["Commercial HVAC & Controls Revenue", 6000], // Combined subtotal — must NOT overwrite NEW_EQUIP_REV!
          ["Total Equipment & Service Revenue", 14500], // Combined grand total -> TOTAL_REV!
          ["Service Operating Profit", 1875],
          ["Service Operating Profit Margin", "25.0%"],
          ["Beginning Maintenance Portfolio", 2300000],
          ["Net Conversions", 150000],
          ["Units Lost / Attrition", 50000],
          ["Ending Installed Base", 2400000],
          ["Orders Booked", 15225],
          ["Total Backlog", 8000],
        ],
      },
    ]);
    const rep = runBuildingSystemsAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    const fy = rep.schedule[0]!;
    expect(fy.serviceRevenue).toBe(7500e6);
    expect(fy.modernizationRevenue).toBe(1500e6);
    expect(fy.newEquipmentRevenue).toBe(5500e6);
    expect(fy.totalRevenue).toBe(14500e6);
    expect(fy.serviceMarginPct).toBeCloseTo(25.0, 2);
    expect(fy.begMaintUnits).toBe(2300000);
    expect(fy.unitsAdded).toBe(150000);
    expect(fy.unitsLost).toBe(50000);
    expect(fy.endMaintUnits).toBe(2400000);
    expect(fy.newOrders).toBe(15225e6);
    expect(fy.endBacklog).toBe(8000e6);
  });

  test("RT105-02: ARRAYFORMULA(LEGACY.COLOR(...)) rejects LAMBDA & wrong arity with scalar #VALUE!", () => {
    const ctx = makeCtx({ B1: 10, B2: 20, B3: 30 });
    const rLam = evaluateFormula("=ARRAYFORMULA(LEGACY.COLOR(B1:B3,LAMBDA(x,x),32))", ctx);
    expect(rLam.status).toBe("ERROR");
    expect(rLam.errorCode).toBe("#VALUE!");

    const rArity = evaluateFormula("=ARRAYFORMULA(LEGACY.COLOR(B1:B3,32))", ctx);
    expect(rArity.status).toBe("ERROR");
    expect(rArity.errorCode).toBe("#VALUE!");
    expect(rArity.matrix).toBeUndefined();
  });

  test("RT105-03 + RT105-09 + RT105-10: New Equipment Orders BtB/Backlog scope & explicit basis labels honored", async () => {
    const wb = await makeWb([
      {
        name: "Otis_EquipOrders",
        rows: [
          ["Otis Worldwide — New Equipment Orders ($ in millions)"],
          ["Metric", "FY2025"],
          ["Service & Maintenance Revenue", 7500],
          ["Modernization Revenue", 1500],
          ["New Equipment Revenue", 5500],
          ["Total Revenue", 14500],
          ["Service & Modernization Mix %", "62.07%"],
          ["New Equipment Orders", 5830], // 5830 / 5500 = 1.06x (healthy! NOT 5830 / 14500 = 0.40x!)
          ["Beginning Backlog", 4000],
          ["Ending Backlog", 4330], // 4000 + 5830 - 5500 = 4330
          ["Adj. EBITDA", 3000],
          ["Adj. Net Income", 1800],
          ["Free Cash Flow", 1650],
          ["FCF Conversion (% of Adj. EBITDA)", "55.0%"], // Explicit EBITDA basis = 1650/3000 = 55%, NOT NI basis 91.7%!
        ],
      },
    ]);
    const rep = runBuildingSystemsAudit({ xlsxModel: wb });
    expect(rep.failCount).toBe(0);
    expect(rep.checks.some((c) => c.kind === "BLDG_WATCH_BOOK_TO_BILL")).toBe(false);
    expect(rep.metrics.latestBookToBill).toBeCloseTo(5830 / 5500, 3);
    const blChk = rep.checks.find((c) => c.kind === "BLDG_BACKLOG_ROLLFORWARD_PROOF");
    expect(blChk?.status).toBe("PASS");
    const fcfChk = rep.checks.find((c) => c.kind === "BLDG_FCF_CONV_PROOF" && c.unit === "PCT");
    expect(fcfChk?.status).toBe("PASS");
    expect(fcfChk?.title).toContain("Adj. EBITDA");

    // Verify wrong explicit basis FAILS instead of silent nearest-match!
    const wbWrong = await makeWb([
      {
        name: "Otis_WrongBasis",
        rows: [
          ["Otis Worldwide — Basis Test ($ in millions)"],
          ["Metric", "FY2025"],
          ["Service & Maintenance Revenue", 7500],
          ["Modernization Revenue", 1500],
          ["New Equipment Revenue", 5500],
          ["Total Revenue", 14500],
          ["Service & Modernization Mix %", "51.72%"], // Reports Service-only (7500/14500) on a Service & Mod Mix % label!
          ["Adj. EBITDA", 3000],
          ["Adj. Net Income", 1800],
          ["Free Cash Flow", 1650],
          ["FCF Conversion (% of Adj. EBITDA)", "91.67%"], // Reports NI basis on an explicit EBITDA basis label!
        ],
      },
    ]);
    const repW = runBuildingSystemsAudit({ xlsxModel: wbWrong });
    expect(repW.checks.find((c) => c.kind === "BLDG_REV_MIX_PROOF" && c.unit === "PCT")?.status).toBe("FAIL");
    expect(repW.checks.find((c) => c.kind === "BLDG_FCF_CONV_PROOF" && c.unit === "PCT")?.status).toBe("FAIL");
  });

  test("RT105-04: Non-building-systems sheets are not hijacked, while real HVAC/JCI schedules mentioning Cold-Storage or OpenBlue ARR are kept", async () => {
    // 1. False hijacks MUST return INCOMPLETE
    for (const [title, rows] of [
      [
        "Home Depot (peer: Otis Worldwide) ($ in millions)",
        [
          ["Metric", "FY2025"],
          ["Total Revenue", 150000],
          ["Gross Profit", 50000],
          ["Operating Income", 21000],
        ],
      ],
      [
        "Cloud SaaS Inc — Building Automation Software ($ in millions)",
        [
          ["Metric", "FY2025"],
          ["Annual Recurring Revenue (ARR)", 500],
          ["Total Revenue", 480],
          ["Gross Profit", 384],
          ["Operating Income", 96],
        ],
      ],
      [
        "ASML Holding — Equipment & Service ($ in millions)",
        [
          ["Metric", "FY2025"],
          ["Equipment Revenue", 20000],
          ["Service Revenue", 6000],
          ["Total Revenue", 26000],
          ["Service Revenue Mix %", "23.1%"],
          ["Service Margin %", "45.0%"],
        ],
      ],
      [
        "Acme Industrial — Note: Benchmarked against Otis Worldwide ($ in millions)",
        [
          ["Metric", "FY2025"],
          ["Equipment Revenue", 800],
          ["Service Revenue", 200],
          ["Total Revenue", 1000],
          ["Service Revenue Mix %", "20.0%"],
          ["Service Margin %", "30.0%"],
        ],
      ],
    ] as const) {
      const wb = await makeWb([{ name: "Sheet1", rows: [[title], ...rows.map((r) => [...r])] }]);
      const rep = runBuildingSystemsAudit({ xlsxModel: wb });
      expect(rep.overallStatus).toBe("INCOMPLETE");
    }

    // 2. Real Carrier Cold-Storage HVAC & Johnson Controls OpenBlue ARR schedules MUST NOT be dropped!
    const wbJci = await makeWb([
      {
        name: "JCI_OpenBlue_ColdHVAC",
        rows: [
          ["Johnson Controls — Commercial HVAC & Cold-Storage Chiller Systems ($ in millions)"],
          ["Metric", "FY2025"],
          ["OpenBlue ARR Note: Digital Building Automation", ""],
          ["HVAC Service Revenue", 10000],
          ["Building Automation Revenue", 4000],
          ["Commercial HVAC Revenue", 11000],
          ["Total Revenue", 25000],
          ["Operating Income", 3500],
          ["Operating Margin %", "14.0%"],
        ],
      },
    ]);
    const repJci = runBuildingSystemsAudit({ xlsxModel: wbJci });
    expect(repJci.overallStatus).toBe("PASS");
    expect(repJci.metrics.latestTotalRevenue).toBe(25000e6);
  });

  test("RT105-05 + RT105-07 + RT105-16 + RT105-17: Currency/sign tokens, JPY/(in €m) tags, negative Net Unit Additions & small-point growth bridge", async () => {
    const wb = await makeWb([
      {
        name: "Daikin_JPY",
        rows: [
          ["Daikin Industries — Commercial HVAC (in ¥m)"],
          ["Metric", "FY2025"],
          ["HVAC Service Revenue", 1200000],
          ["Commercial HVAC Revenue", 3800000],
          ["Total Revenue", 5000000],
          ["Organic Growth", 0.2],
          ["M&A Impact", 0.05],
          ["FX Impact", -0.05],
          ["Reported Revenue Growth", 0.2], // All small percentage points (20 bps) — NOT 20%!
          ["FX Impact (in ¥m)", "-¥50,000"], // Monetary FX line must NOT overwrite FX_IMPACT_PCT!
          ["Beginning Maintenance Units", 500000],
          ["Net Unit Additions", "−10,000"], // Unicode minus on Net Unit Additions — allowed!
          ["Ending Maintenance Units", 490000],
          ["Backlog FX Adjustment", "-$100"], // Leading minus before currency symbol!
        ],
      },
    ]);
    const rep = runBuildingSystemsAudit({ xlsxModel: wb });
    const fy = rep.schedule[0]!;
    expect(fy.currency).toBe("JPY");
    expect(fy.organicGrowthPct).toBeCloseTo(0.2, 4);
    expect(fy.fxImpactPct).toBeCloseTo(-0.05, 4);
    expect(fy.reportedGrowthPct).toBeCloseTo(0.2, 4);
    expect(fy.unitsAdded).toBe(-10000);
    expect(fy.backlogFxAdj).toBe(-100e6);
    expect(rep.checks.some((c) => c.kind === "BLDG_DOMAIN_PROOF")).toBe(false);
    expect(rep.checks.find((c) => c.kind === "BLDG_PORTFOLIO_ROLLFORWARD_PROOF")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.kind === "BLDG_ORGANIC_BRIDGE_PROOF")?.status).toBe("PASS");
  });

  test("RT105-08: Quarterly vs Annualized Rev/Unit & YTD skip for Maintenance Unit Economics", async () => {
    const wb = await makeWb([
      {
        name: "Otis_Quarterly_YTD",
        rows: [
          ["Otis Worldwide — Quarterly & YTD ($ in millions)"],
          ["Metric", "Q1 2025", "YTD 2025"],
          ["Service & Maintenance Revenue", 1800, 5400],
          ["Ending Maintenance Units", 2400000, 2400000],
          ["Annual Revenue per Maintenance Unit", 3000, 3000], // Q1: 2.4M * 3000 / 4 = $1,800M; YTD: skipped!
        ],
      },
    ]);
    const rep = runBuildingSystemsAudit({ xlsxModel: wb });
    const ueChecks = rep.checks.filter((c) => c.kind === "BLDG_MAINT_UNIT_ECON_PROOF");
    expect(ueChecks.length).toBe(1);
    expect(ueChecks[0]!.period).toBe("Q1 2025");
    expect(ueChecks[0]!.status).toBe("PASS");

    // Period-native quarterly Rev/Unit (unannotated) uses divisor 1 (NOT / 4)!
    const wbQ = await makeWb([
      {
        name: "Otis_Q1_Native",
        rows: [
          ["Otis Worldwide — Q1 Native ($ in millions)"],
          ["Metric", "Q1 2025"],
          ["Service & Maintenance Revenue", 1800],
          ["Ending Maintenance Units", 2400000],
          ["Revenue per Maintenance Unit", 750], // 2.4M * 750 = $1,800M
        ],
      },
    ]);
    const repQ = runBuildingSystemsAudit({ xlsxModel: wbQ });
    expect(repQ.checks.find((c) => c.kind === "BLDG_MAINT_UNIT_ECON_PROOF")?.status).toBe("PASS");
  });

  test("RT105-11 + RT105-19: Deal-Room cascade deduplication (5 new cascades + materiality=0 floors)", async () => {
    // Single EBIT typo cascades through EBITDA Bridge, EBITDA Margin %, FCF Conv (EBITDA), and Net Leverage -> 1 distinct root failure (score = 75, NOT 0)!
    const wb = await makeWb([
      {
        name: "Otis_EbitTypo",
        rows: [
          ["Otis Worldwide — Cascade Test ($ in millions)"],
          ["Metric", "FY2025"],
          ["Service & Maintenance Revenue", 7500],
          ["Modernization Revenue", 1500],
          ["New Equipment Revenue", 5500],
          ["Total Revenue", 14500],
          ["Cost of Sales", 10000],
          ["Gross Profit", 4500],
          ["SG&A Expense", 2000],
          ["Operating Income", 2600], // Typo! True EBIT = 2500 (+100 typo)
          ["Operating Margin %", "17.24%"], // Based on true 2500/14500
          ["Depreciation & Amortization", 500],
          ["Adj. EBITDA", 3000], // Based on true 2500+500 = 3000
          ["Adj. EBITDA Margin %", "20.69%"],
          ["Free Cash Flow", 2400],
          ["FCF Conversion (% of Adj. EBITDA)", "80.0%"],
          ["Net Debt", 6000],
          ["Net Debt / Adj. EBITDA", 2.0],
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    const p86 = dr.pillars.find((p) => p.id === "BUILDING_SYSTEMS_HVAC")!;
    expect(p86.status).toBe("FAIL");
    expect(p86.score).toBe(75); // Exactly 1 distinct root failure (25 pts)!
  });

  test("RT105-12 + RT105-13 + RT105-20 + RT105-21 + RT105-22: Formula evaluator hardening for LEGACY.GROUPBY, LET, ISOMITTED shadowing & header errors", () => {
    const ctx = makeCtx({
      A1: { err: "#REF!" },
      B1: "Amt",
      A2: "Eng",
      B2: 100,
      A3: "Sales",
      B3: 200,
      A4: "Eng",
      B4: 300,
    });
    // RT105-12: LEGACY.GROUPBY strict opt-int validation (reject boolean, out-of-range total_depth=9, field_relationship=5)
    expect(evaluateFormula("=LEGACY.GROUPBY(A2:A4,B2:B4,SUM,TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=LEGACY.GROUPBY(A2:A4,B2:B4,SUM,0,9)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=LEGACY.GROUPBY(A2:A4,B2:B4,SUM,0,1,0,,5)", ctx).errorCode).toBe("#VALUE!");

    // RT105-13: LEGACY.PERCENTOF eta function in GROUPBY / LEGACY.GROUPBY
    const rPct = evaluateFormula("=LEGACY.GROUPBY(A2:A4,B2:B4,LEGACY.PERCENTOF,0,0)", ctx);
    expect(rPct.status).toBe("OK");
    expect(Number(rPct.matrix?.find((r) => r[0] === "Eng")?.[1])).toBeCloseTo(400 / 600, 10);

    // RT105-20: Non-legacy LET empty body -> #VALUE!, and earlier binding error surfaces before empty body
    expect(evaluateFormula("=LET(x,1,)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=LEGACY.LET(123,1,)", ctx).errorCode).toBe("#NAME?");
    expect(evaluateFormula("=LEGACY.GROUPBY(1/0,B2:B4,)", ctx).errorCode).toBe("#DIV/0!");

    // RT105-21: Nested LAMBDA parameter shadowing in collectIsOmittedParamNames
    const rShadow = evaluateFormula("=LAMBDA(x,LAMBDA(x,ISOMITTED(x))())(42)", ctx);
    expect(rShadow.status).toBe("OK");
    expect(rShadow.value).toBe(true);
    const rOuterReq = evaluateFormula("=LAMBDA(x,LAMBDA(x,ISOMITTED(x))()+x)()", ctx);
    expect(rOuterReq.status).toBe("ERROR");
    expect(rOuterReq.errorCode).toBe("#VALUE!");

    // RT105-22: Header cell errors in fieldHeaders=3 propagate (top-left error -> #REF!; value header error -> matrixErrors["0,1"])
    const rHdrErr = evaluateFormula("=GROUPBY(A1:A4,B1:B4,SUM,3,0)", ctx);
    expect(rHdrErr.status).toBe("ERROR");
    expect(rHdrErr.errorCode).toBe("#REF!");
    const ctxValHdrErr = makeCtx({
      A1: "Dept",
      B1: { err: "#DIV/0!" },
      A2: "Eng",
      B2: 100,
      A3: "Sales",
      B3: 200,
    });
    const rValHdrErr = evaluateFormula("=LEGACY.GROUPBY(A1:A3,B1:B3,SUM,3,0)", ctxValHdrErr);
    expect(rValHdrErr.status).toBe("OK");
    expect(rValHdrErr.matrixErrors?.["0,1"]).toBe("#DIV/0!");
  });

  test("RT105-18 + RT105-23 + RT105-24: PDF section scaling, Avg IC ROIC citation, COGS/OpEx mixed-sign guard & multi-sheet sparsity warning", async () => {
    // RT105-18: PDF fallback with unit-only table banner must NOT overwrite monetary scale!
    const mkCell = (rawText: string) => ({ rawText } as unknown as PdfExtractionResult["tables"][number]["rows"][number]["cells"][number]);
    const pdf = {
      fileName: "otis_2025_supplement.pdf",
      pageCount: 1,
      detectedLocale: "US" as const,
      tables: [
        {
          id: "t1",
          page: 1,
          bannerScale: 1n,
          title: "Otis Worldwide — Maintenance Portfolio (in thousands)",
          headers: ["Metric", "FY2025"],
          rows: [
            { rowIndex: 1, label: "Financial Summary ($ in millions)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [] },
            { rowIndex: 2, label: "Service & Maintenance Revenue", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell("7,500")] },
            { rowIndex: 3, label: "New Equipment Revenue", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell("5,500")] },
            { rowIndex: 4, label: "Total Revenue", isSubtotal: false, isTotal: true, underlineKind: "double", cells: [mkCell("13,000")] },
            { rowIndex: 5, label: "Maintenance Units (in thousands)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [] },
            { rowIndex: 6, label: "Ending Maintenance Units", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell("2,400")] },
          ],
        },
      ],
    } as unknown as PdfExtractionResult;
    const repPdf = runBuildingSystemsAudit({ pdfDoc: pdf });
    expect(repPdf.overallStatus).toBe("PASS");
    expect(repPdf.metrics.latestTotalRevenue).toBe(13000e6);
    expect(repPdf.metrics.latestEndMaintUnits).toBe(2400000);

    // RT105-23 + RT105-24: Avg IC ROIC detail + prev ref, COGS vs OpEx mixed sign, multi-sheet sparsity warning
    const wb = await makeWb([
      {
        name: "Full_2024_2025",
        rows: [
          ["Otis Worldwide ($ in millions)"],
          ["Metric", "FY2024", "FY2025"],
          ["Service & Maintenance Revenue", 7000, 7500],
          ["New Equipment Revenue", 5000, 5500],
          ["Total Revenue", 12000, 13000],
          ["Cost of Sales", -8000, -8500], // Negative COGS
          ["Gross Profit", 4000, 4500],
          ["SG&A Expense", 1500, 1600], // Positive SG&A -> mixed sign with COGS!
          ["Operating Income", 2500, 2900],
          ["NOPAT", 2000, 2320],
          ["Invested Capital", 8000, 10000], // Avg IC in FY2025 = 9000 -> 2320/9000 = 25.78%
          ["ROIC %", "25.00%", "25.78%"],
        ],
      },
      {
        name: "Sparse_Q1_2026",
        rows: [
          ["Otis Worldwide — Q1 Preview ($ in millions)"],
          ["Metric", "Q1 2026"],
          ["Service & Maintenance Revenue", 1900],
          ["New Equipment Revenue", 1400],
          ["Total Revenue", 3300],
        ],
      },
    ]);
    const rep = runBuildingSystemsAudit({ xlsxModel: wb });
    const roic25 = rep.checks.find((c) => c.kind === "BLDG_ROIC_PROOF" && c.period === "FY2025")!;
    expect(roic25.status).toBe("PASS");
    expect(roic25.detail).toContain("Average Invested Capital");
    expect(roic25.refs.length).toBeGreaterThanOrEqual(4); // Includes FY2024 Invested Capital ref!

    const mixedChk = rep.checks.find((c) => c.kind === "BLDG_OP_PROFIT_PROOF" && c.title.includes("Conflicting Sign Convention"));
    expect(mixedChk?.status).toBe("FAIL");
    expect(rep.warnings.some((w) => w.includes("Multi-sheet workbook") && w.includes("Sparse_Q1_2026"))).toBe(true);
  });
});
