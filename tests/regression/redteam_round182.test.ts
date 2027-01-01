import { describe, expect, test } from "bun:test";
import {
  detectRowScaleOverride,
  parseFinancialNumber,
  runAviationEngineAbsAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Round 182 Red-Team Regression Suite (Crossfoot v19.5.0 — Aviation Engine ABS #70 & 2,050 Canonical Fns)", () => {
  test("RT182-01: Monetary 'Pool Assets' / 'Total Pool Assets' retain banner scale while count-qualified 'Pool Asset Count' returns 1n", () => {
    expect(detectRowScaleOverride("Pool Assets")).toBeUndefined();
    expect(detectRowScaleOverride("Total Pool Assets")).toBeUndefined();
    expect(detectRowScaleOverride("Pool Asset Count")).toBe(1n);
    expect(detectRowScaleOverride("Engine Count")).toBe(1n);
    expect(detectRowScaleOverride("Pool Engines")).toBe(1n);
  });

  test("RT182-02 & RT182-03: COM.MICROSOFT.{SUM,AVERAGE,MIN,MAX,MEDIAN,STDEV,VAR} coerce direct booleans (ignoring range booleans) & COUNT/COUNTA handle OFFSET/INDIRECT error ranges", async () => {
    const wbBytes = buildCleanXlsxBytes([
      {
        name: "M",
        rows: [
          [10, 20],
          [30, { formula: "=1/0" }],
          [true, "txt"],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(wbBytes, "rt182_formula.xlsx");
    const colToA1 = (col: number) => String.fromCharCode(64 + col);
    const ctx = {
      currentSheet: "M",
      getCellValue: (s: string, col: number, row: number) => {
        const sh = wb.sheets.find((x) => x.name.toLowerCase() === s.toLowerCase());
        const c = sh?.cells.get(`${colToA1(col)}${row}`);
        if (!c) return { status: "OK" as const, value: null };
        if (c.staleCheckStatus === "EVAL_ERROR" || c.rawType === "error") {
          return { status: "ERROR" as const, errorCode: typeof c.cachedValue === "string" && c.cachedValue.startsWith("#") ? c.cachedValue : "#DIV/0!" };
        }
        return { status: "OK" as const, value: c.evaluatedValue ?? c.cachedValue ?? null };
      },
    };

    // RT182-02: Direct boolean scalars coerced to 1/0 while range booleans stay ignored!
    expect(evaluateFormula("=COM.MICROSOFT.SUM(1,TRUE,FALSE)", ctx)).toEqual({ status: "OK", value: 2 });
    expect(evaluateFormula("=COM.MICROSOFT.AVERAGE(TRUE,3)", ctx)).toEqual({ status: "OK", value: 2 });
    expect(evaluateFormula("=COM.MICROSOFT.MIN(TRUE,5)", ctx)).toEqual({ status: "OK", value: 1 });
    expect(evaluateFormula("=COM.MICROSOFT.MAX(FALSE,-2)", ctx)).toEqual({ status: "OK", value: 0 });
    expect(evaluateFormula("=COM.MICROSOFT.MEDIAN(TRUE,2)", ctx)).toEqual({ status: "OK", value: 1.5 });
    expect(Number(evaluateFormula("=COM.MICROSOFT.STDEV(TRUE,2)", ctx).value)).toBeCloseTo(Math.SQRT1_2, 10);
    expect(evaluateFormula("=COM.MICROSOFT.VAR(TRUE,2)", ctx)).toEqual({ status: "OK", value: 0.5 });
    // Range boolean at M!A3 is STILL ignored!
    expect(evaluateFormula("=COM.MICROSOFT.SUM(M!A1:A3)", ctx)).toEqual({ status: "OK", value: 40 });

    // RT182-03: OFFSET & INDIRECT multi-cell ranges containing error cells must count all non-error numbers (COUNT=3) and all cells incl errors (COUNTA=4)!
    expect(evaluateFormula("=COM.MICROSOFT.COUNT(M!A1:B2)", ctx)).toEqual({ status: "OK", value: 3 });
    expect(evaluateFormula("=COM.MICROSOFT.COUNT(OFFSET(M!A1,0,0,2,2))", ctx)).toEqual({ status: "OK", value: 3 });
    expect(evaluateFormula('=COM.MICROSOFT.COUNT(INDIRECT("M!A1:B2"))', ctx)).toEqual({ status: "OK", value: 3 });
    expect(evaluateFormula("=COM.MICROSOFT.COUNTA(M!A1:B2)", ctx)).toEqual({ status: "OK", value: 4 });
    expect(evaluateFormula("=COM.MICROSOFT.COUNTA(OFFSET(M!A1,0,0,2,2))", ctx)).toEqual({ status: "OK", value: 4 });
    expect(evaluateFormula('=COM.MICROSOFT.COUNTA(INDIRECT("M!A1:B2"))', ctx)).toEqual({ status: "OK", value: 4 });
  });

  test("RT182-04, RT182-05, RT182-11 & RT182-14: Distressed 0.045% LRF stays FAIL, Annualized LRF divides by 12, ($K/yr) row scale works, inline '96 months' parses & IEEE-754 boundaries PASS", async () => {
    // RT182-04: Distressed 0.045% LRF on whole-% sheet must NOT upscale to 4.50%!
    const distressedLrfBytes = buildCleanXlsxBytes([
      {
        name: "Engine_ABS",
        rows: [
          ["Jet Engine Lease ABS ($M)", "FY2027"],
          ["Maintenance-Adjusted CMV ($M)", 500],
          ["Physical Pool Utilization (%)", 92.0],
          ["Green-Time / LLP Life Remaining (%)", 60.0],
          ["Monthly Lease Rate Factor (LRF %)", 0.045],
        ],
      },
    ]);
    const r04 = runAviationEngineAbsAudit(await parseXlsxBytes(distressedLrfBytes, "lrf_distress.xlsx"));
    expect(r04.metrics.monthlyLrfPct).toBeCloseTo(0.045, 4);
    expect(r04.checks.find((c) => c.id === "ENG-02")?.status).toBe("FAIL");

    // RT182-05: Annualized LRF 5.4% = 0.45%/mo -> FAIL!
    const annualLrfBytes = buildCleanXlsxBytes([
      {
        name: "Engine_ABS",
        rows: [
          ["Jet Engine Lease ABS ($M)", "FY2027"],
          ["Maintenance-Adjusted CMV ($M)", 500],
          ["Annualized Lease Rate Factor (%)", 5.4],
        ],
      },
    ]);
    const r05 = runAviationEngineAbsAudit(await parseXlsxBytes(annualLrfBytes, "annual_lrf.xlsx"));
    expect(r05.metrics.monthlyLrfPct).toBeCloseTo(0.45, 4);
    expect(r05.checks.find((c) => c.id === "ENG-02")?.status).toBe("FAIL");

    // RT182-11 + RT182-14: ($K/yr) row scale, inline "96 months", exact 0.03 DSCR / 0.35 LTV tolerance boundaries, negative LRF/assetCount!
    const edgeBytes = buildCleanXlsxBytes([
      {
        name: "Engine_ABS",
        rows: [
          ["CFM56 Engine Lease Pool ABS ($ in millions)", "FY2027"],
          ["Maintenance-Adjusted CMV ($M)", 100.0],
          ["Basic Annual Lease Rent ($K/yr)", 10800], // $10.8M -> monthly $0.9M -> 0.90% LRF!
          ["Monthly Lease Rate Factor (LRF %)", 0.90],
          ["Weighted-Average Engine Age", "96 months"], // 8.0 yrs!
          ["Net Pool Cash Flow ($M)", 10.0],
          ["Annual ABS Debt Service ($M)", 10.0],
          ["ABS DSCR (x)", 1.03], // |1.00 - 1.03| = 0.030000000000000027 -> PASS with epsilon!
          ["Total ABS Notes Balance ($M)", 60.0],
          ["ABS LTV (%)", 60.35], // |60.0 - 60.35| = 0.3500000000000014 -> PASS with epsilon!
        ],
      },
    ]);
    const rEdge = runAviationEngineAbsAudit(await parseXlsxBytes(edgeBytes, "edge.xlsx"));
    expect(rEdge.metrics.basicLeaseRent).toBeCloseTo(10_800_000, 0);
    expect(rEdge.metrics.weightedAvgAgeYears).toBeCloseTo(8.0, 2);
    expect(rEdge.checks.find((c) => c.id === "ENG-02C")?.status).toBe("PASS");
    expect(rEdge.checks.find((c) => c.id === "ENG-05A")?.status).toBe("PASS");
    expect(rEdge.checks.find((c) => c.id === "ENG-06A")?.status).toBe("PASS");

    // Negative LRF & negative lessee engine count caught by ENG-NEG!
    const negBytes = buildCleanXlsxBytes([
      {
        name: "Engine_ABS",
        rows: [
          ["Jet Engine ABS ($M)", "FY2027"],
          ["Maintenance-Adjusted CMV ($M)", 200],
          ["Monthly Lease Rate Factor (LRF %)", -0.2],
          ["Airline Lessee", "Engines", "Appraised CMV ($M)"],
          ["Delta Air Lines", -3, 100],
        ],
      },
    ]);
    const rNeg = runAviationEngineAbsAudit(await parseXlsxBytes(negBytes, "neg.xlsx"));
    const negCheck = rNeg.checks.find((c) => c.id === "ENG-NEG");
    expect(negCheck?.status).toBe("FAIL");
    expect(negCheck?.actualValue).toBe(2);
  });

  test("RT182-06, RT182-08, RT182-12 & RT182-13: Lessee Monthly Rent × 12, IATA Carrier-Group Consolidation (LH/LX/OS), Rent-Only Bare '1' Disambiguation & Railcar False-Positive Guard", async () => {
    // RT182-06: Monthly Rent column multiplied by 12!
    const monthlyLesseeBytes = buildCleanXlsxBytes([
      {
        name: "Engine_ABS",
        rows: [
          ["Jet Engine ABS ($M)", "FY2027"],
          ["Maintenance-Adjusted CMV ($M)", 1000],
          ["Basic Annual Lease Rent ($M)", 120],
          ["Airline Lessee", "Monthly Rent ($M)"],
          ["Delta Air Lines", 10.0], // $120M/yr = 100% of pool -> ENG-07B FAIL!
        ],
      },
    ]);
    const r06 = runAviationEngineAbsAudit(await parseXlsxBytes(monthlyLesseeBytes, "monthly_lessee.xlsx"));
    expect(r06.metrics.scheduleSumRent).toBeCloseTo(120_000_000, 0);
    expect(r06.metrics.maxLesseeSharePct).toBeCloseTo(100, 1);
    expect(r06.checks.find((c) => c.id === "ENG-07B")?.status).toBe("FAIL");

    // RT182-08: IATA subsidiary codes LH / LX / OS consolidate into Lufthansa Group (37% > 35% -> FAIL!)
    const iataBytes = buildCleanXlsxBytes([
      {
        name: "Engine_ABS",
        rows: [
          ["Jet Engine ABS ($M)", "FY2027"],
          ["Maintenance-Adjusted CMV ($M)", 1000],
          ["Airline Lessee", "Airline Group", "Appraised CMV ($M)", "Pool Share (%)"],
          ["Lufthansa", "LH", 150, 15],
          ["SWISS International", "LX", 120, 12],
          ["Austrian Airlines", "OS", 100, 10],
          ["Delta Air Lines", "DL", 200, 20],
        ],
      },
    ]);
    const r08 = runAviationEngineAbsAudit(await parseXlsxBytes(iataBytes, "iata.xlsx"));
    expect(r08.metrics.maxLesseeSharePct).toBeCloseTo(37, 1);
    expect(r08.checks.find((c) => c.id === "ENG-07B")?.status).toBe("FAIL");

    // RT182-12: Rent-only 1-row lessee with bare share '1' and 1% rent ratio disambiguates to 1% (not 100%)!
    const rentBareOneBytes = buildCleanXlsxBytes([
      {
        name: "Engine_ABS",
        rows: [
          ["Jet Engine ABS ($M)", "FY2027"],
          ["Basic Annual Lease Rent ($M)", 100],
          ["Airline Lessee", "Annual Rent ($M)", "Pool Share (%)"],
          ["Delta Air Lines", 1.0, 1],
        ],
      },
    ]);
    const r12 = runAviationEngineAbsAudit(await parseXlsxBytes(rentBareOneBytes, "rent_bare1.xlsx"));
    expect(r12.metrics.maxLesseeSharePct).toBeCloseTo(1.0, 2);
    expect(r12.checks.find((c) => c.id === "ENG-07B")?.status).toBe("PASS");

    // RT182-13: Railcar Equipment Lease ABS without aviation anchor returns INCOMPLETE!
    const railcarBytes = buildCleanXlsxBytes([
      {
        name: "Railcar_ABS",
        rows: [
          ["Railcar Equipment Lease ABS ($M)", "FY2027"],
          ["Lease Rate Factor (%)", 0.95],
          ["Maintenance Reserve Collections ($M)", 12],
          ["Pool Utilization (%)", 93],
        ],
      },
    ]);
    const r13 = runAviationEngineAbsAudit(await parseXlsxBytes(railcarBytes, "railcar.xlsx"));
    expect(r13.overallStatus).toBe("INCOMPLETE");
  });

  test("RT182-07, RT182-09 & RT182-10: PDF KPI Table Not Misparsed as Lessees, Narrative Basic Monthly Lease Rent × 12 & PDF Whole-% Lessee Share 0.8% Stays 0.8%", () => {
    const bbox = { page: 1, x: 50, y: 100, w: 80, h: 12, pageWidth: 612, pageHeight: 792 };
    const mkCell = (idx: number, ci: number, label: string, colHeader: string, rawText: string, scale: bigint) => ({
      id: `c-${idx}-${ci}`,
      page: 1,
      rowIndex: idx,
      colIndex: ci,
      rowLabel: label,
      colHeader,
      rawText,
      parsed: parseFinancialNumber(rawText, { bannerScale: scale, allowYearLikeNumber: true })!,
      bbox,
      appliedScale: scale,
      scaleSource: scale > 1n ? ("banner" as const) : ("none" as const),
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      extractionConfidence: "EXACT" as const,
    });

    const pdf: PdfExtractionResult = {
      fileName: "pdf_rt182.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 2,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [
        // RT182-07: Title contains "Airline Lessee" but first col header is "Metric" -> MUST NOT be parsed as lessee rows!
        {
          id: "t1",
          page: 1,
          title: "Airline Lessee & Jet Engine ABS Pool Summary ($ in millions)",
          bannerScale: 1_000_000n,
          bannerText: "($ in millions)",
          headers: ["Metric", "CMV Value ($M)"],
          rows: [
            { rowIndex: 1, label: "Half-Life Base Value", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(1, 1, "Half-Life Base Value", "CMV Value ($M)", "460", 1_000_000n)] },
            { rowIndex: 2, label: "Maintenance Adjustment", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(2, 1, "Maintenance Adjustment", "CMV Value ($M)", "40", 1_000_000n)] },
            { rowIndex: 3, label: "Maintenance-Adjusted CMV", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(3, 1, "Maintenance-Adjusted CMV", "CMV Value ($M)", "500", 1_000_000n)] },
          ],
        },
        // RT182-10: Whole-% PDF lessee schedule with Ryanair at 0.8 (NOT 80%!)
        {
          id: "t2",
          page: 2,
          title: "Airline Lessee Concentration",
          bannerScale: 1n,
          bannerText: "",
          headers: ["Airline Lessee", "Pool Share (%)"],
          rows: [
            { rowIndex: 1, label: "Delta Air Lines", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(1, 1, "Delta Air Lines", "Pool Share (%)", "25.0", 1n)] },
            { rowIndex: 2, label: "United Airlines", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(2, 1, "United Airlines", "Pool Share (%)", "25.0", 1n)] },
            { rowIndex: 3, label: "Southwest Airlines", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(3, 1, "Southwest Airlines", "Pool Share (%)", "24.2", 1n)] },
            { rowIndex: 4, label: "Lufthansa", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(4, 1, "Lufthansa", "Pool Share (%)", "25.0", 1n)] },
            { rowIndex: 5, label: "Ryanair", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(5, 1, "Ryanair", "Pool Share (%)", "0.8", 1n)] },
          ],
        },
      ],
      // RT182-09: Narrative Basic Monthly Lease Rent $4.5M -> $54M/yr -> 0.90%/mo LRF!
      narrativeClaims: [
        {
          id: "n1",
          page: 1,
          label: "Basic Monthly Lease Rent",
          contextSnippet: "Basic Monthly Lease Rent is $4.5M.",
          rawText: "$4.5M",
          parsed: parseFinancialNumber("$4.5M", { bannerScale: 1n })!,
          bbox,
        },
        {
          id: "n2",
          page: 1,
          label: "Monthly Lease Rate Factor (LRF %)",
          contextSnippet: "Monthly Lease Rate Factor (LRF %) is 0.90%.",
          rawText: "0.90%",
          parsed: parseFinancialNumber("0.90%", { bannerScale: 1n })!,
          bbox,
        },
      ],
      allNumericCells: [],
      warnings: [],
    };

    const rep = runAviationEngineAbsAudit(pdf);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.lessees.length).toBe(5); // t1 rows NOT misparsed as lessees!
    expect(rep.lessees.find((l) => l.lesseeName === "Ryanair")?.portfolioSharePct).toBeCloseTo(0.8, 2);
    expect(rep.metrics.basicLeaseRent).toBeCloseTo(54_000_000, 0);
    expect(rep.checks.find((c) => c.id === "ENG-02C")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.id === "ENG-07B")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.id === "ENG-07C")).toBeUndefined();
  });
});
