import { describe, expect, test } from "bun:test";
import {
  auditDesalinationWater,
  parseFinancialNumber,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportDesalinationWaterAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("Round 194 Red-Team Regression Lock (RT194-01..RT194-18)", () => {
  test("RT194-01, RT194-02, RT194-07 & RT194-15: AED/SAR/ILS currency parsing, Excel locale numFmt currency detection, [Label|Unit|Value] skip & Wh/m³ conversion", async () => {
    const aedWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "SWRO_IWP",
          rows: [
            ["Taweelah SWRO Desalination IWP", "FY2026 (AED)"],
            ["Nameplate SWRO Capacity", "m³/day", 600_000],
            ["Plant Availability", "%", 0.96],
            ["Annual Potable Water Output", "Mm³/yr", 210.24],
            ["Specific Energy Consumption (SEC)", "Wh/m³", "2,850 Wh/m³"],
            ["Blended WPA Tariff", "AED/m³", "AED 2.02/m³"],
            ["SWRO Plant EPC CapEx", "AED", "AED 2,500,000,000"],
            ["Marine Intake & Outfall CapEx", "AED", "AED 585,000,000"],
            ["Total Project CapEx", "AED", "AED 3,085,000,000"],
            ["Total Annual WPA Revenue", "AED", "AED 424,684,800"],
            ["WPA Concession Tenor", "years", 30],
            ["DSRA Runway", "months", 8],
          ],
        },
      ]),
      "taweelah_aed.xlsx",
    );
    const rep = auditDesalinationWater(aedWb);
    expect(rep.currency).toBe("AED");
    expect(rep.metrics.nameplateCapacityM3Day).toBe(600_000);
    expect(rep.metrics.specificEnergyKwhPerM3).toBeCloseTo(2.85, 4);
    expect(rep.metrics.blendedWpaTariffPerM3).toBeCloseTo(2.02, 4);
    expect(rep.metrics.totalProjectCapex).toBe(3_085_000_000);
    expect(rep.metrics.totalAnnualRevenue).toBe(424_684_800);
    expect(rep.metrics.wpaTenorYrs).toBe(30);
    expect(rep.metrics.dsraMonths).toBe(8);

    // RT194-02: Prefixed A$ and Excel locale [$£-809] must NOT be hijacked as USD!
    const audWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "SWRO_IWP",
          rows: [
            ["Adelaide SWRO Desalination IWP", "FY2026 (A$ millions)"],
            ["Nameplate SWRO Capacity (m³/day)", 300_000],
          ],
        },
      ]),
      "adelaide_aud.xlsx",
    );
    expect(auditDesalinationWater(audWb).currency).toBe("AUD");

    const gbpWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "SWRO_IWP",
          rows: [
            ["Thames SWRO Desalination IWP", "FY2026"],
            ["Nameplate SWRO Capacity (m³/day)", 150_000],
            ["Total Project CapEx", 500_000_000],
          ],
        },
      ]),
      "thames_gbp.xlsx",
    );
    gbpWb.sheets[0]!.cells.get("B3")!.numFmt = "[$£-809]#,##0.00";
    expect(auditDesalinationWater(gbpWb).currency).toBe("GBP");
  });

  test("RT194-03, RT194-05, RT194-08, RT194-09, RT194-10, RT194-11, RT194-12 & RT194-17: Underscore sheets, negated guard, ancillary rev, #TRAIN1, trailing KPI after offtakers, A (Stable), prose million & distractors", async () => {
    // RT194-05: Non-desal PPP with negated statement + 4 generic PF metrics MUST be INCOMPLETE!
    const tollWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Summary",
          rows: [
            ["Highway Toll Road PPP (NOT a desalination or SWRO project)", "FY2026"],
            ["Total Annual Revenue ($)", 100_000_000],
            ["Total Annual OpEx ($)", 40_000_000],
            ["Project CFADS ($)", 60_000_000],
            ["Senior Project Debt ($)", 300_000_000],
          ],
        },
      ]),
      "toll_road.xlsx",
    );
    expect(auditDesalinationWater(tollWb).overallStatus).toBe("INCOMPLETE");

    // RT194-03 + RT194-08 + RT194-09 + RT194-10 + RT194-11 + RT194-12 + RT194-17
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "SWRO_IWP",
          rows: [
            ["Taweelah SWRO Desalination IWP serving 2 million residents", "#TRAIN1"], // RT194-12 prose million & RT194-09 #TRAIN1!
            ["DSCR Covenant", 1.15], // RT194-17 distractor!
            ["Project DSCR (x)", 1.45],
            ["Nameplate SWRO Capacity (m³/day)", 600_000],
            ["Plant Availability (%)", 0.96],
            ["Annual Potable Water Output (Mm³/yr)", 210.24],
            ["Blended WPA Tariff ($/m³)", 0.55],
            ["WPA Capacity Charge Revenue ($)", 80_942_400],
            ["WPA Variable Charge Revenue ($)", 34_689_600],
            ["Ancillary Revenue ($)", 5_000_000], // RT194-08 ancillary rev must NOT fail WPA tariff tie!
            ["Total Annual WPA Revenue ($)", 120_632_000],
            ["Annual Power Expense ($)", 28_000_000],
            ["Annual Chemical & Membrane Expense ($)", 9_500_000],
            ["Annual Fixed O&M", 12_500_000], // RT194-17 optional expense noun!
            ["Total Annual OpEx ($)", 50_000_000],
            ["Project CFADS ($)", 70_632_000],
            ["Total Project CapEx ($)", 840_000_000],
            ["WPA Concession Tenor (yrs)", 22],
          ],
        },
        {
          name: "Offtakers", // RT194-03 plural Offtakers sheet!
          rows: [
            ["Water Authority", "Credit Rating", "Contracted m³/day", "Share (%)"],
            ["City Water Authority", "A (Stable)", 600_000, 1.0], // RT194-11 A (Stable)!
            ["Levelized Cost of Water (LCOW $/m³)", "", 0.52, ""], // RT194-10 trailing KPI row!
          ],
        },
        {
          name: "DAC_45Q_Model", // RT194-03 unrelated underscore sheet with negated disclaimer + error!
          rows: [
            ["Not a desalination project", "FY2026"],
            ["Broken Cell", { formula: "=1/0", value: "#DIV/0!" }],
          ],
        },
      ]),
      "rt194_desal.xlsx",
    );
    const rep = auditDesalinationWater(wb, { minWpaTenorYrs: 25 });
    expect(rep.metrics.totalProjectCapex).toBe(840_000_000); // Not scaled by "2 million residents"!
    expect(rep.metrics.projectDscr).toBeCloseTo(1.45, 3); // Distractor 1.15 skipped!
    expect(rep.metrics.annualFixedOmExpense).toBe(12_500_000);
    expect(rep.offtakers.length).toBe(1); // Trailing LCOW row NOT swallowed!
    expect(rep.offtakers[0]!.creditRating).toBe("A");
    expect(rep.offtakers[0]!.isInvestmentGrade).toBe(true);
    expect(rep.metrics.lcowPerM3).toBeCloseTo(0.52, 3);
    const byId = new Map(rep.checks.map((c) => [c.id, c]));
    expect(byId.get("DESAL-ERR")).toBeUndefined(); // Neither #TRAIN1 nor unrelated DAC_45Q_Model triggered DESAL-ERR!
    expect(byId.get("DESAL-02A")?.status).toBe("PASS"); // Ancillary revenue handled cleanly!
    expect(byId.get("DESAL-02B")?.status).toBe("PASS");
    expect(byId.get("DESAL-03B")?.detail).toContain("25-yr"); // Custom tenor interpolated!
  });

  test("RT194-04, RT194-13 & RT194-14: COM.MICROSOFT.D* LET/LAMBDA refs, single-pass INDEX/UNION, non-finite DCOUNT/DCOUNTA & clean INDIRECT 3D", () => {
    let wCalls = 0;
    const grid: Record<string, number | string | boolean | null> = {
      "Sheet1!A1": "Plant", "Sheet1!B1": "Region", "Sheet1!C1": "Cap",
      "Sheet1!A2": "P1", "Sheet1!B2": "GCC", "Sheet1!C2": 600,
      "Sheet1!A3": "P2", "Sheet1!B3": "US",  "Sheet1!C3": 200,
      "Sheet1!A4": "P3", "Sheet1!B4": "GCC", "Sheet1!C4": 400,
      "Sheet1!A5": "P4", "Sheet1!B5": "INF", "Sheet1!C5": Number.POSITIVE_INFINITY,
      "Sheet1!F1": "Region", "Sheet1!F2": "GCC",
      "Sheet1!G1": "Region", "Sheet1!G2": "INF",
    };
    const ctx: EvalContext = {
      currentSheet: "Sheet1",
      currentCol: 1,
      currentRow: 1,
      getCellValue: (sh, col, row) => {
        const k = `${sh}!${String.fromCharCode(64 + col)}${row}`;
        if (k === "Sheet1!W1") {
          wCalls++;
          return { status: "OK", value: 1 };
        }
        return { status: "OK", value: k in grid ? grid[k]! : null };
      },
      resolveDefinedName: (n) => (n.toUpperCase() === "BAD3D" ? "=Sheet1:Sheet2!A1:C4" : undefined),
    };

    // RT194-04: LET and LAMBDA ref args work cleanly!
    expect(evaluateFormula('=COM.MICROSOFT.DSUM(LET(x,Sheet1!A1:C4,x),"Cap",Sheet1!F1:F2)', ctx)).toEqual({ status: "OK", value: 1000 });
    expect(evaluateFormula('=COM.MICROSOFT.DSUM(Sheet1!A1:C4,"Cap",LET(c,Sheet1!F1:F2,c))', ctx)).toEqual({ status: "OK", value: 1000 });
    expect(evaluateFormula('=COM.MICROSOFT.DSUM(LAMBDA(x,x)(Sheet1!A1:C4),"Cap",Sheet1!F1:F2)', ctx)).toEqual({ status: "OK", value: 1000 });

    // RT194-04: Single-pass volatile UNION & INDEX non-ref (no UNSUPPORTED leak, calls === 1!)
    wCalls = 0;
    expect(evaluateFormula('=COM.MICROSOFT.DSUM(IF(Sheet1!W1>=0,(Sheet1!A1:C4,Sheet1!A1:C4),Sheet1!A1:C4),"Cap",Sheet1!F1:F2)', ctx)).toEqual({
      status: "ERROR",
      errorCode: "#VALUE!",
    });
    expect(wCalls).toBe(1);
    wCalls = 0;
    expect(evaluateFormula('=COM.MICROSOFT.DSUM(INDEX(IF(Sheet1!W1>=0,10,20),1),"Cap",Sheet1!F1:F2)', ctx)).toEqual({
      status: "ERROR",
      errorCode: "#VALUE!",
    });
    expect(wCalls).toBe(1);

    // RT194-13: Non-finite cells in DCOUNT / DCOUNTA return #NUM!
    expect(evaluateFormula('=COM.MICROSOFT.DCOUNT(Sheet1!A1:C5,"Cap",Sheet1!G1:G2)', ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula('=COM.MICROSOFT.DCOUNTA(Sheet1!A1:C5,"Cap",Sheet1!G1:G2)', ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });

    // RT194-14: COM.MICROSOFT.INDIRECT in field arg, consistent 3D INDIRECT error, no "__3D_REF__" sentinel leak!
    expect(evaluateFormula('=COM.MICROSOFT.DCOUNT(Sheet1!A1:C4,COM.MICROSOFT.INDIRECT("Sheet1!C1"),Sheet1!F1:F2)', ctx)).toEqual({
      status: "OK",
      value: 2,
    });
    expect(evaluateFormula('=COM.MICROSOFT.DSUM(INDIRECT("Sheet1:Sheet2!A1:C4"),"Cap",Sheet1!F1:F2)', ctx)).toEqual({
      status: "ERROR",
      errorCode: "#VALUE!",
    });
    const indBad3d = evaluateFormula('=INDIRECT("BAD3D")', ctx);
    expect(indBad3d.status).toBe("ERROR");
    expect(indBad3d.errorCode).toBe("#VALUE!");
    expect(indBad3d.reason).toBeUndefined();
  });

  test("RT194-06 & RT194-16: PDF inline-suffix capacity preserved & JPY/USD tariff .xlsx export has zero cache-vs-eval drift", async () => {
    const mkCell = (colIndex: number, rawText: string, scaleSource: "suffix" | "banner" | "none", bannerScale = 1n) => ({
      id: `c-${colIndex}-${rawText}`,
      page: 1,
      rowIndex: 0,
      colIndex,
      rowLabel: "row",
      colHeader: "FY2026",
      rawText,
      parsed: parseFinancialNumber(rawText.replace(/\s*m[³3]\/d$/i, ""), { bannerScale })!,
      bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
      appliedScale: bannerScale,
      scaleSource,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      extractionConfidence: "EXACT" as const,
    });
    const pdf: PdfExtractionResult = {
      fileName: "swro_deck.pdf",
      sha256Hex: "abc",
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [
        {
          id: "t1",
          page: 1,
          title: "SWRO Desalination IWP Summary ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Metric", "FY2026"],
          rows: [
            {
              rowIndex: 0,
              label: "Nameplate SWRO Capacity (m³/day)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [mkCell(0, "0.6M m³/d", "suffix", 1n)],
            },
            {
              rowIndex: 1,
              label: "Annual Potable Water Output (m³/yr)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [mkCell(0, "210,240", "banner", 1_000n)],
            },
          ],
        },
      ],
      narrativeClaims: [],
      allNumericCells: [],
      warnings: [],
    };
    const pdfRep = auditDesalinationWater(pdf);
    expect(pdfRep.metrics.nameplateCapacityM3Day).toBe(600_000);
    expect(pdfRep.metrics.annualWaterOutputMm3).toBeCloseTo(210.24, 2);

    // RT194-16: JPY weighted tariff cached value === evaluated SUMPRODUCT/SUM (no stale cache delta!)
    const jpyWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "SWRO_IWP",
          rows: [
            ["Okinawa SWRO Desalination IWP", "FY2026 (JPY)"],
            ["Nameplate SWRO Capacity (m³/day)", 300_000],
          ],
        },
        {
          name: "WPA_Authorities",
          rows: [
            ["Water Authority", "Credit Rating", "Contracted m³/day", "WPA Tariff (JPY/m³)", "Share (%)"],
            ["Okinawa Water Bureau", "A+", 100_000, 150, 0.3333],
            ["Naha Municipal Water", "A", 200_000, 151, 0.6667],
          ],
        },
      ]),
      "okinawa_jpy.xlsx",
    );
    const jpyRep = auditDesalinationWater(jpyWb);
    const outXlsx = exportDesalinationWaterAuditXlsx(jpyRep);
    const reloaded = await parseXlsxBytes(outXlsx, "reloaded_jpy.xlsx");
    const f4 = reloaded.sheets[1]!.cells.get("F4")!;
    expect(f4.staleCheckStatus).toBe("OK");
    expect(Math.abs(Number(f4.cachedValue) - Number(f4.evaluatedValue))).toBeLessThan(1e-9);
  });
});
