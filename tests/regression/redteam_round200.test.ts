import { describe, expect, test } from "bun:test";
import {
  formatWasteToEnergyAuditMarkdown,
  parseFinancialNumber,
  runWasteToEnergyAuditFromPdf,
  runWasteToEnergyAuditFromXlsx,
  type PdfExtractionResult,
  type PdfNumericCell,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  extractSumRanges,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("HISTORIC Red-Team Round 200 — Crossfoot v21.3.0 WtE Super-Engine (#88) & 2,230-Fn Calc Parity Lock", () => {
  test("RT200-01 & RT200-07: WTE-07 cross-checks reported IG & Top Authority share against schedule and fails share-sum drift > 105% / < 95%", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "WtE_Summary",
          rows: [
            ["Municipal Waste-to-Energy Concession (USD)", "FY 2026"],
            ["Design MSW Capacity", 500000],
            ["Annual Waste Processed", 480000],
            ["Boiler Availability", 93],
            ["IG Municipality Share (%)", 95],
            ["Top Authority Share (%)", 25],
            ["City", "Credit Rating", "Share (%)"],
            ["City of Alpha", "BB+", 40],
            ["City of Beta", "BB", 40],
            ["City of Gamma", "B+", 40],
          ],
        },
      ]),
      "rt200_01_07.xlsx",
    );
    const rep = runWasteToEnergyAuditFromXlsx(wb);
    const wte07 = rep.checks.find((c) => c.id === "WTE-07");
    expect(wte07?.status).toBe("FAIL");
    expect(wte07?.actual).toContain("Reported IG 95.0% vs Schedule IG 0.0%");
    expect(wte07?.actual).toContain("Reported Top 25.0% vs Schedule Top 40.0%");
    expect(wte07?.actual).toContain("Schedule Shares Sum 120.0%");
  });

  test("RT200-02, RT200-03 & RT200-23: Non/Ex/No Investment Grade never inverted to IG, lowercase bbb- recognized, Non-IG share label rejected, and Bristol municipality group unified", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "WtE_Ratings",
          rows: [
            ["EfW Municipal Plant (USD)", "FY 2026"],
            ["Design MSW Capacity", 500000],
            ["Annual Waste Processed", 475000],
            ["Boiler Availability", 92],
            ["Non-IG Municipality Share (%)", 15],
            ["Sub-IG Municipal Share (%)", 15],
            ["Ex-IG Authority Share (%)", 15],
            ["Host Municipality", "Credit Rating", "Share (%)"],
            ["City of Metro", "Non Investment Grade", 30],
            ["Town of Harbor", "Ex Investment Grade", 20],
            ["City of Bristol", "bbb-", 25],
            ["Bristol City Council", "AA", 25],
          ],
        },
      ]),
      "rt200_02_03.xlsx",
    );
    const rep = runWasteToEnergyAuditFromXlsx(wb);
    const metro = rep.municipalities.find((m) => m.municipality === "City of Metro")!;
    const harbor = rep.municipalities.find((m) => m.municipality === "Town of Harbor")!;
    const bristol1 = rep.municipalities.find((m) => m.municipality === "City of Bristol")!;
    const bristol2 = rep.municipalities.find((m) => m.municipality === "Bristol City Council")!;

    expect(metro.isInvestmentGrade).toBe(false);
    expect(harbor.isInvestmentGrade).toBe(false);
    expect(bristol1.creditRating).toBe("BBB-");
    expect(bristol1.isInvestmentGrade).toBe(true);
    expect(bristol1.municipalityGroup).toBe(bristol2.municipalityGroup);
    // 50% IG (Bristol 25% + 25%), NOT 15% from Non-IG row and NOT 100%!
    expect(rep.metrics.igMunicipalitySharePct).toBeCloseTo(50, 1);
    // Bristol combined share = 50%
    expect(rep.metrics.maxMunicipalitySharePct).toBeCloseTo(50, 1);
  });

  test("RT200-04, RT200-05, RT200-06, RT200-11, RT200-15 & RT200-19: Label collision guards, ($85/ton, in $M) scaling, Series K non-scaling, parenthesized (%), unit-hint priority & 1.2% plain pct", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "WtE_Model",
          rows: [
            ["WtE Concession Model ($85/ton, in $M)", "FY 2026"],
            ["Design MSW Capacity (ktpa)", 500],
            ["Annual Waste Processed (kt/yr)", 480],
            ["Boiler Availability", 93],
            ["Revolver Availability", 99],
            ["Revolver Utilization", 12],
            ["Power Yield (kWh/ton)", 650, "vs 0.60 MWh/ton"],
            ["Average Tipping-Fee (US$/ton)", 85],
            ["Put-or-Pay (%)", 1.2],
            ["Tipping Revenue", 40.8],
            ["Ash Disposal Revenue", 4.2],
            ["Carbon Credits Revenue", 5.0],
            ["Total WtE Revenue", 50.0],
            ["Other Revenue", 1.0],
            ["EV / Revenue", 8.5],
            ["Boiler Maintenance CapEx", 3.0],
            ["Boiler O&M Expense", 20.0],
            ["Total OpEx", 25.0],
            ["OpEx % of Revenue", 50],
            ["Project EBITDA", 25.0],
            ["Net Debt / EBITDA", 4.2],
            ["CFADS", 22.0],
            ["CFADS / Debt Service", 1.6],
            ["Total Project CapEx", 200.0],
            ["Senior Debt (Series K)", 120.0],
            ["Annual Debt Service", 14.0],
            ["DSRA (Years)", 0.5],
            ["Concession Tenor (Months)", 300, "vs 20 Years debt"],
            ["Senior Debt Tenor", 18],
            ["Debt Maturity Year", 2045],
            ["Waste-Supply WALT", 15],
            ["IG Host Municipalities (%)", 90],
            ["Top Host Authority (%)", 30],
          ],
        },
      ]),
      "rt200_04_05_06.xlsx",
    );
    const rep = runWasteToEnergyAuditFromXlsx(wb);
    const m = rep.metrics;
    expect(m.designCapacityTpy).toBe(500_000);
    expect(m.annualWasteTons).toBe(480_000);
    expect(m.boilerAvailabilityPct).toBe(93);
    expect(m.plantUtilizationPct).toBeCloseTo(96, 1);
    expect(m.powerYieldMwhPerTon).toBeCloseTo(0.65, 3);
    expect(m.avgTippingFeePerTon).toBe(85);
    expect(m.putOrPaySharePct).toBeCloseTo(1.2, 2); // NOT 120%!
    expect(m.totalRevenue).toBe(50_000_000);
    expect(m.tippingFeeRevenue).toBe(40_800_000);
    expect(m.metalsRecoveryRevenue).toBe(4_200_000);
    expect(m.carbonCreditRevenue).toBe(5_000_000);
    expect(m.maintenanceCapex).toBe(3_000_000);
    expect(m.boilerOmExpense).toBe(20_000_000);
    expect(m.ebitda).toBe(25_000_000);
    expect(m.cfads).toBe(22_000_000);
    expect(m.seniorDebt).toBe(120_000_000); // NOT 120B from "Series K"!
    expect(m.dsraMonths).toBeCloseTo(6, 2);
    expect(m.concessionTenorYrs).toBeCloseTo(25, 2);
    expect(m.debtTenorYrs).toBe(18); // NOT 2045!
    expect(m.igMunicipalitySharePct).toBe(90);
    expect(m.maxMunicipalitySharePct).toBe(30);
    expect(rep.checks.find((c) => c.id === "WTE-02")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.id === "WTE-03")?.status).toBe("PASS");
  });

  test("RT200-08 & RT200-14: Generic Solar workbook returns INCOMPLETE with failCount === 0 (even with negatives) & #SPILL! counted as formula error", async () => {
    const solarWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Summary",
          rows: [
            ["Solar Project Summary (USD)", "FY 2026"],
            ["Total Revenue", 80000000],
            ["Total OpEx", 30000000],
            ["Project EBITDA", 50000000],
            ["CFADS", 45000000],
            ["Total Project CapEx", 300000000],
            ["Senior Debt", 180000000],
            ["Project DSCR", 1.55],
            ["Maintenance CapEx", -500000],
            ["Spill Error", "#SPILL!"],
          ],
        },
      ]),
      "solar_generic.xlsx",
    );
    const rep = runWasteToEnergyAuditFromXlsx(solarWb);
    expect(rep.overallStatus).toBe("INCOMPLETE");
    expect(rep.failCount).toBe(0);
    expect(rep.formulaErrorCount).toBe(1);
    expect(rep.checks.find((c) => c.id === "WTE-NEG")).toBeUndefined();
    expect(rep.checks.find((c) => c.id === "WTE-INTEGRITY")).toBeUndefined();
  });

  test("RT200-09 & RT200-12 & RT200-22: PDF municipality table ignores $/ton & blank rows, preserves (A-) over '—', merges across pages; XLSX merges detail+summary & reads evaluated string formulas", async () => {
    const mk = (rowIndex: number, colIndex: number, rowLabel: string, colHeader: string, rawText: string): PdfNumericCell => ({
      id: `p-${rowIndex}-${colIndex}`,
      page: 1,
      rowIndex,
      colIndex,
      rowLabel,
      colHeader,
      rawText,
      parsed: parseFinancialNumber(rawText)!,
      bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
      appliedScale: 1n,
      scaleSource: "none",
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none",
      extractionConfidence: "EXACT",
    });

    const pdf: PdfExtractionResult = {
      fileName: "wte_pdf.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 2,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      narrativeClaims: [],
      allNumericCells: [],
      warnings: [],
      tables: [
        {
          id: "t1",
          page: 1,
          title: "Municipal WtE Schedule Page 1",
          bannerScale: 1n,
          headers: ["City", "Credit Rating", "Tipping Fee ($/ton)", "Share (%)"],
          rows: [
            {
              rowIndex: 0,
              label: "City of York (A-)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                { ...mk(0, 1, "City of York (A-)", "Credit Rating", "0"), rawText: "—", parsed: undefined as unknown as NonNullable<PdfNumericCell["parsed"]> },
                mk(0, 2, "City of York (A-)", "Tipping Fee ($/ton)", "$85"),
                mk(0, 3, "City of York (A-)", "Share (%)", "50%"),
              ],
            },
            {
              rowIndex: 1,
              label: "Blank Row",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [],
            },
          ],
        },
        {
          id: "t2",
          page: 2,
          title: "Municipal WtE Schedule Page 2",
          bannerScale: 1n,
          headers: ["City", "Annual Tons", "Tipping Revenue"],
          rows: [
            {
              rowIndex: 0,
              label: "City of York",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mk(0, 1, "City of York", "Annual Tons", "250,000"),
                mk(0, 2, "City of York", "Tipping Revenue", "$21,250,000"),
              ],
            },
          ],
        },
      ],
    };

    const pdfRep = runWasteToEnergyAuditFromPdf(pdf);
    expect(pdfRep.municipalities.length).toBe(1);
    expect(pdfRep.municipalities[0]!.creditRating).toBe("A-");
    expect(pdfRep.municipalities[0]!.isInvestmentGrade).toBe(true);
    expect(pdfRep.municipalities[0]!.annualTons).toBe(250_000);
    expect(pdfRep.municipalities[0]!.annualTippingRevenue).toBe(21_250_000);
    expect(pdfRep.municipalities[0]!.sharePct).toBe(50);

    // XLSX detail + summary merge & formula-computed string cells
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Detail",
          rows: [
            ["WtE Detail", "FY 2026"],
            ["City", "Annual Tons", "Annual Tipping Revenue"],
            [{ formula: '="City of "&"Leeds"', value: "City of Leeds" }, 120000, 10500000],
          ],
        },
        {
          name: "WtE Summary",
          rows: [
            ["Municipal WtE Model (USD)", "FY 2026"],
            ["Design MSW Capacity", 400000],
            ["Annual Waste Processed", 380000],
            ["Boiler Availability", 92],
            ["City", "Credit Rating"],
            ["City of Leeds", { formula: '="A"&"A"', value: "AA" }],
          ],
        },
      ]),
      "rt200_merge.xlsx",
    );
    const xlsxRep = runWasteToEnergyAuditFromXlsx(wb);
    expect(xlsxRep.municipalities.length).toBe(1);
    expect(xlsxRep.municipalities[0]!.creditRating).toBe("AA");
    expect(xlsxRep.municipalities[0]!.annualTons).toBe(120_000);
    expect(xlsxRep.municipalities[0]!.annualTippingRevenue).toBe(10_500_000);
  });

  test("RT200-13 & RT200-21: Physics/NCV/zero-CapEx/WALT>Concession guards & fmtMoney sign/trillion/Markdown escaping", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "WtE_Physics",
          rows: [
            ["Mass-Burn WtE Plant (USD)", "FY 2026"],
            ["Design MSW Capacity", 500000],
            ["Annual Waste Processed", 515000], // 103% -> WATCH!
            ["Boiler Availability", 92],
            ["Net Calorific Value", 25], // > 20 MJ/kg -> FAIL!
            ["Average Tipping Fee per Ton", 90],
            ["Tipping-Fee Revenue", 0], // diverges from 90*515k -> FAIL!
            ["Total WtE Revenue", 10000000],
            ["Total OpEx", 6000000],
            ["Project EBITDA", 4000000],
            ["CFADS", 5000000], // exceeds EBITDA -> FAIL!
            ["Total Project CapEx", 0],
            ["Senior Debt", 100000000], // >0 debt with 0 CapEx -> FAIL!
            ["Concession Tenor", 15],
            ["Waste-Supply WALT", 25], // WALT > Concession -> FAIL!
            ["Host Municipality", "Credit Rating", "Share (%)"],
            ["Metro | West\nAuthority", "AA", 100],
          ],
        },
      ]),
      "rt200_physics.xlsx",
    );
    const rep = runWasteToEnergyAuditFromXlsx(wb);
    expect(rep.checks.find((c) => c.id === "WTE-01")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "WTE-01")?.actual).toContain("NCV 25.0 MJ/kg");
    expect(rep.checks.find((c) => c.id === "WTE-02")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "WTE-03")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "WTE-04")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "WTE-06")?.status).toBe("FAIL");

    const md = formatWasteToEnergyAuditMarkdown(rep);
    expect(md).toContain("Net Calorific Value (NCV)");
    expect(md).toContain("Metro \\| West");
    expect(md).not.toContain("$-");
  });

  test("RT200-10, RT200-16, RT200-17, RT200-18 & RT200-20: COM.MICROSOFT.{SUBTOTAL,TEXT,MIDB,REPLACEB,FINDB} & extractSumRanges parity", () => {
    const ctx: EvalContext = {
      currentSheet: "Sheet1",
      getCellValue: (_sh, c, r) => {
        if (c === 1 && r === 1) return { status: "OK", value: "" };
        if (c === 1 && r === 2) return { status: "OK", value: "abc" };
        if (c === 1 && r === 3) return { status: "ERROR", errorCode: "#REF!", reason: "Circular defined name 'CYC'." };
        return { status: "OK", value: null };
      },
    };

    // RT200-10: SUBTOTAL(3,...) counts empty-string formula results & propagates circular defined-name errors
    expect(evaluateFormula("=COM.MICROSOFT.SUBTOTAL(3,A1:A2)", ctx)).toEqual({ status: "OK", value: 2 });
    const cycRes = evaluateFormula("=COM.MICROSOFT.SUBTOTAL(3,A3:A3)", ctx);
    expect(cycRes.status).toBe("ERROR");
    expect(cycRes.errorCode).toBe("#REF!");

    // RT200-16: Negative fractional num_bytes in (-1, 0) returns #VALUE!
    expect(evaluateFormula('=COM.MICROSOFT.MIDB("abc",1,-0.5)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=COM.MICROSOFT.REPLACEB("abc",1,-0.5,"X")', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // RT200-17: Empty needle returns start_num directly even mid-codepoint
    expect(evaluateFormula('=COM.MICROSOFT.FINDB("","あい",2)', ctx)).toEqual({ status: "OK", value: 2 });
    expect(evaluateFormula('=COM.MICROSOFT.SEARCHB("","あい",2)', ctx)).toEqual({ status: "OK", value: 2 });

    // RT200-18: COM.MICROSOFT.TEXT edge cases
    expect(evaluateFormula('=COM.MICROSOFT.TEXT(123,"")', ctx)).toEqual({ status: "OK", value: "" });
    expect(evaluateFormula('=COM.MICROSOFT.TEXT("1234.5","#,##0.00")', ctx)).toEqual({ status: "OK", value: "1,234.50" });
    expect(evaluateFormula('=COM.MICROSOFT.TEXT(-1,"yyyy-mm-dd")', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=COM.MICROSOFT.TEXT(0.25,"0.00\\%")', ctx)).toEqual({ status: "OK", value: "0.25%" });
    expect(evaluateFormula('=COM.MICROSOFT.TEXT(123,"000-00-0000")', ctx)).toEqual({ status: "OK", value: "000-00-0123" });
    expect(evaluateFormula('=COM.MICROSOFT.TEXT(123,"Infinity")', ctx)).toEqual({ status: "OK", value: "Infinity" });

    // RT200-20: extractSumRanges recognizes COM.MICROSOFT.SUBTOTAL & COM.MICROSOFT.SUM
    expect(extractSumRanges("=COM.MICROSOFT.SUBTOTAL(9,A1:A3)", "Sheet1").length).toBe(1);
    expect(extractSumRanges("=COM.MICROSOFT.SUM(A1:A3)", "Sheet1").length).toBe(1);
  });
});
