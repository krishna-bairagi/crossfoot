import { describe, expect, test } from "bun:test";
import {
  formatDistrictEnergyAuditMarkdown,
  parseFinancialNumber,
  runDistrictEnergyAuditFromPdf,
  runDistrictEnergyAuditFromXlsx,
  type PdfExtractionResult,
  type PdfNumericCell,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportDistrictEnergyAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v21.1.0 Round 198 Red-Team Regression Suite (RT198-01..RT198-16)", () => {
  test("RT198-01 + RT198-02 + RT198-03: BBB- is IG, Total/Senior Debt Service never collides with Senior Debt, and NEGATED_DISTRICT_RE guards spaced negations", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Campus_CHP",
          rows: [
            ["Boston District Energy & CHP Concession (USD)", "FY 2026"],
            ["Central Plant Availability", 0.985],
            ["Thermal Distribution Efficiency", 0.89],
            ["Fixed Capacity Charge Revenue", 36000000],
            ["Variable Commodity Pass-Through Revenue", 24000000],
            ["Total CHP Revenue", 60000000],
            ["Fuel Pass-Through Share", 0.92],
            ["Total Plant OpEx", 30000000],
            ["Project EBITDA", 30000000],
            ["CFADS", 27000000],
            ["Total Project CapEx", 250000000],
            ["Senior Debt", 150000000],
            ["Senior Debt Service", 18000000],
            ["DSRA Balance", 10000000],
            ["Concession Tenor", 30],
            ["Senior Debt Tenor", 20],
            ["Customer TSA WALT", 14],
            ["Customer", "Credit Rating", "Annual Revenue", "Share (%)"],
            ["Metro Hospital Network", "BBB-", 21000000, 0.35],
            ["City Transit Authority", "BBB-", 21000000, 0.35],
            ["State University Campus", "BBB-", 18000000, 0.30],
          ],
        },
      ]),
      "rt198_01_02.xlsx",
    );
    const rep = runDistrictEnergyAuditFromXlsx(wb);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.igCustomerSharePct).toBeCloseTo(100, 1);
    expect(rep.metrics.seniorDebt).toBe(150000000);
    expect(rep.metrics.annualDebtService).toBe(18000000);
    expect(rep.metrics.dscr).toBeCloseTo(1.5, 2);

    // RT198-03: Spaced negation phrases must NOT trigger district-energy evidence
    const negWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Corporate_Summary",
          rows: [
            ["Quarterly Corporate Overview — No district energy exposure", "FY 2026"],
            ["Excluding CHP assets and without microgrid operations", ""],
            ["Not a district heating system", ""],
            ["Total Revenue", 10000000],
            ["EBITDA", 4000000],
          ],
        },
      ]),
      "negated.xlsx",
    );
    const negRep = runDistrictEnergyAuditFromXlsx(negWb);
    expect(negRep.overallStatus).toBe("INCOMPLETE");
  });

  test("RT198-04 + RT198-05 + RT198-07: US$ stays USD (not SGD), TWD/NT$ supported, ($000s) scales 1e3, '$4.2M' not double-scaled, and 0.0\\% literal format unscaled", async () => {
    const wbUs = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "District_Summary",
          rows: [
            ["District Energy Summary (US$000s)", "FY 2026"],
            ["Central Plant Availability", 98.5],
            ["Thermal Line Loss", 1.2],
            ["Thermal Distribution Efficiency", 98.8],
            ["Fixed Capacity Charge Revenue", "$30M"],
            ["Variable Commodity Pass-Through Revenue", 20000],
            ["Total Revenue", 50000],
            ["Fuel Pass-Through Share", 92],
            ["Total OpEx", 28000],
            ["Project EBITDA", 22000],
            ["CFADS", 20000],
            ["Total Project CapEx", 200000],
            ["Senior Debt", 120000],
            ["Annual Debt Service", 12000],
            ["DSRA (months)", 7.0],
          ],
        },
      ]),
      "us_dollar_000s.xlsx",
    );
    wbUs.sheets[0]!.cells.get("B3")!.numFmt = "0.0\\%";
    const rep = runDistrictEnergyAuditFromXlsx(wbUs);
    expect(rep.currency).toBe("USD");
    expect(rep.metrics.thermalLineLossPct).toBeCloseTo(1.2, 2);
    expect(rep.metrics.capacityChargeRevenue).toBeCloseTo(30000000, 0);
    expect(rep.metrics.commodityPassThroughRevenue).toBeCloseTo(20000000, 0);
    expect(rep.metrics.totalRevenue).toBeCloseTo(50000000, 0);
    expect(rep.metrics.dsraMonths).toBeCloseTo(7.0, 1);
    expect(rep.checks.find((c) => c.id === "DIST-01")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.id === "DIST-02")?.status).toBe("PASS");

    const wbTw = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "District_Energy",
          rows: [
            ["Taipei Campus District Cooling (NT$ MM)", "FY 2026"],
            ["Central Plant Availability", 99.0],
            ["Thermal Distribution Efficiency", 90.0],
            ["Total Revenue", 1200],
          ],
        },
      ]),
      "twd_district.xlsx",
    );
    const repTw = runDistrictEnergyAuditFromXlsx(wbTw);
    expect(repTw.currency).toBe("TWD");
    expect(repTw.metrics.totalRevenue).toBe(1_200_000_000);
  });

  test("RT198-06 + RT198-09 + RT198-10 + RT198-11 + RT198-16: Classification guards, tie cross-checks (Fixed Share / EBITDA Margin / DSRA mos), INCOMPLETE with formula error, signed EBITDA/CFADS, multi-sheet customer dedup & exporter INCOMPLETE/Unrated parity", async () => {
    // 1. Hardcoded misleading Fixed Capacity Share, EBITDA Margin & DSRA months MUST FAIL!
    const wbFake = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "District_Energy",
          rows: [
            ["District Energy Model (USD)", "FY 2026"],
            ["Target Capacity Charge Share (%)", 99], // MUST BE IGNORED
            ["Property Tax CapEx", 999999], // MUST NOT BE G&A
            ["Thermal Line Loss ($MM)", 5], // MUST NOT BE LINE LOSS %
            ["Chilled Water Capacity (MWh)", 500], // MWh must NOT convert to Cooling Tons
            ["Central Plant Availability", 98.5],
            ["Thermal Distribution Efficiency", 88.0],
            ["Fixed Capacity Charge Revenue", 20000000],
            ["Variable Commodity Pass-Through Revenue", 80000000],
            ["Total Revenue", 100000000],
            ["Fixed Capacity Share (%)", 60.0], // LIES: actual is 20%!
            ["Fuel Pass-Through Share", 90.0],
            ["Total OpEx", 80000000],
            ["Project EBITDA", 20000000],
            ["EBITDA Margin (%)", 45.0], // LIES: actual is 20%!
            ["CFADS", 18000000],
            ["Total Project CapEx", 200000000],
            ["Senior Debt", 120000000],
            ["Annual Debt Service", 12000000],
            ["DSRA Balance", 1000000], // Actual DSRA = 1.0 mo!
            ["DSRA (months)", 6.0], // LIES: actual is 1.0 mo!
          ],
        },
        {
          name: "Customers_Summary",
          rows: [
            ["Customer", "Credit Rating", "Annual Revenue", "Share (%)"],
            ["Metro General", "AA", 30000000, 0.30],
            ["Private Co", "NR", 70000000, 0.70],
          ],
        },
        {
          name: "Customers_Detail",
          rows: [
            ["Customer", "Credit Rating", "Annual Revenue", "Share (%)"],
            ["Metro General", "AA", 30000000, 0.30], // Duplicate across tabs!
            ["Private Co", "NR", 70000000, 0.70],
          ],
        },
      ]),
      "rt198_ties.xlsx",
    );
    const repFake = runDistrictEnergyAuditFromXlsx(wbFake);
    expect(repFake.checks.find((c) => c.id === "DIST-02B")?.status).toBe("FAIL");
    expect(repFake.checks.find((c) => c.id === "DIST-03")?.status).toBe("FAIL");
    expect(repFake.checks.find((c) => c.id === "DIST-05")?.status).toBe("FAIL");
    expect(repFake.metrics.chilledWaterCapacityTons).toBe(500);
    expect(repFake.customers.length).toBe(2); // Deduplicated across tabs!
    expect(repFake.metrics.igCustomerSharePct).toBeCloseTo(30.0, 1);

    // Exporter Unrated for NR
    const expBytes = exportDistrictEnergyAuditXlsx(repFake);
    const expWb = await parseXlsxBytes(expBytes, "exp_nr.xlsx");
    const custSheet = expWb.sheets[1]!;
    expect(custSheet.cells.get("D4")?.cachedValue).toBe("Unrated");
    expect(formatDistrictEnergyAuditMarkdown(repFake)).toContain("| NR | Unrated |");

    // 2. Non-district workbook with formula error MUST remain INCOMPLETE + exporter B14 literal "INCOMPLETE"
    const unrelatedErr = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "SaaS_Cohort",
          rows: [
            ["SaaS ARR Metrics", "FY 2026"],
            ["Broken", { formula: "=1/0" }],
          ],
        },
      ]),
      "unrelated.xlsx",
    );
    const repUnrel = runDistrictEnergyAuditFromXlsx(unrelatedErr);
    expect(repUnrel.overallStatus).toBe("INCOMPLETE");
    const expInc = await parseXlsxBytes(exportDistrictEnergyAuditXlsx(repUnrel), "exp_inc.xlsx");
    expect(expInc.sheets[0]!.cells.get("B14")?.cachedValue).toBe("INCOMPLETE");
    expect(expInc.sheets[0]!.cells.get("B14")?.formula).toBeUndefined();

    // 3. Negative EBITDA/CFADS must NOT trip DIST-NEG
    const negEbitdaWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "District_Energy",
          rows: [
            ["District Energy Distressed Model (USD)", "FY 2026"],
            ["Central Plant Availability", 98.0],
            ["Total Revenue", 20000000],
            ["Total OpEx", 25000000],
            ["Project EBITDA", -5000000],
            ["CFADS", -6000000],
          ],
        },
      ]),
      "distressed.xlsx",
    );
    const repDist = runDistrictEnergyAuditFromXlsx(negEbitdaWb);
    expect(repDist.checks.find((c) => c.id === "DIST-NEG")).toBeUndefined();
  });

  test("RT198-08: PDF customer table preserves 'Hospital A' / 'Building C' names without turning letters into ratings & converts MWh even with K/M suffix", () => {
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
      fileName: "district_cust.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 1,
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
          title: "District Energy Customer Schedule",
          bannerScale: 1n,
          headers: ["Customer", "Annual Load (MWh)", "Annual Revenue", "Share (%)"],
          rows: [
            {
              rowIndex: 0,
              label: "Hospital A",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mk(0, 1, "Hospital A", "Annual Load (MWh)", "100K"),
                mk(0, 2, "Hospital A", "Annual Revenue", "10,000,000"),
                mk(0, 3, "Hospital A", "Share (%)", "50%"),
              ],
            },
            {
              rowIndex: 1,
              label: "Building C (AA-)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mk(1, 1, "Building C (AA-)", "Annual Load (MWh)", "100K"),
                mk(1, 2, "Building C (AA-)", "Annual Revenue", "10,000,000"),
                mk(1, 3, "Building C (AA-)", "Share (%)", "50%"),
              ],
            },
          ],
        },
      ],
    };
    const rep = runDistrictEnergyAuditFromPdf(pdf);
    expect(rep.customers.length).toBe(2);
    expect(rep.customers[0]!.customer).toBe("Hospital A");
    expect(rep.customers[0]!.creditRating).toBeUndefined();
    expect(rep.customers[0]!.annualThermalMmbtu).toBeCloseTo(341214.2, 0);
    expect(rep.customers[1]!.customer).toBe("Building C");
    expect(rep.customers[1]!.creditRating).toBe("AA-");
    expect(rep.customers[1]!.isInvestmentGrade).toBe(true);
  });

  test("RT198-12 + RT198-13 + RT198-14 + RT198-15: COM.MICROSOFT.* overflow #NUM!, union ref parity, INDEX(non_ref_matrix) slicing & clean scalar errors", () => {
    const grid: Record<string, number | string | boolean | null> = {
      A1: 10, A2: 20, B1: 20, B2: 30,
    };
    const ctx: EvalContext = {
      currentSheet: "Sheet1",
      getCellValue: (_sh, col, row) => {
        const key = `${String.fromCharCode(64 + col)}${row}`;
        return { status: "OK", value: grid[key] ?? null };
      },
    };
    // RT198-12: "1e309" -> #NUM! (not #VALUE!)
    expect(evaluateFormula('=COM.MICROSOFT.PERCENTRANK("1e309",1)', ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula('=COM.MICROSOFT.MODE("1e309",1,1)', ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });

    // RT198-13: Union refs in MODE succeed; in PERCENTRANK return #VALUE! (not UNSUPPORTED)
    expect(evaluateFormula("=COM.MICROSOFT.MODE((A1:A2,B1:B2))", ctx)).toEqual({ status: "OK", value: 20 });
    expect(evaluateFormula("=COM.MICROSOFT.PERCENTRANK((A1:A2,B1:B2),20)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // RT198-14: INDEX(VSTACK(...), r, c) & INDEX({1,100}, 1, 1) slice properly & #REF! out-of-bounds
    expect(evaluateFormula("=COM.MICROSOFT.AVERAGEA(INDEX(VSTACK(1,100),1,1))", ctx)).toEqual({ status: "OK", value: 1 });
    expect(evaluateFormula("=COM.MICROSOFT.SUMXMY2(INDEX(VSTACK(1,2),1,1),1)", ctx)).toEqual({ status: "OK", value: 0 });
    expect(evaluateFormula("=COM.MICROSOFT.MAXA(INDEX(HSTACK(1,100),1,1))", ctx)).toEqual({ status: "OK", value: 1 });
    expect(evaluateFormula("=COM.MICROSOFT.MAXA(INDEX(VSTACK(1,100),5,1))", ctx)).toEqual({ status: "ERROR", errorCode: "#REF!" });

    // RT198-15: Clean UNSUPPORTED / ERROR on PERCENTRANK scalar args (no matrix/values leaks)
    const errRes = evaluateFormula("=COM.MICROSOFT.PERCENTRANK(A1:A2,1/0)", ctx);
    expect(errRes).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect("values" in errRes).toBe(false);
    expect("matrix" in errRes).toBe(false);
  });
});
