import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  formatDistrictEnergyAuditMarkdown,
  parseFinancialNumber,
  runDistrictEnergyAuditFromPdf,
  runDistrictEnergyAuditFromXlsx,
  type PdfExtractionResult,
  type PdfNumericCell,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportDistrictEnergyAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v21.1.0 Institutional District-Energy, CHP & Microgrid Concession Engine (#86)", () => {
  test("1. Healthy Campus P3 / CHP District-Energy model passes all checks cleanly with semver version check", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "District_Energy_Model",
        rows: [
          ["Boston Campus P3 District Energy & CHP Concession Model (USD)", "FY 2026"],
          ["Metric", "Value", "Units"],
          ["Steam Generation Capacity", 850, "MLbs/hr"],
          ["Chilled Water Capacity", 42000, "Cooling Tons"],
          ["CHP Electric Capacity", 45, "MW"],
          ["Central Plant Availability", 0.986, "%"],
          ["Thermal Distribution Efficiency", 0.892, "%"],
          ["CHP Total Efficiency", 0.815, "%"],
          ["Annual Thermal Sales", 3250000, "MMBtu"],
          ["Fixed Capacity Charge Revenue", 48000000, "USD"],
          ["Variable Commodity Pass-Through Revenue", 26000000, "USD"],
          ["CHP Electric Revenue", 10500000, "USD"],
          ["Connection Fee Revenue", 1500000, "USD"],
          ["Total District Energy Revenue", { formula: "=SUM(B10:B13)", value: 86000000 }, "USD"],
          ["Fuel Pass-Through Share", 0.94, "%"],
          ["Fuel Input Cost", 25200000, "USD"],
          ["Plant O&M Expense", 16800000, "USD"],
          ["G&A & Concession Expense", 5000000, "USD"],
          ["Total OpEx", { formula: "=SUM(B16:B18)", value: 47000000 }, "USD"],
          ["Project EBITDA", { formula: "=B14-B19", value: 39000000 }, "USD"],
          ["Maintenance CapEx", 3500000, "USD"],
          ["Cash Taxes", 1500000, "USD"],
          ["CFADS", { formula: "=B20-B21-B22", value: 34000000 }, "USD"],
          ["Central Plant CapEx", 210000000, "USD"],
          ["Thermal Piping CapEx", 145000000, "USD"],
          ["Interconnection & Metering CapEx", 25000000, "USD"],
          ["Total Project CapEx", { formula: "=SUM(B24:B26)", value: 380000000 }, "USD"],
          ["Senior Secured Debt", 228000000, "USD"],
          ["Annual Debt Service", 21250000, "USD"],
          ["Project LLCR", 1.72, "x"],
          ["DSRA Balance", 12400000, "USD"],
          ["Concession Tenor", 35, "yrs"],
          ["Senior Debt Tenor", 22, "yrs"],
          ["Customer TSA WALT", 18.5, "yrs"],
          [],
          ["Customer", "Credit Rating", "Annual Load (MMBtu)", "Annual Revenue (USD)", "Share (%)"],
          ["Massachusetts General Hospital", "AA-", 975000, 25800000, 0.30],
          ["Massachusetts Institute of Technology", "AAA", 877500, 23220000, 0.27],
          ["Boston Medical Center", "A-", 747500, 19780000, 0.23],
          ["City of Boston Municipal Buildings", "AAA", 650000, 17200000, 0.20],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(xlsxBytes, "boston_district_p3.xlsx");
    const rep = runDistrictEnergyAuditFromXlsx(wb);

    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.watchCount).toBe(0);
    expect(rep.metrics.districtScore).toBe(100);
    expect(rep.metrics.districtGrade).toBe("A+");
    expect(rep.metrics.systemType).toBe("CAMPUS_P3");
    expect(rep.metrics.fixedCapacitySharePct).toBeCloseTo(55.814, 2);
    expect(rep.metrics.ebitdaMarginPct).toBeCloseTo(45.349, 2);
    expect(rep.metrics.ltcPct).toBeCloseTo(60.0, 2);
    expect(rep.metrics.dscr).toBeCloseTo(1.6, 2);
    expect(rep.metrics.dsraMonths).toBeCloseTo(7.002, 2);
    expect(rep.metrics.igCustomerSharePct).toBeCloseTo(100, 1);
    expect(rep.metrics.maxCustomerSharePct).toBeCloseTo(30, 1);
    // Distinct Massachusetts institutions must NOT merge!
    expect(rep.customers.length).toBe(4);
    expect(new Set(rep.customers.map((c) => c.customerGroup)).size).toBe(4);
  });

  test("2. Stressed model catches thermal line loss, revenue mismatch, over-leverage, DSCR breach, concession tail risk, negative values & formula errors", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "CHP_Microgrid",
        rows: [
          ["Stressed Municipal District Energy Model (EUR)", "FY 2026"],
          ["Central Plant Availability", 88.0, "%"],
          ["Thermal Distribution Efficiency", 71.0, "%"],
          ["Thermal Line Loss", 29.0, "%"],
          ["CHP Total Efficiency", 54.0, "%"],
          ["Fixed Capacity Charge Revenue", 12000000],
          ["Variable Commodity Pass-Through Revenue", 35000000],
          ["Total Revenue", 52000000],
          ["Fuel Pass-Through Share", 60.0, "%"],
          ["Total OpEx", 44000000],
          ["Project EBITDA", 8000000],
          ["Maintenance CapEx", 2000000],
          ["CFADS", 6000000],
          ["Total Project CapEx", 100000000],
          ["Senior Debt", 82000000],
          ["Annual Debt Service", 6500000],
          ["Project LLCR", 1.05],
          ["DSRA Balance", 1000000],
          ["Concession Tenor", 12],
          ["Senior Debt Tenor", 15],
          ["Customer TSA WALT", 3.5],
          ["IG Customer Share", 35.0, "%"],
          ["Steam Capacity", -50],
          ["Broken Formula", { formula: "=1/0" }],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(xlsxBytes, "stressed_chp.xlsx");
    const rep = runDistrictEnergyAuditFromXlsx(wb);

    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.currency).toBe("EUR");
    expect(rep.checks.find((c) => c.id === "DIST-01")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "DIST-02")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "DIST-02B")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "DIST-03")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "DIST-04")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "DIST-05")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "DIST-06")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "DIST-07")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "DIST-NEG")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "DIST-INTEGRITY")?.status).toBe("FAIL");
  });

  test("3. PDF extraction with 1-based table colIndex, unit conversion (MWh -> MMBtu, months -> yrs) & non-district negation guard", () => {
    const mkCell = (rowIndex: number, colIndex: number, rowLabel: string, colHeader: string, rawText: string): PdfNumericCell => ({
      id: `c-${rowIndex}-${colIndex}`,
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

    const kpiRows: Array<[string, string]> = [
      ["Central Plant Availability", "99.1%"],
      ["Thermal Distribution Efficiency", "91.5%"],
      ["Annual Thermal Sales (MWh-th)", "500,000"],
      ["Fixed Capacity Charge Revenue", "$32,000,000"],
      ["Variable Commodity Pass-Through Revenue", "$18,000,000"],
      ["Total Revenue", "$50,000,000"],
      ["Fuel Pass-Through Share", "92%"],
      ["Total OpEx", "$26,000,000"],
      ["Project EBITDA", "$24,000,000"],
      ["Maintenance CapEx", "$2,000,000"],
      ["CFADS", "$22,000,000"],
      ["Total Project CapEx", "$220,000,000"],
      ["Senior Debt", "$130,000,000"],
      ["Annual Debt Service", "$14,000,000"],
      ["DSRA Balance", "$8,000,000"],
      ["Concession Tenor (months)", "420"],
      ["Senior Debt Tenor (months)", "240"],
      ["Customer TSA WALT (months)", "180"],
    ];

    const pdf: PdfExtractionResult = {
      fileName: "enwave_cooling_memo.pdf",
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
          title: "Enwave Deep Lake Water Cooling District Energy System (CAD)",
          bannerScale: 1n,
          bannerText: "FY 2026 Financial Summary (CAD)",
          headers: ["Metric", "FY 2026"],
          rows: kpiRows.map(([lbl, val], idx) => ({
            rowIndex: idx,
            label: lbl,
            isSubtotal: false,
            isTotal: false,
            underlineKind: "none",
            cells: [mkCell(idx, 1, lbl, "FY 2026", val)],
          })),
        },
        {
          id: "t2",
          page: 1,
          title: "Anchor Customer Schedule",
          bannerScale: 1n,
          headers: ["Customer", "Annual Revenue", "Share (%)"],
          rows: [
            {
              rowIndex: 0,
              label: "University Health Network (AA)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mkCell(0, 2, "University Health Network (AA)", "Annual Revenue", "15,000,000"),
                mkCell(0, 3, "University Health Network (AA)", "Share (%)", "30%"),
              ],
            },
            {
              rowIndex: 1,
              label: "Toronto Dominion Centre (AA-)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mkCell(1, 2, "Toronto Dominion Centre (AA-)", "Annual Revenue", "15,000,000"),
                mkCell(1, 3, "Toronto Dominion Centre (AA-)", "Share (%)", "30%"),
              ],
            },
            {
              rowIndex: 2,
              label: "City of Toronto (AA)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mkCell(2, 2, "City of Toronto (AA)", "Annual Revenue", "20,000,000"),
                mkCell(2, 3, "City of Toronto (AA)", "Share (%)", "40%"),
              ],
            },
          ],
        },
      ],
    };

    const rep = runDistrictEnergyAuditFromPdf(pdf);
    expect(rep.currency).toBe("CAD");
    expect(rep.metrics.systemType).toBe("COOLING_NETWORK");
    expect(rep.metrics.annualThermalSalesMmbtu).toBeCloseTo(1706071, 0);
    expect(rep.metrics.concessionTenorYrs).toBeCloseTo(35, 2);
    expect(rep.metrics.debtTenorYrs).toBeCloseTo(20, 2);
    expect(rep.metrics.tsaWaltYrs).toBeCloseTo(15, 2);
    expect(rep.customers.length).toBe(3);
    expect(rep.metrics.igCustomerSharePct).toBeCloseTo(100, 1);
    expect(rep.overallStatus).toBe("WATCH"); // 40% top customer > 35% default watch threshold
    expect(rep.failCount).toBe(0);
    const md = formatDistrictEnergyAuditMarkdown(rep);
    expect(md).toContain("Crossfoot Institutional District-Energy");
    expect(md).toContain("C$50.00M");
  });

  test("4. Live-formula 2-tab Excel audit export round-trips cleanly with exact COUNTA/COUNTIF/IF/SUM formulas", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "Campus_CHP",
        rows: [
          ["Campus CHP District Energy Concession (USD)", "FY 2026"],
          ["Central Plant Availability", 0.99],
          ["Thermal Distribution Efficiency", 0.90],
          ["Fixed Capacity Charge Revenue", 30000000],
          ["Variable Commodity Pass-Through Revenue", 20000000],
          ["Total Revenue", 50000000],
          ["Fuel Pass-Through Share", 0.95],
          ["Total OpEx", 28000000],
          ["Project EBITDA", 22000000],
          ["CFADS", 20000000],
          ["Total Project CapEx", 200000000],
          ["Senior Debt", 120000000],
          ["Annual Debt Service", 13000000],
          ["DSRA Balance", 7000000],
          ["Concession Tenor", 30],
          ["Senior Debt Tenor", 20],
          ["Customer TSA WALT", 15],
          ["Customer", "Credit Rating", "Annual Load (MMBtu)", "Annual Revenue", "Share (%)"],
          ["Ohio State University", "AA", 1000000, 17500000, 0.35],
          ["OSU Wexner Medical Center", "AA", 1000000, 17500000, 0.35],
          ["Columbus Municipal Plaza", "AAA", 850000, 15000000, 0.30],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(xlsxBytes, "osu_chp.xlsx");
    const rep = runDistrictEnergyAuditFromXlsx(wb);
    expect(rep.overallStatus).toBe("PASS");

    const exported = exportDistrictEnergyAuditXlsx(rep, { clientName: "Midwest Campus P3", engagementPeriod: "FY 2026" });
    const parsed = await parseXlsxBytes(exported, "district_audit.xlsx");
    expect(parsed.sheets.map((s) => s.name)).toEqual(["_Crossfoot_District_Energy", "_Crossfoot_District_Customers"]);
    const s1 = parsed.sheets[0]!;
    expect(s1.cells.get("B10")?.evaluatedValue).toBe(rep.checks.length);
    expect(s1.cells.get("B11")?.evaluatedValue).toBe(rep.passCount);
    expect(s1.cells.get("B12")?.evaluatedValue).toBe(rep.watchCount);
    expect(s1.cells.get("B13")?.evaluatedValue).toBe(rep.failCount);
    expect(s1.cells.get("B14")?.evaluatedValue).toBe("PASS");
    expect(s1.cells.get("B10")?.staleCheckStatus).toBe("OK");
    const s2 = parsed.sheets[1]!;
    expect(s2.cells.get("E6")?.evaluatedValue).toBe(2850000);
    expect(s2.cells.get("F6")?.evaluatedValue).toBe(50000000);
    expect(Number(s2.cells.get("G6")?.evaluatedValue)).toBeCloseTo(1.0, 6);
  });

  test("5. CLI 'crossfoot district' runs end-to-end with --json, --out-xlsx, --out-memo & --fail-on-red", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-district-cli-"));
    try {
      const inPath = join(dir, "model.xlsx");
      const outXlsx = join(dir, "audit.xlsx");
      const outMemo = join(dir, "memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "District_Energy",
            rows: [
              ["Vicinity District Steam & Cooling (USD)", "FY 2026"],
              ["Central Plant Availability", 0.985],
              ["Thermal Distribution Efficiency", 0.88],
              ["Fixed Capacity Charge Revenue", 40000000],
              ["Variable Commodity Pass-Through Revenue", 25000000],
              ["Total Revenue", 65000000],
              ["Fuel Pass-Through Share", 0.92],
              ["Total OpEx", 35000000],
              ["Project EBITDA", 30000000],
              ["CFADS", 27000000],
              ["Total Project CapEx", 250000000],
              ["Senior Debt", 150000000],
              ["Annual Debt Service", 18000000],
              ["DSRA Balance", 10000000],
              ["Concession Tenor", 35],
              ["Senior Debt Tenor", 20],
              ["Customer TSA WALT", 14],
              ["IG Customer Share", 0.88],
              ["Max Customer Share", 0.25],
            ],
          },
        ]),
      );

      const code = await runCli([
        "district",
        inPath,
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--json",
        "--fail-on-red",
      ]);
      expect(code).toBe(0);
      const memoTxt = readFileSync(outMemo, "utf-8");
      expect(memoTxt).toContain("Crossfoot Institutional District-Energy");
      expect(memoTxt).toContain("**PASS**");
      const parsedOut = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "audit.xlsx");
      expect(parsedOut.sheets[0]?.name).toBe("_Crossfoot_District_Energy");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
