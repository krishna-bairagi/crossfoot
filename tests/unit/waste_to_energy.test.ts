import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  formatWasteToEnergyAuditMarkdown,
  parseFinancialNumber,
  runWasteToEnergyAuditFromPdf,
  runWasteToEnergyAuditFromXlsx,
  type PdfExtractionResult,
  type PdfNumericCell,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportWasteToEnergyAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v21.3.0 Institutional Waste-to-Energy (WtE), MSW Tipping-Fee & Thermal Recovery Engine (#88)", () => {
  test("1. Healthy Reworld / Municipal Mass-Burn EfW Concession model passes all checks cleanly (100/100 A+)", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "WtE_Model",
        rows: [
          ["Reworld Mass-Burn Municipal Waste-to-Energy (EfW) P3 Project Finance Model (USD)", "FY 2026"],
          ["Design MSW Capacity", 650000, "tpy"],
          ["Annual Waste Processed", 600000, "tpy"],
          ["Plant Utilization", { formula: "=B3/B2", value: 0.923076923 }],
          ["Boiler Availability", 0.925],
          ["Annual Net Electricity Exported", 408000, "MWh"],
          ["Power Yield per Ton", { formula: "=B6/B3", value: 0.68 }, "MWh/ton"],
          ["Average Tipping Fee per Ton", 90],
          ["Put-or-Pay Tipping Share", 0.80],
          ["Tipping-Fee Revenue", { formula: "=B3*B8", value: 54000000 }],
          ["Electricity & Steam PPA Revenue", 30000000],
          ["Metals Recovery Revenue", 4500000],
          ["Carbon & ROC Credit Revenue", 1500000],
          ["Total WtE Revenue", { formula: "=SUM(B10:B13)", value: 90000000 }],
          ["Ash Disposal Cost", 11000000],
          ["Emissions Compliance Cost", 6000000],
          ["Boiler O&M Expense", 26000000],
          ["G&A Expense", 5000000],
          ["Total OpEx", { formula: "=SUM(B15:B18)", value: 48000000 }],
          ["Project EBITDA", { formula: "=B14-B19", value: 42000000 }],
          ["Maintenance CapEx", 4000000],
          ["Cash Taxes", 3000000],
          ["CFADS", { formula: "=B20-B21-B22", value: 35000000 }],
          ["Grate & Boiler EPC CapEx", 270000000],
          ["Flue-Gas Scrubbing CapEx", 65000000],
          ["Grid & Steam Interconnect CapEx", 25000000],
          ["Total Project CapEx", { formula: "=SUM(B24:B26)", value: 360000000 }],
          ["Senior Debt", 216000000],
          ["Annual Debt Service", 22000000],
          ["Project LLCR", 1.72],
          ["DSRA Balance", 12500000],
          ["Concession Tenor", 25, "yrs"],
          ["Senior Debt Tenor", 18, "yrs"],
          ["Waste-Supply Put-or-Pay WALT", 16.5, "yrs"],
          [],
          ["Host Municipality", "Credit Rating", "Annual Tons", "Annual Tipping Revenue", "Share (%)"],
          ["City of Fairfax Waste Authority", "AAA", 210000, 18900000, 0.35],
          ["Montgomery County Solid Waste", "AA+", 180000, 16200000, 0.30],
          ["Loudoun County Sanitation", "AA", 120000, 10800000, 0.20],
          ["Arlington Municipal Services", "BBB-", 90000, 8100000, 0.15],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(xlsxBytes, "reworld_wte_pf.xlsx");
    const rep = runWasteToEnergyAuditFromXlsx(wb);

    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.watchCount).toBe(0);
    expect(rep.metrics.wteScore).toBe(100);
    expect(rep.metrics.wteGrade).toBe("A+");
    expect(rep.metrics.facilityType).toBe("MASS_BURN_GRATE");
    expect(rep.metrics.powerYieldMwhPerTon).toBeCloseTo(0.68, 3);
    expect(rep.metrics.ebitdaMarginPct).toBeCloseTo(46.667, 2);
    expect(rep.metrics.ltcPct).toBeCloseTo(60.0, 2);
    expect(rep.metrics.dscr).toBeCloseTo(35 / 22, 3);
    expect(rep.metrics.dsraMonths).toBeCloseTo((12.5 / 22) * 12, 2);
    expect(rep.metrics.igMunicipalitySharePct).toBeCloseTo(100, 1);
    expect(rep.municipalities.length).toBe(4);
  });

  test("2. Stressed WtE model catches boiler outage, unphysical yield, tipping tie break, LTC/DSCR breach, concession tail risk, negatives & formula errors", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "WtE_Stressed",
        rows: [
          ["Stressed EfW Plant (USD)", "FY 2026"],
          ["Design MSW Capacity", 500000],
          ["Annual Waste Processed", 320000],
          ["Boiler Availability", 71.0],
          ["Annual Net Electricity Exported", 450000, "MWh"],
          ["Average Tipping Fee per Ton", 65],
          ["Put-or-Pay Tipping Share", 35.0],
          ["Tipping-Fee Revenue", 20800000],
          ["Electricity & Steam PPA Revenue", 12000000],
          ["Total WtE Revenue", 40000000],
          ["Total OpEx", 35000000],
          ["Project EBITDA", 5000000],
          ["CFADS", 4000000],
          ["Total Project CapEx", 250000000],
          ["Senior Debt", 200000000],
          ["Annual Debt Service", 12000000],
          ["Project LLCR", 1.05],
          ["DSRA Balance", 1500000],
          ["Concession Tenor", 12],
          ["Senior Debt Tenor", 18],
          ["Waste-Supply Put-or-Pay WALT", 3.5],
          ["IG Municipality Share", 30.0],
          ["Ash Disposal Cost", -500000],
          ["Broken Formula", { formula: "=1/0" }],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(xlsxBytes, "stressed_wte.xlsx");
    const rep = runWasteToEnergyAuditFromXlsx(wb);

    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "WTE-01")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "WTE-02")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "WTE-02B")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "WTE-03")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "WTE-04")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "WTE-05")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "WTE-06")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "WTE-07")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "WTE-NEG")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "WTE-INTEGRITY")?.status).toBe("FAIL");
  });

  test("3. PDF extraction with ktpy->tpy & GWh->MWh conversion, GBP currency, municipal credit schedule & Markdown memo", () => {
    const mk = (rowIndex: number, colIndex: number, rowLabel: string, colHeader: string, rawText: string): PdfNumericCell => ({
      id: `wte-${rowIndex}-${colIndex}`,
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

    const kpis: Array<[string, string]> = [
      ["Design MSW Capacity (ktpy)", "400"],
      ["Annual Waste Processed (ktpy)", "380"],
      ["Boiler Availability", "93.0%"],
      ["Annual Net Electricity Exported (GWh)", "266"],
      ["Average Tipping Fee per Ton", "£105"],
      ["Put-or-Pay Tipping Share", "82.0%"],
      ["Tipping-Fee Revenue", "£39,900,000"],
      ["Electricity & Steam PPA Revenue", "£20,100,000"],
      ["Total WtE Revenue", "£60,000,000"],
      ["Total OpEx", "£33,000,000"],
      ["Project EBITDA", "£27,000,000"],
      ["CFADS", "£23,500,000"],
      ["Total Project CapEx", "£240,000,000"],
      ["Senior Debt", "£144,000,000"],
      ["Annual Debt Service", "£14,500,000"],
      ["DSRA Balance", "£8,500,000"],
      ["Concession Tenor (months)", "300"],
      ["Senior Debt Tenor (months)", "216"],
      ["Waste-Supply WALT (months)", "180"],
    ];

    const pdf: PdfExtractionResult = {
      fileName: "enfinium_uk_efw.pdf",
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
          title: "Enfinium UK Municipal Energy-from-Waste (EfW) P3 Project (GBP)",
          bannerScale: 1n,
          bannerText: "FY 2026 Financial Summary (GBP)",
          headers: ["Metric", "FY 2026"],
          rows: kpis.map(([lbl, val], idx) => ({
            rowIndex: idx,
            label: lbl,
            isSubtotal: false,
            isTotal: false,
            underlineKind: "none",
            cells: [mk(idx, 1, lbl, "FY 2026", val)],
          })),
        },
        {
          id: "t2",
          page: 1,
          title: "Host Municipality Waste-Supply Schedule",
          bannerScale: 1n,
          headers: ["Host Municipality", "Annual Tons", "Annual Tipping Revenue", "Share (%)"],
          rows: [
            {
              rowIndex: 0,
              label: "West Yorkshire Waste Authority (AA)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mk(0, 1, "West Yorkshire Waste Authority (AA)", "Annual Tons", "133,000"),
                mk(0, 2, "West Yorkshire Waste Authority (AA)", "Annual Tipping Revenue", "13,965,000"),
                mk(0, 3, "West Yorkshire Waste Authority (AA)", "Share (%)", "35%"),
              ],
            },
            {
              rowIndex: 1,
              label: "Kent County Council Waste Services (AA-)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mk(1, 1, "Kent County Council Waste Services (AA-)", "Annual Tons", "133,000"),
                mk(1, 2, "Kent County Council Waste Services (AA-)", "Annual Tipping Revenue", "13,965,000"),
                mk(1, 3, "Kent County Council Waste Services (AA-)", "Share (%)", "35%"),
              ],
            },
            {
              rowIndex: 2,
              label: "North Wales Municipal Waste Partnership (A+)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mk(2, 1, "North Wales Municipal Waste Partnership (A+)", "Annual Tons", "114,000"),
                mk(2, 2, "North Wales Municipal Waste Partnership (A+)", "Annual Tipping Revenue", "11,970,000"),
                mk(2, 3, "North Wales Municipal Waste Partnership (A+)", "Share (%)", "30%"),
              ],
            },
          ],
        },
      ],
    };

    const rep = runWasteToEnergyAuditFromPdf(pdf);
    expect(rep.currency).toBe("GBP");
    expect(rep.metrics.designCapacityTpy).toBe(400_000);
    expect(rep.metrics.annualWasteTons).toBe(380_000);
    expect(rep.metrics.annualPowerExportMwh).toBe(266_000);
    expect(rep.metrics.powerYieldMwhPerTon).toBeCloseTo(0.7, 3);
    expect(rep.metrics.concessionTenorYrs).toBeCloseTo(25, 2);
    expect(rep.metrics.wasteSupplyWaltYrs).toBeCloseTo(15, 2);
    expect(rep.overallStatus).toBe("PASS");
    const md = formatWasteToEnergyAuditMarkdown(rep);
    expect(md).toContain("£60.00M");
    expect(md).toContain("**PASS**");
  });

  test("4. Live-formula 2-tab Excel audit export round-trips cleanly with exact COUNTA/COUNTIF/IF/SUM formulas", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "EEW_EfW",
          rows: [
            ["EEW Energy from Waste Municipal CHP Concession (EUR)", "FY 2026"],
            ["Design MSW Capacity", 500000],
            ["Annual Waste Processed", 470000],
            ["Boiler Availability", 0.93],
            ["Annual Net Electricity Exported", 329000],
            ["Average Tipping Fee per Ton", 95],
            ["Put-or-Pay Tipping Share", 0.85],
            ["Tipping-Fee Revenue", 44650000],
            ["Electricity & Steam PPA Revenue", 25350000],
            ["Total WtE Revenue", 70000000],
            ["Total OpEx", 39000000],
            ["Project EBITDA", 31000000],
            ["CFADS", 27000000],
            ["Total Project CapEx", 280000000],
            ["Senior Debt", 168000000],
            ["Annual Debt Service", 16500000],
            ["DSRA Balance", 9500000],
            ["Concession Tenor", 25],
            ["Senior Debt Tenor", 18],
            ["Waste-Supply WALT", 15],
            ["Host Municipality", "Credit Rating", "Annual Tons", "Annual Tipping Revenue", "Share (%)"],
            ["City of Hamburg Waste", "AAA", 164500, 15627500, 0.35],
            ["Hanover Regional Disposal", "AA+", 164500, 15627500, 0.35],
            ["Bremen Municipal Sanitation", "AA", 141000, 13395000, 0.30],
          ],
        },
      ]),
      "eew_efw.xlsx",
    );
    const rep = runWasteToEnergyAuditFromXlsx(wb);
    expect(rep.overallStatus).toBe("PASS");

    const exported = exportWasteToEnergyAuditXlsx(rep, { clientName: "EEW Energy from Waste", engagementPeriod: "FY 2026" });
    const parsed = await parseXlsxBytes(exported, "wte_audit.xlsx");
    expect(parsed.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Waste_To_Energy", "_Crossfoot_WtE_Authorities"]);
    const s1 = parsed.sheets[0]!;
    expect(s1.cells.get("B10")?.evaluatedValue).toBe(rep.checks.length);
    expect(s1.cells.get("B11")?.evaluatedValue).toBe(rep.passCount);
    expect(s1.cells.get("B12")?.evaluatedValue).toBe(rep.watchCount);
    expect(s1.cells.get("B13")?.evaluatedValue).toBe(rep.failCount);
    expect(s1.cells.get("B14")?.evaluatedValue).toBe("PASS");
    const s2 = parsed.sheets[1]!;
    expect(s2.cells.get("E6")?.evaluatedValue).toBe(470000);
    expect(s2.cells.get("F6")?.evaluatedValue).toBe(44650000);
    expect(Number(s2.cells.get("G6")?.evaluatedValue)).toBeCloseTo(1.0, 6);
  });

  test("5. CLI 'crossfoot wte' runs end-to-end with --json, --out-xlsx, --out-memo & --fail-on-red", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-wte-cli-"));
    try {
      const inPath = join(dir, "model.xlsx");
      const outXlsx = join(dir, "audit.xlsx");
      const outMemo = join(dir, "memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Encyclis_WtE",
            rows: [
              ["Encyclis Municipal Energy-from-Waste Project (USD)", "FY 2026"],
              ["Design MSW Capacity", 420000],
              ["Annual Waste Processed", 395000],
              ["Boiler Availability", 0.92],
              ["Annual Net Electricity Exported", 276500],
              ["Average Tipping Fee per Ton", 92],
              ["Put-or-Pay Tipping Share", 0.78],
              ["Tipping-Fee Revenue", 36340000],
              ["Electricity & Steam PPA Revenue", 19660000],
              ["Total WtE Revenue", 56000000],
              ["Total OpEx", 31000000],
              ["Project EBITDA", 25000000],
              ["CFADS", 22000000],
              ["Total Project CapEx", 220000000],
              ["Senior Debt", 132000000],
              ["Annual Debt Service", 13500000],
              ["DSRA Balance", 7800000],
              ["Concession Tenor", 25],
              ["Senior Debt Tenor", 17],
              ["Waste-Supply WALT", 14],
              ["IG Municipality Share", 0.90],
              ["Max Municipality Share", 0.30],
            ],
          },
        ]),
      );

      const code = await runCli([
        "wte",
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
      expect(memoTxt).toContain("Crossfoot Institutional Waste-to-Energy");
      expect(memoTxt).toContain("**PASS**");
      const parsedOut = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "audit.xlsx");
      expect(parsedOut.sheets[0]?.name).toBe("_Crossfoot_Waste_To_Energy");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
