import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  formatPumpedHydroLdesAuditMarkdown,
  parseFinancialNumber,
  runPumpedHydroLdesAuditFromPdf,
  runPumpedHydroLdesAuditFromXlsx,
  type PdfExtractionResult,
  type PdfNumericCell,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportPumpedHydroLdesAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot LANDMARK v21.5.0 Institutional Pumped-Storage Hydropower (PSH) & LDES Concession Engine (#90)", () => {
  test("1. Healthy Rye Development / Brookfield Goldendale PSH Project-Finance model passes all checks cleanly (100/100 A+)", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "PSH_Hydro_Model",
        rows: [
          ["Goldendale 1,200 MW Pumped-Storage Hydropower (PSH) Project Finance Model (USD)", "FY 2026"],
          ["Installed Turbine Capacity", 1200, "MW"],
          ["Storage Duration", 12, "hours"],
          ["Reservoir Energy Capacity", { formula: "=B2*B3", value: 14400 }, "MWh"],
          ["Round-Trip Efficiency", 0.80],
          ["Turbine Availability", 0.975],
          ["Hydraulic Head", 730, "m"],
          ["Annual Dispatched Generation", 1000000, "MWh"],
          ["Realized Peak/Off-Peak Spread", 55, "$/MWh"],
          ["Contracted Capacity & Tolling Share", 0.82],
          ["Capacity Market Revenue", 120000000],
          ["Ancillary & Black-Start Services Revenue", 45000000],
          ["Energy Arbitrage Revenue", 55000000],
          ["Tolling / PPA Revenue", 180000000],
          ["Total Hydro Revenue", { formula: "=SUM(B11:B14)", value: 400000000 }],
          ["Pumping Power Cost", 70000000],
          ["Turbine & Civil O&M Expense", 35000000],
          ["Water Rights & FERC License Fees", 15000000],
          ["G&A Expense", 20000000],
          ["Total OpEx", { formula: "=SUM(B16:B19)", value: 140000000 }],
          ["Project EBITDA", { formula: "=B15-B20", value: 260000000 }],
          ["Major Overhaul & Penstock Reserve", 22000000],
          ["Cash Taxes", 18000000],
          ["CFADS", { formula: "=B21-B22-B23", value: 220000000 }],
          ["Civil / Tunneling & Dam CapEx", 1400000000],
          ["Electro-Mechanical Turbine CapEx", 650000000],
          ["Grid Interconnect CapEx", 350000000],
          ["Total Project CapEx", { formula: "=SUM(B25:B27)", value: 2400000000 }],
          ["Senior Debt", 1320000000],
          ["Annual Debt Service", 135000000],
          ["Project LLCR", 1.78],
          ["DSRA Balance", 90000000],
          ["FERC License Remaining Life", 45, "yrs"],
          ["Senior Debt Tenor", 20, "yrs"],
          ["Utility Tolling / PPA WALT", 18, "yrs"],
          [],
          ["Utility Offtaker", "Credit Rating", "Contracted MW", "Annual Revenue", "Share (%)"],
          ["Bonneville Power Administration", "AA+", 360, 120000000, 0.30],
          ["Puget Sound Energy", "BBB+", 300, 100000000, 0.25],
          ["Portland General Electric", "BBB+", 300, 100000000, 0.25],
          ["PacifiCorp Utility Tolling", "BBB", 240, 80000000, 0.20],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(xlsxBytes, "goldendale_psh.xlsx");
    const rep = runPumpedHydroLdesAuditFromXlsx(wb);

    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.watchCount).toBe(0);
    expect(rep.metrics.hydroScore).toBe(100);
    expect(rep.metrics.hydroGrade).toBe("A+");
    expect(rep.metrics.facilityType).toBe("PUMPED_STORAGE_HYDRO");
    expect(rep.metrics.installedCapacityMw).toBe(1200);
    expect(rep.metrics.reservoirCapacityMwh).toBe(14400);
    expect(rep.metrics.roundTripEfficiencyPct).toBeCloseTo(80.0, 2);
    expect(rep.metrics.ebitdaMarginPct).toBeCloseTo(65.0, 2);
    expect(rep.metrics.ltcPct).toBeCloseTo(55.0, 2);
    expect(rep.metrics.dscr).toBeCloseTo(220 / 135, 3);
    expect(rep.metrics.dsraMonths).toBeCloseTo((90 / 135) * 12, 2);
    expect(rep.metrics.igOfftakerSharePct).toBeCloseTo(100, 1);
    expect(rep.offtakers.length).toBe(4);
  });

  test("2. Stressed PSH model catches low RTE, low availability, low contracted share, rev tie break, high LTC, DSCR breach, FERC tail risk, negatives & formula errors", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "PSH_Stressed",
        rows: [
          ["Stressed Pumped-Storage Hydropower Project (USD)", "FY 2026"],
          ["Installed Turbine Capacity", 600],
          ["Storage Duration", 10],
          ["Reservoir Energy Capacity", 6000],
          ["Round-Trip Efficiency", 58.0],
          ["Turbine Availability", 78.0],
          ["Contracted Capacity & Tolling Share", 30.0],
          ["Capacity Market Revenue", 30000000],
          ["Energy Arbitrage Revenue", 40000000],
          ["Total Hydro Revenue", 120000000],
          ["Total OpEx", 92000000],
          ["Project EBITDA", 28000000],
          ["CFADS", 22000000],
          ["Total Project CapEx", 1000000000],
          ["Senior Debt", 820000000],
          ["Annual Debt Service", 60000000],
          ["Project LLCR", 0.92],
          ["DSRA Balance", 8000000],
          ["FERC License Remaining Life", 12],
          ["Senior Debt Tenor", 20],
          ["Utility Tolling / PPA WALT", 3.5],
          ["IG Offtaker Share", 40.0],
          ["Civil / Tunneling & Dam CapEx", -10000000],
          ["Broken Formula", { formula: "=1/0" }],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(xlsxBytes, "stressed_psh.xlsx");
    const rep = runPumpedHydroLdesAuditFromXlsx(wb);

    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "HYD-01")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "HYD-02")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "HYD-02B")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "HYD-03")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "HYD-04")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "HYD-05")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "HYD-06")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "HYD-07")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "HYD-NEG")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "HYD-INTEGRITY")?.status).toBe("FAIL");
  });

  test("3. PDF extraction with GW->MW, GWh->MWh, ft->m & months->yrs conversion, AUD currency, offtaker schedule & Markdown memo", () => {
    const mk = (rowIndex: number, colIndex: number, rowLabel: string, colHeader: string, rawText: string): PdfNumericCell => ({
      id: `hyd-${rowIndex}-${colIndex}`,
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
      ["Installed Turbine Capacity (GW)", "2.0"],
      ["Storage Duration (hours)", "175"],
      ["Reservoir Energy Capacity (GWh)", "350"],
      ["Round-Trip Efficiency", "78.0%"],
      ["Turbine Availability", "96.8%"],
      ["Hydraulic Head (ft)", "1,640.42"],
      ["Contracted Capacity & Tolling Share", "84.0%"],
      ["Capacity Market Revenue", "AUD 220,000,000"],
      ["Tolling / PPA Revenue", "AUD 380,000,000"],
      ["Total Hydro Revenue", "AUD 600,000,000"],
      ["Total OpEx", "AUD 210,000,000"],
      ["Project EBITDA", "AUD 390,000,000"],
      ["CFADS", "AUD 340,000,000"],
      ["Total Project CapEx", "AUD 4,000,000,000"],
      ["Senior Debt", "AUD 2,200,000,000"],
      ["Annual Debt Service", "AUD 215,000,000"],
      ["DSRA Balance", "AUD 145,000,000"],
      ["Hydro Concession Remaining Life (months)", "540"],
      ["Senior Debt Tenor (months)", "240"],
      ["Utility Tolling / PPA WALT (months)", "216"],
    ];

    const pdf: PdfExtractionResult = {
      fileName: "snowy_hydro_2_psh.pdf",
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
          title: "Snowy Hydro 2.0 Pumped-Storage Hydropower Concession (AUD)",
          bannerScale: 1n,
          bannerText: "FY 2026 Financial Summary (AUD)",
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
          title: "Utility Offtaker Tolling Schedule",
          bannerScale: 1n,
          headers: ["Utility Offtaker", "Contracted MW", "Annual Revenue", "Share (%)"],
          rows: [
            {
              rowIndex: 0,
              label: "NSW EnergyCo Sovereign LTESA (AAA)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mk(0, 1, "NSW EnergyCo Sovereign LTESA (AAA)", "Contracted MW", "700"),
                mk(0, 2, "NSW EnergyCo Sovereign LTESA (AAA)", "Annual Revenue", "210,000,000"),
                mk(0, 3, "NSW EnergyCo Sovereign LTESA (AAA)", "Share (%)", "35%"),
              ],
            },
            {
              rowIndex: 1,
              label: "Origin Energy Australia (BBB)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mk(1, 1, "Origin Energy Australia (BBB)", "Contracted MW", "700"),
                mk(1, 2, "Origin Energy Australia (BBB)", "Annual Revenue", "210,000,000"),
                mk(1, 3, "Origin Energy Australia (BBB)", "Share (%)", "35%"),
              ],
            },
            {
              rowIndex: 2,
              label: "AGL Energy Wholesale (BBB-)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mk(2, 1, "AGL Energy Wholesale (BBB-)", "Contracted MW", "600"),
                mk(2, 2, "AGL Energy Wholesale (BBB-)", "Annual Revenue", "180,000,000"),
                mk(2, 3, "AGL Energy Wholesale (BBB-)", "Share (%)", "30%"),
              ],
            },
          ],
        },
      ],
    };

    const rep = runPumpedHydroLdesAuditFromPdf(pdf);
    expect(rep.currency).toBe("AUD");
    expect(rep.metrics.installedCapacityMw).toBe(2000);
    expect(rep.metrics.reservoirCapacityMwh).toBe(350_000);
    expect(rep.metrics.hydraulicHeadMeters).toBeCloseTo(500, 1);
    expect(rep.metrics.fercLicenseLifeYrs).toBeCloseTo(45, 2);
    expect(rep.metrics.debtTenorYrs).toBeCloseTo(20, 2);
    expect(rep.metrics.tollingWaltYrs).toBeCloseTo(18, 2);
    expect(rep.overallStatus).toBe("PASS");
    const md = formatPumpedHydroLdesAuditMarkdown(rep);
    expect(md).toContain("A$600.00M");
    expect(md).toContain("**PASS**");
  });

  test("4. Live-formula 2-tab Excel audit export round-trips cleanly with exact COUNTA/COUNTIF/IF/SUM formulas", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Cruachan_PSH",
          rows: [
            ["Drax Cruachan II Pumped-Storage Hydropower (GBP)", "FY 2026"],
            ["Installed Turbine Capacity", 600],
            ["Storage Duration", 12],
            ["Reservoir Energy Capacity", 7200],
            ["Round-Trip Efficiency", 0.79],
            ["Turbine Availability", 0.98],
            ["Contracted Capacity & Tolling Share", 0.85],
            ["Capacity Market Revenue", 80000000],
            ["Tolling / PPA Revenue", 120000000],
            ["Total Hydro Revenue", 200000000],
            ["Total OpEx", 70000000],
            ["Project EBITDA", 130000000],
            ["CFADS", 110000000],
            ["Total Project CapEx", 1000000000],
            ["Senior Debt", 550000000],
            ["Annual Debt Service", 68000000],
            ["DSRA Balance", 45000000],
            ["Hydro Concession Remaining Life", 40],
            ["Senior Debt Tenor", 18],
            ["Utility Tolling / PPA WALT", 16],
            ["Utility Offtaker", "Credit Rating", "Contracted MW", "Annual Revenue", "Share (%)"],
            ["UK National Grid ESO Cap-and-Floor", "AA-", 210, 70000000, 0.35],
            ["SSE Renewables Wholesale", "BBB+", 210, 70000000, 0.35],
            ["ScottishPower Utility Tolling", "BBB+", 180, 60000000, 0.30],
          ],
        },
      ]),
      "cruachan_psh.xlsx",
    );
    const rep = runPumpedHydroLdesAuditFromXlsx(wb);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.currency).toBe("GBP");

    const exported = exportPumpedHydroLdesAuditXlsx(rep, { clientName: "Drax Cruachan II", engagementPeriod: "FY 2026" });
    const parsed = await parseXlsxBytes(exported, "hydro_audit.xlsx");
    expect(parsed.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Pumped_Hydro", "_Crossfoot_Hydro_Offtakers"]);
    const s1 = parsed.sheets[0]!;
    expect(s1.cells.get("B10")?.evaluatedValue).toBe(rep.checks.length);
    expect(s1.cells.get("B11")?.evaluatedValue).toBe(rep.passCount);
    expect(s1.cells.get("B12")?.evaluatedValue).toBe(rep.watchCount);
    expect(s1.cells.get("B13")?.evaluatedValue).toBe(rep.failCount);
    expect(s1.cells.get("B14")?.evaluatedValue).toBe("PASS");
    const s2 = parsed.sheets[1]!;
    expect(s2.cells.get("E6")?.evaluatedValue).toBe(600);
    expect(s2.cells.get("F6")?.evaluatedValue).toBe(200000000);
    expect(Number(s2.cells.get("G6")?.evaluatedValue)).toBeCloseTo(1.0, 6);
  });

  test("5. CLI 'crossfoot hydro' runs end-to-end with --json, --out-xlsx, --out-memo & --fail-on-red", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-hydro-cli-"));
    try {
      const inPath = join(dir, "model.xlsx");
      const outXlsx = join(dir, "audit.xlsx");
      const outMemo = join(dir, "memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "FirstLight_Northfield",
            rows: [
              ["FirstLight Northfield Mountain Pumped-Storage Hydro (USD)", "FY 2026"],
              ["Installed Turbine Capacity", 1168],
              ["Storage Duration", 7.5],
              ["Reservoir Energy Capacity", 8760],
              ["Round-Trip Efficiency", 0.77],
              ["Turbine Availability", 0.965],
              ["Contracted Capacity & Tolling Share", 0.78],
              ["Capacity Market Revenue", 110000000],
              ["Tolling / PPA Revenue", 190000000],
              ["Total Hydro Revenue", 300000000],
              ["Total OpEx", 105000000],
              ["Project EBITDA", 195000000],
              ["CFADS", 165000000],
              ["Total Project CapEx", 1600000000],
              ["Senior Debt", 880000000],
              ["Annual Debt Service", 105000000],
              ["DSRA Balance", 65000000],
              ["FERC License Remaining Life", 40],
              ["Senior Debt Tenor", 18],
              ["Utility Tolling / PPA WALT", 15],
              ["IG Offtaker Share", 0.90],
              ["Max Offtaker Share", 0.32],
            ],
          },
        ]),
      );

      const code = await runCli([
        "hydro",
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
      expect(memoTxt).toContain("Crossfoot Institutional Pumped-Storage Hydropower");
      expect(memoTxt).toContain("**PASS**");
      const parsedOut = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "audit.xlsx");
      expect(parsedOut.sheets[0]?.name).toBe("_Crossfoot_Pumped_Hydro");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
