import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  formatLeoSpaceInfraAuditMarkdown,
  parseFinancialNumber,
  runLeoSpaceInfraAuditFromPdf,
  runLeoSpaceInfraAuditFromXlsx,
  type PdfExtractionResult,
  type PdfNumericCell,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportLeoSpaceInfraAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v21.4.0 Institutional LEO Satellite, Ground-Station & Space-Comms Infrastructure Engine (#89)", () => {
  test("1. Healthy Telesat Lightspeed / LEO Constellation Project-Finance model passes all checks cleanly (100/100 A+)", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "LEO_Space_Model",
        rows: [
          ["Telesat Lightspeed LEO Satellite Constellation Project Finance Model (USD)", "FY 2026"],
          ["Active In-Orbit Satellites", 198],
          ["Usable Constellation Capacity", 15000, "Gbps"],
          ["Contracted Capacity", 11250, "Gbps"],
          ["Capacity Fill-Rate", { formula: "=B4/B3", value: 0.75 }],
          ["Gateway SLA Availability", 0.998],
          ["Satellite Design Useful Life", 10.5, "yrs"],
          ["Active Subscribers", 200000],
          ["Monthly ARPU", 75],
          ["Contracted Wholesale Backlog Share", 0.78],
          ["Maritime & Aviation Revenue", 260000000],
          ["Government & Defense Revenue", 240000000],
          ["Telecom Backhaul Revenue", 120000000],
          ["Enterprise Broadband Revenue", 180000000],
          ["Total Space-Comms Revenue", { formula: "=SUM(B11:B14)", value: 800000000 }],
          ["Ground Gateway & TT&C OpEx", 130000000],
          ["In-Orbit Insurance Expense", 60000000],
          ["Bandwidth & Sales OpEx", 90000000],
          ["G&A Expense", 40000000],
          ["Total OpEx", { formula: "=SUM(B16:B19)", value: 320000000 }],
          ["Project EBITDA", { formula: "=B15-B20", value: 480000000 }],
          ["Satellite Replacement Reserve", 70000000],
          ["Cash Taxes", 40000000],
          ["CFADS", { formula: "=B21-B22-B23", value: 370000000 }],
          ["Satellite Manufacturing CapEx", 1800000000],
          ["Launch Vehicle CapEx", 850000000],
          ["Ground Gateway CapEx", 350000000],
          ["Total Project CapEx", { formula: "=SUM(B25:B27)", value: 3000000000 }],
          ["Senior Debt", 1650000000],
          ["Annual Debt Service", 220000000],
          ["Project LLCR", 1.85],
          ["DSRA Balance", 125000000],
          ["ITU Spectrum License Life", 15, "yrs"],
          ["Senior Debt Tenor", 10, "yrs"],
          ["Wholesale Offtake WALT", 8.5, "yrs"],
          [],
          ["Anchor Offtaker", "Credit Rating", "Contracted Gbps", "Annual Revenue", "Share (%)"],
          ["US Space Force PLEO Program", "AA+", 3375, 240000000, 0.30],
          ["Delta Air Lines Connectivity", "BBB-", 2812.5, 200000000, 0.25],
          ["Maersk Global Maritime Fleet", "BBB+", 2812.5, 200000000, 0.25],
          ["Vodafone Rural Backhaul", "BBB", 2250, 160000000, 0.20],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(xlsxBytes, "telesat_lightspeed_leo.xlsx");
    const rep = runLeoSpaceInfraAuditFromXlsx(wb);

    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.watchCount).toBe(0);
    expect(rep.metrics.leoScore).toBe(100);
    expect(rep.metrics.leoGrade).toBe("A+");
    expect(rep.metrics.constellationType).toBe("LEO_BROADBAND");
    expect(rep.metrics.capacityFillRatePct).toBeCloseTo(75.0, 2);
    expect(rep.metrics.ebitdaMarginPct).toBeCloseTo(60.0, 2);
    expect(rep.metrics.ltcPct).toBeCloseTo(55.0, 2);
    expect(rep.metrics.dscr).toBeCloseTo(370 / 220, 3);
    expect(rep.metrics.dsraMonths).toBeCloseTo((125 / 220) * 12, 2);
    expect(rep.metrics.igOfftakerSharePct).toBeCloseTo(100, 1);
    expect(rep.offtakers.length).toBe(4);
  });

  test("2. Stressed LEO model catches low fill-rate, SLA breach, short satellite life, rev tie break, high LTC, DSCR breach, spectrum tail risk, negatives & formula errors", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "LEO_Stressed",
        rows: [
          ["Stressed LEO Broadband Constellation (USD)", "FY 2026"],
          ["Active In-Orbit Satellites", 120],
          ["Usable Constellation Capacity", 10000],
          ["Contracted Capacity", 2800],
          ["Gateway SLA Availability", 96.5],
          ["Satellite Design Useful Life", 3.2],
          ["Contracted Wholesale Backlog Share", 22.0],
          ["Maritime & Aviation Revenue", 90000000],
          ["Government & Defense Revenue", 50000000],
          ["Total Space-Comms Revenue", 200000000],
          ["Total OpEx", 170000000],
          ["Project EBITDA", 30000000],
          ["CFADS", 22000000],
          ["Total Project CapEx", 1000000000],
          ["Senior Debt", 820000000],
          ["Annual Debt Service", 95000000],
          ["Project LLCR", 0.95],
          ["DSRA Balance", 12000000],
          ["ITU Spectrum License Life", 6],
          ["Senior Debt Tenor", 10],
          ["Wholesale Offtake WALT", 2.0],
          ["IG Offtaker Share", 25.0],
          ["Launch Vehicle CapEx", -5000000],
          ["Broken Formula", { formula: "=1/0" }],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(xlsxBytes, "stressed_leo.xlsx");
    const rep = runLeoSpaceInfraAuditFromXlsx(wb);

    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "LEO-01")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "LEO-02")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "LEO-02B")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "LEO-03")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "LEO-04")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "LEO-05")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "LEO-06")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "LEO-07")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "LEO-NEG")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "LEO-INTEGRITY")?.status).toBe("FAIL");
  });

  test("3. PDF extraction with Tbps->Gbps & months->yrs conversion, EUR currency, offtaker schedule & Markdown memo", () => {
    const mk = (rowIndex: number, colIndex: number, rowLabel: string, colHeader: string, rawText: string): PdfNumericCell => ({
      id: `leo-${rowIndex}-${colIndex}`,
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
      ["Active In-Orbit Satellites", "630"],
      ["Usable Constellation Capacity (Tbps)", "12"],
      ["Contracted Capacity (Tbps)", "9"],
      ["Gateway SLA Availability", "99.7%"],
      ["Satellite Useful Life (months)", "120"],
      ["Contracted Wholesale Backlog Share", "74.0%"],
      ["Maritime & Aviation Revenue", "€200,000,000"],
      ["Government & Defense Revenue", "€300,000,000"],
      ["Total Space-Comms Revenue", "€500,000,000"],
      ["Total OpEx", "€210,000,000"],
      ["Project EBITDA", "€290,000,000"],
      ["CFADS", "€230,000,000"],
      ["Total Project CapEx", "€2,000,000,000"],
      ["Senior Debt", "€1,100,000,000"],
      ["Annual Debt Service", "€145,000,000"],
      ["DSRA Balance", "€85,000,000"],
      ["ITU Spectrum License Life (months)", "180"],
      ["Senior Debt Tenor (months)", "120"],
      ["Wholesale Offtake WALT (months)", "96"],
    ];

    const pdf: PdfExtractionResult = {
      fileName: "eutelsat_oneweb_leo.pdf",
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
          title: "Eutelsat OneWeb LEO Satellite Constellation Project (EUR)",
          bannerScale: 1n,
          bannerText: "FY 2026 Financial Summary (EUR)",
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
          title: "Anchor Offtaker Backlog Schedule",
          bannerScale: 1n,
          headers: ["Offtaker", "Contracted Gbps", "Annual Revenue", "Share (%)"],
          rows: [
            {
              rowIndex: 0,
              label: "French Ministry of Armed Forces (AA-)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mk(0, 1, "French Ministry of Armed Forces (AA-)", "Contracted Gbps", "3,150"),
                mk(0, 2, "French Ministry of Armed Forces (AA-)", "Annual Revenue", "175,000,000"),
                mk(0, 3, "French Ministry of Armed Forces (AA-)", "Share (%)", "35%"),
              ],
            },
            {
              rowIndex: 1,
              label: "Airbus Defence & Space (A)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mk(1, 1, "Airbus Defence & Space (A)", "Contracted Gbps", "3,150"),
                mk(1, 2, "Airbus Defence & Space (A)", "Annual Revenue", "175,000,000"),
                mk(1, 3, "Airbus Defence & Space (A)", "Share (%)", "35%"),
              ],
            },
            {
              rowIndex: 2,
              label: "Orange Wholesale Carrier (BBB+)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mk(2, 1, "Orange Wholesale Carrier (BBB+)", "Contracted Gbps", "2,700"),
                mk(2, 2, "Orange Wholesale Carrier (BBB+)", "Annual Revenue", "150,000,000"),
                mk(2, 3, "Orange Wholesale Carrier (BBB+)", "Share (%)", "30%"),
              ],
            },
          ],
        },
      ],
    };

    const rep = runLeoSpaceInfraAuditFromPdf(pdf);
    expect(rep.currency).toBe("EUR");
    expect(rep.metrics.usableCapacityGbps).toBe(12_000);
    expect(rep.metrics.contractedCapacityGbps).toBe(9_000);
    expect(rep.metrics.capacityFillRatePct).toBeCloseTo(75, 1);
    expect(rep.metrics.satelliteUsefulLifeYrs).toBeCloseTo(10, 2);
    expect(rep.metrics.spectrumLicenseLifeYrs).toBeCloseTo(15, 2);
    expect(rep.metrics.wholesaleWaltYrs).toBeCloseTo(8, 2);
    expect(rep.overallStatus).toBe("PASS");
    const md = formatLeoSpaceInfraAuditMarkdown(rep);
    expect(md).toContain("€500.00M");
    expect(md).toContain("**PASS**");
  });

  test("4. Live-formula 2-tab Excel audit export round-trips cleanly with exact COUNTA/COUNTIF/IF/SUM formulas", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "SES_O3b_mPOWER",
          rows: [
            ["SES O3b mPOWER MEO NGSO Constellation (USD)", "FY 2026"],
            ["Active In-Orbit Satellites", 13],
            ["Usable Constellation Capacity", 10000],
            ["Contracted Capacity", 7200],
            ["Gateway SLA Availability", 0.999],
            ["Satellite Design Useful Life", 12],
            ["Contracted Wholesale Backlog Share", 0.80],
            ["Maritime & Aviation Revenue", 250000000],
            ["Government & Defense Revenue", 250000000],
            ["Total Space-Comms Revenue", 500000000],
            ["Total OpEx", 200000000],
            ["Project EBITDA", 300000000],
            ["CFADS", 240000000],
            ["Total Project CapEx", 1800000000],
            ["Senior Debt", 990000000],
            ["Annual Debt Service", 145000000],
            ["DSRA Balance", 85000000],
            ["ITU Spectrum License Life", 16],
            ["Senior Debt Tenor", 11],
            ["Wholesale Offtake WALT", 8],
            ["Anchor Offtaker", "Credit Rating", "Contracted Gbps", "Annual Revenue", "Share (%)"],
            ["NATO Sovereign Comms", "AAA", 2520, 175000000, 0.35],
            ["Royal Caribbean Cruise Lines", "BBB-", 2520, 175000000, 0.35],
            ["AT&T Global Backhaul", "BBB", 2160, 150000000, 0.30],
          ],
        },
      ]),
      "ses_o3b.xlsx",
    );
    const rep = runLeoSpaceInfraAuditFromXlsx(wb);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.constellationType).toBe("MEO_NGSO");

    const exported = exportLeoSpaceInfraAuditXlsx(rep, { clientName: "SES O3b mPOWER", engagementPeriod: "FY 2026" });
    const parsed = await parseXlsxBytes(exported, "leo_audit.xlsx");
    expect(parsed.sheets.map((s) => s.name)).toEqual(["_Crossfoot_LEO_Space_Infra", "_Crossfoot_LEO_Offtakers"]);
    const s1 = parsed.sheets[0]!;
    expect(s1.cells.get("B10")?.evaluatedValue).toBe(rep.checks.length);
    expect(s1.cells.get("B11")?.evaluatedValue).toBe(rep.passCount);
    expect(s1.cells.get("B12")?.evaluatedValue).toBe(rep.watchCount);
    expect(s1.cells.get("B13")?.evaluatedValue).toBe(rep.failCount);
    expect(s1.cells.get("B14")?.evaluatedValue).toBe("PASS");
    const s2 = parsed.sheets[1]!;
    expect(s2.cells.get("E6")?.evaluatedValue).toBe(7200);
    expect(s2.cells.get("F6")?.evaluatedValue).toBe(500000000);
    expect(Number(s2.cells.get("G6")?.evaluatedValue)).toBeCloseTo(1.0, 6);
  });

  test("5. CLI 'crossfoot leospace' runs end-to-end with --json, --out-xlsx, --out-memo & --fail-on-red", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-leospace-cli-"));
    try {
      const inPath = join(dir, "model.xlsx");
      const outXlsx = join(dir, "audit.xlsx");
      const outMemo = join(dir, "memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Kuiper_LEO",
            rows: [
              ["Amazon Project Kuiper LEO Gateway Infrastructure (USD)", "FY 2026"],
              ["Active In-Orbit Satellites", 1600],
              ["Usable Constellation Capacity", 40000],
              ["Contracted Capacity", 28000],
              ["Gateway SLA Availability", 0.997],
              ["Satellite Design Useful Life", 8.5],
              ["Contracted Wholesale Backlog Share", 0.72],
              ["Telecom Backhaul Revenue", 420000000],
              ["Enterprise Broadband Revenue", 380000000],
              ["Total Space-Comms Revenue", 800000000],
              ["Total OpEx", 350000000],
              ["Project EBITDA", 450000000],
              ["CFADS", 350000000],
              ["Total Project CapEx", 2500000000],
              ["Senior Debt", 1350000000],
              ["Annual Debt Service", 210000000],
              ["DSRA Balance", 120000000],
              ["ITU Spectrum License Life", 15],
              ["Senior Debt Tenor", 10],
              ["Wholesale Offtake WALT", 8],
              ["IG Offtaker Share", 0.85],
              ["Max Offtaker Share", 0.30],
            ],
          },
        ]),
      );

      const code = await runCli([
        "leospace",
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
      expect(memoTxt).toContain("Crossfoot Institutional LEO Satellite");
      expect(memoTxt).toContain("**PASS**");
      const parsedOut = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "audit.xlsx");
      expect(parsedOut.sheets[0]?.name).toBe("_Crossfoot_LEO_Space_Infra");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
