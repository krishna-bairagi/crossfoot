import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  formatAirportInfraConcessionAuditMarkdown,
  parseFinancialNumber,
  runAirportInfraConcessionAuditFromPdf,
  runAirportInfraConcessionAuditFromXlsx,
  type PdfExtractionResult,
  type PdfNumericCell,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportAirportInfraConcessionAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v21.7.0 Institutional Commercial Airport & Passenger-Terminal PPP Concession Engine (#92)", () => {
  test("1. Healthy JFK New Terminal One / Heathrow PPP Airport Concession model passes all checks cleanly (100/100 A+)", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "Airport_PPP_Model",
        rows: [
          ["JFK New Terminal One Passenger Terminal PPP Concession Model (USD)", "FY 2026"],
          ["Terminal Design Passenger Capacity", 25000000, "PAX"],
          ["Annual Enplaned Passengers", 20000000, "PAX"],
          ["Terminal Utilization", { formula: "=B3/B2", value: 0.80 }],
          ["Contact Gates Installed", 23],
          ["Air Transport Movements", 145000],
          ["Origin-Destination Traffic Share", 0.76],
          ["Total Revenue per PAX", 45, "$/PAX"],
          ["Aeronautical Revenue", 480000000],
          ["Retail & Duty-Free Revenue", 230000000],
          ["Parking & Ground Access Revenue", 110000000],
          ["Cargo & Real Estate Revenue", 80000000],
          ["Total Airport Revenue", { formula: "=SUM(B9:B12)", value: 900000000 }],
          ["Airport Authority Concession Fee", 130000000],
          ["Terminal Operations & Security Cost", 160000000],
          ["Runway & Terminal Maintenance Expense", 70000000],
          ["G&A Expense", 40000000],
          ["Total OpEx", { formula: "=SUM(B14:B17)", value: 400000000 }],
          ["Project EBITDA", { formula: "=B13-B18", value: 500000000 }],
          ["Runway Resurfacing & Sustaining CapEx", 40000000],
          ["Cash Taxes", 30000000],
          ["CFADS", { formula: "=B19-B20-B21", value: 430000000 }],
          ["Terminal Building CapEx", 2400000000],
          ["Runway & Airside CapEx", 950000000],
          ["Baggage & Jetbridge CapEx", 650000000],
          ["Total Project CapEx", { formula: "=SUM(B23:B25)", value: 4000000000 }],
          ["Senior Debt", 2320000000],
          ["Annual Debt Service", 260000000],
          ["Project LLCR", 1.85],
          ["DSRA Balance", 155000000],
          ["Airport Concession Remaining Life", 35, "yrs"],
          ["Senior Debt Tenor", 20, "yrs"],
          ["Airline AULA WALT", 14, "yrs"],
          [],
          ["Signatory Airline", "Credit Rating", "Enplaned PAX", "Annual Revenue", "Share (%)"],
          ["Delta Air Lines Hub", "BBB-", 6000000, 270000000, 0.30],
          ["Lufthansa Group International", "BBB-", 5000000, 225000000, 0.25],
          ["Singapore Airlines Long-Haul", "A-", 5000000, 225000000, 0.25],
          ["Emirates Widebody Operations", "A", 4000000, 180000000, 0.20],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(xlsxBytes, "jfk_nto_airport.xlsx");
    const rep = runAirportInfraConcessionAuditFromXlsx(wb);

    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.watchCount).toBe(0);
    expect(rep.metrics.airportScore).toBe(100);
    expect(rep.metrics.airportGrade).toBe("A+");
    expect(rep.metrics.hubType).toBe("PASSENGER_TERMINAL_PPP");
    expect(rep.metrics.designCapacityPax).toBe(25_000_000);
    expect(rep.metrics.annualPassengers).toBe(20_000_000);
    expect(rep.metrics.terminalUtilizationPct).toBeCloseTo(80.0, 2);
    expect(rep.metrics.nonAeroSharePct).toBeCloseTo((420 / 900) * 100, 2);
    expect(rep.metrics.ebitdaMarginPct).toBeCloseTo((500 / 900) * 100, 2);
    expect(rep.metrics.ltcPct).toBeCloseTo(58.0, 2);
    expect(rep.metrics.dscr).toBeCloseTo(430 / 260, 3);
    expect(rep.metrics.dsraMonths).toBeCloseTo((155 / 260) * 12, 2);
    expect(rep.metrics.igCarrierSharePct).toBeCloseTo(100, 1);
    expect(rep.carriers.length).toBe(4);
  });

  test("2. Stressed airport model catches low util, low O&D, low non-aero, rev tie break, high LTC, DSCR breach, concession tail risk, negatives & formula errors", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "Airport_Stressed",
        rows: [
          ["Stressed Commercial Airport Concession (USD)", "FY 2026"],
          ["Terminal Design Passenger Capacity", 20000000],
          ["Annual Enplaned Passengers", 7000000],
          ["Origin-Destination Traffic Share", 22.0],
          ["Non-Aeronautical Commercial Share", 14.0],
          ["Aeronautical Revenue", 180000000],
          ["Retail & Duty-Free Revenue", 30000000],
          ["Total Airport Revenue", 260000000],
          ["Total OpEx", 200000000],
          ["Project EBITDA", 60000000],
          ["CFADS", 45000000],
          ["Total Project CapEx", 1500000000],
          ["Senior Debt", 1230000000],
          ["Annual Debt Service", 90000000],
          ["Project LLCR", 0.92],
          ["DSRA Balance", 12000000],
          ["Airport Concession Remaining Life", 14],
          ["Senior Debt Tenor", 20],
          ["Airline AULA WALT", 2.0],
          ["IG Carrier Share", 20.0],
          ["Runway & Airside CapEx", -8000000],
          ["Broken Formula", { formula: "=1/0" }],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(xlsxBytes, "stressed_airport.xlsx");
    const rep = runAirportInfraConcessionAuditFromXlsx(wb);

    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "APT-01")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "APT-02")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "APT-02B")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "APT-03")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "APT-04")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "APT-05")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "APT-06")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "APT-07")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "APT-NEG")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "APT-INTEGRITY")?.status).toBe("FAIL");
  });

  test("3. PDF extraction with MPPA & months->yrs conversion, EUR currency, carrier schedule & Markdown memo", () => {
    const mk = (rowIndex: number, colIndex: number, rowLabel: string, colHeader: string, rawText: string): PdfNumericCell => ({
      id: `apt-${rowIndex}-${colIndex}`,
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
      ["Terminal Design Capacity (MPPA)", "75.0"],
      ["Annual Passengers (MPPA)", "60.0"],
      ["Origin-Destination Traffic Share", "68.0%"],
      ["Aeronautical Revenue", "EUR 900,000,000"],
      ["Retail & Duty-Free Revenue", "EUR 450,000,000"],
      ["Parking & Ground Access Revenue", "EUR 150,000,000"],
      ["Total Airport Revenue", "EUR 1,500,000,000"],
      ["Total OpEx", "EUR 660,000,000"],
      ["Project EBITDA", "EUR 840,000,000"],
      ["CFADS", "EUR 720,000,000"],
      ["Total Project CapEx", "EUR 6,000,000,000"],
      ["Senior Debt", "EUR 3,400,000,000"],
      ["Annual Debt Service", "EUR 420,000,000"],
      ["DSRA Balance", "EUR 260,000,000"],
      ["Airport Concession Remaining Life (months)", "420"],
      ["Senior Debt Tenor (months)", "240"],
      ["Airline AULA WALT (months)", "144"],
    ];

    const pdf: PdfExtractionResult = {
      fileName: "aena_madrid_barajas_airport.pdf",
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
          title: "Aena Madrid-Barajas Commercial Airport Concession (EUR)",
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
          title: "Signatory Airline Schedule",
          bannerScale: 1n,
          headers: ["Signatory Airline", "Enplaned PAX (MPPA)", "Annual Revenue", "Share (%)"],
          rows: [
            {
              rowIndex: 0,
              label: "Iberia IAG Group (BBB-)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mk(0, 1, "Iberia IAG Group (BBB-)", "Enplaned PAX (MPPA)", "21.0"),
                mk(0, 2, "Iberia IAG Group (BBB-)", "Annual Revenue", "525,000,000"),
                mk(0, 3, "Iberia IAG Group (BBB-)", "Share (%)", "35%"),
              ],
            },
            {
              rowIndex: 1,
              label: "Ryanair DAC Europe (BBB+)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mk(1, 1, "Ryanair DAC Europe (BBB+)", "Enplaned PAX (MPPA)", "21.0"),
                mk(1, 2, "Ryanair DAC Europe (BBB+)", "Annual Revenue", "525,000,000"),
                mk(1, 3, "Ryanair DAC Europe (BBB+)", "Share (%)", "35%"),
              ],
            },
            {
              rowIndex: 2,
              label: "Lufthansa Group (BBB-)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mk(2, 1, "Lufthansa Group (BBB-)", "Enplaned PAX (MPPA)", "18.0"),
                mk(2, 2, "Lufthansa Group (BBB-)", "Annual Revenue", "450,000,000"),
                mk(2, 3, "Lufthansa Group (BBB-)", "Share (%)", "30%"),
              ],
            },
          ],
        },
      ],
    };

    const rep = runAirportInfraConcessionAuditFromPdf(pdf);
    expect(rep.currency).toBe("EUR");
    expect(rep.metrics.designCapacityPax).toBe(75_000_000);
    expect(rep.metrics.annualPassengers).toBe(60_000_000);
    expect(rep.metrics.concessionLifeYrs).toBeCloseTo(35, 2);
    expect(rep.metrics.debtTenorYrs).toBeCloseTo(20, 2);
    expect(rep.metrics.aulaWaltYrs).toBeCloseTo(12, 2);
    expect(rep.overallStatus).toBe("PASS");
    const md = formatAirportInfraConcessionAuditMarkdown(rep);
    expect(md).toContain("€1.50B");
    expect(md).toContain("**PASS**");
  });

  test("4. Live-formula 2-tab Excel audit export round-trips cleanly with exact COUNTA/COUNTIF/IF/SUM formulas", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Heathrow_Hub",
          rows: [
            ["Heathrow International Hub Airport Concession (GBP)", "FY 2026"],
            ["Terminal Design Passenger Capacity", 90000000],
            ["Annual Enplaned Passengers", 79000000],
            ["Origin-Destination Traffic Share", 0.68],
            ["Aeronautical Revenue", 1900000000],
            ["Retail & Duty-Free Revenue", 900000000],
            ["Parking & Ground Access Revenue", 400000000],
            ["Total Airport Revenue", 3200000000],
            ["Total OpEx", 1300000000],
            ["Project EBITDA", 1900000000],
            ["CFADS", 1600000000],
            ["Total Project CapEx", 16000000000],
            ["Senior Debt", 9600000000],
            ["Annual Debt Service", 980000000],
            ["DSRA Balance", 620000000],
            ["Airport Concession Remaining Life", 40],
            ["Senior Debt Tenor", 22],
            ["Airline AULA WALT", 12],
            ["Signatory Airline", "Credit Rating", "Enplaned PAX", "Annual Revenue", "Share (%)"],
            ["British Airways IAG", "BBB-", 27650000, 1120000000, 0.35],
            ["Virgin Atlantic Airways", "BB", 27650000, 1120000000, 0.35],
            ["Singapore Airlines", "A-", 23700000, 960000000, 0.30],
          ],
        },
      ]),
      "heathrow_hub.xlsx",
    );
    const rep = runAirportInfraConcessionAuditFromXlsx(wb);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.currency).toBe("GBP");
    expect(rep.metrics.hubType).toBe("INTERNATIONAL_HUB");

    const exported = exportAirportInfraConcessionAuditXlsx(rep, { clientName: "Heathrow Airport", engagementPeriod: "FY 2026" });
    const parsed = await parseXlsxBytes(exported, "airport_audit.xlsx");
    expect(parsed.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Airport_Infra", "_Crossfoot_Airport_Airlines"]);
    const s1 = parsed.sheets[0]!;
    expect(s1.cells.get("B10")?.evaluatedValue).toBe(rep.checks.length);
    expect(s1.cells.get("B11")?.evaluatedValue).toBe(rep.passCount);
    expect(s1.cells.get("B12")?.evaluatedValue).toBe(rep.watchCount);
    expect(s1.cells.get("B13")?.evaluatedValue).toBe(rep.failCount);
    expect(s1.cells.get("B14")?.evaluatedValue).toBe("PASS");
    const s2 = parsed.sheets[1]!;
    expect(s2.cells.get("E6")?.evaluatedValue).toBe(79000000);
    expect(s2.cells.get("F6")?.evaluatedValue).toBe(3200000000);
    expect(Number(s2.cells.get("G6")?.evaluatedValue)).toBeCloseTo(1.0, 6);
  });

  test("5. CLI 'crossfoot airport' runs end-to-end with --json, --out-xlsx, --out-memo & --fail-on-red", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-airport-cli-"));
    try {
      const inPath = join(dir, "model.xlsx");
      const outXlsx = join(dir, "audit.xlsx");
      const outMemo = join(dir, "memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Sydney_Airport",
            rows: [
              ["Sydney Airport O&D Gateway Concession (AUD)", "FY 2026"],
              ["Terminal Design Passenger Capacity", 50000000],
              ["Annual Enplaned Passengers", 42000000],
              ["Origin-Destination Traffic Share", 0.85],
              ["Aeronautical Revenue", 950000000],
              ["Retail & Duty-Free Revenue", 550000000],
              ["Parking & Ground Access Revenue", 250000000],
              ["Total Airport Revenue", 1750000000],
              ["Total OpEx", 650000000],
              ["Project EBITDA", 1100000000],
              ["CFADS", 940000000],
              ["Total Project CapEx", 8500000000],
              ["Senior Debt", 4930000000],
              ["Annual Debt Service", 580000000],
              ["DSRA Balance", 350000000],
              ["Airport Concession Remaining Life", 72],
              ["Senior Debt Tenor", 20],
              ["Airline AULA WALT", 10],
              ["IG Carrier Share", 0.78],
              ["Max Carrier Share", 0.36],
            ],
          },
        ]),
      );

      const code = await runCli([
        "airport",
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
      expect(memoTxt).toContain("Crossfoot Institutional Commercial Airport");
      expect(memoTxt).toContain("**PASS**");
      const parsedOut = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "audit.xlsx");
      expect(parsedOut.sheets[0]?.name).toBe("_Crossfoot_Airport_Infra");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
