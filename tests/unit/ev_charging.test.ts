import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  formatEvChargingInfraAuditMarkdown,
  parseFinancialNumber,
  runEvChargingInfraAuditFromPdf,
  runEvChargingInfraAuditFromXlsx,
  type PdfExtractionResult,
  type PdfNumericCell,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportEvChargingInfraAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v21.2.0 Institutional EV DC Fast-Charging, Fleet-Depot & NEVI Infrastructure Engine (#87)", () => {
  test("1. Healthy EVgo / NEVI DCFC Corridor & Fleet Project-Finance model passes all checks cleanly (100/100 A+)", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "EV_Charging_Model",
        rows: [
          ["EVgo NEVI Corridor DC Fast-Charging Project Finance Model (USD)", "FY 2026"],
          ["Active DCFC Stalls", 1200],
          ["Nameplate Power per Stall", 350, "kW"],
          ["NEVI Network Uptime", 0.984],
          ["Stall Utilization", 0.245],
          ["kWh per Stall per Day", 360],
          ["Annual Energy Dispensed", { formula: "=B2*B6*365", value: 157680000 }, "kWh"],
          ["Retail Tariff per kWh", 0.52],
          ["Utility Cost per kWh", 0.25],
          ["Gross Margin per kWh", { formula: "=B8-B9", value: 0.27 }],
          ["Charging Session Revenue", 48000000],
          ["Fleet Subscription Revenue", 34000000],
          ["LCFS Credit Revenue", 6000000],
          ["Site-Host Media Revenue", 2000000],
          ["Total Charging Revenue", { formula: "=SUM(B11:B14)", value: 90000000 }],
          ["Utility Power & Demand Cost", 39420000],
          ["Site Lease Expense", 10580000],
          ["Charger O&M Expense", 7500000],
          ["G&A Expense", 4500000],
          ["Total OpEx", { formula: "=SUM(B16:B19)", value: 62000000 }],
          ["Project EBITDA", { formula: "=B15-B20", value: 28000000 }],
          ["Maintenance CapEx", 2500000],
          ["Cash Taxes", 1500000],
          ["CFADS", { formula: "=B21-B22-B23", value: 24000000 }],
          ["Charger Hardware CapEx", 115000000],
          ["Civil & Make-Ready CapEx", 80000000],
          ["Soft & Permitting CapEx", 15000000],
          ["Gross Project CapEx", { formula: "=SUM(B25:B27)", value: 210000000 }],
          ["NEVI & Utility Grants", 60000000],
          ["Net Project CapEx", { formula: "=B28-B29", value: 150000000 }],
          ["Senior Debt", 90000000],
          ["Senior Debt Service", 15000000],
          ["Project LLCR", 1.75],
          ["DSRA Balance", 8500000],
          ["Site Lease Tenor", 15, "yrs"],
          ["Senior Debt Tenor", 10, "yrs"],
          ["Fleet Contract WALT", 8.5, "yrs"],
          [],
          ["Site-Host Partner", "Credit Rating", "Stalls", "Annual Revenue", "Share (%)"],
          ["Pilot Flying J", "A-", 360, 27000000, 0.30],
          ["Kroger Grocery Stores", "BBB", 360, 27000000, 0.30],
          ["General Motors Fleet", "BBB-", 240, 18000000, 0.20],
          ["Whole Foods Market", "AA", 240, 18000000, 0.20],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(xlsxBytes, "evgo_nevi_pf.xlsx");
    const rep = runEvChargingInfraAuditFromXlsx(wb);

    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.watchCount).toBe(0);
    expect(rep.metrics.evScore).toBe(100);
    expect(rep.metrics.evGrade).toBe("A+");
    expect(rep.metrics.networkType).toBe("NEVI_CORRIDOR");
    expect(rep.metrics.chargingGrossMarginPct).toBeCloseTo(51.923, 2);
    expect(rep.metrics.ebitdaMarginPct).toBeCloseTo(31.111, 2);
    expect(rep.metrics.netCapexPerStall).toBeCloseTo(125000, 0);
    expect(rep.metrics.ltcPct).toBeCloseTo(60.0, 2);
    expect(rep.metrics.dscr).toBeCloseTo(1.6, 2);
    expect(rep.metrics.dsraMonths).toBeCloseTo(6.8, 2);
    expect(rep.metrics.igCounterpartySharePct).toBeCloseTo(100, 1);
    expect(rep.counterparties.length).toBe(4);
  });

  test("2. Stressed DCFC model catches NEVI uptime breach, demand-charge compression, CapEx/stall overrun, DSCR breach, lease tail risk, negatives & formula errors", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "EV_Depot",
        rows: [
          ["Stressed EV DCFC Network (USD)", "FY 2026"],
          ["Active DCFC Stalls", 200],
          ["NEVI Network Uptime", 84.0],
          ["Stall Utilization", 7.5],
          ["Retail Tariff per kWh", 0.35],
          ["Utility Cost per kWh", 0.31],
          ["Charging Session Revenue", 8000000],
          ["Fleet Subscription Revenue", 1000000],
          ["Total Revenue", 11000000],
          ["Total OpEx", 10200000],
          ["Project EBITDA", 800000],
          ["CFADS", 600000],
          ["Gross Project CapEx", 60000000],
          ["NEVI Grants", 5000000],
          ["Net Project CapEx", 55000000],
          ["Senior Debt", 44000000],
          ["Annual Debt Service", 3000000],
          ["Project LLCR", 1.02],
          ["DSRA Balance", 400000],
          ["Site Lease Tenor", 6],
          ["Senior Debt Tenor", 10],
          ["Fleet Contract WALT", 2.0],
          ["IG Partner Share", 25.0],
          ["Charger Hardware CapEx", -1000000],
          ["Broken Formula", { formula: "=1/0" }],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(xlsxBytes, "stressed_dcfc.xlsx");
    const rep = runEvChargingInfraAuditFromXlsx(wb);

    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "EVCH-01")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "EVCH-02")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "EVCH-02B")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "EVCH-03")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "EVCH-04")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "EVCH-05")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "EVCH-06")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "EVCH-07")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "EVCH-NEG")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "EVCH-INTEGRITY")?.status).toBe("FAIL");
  });

  test("3. PDF extraction with GWh->kWh conversion, EUR currency, partner credit schedule & Markdown memo", () => {
    const mk = (rowIndex: number, colIndex: number, rowLabel: string, colHeader: string, rawText: string): PdfNumericCell => ({
      id: `ev-${rowIndex}-${colIndex}`,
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
      ["Active DCFC Stalls", "800"],
      ["NEVI Network Uptime", "98.8%"],
      ["Stall Utilization", "22.0%"],
      ["Annual Energy Dispensed (GWh)", "105"],
      ["Retail Tariff per kWh", "€0.58"],
      ["Utility Cost per kWh", "€0.27"],
      ["Charging Session Revenue", "€36,000,000"],
      ["Fleet Subscription Revenue", "€24,000,000"],
      ["Total Revenue", "€60,000,000"],
      ["Total OpEx", "€40,000,000"],
      ["Project EBITDA", "€20,000,000"],
      ["CFADS", "€18,000,000"],
      ["Net Project CapEx", "€110,000,000"],
      ["Senior Debt", "€66,000,000"],
      ["Annual Debt Service", "€11,000,000"],
      ["DSRA Balance", "€6,000,000"],
      ["Site Lease Tenor (months)", "180"],
      ["Senior Debt Tenor (months)", "120"],
      ["Fleet Contract WALT (months)", "108"],
    ];

    const pdf: PdfExtractionResult = {
      fileName: "fastned_eu_dcfc.pdf",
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
          title: "Fastned European Highway DC Fast-Charging Network (EUR)",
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
          title: "Site-Host & Fleet Partner Schedule",
          bannerScale: 1n,
          headers: ["Site-Host Partner", "Stalls", "Annual Revenue", "Share (%)"],
          rows: [
            {
              rowIndex: 0,
              label: "Rijkswaterstaat Highway Concessions (AAA)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mk(0, 1, "Rijkswaterstaat Highway Concessions (AAA)", "Stalls", "280"),
                mk(0, 2, "Rijkswaterstaat Highway Concessions (AAA)", "Annual Revenue", "21,000,000"),
                mk(0, 3, "Rijkswaterstaat Highway Concessions (AAA)", "Share (%)", "35%"),
              ],
            },
            {
              rowIndex: 1,
              label: "DHL Fleet Electrification (A-)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mk(1, 1, "DHL Fleet Electrification (A-)", "Stalls", "280"),
                mk(1, 2, "DHL Fleet Electrification (A-)", "Annual Revenue", "21,000,000"),
                mk(1, 3, "DHL Fleet Electrification (A-)", "Share (%)", "35%"),
              ],
            },
            {
              rowIndex: 2,
              label: "Autobahn GmbH Service Areas (AAA)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mk(2, 1, "Autobahn GmbH Service Areas (AAA)", "Stalls", "240"),
                mk(2, 2, "Autobahn GmbH Service Areas (AAA)", "Annual Revenue", "18,000,000"),
                mk(2, 3, "Autobahn GmbH Service Areas (AAA)", "Share (%)", "30%"),
              ],
            },
          ],
        },
      ],
    };

    const rep = runEvChargingInfraAuditFromPdf(pdf);
    expect(rep.currency).toBe("EUR");
    expect(rep.metrics.annualKwhDispensed).toBe(105_000_000);
    expect(rep.metrics.siteLeaseTenorYrs).toBeCloseTo(15, 2);
    expect(rep.metrics.fleetContractWaltYrs).toBeCloseTo(9, 2);
    expect(rep.overallStatus).toBe("PASS");
    const md = formatEvChargingInfraAuditMarkdown(rep);
    expect(md).toContain("€60.00M");
    expect(md).toContain("**PASS**");
  });

  test("4. Live-formula 2-tab Excel audit export round-trips cleanly with exact COUNTA/COUNTIF/IF/SUM formulas", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Fleet_Depot",
          rows: [
            ["Heavy-Duty EV Fleet Depot Electrification (USD)", "FY 2026"],
            ["Active DCFC Stalls", 400],
            ["NEVI Network Uptime", 0.99],
            ["Stall Utilization", 0.30],
            ["Retail Tariff per kWh", 0.48],
            ["Utility Cost per kWh", 0.22],
            ["Charging Session Revenue", 18000000],
            ["Fleet Subscription Revenue", 22000000],
            ["Total Revenue", 40000000],
            ["Total OpEx", 26000000],
            ["Project EBITDA", 14000000],
            ["CFADS", 12500000],
            ["Net Project CapEx", 52000000],
            ["Senior Debt", 31200000],
            ["Annual Debt Service", 7500000],
            ["DSRA Balance", 4200000],
            ["Site Lease Tenor", 15],
            ["Senior Debt Tenor", 10],
            ["Fleet Contract WALT", 10],
            ["Site-Host Partner", "Credit Rating", "Stalls", "Annual Revenue", "Share (%)"],
            ["UPS Regional Freight", "A", 140, 14000000, 0.35],
            ["FedEx Ground Depot", "BBB", 140, 14000000, 0.35],
            ["Amazon Last-Mile Hub", "AA", 120, 12000000, 0.30],
          ],
        },
      ]),
      "fleet_depot.xlsx",
    );
    const rep = runEvChargingInfraAuditFromXlsx(wb);
    expect(rep.overallStatus).toBe("PASS");

    const exported = exportEvChargingInfraAuditXlsx(rep, { clientName: "TeraWatt Fleet Depot", engagementPeriod: "FY 2026" });
    const parsed = await parseXlsxBytes(exported, "ev_audit.xlsx");
    expect(parsed.sheets.map((s) => s.name)).toEqual(["_Crossfoot_EV_Charging", "_Crossfoot_EV_Counterparties"]);
    const s1 = parsed.sheets[0]!;
    expect(s1.cells.get("B10")?.evaluatedValue).toBe(rep.checks.length);
    expect(s1.cells.get("B11")?.evaluatedValue).toBe(rep.passCount);
    expect(s1.cells.get("B12")?.evaluatedValue).toBe(rep.watchCount);
    expect(s1.cells.get("B13")?.evaluatedValue).toBe(rep.failCount);
    expect(s1.cells.get("B14")?.evaluatedValue).toBe("PASS");
    const s2 = parsed.sheets[1]!;
    expect(s2.cells.get("E6")?.evaluatedValue).toBe(400);
    expect(s2.cells.get("F6")?.evaluatedValue).toBe(40000000);
    expect(Number(s2.cells.get("G6")?.evaluatedValue)).toBeCloseTo(1.0, 6);
  });

  test("5. CLI 'crossfoot evcharge' runs end-to-end with --json, --out-xlsx, --out-memo & --fail-on-red", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-evcharge-cli-"));
    try {
      const inPath = join(dir, "model.xlsx");
      const outXlsx = join(dir, "audit.xlsx");
      const outMemo = join(dir, "memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "IONNA_DCFC",
            rows: [
              ["IONNA OEM JV DC Fast-Charging Network (USD)", "FY 2026"],
              ["Active DCFC Stalls", 500],
              ["NEVI Network Uptime", 0.985],
              ["Stall Utilization", 0.25],
              ["Retail Tariff per kWh", 0.50],
              ["Utility Cost per kWh", 0.24],
              ["Charging Session Revenue", 25000000],
              ["Fleet Subscription Revenue", 20000000],
              ["Total Revenue", 45000000],
              ["Total OpEx", 30000000],
              ["Project EBITDA", 15000000],
              ["CFADS", 13500000],
              ["Net Project CapEx", 65000000],
              ["Senior Debt", 39000000],
              ["Annual Debt Service", 8500000],
              ["DSRA Balance", 4800000],
              ["Site Lease Tenor", 15],
              ["Senior Debt Tenor", 10],
              ["Fleet Contract WALT", 9],
              ["IG Partner Share", 0.85],
              ["Max Partner Share", 0.25],
            ],
          },
        ]),
      );

      const code = await runCli([
        "evcharge",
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
      expect(memoTxt).toContain("Crossfoot Institutional EV DC Fast-Charging");
      expect(memoTxt).toContain("**PASS**");
      const parsedOut = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "audit.xlsx");
      expect(parsedOut.sheets[0]?.name).toBe("_Crossfoot_EV_Charging");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
