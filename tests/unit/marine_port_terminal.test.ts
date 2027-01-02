import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  formatMarinePortTerminalAuditMarkdown,
  parseFinancialNumber,
  runMarinePortTerminalAuditFromPdf,
  runMarinePortTerminalAuditFromXlsx,
  type PdfExtractionResult,
  type PdfNumericCell,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportMarinePortTerminalAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v21.6.0 Institutional Intermodal Container-Port & Automated Marine-Terminal Concession Engine (#91)", () => {
  test("1. Healthy Port of Long Beach / APM Automated Container Terminal model passes all checks cleanly (100/100 A+)", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "Port_Terminal_Model",
        rows: [
          ["APM Terminals Pier 400 Automated Intermodal Container Terminal Concession (USD)", "FY 2026"],
          ["Design Annual Container Capacity", 3000000, "TEU"],
          ["Annual Container Throughput", 2400000, "TEU"],
          ["Terminal Utilization", { formula: "=B3/B2", value: 0.80 }],
          ["STS Quay Cranes Installed", 18],
          ["Gross Quay Crane Productivity", 34.5, "moves/hr"],
          ["Berth Draft Depth", 16.5, "m"],
          ["Quay Wall Length", 2100, "m"],
          ["Realized Handling Revenue per TEU", 150, "$/TEU"],
          ["MAG Contracted Liner Volume Share", 0.78],
          ["Container Handling Revenue", 360000000],
          ["Storage & Demurrage Revenue", 90000000],
          ["Reefer & Value-Added Services Revenue", 60000000],
          ["Marine & Berth Services Revenue", 50000000],
          ["Total Terminal Revenue", { formula: "=SUM(B11:B14)", value: 560000000 }],
          ["Port Authority Concession Royalty Fee", 95000000],
          ["Stevedoring & Terminal Labor Cost", 115000000],
          ["Energy & Crane Maintenance Expense", 45000000],
          ["G&A Expense", 25000000],
          ["Total OpEx", { formula: "=SUM(B16:B19)", value: 280000000 }],
          ["Project EBITDA", { formula: "=B15-B20", value: 280000000 }],
          ["Crane Overhaul & Sustaining CapEx", 25000000],
          ["Cash Taxes", 20000000],
          ["CFADS", { formula: "=B21-B22-B23", value: 235000000 }],
          ["Quay Wall & Dredging CapEx", 750000000],
          ["STS/ASC Crane & Automation CapEx", 650000000],
          ["Yard & Intermodal Rail CapEx", 400000000],
          ["Total Project CapEx", { formula: "=SUM(B25:B27)", value: 1800000000 }],
          ["Senior Debt", 1044000000],
          ["Annual Debt Service", 140000000],
          ["Project LLCR", 1.82],
          ["DSRA Balance", 85000000],
          ["Port Concession Remaining Life", 32, "yrs"],
          ["Senior Debt Tenor", 18, "yrs"],
          ["Shipping-Line TSA WALT", 12, "yrs"],
          [],
          ["Shipping Line", "Credit Rating", "Contracted TEU", "Annual Revenue", "Share (%)"],
          ["Maersk Gemini Alliance", "BBB+", 720000, 168000000, 0.30],
          ["Hapag-Lloyd Container Line", "BBB-", 600000, 140000000, 0.25],
          ["MSC Mediterranean Shipping", "BBB", 600000, 140000000, 0.25],
          ["COSCO Ocean Alliance", "A-", 480000, 112000000, 0.20],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(xlsxBytes, "apm_pier400_port.xlsx");
    const rep = runMarinePortTerminalAuditFromXlsx(wb);

    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.watchCount).toBe(0);
    expect(rep.metrics.portScore).toBe(100);
    expect(rep.metrics.portGrade).toBe("A+");
    expect(rep.metrics.terminalType).toBe("AUTOMATED_INTERMODAL");
    expect(rep.metrics.designCapacityTeu).toBe(3_000_000);
    expect(rep.metrics.annualThroughputTeu).toBe(2_400_000);
    expect(rep.metrics.terminalUtilizationPct).toBeCloseTo(80.0, 2);
    expect(rep.metrics.ebitdaMarginPct).toBeCloseTo(50.0, 2);
    expect(rep.metrics.ltcPct).toBeCloseTo(58.0, 2);
    expect(rep.metrics.dscr).toBeCloseTo(235 / 140, 3);
    expect(rep.metrics.dsraMonths).toBeCloseTo((85 / 140) * 12, 2);
    expect(rep.metrics.igLinerSharePct).toBeCloseTo(100, 1);
    expect(rep.liners.length).toBe(4);
  });

  test("2. Stressed container port catches low util, slow cranes, low MAG, rev tie break, high LTC, DSCR breach, concession tail risk, negatives & formula errors", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "Port_Stressed",
        rows: [
          ["Stressed Container Port Concession (USD)", "FY 2026"],
          ["Design Annual Container Capacity", 2000000],
          ["Annual Container Throughput", 700000],
          ["Gross Quay Crane Productivity", 15.0],
          ["MAG Contracted Liner Volume Share", 25.0],
          ["Container Handling Revenue", 90000000],
          ["Storage & Demurrage Revenue", 30000000],
          ["Total Terminal Revenue", 160000000],
          ["Total OpEx", 130000000],
          ["Project EBITDA", 30000000],
          ["CFADS", 22000000],
          ["Total Project CapEx", 1000000000],
          ["Senior Debt", 820000000],
          ["Annual Debt Service", 55000000],
          ["Project LLCR", 0.95],
          ["DSRA Balance", 8000000],
          ["Port Concession Remaining Life", 12],
          ["Senior Debt Tenor", 18],
          ["Shipping-Line TSA WALT", 2.0],
          ["IG Liner Share", 30.0],
          ["Quay Wall & Dredging CapEx", -5000000],
          ["Broken Formula", { formula: "=1/0" }],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(xlsxBytes, "stressed_port.xlsx");
    const rep = runMarinePortTerminalAuditFromXlsx(wb);

    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "PRT-01")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "PRT-02")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "PRT-02B")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "PRT-03")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "PRT-04")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "PRT-05")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "PRT-06")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "PRT-07")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "PRT-NEG")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "PRT-INTEGRITY")?.status).toBe("FAIL");
  });

  test("3. PDF extraction with M TEU, ft->m draft & months->yrs conversion, EUR currency, liner schedule & Markdown memo", () => {
    const mk = (rowIndex: number, colIndex: number, rowLabel: string, colHeader: string, rawText: string): PdfNumericCell => ({
      id: `prt-${rowIndex}-${colIndex}`,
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
      ["Design Annual Container Capacity (M TEU)", "4.0"],
      ["Annual Container Throughput (M TEU)", "3.2"],
      ["Gross Quay Crane Productivity (moves/hr)", "36"],
      ["Berth Draft Depth (ft)", "55.77"],
      ["MAG Contracted Liner Volume Share", "80.0%"],
      ["Container Handling Revenue", "EUR 400,000,000"],
      ["Storage & Demurrage Revenue", "EUR 100,000,000"],
      ["Total Terminal Revenue", "EUR 500,000,000"],
      ["Total OpEx", "EUR 240,000,000"],
      ["Project EBITDA", "EUR 260,000,000"],
      ["CFADS", "EUR 225,000,000"],
      ["Total Project CapEx", "EUR 1,600,000,000"],
      ["Senior Debt", "EUR 900,000,000"],
      ["Annual Debt Service", "EUR 130,000,000"],
      ["DSRA Balance", "EUR 85,000,000"],
      ["Port Concession Remaining Life (months)", "360"],
      ["Senior Debt Tenor (months)", "180"],
      ["Shipping-Line TSA WALT (months)", "120"],
    ];

    const pdf: PdfExtractionResult = {
      fileName: "rotterdam_maasvlakte2_port.pdf",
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
          title: "Port of Rotterdam Maasvlakte II Automated Container Terminal (EUR)",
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
          title: "Anchor Shipping-Line TSA Schedule",
          bannerScale: 1n,
          headers: ["Shipping Line", "Contracted TEU", "Annual Revenue", "Share (%)"],
          rows: [
            {
              rowIndex: 0,
              label: "Maersk Line Europe (BBB+)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mk(0, 1, "Maersk Line Europe (BBB+)", "Contracted TEU", "1,120,000"),
                mk(0, 2, "Maersk Line Europe (BBB+)", "Annual Revenue", "175,000,000"),
                mk(0, 3, "Maersk Line Europe (BBB+)", "Share (%)", "35%"),
              ],
            },
            {
              rowIndex: 1,
              label: "CMA CGM Marseille (BBB-)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mk(1, 1, "CMA CGM Marseille (BBB-)", "Contracted TEU", "1,120,000"),
                mk(1, 2, "CMA CGM Marseille (BBB-)", "Annual Revenue", "175,000,000"),
                mk(1, 3, "CMA CGM Marseille (BBB-)", "Share (%)", "35%"),
              ],
            },
            {
              rowIndex: 2,
              label: "ONE Ocean Network Express (A-)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mk(2, 1, "ONE Ocean Network Express (A-)", "Contracted TEU", "960,000"),
                mk(2, 2, "ONE Ocean Network Express (A-)", "Annual Revenue", "150,000,000"),
                mk(2, 3, "ONE Ocean Network Express (A-)", "Share (%)", "30%"),
              ],
            },
          ],
        },
      ],
    };

    const rep = runMarinePortTerminalAuditFromPdf(pdf);
    expect(rep.currency).toBe("EUR");
    expect(rep.metrics.designCapacityTeu).toBe(4_000_000);
    expect(rep.metrics.annualThroughputTeu).toBe(3_200_000);
    expect(rep.metrics.berthDraftMeters).toBeCloseTo(17.0, 1);
    expect(rep.metrics.concessionLifeYrs).toBeCloseTo(30, 2);
    expect(rep.metrics.debtTenorYrs).toBeCloseTo(15, 2);
    expect(rep.metrics.tsaWaltYrs).toBeCloseTo(10, 2);
    expect(rep.overallStatus).toBe("PASS");
    const md = formatMarinePortTerminalAuditMarkdown(rep);
    expect(md).toContain("€500.00M");
    expect(md).toContain("**PASS**");
  });

  test("4. Live-formula 2-tab Excel audit export round-trips cleanly with exact COUNTA/COUNTIF/IF/SUM formulas", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "PSA_Tuas_Port",
          rows: [
            ["PSA International Tuas Transshipment Hub Terminal (SGD)", "FY 2026"],
            ["Design Annual Container Capacity", 5000000],
            ["Annual Container Throughput", 4100000],
            ["Gross Quay Crane Productivity", 38.0],
            ["MAG Contracted Liner Volume Share", 0.82],
            ["Container Handling Revenue", 420000000],
            ["Storage & Demurrage Revenue", 80000000],
            ["Total Terminal Revenue", 500000000],
            ["Total OpEx", 230000000],
            ["Project EBITDA", 270000000],
            ["CFADS", 235000000],
            ["Total Project CapEx", 1800000000],
            ["Senior Debt", 990000000],
            ["Annual Debt Service", 135000000],
            ["DSRA Balance", 90000000],
            ["Port Concession Remaining Life", 35],
            ["Senior Debt Tenor", 18],
            ["Shipping-Line TSA WALT", 12],
            ["Shipping Line", "Credit Rating", "Contracted TEU", "Annual Revenue", "Share (%)"],
            ["COSCO Shipping Ports", "A-", 1435000, 175000000, 0.35],
            ["MSC Terminal Investment", "BBB", 1435000, 175000000, 0.35],
            ["Evergreen Marine Corp", "BBB-", 1230000, 150000000, 0.30],
          ],
        },
      ]),
      "psa_tuas.xlsx",
    );
    const rep = runMarinePortTerminalAuditFromXlsx(wb);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.currency).toBe("SGD");
    expect(rep.metrics.terminalType).toBe("TRANSSHIPMENT_HUB");

    const exported = exportMarinePortTerminalAuditXlsx(rep, { clientName: "PSA Tuas Hub", engagementPeriod: "FY 2026" });
    const parsed = await parseXlsxBytes(exported, "port_audit.xlsx");
    expect(parsed.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Marine_Port", "_Crossfoot_Port_Liners"]);
    const s1 = parsed.sheets[0]!;
    expect(s1.cells.get("B10")?.evaluatedValue).toBe(rep.checks.length);
    expect(s1.cells.get("B11")?.evaluatedValue).toBe(rep.passCount);
    expect(s1.cells.get("B12")?.evaluatedValue).toBe(rep.watchCount);
    expect(s1.cells.get("B13")?.evaluatedValue).toBe(rep.failCount);
    expect(s1.cells.get("B14")?.evaluatedValue).toBe("PASS");
    const s2 = parsed.sheets[1]!;
    expect(s2.cells.get("E6")?.evaluatedValue).toBe(4100000);
    expect(s2.cells.get("F6")?.evaluatedValue).toBe(500000000);
    expect(Number(s2.cells.get("G6")?.evaluatedValue)).toBeCloseTo(1.0, 6);
  });

  test("5. CLI 'crossfoot port' runs end-to-end with --json, --out-xlsx, --out-memo & --fail-on-red", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-port-cli-"));
    try {
      const inPath = join(dir, "model.xlsx");
      const outXlsx = join(dir, "audit.xlsx");
      const outMemo = join(dir, "memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "DPWorld_LondonGateway",
            rows: [
              ["DP World London Gateway Container Terminal Concession (GBP)", "FY 2026"],
              ["Design Annual Container Capacity", 2400000],
              ["Annual Container Throughput", 1920000],
              ["Gross Quay Crane Productivity", 33.0],
              ["MAG Contracted Liner Volume Share", 0.75],
              ["Container Handling Revenue", 260000000],
              ["Storage & Demurrage Revenue", 60000000],
              ["Total Terminal Revenue", 320000000],
              ["Total OpEx", 150000000],
              ["Project EBITDA", 170000000],
              ["CFADS", 145000000],
              ["Total Project CapEx", 1100000000],
              ["Senior Debt", 605000000],
              ["Annual Debt Service", 88000000],
              ["DSRA Balance", 55000000],
              ["Port Concession Remaining Life", 35],
              ["Senior Debt Tenor", 16],
              ["Shipping-Line TSA WALT", 10],
              ["IG Liner Share", 0.85],
              ["Max Liner Share", 0.32],
            ],
          },
        ]),
      );

      const code = await runCli([
        "port",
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
      expect(memoTxt).toContain("Crossfoot Institutional Intermodal Container-Port");
      expect(memoTxt).toContain("**PASS**");
      const parsedOut = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "audit.xlsx");
      expect(parsedOut.sheets[0]?.name).toBe("_Crossfoot_Marine_Port");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
