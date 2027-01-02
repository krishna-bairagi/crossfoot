import { describe, expect, test } from "bun:test";
import { spawnSync } from "node:child_process";
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  formatTollRoadBridgeMemoMarkdown,
  parseFinancialNumber,
  runTollRoadBridgeAuditFromPdf,
  runTollRoadBridgeAuditFromXlsx,
  type PdfExtractionResult,
  type PdfNumericCell,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportTollRoadBridgeAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v21.8.0 Institutional Toll-Road, Managed-Lanes, Bridge & Tunnel PPP Concession Engine (#93)", () => {
  test("1. Healthy 407 ETR / Transurban Managed-Lanes Highway PPP model passes all checks cleanly (100/100 A+)", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "TollRoad_Summary",
          rows: [
            ["Highway 407 ETR & Express Managed-Lanes PPP Concession (USD Millions)", "FY 2026"],
            ["Corridor Lane-km", 648],
            ["Annual Average Daily Traffic (AADT)", 385000],
            ["Annual Vehicle Transactions (M vehicles)", 140],
            ["Corridor Capacity Utilization (%)", 78.5],
            ["Heavy-Vehicle Mix (%)", 14.2],
            ["ETC Collection Leakage Rate (%)", 1.6],
            ["Average Toll per Vehicle", 10.0],
            ["Real-Toll Revenue", 920],
            ["Managed-Lanes Revenue", 380],
            ["Availability Payment Revenue", 60],
            ["Service Area & Ancillary Revenue", 40],
            ["Total Corridor Revenue", 1400],
            ["Concession Fee", 120],
            ["Tolling & Highway Ops Expense", 150],
            ["Routine Maintenance Expense", 90],
            ["G&A Expense", 40],
            ["Total OpEx", 400],
            ["Project EBITDA", 1000],
            ["Major Pavement Resurfacing CapEx", 85],
            ["Cash Taxes", 65],
            ["CFADS", 850],
            ["Highway Civil CapEx", 3100],
            ["Bridge & Tunnel CapEx", 1400],
            ["Tolling & ITS Systems CapEx", 500],
            ["Total Project CapEx", 5000],
            ["Senior Debt", 3100],
            ["Annual Debt Service", 520],
            ["LLCR", 1.88],
            ["PLCR", 2.45],
            ["DSRA Balance", 350],
            ["Concession Remaining Life (Years)", 48],
            ["Senior Debt Tenor (Years)", 24],
            ["Toll Escalation CPI (%)", 3.25],
          ],
        },
        {
          name: "Grantor_Schedule",
          rows: [
            ["Granting Authority", "Credit Rating", "Annual Transactions (M)", "Annual Revenue ($M)", "Share (%)"],
            ["Ontario MTO (407 ETR)", "AA-", 70, 700, 50],
            ["Virginia DOT (I-66 Express)", "AAA", 42, 420, 30],
            ["Texas DOT (LBJ Managed Lanes)", "AAA", 28, 280, 20],
          ],
        },
      ]),
      "highway_407_ppp.xlsx",
    );

    const rep = runTollRoadBridgeAuditFromXlsx(wb);
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.tollRoadScore).toBe(100);
    expect(rep.metrics.tollRoadGrade).toBe("A+");
    expect(rep.metrics.corridorType).toBe("MANAGED_LANES");
    expect(rep.metrics.corridorLaneKm).toBeCloseTo(648, 1);
    expect(rep.metrics.annualTransactions).toBeCloseTo(140_000_000, 0);
    expect(rep.metrics.dscr).toBeCloseTo(850 / 520, 3);
    expect(rep.metrics.ltcPct).toBeCloseTo(62.0, 1);
    expect(rep.metrics.igAuthoritySharePct).toBeCloseTo(100, 1);
    expect(rep.metrics.maxAuthoritySharePct).toBeCloseTo(50, 1);
    expect(rep.failCount).toBe(0);
    expect(rep.checks.length).toBe(8);
  });

  test("2. Stressed toll-road model catches low util, high ETC leakage, revenue tie break, high LTC, DSCR breach, concession tail risk, negatives & formula errors", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Stressed_TollRoad",
          rows: [
            ["Greenfield Toll Motorway PPP Concession (USD Millions)", "FY 2026"],
            ["Corridor Lane-km", 120],
            ["Annual Average Daily Traffic (AADT)", 18000],
            ["Corridor Capacity Utilization (%)", 28],
            ["ETC Collection Leakage Rate (%)", 9.5],
            ["Real-Toll Revenue", 80],
            ["Service Area & Ancillary Revenue", 10],
            ["Total Corridor Revenue", 150],
            ["Total OpEx", 110],
            ["Project EBITDA", 40],
            ["CFADS", 30],
            ["Total Project CapEx", 1000],
            ["Senior Debt", 850],
            ["Annual Debt Service", 35],
            ["DSRA Balance", -5],
            ["Concession Remaining Life (Years)", 14],
            ["Senior Debt Tenor (Years)", 20],
            ["Formula Check", { formula: "=1/0" }],
          ],
        },
      ]),
      "stressed_tollroad.xlsx",
    );

    const rep = runTollRoadBridgeAuditFromXlsx(wb);
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.metrics.tollRoadScore).toBeLessThanOrEqual(40);
    expect(rep.checks.find((c) => c.id === "TRD-01")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "TRD-02")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "TRD-03")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "TRD-04")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "TRD-05")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "TRD-06")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "TRD-NEG")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "TRD-INTEGRITY")?.status).toBe("FAIL");
  });

  test("3. PDF extraction with lane-miles->lane-km & months->yrs conversion, EUR currency, grantor schedule & Markdown memo", () => {
    const mk = (rowIndex: number, colIndex: number, rowLabel: string, colHeader: string, rawText: string): PdfNumericCell => ({
      id: `p-${rowIndex}-${colIndex}`,
      page: 1,
      rowIndex,
      colIndex,
      rowLabel,
      colHeader,
      rawText,
      parsed: parseFinancialNumber(rawText)!,
      bbox: { page: 1, x: colIndex * 80, y: rowIndex * 14, w: 60, h: 12, pageWidth: 612, pageHeight: 792 },
      appliedScale: 1n,
      scaleSource: "none",
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none",
      extractionConfidence: "EXACT",
    });

    const pdf: PdfExtractionResult = {
      fileName: "vinci_autoroutes_ppp.pdf",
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
          title: "VINCI Autoroutes French Toll Motorway PPP Summary (EUR Millions)",
          bannerScale: 1n,
          headers: ["Metric", "FY 2026"],
          rows: [
            { rowIndex: 0, label: "Corridor Lane-Miles", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(0, 1, "Corridor Lane-Miles", "FY 2026", "200")] },
            { rowIndex: 1, label: "AADT", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(1, 1, "AADT", "FY 2026", "95,000")] },
            { rowIndex: 2, label: "Corridor Utilization (%)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(2, 1, "Corridor Utilization (%)", "FY 2026", "74%")] },
            { rowIndex: 3, label: "ETC Leakage Rate (%)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(3, 1, "ETC Leakage Rate (%)", "FY 2026", "1.4%")] },
            { rowIndex: 4, label: "Real-Toll Revenue", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(4, 1, "Real-Toll Revenue", "FY 2026", "760")] },
            { rowIndex: 5, label: "Service Area Revenue", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(5, 1, "Service Area Revenue", "FY 2026", "40")] },
            { rowIndex: 6, label: "Total Corridor Revenue", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(6, 1, "Total Corridor Revenue", "FY 2026", "800")] },
            { rowIndex: 7, label: "Total OpEx", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(7, 1, "Total OpEx", "FY 2026", "220")] },
            { rowIndex: 8, label: "Project EBITDA", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(8, 1, "Project EBITDA", "FY 2026", "580")] },
            { rowIndex: 9, label: "CFADS", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(9, 1, "CFADS", "FY 2026", "490")] },
            { rowIndex: 10, label: "Total Project CapEx", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(10, 1, "Total Project CapEx", "FY 2026", "3,000")] },
            { rowIndex: 11, label: "Senior Debt", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(11, 1, "Senior Debt", "FY 2026", "1,800")] },
            { rowIndex: 12, label: "Annual Debt Service", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(12, 1, "Annual Debt Service", "FY 2026", "300")] },
            { rowIndex: 13, label: "Concession Remaining Life (Months)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(13, 1, "Concession Remaining Life (Months)", "FY 2026", "360")] },
            { rowIndex: 14, label: "Senior Debt Tenor (Months)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(14, 1, "Senior Debt Tenor (Months)", "FY 2026", "240")] },
          ],
        },
        {
          id: "t2",
          page: 1,
          title: "Granting Authorities Schedule",
          bannerScale: 1n,
          headers: ["Granting Authority", "Annual Revenue (EUR M)", "Share (%)"],
          rows: [
            {
              rowIndex: 0,
              label: "French State ART (AA-)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mk(0, 1, "French State ART (AA-)", "Annual Revenue (EUR M)", "440"),
                mk(0, 2, "French State ART (AA-)", "Share (%)", "55%"),
              ],
            },
            {
              rowIndex: 1,
              label: "Spain MITMA (A)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mk(1, 1, "Spain MITMA (A)", "Annual Revenue (EUR M)", "360"),
                mk(1, 2, "Spain MITMA (A)", "Share (%)", "45%"),
              ],
            },
          ],
        },
      ],
    };

    const rep = runTollRoadBridgeAuditFromPdf(pdf);
    expect(rep.currency).toBe("EUR");
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.corridorLaneKm).toBeCloseTo(200 * 1.609344, 1);
    expect(rep.metrics.concessionLifeYrs).toBeCloseTo(30, 1);
    expect(rep.metrics.debtTenorYrs).toBeCloseTo(20, 1);
    expect(rep.authorities.length).toBe(2);
    const md = formatTollRoadBridgeMemoMarkdown(rep);
    expect(md).toContain("Toll-Road, Managed-Lanes, Bridge & Tunnel PPP Audit Memo");
    expect(md).toContain("€800.00M");
  });

  test("4. Live-formula 2-tab Excel audit export round-trips cleanly with exact COUNTA/COUNTIF/IF/SUM formulas", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Bridge_PPP",
          rows: [
            ["Øresund Bridge & Tunnel Toll Concession (EUR Millions)", "FY 2026"],
            ["Corridor Lane-km", 64],
            ["AADT", 24000],
            ["Corridor Utilization (%)", 72],
            ["ETC Leakage Rate (%)", 1.1],
            ["Real-Toll Revenue", 290],
            ["Availability Payment Revenue", 60],
            ["Total Corridor Revenue", 350],
            ["Total OpEx", 95],
            ["Project EBITDA", 255],
            ["CFADS", 220],
            ["Total Project CapEx", 1600],
            ["Senior Debt", 960],
            ["Annual Debt Service", 140],
            ["Concession Remaining Life (Years)", 35],
            ["Senior Debt Tenor (Years)", 20],
            ["Granting Authority", "Credit Rating", "Annual Transactions (M)", "Annual Revenue (EUR M)", "Share (%)"],
            ["Denmark Sund & Bælt", "AAA", 5.0, 192.5, 55],
            ["Sweden Trafikverket", "AAA", 4.0, 157.5, 45],
          ],
        },
      ]),
      "oresund_bridge.xlsx",
    );

    const rep = runTollRoadBridgeAuditFromXlsx(wb);
    const bytes = exportTollRoadBridgeAuditXlsx(rep, { clientName: "Øresund Consortium" });
    const parsed = await parseXlsxBytes(bytes, "tollroad_audit.xlsx");
    expect(parsed.sheets.map((s) => s.name)).toEqual(["_Crossfoot_TollRoad_PPP", "_Crossfoot_TollRoad_Auths"]);
    const s1 = parsed.sheets[0]!;
    expect(s1.cells.get("B10")?.formula).toMatch(/^=COUNTA\(A22:A\d+\)$/);
    expect(s1.cells.get("B11")?.formula).toMatch(/^=COUNTIF\(F22:F\d+,"PASS"\)$/);
    expect(s1.cells.get("B14")?.formula).toBe('=IF(B13>0,"FAIL",IF(B12>0,"WATCH","PASS"))');
    expect(s1.cells.get("B14")?.evaluatedValue).toBe("PASS");
    const s2 = parsed.sheets[1]!;
    expect(s2.cells.get("F5")?.formula).toBe("=SUM(F3:F4)");
    expect(s2.cells.get("G5")?.formula).toBe("=SUM(G3:G4)");
  });

  test("5. CLI 'crossfoot tollroad' runs end-to-end with --json, --out-xlsx, --out-memo & --fail-on-red", () => {
    const dir = mkdtempSync(join(tmpdir(), "cf_tollroad_cli_"));
    try {
      const inPath = join(dir, "transurban.xlsx");
      const outXlsx = join(dir, "audit.xlsx");
      const outMemo = join(dir, "memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Transurban_WestConnex",
            rows: [
              ["Transurban Sydney WestConnex Toll Road Concession (AUD Millions)", "FY 2026"],
              ["Corridor Lane-km", 210],
              ["AADT", 185000],
              ["Corridor Utilization (%)", 76],
              ["ETC Leakage Rate (%)", 1.5],
              ["Real-Toll Revenue", 680],
              ["Service Area & Ancillary Revenue", 20],
              ["Total Corridor Revenue", 700],
              ["Total OpEx", 190],
              ["Project EBITDA", 510],
              ["CFADS", 440],
              ["Total Project CapEx", 3500],
              ["Senior Debt", 2100],
              ["Annual Debt Service", 280],
              ["DSRA Balance", 190],
              ["Concession Remaining Life (Years)", 38],
              ["Senior Debt Tenor (Years)", 20],
              ["IG Grantor Share (%)", 100],
              ["Max Authority Share (%)", 55],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        ["packages/cli/src/index.ts", "tollroad", inPath, "--out-xlsx", outXlsx, "--out-memo", outMemo, "--json", "--fail-on-red"],
        { cwd: process.cwd(), encoding: "utf-8" },
      );
      expect(res.status).toBe(0);
      const parsed = JSON.parse(res.stdout);
      expect(parsed.overallStatus).toBe("PASS");
      expect(parsed.currency).toBe("AUD");
      expect(parsed.metrics.tollRoadScore).toBe(100);
      expect(existsSync(outXlsx)).toBe(true);
      expect(existsSync(outMemo)).toBe(true);
      expect(readFileSync(outMemo, "utf-8")).toContain("Toll-Road, Managed-Lanes, Bridge & Tunnel PPP Audit Memo");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
