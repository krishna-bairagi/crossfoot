import { describe, expect, test } from "bun:test";
import { spawnSync } from "node:child_process";
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  formatHighSpeedRailTransitMemoMarkdown,
  parseFinancialNumber,
  runHighSpeedRailTransitAuditFromPdf,
  runHighSpeedRailTransitAuditFromXlsx,
  type PdfExtractionResult,
  type PdfNumericCell,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportHighSpeedRailTransitAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v21.9.0 Institutional High-Speed Rail, Urban Metro & Rolling-Stock PPP Engine (#94)", () => {
  test("1. Healthy Eurostar HS1 / Sydney Metro Availability-Payment Rail PPP model passes all checks cleanly (100/100 A+)", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "RailPPP_Summary",
          rows: [
            ["Eurostar HS1 & Urban Metro PPP Rail Concession (GBP Millions)", "FY 2026"],
            ["Route Track-km", 109],
            ["Trainset Fleet Count", 48],
            ["Annual Ridership (M riders)", 35],
            ["Annual Passenger-km (M pkm)", 2100],
            ["On-Time Performance (%)", 97.4],
            ["Availability Deduction Rate (%)", 0.8],
            ["Farebox Fare per Rider", 12.0],
            ["Farebox Ticket Revenue", 420],
            ["Availability Payment Revenue", 260],
            ["Track-Access Revenue", 80],
            ["Station TOD & Retail Revenue", 40],
            ["Total Rail Revenue", 800],
            ["Traction Power Expense", 95],
            ["Signaling & Track O&M Expense", 125],
            ["Crew & Station Ops Expense", 110],
            ["G&A Expense", 30],
            ["Total OpEx", 360],
            ["Project EBITDA", 440],
            ["Rolling-Stock Overhaul CapEx", 40],
            ["Cash Taxes", 25],
            ["CFADS", 375],
            ["Civil & Tunneling CapEx", 2400],
            ["Track & Electrification CapEx", 900],
            ["Rolling-Stock Fleet CapEx", 700],
            ["Total Project CapEx", 4000],
            ["Senior Debt", 2400],
            ["Annual Debt Service", 230],
            ["LLCR", 1.75],
            ["PLCR", 2.30],
            ["DSRA Balance", 150],
            ["Rail Concession Remaining Life (Years)", 36],
            ["Senior Debt Tenor (Years)", 22],
            ["Rolling-Stock MSA Term (Years)", 18],
          ],
        },
        {
          name: "Transit_Authorities",
          rows: [
            ["Transit Authority", "Credit Rating", "Annual Ridership (M)", "Annual Revenue (£M)", "Share (%)"],
            ["UK DfT / Network Rail (HS1)", "AA-", 21, 480, 60],
            ["Transport for London (TfL)", "AA-", 14, 320, 40],
          ],
        },
      ]),
      "hs1_rail_ppp.xlsx",
    );

    const rep = runHighSpeedRailTransitAuditFromXlsx(wb);
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.currency).toBe("GBP");
    expect(rep.metrics.railPppScore).toBe(100);
    expect(rep.metrics.railPppGrade).toBe("A+");
    expect(rep.metrics.railType).toBe("HIGH_SPEED_RAIL");
    expect(rep.metrics.annualRidership).toBeCloseTo(35_000_000, 0);
    expect(rep.metrics.dscr).toBeCloseTo(375 / 230, 3);
    expect(rep.metrics.ltcPct).toBeCloseTo(60, 1);
    expect(rep.metrics.igAuthoritySharePct).toBeCloseTo(100, 1);
    expect(rep.metrics.maxAuthoritySharePct).toBeCloseTo(60, 1);
    expect(rep.checks.length).toBe(8);
  });

  test("2. Stressed rail PPP model catches low OTP, high deductions, revenue tie break, high LTC, DSCR breach, concession tail & MSA risk, negatives & formula errors", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Stressed_Metro",
          rows: [
            ["Greenfield Light Rail Transit PPP Concession (USD Millions)", "FY 2026"],
            ["Route Track-km", 42],
            ["Trainset Fleet Count", 18],
            ["On-Time Performance (%)", 81],
            ["Availability Deduction Rate (%)", 7.8],
            ["Farebox Ticket Revenue", 60],
            ["Availability Payment Revenue", 40],
            ["Total Rail Revenue", 140],
            ["Total OpEx", 115],
            ["Project EBITDA", 25],
            ["CFADS", 18],
            ["Total Project CapEx", 1000],
            ["Senior Debt", 820],
            ["Annual Debt Service", 24],
            ["DSRA Balance", -4],
            ["Rail Concession Remaining Life (Years)", 15],
            ["Senior Debt Tenor (Years)", 20],
            ["Rolling-Stock MSA Term (Years)", 3],
            ["Formula Check", { formula: "=1/0" }],
          ],
        },
      ]),
      "stressed_rail.xlsx",
    );

    const rep = runHighSpeedRailTransitAuditFromXlsx(wb);
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.metrics.railPppScore).toBeLessThanOrEqual(40);
    expect(rep.checks.find((c) => c.id === "HSR-01")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "HSR-02")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "HSR-03")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "HSR-04")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "HSR-05")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "HSR-06")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "HSR-NEG")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "HSR-INTEGRITY")?.status).toBe("FAIL");
  });

  test("3. PDF extraction with route-miles->km & months->yrs conversion, EUR currency, transit authority schedule & Markdown memo", () => {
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
      fileName: "italo_hsr_ppp.pdf",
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
          title: "Italo NTV High-Speed Rail Concession Summary (EUR Millions)",
          bannerScale: 1n,
          headers: ["Metric", "FY 2026"],
          rows: [
            { rowIndex: 0, label: "Route-Miles", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(0, 1, "Route-Miles", "FY 2026", "150")] },
            { rowIndex: 1, label: "Trainset Fleet Count", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(1, 1, "Trainset Fleet Count", "FY 2026", "51")] },
            { rowIndex: 2, label: "On-Time Performance (%)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(2, 1, "On-Time Performance (%)", "FY 2026", "96.2%")] },
            { rowIndex: 3, label: "Farebox Ticket Revenue", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(3, 1, "Farebox Ticket Revenue", "FY 2026", "620")] },
            { rowIndex: 4, label: "Station TOD Revenue", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(4, 1, "Station TOD Revenue", "FY 2026", "30")] },
            { rowIndex: 5, label: "Total Rail Revenue", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(5, 1, "Total Rail Revenue", "FY 2026", "650")] },
            { rowIndex: 6, label: "Total OpEx", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(6, 1, "Total OpEx", "FY 2026", "310")] },
            { rowIndex: 7, label: "Project EBITDA", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(7, 1, "Project EBITDA", "FY 2026", "340")] },
            { rowIndex: 8, label: "CFADS", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(8, 1, "CFADS", "FY 2026", "290")] },
            { rowIndex: 9, label: "Total Project CapEx", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(9, 1, "Total Project CapEx", "FY 2026", "2,400")] },
            { rowIndex: 10, label: "Senior Debt", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(10, 1, "Senior Debt", "FY 2026", "1,440")] },
            { rowIndex: 11, label: "Annual Debt Service", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(11, 1, "Annual Debt Service", "FY 2026", "185")] },
            { rowIndex: 12, label: "Rail Concession Remaining Life (Months)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(12, 1, "Rail Concession Remaining Life (Months)", "FY 2026", "360")] },
            { rowIndex: 13, label: "Senior Debt Tenor (Months)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(13, 1, "Senior Debt Tenor (Months)", "FY 2026", "240")] },
          ],
        },
        {
          id: "t2",
          page: 1,
          title: "Granting Transit Authorities",
          bannerScale: 1n,
          headers: ["Transit Authority", "Annual Revenue (EUR M)", "Share (%)"],
          rows: [
            {
              rowIndex: 0,
              label: "RFI Italy (BBB)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mk(0, 1, "RFI Italy (BBB)", "Annual Revenue (EUR M)", "390"),
                mk(0, 2, "RFI Italy (BBB)", "Share (%)", "60%"),
              ],
            },
            {
              rowIndex: 1,
              label: "SNCF Réseau (AA-)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mk(1, 1, "SNCF Réseau (AA-)", "Annual Revenue (EUR M)", "260"),
                mk(1, 2, "SNCF Réseau (AA-)", "Share (%)", "40%"),
              ],
            },
          ],
        },
      ],
    };

    const rep = runHighSpeedRailTransitAuditFromPdf(pdf);
    expect(rep.currency).toBe("EUR");
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.routeTrackKm).toBeCloseTo(150 * 1.609344, 1);
    expect(rep.metrics.concessionLifeYrs).toBeCloseTo(30, 1);
    expect(rep.metrics.debtTenorYrs).toBeCloseTo(20, 1);
    const md = formatHighSpeedRailTransitMemoMarkdown(rep);
    expect(md).toContain("High-Speed Rail, Urban Metro & Rolling-Stock PPP Audit Memo");
    expect(md).toContain("€650.00M");
  });

  test("4. Live-formula 2-tab Excel audit export round-trips cleanly with exact COUNTA/COUNTIF/IF/SUM formulas", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Metro_PPP",
          rows: [
            ["REM Montréal Automated Metro PPP Concession (CAD Millions)", "FY 2026"],
            ["Route Track-km", 67],
            ["Trainset Fleet Count", 106],
            ["Annual Ridership (M riders)", 45],
            ["On-Time Performance (%)", 98.5],
            ["Availability Deduction Rate (%)", 0.4],
            ["Farebox Ticket Revenue", 190],
            ["Availability Payment Revenue", 260],
            ["Total Rail Revenue", 450],
            ["Total OpEx", 180],
            ["Project EBITDA", 270],
            ["CFADS", 230],
            ["Total Project CapEx", 3200],
            ["Senior Debt", 1920],
            ["Annual Debt Service", 150],
            ["Rail Concession Remaining Life (Years)", 35],
            ["Senior Debt Tenor (Years)", 22],
            ["Transit Authority", "Credit Rating", "Annual Ridership (M)", "Annual Revenue (CAD M)", "Share (%)"],
            ["CDPQ Infra Québec", "AA-", 27, 270, 60],
            ["Metrolinx Ontario", "AA-", 18, 180, 40],
          ],
        },
      ]),
      "rem_montreal.xlsx",
    );

    const rep = runHighSpeedRailTransitAuditFromXlsx(wb);
    const bytes = exportHighSpeedRailTransitAuditXlsx(rep, { clientName: "REM Consortium" });
    const parsed = await parseXlsxBytes(bytes, "railppp_audit.xlsx");
    expect(parsed.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Rail_PPP", "_Crossfoot_Rail_Auths"]);
    const s1 = parsed.sheets[0]!;
    expect(s1.cells.get("B10")?.formula).toMatch(/^=COUNTA\(A22:A\d+\)$/);
    expect(s1.cells.get("B11")?.formula).toMatch(/^=COUNTIF\(F22:F\d+,"PASS"\)$/);
    expect(s1.cells.get("B14")?.formula).toBe('=IF(B13>0,"FAIL",IF(B12>0,"WATCH","PASS"))');
    expect(s1.cells.get("B14")?.evaluatedValue).toBe("PASS");
    const s2 = parsed.sheets[1]!;
    expect(s2.cells.get("F5")?.formula).toBe("=SUM(F3:F4)");
    expect(s2.cells.get("G5")?.formula).toBe("=SUM(G3:G4)");
  });

  test("5. CLI 'crossfoot railppp' runs end-to-end with --json, --out-xlsx, --out-memo & --fail-on-red", () => {
    const dir = mkdtempSync(join(tmpdir(), "cf_railppp_cli_"));
    try {
      const inPath = join(dir, "sydney_metro.xlsx");
      const outXlsx = join(dir, "audit.xlsx");
      const outMemo = join(dir, "memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Sydney_Metro",
            rows: [
              ["Sydney Metro Urban Rail PPP Concession (AUD Millions)", "FY 2026"],
              ["Route Track-km", 66],
              ["Trainset Fleet Count", 45],
              ["On-Time Performance (%)", 98.1],
              ["Availability Deduction Rate (%)", 0.5],
              ["Availability Payment Revenue", 480],
              ["Station TOD Revenue", 20],
              ["Total Rail Revenue", 500],
              ["Total OpEx", 210],
              ["Project EBITDA", 290],
              ["CFADS", 250],
              ["Total Project CapEx", 3000],
              ["Senior Debt", 1800],
              ["Annual Debt Service", 160],
              ["DSRA Balance", 110],
              ["Rail Concession Remaining Life (Years)", 34],
              ["Senior Debt Tenor (Years)", 20],
              ["Rolling-Stock MSA Term (Years)", 15],
              ["IG Transit Authority Share (%)", 100],
              ["Max Authority Share (%)", 60],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        ["packages/cli/src/index.ts", "railppp", inPath, "--out-xlsx", outXlsx, "--out-memo", outMemo, "--json", "--fail-on-red"],
        { cwd: process.cwd(), encoding: "utf-8" },
      );
      expect(res.status).toBe(0);
      const parsed = JSON.parse(res.stdout);
      expect(parsed.overallStatus).toBe("PASS");
      expect(parsed.currency).toBe("AUD");
      expect(parsed.metrics.railPppScore).toBe(100);
      expect(existsSync(outXlsx)).toBe(true);
      expect(existsSync(outMemo)).toBe(true);
      expect(readFileSync(outMemo, "utf-8")).toContain("High-Speed Rail, Urban Metro & Rolling-Stock PPP Audit Memo");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
