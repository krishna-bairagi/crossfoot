/**
 * Round 174 Independent Staff Red-Team Regression Suite (Crossfoot v18.7.0)
 * Permanently locks ALL 14 findings (RT174-01 through RT174-14)!
 */

import { describe, expect, test } from "bun:test";
import {
  detectRowScaleOverride,
  parseFinancialNumber,
  renderSportsStadiumMarkdown,
  runSportsStadiumAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import { buildCleanXlsxBytes, evaluateFormula, parseXlsxBytes, type EvalContext } from "../../packages/xlsx/src/index.ts";

describe("Round 174 Red-Team Regression Suite (RT174-01..RT174-14)", () => {
  test("RT174-01 + RT174-08: 'Stadium Bond DSCR'/'DSRA' & '* Reserve'/'(Years)' are never hijacked by totalStadiumDebt/playerPayroll/broadcastRightsRev", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Stadium",
          rows: [
            ["Metro Arena Financing ($ in millions)", "FY2026"],
            ["Broadcast Rights Revenue", 300],
            ["Broadcast Rights Reserve", 10],
            ["Player Payroll", 200],
            ["Player Payroll Reserve", 15],
            ["Player Payroll (Years)", 5],
            ["Stadium OpEx", 80],
            ["Total Franchise Revenue", 500],
            ["Franchise EBITDA", 220],
            ["Pledged Stadium Cash Flow", 150],
            ["Annual Debt Service", 75],
            ["Stadium Bond DSCR", 2.0],
            ["Stadium Bond DSRA", 100],
            ["Stadium Bond Interest Expense", 45],
            ["Total Stadium Debt", 900],
            ["Franchise Enterprise Value", 2500],
          ],
        },
      ]),
      "rt174_01.xlsx",
    );
    const rep = runSportsStadiumAudit(wb);
    expect(rep.metrics.stadiumDscrX).toBeCloseTo(2.0, 4);
    expect(rep.metrics.dsraBalance).toBe(100_000_000);
    expect(rep.metrics.totalStadiumDebt).toBe(900_000_000);
    expect(rep.metrics.playerPayroll).toBe(200_000_000);
    expect(rep.metrics.broadcastRightsRev).toBe(300_000_000);
  });

  test("RT174-02: Negative playerPayroll, stadiumOpex, annualDebtService, totalStadiumDebt & debtToEbitdaX fail STAD-NEG (zero silent Math.abs masking)", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Stadium",
          rows: [
            ["Negative Sign Masking Test ($M)", "FY2026"],
            ["Broadcast Rights Revenue", 300],
            ["Total Franchise Revenue", 500],
            ["Player Payroll", -270],
            ["Stadium OpEx", -120],
            ["Annual Debt Service", -75],
            ["Total Stadium Debt", -1050],
            ["Franchise Enterprise Value", 3000],
            ["Debt / EBITDA (x)", -5.0],
          ],
        },
      ]),
      "rt174_02.xlsx",
    );
    const rep = runSportsStadiumAudit(wb);
    const neg = rep.checks.find((c) => c.id === "STAD-NEG");
    expect(neg?.status).toBe("FAIL");
    expect(neg?.detail).toContain("Player Payroll");
    expect(neg?.detail).toContain("Stadium OpEx");
    expect(neg?.detail).toContain("Annual Debt Service");
    expect(neg?.detail).toContain("Total Stadium Debt");
    expect(neg?.detail).toContain("Debt / EBITDA");
    expect(rep.overallStatus).toBe("FAIL");
  });

  test("RT174-03: 100% single-broadcaster concentration (byCp.size === 1) triggers STAD-07B FAIL", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Stadium",
          rows: [
            ["Single Broadcaster Arena ($M)", "FY2026"],
            ["Broadcast Rights Revenue", 300],
            ["Total Franchise Revenue", 500],
            ["Player Payroll", 200],
            ["Stadium OpEx", 80],
            ["Franchise EBITDA", 220],
          ],
        },
        {
          name: "Contracts",
          rows: [
            ["Media Contract", "Broadcaster", "Remaining Term (Yrs)", "Annual Value ($M)"],
            ["Linear Package", "MegaNet", 7, 180],
            ["Streaming Package", "MegaNet", 7, 120],
          ],
        },
      ]),
      "rt174_03.xlsx",
    );
    const rep = runSportsStadiumAudit(wb);
    const c7b = rep.checks.find((c) => c.id === "STAD-07B");
    expect(c7b?.status).toBe("FAIL");
    expect(rep.metrics.maxBroadcasterSharePct).toBeCloseTo(100.0, 2);
  });

  test("RT174-04 + RT174-12 + RT174-13 + RT174-14: Institutional stadium labels, delimited $M banner, escapeMd newline preservation & unformatted decimal pct warning", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Arena",
          rows: [
            ["Metro Stadium Financing — $M", "FY2026"],
            ["Broadcast Rights Revenue", 300],
            ["Matchday Revenue", 120],
            ["Luxury Suites Revenue", 100],
            ["Sponsorship Revenue", 80],
            ["Franchise Revenue", 600],
            ["Broadcast Rights Share (%)", { value: 0.5, styleIdx: 4 }],
            ["Player Payroll", 270],
            ["Player Payroll % of Revenue", { value: 0.45, styleIdx: 4 }],
            ["Stadium OpEx", 120],
            ["Franchise EBITDA", 210],
            ["Pledged Revenues", 150],
            ["Annual Debt Service", 75],
            ["Arena Debt", 900],
            ["Franchise Enterprise Value", 2500],
            ["Media Contract Remaining Term", 8.0],
            ["Attendance / Suite Occupancy (%)", 0.92], // unformatted decimal -> warning!
          ],
        },
      ]),
      "rt174_04.xlsx",
    );
    const rep = runSportsStadiumAudit(wb);
    expect(rep.metrics.totalFranchiseRev).toBe(600_000_000);
    expect(rep.metrics.premiumSuitesPslRev).toBe(100_000_000);
    expect(rep.metrics.pledgedCashFlow).toBe(150_000_000);
    expect(rep.metrics.totalStadiumDebt).toBe(900_000_000);
    expect(rep.metrics.broadcastSharePct).toBeCloseTo(50.0, 2);
    expect(rep.metrics.payrollToRevPct).toBeCloseTo(45.0, 2);
    expect(rep.metrics.mediaContractTermYrs).toBeCloseTo(8.0, 2);
    expect(rep.checks.find((c) => c.id === "STAD-01A")?.status).toBe("PASS");
    expect(rep.warnings.some((w) => w.includes("Unformatted decimal"))).toBe(true);

    const md = renderSportsStadiumMarkdown(rep, { clientName: "Evil|Issuer\n# H1\u202E" });
    expect(md).toContain("Evil\\|Issuer # H1");
    expect(md).not.toContain("Issuer# H1");
  });

  test("RT174-05: detectRowScaleOverride exempts all Sports-Stadium ratios/tenors/months while keeping monetary cushion/penalty lines scaled", () => {
    for (const dimless of [
      "Media Rights Mix",
      "Broadcast Rights Share",
      "Debt/EBITDA",
      "Debt / EBITDA (x)",
      "Stadium Debt / EBITDA (x)",
      "Media Contract Remaining Term",
      "Media Contract Remaining Term (Years)",
      "DSRA Months",
      "Debt Service Reserve Coverage (Months)",
      "Attendance / Suite Occupancy",
      "Player Payroll % of Revenue",
    ]) {
      expect(detectRowScaleOverride(dimless)).toBe(1n);
    }
    expect(detectRowScaleOverride("Stadium DSCR Cushion")).toBeUndefined();
    expect(detectRowScaleOverride("Payroll-to-Revenue Ratio Penalty")).toBeUndefined();
  });

  test("RT174-06 + RT174-07: PDF maintenance table is NOT ingested as media contracts; Debt/EBITDA break & distressed negative EBITDA / zero debt service FAIL", async () => {
    const mkRow = (rowIndex: number, label: string, rawText: string, colIndex = 1) => ({
      rowIndex,
      label,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      cells: [
        {
          id: `c-${rowIndex}-${colIndex}`,
          page: 1,
          rowIndex,
          colIndex,
          rowLabel: label,
          colHeader: "Col",
          rawText,
          parsed: parseFinancialNumber(rawText, { locale: "US" })!,
          appliedScale: 1_000_000n,
          scaleSource: "banner" as const,
          isSubtotal: false,
          isTotal: false,
          underlineKind: "none" as const,
          extractionConfidence: "EXACT" as const,
          bbox: { page: 1, x: 100, y: 100, w: 60, h: 10, pageWidth: 612, pageHeight: 792 },
        },
      ],
    });
    const pdf: PdfExtractionResult = {
      fileName: "arena_maint.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      allNumericCells: [],
      warnings: [],
      tables: [
        {
          id: "t1",
          page: 1,
          title: "Stadium Bond Summary ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Metric", "FY2026"],
          rows: [
            mkRow(0, "Broadcast Rights Revenue", "300"),
            mkRow(1, "Total Franchise Revenue", "500"),
            mkRow(2, "Player Payroll", "200"),
            mkRow(3, "Stadium OpEx", "80"),
            mkRow(4, "Franchise EBITDA", "220"),
          ],
        },
        {
          id: "t2",
          page: 1,
          title: "Stadium Maintenance Schedule ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Maintenance Line", "Annual Value ($M)"],
          rows: [mkRow(0, "Turf Replacement", "5.0"), mkRow(1, "HVAC Service", "3.0")],
        },
      ],
      narrativeClaims: [],
    };
    const pdfRep = runSportsStadiumAudit(pdf);
    expect(pdfRep.metrics.contractCount).toBe(0);
    expect(pdfRep.checks.find((c) => c.id === "STAD-07A")).toBeUndefined();

    // RT174-07: Debt/EBITDA arithmetic break (STAD-04C) + negative EBITDA & zero Debt Service FAIL
    const wbBreak = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Stadium",
          rows: [
            ["Stadium Bond ($M)", "FY2026"],
            ["Broadcast Rights Revenue", 300],
            ["Total Franchise Revenue", 500],
            ["Franchise EBITDA", 210],
            ["Total Stadium Debt", 1050],
            ["Debt / EBITDA (x)", 4.0], // break vs 5.0x
          ],
        },
      ]),
      "rt174_07a.xlsx",
    );
    const repBreak = runSportsStadiumAudit(wbBreak);
    expect(repBreak.checks.find((c) => c.id === "STAD-04C")?.status).toBe("FAIL");

    const wbDistressed = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Stadium",
          rows: [
            ["Distressed Arena ($M)", "FY2026"],
            ["Broadcast Rights Revenue", 100],
            ["Total Franchise Revenue", 150],
            ["Franchise EBITDA", -50],
            ["Total Stadium Debt", 1000],
            ["Annual Debt Service", 0],
          ],
        },
      ]),
      "rt174_07b.xlsx",
    );
    const repDist = runSportsStadiumAudit(wbDistressed);
    expect(repDist.checks.find((c) => c.id === "STAD-04B")?.status).toBe("FAIL");
    expect(repDist.checks.find((c) => c.id === "STAD-03")?.status).toBe("FAIL");
  });

  test("RT174-09 + RT174-10 + RT174-11: CONVERT rejects invalid identical units, ARRAYFORMULA 3D refs return #VALUE!, and excess args fail scalar", () => {
    const ctx: EvalContext = {
      currentSheet: "Sheet1",
      getCellValue: (_s, col, row) => ({ status: "OK", value: col === 1 ? "255" : row === 1 ? 1.2 : 2.4 }),
      resolveDefinedName: () => undefined,
    };

    // RT174-09
    expect(evaluateFormula('=COM.MICROSOFT.CONVERT(10,"invalid","invalid")', ctx)).toMatchObject({ status: "ERROR", errorCode: "#N/A" });
    expect(evaluateFormula('=COM.MICROSOFT.CONVERT(10,"","")', ctx)).toMatchObject({ status: "ERROR", errorCode: "#N/A" });
    expect(evaluateFormula('=COM.MICROSOFT.CONVERT(10,"m","m")', ctx)).toMatchObject({ status: "OK", value: 10 });
    expect(evaluateFormula('=COM.MICROSOFT.CONVERT(25,"C","C")', ctx)).toMatchObject({ status: "OK", value: 25 });

    // RT174-10
    const r3dOct = evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.OCT2DEC(Sheet1:Sheet2!A1:A2))", ctx);
    expect(r3dOct).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    const r3dConv = evaluateFormula('=ARRAYFORMULA(COM.MICROSOFT.CONVERT(Sheet1:Sheet2!B1:B2,"in","cm"))', ctx);
    expect(r3dConv).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // RT174-11
    const rArity = evaluateFormula('=ARRAYFORMULA(COM.MICROSOFT.COMPLEX(B1:B2,-3,"j",99))', ctx);
    expect(rArity).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });
});
