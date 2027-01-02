import { describe, expect, test } from "bun:test";
import {
  parseFinancialNumber,
  runHighSpeedRailTransitAuditFromPdf,
  runHighSpeedRailTransitAuditFromXlsx,
  type PdfExtractionResult,
  type PdfNumericCell,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("Red-Team Round 206 — Crossfoot v21.9.0 High-Speed Rail PPP (#94) & 2,290-Fn COM.MICROSOFT.* Parity Regression Lock", () => {
  test("RT206-01, RT206-02 & RT206-05: COM.MICROSOFT.B safe-integer/100k cap (no infinite loop DoS!), _arrayContext __UNION__ #VALUE! on 6 unary COM fns, and pre-1900-03-01 Gregorian WEEKNUM_OOO", () => {
    const vals: Record<string, number | string | boolean | null> = {
      "Sheet1!A1": "ＲＡ",
      "Sheet1!B1": "ＩＬ",
    };
    const ctx: EvalContext = {
      currentSheet: "Sheet1",
      getSheetIndex: (sh) => (sh === "Sheet1" ? 1 : sh === "Sheet2" ? 2 : undefined),
      getCellValue: (sh, col, row) => ({
        status: "OK",
        value: vals[`${sh}!${String.fromCharCode(64 + col)}${row}`] ?? null,
      }),
      resolveDefinedName: (name) => (name.toUpperCase() === "U" ? "(Sheet1!A1,Sheet1!B1)" : undefined),
    };

    // RT206-01: COM.MICROSOFT.B caps n > 100,000 and non-safe integers (ZERO hang / CPU DoS!)
    expect(evaluateFormula("=COM.MICROSOFT.B(1e308,0.5,1e308,1e308)", ctx).status).toBe("UNSUPPORTED");
    expect(evaluateFormula("=COM.MICROSOFT.B(200000,0.5,0,200000)", ctx).status).toBe("UNSUPPORTED");
    expect(evaluateFormula("=COM.MICROSOFT.B(14,0.35,3,6)", ctx).status).toBe("OK");

    // RT206-02: All 6 unary COM.MICROSOFT.* functions return #VALUE! (NOT UNSUPPORTED) on __UNION__ under _arrayContext
    const arrCtx: EvalContext = { ...ctx, _arrayContext: true };
    for (const fn of [
      "COM.MICROSOFT.HALFWIDTH",
      "COM.MICROSOFT.FULLWIDTH",
      "COM.MICROSOFT.ISLEAPYEAR",
      "COM.MICROSOFT.DAYSINMONTH",
      "COM.MICROSOFT.DAYSINYEAR",
      "COM.MICROSOFT.WEEKSINYEAR",
    ]) {
      expect(evaluateFormula(`=${fn}((Sheet1!A1,Sheet1!B1))`, arrCtx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
      expect(evaluateFormula(`=${fn}(U)`, arrCtx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    }

    // RT206-05: Pre-1900-03-01 Gregorian weekday shift in COM.MICROSOFT.WEEKNUM_OOO
    expect(evaluateFormula("=COM.MICROSOFT.WEEKNUM_OOO(8,2)", ctx)).toEqual({ status: "OK", value: 2 });
    expect(evaluateFormula("=COM.MICROSOFT.WEEKNUM_OOO(7,1)", ctx)).toEqual({ status: "OK", value: 2 });
    expect(evaluateFormula("=COM.MICROSOFT.WEEKNUM_OOO(46200,2)", ctx)).toEqual({ status: "OK", value: 26 });
  });

  test("RT206-03, RT206-04, RT206-07, RT206-08, RT206-09 & RT206-10: Summary-over-Detail decimal share normalization, (in B passenger-km)/ridership-in-millions banners, Station Retail EBITDA guard, Signaling/Track CapEx, currency lock + Bane NOR NOK, NFD diacritics & physical unit conversions", async () => {
    // RT206-03 + RT206-09: Summary-over-Detail overwrite normalizes decimal shares cleanly; Min DSCR closes unclosed schedule; Adif (A) stays unrated; Société du Grand Paris -> france-rail; Caltrain !== LA Metro; pkm=0 fails HSR-01!
    const wb1 = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Detail_Auths",
          rows: [
            ["Transit Authority", "Credit Rating", "Share (%)"],
            ["Transport for London (TfL)", "AA-", 0.60],
            ["Metrolinx Ontario", "AA-", 0.40],
          ],
        },
        {
          name: "RailPPP_Summary",
          rows: [
            ["Brightline HSR Concession ($M)", "FY 2026"],
            ["Route Track-km", "mi", 235],
            ["Rolling-Stock Fleet Count", 30],
            ["Annual Ridership", "35M riders"],
            ["Annual Passenger-miles (M)", 1000],
            ["On-Time Performance (%)", 97.5],
            ["Total Rail Revenue", 500],
            ["Station Retail EBITDA", 15],
            ["Rolling-Stock O&M", 50],
            ["Total OpEx", 200],
            ["Project EBITDA", 300],
            ["Signaling & Track CapEx", 250],
            ["Rolling-Stock CapEx", 750],
            ["Total Project CapEx", 1000],
            ["Senior Debt", 600],
            ["Transit Authority", "Credit Rating", "Share (%)"],
            ["Transport for London (TfL)", "AA-", 0.55],
            ["Metrolinx Ontario", "AA-", 0.45],
            ["Min DSCR", 1.15],
          ],
        },
        {
          name: "Debt_Schedule",
          rows: [
            ["Eurobond Tranche (€M)", "FY 2026"],
            ["Coupon", 4.5],
          ],
        },
      ]),
      "rt206_summary_over_detail.xlsx",
    );
    const rep1 = runHighSpeedRailTransitAuditFromXlsx(wb1);
    // RT206-03: Summary overwrite normalized to 55% + 45% = 100% PASS!
    expect(rep1.checks.find((c) => c.id === "HSR-07")?.status).toBe("PASS");
    expect(rep1.metrics.igAuthoritySharePct).toBeCloseTo(100, 1);
    expect(rep1.metrics.maxAuthoritySharePct).toBeCloseTo(55, 1);
    // RT206-09: Min DSCR NOT swallowed into authorities
    expect(rep1.authorities.length).toBe(2);
    // RT206-07: Station Retail EBITDA did NOT hijack EBITDA; Signaling & Track CapEx, Rolling-Stock Fleet Count & O&M captured!
    expect(rep1.metrics.ebitda).toBeCloseTo(300_000_000, 0);
    expect(rep1.metrics.trackSignalingCapex).toBeCloseTo(250_000_000, 0);
    expect(rep1.metrics.trainsetFleetCount).toBe(30);
    expect(rep1.metrics.crewStationOpsExpense).toBeCloseTo(50_000_000, 0);
    // RT206-08: Primary USD locked on Summary sheet (not overwritten by Debt Eurobond €M!)
    expect(rep1.currency).toBe("USD");
    // RT206-10: Route Track-km + "mi" converts to km; Passenger-miles converts to pkm; "35M riders" parses!
    expect(rep1.metrics.routeTrackKm).toBeCloseTo(235 * 1.609344, 1);
    expect(rep1.metrics.annualPassengerKm).toBeCloseTo(1000e6 * 1.609344, -2);
    expect(rep1.metrics.annualRidership).toBeCloseTo(35_000_000, 0);

    // RT206-04: "(in B passenger-km)" and "ridership in millions, amounts in EUR exact" do NOT scale monetary rows
    const wbBanner = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "HSR_Banner",
          rows: [
            ["High-Speed Rail (in B passenger-km) (ridership in millions, amounts in EUR exact)", "FY 2026"],
            ["Route Track-km", 300],
            ["Trainset Fleet Count", 24],
            ["Annual Passenger-km", 0],
            ["Total Rail Revenue", 500000000],
            ["Total OpEx", 200000000],
            ["Project EBITDA", 300000000],
            ["Transit Authority", "Share (%)"],
            ["Adif (A)", 30],
            ["Société du Grand Paris (AA-)", 30],
            ["Caltrain (BBB-)", 20],
            ["LA Metro (BB+)", 20],
          ],
        },
      ]),
      "rt206_banner.xlsx",
    );
    const repB = runHighSpeedRailTransitAuditFromXlsx(wbBanner);
    expect(repB.metrics.totalRevenue).toBeCloseTo(500_000_000, 0);
    // RT206-09: pkm=0 fails HSR-01; Adif (A) stays unrated; Société du Grand Paris -> france-rail; Caltrain !== LA Metro!
    expect(repB.checks.find((c) => c.id === "HSR-01")?.status).toBe("FAIL");
    expect(repB.authorities.find((a) => a.authority === "Adif (A)")?.creditRating).toBeUndefined();
    expect(repB.authorities.find((a) => a.authority.includes("Grand Paris"))?.authorityGroup).toBe("france-rail");
    expect(repB.authorities.find((a) => a.authority.includes("Caltrain"))?.authorityGroup).not.toBe(
      repB.authorities.find((a) => a.authority.includes("LA Metro"))?.authorityGroup,
    );

    // RT206-08: Bane NOR Oslo Corridor with "500 kr" resolves to NOK (not SEK)
    const wbNor = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Rail_Oslo",
          rows: [
            ["High-Speed Rail — Bane NOR Oslo Corridor", "FY 2026"],
            ["Route Track-km", 120],
            ["Trainset Fleet Count", 16],
            ["Total Rail Revenue", "500 kr"],
            ["Total OpEx", "200 kr"],
            ["Project EBITDA", "300 kr"],
          ],
        },
      ]),
      "bane_nor.xlsx",
    );
    expect(runHighSpeedRailTransitAuditFromXlsx(wbNor).currency).toBe("NOK");

    // RT206-08: PDF Table 1 explicit $M locked against Table 2 €M
    const mk = (page: number, rowIndex: number, colIndex: number, rowLabel: string, colHeader: string, rawText: string): PdfNumericCell => ({
      id: `p${page}-${rowIndex}-${colIndex}`,
      page,
      rowIndex,
      colIndex,
      rowLabel,
      colHeader,
      rawText,
      parsed: parseFinancialNumber(rawText)!,
      bbox: { page, x: colIndex * 80, y: rowIndex * 14, w: 60, h: 12, pageWidth: 612, pageHeight: 792 },
      appliedScale: 1n,
      scaleSource: "none",
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none",
      extractionConfidence: "EXACT",
    });
    const pdf: PdfExtractionResult = {
      fileName: "us_hsr.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 2,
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
          title: "High-Speed Rail Corridor ($M)",
          bannerScale: 1n,
          headers: ["Metric", "FY 2026"],
          rows: [
            { rowIndex: 0, label: "Route Track-km", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(1, 0, 1, "Route Track-km", "FY 2026", "200")] },
            { rowIndex: 1, label: "Trainset Fleet Count", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(1, 1, 1, "Trainset Fleet Count", "FY 2026", "20")] },
            { rowIndex: 2, label: "Total Rail Revenue", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(1, 2, 1, "Total Rail Revenue", "FY 2026", "$500")] },
            { rowIndex: 3, label: "Total OpEx", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(1, 3, 1, "Total OpEx", "FY 2026", "€200")] },
            { rowIndex: 4, label: "Project EBITDA", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(1, 4, 1, "Project EBITDA", "FY 2026", "300")] },
          ],
        },
        {
          id: "t2",
          page: 2,
          title: "European Feeder Line (€M)",
          bannerScale: 1n,
          headers: ["Metric", "FY 2026"],
          rows: [{ rowIndex: 0, label: "Cash Taxes", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(2, 0, 1, "Cash Taxes", "FY 2026", "10")] }],
        },
      ],
    };
    expect(runHighSpeedRailTransitAuditFromPdf(pdf).currency).toBe("USD");
  });

  test("RT206-06: Domain gating rejects Heathrow Airport, Freight Railcar Lease ABS & Municipal BRT, while accepting hyphenated 'Rolling-Stock PPP'", async () => {
    const rejectCases = [
      {
        name: "Heathrow_Airport",
        rows: [
          ["Heathrow Airport Terminal Expansion ($M)", "FY 2026"],
          ["Annual Ridership (M)", 40],
          ["Farebox Revenue", 500],
          ["Total Revenue", 800],
          ["Total OpEx", 300],
          ["EBITDA", 500],
          ["DSCR", 1.6],
        ],
      },
      {
        name: "Freight_Railcar_ABS",
        rows: [
          ["Freight Railcar Lease ABS 2026-1 ($M)", "FY 2026"],
          ["Annual Ridership (M)", 5],
          ["Total Revenue", 200],
          ["Total OpEx", 80],
          ["EBITDA", 120],
          ["DSCR", 1.5],
        ],
      },
      {
        name: "Municipal_BRT",
        rows: [
          ["Municipal Bus Rapid Transit Fleet PPP ($M)", "FY 2026"],
          ["Annual Ridership (M)", 25],
          ["Farebox Ticket Revenue", 120],
          ["Availability Payment Revenue", 80],
          ["Total Revenue", 200],
          ["Total OpEx", 100],
          ["EBITDA", 100],
          ["Senior Debt", 300],
          ["DSCR", 1.4],
        ],
      },
    ];
    for (const c of rejectCases) {
      const wb = await parseXlsxBytes(buildCleanXlsxBytes([c]), `${c.name}.xlsx`);
      const rep = runHighSpeedRailTransitAuditFromXlsx(wb);
      expect(rep.overallStatus).toBe("INCOMPLETE");
      expect(rep.checks.length).toBe(0);
    }

    // Hyphenated "Rolling-Stock PPP" MUST NOT false-negative!
    const wbRs = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "RollingStock_PPP",
          rows: [
            ["Rolling-Stock PPP ($M)", "FY 2026"],
            ["Total Revenue", 300],
            ["Total OpEx", 120],
            ["Project EBITDA", 180],
            ["Total Project CapEx", 1200],
            ["Senior Debt", 720],
            ["DSCR", 1.55],
          ],
        },
      ]),
      "rolling_stock_ppp.xlsx",
    );
    const repRs = runHighSpeedRailTransitAuditFromXlsx(wbRs);
    expect(repRs.overallStatus).toBe("PASS");
    expect(repRs.metrics.railType).toBe("ROLLING_STOCK_PPP");
  });
});
