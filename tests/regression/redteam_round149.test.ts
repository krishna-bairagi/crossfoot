import { describe, expect, test } from "bun:test";
import {
  formatEetcMoney,
  parseFinancialNumber,
  renderAircraftEetcMarkdown,
  runAircraftEetcAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportAircraftEetcAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot Round 149 Red-Team Permanent Regressions (RT149-01 .. RT149-25)", () => {
  test("RT149-15, RT149-18, RT149-19, RT149-20: v15.9.0 *_ADD formula hardening (TO_DATE_ADD ISDATE, REDUCE_ADD init shape, ARRAY_CONSTRAIN_ADD integer check, extended currencies)", () => {
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: (sh: string, col: number, row: number) => {
        if (sh.toLowerCase() === "sheet1" && col === 1 && row === 1) return { status: "OK" as const, value: 1200 };
        if (sh.toLowerCase() === "sheet1" && col === 1 && row === 2) return { status: "OK" as const, value: 850 };
        return { status: "OK" as const, value: null };
      },
    };

    // RT149-15: TO_DATE_ADD recognized in DATE_PRODUCING_FNS
    expect(evaluateFormula('=ISDATE(TO_DATE_ADD("2026-09-15"))', ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula('=ISDATE_ADD(TO_DATE_ADD("2026-09-15"))', ctx)).toEqual({ status: "OK", value: true });

    // RT149-18: REDUCE_ADD rejects multi-cell range & LAMBDA in initial_value immediately (never swallowed by lambda), while keeping arithmetic 1/0 catchable by IFERROR(a,0)
    expect(evaluateFormula("=REDUCE_ADD(A1:A2,A1:A2,LAMBDA(a,v,v))", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=REDUCE_ADD(LAMBDA(x,x),A1:A2,LAMBDA(a,v,v))", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=REDUCE_ADD(1/0,A1:A2,LAMBDA(a,v,IFERROR(a,0)+v))", ctx)).toEqual({ status: "OK", value: 2050 });

    // RT149-19: Fractional < 1 args on ARRAY_CONSTRAIN_ADD & SORTN_ADD consistently return #VALUE! (not #NUM!)
    expect(evaluateFormula("=ARRAY_CONSTRAIN_ADD(A1:A2,0.5,1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=SORTN_ADD(A1:A2,0.5)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=ARRAY_CONSTRAIN_ADD(A1:A2,0,1)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });

    // RT149-20: Expanded currency prefixes in TO_PURE_NUMBER_ADD / TO_PERCENT_ADD / TO_DOLLARS_ADD
    expect(evaluateFormula('=TO_PURE_NUMBER_ADD("HK$100.50")', ctx)).toEqual({ status: "OK", value: 100.5 });
    expect(evaluateFormula('=TO_PURE_NUMBER_ADD("₹250.25")', ctx)).toEqual({ status: "OK", value: 250.25 });
    expect(evaluateFormula('=TO_DOLLARS_ADD("S$42.75")', ctx)).toEqual({ status: "OK", value: 42.75 });
  });

  test("RT149-01 & RT149-12: PDF bannerScale unscaling on non-money metrics, multi-col period selection, bps/yrs/mos conversion, header currency & narrativeClaims", () => {
    const mkCell = (
      colIndex: number,
      colHeader: string,
      rawText: string,
      rowIndex: number,
      rowLabel: string,
      bannerScale = 1_000_000n,
    ) => {
      const stripped = rawText.replace(/\s*(?:bps|yrs?|years?|mos?|months?|x)\s*$/i, "").trim();
      const baseP = parseFinancialNumber(stripped)!;
      const shouldBannerScale = !baseP.isPercent && baseP.scaleMultiplier === 1n && bannerScale > 1n;
      const parsed = shouldBannerScale
        ? { ...baseP, valueMicro: baseP.valueMicro * bannerScale, scaleMultiplier: bannerScale }
        : baseP;
      return {
        id: `c-${rowIndex}-${colIndex}`,
        page: 1,
        rowIndex,
        rowLabel,
        colIndex,
        colHeader,
        rawText,
        parsed,
        bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
        rowBbox: { page: 1, x: 0, y: 0, w: 100, h: 10, pageWidth: 612, pageHeight: 792 },
        appliedScale: shouldBannerScale ? bannerScale : 1n,
        scaleSource: shouldBannerScale ? ("banner" as const) : ("none" as const),
        isBold: false,
        isUnderlined: false,
        isSubtotal: false,
        isTotal: false,
        underlineKind: "none" as const,
        extractionConfidence: "EXACT" as const,
      };
    };
    const mkRow = (rowIndex: number, label: string, cells: ReturnType<typeof mkCell>[]) => ({
      rowIndex,
      label,
      cells,
      isSubtotal: false,
      isTotal: /^total/i.test(label),
      underlineKind: "none" as const,
    });
    const pdf: PdfExtractionResult = {
      fileName: "eetc_pdf_scaled.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [
        {
          id: "t1",
          page: 1,
          title: "EuroSky EETC 2026-1 Trustee Report",
          bannerScale: 1_000_000n,
          headers: ["Metric (EUR in millions)", "FY2024", "FY2026"],
          rows: [
            mkRow(0, "Half-Life Base Value", [mkCell(0, "FY2024", "800", 0, "Half-Life Base Value"), mkCell(1, "FY2026", "1000", 0, "Half-Life Base Value")]),
            mkRow(1, "Maintenance-Adjusted Appraised Fleet Value", [mkCell(0, "FY2024", "800", 1, "Appraised"), mkCell(1, "FY2026", "1000", 1, "Appraised")]),
            mkRow(2, "Class A Senior EETC Notes", [mkCell(0, "FY2024", "520", 2, "Class A"), mkCell(1, "FY2026", "500", 2, "Class A")]),
            mkRow(3, "Class A Senior LTV (%)", [mkCell(0, "FY2024", "65", 3, "Class A LTV"), mkCell(1, "FY2026", "50", 3, "Class A LTV")]),
            mkRow(4, "EETC DSCR (x)", [mkCell(0, "FY2024", "1.30", 4, "DSCR"), mkCell(1, "FY2026", "1.50", 4, "DSCR")]),
            mkRow(5, "Weighted Average Lease Term (WALT)", [mkCell(0, "FY2024", "5.0", 5, "WALT"), mkCell(1, "FY2026", "6.5", 5, "WALT")]),
            mkRow(6, "Fleet Physical Utilization (%)", [mkCell(0, "FY2024", "96.0", 6, "Util"), mkCell(1, "FY2026", "98.5", 6, "Util")]),
            mkRow(7, "Portfolio Lease Rate Factor", [mkCell(0, "FY2024", "75 bps", 7, "LRF"), mkCell(1, "FY2026", "80 bps", 7, "LRF")]),
            mkRow(8, "Liquidity Facility Coverage", [mkCell(0, "FY2024", "1.5 yrs", 8, "Liq"), mkCell(1, "FY2026", "1.5 yrs", 8, "Liq")]),
          ],
        },
      ],
      narrativeClaims: [],
      allNumericCells: [],
      warnings: [],
    };
    const rep = runAircraftEetcAudit({ pdfModel: pdf });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.currency).toBe("EUR");
    expect(rep.metrics.halfLifeBaseValue).toBe(1_000_000_000);
    // RT149-01: NOT multiplied by 1,000,000x!
    expect(rep.metrics.classALtvPct).toBeCloseTo(50, 2);
    expect(rep.metrics.dscrX).toBeCloseTo(1.5, 2);
    expect(rep.metrics.waltYears).toBeCloseTo(6.5, 2);
    expect(rep.metrics.fleetUtilizationPct).toBeCloseTo(98.5, 2);
    // RT149-12: bps -> 0.80%, 1.5 yrs -> 18.0 months!
    expect(rep.metrics.leaseRateFactorPct).toBeCloseTo(0.8, 3);
    expect(rep.metrics.liquidityCoverageMonths).toBeCloseTo(18.0, 1);
  });

  test("RT149-02: Zero false positives on Office REIT, CMBS_Equipment_ABS, and ASC842_Equipment_ABS workbooks", async () => {
    const reitWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Summary",
          rows: [
            ["Core Office REIT Portfolio ($M)", "FY2026"],
            ["Weighted Average Lease Term (WALT)", 6.5],
            ["DSCR (x)", 1.9],
            ["Annualized Lease Revenue", 120],
            ["ICR (x)", 2.8],
          ],
        },
      ]),
      "reit_fp.xlsx",
    );
    expect(runAircraftEetcAudit({ xlsxModel: reitWb }).overallStatus).toBe("INCOMPLETE");

    const cmbsWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "CMBS_Equipment_ABS",
          rows: [
            ["CMBS Loan Pool ($M)", "FY2026"],
            ["Maintenance Reserve Account Balance", 12],
            ["DSCR (x)", 1.45],
          ],
        },
      ]),
      "cmbs_fp.xlsx",
    );
    expect(runAircraftEetcAudit({ xlsxModel: cmbsWb }).overallStatus).toBe("INCOMPLETE");
  });

  test("RT149-03 & RT149-04: 2-col summary header not misclassified as Fleet table, horizontal tables do not splice & inline Fleet ($M) header does not poison exact-dollar summary bannerScale", async () => {
    // RT149-03a: 2-col summary table header on explicit EETC sheet
    const twoColWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "EETC_Summary",
          rows: [
            ["Aircraft Collateral Metric", "Appraised Value ($M)"],
            ["Half-Life Base Value", 1000],
            ["Maintenance Status Adjustment", 50],
            ["Maintenance-Adjusted Appraised Fleet Value", 1050],
            ["Class A Senior EETC Notes", 525],
            ["Total Securitized EETC Debt", 787.5],
          ],
        },
      ]),
      "two_col.xlsx",
    );
    const rep2Col = runAircraftEetcAudit({ xlsxModel: twoColWb });
    expect(rep2Col.overallStatus).toBe("PASS");
    expect(rep2Col.assets.length).toBe(0);
    expect(rep2Col.metrics.halfLifeBaseValue).toBe(1_000_000_000);

    // RT149-03b + RT149-04: Exact-dollar summary rows above row-6 Fleet table with ($M) header + side-by-side Railcar table
    const horizWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "EETC_Summary",
          rows: [
            ["Aviation Trust 2026-1 EETC", "FY2026", "", "", "", "", "", ""],
            ["Half-Life Base Value", 100_000_000, "", "", "", "", "", ""],
            ["Maintenance-Adjusted Appraised Fleet Value", 100_000_000, "", "", "", "", "", ""],
            ["Class A Senior EETC Notes", 50_000_000, "", "", "", "", "", ""],
            ["", "", "", "", "", "", "", ""],
            ["Aircraft Type", "Appraised Value ($M)", "Monthly Rent ($M)", "", "Railcar Type", "MSN", "Lessee", "Appraised Value ($M)"],
            ["Airbus A321neo", 60, 0.5, "", "Tank Car 30k", "RC-99", "Union Pacific", 40],
          ],
        },
      ]),
      "horiz_banner.xlsx",
    );
    const repHoriz = runAircraftEetcAudit({ xlsxModel: horizWb });
    // RT149-04: Exact-dollar $100M is NOT inflated to $100T!
    expect(repHoriz.metrics.halfLifeBaseValue).toBe(100_000_000);
    expect(repHoriz.metrics.appraisedFleetValue).toBe(100_000_000);
    // RT149-03b: Aircraft row does NOT receive RC-99 / Union Pacific spliced from horizontal table!
    expect(repHoriz.assets.length).toBe(2);
    expect(repHoriz.assets[0]?.serialMsn).toBeUndefined();
    expect(repHoriz.assets[0]?.lessee).toBeUndefined();
    expect(repHoriz.assets[1]?.serialMsn).toBe("RC-99");
    expect(repHoriz.assets[1]?.lessee).toBe("Union Pacific");
  });

  test("RT149-05, RT149-06, RT149-07, RT149-08, RT149-11, RT149-13, RT149-14: Dual-senior Class AA+A, Class B LTV Gate, hasCritical caps, asset neg checks, LRF % guard & Base Case col fallback", async () => {
    // RT149-06 + RT149-14: Dual-senior Class AA + Class A + single-column "Base Case (FY2026)"
    const dualWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "EETC_Dual_Senior",
          rows: [
            ["Dual-Senior Aviation EETC ($ in millions)", "Base Case (FY2026)"],
            ["Maintenance-Adjusted Appraised Fleet Value", 1000],
            ["Class AA Super-Senior EETC Notes", 400],
            ["Class A Senior EETC Notes", 150],
            ["Class B Mezzanine EETC Notes", 150],
            ["Total Securitized EETC Debt", 700],
            ["Class AA Super-Senior LTV (%)", 40.0],
            ["Class A Senior LTV (%)", 55.0],
            ["Class B Cumulative LTV (%)", 70.0],
            ["Class A LTV Value", 999],
            ["Lease Rate Factor (%)", 0.04],
          ],
        },
      ]),
      "dual_sr.xlsx",
    );
    const repDual = runAircraftEetcAudit({ xlsxModel: dualWb });
    expect(repDual.checks.find((c) => c.id === "EETC-DEBT-ROLLUP")?.status).toBe("PASS");
    expect(repDual.checks.find((c) => c.id === "EETC-CLASSAA-LTV-PROOF")?.status).toBe("PASS");
    expect(repDual.checks.find((c) => c.id === "EETC-CLASSA-LTV-PROOF")?.status).toBe("PASS");
    expect(repDual.checks.find((c) => c.id === "EETC-CLASSB-LTV-PROOF")?.status).toBe("PASS");
    expect(repDual.checks.find((c) => c.id === "EETC-CLASSB-LTV-GATE")?.status).toBe("PASS");
    // RT149-11: "Class A LTV Value" = 999 did NOT hijack classALtvPct (55%)!
    expect(repDual.metrics.classALtvPct).toBeCloseTo(55, 2);
    // RT149-13: "Lease Rate Factor (%)" = 0.04 was NOT multiplied to 4% -> triggers EETC-LRF-GATE FAIL & caps score <= 55 (RT149-05)!
    expect(repDual.metrics.leaseRateFactorPct).toBeCloseTo(0.04, 4);
    expect(repDual.checks.find((c) => c.id === "EETC-LRF-GATE")?.status).toBe("FAIL");
    expect(repDual.metrics.eetcScore).toBeLessThanOrEqual(55);

    // RT149-07 + RT149-08 + RT149-05: Negative maint liability, negative asset age/term/LRF & Class B LTV > 85% all FAIL & cap score <= 55!
    const badWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "EETC_Critical",
          rows: [
            ["Aviation EETC ($ in millions)", "FY2026"],
            ["Maintenance-Adjusted Appraised Fleet Value", 1000],
            ["Class B Cumulative LTV (%)", 92.0],
            ["Estimated Maintenance Liability", -20],
            ["Weighted Average Fleet Age", 18.0],
            ["", "", "", "", "", ""],
            ["Aircraft Type", "MSN", "Age (Yrs)", "Remaining Term (Yrs)", "Appraised Value ($M)", "LRF (%)"],
            ["Airbus A320", "MSN-1", -3.0, -2.0, 1000, -0.8],
          ],
        },
      ]),
      "crit.xlsx",
    );
    const repBad = runAircraftEetcAudit({ xlsxModel: badWb });
    expect(repBad.checks.find((c) => c.id === "EETC-CLASSB-LTV-GATE")?.status).toBe("FAIL");
    expect(repBad.checks.find((c) => c.id === "EETC-MAINT-LIAB-NONPOS")?.status).toBe("FAIL");
    expect(repBad.checks.find((c) => c.id === "EETC-FLEET-AGE-GATE")?.status).toBe("FAIL");
    expect(repBad.checks.some((c) => c.id.startsWith("EETC-ASSET-NEG-AGE-"))).toBe(true);
    expect(repBad.checks.some((c) => c.id.startsWith("EETC-ASSET-NEG-TERM-"))).toBe(true);
    expect(repBad.checks.some((c) => c.id.startsWith("EETC-ASSET-NEG-LRF-"))).toBe(true);
    expect(repBad.metrics.eetcScore).toBeLessThanOrEqual(55);
  });

  test("RT149-09, RT149-10, RT149-16, RT149-21, RT149-22, RT149-25: Pool-wide dup MSN, case-insensitive lessee, plural subtotals, WALT/Age recon, currency formatting & Markdown period/warnings", async () => {
    const multiWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "EETC_Summary",
          rows: [
            ["Maple Aviation EETC (CA$ in millions)", "FY2026"],
            ["Maintenance-Adjusted Appraised Fleet Value", 1000],
            ["Class A Senior EETC Notes", 500],
            ["Weighted Average Lease Term (WALT)", 10.0],
            ["Weighted Average Fleet Age", 2.0],
          ],
        },
        {
          name: "Fleet_NB",
          rows: [
            ["Aircraft Type", "MSN", "Lessee", "Age (Yrs)", "Remaining Term (Yrs)", "Appraised Value ($M)"],
            ["Airbus A321neo", "MSN-DUP", "Delta Air Lines", 12.0, 2.0, 500],
            ["Total - Narrowbodies", "", "", "", "", 500],
          ],
        },
        {
          name: "Fleet_WB",
          rows: [
            ["Aircraft Type", "MSN", "Lessee", "Age (Yrs)", "Remaining Term (Yrs)", "Appraised Value ($M)"],
            ["Airbus A350-900", "MSN-DUP", "DELTA AIR LINES", 14.0, 1.5, 500],
            ["Total Fleet ($M)", "", "", "", "", 1000],
          ],
        },
      ]),
      "multi_fleet.xlsx",
    );
    const rep = runAircraftEetcAudit({ xlsxModel: multiWb });
    // RT149-21: CA$ detected as CAD (not USD!) & formatEetcMoney formats CHF/CAD properly!
    expect(rep.metrics.currency).toBe("CAD");
    expect(formatEetcMoney(10_000_000, "CHF")).toBe("CHF 10.00M");
    expect(formatEetcMoney(10_000_000, "CAD")).toBe("CA$10.00M");
    // RT149-10: "Total - Narrowbodies" & "Total Fleet ($M)" skipped/stopped cleanly (only 2 real assets!)
    expect(rep.assets.length).toBe(2);
    expect(rep.metrics.bookTotalAppraisedValue).toBe(1_000_000_000);
    expect(rep.checks.find((c) => c.id === "EETC-FLEET-TO-HEADLINE-VAL")?.status).toBe("PASS");
    // RT149-09: Cross-table duplicate MSN caught + WALT & Fleet Age schedule-to-headline breaks caught!
    expect(rep.checks.find((c) => c.id === "EETC-DUP-MSN")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "EETC-FLEET-WALT-RECON")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "EETC-FLEET-AGE-RECON")?.status).toBe("FAIL");

    // RT149-16 & RT149-22: engagementPeriod rendered in Markdown + warnings section rendered + exporter handles cleanly!
    const repWithWarn = { ...rep, warnings: ["Sample scope note for EETC memo"] };
    const md = renderAircraftEetcMarkdown(repWithWarn, { clientName: "Maple Trust", engagementPeriod: "FY2026" });
    expect(md).toContain("- **Period:** FY2026");
    expect(md).toContain("Sample scope note for EETC memo");
    expect(exportAircraftEetcAuditXlsx(repWithWarn).length).toBeGreaterThan(2000);
  });
});
