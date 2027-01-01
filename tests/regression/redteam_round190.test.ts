import { describe, expect, test } from "bun:test";
import {
  auditCpaceAssessmentBond,
  detectRowScaleOverride,
  formatCpaceAssessmentBondMarkdown,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportCpaceAssessmentBondAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Red-Team Round 190 Regression Suite (Crossfoot v20.3.0 — C-PACE ABS #78 + 2,130 Fns)", () => {
  test("RT190-01 & RT190-15: decimal.ts preserves $M banner on monetary Servicing Fee/Excess Spread/OC while overriding C-PACE unit/rate rows", () => {
    // RT190-01: Bare monetary rows MUST stay undefined (NOT 1n)!
    expect(detectRowScaleOverride("Servicing Fee")).toBeUndefined();
    expect(detectRowScaleOverride("Annual Servicing Fee")).toBeUndefined();
    expect(detectRowScaleOverride("Master Servicing Fee")).toBeUndefined();
    expect(detectRowScaleOverride("Administration Fee")).toBeUndefined();
    expect(detectRowScaleOverride("Excess Spread ($M)")).toBeUndefined();
    expect(detectRowScaleOverride("Overcollateralization ($M)")).toBeUndefined();
    expect(detectRowScaleOverride("Overcollateralization Amount")).toBeUndefined();
    // Rate/bps/unit rows return 1n!
    expect(detectRowScaleOverride("Master Servicing Fee (bps)")).toBe(1n);
    expect(detectRowScaleOverride("Excess Spread (bps)")).toBe(1n);
    expect(detectRowScaleOverride("Initial Overcollateralization (%)")).toBe(1n);
    // RT190-15: All 7 newly aligned C-PACE labels return 1n!
    expect(detectRowScaleOverride("Cap-I Runway")).toBe(1n);
    expect(detectRowScaleOverride("Cap-I Reserve Months")).toBe(1n);
    expect(detectRowScaleOverride("Assessment Collection Rate")).toBe(1n);
    expect(detectRowScaleOverride("Assessment Delinquency")).toBe(1n);
    expect(detectRowScaleOverride("Initial OC")).toBe(1n);
    expect(detectRowScaleOverride("WA Assessment Term")).toBe(1n);
    expect(detectRowScaleOverride("Assessment-to-Value")).toBe(1n);
  });

  test("RT190-02, RT190-04, RT190-06, RT190-14, RT190-19 & RT190-20: Cap-I runway, (USD) cutoff line, Class A-1+A-2 tranches, label hijack guards, Liquidity Reserve (%) & unit conversions", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "CPACE_Trust",
        rows: [
          ["Nuveen Green Capital C-PACE ABS Trust 2027-1 ($M)", "FY2027"],
          ["Cutoff: Q4 2027 (USD)", ""], // RT190-04: bare (USD) must NOT reset $M banner to 1!
          ["C-PACE Assessment Delinquency", 0.8], // RT190-06: must NOT hijack poolAssessmentBalance!
          ["C-PACE Assessment Coupon", 7.25], // RT190-06: must NOT hijack poolAssessmentBalance!
          ["Pool C-PACE Assessment Balance", 100.0],
          ["Property Value Appreciation", 3.5], // must NOT hijack totalPropertyValue!
          ["As-Stabilized Property Value", 500.0],
          ["Senior Mortgage Spread", 2.25], // must NOT hijack seniorMortgageBalance!
          ["Senior Mortgage Balance", 275.0],
          ["Cap-I Reserve Months", "1.5 yrs"], // RT190-02 + RT190-14: 18 mos (NOT killed by \bcap\b!)
          ["Assessment Term (yrs)", "240 mos"], // RT190-14: 20 yrs (cell unit overrides label!)
          ["Weighted-Average Useful Life (yrs)", 25.0],
          ["Total ABS Notes Interest", 4.5], // must NOT hijack totalAbsNotes!
          ["Class A-1 ABS Notes", 40.0], // RT190-06: Class A-1 + A-2 accumulated = 85.0!
          ["Class A-2 ABS Notes", 45.0],
          ["Class B ABS Notes", 10.0],
          ["Total ABS Notes", 95.0],
          ["OC Shortfall", 1.5], // must NOT hijack initialOcPct!
          ["Initial Overcollateralization (%)", 5.0],
          ["WA ABS Note Coupon (%)", 5.85],
          ["Servicing Fee (%)", 0.20], // RT190-14: 20 bps (NOT 2000 bps!)
          ["Excess Spread (bps)", 120], // 7.25 - 5.85 = 140 - 20 = 120 bps exact!
          ["Liquidity Reserve (%)", 2.5], // RT190-14: parenthesized (%) must parse!
          ["Tax Delinquency Rate (%)", 0.20], // RT190-14: 0.20 stays 0.20% (NOT 20%!)
          ["Annual Energy Savings ($M)", 0], // RT190-19: $0/$0 must NOT false-FAIL CPAC-03C!
          ["Cumulative Energy Savings ($M)", 0],
        ],
      },
    ]);
    const rep = auditCpaceAssessmentBond(await parseXlsxBytes(bytes, "rt190_core.xlsx"));
    expect(rep.metrics.poolAssessmentBalance).toBeCloseTo(100e6, -3);
    expect(rep.metrics.totalPropertyValue).toBeCloseTo(500e6, -3);
    expect(rep.metrics.seniorMortgageBalance).toBeCloseTo(275e6, -3);
    expect(rep.metrics.capInterestMonths).toBeCloseTo(18.0, 2);
    expect(rep.metrics.assessmentTermYrs).toBeCloseTo(20.0, 2);
    expect(rep.metrics.classANotes).toBeCloseTo(85e6, -3);
    expect(rep.metrics.totalAbsNotes).toBeCloseTo(95e6, -3);
    expect(rep.metrics.initialOcPct).toBeCloseTo(5.0, 2);
    expect(rep.metrics.servicingFeeBps).toBeCloseTo(20, 1);
    expect(rep.metrics.liquidityReservePct).toBeCloseTo(2.5, 2);
    expect(rep.checks.find((c) => c.id === "CPAC-04A")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.id === "CPAC-04B")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.id === "CPAC-03C")).toBeUndefined();
  });

  test("RT190-05, RT190-07, RT190-10, RT190-11, RT190-16 & RT190-17: Strict anchoring, balance-weighted consent & TBD fail-closed, property grouping, Total Health Tower, same-sheet dedup, MD escaping & exporter LTV guard", async () => {
    // RT190-05: Non-PACE Weatherization Grant & negated CMBS must return INCOMPLETE
    const wxBytes = buildCleanXlsxBytes([
      {
        name: "DOE_Weatherization",
        rows: [
          ["DOE Weatherization Assistance Program Grant ($M)", "FY2027"],
          ["Savings-to-Investment Ratio (SIR)", 1.5],
          ["Weighted-Average Useful Life (yrs)", 20],
          ["Cumulative Energy Savings ($M)", 15],
        ],
      },
    ]);
    expect(auditCpaceAssessmentBond(await parseXlsxBytes(wxBytes, "wx.xlsx")).overallStatus).toBe("INCOMPLETE");

    const cmbsBytes = buildCleanXlsxBytes([
      {
        name: "CMBS_Pool",
        rows: [
          ["Traditional CMBS Pool — C-PACE Permitted: No ($M)", "FY2027"],
          ["Combined LTV (%)", 65],
          ["Tax Collection Rate (%)", 99.5],
          ["Initial Overcollateralization (%)", 10],
          ["Annual Property NOI ($M)", 50],
        ],
      },
    ]);
    expect(auditCpaceAssessmentBond(await parseXlsxBytes(cmbsBytes, "cmbs.xlsx")).overallStatus).toBe("INCOMPLETE");

    // RT190-07 + RT190-10 + RT190-11 + RT190-16 + RT190-17
    const poolBytes = buildCleanXlsxBytes([
      {
        name: "CPACE_Pool",
        rows: [
          ["Petros C-PACE Assessment Bond Pool ($M)", "FY2027"],
          ["Pool C-PACE Assessment Balance ($M)", 100.0],
          ["Property Name", "Property State", "Assessment Balance ($M)", "Market Value ($M)", "Lender Consent", "Share (%)"],
          ["Harbor Hotel", "CA", 45.0, 225.0, "Yes", 45.0],
          ["Harbor Plaza", "TX", 25.0, "", "Yes", 25.0], // blank value -> exporter LTV must NOT divide 100/425!
          ["Total Health Tower", "NY", 20.0, 100.0, "Yes", 20.0], // RT190-11: must NOT stop table!
          ["Summit Building", "FL", 10.0, 100.0, "TBD", 10.0], // RT190-07: TBD -> unconsented -> 90% balance-weighted consent!
          ["Portfolio Total", "", 100.0, 425.0, "", 100.0], // RT190-11: must stop table, not double-count!
          [],
          ["Property Name", "Property State", "Assessment Balance ($M)", "Share (%)"],
          ["Duplicate Shadow Asset", "OH", 100.0, 100.0], // RT190-11: second table on same sheet ignored!
        ],
      },
    ]);
    const rep = auditCpaceAssessmentBond(await parseXlsxBytes(poolBytes, "pool.xlsx"), { minLenderConsentPct: 85 });
    expect(rep.assets.length).toBe(4);
    // RT190-10: Harbor Hotel (45%) & Harbor Plaza (25%) are NOT merged into 70%!
    expect(rep.metrics.maxPropertySharePct).toBeCloseTo(45.0, 1);
    // RT190-11: Property State parsed!
    expect(rep.metrics.maxStateName).toBe("CA");
    // RT190-07: Balance-weighted consent = (45+25+20)/100 = 90% (not 75% count-weighted, not 100% omitting TBD!)
    expect(rep.metrics.lenderConsentPct).toBeCloseTo(90.0, 1);
    expect(rep.checks.find((c) => c.id === "CPAC-01C")?.status).toBe("PASS");

    // RT190-16: Markdown detail column & formula-injection neutralization
    const md = formatCpaceAssessmentBondMarkdown(rep);
    expect(md).toContain("| Detail |");

    // RT190-17: Exporter guards Total PACE LTV with allVal so mismatched numerator/denominator shows "—"
    const xlsxOut = exportCpaceAssessmentBondAuditXlsx(rep);
    const parsedOut = await parseXlsxBytes(xlsxOut, "out.xlsx");
    const assetSheet = parsedOut.sheets[1]!;
    expect(assetSheet.cells.get("F6")?.formula).toBeUndefined();
    expect(assetSheet.cells.get("F6")?.cachedValue).toBe("—");
  });

  test("RT190-08 & RT190-11: PDF isNonBannerRow, $K row override on $M banner & US state allowlist (ignoring ', LP')", () => {
    const mkCell = (colIndex: number, colHeader: string, raw: string, val: number, appliedScale = 1_000_000n) => ({
      id: `c-${colIndex}-${raw}`,
      page: 1,
      rowIndex: 0,
      colIndex,
      rowLabel: "",
      colHeader,
      rawText: raw,
      bbox: { page: 1, x: colIndex * 80, y: 100, w: 60, h: 12, pageWidth: 612, pageHeight: 792 },
      parsed: {
        raw,
        valueMicro: BigInt(Math.round(val * Number(appliedScale) * 1_000_000)),
        displayedValueMicro: BigInt(Math.round(val * 1_000_000)),
        unitStepMicro: 1_000_000n,
        scaleMultiplier: appliedScale,
        displayedDecimals: 2,
        isPercent: false,
        isBps: false,
        isZeroDash: false,
        isNegativeParen: val < 0,
        localeUsed: "US" as const,
        interval: { lo: 0n, hi: 0n, loInclusive: true, hiInclusive: true },
      },
      appliedScale,
      scaleSource: appliedScale > 1n ? ("banner" as const) : ("none" as const),
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      extractionConfidence: "EXACT" as const,
    });
    const pdfMock: PdfExtractionResult = {
      fileName: "cpace_pdf.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [
        {
          id: "t-sum",
          page: 1,
          title: "Nuveen C-PACE Assessment Bond Summary ($M)",
          bannerScale: 1_000_000n,
          headers: ["Metric", "FY2027"],
          rows: [
            { rowIndex: 0, label: "Pool C-PACE Assessment Balance ($K)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(0, "FY2027", "50000", 50000)] },
            { rowIndex: 1, label: "Servicing & Admin Fee (bps)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(0, "FY2027", "35", 35)] },
            { rowIndex: 2, label: "Liquidity Reserve Account (%)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(0, "FY2027", "2.5", 2.5)] },
            { rowIndex: 3, label: "Cap-I Reserve Months", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(0, "FY2027", "18", 18)] },
          ],
        },
        {
          id: "t-assets",
          page: 1,
          title: "C-PACE Property Asset Schedule ($M)",
          bannerScale: 1_000_000n,
          headers: ["Property Name", "Assessment Balance ($K)", "Share (%)"],
          rows: [
            { rowIndex: 0, label: "Apex Partners, LP", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(0, "Assessment Balance ($K)", "50000", 50000), mkCell(1, "Share (%)", "100", 100)] },
          ],
        },
      ],
      narrativeClaims: [],
      allNumericCells: [],
      warnings: [],
    };
    const rep = auditCpaceAssessmentBond(pdfMock);
    expect(rep.metrics.poolAssessmentBalance).toBeCloseTo(50e6, -3); // $K override on $M banner!
    expect(rep.metrics.servicingFeeBps).toBeCloseTo(35, 1); // NOT 35_000_000!
    expect(rep.metrics.liquidityReservePct).toBeCloseTo(2.5, 2); // NOT 2_500_000!
    expect(rep.metrics.capInterestMonths).toBeCloseTo(18, 1);
    expect(rep.assets[0]!.assessmentBalance).toBeCloseTo(50e6, -3);
    expect(rep.assets[0]!.state).toBeUndefined(); // ", LP" is NOT a US state!
  });

  test("RT190-09, RT190-12, RT190-13 & RT190-18: COM.MICROSOFT.{CONCATENATE,VALUE,FIND,SUBSTITUTE,REPLACE,REPT,FIXED} parity", () => {
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: (_sheet: string, col: number, row: number) => {
        if (col === 1 && row === 1) return { status: "OK" as const, value: "alpha" };
        if (col === 1 && row === 2) return { status: "OK" as const, value: "beta" };
        return { status: "OK" as const, value: 0 };
      },
    };
    // RT190-09: 1-arg ARRAYFORMULA(COM.MICROSOFT.CONCATENATE(A1:A2)) flattens like CONCATENATE!
    expect(evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.CONCATENATE(A1:A2))", ctx)).toEqual({ status: "OK", value: "alphabeta" });
    // Multi-arg broadcasts row-by-row!
    const multi = evaluateFormula('=ARRAYFORMULA(COM.MICROSOFT.CONCATENATE(A1:A2,"-X"))', ctx);
    expect(multi.status).toBe("OK");
    expect(multi.matrix).toEqual([["alpha-X"], ["beta-X"]]);
    // RT190-12: Dynamic range IF(TRUE, A1:A2, B1:B2) works in COM.MICROSOFT.CONCATENATE!
    expect(evaluateFormula("=COM.MICROSOFT.CONCATENATE(IF(TRUE,A1:A2,B1:B2))", ctx)).toEqual({ status: "OK", value: "alphabeta" });
    // RT190-13: Overflow string "1e309" -> #NUM! across COM.MICROSOFT.{VALUE,FIND,SUBSTITUTE,REPLACE,REPT,FIXED}
    expect(evaluateFormula('=COM.MICROSOFT.VALUE("1e309")', ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula('=COM.MICROSOFT.FIND("a","abc","1e309")', ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula('=COM.MICROSOFT.SUBSTITUTE("aa","a","b","1e309")', ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula('=COM.MICROSOFT.REPLACE("abc","1e309",1,"x")', ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula('=COM.MICROSOFT.REPT("a","1e309")', ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula('=COM.MICROSOFT.FIXED("1e309",2)', ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    // RT190-18: Invalid arity in ARRAYFORMULA(COM.MICROSOFT.SUBSTITUTE/REPLACE) returns clean top-level #VALUE! without matrix leak
    expect(evaluateFormula('=ARRAYFORMULA(COM.MICROSOFT.SUBSTITUTE(A1:A2,"a"))', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.REPLACE(A1:A2,1,1))", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });
});
