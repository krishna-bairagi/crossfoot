import { describe, expect, test } from "bun:test";
import {
  parseFinancialNumber,
  runPensionLdiAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportPensionLdiAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v15.5.0 Round 145 Permanent Red-Team Regression Suite (RT145-01 .. RT145-15)", () => {
  test("RT145-01: Gain-only Actuarial Gain & Unrecognized Actuarial Gain (AOCI) invert positive amounts cleanly in PBO Roll-Forward & 10% Corridor Amortization", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "Pension_LDI_Gain",
        rows: [
          ["Meridian DB Plan — Actuarial Gain Scenario ($ in millions)"],
          ["Beginning PBO", 5000],
          ["Service Cost", 150],
          ["Interest Cost", 250],
          ["Actuarial Gain", 150], // Reduces PBO by 150!
          ["Benefits Paid", 250],
          ["Projected Benefit Obligation (PBO)", 5000], // 5000 + 150 + 250 - 150 - 250 = 5000!
          ["Beginning Plan Assets", 4900],
          ["Actual Return on Plan Assets", 250],
          ["Fair Value of Plan Assets", 4900],
          ["Discount Rate (%)", 5.0],
          ["Unrecognized Actuarial Gain (AOCI)", 800], // Corridor = 500, Excess = 300, /10 = -30 credit!
          ["Average Remaining Service Period (yrs)", 10],
          ["Corridor Amortization", -30],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(xlsxBytes, "gain_plan.xlsx");
    const rep = runPensionLdiAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.checks.find((c) => c.id === "LDI-PBO-ROLLFORWARD")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.id === "LDI-CORRIDOR-AMORT")?.status).toBe("PASS");
    expect(rep.metrics.actuarialLossGain).toBeCloseTo(-150e6, 0);
    expect(rep.metrics.unrecognizedGainLoss).toBeCloseTo(-800e6, 0);
  });

  test("RT145-02 + RT145-04 + RT145-05: PBO-prefixed rows never hijack PBO; PCT_FIELDS reject $M rows; non-USD CHF/CAD long banners & ($ in actual) scale accurately", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "Pension_LDI_Global",
        rows: [
          ["Global Sovereign & Corporate Pension Plan Institutional Valuation & LDI Report for Switzerland & Canada Operations (CAD in millions)"],
          ["PBO Service Cost", 100],
          ["PBO Interest Cost", 250],
          ["PBO Discount Rate (%)", 5.0],
          ["PBO Duration (yrs)", 14.5],
          ["Beginning PBO", 5000],
          ["Projected Benefit Obligation (PBO)", 5350],
          ["Fair Value of Plan Assets", 5200],
          ["LDI Allocation ($M)", 3152.5], // Monetary allocation MUST NOT populate ldiAllocationPct!
          ["Return-Seeking Allocation ($M)", 2047.5],
          ["PBO Liability DV01 ($ in actual)", 6500000], // Must stay 6.5M, NOT 6.5T!
          ["LDI Hedging Portfolio DV01 ($ in actual)", 5525000],
          ["Interest-Rate Hedge Ratio (%)", 85.0],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(xlsxBytes, "global_ldi.xlsx");
    const rep = runPensionLdiAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.pbo).toBeCloseTo(5.35e9, 0);
    expect(rep.metrics.serviceCost).toBeCloseTo(100e6, 0);
    expect(rep.metrics.interestCost).toBeCloseTo(250e6, 0);
    expect(rep.metrics.discountRatePct).toBeCloseTo(5.0, 2);
    expect(rep.metrics.ldiAllocationPct).toBeUndefined();
    expect(rep.metrics.pboDv01).toBeCloseTo(6.5e6, 0);
    expect(rep.checks.find((c) => c.id === "LDI-HEDGE-RATIO-PROOF")?.status).toBe("PASS");

    // Swiss CHF bn short banner
    const chfWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Pension_LDI_CHF",
          rows: [
            ["Swiss DB Plan (CHF bn)"],
            ["Fair Value of Plan Assets", 4.85],
            ["Projected Benefit Obligation (PBO)", 5.0],
            ["PBO Funded Ratio (%)", 97.0],
          ],
        },
      ]),
      "swiss_plan.xlsx",
    );
    const chfRep = runPensionLdiAudit({ xlsxModel: chfWb });
    expect(chfRep.metrics.planAssets).toBeCloseTo(4.85e9, 0);
    expect(chfRep.metrics.pbo).toBeCloseTo(5.0e9, 0);
  });

  test("RT145-03: PDF mandate table with Sleeve text column aligns cleanly, stops at Total (ignoring memo rows below), and protects narrative bps/scale/null", () => {
    const mkBox = (x: number, y: number, w: number, h: number) => ({ page: 1, x, y, w, h, pageWidth: 612, pageHeight: 792 });
    const mkCell = (rowIndex: number, colIndex: number, colHeader: string, raw: string, bannerScale = 1_000_000n) => ({
      id: `c-${rowIndex}-${colIndex}`,
      page: 1,
      rowIndex,
      colIndex,
      rowLabel: "",
      colHeader,
      rawText: raw,
      parsed: parseFinancialNumber(raw, { bannerScale })!,
      bbox: mkBox(100 + colIndex * 60, 100 + rowIndex * 14, 55, 12),
      appliedScale: bannerScale,
      scaleSource: "banner" as const,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      extractionConfidence: "EXACT" as const,
    });
    const pdf: PdfExtractionResult = {
      fileName: "pdf_mandates_rt145.pdf",
      sha256Hex: "a".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      allNumericCells: [],
      warnings: [],
      narrativeClaims: [
        {
          id: "nc-1",
          page: 1,
          label: "PBO Liability DV01",
          rawText: "15 bps",
          contextSnippet: "PBO Liability DV01 moved 15 bps",
          parsed: parseFinancialNumber("15 bps")!,
          bbox: mkBox(10, 40, 100, 12),
        },
        {
          id: "nc-2",
          page: 1,
          label: "Fair Value of Plan Assets",
          rawText: "$4,850",
          contextSnippet: "Fair Value of Plan Assets $4,850 (in actual dollars)",
          parsed: parseFinancialNumber("$4,850")!,
          bbox: mkBox(10, 60, 100, 12),
        },
      ],
      tables: [
        {
          id: "m1",
          page: 1,
          title: "LDI Mandate Book ($ in millions)",
          bannerScale: 1_000_000n,
          bannerText: "$ in millions",
          headers: ["Mandate Name", "Sleeve", "Market Value", "Weight (%)", "Duration (yrs)", "DV01"],
          rows: [
            {
              rowIndex: 0,
              label: "Long Corp Credit",
              labelBBox: mkBox(10, 100, 80, 12),
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              // Notice colIndex starts at 1 (Sleeve text col skipped!)
              cells: [
                mkCell(0, 1, "Market Value", "3,000"),
                mkCell(0, 2, "Weight (%)", "60.0%"),
                mkCell(0, 3, "Duration (yrs)", "14.5"),
                mkCell(0, 4, "DV01", "4.35"),
              ],
            },
            {
              rowIndex: 1,
              label: "Subtotal - LDI",
              labelBBox: mkBox(10, 114, 80, 12),
              isSubtotal: true,
              isTotal: false,
              underlineKind: "none",
              cells: [mkCell(1, 1, "Market Value", "3,000"), mkCell(1, 2, "Weight (%)", "60.0%")],
            },
            {
              rowIndex: 2,
              label: "Global Equities",
              labelBBox: mkBox(10, 128, 80, 12),
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mkCell(2, 1, "Market Value", "2,000"),
                mkCell(2, 2, "Weight (%)", "40.0%"),
                mkCell(2, 3, "Duration (yrs)", "0.0"),
                mkCell(2, 4, "DV01", "0.00"),
              ],
            },
            {
              rowIndex: 3,
              label: "Total",
              labelBBox: mkBox(10, 142, 80, 12),
              isSubtotal: false,
              isTotal: true,
              underlineKind: "double",
              cells: [
                mkCell(3, 1, "Market Value", "5,000"),
                mkCell(3, 2, "Weight (%)", "100.0%"),
                mkCell(3, 4, "DV01", "4.35"),
              ],
            },
            {
              rowIndex: 4,
              label: "Memo: Unfunded Fee Accrual",
              labelBBox: mkBox(10, 156, 80, 12),
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [mkCell(4, 1, "Market Value", "12"), mkCell(4, 2, "Weight (%)", "0.2%")],
            },
          ],
        },
      ],
    };

    const rep = runPensionLdiAudit({ pdfModel: pdf });
    expect(rep.mandates.length).toBe(2);
    expect(rep.mandates[0]!.marketValue).toBeCloseTo(3e9, 0);
    expect(rep.mandates[0]!.weightPct).toBeCloseTo(60.0, 2);
    expect(rep.mandates[0]!.durationYrs).toBeCloseTo(14.5, 2);
    expect(rep.mandates[0]!.dv01).toBeCloseTo(4.35e6, 0);
    // Narrative bps must NOT populate pboDv01; unscaled prose must NOT be multiplied by table docScale (1e6)!
    expect(rep.metrics.pboDv01).toBeUndefined();
    expect(rep.metrics.planAssets).toBeCloseTo(4850, 2);
  });

  test("RT145-06 + RT145-07 + RT145-08 + RT145-10 + RT145-11 + RT145-13: Multi-period isolation, negative/zero sanity checks, multi-table non-double-count, non-LDI error INCOMPLETE, non-contradictory hard-floor variance & exporter fallback", async () => {
    // RT145-06: FY2026 hardcoded Beginning PBO (4800) must beat FY2025 formula Beginning PBO (4400)!
    const multiPeriodWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Pension_LDI_FY2025",
          rows: [
            ["Pension Valuation FY2025 ($ in millions)"],
            ["Beginning PBO", { formula: "=4400", value: 4400 }],
            ["Service Cost", 120],
            ["Interest Cost", 220],
            ["Projected Benefit Obligation (PBO)", 4740],
            ["Fair Value of Plan Assets", 4500],
          ],
        },
        {
          name: "Pension_LDI_FY2026",
          rows: [
            ["Pension Valuation FY2026 ($ in millions)"],
            ["Beginning PBO", 4800],
            ["Service Cost", 140],
            ["Interest Cost", 252],
            ["Benefits Paid", 250],
            ["Projected Benefit Obligation (PBO)", 4942],
            ["Fair Value of Plan Assets", 4850],
          ],
        },
      ]),
      "multi_period.xlsx",
    );
    const mpRep = runPensionLdiAudit({ xlsxModel: multiPeriodWb });
    expect(mpRep.overallStatus).toBe("PASS");
    expect(mpRep.metrics.beginningPbo).toBeCloseTo(4.8e9, 0);
    expect(mpRep.checks.find((c) => c.id === "LDI-PBO-ROLLFORWARD")?.status).toBe("PASS");

    // RT145-07 + RT145-11: Negative ABO / Beg PBO / Avg Service / Hedge DV01 / Mandate duration & DV01 + NPBC implied EROA + non-contradictory ERISA variance
    const badInputsWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Pension_LDI_Bad",
          rows: [
            ["Stressed Plan ($ in millions)"],
            ["Beginning PBO", -5000],
            ["Projected Benefit Obligation (PBO)", 5000],
            ["Accumulated Benefit Obligation (ABO)", -100],
            ["Beginning Plan Assets", 4600],
            ["Fair Value of Plan Assets", 3750], // 75% funded!
            ["Service Cost", 140],
            ["Interest Cost", 252],
            ["Expected Return on Plan Assets Rate (%)", 6.5],
            ["Net Periodic Benefit Cost (NPBC)", 392], // Omits -$299M implied EROA -> MUST FAIL!
            ["Average Remaining Service Period (yrs)", -10],
            ["PBO Liability DV01", 6.5],
            ["LDI Hedging Portfolio DV01", -1.2],
          ],
        },
        {
          name: "LDI_Mandate_Book_1",
          rows: [
            ["Mandate Name", "Sleeve", "Market Value", "Weight (%)", "Duration (yrs)", "DV01"],
            ["Long Credit", "LDI", 2000, 50, -14.0, -2.5],
            ["Equities", "Return-Seeking", 2000, 50, 0, 0],
            ["Total", "", 4000, 100, "", -2.5],
          ],
        },
        {
          name: "LDI_Mandate_Book_2",
          rows: [
            ["Mandate Name", "Sleeve", "Market Value", "Weight (%)", "Duration (yrs)", "DV01"],
            ["Duplicate Fund", "LDI", 2000, 50, 10, 2],
            ["Duplicate Fund", "LDI", 2000, 50, 10, 2],
            ["Total", "", 4000, 100, "", 4],
          ],
        },
      ]),
      "bad_inputs.xlsx",
    );
    const badRep = runPensionLdiAudit({ xlsxModel: badInputsWb }, { minFundedPct: 65 });
    const badFails = new Set(badRep.checks.filter((c) => c.status === "FAIL").map((c) => c.id));
    expect(badFails.has("LDI-ABO-NEG")).toBe(true);
    expect(badFails.has("LDI-BEG-PBO-NONPOS")).toBe(true);
    expect(badFails.has("LDI-AVG-SVC-NONPOS")).toBe(true);
    expect(badFails.has("LDI-NPBC-BRIDGE")).toBe(true);
    expect(badFails.has("LDI-HEDGE-DV01-NEG")).toBe(true);
    expect(badFails.has("LDI-MANDATE-NEG-DUR-1")).toBe(true);
    expect(badFails.has("LDI-MANDATE-NEG-DV01-1")).toBe(true);
    // RT145-11: Variance on ERISA 80% FAIL must be negative (-5%), NOT +10%!
    const erisaChk = badRep.checks.find((c) => c.id === "LDI-ERISA-FUNDED-GATE")!;
    expect(erisaChk.status).toBe("FAIL");
    expect(erisaChk.variance!).toBeLessThan(0);
    // RT145-08: Primary table total MV = $4,000 (not double-counted $8,000!), dupe sheetName points to LDI_Mandate_Book_2!
    expect(badRep.metrics.mandateTotalMv).toBeCloseTo(4000, 0);
    expect(badRep.checks.find((c) => c.id === "LDI-MANDATE-DUPES")?.sheetName).toBe("LDI_Mandate_Book_2");
    // Exporter emits per-table SUM rows (not one double-counting SUM!)
    const expMultiWb = await parseXlsxBytes(exportPensionLdiAuditXlsx(badRep), "multi_exp.xlsx");
    const bookSh = expMultiWb.sheets[1]!;
    expect(String(bookSh.cells.get("A4")?.cachedValue)).toContain("Schedule 1");
    expect(String(bookSh.cells.get("A7")?.cachedValue)).toContain("Schedule 2");

    // RT145-10: Unrelated SaaS workbook with #DIV/0! MUST return INCOMPLETE (not Pension LDI FAIL!)
    const unrelatedErrWb = await parseXlsxBytes(
      buildCleanXlsxBytes([{ name: "SaaS_PL", rows: [["Revenue", 500], ["Margin", { formula: "=1/0", value: "#DIV/0!" }]] }]),
      "saas_err.xlsx",
    );
    const unrRep = runPensionLdiAudit({ xlsxModel: unrelatedErrWb });
    expect(unrRep.overallStatus).toBe("INCOMPLETE");
    expect(unrRep.failCount).toBe(0);

    // RT145-13: Zero-mandate fallback row must show 100% weight for Consolidated Trust, NOT LDI-only sleeve %!
    const noMandateWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Pension_LDI",
          rows: [
            ["Plan Summary ($ in millions)"],
            ["Fair Value of Plan Assets", 4850],
            ["Projected Benefit Obligation (PBO)", 5000],
            ["LDI Allocation (%)", 65.0],
            ["Return-Seeking Allocation (%)", 35.0],
            ["PBO Liability DV01", 6.5],
            ["LDI Hedging Portfolio DV01", 5.525],
          ],
        },
      ]),
      "no_mandates.xlsx",
    );
    const noMRep = runPensionLdiAudit({ xlsxModel: noMandateWb });
    const expNoM = await parseXlsxBytes(exportPensionLdiAuditXlsx(noMRep), "nom_exp.xlsx");
    expect(expNoM.sheets[1]!.cells.get("D2")?.cachedValue).toBe(1);
  });

  test("RT145-09 + RT145-12: ERRORTYPE_ADD, FORMULA_ADD, F.INV.LT_ADD & FORECAST.ETS.*_ADD reject OFFSET/INDIRECT/INDEX multi-cell ranges, multi-cell HSTACK arrays & SUM(3D) with #VALUE!", () => {
    const dataS = [1, 2, 3, 4];
    const dataT = [100, 120, 140, 160];
    const ctx: EvalContext = {
      currentSheet: "S1",
      getCellValue: (sh, col, row) => {
        if (sh === "Data" && col === 19 && row >= 1 && row <= 4) return { status: "OK", value: dataS[row - 1]! };
        if (sh === "Data" && col === 20 && row >= 1 && row <= 4) return { status: "OK", value: dataT[row - 1]! };
        if (col === 5 && row === 1) return { status: "ERROR", errorCode: "#DIV/0!" };
        if (col === 6 && row === 1) return { status: "OK", value: 1 };
        return { status: "OK", value: 10 };
      },
      getCellFormula: (_sh, col, row) => (col === 1 && row === 1 ? "=1+1" : undefined),
    };

    expect(evaluateFormula("=ERRORTYPE_ADD(OFFSET(E1,0,0,1,2))", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=ERRORTYPE_ADD(INDIRECT("E1:F1"))', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=ERRORTYPE_ADD(INDEX(E1:F1,0,0))", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=ERRORTYPE_ADD(HSTACK(1,1/0))", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=ERRORTYPE_ADD(SUM(S1:S2!A1))", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=F.INV.LT_ADD(SUM(S1:S2!A1),6,14)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=FORECAST.ETS.ADD_ADD(SUM(S1:S2!A1),Data!T1:T4,Data!S1:S4,0)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=FORMULA_ADD(OFFSET(A1,0,0,1,2))", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=FORMULA_ADD(INDIRECT("A1:B1"))', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=FORMULA_ADD(SUM(S1:S2!A1))", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    // Single-cell OFFSET / INDIRECT still work cleanly!
    expect(evaluateFormula("=ERRORTYPE_ADD(OFFSET(E1,0,0,1,1))", ctx)).toEqual({ status: "OK", value: 532 });
    expect(evaluateFormula('=FORMULA_ADD(INDIRECT("A1"))', ctx)).toEqual({ status: "OK", value: "=1+1" });
  });
});
