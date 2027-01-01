import { describe, expect, test } from "bun:test";
import {
  runLifeSettlementAudit,
  detectRowScaleOverride,
  parseFinancialNumber,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  parseXlsxBytes,
  evaluateFormula,
} from "../../packages/xlsx/src/index.ts";

describe("Round 172 Red-Team Regression Suite (Landmark Crossfoot v18.5.0 — Life-Settlement #60 & 1,950 Fns)", () => {
  test("RT172-01..03: COM.MICROSOFT.{NETWORKDAYS,WORKDAY,DAYS360} preserve UNSUPPORTED without values leak, support defined-name holiday ranges, reject LAMBDA, and unwrap 1x1 ranges/propagate matrixErrors", () => {
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: (sheet: string, col: number, row: number) => {
        if (sheet === "Sheet1" && col === 3 && row === 1) return { status: "OK" as const, value: false };
        if (sheet === "Sheet1" && col === 4 && row === 1) return { status: "OK" as const, value: 46167 }; // 2026-05-25
        if (sheet === "Sheet1" && col === 4 && row === 2) return { status: "OK" as const, value: 46153 }; // 2026-05-11
        if (sheet === "Sheet1" && col === 5 && row === 1) return { status: "UNSUPPORTED" as const, reason: "External link" };
        return { status: "OK" as const, value: null };
      },
      resolveDefinedName: (name: string) => (name.toUpperCase() === "MY_HOLIDAYS" ? "Sheet1!D1:D2" : undefined),
    };

    // RT172-01: UNSUPPORTED holiday range preserved cleanly without values: []
    const unsupNwd = evaluateFormula("=COM.MICROSOFT.NETWORKDAYS(DATE(2026,5,4),DATE(2026,5,29),E1:E1)", ctx);
    expect(unsupNwd.status).toBe("UNSUPPORTED");
    expect("values" in unsupNwd).toBe(false);
    const unsupWd = evaluateFormula("=COM.MICROSOFT.WORKDAY(DATE(2026,5,4),10,E1:E1)", ctx);
    expect(unsupWd.status).toBe("UNSUPPORTED");
    expect("values" in unsupWd).toBe(false);

    // RT172-02: Defined-name multi-cell holiday range resolves cleanly & LAMBDA rejected with #VALUE!
    const dnNwd = evaluateFormula("=COM.MICROSOFT.NETWORKDAYS(DATE(2026,5,4),DATE(2026,5,29),MY_HOLIDAYS)", ctx);
    expect(dnNwd.status).toBe("OK");
    expect(dnNwd.value).toBe(18);
    const dnWd = evaluateFormula("=COM.MICROSOFT.WORKDAY(DATE(2026,5,4),10,MY_HOLIDAYS)", ctx);
    expect(dnWd.status).toBe("OK");
    expect(dnWd.value).toBe(46161);
    const lamNwd = evaluateFormula("=COM.MICROSOFT.NETWORKDAYS(DATE(2026,5,4),DATE(2026,5,29),LAMBDA(x,x))", ctx);
    expect(lamNwd.status).toBe("ERROR");
    expect(lamNwd.errorCode).toBe("#VALUE!");

    // RT172-03: DAYS360 single-cell range method arg works & VSTACK(1/0) propagates #DIV/0!
    const d360Range = evaluateFormula("=COM.MICROSOFT.DAYS360(DATE(2026,4,15),DATE(2026,10,15),C1:C1)", ctx);
    expect(d360Range.status).toBe("OK");
    expect(d360Range.value).toBe(180);
    const d360Err = evaluateFormula("=COM.MICROSOFT.DAYS360(DATE(2026,4,15),DATE(2026,10,15),VSTACK(1/0))", ctx);
    expect(d360Err.status).toBe("ERROR");
    expect(d360Err.errorCode).toBe("#DIV/0!");
  });

  test("RT172-04: All 9 unitless/duration Life-Settlement detectRowScaleOverride exemptions return 1n while monetary rows keep undefined", () => {
    for (const lbl of [
      "Premium Reserve Runway (mos)",
      "Premium Reserve Runway",
      "Premium / Face",
      "Premium to Face",
      "Fair Value / Face",
      "Fair Value to Face",
      "Facility LTV",
      "Credit Facility LTV",
      "Fund LTV",
    ]) {
      expect(detectRowScaleOverride(lbl)).toBe(1n);
    }
    expect(detectRowScaleOverride("Premium Reserve ($M)")).toBeUndefined();
    expect(detectRowScaleOverride("Credit Facility Debt ($M)")).toBeUndefined();
    expect(detectRowScaleOverride("Portfolio Fair Value ($M)")).toBeUndefined();
  });

  test("RT172-05: PDF mismatched bannerScale ($M) vs row-label ($K) never double-scales by 1,000x", () => {
    const mkCell = (rowIndex: number, label: string, rawText: string) => {
      const ov = detectRowScaleOverride(label);
      const parsed = parseFinancialNumber(rawText, { locale: "US" })!;
      return {
        id: `c-${rowIndex}`,
        page: 1,
        rowIndex,
        colIndex: 1,
        rowLabel: label,
        colHeader: "FY2026",
        rawText,
        parsed: { ...parsed, scaleMultiplier: 1n },
        appliedScale: ov === 1n ? 1n : 1_000_000n,
        scaleSource: ov === 1n ? ("row_override" as const) : ("banner" as const),
        isSubtotal: false,
        isTotal: false,
        underlineKind: "none" as const,
        extractionConfidence: "EXACT" as const,
        bbox: { page: 1, x: 100, y: 100 + rowIndex * 14, w: 60, h: 10, pageWidth: 612, pageHeight: 792 },
      };
    };
    const pdf: PdfExtractionResult = {
      fileName: "mismatch_lifeset.pdf",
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
          title: "Life Settlement Portfolio ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Metric", "FY2026"],
          rows: [
            { rowIndex: 0, label: "Total Face Value", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(0, "Total Face Value", "1,000.0")] },
            { rowIndex: 1, label: "Portfolio Fair Value", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(1, "Portfolio Fair Value", "250.0")] },
            { rowIndex: 2, label: "Annual Premiums ($K)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(2, "Annual Premiums ($K)", "36,000")] },
            { rowIndex: 3, label: "Premium / Face (%)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(3, "Premium / Face (%)", "3.6%")] },
          ],
        },
      ],
      narrativeClaims: [],
    };
    const rep = runLifeSettlementAudit(pdf);
    expect(rep.metrics.annualPremiums).toBeCloseTo(36_000_000, 0);
    expect(rep.checks.find((c) => c.id === "LS-05A")?.status).toBe("PASS");
  });

  test("RT172-06..11: Monetary suffix guards, Fair Value/Face schedule exclusion, LE years->months, exact-dollar Policy Tape, Life-Insurer RBC & Pension LDI exclusions, fractional decVotes & carrier placeholders", async () => {
    // Traditional Life Insurer RBC model rejected
    const rbcWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Life Insurance Statutory",
          rows: [
            ["Life Insurer Statutory Valuation ($M)", "FY2026"],
            ["Risk-Based Capital (RBC) Ratio", 420],
            ["Statutory Reserves", 18000],
            ["Deferred Acquisition Costs", 2400],
            ["Net Death Benefit", 50000],
            ["Annual Premiums", 3200],
          ],
        },
      ]),
      "life_insurer_rbc.xlsx",
    );
    expect(runLifeSettlementAudit(rbcWb).overallStatus).toBe("INCOMPLETE");

    // Pension LDI Longevity Swap rejected
    const pensionWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Pension LDI",
          rows: [
            ["Defined Benefit Pension Longevity Swap ($M)", "FY2026"],
            ["Projected Benefit Obligation", 4500],
            ["Funded Status", 98],
            ["Life Expectancy", 18],
          ],
        },
      ]),
      "pension_ldi.xlsx",
    );
    expect(runLifeSettlementAudit(pensionWb).overallStatus).toBe("INCOMPLETE");

    // Valid Life-Settlement workbook testing RT172-06, 07, 08, 09 (>80-char title), 10 (unformatted decimal), 11 (Other/Unknown carrier)
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Summary",
          rows: [
            ["Meridian Longevity Opportunities Fund V — Institutional Life-Settlement Portfolio Valuation Schedule ($M)", "FY2026"],
            ["Total Face Value", 400],
            ["Portfolio Fair Value", 100],
            ["Life Expectancy Reserve ($M)", 5], // Must NOT hijack waLifeExpectancyYrs!
            ["A/E Mortality Adjustment ($M)", 2], // Must NOT hijack aeMortalityRatioPct!
            ["Facility LTV Reserve ($M)", 3], // Must NOT hijack facilityLtvPct!
            ["Weighted-Average Life Expectancy (yrs)", 7.5],
            ["FV / Face (%)", 0.25], // Unformatted decimal on explicitPct row should not poison decVotes!
            ["A/E Mortality Ratio", 0.96],
            ["Discount Rate (IRR)", 0.125],
          ],
        },
        {
          name: "Policy Tape (actual dollars)",
          rows: [
            ["Policy ID", "Carrier", "LE Yrs", "Fair Value / Face", "Face Value", "Fair Value"],
            ["P-1", "Other", 7.0, 0.25, 200_000_000, 50_000_000],
            ["P-2", "Unknown", "8.0 yrs", 0.25, 160_000_000, 40_000_000],
            ["P-3", "John Hancock", "72 mos", 0.25, 40_000_000, 10_000_000],
          ],
        },
      ]),
      "rt172_edge.xlsx",
    );
    const rep = runLifeSettlementAudit(wb);
    expect(rep.metrics.waLifeExpectancyYrs).toBeCloseTo(7.5, 2);
    expect(rep.metrics.aeMortalityRatioPct).toBeCloseTo(96.0, 2);
    expect(rep.metrics.discountRateIrrPct).toBeCloseTo(12.5, 2);
    expect(rep.metrics.scheduleSumFaceValue).toBeCloseTo(400_000_000, 0);
    expect(rep.metrics.scheduleSumFairValue).toBeCloseTo(100_000_000, 0);
    expect(rep.policies[0]?.leMonths).toBeCloseTo(84, 1);
    expect(rep.policies[1]?.leMonths).toBeCloseTo(96, 1);
    expect(rep.policies[2]?.leMonths).toBeCloseTo(72, 1);
    expect(rep.checks.find((c) => c.id === "LS-09A")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.id === "LS-09B")?.status).toBe("PASS");
    const carChk = rep.checks.find((c) => c.id === "LS-09D");
    expect(carChk?.status).toBe("PASS");
    expect(carChk?.detail).toContain("John Hancock");
    expect(carChk?.detail).not.toContain("Other");
    expect(carChk?.detail).not.toContain("Unknown");
  });
});
