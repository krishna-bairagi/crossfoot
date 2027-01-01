/**
 * Round 176 Independent Staff Red-Team Regression Suite (Crossfoot v18.9.0)
 * Permanently locks ALL 14 findings (RT176-01 through RT176-14)!
 */

import { describe, expect, test } from "bun:test";
import {
  detectRowScaleOverride,
  parseFinancialNumber,
  renderContinuationVehicleMarkdown,
  runContinuationVehicleAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import { buildCleanXlsxBytes, evaluateFormula, parseXlsxBytes, type EvalContext } from "../../packages/xlsx/src/index.ts";

describe("Round 176 Red-Team Regression Suite (RT176-01..RT176-14)", () => {
  test("RT176-01: COM.MICROSOFT.GCD & COM.MICROSOFT.LCM resolve defined-name ranges cleanly", () => {
    const ctx: EvalContext = {
      currentSheet: "Sheet1",
      getCellValue: (_s, col, row) => ({ status: "OK", value: col === 2 && row === 1 ? 6 : col === 2 && row === 2 ? 9 : 0 }),
      resolveDefinedName: (name) => (name.toUpperCase() === "VOL_RNG_B" ? "B1:B2" : undefined),
    };
    expect(evaluateFormula("=COM.MICROSOFT.GCD(VOL_RNG_B)", ctx)).toMatchObject({ status: "OK", value: 3 });
    expect(evaluateFormula("=COM.MICROSOFT.LCM(VOL_RNG_B)", ctx)).toMatchObject({ status: "OK", value: 18 });
  });

  test("RT176-02 + RT176-10: PDF MONEY_KEYS skips trailing YoY % column; PDF extracts vintageYear/discountPct and rejects non-asset tables", () => {
    const mkCell = (rowIndex: number, colIndex: number, label: string, rawText: string, bannerScale: bigint = 1_000_000n) => ({
      id: `c-${rowIndex}-${colIndex}`,
      page: 1,
      rowIndex,
      colIndex,
      rowLabel: label,
      colHeader: "Col",
      rawText,
      parsed: parseFinancialNumber(rawText, { locale: "US" })!,
      appliedScale: bannerScale,
      scaleSource: "banner" as const,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      extractionConfidence: "EXACT" as const,
      bbox: { page: 1, x: 100, y: 100, w: 60, h: 10, pageWidth: 612, pageHeight: 792 },
    });
    const pdf: PdfExtractionResult = {
      fileName: "cv_yoy.pdf",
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
          title: "GP-Led Continuation Vehicle Summary ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Metric", "FY2026", "YoY %"],
          rows: [
            { rowIndex: 0, label: "Reference NAV", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(0, 1, "Reference NAV", "1000"), mkCell(0, 2, "Reference NAV", "12.5%", 1n)] },
            { rowIndex: 1, label: "CV Purchase Price", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(1, 1, "CV Purchase Price", "900"), mkCell(1, 2, "CV Purchase Price", "8.0%", 1n)] },
            { rowIndex: 2, label: "Crystallized Carry", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(2, 1, "Crystallized Carry", "50")] },
            { rowIndex: 3, label: "GP Rollover Capital", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(3, 1, "GP Rollover Capital", "45")] },
          ],
        },
        {
          id: "t2",
          page: 1,
          title: "Advisor Transaction Terms ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Investment", "Purchase Price ($M)"],
          rows: [{ rowIndex: 0, label: "Dummy Term", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(0, 1, "Dummy Term", "50")] }],
        },
        {
          id: "t3",
          page: 1,
          title: "CV Portfolio Companies ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Portfolio Company", "Vintage", "Reference NAV ($M)", "CV Transfer Value ($M)", "Discount (%)"],
          rows: [
            {
              rowIndex: 0,
              label: "AlphaAI",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mkCell(0, 1, "AlphaAI", "2020", 1n),
                mkCell(0, 2, "AlphaAI", "500"),
                mkCell(0, 3, "AlphaAI", "450"),
                mkCell(0, 4, "AlphaAI", "10.0%", 1n),
              ],
            },
            {
              rowIndex: 1,
              label: "BetaCloud",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mkCell(1, 1, "BetaCloud", "2021", 1n),
                mkCell(1, 2, "BetaCloud", "500"),
                mkCell(1, 3, "BetaCloud", "450"),
                mkCell(1, 4, "BetaCloud", "10.0%", 1n),
              ],
            },
          ],
        },
      ],
      narrativeClaims: [],
    };
    const rep = runContinuationVehicleAudit(pdf);
    expect(rep.metrics.referenceNav).toBe(1_000_000_000);
    expect(rep.metrics.cvPurchasePrice).toBe(900_000_000);
    expect(rep.assets.length).toBe(2); // Dummy Term rejected!
    expect(rep.assets[0]?.vintageYear).toBe("2020");
    expect(rep.assets[0]?.discountPct).toBeCloseTo(10.0, 2);
  });

  test("RT176-03 + RT176-06 + RT176-07 + RT176-08 + RT176-11: No field hijacking, trailing-\\b fix, institutional aliases, decimal.ts monetary safety, escapeMd backslash+\\r", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "CV",
          rows: [
            ["Summit GP-Led Continuation Vehicle ($M)", "FY2026"],
            ["Purchase Discount to NAV Tax", 99],
            ["Purchase Discount to NAV (CAD M)", 88],
            ["Portfolio NAV", 1000],
            ["Transfer Price", 900],
            ["Lead Investor Equity", 540],
            ["Rolling LP Equity", 180],
            ["GP Rollover Fee", 77],
            ["GP Commitment", 45],
            ["NAV-Loan Principal Repayment", 66],
            ["NAV Facility Balance", 135],
            ["Total CV Capitalization Fee", 55],
            ["Total CV Capitalization", 900],
            ["Crystallized Carry Tax", 44],
            ["Crystallized Carry", 50],
            ["GP Rollover (%) of Carry", { value: 0.90, styleIdx: 4 }],
            ["NAV Interest Expense", 12],
            ["CV Cash Flow Available", 36],
            ["Hurdle Rate", { value: 0.08, styleIdx: 4 }],
            ["CV Carry (%)", { value: 0.20, styleIdx: 4 }],
          ],
        },
        {
          name: "Fee_Schedule",
          rows: [
            ["Investment", "Purchase Price ($M)"],
            ["Placement Agent Fee", 15],
          ],
        },
      ]),
      "rt176_03.xlsx",
    );
    const rep = runContinuationVehicleAudit(wb);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.referenceNav).toBe(1_000_000_000);
    expect(rep.metrics.cvPurchasePrice).toBe(900_000_000);
    expect(rep.metrics.gpRolloverCapital).toBe(45_000_000);
    expect(rep.metrics.navLoanDebt).toBe(135_000_000);
    expect(rep.metrics.crystallizedCarry).toBe(50_000_000);
    expect(rep.metrics.gpRolloverPct).toBeCloseTo(90.0, 2);
    expect(rep.metrics.cvCarryRatePct).toBeCloseTo(20.0, 2);
    expect(rep.metrics.prefReturnHurdlePct).toBeCloseTo(8.0, 2);
    expect(rep.metrics.assetCount).toBe(0); // Fee_Schedule rejected!

    // RT176-07: Bare monetary-ambiguous labels keep $M scale
    expect(detectRowScaleOverride("CV Carry")).toBeUndefined();
    expect(detectRowScaleOverride("Status-Quo Rollover")).toBeUndefined();
    expect(detectRowScaleOverride("CV Carry (%)")).toBe(1n);
    expect(detectRowScaleOverride("Status-Quo Rollover (%)")).toBe(1n);

    // RT176-11: escapeMd neutralizes backslash before pipe and standalone \r
    const md = renderContinuationVehicleMarkdown(rep, { clientName: "Evil\\|Corp\rNext" });
    expect(md).toContain("Evil\\\\\\|Corp Next");
  });

  test("RT176-04 + RT176-05 + RT176-09 + RT176-12 + RT176-13 + RT176-14: Spoofed coverage, NAV schedule break (CV-07C), Col-B sheetUsesDec, premium wording, navRef citation & generic NAV-loan INCOMPLETE", async () => {
    // RT176-04: Zero interest + spoofed coverage -> CV-05C FAIL; negative CF + omitted interest + spoofed coverage -> metrics=0 & CV-05C FAIL
    const wbSpoof = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "CV",
          rows: [
            ["GP-Led Continuation Vehicle ($M)", "FY2026"],
            ["Reference NAV", 1000],
            ["CV Purchase Price", 900],
            ["NAV-Loan Debt", 100],
            ["CV Cash Flow Available", -10],
            ["NAV-Loan Coverage (x)", 5.0],
          ],
        },
      ]),
      "rt176_04.xlsx",
    );
    const rep4 = runContinuationVehicleAudit(wbSpoof);
    expect(rep4.checks.find((c) => c.id === "CV-05B")?.status).toBe("FAIL");
    expect(rep4.checks.find((c) => c.id === "CV-05C")?.status).toBe("FAIL");
    expect(rep4.metrics.navLoanCoverageX).toBe(0);

    // RT176-05 + RT176-13: Reference NAV schedule mismatch (CV-07C FAIL) & negative asset NAV cites navRef (B2)
    const wbNavBreak = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "CV",
          rows: [
            ["GP-Led Continuation Vehicle ($M)", "FY2026"],
            ["Reference NAV", 1000],
            ["CV Purchase Price", 900],
          ],
        },
        {
          name: "Assets",
          rows: [
            ["Portfolio Company", "Reference NAV ($M)", "CV Transfer Value ($M)"],
            ["CoA", -100, 450],
            ["CoB", 700, 450],
          ],
        },
      ]),
      "rt176_05.xlsx",
    );
    const rep5 = runContinuationVehicleAudit(wbNavBreak);
    expect(rep5.checks.find((c) => c.id === "CV-07A")?.status).toBe("PASS");
    expect(rep5.checks.find((c) => c.id === "CV-07C")?.status).toBe("FAIL");
    const neg5 = rep5.checks.find((c) => c.id === "CV-NEG");
    expect(neg5?.status).toBe("FAIL");
    expect(neg5?.refs[0]?.address).toBe("B2"); // navRef, not C2!

    // RT176-09 + RT176-12: Indented Col B unformatted decimal pcts + negative discount (premium) warning & wording
    const wbColB = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "CV",
          rows: [
            ["", "GP-Led Continuation Vehicle ($M)", "FY2026"],
            ["", "Reference NAV", 1000],
            ["", "CV Purchase Price", 1100], // 10% premium (-10% discount)
            ["", "LP Liquidity Election", 0.70],
            ["", "LP Status-Quo Rollover", 0.30],
            ["", "Preferred Return Hurdle", 0.08],
            ["", "CV Carry Rate", 0.20],
          ],
        },
      ]),
      "rt176_09.xlsx",
    );
    const rep9 = runContinuationVehicleAudit(wbColB);
    expect(rep9.metrics.lpLiquidityElectionPct).toBeCloseTo(70.0, 2);
    expect(rep9.metrics.prefReturnHurdlePct).toBeCloseTo(8.0, 2);
    expect(rep9.checks.find((c) => c.id === "CV-01")?.detail).toContain("premium");

    // RT176-14: Generic non-CV NAV-loan fund returns INCOMPLETE
    const wbGenericNav = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "RE_Fund",
          rows: [
            ["Real Estate Fund NAV-Loan Facility ($M)", "FY2026"],
            ["NAV-Loan Debt", 200],
            ["NAV-Loan LTV (%)", { value: 0.20, styleIdx: 4 }],
            ["Preferred Return Hurdle (%)", { value: 0.08, styleIdx: 4 }],
          ],
        },
      ]),
      "rt176_14.xlsx",
    );
    expect(runContinuationVehicleAudit(wbGenericNav).overallStatus).toBe("INCOMPLETE");
  });
});
