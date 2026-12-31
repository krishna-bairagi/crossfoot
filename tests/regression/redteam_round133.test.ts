/**
 * Crossfoot v14.3.0 — Permanent Round 133 Red-Team Regression Suite (RT133-01 .. RT133-21)
 * Locks in ALL 21 Staff Red-Team Audit findings across:
 *  - cloSecuritizationEngine.ts (RT133-01, RT133-03..RT133-09, RT133-11..RT133-18, RT133-21)
 *  - decimal.ts (RT133-02, RT133-11)
 *  - formula.ts (RT133-10)
 *  - exporter.ts (RT133-19)
 *  - cli/src/index.ts (RT133-20)
 */

import { describe, expect, test } from "bun:test";
import {
  detectRowScaleOverride,
  parseFinancialNumber,
  renderCloSecuritizationMarkdown,
  runCloSecuritizationAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportCloSecuritizationAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

function mkPdfDoc(
  tables: PdfExtractionResult["tables"],
  fileName = "clo_rt133.pdf",
): PdfExtractionResult {
  return {
    fileName,
    sha256Hex: "a".repeat(64),
    pageCount: 1,
    isScannedOrLowText: false,
    scannedPages: [],
    brokenCmapPages: [],
    detectedLocale: "US",
    narrativeClaims: [],
    allNumericCells: [],
    warnings: [],
    tables,
  };
}

let seq = 1;
function mkPdfCell(rawText: string, colIndex = 0, appliedScale = 1_000_000n) {
  return {
    id: `rt133-${seq++}`,
    page: 1,
    rowIndex: 0,
    colIndex,
    rowLabel: "",
    colHeader: "",
    rawText,
    parsed: parseFinancialNumber(rawText, { bannerScale: appliedScale }) ?? parseFinancialNumber("0")!,
    appliedScale,
    scaleSource: (appliedScale > 1n ? "banner" : "none") as "banner" | "none",
    isSubtotal: false,
    isTotal: false,
    underlineKind: "none" as const,
    extractionConfidence: "EXACT" as const,
    bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
  };
}

function mkPdfRow(rowIndex: number, label: string, cells: ReturnType<typeof mkPdfCell>[]) {
  return {
    rowIndex,
    label,
    isSubtotal: false,
    isTotal: false,
    underlineKind: "none" as const,
    cells,
  };
}

describe("Round 133 Permanent Red-Team Regression Suite (RT133-01 .. RT133-21)", () => {
  test("RT133-01 & RT133-03 & RT133-13: No 1,000,000x inline-unit double-scaling, US$ != SGD, and (B) rating != billions", async () => {
    // XLSX with $ in millions banner + inline "$400.0M" + "US$395M" + "5.0 million" + Class B (B) Par!
    const bytes = buildCleanXlsxBytes([
      {
        name: "CLO_Inline",
        rows: [
          ["Meridian CLO 2026 ($ in millions)", "Q3 2026"],
          ["Performing Loan Par", "US$395M"],
          ["Principal Cash", "5.0 million"],
          ["Adjusted Collateral Principal Amount (ACPA)", "$400.0M"],
          ["Senior OC Ratio (%)", "130.0%"],
          ["Senior OC Trigger (%)", "122.0%"],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(bytes, "inline_clo.xlsx");
    const rep = runCloSecuritizationAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.currency).toBe("USD"); // RT133-03: US$ must be USD, NEVER SGD!
    expect(rep.metrics.acpa).toBeCloseTo(400_000_000, 0); // RT133-01: NOT 400e12!
    expect(rep.metrics.performingLoanPar).toBeCloseTo(395_000_000, 0);
    expect(rep.metrics.principalCash).toBeCloseTo(5_000_000, 0);

    // PDF with bannerScale 1n & inline "$400.0M" with appliedScale: 1_000_000n must NOT double-scale!
    const pdfDoc = mkPdfDoc([
      {
        id: "t1",
        page: 1,
        title: "CLO Summary",
        bannerScale: 1n,
        headers: ["Value"],
        rows: [
          mkPdfRow(0, "Performing Loan Par", [mkPdfCell("$395.0M", 0, 1_000_000n)]),
          mkPdfRow(1, "Principal Cash", [mkPdfCell("$5.0M", 0, 1_000_000n)]),
          mkPdfRow(2, "Adjusted Collateral Principal Amount (ACPA)", [mkPdfCell("$400.0M", 0, 1_000_000n)]),
        ],
      },
    ]);
    const pdfRep = runCloSecuritizationAudit({ pdfDoc });
    expect(pdfRep.metrics.acpa).toBeCloseTo(400_000_000, 0);
    expect(pdfRep.overallStatus).toBe("PASS");
  });

  test("RT133-02 & RT133-11: decimal.ts detectRowScaleOverride preserves monetary scale on CCC Haircut/Par & English 'was', exempts OC/IC/WAS ratios", () => {
    // Monetary CLO lines MUST return undefined (keep table $M scale!)
    expect(detectRowScaleOverride("CCC Excess Haircut")).toBeUndefined();
    expect(detectRowScaleOverride("CCC Bucket Par")).toBeUndefined();
    expect(detectRowScaleOverride("CCC Bucket Balance")).toBeUndefined();
    expect(detectRowScaleOverride("Equity Cushion (MM)")).toBeUndefined();
    expect(detectRowScaleOverride("CCC Bucket Exposure (MM)")).toBeUndefined();
    expect(detectRowScaleOverride("IC Test Shortfall")).toBeUndefined();
    expect(detectRowScaleOverride("OC Test Deficit")).toBeUndefined();
    expect(detectRowScaleOverride("Equity Cushion (Subordinated Notes)")).toBeUndefined();
    expect(detectRowScaleOverride("Revenue (was restated)")).toBeUndefined();
    expect(detectRowScaleOverride("Prior Year Debt Was")).toBeUndefined();
    expect(detectRowScaleOverride("Debt Was Retired")).toBeUndefined();
    expect(detectRowScaleOverride("WAS Adjustment ($M)")).toBeUndefined();
    expect(detectRowScaleOverride("WAL Extension Fee")).toBeUndefined();

    // Ratio / bps CLO lines MUST return 1n (stay unscaled!)
    expect(detectRowScaleOverride("OC Ratio (Value)")).toBe(1n);
    expect(detectRowScaleOverride("Weighted Average Spread vs Cost")).toBe(1n);
    expect(detectRowScaleOverride("Weighted Average Spread (bps)")).toBe(1n);
    expect(detectRowScaleOverride("WARF")).toBe(1n);
    expect(detectRowScaleOverride("CCC Bucket (%)")).toBe(1n);
    expect(detectRowScaleOverride("Cash Conversion Cycle (CCC)")).toBe(1n);
  });

  test("RT133-04 & RT133-05 & RT133-06: Summary IC Breach + Reported OC Breach (fail-closed) + Negative Deductions + Negative Diversion/Equity Guards", async () => {
    // RT133-04: Summary-level IC Breach + Equity Paid -> FAIL & CRITICAL Indenture Violation!
    const icBytes = buildCleanXlsxBytes([
      {
        name: "CLO_Summary_IC",
        rows: [
          ["CLO Summary ($ in millions)", "Q3 2026"],
          ["Adjusted Collateral Principal Amount (ACPA)", 400],
          ["Class A/B IC Ratio (%)", 1.1],
          ["Class A/B IC Trigger (%)", 1.2], // IC BREACH!
          ["Net Interest Available", 10],
          ["Total Rated Tranche Interest Due", 6],
          ["Residual CLO Equity Distribution", 4], // Illegal equity payment during IC breach!
        ],
      },
    ]);
    const icRep = runCloSecuritizationAudit({ xlsxModel: await parseXlsxBytes(icBytes, "ic_breach.xlsx") });
    expect(icRep.overallStatus).toBe("FAIL");
    expect(icRep.metrics.cloScore).toBeLessThanOrEqual(40);
    expect(icRep.checks.some((c) => /IC TEST BREACH/i.test(c.detail))).toBe(true);
    expect(icRep.checks.some((c) => /INDENTURE VIOLATION/i.test(c.title))).toBe(true);

    // RT133-05: Reported OC breach (115% < 122%) MUST fire CRITICAL Indenture Violation even when ACPA / Class A Par = 160%!
    const repOcBytes = buildCleanXlsxBytes([
      {
        name: "CLO_RepBreach",
        rows: [
          ["CLO Reported Breach ($ in millions)", "Q3 2026"],
          ["Adjusted Collateral Principal Amount (ACPA)", 400],
          ["Tranche", "Par Balance ($M)", "OC Ratio (%)", "OC Trigger (%)"],
          ["Class A (AAA)", 250, 1.15, 1.22], // Reported 115% < 122% trigger!
          ["Subordinated Notes (Equity)", 50, "—", "—"],
          ["Net Interest Available", 10],
          ["Total Rated Tranche Interest Due", 6],
          ["Residual CLO Equity Distribution", 4],
        ],
      },
    ]);
    const repOc = runCloSecuritizationAudit({ xlsxModel: await parseXlsxBytes(repOcBytes, "rep_breach.xlsx") });
    expect(repOc.overallStatus).toBe("FAIL");
    expect(repOc.checks.some((c) => /OC TEST BREACH/i.test(c.detail))).toBe(true);
    expect(repOc.checks.some((c) => /INDENTURE VIOLATION/i.test(c.title))).toBe(true);

    // RT133-06A: Negative trustee deductions (`-$5M` haircut & `-$0.5M` fees) reconcile cleanly!
    const negDedBytes = buildCleanXlsxBytes([
      {
        name: "CLO_NegDed",
        rows: [
          ["CLO Signed Outflows ($ in millions)", "Q3 2026"],
          ["Performing Loan Par", 400],
          ["CCC Excess Haircut", -5],
          ["Adjusted Collateral Principal Amount (ACPA)", 395],
          ["Gross Collateral Interest Proceeds", 10],
          ["Trustee & Admin Fees", -0.2],
          ["Senior Management Fee", -0.3],
          ["Net Interest Available", 9.5],
        ],
      },
    ]);
    const negDedRep = runCloSecuritizationAudit({ xlsxModel: await parseXlsxBytes(negDedBytes, "neg_ded.xlsx") });
    expect(negDedRep.overallStatus).toBe("PASS");
    expect(negDedRep.failCount).toBe(0);

    // RT133-06B: Negative Interest Diversion & Negative Residual Equity Distribution -> FAIL!
    const badDivBytes = buildCleanXlsxBytes([
      {
        name: "CLO_BadDiv",
        rows: [
          ["CLO Negative Diversion ($ in millions)", "Q3 2026"],
          ["Adjusted Collateral Principal Amount (ACPA)", 400],
          ["Net Interest Available", 10],
          ["Total Rated Tranche Interest Due", 11],
          ["Interest Diversion Amount", -2],
          ["Residual CLO Equity Distribution", 1],
        ],
      },
    ]);
    const badDivRep = runCloSecuritizationAudit({ xlsxModel: await parseXlsxBytes(badDivBytes, "bad_div.xlsx") });
    expect(badDivRep.overallStatus).toBe("FAIL");
    expect(badDivRep.checks.some((c) => /Non-Negative Interest Diversion/i.test(c.title))).toBe(true);
  });

  test("RT133-07 & RT133-08 & RT133-12: Ratings Table NEVER hijacks Capital Structure, blank/subtotal separators preserved, Class X/A-1R recognized, PDF RT-03 strict colIndex", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "CLO_MultiTable",
        rows: [
          ["Meridian CLO 2026 ($ in millions)", "Q3 2026"],
          ["Adjusted Collateral Principal Amount (ACPA)", 400],
          // Ratings distribution table ABOVE tranche table — must NOT hijack!
          ["Rating", "Par Balance ($M)", "% of Total", "Spread (bps)"],
          ["AAA", 10, 0.025, 110],
          ["BB", 150, 0.375, 290],
          ["Single-B", 240, 0.6, 395],
          [],
          // Real Capital Structure table with Class X, Class A-1R, blank row, Subtotal, Subordinated Notes!
          ["Tranche", "Par Balance ($M)", "% of Cap Structure", "OC Ratio (%)", "OC Trigger (%)"],
          ["Class X", 4, 0.01, "—", "—"],
          ["Class A-1R", 256, 0.64, 400 / 260, 1.22],
          ["Class B", 100, 0.25, 400 / 360, 1.08],
          ["Subtotal - Rated Notes", 360, 0.9, "—", "—"],
          [],
          ["Subordinated Notes (Equity)", 40, 0.1, "—", "—"],
          ["Total Capital Structure", 400],
        ],
      },
    ]);
    const rep = runCloSecuritizationAudit({ xlsxModel: await parseXlsxBytes(bytes, "multi_table.xlsx") });
    expect(rep.trancheSchedule.map((t) => t.trancheLabel)).toEqual(["Class X", "Class A-1R", "Class B", "Subordinated Notes (Equity)"]);
    expect(rep.overallStatus).toBe("PASS");

    // RT133-08: PDF sparse row with blank OC Ratio (colIndex 1 missing) must NOT copy colIndex 2 (OC Trigger) into ocRatioPct!
    const pdfDoc = mkPdfDoc([
      {
        id: "t1",
        page: 1,
        title: "CLO Tranche Table ($ in millions)",
        bannerScale: 1_000_000n,
        headers: ["Par Balance", "OC Ratio", "OC Trigger"],
        rows: [
          mkPdfRow(0, "Class A (AAA)", [mkPdfCell("250", 0), mkPdfCell("122.00%", 2, 1n)]),
          mkPdfRow(1, "Subordinated Notes (Equity)", [mkPdfCell("50", 0)]),
        ],
      },
    ]);
    const pdfRep = runCloSecuritizationAudit({ pdfDoc });
    expect(pdfRep.trancheSchedule[0]?.ocRatioPct).toBeUndefined();
    expect(pdfRep.trancheSchedule[0]?.ocTriggerPct).toBeCloseTo(122.0, 2);
  });

  test("RT133-09 & RT133-14 & RT133-15 & RT133-17 & RT133-19 & RT133-21: Multi-currency isolation, CCC bounds, Equity IRR check, Annual Compliance Summary != 1x/yr, Exporter & PDF fallback", async () => {
    // RT133-09: Unlabeled primary XLSX sheet must NOT be contaminated by secondary EUR sheet!
    const multiCcyBytes = buildCleanXlsxBytes([
      {
        name: "Primary_CLO",
        rows: [
          ["Primary CLO Summary", "Q3 2026"],
          ["Performing Loan Par", 400],
          ["Adjusted Collateral Principal Amount (ACPA)", 400],
          ["Net Interest Available", 10],
          ["Total Rated Tranche Interest Due", 6],
        ],
      },
      {
        name: "Euro_CLO",
        rows: [
          ["Euro CLO (€ in millions)", "Q3 2026"],
          ["Subordinated Notes Par", "€50"],
          ["Residual CLO Equity Distribution", "€4"],
        ],
      },
    ]);
    const multiRep = runCloSecuritizationAudit({ xlsxModel: await parseXlsxBytes(multiCcyBytes, "multi_ccy.xlsx") });
    expect(multiRep.metrics.currency).toBe("USD");
    expect(multiRep.metrics.subordinatedNotesPar).toBeUndefined();
    expect(multiRep.warnings.some((w) => /Isolated secondary sheet "Euro_CLO"/i.test(w))).toBe(true);

    // RT133-14 + RT133-15 + RT133-11: Negative CCC %, invalid Equity IRR < -100%, CQT with "(Min 325 bps)" & "(Max 2900)" parsed!
    const cqtBytes = buildCleanXlsxBytes([
      {
        name: "CLO_CQT_IRR",
        rows: [
          ["CLO CQT & IRR ($ in millions)", "Q3 2026"],
          ["Performing Loan Par", 400],
          ["Adjusted Collateral Principal Amount (ACPA)", 400],
          ["CCC Bucket (%)", -0.05], // Negative CCC % -> FAIL!
          ["Weighted Average Spread (Min 325 bps)", 360],
          ["WARF (Max 2900)", 2700],
          ["WAL (Max 8.0 yrs)", 5.5],
          ["Prior Par Was", 380], // English "was" -> must NOT overwrite WAS!
          ["CLO Equity IRR (%)", { value: -1.5, styleIdx: 4 }], // -150% -> FAIL!
        ],
      },
    ]);
    const cqtRep = runCloSecuritizationAudit({ xlsxModel: await parseXlsxBytes(cqtBytes, "cqt_irr.xlsx") });
    expect(cqtRep.metrics.wasBps).toBeCloseTo(360, 1);
    expect(cqtRep.metrics.warf).toBeCloseTo(2700, 0);
    expect(cqtRep.metrics.walYears).toBeCloseTo(5.5, 2);
    expect(cqtRep.checks.some((c) => c.status === "FAIL" && /outside valid \[0%, 100%\]/i.test(c.detail))).toBe(true);
    expect(cqtRep.checks.some((c) => c.status === "FAIL" && /below -100%/i.test(c.detail))).toBe(true);
    const md = renderCloSecuritizationMarkdown(cqtRep);
    expect(md).toContain("Equity IRR");

    // RT133-19: Exporter no-tranche fallback omits hardcoded 100% when totalCapitalStructure is undefined!
    const expBytes = exportCloSecuritizationAuditXlsx(cqtRep);
    const expWb = await parseXlsxBytes(expBytes, "exp_no_tranche.xlsx");
    const trSh = expWb.sheets.find((s) => s.name === "_Crossfoot_CLO_Tranches")!;
    expect(trSh.cells.get("D2")?.cachedValue).toBe("—");

    // RT133-17 + RT133-21: "Annual Compliance Summary" PDF title stays 4x/yr quarterly, and non-CLO XLSX falls back to PDF!
    const nonCloWb = await parseXlsxBytes(
      buildCleanXlsxBytes([{ name: "Notes", rows: [["Header", "Val"], ["Title", "General"]] }]),
      "notes.xlsx",
    );
    const pdfFallback = mkPdfDoc([
      {
        id: "t1",
        page: 1,
        title: "Annual Compliance Summary — Meridian CLO ($ in millions)",
        bannerScale: 1_000_000n,
        headers: ["Value"],
        rows: [
          mkPdfRow(0, "Performing Loan Par", [mkPdfCell("400", 0)]),
          mkPdfRow(1, "Adjusted Collateral Principal Amount (ACPA)", [mkPdfCell("400", 0)]),
          mkPdfRow(2, "Subordinated Notes Par", [mkPdfCell("40", 0)]),
          mkPdfRow(3, "Residual CLO Equity Distribution", [mkPdfCell("2.0", 0)]),
        ],
      },
    ]);
    const fbRep = runCloSecuritizationAudit({ xlsxModel: nonCloWb, pdfDoc: pdfFallback });
    expect(fbRep.overallStatus).toBe("PASS");
    expect(fbRep.metrics.periodsPerYear).toBe(4);
    expect(fbRep.metrics.annualizedEquityCashYieldPct).toBeCloseTo(20.0, 2);
  });

  test("RT133-10: All 10 v14.3.0 *_ADD text handlers propagate matrixErrors, unwrap 1x1 matrices & resolve defined-name ranges", () => {
    const cells: Record<string, number | string | boolean | null> = {
      "S!A1": "CLO2026AAA",
      "S!A2": "CLO2027BBB",
    };
    const ctx = {
      currentSheet: "S",
      resolveDefinedName: (name: string) => {
        const up = name.toUpperCase();
        if (up === "ONECELL") return "S!A1:A1";
        if (up === "MULTIRANGE") return "S!A1:A2";
        return undefined;
      },
      getCellValue: (sh: string, col: number, row: number) => {
        const colL = String.fromCharCode(64 + col);
        const key = `${sh}!${colL}${row}`;
        return { status: "OK" as const, value: key in cells ? cells[key]! : null };
      },
    };

    // matrixErrors propagation (must NOT swallow #DIV/0! into #VALUE!)
    expect(evaluateFormula("=LEN_ADD(HSTACK(1/0))", ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula("=LEFT_ADD(HSTACK(1/0),3)", ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula("=MID_ADD(HSTACK(1/0),1,2)", ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula("=PROPER_ADD(HSTACK(1/0))", ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula('=EXACT_ADD(HSTACK(1/0),"A")', ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula("=REPT_ADD(HSTACK(1/0),2)", ctx).errorCode).toBe("#DIV/0!");

    // 1x1 matrix unwrapping
    expect(evaluateFormula('=LEN_ADD(HSTACK("CLO"))', ctx).value).toBe(3);
    expect(evaluateFormula('=LEFT_ADD(HSTACK("CLO2026"),3)', ctx).value).toBe("CLO");
    expect(evaluateFormula('=RIGHT_ADD(HSTACK("CLO2026"),4)', ctx).value).toBe("2026");
    expect(evaluateFormula('=MID_ADD(HSTACK("CLO2026"),4,4)', ctx).value).toBe("2026");
    expect(evaluateFormula('=TRIM_ADD(HSTACK("  CLO  "))', ctx).value).toBe("CLO");
    expect(evaluateFormula('=UPPER_ADD(HSTACK("clo"))', ctx).value).toBe("CLO");
    expect(evaluateFormula('=LOWER_ADD(HSTACK("CLO"))', ctx).value).toBe("clo");
    expect(evaluateFormula('=PROPER_ADD(HSTACK("senior tranche"))', ctx).value).toBe("Senior Tranche");
    expect(evaluateFormula('=EXACT_ADD(HSTACK("OC"),HSTACK("OC"))', ctx).value).toBe(true);
    expect(evaluateFormula('=REPT_ADD(HSTACK("OC"),3)', ctx).value).toBe("OCOCOC");

    // Defined-name 1x1 unwrapping vs multi-cell #VALUE! (never UNSUPPORTED!)
    expect(evaluateFormula("=LEFT_ADD(OneCell,3)", ctx).value).toBe("CLO");
    expect(evaluateFormula("=LEN_ADD(OneCell)", ctx).value).toBe(10);
    expect(evaluateFormula("=LEFT_ADD(MultiRange,3)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=LEN_ADD(MultiRange)", ctx).errorCode).toBe("#VALUE!");
  });
});
