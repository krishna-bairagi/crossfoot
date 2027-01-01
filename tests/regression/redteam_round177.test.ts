/**
 * Regression Suite — Round 177 Independent Staff Red-Team Audit (HISTORIC Crossfoot v19.0.0)
 * Permanently locks ALL 10 findings (RT177-01..RT177-10) across CCP Clearinghouse Cover-2 Engine (#65),
 * detectRowScaleOverride, and the 10 new v19.0.0 COM.MICROSOFT.* handlers (2,000 Canonical Functions!).
 */
import { describe, expect, test } from "bun:test";
import {
  detectRowScaleOverride,
  parseFinancialNumber,
  runCcpClearingAudit,
  type PdfExtractionResult,
  type XlsxWorkbookModel,
} from "../../packages/core/src/index.ts";
import { buildCleanXlsxBytes, evaluateFormula, parseXlsxBytes, type EvalContext } from "../../packages/xlsx/src/index.ts";

async function parseRows(
  sheets: Array<{ name: string; rows: Array<Array<string | number | { formula: string; cached?: number | string }>> }>,
  fileName = "rt177_ccp.xlsx",
): Promise<XlsxWorkbookModel> {
  const bytes = buildCleanXlsxBytes(sheets);
  return parseXlsxBytes(bytes, fileName);
}

describe("Round 177 Staff Red-Team Regressions (HISTORIC Crossfoot v19.0.0)", () => {
  test("RT177-01: PFMI Cover-2 NEVER mixes non-mutualized Initial Margin into Cover-2 mutualized resources", async () => {
    // IM = 48,000M, SITG = 200M, Total Prefunded = 49,000M (implied mutualized = 1,000M, NOT 49,000M!), Cover-2 Stress Loss = 4,000M -> 25% FAIL!
    const wb = await parseRows([
      {
        name: "CCP_Summary",
        rows: [
          ["Clearinghouse PFMI Cover-2 Disclosure ($ in millions)", "Q4 2026"],
          ["Total Initial Margin", 48000],
          ["Skin-in-the-Game (SITG)", 200],
          ["Total Prefunded Resources", 49000],
          ["Cover-2 Stress Loss", 4000],
        ],
      },
    ]);
    const rep = runCcpClearingAudit(wb);
    const c2 = rep.checks.find((c) => c.id === "CCP-02");
    expect(c2?.status).toBe("FAIL");
    expect(c2?.actualValue).toBeCloseTo(25.0, 2);

    // If BOTH DF and IM are omitted, do NOT assume Total Prefunded Resources is mutualized — emit warning!
    const wbNoImDf = await parseRows([
      {
        name: "CCP_Summary",
        rows: [
          ["Clearinghouse PFMI Cover-2 Disclosure ($ in millions)", "Q4 2026"],
          ["Total Prefunded Resources", 49000],
          ["Cover-2 Stress Loss", 4000],
          ["IM Backtest Coverage (%)", 99.6],
        ],
      },
    ]);
    const rep2 = runCcpClearingAudit(wbNoImDf);
    expect(rep2.checks.find((c) => c.id === "CCP-02")).toBeUndefined();
    expect(rep2.warnings.some((w) => /Mutualized Default Fund missing/i.test(w))).toBe(true);
  });

  test("RT177-02: Spoofed reported ratios CANNOT pass CCP-02, CCP-03, or CCP-05 when denominators are <= 0", async () => {
    const wb = await parseRows([
      {
        name: "CCP_Summary",
        rows: [
          ["QCCP Clearinghouse PFMI Disclosure ($ in millions)", "Q4 2026"],
          ["Total Initial Margin", 10000],
          ["Skin-in-the-Game (SITG)", 100],
          ["Mutualized Default Fund", 1900],
          ["Total Prefunded Resources", 12000],
          ["Cover-2 Stress Loss", 0],
          ["Cover-2 Stress Coverage (%)", 150],
          ["Minimum Regulatory Capital", 0],
          ["SITG / Min Capital (%)", 40],
          ["Qualifying Liquid Resources", 5000],
          ["Cover-2 Peak Liquidity Need", -10],
          ["QLR Cover-2 Coverage (%)", 125],
        ],
      },
    ]);
    const rep = runCcpClearingAudit(wb);
    const byId = new Map(rep.checks.map((c) => [c.id, c]));
    expect(byId.get("CCP-02")?.status).toBe("FAIL");
    expect(byId.get("CCP-02")?.actualValue).toBe(0);
    expect(byId.get("CCP-03")?.status).toBe("FAIL");
    expect(byId.get("CCP-03")?.actualValue).toBe(0);
    expect(byId.get("CCP-05")?.status).toBe("FAIL");
    expect(byId.get("CCP-05")?.actualValue).toBe(0);
    expect(rep.metrics.cover2CoveragePct).toBe(0);
    expect(rep.metrics.sitgToCapitalPct).toBe(0);
    expect(rep.metrics.qlrCover2Pct).toBe(0);
  });

  test("RT177-03: matchCcpField rejects qualifier rows (IM Backtest Exceptions, IM Excess, Minimum SITG Floor, Unfunded DF Assessment, Cover-2 Liquidity Shortfall)", async () => {
    const wb = await parseRows([
      {
        name: "CCP_Summary",
        rows: [
          ["QCCP Clearinghouse PFMI Disclosure ($ in millions)", "Q4 2026"],
          ["IM Backtest Exceptions", 2],
          ["Initial Margin Excess", 500],
          ["Minimum SITG Floor", 50],
          ["Unfunded Default Fund Assessment", 1200],
          ["Cover-2 Liquidity Shortfall", 300],
          ["Total Initial Margin", 15000],
          ["Skin-in-the-Game (SITG)", 120],
          ["Mutualized Default Fund", 2380],
          ["Total Prefunded Resources", 17500],
          ["Cover-2 Stress Loss", 2000],
          ["Minimum Regulatory Capital", 300],
          ["IM Backtest Coverage (%)", 99.6],
          ["Qualifying Liquid Resources", 5500],
          ["Cover-2 Peak Liquidity Need", 4500],
        ],
      },
    ]);
    const rep = runCcpClearingAudit(wb);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.initialMarginTotal).toBe(15_000_000_000);
    expect(rep.metrics.skinInTheGame).toBe(120_000_000);
    expect(rep.metrics.mutualizedDefaultFund).toBe(2_380_000_000);
    expect(rep.metrics.imBacktestCoveragePct).toBeCloseTo(99.6, 2);
    expect(rep.metrics.cover2LiquidityNeed).toBe(4_500_000_000);
  });

  test("RT177-04, RT177-05, RT177-06: COM.MICROSOFT.{MULTINOMIAL,SERIESSUM,MROUND} LAMBDA guard, single-pass OFFSET, Calc edge cases", () => {
    let i9Reads = 0;
    const sheetCells: Record<string, string | number> = {
      "Sheet1!A1": 2,
      "Sheet1!A2": 3,
      "Sheet1!B1": "abc",
      "Sheet1!B2": 4,
      "Sheet1!I9": -5,
    };
    const ctx: EvalContext = {
      currentSheet: "Sheet1",
      getCellValue: (sh, col, row) => {
        const colL = String.fromCharCode(64 + col);
        const k = `${sh}!${colL}${row}`;
        if (k === "Sheet1!I9") i9Reads++;
        return { status: "OK", value: sheetCells[k] ?? null };
      },
      resolveDefinedName: (name) => {
        if (name.toUpperCase() === "MYLAM") return "LAMBDA(x,x)";
        return undefined;
      },
    };

    // RT177-04: LAMBDA direct & defined-name -> #VALUE!
    expect(evaluateFormula("=COM.MICROSOFT.MULTINOMIAL(LAMBDA(x,x))", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.MULTINOMIAL(MYLAM)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // RT177-05: Single-pass OFFSET evaluation (reads I9 exactly ONCE, not twice!)
    i9Reads = 0;
    expect(evaluateFormula("=COM.MICROSOFT.MULTINOMIAL(OFFSET(A1,I9,0))", ctx)).toEqual({ status: "ERROR", errorCode: "#REF!" });
    expect(i9Reads).toBe(1);

    i9Reads = 0;
    expect(evaluateFormula("=COM.MICROSOFT.SERIESSUM(2,0,1,OFFSET(A1,I9,0))", ctx)).toEqual({ status: "ERROR", errorCode: "#REF!" });
    expect(i9Reads).toBe(1);

    // RT177-06: Calc parity fixes
    expect(evaluateFormula("=COM.MICROSOFT.SERIESSUM(0,-1,1,A1:A2)", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula("=COM.MICROSOFT.SERIESSUM(2,0,1,A1:A2*2)", ctx)).toEqual({ status: "OK", value: 16 }); // 4*1 + 6*2 = 16
    expect(evaluateFormula("=COM.MICROSOFT.MULTINOMIAL(A1,B1:B2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.MROUND(6.05,0.1)", ctx).value).toBeCloseTo(6.1, 12);
    expect(evaluateFormula("=COM.MICROSOFT.MROUND(6.0499999999,0.1)", ctx).value).toBeCloseTo(6.0, 12);
    expect(evaluateFormula("=COM.MICROSOFT.MROUND(-7.5,-5)", ctx).value).toBe(-10);
  });

  test("RT177-07 & RT177-10: CCP-06C runs even when Mutualized Default Fund is omitted & CCP-NEG flags negative member stressExposure", async () => {
    const wb = await parseRows([
      {
        name: "CCP_Summary",
        rows: [
          ["QCCP Clearinghouse Disclosure ($ in millions)", "Q4 2026"],
          ["Total Initial Margin", 10000],
          ["IM Backtest Coverage (%)", 99.6],
          ["", ""],
          ["Clearing Member", "Credit Rating", "Initial Margin ($M)", "Default Fund ($M)", "Stress Exposure ($M)"],
          ["JPMorgan Clearing", "A+", 2500, 400, -50],
          ["Goldman Sachs Clearing", "A", 2500, 400, 300],
        ],
      },
    ]);
    const rep = runCcpClearingAudit(wb);
    const c6c = rep.checks.find((c) => c.id === "CCP-06C");
    expect(c6c?.status).toBe("FAIL");
    expect(rep.metrics.scheduleSumIm).toBe(5_000_000_000);
    const neg = rep.checks.find((c) => c.id === "CCP-NEG");
    expect(neg?.status).toBe("FAIL");
    expect(neg?.detail).toContain("Stress Exposure");
  });

  test("RT177-08 & RT177-09: PDF bps conversion, decimal-ratio pct normalization, member stressExposure & SITG (SITG) scale override", () => {
    expect(detectRowScaleOverride("Skin-in-the-Game (SITG) to Capital")).toBe(1n);
    expect(detectRowScaleOverride("APC Margin Buffer (bps)")).toBe(1n);
    expect(detectRowScaleOverride("Total Initial Margin")).toBeUndefined();

    const mkCell = (rowIndex: number, colIndex: number, label: string, colHeader: string, rawText: string, bannerScale = 1_000_000n) => {
      const ov = detectRowScaleOverride(label);
      const scale = ov === 1n ? 1n : bannerScale;
      const parsed = parseFinancialNumber(rawText, { locale: "US", bannerScale: scale, allowYearLikeNumber: true })!;
      return {
        id: `c-${rowIndex}-${colIndex}`,
        page: 1,
        rowIndex,
        colIndex,
        rowLabel: label,
        colHeader,
        rawText,
        parsed,
        appliedScale: scale,
        scaleSource: ov === 1n ? ("row_override" as const) : ("banner" as const),
        isSubtotal: false,
        isTotal: false,
        underlineKind: "none" as const,
        extractionConfidence: "EXACT" as const,
        bbox: { page: 1, x: 100, y: 100 + rowIndex * 14, w: 60, h: 10, pageWidth: 612, pageHeight: 792 },
      };
    };

    const pdf: PdfExtractionResult = {
      fileName: "qccp_rt177.pdf",
      sha256Hex: "2".repeat(64),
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
          title: "QCCP Clearinghouse PFMI Disclosure ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Metric", "Q4 2026"],
          rows: [
            { rowIndex: 0, label: "Total Initial Margin", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(0, 1, "Total Initial Margin", "Q4 2026", "10000")] },
            { rowIndex: 1, label: "Skin-in-the-Game (SITG)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(1, 1, "Skin-in-the-Game (SITG)", "Q4 2026", "100")] },
            { rowIndex: 2, label: "Mutualized Default Fund", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(2, 1, "Mutualized Default Fund", "Q4 2026", "2400")] },
            { rowIndex: 3, label: "Total Prefunded Resources", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(3, 1, "Total Prefunded Resources", "Q4 2026", "12500")] },
            { rowIndex: 4, label: "Cover-2 Stress Loss", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(4, 1, "Cover-2 Stress Loss", "Q4 2026", "2000")] },
            { rowIndex: 5, label: "Cover-2 Stress Coverage", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(5, 1, "Cover-2 Stress Coverage", "Q4 2026", "1.25")] },
            { rowIndex: 6, label: "APC Margin Buffer (bps)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(6, 1, "APC Margin Buffer (bps)", "Q4 2026", "2500")] },
          ],
        },
        {
          id: "t2",
          page: 1,
          title: "Clearing Member Schedule ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Clearing Member", "Initial Margin", "Default Fund", "Stress Exposure"],
          rows: [
            {
              rowIndex: 0,
              label: "Member Alpha",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mkCell(0, 1, "Member Alpha", "Initial Margin", "5000"),
                mkCell(0, 2, "Member Alpha", "Default Fund", "1200"),
                mkCell(0, 3, "Member Alpha", "Stress Exposure", "900"),
              ],
            },
          ],
        },
      ],
      narrativeClaims: [],
    };
    const rep = runCcpClearingAudit(pdf);
    expect(rep.metrics.cover2CoveragePct).toBeCloseTo(125.0, 2);
    expect(rep.checks.find((c) => c.id === "CCP-02A")?.status).toBe("PASS");
    expect(rep.metrics.apcMarginBufferPct).toBeCloseTo(25.0, 2);
    expect(rep.checks.find((c) => c.id === "CCP-04B")?.status).toBe("PASS");
    expect(rep.members[0]?.stressExposure).toBe(900_000_000);
  });
});
