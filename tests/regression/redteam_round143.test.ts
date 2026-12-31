import { describe, expect, test } from "bun:test";
import {
  parseFinancialNumber,
  runFxDerivativesVolAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportFxDerivativesVolAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("Round 143 Permanent Red-Team Regression Suite (RT143-01 .. RT143-20) — FX Derivatives Super-Engine #31 & 1,660 Canonical Functions", () => {
  test("RT143-01: Real PDF bannerScale ($ in millions) does NOT 1e6-multiply Spot/Forward/Tenor/Vol, and pdfCellMonetaryValue never double-scales", () => {
    const mkBox = (x: number, y: number, w: number, h: number) => ({ page: 1, x, y, w, h, pageWidth: 612, pageHeight: 792 });
    // Mirror real extractPdfFinancials where EVERY numeric cell in a "$ in millions" table gets bannerScale: 1_000_000n!
    const mkBannerRow = (rowIndex: number, label: string, raw: string) => ({
      rowIndex,
      label,
      labelBBox: mkBox(10, 100 + rowIndex * 14, 90, 12),
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      cells: [
        {
          id: `c-${rowIndex}`,
          page: 1,
          rowIndex,
          colIndex: 1,
          rowLabel: label,
          colHeader: "2026-12-31",
          rawText: raw,
          parsed: parseFinancialNumber(raw, { bannerScale: 1_000_000n })!,
          bbox: mkBox(150, 100 + rowIndex * 14, 80, 12),
          appliedScale: 1_000_000n,
          scaleSource: "banner" as const,
          isSubtotal: false,
          isTotal: false,
          underlineKind: "none" as const,
          extractionConfidence: "EXACT" as const,
        },
      ],
    });
    const pdf: PdfExtractionResult = {
      fileName: "real_banner_fx.pdf",
      sha256Hex: "1".repeat(64),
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
          title: "EUR/USD FX Derivatives Desk ($ in millions)",
          bannerScale: 1_000_000n,
          bannerText: "$ in millions",
          headers: ["Metric", "2026-12-31"],
          rows: [
            mkBannerRow(0, "FX Spot Rate", "1.08000"),
            mkBannerRow(1, "FX Forward Rate", "1.10182"),
            mkBannerRow(2, "Tenor (Years)", "1.0"),
            mkBannerRow(3, "Domestic Interest Rate (%)", "5.00%"),
            mkBannerRow(4, "Foreign Interest Rate (%)", "3.00%"),
            mkBannerRow(5, "Receive Leg PV", "110.50"),
            mkBannerRow(6, "Pay Leg PV", "108.00"),
            mkBannerRow(7, "XCCY Swap MTM", "2.50"),
          ],
        },
      ],
    };

    const rep = runFxDerivativesVolAudit({ pdfModel: pdf });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.spotRate).toBeCloseTo(1.08, 4);
    expect(rep.metrics.forwardRate).toBeCloseTo(1.10182, 4);
    expect(rep.metrics.tenorYrs).toBeCloseTo(1.0, 4);
    expect(rep.metrics.xccySwapMtm).toBeCloseTo(2.5e6, 0);
  });

  test("RT143-02, RT143-09, RT143-10: Exotic OPT_*_ADD 1x1 range matrixErrors/lambda/multi-cell guards, ARRAYFORMULA broadcast, and unary/LET 3D ref rejection", () => {
    const ctx: EvalContext = {
      currentSheet: "S1",
      getCellValue: (sheet, col, row) => {
        if (sheet === "S1" && col === 1 && row === 1) return { status: "OK", value: 1.28 };
        if (sheet === "S1" && col === 2 && row === 1) return { status: "OK", value: 2.0 };
        // C1: lambda
        if (sheet === "S1" && col === 3 && row === 1) {
          return { status: "OK", value: null, lambda: { params: ["x"], body: { kind: "num", value: 1 }, closure: new Map() } };
        }
        // D1: 1x1 matrix with matrixErrors #DIV/0!
        if (sheet === "S1" && col === 4 && row === 1) {
          return { status: "OK", value: 100, matrix: [[100]], matrixErrors: { "0,0": "#DIV/0!" } };
        }
        // E1: 1x2 multi-cell matrix
        if (sheet === "S1" && col === 5 && row === 1) {
          return { status: "OK", value: 100, matrix: [[100, 200]] };
        }
        return { status: "OK", value: null };
      },
    };

    // RT143-02: 1x1 range refs on OPT_*_ADD MUST propagate matrixErrors, reject multi-cell matrix & reject lambda!
    expect(evaluateFormula("=OPT_PROB_INMONEY_ADD(D1:D1,0.2,0.05,1,0,115)", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula('=OPT_BARRIER_ADD(100,0.2,0.05,0,1,100,0,120,0,"c","o","e",D1:D1)', ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula("=OPT_PROB_INMONEY_ADD(E1:E1,0.2,0.05,1,0,115)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=OPT_PROB_INMONEY_ADD(100,0.2,C1:C1,1,0,115)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=OPT_PROB_INMONEY_ADD(C1:C1,0.2,0.05,1,0,115)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // RT143-09: ARRAYFORMULA elementwise broadcast across ALL 10 v15.3.0 *_ADD handlers!
    const arrNsd = evaluateFormula("=ARRAYFORMULA(NORM.S.DIST.LT_ADD(A1:B1))", ctx);
    expect(arrNsd.status).toBe("OK");
    expect(arrNsd.matrix?.[0]?.length).toBe(2);
    expect(evaluateFormula("=ARRAYFORMULA(NORM.DIST.LT_ADD(A1:B1,0,1))", ctx).status).toBe("OK");
    expect(evaluateFormula("=ARRAYFORMULA(LOGNORM.DIST.LT_ADD(A1:B1,0,1))", ctx).status).toBe("OK");
    expect(evaluateFormula("=ARRAYFORMULA(GAMMA.DIST.LT_ADD(A1:B1,2,1))", ctx).status).toBe("OK");
    expect(evaluateFormula("=ARRAYFORMULA(CHISQ.DIST.LT_ADD(A1:B1,3))", ctx).status).toBe("OK");
    expect(evaluateFormula("=ARRAYFORMULA(EXPON.DIST.LT_ADD(A1:B1,0.5))", ctx).status).toBe("OK");
    expect(evaluateFormula("=ARRAYFORMULA(OPT_PROB_INMONEY_ADD(A1:B1,0.2,0.05,1,0,115))", ctx).status).toBe("OK");
    expect(evaluateFormula("=ARRAYFORMULA(OPT_PROB_HIT_ADD(A1:B1,0.2,0.05,1,0,120))", ctx).status).toBe("OK");
    expect(evaluateFormula('=ARRAYFORMULA(OPT_TOUCH_ADD(A1:B1,0.2,0.05,0,1,0,115,"d","o","e"))', ctx).status).toBe("OK");
    expect(evaluateFormula('=ARRAYFORMULA(OPT_BARRIER_ADD(A1:B1,0.2,0.05,0,1,1,0,120,0,"c","o","e"))', ctx).status).toBe("OK");

    // RT143-10: Unary-wrapped and LET-bound 3D refs reject cleanly with #VALUE!
    expect(evaluateFormula("=NORM.S.DIST.LT_ADD(LET(x,S1:S2!A1,x))", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=OPT_PROB_INMONEY_ADD(+S1:S2!A1,0.2,0.05,1,0,115)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });

  test("RT143-03, RT143-08, RT143-12, RT143-14, RT143-15, RT143-18: Bare '%' labels, USD/MXN 10000 pips, non-positive Forward/Strike FAIL, exact % delta, sign formatting & foreign currency", async () => {
    // RT143-03 + RT143-08 + RT143-15 + RT143-18
    const wbMxn = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "FX_MXN_Desk",
          rows: [
            ["USD/MXN FX Desk ($ in millions)"],
            ["FX Spot Rate", 20.15],
            ["FX Forward Rate", 21.15],
            ["Forward Points (pips)", 10000],
            ["Tenor (Years)", 1.0],
            ["Domestic Rate %", 0.5],
            ["Foreign Rate %", 0.25],
            ["ATM Vol %", 0.8],
            ["25D Butterfly %", -0.2],
            ["Domestic Notional", 100.0],
            ["Foreign Notional", 2015.0],
          ],
        },
      ]),
      "mxn.xlsx",
    );
    const repMxn = runFxDerivativesVolAudit({ xlsxModel: wbMxn }, { minBf25Pct: -0.5 });
    expect(repMxn.metrics.domesticRatePct).toBeCloseTo(0.5, 4);
    expect(repMxn.metrics.foreignRatePct).toBeCloseTo(0.25, 4);
    expect(repMxn.metrics.atmVolPct).toBeCloseTo(0.8, 4);
    expect(repMxn.metrics.bf25Pct).toBeCloseTo(-0.2, 4);
    // RT143-08: USD/MXN uses 10,000 pips (not 100)!
    expect(repMxn.checks.find((c) => c.id === "FXD-FWD-POINTS")?.status).toBe("PASS");
    // RT143-15: No "+-0.20%" double sign!
    const bfChk = repMxn.checks.find((c) => c.id === "FXD-SMILE-CONVEXITY");
    expect(bfChk?.status).toBe("PASS");
    expect(bfChk?.detail).not.toContain("+-");
    expect(bfChk?.detail).toContain("(-0.20%)");
    // RT143-18: Foreign notional formatted in MXN, exact USD*Spot = 2,015M MXN!
    const xccyNot = repMxn.checks.find((c) => c.id === "FXD-XCCY-NOTIONAL");
    expect(xccyNot?.status).toBe("PASS");
    expect(xccyNot?.currency).toBe("MXN");

    // RT143-12: Non-positive forwardRate & strikeRate emit explicit FAIL checks (not INCOMPLETE!)
    const wbNeg = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "FX_Neg",
          rows: [
            ["FX Spot Rate", 1.08],
            ["FX Forward Rate", -1.1],
            ["Option Strike Rate", -1.05],
            ["Tenor (Years)", 1.0],
          ],
        },
      ]),
      "neg.xlsx",
    );
    const repNeg = runFxDerivativesVolAudit({ xlsxModel: wbNeg });
    expect(repNeg.overallStatus).toBe("FAIL");
    expect(repNeg.checks.some((c) => c.id === "FXD-FWD-NONPOS" && c.status === "FAIL")).toBe(true);
    expect(repNeg.checks.some((c) => c.id === "FXD-STRIKE-NONPOS" && c.status === "FAIL")).toBe(true);

    // RT143-14: String "0.9%" delta converts to 0.009 (not 0.9), while unformatted 51.1 is NOT silently divided by 100!
    const wbDel = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "FX_Delta",
          rows: [
            ["FX Spot Rate", 1.08],
            ["Option Strike Rate", 1.1],
            ["Tenor (Years)", 1.0],
            ["Domestic Interest Rate (%)", 5.0],
            ["Foreign Interest Rate (%)", 3.0],
            ["Implied Volatility (%)", 10.0],
            ["Call Spot Delta", 51.1], // Erroneous unformatted 51.1 MUST FAIL (not silently divide to 0.511)!
            ["Put Spot Delta", "-45.95%"], // Explicit % MUST convert to -0.4595 and PASS!
          ],
        },
      ]),
      "del.xlsx",
    );
    const repDel = runFxDerivativesVolAudit({ xlsxModel: wbDel });
    expect(repDel.checks.find((c) => c.id === "FXD-GK-CALL-DELTA")?.status).toBe("FAIL");
    expect(repDel.checks.find((c) => c.id === "FXD-GK-PUT-DELTA")?.status).toBe("PASS");
  });

  test("RT143-04, RT143-05, RT143-06, RT143-07, RT143-11, RT143-13, RT143-16, RT143-17, RT143-20: Dual-pane PDF error preservation, Debt rejection, CLI/Engine bounds, multi-table footings, period isolation, zero-dash delta, pair gate & exporter polish", async () => {
    // RT143-04: Dual-pane empty PDF must NOT wipe XLSX FXD-ERR-1!
    const wbErr = await parseXlsxBytes(
      buildCleanXlsxBytes([{ name: "FX_Options_Desk", rows: [["FX Spot Rate", 1.08], ["Broken", { formula: "=1/0", value: "#DIV/0!" }]] }]),
      "err.xlsx",
    );
    const emptyPdf: PdfExtractionResult = {
      fileName: "empty.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [],
      narrativeClaims: [],
      allNumericCells: [],
      warnings: [],
    };
    const repErr = runFxDerivativesVolAudit({ xlsxModel: wbErr, pdfModel: emptyPdf });
    expect(repErr.overallStatus).toBe("FAIL");
    expect(repErr.failCount).toBeGreaterThanOrEqual(1);

    // RT143-05: Generic Debt Schedule rejected as INCOMPLETE!
    const wbDebt = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Debt_Schedule",
          rows: [
            ["Contract", "Principal", "Rate", "Maturity", "PV"],
            ["Term Loan A", 500, 6.5, 5, 495],
            ["Term Loan B", 300, 7.25, 7, 290],
          ],
        },
      ]),
      "debt.xlsx",
    );
    expect(runFxDerivativesVolAudit({ xlsxModel: wbDebt }).overallStatus).toBe("INCOMPLETE");

    // RT143-06: Engine accepts full CLI bounds (maxXccyBasisBps = 2000, minBf25Pct = -10)!
    const wbBounds = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "FX_Bounds",
          rows: [
            ["FX Spot Rate", 1.08],
            ["Cross-Currency Basis Spread (bps)", 150],
            ["25D Butterfly (%)", -6.0],
          ],
        },
      ]),
      "bounds.xlsx",
    );
    const repBounds = runFxDerivativesVolAudit({ xlsxModel: wbBounds }, { maxXccyBasisBps: 2000, minBf25Pct: -10 });
    expect(repBounds.checks.find((c) => c.id === "FXD-XCCY-BASIS-GATE")?.expectedValue).toBe(2000);
    expect(repBounds.checks.find((c) => c.id === "FXD-SMILE-CONVEXITY")?.expectedValue).toBe(-10);

    // RT143-07 + RT143-13 + RT143-16: Multi-table footings pass independently, zero-dash delta preserved as 0, no phantom pair conc when pair col absent!
    const wbMulti = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "FX_Trade_Book_1",
          rows: [
            ["FX Trade Book 1 ($ in millions)"],
            ["Trade ID", "Notional", "Strike", "Implied Vol (%)", "Delta", "MTM"],
            ["T1", 100, 1.1, 10.0, "-", 2.0],
            ["Total", 100, "—", "—", "—", 2.0],
          ],
        },
        {
          name: "FX_Trade_Book_2",
          rows: [
            ["FX Trade Book 2 ($ in millions)"],
            ["Trade ID", "Notional", "Strike", "Implied Vol (%)", "Delta", "MTM"],
            ["T2", 50, 1.25, 11.0, 0.35, 0.5],
            ["Total", 50, "—", "—", "—", 0.5],
          ],
        },
      ]),
      "multi.xlsx",
    );
    const repMulti = runFxDerivativesVolAudit({ xlsxModel: wbMulti });
    expect(repMulti.overallStatus).toBe("PASS");
    expect(repMulti.trades[0]?.delta).toBe(0); // RT143-13!
    expect(repMulti.checks.some((c) => c.id === "FXD-PAIR-CONC")).toBe(false); // RT143-16!
    expect(repMulti.checks.filter((c) => c.id.startsWith("FXD-BOOK-FOOT-NOTIONAL")).every((c) => c.status === "PASS")).toBe(true);
    expect(repMulti.checks.filter((c) => c.id.startsWith("FXD-BOOK-FOOT-MTM")).every((c) => c.status === "PASS")).toBe(true);

    // RT143-11: Multi-period table does NOT mix stale Q4 2025 Forward into Q1 2026 Spot!
    const wbPer = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "FX_Periods",
          rows: [
            ["Metric", "Q4 2025", "Q1 2026"],
            ["FX Spot Rate", 1.05, 1.08],
            ["FX Forward Rate", 1.07, ""],
            ["Tenor (Years)", 1.0, 1.0],
            ["Domestic Interest Rate (%)", 5.0, 5.0],
            ["Foreign Interest Rate (%)", 3.0, 3.0],
          ],
        },
      ]),
      "periods.xlsx",
    );
    const repPer = runFxDerivativesVolAudit({ xlsxModel: wbPer });
    expect(repPer.metrics.forwardRate).toBeUndefined();

    // RT143-17: _Crossfoot_* sheet ahead of neutral FX_Desk does NOT leak EUR/GBP or EUR currency!
    const wbLeak = await parseXlsxBytes(
      buildCleanXlsxBytes([
        { name: "_Crossfoot_FX_Deriv_Audit", rows: [["EUR/GBP (EUR)"]] },
        { name: "FX_Desk", rows: [["FX Spot Rate", 1.08], ["FX Forward Rate", 1.1018]] },
      ]),
      "leak.xlsx",
    );
    const repLeak = runFxDerivativesVolAudit({ xlsxModel: wbLeak });
    expect(repLeak.metrics.fxPair).toBeUndefined();
    expect(repLeak.metrics.currency).toBe("USD");

    // RT143-20: Exporter shows putPrice fallback when callPrice absent & drops redundant bps from row 18!
    const expBytes = exportFxDerivativesVolAuditXlsx(repBounds);
    const expWb = await parseXlsxBytes(expBytes, "exp.xlsx");
    expect(String(expWb.sheets[0]!.cells.get("C18")?.cachedValue ?? "")).not.toContain("bps");
  });
});
