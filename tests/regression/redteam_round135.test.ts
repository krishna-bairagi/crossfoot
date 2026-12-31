/**
 * Crossfoot v14.5.0 — Round 135 Permanent Red-Team Regression Suite (RT135-01 .. RT135-25)
 * Permanently locks in all 25 staff red-team fixes across:
 *  - Commodity Trading, Energy Hedging Basis, ASC 815 Effectiveness & MtM VaR Super-Engine #23
 *  - decimal.ts commodity unit-price / monetary-row exemptions
 *  - formula.ts +10 v14.5.0 Calc-24.2-Native `*_ADD` Information & Logical handlers
 *  - exporter.ts `_Crossfoot_Hedge_Book` missing-column `=SUM` guard & summary formatting
 */

import { describe, expect, test } from "bun:test";
import {
  detectRowScaleOverride,
  parseFinancialNumber,
  runCommodityTradingVarAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportCommodityTradingVarAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v14.5.0 — Round 135 Permanent Red-Team Regressions (RT135-01 .. RT135-25)", () => {
  test("RT135-01: Non-commodity tabs (Variance_Analysis, Gross_Margin) return INCOMPLETE and never leak unrelated #DIV/0! errors", async () => {
    // 1a. Pure SaaS workbook with Variance_Analysis tab containing =1/0 -> INCOMPLETE (NOT FAIL 40/F!)
    const saasWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Variance_Analysis",
          rows: [
            ["SaaS FP&A Variance Analysis ($M)", "Q4 2026"],
            ["Revenue", 100],
            ["YoY Growth", { formula: "=1/0", value: "#DIV/0!" }],
          ],
        },
      ]),
      "saas_variance.xlsx",
    );
    const saasRep = runCommodityTradingVarAudit({ xlsxModel: saasWb });
    expect(saasRep.overallStatus).toBe("INCOMPLETE");
    expect(saasRep.checks.length).toBe(0);

    // 1b. Valid Commodity_Hedge tab + unrelated Gross_Margin tab with =1/0 -> PASS (no leaked Gross_Margin error!)
    const multiWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Commodity_Hedge",
          rows: [
            ["Desk Risk Summary ($ in millions)"],
            ["Portfolio VaR", 12],
            ["VaR Limit", 20],
            ["Expected Shortfall (CVaR)", 16],
            ["Initial Margin Posted", 10],
            ["Variation Margin Posted", 5],
            ["Total Margin Posted", 15],
            ["Available Margin Liquidity", 60],
          ],
        },
        {
          name: "Gross_Margin",
          rows: [
            ["Product Margin Analysis"],
            ["Bad Cell", { formula: "=1/0", value: "#DIV/0!" }],
          ],
        },
      ]),
      "multi_tab.xlsx",
    );
    const multiRep = runCommodityTradingVarAudit({ xlsxModel: multiWb });
    expect(multiRep.overallStatus).toBe("PASS");
    expect(multiRep.checks.some((c) => c.sheetName === "Gross_Margin")).toBe(false);
  });

  test("RT135-02 + RT135-08: Net Derivative Assets / (Liabilities) classifies as netDerivativeFairValue & 'Less: CVA / DVA Adjustment' positive deduction reconciles", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Commodity_Hedge",
          rows: [
            ["Derivative Fair Value Schedule ($ in millions)"],
            ["Derivative Assets", 28.5],
            ["Derivative Liabilities", 11.5],
            ["Less: CVA / DVA Adjustment", 1.0],
            ["Net Derivative Assets / (Liabilities)", 16.0],
            ["Portfolio VaR", 10.0],
            ["VaR Limit", 20.0],
          ],
        },
      ]),
      "net_deriv_cva.xlsx",
    );
    const rep = runCommodityTradingVarAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.netDerivativeFairValue).toBeCloseTo(16_000_000, 0);
    expect(rep.checks.some((c) => c.title.includes("Net Derivative Fair Value Bridge") && c.status === "PASS")).toBe(true);

    // Negative Net Derivative Assets / (Liabilities) must NOT trigger Non-Negative Derivative Assets Guard!
    const negWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Commodity_Hedge",
          rows: [
            ["Derivative Fair Value ($ in millions)"],
            ["Net Derivative Assets / (Liabilities)", -16.0],
            ["Portfolio VaR", 10.0],
            ["VaR Limit", 20.0],
          ],
        },
      ]),
      "net_deriv_neg.xlsx",
    );
    const negRep = runCommodityTradingVarAudit({ xlsxModel: negWb });
    expect(negRep.overallStatus).toBe("PASS");
    expect(negRep.metrics.netDerivativeFairValue).toBeCloseTo(-16_000_000, 0);
  });

  test("RT135-03: decimal.ts detectRowScaleOverride preserves monetary scale for ($M)/($MM)/($K)/Revenue/Cost commodity rows", () => {
    expect(detectRowScaleOverride("Basis Differential ($M)")).toBeUndefined();
    expect(detectRowScaleOverride("Basis Differential ($MM)")).toBeUndefined();
    expect(detectRowScaleOverride("Basis Differential ($K)")).toBeUndefined();
    expect(detectRowScaleOverride("Basis Differential Loss ($M)")).toBeUndefined();
    expect(detectRowScaleOverride("Basis Differential (US$M)")).toBeUndefined();
    expect(detectRowScaleOverride("Basis Differential (€M)")).toBeUndefined();
    expect(detectRowScaleOverride("Hedge Effectiveness ($M)")).toBeUndefined();
    expect(detectRowScaleOverride("Collar Floor Cost ($M)")).toBeUndefined();
    expect(detectRowScaleOverride("Revenue ($/bbl)")).toBeUndefined();
    expect(detectRowScaleOverride("Total Impact (USD/MMBtu) ($M)")).toBeUndefined();
    // Genuine unit prices STILL stay unscaled (1n)!
    expect(detectRowScaleOverride("Realized Spot Price ($/bbl)")).toBe(1n);
    expect(detectRowScaleOverride("Basis Differential ($/bbl)")).toBe(1n);
    expect(detectRowScaleOverride("Collar Floor ($/bbl)")).toBe(1n);
  });

  test("RT135-04 + RT135-05 + RT135-06 + RT135-07 + RT135-15 + RT135-16: formula.ts *_ADD edge cases, case-insensitive ranges, OFFSET/defined names, 1e500 overflow, circular names & ARRAYFORMULA 3D", () => {
    const cells: Record<string, { status: "OK" | "ERROR"; value: string | number | boolean | null; errorCode?: "#N/A" | "#DIV/0!" }> = {
      "S!A1": { status: "OK", value: true },
      "S!A2": { status: "OK", value: 1 },
      "S!A3": { status: "OK", value: "Crossfoot" },
      "S!A5": { status: "ERROR", value: null, errorCode: "#N/A" },
      "S!A6": { status: "ERROR", value: null, errorCode: "#DIV/0!" },
    };
    const ctx = {
      currentSheet: "S",
      getCellValue: (sh: string, col: number, row: number) => {
        const key = `${sh.toUpperCase()}!${String.fromCharCode(64 + col)}${row}`;
        return cells[key] ?? { status: "OK" as const, value: null };
      },
      resolveDefinedName: (name: string) => {
        const up = name.toUpperCase();
        if (up === "BLANKREF") return "S!C9";
        if (up === "TEXTREF") return "S!A3";
        if (up === "CASE_RNG") return "s!A1:S!A2";
        if (up === "CIRC") return "CIRC";
        return undefined;
      },
    };

    // RT135-04: Case-insensitive same-sheet range in AND_ADD / OR_ADD
    expect(evaluateFormula("=AND_ADD(s!A1:S!A2)", ctx).value).toBe(true);
    expect(evaluateFormula("=OR_ADD(s!A1:S!A2)", ctx).value).toBe(true);
    expect(evaluateFormula("=AND_ADD(CASE_RNG)", ctx).value).toBe(true);

    // RT135-05: Defined names & OFFSET/IF single-cell refs ignore blank/text like direct refs
    expect(evaluateFormula("=AND_ADD(BLANKREF, TRUE)", ctx).value).toBe(true);
    expect(evaluateFormula("=AND_ADD(TEXTREF, TRUE)", ctx).value).toBe(true);
    expect(evaluateFormula("=AND_ADD(OFFSET(S!C9,0,0), TRUE)", ctx).value).toBe(true);
    expect(evaluateFormula("=AND_ADD(IF(TRUE,S!C9,S!A1), TRUE)", ctx).value).toBe(true);

    // RT135-06: OFFSET multi-cell range with errors spills a 2x1 matrix in ISERROR_ADD / ISERR_ADD
    expect(evaluateFormula("=ISERROR_ADD(OFFSET(S!A5,0,0,2,1))", ctx).matrix).toEqual([[true], [true]]);
    expect(evaluateFormula("=ISERR_ADD(OFFSET(S!A5,0,0,2,1))", ctx).matrix).toEqual([[false], [true]]);

    // RT135-07: IEEE-754 overflow (`1e500` and `1e308+1e308`) converts to `#NUM!`
    expect(evaluateFormula("=ISERROR_ADD(1e500)", ctx).value).toBe(true);
    expect(evaluateFormula("=ISERROR_ADD(1e308+1e308)", ctx).value).toBe(true);
    expect(evaluateFormula("=ISERR_ADD(1e500)", ctx).value).toBe(true);
    expect(evaluateFormula("=AND_ADD(1e500)", ctx).errorCode).toBe("#NUM!");

    // RT135-15: Circular defined name propagates error instead of returning `true`
    expect(evaluateFormula("=ISERROR_ADD(CIRC)", ctx).status).toBe("ERROR");
    expect(evaluateFormula("=ISERR_ADD(CIRC)", ctx).status).toBe("ERROR");

    // RT135-16: ARRAYFORMULA(IS*_ADD(3D ref)) returns #VALUE! (not UNSUPPORTED)
    expect(evaluateFormula("=ARRAYFORMULA(ISBLANK_ADD(S1:S2!A1))", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=ARRAYFORMULA(ISERROR_ADD(S1:S2!A1:B2))", ctx).errorCode).toBe("#VALUE!");
  });

  test("RT135-09 + RT135-10 + RT135-11 + RT135-14 + RT135-21 + RT135-24: Basis swap notional, subtotal/section headers, Bcf/CAD/exact ($), overflow FAIL, MtM Price col & duplicate refs", async () => {
    // RT135-09: Corrupted basis swap with negative fixedPrice MUST FAIL notional check!
    const basisWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Commodity_Hedge",
          rows: [
            ["Basis Book ($ in millions)"],
            ["Instrument", "Volume (MMbbl)", "Fixed Price", "MtM Price ($/bbl)", "Notional ($M)", "Unrealized MtM ($M)"],
            ["WTI Swap Q1", 2.0, 75.0, 74.0, 150.0, 2.0],
            ["Permian Basis Swap", 1.5, -2.5, -3.1, 999.0, 0.9], // Corrupted notional ($999M vs $3.75M)!
            ["Total WTI Swaps", 3.5, 0, 0, 1149.0, 2.9], // Summary total row MUST NOT be ingested!
            [],
            ["Total Hedge P&L ($)", 2_900_000], // Exact dollar marker overrides ($M) sheet banner!
            ["Realized Hedge Settlement (CAD/bbl)", 3.2], // CAD/bbl -> hedgeSettlementPerUnit, NOT money!
          ],
        },
      ]),
      "basis_corrupt.xlsx",
    );
    const basisRep = runCommodityTradingVarAudit({ xlsxModel: basisWb });
    expect(basisRep.hedgeBook.length).toBe(2); // "Total WTI Swaps" excluded!
    expect(basisRep.hedgeBook[0]!.marketPrice).toBeCloseTo(74.0, 2); // RT135-21: MtM Price mapped to marketPrice!
    expect(basisRep.metrics.totalHedgePnl).toBeCloseTo(2_900_000, 0); // RT135-11: Exact ($) not multiplied by 1e6!
    expect(basisRep.metrics.hedgeSettlementPerUnit).toBeCloseTo(3.2, 2); // RT135-11: CAD/bbl recognized!
    expect(basisRep.checks.some((c) => c.title.includes("Permian Basis Swap: Notional") && c.status === "FAIL")).toBe(true);

    // RT135-10 + RT135-11: Section header row between Oil & Gas swaps + Bcf volume scaling + Duplicate Instrument ref
    const secWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Commodity_Hedge",
          rows: [
            ["Energy Hedge Book ($ in millions)"],
            ["Instrument", "Volume (Bcf)", "Fixed Price", "Notional ($M)", "Unrealized MtM ($M)"],
            ["Henry Hub Q1", 50.0, 3.6, 180.0, 5.0],
            ["Natural Gas Basis"], // Single non-numeric section divider row!
            ["Waha Swap Q2", 30.0, 2.0, 60.0, 3.0],
            ["Waha Swap Q2", 30.0, 2.0, 60.0, 3.0], // Duplicate row!
          ],
        },
      ]),
      "sec_div.xlsx",
    );
    const secRep = runCommodityTradingVarAudit({ xlsxModel: secWb });
    expect(secRep.hedgeBook.length).toBe(2); // Section divider survived, duplicate excluded from aggregation!
    const dupCheck = secRep.checks.find((c) => c.title.includes("Duplicate Derivative Instrument"));
    expect(dupCheck?.status).toBe("FAIL");
    expect((dupCheck?.refs.length ?? 0)).toBeGreaterThan(0);

    // RT135-14: Volume × Fixed Price overflow (`1e305 * 1e10 = Infinity`) MUST FAIL (never false PASS!)
    const ovfWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Commodity_Hedge",
          rows: [
            ["Overflow Book ($ in millions)"],
            ["Instrument", "Volume", "Fixed Price", "Notional ($M)", "Unrealized MtM ($M)"],
            ["WTI Overflow", 1e305, 1e10, 500.0, 1.0],
            ["Brent Swap", 1.0, 80.0, 0.00008, 0.5],
          ],
        },
      ]),
      "overflow.xlsx",
    );
    const ovfRep = runCommodityTradingVarAudit({ xlsxModel: ovfWb });
    expect(ovfRep.checks.some((c) => c.title.includes("WTI Overflow: Notional") && c.status === "FAIL")).toBe(true);
  });

  test("RT135-12 + RT135-13 + RT135-17 + RT135-18 + RT135-19 + RT135-20 + RT135-22 + RT135-23: VaR % cell skip, EUR/TTF title, aliases, signed -96% eff, zero-denom FAIL, NOK & exporter missing cols", async () => {
    // RT135-12 + RT135-13 + RT135-17 + RT135-18 + RT135-19 + RT135-23
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Commodity_Risk",
          rows: [
            ["WTI vs EUR/TTF Desk Risk Pack"],
            ["All figures in ($ in millions)"],
            ["Forecasted Production Volume (MMbbl)", 10.0],
            ["Hedged Volume (MMbbl)", 0.25],
            ["Hedge Ratio (%)", 2.5], // Unformatted 2.5 under (%) -> 2.5% (NOT 250%!)
            ["Dollar-Offset Ratio (%)", -0.96], // Signed negative dollar-offset -> -96% -> PASS inside 80..125%!
            ["97.5% VaR", "97.5%", "$18.0"], // RT135-12: Skip "97.5%" confidence cell to read "$18.0"!
            ["VaR Limit", "$25.0"],
            ["CVaR Limit", "$35.0"], // Must NOT hijack Expected Shortfall (CVaR)!
            ["Expected Shortfall (CVaR)", "$24.5"],
            ["Independent Amount", "$30.0"],
            ["Variation Margin Posted", "$20.0"],
            ["Total Collateral Posted", "$50.0"],
            ["Available Margin Liquidity", "$140.0"],
            ["+20% Price Shock Margin Call", "$35.0"],
          ],
        },
      ]),
      "eur_ttf_title.xlsx",
    );
    const rep = runCommodityTradingVarAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.currency).toBe("USD");
    expect(rep.metrics.hedgeRatioPct).toBeCloseTo(2.5, 2);
    expect(rep.metrics.portfolioVar).toBeCloseTo(18_000_000, 0);
    expect(rep.metrics.expectedShortfallCvar).toBeCloseTo(24_500_000, 0);

    // RT135-20: Zero denominators (forecastVolume=0 with hedgedVolume=5; varLimit=0 with portfolioVar=10) MUST FAIL!
    const zeroWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Commodity_Zero",
          rows: [
            ["Zero Denom Breach ($ in millions)"],
            ["Forecasted Exposure Volume", 0],
            ["Hedged Volume", 5],
            ["Portfolio VaR", 10],
            ["VaR Limit", 0],
            ["Initial Margin Posted", 5],
            ["Variation Margin Posted", 5],
            ["Total Margin Posted", 10],
          ],
        },
      ]),
      "zero_denom.xlsx",
    );
    const zeroRep = runCommodityTradingVarAudit({ xlsxModel: zeroWb });
    expect(zeroRep.overallStatus).toBe("FAIL");
    expect(zeroRep.metrics.commodityScore).toBeLessThanOrEqual(40);
    expect(zeroRep.checks.some((c) => c.title.includes("Over-Hedging") && c.status === "FAIL")).toBe(true);
    expect(zeroRep.checks.some((c) => c.title.includes("VaR Limit Compliance Gate") && c.status === "FAIL")).toBe(true);

    // RT135-22 + RT135-23: NOK detection & exporter omits =SUM on entirely missing columns
    const nokWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Power_Hedge",
          rows: [
            ["Nordic Hydro Power Hedge Book (NOK in millions)"],
            ["Instrument", "Volume (GWh)", "Fixed Price", "Unrealized MtM (NOK M)"],
            ["NO1 Power Swap Q3", 2.0, 520.0, 12.0],
            ["NO2 Power Swap Q4", 1.5, 510.0, 8.0],
          ],
        },
      ]),
      "nordic_nok.xlsx",
    );
    const nokRep = runCommodityTradingVarAudit({ xlsxModel: nokWb });
    expect(nokRep.metrics.currency).toBe("NOK");
    const outXlsx = await parseXlsxBytes(exportCommodityTradingVarAuditXlsx(nokRep), "nok_out.xlsx");
    const bookSh = outXlsx.sheets[1]!;
    // Column F (Notional) and H (Realized P&L) are completely missing -> total row cell MUST be "—" (NOT =SUM(...) = 0)!
    expect(bookSh.cells.get("F4")?.formula).toBeUndefined();
    expect(bookSh.cells.get("F4")?.cachedValue).toBe("—");
    expect(bookSh.cells.get("H4")?.formula).toBeUndefined();
    expect(bookSh.cells.get("H4")?.cachedValue).toBe("—");
    expect(bookSh.cells.get("G4")?.formula).toBe("=SUM(G2:G3)");

    // RT135-21 + RT135-10 PDF: Unbannered PDF table respects column header `Notional ($M)` scale & skips `isSubtotal: true`!
    const bbox = { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 };
    let seq = 1;
    const mkC = (rawText: string, colIndex: number) => ({
      id: `p-${seq++}`,
      page: 1,
      rowIndex: 0,
      colIndex,
      rowLabel: "",
      colHeader: "",
      rawText,
      parsed: parseFinancialNumber(rawText, { bannerScale: 1n }) ?? parseFinancialNumber("0")!,
      appliedScale: 1n,
      scaleSource: "none" as const,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      extractionConfidence: "EXACT" as const,
      bbox,
    });
    const pdfDoc: PdfExtractionResult = {
      fileName: "unbannered_book.pdf",
      sha256Hex: "d".repeat(64),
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
          title: "Commodity Hedge Positions",
          bannerScale: 1n,
          headers: ["Volume (MMbbl)", "Fixed Price", "Notional ($M)", "MtM ($M)"],
          rows: [
            { rowIndex: 0, label: "WTI Swap A", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkC("2.0", 0), mkC("$78.00", 1), mkC("$156.0", 2), mkC("$8.0", 3)] },
            { rowIndex: 1, label: "Oil Sub-Group", isSubtotal: true, isTotal: false, underlineKind: "single", cells: [mkC("2.0", 0), mkC("$78.00", 1), mkC("$156.0", 2), mkC("$8.0", 3)] },
            { rowIndex: 2, label: "Brent Swap B", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkC("1.0", 0), mkC("$82.00", 1), mkC("$82.0", 2), mkC("$3.0", 3)] },
          ],
        },
      ],
    };
    const pdfRep = runCommodityTradingVarAudit({ pdfDoc });
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.hedgeBook.length).toBe(2); // "Oil Sub-Group" (isSubtotal: true) skipped!
    expect(pdfRep.hedgeBook[0]!.notionalValue).toBeCloseTo(156_000_000, 0);
  });
});
