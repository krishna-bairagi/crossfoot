/**
 * Crossfoot v14.5.0 — Enterprise Platform Super-Engine #23 + LANDMARK 1,580 Canonical Functions Unit Tests
 * Covers:
 *  1. Clean Institutional Energy Producer Hedge Book, Basis Risk, ASC 815 Effectiveness, MtM VaR & Margin Liquidity Pack (100/100 A+)
 *  2. VaR Limit Breach + CVaR < VaR Mathematical Contradiction + Margin Coverage < 1.00x + ASC 815 Disqualification + Inverted Collar Strikes -> FAIL (<= 40 F)
 *  3. Fail-Closed Formula Integrity Gate + Non-Commodity Anchor Rejection (`INCOMPLETE`) + Over-Hedging > 110%
 *  4. Multi-Position PDF Parity + CLI `crossfoot commodity` End-to-End Execution & Strict Flag Validation
 *  5. All 10 v14.5.0 Calc-24.2-Native `*_ADD` Information & Logical Handlers (`ISBLANK_ADD`, `ISNUMBER_ADD`, `ISTEXT_ADD`, `ISERROR_ADD`, `ISNA_ADD`, `ISLOGICAL_ADD`, `ISNONTEXT_ADD`, `ISERR_ADD`, `AND_ADD`, `OR_ADD`) + ARRAYFORMULA broadcast + strict 3D/defined-name/matrixErrors guards!
 */

import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  parseFinancialNumber,
  renderCommodityTradingVarMarkdown,
  runCommodityTradingVarAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportCommodityTradingVarAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v14.5.0 — Enterprise Super-Engine #23 (Commodity Trading, Energy Hedging Basis & MtM VaR) & 1,580 Fns", () => {
  test("1. Clean Institutional Energy Producer Hedge Book, Basis Risk, ASC 815, MtM VaR & Margin Liquidity passes 100/100 (A+)", async () => {
    // 3 Hedge Positions (volumes in M bbl -> total 4.5M bbl hedged out of 6.0M bbl forecast = 75.00% hedge ratio, 1.5M unhedged):
    //   WTI Crude Swap Q3: 2.0M bbl, Fixed $78.00/bbl, Market $74.00/bbl -> Notional $156M, Unrealized MtM +$8.0M, Realized +$4.0M, ASC 815 98.5%
    //   Permian Basis Swap: 1.5M bbl, Fixed -$2.50/bbl, Market -$3.10/bbl -> Notional $3.75M, Unrealized MtM +$0.9M, Realized +$1.2M, ASC 815 94.0%
    //   Brent Collar Q4: 1.0M bbl, Fixed $82.00/bbl, Market $79.00/bbl -> Notional $82M, Unrealized MtM +$3.1M, Realized +$1.8M, ASC 815 104.2%
    //   Sum Hedged Volume = 4.5M; Sum Unrealized MtM = $12.0M; Sum Realized P&L = $7.0M -> Total P&L = $19.0M
    //   Benchmark Index $76.50/bbl, Realized Spot $74.00/bbl -> Basis -$2.50/bbl; Hedge Settlement +$3.20/bbl -> Net Realized $77.20/bbl
    //   3-Way Collar: Ceiling $90.00 >= Floor $72.00 >= Sub-Floor $58.00
    //   ASC 815 Portfolio: Hedge MtM Change $12.0M / Hedged Item FV Change -$12.5M -> 96.00% (inside 80%..125%!)
    //   Derivative Assets $28.5M − Derivative Liabilities $11.5M − CVA/DVA $1.0M = Net Derivative FV $16.0M
    //   Portfolio 99% VaR $18.0M vs Limit $25.0M (72.00% utilization <= 85%), CVaR $24.5M >= VaR $18.0M
    //   Stress Test Loss $45.0M vs Trading Risk Capital $120.0M (37.50% <= 50%)
    //   Initial Margin $30.0M + Variation Margin $20.0M = Total Margin $50.0M; Available Margin Liquidity $140.0M -> Headroom $90.0M, Coverage 2.80x
    //   Adverse 20% Shock Margin Call $35.0M -> Total Stress Margin $85.0M <= $140.0M Available!
    const bytes = buildCleanXlsxBytes([
      {
        name: "Commodity_Hedge_VaR",
        rows: [
          ["Permian Basin Energy Corp — Commodity Hedge Book & Trading VaR Report ($ in millions)", "Q4 2026"],
          ["Instrument Name", "Hedge Type", "Volume (MMbbl)", "Fixed Price", "Market Price", "Notional ($M)", "Unrealized MtM ($M)", "Realized P&L ($M)", "Effectiveness (%)"],
          ["WTI Crude Swap Q3", "Swap", 2.0, 78.0, 74.0, 156.0, 8.0, 4.0, { value: 0.985, styleIdx: 4 }],
          ["Permian Basis Swap", "Basis Swap", 1.5, -2.5, -3.1, 3.75, 0.9, 1.2, { value: 0.94, styleIdx: 4 }],
          ["Brent Collar Q4", "3-Way Collar", 1.0, 82.0, 79.0, 82.0, 3.1, 1.8, { value: 1.042, styleIdx: 4 }],
          [],
          ["Forecasted Production Volume (MMbbl)", 6.0],
          ["Hedged Volume (MMbbl)", { formula: "=SUM(C3:C5)", value: 4.5 }],
          ["Unhedged Volume (MMbbl)", { formula: "=B7-B8", value: 1.5 }],
          ["Hedge Ratio (%)", { formula: "=B8/B7", value: 0.75, styleIdx: 4 }],
          ["Benchmark Index Price ($/bbl)", 76.5],
          ["Realized Spot Price ($/bbl)", 74.0],
          ["Basis Differential ($/bbl)", { formula: "=B12-B11", value: -2.5 }],
          ["Hedge Settlement ($/bbl)", 3.2],
          ["Net Realized Price ($/bbl)", { formula: "=B12+B14", value: 77.2 }],
          ["Collar Sub-Floor ($/bbl)", 58.0],
          ["Collar Floor ($/bbl)", 72.0],
          ["Collar Ceiling ($/bbl)", 90.0],
          ["Hedging Instrument MtM Change", 12.0],
          ["Hedged Item Fair Value Change", -12.5],
          ["ASC 815 Hedge Effectiveness Ratio (%)", { formula: "=ABS(B19/B20)", value: 0.96, styleIdx: 4 }],
          [],
          ["Realized Hedge P&L", { formula: "=SUM(H3:H5)", value: 7.0 }],
          ["Unrealized MtM Change", { formula: "=SUM(G3:G5)", value: 12.0 }],
          ["Total Hedge & Trading P&L", { formula: "=B23+B24", value: 19.0 }],
          ["Derivative Assets", 28.5],
          ["Derivative Liabilities", 11.5],
          ["CVA / DVA Adjustment", -1.0],
          ["Net Derivative Fair Value", { formula: "=B26-B27+B28", value: 16.0 }],
          ["Portfolio VaR (99% 10-Day)", 18.0],
          ["VaR Limit", 25.0],
          ["VaR Limit Utilization (%)", { formula: "=B30/B31", value: 0.72, styleIdx: 4 }],
          ["Expected Shortfall (CVaR)", 24.5],
          ["Stress Test Loss", 45.0],
          ["Trading Risk Capital", 120.0],
          [],
          ["Initial Margin Posted", 30.0],
          ["Variation Margin Posted", 20.0],
          ["Total Margin Posted", { formula: "=B37+B38", value: 50.0 }],
          ["Available Margin Liquidity", 140.0],
          ["Margin Liquidity Headroom", { formula: "=B40-B39", value: 90.0 }],
          ["Margin Coverage Ratio (x)", { formula: "=B40/B39", value: 2.8 }],
          ["Adverse Shock Margin Call", 35.0],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "permian_hedge_var_q4.xlsx");
    const report = runCommodityTradingVarAudit({ xlsxModel: wb, sourceName: wb.fileName });

    expect(report.version).toBe(CROSSFOOT_VERSION);
    expect(report.overallStatus).toBe("PASS");
    expect(report.failCount).toBe(0);
    expect(report.warningCount).toBe(0);
    expect(report.metrics.commodityScore).toBe(100);
    expect(report.metrics.commodityGrade).toBe("A+");
    expect(report.hedgeBook.length).toBe(3);
    expect(report.metrics.hedgeRatioPct).toBeCloseTo(75.0, 2);
    expect(report.metrics.basisDifferential).toBeCloseTo(-2.5, 2);
    expect(report.metrics.netRealizedPrice).toBeCloseTo(77.2, 2);
    expect(report.metrics.effectivenessRatioPct).toBeCloseTo(96.0, 2);
    expect(report.metrics.varUtilizationPct).toBeCloseTo(72.0, 2);
    expect(report.metrics.marginCoverageRatio).toBeCloseTo(2.8, 2);

    // Export 2-tab live-formula Excel audit workbook & parse back to verify live formulas
    const exported = exportCommodityTradingVarAuditXlsx(report);
    const parsedOut = await parseXlsxBytes(exported, "out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Commodity_Audit", "_Crossfoot_Hedge_Book"]);
    const bookSheet = parsedOut.sheets[1]!;
    const sumCells = [...bookSheet.cells.values()].filter((c) => c.formula?.startsWith("=SUM("));
    expect(sumCells.length).toBeGreaterThanOrEqual(4);

    // Markdown memo sanity
    const md = renderCommodityTradingVarMarkdown(report);
    expect(md).toContain("Commodity Trading, Hedging Basis & MtM VaR Audit Memo");
    expect(md).toContain("100/100 (A+)");
    expect(md).toContain("WTI Crude Swap Q3");
    expect(md).toContain("ASC 815");
  });

  test("2. VaR Limit Breach + CVaR < VaR Contradiction + Margin Coverage < 1.00x + ASC 815 Disqualification + Inverted Collar -> FAIL (<= 40 F)", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Desk_Risk_Breach",
        rows: [
          ["Commodity Desk Risk Pack — Critical Breach Scenario ($ in millions)", "Q4 2026"],
          ["Forecasted Exposure Volume", 10.0],
          ["Hedged Volume", 11.5], // 115% over-hedged -> FAIL (>110%!)
          ["Hedge Ratio (%)", { value: 1.15, styleIdx: 4 }],
          ["Collar Sub-Floor ($/bbl)", 75.0],
          ["Collar Floor ($/bbl)", 70.0], // Inverted: Sub-Floor > Floor!
          ["Collar Ceiling ($/bbl)", 65.0], // Inverted: Floor > Ceiling!
          ["Hedging Instrument MtM Change", 14.0],
          ["Hedged Item Fair Value Change", -10.0],
          ["ASC 815 Hedge Effectiveness Ratio (%)", { value: 1.4, styleIdx: 4 }], // 140% -> Disqualified (>125%)!
          ["Portfolio VaR (99% 10-Day)", 32.0],
          ["VaR Limit", 25.0], // 128% utilization -> CRITICAL VaR Limit Breach!
          ["Expected Shortfall (CVaR)", 28.0], // Mathematically impossible: CVaR < VaR!
          ["Stress Test Loss", 75.0],
          ["Trading Risk Capital", 100.0], // 75% > 50%
          ["Initial Margin Posted", 40.0],
          ["Variation Margin Posted", 50.0],
          ["Total Margin Posted", 90.0],
          ["Available Margin Liquidity", 72.0], // 0.80x < 1.00x -> CRITICAL Margin Default Risk!
          ["Margin Coverage Ratio (x)", 0.8],
          ["Adverse Shock Margin Call", 30.0],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "breach_var.xlsx");
    const report = runCommodityTradingVarAudit({ xlsxModel: wb, sourceName: wb.fileName });

    expect(report.overallStatus).toBe("FAIL");
    expect(report.metrics.commodityScore).toBeLessThanOrEqual(40);
    expect(report.metrics.commodityGrade).toBe("F");
    expect(report.checks.some((c) => c.title.includes("Over-Hedging") && c.status === "FAIL")).toBe(true);
    expect(report.checks.some((c) => c.title.includes("Collar") && c.status === "FAIL")).toBe(true);
    expect(report.checks.some((c) => c.title.includes("ASC 815") && c.status === "FAIL")).toBe(true);
    expect(report.checks.some((c) => c.title.includes("VaR Limit Compliance Gate") && c.status === "FAIL")).toBe(true);
    expect(report.checks.some((c) => c.title.includes("CVaR") && c.status === "FAIL")).toBe(true);
    expect(report.checks.some((c) => c.title.includes("Margin Call Liquidity Coverage Gate") && c.status === "FAIL")).toBe(true);
  });

  test("3. Fail-Closed Formula Integrity Gate & Non-Commodity Rejection (INCOMPLETE)", async () => {
    // 3a. Live #REF! / #DIV/0! error on Commodity VaR sheet must fail closed (<= 40 / F)
    const errBytes = buildCleanXlsxBytes([
      {
        name: "Hedge_Risk",
        rows: [
          ["Commodity Hedge & VaR Summary ($ in millions)"],
          ["Portfolio VaR", { formula: "=1/0", value: "#DIV/0!" }],
          ["VaR Limit", 25],
          ["Initial Margin Posted", 10],
          ["Variation Margin Posted", 5],
          ["Total Margin Posted", 15],
          ["Available Margin Liquidity", 60],
        ],
      },
    ]);
    const errWb = await parseXlsxBytes(errBytes, "err_var.xlsx");
    const errRep = runCommodityTradingVarAudit({ xlsxModel: errWb });
    expect(errRep.overallStatus).toBe("FAIL");
    expect(errRep.metrics.commodityScore).toBeLessThanOrEqual(40);
    expect(errRep.metrics.commodityGrade).toBe("F");
    expect(errRep.checks.some((c) => c.kind === "CMD_EVAL_ERROR" && c.status === "FAIL")).toBe(true);

    // 3b. Plain income statement with zero commodity/VaR/margin anchors -> INCOMPLETE
    const plainBytes = buildCleanXlsxBytes([
      {
        name: "Income_Statement",
        rows: [
          ["Acme Software Corp — Income Statement ($M)", "FY2026"],
          ["Revenue", 250],
          ["Cost of Revenue", 50],
          ["Gross Profit", 200],
          ["Operating Expenses", 120],
          ["Operating Income", 80],
        ],
      },
    ]);
    const plainWb = await parseXlsxBytes(plainBytes, "plain_is.xlsx");
    const plainRep = runCommodityTradingVarAudit({ xlsxModel: plainWb });
    expect(plainRep.overallStatus).toBe("INCOMPLETE");
    expect(plainRep.checks.length).toBe(0);
  });

  test("4. Multi-Position PDF Parity + CLI `crossfoot commodity` End-to-End & Strict Flag Validation", async () => {
    const bbox = { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 };
    let seq = 1;
    const mkCell = (rawText: string, colIndex = 0, appliedScale = 1_000_000n) => ({
      id: `cmd-c-${seq++}`,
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
      bbox,
    });
    const mkRow = (rowIndex: number, label: string, cells: ReturnType<typeof mkCell>[]) => ({
      rowIndex,
      label,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      cells,
    });
    const pdfDoc: PdfExtractionResult = {
      fileName: "energy_trading_q4_2026.pdf",
      sha256Hex: "c".repeat(64),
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
          title: "Commodity Hedge Book & Trading VaR ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Volume (million MMBtu)", "Fixed Price", "Market Price", "Notional ($M)", "Unrealized MtM ($M)", "Realized P&L ($M)", "Effectiveness (%)"],
          rows: [
            mkRow(0, "Henry Hub NatGas Swap", [mkCell("50.0", 0, 1n), mkCell("$3.60", 1, 1n), mkCell("$3.20", 2, 1n), mkCell("$180.0", 3), mkCell("$20.0", 4), mkCell("$6.0", 5), mkCell("97.5%", 6, 1n)]),
            mkRow(1, "Waha Basis Swap", [mkCell("30.0", 0, 1n), mkCell("-$1.10", 1, 1n), mkCell("-$1.40", 2, 1n), mkCell("$33.0", 3), mkCell("$9.0", 4), mkCell("$3.0", 5), mkCell("92.0%", 6, 1n)]),
          ],
        },
        {
          id: "t2",
          page: 1,
          title: "Risk & Margin Summary ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Q4 2026"],
          rows: [
            mkRow(0, "Forecasted Production Volume (million MMBtu)", [mkCell("100.0", 0, 1n)]),
            mkRow(1, "Hedged Volume (million MMBtu)", [mkCell("80.0", 0, 1n)]),
            mkRow(2, "Hedge Ratio (%)", [mkCell("80.0%", 0, 1n)]),
            mkRow(3, "Realized Hedge P&L", [mkCell("$9.0", 0)]),
            mkRow(4, "Unrealized MtM Change", [mkCell("$29.0", 0)]),
            mkRow(5, "Total Hedge & Trading P&L", [mkCell("$38.0", 0)]),
            mkRow(6, "Portfolio VaR", [mkCell("$12.0", 0)]),
            mkRow(7, "VaR Limit", [mkCell("$20.0", 0)]),
            mkRow(8, "Expected Shortfall (CVaR)", [mkCell("$16.5", 0)]),
            mkRow(9, "Initial Margin Posted", [mkCell("$15.0", 0)]),
            mkRow(10, "Variation Margin Posted", [mkCell("$10.0", 0)]),
            mkRow(11, "Total Margin Posted", [mkCell("$25.0", 0)]),
            mkRow(12, "Available Margin Liquidity", [mkCell("$75.0", 0)]),
            mkRow(13, "Margin Coverage Ratio (x)", [mkCell("3.00x", 0, 1n)]),
          ],
        },
      ],
    };

    const pdfRep = runCommodityTradingVarAudit({ pdfDoc, sourceName: pdfDoc.fileName });
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.hedgeBook.length).toBe(2);
    expect(pdfRep.metrics.commodityScore).toBe(100);
    expect(pdfRep.checks.every((c) => c.refs.every((r) => r.sourceKind === "pdf"))).toBe(true);

    // CLI `crossfoot commodity` end-to-end (XLSX + Memo export + strict flag validation)
    const dir = mkdtempSync(join(tmpdir(), "cf-v145-cmd-"));
    try {
      const inPath = join(dir, "hedge.xlsx");
      const outMemo = join(dir, "out_memo.md");
      const outXlsx = join(dir, "out_audit.xlsx");
      const xlsxBytes = buildCleanXlsxBytes([
        {
          name: "Trading_VaR",
          rows: [
            ["Commodity Risk Pack ($ in millions)"],
            ["Forecasted Exposure Volume", 10],
            ["Hedged Volume", 8],
            ["Hedge Ratio (%)", { value: 0.8, styleIdx: 4 }],
            ["Portfolio VaR", 14],
            ["VaR Limit", 20],
            ["Expected Shortfall (CVaR)", 19],
            ["Initial Margin Posted", 12],
            ["Variation Margin Posted", 8],
            ["Total Margin Posted", 20],
            ["Available Margin Liquidity", 60],
            ["Margin Coverage Ratio (x)", 3.0],
          ],
        },
      ]);
      writeFileSync(inPath, xlsxBytes);

      const rc = await runCli([
        "commodity",
        inPath,
        "--max-hedge-pct",
        "95%",
        "--min-margin-cov",
        "1.5x",
        "--max-var-util-pct",
        "85%",
        "--max-stress-pct",
        "50%",
        "--out-memo",
        outMemo,
        "--out-xlsx",
        outXlsx,
        "--fail-on-red",
      ]);
      expect(rc).toBe(0);
      expect(readFileSync(outMemo, "utf8")).toContain("Commodity Trading, Hedging Basis & MtM VaR Audit Memo");
      const parsedOut = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "out_audit.xlsx");
      expect(parsedOut.sheets.some((s) => s.name === "_Crossfoot_Commodity_Audit")).toBe(true);

      // Strict flag validation: reject mismatched unit suffix (`--max-hedge-pct 95bps`) and unknown flag
      expect(await runCli(["commodity", inPath, "--max-hedge-pct", "95bps"])).toBe(1);
      expect(await runCli(["commodity", inPath, "--bogus-flag", "1"])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. All 10 v14.5.0 Calc-24.2-Native `*_ADD` Information & Logical Handlers + ARRAYFORMULA + Strict Guards (1,580 Fns!)", () => {
    const cells: Record<string, { status: "OK" | "ERROR"; value: string | number | boolean | null; errorCode?: "#N/A" | "#DIV/0!" }> = {
      A1: { status: "OK", value: "" },
      A2: { status: "OK", value: 42.5 },
      A3: { status: "OK", value: "Crossfoot" },
      A4: { status: "OK", value: true },
      A5: { status: "ERROR", value: null, errorCode: "#N/A" },
      A6: { status: "ERROR", value: null, errorCode: "#DIV/0!" },
      B1: { status: "OK", value: 10 },
      B2: { status: "OK", value: 0 },
      B3: { status: "OK", value: -5 },
    };
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: (sheet: string, col: number, row: number) => {
        if (sheet !== "Sheet1") return { status: "OK" as const, value: null };
        const colL = String.fromCharCode(64 + col);
        const addr = `${colL}${row}`;
        if (!(addr in cells)) return { status: "OK" as const, value: null };
        return cells[addr]!;
      },
      resolveDefinedName: (name: string) => {
        if (name.toUpperCase() === "BLANKREF") return "Sheet1!C9";
        if (name.toUpperCase() === "NUMREF") return "Sheet1!A2";
        if (name.toUpperCase() === "BAD3D") return "Sheet1:Sheet2!A1";
        return undefined;
      },
    };

    // 1. ISBLANK_ADD
    expect(evaluateFormula("=ISBLANK_ADD(C9)", ctx).value).toBe(true);
    expect(evaluateFormula("=ISBLANK_ADD(A1)", ctx).value).toBe(false); // "" is empty string, NOT blank!
    expect(evaluateFormula("=ISBLANK_ADD(BLANKREF)", ctx).value).toBe(true);
    expect(evaluateFormula("=ISBLANK_ADD(NUMREF)", ctx).value).toBe(false);
    expect(evaluateFormula("=ISBLANK_ADD(1/0)", ctx).value).toBe(false);
    expect(evaluateFormula("=ISBLANK_ADD(Sheet1:Sheet2!A1)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=ISBLANK_ADD(BAD3D)", ctx).errorCode).toBe("#VALUE!");

    // 2. ISNUMBER_ADD
    expect(evaluateFormula("=ISNUMBER_ADD(42.5)", ctx).value).toBe(true);
    expect(evaluateFormula("=ISNUMBER_ADD(TRUE)", ctx).value).toBe(false);
    expect(evaluateFormula('=ISNUMBER_ADD("42")', ctx).value).toBe(false);
    expect(evaluateFormula("=ISNUMBER_ADD(1/0)", ctx).value).toBe(false);

    // 3. ISTEXT_ADD
    expect(evaluateFormula('=ISTEXT_ADD("Crossfoot")', ctx).value).toBe(true);
    expect(evaluateFormula("=ISTEXT_ADD(123)", ctx).value).toBe(false);
    expect(evaluateFormula("=ISTEXT_ADD(1/0)", ctx).value).toBe(false);

    // 4. ISERROR_ADD
    expect(evaluateFormula("=ISERROR_ADD(1/0)", ctx).value).toBe(true);
    expect(evaluateFormula("=ISERROR_ADD(NA())", ctx).value).toBe(true);
    expect(evaluateFormula("=ISERROR_ADD(42)", ctx).value).toBe(false);

    // 5. ISNA_ADD
    expect(evaluateFormula("=ISNA_ADD(NA())", ctx).value).toBe(true);
    expect(evaluateFormula("=ISNA_ADD(1/0)", ctx).value).toBe(false);
    expect(evaluateFormula("=ISNA_ADD(A5)", ctx).value).toBe(true);

    // 6. ISLOGICAL_ADD
    expect(evaluateFormula("=ISLOGICAL_ADD(TRUE)", ctx).value).toBe(true);
    expect(evaluateFormula("=ISLOGICAL_ADD(1)", ctx).value).toBe(false);
    expect(evaluateFormula("=ISLOGICAL_ADD(1/0)", ctx).value).toBe(false);

    // 7. ISNONTEXT_ADD
    expect(evaluateFormula("=ISNONTEXT_ADD(99)", ctx).value).toBe(true);
    expect(evaluateFormula("=ISNONTEXT_ADD(C9)", ctx).value).toBe(true);
    expect(evaluateFormula('=ISNONTEXT_ADD("abc")', ctx).value).toBe(false);
    expect(evaluateFormula("=ISNONTEXT_ADD(1/0)", ctx).value).toBe(true);

    // 8. ISERR_ADD (all errors EXCEPT #N/A!)
    expect(evaluateFormula("=ISERR_ADD(1/0)", ctx).value).toBe(true);
    expect(evaluateFormula("=ISERR_ADD(NA())", ctx).value).toBe(false);
    expect(evaluateFormula("=ISERR_ADD(A6)", ctx).value).toBe(true);

    // 9. AND_ADD
    expect(evaluateFormula("=AND_ADD(TRUE, 5, 1)", ctx).value).toBe(true);
    expect(evaluateFormula("=AND_ADD(TRUE, 0)", ctx).value).toBe(false);
    expect(evaluateFormula("=AND_ADD(B1:B3)", ctx).value).toBe(false); // B2 = 0
    expect(evaluateFormula('=AND_ADD("hello")', ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=AND_ADD(1/0, TRUE)", ctx).errorCode).toBe("#DIV/0!");

    // 10. OR_ADD
    expect(evaluateFormula("=OR_ADD(FALSE, 0, 5)", ctx).value).toBe(true);
    expect(evaluateFormula("=OR_ADD(FALSE, 0)", ctx).value).toBe(false);
    expect(evaluateFormula("=OR_ADD(B1:B3)", ctx).value).toBe(true);
    expect(evaluateFormula('=OR_ADD("hello")', ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=OR_ADD(1/0, FALSE)", ctx).errorCode).toBe("#DIV/0!");

    // Element-wise ARRAYFORMULA broadcast check on unary IS*_ADD
    const arrRes = evaluateFormula('=ARRAYFORMULA(ISNUMBER_ADD(VSTACK(HSTACK(1, "a"), HSTACK(TRUE, 2))))', ctx);
    expect(arrRes.matrix).toEqual([
      [true, false],
      [false, true],
    ]);
  });
});
