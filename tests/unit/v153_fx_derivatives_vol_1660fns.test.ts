import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  CROSSFOOT_VERSION,
  parseFinancialNumber,
  renderFxDerivativesMarkdown,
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

describe("Crossfoot v15.3.0 — 31st Enterprise Super-Engine (FX Derivatives, Cross-Currency Swap [XCCY], CIP Basis, Garman-Kohlhagen Greeks & 25Δ Volatility Smile) + 1,660 Canonical Functions", () => {
  test("1. Clean Institutional FX Options Desk & XCCY Swap Workbook passes 100/100 (A+) & exports live 2-tab .xlsx", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    // EUR/USD 1Y Desk Valuation ($ in millions):
    // Spot S = 1.08000, r_dom (USD) = 5.00%, r_for (EUR) = 3.00%, T = 1.00 yr
    // Continuous CIP Implied Forward = 1.08 * exp((0.05 - 0.03) * 1) = 1.101817445...
    // Market Forward = 1.10182 -> Forward Points = (1.10182 - 1.08000) * 10000 = 218.2 pips, XCCY Basis ~ 0.0 bps
    // Garman-Kohlhagen FX Option: S=1.08, K=1.10, T=1.0, r_d=5%, r_f=3%, vol=10.00%
    // d1 = (ln(1.08/1.10) + (0.05 - 0.03 + 0.005)*1) / 0.10 = (-0.0183491386 + 0.025) / 0.10 = 0.066508614
    // d2 = d1 - 0.10 = -0.033491386
    // N(d1) = 0.526513407, N(d2) = 0.486641236, n(d1) = 0.398060498
    // exp(-r_f*T) = 0.970445534, exp(-r_d*T) = 0.951229425
    // Call = 1.08 * 0.970445534 * 0.526513407 - 1.10 * 0.951229425 * 0.486641236 = 0.55182909 - 0.50919820 = 0.0426309
    // Put  = 1.10 * 0.951229425 * (1-0.486641236) - 1.08 * 0.970445534 * (1-0.526513407) = 0.53715417 - 0.49625209 = 0.0409021
    // Call Delta = 0.970445534 * 0.526513407 = 0.510953; Put Delta = -0.970445534 * (1 - 0.526513407) = -0.459493
    // Gamma = 0.970445534 * 0.398060498 / (1.08 * 0.10 * 1) = 3.576816
    // Vega (per 1% vol) = 1.08 * 0.970445534 * 0.398060498 * 1 / 100 = 0.004172
    // Smile: ATM = 10.00%, 25D Call = 9.80%, 25D Put = 11.20% -> RR25 = -1.40%, BF25 = 0.5*(9.8+11.2)-10.0 = +0.50%
    // XCCY Swap: Domestic Notional = 108.00M USD, Foreign Notional = 100.00M EUR (= 108/1.08), Receive Leg PV = 110.50M, Pay Leg PV = 108.00M -> MTM = +2.50M
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "FX_Derivatives_Summary",
        rows: [
          ["Meridian Global Macro — EUR/USD FX Derivatives, XCCY Swap & Volatility Smile Valuation ($ in millions)", "", ""],
          ["Metric", "2026-12-31", "Notes"],
          ["FX Spot Rate", 1.08, "EUR/USD Spot"],
          ["FX Forward Rate", { formula: "=B3*EXP((B6-B7)/100*B5)", value: 1.10181745 }, "1Y Outright Forward"],
          ["Tenor (Years)", 1.0, "1Y Maturity"],
          ["Domestic Interest Rate (%)", 5.0, "USD SOFR 1Y"],
          ["Foreign Interest Rate (%)", 3.0, "EUR ESTR 1Y"],
          ["Forward Points (pips)", { formula: "=(B4-B3)*10000", value: 218.1745 }, "Swap Points"],
          ["Cross-Currency Basis Spread (bps)", 0.0, "CIP Basis"],
          ["Option Strike Rate", 1.1, "1Y FX Strike"],
          ["Implied Volatility (%)", 10.0, "1Y GK Vol"],
          ["FX Call Option Price", 0.042631, "Garman-Kohlhagen Call"],
          ["FX Put Option Price", 0.040902, "Garman-Kohlhagen Put"],
          ["Call Spot Delta", 0.510953, "exp(-rf*T)*N(d1)"],
          ["Put Spot Delta", -0.459493, "-exp(-rf*T)*N(-d1)"],
          ["Option Gamma", 3.576816, "Spot Gamma"],
          ["Option Vega", 0.004172, "Per 1% Vol"],
          ["ATM Volatility (%)", 10.0, "ATMF Vol"],
          ["25D Call Volatility (%)", 9.8, "25-Delta Call Wing"],
          ["25D Put Volatility (%)", 11.2, "25-Delta Put Wing"],
          ["25D Risk Reversal (%)", { formula: "=B19-B20", value: -1.4 }, "RR25 = 25C - 25P"],
          ["25D Butterfly (%)", { formula: "=0.5*(B19+B20)-B18", value: 0.5 }, "BF25 Wing Convexity"],
          ["Domestic Notional", 108.0, "USD Principal Exchange"],
          ["Foreign Notional", { formula: "=B23/B3", value: 100.0 }, "EUR Principal Exchange"],
          ["Receive Leg PV", 110.5, "XCCY Receive Leg"],
          ["Pay Leg PV", 108.0, "XCCY Pay Leg"],
          ["XCCY Swap MTM", { formula: "=B25-B26", value: 2.5 }, "Net XCCY MTM"],
        ],
      },
      {
        name: "FX_Trade_Book",
        rows: [
          ["Multi-Currency FX Derivatives & Option Book ($ in millions)"],
          ["Trade ID", "Currency Pair", "Instrument Type", "Notional", "Strike", "Tenor (Yrs)", "Implied Vol (%)", "Delta", "MTM / PV"],
          ["FXO-1001", "EUR/USD", "FX Call", 60.0, 1.1, 1.0, 10.0, 0.511, 2.56],
          ["FXO-1002", "USD/JPY", "FX Put", 45.0, 152.0, 0.5, 11.5, -0.382, 1.44],
          ["XCCY-2001", "GBP/USD", "XCCY Swap", 55.0, 1.27, 5.0, 9.2, 0.25, 1.85],
          ["Total", "—", "—", { formula: "=SUM(D3:D5)", value: 160.0 }, "—", "—", "—", "—", { formula: "=SUM(I3:I5)", value: 5.85 }],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(xlsxBytes, "meridian_fx_deriv.xlsx");
    const rep = runFxDerivativesVolAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(18);
    expect(rep.metrics.fxdScore).toBe(100);
    expect(rep.metrics.fxdGrade).toBe("A+");
    expect(rep.metrics.fxPair).toBe("EUR/USD");
    expect(rep.metrics.bf25Pct).toBeCloseTo(0.5, 2);
    expect(rep.metrics.rr25Pct).toBeCloseTo(-1.4, 2);
    expect(rep.metrics.xccySwapMtm).toBeCloseTo(2.5e6, 0);
    expect(rep.trades.length).toBe(3);

    const md = renderFxDerivativesMarkdown(rep, { clientName: "Meridian Global Macro", engagementPeriod: "2026-12-31" });
    expect(md).toContain("Enterprise Super-Engine #31");
    expect(md).toContain("EUR/USD");

    const expBytes = exportFxDerivativesVolAuditXlsx(rep, { clientName: "Meridian Global Macro" });
    const expWb = await parseXlsxBytes(expBytes, "fx_deriv_audit.xlsx");
    expect(expWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_FX_Deriv_Audit", "_Crossfoot_FX_Trade_Book"]);
    const auditSh = expWb.sheets[0]!;
    expect(auditSh.cells.get("B10")?.evaluatedValue).toBe(rep.checks.length);
    expect(auditSh.cells.get("B11")?.evaluatedValue).toBe(rep.passCount);
    expect(auditSh.cells.get("B13")?.evaluatedValue).toBe(0);
    // Re-auditing exported workbook must be idempotent (INCOMPLETE, no phantom checks!)
    const reAudit = runFxDerivativesVolAudit({ xlsxModel: expWb });
    expect(reAudit.overallStatus).toBe("INCOMPLETE");
  });

  test("2. Detects Negative 25Δ Butterfly Wing Arbitrage, Put-Call Parity Break, Extreme CIP Basis Dislocation, Duplicate Trades & Formula Errors", async () => {
    const brokenXlsx = buildCleanXlsxBytes([
      {
        name: "FX_Options_Desk",
        rows: [
          ["Broken FX Desk Valuation — EUR/USD ($ in millions)"],
          ["Metric", "Value"],
          ["FX Spot Rate", 1.08],
          ["FX Forward Rate", 1.135], // Huge CIP dislocation (~+297 bps!)
          ["Tenor (Years)", 1.0],
          ["Domestic Interest Rate (%)", 5.0],
          ["Foreign Interest Rate (%)", 3.0],
          ["Forward Points (pips)", 900.0], // Wrong! Should be 550 pips
          ["Cross-Currency Basis Spread (bps)", 260.0], // > 200 bps FAIL!
          ["Option Strike Rate", 1.1],
          ["Implied Volatility (%)", 10.0],
          ["FX Call Option Price", 0.08], // Broken GK + Broken Put-Call Parity!
          ["FX Put Option Price", 0.02],
          ["Call Spot Delta", 0.85], // Broken Delta!
          ["Put Spot Delta", -0.1],
          ["ATM Volatility (%)", 10.0],
          ["25D Call Volatility (%)", 8.5],
          ["25D Put Volatility (%)", 9.5],
          ["25D Risk Reversal (%)", 1.2], // Wrong! Should be -1.0%
          ["25D Butterfly (%)", -1.0], // Negative wing butterfly convexity arbitrage! (-1.0% < -0.50% FAIL!)
          ["Domestic Notional", 108.0],
          ["Foreign Notional", 90.0], // Wrong! Should be 100.0M
          ["Receive Leg PV", 110.5],
          ["Pay Leg PV", 108.0],
          ["XCCY Swap MTM", 6.5], // Wrong! Should be 2.5M
          ["Broken Formula", { formula: "=1/0", value: "#DIV/0!" }],
        ],
      },
      {
        name: "FX_Trade_Book",
        rows: [
          ["FX Trade Book ($ in millions)"],
          ["Trade ID", "Pair", "Instrument", "Notional", "Strike", "Implied Vol (%)", "Delta", "MTM"],
          ["FXO-99", "EUR/USD", "FX Call", 120.0, 1.1, 10.0, 1.4, 2.0], // |Delta| > 1.05 FAIL!
          ["FXO-99", "EUR/USD", "FX Put", 30.0, 1.05, -2.0, -0.3, 0.5], // Duplicate ID + negative vol + 100% single-pair conc!
          ["Total", "—", "—", 200.0, "—", "—", "—", 9.0], // Both footings broken!
        ],
      },
    ]);

    const wb = await parseXlsxBytes(brokenXlsx, "broken_fx_desk.xlsx");
    const rep = runFxDerivativesVolAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.metrics.fxdScore).toBeLessThanOrEqual(55);
    const ids = new Set(rep.checks.filter((c) => c.status === "FAIL").map((c) => c.id));
    expect(ids.has("FXD-ERR-1")).toBe(true);
    expect(ids.has("FXD-CIP-FORWARD")).toBe(true);
    expect(ids.has("FXD-FWD-POINTS")).toBe(true);
    expect(ids.has("FXD-XCCY-BASIS-GATE")).toBe(true);
    expect(ids.has("FXD-PUT-CALL-PARITY")).toBe(true);
    expect(ids.has("FXD-GK-CALL")).toBe(true);
    expect(ids.has("FXD-SMILE-RR25")).toBe(true);
    expect(ids.has("FXD-SMILE-CONVEXITY")).toBe(true);
    expect(ids.has("FXD-XCCY-NOTIONAL")).toBe(true);
    expect(ids.has("FXD-XCCY-MTM-BRIDGE")).toBe(true);
    expect(ids.has("FXD-TRADE-DUPES")).toBe(true);
    expect(ids.has("FXD-TRADE-DELTA-1")).toBe(true);
    expect(ids.has("FXD-TRADE-VOL-2")).toBe(true);
    expect(ids.has("FXD-PAIR-CONC")).toBe(true);
    expect(ids.has("FXD-BOOK-FOOT-NOTIONAL")).toBe(true);
    expect(ids.has("FXD-BOOK-FOOT-MTM")).toBe(true);
  });

  test("3. PDF FX Valuation Statement extraction + Non-FX Workbook Rejection Gate", async () => {
    const mkBox = (x: number, y: number, w: number, h: number) => ({ page: 1, x, y, w, h, pageWidth: 612, pageHeight: 792 });
    const mkRow = (rowIndex: number, label: string, raw: string, scale: bigint = 1_000_000n) => ({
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
          parsed: parseFinancialNumber(raw, { bannerScale: scale })!,
          bbox: mkBox(150, 100 + rowIndex * 14, 80, 12),
          appliedScale: scale,
          scaleSource: scale > 1n ? ("banner" as const) : ("none" as const),
          isSubtotal: false,
          isTotal: false,
          underlineKind: "none" as const,
          extractionConfidence: "EXACT" as const,
        },
      ],
    });
    const pdf: PdfExtractionResult = {
      fileName: "fx_desk_statement.pdf",
      sha256Hex: "0".repeat(64),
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
          title: "EUR/USD FX Derivatives & Volatility Smile Valuation ($ in millions)",
          bannerScale: 1_000_000n,
          bannerText: "$ in millions",
          headers: ["Metric", "2026-12-31"],
          rows: [
            mkRow(0, "FX Spot Rate", "1.08000", 1n),
            mkRow(1, "FX Forward Rate", "1.10182", 1n),
            mkRow(2, "Tenor (Years)", "1.0", 1n),
            mkRow(3, "Domestic Interest Rate (%)", "5.00%", 1n),
            mkRow(4, "Foreign Interest Rate (%)", "3.00%", 1n),
            mkRow(5, "ATM Volatility (%)", "10.00%", 1n),
            mkRow(6, "25D Call Volatility (%)", "9.80%", 1n),
            mkRow(7, "25D Put Volatility (%)", "11.20%", 1n),
            mkRow(8, "25D Risk Reversal (%)", "-1.40%", 1n),
            mkRow(9, "25D Butterfly (%)", "0.50%", 1n),
            mkRow(10, "Receive Leg PV", "110.50", 1_000_000n),
            mkRow(11, "Pay Leg PV", "108.00", 1_000_000n),
            mkRow(12, "XCCY Swap MTM", "2.50", 1_000_000n),
          ],
        },
      ],
    };

    const pdfRep = runFxDerivativesVolAudit({ pdfModel: pdf });
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.failCount).toBe(0);
    expect(pdfRep.metrics.xccySwapMtm).toBeCloseTo(2.5e6, 0);

    // Non-FX corporate P&L must return INCOMPLETE!
    const corpXlsx = buildCleanXlsxBytes([
      {
        name: "Income_Statement",
        rows: [
          ["Acme SaaS Inc — Consolidated P&L ($ in millions)"],
          ["Revenue", 500],
          ["Gross Profit", 400],
          ["Operating Income", 120],
        ],
      },
    ]);
    const corpWb = await parseXlsxBytes(corpXlsx, "acme_saas.xlsx");
    const corpRep = runFxDerivativesVolAudit({ xlsxModel: corpWb });
    expect(corpRep.overallStatus).toBe("INCOMPLETE");
    expect(corpRep.checks.length).toBe(0);
  });

  test("4. ALL +10 v15.3.0 Calc-24.2-native *_ADD handlers (1,660 CANONICAL FNS!) match exact analytics & strict guards", () => {
    const ctx: EvalContext = {
      currentSheet: "S1",
      getCellValue: (_sheet, col, row) => {
        if (col === 1 && row === 1) return { status: "OK", value: 1.28 };
        if (col === 2 && row === 1) return { status: "OK", value: 100 };
        return { status: "OK", value: null };
      },
    };

    const checkNum = (f: string, eqFormula: string) => {
      const r1 = evaluateFormula(f, ctx);
      const r2 = evaluateFormula(eqFormula, ctx);
      expect(r1.status).toBe("OK");
      expect(r2.status).toBe("OK");
      expect(Math.abs(Number(r1.value) - Number(r2.value))).toBeLessThanOrEqual(1e-10);
    };

    checkNum("=OPT_PROB_INMONEY_ADD(100,0.2,0.05,1,0,115)", "=OPT_PROB_INMONEY(100,0.2,0.05,1,0,115)");
    checkNum("=OPT_PROB_HIT_ADD(100,0.2,0.05,1,0,120)", "=OPT_PROB_HIT(100,0.2,0.05,1,0,120)");
    checkNum('=OPT_TOUCH_ADD(100,0.2,0.05,0,1,0,115,"d","o","e")', '=OPT_TOUCH(100,0.2,0.05,0,1,0,115,"d","o","e")');
    checkNum('=OPT_BARRIER_ADD(100,0.2,0.05,0,1,100,0,120,0,"c","o","e")', '=OPT_BARRIER(100,0.2,0.05,0,1,100,0,120,0,"c","o","e")');
    checkNum("=NORM.S.DIST.LT_ADD(1.28)", "=NORM.S.DIST(1.28,TRUE)");
    checkNum("=NORM.DIST.LT_ADD(112,100,15)", "=NORM.DIST(112,100,15,TRUE)");
    checkNum("=LOGNORM.DIST.LT_ADD(6.5,1.2,0.5)", "=LOGNORM.DIST(6.5,1.2,0.5,TRUE)");
    checkNum("=GAMMA.DIST.LT_ADD(7.5,3,2)", "=GAMMA.DIST(7.5,3,2,TRUE)");
    checkNum("=CHISQ.DIST.LT_ADD(7.8147,3)", "=CHISQ.DIST(7.8147,3,TRUE)");
    checkNum("=EXPON.DIST.LT_ADD(1.8,0.45)", "=EXPON.DIST(1.8,0.45,TRUE)");

    // 1x1 range & 1x1 matrix unwrapping (via TRANSPOSE)
    expect(evaluateFormula("=NORM.S.DIST.LT_ADD(A1:A1)", ctx).status).toBe("OK");
    expect(evaluateFormula("=NORM.S.DIST.LT_ADD(TRANSPOSE(1.28))", ctx).status).toBe("OK");
    expect(evaluateFormula("=OPT_PROB_INMONEY_ADD(B1:B1,0.2,0.05,1,0,115)", ctx).status).toBe("OK");
    expect(evaluateFormula("=OPT_PROB_HIT_ADD(TRANSPOSE(100),0.2,0.05,1,0,120)", ctx).status).toBe("OK");

    // Strict guards: multi-cell range -> #VALUE!, boolean -> #VALUE!, empty_arg -> #VALUE!, matrixErrors propagation!
    expect(evaluateFormula("=NORM.S.DIST.LT_ADD(A1:B1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=NORM.S.DIST.LT_ADD(TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=NORM.DIST.LT_ADD(112,,15)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LOGNORM.DIST.LT_ADD(HSTACK(1/0,2),1.2,0.5)", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula("=GAMMA.DIST.LT_ADD(A1:B1,3,2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=CHISQ.DIST.LT_ADD(7.8147,TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=EXPON.DIST.LT_ADD(HSTACK(1/0,2),0.45)", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula("=OPT_PROB_INMONEY_ADD(A1:B1,0.2,0.05,1,0,115)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=OPT_PROB_HIT_ADD(HSTACK(1/0,2),0.2,0.05,1,0,120)", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula('=OPT_TOUCH_ADD(100,0.2,0.05,0,1,0,115,"d","o","e",)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=OPT_BARRIER_ADD(100,0.2,0.05,0,1,100,0,120,0,"c","o","e",TRUE)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });

  test("5. CLI `crossfoot fxderiv` end-to-end JSON, --out-xlsx, --out-memo & --fail-on-red exit codes", () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v153-cli-"));
    try {
      const inPath = join(dir, "fx_desk.xlsx");
      const outXlsx = join(dir, "fx_audit.xlsx");
      const outMemo = join(dir, "fx_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "FX_Desk",
            rows: [
              ["EUR/USD FX Desk ($ in millions)"],
              ["FX Spot Rate", 1.08],
              ["FX Forward Rate", 1.10181745],
              ["Tenor (Years)", 1.0],
              ["Domestic Interest Rate (%)", 5.0],
              ["Foreign Interest Rate (%)", 3.0],
              ["ATM Volatility (%)", 10.0],
              ["25D Call Volatility (%)", 9.8],
              ["25D Put Volatility (%)", 11.2],
              ["25D Risk Reversal (%)", -1.4],
              ["25D Butterfly (%)", 0.5],
              ["Receive Leg PV", 110.5],
              ["Pay Leg PV", 108.0],
              ["XCCY Swap MTM", 2.5],
            ],
          },
        ]),
      );

      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "fxderiv",
          inPath,
          "--max-xccy-basis-bps",
          "75",
          "--min-bf25-pct",
          "0.0",
          "--max-vol-pct",
          "180",
          "--max-single-pair-pct",
          "65",
          "--out-xlsx",
          outXlsx,
          "--out-memo",
          outMemo,
          "--json",
          "--fail-on-red",
        ],
        { cwd: process.cwd(), encoding: "utf-8" },
      );
      expect(res.status).toBe(0);
      const parsed = JSON.parse(res.stdout) as { overallStatus: string; metrics: { fxdScore: number } };
      expect(parsed.overallStatus).toBe("PASS");
      expect(parsed.metrics.fxdScore).toBe(100);
      expect(readFileSync(outMemo, "utf-8")).toContain("FX Derivatives");
      expect(readFileSync(outXlsx).byteLength).toBeGreaterThan(2000);

      // Unknown flag rejected
      const badFlag = spawnSync("bun", ["run", "packages/cli/src/index.ts", "fxderiv", inPath, "--bogus-flag", "1"], {
        cwd: process.cwd(),
        encoding: "utf-8",
      });
      expect(badFlag.status).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
