import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  CROSSFOOT_VERSION,
  parseFinancialNumber,
  renderPensionLdiMarkdown,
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

describe("Crossfoot v15.5.0 — 33rd Enterprise Super-Engine (Institutional Pension Plan & Endowment LDI, ASC 715 Roll-Forwards, 10% Corridor Amortization & Glidepath Hedge Ratio) + 1,680 Canonical Functions", () => {
  test("1. Clean Institutional Corporate DB Pension LDI Workbook passes 100/100 (A+) & exports live 2-tab .xlsx", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "Pension_LDI_Valuation",
        rows: [
          ["Meridian Corporate DB Pension Plan — ASC 715 Valuation & LDI Hedge Report ($ in millions)", "", ""],
          ["Metric", "FY2026", "Notes"],
          ["Beginning PBO", 4800, "Prior Measurement Date"],
          ["Service Cost", 140, "ASC 715 Current Service"],
          ["Interest Cost", { formula: "=B3*B13/100", value: 252 }, "Beg PBO * Discount Rate"],
          ["Actuarial Loss/(Gain)", 58, "Demographic & Curve"],
          ["Benefits Paid", 250, "Retiree Distributions"],
          ["Projected Benefit Obligation (PBO)", { formula: "=B3+B4+B5+B6-B7", value: 5000 }, "Ending PBO"],
          ["Accumulated Benefit Obligation (ABO)", 4650, "Vested & Non-Vested ABO"],
          ["Beginning Plan Assets", 4600, "Prior Fair Value"],
          ["Actual Return on Plan Assets", 320, "Net Portfolio Return"],
          ["Employer Contributions", 180, "Sponsor Funding"],
          ["Discount Rate (%)", 5.25, "AA Corporate Bond Curve"],
          ["Expected Return on Plan Assets Rate (%)", 6.5, "Long-Term EROA"],
          ["Expected Return on Plan Assets", { formula: "=B10*B14/100", value: 299 }, "Beg Assets * EROA Rate"],
          ["Fair Value of Plan Assets", { formula: "=B10+B11+B12-B7", value: 4850 }, "Ending Plan Assets"],
          ["Net Funded Status", { formula: "=B16-B8", value: -150 }, "Plan Assets - PBO"],
          ["PBO Funded Ratio (%)", { formula: "=B16/B8*100", value: 97.0 }, "ERISA PPA >= 90%"],
          ["ABO Funded Ratio (%)", { formula: "=B16/B9*100", value: 104.3011 }, "Plan Assets / ABO"],
          ["Unrecognized Actuarial Loss (AOCI)", 680, "Corridor = 480; Excess = 200"],
          ["Average Remaining Service Period (yrs)", 10.0, "Active Workforce"],
          ["Corridor Amortization", { formula: "=(B20-0.1*MAX(B3,B10))/B21", value: 20 }, "ASC 715 10% Corridor"],
          ["Net Periodic Benefit Cost (NPBC)", { formula: "=B4+B5-B15+B22", value: 113 }, "P&L Pension Expense"],
          ["PBO Liability DV01", 6.5, "$M per bp"],
          ["LDI Hedging Portfolio DV01", 5.525, "$M per bp"],
          ["Unhedged Net DV01", { formula: "=B25-B24", value: -0.975 }, "LDI DV01 - PBO DV01"],
          ["Interest-Rate Hedge Ratio (%)", { formula: "=B25/B24*100", value: 85.0 }, "Target >= 70%"],
          ["LDI Allocation (%)", 65.0, "Hedging Sleeve"],
          ["Return-Seeking Allocation (%)", 35.0, "Growth Sleeve"],
        ],
      },
      {
        name: "LDI_Mandate_Book",
        rows: [
          ["LDI Manager & Mandate Allocation Schedule ($ in millions)"],
          ["Mandate Name", "Sleeve", "Market Value", "Weight (%)", "Duration (yrs)", "DV01"],
          ["Long Duration Corporate Credit", "LDI", 1700, { formula: "=C3/4850*100", value: 35.0515 }, 14.5, 2.465],
          ["Long Treasury STRIPS Overlay", "LDI", 1452.5, { formula: "=C4/4850*100", value: 29.9485 }, 21.0671, 3.06],
          ["Global Public Equities", "Return-Seeking", 1100, { formula: "=C5/4850*100", value: 22.6804 }, 0.0, 0.0],
          ["Private Credit & Infrastructure", "Return-Seeking", 597.5, { formula: "=C6/4850*100", value: 12.3196 }, 0.0, 0.0],
          ["Total", "", { formula: "=SUM(C3:C6)", value: 4850 }, { formula: "=SUM(D3:D6)", value: 100.0 }, "", { formula: "=SUM(F3:F6)", value: 5.525 }],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(xlsxBytes, "meridian_pension_ldi.xlsx");
    const rep = runPensionLdiAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(19);
    expect(rep.metrics.ldiScore).toBe(100);
    expect(rep.metrics.ldiGrade).toBe("A+");
    expect(rep.metrics.fundedRatioPct).toBeCloseTo(97.0, 2);
    expect(rep.metrics.interestRateHedgeRatioPct).toBeCloseTo(85.0, 2);
    expect(rep.metrics.netPeriodicBenefitCost).toBeCloseTo(113e6, 0);
    expect(rep.mandates.length).toBe(4);

    const md = renderPensionLdiMarkdown(rep, { clientName: "Meridian Corporate DB Plan", engagementPeriod: "FY2026" });
    expect(md).toContain("Enterprise Super-Engine #33");
    expect(md).toContain("Meridian Corporate DB Plan");

    const expBytes = exportPensionLdiAuditXlsx(rep, { clientName: "Meridian Corporate DB Plan" });
    const expWb = await parseXlsxBytes(expBytes, "ldi_audit.xlsx");
    expect(expWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Pension_LDI_Audit", "_Crossfoot_LDI_Mandate_Book"]);
    const auditSh = expWb.sheets[0]!;
    expect(auditSh.cells.get("B10")?.evaluatedValue).toBe(rep.checks.length);
    expect(auditSh.cells.get("B11")?.evaluatedValue).toBe(rep.passCount);
    expect(auditSh.cells.get("B13")?.evaluatedValue).toBe(0);
    // Re-auditing exported workbook MUST be idempotent (INCOMPLETE!)
    expect(runPensionLdiAudit({ xlsxModel: expWb }).overallStatus).toBe("INCOMPLETE");
  });

  test("2. Detects ERISA At-Risk Funded Ratio (<80%), Broken PBO/Asset Roll-Forwards, Wrong Corridor/NPBC, Under-Hedged LDI (<40%), Mandate Dupes/Concentration & Formula Errors", async () => {
    const brokenXlsx = buildCleanXlsxBytes([
      {
        name: "Pension_Stress",
        rows: [
          ["Stressed Pension Plan ($ in millions)"],
          ["Beginning PBO", 4800],
          ["Service Cost", 140],
          ["Interest Cost", 252],
          ["Actuarial Loss/(Gain)", 58],
          ["Benefits Paid", 250],
          ["Projected Benefit Obligation (PBO)", 5500], // Broken! Actual roll-forward = 5000
          ["Accumulated Benefit Obligation (ABO)", 5700], // ABO > PBO FAIL!
          ["Beginning Plan Assets", 4200],
          ["Actual Return on Plan Assets", 100],
          ["Employer Contributions", 50],
          ["Fair Value of Plan Assets", 3850], // Broken! Actual = 4100; Funded Ratio = 70% < 80% ERISA FAIL!
          ["Net Funded Status", -1200], // Broken! Actual = 3850 - 5500 = -1650
          ["PBO Funded Ratio (%)", 70.0], // < 80% ERISA At-Risk FAIL!
          ["Discount Rate (%)", 5.25],
          ["Expected Return on Plan Assets Rate (%)", 6.5],
          ["Expected Return on Plan Assets", 273],
          ["Unrecognized Actuarial Loss (AOCI)", 880], // Corridor = 480 -> Excess = 400 / 10 = 40
          ["Average Remaining Service Period (yrs)", 10],
          ["Corridor Amortization", 5.0], // Broken! Actual = 40
          ["Net Periodic Benefit Cost (NPBC)", 200], // Broken! Actual = 140+252-273+5 = 124
          ["PBO Liability DV01", 6.5],
          ["LDI Hedging Portfolio DV01", 1.95],
          ["Interest-Rate Hedge Ratio (%)", 30.0], // < 40% severely under-hedged FAIL!
          ["LDI Allocation (%)", 30.0],
          ["Return-Seeking Allocation (%)", 55.0], // Sums to 85% != 100% FAIL!
          ["Broken Cell", { formula: "=1/0", value: "#DIV/0!" }],
        ],
      },
      {
        name: "Mandate_Book",
        rows: [
          ["Mandate Name", "Sleeve", "Market Value", "Weight (%)", "Duration (yrs)", "DV01"],
          ["Core Long Credit", "LDI", 3000, 77.92, 12.0, 1.95], // > 70% concentration FAIL!
          ["Core Long Credit", "Return-Seeking", 850, 22.08, 0.0, 0.0], // Duplicate mandate FAIL!
          ["Total", "", 4200, 100.0, "", 1.95], // MV footing 3850 != 4200 FAIL!
        ],
      },
    ]);

    const wb = await parseXlsxBytes(brokenXlsx, "stressed_pension.xlsx");
    const rep = runPensionLdiAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.metrics.ldiScore).toBeLessThanOrEqual(50);
    const fails = new Set(rep.checks.filter((c) => c.status === "FAIL").map((c) => c.id));
    expect(fails.has("LDI-ERR-1")).toBe(true);
    expect(fails.has("LDI-FUNDED-BRIDGE")).toBe(true);
    expect(fails.has("LDI-ERISA-FUNDED-GATE")).toBe(true);
    expect(fails.has("LDI-ABO-LE-PBO")).toBe(true);
    expect(fails.has("LDI-PBO-ROLLFORWARD")).toBe(true);
    expect(fails.has("LDI-ASSETS-ROLLFORWARD")).toBe(true);
    expect(fails.has("LDI-CORRIDOR-AMORT")).toBe(true);
    expect(fails.has("LDI-NPBC-BRIDGE")).toBe(true);
    expect(fails.has("LDI-HEDGE-RATIO-GATE")).toBe(true);
    expect(fails.has("LDI-GLIDEPATH-ALLOC-SUM")).toBe(true);
    expect(fails.has("LDI-MANDATE-DUPES")).toBe(true);
    expect(fails.has("LDI-MANDATE-CONC")).toBe(true);
  });

  test("3. Real-Banner PDF Pension LDI Extraction + Non-LDI Rejection Gate", async () => {
    const mkBox = (x: number, y: number, w: number, h: number) => ({ page: 1, x, y, w, h, pageWidth: 612, pageHeight: 792 });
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
          colHeader: "FY2026",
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
      fileName: "pension_ldi_report.pdf",
      sha256Hex: "3".repeat(64),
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
          title: "Pension Plan ASC 715 Valuation & LDI Summary ($ in millions)",
          bannerScale: 1_000_000n,
          bannerText: "$ in millions",
          headers: ["Metric", "FY2026"],
          rows: [
            mkBannerRow(0, "Fair Value of Plan Assets", "4,850"),
            mkBannerRow(1, "Projected Benefit Obligation (PBO)", "5,000"),
            mkBannerRow(2, "Net Funded Status", "(150)"),
            mkBannerRow(3, "PBO Funded Ratio (%)", "97.00%"),
            mkBannerRow(4, "Discount Rate (%)", "5.25%"),
            mkBannerRow(5, "PBO Liability DV01", "6.50"),
            mkBannerRow(6, "LDI Hedging Portfolio DV01", "5.525"),
            mkBannerRow(7, "Interest-Rate Hedge Ratio (%)", "85.00%"),
          ],
        },
      ],
    };

    const pdfRep = runPensionLdiAudit({ pdfModel: pdf });
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.metrics.planAssets).toBeCloseTo(4.85e9, 0);
    expect(pdfRep.metrics.pbo).toBeCloseTo(5.0e9, 0);
    expect(pdfRep.metrics.fundedRatioPct).toBeCloseTo(97.0, 2);
    expect(pdfRep.metrics.discountRatePct).toBeCloseTo(5.25, 2);
    expect(pdfRep.metrics.interestRateHedgeRatioPct).toBeCloseTo(85.0, 2);

    // Non-LDI SaaS P&L must return INCOMPLETE!
    const saasWb = await parseXlsxBytes(
      buildCleanXlsxBytes([{ name: "P_and_L", rows: [["Revenue", 500], ["EBITDA", 120], ["Net Income", 80]] }]),
      "saas.xlsx",
    );
    expect(runPensionLdiAudit({ xlsxModel: saasWb }).overallStatus).toBe("INCOMPLETE");
  });

  test("4. ALL +10 v15.5.0 Calc-24.2-native *_ADD handlers (1,680 CANONICAL FNS!) + ARRAYFORMULA + strict guards", () => {
    const dataS = [1, 2, 3, 4];
    const dataT = [100, 120, 140, 160];
    const ctx: EvalContext = {
      currentSheet: "S1",
      getCellValue: (sheet, col, row) => {
        if (sheet === "Data" && col === 19 && row >= 1 && row <= 4) return { status: "OK", value: dataS[row - 1]! };
        if (sheet === "Data" && col === 20 && row >= 1 && row <= 4) return { status: "OK", value: dataT[row - 1]! };
        if (col === 1 && row === 1) return { status: "OK", value: 0.95 };
        if (col === 2 && row === 1) return { status: "OK", value: 0.9 };
        if (col === 3 && row === 1) return { status: "OK", value: 16 };
        return { status: "OK", value: null };
      },
      getCellFormula: (_sheet, col, row) => (col === 1 && row === 1 ? "=F.INV(0.95,6,14)" : undefined),
    };

    const checkEq = (f1: string, f2: string) => {
      const r1 = evaluateFormula(f1, ctx);
      const r2 = evaluateFormula(f2, ctx);
      expect(r1.status).toBe("OK");
      expect(r2.status).toBe("OK");
      if (typeof r2.value === "string") expect(r1.value).toBe(r2.value);
      else expect(Math.abs(Number(r1.value) - Number(r2.value))).toBeLessThanOrEqual(1e-10);
    };

    checkEq("=F.INV.LT_ADD(0.95,6,14)", "=F.INV(0.95,6,14)");
    checkEq('=ERRORTYPE_ADD(VALUE("bad"))', '=ERRORTYPE(VALUE("bad"))');
    checkEq("=FORMULA_ADD(A1)", "=FORMULATEXT(A1)");
    checkEq("=FORECAST.ETS.CONFINT_ADD(18,Data!T1:T4,Data!S1:S4,0.95,0)", "=FORECAST.ETS.CONFINT(18,Data!T1:T4,Data!S1:S4,0.95,0)");
    checkEq("=FORECAST.ETS.SEASONALITY_ADD(Data!T1:T4,Data!S1:S4)", "=FORECAST.ETS.SEASONALITY(Data!T1:T4,Data!S1:S4)");
    checkEq("=FORECAST.ETS.STAT_ADD(Data!T1:T4,Data!S1:S4,8,0)", "=FORECAST.ETS.STAT(Data!T1:T4,Data!S1:S4,8,0)");
    checkEq("=FORECAST.ETS.ADD_ADD(16,Data!T1:T4,Data!S1:S4,0)", "=FORECAST.ETS.ADD(16,Data!T1:T4,Data!S1:S4,0)");
    checkEq("=FORECAST.ETS.PI.ADD_ADD(21,Data!T1:T4,Data!S1:S4,0.9,0)", "=FORECAST.ETS.PI.ADD(21,Data!T1:T4,Data!S1:S4,0.9,0)");
    checkEq("=FORECAST.ETS.STAT.ADD_ADD(Data!T1:T4,Data!S1:S4,8,0)", "=FORECAST.ETS.STAT.ADD(Data!T1:T4,Data!S1:S4,8,0)");
    checkEq("=FORECAST.ETS.MULT_ADD(17,Data!T1:T4,Data!S1:S4,0)", "=FORECAST.ETS.MULT(17,Data!T1:T4,Data!S1:S4,0)");

    // 1x1 range, 1x1 matrix & ARRAYFORMULA broadcast
    expect(evaluateFormula("=F.INV.LT_ADD(A1:A1,6,14)", ctx).status).toBe("OK");
    expect(evaluateFormula("=F.INV.LT_ADD(TRANSPOSE(0.95),6,14)", ctx).status).toBe("OK");
    expect(evaluateFormula("=FORECAST.ETS.ADD_ADD(C1:C1,Data!T1:T4,Data!S1:S4,0)", ctx).status).toBe("OK");
    expect(evaluateFormula("=ARRAYFORMULA(F.INV.LT_ADD(A1:B1,6,14))", ctx).matrix?.[0]?.length).toBe(2);
    expect(evaluateFormula("=ARRAYFORMULA(ERRORTYPE_ADD(HSTACK(1/0,NA())))", ctx).matrix?.[0]).toEqual([532, 32767]);

    // Strict guards: multi-cell range -> #VALUE!, boolean -> #VALUE!, empty_arg -> #VALUE!, 3D ref -> #VALUE!, matrixErrors -> #DIV/0!
    expect(evaluateFormula("=F.INV.LT_ADD(A1:B1,6,14)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=F.INV.LT_ADD(TRUE,6,14)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=F.INV.LT_ADD(0.95,,14)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=F.INV.LT_ADD(HSTACK(1/0,2),6,14)", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula("=F.INV.LT_ADD(+S1:S2!A1,6,14)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=ERRORTYPE_ADD(A1:B1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=ERRORTYPE_ADD(S1:S2!A1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=FORMULA_ADD(A1:B1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=FORMULA_ADD(123)", ctx)).toEqual({ status: "ERROR", errorCode: "#N/A" });
    expect(evaluateFormula("=ARRAYFORMULA(FORMULA_ADD(A1:B1))", ctx).matrix?.[0]?.[0]).toBe("=F.INV(0.95,6,14)");
    expect(evaluateFormula("=FORMULA_ADD(S1:S2!A1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=FORECAST.ETS.ADD_ADD(A1:B1,Data!T1:T4,Data!S1:S4,0)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=FORECAST.ETS.MULT_ADD(TRUE,Data!T1:T4,Data!S1:S4,0)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=FORECAST.ETS.CONFINT_ADD(HSTACK(1/0,2),Data!T1:T4,Data!S1:S4,0.95,0)", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula("=FORECAST.ETS.STAT_ADD(Data!T1:T4,Data!S1:S4,TRUE,0)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });

  test("5. CLI `crossfoot ldi` end-to-end JSON, --out-xlsx, --out-memo & --fail-on-red exit codes", () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v155-cli-"));
    try {
      const inPath = join(dir, "pension_ldi.xlsx");
      const outXlsx = join(dir, "ldi_audit.xlsx");
      const outMemo = join(dir, "ldi_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Pension_LDI",
            rows: [
              ["Meridian DB Pension LDI ($ in millions)"],
              ["Fair Value of Plan Assets", 4850],
              ["Projected Benefit Obligation (PBO)", 5000],
              ["Net Funded Status", -150],
              ["PBO Funded Ratio (%)", 97.0],
              ["Discount Rate (%)", 5.25],
              ["PBO Liability DV01", 6.5],
              ["LDI Hedging Portfolio DV01", 5.525],
              ["Interest-Rate Hedge Ratio (%)", 85.0],
            ],
          },
        ]),
      );

      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "ldi",
          inPath,
          "--min-funded-pct",
          "90",
          "--min-hedge-ratio-pct",
          "70",
          "--max-single-mandate-pct",
          "45",
          "--max-discount-rate-pct",
          "8.5",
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
      const parsed = JSON.parse(res.stdout) as { overallStatus: string; metrics: { ldiScore: number } };
      expect(parsed.overallStatus).toBe("PASS");
      expect(parsed.metrics.ldiScore).toBe(100);
      expect(readFileSync(outMemo, "utf-8")).toContain("Enterprise Super-Engine #33");
      expect(readFileSync(outXlsx).byteLength).toBeGreaterThan(2000);

      const badFlag = spawnSync("bun", ["run", "packages/cli/src/index.ts", "ldi", inPath, "--bad-flag", "1"], {
        cwd: process.cwd(),
        encoding: "utf-8",
      });
      expect(badFlag.status).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  }, 15_000);
});
