/**
 * Crossfoot v19.1.0 — 66th Enterprise Super-Engine (Institutional Semiconductor-Fab, CHIPS-Act Grant & EUV Tool-CapEx Financing Engine)
 * + 2,010 CANONICAL FORMULA FUNCTIONS (COM.MICROSOFT.{ACOS,ACOSH,ASIN,ASINH,ATAN,ATAN2,ATANH,COS,COSH,SIN})!
 */

import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  detectRowScaleOverride,
  parseFinancialNumber,
  renderSemiconductorFabMarkdown,
  runSemiconductorFabAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportSemiconductorFabAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("v19.1.0 — Semiconductor-Fab CHIPS/EUV Engine (#66) & 2,010 Canonical Functions", () => {
  test("1. Clean $25B 2nm Leading-Edge Mega-Fab (CHIPS Grant + §48D ITC + EUV CapEx + DSCR) passes all proofs & exports 2-tab live-formula .xlsx", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const bytes = buildCleanXlsxBytes([
      {
        name: "SemiFab_Model",
        rows: [
          ["Arizona 2nm Mega-Fab JV — CHIPS Act & EUV Project Finance Model ($ in millions)", "FY2027"],
          ["Total Fab CapEx", 25000],
          ["Sponsor / JV Equity", 9000],
          ["Senior Project Debt", 7000],
          ["CHIPS Direct Grant", 3500],
          ["Section 48D ITC Credit", 3000],
          ["Customer Prepayments", 2500],
          ["Total Funding Sources", { formula: "=SUM(B3:B7)", value: 25000 }],
          ["Public Subsidy Ratio (%)", { formula: "=(B5+B6)/B2*100", value: 26 }],
          ["EUV Lithography Tool CapEx", 17500],
          ["EUV CapEx Share (%)", { formula: "=B10/B2*100", value: 70 }],
          ["Wafer Start Capacity (WSPM)", 45000],
          ["Wafer Fab Utilization (%)", 88.5],
          ["Leading-Edge Die Yield (%)", 84.0],
          ["Take-or-Pay Offtake Coverage (%)", 72.0],
          ["Fab CFADS", 3200],
          ["Annual Debt Service", 1600],
          ["Fab Project DSCR (x)", { formula: "=B16/B17", value: 2.0 }],
          ["", ""],
          ["Fab Module", "Process Node", "CapEx ($M)", "Wafer Capacity (WSPM)", "Offtake Share (%)"],
          ["Alpha Hyperscaler Allocation", "2nm GAA", 8500, 15000, 28],
          ["Beta AI GPU Allocation", "2nm GAA", 8500, 15000, 26],
          ["Gamma Mobile SoC Allocation", "3nm FinFET", 8000, 15000, 18],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(bytes, "arizona_2nm_fab.xlsx");
    const rep = runSemiconductorFabAudit(wb);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.metrics.semifabScore).toBe(100);
    expect(rep.metrics.semifabGrade).toBe("A+");
    expect(rep.metrics.subsidySharePct).toBeCloseTo(26.0, 2);
    expect(rep.metrics.euvCapexSharePct).toBeCloseTo(70.0, 2);
    expect(rep.metrics.fabDscrX).toBeCloseTo(2.0, 2);
    expect(rep.metrics.scheduleSumCapex).toBe(25_000_000_000);
    expect(rep.metrics.scheduleSumWspm).toBe(45_000);
    expect(rep.metrics.maxOfftakerSharePct).toBeCloseTo(28.0, 2);

    const md = renderSemiconductorFabMarkdown(rep, { clientName: "Arizona Mega-Fab JV", reviewer: "KB" });
    expect(md).toContain("Arizona Mega-Fab JV");
    expect(md).toContain("100/100 (A+)");

    const expBytes = exportSemiconductorFabAuditXlsx(rep, { clientName: "Arizona Mega-Fab JV" });
    const reloaded = await parseXlsxBytes(expBytes, "semifab_audit.xlsx");
    expect(reloaded.sheets.map((s) => s.name)).toEqual(["_Crossfoot_SemiFab_Audit", "_Crossfoot_SemiFab_Pkgs"]);
    const auditSh = reloaded.sheets[0]!;
    expect(auditSh.cells.get("B10")?.evaluatedValue).toBe(rep.checks.length);
    expect(auditSh.cells.get("B14")?.evaluatedValue).toBe("PASS");
    const pkgSh = reloaded.sheets[1]!;
    expect(pkgSh.cells.get("C5")?.formula).toBe("=SUM(C2:C4)");
    expect(pkgSh.cells.get("D5")?.formula).toBe("=SUM(D2:D4)");
  });

  test("2. Distressed Mega-Fab catches funding break, under-subsidized gap, cleanroom omission, low utilization/yield, DSCR breach, WSPM/CapEx breaks, anchor concentration & formula error", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Distressed_Fab",
        rows: [
          ["Distressed Foundry Mega-Fab ($ in millions)", "FY2027"],
          ["Total Fab CapEx", 20000],
          ["Sponsor / JV Equity", 6000],
          ["Senior Project Debt", 8000],
          ["CHIPS Direct Grant", 1000],
          ["Section 48D ITC Credit", 500],
          ["Total Funding Sources", 18000], // Break vs 15,500
          ["EUV Lithography Tool CapEx", 19000], // 95% -> >92% cleanroom understatement FAIL
          ["Wafer Start Capacity (WSPM)", 40000],
          ["Wafer Fab Utilization (%)", 58.0], // <65% FAIL
          ["Leading-Edge Die Yield (%)", 48.0], // <55% FAIL
          ["Take-or-Pay Offtake Coverage (%)", 25.0], // <35% FAIL
          ["Fab CFADS", 1000],
          ["Annual Debt Service", 1000], // 1.00x < 1.15x FAIL
          ["Broken Formula", { formula: "=1/0", value: "#DIV/0!" }],
          ["", ""],
          ["Fab Module", "Process Node", "CapEx ($M)", "Wafer Capacity (WSPM)", "Offtake Share (%)"],
          ["Mega Customer A", "2nm", 12000, 20000, 62], // >50% FAIL
          ["Customer B", "2nm", 5000, 10000, 20], // Sum CapEx 17k vs 20k FAIL; Sum WSPM 30k vs 40k FAIL
        ],
      },
    ]);
    const wb = await parseXlsxBytes(bytes, "distressed_fab.xlsx");
    const rep = runSemiconductorFabAudit(wb);
    expect(rep.overallStatus).toBe("FAIL");
    const byId = new Map(rep.checks.map((c) => [c.id, c]));
    for (const id of ["SFAB-ERR", "SFAB-01A", "SFAB-02", "SFAB-03", "SFAB-04", "SFAB-04B", "SFAB-05", "SFAB-06", "SFAB-07A", "SFAB-07B", "SFAB-07C"]) {
      expect(byId.get(id)?.status).toBe("FAIL");
    }
    expect(rep.metrics.semifabScore).toBeLessThanOrEqual(40);
  });

  test("3. PDF Semiconductor-Fab extraction, detectRowScaleOverride exemptions & non-SemiFab INCOMPLETE guard", () => {
    const mkRow = (rowIndex: number, label: string, rawText: string, bannerScale: bigint = 1_000_000n) => {
      const ov = detectRowScaleOverride(label);
      const scale = ov === 1n ? 1n : bannerScale;
      const parsed = parseFinancialNumber(rawText, { locale: "US", bannerScale: scale, allowYearLikeNumber: true })!;
      return {
        rowIndex,
        label,
        isSubtotal: false,
        isTotal: false,
        underlineKind: "none" as const,
        rowScaleOverride: ov,
        cells: [
          {
            id: `c-${rowIndex}`,
            page: 1,
            rowIndex,
            colIndex: 1,
            rowLabel: label,
            colHeader: "FY2027",
            rawText,
            parsed,
            appliedScale: scale,
            scaleSource: ov === 1n ? ("row_override" as const) : ("banner" as const),
            isSubtotal: false,
            isTotal: false,
            underlineKind: "none" as const,
            extractionConfidence: "EXACT" as const,
            bbox: { page: 1, x: 100, y: 100 + rowIndex * 14, w: 60, h: 10, pageWidth: 612, pageHeight: 792 },
          },
        ],
      };
    };

    const pdf: PdfExtractionResult = {
      fileName: "chips_fab_ic_deck.pdf",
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
          title: "Semiconductor Fab JV — CHIPS Act & EUV Financing Summary ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Metric", "FY2027"],
          rows: [
            mkRow(0, "Total Fab CapEx", "20000"),
            mkRow(1, "Sponsor Equity", "8000"),
            mkRow(2, "Senior Project Debt", "6000"),
            mkRow(3, "CHIPS Direct Grant", "3000"),
            mkRow(4, "Section 48D ITC Credit", "3000"),
            mkRow(5, "EUV Tool CapEx", "14000"),
            mkRow(6, "Wafer Start Capacity (WSPM)", "35000"),
            mkRow(7, "Wafer Fab Utilization (%)", "86.0%"),
            mkRow(8, "Leading-Edge Die Yield (%)", "82.0%"),
            mkRow(9, "Fab CFADS", "2500"),
            mkRow(10, "Annual Debt Service", "1250"),
          ],
        },
      ],
      narrativeClaims: [],
    };
    const rep = runSemiconductorFabAudit(pdf);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.subsidySharePct).toBeCloseTo(30.0, 2);
    expect(rep.metrics.euvCapexSharePct).toBeCloseTo(70.0, 2);
    expect(rep.metrics.fabDscrX).toBeCloseTo(2.0, 2);
    expect(detectRowScaleOverride("Wafer Fab Utilization (%)")).toBe(1n);
    expect(detectRowScaleOverride("Leading-Edge Die Yield (%)")).toBe(1n);
    expect(detectRowScaleOverride("Wafer Start Capacity (WSPM)")).toBe(1n);
    expect(detectRowScaleOverride("Total Fab CapEx ($M)")).toBeUndefined();

    const other: PdfExtractionResult = {
      fileName: "grocery.pdf",
      sha256Hex: "1".repeat(64),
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
          title: "Supermarket Q4 Sales ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Line", "Q4"],
          rows: [mkRow(0, "Produce Sales", "120")],
        },
      ],
      narrativeClaims: [],
    };
    expect(runSemiconductorFabAudit(other).overallStatus).toBe("INCOMPLETE");
  });

  test("4. CLI 'crossfoot semifab' writes live-formula .xlsx + memo, honors --json & --fail-on-red, rejects bad flags", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v191-cli-"));
    try {
      const inPath = join(dir, "semifab_model.xlsx");
      const outXlsx = join(dir, "semifab_out.xlsx");
      const outMemo = join(dir, "semifab_out.md");
      const bytes = buildCleanXlsxBytes([
        {
          name: "SemiFab",
          rows: [
            ["Semiconductor Fab CHIPS Act Model ($ in millions)", "FY2027"],
            ["Total Fab CapEx", 20000],
            ["Sponsor Equity", 8000],
            ["Senior Project Debt", 6000],
            ["CHIPS Direct Grant", 3000],
            ["Section 48D ITC Credit", 3000],
            ["EUV Tool CapEx", 14000],
            ["Wafer Fab Utilization (%)", 85],
            ["Leading-Edge Die Yield (%)", 80],
            ["Fab CFADS", 2200],
            ["Annual Debt Service", 1100],
          ],
        },
      ]);
      writeFileSync(inPath, bytes);
      const rc = await runCli(["semifab", inPath, "--out-xlsx", outXlsx, "--out-memo", outMemo, "--json", "--fail-on-red"]);
      expect(rc).toBe(0);
      expect(readFileSync(outMemo, "utf-8")).toContain("Semiconductor-Fab");
      const outWb = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "semifab_out.xlsx");
      expect(outWb.sheets.some((s) => s.name === "_Crossfoot_SemiFab_Audit")).toBe(true);

      // Strict flag/bounds/overwrite guards
      expect(await runCli(["semifab", inPath, "--bad-flag"])).toBe(1);
      expect(await runCli(["semifab", inPath, "--min-fab-dscr-x", "0.5"])).toBe(1);
      expect(await runCli(["semifab", inPath, "--out-xlsx", inPath])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. 2,010 CANONICAL FUNCTIONS: All 10 new v19.1.0 COM.MICROSOFT.* Trig/Inverse-Trig handlers + single-pass memoization + ARRAYFORMULA broadcast + domain guards", () => {
    let defLookups = 0;
    const ctx: EvalContext = {
      currentSheet: "Sheet1",
      getCellValue: (sh, col, row) => {
        if (sh === "Sheet1" && col === 1 && row === 1) return { status: "OK", value: 0.28 };
        if (sh === "Sheet1" && col === 1 && row === 2) return { status: "OK", value: 0.5 };
        return { status: "OK", value: null };
      },
      resolveDefinedName: (name) => {
        if (name.toUpperCase() === "VOL_X") {
          defLookups++;
          return "0.28";
        }
        return undefined;
      },
    };

    expect(evaluateFormula("=COM.MICROSOFT.ACOS(VOL_X)", ctx).value as number).toBeCloseTo(Math.acos(0.28), 12);
    expect(defLookups).toBe(1);
    expect(evaluateFormula("=COM.MICROSOFT.ACOSH(2.35)", ctx).value as number).toBeCloseTo(Math.acosh(2.35), 12);
    expect(evaluateFormula("=COM.MICROSOFT.ASIN(0.36)", ctx).value as number).toBeCloseTo(Math.asin(0.36), 12);
    expect(evaluateFormula("=COM.MICROSOFT.ASINH(1.85)", ctx).value as number).toBeCloseTo(Math.asinh(1.85), 12);
    expect(evaluateFormula("=COM.MICROSOFT.ATAN(0.92)", ctx).value as number).toBeCloseTo(Math.atan(0.92), 12);
    expect(evaluateFormula("=COM.MICROSOFT.ATAN2(1.7,2.9)", ctx).value as number).toBeCloseTo(Math.atan2(2.9, 1.7), 12);
    expect(evaluateFormula("=COM.MICROSOFT.ATANH(0.62)", ctx).value as number).toBeCloseTo(Math.atanh(0.62), 12);
    expect(evaluateFormula("=COM.MICROSOFT.COS(0.73)", ctx).value as number).toBeCloseTo(Math.cos(0.73), 12);
    expect(evaluateFormula("=COM.MICROSOFT.COSH(1.45)", ctx).value as number).toBeCloseTo(Math.cosh(1.45), 12);
    expect(evaluateFormula("=COM.MICROSOFT.SIN(0.83)", ctx).value as number).toBeCloseTo(Math.sin(0.83), 12);

    // ARRAYFORMULA broadcast + 3D ref rejection + domain/boolean/empty_arg guards
    const bc = evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.SIN(A1:A2))", ctx);
    expect(bc.status).toBe("OK");
    expect((bc.matrix?.[0]?.[0] as number)).toBeCloseTo(Math.sin(0.28), 12);
    expect((bc.matrix?.[1]?.[0] as number)).toBeCloseTo(Math.sin(0.5), 12);
    expect(evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.ACOS(Sheet1:Sheet2!A1:A2))", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.ACOS(1.5)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=COM.MICROSOFT.ACOSH(0.5)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=COM.MICROSOFT.ATANH(1)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=COM.MICROSOFT.ATAN2(0,0)", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula("=COM.MICROSOFT.SIN(TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.COS()", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });
});
