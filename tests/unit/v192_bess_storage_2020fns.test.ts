/**
 * Crossfoot v19.2.0 — 67th Enterprise Super-Engine (Institutional Battery-Energy-Storage [BESS], Grid-Scale Arbitrage & Tolling Project-Finance Engine)
 * + 2,020 CANONICAL FORMULA FUNCTIONS (COM.MICROSOFT.{SINH,TAN,TANH,DEGREES,RADIANS,PI,EXP,LN,LOG,LOG10})!
 */

import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  detectRowScaleOverride,
  parseFinancialNumber,
  renderBessStorageMarkdown,
  runBessStorageAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportBessStorageAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("v19.2.0 — BESS Grid-Scale Storage & Tolling Engine (#67) & 2,020 Canonical Functions", () => {
  test("1. Clean 500MW / 2,000MWh 4-Hr LFP BESS Portfolio passes all Capacity, $/kWh, Tolling, RTE, Degradation, Augmentation, §48E ITC & DSCR proofs & exports 2-tab live-formula .xlsx", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const bytes = buildCleanXlsxBytes([
      {
        name: "BESS_Portfolio",
        rows: [
          ["Horizon Grid-Scale BESS Portfolio — Tolling & §48E ITC Project Finance ($ in millions)", "FY2027"],
          ["Power Capacity (MW)", 500],
          ["Storage Duration (Hours)", 4],
          ["Energy Capacity (MWh)", { formula: "=B2*B3", value: 2000 }],
          ["Installed Cost ($/kWh)", 260],
          ["Total BESS CapEx", { formula: "=B4*B5/1000", value: 520 }],
          ["Total Funding Sources", 520],
          ["Tolling / Capacity Revenue", 60],
          ["Energy Arbitrage Revenue", 28],
          ["Ancillary Services Revenue", 12],
          ["Total Annual Revenue", { formula: "=SUM(B8:B10)", value: 100 }],
          ["Contracted Tolling Share (%)", { formula: "=B8/B11*100", value: 60 }],
          ["Round-Trip Efficiency (%)", 87.5],
          ["Annual Cell Degradation (%)", 2.1],
          ["Augmentation Reserve Coverage (%)", 105.0],
          ["BESS CFADS", 72],
          ["Annual Debt Service", 45],
          ["BESS Project DSCR (x)", { formula: "=B16/B17", value: 1.6 }],
          ["Section 48E ITC Credit", 208],
          ["ITC Share (%)", { formula: "=B19/B6*100", value: 40 }],
          ["", ""],
          ["BESS Site", "ISO", "Energy Capacity (MWh)", "CapEx ($M)", "Portfolio Share (%)"],
          ["Mojave Megapack I", "CAISO", 700, 182, 35],
          ["Permian Ridge BESS", "ERCOT", 700, 182, 35],
          ["Keystone Grid Storage", "PJM", 600, 156, 30],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(bytes, "horizon_bess_2gwh.xlsx");
    const rep = runBessStorageAudit(wb);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.metrics.bessScore).toBe(100);
    expect(rep.metrics.bessGrade).toBe("A+");
    expect(rep.metrics.energyCapacityMwh).toBe(2000);
    expect(rep.metrics.totalBessCapex).toBe(520_000_000);
    expect(rep.metrics.contractedTollingPct).toBeCloseTo(60.0, 2);
    expect(rep.metrics.itcSharePct).toBeCloseTo(40.0, 2);
    expect(rep.metrics.bessDscrX).toBeCloseTo(1.6, 2);
    expect(rep.metrics.scheduleSumCapex).toBe(520_000_000);
    expect(rep.metrics.scheduleSumMwh).toBe(2000);
    expect(rep.metrics.maxIsoSharePct).toBeCloseTo(35.0, 2);

    const md = renderBessStorageMarkdown(rep, { clientName: "Horizon Storage Partners", reviewer: "KB" });
    expect(md).toContain("Horizon Storage Partners");
    expect(md).toContain("100/100 (A+)");

    const expBytes = exportBessStorageAuditXlsx(rep, { clientName: "Horizon Storage Partners" });
    const reloaded = await parseXlsxBytes(expBytes, "bess_audit.xlsx");
    expect(reloaded.sheets.map((s) => s.name)).toEqual(["_Crossfoot_BESS_Audit", "_Crossfoot_BESS_Sites"]);
    const auditSh = reloaded.sheets[0]!;
    expect(auditSh.cells.get("B10")?.evaluatedValue).toBe(rep.checks.length);
    expect(auditSh.cells.get("B14")?.evaluatedValue).toBe("PASS");
    const siteSh = reloaded.sheets[1]!;
    expect(siteSh.cells.get("D5")?.formula).toBe("=SUM(D2:D4)");
    expect(siteSh.cells.get("E5")?.formula).toBe("=SUM(E2:E4)");
    expect(siteSh.cells.get("F5")?.formula).toBe("=SUM(F2:F4)");
  });

  test("2. Distressed Merchant BESS catches MWh/MW break, CapEx/Funding breaks, merchant <30%, RTE <78%, degradation >4%, augmentation <75%, DSCR <1.15x, ISO >60% & formula error", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Distressed_BESS",
        rows: [
          ["Merchant West Texas BESS Project ($ in millions)", "FY2027"],
          ["Power Capacity (MW)", 200],
          ["Storage Duration (Hours)", 4],
          ["Energy Capacity (MWh)", 600], // Break vs 800 MWh!
          ["Installed Cost ($/kWh)", 300],
          ["Total BESS CapEx", 250], // Break vs $180M!
          ["Total Funding Sources", 210], // $40M unfunded gap!
          ["Tolling / Capacity Revenue", 8],
          ["Energy Arbitrage Revenue", 30],
          ["Ancillary Services Revenue", 12],
          ["Total Annual Revenue", 40], // Break vs $50M! & Tolling 20% < 30% FAIL!
          ["Round-Trip Efficiency (%)", 74.0], // <78% FAIL
          ["Annual Cell Degradation (%)", 4.8], // >4.0% FAIL
          ["Augmentation Reserve Coverage (%)", 60.0], // <75% FAIL
          ["BESS CFADS", 20],
          ["Annual Debt Service", 20], // 1.00x < 1.15x FAIL
          ["Broken Cell", { formula: "=1/0", value: "#DIV/0!" }],
          ["", ""],
          ["BESS Site", "ISO", "Energy Capacity (MWh)", "CapEx ($M)", "Portfolio Share (%)"],
          ["West Texas I", "ERCOT", 400, 150, 75], // >60% FAIL
          ["Desert II", "CAISO", 100, 50, 25], // Sum MWh 500 vs 600 FAIL; Sum CapEx 200 vs 250 FAIL
        ],
      },
    ]);
    const wb = await parseXlsxBytes(bytes, "distressed_bess.xlsx");
    const rep = runBessStorageAudit(wb);
    expect(rep.overallStatus).toBe("FAIL");
    const byId = new Map(rep.checks.map((c) => [c.id, c]));
    for (const id of ["BESS-ERR", "BESS-01A", "BESS-01B", "BESS-01C", "BESS-02A", "BESS-02", "BESS-03", "BESS-03B", "BESS-04", "BESS-05", "BESS-07A", "BESS-07B", "BESS-07C"]) {
      expect(byId.get(id)?.status).toBe("FAIL");
    }
    expect(rep.metrics.bessScore).toBeLessThanOrEqual(40);
  });

  test("3. PDF BESS Storage extraction, detectRowScaleOverride exemptions & non-BESS INCOMPLETE guard", () => {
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
      fileName: "bess_ic_memo.pdf",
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
          title: "Standalone Battery Energy Storage (BESS) — §48E ITC & Tolling Summary ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Metric", "FY2027"],
          rows: [
            mkRow(0, "Power Capacity (MW)", "250"),
            mkRow(1, "Storage Duration (Hours)", "4"),
            mkRow(2, "Energy Capacity (MWh)", "1000"),
            mkRow(3, "Installed Cost ($/kWh)", "250"),
            mkRow(4, "Total BESS CapEx", "250"),
            mkRow(5, "Contracted Tolling Share (%)", "65%"),
            mkRow(6, "Round-Trip Efficiency (%)", "88%"),
            mkRow(7, "Annual Cell Degradation (%)", "2.0%"),
            mkRow(8, "Augmentation Reserve Coverage (%)", "100%"),
            mkRow(9, "BESS CFADS", "36"),
            mkRow(10, "Annual Debt Service", "24"),
          ],
        },
      ],
      narrativeClaims: [],
    };
    const rep = runBessStorageAudit(pdf);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.bessDscrX).toBeCloseTo(1.5, 2);
    expect(detectRowScaleOverride("Round-Trip Efficiency (%)")).toBe(1n);
    expect(detectRowScaleOverride("Installed Cost ($/kWh)")).toBe(1n);
    expect(detectRowScaleOverride("Energy Capacity (MWh)")).toBe(1n);
    expect(detectRowScaleOverride("Total BESS CapEx ($M)")).toBeUndefined();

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
    expect(runBessStorageAudit(other).overallStatus).toBe("INCOMPLETE");
  });

  test("4. CLI 'crossfoot bess' writes live-formula .xlsx + memo, honors --json & --fail-on-red, rejects bad flags", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v192-cli-"));
    try {
      const inPath = join(dir, "bess_model.xlsx");
      const outXlsx = join(dir, "bess_out.xlsx");
      const outMemo = join(dir, "bess_out.md");
      const bytes = buildCleanXlsxBytes([
        {
          name: "BESS",
          rows: [
            ["Grid-Scale BESS Project Finance Model ($ in millions)", "FY2027"],
            ["Power Capacity (MW)", 200],
            ["Storage Duration (Hours)", 4],
            ["Energy Capacity (MWh)", 800],
            ["Total BESS CapEx", 200],
            ["Contracted Tolling Share (%)", 60],
            ["Round-Trip Efficiency (%)", 87],
            ["Annual Cell Degradation (%)", 2.0],
            ["Augmentation Reserve Coverage (%)", 100],
            ["BESS CFADS", 30],
            ["Annual Debt Service", 20],
          ],
        },
      ]);
      writeFileSync(inPath, bytes);
      const rc = await runCli(["bess", inPath, "--out-xlsx", outXlsx, "--out-memo", outMemo, "--json", "--fail-on-red"]);
      expect(rc).toBe(0);
      expect(readFileSync(outMemo, "utf-8")).toContain("Battery-Energy-Storage");
      const outWb = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "bess_out.xlsx");
      expect(outWb.sheets.some((s) => s.name === "_Crossfoot_BESS_Audit")).toBe(true);

      expect(await runCli(["bess", inPath, "--bad-flag"])).toBe(1);
      expect(await runCli(["bess", inPath, "--min-rte-pct", "40"])).toBe(1);
      expect(await runCli(["bess", inPath, "--out-xlsx", inPath])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. 2,020 CANONICAL FUNCTIONS: All 10 new v19.2.0 COM.MICROSOFT.* Hyperbolic/Tan/Angle/Exp/Log handlers + single-pass ARRAYFORMULA + domain guards", () => {
    let defLookups = 0;
    const ctx: EvalContext = {
      currentSheet: "Sheet1",
      getCellValue: (sh, col, row) => {
        if (sh === "Sheet1" && col === 1 && row === 1) return { status: "OK", value: 10 };
        if (sh === "Sheet1" && col === 1 && row === 2) return { status: "OK", value: 100 };
        return { status: "OK", value: null };
      },
      resolveDefinedName: (name) => {
        if (name.toUpperCase() === "VOL_Z") {
          defLookups++;
          return "1.15";
        }
        return undefined;
      },
    };

    expect(evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.SINH(VOL_Z))", ctx).value as number).toBeCloseTo(Math.sinh(1.15), 12);
    expect(defLookups).toBe(1);
    expect(evaluateFormula("=COM.MICROSOFT.TAN(0.67)", ctx).value as number).toBeCloseTo(Math.tan(0.67), 12);
    expect(evaluateFormula("=COM.MICROSOFT.TANH(0.88)", ctx).value as number).toBeCloseTo(Math.tanh(0.88), 12);
    expect(evaluateFormula("=COM.MICROSOFT.DEGREES(1.25)", ctx).value as number).toBeCloseTo((1.25 * 180) / Math.PI, 12);
    expect(evaluateFormula("=COM.MICROSOFT.RADIANS(135)", ctx).value as number).toBeCloseTo((135 * Math.PI) / 180, 12);
    expect(evaluateFormula("=COM.MICROSOFT.PI()", ctx).value as number).toBeCloseTo(Math.PI, 15);
    expect(evaluateFormula("=COM.MICROSOFT.EXP(1.35)", ctx).value as number).toBeCloseTo(Math.exp(1.35), 12);
    expect(evaluateFormula("=COM.MICROSOFT.LN(7.25)", ctx).value as number).toBeCloseTo(Math.log(7.25), 12);
    expect(evaluateFormula("=COM.MICROSOFT.LOG(625,5)", ctx).value as number).toBeCloseTo(4, 12);
    expect(evaluateFormula("=COM.MICROSOFT.LOG(1000)", ctx).value as number).toBeCloseTo(3, 12);
    expect(evaluateFormula("=COM.MICROSOFT.LOG10(2500)", ctx).value as number).toBeCloseTo(Math.log10(2500), 12);

    // ARRAYFORMULA broadcast + 3D ref rejection + domain/boolean/empty_arg guards
    const bc = evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.LOG10(A1:A2))", ctx);
    expect(bc.status).toBe("OK");
    expect(bc.matrix).toEqual([[1], [2]]);
    const bc2 = evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.LOG(A1:A2,10))", ctx);
    expect(bc2.status).toBe("OK");
    expect(bc2.matrix).toEqual([[1], [2]]);
    expect(evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.LN(Sheet1:Sheet2!A1:A2))", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.LN(0)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=COM.MICROSOFT.LOG(10,1)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=COM.MICROSOFT.LOG10(-5)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=COM.MICROSOFT.EXP(800)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=COM.MICROSOFT.PI(1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.TAN(TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.LN()", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });
});
