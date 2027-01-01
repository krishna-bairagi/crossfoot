/**
 * Crossfoot v19.4.0 — 69th Enterprise Super-Engine (Institutional Green-Hydrogen, Clean-Ammonia & Carbon-Capture [§45V / §45Q] Project-Finance Engine)
 * + 2,040 CANONICAL FORMULA FUNCTIONS (COM.MICROSOFT.{SUMSQ,ROUNDDOWN,ROUNDUP,TRUNC,INT,ABS,ROUND,FLOOR,CEILING,ROMAN})!
 */

import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  computeStatutory45vMaxRate,
  detectRowScaleOverride,
  parseFinancialNumber,
  renderCleanHydrogenMarkdown,
  runCleanHydrogenAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportCleanHydrogenAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("v19.4.0 — Green-Hydrogen, Clean-Ammonia & Carbon-Capture (§45V / §45Q) Engine (#69) & 2,040 Canonical Functions", () => {
  test("1. Clean 1,000MW Tier-1 Green-Hydrogen & Ammonia Project passes Electrolyzer Mass-Balance, SEC, CapEx/Funding, §45V Tier-1 PTC, LCOH Margin, Offtake & DSCR proofs & exports 2-tab live-formula .xlsx", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    expect(computeStatutory45vMaxRate(0.32)).toBe(3.0);
    expect(computeStatutory45vMaxRate(1.1)).toBe(1.0);
    expect(computeStatutory45vMaxRate(2.1)).toBe(0.75);
    expect(computeStatutory45vMaxRate(3.5)).toBe(0.6);
    expect(computeStatutory45vMaxRate(4.5)).toBe(0.0);

    // 1,000 MW × 50% × 8,760 / 52 kWh/kg = 84,230.77 MT/yr
    const bytes = buildCleanXlsxBytes([
      {
        name: "H2_Project_Summary",
        rows: [
          ["Gulf Coast 1GW Green-Hydrogen & Clean-Ammonia Project ($ in millions)", "FY2028"],
          ["Electrolyzer Nameplate Capacity (MW)", 1000],
          ["Electrolyzer Capacity Factor (%)", 50.0],
          ["Specific Energy Consumption (kWh/kg)", 52.0],
          ["Annual Green Hydrogen Production (MT/yr)", 84231],
          ["Electrolyzer & Stack CapEx", 850],
          ["Renewable Power & Interconnect CapEx", 650],
          ["Balance of Plant & Ammonia Synthesis CapEx", 500],
          ["Total Project CapEx", 2000],
          ["DOE LPO Loan Drawn", 1200],
          ["Tax Equity & §45V Transfer Proceeds", 400],
          ["Sponsor Equity", 400],
          ["Total Project Funding Sources", 2000],
          ["Lifecycle Carbon Intensity (kg CO2e/kg H2)", 0.32],
          ["§45V PTC Rate ($/kg)", 3.0],
          ["Annual §45V Tax Credit Proceeds", 252.693],
          ["LCOH ($/kg)", 4.6],
          ["Realized H2 Offtake Price ($/kg)", 2.8],
          ["Contracted Take-or-Pay Offtake Share (%)", 85.0],
          ["Offtake Contract WALT (Years)", 15.0],
          ["Project CFADS", 225],
          ["Annual Project Debt Service", 140],
          ["Project DSCR (x)", 1.61],
        ],
      },
      {
        name: "Offtakers",
        rows: [
          ["Offtaker Name", "Counterparty Group", "Credit Rating", "Annual Volume (MT)", "Annual Revenue ($M)", "Allocation Share (%)", "Term (Yrs)"],
          ["Yara Clean Ammonia", "Yara", "BBB", 28638, 80.2, 34.0, 15.0],
          ["Air Products Gulf", "Air Products", "A", 25269, 70.8, 30.0, 15.0],
          ["CF Industries Ammonia", "CF Industries", "BBB", 17689, 49.5, 21.0, 14.0],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "green_h2_1gw.xlsx");
    const rep = runCleanHydrogenAudit(wb);

    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(13);
    expect(rep.metrics.hydrogenScore).toBe(100);
    expect(rep.metrics.hydrogenGrade).toBe("A+");
    expect(rep.metrics.electrolyzerCapacityMw).toBe(1000);
    expect(rep.metrics.annualH2ProductionMt).toBe(84231);
    expect(rep.metrics.unitMarginPerKg).toBeCloseTo(1.2, 2); // 2.80 + 3.00 - 4.60 = $1.20/kg
    expect(rep.metrics.projectDscrX).toBeCloseTo(225 / 140, 2);
    expect(rep.metrics.maxOfftakerSharePct).toBeCloseTo(34.0, 2);

    const expBytes = exportCleanHydrogenAuditXlsx(rep, { clientName: "Gulf Green H2 Holdings" });
    const expWb = await parseXlsxBytes(expBytes, "h2_export.xlsx");
    expect(expWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_H2_Audit", "_Crossfoot_H2_Offtakers"]);
    const s1 = expWb.sheets[0]!;
    expect(s1.cells.get("B10")?.evaluatedValue).toBe(rep.checks.length);
    expect(s1.cells.get("B14")?.evaluatedValue).toBe("PASS");
    const s2 = expWb.sheets[1]!;
    expect(s2.cells.get("D5")?.formula).toBe("=SUM(D2:D4)");
    expect(s2.cells.get("D5")?.evaluatedValue).toBe(71596);

    const md = renderCleanHydrogenMarkdown(rep);
    expect(md).toContain("Crossfoot Institutional Green-Hydrogen");
    expect(md).toContain("100/100 (A+)");
  });

  test("2. Overstated §45V Credit & Broken Physics Project catches Mass-Balance break, SEC >65, Funding gap, CI>0.45 claiming $3.00/kg Tier-1 PTC, underwater LCOH, Merchant <50%, WALT <5, DSCR <1.15x, Over-committed Offtake & Formula Error", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Broken_H2",
        rows: [
          ["Blue/Green Hydrogen Plant ($ in millions)", "FY2028"],
          ["Electrolyzer Nameplate Capacity (MW)", 500],
          ["Electrolyzer Capacity Factor (%)", 45.0],
          ["Specific Energy Consumption (kWh/kg)", 68.0], // > 65 FAIL
          ["Annual Green Hydrogen Production (MT/yr)", 60000], // physical max ~28,985 MT -> FAIL!
          ["Electrolyzer & Stack CapEx", 500],
          ["Balance of Plant & Ammonia Synthesis CapEx", 400],
          ["Total Project CapEx", 1100], // breaks vs 900!
          ["DOE LPO Loan Drawn", 600],
          ["Sponsor Equity", 300],
          ["Total Project Funding Sources", 900], // $200M funding gap!
          ["Lifecycle Carbon Intensity (kg CO2e/kg H2)", 1.2], // Tier-2 max $1.00/kg!
          ["§45V PTC Rate ($/kg)", 3.0], // OVERSTATED vs $1.00/kg -> H2-03A FAIL!!
          ["Annual §45V Tax Credit Proceeds", 250], // breaks vs 60k*1000*3 = $180M!
          ["LCOH ($/kg)", 5.5], // 2.50 + 1.00 capped - 5.50 = -$2.00/kg underwater FAIL!
          ["Realized H2 Offtake Price ($/kg)", 2.5],
          ["Contracted Take-or-Pay Offtake Share (%)", 40.0], // < 50% FAIL
          ["Offtake Contract WALT (Years)", 4.0], // < 5 yrs FAIL
          ["Project CFADS", 50],
          ["Annual Project Debt Service", 48],
          ["Project DSCR (x)", 1.04], // < 1.15x FAIL
          ["Broken Formula", { formula: "=1/0" }],
        ],
      },
      {
        name: "Offtakers",
        rows: [
          ["Offtaker Name", "Annual Volume (MT)", "Allocation Share (%)"],
          ["Single Giant Buyer", 70000, 75], // > 60k production AND > 65% concentration FAIL!
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "broken_h2.xlsx");
    const rep = runCleanHydrogenAudit(wb);
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.metrics.hydrogenScore).toBeLessThanOrEqual(40);
    expect(rep.metrics.hydrogenGrade).toBe("F");

    const failIds = new Set(rep.checks.filter((c) => c.status === "FAIL").map((c) => c.id));
    expect(failIds.has("H2-ERR")).toBe(true);
    expect(failIds.has("H2-01A")).toBe(true);
    expect(failIds.has("H2-01B")).toBe(true);
    expect(failIds.has("H2-02A")).toBe(true);
    expect(failIds.has("H2-02B")).toBe(true);
    expect(failIds.has("H2-03A")).toBe(true);
    expect(failIds.has("H2-03B")).toBe(true);
    expect(failIds.has("H2-04")).toBe(true);
    expect(failIds.has("H2-05")).toBe(true);
    expect(failIds.has("H2-05B")).toBe(true);
    expect(failIds.has("H2-06")).toBe(true);
    expect(failIds.has("H2-07A")).toBe(true);
    expect(failIds.has("H2-07B")).toBe(true);
  });

  test("3. PDF §45Q Carbon-Capture Extraction, detectRowScaleOverride exemptions & non-Hydrogen INCOMPLETE guard", async () => {
    expect(detectRowScaleOverride("Electrolyzer Nameplate Capacity (MW)")).toBe(1n);
    expect(detectRowScaleOverride("Specific Energy Consumption (kWh/kg)")).toBe(1n);
    expect(detectRowScaleOverride("Lifecycle Carbon Intensity (kg CO2e/kg H2)")).toBe(1n);
    expect(detectRowScaleOverride("§45V PTC Rate ($/kg)")).toBe(1n);
    expect(detectRowScaleOverride("LCOH ($/kg)")).toBe(1n);
    expect(detectRowScaleOverride("Project DSCR (x)")).toBe(1n);
    // Monetary rows must preserve $M scale!
    expect(detectRowScaleOverride("Total Project CapEx")).toBeUndefined();
    expect(detectRowScaleOverride("Annual §45V Tax Credit Proceeds")).toBeUndefined();
    expect(detectRowScaleOverride("Project CFADS")).toBeUndefined();

    const bbox = { page: 1, x: 50, y: 100, w: 80, h: 12, pageWidth: 612, pageHeight: 792 };
    const mkRow = (idx: number, label: string, rawText: string, scale: bigint) => ({
      rowIndex: idx,
      label,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      cells: [
        {
          id: `c-${idx}`,
          page: 1,
          rowIndex: idx,
          colIndex: 1,
          rowLabel: label,
          colHeader: "FY2028",
          rawText,
          parsed: parseFinancialNumber(rawText, { bannerScale: scale, allowYearLikeNumber: true })!,
          bbox,
          appliedScale: scale,
          scaleSource: scale > 1n ? ("banner" as const) : ("none" as const),
          isSubtotal: false,
          isTotal: false,
          underlineKind: "none" as const,
          extractionConfidence: "EXACT" as const,
        },
      ],
    });

    const pdfCcs: PdfExtractionResult = {
      fileName: "ccs_45q_offering.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [
        {
          id: "t1",
          page: 1,
          title: "Permian Direct Air Capture & Carbon-Capture §45Q Project ($ in millions) FY2028",
          bannerScale: 1_000_000n,
          bannerText: "($ in millions)",
          headers: ["Metric", "FY2028"],
          rows: [
            mkRow(1, "Annual CO2 Captured (ktpa)", "500", 1n), // 500 ktpa = 500,000 MT/yr!
            mkRow(2, "§45Q Credit Rate ($/MT)", "180", 1n), // $180/MT DAC rate
            mkRow(3, "Annual §45Q Tax Credit Proceeds", "90", 1_000_000n), // 500,000 * $180 = $90M exact!
            mkRow(4, "Contracted Take-or-Pay Offtake Share (%)", "80.0%", 1n),
            mkRow(5, "Offtake Contract WALT (Months)", "144", 1n), // 12 yrs
            mkRow(6, "Project CFADS", "75", 1_000_000n),
            mkRow(7, "Annual Project Debt Service", "45", 1_000_000n),
            mkRow(8, "Project DSCR (x)", "1.67", 1n),
          ],
        },
      ],
      narrativeClaims: [],
      allNumericCells: [],
      warnings: [],
    };
    const pdfRep = runCleanHydrogenAudit(pdfCcs);
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.metrics.hydrogenScore).toBe(100);
    expect(pdfRep.metrics.annualCo2CapturedMt).toBe(500_000);
    expect(pdfRep.metrics.offtakeWaltYears).toBeCloseTo(12.0, 2);

    // Non-Hydrogen Telecom Tower model must return INCOMPLETE cleanly!
    const towerWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Tower",
          rows: [
            ["Macro Telecom-Tower ABS ($M)", "FY2027"],
            ["Tenancy Ratio (x)", 2.3],
            ["Project DSCR (x)", 2.0],
          ],
        },
      ]),
      "tower.xlsx",
    );
    expect(runCleanHydrogenAudit(towerWb).overallStatus).toBe("INCOMPLETE");
  });

  test("4. CLI 'crossfoot hydrogen' writes live-formula .xlsx + memo, honors --json & --fail-on-red, rejects bad flags & input overwrite", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v194-cli-"));
    try {
      const modelPath = join(dir, "h2_model.xlsx");
      const outXlsx = join(dir, "h2_out.xlsx");
      const outMemo = join(dir, "h2_memo.md");
      writeFileSync(
        modelPath,
        buildCleanXlsxBytes([
          {
            name: "H2",
            rows: [
              ["Green Hydrogen §45V Project ($M)", "FY2028"],
              ["Electrolyzer Nameplate Capacity (MW)", 500],
              ["Electrolyzer Capacity Factor (%)", 50],
              ["Specific Energy Consumption (kWh/kg)", 52],
              ["Annual Green Hydrogen Production (MT/yr)", 42115],
              ["Lifecycle Carbon Intensity (kg CO2e/kg H2)", 0.3],
              ["§45V PTC Rate ($/kg)", 3.0],
              ["LCOH ($/kg)", 4.5],
              ["Realized H2 Offtake Price ($/kg)", 2.8],
              ["Contracted Take-or-Pay Offtake Share (%)", 80],
              ["Offtake Contract WALT (Years)", 12],
              ["Project CFADS", 110],
              ["Annual Project Debt Service", 70],
              ["Project DSCR (x)", 1.57],
            ],
          },
        ]),
      );

      const rc = await runCli(["hydrogen", modelPath, "--out-xlsx", outXlsx, "--out-memo", outMemo, "--json", "--fail-on-red"]);
      expect(rc).toBe(0);
      const writtenWb = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "h2_out.xlsx");
      expect(writtenWb.sheets.some((s) => s.name === "_Crossfoot_H2_Audit")).toBe(true);
      expect(readFileSync(outMemo, "utf-8")).toContain("Crossfoot Institutional Green-Hydrogen");

      expect(await runCli(["hydrogen", modelPath, "--bad-flag", "1"])).toBe(1);
      expect(await runCli(["hydrogen", modelPath, "--max-sec-kwh-kg", "10"])).toBe(1);
      expect(await runCli(["hydrogen", modelPath, "--out-xlsx", modelPath])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. 2,040 CANONICAL FUNCTIONS: All 10 new v19.4.0 COM.MICROSOFT.* SumSq/Rounding/Floor/Ceiling/Roman handlers + single-pass ARRAYFORMULA + domain guards", () => {
    let defCalls = 0;
    const ctx: EvalContext = {
      currentSheet: "Sheet1",
      getCellValue: (_sheet, col, row) => {
        if (col === 1 && row === 1) return { status: "OK", value: 3 };
        if (col === 1 && row === 2) return { status: "OK", value: 4 };
        if (col === 2 && row === 1) return { status: "OK", value: "text" };
        if (col === 2 && row === 2) return { status: "OK", value: Number.POSITIVE_INFINITY };
        return { status: "OK", value: null };
      },
      resolveDefinedName: (name) => {
        if (name.toUpperCase() === "H2_VAL") {
          defCalls++;
          return "A2";
        }
        if (name.toUpperCase() === "H2_RNG") {
          defCalls++;
          return "A1:A2";
        }
        return undefined;
      },
    };

    expect(evaluateFormula("=COM.MICROSOFT.SUMSQ(7,11,13)", ctx).value).toBe(339);
    expect(evaluateFormula("=COM.MICROSOFT.ROUNDDOWN(84.789,2)", ctx).value).toBe(84.78);
    expect(evaluateFormula("=COM.MICROSOFT.ROUNDUP(84.711,2)", ctx).value).toBe(84.72);
    expect(evaluateFormula("=COM.MICROSOFT.TRUNC(-93.867,2)", ctx).value).toBe(-93.86);
    expect(evaluateFormula("=COM.MICROSOFT.INT(-19.27)", ctx).value).toBe(-20);
    expect(evaluateFormula("=COM.MICROSOFT.ABS(-438.65)", ctx).value).toBe(438.65);
    expect(evaluateFormula("=COM.MICROSOFT.ROUND(67.485,2)", ctx).value).toBe(67.49);
    expect(evaluateFormula("=COM.MICROSOFT.FLOOR(83.7,5)", ctx).value).toBe(80);
    expect(evaluateFormula("=COM.MICROSOFT.CEILING(83.2,5)", ctx).value).toBe(85);
    expect(evaluateFormula("=COM.MICROSOFT.ROMAN(1987,0)", ctx).value).toBe("MCMLXXXVII");
    expect(evaluateFormula("=COM.MICROSOFT.ROMAN(499,FALSE)", ctx).value).toBe("ID");

    // Single-pass SUMSQ over defined-name range + 1×1 dynamic OFFSET ignoring cell text + Infinity -> #NUM!
    defCalls = 0;
    expect(evaluateFormula("=COM.MICROSOFT.SUMSQ(H2_RNG, OFFSET(B1,0,0,1,1))", ctx).value).toBe(25);
    expect(defCalls).toBe(1);
    expect(evaluateFormula("=COM.MICROSOFT.SUMSQ(B1:B2)", ctx).errorCode).toBe("#NUM!");

    // Single-pass ARRAYFORMULA scalar & matrix broadcast
    defCalls = 0;
    const arrScal = evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.ABS(H2_VAL))", ctx);
    expect(arrScal.status).toBe("OK");
    expect(arrScal.value).toBe(4);
    expect(defCalls).toBe(1);

    const arrRnd = evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.CEILING(A1:A2, 2))", ctx);
    expect(arrRnd.status).toBe("OK");
    expect(arrRnd.matrix).toEqual([[4], [4]]);

    // Strict domain & error guards
    expect(evaluateFormula("=COM.MICROSOFT.FLOOR(5,0)", ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula("=COM.MICROSOFT.FLOOR(5,-2)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=COM.MICROSOFT.CEILING(5,-2)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=COM.MICROSOFT.ROMAN(4000)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=COM.MICROSOFT.ABS(TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=COM.MICROSOFT.INT()", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=COM.MICROSOFT.ROUND(1.23,)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=COM.MICROSOFT.SUMSQ(TRUE, 2)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=COM.MICROSOFT.SUMSQ(LAMBDA(x,x))", ctx).errorCode).toBe("#VALUE!");
  });
});
