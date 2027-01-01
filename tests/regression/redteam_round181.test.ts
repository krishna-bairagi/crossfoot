/**
 * Round 181 Staff Red-Team Permanent Regressions (Crossfoot v19.4.0 — Super-Engine #69 Clean-Hydrogen §45V/§45Q & 2,040 Canonical Functions).
 * Permanently locks RT181-01 .. RT181-16!
 */

import { describe, expect, test } from "bun:test";
import {
  detectRowScaleOverride,
  parseFinancialNumber,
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

describe("Round 181 Staff Red-Team Regressions (Crossfoot v19.4.0)", () => {
  test("RT181-01, RT181-02 & RT181-03: Internal funding-stack hole (H2-02C), §45Q rate cap (H2-03C), §45V(d)(2) anti-stacking (H2-03D) & exact CI=0.45/negative CI boundary", async () => {
    // RT181-01: Hidden $300M funding hole when totalFundingSources matches CapEx
    const wbHole = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "H2",
          rows: [
            ["Green Hydrogen §45V Project ($M)", "FY2028"],
            ["Total Project CapEx", 2000],
            ["DOE LPO Loan Drawn", 1200],
            ["Tax Equity & §45V Transfer Proceeds", 400],
            ["Sponsor Equity", 100], // sum = 1700 != 2000!
            ["Total Project Funding Sources", 2000],
          ],
        },
      ]),
      "hole.xlsx",
    );
    const repHole = runCleanHydrogenAudit(wbHole);
    expect(repHole.checks.find((c) => c.id === "H2-02C")?.status).toBe("FAIL");
    expect(repHole.overallStatus).toBe("FAIL");

    // RT181-02: Overstated §45Q rate ($900/MT vs $85/MT point-source cap) & §45V(d)(2) anti-stacking
    const wb45q = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "CCS",
          rows: [
            ["Point-Source Carbon-Capture §45Q Project ($M)", "FY2028"],
            ["Annual CO2 Captured (ktpa)", 500],
            ["§45Q Credit Rate ($/MT)", 900],
            ["Annual §45Q Tax Credit Proceeds", 450],
          ],
        },
      ]),
      "ccs_over.xlsx",
    );
    expect(runCleanHydrogenAudit(wb45q).checks.find((c) => c.id === "H2-03C")?.status).toBe("FAIL");

    const wbStack = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "BlueH2",
          rows: [
            ["Blue Hydrogen §45V + §45Q Project ($M)", "FY2028"],
            ["Lifecycle Carbon Intensity (kg CO2e/kg H2)", 0.45],
            ["§45V PTC Rate ($/kg)", 3.0],
            ["§45Q Credit Rate ($/MT)", 85],
          ],
        },
      ]),
      "stack.xlsx",
    );
    const repStack = runCleanHydrogenAudit(wbStack);
    expect(repStack.checks.find((c) => c.id === "H2-03D")?.status).toBe("FAIL");
    // RT181-03: CI === 0.45 is NOT Tier-1 (< 0.45 strict!) -> H2-03 WARN (Tier-2), H2-03A FAIL!
    expect(repStack.checks.find((c) => c.id === "H2-03")?.status).toBe("WARN");
    expect(repStack.checks.find((c) => c.id === "H2-03")?.detail).toContain("Tier-2");
    expect(repStack.checks.find((c) => c.id === "H2-03A")?.status).toBe("FAIL");

    // Negative CI must FAIL H2-03 (never PASS as Tier-1!)
    const wbNegCi = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "NegCI",
          rows: [
            ["Green Hydrogen §45V Project ($M)", "FY2028"],
            ["Lifecycle Carbon Intensity (kg CO2e/kg H2)", -0.5],
          ],
        },
      ]),
      "neg_ci.xlsx",
    );
    expect(runCleanHydrogenAudit(wbNegCi).checks.find((c) => c.id === "H2-03")?.status).toBe("FAIL");
  });

  test("RT181-04, RT181-05, RT181-12, RT181-13 & RT181-14: CCS CO2 offtaker reconciliation, non-USD currency isolation, decimal.ts overrides, negative guards & exporter fallback", async () => {
    // RT181-04: CCS project CO2 offtaker over-commitment caught by H2-07A & volDenom uses annualCo2CapturedMt!
    const wbCcsOff = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "CCS",
          rows: [
            ["Permian Direct Air Capture §45Q ($M)", "FY2028"],
            ["Annual CO2 Captured (ktpa)", 500],
            ["§45Q Credit Rate ($/MT)", 180],
            ["Annual §45Q Tax Credit Proceeds", 90],
          ],
        },
        {
          name: "Offtakers",
          rows: [
            ["Offtaker Name", "Annual Volume (MT)"],
            ["Microsoft DAC", 200000],
            ["Stripe Climate", 100000],
          ],
        },
      ]),
      "ccs_off.xlsx",
    );
    const repCcs = runCleanHydrogenAudit(wbCcsOff);
    // 200,000 / 500,000 = 40.0% PASS (NOT 200,000 / 300,000 = 66.7% FAIL!)
    expect(repCcs.metrics.maxOfftakerSharePct).toBeCloseTo(40.0, 2);
    expect(repCcs.checks.find((c) => c.id === "H2-07B")?.status).toBe("PASS");

    // RT181-05: EUR model uses € symbol, skips USD IRA cap with warning, and accepts "(USD/kg)" / "(USD/MT)"
    const wbEur = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "EU_H2",
          rows: [
            ["European Green Hydrogen Hub (€M)", "FY2028"],
            ["Annual Green Hydrogen Production (MT/yr)", 50000],
            ["Lifecycle Carbon Intensity (kg CO2e/kg H2)", 0.3],
            ["§45V PTC Rate (EUR/kg)", 2.9],
            ["Annual §45V Tax Credit Proceeds", 145],
            ["LCOH (EUR/kg)", 4.6],
            ["Realized H2 Offtake Price (EUR/kg)", 2.8],
          ],
        },
      ]),
      "eu_h2.xlsx",
    );
    const repEur = runCleanHydrogenAudit(wbEur);
    expect(repEur.currency).toBe("EUR");
    expect(repEur.warnings.some((w) => w.includes("Skipped USD statutory IRA §45V"))).toBe(true);
    expect(repEur.checks.find((c) => c.id === "H2-03B")?.detail).toContain("€2.90/kg");
    expect(repEur.checks.find((c) => c.id === "H2-04")?.detail).toContain("€1.10/kg");

    // RT181-12: Expanded detectRowScaleOverride exemptions
    expect(detectRowScaleOverride("Offtake Contract WALT (Years)")).toBe(1n);
    expect(detectRowScaleOverride("Realized H2 Offtake Price ($/kg)")).toBe(1n);
    expect(detectRowScaleOverride("LCOH (CAD/kg)")).toBe(1n);
    expect(detectRowScaleOverride("§45V PTC Rate (CAD/kg)")).toBe(1n);
    expect(detectRowScaleOverride("§45Q Credit Rate (EUR/tonne)")).toBe(1n);
    expect(detectRowScaleOverride("Annual CO2 Captured (ktpa)")).toBe(1n);
    expect(detectRowScaleOverride("Annual H2 Production (kt)")).toBe(1n);
    expect(detectRowScaleOverride("Electrolyzer Capacity (kW)")).toBe(1n);

    // RT181-13: Negative contractedOfftakePct, offtakeWaltYears & offtaker contractTermYrs caught in H2-NEG
    const wbNeg = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "NegH2",
          rows: [
            ["Green Hydrogen §45V Project ($M)", "FY2028"],
            ["Contracted Take-or-Pay Offtake Share (%)", -10],
            ["Offtake Contract WALT (Years)", -5],
          ],
        },
        {
          name: "Offtakers",
          rows: [
            ["Offtaker Name", "Annual Volume (MT)", "Term (Yrs)"],
            ["Buyer A", 10000, -3],
          ],
        },
      ]),
      "neg_h2.xlsx",
    );
    expect(runCleanHydrogenAudit(wbNeg).checks.find((c) => c.id === "H2-NEG")?.status).toBe("FAIL");

    // RT181-14: Empty offtaker export puts CO2 MT in D2, "—" in E2 (not tax credit!) and uses currency code in A15
    const expBytes = exportCleanHydrogenAuditXlsx(repEur);
    const expWb = await parseXlsxBytes(expBytes, "eu_exp.xlsx");
    expect(String(expWb.sheets[0]!.cells.get("A15")?.cachedValue)).toContain("EUR/kg");
    expect(expWb.sheets[1]!.cells.get("E2")?.cachedValue).toBe("—");
  });

  test("RT181-08, RT181-09, RT181-10 & RT181-11: kW+kWh label conversion, kt inline-k scaling, 2-letter KPI break, BESS+note false-positive guard & PDF offtaker/decimal extraction", async () => {
    // RT181-08 & RT181-09: kW with kWh in label + kt with "84.231k" + 2-letter "CI"/"CF" side-by-side KPI break!
    const wbPhys = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Phys",
          rows: [
            ["Green Hydrogen §45V Model ($M)", "FY2028"],
            ["Electrolyzer Capacity (kW) — 52 kWh/kg stack", 1000000, "CF", 50],
            ["Electrolyzer Capacity Factor (%)", 50, "", ""],
            ["Specific Energy Consumption (kWh/kg)", 52, "", ""],
            ["Annual Green Hydrogen Production (MT/yr)", 84231, "CI", 0.32],
          ],
        },
      ]),
      "phys.xlsx",
    );
    const repP = runCleanHydrogenAudit(wbPhys);
    expect(repP.metrics.electrolyzerCapacityMw).toBe(1000);
    expect(repP.metrics.annualH2ProductionMt).toBe(84231);
    expect(repP.checks.find((c) => c.id === "H2-01A")?.status).toBe("PASS");

    // RT181-10: BESS sheet with a stray "future green hydrogen note" in title must return INCOMPLETE!
    const wbBessNote = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "BESS",
          rows: [
            ["Grid-Scale BESS Storage Tolling ($M) — future green hydrogen note", "FY2028"],
            ["Round-Trip Efficiency (%)", 86],
            ["Total Project CapEx", 500],
            ["Project DSCR (x)", 1.55],
          ],
        },
      ]),
      "bess_note.xlsx",
    );
    expect(runCleanHydrogenAudit(wbBessNote).overallStatus).toBe("INCOMPLETE");

    // RT181-11: PDF decimal capacity factor (0.50 -> 50%) & PDF offtaker table extraction!
    const bbox = { page: 1, x: 50, y: 100, w: 80, h: 12, pageWidth: 612, pageHeight: 792 };
    const mkRow = (idx: number, label: string, vals: string[]) => ({
      rowIndex: idx,
      label,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      cells: vals.map((rawText, ci) => ({
        id: `c-${idx}-${ci}`,
        page: 1,
        rowIndex: idx,
        colIndex: ci + 1,
        rowLabel: label,
        colHeader: "FY2028",
        rawText,
        parsed: parseFinancialNumber(rawText, { bannerScale: 1n, allowYearLikeNumber: true })!,
        bbox,
        appliedScale: 1n,
        scaleSource: "none" as const,
        isSubtotal: false,
        isTotal: false,
        underlineKind: "none" as const,
        extractionConfidence: "EXACT" as const,
      })),
    });
    const pdfH2: PdfExtractionResult = {
      fileName: "h2_pdf.pdf",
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
          title: "Green Hydrogen §45V Offering ($M)",
          bannerScale: 1_000_000n,
          bannerText: "($M)",
          headers: ["Metric", "FY2028"],
          rows: [
            mkRow(1, "Electrolyzer Nameplate Capacity (MW)", ["1000"]),
            mkRow(2, "Electrolyzer Capacity Factor (%)", ["0.50"]),
            mkRow(3, "Specific Energy Consumption (kWh/kg)", ["52"]),
            mkRow(4, "Annual Green Hydrogen Production (MT/yr)", ["84231"]),
          ],
        },
        {
          id: "t2",
          page: 1,
          title: "Offtakers Schedule",
          bannerScale: 1n,
          headers: ["Offtaker Name", "Annual Volume (MT)"],
          rows: [mkRow(1, "Single Giant Buyer", ["90000"])],
        },
      ],
      narrativeClaims: [],
      allNumericCells: [],
      warnings: [],
    };
    const repPdf = runCleanHydrogenAudit(pdfH2);
    expect(repPdf.metrics.capacityFactorPct).toBeCloseTo(50.0, 1);
    expect(repPdf.checks.find((c) => c.id === "H2-01A")?.status).toBe("PASS");
    expect(repPdf.offtakers.length).toBe(1);
    expect(repPdf.checks.find((c) => c.id === "H2-07A")?.status).toBe("FAIL");
  });

  test("RT181-06, RT181-07 & RT181-16: COM.MICROSOFT.ROMAN args[1] 1x1 unwrapping + matrixErrors, COM.MICROSOFT.SUMSQ defined-name/CHOOSE ref cells & single-pass nested INT(RAND())", () => {
    const ctx: EvalContext = {
      currentSheet: "Sheet1",
      getCellValue: (_sheet, col, row) => {
        if (col === 2 && row === 1) return { status: "OK", value: 4 };
        if (col === 2 && row === 2) return { status: "OK", value: 2 };
        if (col === 3 && row === 1) return { status: "OK", value: true };
        if (col === 3 && row === 2) return { status: "OK", value: "abc" };
        return { status: "OK", value: null };
      },
      resolveDefinedName: (name) => {
        if (name === "VOL_ONE") return "B1:B1";
        if (name === "BOOL_CELL") return "C1";
        if (name === "TEXT_CELL") return "C2";
        return undefined;
      },
    };

    // RT181-06: COM.MICROSOFT.ROMAN args[1] 1x1 defined-name/IF/CHOOSE/INDIRECT/HSTACK/TAKE/LET + matrixErrors!
    expect(evaluateFormula("=COM.MICROSOFT.ROMAN(1987, VOL_ONE)", ctx).value).toBe("MLMXXXVII");
    expect(evaluateFormula("=COM.MICROSOFT.ROMAN(1987, IF(TRUE, VOL_ONE, 0))", ctx).value).toBe("MLMXXXVII");
    expect(evaluateFormula("=COM.MICROSOFT.ROMAN(1987, CHOOSE(1, B1:B1, 0))", ctx).value).toBe("MLMXXXVII");
    expect(evaluateFormula('=COM.MICROSOFT.ROMAN(1987, INDIRECT("B1:B1"))', ctx).value).toBe("MLMXXXVII");
    expect(evaluateFormula("=COM.MICROSOFT.ROMAN(1987, HSTACK(4))", ctx).value).toBe("MLMXXXVII");
    expect(evaluateFormula("=COM.MICROSOFT.ROMAN(1987, TAKE(B1:B2, 1, 1))", ctx).value).toBe("MLMXXXVII");
    expect(evaluateFormula("=COM.MICROSOFT.ROMAN(1987, LET(x, B1:B1, x))", ctx).value).toBe("MLMXXXVII");
    expect(evaluateFormula("=COM.MICROSOFT.ROMAN(1987, HSTACK(1/0))", ctx).errorCode).toBe("#DIV/0!");

    // RT181-07: COM.MICROSOFT.SUMSQ ignores boolean/text cells referenced via defined name or CHOOSE!
    expect(evaluateFormula("=COM.MICROSOFT.SUMSQ(BOOL_CELL)", ctx).value).toBe(0);
    expect(evaluateFormula("=COM.MICROSOFT.SUMSQ(TEXT_CELL)", ctx).value).toBe(0);
    expect(evaluateFormula("=COM.MICROSOFT.SUMSQ(CHOOSE(1, C1, 2))", ctx).value).toBe(0);

    // RT181-16: Single-pass evaluation of volatile RAND() inside nested non-COM INT(RAND()*5)
    let randCalls = 0;
    const origRand = Math.random;
    Math.random = () => {
      randCalls++;
      return 0.6;
    };
    try {
      const r1 = evaluateFormula("=COM.MICROSOFT.ABS(INT(RAND()*5))", ctx);
      expect(r1.status).toBe("OK");
      expect(r1.value).toBe(3);
      expect(randCalls).toBe(1);
    } finally {
      Math.random = origRand;
    }
  });
});
