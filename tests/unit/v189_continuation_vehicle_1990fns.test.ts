/**
 * v18.9.0 Institutional Venture-Secondaries, GP-Led Continuation-Vehicle (CV) & NAV-Loan Waterfall Engine (#64)
 * + 1,990 Canonical Formula Functions (COM.MICROSOFT.{IMPOWER,IMPRODUCT,IMREAL,IMSIN,IMSQRT,IMSUB,IMSUM,FACTDOUBLE,GCD,LCM}).
 */

import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  detectRowScaleOverride,
  parseFinancialNumber,
  renderContinuationVehicleMarkdown,
  runContinuationVehicleAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportContinuationVehicleAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("v18.9.0 — Venture-Secondaries, GP-Led Continuation-Vehicle (CV) & NAV-Loan Engine (#64) & 1,990 Canonical Functions", () => {
  test("1. Clean institutional GP-led multi-asset continuation vehicle passes all proofs & exports live-formula 2-tab .xlsx", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const bytes = buildCleanXlsxBytes([
      {
        name: "Continuation_CV",
        rows: [
          ["Summit Ventures GP-Led Continuation Vehicle IV ($ in millions)", "FY2026"],
          ["Reference NAV", 1000],
          ["CV Purchase Price", 900],
          ["Purchase Discount to NAV (%)", { formula: "=(B2-B3)/B2", value: 0.10, styleIdx: 4 }],
          ["New Secondary LP Capital", 540],
          ["Rolling LP Equity", 180],
          ["GP Rollover Capital", 45],
          ["NAV-Loan Debt", 135],
          ["Total CV Capitalization", { formula: "=SUM(B5:B8)", value: 900 }],
          ["Crystallized Carry", 50],
          ["GP Rollover (%)", { formula: "=B7/B10", value: 0.90, styleIdx: 4 }],
          ["LP Liquidity Election (%)", { value: 0.72, styleIdx: 4 }],
          ["LP Status-Quo Rollover (%)", { value: 0.28, styleIdx: 4 }],
          ["NAV-Loan LTV (%)", { formula: "=B8/B3", value: 0.15, styleIdx: 4 }],
          ["NAV-Loan Annual Interest", 12],
          ["CV Cash Flow Available", 36],
          ["NAV-Loan Coverage (x)", { formula: "=B16/B15", value: 3.0 }],
          ["Preferred Return Hurdle (%)", { value: 0.08, styleIdx: 4 }],
          ["CV Carry Rate (%)", { value: 0.20, styleIdx: 4 }],
        ],
      },
      {
        name: "Portfolio_Assets",
        rows: [
          ["Portfolio Company", "Sector", "Vintage", "Reference NAV ($M)", "CV Transfer Value ($M)", "Discount (%)"],
          ["Atlas AI Systems", "Enterprise AI", "2020", 330, 300, { value: 0.0909, styleIdx: 4 }],
          ["Vanguard BioLabs", "Biotech", "2019", 340, 305, { value: 0.1029, styleIdx: 4 }],
          ["Nimbus FinCloud", "Fintech", "2021", 330, 295, { value: 0.1061, styleIdx: 4 }],
          ["Total CV Portfolio Assets", "—", "—", { formula: "=SUM(D2:D4)", value: 1000 }, { formula: "=SUM(E2:E4)", value: 900 }, "—"],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "summit_gp_led_cv.xlsx");
    const rep = runContinuationVehicleAudit(wb);

    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.metrics.cvScore).toBe(100);
    expect(rep.metrics.cvGrade).toBe("A+");
    expect(rep.metrics.referenceNav).toBe(1_000_000_000);
    expect(rep.metrics.cvPurchasePrice).toBe(900_000_000);
    expect(rep.metrics.purchaseDiscountPct).toBeCloseTo(10.0, 4);
    expect(rep.metrics.gpRolloverPct).toBeCloseTo(90.0, 4);
    expect(rep.metrics.navLoanLtvPct).toBeCloseTo(15.0, 4);
    expect(rep.metrics.navLoanCoverageX).toBeCloseTo(3.0, 4);
    expect(rep.metrics.assetCount).toBe(3);

    const ids = new Set(rep.checks.map((c) => c.id));
    for (const id of ["CV-01A", "CV-01", "CV-02A", "CV-03A", "CV-03", "CV-04A", "CV-05A", "CV-05", "CV-05C", "CV-05B", "CV-06A", "CV-06B", "CV-07A", "CV-07B"]) {
      expect(ids.has(id)).toBe(true);
    }

    const md = renderContinuationVehicleMarkdown(rep, { clientName: "Summit Ventures CV IV", engagementPeriod: "FY2026" });
    expect(md).toContain("Continuation-Vehicle");
    expect(md).toContain("Summit Ventures CV IV");

    const outBytes = exportContinuationVehicleAuditXlsx(rep, { clientName: "Summit Ventures CV IV" });
    const parsedOut = await parseXlsxBytes(outBytes, "cv_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_ContVeh_Audit", "_Crossfoot_ContVeh_Assets"]);
    const auditSh = parsedOut.sheets[0]!;
    expect(auditSh.cells.get("B10")?.evaluatedValue).toBe(rep.checks.length);
    expect(auditSh.cells.get("B11")?.evaluatedValue).toBe(rep.passCount);
    expect(auditSh.cells.get("B14")?.evaluatedValue).toBe("PASS");
    const assetSh = parsedOut.sheets[1]!;
    expect(assetSh.cells.get("D5")?.evaluatedValue).toBe(1_000_000_000);
    expect(assetSh.cells.get("E5")?.evaluatedValue).toBe(900_000_000);
  });

  test("2. Conflicted GP-led CV catches deep discount, sources break, low GP rollover, LP election break, high NAV LTV, weak coverage, excessive carry, single-asset 100% concentration & formula error", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Conflicted_CV",
          rows: [
            ["Conflicted GP-Led Continuation Vehicle ($M)", "FY2026"],
            ["Reference NAV", 1000],
            ["CV Purchase Price", 600], // 40% discount > 35% FAIL
            ["Purchase Discount to NAV (%)", { value: 0.40, styleIdx: 4 }],
            ["New Secondary LP Capital", 200],
            ["Rolling LP Equity", 100],
            ["GP Rollover Capital", 10], // 20% of 50M carry < 50% FAIL
            ["NAV-Loan Debt", 270], // 45% LTV > 40% FAIL
            ["Total CV Capitalization", 650], // break vs 580
            ["Crystallized Carry", 50],
            ["GP Rollover (%)", { value: 0.20, styleIdx: 4 }],
            ["LP Liquidity Election (%)", { value: 0.80, styleIdx: 4 }],
            ["LP Status-Quo Rollover (%)", { value: 0.30, styleIdx: 4 }], // sums to 110% FAIL
            ["NAV-Loan LTV (%)", { value: 0.45, styleIdx: 4 }],
            ["NAV-Loan Annual Interest", 25],
            ["CV Cash Flow Available", 25], // 1.0x < 1.25x FAIL
            ["Preferred Return Hurdle (%)", { value: 0.05, styleIdx: 4 }], // < 6% FAIL
            ["CV Carry Rate (%)", { value: 0.28, styleIdx: 4 }], // > 25% FAIL
            ["Bad Formula", { formula: "=1/0" }],
          ],
        },
        {
          name: "Assets",
          rows: [
            ["Portfolio Company", "CV Transfer Value ($M)"],
            ["SingleAssetCorp", 500], // 100% concentration + schedule break vs 600
          ],
        },
      ]),
      "conflicted_cv.xlsx",
    );
    const rep = runContinuationVehicleAudit(wb);
    expect(rep.overallStatus).toBe("FAIL");
    const byId = new Map(rep.checks.map((c) => [c.id, c]));
    for (const id of ["CV-ERR", "CV-01", "CV-02A", "CV-03", "CV-04A", "CV-05", "CV-05B", "CV-06A", "CV-06B", "CV-07A", "CV-07B"]) {
      expect(byId.get(id)?.status).toBe("FAIL");
    }
    expect(rep.metrics.cvScore).toBeLessThanOrEqual(40);
  });

  test("3. PDF Continuation-Vehicle extraction, detectRowScaleOverride exemptions & non-CV INCOMPLETE guard", () => {
    const mkRow = (rowIndex: number, label: string, rawText: string, bannerScale: bigint = 1_000_000n) => {
      const ov = detectRowScaleOverride(label);
      const scale = ov === 1n ? 1n : bannerScale;
      const parsed = parseFinancialNumber(rawText, { locale: "US" })!;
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
            colHeader: "FY2026",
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
      fileName: "gp_led_cv_memo.pdf",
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
          title: "GP-Led Continuation Vehicle Fairness Opinion Summary ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Metric", "FY2026"],
          rows: [
            mkRow(0, "Reference NAV", "800"),
            mkRow(1, "CV Purchase Price", "720"),
            mkRow(2, "New Secondary LP Capital", "500"),
            mkRow(3, "Rolling LP Equity", "100"),
            mkRow(4, "GP Rollover Capital", "40"),
            mkRow(5, "NAV-Loan Debt", "80"),
            mkRow(6, "Total CV Capitalization", "720"),
            mkRow(7, "Crystallized Carry", "45"),
            mkRow(8, "Preferred Return Hurdle (%)", "8.0%"),
            mkRow(9, "CV Carry Rate (%)", "20.0%"),
          ],
        },
      ],
      narrativeClaims: [],
    };
    const rep = runContinuationVehicleAudit(pdf);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.purchaseDiscountPct).toBeCloseTo(10.0, 2);
    expect(rep.metrics.gpRolloverPct).toBeCloseTo((40 / 45) * 100, 2);
    expect(detectRowScaleOverride("GP Rollover (%)")).toBe(1n);
    expect(detectRowScaleOverride("NAV-Loan LTV (%)")).toBe(1n);
    expect(detectRowScaleOverride("Preferred Return Hurdle (%)")).toBe(1n);
    expect(detectRowScaleOverride("Reference NAV ($M)")).toBeUndefined();

    const other: PdfExtractionResult = {
      fileName: "coffee_shop.pdf",
      sha256Hex: "1".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      allNumericCells: [],
      warnings: [],
      tables: [{ id: "t0", page: 1, title: "Coffee Menu", bannerScale: 1n, headers: ["Drink", "Price"], rows: [mkRow(0, "Espresso", "4.50", 1n)] }],
      narrativeClaims: [],
    };
    expect(runContinuationVehicleAudit(other).overallStatus).toBe("INCOMPLETE");
  });

  test("4. CLI 'crossfoot contveh' writes live-formula .xlsx + memo, honors --json & --fail-on-red, rejects bad flags", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v189-cli-"));
    try {
      const inPath = join(dir, "cv_model.xlsx");
      const outXlsx = join(dir, "cv_audit.xlsx");
      const outMemo = join(dir, "cv_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "CV_Model",
            rows: [
              ["GP-Led Continuation Vehicle II ($M)", "FY2026"],
              ["Reference NAV", 500],
              ["CV Purchase Price", 450],
              ["New Secondary LP Capital", 300],
              ["Rolling LP Equity", 75],
              ["GP Rollover Capital", 25],
              ["NAV-Loan Debt", 50],
              ["Total CV Capitalization", 450],
              ["Crystallized Carry", 25],
              ["LP Liquidity Election (%)", { value: 0.70, styleIdx: 4 }],
              ["LP Status-Quo Rollover (%)", { value: 0.30, styleIdx: 4 }],
              ["Preferred Return Hurdle (%)", { value: 0.08, styleIdx: 4 }],
              ["CV Carry Rate (%)", { value: 0.15, styleIdx: 4 }],
            ],
          },
        ]),
      );

      const rc = await runCli([
        "contveh",
        inPath,
        "--min-gp-rollover-pct",
        "75",
        "--max-nav-ltv-pct",
        "25",
        "--max-cv-discount-pct",
        "20",
        "--max-cv-carry-pct",
        "20",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--json",
        "--fail-on-red",
      ]);
      expect(rc).toBe(0);
      expect(readFileSync(outMemo, "utf-8")).toContain("Continuation-Vehicle");
      const parsedOut = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "cv_audit.xlsx");
      expect(parsedOut.sheets[0]?.cells.get("B14")?.evaluatedValue).toBe("PASS");

      expect(await runCli(["contveh", inPath, "--bad-flag", "1"])).toBe(1);
      expect(await runCli(["contveh", inPath, "--max-nav-ltv-pct", "99"])).toBe(1);
      expect(await runCli(["contveh", inPath, "--out-xlsx", inPath])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. All 10 new v18.9.0 OASIS OpenFormula COM.MICROSOFT.* Complex & Math handlers + ARRAYFORMULA broadcast & error guards", () => {
    let volCalls = 0;
    const ctx: EvalContext = {
      currentSheet: "Sheet1",
      getCellValue: (_s, col, row) => {
        if (col === 1 && row === 1) return { status: "OK", value: "3+4i" };
        if (col === 1 && row === 2) return { status: "OK", value: "8+6i" };
        if (col === 2 && row === 1) return { status: "OK", value: 5 };
        if (col === 2 && row === 2) return { status: "OK", value: 7 };
        return { status: "OK", value: "0" };
      },
      resolveDefinedName: (name) => {
        if (name.toUpperCase() === "VOLZ") {
          volCalls++;
          return '"3+4i"';
        }
        return undefined;
      },
    };

    expect(evaluateFormula('=IMREAL(COM.MICROSOFT.IMPOWER("2+i",3))', ctx)).toMatchObject({ status: "OK", value: 2 });
    expect(evaluateFormula('=COM.MICROSOFT.IMPRODUCT("2+3i","4-i")', ctx)).toMatchObject({ status: "OK", value: "11+10i" });
    expect(evaluateFormula('=COM.MICROSOFT.IMREAL("13-7i")', ctx)).toMatchObject({ status: "OK", value: 13 });
    expect(Number(evaluateFormula('=IMREAL(COM.MICROSOFT.IMSIN("0.4+0.6i"))', ctx).value)).toBeCloseTo(Math.sin(0.4) * Math.cosh(0.6), 12);
    expect(evaluateFormula('=COM.MICROSOFT.IMSQRT("3+4i")', ctx)).toMatchObject({ status: "OK", value: "2+i" });
    expect(evaluateFormula('=COM.MICROSOFT.IMSUB("11+9i","4+3i")', ctx)).toMatchObject({ status: "OK", value: "7+6i" });
    expect(evaluateFormula('=COM.MICROSOFT.IMSUM("7+2i","5-6i","1+8i")', ctx)).toMatchObject({ status: "OK", value: "13+4i" });
    expect(evaluateFormula("=COM.MICROSOFT.FACTDOUBLE(9)", ctx)).toMatchObject({ status: "OK", value: 945 });
    expect(evaluateFormula("=COM.MICROSOFT.GCD(84,126,210)", ctx)).toMatchObject({ status: "OK", value: 42 });
    expect(evaluateFormula("=COM.MICROSOFT.LCM(14,21,35)", ctx)).toMatchObject({ status: "OK", value: 210 });

    // Single-pass volatile defined name memoization
    expect(evaluateFormula("=COM.MICROSOFT.IMSUB(VOLZ,volz)", ctx)).toMatchObject({ status: "OK", value: "0" });
    expect(volCalls).toBe(1);

    // ARRAYFORMULA broadcast & 3D ref #VALUE!
    expect(evaluateFormula("=SUM(ARRAYFORMULA(COM.MICROSOFT.IMREAL(A1:A2)))", ctx)).toMatchObject({ status: "OK", value: 11 });
    expect(evaluateFormula("=SUM(ARRAYFORMULA(COM.MICROSOFT.FACTDOUBLE(B1:B2)))", ctx)).toMatchObject({ status: "OK", value: 120 }); // 15 + 105
    expect(evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.IMREAL(Sheet1:Sheet2!A1:A2))", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.FACTDOUBLE(-2)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=COM.MICROSOFT.GCD(-4,8)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=COM.MICROSOFT.LCM(TRUE,4)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });
});
