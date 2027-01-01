/**
 * v18.8.0 Institutional Data-Center Power-PPA, Nuclear-Colocation & Hyperscale Lease-ABS Engine (#63)
 * + 1,980 Canonical Formula Functions (COM.MICROSOFT.{IMABS,IMAGINARY,IMARGUMENT,IMCONJUGATE,IMCOS,IMDIV,IMEXP,IMLN,IMLOG10,IMLOG2} + ARRAYFORMULA broadcast).
 */

import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  detectRowScaleOverride,
  parseFinancialNumber,
  renderPowerPpaAbsMarkdown,
  runPowerPpaAbsAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportPowerPpaAbsAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("v18.8.0 — Data-Center Power-PPA, Nuclear-Colocation & Hyperscale Lease-ABS Engine (#63) & 1,980 Canonical Functions", () => {
  test("1. Clean institutional nuclear-colocation hyperscale ABS model passes all checks & exports live-formula 2-tab .xlsx", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const bytes = buildCleanXlsxBytes([
      {
        name: "PowerPPA_ABS",
        rows: [
          ["Susquehanna Nuclear-Colocation AI Campus ABS ($ in millions)", "FY2026"],
          ["Contracted IT Capacity (MW)", 480],
          ["Power Usage Effectiveness (PUE)", 1.18],
          ["Power Density (kW/rack)", 120],
          ["Colocation & Lease Revenue", 500],
          ["Power Pass-Through Revenue", 220],
          ["Total Campus Revenue", { formula: "=B5+B6", value: 720 }],
          ["Power Supply Cost", 210],
          ["Campus OpEx", 90],
          ["Campus NOI", { formula: "=B7-B8-B9", value: 420 }],
          ["Campus NOI Margin (%)", { formula: "=B10/B7", value: 420 / 720, styleIdx: 4 }],
          ["PPA Strike Price ($/MWh)", 58.0],
          ["Wholesale Power LMP ($/MWh)", 76.0],
          ["PPA Hedge Spread ($/MWh)", { formula: "=B13-B12", value: 18.0 }],
          ["Take-or-Pay Floor (%)", { value: 0.92, styleIdx: 4 }],
          ["Annual ABS Debt Service", 210],
          ["ABS DSCR (x)", { formula: "=B10/B16", value: 2.0 }],
          ["Total ABS Debt", 2800],
          ["Appraised Campus Valuation", 5000],
          ["ABS LTV (%)", { formula: "=B18/B19", value: 0.56, styleIdx: 4 }],
          ["Weighted-Average Remaining Lease Term (Years)", 14.5],
          ["Investment-Grade Hyperscaler Share (%)", { value: 0.95, styleIdx: 4 }],
        ],
      },
      {
        name: "Hyperscale_Leases",
        rows: [
          ["Hyperscale Tenant", "Credit Rating", "Power Source", "Contracted MW", "Remaining Term (Yrs)", "Annual Rent ($M)"],
          ["CloudAlpha AI", "AA+", "Behind-the-Meter Nuclear", 180, 15.0, 190],
          ["TitanCompute", "AAA", "Nuclear PPA", 160, 14.0, 165],
          ["HyperScale Cloud", "AA-", "Nuclear + Solar PPA", 140, 14.5, 145],
          ["Total Hyperscale Leases", "—", "—", { formula: "=SUM(D2:D4)", value: 480 }, "—", { formula: "=SUM(F2:F4)", value: 500 }],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "susquehanna_powerppa_abs.xlsx");
    const rep = runPowerPpaAbsAudit(wb);

    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.metrics.pppaScore).toBe(100);
    expect(rep.metrics.pppaGrade).toBe("A+");
    expect(rep.metrics.contractedMw).toBe(480);
    expect(rep.metrics.pueRatio).toBeCloseTo(1.18, 4);
    expect(rep.metrics.totalCampusRev).toBe(720_000_000);
    expect(rep.metrics.campusNoi).toBe(420_000_000);
    expect(rep.metrics.ppaHedgeSpreadMwh).toBeCloseTo(18.0, 4);
    expect(rep.metrics.absDscrX).toBeCloseTo(2.0, 4);
    expect(rep.metrics.absLtvPct).toBeCloseTo(56.0, 4);
    expect(rep.metrics.leaseCount).toBe(3);

    const ids = new Set(rep.checks.map((c) => c.id));
    for (const id of ["PPPA-01A", "PPPA-02A", "PPPA-02B", "PPPA-03", "PPPA-03A", "PPPA-03B", "PPPA-04", "PPPA-05A", "PPPA-05", "PPPA-06A", "PPPA-06", "PPPA-07", "PPPA-07B", "PPPA-08A", "PPPA-08B"]) {
      expect(ids.has(id)).toBe(true);
    }

    const md = renderPowerPpaAbsMarkdown(rep, { clientName: "Susquehanna AI Campus", engagementPeriod: "FY2026" });
    expect(md).toContain("Data-Center Power-PPA, Nuclear-Colocation");
    expect(md).toContain("Susquehanna AI Campus");

    const outBytes = exportPowerPpaAbsAuditXlsx(rep, { clientName: "Susquehanna AI Campus" });
    const parsedOut = await parseXlsxBytes(outBytes, "powerppa_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_PowerPPA_Audit", "_Crossfoot_PowerPPA_Leases"]);
    const auditSh = parsedOut.sheets[0]!;
    expect(auditSh.cells.get("B10")?.evaluatedValue).toBe(rep.checks.length);
    expect(auditSh.cells.get("B11")?.evaluatedValue).toBe(rep.passCount);
    expect(auditSh.cells.get("B14")?.evaluatedValue).toBe("PASS");
    const leaseSh = parsedOut.sheets[1]!;
    expect(leaseSh.cells.get("D5")?.evaluatedValue).toBe(480);
    expect(leaseSh.cells.get("F5")?.evaluatedValue).toBe(500_000_000);
  });

  test("2. Distressed data-center ABS catches rev/NOI breaks, high PUE, underwater PPA, merchant take-or-pay, cash-trap DSCR, LTV breach, short term, sub-IG & single-tenant 100% concentration", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Distressed_DC",
          rows: [
            ["Legacy Colocation Power-PPA ABS ($M)", "FY2026"],
            ["Contracted IT Capacity (MW)", 100],
            ["Power Usage Effectiveness (PUE)", 1.78], // > 1.65x FAIL
            ["Colocation & Lease Revenue", 120],
            ["Power Pass-Through Revenue", 60],
            ["Total Campus Revenue", 200], // break vs 180
            ["Power Supply Cost", 90],
            ["Campus OpEx", 40],
            ["Campus NOI", 95], // break vs 70
            ["PPA Strike Price ($/MWh)", 95.0],
            ["Wholesale Power LMP ($/MWh)", 70.0], // -25/MWh underwater FAIL
            ["Take-or-Pay Floor (%)", { value: 0.55, styleIdx: 4 }], // < 65% FAIL
            ["Annual ABS Debt Service", 90],
            ["ABS DSCR (x)", 1.05], // < 1.15x FAIL
            ["Total ABS Debt", 850],
            ["Appraised Campus Valuation", 1000],
            ["ABS LTV (%)", { value: 0.85, styleIdx: 4 }], // > 80% FAIL
            ["Weighted-Average Remaining Lease Term (Years)", 3.5], // < 5 yrs FAIL
            ["Investment-Grade Hyperscaler Share (%)", { value: 0.40, styleIdx: 4 }], // < 50% FAIL
            ["Bad Formula", { formula: "=1/0" }],
          ],
        },
        {
          name: "Leases",
          rows: [
            ["Hyperscale Tenant", "Credit Rating", "Contracted MW", "Annual Rent ($M)"],
            ["SingleTenantAI", "B+", 100, 100], // 100% single-tenant + schedule break vs 120
          ],
        },
      ]),
      "distressed_dc.xlsx",
    );
    const rep = runPowerPpaAbsAudit(wb);
    expect(rep.overallStatus).toBe("FAIL");
    const byId = new Map(rep.checks.map((c) => [c.id, c]));
    for (const id of ["PPPA-ERR", "PPPA-01A", "PPPA-02A", "PPPA-03", "PPPA-03B", "PPPA-04", "PPPA-05", "PPPA-06", "PPPA-07", "PPPA-07B", "PPPA-08A", "PPPA-08B"]) {
      expect(byId.get(id)?.status).toBe("FAIL");
    }
    expect(rep.metrics.pppaScore).toBeLessThanOrEqual(40);
  });

  test("3. PDF Power-PPA extraction, detectRowScaleOverride exemptions & non-PowerPPA INCOMPLETE guard", () => {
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
      fileName: "nuclear_colocation_abs.pdf",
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
          title: "Nuclear-Colocation Hyperscale Lease-ABS Offering ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Metric", "FY2026"],
          rows: [
            mkRow(0, "Contracted IT Capacity (MW)", "300"),
            mkRow(1, "Power Usage Effectiveness (PUE)", "1.22"),
            mkRow(2, "Colocation & Lease Revenue", "320"),
            mkRow(3, "Power Pass-Through Revenue", "130"),
            mkRow(4, "Total Campus Revenue", "450"),
            mkRow(5, "Power Supply Cost", "125"),
            mkRow(6, "Campus OpEx", "65"),
            mkRow(7, "Campus NOI", "260"),
            mkRow(8, "PPA Strike Price ($/MWh)", "60"),
            mkRow(9, "Wholesale Power LMP ($/MWh)", "75"),
            mkRow(10, "Annual ABS Debt Service", "130"),
            mkRow(11, "Total ABS Debt", "1500"),
            mkRow(12, "Appraised Campus Valuation", "3000"),
            mkRow(13, "WA Lease Term (Years)", "12.0"),
          ],
        },
      ],
      narrativeClaims: [],
    };
    const rep = runPowerPpaAbsAudit(pdf);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.absDscrX).toBeCloseTo(2.0, 4);
    expect(rep.metrics.absLtvPct).toBeCloseTo(50.0, 4);
    expect(detectRowScaleOverride("Power Usage Effectiveness (PUE)")).toBe(1n);
    expect(detectRowScaleOverride("PPA Strike Price ($/MWh)")).toBe(1n);
    expect(detectRowScaleOverride("Contracted IT Capacity (MW)")).toBe(1n);
    expect(detectRowScaleOverride("Colocation & Lease Revenue ($M)")).toBeUndefined();

    // Non-PowerPPA PDF -> INCOMPLETE
    const other: PdfExtractionResult = {
      fileName: "bakery.pdf",
      sha256Hex: "1".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      allNumericCells: [],
      warnings: [],
      tables: [{ id: "t0", page: 1, title: "Bakery Sales", bannerScale: 1n, headers: ["Item", "Qty"], rows: [mkRow(0, "Loaves", "40", 1n)] }],
      narrativeClaims: [],
    };
    expect(runPowerPpaAbsAudit(other).overallStatus).toBe("INCOMPLETE");
  });

  test("4. CLI 'crossfoot powerppa' writes live-formula .xlsx + memo, honors --json & --fail-on-red, rejects bad flags", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v188-cli-"));
    try {
      const inPath = join(dir, "powerppa_model.xlsx");
      const outXlsx = join(dir, "powerppa_audit.xlsx");
      const outMemo = join(dir, "powerppa_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "PowerPPA",
            rows: [
              ["Nuclear-Colocation Power-PPA ABS ($M)", "FY2026"],
              ["Contracted IT Capacity (MW)", 400],
              ["Power Usage Effectiveness (PUE)", 1.20],
              ["Colocation & Lease Revenue", 400],
              ["Power Pass-Through Revenue", 160],
              ["Total Campus Revenue", 560],
              ["Power Supply Cost", 155],
              ["Campus OpEx", 85],
              ["Campus NOI", 320],
              ["PPA Strike Price ($/MWh)", 55],
              ["Wholesale Power LMP ($/MWh)", 72],
              ["Take-or-Pay Floor (%)", { value: 0.90, styleIdx: 4 }],
              ["Annual ABS Debt Service", 160],
              ["Total ABS Debt", 2000],
              ["Appraised Campus Valuation", 4000],
              ["WA Lease Term (Years)", 15.0],
              ["Investment-Grade Hyperscaler Share (%)", { value: 0.90, styleIdx: 4 }],
            ],
          },
        ]),
      );

      const rc = await runCli([
        "powerppa",
        inPath,
        "--max-pue-x",
        "1.35",
        "--min-power-dscr-x",
        "1.4",
        "--max-power-ltv-pct",
        "65",
        "--min-ppa-term-yrs",
        "10",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--json",
        "--fail-on-red",
      ]);
      expect(rc).toBe(0);
      expect(readFileSync(outMemo, "utf-8")).toContain("Data-Center Power-PPA");
      const parsedOut = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "powerppa_audit.xlsx");
      expect(parsedOut.sheets[0]?.cells.get("B14")?.evaluatedValue).toBe("PASS");

      expect(await runCli(["powerppa", inPath, "--bad-flag", "1"])).toBe(1);
      expect(await runCli(["powerppa", inPath, "--max-pue-x", "3.5"])).toBe(1);
      expect(await runCli(["powerppa", inPath, "--out-xlsx", inPath])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. All 10 new v18.8.0 OASIS OpenFormula COM.MICROSOFT.* Complex Engineering handlers + ARRAYFORMULA broadcast & 3D ref error handling", () => {
    const ctx: EvalContext = {
      currentSheet: "Sheet1",
      getCellValue: (_s, col, row) => {
        if (col === 1 && row === 1) return { status: "OK", value: "3+4i" };
        if (col === 1 && row === 2) return { status: "OK", value: "5+12i" };
        if (col === 2 && row === 1) return { status: "OK", value: "8+i" };
        if (col === 2 && row === 2) return { status: "OK", value: "10+5i" };
        return { status: "OK", value: "0" };
      },
      resolveDefinedName: () => undefined,
    };

    expect(evaluateFormula('=COM.MICROSOFT.IMABS("5+12i")', ctx)).toMatchObject({ status: "OK", value: 13 });
    expect(evaluateFormula('=COM.MICROSOFT.IMAGINARY("9-4i")', ctx)).toMatchObject({ status: "OK", value: -4 });
    expect(Number(evaluateFormula('=COM.MICROSOFT.IMARGUMENT("3+4i")', ctx).value)).toBeCloseTo(Math.atan2(4, 3), 12);
    expect(evaluateFormula('=COM.MICROSOFT.IMCONJUGATE("7+2i")', ctx)).toMatchObject({ status: "OK", value: "7-2i" });
    expect(Number(evaluateFormula('=IMREAL(COM.MICROSOFT.IMCOS("0.4+0.6i"))', ctx).value)).toBeCloseTo(Math.cos(0.4) * Math.cosh(0.6), 12);
    expect(evaluateFormula('=COM.MICROSOFT.IMDIV("8+i","2-i")', ctx)).toMatchObject({ status: "OK", value: "3+2i" });
    expect(Number(evaluateFormula('=IMREAL(COM.MICROSOFT.IMEXP("0.4+0.3i"))', ctx).value)).toBeCloseTo(Math.exp(0.4) * Math.cos(0.3), 12);
    expect(Number(evaluateFormula('=IMREAL(COM.MICROSOFT.IMLN("6+8i"))', ctx).value)).toBeCloseTo(Math.log(10), 12);
    expect(evaluateFormula('=COM.MICROSOFT.IMLOG10("10000")', ctx)).toMatchObject({ status: "OK", value: "4" });
    expect(evaluateFormula('=COM.MICROSOFT.IMLOG2("64")', ctx)).toMatchObject({ status: "OK", value: "6" });

    // ARRAYFORMULA broadcast
    expect(evaluateFormula("=SUM(ARRAYFORMULA(COM.MICROSOFT.IMABS(A1:A2)))", ctx)).toMatchObject({ status: "OK", value: 18 }); // 5 + 13
    expect(evaluateFormula("=SUM(ARRAYFORMULA(COM.MICROSOFT.IMAGINARY(A1:A2)))", ctx)).toMatchObject({ status: "OK", value: 16 }); // 4 + 12
    const rDiv = evaluateFormula('=ARRAYFORMULA(COM.MICROSOFT.IMDIV(B1:B2,"2-i"))', ctx);
    expect(rDiv.status).toBe("OK");
    expect(rDiv.matrix?.[0]?.[0]).toBe("3+2i");

    // 3D ref & domain error guards
    expect(evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.IMABS(Sheet1:Sheet2!A1:A2))", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=COM.MICROSOFT.IMDIV("5+i","0")', ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula('=COM.MICROSOFT.IMLN("0")', ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula('=COM.MICROSOFT.IMARGUMENT("0")', ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
  });
});
