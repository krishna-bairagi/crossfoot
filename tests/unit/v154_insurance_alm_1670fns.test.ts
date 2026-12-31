import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  CROSSFOOT_VERSION,
  parseFinancialNumber,
  renderInsuranceAlmMarkdown,
  runInsuranceAlmAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportInsuranceAlmAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v15.4.0 — 32nd Enterprise Super-Engine (Insurance ALM, Key Rate Duration [KRD] Gap, Redington Convexity Immunization & NAIC RBC / Solvency II Stress) + 1,670 Canonical Functions", () => {
  test("1. Clean Institutional Life Insurer ALM & KRD Workbook passes 100/100 (A+) & exports live 2-tab .xlsx", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    // Meridian Life & Annuity Co. ($ in millions):
    // Invested Assets = 11,500; Policyholder Liabilities = 10,000; Statutory Surplus = 1,500 (A/L = 115.00%, S/L = 15.00%)
    // Asset Duration = 8.40y, Liability Duration = 9.20y -> L/A = 10000/11500 = 0.869565 -> Weighted Dur Gap = 8.40 - 0.869565*9.20 = +0.40y!
    // Asset DV01 = 11,500 * 8.40 / 10,000 = 9.66M; Liability DV01 = 10,000 * 9.20 / 10,000 = 9.20M; Net Surplus DV01 = +0.46M
    // Asset Convexity = 105.0, Liability Convexity = 98.0 -> Weighted Conv Gap = 105.0 - 0.869565*98.0 = +19.78 (Redington positive!)
    // +100 bps ΔSurplus = (-8.40*11500 + 9.20*10000)*0.01 + 0.5*(105*11500 - 98*10000)*0.0001 = -46.0 + 11.375 = -34.625M
    // -100 bps ΔSurplus = +46.0 + 11.375 = +57.375M
    // Portfolio Yield = 5.45%, Credited Rate = 3.85% -> Spread = 160.0 bps
    // NAIC TAC = 1,650, ACL RBC = 400 -> RBC Ratio = 412.50%; Solvency II Own Funds = 1,800, SCR = 900 -> 200.00%
    // CFT Liquid Assets = 2,200, 12M Net Cash Outflows = 1,400 -> 157.14%
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "Insurance_ALM_Summary",
        rows: [
          ["Meridian Life & Annuity Co. — Institutional ALM, Duration Immunization & Solvency Report ($ in millions)", "", ""],
          ["Metric", "FY2026", "Notes"],
          ["Invested Assets", 11500, "General Account Fixed Income"],
          ["Policyholder Liabilities", 10000, "Statutory Actuarial Reserves"],
          ["Statutory Surplus", { formula: "=B3-B4", value: 1500 }, "Assets - Liabilities"],
          ["Asset-to-Liability Ratio (%)", { formula: "=B3/B4*100", value: 115.0 }, "Solvency Coverage"],
          ["Surplus-to-Liabilities Ratio (%)", { formula: "=B5/B4*100", value: 15.0 }, "Capital Cushion"],
          ["Asset Modified Duration", 8.4, "General Account ModDur"],
          ["Liability Modified Duration", 9.2, "Reserve ModDur"],
          ["Modified Duration Gap", { formula: "=B8-(B4/B3)*B9", value: 0.4 }, "Surplus-Weighted Gap"],
          ["Asset DV01", { formula: "=B3*B8/10000", value: 9.66 }, "$M per bp"],
          ["Liability DV01", { formula: "=B4*B9/10000", value: 9.2 }, "$M per bp"],
          ["Net Surplus DV01", { formula: "=B11-B12", value: 0.46 }, "Asset - Liab DV01"],
          ["Asset Convexity", 105.0, "Effective Convexity"],
          ["Liability Convexity", 98.0, "Reserve Convexity"],
          ["Convexity Gap", { formula: "=B14-(B4/B3)*B15", value: 19.7826 }, "Redington Positive"],
          ["Portfolio Book Yield (%)", 5.45, "Earned Net Yield"],
          ["Credited Interest Rate (%)", 3.85, "Policyholder Guarantee"],
          ["Net Investment Spread (bps)", { formula: "=(B17-B18)*100", value: 160.0 }, "Earned - Credited"],
          ["Surplus Impact (+100 bps)", { formula: "=(-B8*B3+B9*B4)*0.01+0.5*(B14*B3-B15*B4)*0.0001", value: -34.625 }, "Parallel Up 100bp"],
          ["Surplus Impact (-100 bps)", { formula: "=(-B8*B3+B9*B4)*-0.01+0.5*(B14*B3-B15*B4)*0.0001", value: 57.375 }, "Parallel Down 100bp"],
          ["Total Adjusted Capital", 1650, "NAIC TAC"],
          ["Authorized Control Level RBC", 400, "ACL RBC"],
          ["NAIC RBC Ratio (%)", { formula: "=B22/B23*100", value: 412.5 }, "CAL >= 200%"],
          ["Eligible Own Funds", 1800, "Solvency II Own Funds"],
          ["Solvency Capital Requirement", 900, "Solvency II SCR"],
          ["Solvency II SCR Ratio (%)", { formula: "=B25/B26*100", value: 200.0 }, "SCR >= 100%"],
          ["Liquid Invested Assets", 2200, "HQLA / Treasuries"],
          ["12M Net Cash Outflows", 1400, "CFT Stressed Surrenders"],
          ["CFT Liquidity Coverage Ratio (%)", { formula: "=B28/B29*100", value: 157.1429 }, ">= 120%"],
        ],
      },
      {
        name: "KRD_Profile",
        rows: [
          ["Key Rate Duration (KRD) Curve Profile ($ in millions)"],
          ["Tenor Bucket", "Asset KRD", "Liability KRD", "KRD Gap", "Asset DV01", "Liability DV01", "Net DV01"],
          ["2Y", 1.1, 1.0, { formula: "=B3-C3", value: 0.1 }, 1.265, 1.0, 0.265],
          ["5Y", 1.8, 1.9, { formula: "=B4-C4", value: -0.1 }, 2.07, 1.9, 0.17],
          ["10Y", 2.5, 2.8, { formula: "=B5-C5", value: -0.3 }, 2.875, 2.8, 0.075],
          ["20Y", 1.9, 2.2, { formula: "=B6-C6", value: -0.3 }, 2.185, 2.2, -0.015],
          ["30Y", 1.1, 1.3, { formula: "=B7-C7", value: -0.2 }, 1.265, 1.3, -0.035],
          ["Total", { formula: "=SUM(B3:B7)", value: 8.4 }, { formula: "=SUM(C3:C7)", value: 9.2 }, { formula: "=SUM(D3:D7)", value: -0.8 }, 9.66, 9.2, 0.46],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(xlsxBytes, "meridian_life_alm.xlsx");
    const rep = runInsuranceAlmAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(22);
    expect(rep.metrics.almScore).toBe(100);
    expect(rep.metrics.almGrade).toBe("A+");
    expect(rep.metrics.assetToLiabilityPct).toBeCloseTo(115.0, 2);
    expect(rep.metrics.durationGapYrs).toBeCloseTo(0.4, 2);
    expect(rep.metrics.naicRbcRatioPct).toBeCloseTo(412.5, 1);
    expect(rep.metrics.netInvestmentSpreadBps).toBeCloseTo(160.0, 1);
    expect(rep.krdBuckets.length).toBe(5);

    const md = renderInsuranceAlmMarkdown(rep, { clientName: "Meridian Life & Annuity Co.", engagementPeriod: "FY2026" });
    expect(md).toContain("Enterprise Super-Engine #32");
    expect(md).toContain("Meridian Life & Annuity Co.");

    const expBytes = exportInsuranceAlmAuditXlsx(rep, { clientName: "Meridian Life & Annuity Co." });
    const expWb = await parseXlsxBytes(expBytes, "alm_audit.xlsx");
    expect(expWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Insurance_ALM_Audit", "_Crossfoot_ALM_KRD_Profile"]);
    const auditSh = expWb.sheets[0]!;
    expect(auditSh.cells.get("B10")?.evaluatedValue).toBe(rep.checks.length);
    expect(auditSh.cells.get("B11")?.evaluatedValue).toBe(rep.passCount);
    expect(auditSh.cells.get("B13")?.evaluatedValue).toBe(0);
    // Re-auditing exported workbook MUST be idempotent (INCOMPLETE!)
    expect(runInsuranceAlmAudit({ xlsxModel: expWb }).overallStatus).toBe("INCOMPLETE");
  });

  test("2. Detects Insolvency, Severe Duration Gap, Negative Convexity, Spread Inversion, NAIC RBC < 200%, Duplicate KRD Tenors & Formula Errors", async () => {
    const brokenXlsx = buildCleanXlsxBytes([
      {
        name: "ALM_Stress",
        rows: [
          ["Stressed Insurer ALM ($ in millions)"],
          ["Invested Assets", 9500],
          ["Policyholder Liabilities", 10000],
          ["Statutory Surplus", 200], // Broken bridge! Actual = -500
          ["Asset-to-Liability Ratio (%)", 95.0], // < 100% INSOLVENT FAIL!
          ["Asset Modified Duration", 4.5],
          ["Liability Modified Duration", 9.5],
          ["Modified Duration Gap", -5.5], // |Gap| > 3.0 FAIL!
          ["Asset Convexity", 40.0],
          ["Liability Convexity", 95.0],
          ["Convexity Gap", -60.0], // < -25 FAIL!
          ["Portfolio Book Yield (%)", 3.2],
          ["Credited Interest Rate (%)", 4.1],
          ["Net Investment Spread (bps)", -90.0], // < 0 bps SPREAD INVERSION FAIL!
          ["Total Adjusted Capital", 700],
          ["Authorized Control Level RBC", 400],
          ["NAIC RBC Ratio (%)", 175.0], // < 200% CAL FAIL!
          ["Eligible Own Funds", 850],
          ["Solvency Capital Requirement", 900],
          ["Solvency II SCR Ratio (%)", 94.44], // < 100% FAIL!
          ["Liquid Invested Assets", 900],
          ["12M Net Cash Outflows", 1200],
          ["CFT Liquidity Coverage Ratio (%)", 75.0], // < 100% FAIL!
          ["Broken Cell", { formula: "=1/0", value: "#DIV/0!" }],
        ],
      },
      {
        name: "KRD_Schedule",
        rows: [
          ["Tenor Bucket", "Asset KRD", "Liability KRD", "KRD Gap"],
          ["10Y", 2.0, 5.2, -3.2], // > 2.5y twist breach FAIL!
          ["10Y", 1.5, 2.0, -0.5], // Duplicate 10Y FAIL!
          ["Total", 6.0, 9.5, -3.5], // Asset sum 3.5 != 6.0 FAIL!
        ],
      },
    ]);

    const wb = await parseXlsxBytes(brokenXlsx, "stressed_alm.xlsx");
    const rep = runInsuranceAlmAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.metrics.almScore).toBeLessThanOrEqual(55);
    const fails = new Set(rep.checks.filter((c) => c.status === "FAIL").map((c) => c.id));
    expect(fails.has("ALM-ERR-1")).toBe(true);
    expect(fails.has("ALM-SURPLUS-BRIDGE")).toBe(true);
    expect(fails.has("ALM-SOLVENCY-GATE")).toBe(true);
    expect(fails.has("ALM-DUR-GAP-GATE")).toBe(true);
    expect(fails.has("ALM-REDINGTON-CONVEXITY")).toBe(true);
    expect(fails.has("ALM-SPREAD-GATE")).toBe(true);
    expect(fails.has("ALM-RBC-GATE")).toBe(true);
    expect(fails.has("ALM-SCR-GATE")).toBe(true);
    expect(fails.has("ALM-CFT-LIQ-GATE")).toBe(true);
    expect(fails.has("ALM-KRD-DUPES")).toBe(true);
    expect(fails.has("ALM-KRD-BUCKET-GATE")).toBe(true);
    expect(fails.has("ALM-KRD-FOOT-ASSET")).toBe(true);
  });

  test("3. Real-Banner PDF Insurance ALM Extraction + Non-ALM Rejection Gate", async () => {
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
      fileName: "insurer_alm_report.pdf",
      sha256Hex: "2".repeat(64),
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
          title: "Insurance ALM Valuation Summary ($ in millions)",
          bannerScale: 1_000_000n,
          bannerText: "$ in millions",
          headers: ["Metric", "FY2026"],
          rows: [
            mkBannerRow(0, "Invested Assets", "11,500"),
            mkBannerRow(1, "Policyholder Liabilities", "10,000"),
            mkBannerRow(2, "Statutory Surplus", "1,500"),
            mkBannerRow(3, "Asset Modified Duration", "8.40"),
            mkBannerRow(4, "Liability Modified Duration", "9.20"),
            mkBannerRow(5, "Modified Duration Gap", "0.40"),
            mkBannerRow(6, "Portfolio Book Yield (%)", "5.45%"),
            mkBannerRow(7, "Credited Interest Rate (%)", "3.85%"),
            mkBannerRow(8, "NAIC RBC Ratio (%)", "412.50%"),
          ],
        },
      ],
    };

    const pdfRep = runInsuranceAlmAudit({ pdfModel: pdf });
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.metrics.investedAssets).toBeCloseTo(11.5e9, 0);
    expect(pdfRep.metrics.assetDurationYrs).toBeCloseTo(8.4, 3);
    expect(pdfRep.metrics.durationGapYrs).toBeCloseTo(0.4, 3);

    // Non-ALM SaaS P&L must return INCOMPLETE!
    const saasWb = await parseXlsxBytes(
      buildCleanXlsxBytes([{ name: "P_and_L", rows: [["Revenue", 500], ["EBITDA", 120], ["Net Income", 80]] }]),
      "saas.xlsx",
    );
    expect(runInsuranceAlmAudit({ xlsxModel: saasWb }).overallStatus).toBe("INCOMPLETE");
  });

  test("4. ALL +10 v15.4.0 Calc-24.2-native *_ADD handlers (1,670 CANONICAL FNS!) + ARRAYFORMULA + strict guards", () => {
    const ctx: EvalContext = {
      currentSheet: "S1",
      getCellValue: (_sheet, col, row) => {
        if (col === 1 && row === 1) return { status: "OK", value: 6 };
        if (col === 2 && row === 1) return { status: "OK", value: 7 };
        return { status: "OK", value: null };
      },
    };

    const checkEq = (f1: string, f2: string) => {
      const r1 = evaluateFormula(f1, ctx);
      const r2 = evaluateFormula(f2, ctx);
      expect(r1.status).toBe("OK");
      expect(r2.status).toBe("OK");
      expect(Math.abs(Number(r1.value) - Number(r2.value))).toBeLessThanOrEqual(1e-10);
    };

    checkEq("=BINOM.DIST.LT_ADD(6,14,0.35)", "=BINOM.DIST(6,14,0.35,TRUE)");
    checkEq("=POISSON.DIST.LT_ADD(5,3.8)", "=POISSON.DIST(5,3.8,TRUE)");
    checkEq("=WEIBULL.DIST.LT_ADD(4.2,2.4,5.5)", "=WEIBULL.DIST(4.2,2.4,5.5,TRUE)");
    checkEq("=BETA.DIST.LT_ADD(0.62,2.8,4.2)", "=BETA.DIST(0.62,2.8,4.2,TRUE)");
    checkEq("=T.DIST.LT_ADD(1.75,14)", "=T.DIST(1.75,14,TRUE)");
    checkEq("=T.INV.LT_ADD(0.925,14)", "=T.INV(0.925,14)");
    checkEq("=F.DIST.LT_ADD(2.65,7,18)", "=F.DIST(2.65,7,18,TRUE)");
    checkEq("=HYPGEOM.DIST.LT_ADD(3,8,14,32)", "=HYPGEOM.DIST(3,8,14,32,TRUE)");
    checkEq("=NEGBINOM.DIST.LT_ADD(6,4,0.45)", "=NEGBINOM.DIST(6,4,0.45,TRUE)");
    checkEq("=CHISQ.INV.LT_ADD(0.92,9)", "=CHISQ.INV(0.92,9)");

    // 1x1 range, 1x1 matrix & ARRAYFORMULA broadcast
    expect(evaluateFormula("=BINOM.DIST.LT_ADD(A1:A1,14,0.35)", ctx).status).toBe("OK");
    expect(evaluateFormula("=POISSON.DIST.LT_ADD(TRANSPOSE(5),3.8)", ctx).status).toBe("OK");
    expect(evaluateFormula("=ARRAYFORMULA(BINOM.DIST.LT_ADD(A1:B1,14,0.35))", ctx).matrix?.[0]?.length).toBe(2);
    expect(evaluateFormula("=ARRAYFORMULA(CHISQ.INV.LT_ADD(0.92,A1:B1))", ctx).matrix?.[0]?.length).toBe(2);

    // Strict guards: multi-cell range -> #VALUE!, boolean -> #VALUE!, empty_arg -> #VALUE!, 3D ref -> #VALUE!, matrixErrors -> #DIV/0!
    expect(evaluateFormula("=BINOM.DIST.LT_ADD(A1:B1,14,0.35)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=POISSON.DIST.LT_ADD(TRUE,3.8)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=WEIBULL.DIST.LT_ADD(4.2,,5.5)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=BETA.DIST.LT_ADD(HSTACK(1/0,2),2.8,4.2)", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula("=T.DIST.LT_ADD(+S1:S2!A1,14)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=T.INV.LT_ADD(A1:B1,14)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=F.DIST.LT_ADD(2.65,TRUE,18)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=HYPGEOM.DIST.LT_ADD(3,8,,32)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=NEGBINOM.DIST.LT_ADD(HSTACK(1/0,2),4,0.45)", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula("=CHISQ.INV.LT_ADD(0.92,LET(x,S1:S2!A1,x))", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });

  test("5. CLI `crossfoot alm` end-to-end JSON, --out-xlsx, --out-memo & --fail-on-red exit codes", () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v154-cli-"));
    try {
      const inPath = join(dir, "insurer_alm.xlsx");
      const outXlsx = join(dir, "alm_audit.xlsx");
      const outMemo = join(dir, "alm_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Insurance_ALM",
            rows: [
              ["Meridian Life ALM ($ in millions)"],
              ["Invested Assets", 11500],
              ["Policyholder Liabilities", 10000],
              ["Statutory Surplus", 1500],
              ["Asset Modified Duration", 8.4],
              ["Liability Modified Duration", 9.2],
              ["Modified Duration Gap", 0.4],
              ["Portfolio Book Yield (%)", 5.45],
              ["Credited Interest Rate (%)", 3.85],
              ["Net Investment Spread (bps)", 160],
              ["NAIC RBC Ratio (%)", 412.5],
            ],
          },
        ]),
      );

      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "alm",
          inPath,
          "--max-dur-gap-yrs",
          "1.5",
          "--min-al-pct",
          "105",
          "--min-spread-bps",
          "50",
          "--min-rbc-pct",
          "300",
          "--min-scr-pct",
          "150",
          "--max-krd-gap-yrs",
          "1.0",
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
      const parsed = JSON.parse(res.stdout) as { overallStatus: string; metrics: { almScore: number } };
      expect(parsed.overallStatus).toBe("PASS");
      expect(parsed.metrics.almScore).toBe(100);
      expect(readFileSync(outMemo, "utf-8")).toContain("Enterprise Super-Engine #32");
      expect(readFileSync(outXlsx).byteLength).toBeGreaterThan(2000);

      const badFlag = spawnSync("bun", ["run", "packages/cli/src/index.ts", "alm", inPath, "--bad-flag", "1"], {
        cwd: process.cwd(),
        encoding: "utf-8",
      });
      expect(badFlag.status).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
