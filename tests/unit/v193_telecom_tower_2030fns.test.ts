/**
 * Crossfoot v19.3.0 — 68th Enterprise Super-Engine (Institutional Telecom-Tower, Subsea-Fiber & Digital-Infra ABS Engine)
 * + 2,030 CANONICAL FORMULA FUNCTIONS (COM.MICROSOFT.{POWER,SQRT,SIGN,MOD,EVEN,ODD,FACT,COMBIN,PERMUT,PRODUCT})!
 */

import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  detectRowScaleOverride,
  parseFinancialNumber,
  renderTelecomTowerMarkdown,
  runTelecomTowerAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportTelecomTowerAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("v19.3.0 — Telecom-Tower, Subsea-Fiber & Digital-Infra ABS Engine (#68) & 2,030 Canonical Functions", () => {
  test("1. Clean 2,500-Site Multi-Carrier TowerCo + Subsea Fiber ABS passes all Tenancy, TCF, MLA WALT, Ground Control, Maint CapEx, ABS DSCR/LTV & MNO proofs & exports 2-tab live-formula .xlsx", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);

    const bytes = buildCleanXlsxBytes([
      {
        name: "Tower_ABS_Summary",
        rows: [
          ["Macro Telecom-Tower & Subsea-Fiber ABS Trust 2027-1 ($ in millions)", "FY2027"],
          ["Total Tower Sites", 2500],
          ["Total Tenant Leases", 6000],
          ["Tenancy Ratio (x)", 2.4],
          ["Anchor Tenant Leasing Revenue", 120],
          ["Co-Location & Amendment Revenue", 95],
          ["Subsea & Backhaul Fiber Revenue", 35],
          ["Total Site Leasing Revenue", 250],
          ["Ground Rent Expense", 42],
          ["Site Operating & Power Expense", 18],
          ["Tower Cash Flow (TCF)", 190],
          ["TCF Margin (%)", 76.0],
          ["Anchor-Carrier MLA WALT (Years)", 9.2],
          ["Contractual Annual Escalator (%)", 3.0],
          ["Owned & Easement Sites", 1750],
          ["Ground-Lease Control (%)", 70.0],
          ["Maintenance CapEx", 12.5],
          ["ABS Notes Balance", 1400],
          ["Appraised Tower Portfolio Value", 2500],
          ["ABS LTV (%)", 56.0],
          ["Annual ABS Debt Service", 88],
          ["ABS DSCR (x)", 2.16],
        ],
      },
      {
        name: "MNO_Tenants",
        rows: [
          ["Tenant Name", "Carrier Group", "Credit Rating", "Annualized Rent ($M)", "Sites Occupied", "Revenue Share (%)", "WALT (Yrs)"],
          ["AT&T Mobility LLC", "AT&T", "BBB", 82.5, 1980, 33.0, 9.5],
          ["Verizon Wireless", "Verizon", "BBB+", 77.5, 1850, 31.0, 8.8],
          ["T-Mobile USA", "T-Mobile", "BBB", 65.0, 1620, 26.0, 9.1],
          ["Equinix Subsea IRU", "Equinix", "BBB+", 25.0, 550, 10.0, 10.2],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "tower_abs_2027.xlsx");
    const rep = runTelecomTowerAudit(wb);

    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(15);
    expect(rep.metrics.towerScore).toBe(100);
    expect(rep.metrics.towerGrade).toBe("A+");
    expect(rep.metrics.totalTowerSites).toBe(2500);
    expect(rep.metrics.totalTenantLeases).toBe(6000);
    expect(rep.metrics.tenancyRatioX).toBeCloseTo(2.4, 2);
    expect(rep.metrics.siteLeasingRevenue).toBe(250_000_000);
    expect(rep.metrics.towerCashFlow).toBe(190_000_000);
    expect(rep.metrics.tcfMarginPct).toBeCloseTo(76.0, 2);
    expect(rep.metrics.absDscrX).toBeCloseTo(190 / 88, 2);
    expect(rep.metrics.absLtvPct).toBeCloseTo(56.0, 2);
    expect(rep.metrics.maxMnoSharePct).toBeCloseTo(33.0, 2);
    expect(rep.tenants.length).toBe(4);

    // Export 2-tab live-formula .xlsx and verify formulas & recalculation
    const expBytes = exportTelecomTowerAuditXlsx(rep, { clientName: "Apex Digital Infra ABS" });
    const expWb = await parseXlsxBytes(expBytes, "tower_export.xlsx");
    expect(expWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Tower_Audit", "_Crossfoot_Tower_MNOs"]);
    const s1 = expWb.sheets[0]!;
    expect(s1.cells.get("B10")?.evaluatedValue).toBe(rep.checks.length);
    expect(s1.cells.get("B11")?.evaluatedValue).toBe(rep.passCount);
    expect(s1.cells.get("B14")?.evaluatedValue).toBe("PASS");
    const s2 = expWb.sheets[1]!;
    expect(s2.cells.get("D6")?.formula).toBe("=SUM(D2:D5)");
    expect(s2.cells.get("D6")?.evaluatedValue).toBe(250_000_000);

    const md = renderTelecomTowerMarkdown(rep);
    expect(md).toContain("Crossfoot Institutional Telecom-Tower");
    expect(md).toContain("100/100 (A+)");
  });

  test("2. Distressed Single-Carrier TowerCo catches Tenancy <1.35x, TCF break, TCF Margin <55%, MLA Cliff <4 yrs, Ground Control <35%, Maint CapEx >12%, DSCR <1.30x, LTV >75%, Single-MNO >55% & Formula Error", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Distressed_Tower",
        rows: [
          ["Regional Telecom Tower Securitization ($ in millions)", "FY2027"],
          ["Total Tower Sites", 1000],
          ["Total Tenant Leases", 1200],
          ["Tenancy Ratio (x)", 1.95], // lies vs 1.20x!
          ["Anchor Tenant Leasing Revenue", 70],
          ["Co-Location & Amendment Revenue", 15],
          ["Total Site Leasing Revenue", 100], // breaks vs 85!
          ["Ground Rent Expense", 36],
          ["Site Operating & Power Expense", 16],
          ["Tower Cash Flow (TCF)", 52], // breaks vs 48!
          ["TCF Margin (%)", 52.0], // < 55% FAIL
          ["Anchor-Carrier MLA WALT (Years)", 3.2], // < 4.0 FAIL
          ["Contractual Annual Escalator (%)", 0.0], // <= 0 FAIL
          ["Owned & Easement Sites", 280],
          ["Ground-Lease Control (%)", 28.0], // < 35% FAIL
          ["Maintenance CapEx", 14.0], // 14% > 12% FAIL
          ["ABS Notes Balance", 820],
          ["Appraised Tower Portfolio Value", 1000],
          ["ABS LTV (%)", 82.0], // > 75% FAIL
          ["Annual ABS Debt Service", 45],
          ["ABS DSCR (x)", 1.16], // < 1.30x FAIL
          ["Broken Link", { formula: "=1/0" }],
        ],
      },
      {
        name: "Tenants",
        rows: [
          ["Tenant Name", "Carrier Group", "Annualized Rent ($M)", "Revenue Share (%)"],
          ["DISH Wireless", "DISH", 68, 68],
          ["Regional Carrier", "Regional", 17, 17],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "distressed_tower.xlsx");
    const rep = runTelecomTowerAudit(wb);

    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.metrics.towerScore).toBeLessThanOrEqual(40);
    expect(rep.metrics.towerGrade).toBe("F");

    const failIds = new Set(rep.checks.filter((c) => c.status === "FAIL").map((c) => c.id));
    expect(failIds.has("TOWER-ERR")).toBe(true);
    expect(failIds.has("TOWER-01A")).toBe(true);
    expect(failIds.has("TOWER-01")).toBe(true);
    expect(failIds.has("TOWER-02A")).toBe(true);
    expect(failIds.has("TOWER-02B")).toBe(true);
    expect(failIds.has("TOWER-02")).toBe(true);
    expect(failIds.has("TOWER-03")).toBe(true);
    expect(failIds.has("TOWER-03B")).toBe(true);
    expect(failIds.has("TOWER-04")).toBe(true);
    expect(failIds.has("TOWER-04B")).toBe(true);
    expect(failIds.has("TOWER-05")).toBe(true);
    expect(failIds.has("TOWER-06")).toBe(true);
    expect(failIds.has("TOWER-07A")).toBe(true);
    expect(failIds.has("TOWER-07B")).toBe(true);
  });

  test("3. PDF Telecom-Tower extraction, detectRowScaleOverride exemptions & non-Tower INCOMPLETE guard", async () => {
    // detectRowScaleOverride anchored dimensionless checks vs monetary checks
    expect(detectRowScaleOverride("Tenancy Ratio (x)")).toBe(1n);
    expect(detectRowScaleOverride("Total Tower Sites")).toBe(1n);
    expect(detectRowScaleOverride("TCF Margin (%)")).toBe(1n);
    expect(detectRowScaleOverride("Anchor-Carrier MLA WALT (Years)")).toBe(1n);
    expect(detectRowScaleOverride("Ground-Lease Control (%)")).toBe(1n);
    expect(detectRowScaleOverride("ABS DSCR (x)")).toBe(1n);
    expect(detectRowScaleOverride("ABS LTV (%)")).toBe(1n);
    // Monetary rows must NEVER lose $M scale!
    expect(detectRowScaleOverride("Ground Rent Expense")).toBeUndefined();
    expect(detectRowScaleOverride("Tower Cash Flow")).toBeUndefined();
    expect(detectRowScaleOverride("ABS Notes Balance")).toBeUndefined();
    expect(detectRowScaleOverride("Maintenance CapEx")).toBeUndefined();

    const bbox = { page: 1, x: 50, y: 100, w: 80, h: 12, pageWidth: 612, pageHeight: 792 };
    const mkRow = (idx: number, label: string, rawText: string, bannerScale: bigint) => ({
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
          colHeader: "FY2027",
          rawText,
          parsed: parseFinancialNumber(rawText, { bannerScale, allowYearLikeNumber: true })!,
          bbox,
          appliedScale: bannerScale,
          scaleSource: bannerScale > 1n ? ("banner" as const) : ("none" as const),
          isSubtotal: false,
          isTotal: false,
          underlineKind: "none" as const,
          extractionConfidence: "EXACT" as const,
        },
      ],
    });
    const pdfDoc: PdfExtractionResult = {
      fileName: "tower_abs_offering.pdf",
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
          title: "DigitalBridge Macro Telecom-Tower ABS Offering Memorandum ($ in millions) FY2027",
          bannerScale: 1_000_000n,
          bannerText: "($ in millions)",
          headers: ["Metric", "FY2027"],
          rows: [
            mkRow(1, "Total Tower Sites", "1,500", 1n),
            mkRow(2, "Total Tenant Leases", "3,450", 1n),
            mkRow(3, "Tenancy Ratio (x)", "2.30", 1n),
            mkRow(4, "Site Leasing Revenue", "$180", 1_000_000n),
            mkRow(5, "Tower Cash Flow (TCF)", "$135", 1_000_000n),
            mkRow(6, "TCF Margin (%)", "75.0%", 1n),
            mkRow(7, "MLA WALT (Months)", "108", 1n),
            mkRow(8, "Annual Escalator (bps)", "300 bps", 1n),
            mkRow(9, "Ground-Lease Control (%)", "68.0%", 1n),
            mkRow(10, "ABS DSCR (x)", "2.10", 1n),
            mkRow(11, "ABS LTV (%)", "58.0%", 1n),
          ],
        },
      ],
      narrativeClaims: [],
      allNumericCells: [],
      warnings: [],
    };
    const pdfRep = runTelecomTowerAudit(pdfDoc);
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.metrics.towerScore).toBe(100);
    expect(pdfRep.metrics.mlaWaltYears).toBeCloseTo(9.0, 2); // 108 months = 9.0 yrs!
    expect(pdfRep.metrics.annualEscalatorPct).toBeCloseTo(3.0, 2); // 300 bps = 3.0%!
    expect(pdfRep.metrics.siteLeasingRevenue).toBe(180_000_000);

    // Non-Tower generic SaaS workbook must return INCOMPLETE cleanly!
    const nonTowerBytes = buildCleanXlsxBytes([
      {
        name: "SaaS_PL",
        rows: [
          ["SaaS P&L ($M)", "FY2027"],
          ["ARR", 120],
          ["Gross Margin (%)", 82],
        ],
      },
    ]);
    const nonTowerWb = await parseXlsxBytes(nonTowerBytes, "saas.xlsx");
    const nonTowerRep = runTelecomTowerAudit(nonTowerWb);
    expect(nonTowerRep.overallStatus).toBe("INCOMPLETE");
    expect(nonTowerRep.checks.length).toBe(0);
    expect(parseFinancialNumber("2500", { allowYearLikeNumber: true })?.valueMicro).toBe(2_500_000_000n);
  });

  test("4. CLI 'crossfoot tower' writes live-formula .xlsx + memo, honors --json & --fail-on-red, rejects bad flags & input overwrite", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v193-cli-"));
    try {
      const modelPath = join(dir, "tower_model.xlsx");
      const outXlsx = join(dir, "tower_out.xlsx");
      const outMemo = join(dir, "tower_memo.md");
      writeFileSync(
        modelPath,
        buildCleanXlsxBytes([
          {
            name: "Tower",
            rows: [
              ["Telecom Tower ABS ($M)", "FY2027"],
              ["Total Tower Sites", 1200],
              ["Total Tenant Leases", 2640],
              ["Tenancy Ratio (x)", 2.2],
              ["Site Leasing Revenue", 150],
              ["Tower Cash Flow (TCF)", 114],
              ["TCF Margin (%)", 76],
              ["MLA WALT (Years)", 8.5],
              ["Ground-Lease Control (%)", 65],
              ["Annual ABS Debt Service", 55],
              ["ABS DSCR (x)", 2.07],
              ["ABS Notes Balance", 800],
              ["Appraised Tower Portfolio Value", 1400],
              ["ABS LTV (%)", 57.14],
            ],
          },
        ]),
      );

      const rcOk = await runCli([
        "tower",
        modelPath,
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--json",
        "--fail-on-red",
      ]);
      expect(rcOk).toBe(0);
      const writtenWb = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "tower_out.xlsx");
      expect(writtenWb.sheets.some((s) => s.name === "_Crossfoot_Tower_Audit")).toBe(true);
      expect(readFileSync(outMemo, "utf-8")).toContain("Crossfoot Institutional Telecom-Tower");

      // Reject unknown flag
      expect(await runCli(["tower", modelPath, "--bad-flag", "1"])).toBe(1);
      // Reject out-of-range flag
      expect(await runCli(["tower", modelPath, "--min-tenancy-x", "99"])).toBe(1);
      // Reject overwriting source input
      expect(await runCli(["tower", modelPath, "--out-xlsx", modelPath])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. 2,030 CANONICAL FUNCTIONS: All 10 new v19.3.0 COM.MICROSOFT.* Math/Rounding/Combo/Product handlers + single-pass ARRAYFORMULA + domain guards", () => {
    let defCalls = 0;
    const ctx: EvalContext = {
      currentSheet: "Sheet1",
      getCellValue: (_sheet, col, row) => {
        if (col === 1 && row === 1) return { status: "OK", value: 2 };
        if (col === 1 && row === 2) return { status: "OK", value: 3 };
        if (col === 1 && row === 3) return { status: "OK", value: 5 };
        if (col === 2 && row === 1) return { status: "OK", value: "text" };
        return { status: "OK", value: null };
      },
      resolveDefinedName: (name) => {
        if (name.toUpperCase() === "MY_NUM") {
          defCalls++;
          return "A2";
        }
        if (name.toUpperCase() === "MY_RNG") {
          defCalls++;
          return "A1:A3";
        }
        return undefined;
      },
    };

    // Exact numeric verification for all 10 new v19.3.0 COM.MICROSOFT.* handlers
    expect(evaluateFormula("=COM.MICROSOFT.POWER(1.075,8)", ctx).value).toBeCloseTo(Math.pow(1.075, 8), 12);
    expect(evaluateFormula("=COM.MICROSOFT.SQRT(2704)", ctx).value).toBe(52);
    expect(evaluateFormula("=COM.MICROSOFT.SIGN(-47.25)", ctx).value).toBe(-1);
    expect(evaluateFormula("=COM.MICROSOFT.MOD(193,17)", ctx).value).toBe(6);
    expect(evaluateFormula("=COM.MICROSOFT.EVEN(13.4)", ctx).value).toBe(14);
    expect(evaluateFormula("=COM.MICROSOFT.ODD(14.2)", ctx).value).toBe(15);
    expect(evaluateFormula("=COM.MICROSOFT.FACT(9)", ctx).value).toBe(362880);
    expect(evaluateFormula("=COM.MICROSOFT.COMBIN(13,5)", ctx).value).toBe(1287);
    expect(evaluateFormula("=COM.MICROSOFT.PERMUT(11,4)", ctx).value).toBe(7920);
    expect(evaluateFormula("=COM.MICROSOFT.PRODUCT(1.15,2.4,3.5)", ctx).value).toBeCloseTo(9.66, 12);

    // Range & defined-name support in COM.MICROSOFT.PRODUCT (ignores text in range!)
    defCalls = 0;
    const prodRng = evaluateFormula("=COM.MICROSOFT.PRODUCT(MY_RNG, B1:B1)", ctx);
    expect(prodRng.status).toBe("OK");
    expect(prodRng.value).toBe(30); // 2 * 3 * 5 = 30
    expect(defCalls).toBe(1); // single-pass defined-name resolution!

    // Single-pass ARRAYFORMULA broadcast for scalar & matrix args
    defCalls = 0;
    const arrScalar = evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.FACT(MY_NUM))", ctx);
    expect(arrScalar.status).toBe("OK");
    expect(arrScalar.value).toBe(6);
    expect(defCalls).toBe(1);

    const arrPow = evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.POWER(A1:A2,3))", ctx);
    expect(arrPow.status).toBe("OK");
    expect(arrPow.matrix).toEqual([[8], [27]]);

    const arrSqrt = evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.SQRT(A1:A2))", ctx);
    expect(arrSqrt.status).toBe("OK");
    expect(arrSqrt.matrix?.[0]?.[0]).toBeCloseTo(Math.SQRT2, 12);
    expect(arrSqrt.matrix?.[1]?.[0]).toBeCloseTo(Math.sqrt(3), 12);

    // Domain & strictness guards (booleans, empty_arg, 3D refs, domain errors)
    expect(evaluateFormula("=COM.MICROSOFT.POWER(0,-1)", ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula("=COM.MICROSOFT.POWER(0,0)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=COM.MICROSOFT.SQRT(-4)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=COM.MICROSOFT.MOD(10,0)", ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula("=COM.MICROSOFT.FACT(-1)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=COM.MICROSOFT.COMBIN(3,5)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=COM.MICROSOFT.PERMUT(3,5)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=COM.MICROSOFT.EVEN(TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=COM.MICROSOFT.ODD()", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=COM.MICROSOFT.SIGN(Sheet1:Sheet2!A1)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=COM.MICROSOFT.PRODUCT(TRUE, 2)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=COM.MICROSOFT.PRODUCT(LAMBDA(x,x))", ctx).errorCode).toBe("#VALUE!");
  });
});
