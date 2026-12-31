import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  detectRowScaleOverride,
  parseFinancialNumber,
  renderReWaterfallMarkdown,
  runReWaterfallPromoteAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportReWaterfallAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Round 132 Permanent Red-Team Regression Suite (RT132-01 .. RT132-21) — RE Waterfall Super-Engine #20 & Historic 1,550 Fns", () => {
  test("RT132-01 + RT132-15 + RT132-16 + RT132-20: ZTEST_ADD sigma matrix/errors/1x1, TTEST_ADD single-eval/1x1/3D, DSTDEVP_ADD 1x1 field & CP1252 CHAR/CODE_ADD", () => {
    const grid: Record<string, string | number | null> = {
      "S!A1": "Dept", "S!B1": "Val", "S!C1": "Dept",
      "S!A2": "Dev", "S!B2": 100, "S!C2": "Dev",
      "S!A3": "Dev", "S!B3": 200,
      "S!A4": "Ops", "S!B4": 500,
      "S!E1": 100, "S!E2": 120, "S!E3": 140, "S!E4": 160,
      "S!F1": 110, "S!F2": 130, "S!F3": 150, "S!F4": 170,
      "S!G1": 20, "S!G2": 25,
      "S!H1": 2, "S!H2": 3,
    };
    const ctx = {
      currentSheet: "S",
      getCellValue: (sheet: string, col: number, row: number) => {
        const colL = String.fromCharCode(64 + col);
        const v = grid[`${sheet}!${colL}${row}`];
        return { status: "OK" as const, value: v ?? null };
      },
    };

    // RT132-01: ZTEST_ADD sigma multi-cell matrix & matrixErrors propagation
    expect(evaluateFormula("=ZTEST_ADD(S!E1:E4,125,HSTACK(10,20))", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=ZTEST_ADD(S!E1:E4,125,WRAPROWS(HSTACK(10),2,NA()))", ctx).errorCode).toBe("#N/A");
    expect(evaluateFormula("=ZTEST_ADD(S!E1:E4,125,HSTACK(1/0,20))", ctx).errorCode).toBe("#DIV/0!");

    // RT132-15: 1x1 range unwrapping & multi-cell/3D #VALUE! rejection on ZTEST_ADD, TTEST_ADD, DSTDEVP_ADD
    expect(evaluateFormula("=ZTEST_ADD(S!E1:E4,125,S!G1:G1)", ctx).status).toBe("OK");
    expect(evaluateFormula("=ZTEST_ADD(S!E1:E4,S!G1:G2,20)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=TTEST_ADD(S!E1:E4,S!F1:F4,S!H1:H2,3)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=TTEST_ADD(S!E1:E4,S!F1:F4,S:S2!H1:H1,3)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula('=DSTDEVP_ADD(S!A1:B4,S!B1:B1,S!C1:C2)', ctx).value).toBe(50);
    expect(evaluateFormula('=DVARP_ADD(S!A1:B4,S!B1:B1,S!C1:C2)', ctx).value).toBe(2500);
    expect(evaluateFormula('=DSTDEVP_ADD(S!A1:B4,S!A1:B1,S!C1:C2)', ctx).errorCode).toBe("#VALUE!");

    // RT132-20: CP1252 round-trip on CHAR_ADD / CODE_ADD
    expect(evaluateFormula("=CHAR_ADD(128)", ctx).value).toBe("€");
    expect(evaluateFormula('=CODE_ADD("€")', ctx).value).toBe(128);
    expect(evaluateFormula("=ARRAYFORMULA(CODE_ADD(HSTACK(\"A\",\"€\")))", ctx).matrix).toEqual([[65, 128]]);
  });

  test("RT132-02: decimal.ts preserves YoC/LTC ratios while keeping LTC Debt Sizing / LTC Facility monetary", () => {
    expect(detectRowScaleOverride("Yield on Cost")).toBe(1n);
    expect(detectRowScaleOverride("Loan-to-Cost")).toBe(1n);
    expect(detectRowScaleOverride("LTC Debt Sizing")).toBeUndefined();
    expect(detectRowScaleOverride("LTC Facility")).toBeUndefined();
  });

  test("RT132-03 + RT132-06 + RT132-07 + RT132-08: Per-tier split ratio violation FAILs, missing Tier Total still catches leakage, LP % / GP % headers & unformatted 1 (100%)", async () => {
    // RT132-03: Declared 70/30 split with 45/55 dollar distributions MUST FAIL!
    const splitViolBytes = buildCleanXlsxBytes([
      {
        name: "WF_Split",
        rows: [
          ["JV Waterfall ($ in Millions)", "", "", "", "", ""],
          ["LP Equity", 36],
          ["GP Co-Invest", 4],
          ["Total JV Equity", 40],
          ["LP Ownership (%)", 0.9],
          ["GP Co-Invest Share (%)", 0.1],
          ["Net Distributable Proceeds", 60],
          ["Total LP Distributions", 45],
          ["Total GP Distributions", 15],
          [],
          ["Tier", "LP %", "GP %", "Tier Total", "LP Dist", "GP Dist"],
          ["Tier 1 — ROC", 1, 0, 40, 40, 0],
          ["Tier 2 — Promote", 0.7, 0.3, 20, 9, 11],
        ],
      },
    ]);
    const splitRep = runReWaterfallPromoteAudit({ xlsxModel: await parseXlsxBytes(splitViolBytes, "split.xlsx") });
    expect(splitRep.overallStatus).toBe("FAIL");
    expect(splitRep.checks.some((c) => c.title.includes("Match Declared 70/30 Split") && c.status === "FAIL")).toBe(true);
    // RT132-08: Tier 1 with unformatted 1 / 0 should pass 100% split!
    expect(splitRep.checks.some((c) => c.title.includes("Tier 1") && c.title.includes("LP Split (%) + GP Split (%) = 100.0%") && c.status === "PASS")).toBe(true);

    // RT132-06: Single missing Tier Total still catches $10M leakage via derived tier total & LP/GP sums!
    const missTotBytes = buildCleanXlsxBytes([
      {
        name: "WF_Leak",
        rows: [
          ["JV Waterfall ($ in Millions)", "", "", "", ""],
          ["LP Equity", 36],
          ["GP Co-Invest", 4],
          ["Total JV Equity", 40],
          ["Net Distributable Proceeds", 60],
          ["Total LP Distributions", 45],
          ["Total GP Distributions", 15],
          [],
          ["Tier", "Tier Total", "LP Dist", "GP Dist"],
          ["Tier 1 — ROC", 40, 36, 4],
          ["Tier 2 — Promote", "", 5, 5],
        ],
      },
    ]);
    const leakRep = runReWaterfallPromoteAudit({ xlsxModel: await parseXlsxBytes(missTotBytes, "leak.xlsx") });
    expect(leakRep.overallStatus).toBe("FAIL");
    expect(leakRep.checks.some((c) => c.title.includes("Sum of All Waterfall Tiers") && c.status === "FAIL")).toBe(true);
    expect(leakRep.checks.some((c) => c.title.includes("Total LP Distributions = Sum of LP Tier") && c.status === "FAIL")).toBe(true);
  });

  test("RT132-04 + RT132-05 + RT132-10 + RT132-11 + RT132-12 + RT132-13 + RT132-14: Classifier collisions, domain guards, covered clawback, LBO non-FP & mixed currency", async () => {
    // RT132-04: Hard Cost Contingency + Senior Debt (65% LTC) + LP Operating Distributions
    const colBytes = buildCleanXlsxBytes([
      {
        name: "ColFix",
        rows: [
          ["Dev Model ($ in Millions)", "Amount"],
          ["Land Acquisition Cost", 15],
          ["Hard Construction Costs", 50],
          ["Soft Costs", 10],
          ["Hard Cost Contingency", 5],
          ["Total Development Cost", 80],
          ["Senior Debt (65% LTC)", 52],
          ["LP Equity", 25.2],
          ["GP Co-Invest", 2.8],
          ["Total JV Equity", 28],
          ["Net Distributable Proceeds", 50],
          ["LP Operating Distributions", 40],
          ["GP Operating Distributions", 10],
        ],
      },
    ]);
    const colRep = runReWaterfallPromoteAudit({ xlsxModel: await parseXlsxBytes(colBytes, "col.xlsx") });
    expect(colRep.overallStatus).toBe("PASS");
    expect(colRep.metrics.contingencyCost).toBeCloseTo(5_000_000, 0);
    expect(colRep.metrics.seniorDebt).toBeCloseTo(52_000_000, 0);
    expect(colRep.metrics.totalLpDist).toBeCloseTo(40_000_000, 0);

    // RT132-05: Negative Dev Cost / Debt / LP Dist + out-of-bounds GP Catch-Up MUST FAIL!
    const negBytes = buildCleanXlsxBytes([
      {
        name: "Neg",
        rows: [
          ["JV ($ in Millions)", "Val"],
          ["Total Development Cost", -100],
          ["Total Debt", -60],
          ["Total JV Equity", -40],
          ["Net Distributable Proceeds", 40],
          ["Total LP Distributions", -20],
          ["Total GP Distributions", 60],
          ["GP Catch-Up Paid", 999],
        ],
      },
    ]);
    const negRep = runReWaterfallPromoteAudit({ xlsxModel: await parseXlsxBytes(negBytes, "neg.xlsx") });
    expect(negRep.overallStatus).toBe("FAIL");
    expect(negRep.checks.some((c) => c.title.includes("Total Development Cost Domain Guard"))).toBe(true);
    expect(negRep.checks.some((c) => c.title.includes("GP Catch-Up Paid Bounds") && c.status === "FAIL")).toBe(true);

    // RT132-10: Covered GP Clawback (0 FAIL, 1 WATCH) must NOT be capped to 40/F!
    const covBytes = buildCleanXlsxBytes([
      {
        name: "CovClaw",
        rows: [
          ["JV ($ in Millions)", "Val"],
          ["LP Equity", 36],
          ["GP Co-Invest", 4],
          ["Total JV Equity", 40],
          ["LP Ownership (%)", { value: 0.9, styleIdx: 4 }],
          ["GP Co-Invest Share (%)", { value: 0.1, styleIdx: 4 }],
          ["Net Distributable Proceeds", 40],
          ["Total LP Distributions", 32],
          ["Total GP Distributions", 8],
          ["GP Promote ($)", 4],
          ["GP Clawback Liability", 4],
        ],
      },
    ]);
    const covRep = runReWaterfallPromoteAudit({ xlsxModel: await parseXlsxBytes(covBytes, "cov.xlsx") });
    expect(covRep.overallStatus).toBe("WARNING");
    expect(covRep.failCount).toBe(0);
    expect(covRep.metrics.reScore).toBeGreaterThanOrEqual(90);

    // RT132-11: Generic LBO ("Total Uses" + "Preferred Rate") must return INCOMPLETE!
    const lboBytes = buildCleanXlsxBytes([
      {
        name: "LBO",
        rows: [
          ["Sources & Uses ($M)", "Val"],
          ["Total Uses", 500],
          ["Total Debt", 300],
          ["Total Equity", 200],
          ["Preferred Rate", { value: 0.08, styleIdx: 4 }],
        ],
      },
    ]);
    expect(runReWaterfallPromoteAudit({ xlsxModel: await parseXlsxBytes(lboBytes, "lbo.xlsx") }).overallStatus).toBe("INCOMPLETE");

    // RT132-13: Same-sheet mixed currency warning & isolation
    const mixBytes = buildCleanXlsxBytes([
      {
        name: "MixedCcy",
        rows: [
          ["Dev Model", "Val"],
          ["Total Development Cost ($)", 100_000_000],
          ["Stabilized NOI (€)", 6_500_000],
          ["LP Equity ($)", 36_000_000],
          ["GP Co-Invest ($)", 4_000_000],
          ["Total JV Equity ($)", 40_000_000],
        ],
      },
    ]);
    const mixRep = runReWaterfallPromoteAudit({ xlsxModel: await parseXlsxBytes(mixBytes, "mix.xlsx") });
    expect(mixRep.warnings.some((w) => w.includes("Same-sheet currency conflict"))).toBe(true);
    expect(mixRep.metrics.stabilizedNoi).toBeUndefined();
  });

  test("RT132-09 + RT132-17 + RT132-18: PDF multi-tier extraction, Markdown/XLSX sanitizer & CLI unit-suffix rejection", async () => {
    // RT132-09: PDF multi-tier waterfall extraction
    const mkCell = (idx: number, col: number, label: string, rawText: string) => ({
      id: `c-${idx}-${col}`,
      page: 1,
      rowIndex: idx,
      colIndex: col,
      rowLabel: label,
      colHeader: "",
      rawText,
      parsed: parseFinancialNumber(rawText)!,
      bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
      appliedScale: 1n,
      scaleSource: "none" as const,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      extractionConfidence: "EXACT" as const,
    });
    const pdfDoc: PdfExtractionResult = {
      fileName: "tier_pdf.pdf",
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
          title: "JV Waterfall Tiers ($ in Millions)",
          bannerScale: 1_000_000n,
          headers: ["Waterfall Tier", "LP %", "GP %", "Tier Total", "LP Dist", "GP Dist"],
          rows: [
            {
              rowIndex: 1,
              label: "Tier 1 — Return of Capital",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mkCell(1, 0, "Tier 1 — Return of Capital", "90%"),
                mkCell(1, 1, "Tier 1 — Return of Capital", "10%"),
                mkCell(1, 2, "Tier 1 — Return of Capital", "40.0"),
                mkCell(1, 3, "Tier 1 — Return of Capital", "36.0"),
                mkCell(1, 4, "Tier 1 — Return of Capital", "4.0"),
              ],
            },
            {
              rowIndex: 2,
              label: "Tier 2 — Promote",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mkCell(2, 0, "Tier 2 — Promote", "70%"),
                mkCell(2, 1, "Tier 2 — Promote", "30%"),
                mkCell(2, 2, "Tier 2 — Promote", "20.0"),
                mkCell(2, 3, "Tier 2 — Promote", "14.0"),
                mkCell(2, 4, "Tier 2 — Promote", "6.0"),
              ],
            },
          ],
        },
      ],
    };
    const pdfRep = runReWaterfallPromoteAudit({ pdfDoc });
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.waterfallTiers.length).toBe(2);

    // RT132-17: Markdown \r / \u2028 / trailing \ sanitization & XLSX exporter NaN guard
    const dirtyRep = { ...pdfRep, sourceName: "evil\\\r\u2028test.xlsx" };
    const md = renderReWaterfallMarkdown(dirtyRep);
    expect(md).not.toContain("\r");
    expect(md).not.toContain("\u2028");
    expect(md).toContain("evil\\\\test.xlsx");

    const exported = await parseXlsxBytes(exportReWaterfallAuditXlsx(dirtyRep), "out.xlsx");
    expect(exported.sheets[1]!.cells.get("E4")?.evaluatedValue).toBeCloseTo(60_000_000, 0);

    // RT132-18: CLI rejects mismatched unit suffixes (--max-ltc-pct 75bps, --min-dev-spread-bps 150%)
    const dir = mkdtempSync(join(tmpdir(), "cf_rt132_cli_"));
    try {
      const f = join(dir, "d.xlsx");
      writeFileSync(f, buildCleanXlsxBytes([{ name: "S", rows: [["A", "B"], ["X", 1]] }]));
      expect(await runCli(["rewaterfall", f, "--max-ltc-pct", "75bps"])).toBe(1);
      expect(await runCli(["rewaterfall", f, "--min-dev-spread-bps", "150%"])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
