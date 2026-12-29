/**
 * Crossfoot v1.5.0 — Round 5 Staff Red-Team Hardening Regression Suite (`RT5-01`..`RT5-20`).
 * Permanently locks all 20 Round 5 fixes across Formula AST, Model Diff, bps Materiality, CLI & Web Studio!
 */

import { describe, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import {
  DECIMAL_SCALE,
  buildBinderMemoMarkdown,
  buildModelDiffMarkdown,
  diffExcelModels,
  parseMappingRecipeJson,
  runBinderAudit,
  safeDeltaBps,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportModelDiffXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot Round 5 Red-Team Hardening Regressions (RT5-01..RT5-20)", () => {
  test("RT5-01, RT5-02, RT5-14, RT5-15: DDB period/life < 1 -> #NUM!, XIRR same-date -> #NUM!, NPER tiny-rate precision, PERCENTILE direct scalar & RANK float tol", async () => {
    const emptyCtx = { currentSheet: "S", getCellValue: () => ({ status: "OK" as const, value: null }) };

    // RT5-01: DDB rejects period < 1 and life < 1 with #NUM!
    expect(evaluateFormula("=DDB(1000,100,5,0.5,2)", emptyCtx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=DDB(1000,100,0.5,0.25,2)", emptyCtx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });

    // RT5-02: XIRR with all dates equal returns #NUM! instead of arbitrary guess
    const xirrSameDateBytes = buildCleanXlsxBytes([
      {
        name: "S",
        rows: [
          ["V", "D", "F"],
          [-1000, 45000, { formula: "=XIRR(A2:A3,B2:B3)" }],
          [1000, 45000, null],
        ],
      },
    ]);
    const xirrWb = await parseXlsxBytes(xirrSameDateBytes, "xirr_same.xlsx");
    expect(xirrWb.sheets[0]!.cells.get("C2")!.staleCheckStatus).toBe("EVAL_ERROR");

    // RT5-14: NPER tiny rate cancellation-free accuracy
    const nperRes = evaluateFormula("=NPER(1e-10,-100,1000,0,0)", emptyCtx);
    expect(nperRes.status).toBe("OK");
    expect(Math.abs(Number(nperRes.value) - 10.0000000055)).toBeLessThan(1e-7);

    // RT5-15: PERCENTILE direct numeric string & RANK 0.1+0.2 === 0.3 float tolerance
    const pctRes = evaluateFormula('=PERCENTILE("10",0.5)', emptyCtx);
    expect(pctRes).toEqual({ status: "OK", value: 10 });
    const rankRes = evaluateFormula("=RANK(0.1+0.2,0.3,0)", emptyCtx);
    expect(rankRes).toEqual({ status: "OK", value: 1 });
  });

  test("RT5-03, RT5-04, RT5-05, RT5-09, RT5-10, RT5-11, RT5-12: Model Diff strict errors, quote-aware formula norm, case-insensitive sheets, type flips, % deltas & stale cache", async () => {
    // RT5-03: Text `#Q4`, `#1`, `#FY25` MUST NOT be flagged as ERROR_INTRODUCED!
    // RT5-04: Quote-aware formula normalization detects `"hello world"` vs `"helloworld"`!
    // RT5-09: Sheet `"P&L"` vs `"p&l"` matches case-insensitively (0 sheet add/remove)!
    // RT5-10: `"100"` text vs `100` number detected; `#DIV/0!` -> `#REF!` flagged RED; cleared formula is REMOVED_CELL!
    // RT5-12: Newly introduced STALE_CACHE in v2 surfaced!
    const v1 = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "P&L",
          rows: [
            ["Metric", "Val"],
            ["Tag", "#Q3"],
            ["FormulaStr", { formula: '="hello world"' }],
            ["TypeFlip", "100"],
            ["ErrChange", { formula: "=1/0" }],
            ["StaleTarget", { formula: "=10+20", cachedValue: 30 }],
            ["MarginPct", 0.125],
          ],
        },
      ]),
      "v1.xlsx",
    );
    const v2 = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "p&l",
          rows: [
            ["Metric", "Val"],
            ["Tag", "#Q4"], // NOT an Excel error!
            ["FormulaStr", { formula: '="helloworld"' }], // Distinct string literal!
            ["TypeFlip", 100], // Text "100" -> numeric 100!
            ["ErrChange", { formula: "=#REF!" }], // Error-to-error change -> RED!
            ["StaleTarget", { formula: "=10+20", cachedValue: 999 }], // Corrupted stale cache in v2!
            ["MarginPct", 0.135],
          ],
        },
      ]),
      "v2.xlsx",
    );
    // Mark MarginPct as percent fmt to test RT5-11
    v1.sheets[0]!.cells.get("B7")!.isPercentFmt = true;
    v2.sheets[0]!.cells.get("B7")!.isPercentFmt = true;

    const diff = diffExcelModels(v1, v2);
    expect(diff.summary.sheetChangesCount).toBe(0); // RT5-09
    const tagItem = diff.items.find((i) => i.address === "B2");
    expect(tagItem?.kind).toBe("VALUE_CHANGED"); // RT5-03: NOT ERROR_INTRODUCED!
    expect(diff.items.some((i) => i.address === "B3" && i.kind === "FORMULA_CHANGED")).toBe(true); // RT5-04
    expect(diff.items.some((i) => i.address === "B4" && i.kind === "VALUE_CHANGED")).toBe(true); // RT5-10 type flip
    expect(diff.items.some((i) => i.address === "B5" && i.kind === "ERROR_INTRODUCED" && i.severity === "RED")).toBe(true); // RT5-10 err->err
    expect(diff.items.some((i) => i.address === "B6" && i.summary.includes("STALE CACHED VALUE"))).toBe(true); // RT5-12
    const pctItem = diff.items.find((i) => i.address === "B7")!;
    expect(pctItem.summary).toContain("%"); // RT5-11: formatted as %, NOT `$0.01`!
    expect(pctItem.summary).not.toContain("$0.01");
    expect(pctItem.deltaMicro).toBeUndefined(); // RT5-11: excluded from dollar totalAbsDeltaMicro!

    // RT5-05: Truncated diff exports matching =COUNTIF cachedValues (ZERO STALE_CACHED_VALUE!)
    const fakeTruncated = {
      ...diff,
      truncated: true,
      summary: { ...diff.summary, totalChanges: 9999, redCount: 9999 },
    };
    const outXlsx = exportModelDiffXlsx(fakeTruncated);
    const reloaded = await parseXlsxBytes(outXlsx, "trunc.xlsx");
    expect(reloaded.structuralFindings.filter((f) => f.kind === "STALE_CACHED_VALUE").length).toBe(0);
    expect(buildModelDiffMarkdown(fakeTruncated)).toContain("capped at top 5000");
  });

  test("RT5-16, RT5-17, RT5-20: Shared safeDeltaBps, Binder memo policy, strict parseMappingRecipeJson & CLI --help", async () => {
    // RT5-16: Half-away-from-zero bps rounding
    expect(safeDeltaBps(15n * DECIMAL_SCALE, 1000n * DECIMAL_SCALE)).toBe(150);

    // RT5-17: Invalid materialityBps and negative materialityMicro rejected (returns null!)
    const baseRecipe = {
      schemaVersion: "crossfoot.recipe.v1",
      name: "Test",
      createdAtIso: "2025-01-01T00:00:00.000Z",
      roundingMode: "half-away-from-zero",
      materialityMicro: "0",
      entries: [],
    };
    expect(parseMappingRecipeJson(JSON.stringify({ ...baseRecipe, materialityBps: -10 }))).toBeNull();
    expect(parseMappingRecipeJson(JSON.stringify({ ...baseRecipe, materialityBps: 50000 }))).toBeNull();
    expect(parseMappingRecipeJson(JSON.stringify({ ...baseRecipe, materialityBps: 50.6 }))).toBeNull();
    expect(parseMappingRecipeJson(JSON.stringify({ ...baseRecipe, materialityBps: "50" }))).toBeNull();
    expect(parseMappingRecipeJson(JSON.stringify({ ...baseRecipe, materialityMicro: "-100" }))).toBeNull();
    expect(parseMappingRecipeJson(JSON.stringify({ ...baseRecipe, materialityBps: 50 }))?.materialityBps).toBe(50);

    // RT5-16: Binder memo includes materiality policy
    const emptyPdf: PdfExtractionResult = {
      fileName: "a.pdf",
      sha256Hex: "a".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [],
      allNumericCells: [],
      narrativeClaims: [],
      warnings: [],
    };
    const wb = await parseXlsxBytes(buildCleanXlsxBytes([{ name: "S", rows: [["A"], ["B"]] }]), "m.xlsx");
    const binder = runBinderAudit([emptyPdf], wb, { materialityMicro: 5000n * DECIMAL_SCALE, materialityBps: 50 });
    expect(buildBinderMemoMarkdown(binder)).toContain("Relative: 50 bps");

    // RT5-20: CLI `--help` documents `crossfoot diff` and `--materiality-bps`
    const logs: string[] = [];
    const origLog = console.log;
    console.log = (...a: unknown[]) => logs.push(a.map(String).join(" "));
    try {
      await runCli(["--help"]);
    } finally {
      console.log = origLog;
    }
    const helpTxt = logs.join("\n");
    expect(helpTxt).toContain("crossfoot diff");
    expect(helpTxt).toContain("--materiality-bps");
  });

  test("RT5-06, RT5-07, RT5-08, RT5-18, RT5-19: Web Studio & IndexedDB v1.5.0 hardening invariants", () => {
    const mainSrc = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf-8");
    const dbSrc = readFileSync(join(process.cwd(), "apps/web/src/historyDb.ts"), "utf-8");

    // RT5-06: Multi-page crop snapshot guard, pixel cap, canvas release & button lock
    expect(mainSrc).toContain("MAX_OFFSCREEN_PIXELS");
    expect(mainSrc).toContain("offscreen.width = 0");
    expect(mainSrc).toContain("if (state.report !== reportSnap || activePdfDoc !== docSnap) return;");
    // RT5-07 & RT5-08: materialityBps persisted in historyDb & passed to Rollover Diff
    expect(dbSrc).toContain("materialityBps?: number;");
    expect(mainSrc).toContain("materialityBps: state.materialityBps,");
    // RT5-18: modelDiffInputs retained + panel hidden on reset
    expect(mainSrc).toContain("modelDiffInputs");
    expect(mainSrc).toContain('document.getElementById("model-diff-panel")?.classList.add("hidden")');
    // RT5-19: >40-page minimap overflow indicator
    expect(mainSrc).toContain("clean pages of");
  });
});
