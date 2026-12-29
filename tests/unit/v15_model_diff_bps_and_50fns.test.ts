/**
 * Crossfoot v1.5.0 Test Suite — Excel-to-Excel Model Diff, Basis-Point Materiality,
 * 50 Financial Excel Functions (NPER/IPMT/PPMT/SLN/DDB/SYD/XNPV/XIRR/PERCENTILE.INC/RANK.EQ) & CLI `diff`.
 */

import { describe, expect, test } from "bun:test";
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import * as pdfjsLib from "pdfjs-dist/legacy/build/pdf.mjs";
import {
  buildExecutiveMemoMarkdown,
  buildModelDiffMarkdown,
  diffExcelModels,
  exportMappingRecipeJson,
  parseMappingRecipeJson,
  runCrossfootAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportModelDiffXlsx,
  parseXlsxBytes,
  prefixOoxmlFutureFunctions,
} from "../../packages/xlsx/src/index.ts";
import {
  extractPdfFinancials,
  generateSamplePackBinary,
  type PdfJsModuleLike,
} from "../../packages/pdf/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

const pdfjs = pdfjsLib as unknown as PdfJsModuleLike;

describe("Crossfoot v1.5.0 — Model Diff, bps Materiality, 50 Excel Functions & CLI diff", () => {
  test("Excel-to-Excel Model Diff catches FORMULA_HARDCODED, ERROR_INTRODUCED, ADDED/REMOVED sheets & exports live =COUNTIF Diff .xlsx", async () => {
    const v1Bytes = buildCleanXlsxBytes([
      {
        name: "P&L",
        rows: [
          ["Metric", "Q4 2025"],
          ["Total Revenue", 48250000],
          ["Cost of Revenue", 12500000],
          ["Gross Profit", { formula: "=B2-B3", cachedValue: 35750000 }],
          ["Operating Income", { formula: "=B4-26350000", cachedValue: 9400000 }],
        ],
      },
      {
        name: "OldSchedule",
        rows: [
          ["Line", "Amt"],
          ["Legacy Debt", 500000],
        ],
      },
    ]);
    const v2Bytes = buildCleanXlsxBytes([
      {
        name: "P&L",
        rows: [
          ["Metric", "Q4 2025"],
          ["Total Revenue", 48250000],
          ["Cost of Revenue", 12500000],
          // Live formula silently overwritten by hardcoded plug!
          ["Gross Profit", 36100000],
          // Newly introduced #DIV/0! error!
          ["Operating Income", { formula: "=B4/0" }],
        ],
      },
      {
        name: "NewSchedule",
        rows: [
          ["Line", "Amt"],
          ["Convertible Note", 2000000],
        ],
      },
    ]);

    const v1 = await parseXlsxBytes(v1Bytes, "Model_v1.xlsx");
    const v2 = await parseXlsxBytes(v2Bytes, "Model_v2.xlsx");
    const diff = diffExcelModels(v1, v2);

    expect(diff.summary.formulaHardcodedCount).toBe(1);
    expect(diff.summary.errorIntroducedCount).toBe(1);
    expect(diff.summary.sheetChangesCount).toBe(2);
    expect(diff.items.some((i) => i.kind === "FORMULA_HARDCODED" && i.severity === "RED")).toBe(true);
    expect(diff.items.some((i) => i.kind === "ERROR_INTRODUCED" && i.severity === "RED")).toBe(true);
    expect(diff.items.some((i) => i.kind === "REMOVED_SHEET" && i.sheet === "OldSchedule")).toBe(true);
    expect(diff.items.some((i) => i.kind === "ADDED_SHEET" && i.sheet === "NewSchedule")).toBe(true);

    const md = buildModelDiffMarkdown(diff);
    expect(md).toContain("FORMULA_HARDCODED");
    expect(md).toContain("ERROR_INTRODUCED");

    const diffXlsx = exportModelDiffXlsx(diff);
    const reloaded = await parseXlsxBytes(diffXlsx, "diff.xlsx");
    const sh = reloaded.sheets.find((s) => s.name === "_Crossfoot_Model_Diff")!;
    expect(sh).toBeDefined();
    expect(sh.cells.get("B2")!.formula).toContain("COUNTIF");
    expect(sh.cells.get("B2")!.evaluatedValue).toBe(diff.summary.redCount);
    expect(sh.cells.get("D2")!.evaluatedValue).toBe(1);
    expect(sh.cells.get("F2")!.evaluatedValue).toBe(1);
  });

  test("Relative basis-point materiality (materialityBps) downgrades sub-threshold breaks to IMMATERIAL_VARIANCE & round-trips in MappingRecipe", async () => {
    const pack = await generateSamplePackBinary("meridian-board-pack");
    const pdf = await extractPdfFinancials(pack.pdfBytes, pdfjs, { fileName: pack.pdfFileName });
    const xlsx = await parseXlsxBytes(pack.xlsxBytes, pack.xlsxFileName);

    const exactRep = runCrossfootAudit(pdf, xlsx, { materialityBps: 0 });
    const relaxedRep = runCrossfootAudit(pdf, xlsx, { materialityBps: 500 }); // 5.00%
    expect(relaxedRep.materialityBps).toBe(500);
    expect(relaxedRep.summary.redBreaks).toBeLessThanOrEqual(exactRep.summary.redBreaks);

    const memo = buildExecutiveMemoMarkdown(relaxedRep);
    expect(memo).toContain("(500 bps)");

    const recipeJson = exportMappingRecipeJson({
      schemaVersion: "crossfoot.recipe.v1",
      name: "BPS Policy Recipe",
      createdAtIso: new Date().toISOString(),
      roundingMode: "half-away-from-zero",
      materialityMicro: 0n,
      materialityBps: 75,
      entries: [],
    });
    const parsedRecipe = parseMappingRecipeJson(recipeJson);
    expect(parsedRecipe?.materialityBps).toBe(75);
  });

  test("ECMA-376 _xlfn. prefixes for PERCENTILE.INC & RANK.EQ + Headless CLI `crossfoot diff` end-to-end", async () => {
    expect(prefixOoxmlFutureFunctions("PERCENTILE.INC(A1:A5,0.5)")).toBe("_xlfn.PERCENTILE.INC(A1:A5,0.5)");
    expect(prefixOoxmlFutureFunctions("RANK.EQ(10,A1:A5,0)")).toBe("_xlfn.RANK.EQ(10,A1:A5,0)");

    const dir = mkdtempSync(join(tmpdir(), "cf-cli-diff-"));
    try {
      const v1Path = join(dir, "v1.xlsx");
      const v2Path = join(dir, "v2.xlsx");
      const outXlsx = join(dir, "diff.xlsx");
      const outMemo = join(dir, "diff.md");
      writeFileSync(
        v1Path,
        buildCleanXlsxBytes([
          { name: "P&L", rows: [["Metric", "Val"], ["Rev", 1000], ["Total", { formula: "=B2*2", cachedValue: 2000 }]] },
        ]),
      );
      writeFileSync(
        v2Path,
        buildCleanXlsxBytes([
          { name: "P&L", rows: [["Metric", "Val"], ["Rev", 1000], ["Total", 2500]] }, // FORMULA_HARDCODED!
        ]),
      );

      const logs: string[] = [];
      const origLog = console.log;
      console.log = (...a: unknown[]) => logs.push(a.map(String).join(" "));
      let code = 0;
      try {
        code = await runCli([
          "diff",
          v1Path,
          v2Path,
          "--materiality-bps",
          "50",
          "--out-xlsx",
          outXlsx,
          "--out-memo",
          outMemo,
          "--fail-on-red",
          "--json",
        ]);
      } finally {
        console.log = origLog;
      }

      expect(code).toBe(2);
      expect(existsSync(outXlsx)).toBe(true);
      expect(existsSync(outMemo)).toBe(true);
      const parsed = JSON.parse(logs.join("\n")) as { summary: { formulaHardcodedCount: number } };
      expect(parsed.summary.formulaHardcodedCount).toBe(1);
      expect(readFileSync(outMemo, "utf-8")).toContain("FORMULA_HARDCODED");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
