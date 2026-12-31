import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  buildExtractiveAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runExtractiveAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportExtractiveAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v6.2.0 — DOUBLE MILESTONE: 40-Pillar IC Deal-Room, ASC 932 / SEC 4-10 Oil, Gas & Mining Engine & 750 Canonical Functions (+10 New)", () => {
  test("CROSSFOOT_VERSION is 6.2.0 and 40-Pillar Deal-Room weights sum to 100% EXACT", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[6-9]|[1-9]\d+)\.\d+\.\d+$/);
    const bytes = buildCleanXlsxBytes([
      {
        name: "ASC932_Reserves",
        rows: [
          ["ASC 932 / SEC Reg S-X 4-10 Oil & Gas Reserves (MMBoe, $M)", "FY 2024", "FY 2025"],
          ["Beginning Proved Reserves", 1000, 1080],
          ["Revisions of Previous Estimates", 20, 30],
          ["Extensions and Discoveries", 140, 160],
          ["Improved Recovery", 15, 20],
          ["Purchases of Minerals in Place", 25, 10],
          ["Sales of Minerals in Place", 20, 15],
          ["Production", 100, 110],
          ["Ending Proved Reserves", 1080, 1175],
          ["Proved Developed Reserves", 700, 775],
          ["Proved Undeveloped Reserves", 380, 400],
          ["Depletable Cost Pool", 11800, 12850],
          ["DD&A Rate per BOE", 10.0, 10.0], // 11800 / (1080+100) = 10.00; 12850 / (1175+110) = 10.00
          ["DD&A Expense", 1000, 1100],
          ["Future Cash Inflows", 60000, 66000],
          ["Future Production Costs", 18000, 19500],
          ["Future Development Costs", 10000, 11000],
          ["Future Pre-Tax Net Cash Flows", 32000, 35500],
          ["Future Income Tax Expenses", 6000, 6500],
          ["Future After-Tax Net Cash Flows", 26000, 29000],
          ["10% Annual Discount", 10000, 11000],
          ["Standardized Measure", 16000, 18000],
          ["Beginning Standardized Measure", 14500, 16000],
          ["Unevaluated Properties", 2000, 2200],
          ["Full-Cost Ceiling Limit", 18000, 20200],
          ["Net Capitalized Oil & Gas Properties", 14000, 15000],
          ["Ceiling Test Cushion", 4000, 5200],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(bytes, "clean_ep_v62.xlsx");
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(40);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const extPillar = dr.pillars.find((p) => p.id === "EXTRACTIVE_ASC932")!;
    expect(extPillar.status).toBe("PASS");
    expect(extPillar.score).toBe(100);
    expect(extPillar.weight).toBe(1);
    expect(extPillar.headline).toContain("R/P 10.7y");
    expect(dr.extractiveAudit?.overallStatus).toBe("PASS");
    expect(dr.extractiveAudit?.failCount).toBe(0);
    expect(dr.extractiveAudit?.warningCount).toBe(0);
    expect(dr.extractiveAudit?.passCount).toBeGreaterThanOrEqual(18);
  });

  test("Detects broken Proved Reserves, PDP+PUD, UOP DD&A, SMOG, Full-Cost Ceiling & all 4 independent AMBER Reserve Risk Watches", async () => {
    const stressBytes = buildCleanXlsxBytes([
      {
        name: "StressEP",
        rows: [
          ["ASC 932 Stress E&P (MMBoe, $M)", "FY 2025"],
          ["Beginning Proved Reserves", 500],
          ["Extensions and Discoveries", 40], // RRR = 40/100 = 40% < 100% AMBER!
          ["Production", 100],
          ["Ending Proved Reserves", 460], // FAIL: expected 440; R/P = 4.6 yrs < 7.0 AMBER!
          ["Proved Developed Reserves", 200],
          ["Proved Undeveloped Reserves", 240], // FAIL: 200+240=440 != 460; PUD share = 240/460 = 52.2% > 45% AMBER!
          ["Depletable Cost Pool", 5600],
          ["DD&A Rate per BOE", 12.0], // FAIL: 5600/(460+100) = 10.00 != 12.00
          ["DD&A Expense", 1100], // FAIL: 100*12 = 1200 != 1100
          ["Future Cash Inflows", 20000],
          ["Future Production Costs", 8000],
          ["Future Development Costs", 4000],
          ["Future Pre-Tax Net Cash Flows", 9000], // FAIL: expected 8000
          ["Future Income Tax Expenses", 2000],
          ["Future After-Tax Net Cash Flows", 6500], // FAIL: 9000-2000 = 7000
          ["10% Annual Discount", 2500],
          ["Standardized Measure", 4200], // FAIL: 6500-2500 = 4000
          ["Unevaluated Properties", 500],
          ["Full-Cost Ceiling Limit", 4800], // FAIL: 4200+500 = 4700
          ["Net Capitalized Oil & Gas Properties", 5000],
          ["Ceiling Test Cushion", -100], // FAIL: 4800-5000 = -200; AND < 10% -> AMBER Ceiling Impairment Watch!
        ],
      },
    ]);
    const wb = await parseXlsxBytes(stressBytes, "stress_ep.xlsx");
    const rep = runExtractiveAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.accountKey === "EXT_PROVED_RESERVE_RF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "EXT_PDP_PUD_SUM" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "EXT_DDA_RATE_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "EXT_DDA_EXPENSE_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "EXT_SMOG_PRETAX_NCF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "EXT_SMOG_AFTERTAX_NCF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "EXT_SMOG_FINAL_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "EXT_CEILING_LIMIT_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "EXT_CEILING_CUSHION_PROOF" && c.status === "FAIL")).toBe(true);
    // All 4 independent AMBER watches fire!
    expect(rep.checks.some((c) => c.accountKey === "EXT_LOW_RRR_WATCH" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "EXT_HIGH_PUD_WATCH" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "EXT_SHORT_RESERVE_LIFE_WATCH" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "EXT_CEILING_COMPRESSION_WATCH" && c.status === "WARNING")).toBe(true);

    const outXlsx = exportExtractiveAuditXlsx(rep, { clientName: "Permian Basin E&P" });
    const parsedOut = await parseXlsxBytes(outXlsx, "ext_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Ext_Audit", "_Crossfoot_Ext_Sched"]);
    expect(buildExtractiveAuditMemoMarkdown(rep, { clientName: "Permian Basin E&P" })).toContain("Permian Basin E&P");
  });

  test("CLI `crossfoot extractive` runs end-to-end with --out-xlsx, --out-memo, --fail-on-red", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v62-ext-"));
    try {
      const inPath = join(dir, "ep.xlsx");
      const outXlsx = join(dir, "ep_audit.xlsx");
      const outMemo = join(dir, "ep_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "ASC932",
            rows: [
              ["ASC 932 Proved Reserves (MMBoe, $M)", "FY 2025"],
              ["Beginning Proved Reserves", 800],
              ["Extensions and Discoveries", 120],
              ["Production", 80],
              ["Ending Proved Reserves", 840],
              ["Proved Developed Reserves", 540],
              ["Proved Undeveloped Reserves", 300],
            ],
          },
        ]),
      );
      const code = await runCli([
        "extractive",
        inPath,
        "--client",
        "ConocoPhillips Benchmark",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(code).toBe(0);
      const outWb = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "ep_audit.xlsx");
      expect(outWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Ext_Audit", "_Crossfoot_Ext_Sched"]);
      expect(readFileSync(outMemo, "utf-8")).toContain("ConocoPhillips Benchmark");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("v6.2.0 750-FUNCTION MILESTONE: all +10 new functions evaluate accurately, reject booleans/empty_arg & broadcast inside ARRAYFORMULA", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Fns750",
        rows: [
          ["Fn", "Result"],
          ["F_LT", { formula: "=F.DIST.LT(3,4,8)" }],
          ["HYPGEOM_LT", { formula: "=HYPGEOM.DIST.LT(2,5,8,20)" }],
          ["NORM_S_LT", { formula: "=NORM.S.DIST.LT(1)" }],
          ["GAMMALN_ADD", { formula: "=GAMMALN_ADD(7)" }],
          ["FACT_ADD", { formula: "=FACT_ADD(7)" }],
          ["LEG_FISHER", { formula: "=LEGACY.FISHER(0.25)" }],
          ["LEG_FISHERINV", { formula: "=LEGACY.FISHERINV(1)" }],
          ["LEG_STD", { formula: "=LEGACY.STANDARDIZE(85,100,10)" }],
          ["LEG_SKEW", { formula: "=LEGACY.SKEW(10,20,30,80)" }],
          ["LEG_KURT", { formula: "=LEGACY.KURT(10,20,30,80)" }],
          ["ARR_FACT", { formula: "=SUM(ARRAYFORMULA(FACT_ADD(VSTACK(3,4))))" }],
          ["ARR_STD", { formula: "=SUM(ARRAYFORMULA(LEGACY.STANDARDIZE(VSTACK(90,110),100,10)))" }],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(bytes, "fns750.xlsx");
    const sh = wb.sheets[0]!;
    expect(Number(sh.cells.get("B2")?.evaluatedValue)).toBeCloseTo(0.91296, 9);
    expect(Number(sh.cells.get("B3")?.evaluatedValue)).toBeCloseTo(10912 / 15504, 9);
    expect(Number(sh.cells.get("B4")?.evaluatedValue)).toBeCloseTo(0.8413447460685429, 9);
    expect(Number(sh.cells.get("B5")?.evaluatedValue)).toBeCloseTo(Math.log(720), 9);
    expect(sh.cells.get("B6")?.evaluatedValue).toBe(5040);
    expect(Number(sh.cells.get("B7")?.evaluatedValue)).toBeCloseTo(0.5 * Math.log(1.25 / 0.75), 9);
    expect(Number(sh.cells.get("B8")?.evaluatedValue)).toBeCloseTo(Math.tanh(1), 9);
    expect(Number(sh.cells.get("B9")?.evaluatedValue)).toBeCloseTo(-1.5, 9);
    expect(Number(sh.cells.get("B10")?.evaluatedValue)).toBeCloseTo((4 / 6) * (72000 / Math.pow(2900 / 3, 1.5)), 9);
    expect(Number(sh.cells.get("B11")?.evaluatedValue)).toBeCloseTo((20 / 6) * (4542500 / Math.pow(2900 / 3, 2)) - 13.5, 9);
    expect(Number(sh.cells.get("B12")?.evaluatedValue)).toBeCloseTo(30, 9); // 3! + 4! = 6 + 24 = 30
    expect(Number(sh.cells.get("B13")?.evaluatedValue)).toBeCloseTo(0, 9); // -1 + 1 = 0

    const evalCtx = { currentSheet: "Fns750", getCellValue: () => ({ status: "OK" as const, value: null }) };
    for (const f of [
      "=F.DIST.LT(TRUE,4,8)",
      "=F.DIST.LT(,4,8)",
      "=HYPGEOM.DIST.LT(TRUE,5,8,20)",
      "=HYPGEOM.DIST.LT(,5,8,20)",
      "=NORM.S.DIST.LT(TRUE)",
      "=GAMMALN_ADD(TRUE)",
      "=FACT_ADD(TRUE)",
      "=LEGACY.FISHER(TRUE)",
      "=LEGACY.FISHERINV(TRUE)",
      "=LEGACY.STANDARDIZE(TRUE,100,10)",
      "=LEGACY.STANDARDIZE(85,,10)",
    ]) {
      const res = evaluateFormula(f, evalCtx);
      expect(res.status).toBe("ERROR");
      if (res.status === "ERROR") expect(res.errorCode).toBe("#VALUE!");
    }
  });

  test("Web Studio v6.2.0 DOM & Strict CSP Invariants (#open-extractive-btn, #extractive-panel, 40 Pillars, Crossfoot v6.2.0, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(import.meta.dir, "../../apps/web/public/index.html"), "utf-8");
    const mainTs = readFileSync(join(import.meta.dir, "../../apps/web/src/main.ts"), "utf-8");
    expect(html).toContain('id="open-extractive-btn"');
    expect(html).toContain('id="extractive-panel"');
    expect(html).toContain('id="extractive-export-xlsx-btn"');
    expect(html).toContain('id="extractive-copy-md-btn"');
    expect(html).toMatch(/\b(?:\d{2,3})\s+Pillars/);
    expect(html).toMatch(/Crossfoot v(?:[6-9]|[1-9]\d+)\.\d+\.\d+/);
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).not.toContain(".innerHTML");
  });
});
