/**
 * Crossfoot v2.6.0 Unit Test Suite — 3-Statement Integrated Financial Model Audit Engine,
 * CLI `crossfoot model-audit`, 231 Institutional Excel Functions (T.DIST*, T.INV*, F.DIST*,
 * BETA.DIST, HYPGEOM.DIST, NEGBINOM.DIST, CONFIDENCE.T, GAMMA, PHI, GAUSS, SINH..ATANH,
 * COMBINA, PERMUTATIONA, BITAND/BITOR/BITXOR) & Web Studio v2.6.0 DOM/CSP Invariants.
 */

import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  buildModelAuditMarkdown,
  runThreeStatementModelAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportModelAuditXlsx,
  parseXlsxBytes,
  prefixOoxmlFutureFunctions,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

function makeCtx(cells: Record<string, string | number | boolean | null> = {}): EvalContext {
  return {
    currentSheet: "Sheet1",
    getCellValue: (_s, c, r) => {
      const col = String.fromCharCode(64 + c);
      const v = cells[`${col}${r}`];
      return { status: "OK", value: v === undefined ? null : v };
    },
  };
}

describe("Crossfoot v2.6.0 — 3-Statement Integrated Model Audit, CLI `model-audit` & 231 Excel Functions", () => {
  test("Clean 3-Statement Integrated Model passes all 6 identities (BS, CF, Cash Roll-Forward, BS↔CF Cash, P&L↔CF NI, Retained Earnings) & broken model triggers RED FAILs + CLI exit 2", async () => {
    // 1. Clean fully-integrated 3-sheet model (FY2024 -> FY2025)
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "Income Statement",
        rows: [
          ["Line Item", "FY2024", "FY2025"],
          ["Revenue", 100_000, 120_000],
          ["Net Income", 15_000, 22_000],
        ],
      },
      {
        name: "Balance Sheet",
        rows: [
          ["Line Item", "FY2024", "FY2025"],
          ["Cash and Cash Equivalents", { formula: "='Cash Flow'!B7", cachedValue: 30_000 }, { formula: "='Cash Flow'!C7", cachedValue: 45_000 }],
          ["Other Assets", 70_000, 75_000],
          ["Total Assets", { formula: "=B2+B3", cachedValue: 100_000 }, { formula: "=C2+C3", cachedValue: 120_000 }],
          ["Total Liabilities", 40_000, 40_000],
          ["Retained Earnings", 60_000, { formula: "=B6+'Income Statement'!C3+'Cash Flow'!C5", cachedValue: 80_000 }],
          ["Total Equity", { formula: "=B6", cachedValue: 60_000 }, { formula: "=C6", cachedValue: 80_000 }],
        ],
      },
      {
        name: "Cash Flow",
        rows: [
          ["Line Item", "FY2024", "FY2025"],
          ["Net Income", { formula: "='Income Statement'!B3", cachedValue: 15_000 }, { formula: "='Income Statement'!C3", cachedValue: 22_000 }],
          ["Operating Cash Flow", 20_000, 27_000],
          ["Investing Cash Flow", -10_000, -10_000],
          ["Dividends Paid", 0, -2_000],
          ["Financing Cash Flow", 0, -2_000],
          ["Ending Cash", 30_000, { formula: "=B7+C8", cachedValue: 45_000 }],
          ["Net Change in Cash", { formula: "=B3+B4+B6", cachedValue: 10_000 }, { formula: "=C3+C4+C6", cachedValue: 15_000 }],
          ["Beginning Cash", 20_000, { formula: "=B7", cachedValue: 30_000 }],
        ],
      },
    ]);
    const cleanWb = await parseXlsxBytes(cleanBytes, "Integrated_3Stmt.xlsx");
    const cleanAudit = runThreeStatementModelAudit(cleanWb);

    expect(cleanAudit.overallStatus).toBe("INTEGRATED_PASS");
    expect(cleanAudit.failCount).toBe(0);
    expect(cleanAudit.warningCount).toBe(0);
    expect(cleanAudit.passCount).toBeGreaterThanOrEqual(11);
    expect(cleanAudit.checks.some((c) => c.kind === "BS_BALANCE_IDENTITY" && c.status === "PASS")).toBe(true);
    expect(cleanAudit.checks.some((c) => c.kind === "CF_STATEMENT_IDENTITY" && c.status === "PASS")).toBe(true);
    expect(cleanAudit.checks.some((c) => c.kind === "CF_CASH_ROLLFORWARD" && c.status === "PASS")).toBe(true);
    expect(cleanAudit.checks.some((c) => c.kind === "CROSS_STMT_CASH_TIE" && c.status === "PASS")).toBe(true);
    expect(cleanAudit.checks.some((c) => c.kind === "CROSS_STMT_NET_INCOME_TIE" && c.status === "PASS")).toBe(true);
    expect(cleanAudit.checks.some((c) => c.kind === "RETAINED_EARNINGS_ROLLFORWARD" && c.status === "PASS")).toBe(true);

    // 2. Broken 3-statement model with unbalanced BS, broken Cash link, broken NI link & broken Retained Earnings!
    const brokenBytes = buildCleanXlsxBytes([
      {
        name: "Income Statement",
        rows: [
          ["Line Item", "FY2024", "FY2025"],
          ["Net Income", 15_000, 22_000],
        ],
      },
      {
        name: "Balance Sheet",
        rows: [
          ["Line Item", "FY2024", "FY2025"],
          ["Cash and Cash Equivalents", 30_000, 49_999], // broken link vs CF Ending Cash 45,000!
          ["Total Assets", 100_000, 125_000], // unbalanced vs L+E = 120,000!
          ["Total Liabilities", 40_000, 40_000],
          ["Retained Earnings", 60_000, 75_000], // misses $5,000 of RE roll-forward!
          ["Total Equity", 60_000, 80_000],
        ],
      },
      {
        name: "Cash Flow",
        rows: [
          ["Line Item", "FY2024", "FY2025"],
          ["Net Income", 15_000, 19_000], // broken link vs IS Net Income 22,000!
          ["Operating Cash Flow", 20_000, 27_000],
          ["Investing Cash Flow", -10_000, -10_000],
          ["Financing Cash Flow", 0, -2_000],
          ["Net Change in Cash", 10_000, 15_000],
          ["Beginning Cash", 20_000, 30_000],
          ["Ending Cash", 30_000, 45_000],
        ],
      },
    ]);
    const brokenWb = await parseXlsxBytes(brokenBytes, "Broken_3Stmt.xlsx");
    const brokenAudit = runThreeStatementModelAudit(brokenWb);

    expect(brokenAudit.overallStatus).toBe("BROKEN_LINKS");
    expect(brokenAudit.failCount).toBeGreaterThanOrEqual(4);
    expect(brokenAudit.checks.some((c) => c.kind === "BS_BALANCE_IDENTITY" && c.status === "FAIL")).toBe(true);
    expect(brokenAudit.checks.some((c) => c.kind === "CROSS_STMT_CASH_TIE" && c.status === "FAIL")).toBe(true);
    expect(brokenAudit.checks.some((c) => c.kind === "CROSS_STMT_NET_INCOME_TIE" && c.status === "FAIL")).toBe(true);
    expect(brokenAudit.checks.some((c) => c.kind === "RETAINED_EARNINGS_ROLLFORWARD" && c.status === "FAIL")).toBe(true);
    // Also warns on hardcoded FY2024 links!
    expect(brokenAudit.checks.some((c) => c.kind === "HARDCODED_LINK_WARNING")).toBe(true);

    // Export live =COUNTIF Model Audit .xlsx + Markdown memo + CLI `model-audit --fail-on-red` exits 2!
    const outXlsxBytes = exportModelAuditXlsx(brokenAudit, { clientName: "Acme Corp" });
    const parsedOut = await parseXlsxBytes(outXlsxBytes, "model_audit.xlsx");
    expect(parsedOut.sheets[0]!.name).toBe("_Crossfoot_ModelAudit");
    expect(Number(parsedOut.sheets[0]!.cells.get("D2")!.evaluatedValue)).toBe(brokenAudit.failCount);

    const md = buildModelAuditMarkdown(brokenAudit, { clientName: "Acme Corp" });
    expect(md).toContain("BROKEN_LINKS");

    const dir = mkdtempSync(join(tmpdir(), "cf-ma-cli-"));
    try {
      const inPath = join(dir, "broken.xlsx");
      const outXlsx = join(dir, "ma.xlsx");
      const outMemo = join(dir, "ma.md");
      writeFileSync(inPath, brokenBytes);
      const code = await runCli(["model-audit", inPath, "--out-xlsx", outXlsx, "--out-memo", outMemo, "--fail-on-red"]);
      expect(code).toBe(2);
      expect(readFileSync(outMemo, "utf-8")).toContain("BROKEN_LINKS");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("25 new v2.6.0 Excel functions: T.DIST*/T.INV*, F.DIST*, BETA.DIST, HYPGEOM.DIST, NEGBINOM.DIST, CONFIDENCE.T, GAMMA, PHI, GAUSS, Hyperbolics, COMBINA, PERMUTATIONA & 48-bit Bitwise", () => {
    const ctx = makeCtx();

    // _xlfn. future function prefixes
    expect(prefixOoxmlFutureFunctions("T.INV.2T(0.05,10)+F.DIST.RT(3,2,2)+BITAND(13,25)+SINH(1)")).toBe(
      "_xlfn.T.INV.2T(0.05,10)+_xlfn.F.DIST.RT(3,2,2)+_xlfn.BITAND(13,25)+SINH(1)",
    );

    // GAMMA reflection formula for negative non-integers + pole errors
    const gNeg = evaluateFormula("=GAMMA(-0.5)", ctx);
    expect(gNeg.status === "OK" && Math.abs(Number(gNeg.value) - -2 * Math.sqrt(Math.PI))).toBeLessThan(1e-12);
    expect(evaluateFormula("=GAMMA(-2)", ctx)).toMatchObject({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=GAMMA(0)", ctx)).toMatchObject({ status: "ERROR", errorCode: "#NUM!" });

    // PHI & GAUSS small-z cancellation-free
    const gSmall = evaluateFormula("=GAUSS(1E-6)", ctx);
    expect(gSmall.status === "OK" && Math.abs(Number(gSmall.value) - 1e-6 / Math.sqrt(2 * Math.PI))).toBeLessThan(1e-16);

    // Student's t exact roundtrip across small & large df
    for (const df of [1, 2, 5, 10, 30, 200]) {
      const tCrit = evaluateFormula(`=T.INV(0.975,${df})`, ctx);
      expect(tCrit.status).toBe("OK");
      const pBack = evaluateFormula(`=T.DIST(${tCrit.value},${df},TRUE)`, ctx);
      expect(pBack.status === "OK" && Math.abs(Number(pBack.value) - 0.975)).toBeLessThan(1e-11);
    }
    expect(evaluateFormula("=CONFIDENCE.T(0.05,2,1)", ctx)).toMatchObject({ status: "ERROR", errorCode: "#DIV/0!" });

    // F.DIST & F.DIST.RT exact complementarity
    const fL = evaluateFormula("=F.DIST(2.5,5,12,TRUE)", ctx);
    const fR = evaluateFormula("=F.DIST.RT(2.5,5,12)", ctx);
    expect(fL.status === "OK" && fR.status === "OK").toBe(true);
    expect(Math.abs(Number(fL.value) + Number(fR.value) - 1)).toBeLessThan(1e-12);

    // BETA.DIST custom [A, B] bounds
    const bCustom = evaluateFormula("=BETA.DIST(15,2,2,TRUE,10,20)", ctx);
    expect(bCustom.status === "OK" && Math.abs(Number(bCustom.value) - 0.5)).toBeLessThan(1e-12);

    // HYPGEOM.DIST & NEGBINOM.DIST (O(1) large f CDF!)
    const hyp = evaluateFormula("=HYPGEOM.DIST(2,4,8,20,TRUE)", ctx);
    expect(hyp.status === "OK" && Number(hyp.value)).toBeGreaterThan(0.8);
    const nbLarge = evaluateFormula("=NEGBINOM.DIST(50000,50000,0.5,TRUE)", ctx);
    expect(nbLarge.status === "OK" && Math.abs(Number(nbLarge.value) - 0.5)).toBeLessThan(0.01);

    // 48-bit Bitwise precision (exceeds 32-bit JS bitwise operators!)
    const big48 = evaluateFormula("=BITOR(1099511627776,1)", ctx); // 2^40 | 1
    expect(big48).toMatchObject({ status: "OK", value: 1099511627777 });
    expect(evaluateFormula("=BITAND(-1,5)", ctx)).toMatchObject({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=ACOSH(0.5)", ctx)).toMatchObject({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=ATANH(1)", ctx)).toMatchObject({ status: "ERROR", errorCode: "#NUM!" });
  });

  test("Web Studio v2.6.0 DOM & Strict CSP Invariants (#model-audit-panel, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(import.meta.dir, "../../apps/web/public/index.html"), "utf-8");
    const mainTs = readFileSync(join(import.meta.dir, "../../apps/web/src/main.ts"), "utf-8");

    expect(html).toContain("Crossfoot v2.6.0");
    expect(html).toContain('id="open-model-audit-btn"');
    expect(html).toContain('id="model-audit-panel"');
    expect(html).toContain('id="model-audit-tbody"');
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
  });
});
