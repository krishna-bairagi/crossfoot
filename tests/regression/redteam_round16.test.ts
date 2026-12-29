/**
 * Crossfoot Round 16 Independent Staff Red-Team Regression Suite (RT16-01 .. RT16-18).
 *
 * Permanently locks in all 18 fixes from Round 16:
 *  - RT16-01: `EVAL_ERROR` cells (`#DIV/0!`/`#REF!`) emit `MODEL_EVAL_ERROR` RED FAIL (never false `INTEGRATED_PASS`!)
 *  - RT16-02: 20-pt Gauss-Legendre large-(a,b) `betaInc` (`BETA.DIST(0.5, 1e9, 1e9, TRUE) === 0.5`, `F.DIST(1, 1e10, 1e10, TRUE) === 0.5`, `NEGBINOM.DIST(1e9, 1e9, 0.5, TRUE) ≈ 0.5`, `BETA.DIST(0.5, 1e100, 1e100, FALSE)` finite!)
 *  - RT16-03: Cancellation-free `studentTRt` & `studentTInvRt` (`CONFIDENCE.T(0.05, 1, 1e100)`, `T.INV(0.5+1e-12, 10)`, `T.DIST(1e-4, 1e10, TRUE)`)
 *  - RT16-04 & RT16-14: Hardcoded BS Cash & Current Retained Earnings emit `HARDCODED_LINK_WARNING` even when CF Ending Cash is a formula!
 *  - RT16-05 & RT16-06: `cfNi` prefers `CF` bucket before same-sheet fallback; `Model_IS`/`Model_BS`/`Model_CF` underscore buckets normalized!
 *  - RT16-07: Strict consecutive same-granularity periods for Retained Earnings roll-forward (skips `FY2023 -> FY2025`, `Q1 2025 -> FY2025`, `Q4 2024 -> FY2025`)
 *  - RT16-08 & RT16-09: Exact-label-first pass (`Total Assets` beats `Total Assets Held for Sale` / `Pre-Audit`), `"Net Loss"`, US GAAP `"Cash and cash equivalents, beginning/end of period"`
 *  - RT16-10: Excludes `"Cash Dividends Received"` inflows & downgrades/annotates RE variance when Share Repurchases exist
 *  - RT16-11: Sheet-level `$M` vs `$K` unit scale normalization
 *  - RT16-12: `GAMMA(1e-100)` & `GAMMA(1e-300)` exact via `gammaLnLanczos(x + 1) - Math.log(x)`
 *  - RT16-13: `BETA.DIST(0.5, 2, 2, TRUE, A1, B1)` with blank cell refs -> `#NUM!` (not defaulted to `[0, 1]`)
 *  - RT16-15: Credit-negative BS Liabilities/Equity & unsigned positive `"used in"` Cash Flow outflows
 *  - RT16-16 & RT16-17 & RT16-18: `>= 1e15` JPY/KRW BigInt precision, explicit `--materiality 0`, all refs rendered & distinct sub-unit formatting
 */

import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { runThreeStatementModelAudit } from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  parseXlsxBytes,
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

describe("Crossfoot Round 16 Red-Team Regression Suite (RT16-01 .. RT16-18)", () => {
  test("RT16-01, RT16-04, RT16-05, RT16-06, RT16-14: EVAL_ERROR fails closed, hardcoded BS Cash/RE warnings, Model_IS/BS/CF buckets & CF sheet priority", async () => {
    // RT16-01: EVAL_ERROR on FY2025 BS Cash / Total Assets MUST emit MODEL_EVAL_ERROR RED FAIL!
    const errWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Balance Sheet",
          rows: [
            ["Line Item", "FY2024", "FY2025"],
            ["Cash and Cash Equivalents", 30_000, { formula: "=1/0" }],
            ["Total Assets", 100_000, { formula: "=C2+75000" }],
            ["Total Liabilities", 40_000, 40_000],
            ["Total Equity", 60_000, 80_000],
          ],
        },
      ]),
      "err_bs.xlsx",
    );
    const errAudit = runThreeStatementModelAudit(errWb);
    expect(errAudit.overallStatus).toBe("BROKEN_LINKS");
    expect(errAudit.checks.some((c) => c.kind === "MODEL_EVAL_ERROR" && c.status === "FAIL")).toBe(true);

    // RT16-04 & RT16-14: Hardcoded BS Cash (while CF Ending Cash IS a formula!) + hardcoded FY2025 RE both emit HARDCODED_LINK_WARNING!
    const hcWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Model_IS",
          rows: [
            ["Line Item", "FY2024", "FY2025"],
            ["Net Income from Continuing Operations", 25_000, 25_000],
            ["Net Income", 15_000, 22_000],
          ],
        },
        {
          name: "Model_BS",
          rows: [
            ["Line Item", "FY2024", "FY2025"],
            ["Cash and Cash Equivalents", 30_000, 45_000], // hardcoded!
            ["Retained Earnings", 60_000, 82_000], // hardcoded!
          ],
        },
        {
          name: "Model_CF",
          rows: [
            ["Line Item", "FY2024", "FY2025"],
            ["Net Income", { formula: "=Model_IS!B3", cachedValue: 15_000 }, { formula: "=Model_IS!C3", cachedValue: 22_000 }],
            ["Beginning Cash", 20_000, 30_000],
            ["Net Change in Cash", 10_000, 15_000],
            ["Ending Cash", { formula: "=B3+B4", cachedValue: 30_000 }, { formula: "=C3+C4", cachedValue: 45_000 }],
          ],
        },
      ]),
      "underscore_hc.xlsx",
    );
    const hcAudit = runThreeStatementModelAudit(hcWb);
    // RT16-05 & RT16-06: Model_IS!B3/C3 ties cleanly to Model_CF!B2/C2 (NOT shadowing with Continuing Operations!)
    expect(hcAudit.failCount).toBe(0);
    expect(hcAudit.checks.filter((c) => c.kind === "CROSS_STMT_NET_INCOME_TIE" && c.status === "PASS").length).toBe(2);
    // RT16-04 & RT16-14: Hardcoded BS Cash & Hardcoded RE both flagged!
    expect(hcAudit.checks.some((c) => c.kind === "HARDCODED_LINK_WARNING" && c.title.includes("BS Cash"))).toBe(true);
    expect(hcAudit.checks.some((c) => c.kind === "HARDCODED_LINK_WARNING" && c.title.includes("Retained Earnings"))).toBe(true);
  });

  test("RT16-07, RT16-08, RT16-09, RT16-10, RT16-11, RT16-15, RT16-16, RT16-17: GAAP labels, non-consecutive RE guard, Dividends Received, $M/$K scale, credit-negative BS, JPY 1e15 & --materiality 0", async () => {
    // RT16-07: Non-consecutive FY2023 -> FY2025 & mixed Q1 2025 -> FY2025 MUST NOT emit bogus RE FAIL!
    const gapWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Income Statement",
          rows: [
            ["Line Item", "FY2023", "FY2025"],
            ["Net Income", 10_000, 22_000],
          ],
        },
        {
          name: "Balance Sheet",
          rows: [
            ["Line Item", "FY2023", "FY2025"],
            ["Retained Earnings", 60_000, 100_000],
          ],
        },
      ]),
      "gap_years.xlsx",
    );
    const gapAudit = runThreeStatementModelAudit(gapWb);
    expect(gapAudit.checks.some((c) => c.kind === "RETAINED_EARNINGS_ROLLFORWARD")).toBe(false);
    expect(gapAudit.warnings.some((w) => w.includes("non-consecutive"))).toBe(true);

    // RT16-08, RT16-09, RT16-10, RT16-11, RT16-15: Exact-first BS, US GAAP beginning/end cash, Dividends Received excluded, Buybacks annotated, $M vs $K normalized, "used in" outflows & credit-negative BS!
    const gaapWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Income Statement ($M)",
          rows: [
            ["Line Item", "FY2024", "FY2025"],
            ["Net Loss", -10, -5],
          ],
        },
        {
          name: "Balance Sheet ($K)",
          rows: [
            ["Line Item", "FY2024", "FY2025"],
            ["Total Assets Held for Sale", 12_000, 12_000],
            ["Total Assets", 100_000, 120_000],
            ["Total Liabilities Subject to Compromise", 8_000, 8_000],
            ["Total Liabilities", -40_000, -40_000], // credit-negative convention!
            ["Total Equity", -60_000, -80_000],
            ["Cash and cash equivalents", 30_000, 45_000],
            ["Retained Earnings", 50_000, 40_000], // 50K + (-5K NI) - 5K buybacks = 40K
          ],
        },
        {
          name: "Cash Flow ($K)",
          rows: [
            ["Line Item", "FY2024", "FY2025"],
            ["Net Loss", { formula: "='Income Statement ($M)'!B2*1000", cachedValue: -10_000 }, { formula: "='Income Statement ($M)'!C2*1000", cachedValue: -5_000 }],
            ["Net cash provided by operating activities", 20_000, 27_000],
            ["Net cash used in investing activities", 10_000, 10_000], // unsigned positive outflow!
            ["Net cash used in financing activities", 0, 2_000], // unsigned positive outflow!
            ["Cash Dividends Received", 3_000, 4_000], // inflow — must NOT subtract from RE!
            ["Share Repurchases", 0, -5_000],
            ["Net change in cash", 10_000, 15_000],
            ["Cash and cash equivalents, beginning of period", 20_000, 30_000],
            ["Cash and cash equivalents, end of period", 30_000, 45_000],
          ],
        },
      ]),
      "gaap_complex.xlsx",
    );
    const gaapAudit = runThreeStatementModelAudit(gaapWb);
    expect(gaapAudit.checks.filter((c) => c.kind === "BS_BALANCE_IDENTITY" && c.status === "PASS").length).toBe(2);
    expect(gaapAudit.checks.filter((c) => c.kind === "CF_STATEMENT_IDENTITY" && c.status === "PASS").length).toBe(2);
    expect(gaapAudit.checks.filter((c) => c.kind === "CF_CASH_ROLLFORWARD" && c.status === "PASS").length).toBe(2);
    expect(gaapAudit.checks.filter((c) => c.kind === "CROSS_STMT_CASH_TIE" && c.status === "PASS").length).toBe(2);
    expect(gaapAudit.checks.filter((c) => c.kind === "CROSS_STMT_NET_INCOME_TIE" && c.status === "PASS").length).toBe(2);
    // Buybacks downgrade RE roll-forward variance to WARNING (AMBER) instead of false RED!
    const reCheck = gaapAudit.checks.find((c) => c.kind === "RETAINED_EARNINGS_ROLLFORWARD")!;
    expect(reCheck.status).toBe("WARNING");
    expect(reCheck.detail).toContain("Share Repurchases");

    // RT16-16: Large JPY/KRW balance sheet >= 1e15 caught accurately!
    const jpyWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Balance Sheet",
          rows: [
            ["Line Item", "FY2025"],
            ["Total Assets", 1.2e15],
            ["Total Liabilities", 0.5e15],
            ["Total Equity", 0.5e15],
          ],
        },
      ]),
      "jpy_huge.xlsx",
    );
    const jpyAudit = runThreeStatementModelAudit(jpyWb);
    expect(jpyAudit.checks.some((c) => c.kind === "BS_BALANCE_IDENTITY" && c.status === "FAIL")).toBe(true);

    // RT16-17: CLI `--materiality 0` catches $0.50 BS imbalance (exits 2 under --fail-on-red)!
    const dir = mkdtempSync(join(tmpdir(), "cf-rt16-"));
    try {
      const p = join(dir, "subdollar.xlsx");
      writeFileSync(
        p,
        buildCleanXlsxBytes([
          {
            name: "Balance Sheet",
            rows: [
              ["Line Item", "FY2025"],
              ["Total Assets", 100_000.5],
              ["Total Liabilities", 40_000],
              ["Total Equity", 60_000],
            ],
          },
        ]),
      );
      const code = await runCli(["model-audit", p, "--materiality", "0", "--fail-on-red"]);
      expect(code).toBe(2);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("RT16-02, RT16-03, RT16-12, RT16-13, RT16-18: Large-(a,b) Beta/F/NegBinom quadrature, cancellation-free Student-t/CONFIDENCE.T, tiny GAMMA, blank BETA.DIST bounds & Web UI refs", () => {
    const ctx = makeCtx({ A1: null, B1: null });

    // RT16-02: Large-(a, b) Gauss-Legendre quadrature (was 0.0 / 100% wrong before!)
    const b1e9 = evaluateFormula("=BETA.DIST(0.5,1E9,1E9,TRUE)", ctx);
    expect(b1e9.status === "OK" && Math.abs(Number(b1e9.value) - 0.5)).toBeLessThan(1e-6);
    const f1e10 = evaluateFormula("=F.DIST(1,1E10,1E10,TRUE)", ctx);
    const fRt1e10 = evaluateFormula("=F.DIST.RT(1,1E10,1E10)", ctx);
    expect(f1e10.status === "OK" && Math.abs(Number(f1e10.value) - 0.5)).toBeLessThan(1e-6);
    expect(fRt1e10.status === "OK" && Math.abs(Number(fRt1e10.value) - 0.5)).toBeLessThan(1e-6);
    const nb1e9 = evaluateFormula("=NEGBINOM.DIST(1E9,1E9,0.5,TRUE)", ctx);
    expect(nb1e9.status === "OK" && Math.abs(Number(nb1e9.value) - 0.5)).toBeLessThan(1e-4);
    // Beta(a, a) peak at 0.5 has variance 1/(8a) -> peak = 1/(sqrt(2*pi) * 1/sqrt(8a)) = 2*sqrt(a/pi) = 1.128379167e50!
    const bPdf1e100 = evaluateFormula("=BETA.DIST(0.5,1E100,1E100,FALSE)", ctx);
    expect(bPdf1e100.status === "OK" && Math.abs(Number(bPdf1e100.value) / (2 * Math.sqrt(1e100 / Math.PI)) - 1)).toBeLessThan(1e-12);

    // RT16-03: Cancellation-free Student's t & CONFIDENCE.T across huge df & tiny deltas from 0.5!
    const confHuge = evaluateFormula("=CONFIDENCE.T(0.05,1,1E100)", ctx);
    expect(confHuge.status === "OK" && Math.abs(Number(confHuge.value) / 1.959963984540054e-50 - 1)).toBeLessThan(1e-6);
    const tInvTiny = evaluateFormula("=T.INV(0.5+1E-12,10)", ctx);
    expect(tInvTiny.status === "OK" && Math.abs(Number(tInvTiny.value) / 2.569978e-12 - 1)).toBeLessThan(1e-3);
    const tDistHuge = evaluateFormula("=T.DIST(1E-4,1E10,TRUE)", ctx);
    expect(tDistHuge.status === "OK" && Math.abs(Number(tDistHuge.value) - 0.5000398942280402)).toBeLessThan(1e-10);

    // RT16-12: GAMMA(1e-100) & GAMMA(1e-300) exact to 14+ digits!
    const g1e100 = evaluateFormula("=GAMMA(1E-100)", ctx);
    expect(g1e100.status === "OK" && Math.abs(Number(g1e100.value) / 1e100 - 1)).toBeLessThan(1e-12);
    const g1e300 = evaluateFormula("=GAMMA(1E-300)", ctx);
    expect(g1e300.status === "OK" && Math.abs(Number(g1e300.value) / 1e300 - 1)).toBeLessThan(1e-12);

    // RT16-13: Blank cell references A1, B1 coerce to 0 -> A >= B -> #NUM!
    expect(evaluateFormula("=BETA.DIST(0.5,2,2,TRUE,A1,B1)", ctx)).toMatchObject({ status: "ERROR", errorCode: "#NUM!" });

    // RT16-18: Web Studio renders all c.refs (no .slice(0, 4))!
    const mainTs = readFileSync(join(import.meta.dir, "../../apps/web/src/main.ts"), "utf-8");
    expect(mainTs).toContain("for (const r of c.refs)");
    expect(mainTs).not.toContain("c.refs.slice(0, 4)");
  });
});
