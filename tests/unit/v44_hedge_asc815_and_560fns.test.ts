import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  buildHedgeAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runHedgeAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportHedgeAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v4.4.0 — ASC 815 / IFRS 9 Derivatives & Hedge Accounting Engine, 22-Pillar Deal-Room & 560 Canonical Functions (+10 New)", () => {
  test("Institutional ASC 815 / IFRS 9 Hedge Audit verifies Dollar-Offset 80%-125% Corridor, Lesser-Of Cash Flow Split, AOCI Rollforward & Tax, Fair Value Basis, ASC 210-20 Netting, ASC 820 CVA/DVA, Notional Coverage, 22-Pillar Deal-Room & CLI", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[4-9]|[1-9]\d+)\.\d+\.\d+/);

    // 1. Clean 2-period ASC 815 Derivatives & Hedge Accounting Schedule
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "Hedge_ASC815",
        rows: [
          ["ASC 815 Derivatives & Hedge Accounting Schedule (USD in millions)", "FY 2024", "FY 2025"],
          ["Hedge Effectiveness & Notional Coverage", "", ""],
          ["Derivative Notional", 500, 500],
          ["Hedged Exposure", 500, 500],
          ["Hedge Ratio", { value: 1.0, styleIdx: 2 }, { value: 1.0, styleIdx: 2 }],
          ["Change in Fair Value of Hedging Instrument", 42, -55],
          ["Change in Fair Value of Hedged Item", -40, 50],
          ["Hedge Effectiveness Ratio", { value: 1.05, styleIdx: 2 }, { value: 1.10, styleIdx: 2 }],
          ["", "", ""],
          ["Cash Flow Hedge AOCI Rollforward", "", ""],
          ["Effective Portion (Recognized in OCI)", 40, -50],
          ["Ineffective Portion (Recognized in P&L)", 2, -5],
          ["Beginning AOCI (Hedge Reserve)", 10, 42],
          ["Reclassification to Earnings", -8, 12],
          ["Ending AOCI (Pre-Tax)", 42, 4],
          ["Tax Effect on AOCI", -10.5, -1],
          ["Ending AOCI (Hedge Reserve)", 31.5, 3],
          ["", "", ""],
          ["Fair Value Hedge Basis Adjustment", "", ""],
          ["Fair Value Hedge Derivative Gain/(Loss)", -18, 12],
          ["Hedged Item Fair Value Basis Adjustment", 17.5, -11.5],
          ["Net Fair Value Hedge P&L Impact", -0.5, 0.5],
          ["Hedged Debt Principal", 300, 300],
          ["Cumulative Fair Value Hedge Basis Adjustment", 17.5, 6],
          ["Hedged Debt Carrying Amount", 317.5, 306],
          ["", "", ""],
          ["Balance Sheet Netting & CVA/DVA", "", ""],
          ["Gross Derivative Assets", 80, 65],
          ["Gross Derivative Liabilities", 30, 45],
          ["Net Derivative Fair Value", 50, 20],
          ["Master Netting Offset", 20, 15],
          ["Cash Collateral Received", 10, 5],
          ["Net Derivative Assets", 50, 45],
          ["Pre-CVA Risk-Free MTM", 52, 22],
          ["Credit Valuation Adjustment (CVA)", -3, -3],
          ["Debit Valuation Adjustment (DVA)", 1, 1],
          ["Post-CVA/DVA Fair Value", 50, 20],
        ],
      },
    ]);
    // RT34-01: GAAP-compliant multi-period Pre-Tax-to-Net-of-Tax AOCI rollforward (`Beg 10 -> Pre-Tax End 42 -> FY25 Beg 42`) MUST PASS 100%!
    const cleanModel0 = await parseXlsxBytes(cleanBytes, "hedge_pretax_carry.xlsx");
    const rep0 = runHedgeAudit({ xlsxModel: cleanModel0 });
    expect(rep0.overallStatus).toBe("PASS");
    expect(rep0.failCount).toBe(0);
    expect(rep0.checks.some((c) => c.title.includes("Opening Carryforward (FY 2024 -> FY 2025)") && c.status === "PASS")).toBe(true);

    // Now clean consistent Net-of-Tax AOCI rollforward across FY 2024 -> FY 2025 (ZERO fails, ZERO warnings!)
    const alignedBytes = buildCleanXlsxBytes([
      {
        name: "Hedge_ASC815",
        rows: [
          ["ASC 815 Derivatives & Hedge Accounting Schedule (USD in millions)", "FY 2024", "FY 2025"],
          ["Hedge Effectiveness & Notional Coverage", "", ""],
          ["Derivative Notional", 500, 500],
          ["Hedged Exposure", 500, 500],
          ["Hedge Ratio", { value: 1.0, styleIdx: 2 }, { value: 1.0, styleIdx: 2 }],
          ["Change in Fair Value of Hedging Instrument", 42, -55],
          ["Change in Fair Value of Hedged Item", -40, 50],
          ["Hedge Effectiveness Ratio", { value: 1.05, styleIdx: 2 }, { value: 1.10, styleIdx: 2 }],
          ["", "", ""],
          ["Cash Flow Hedge AOCI Rollforward", "", ""],
          ["Effective Portion (Recognized in OCI)", 40, -50],
          ["Ineffective Portion (Recognized in P&L)", 2, -5],
          ["Beginning AOCI (Hedge Reserve)", 10, 42],
          ["Reclassification to Earnings", -8, 12],
          ["Ending AOCI (Hedge Reserve)", 42, 4],
          ["", "", ""],
          ["Fair Value Hedge Basis Adjustment", "", ""],
          ["Fair Value Hedge Derivative Gain/(Loss)", -18, 12],
          ["Hedged Item Fair Value Basis Adjustment", 17.5, -11.5],
          ["Net Fair Value Hedge P&L Impact", -0.5, 0.5],
          ["Hedged Debt Principal", 300, 300],
          ["Cumulative Fair Value Hedge Basis Adjustment", 17.5, 6],
          ["Hedged Debt Carrying Amount", 317.5, 306],
          ["", "", ""],
          ["Balance Sheet Netting & CVA/DVA", "", ""],
          ["Gross Derivative Assets", 80, 65],
          ["Gross Derivative Liabilities", 30, 45],
          ["Net Derivative Fair Value", 50, 20],
          ["Master Netting Offset", 20, 15],
          ["Cash Collateral Received", 10, 5],
          ["Net Derivative Assets", 50, 45],
          ["Pre-CVA Risk-Free MTM", 52, 22],
          ["Credit Valuation Adjustment (CVA)", -3, -3],
          ["Debit Valuation Adjustment (DVA)", 1, 1],
          ["Post-CVA/DVA Fair Value", 50, 20],
        ],
      },
    ]);
    const cleanModel = await parseXlsxBytes(alignedBytes, "hedge_clean.xlsx");
    const cleanRep = runHedgeAudit({ xlsxModel: cleanModel });
    expect(cleanRep.overallStatus).toBe("PASS");
    expect(cleanRep.failCount).toBe(0);
    expect(cleanRep.warningCount).toBe(0);
    expect(cleanRep.passCount).toBeGreaterThanOrEqual(20);
    expect(cleanRep.metrics.latestDerivNotional).toBeCloseTo(500e6, 2);
    expect(cleanRep.metrics.latestEffectivenessRatioPct).toBeCloseTo(1.10, 4);
    expect(cleanRep.metrics.latestEndAoci).toBeCloseTo(4e6, 2);

    // 22-Pillar IC Deal-Room integration & EXACT 100% normalized weights!
    const dr = runExecutiveDiligenceSuite({ xlsxModel: cleanModel });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(22);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const hdgPillar = dr.pillars.find((p) => p.id === "HEDGE_ASC815");
    expect(hdgPillar).toBeDefined();
    expect(hdgPillar!.status).toBe("PASS");
    expect(hdgPillar!.score).toBe(100);

    // XLSX export with live =COUNTIF & Markdown Memo
    const expBytes = exportHedgeAuditXlsx(cleanRep, { clientName: "Apex Treasury Corp" });
    const expModel = await parseXlsxBytes(expBytes, "exp_hdg.xlsx");
    expect(expModel.sheets.map((s) => s.name)).toContain("_Crossfoot_Hedge_Audit");
    expect(expModel.sheets.map((s) => s.name)).toContain("_Crossfoot_Hedge_Schedule");
    expect(expModel.sheets[0]!.cells.get("B2")!.evaluatedValue).toBe(cleanRep.passCount);
    const memo = buildHedgeAuditMemoMarkdown(cleanRep, { clientName: "Apex Treasury Corp" });
    expect(memo).toContain("ASC 815");
    expect(memo).toContain("Apex Treasury Corp");

    // 2. Broken Hedge Schedule: Bright-Line 135% Failure + Lesser-Of OCI Violation + Over-Hedging Warning + CVA Break
    const brokenBytes = buildCleanXlsxBytes([
      {
        name: "Hedge_Broken",
        rows: [
          ["IAS 39 / IFRS 9 Derivatives & Hedge Test (EUR in millions)", "FY 2025"],
          ["Derivative Notional", 120],
          ["Hedged Exposure", 100],
          ["Hedge Ratio", { value: 1.20, styleIdx: 2 }],
          ["Change in Fair Value of Hedging Instrument", 135],
          ["Change in Fair Value of Hedged Item", -100],
          ["Hedge Effectiveness Ratio", { value: 1.35, styleIdx: 2 }],
          ["Effective Portion (Recognized in OCI)", 135], // Violates ASC 815-30-35-3 lesser-of (must be 100, with 35 to P&L!)
          ["Ineffective Portion (Recognized in P&L)", 0],
          ["Pre-CVA Risk-Free MTM", 50],
          ["Credit Valuation Adjustment (CVA)", -4],
          ["Post-CVA/DVA Fair Value", 54], // Added CVA instead of subtracting!
        ],
      },
    ]);
    const brokenModel = await parseXlsxBytes(brokenBytes, "hedge_broken.xlsx");
    const brokenRep = runHedgeAudit({ xlsxModel: brokenModel });
    expect(brokenRep.currency).toBe("EUR");
    expect(brokenRep.metrics.standardLabel).toBe("IFRS 9 / IAS 39");
    expect(brokenRep.overallStatus).toBe("FAIL");
    expect(brokenRep.checks.some((c) => c.title.includes("80%–125% Bright-Line Effectiveness Failure") && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.title.includes("Lesser-Of Effective OCI Violation") && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.title.includes("Ineffectiveness P&L Mismatch") && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.title.includes("Over-Hedging Watch") && c.status === "WARNING")).toBe(true);
    expect(brokenRep.checks.some((c) => c.title.includes("CVA/DVA Valuation Adjustment Break") && c.status === "FAIL")).toBe(true);

    // 3. CLI `crossfoot hedge` E2E
    const dir = mkdtempSync(join(tmpdir(), "cf-v44-hdg-"));
    try {
      const cleanPath = join(dir, "clean_hdg.xlsx");
      const brokenPath = join(dir, "broken_hdg.xlsx");
      const outXlsx = join(dir, "out_hdg.xlsx");
      const outMemo = join(dir, "out_hdg.md");
      writeFileSync(cleanPath, alignedBytes);
      writeFileSync(brokenPath, brokenBytes);

      const okCode = await runCli([
        "hedge",
        cleanPath,
        "--client",
        "Apex Treasury Corp",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(okCode).toBe(0);
      expect(readFileSync(outMemo, "utf8")).toContain("Apex Treasury Corp");
      const failCode = await runCli(["hedge", brokenPath, "--fail-on-red"]);
      expect(failCode).toBe(2);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("560 Canonical Institutional Excel, Sheets & ODF Functions (+10 New: LEGACY.NORMSDIST/NORMSINV/ZTEST/TDIST/FDIST/FINV/CHITEST/TTEST/FTEST & LOGNORMINV)", async () => {
    const wbBytes = buildCleanXlsxBytes([
      {
        name: "Stats560",
        rows: [
          ["Actual", "Expected", "S1", "S2"],
          [58, 45.35, 10, 12],
          [35, 47.65, 14, 18],
          [11, 17.56, 15, 22],
          [25, 18.44, 18, 25],
          [10, 16.09, 20, 29],
          [23, 16.91, 22, 31],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(wbBytes, "stats560.xlsx");
    const sheet = wb.sheets[0]!;
    const evalF = (f: string) =>
      evaluateFormula(f, {
        currentSheet: "Stats560",
        getCellValue: (_sh, col, row) => {
          const colLetter = String.fromCharCode(64 + col);
          const c = sheet.cells.get(`${colLetter}${row}`);
          if (!c) return { status: "OK" as const, value: null };
          const v = c.evaluatedValue ?? c.cachedValue ?? null;
          return { status: "OK" as const, value: typeof v === "number" || typeof v === "string" || typeof v === "boolean" ? v : null };
        },
      });

    // 1. LEGACY.NORMSDIST
    const r1 = evalF("=LEGACY.NORMSDIST(1.96)");
    expect(r1.status).toBe("OK");
    expect(Math.abs(Number(r1.value) - 0.9750021048517796)).toBeLessThan(1e-9);
    expect(evalF("=LEGACY.NORMSDIST(1.96, TRUE)").status).toBe("ERROR"); // strict 1-arg arity!

    // 2. LEGACY.NORMSINV
    const r2 = evalF("=LEGACY.NORMSINV(0.975)");
    expect(r2.status).toBe("OK");
    expect(Math.abs(Number(r2.value) - 1.959963984540054)).toBeLessThan(1e-7);

    // 3. LOGNORMINV
    const r3 = evalF("=LOGNORMINV(0.5, 2, 0.5)");
    expect(r3.status).toBe("OK");
    expect(Math.abs(Number(r3.value) - Math.exp(2))).toBeLessThan(1e-9);

    // 4. LEGACY.TDIST (1-tail & 2-tail)
    const r4a = evalF("=LEGACY.TDIST(2, 10, 1)");
    const r4b = evalF("=LEGACY.TDIST(2, 10, 2)");
    expect(r4a.status).toBe("OK");
    expect(r4b.status).toBe("OK");
    expect(Math.abs(Number(r4b.value) - 2 * Number(r4a.value))).toBeLessThan(1e-12);
    expect(Math.abs(Number(r4b.value) - 0.0733880347707406)).toBeLessThan(1e-9);

    // 5. LEGACY.FDIST (right-tail!)
    const r5 = evalF("=LEGACY.FDIST(2.5, 5, 10)");
    expect(r5.status).toBe("OK");
    expect(Math.abs(Number(r5.value) - 0.10200227664426875)).toBeLessThan(1e-9);

    // 6. LEGACY.FINV (right-tail inverse!)
    const r6 = evalF("=LEGACY.FINV(0.05, 5, 10)");
    expect(r6.status).toBe("OK");
    expect(Math.abs(Number(r6.value) - 3.3258345304130112)).toBeLessThan(1e-6);

    // 7. LEGACY.CHITEST
    const r7a = evalF("=LEGACY.CHITEST(A2:A7, B2:B7)");
    const r7b = evalF("=CHISQ.TEST(A2:A7, B2:B7)");
    expect(r7a.status).toBe("OK");
    expect(Math.abs(Number(r7a.value) - Number(r7b.value))).toBeLessThan(1e-12);

    // 8. LEGACY.TTEST
    const r8a = evalF("=LEGACY.TTEST(C2:C7, D2:D7, 2, 1)");
    const r8b = evalF("=T.TEST(C2:C7, D2:D7, 2, 1)");
    expect(r8a.status).toBe("OK");
    expect(Math.abs(Number(r8a.value) - Number(r8b.value))).toBeLessThan(1e-12);

    // 9. LEGACY.FTEST
    const r9a = evalF("=LEGACY.FTEST(C2:C7, D2:D7)");
    const r9b = evalF("=F.TEST(C2:C7, D2:D7)");
    expect(r9a.status).toBe("OK");
    expect(Math.abs(Number(r9a.value) - Number(r9b.value))).toBeLessThan(1e-12);

    // 10. LEGACY.ZTEST
    const r10a = evalF("=LEGACY.ZTEST(C2:C7, 15)");
    const r10b = evalF("=Z.TEST(C2:C7, 15)");
    expect(r10a.status).toBe("OK");
    expect(Math.abs(Number(r10a.value) - Number(r10b.value))).toBeLessThan(1e-12);
  });

  test("Web Studio v4.4.0 DOM & Strict CSP Invariants (#open-hedge-btn, #hedge-panel, 22 Pillars, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(html).toContain('id="open-hedge-btn"');
    expect(html).toContain('id="hedge-panel"');
    expect(html).toContain('id="hedge-summary-grid"');
    expect(html).toContain('id="hedge-checks-tbody"');
    expect(html).toMatch(/(?:2[2-9]|[3-9]\d) Pillars/);
    expect(html).toMatch(/Crossfoot v(?:4\.[4-9]|(?:[5-9]|[1-9]\d+)\.\d+)\.\d+/);
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
  });
});
