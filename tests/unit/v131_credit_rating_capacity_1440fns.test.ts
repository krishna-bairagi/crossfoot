/**
 * Crossfoot v13.1.0 — 1,440 CANONICAL FUNCTIONS! (100-Pillar IC Deal-Room [100×1%=100%])
 * Platform Super-Engine #9: Institutional Credit Rating, Debt Capacity,
 * Maintenance Covenant Headroom & Maturity Wall Stress Matrix Audit Engine
 * + 10 Brand-New ODF/Calc `*_ADD` Right-Tail, Range & Workday Intl Handlers!
 */

import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  renderCreditRatingCapacityMarkdown,
  runCreditRatingCapacityAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportCreditRatingCapacityAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

function buildCleanCreditWorkbook() {
  // Clean BBB/BB-tier Borrower Credit Profile ($ in millions)
  // LTM EBITDA = $250M, Total Debt = $750M, 1L Debt = $500M, Cash = $125M -> Net Debt = $625M
  // Gross Lev = 3.00x, Net Lev = 2.50x (Max Net Lev Cov = 4.50x -> 44.4% EBITDA cushion!), 1L Lev = 2.00x (Max 1L = 3.50x)
  // Interest Expense = $45M -> Int Cov = 5.56x (Min Int Cov = 2.50x -> 55.0% cushion!), CapEx = $30M, Cash Taxes = $20M, Mandatory Amort = $15M
  // FCCR = (250 - 30 - 20) / (45 + 15) = 200 / 60 = 3.33x (Min FCCR = 1.25x)
  // FCF/Debt = (250 - 30 - 45 - 20) / 750 = 155 / 750 = 20.67%
  // Maturities: 2026=$50M, 2027=$75M (2-yr = 16.7% < 35%), 2028=$150M, 2029=$200M, 2030+=$275M -> Sum = $750M!
  return buildCleanXlsxBytes([
    {
      name: "Credit Profile",
      rows: [
        ["Vanguard Industrial — Credit Rating & Covenant Headroom Matrix ($ in millions)", "", ""],
        ["Credit Metric", "Actual", "Covenant Limit"],
        ["LTM EBITDA", 250, ""],
        ["Total Debt", 750, ""],
        ["First-Lien Debt", 500, ""],
        ["Unrestricted Cash", 125, ""],
        ["Net Debt", 625, ""],
        ["Cash Interest Expense", 45, ""],
        ["Maintenance CapEx", 30, ""],
        ["Cash Taxes", 20, ""],
        ["Mandatory Amortization", 15, ""],
        ["Total Liquidity", 225, ""],
        ["Minimum Liquidity Covenant", 75, ""],
        ["Total Gross Leverage", "3.00x", ""],
        ["Total Net Leverage", "2.50x", "4.50x"],
        ["First-Lien Leverage", "2.00x", "3.50x"],
        ["Interest Coverage", "5.56x", "2.50x"],
        ["Fixed Charge Coverage Ratio (FCCR)", "3.33x", "1.25x"],
        ["FCF / Total Debt", "20.7%", ""],
        ["Floating-Rate Debt %", "50.0%", ""],
        ["Debt Maturity Schedule", "", ""],
        ["2026", 50, ""],
        ["2027", 75, ""],
        ["2028", 150, ""],
        ["2029", 200, ""],
        ["2030+", 275, ""],
        ["Total Scheduled Maturities", 750, ""],
      ],
    },
  ]);
}

function buildDistressedCreditWorkbook() {
  // Distressed borrower: Net Debt mismatch, Gross Lev mismatch, COVENANT BREACH (Net Lev 6.5x > 5.0x max, Int Cov 1.25x < 2.0x min),
  // Maturity Wall break (Sum 600 != 650) + 66.7% 2-yr refinancing cliff + CCC Synthetic Rating!
  return buildCleanXlsxBytes([
    {
      name: "Credit Stress",
      rows: [
        ["Distressed Borrower Credit Profile ($ in millions)", "", ""],
        ["Credit Metric", "Actual", "Covenant Limit"],
        ["LTM EBITDA", 100, ""],
        ["Total Debt", 650, ""],
        ["Unrestricted Cash", 20, ""],
        ["Net Debt", 600, ""], // Should be 630!
        ["Cash Interest Expense", 80, ""],
        ["Total Gross Leverage", "5.50x", ""], // Should be 6.50x!
        ["Total Net Leverage", "6.30x", "5.00x"], // BREACH!
        ["Interest Coverage", "1.25x", "2.00x"], // BREACH!
        ["Debt Maturity Schedule", "", ""],
        ["2026", 300, ""],
        ["2027", 100, ""],
        ["2028", 200, ""], // Sum = 600 != 650 + 66.7% 2-yr wall + 50% peak year!
      ],
    },
  ]);
}

describe("Crossfoot v13.1.0 — 1,440 CANONICAL FUNCTIONS & Credit Rating / Debt Capacity / Covenant Headroom Engine", () => {
  test("clean BBB credit memo ties leverage, coverage, FCCR, covenant cushions, maturity wall & 2-tab live COUNTIF/SUM .xlsx", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^(?:1[3-9]|[2-9]\d)\.\d+\.\d+$/);
    const wb = await parseXlsxBytes(buildCleanCreditWorkbook(), "vanguard_credit.xlsx");
    const rep = runCreditRatingCapacityAudit({ xlsxModel: wb, sourceName: "vanguard_credit.xlsx" });

    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.metrics.creditScore).toBe(100);
    expect(rep.metrics.creditGrade).toBe("A+");
    expect(rep.metrics.syntheticRating).toBe("BBB");
    expect(rep.metrics.netLeverageX).toBeCloseTo(2.5, 4);
    expect(rep.metrics.incrementalDebtCapacity).toBeCloseTo(500_000_000, -2);
    expect(rep.maturities.length).toBe(5);

    const md = renderCreditRatingCapacityMarkdown(rep, { clientName: "Vanguard Industrial" });
    expect(md).toContain("Vanguard Industrial");
    expect(md).toContain("BBB");
    expect(md).toContain("## Scheduled Debt Maturity Wall");

    const xlsxBytes = exportCreditRatingCapacityAuditXlsx(rep, { clientName: "Vanguard Industrial" });
    const parsedOut = await parseXlsxBytes(xlsxBytes, "credit_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Credit_Audit", "_Crossfoot_Credit_Matrix"]);
    const auditSheet = parsedOut.sheets[0]!;
    expect(auditSheet.cells.get("B11")?.formula).toContain("=COUNTA(A17:");
    expect(auditSheet.cells.get("B12")?.formula).toContain('=COUNTIF(I17:');
    expect(Number(auditSheet.cells.get("B12")?.evaluatedValue)).toBe(rep.passCount);
    expect(Number(auditSheet.cells.get("B14")?.evaluatedValue)).toBe(0);
  });

  test("distressed credit profile catches Net Debt break, ratio inflation, covenant breaches, maturity wall footing, refi cliff & CCC tier", async () => {
    const repBad = runCreditRatingCapacityAudit({ xlsxModel: await parseXlsxBytes(buildDistressedCreditWorkbook(), "distressed.xlsx") });
    expect(repBad.overallStatus).toBe("FAIL");
    expect(repBad.metrics.syntheticRating).toBe("CCC");
    expect(repBad.checks.some((c) => c.kind === "CREDIT_LEVERAGE_AND_COVERAGE" && c.status === "FAIL")).toBe(true);
    expect(repBad.checks.some((c) => c.kind === "CREDIT_COVENANT_HEADROOM" && c.status === "FAIL")).toBe(true);
    expect(repBad.checks.some((c) => c.kind === "CREDIT_MATURITY_WALL" && c.status === "FAIL")).toBe(true);
    expect(repBad.checks.some((c) => c.kind === "CREDIT_MATURITY_WALL" && c.status === "WARNING")).toBe(true);
    expect(repBad.checks.some((c) => c.kind === "CREDIT_SYNTHETIC_RATING" && c.status === "WARNING")).toBe(true);
  });

  test("1,440 CANONICAL FUNCTIONS — all 10 new v13.1.0 *_ADD handlers + ARRAYFORMULA + strict guards + 1,440/1,440 unique oracle rows", () => {
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: () => ({ status: "OK" as const, value: 1 }),
    };
    expect(Number(evaluateFormula("=T.DIST.RT_ADD(1.85,14)", ctx).value)).toBeCloseTo(0.0427658181, 7);
    expect(Number(evaluateFormula("=F.DIST.RT_ADD(3.1,4,15)", ctx).value)).toBeCloseTo(0.0479105488, 7);
    expect(Number(evaluateFormula("=F.INV.RT_ADD(0.05,4,15)", ctx).value)).toBeCloseTo(3.0555682759, 7);
    expect(Number(evaluateFormula("=CHISQ.DIST.RT_ADD(11.5,6)", ctx).value)).toBeCloseTo(0.0740991154, 7);
    expect(Number(evaluateFormula("=CHISQ.INV.RT_ADD(0.05,6)", ctx).value)).toBeCloseTo(12.5915872437, 7);
    expect(Number(evaluateFormula("=BINOM.DIST.RANGE_ADD(15,0.4,4,8)", ctx).value)).toBeCloseTo(0.8144506894, 7);
    expect(Number(evaluateFormula("=SKEW.P_ADD(12,18,22,29,34,55)", ctx).value)).toBeCloseTo(0.8355613006, 7);
    expect(Number(evaluateFormula("=ISO.WEEKNUM_ADD(DATE(2026,7,15))", ctx).value)).toBe(29);
    expect(Number(evaluateFormula("=WORKDAY.INTL_ADD(DATE(2026,3,2),12,1)", ctx).value)).toBe(46099);
    expect(Number(evaluateFormula("=NETWORKDAYS.INTL_ADD(DATE(2026,3,2),DATE(2026,3,31),1)", ctx).value)).toBe(22);

    // ARRAYFORMULA broadcast + strict scalar guards!
    const af = evaluateFormula("=ARRAYFORMULA(CHISQ.INV.RT_ADD(HSTACK(0.10,0.05),6))", ctx);
    expect(af.status).toBe("OK");
    expect(Number(af.matrix?.[0]?.[1])).toBeCloseTo(12.5915872437, 6);
    expect(evaluateFormula("=F.DIST.RT_ADD(HSTACK(1/0,3.1),4,15)", ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula("=T.DIST.RT_ADD(A1:A2,14)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=BINOM.DIST.RANGE_ADD(,0.4,4,8)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=ISO.WEEKNUM_ADD(TRUE)", ctx).errorCode).toBe("#VALUE!");

    // Exact 1,440/1,440 strictly unique Live Calc oracle rows!
    const oracleSrc = readFileSync(join(process.cwd(), "tests/oracle/libreoffice_xlsx_oracle.test.ts"), "utf8");
    const rowFormulas = [...oracleSrc.matchAll(/\{\s*formula:\s*("=[^"]+"|'=[^']+')\s*\}/g)].map((m) => m[1]!);
    expect(rowFormulas.length).toBeGreaterThanOrEqual(1440);
    expect(new Set(rowFormulas).size).toBe(rowFormulas.length);
  });

  test("CLI `crossfoot credit` runs cleanly, respects --max-leverage, --ebitda-shock & --fail-on-red, and exports 2-tab .xlsx + memo", async () => {
    const tmp = mkdtempSync(join(tmpdir(), "cf-v131-credit-"));
    try {
      const cleanFile = join(tmp, "vanguard_credit.xlsx");
      const badFile = join(tmp, "distressed.xlsx");
      const outXlsx = join(tmp, "credit.xlsx");
      const outMemo = join(tmp, "credit.md");
      writeFileSync(cleanFile, buildCleanCreditWorkbook());
      writeFileSync(badFile, buildDistressedCreditWorkbook());

      expect(
        await runCli([
          "credit",
          cleanFile,
          "--max-leverage",
          "4.5x",
          "--min-coverage",
          "2.5x",
          "--ebitda-shock",
          "20",
          "--rate-shock",
          "200",
          "--client",
          "Vanguard Industrial",
          "--out-xlsx",
          outXlsx,
          "--out-memo",
          outMemo,
          "--fail-on-red",
        ]),
      ).toBe(0);
      expect(readFileSync(outMemo, "utf8")).toContain("Vanguard Industrial");
      const expParsed = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "credit.xlsx");
      expect(expParsed.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Credit_Audit", "_Crossfoot_Credit_Matrix"]);

      expect(await runCli(["credit", badFile, "--fail-on-red"])).toBe(2);
      expect(await runCli(["credit", cleanFile, "--max-leverage", "-2"])).toBe(1);
    } finally {
      rmSync(tmp, { recursive: true, force: true });
    }
  });

  test("Web Studio #open-credit-btn & #credit-panel satisfy zero-inline-style CSP & zero-innerHTML invariants", () => {
    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(html).toContain('id="open-credit-btn"');
    expect(html).toContain('id="credit-panel"');
    expect(html).toMatch(/Crossfoot v(?:1[3-9]|[2-9]\d)\./);
    expect(html).not.toMatch(/\sstyle="/i);
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
  });
});
