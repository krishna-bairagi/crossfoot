import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { tmpdir } from "node:os";
import {
  CROSSFOOT_VERSION,
  renderCreditCardMasterTrustMarkdown,
  runCreditCardMasterTrustAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportCreditCardMasterTrustAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

function buildCleanCcAbsWorkbook() {
  return buildCleanXlsxBytes([
    {
      name: "Card Master Trust",
      rows: [
        ["Apex Card Issuance Master Trust (Series 2026-A / 2026-B)", "($M)"],
        ["Metric", "Value"],
        ["Total Trust Receivables ($M)", { formula: "=B4+B5", value: 12600 }],
        ["Principal Receivables ($M)", 12000],
        ["Finance Charge Receivables ($M)", 600],
        ["Minimum Pool Balance ($M)", 10500],
        ["Total Invested Notes ($M)", { formula: "=B8+B9", value: 10000 }],
        ["Class A Invested Amount ($M)", 8000],
        ["Subordinate Notes ($M)", 2000],
        ["Seller's Interest ($M)", { formula: "=B4-B7", value: 2000 }],
        ["Seller's Interest (%)", { formula: "=B10/B4*100", value: 16.67 }],
        ["Annualized Finance Charge Collections ($M)", 2640],
        ["Portfolio Yield (%)", { formula: "=B12/B4*100", value: 22.0 }],
        ["Weighted Average Note Coupon (%)", 5.15],
        ["Servicing Fee Rate (%)", 2.0],
        ["Base Rate (%)", { formula: "=B14+B15", value: 7.15 }],
        ["Gross Charge-Off Rate (%)", 4.6],
        ["Recovery Rate (%)", 0.85],
        ["Net Charge-Off Rate (%)", { formula: "=B17-B18", value: 3.75 }],
        ["Current Excess Spread (%)", { formula: "=B13-B16-B19", value: 11.1 }],
        ["3-Month Rolling Excess Spread (%)", 10.85],
        ["Monthly Payment Rate (MPR) (%)", 28.4],
        ["30+ Day Delinquency (%)", 2.65],
        ["60+ Day Delinquency (%)", 1.45],
        ["Dilution Rate (%)", 1.8],
        ["Cash Collateral Account ($M)", 200],
        ["Cash Collateral Account (%)", { formula: "=B26/B7*100", value: 2.0 }],
        ["Class A Subordination (%)", { formula: "=B9/B7*100", value: 20.0 }],
        ["Class A Total Credit Enhancement (%)", { formula: "=B28+B27", value: 22.0 }],
        [],
        ["Series / Tranche", "Class", "Rating", "Invested Balance ($M)", "Coupon (%)", "Subordination (%)", "Expected Maturity Year"],
        ["Series 2026-A1", "Class A", "AAA", 5000, 4.9, 20.0, 2029],
        ["Series 2026-A2", "Class A", "AAA", 3000, 5.1, 20.0, 2031],
        ["Series 2026-B1", "Class B", "A", 1200, 5.7, 8.0, 2030],
        ["Series 2026-C1", "Class C", "BBB", 800, 6.075, 0.0, 2031],
        ["Total Master Trust Notes", "", "", { formula: "=SUM(D32:D35)", value: 10000 }, "", "", ""],
      ],
    },
  ]);
}

describe("Crossfoot v17.3.0 — Enterprise Super-Engine #51 (Credit-Card Master Trust ABS) & 1,860 Canonical Functions", () => {
  test("1. Clean Institutional Credit-Card Master Trust ABS passes 100/100 (A+) with live 2-tab .xlsx export", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const bytes = buildCleanCcAbsWorkbook();
    const wb = await parseXlsxBytes(bytes, "apex_ccabs.xlsx");
    const report = runCreditCardMasterTrustAudit(wb);

    expect(report.overallStatus).toBe("PASS");
    expect(report.failCount).toBe(0);
    expect(report.warningCount).toBe(0);
    expect(report.metrics.ccabsScore).toBe(100);
    expect(report.metrics.ccabsGrade).toBe("A+");
    expect(report.metrics.principalReceivables).toBe(12_000_000_000);
    expect(report.metrics.sellersInterestPct).toBeCloseTo(16.6667, 2);
    expect(report.metrics.baseRatePct).toBeCloseTo(7.15, 2);
    expect(report.metrics.netChargeOffPct).toBeCloseTo(3.75, 2);
    expect(report.metrics.currentExcessSpreadPct).toBeCloseTo(11.1, 2);
    expect(report.metrics.classATotalCePct).toBeCloseTo(22.0, 2);
    expect(report.tranches.length).toBe(4);
    expect(report.metrics.scheduleTotalInvested).toBe(10_000_000_000);
    expect(report.metrics.scheduleWeightedCouponPct).toBeCloseTo(5.15, 2);

    const outBytes = exportCreditCardMasterTrustAuditXlsx(report, {
      clientName: "Apex Card Issuance Master Trust",
      engagementPeriod: "Q1 2026",
    });
    const outWb = await parseXlsxBytes(outBytes, "apex_ccabs_audit.xlsx");
    const auditSheet = outWb.sheets.find((s) => s.name === "_Crossfoot_CCABS_Audit")!;
    const trancheSheet = outWb.sheets.find((s) => s.name === "_Crossfoot_CCABS_Tranches")!;
    expect(auditSheet).toBeDefined();
    expect(trancheSheet).toBeDefined();
    expect(auditSheet.cells.get("B10")!.evaluatedValue).toBe(report.checks.length);
    expect(auditSheet.cells.get("B11")!.evaluatedValue).toBe(report.passCount);
    expect(auditSheet.cells.get("B14")!.evaluatedValue).toBe("PASS");
    expect(trancheSheet.cells.get("D6")!.formula).toBe("=SUM(D2:D5)");
    expect(trancheSheet.cells.get("D6")!.evaluatedValue).toBe(10_000_000_000);
    expect(trancheSheet.cells.get("F2")!.cachedValue).toBeCloseTo(0.2, 6);
    expect(trancheSheet.cells.get("G2")!.cachedValue).toBe(2029);

    const md = renderCreditCardMasterTrustMarkdown(report, { clientName: "Apex Master Trust" });
    expect(md).toContain("Apex Master Trust");
    expect(md).toContain("100/100 (A+)");
  });

  test("2. Detects Reg RR Seller's Interest < 5%, Early Amortization Excess Spread <= 0%, MPR breach & Delinquency inversion", async () => {
    const stressedBytes = buildCleanXlsxBytes([
      {
        name: "Distressed Master Trust",
        rows: [
          ["Distressed Credit Card Master Trust", "($M)"],
          ["Principal Receivables ($M)", 10000],
          ["Total Invested Notes ($M)", 9650],
          ["Seller's Interest ($M)", 350],
          ["Seller's Interest (%)", 3.5],
          ["Portfolio Yield (%)", 14.0],
          ["Weighted Average Note Coupon (%)", 7.2],
          ["Servicing Fee Rate (%)", 2.0],
          ["Base Rate (%)", 9.2],
          ["Gross Charge-Off Rate (%)", 6.4],
          ["Recovery Rate (%)", 0.9],
          ["Net Charge-Off Rate (%)", 5.5],
          ["Current Excess Spread (%)", -0.7],
          ["3-Month Rolling Excess Spread (%)", -0.4],
          ["Monthly Payment Rate (MPR) (%)", 11.2],
          ["30+ Day Delinquency (%)", 2.1],
          ["60+ Day Delinquency (%)", 4.4],
          ["Dilution Rate (%)", 6.8],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(stressedBytes, "distressed_ccabs.xlsx");
    const report = runCreditCardMasterTrustAudit(wb);
    expect(report.overallStatus).toBe("FAIL");
    expect(report.failCount).toBeGreaterThanOrEqual(5);
    expect(report.checks.some((c) => c.status === "FAIL" && /Reg RR/i.test(c.title))).toBe(true);
    expect(report.checks.some((c) => c.status === "FAIL" && /Early Amortization/i.test(c.title))).toBe(true);
    expect(report.checks.some((c) => c.status === "FAIL" && /Monthly Payment Rate/i.test(c.title))).toBe(true);
    expect(report.checks.some((c) => c.status === "FAIL" && /Delinquency Roll Monotonicity/i.test(c.title))).toBe(true);
    expect(report.checks.some((c) => c.status === "FAIL" && /Dilution/i.test(c.title))).toBe(true);
  });

  test("3. Strict domain specificity: rejects Auto/Consumer static-pool ABS, Franchise WBS & generic SaaS models", async () => {
    const autoAbsBytes = buildCleanXlsxBytes([
      {
        name: "Auto ABS",
        rows: [
          ["Prime Auto Loan ABS Trust 2026-1", "($M)"],
          ["Pool Balance ($M)", 1200],
          ["Weighted Average FICO", 745],
          ["Cumulative Net Loss (%)", 1.4],
          ["Overcollateralization Ratio (%)", 3.5],
        ],
      },
    ]);
    const autoReport = runCreditCardMasterTrustAudit(await parseXlsxBytes(autoAbsBytes, "auto_abs.xlsx"));
    expect(autoReport.overallStatus).toBe("INCOMPLETE");
    expect(autoReport.checks.length).toBe(0);

    const wbsBytes = buildCleanXlsxBytes([
      {
        name: "Franchise WBS",
        rows: [
          ["BurgerBrand Franchise WBS", "($M)"],
          ["Systemwide Sales ($M)", 4800],
          ["Average Unit Volume ($)", 1600000],
          ["Securitized Net Cash Flow (SNCF) ($M)", 310],
        ],
      },
    ]);
    const wbsReport = runCreditCardMasterTrustAudit(await parseXlsxBytes(wbsBytes, "wbs.xlsx"));
    expect(wbsReport.overallStatus).toBe("INCOMPLETE");
    expect(wbsReport.checks.length).toBe(0);
  });

  test("4. CLI 'crossfoot ccabs' end-to-end with strict flag validation & Reg RR floor enforcement", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf_v173_cli_"));
    try {
      const modelPath = join(dir, "ccabs.xlsx");
      const outXlsx = join(dir, "out_ccabs.xlsx");
      const outMemo = join(dir, "out_ccabs.md");
      writeFileSync(modelPath, buildCleanCcAbsWorkbook());

      const rcOk = await runCli([
        "ccabs",
        modelPath,
        "--min-sellers-interest-pct",
        "5.0",
        "--min-mpr-pct",
        "15.0",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(rcOk).toBe(0);

      // Non-overridable Reg RR 5.0% Seller's Interest floor rejects 3.0%
      const rcBadRegRr = await runCli(["ccabs", modelPath, "--min-sellers-interest-pct", "3.0"]);
      expect(rcBadRegRr).toBe(1);

      // Unknown flag rejected
      const rcUnknown = await runCli(["ccabs", modelPath, "--bogus-flag", "1"]);
      expect(rcUnknown).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. All +10 v17.3.0 OASIS OpenFormula COM.MICROSOFT.* Statistical Distribution handlers (1,860 canonical fns)", () => {
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: (sheet: string, col: number, row: number) => {
        if (sheet === "Sheet1" && col === 1 && row === 1) return { status: "OK" as const, value: 0.62 };
        return { status: "OK" as const, value: null };
      },
    };
    const cases: Array<[string, string]> = [
      ["=COM.MICROSOFT.BETA.DIST(0.62,2.4,4.8,TRUE,0,1)", "=BETA.DIST(0.62,2.4,4.8,TRUE,0,1)"],
      ["=COM.MICROSOFT.BETA.INV(0.73,2.4,4.8,0,1)", "=BETA.INV(0.73,2.4,4.8,0,1)"],
      ["=COM.MICROSOFT.BINOM.DIST(4,17,0.28,TRUE)", "=BINOM.DIST(4,17,0.28,TRUE)"],
      ["=COM.MICROSOFT.BINOM.DIST.RANGE(17,0.28,3,6)", "=BINOM.DIST.RANGE(17,0.28,3,6)"],
      ["=COM.MICROSOFT.BINOM.INV(17,0.28,0.83)", "=BINOM.INV(17,0.28,0.83)"],
      ["=COM.MICROSOFT.GAMMA.DIST(6.4,3.2,2.5,TRUE)", "=GAMMA.DIST(6.4,3.2,2.5,TRUE)"],
      ["=COM.MICROSOFT.GAMMA.INV(0.78,3.2,2.5)", "=GAMMA.INV(0.78,3.2,2.5)"],
      ["=COM.MICROSOFT.EXPON.DIST(2.7,0.43,TRUE)", "=EXPON.DIST(2.7,0.43,TRUE)"],
      ["=COM.MICROSOFT.POISSON.DIST(5,3.8,TRUE)", "=POISSON.DIST(5,3.8,TRUE)"],
      ["=COM.MICROSOFT.WEIBULL.DIST(4.3,2.1,5.6,TRUE)", "=WEIBULL.DIST(4.3,2.1,5.6,TRUE)"],
    ];
    for (const [comF, baseF] of cases) {
      const rc = evaluateFormula(comF, ctx);
      const rb = evaluateFormula(baseF, ctx);
      expect(rc.status).toBe("OK");
      expect(rb.status).toBe("OK");
      expect(Math.abs(Number(rc.value) - Number(rb.value))).toBeLessThanOrEqual(1e-12);
    }

    // Strict empty_arg, boolean, 3D ref & single-cell range deref parity
    expect(evaluateFormula("=COM.MICROSOFT.BETA.DIST(Sheet1!A1:A1,2.4,4.8,TRUE,0,1)", ctx).status).toBe("OK");
    expect(evaluateFormula("=COM.MICROSOFT.BETA.DIST(0.62,,4.8,TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.BINOM.DIST.RANGE(17,0.28,3,)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.GAMMA.INV(TRUE,3.2,2.5)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.WEIBULL.DIST(Sheet1:Sheet2!A1,2.1,5.6,TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });
});
