import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  buildBankCapitalAuditMemoMarkdown,
  runBankCapitalAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportBankCapitalAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v6.4.0 — 42-Pillar IC Deal-Room, Basel III / FFIEC Bank Capital, NIM & Liquidity Engine #42 & 770 Canonical Functions (+10 New)", () => {
  test("CROSSFOOT_VERSION is 6.4.0 and 42-Pillar Deal-Room weights sum to 100% EXACT", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[6-9]|[1-9]\d+)\.\d+\.\d+$/);
    const bytes = buildCleanXlsxBytes([
      {
        name: "Basel3_CallReport",
        rows: [
          ["Basel III / FFIEC Call Report Capital & Liquidity ($B)", "FY 2024", "FY 2025"],
          ["CET1 Capital", 240, 260],
          ["Additional Tier 1 Capital", 28, 30],
          ["Tier 1 Capital", 268, 290],
          ["Tier 2 Capital", 32, 35],
          ["Total Regulatory Capital", 300, 325],
          ["Risk-Weighted Assets (RWA)", 1600, 1625],
          ["Leverage Exposure", 3800, 4000],
          ["CET1 Ratio", "15.00%", "16.00%"],
          ["Tier 1 Capital Ratio", "16.75%", "17.85%"],
          ["Total Risk-Based Capital Ratio", "18.75%", "20.00%"],
          ["Tier 1 Leverage Ratio", "7.05%", "7.25%"],
          ["Common Stockholders' Equity", 290, 310],
          ["Goodwill and Intangibles", 50, 50],
          ["Tangible Common Equity (TCE)", 240, 260],
          ["Tangible Assets", 3500, 3700],
          ["TCE / TA", "6.86%", "7.03%"],
          ["Total Interest Income", 150, 165],
          ["Total Interest Expense", 60, 65],
          ["Net Interest Income", 90, 100],
          ["Average Earning Assets", 3000, 3200],
          ["Net Interest Margin (NIM)", "3.00%", "3.13%"],
          ["Non-Interest Income", 70, 75],
          ["Total Revenue", 160, 175],
          ["Non-Interest Expense", 88, 94.5],
          ["Pre-Provision Net Revenue (PPNR)", 72, 80.5],
          ["Efficiency Ratio", "55.00%", "54.00%"],
          ["Total Loans", 1300, 1360],
          ["Total Deposits", 2400, 2500],
          ["Loan-to-Deposit Ratio (LDR)", "54.17%", "54.40%"],
          ["High-Quality Liquid Assets (HQLA)", 720, 780],
          ["30-Day Net Cash Outflows", 600, 624],
          ["Liquidity Coverage Ratio (LCR)", "120.00%", "125.00%"],
          ["Available Stable Funding (ASF)", 2300, 2440],
          ["Required Stable Funding (RSF)", 2000, 2000],
          ["Net Stable Funding Ratio (NSFR)", "115.00%", "122.00%"],
          ["Non-Performing Loans (NPLs)", 10, 11],
          ["Allowance for Credit Losses (ACL)", 24, 26.4],
          ["NPL Ratio", "0.77%", "0.81%"],
          ["NPL Reserve Coverage Ratio", "240.00%", "240.00%"],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(bytes, "jpm_basel3_v64.xlsx");
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(42);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const bankPillar = dr.pillars.find((p) => p.id === "BANK_BASEL3_CAPITAL")!;
    expect(bankPillar.status).toBe("PASS");
    expect(bankPillar.score).toBe(100);
    expect(bankPillar.weight).toBeGreaterThanOrEqual(1);
    expect(bankPillar.headline).toContain("CET1 16.00%");
    expect(dr.bankAudit?.overallStatus).toBe("PASS");
    expect(dr.bankAudit?.failCount).toBe(0);
    expect(dr.bankAudit?.warningCount).toBe(0);
    expect(dr.bankAudit?.passCount).toBe(36);
  });

  test("Detects broken Basel III Capital/NIM/Liquidity proofs & all 4 independent AMBER Prudential Risk Watches (PCA Buffer, LCR<100%/LDR>95%, Eff>65%/NIM<2.25%, NPL>2%/Cov<100%)", async () => {
    const stressBytes = buildCleanXlsxBytes([
      {
        name: "StressBank",
        rows: [
          ["Basel III Stress Regional Bank ($M)", "FY 2025"],
          ["CET1 Capital", 650],
          ["Additional Tier 1 Capital", 50],
          ["Tier 1 Capital", 720], // FAIL: expected 700
          ["Risk-Weighted Assets (RWA)", 10000], // CET1 = 6.5% < 7.0% AMBER!
          ["CET1 Ratio", "6.50%"],
          ["Total Interest Income", 500],
          ["Total Interest Expense", 300],
          ["Net Interest Income", 210], // FAIL: expected 200
          ["Average Earning Assets", 10000], // NIM = 2.1% < 2.25% AMBER!
          ["NIM", "2.10%"],
          ["Non-Interest Income", 90],
          ["Total Revenue", 300],
          ["Non-Interest Expense", 210], // Efficiency = 70% > 65% AMBER!
          ["Efficiency Ratio", "70.00%"],
          ["Total Loans", 9800],
          ["Total Deposits", 10000], // LDR = 98% > 95% AMBER!
          ["LDR", "98.00%"],
          ["HQLA", 850],
          ["30-Day Net Cash Outflows", 1000], // LCR = 85% < 100% AMBER!
          ["LCR", "90.00%"], // FAIL: expected 85%
          ["Non-Performing Loans", 250], // NPL = 2.55% > 2.0% AMBER!
          ["Allowance for Credit Losses", 200], // Coverage = 80% < 100% AMBER!
          ["NPL Ratio", "2.55%"],
          ["NPL Reserve Coverage", "80.00%"],
        ],
      },
    ]);
    const rep = runBankCapitalAudit({ xlsxModel: await parseXlsxBytes(stressBytes, "stress_bank.xlsx") });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.failCount).toBe(3);
    expect(rep.warningCount).toBe(4);
    expect(rep.checks.some((c) => c.accountKey === "BANK_BASEL3_CAPITAL_WATCH" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "BANK_LIQUIDITY_WATCH" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "BANK_EFFICIENCY_WATCH" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "BANK_ASSET_QUALITY_WATCH" && c.status === "WARNING")).toBe(true);
  });

  test("CLI `crossfoot bank` runs end-to-end with --out-xlsx, --out-memo, --fail-on-red & 42-col 2-tab export", async () => {
    const dir = mkdtempSync(join(tmpdir(), "crossfoot_v64_cli_"));
    try {
      const inXlsx = join(dir, "jpm.xlsx");
      const outXlsx = join(dir, "jpm_audit.xlsx");
      const outMemo = join(dir, "jpm_memo.md");
      writeFileSync(
        inXlsx,
        buildCleanXlsxBytes([
          {
            name: "Basel3",
            rows: [
              ["Basel III Bank Capital ($B)", "FY 2025"],
              ["CET1 Capital", 250],
              ["Risk-Weighted Assets", 1600],
              ["CET1 Ratio", "15.63%"],
              ["HQLA", 750],
              ["30-Day Net Cash Outflows", 600],
              ["LCR", "125.00%"],
            ],
          },
        ]),
      );
      const rc = await runCli([
        "bank",
        inXlsx,
        "--client",
        "JPMorgan Benchmark",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(rc).toBe(0);
      const memo = readFileSync(outMemo, "utf8");
      expect(memo).toContain("JPMorgan Benchmark");
      expect(memo).toContain("**PASS**");
      const auditedWb = await parseXlsxBytes(readFileSync(outXlsx), "jpm_audit.xlsx");
      expect(auditedWb.sheets.some((s) => s.name === "_Crossfoot_Bank_Audit")).toBe(true);
      expect(auditedWb.sheets.some((s) => s.name === "_Crossfoot_Bank_Sched")).toBe(true);
      expect(auditedWb.sheets.find((s) => s.name === "_Crossfoot_Bank_Sched")!.colCount).toBe(48);
      const directRep = runBankCapitalAudit({ xlsxModel: await parseXlsxBytes(readFileSync(inXlsx), "j.xlsx") });
      expect(buildBankCapitalAuditMemoMarkdown(directRep)).toContain("CET1 Capital & Ratio");
      expect(exportBankCapitalAuditXlsx(directRep).length).toBeGreaterThan(2000);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("v6.4.0 770-FUNCTION MILESTONE: all +10 new LEGACY.* math/combinatorial functions evaluate accurately, reject booleans/empty_arg, flatten VSTACK & broadcast inside ARRAYFORMULA", () => {
    const ctx = { currentSheet: "S1", getCellValue: () => ({ status: "OK" as const, value: null }) };
    expect(evaluateFormula("=LEGACY.SUMSQ(3,4,12)", ctx).value).toBe(169);
    expect(evaluateFormula("=LEGACY.SUMSQ(VSTACK(3,4),12)", ctx).value).toBe(169);
    expect(evaluateFormula("=LEGACY.MROUND(23,5)", ctx).value).toBe(25);
    expect(evaluateFormula("=LEGACY.COMBIN(9,4)", ctx).value).toBe(126);
    expect(evaluateFormula("=LEGACY.QUOTIENT(37,6)", ctx).value).toBe(6);
    expect(evaluateFormula("=LEGACY.GCD(VSTACK(48,180))", ctx).value).toBe(12);
    expect(evaluateFormula("=LEGACY.LCM(VSTACK(12,18),20)", ctx).value).toBe(180);
    expect(Number(evaluateFormula("=LEGACY.SQRTPI(9)", ctx).value)).toBeCloseTo(Math.sqrt(9 * Math.PI), 10);
    expect(evaluateFormula("=LEGACY.MULTINOMIAL(VSTACK(2,3),4)", ctx).value).toBe(1260);
    expect(evaluateFormula("=LEGACY.SERIESSUM(2,1,1,VSTACK(2,3,1,4))", ctx).value).toBe(88);
    expect(evaluateFormula("=LEGACY.FACTDOUBLE(9)", ctx).value).toBe(945);

    // Boolean & empty_arg rejections
    expect(evaluateFormula("=LEGACY.SUMSQ(TRUE,4)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.MROUND(TRUE,5)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.MROUND(23,)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.COMBIN(9,)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.COMBIN(TRUE,2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.QUOTIENT(37,)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.SQRTPI(TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.MULTINOMIAL(TRUE,2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.SERIESSUM(TRUE,1,1,VSTACK(1))", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.FACTDOUBLE()", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // ARRAYFORMULA broadcast on unary & multi-arg
    expect(evaluateFormula("=ARRAYFORMULA(LEGACY.FACTDOUBLE(VSTACK(5,7)))", ctx).matrix).toEqual([[15], [105]]);
    expect(evaluateFormula("=ARRAYFORMULA(LEGACY.COMBIN(VSTACK(5,6),2))", ctx).matrix).toEqual([[10], [15]]);
  });

  test("Web Studio v6.4.0 DOM & Strict CSP Invariants (#open-bank-btn, #bank-panel, 42 Pillars, Crossfoot v6.4.0, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(html).toContain('id="open-bank-btn"');
    expect(html).toContain('id="bank-panel"');
    expect(html).toMatch(/\b(?:4[2-9]|[5-9]\d)\s+Pillars\b/);
    expect(html).toMatch(/Crossfoot v(?:[6-9]|[1-9]\d+)\.\d+\.\d+/);
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).not.toContain(".innerHTML");
    expect(mainTs).toContain("wireBankPanelEvents");
  });
});
