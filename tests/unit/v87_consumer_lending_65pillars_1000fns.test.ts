import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  CROSSFOOT_VERSION,
  buildConsumerLendingAuditMemoMarkdown,
  runConsumerLendingAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportConsumerLendingAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("HISTORIC Crossfoot v8.7.0 — Consumer Lending/BNPL Engine (#65), 65-Pillar Deal-Room & HISTORIC 1,000 CANONICAL FUNCTIONS!", () => {
  test("PASS: Clean Capital One / Affirm 2-period schedule ties all 12 proofs + Carryforward + 2-tab live COUNTIF .xlsx export", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "CapitalOneCard",
        rows: [
          ["Capital One & Affirm Consumer Lending ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Loan Originations ($M)", 12000, 15000],
          ["Merchant Discount Rate (%)", 0.04, 0.045],
          ["Merchant Network Revenue ($M)", 480, 675],
          ["Beginning Loan Receivables ($M)", 20000, 22000],
          ["Principal Repayments ($M)", 8800, 11550],
          ["Gross Charge-Offs ($M)", 1200, 1450],
          ["Recoveries ($M)", 200, 250],
          ["Net Charge-Offs ($M)", 1000, 1200],
          ["Ending Loan Receivables ($M)", 22000, 24000],
          ["Average Loan Receivables ($M)", 21000, 23000],
          ["Interest and Fee Income ($M)", 3780, 4370],
          ["Portfolio Yield (%)", 0.18, 0.19],
          ["Funding Base ($M)", 18000, 20000],
          ["Funding Interest Expense ($M)", 900, 1000],
          ["Cost of Funds (%)", 0.05, 0.05],
          ["Net Charge-Off Rate (%)", 1000 / 21000, 1200 / 23000],
          ["30+ DPD Delinquent Loans ($M)", 880, 960],
          ["30+ Day Delinquency Rate (%)", 0.04, 0.04],
          ["CECL Allowance for Credit Losses ($M)", 1760, 1920],
          ["CECL Allowance Coverage (%)", 0.08, 0.08],
          ["Reserve Coverage of NCOs (x)", 1.76, 1.60],
          ["Risk-Adjusted Margin (%)", 0.18 - 0.05 - 1000 / 21000, 0.19 - 0.05 - 1200 / 23000],
          ["Total Net Revenue ($M)", 3500, 4000],
          ["Non-Interest Operating Expenses ($M)", 1680, 1840],
          ["Efficiency Ratio (%)", 0.48, 0.46],
        ],
      },
    ]);
    const rep = runConsumerLendingAudit({ xlsxModel: await parseXlsxBytes(xlsxBytes, "cof_clean.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBe(23);
    expect(rep.metrics.latestOriginations).toBe(15000e6);
    expect(rep.metrics.latestEndLoans).toBe(24000e6);
    expect(rep.metrics.latestPortfolioYieldPct).toBeCloseTo(0.19, 4);
    expect(rep.metrics.latestCostOfFundsPct).toBeCloseTo(0.05, 4);
    expect(rep.metrics.latestNcoRatePct).toBeCloseTo(1200 / 23000, 4);
    expect(rep.metrics.latestDelinq30Pct).toBeCloseTo(0.04, 4);
    expect(rep.metrics.latestCeclCoveragePct).toBeCloseTo(0.08, 4);
    expect(rep.metrics.latestReserveToNco).toBeCloseTo(1.60, 4);
    expect(rep.metrics.latestEfficiencyRatioPct).toBeCloseTo(0.46, 4);

    // 2-tab live COUNTIF .xlsx export
    const outXlsx = exportConsumerLendingAuditXlsx(rep, { clientName: "Capital One Financial" });
    const parsedOut = await parseXlsxBytes(outXlsx, "lend_audit.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Lend_Audit", "_Crossfoot_Lend_Sched"]);
    const passCell = Array.from(parsedOut.sheets[0]!.cells.values()).find((c) => c.formula?.includes('COUNTIF(') && c.formula.includes('"PASS"'));
    expect(passCell?.evaluatedValue).toBe(rep.passCount);
  });

  test("FAIL & 5 AMBER Watches: catches NCO bridge break, NCO > 6%, 30+ DPD > 5%, Reserve/NCO < 1.25x, Risk-Adj Margin < 4% & Efficiency > 60%", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "SubprimeStress",
        rows: [
          ["Specialty Finance Consumer Lending ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Ending Loan Receivables ($M)", 10000],
          ["Average Loan Receivables ($M)", 10000],
          ["Interest and Fee Income ($M)", 1600],
          ["Portfolio Yield (%)", 0.16],
          ["Funding Base ($M)", 10000],
          ["Funding Interest Expense ($M)", 600],
          ["Cost of Funds (%)", 0.06],
          ["Gross Charge-Offs ($M)", 900],
          ["Recoveries ($M)", 100],
          ["Net Charge-Offs ($M)", 750], // FAIL: expected 800!
          ["Net Charge-Off Rate (%)", 0.075], // AMBER > 6%
          ["30+ DPD Delinquent Loans ($M)", 650],
          ["30+ Day Delinquency Rate (%)", 0.065], // AMBER > 5%
          ["CECL Allowance for Credit Losses ($M)", 750],
          ["Reserve Coverage of NCOs (x)", 1.00], // AMBER < 1.25x
          ["Risk-Adjusted Margin (%)", 0.025], // AMBER < 4%
          ["Total Net Revenue ($M)", 1000],
          ["Non-Interest Operating Expenses ($M)", 650],
          ["Efficiency Ratio (%)", 0.65], // AMBER > 60%
        ],
      },
    ]);
    const rep = runConsumerLendingAudit({ xlsxModel: await parseXlsxBytes(xlsxBytes, "stress_lend.xlsx") });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.accountKey === "LEND_NCO_BRIDGE_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LEND_WATCH_HIGH_NCO" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LEND_WATCH_HIGH_DELINQ_30" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LEND_WATCH_THIN_CECL_COVERAGE" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LEND_WATCH_THIN_RISK_ADJ_MARGIN" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LEND_WATCH_HIGH_EFFICIENCY" && c.status === "WARNING")).toBe(true);
  });

  test("65-Pillar IC Deal-Room: exact 100% weights (35×2% + 30×1% = 100%), CONSUMER_LENDING_BNPL integrated & AIRLINE rebalanced to 1%", async () => {
    const afrmBytes = buildCleanXlsxBytes([
      {
        name: "AffirmBNPL",
        rows: [
          ["Affirm Holdings BNPL ($ in millions)"],
          ["Metric", "FY 2025"],
          ["BNPL GMV ($M)", 28000],
          ["Merchant Discount Rate (%)", 0.035],
          ["Merchant Network Revenue ($M)", 980],
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(afrmBytes, "afrm.xlsx") });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(65);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const lendPillar = dr.pillars.find((p) => p.id === "CONSUMER_LENDING_BNPL");
    expect(lendPillar?.status).toBe("PASS");
    expect(lendPillar?.weight).toBe(1);
    const airPillar = dr.pillars.find((p) => p.id === "AIRLINE_FLEET_ECONOMICS");
    expect(airPillar?.weight).toBe(1);

    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(65);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
  });

  test("HISTORIC 1,000 CANONICAL FUNCTIONS: Final 10 v8.7.0 LEGACY.* Info & Logical handlers + ARRAYFORMULA + strict empty_arg + 1,000/1,000 STRICTLY UNIQUE Oracle rows!", () => {
    const ctx = { currentSheet: "S", getCellValue: () => ({ status: "OK" as const, value: 1000 }) };
    expect(evaluateFormula("=LEGACY.ISNUMBER(1000)", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=LEGACY.ISREF(B2)", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=LEGACY.ISREF(1000)", ctx)).toEqual({ status: "OK", value: false });
    expect(evaluateFormula('=LEGACY.ISTEXT("Crossfoot1000")', ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=LEGACY.AND(1000>999,TRUE)", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=LEGACY.OR(FALSE,1000=1000)", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=LEGACY.NOT(1000<500)", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=LEGACY.XOR(1000>500,FALSE)", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula('=LEGACY.IF(1000=1000,"ONE_THOUSAND","NO")', ctx)).toEqual({ status: "OK", value: "ONE_THOUSAND" });
    expect(evaluateFormula("=LEGACY.IFERROR(1/0,1000)", ctx)).toEqual({ status: "OK", value: 1000 });
    expect(evaluateFormula("=LEGACY.IFNA(NA(),1000)", ctx)).toEqual({ status: "OK", value: 1000 });

    // Strict empty_arg guards & ARRAYFORMULA broadcast!
    expect(evaluateFormula("=LEGACY.ISNUMBER()", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.ISREF()", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.ISTEXT()", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.AND(TRUE,)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.OR(,TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.NOT()", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.XOR(TRUE,)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.IF(,1,2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.IFERROR(,1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.IFNA(NA(),)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=INDEX(ARRAYFORMULA(LEGACY.NOT(VSTACK(TRUE,FALSE))),2,1)", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula('=INDEX(ARRAYFORMULA(LEGACY.ISTEXT(VSTACK(1,"K"))),2,1)', ctx)).toEqual({ status: "OK", value: true });

    // VERIFY HISTORIC 1,000 / 1,000 STRICTLY UNIQUE LIVE CALC ORACLE ROWS!!
    const oracleSrc = readFileSync(join(process.cwd(), "tests/oracle/libreoffice_xlsx_oracle.test.ts"), "utf8");
    const rowRe = /^\s*\["([A-Z0-9_]+)",\s*\{\s*formula:\s*(?:"([^"]+)"|'([^']+)')\s*\}\],/gm;
    const seenLabels = new Set<string>();
    const seenFormulas = new Set<string>();
    const dupLabels: string[] = [];
    const dupFormulas: string[] = [];
    let m: RegExpExecArray | null;
    while ((m = rowRe.exec(oracleSrc)) !== null) {
      const lbl = m[1]!;
      const f = m[2] ?? m[3]!;
      if (seenLabels.has(lbl)) dupLabels.push(lbl);
      if (seenFormulas.has(f)) dupFormulas.push(f);
      seenLabels.add(lbl);
      seenFormulas.add(f);
    }
    expect(seenLabels.size).toBeGreaterThanOrEqual(1000);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot lending` end-to-end + Web Studio HISTORIC v8.7.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v87-"));
    try {
      const inPath = join(dir, "sofi.xlsx");
      const outXlsx = join(dir, "sofi_audit.xlsx");
      const outMemo = join(dir, "sofi_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "SoFiLending",
            rows: [
              ["SoFi Technologies Personal Loans ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Loan Originations ($M)", 18000],
              ["Origination Fee Rate (%)", 0.03],
              ["Origination Fee Revenue ($M)", 540],
              ["Ending Loan Receivables ($M)", 25000],
              ["30+ DPD Delinquent Loans ($M)", 750],
              ["30+ Day Delinquency Rate (%)", 0.03],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "lending",
          inPath,
          "--client",
          "SoFi Technologies",
          "--out-xlsx",
          outXlsx,
          "--out-memo",
          outMemo,
          "--json",
          "--fail-on-red",
        ],
        { encoding: "utf-8" },
      );
      expect(res.status).toBe(0);
      const parsed = JSON.parse(res.stdout);
      expect(parsed.overallStatus).toBe("PASS");
      expect(parsed.passCount).toBe(2);
      expect(readFileSync(outMemo, "utf8")).toContain("Crossfoot Institutional Consumer Lending, BNPL & Credit Card Issuer Audit Memo");
      expect(readFileSync(outMemo, "utf8")).toContain("SoFi Technologies");
      expect(buildConsumerLendingAuditMemoMarkdown(parsed, { clientName: "SoFi Technologies" })).toContain("SoFi Technologies");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }

    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(CROSSFOOT_VERSION).toMatch(/^(?:8\.[2-9]|9|\d{2,})\./);
    expect(html).toContain('id="open-lending-btn"');
    expect(html).toContain('id="lending-panel"');
    expect(html).toMatch(/(?:6[5-9]|[7-9]\d) Pillars/);
    expect(html).not.toMatch(/\sstyle=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\b|\.outerHTML\b/);
  });
});
