import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  buildCashFlowAuditMemoMarkdown,
  runCashFlowAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportCashFlowAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v4.8.0 — ASC 230 / IAS 7 Cash Flow Statement, Working Capital Sign-Flip & FCF Engine, 26-Pillar Deal-Room & 603 Canonical Functions (+10 New)", () => {
  test("Institutional ASC 230 Cash Flow Audit verifies Indirect OCF, BS Working Capital Sign-Flip Cross-Check, CFI/CFF Subtotals, ASU 2016-18 Restricted Cash, FCF, 26-Pillar Deal-Room & CLI", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[4-9]|[1-9]\d+)\.\d+\.\d+/);

    // 1. Clean 2-tab Workbook: Tab 1 Balance Sheet + Tab 2 Multi-Period ASC 230 / ASU 2016-18 Statement of Cash Flows
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "Balance_Sheet",
        rows: [
          ["Consolidated Balance Sheet (USD in millions)", "FY 2023", "FY 2024", "FY 2025"],
          ["Accounts Receivable", 100, 120, 135],
          ["Inventory", 80, 90, 85],
          ["Accounts Payable", 60, 70, 82],
          ["Deferred Revenue", 40, 55, 65],
        ],
      },
      {
        name: "Cash_Flow_ASC230",
        rows: [
          ["ASC 230 / ASU 2016-18 Statement of Cash Flows (USD in millions)", "FY 2024", "FY 2025"],
          ["Operating Activities", "", ""],
          ["Net Income", 100, 120],
          ["Depreciation and Amortization", 30, 35],
          ["Stock-Based Compensation", 15, 18],
          ["Deferred Income Taxes", -5, -3],
          ["Changes in Accounts Receivable", -20, -15], // -(120-100)=-20; -(135-120)=-15!
          ["Changes in Inventory", -10, 5], // -(90-80)=-10; -(85-90)=+5!
          ["Changes in Accounts Payable", 10, 12], // +(70-60)=+10; +(82-70)=+12!
          ["Changes in Deferred Revenue", 15, 10], // +(55-40)=+15; +(65-55)=+10!
          ["Net Cash Provided by Operating Activities", 135, 182],
          ["", "", ""],
          ["Investing Activities", "", ""],
          ["Capital Expenditures", -40, -50],
          ["Acquisitions, Net of Cash", -25, 0],
          ["Proceeds from Sale of Investments", 10, 15],
          ["Net Cash Used in Investing Activities", -55, -35],
          ["", "", ""],
          ["Financing Activities", "", ""],
          ["Proceeds from Debt Issuance", 50, 0],
          ["Repayments of Debt", -30, -40],
          ["Share Repurchases", -20, -30],
          ["Dividends Paid", -15, -18],
          ["Net Cash Used in Financing Activities", -15, -88],
          ["", "", ""],
          ["Effect of Exchange Rate Changes on Cash", -5, 3],
          ["Net Change in Cash and Restricted Cash", 60, 62],
          ["Beginning Cash and Restricted Cash", 200, 260],
          ["Ending Cash, Cash Equivalents and Restricted Cash", 260, 322],
          ["Ending Cash and Cash Equivalents", 240, 300],
          ["Ending Restricted Cash", 20, 22],
          ["Free Cash Flow", 95, 132], // 135-40=95; 182-50=132!
        ],
      },
    ]);
    const cleanModel = await parseXlsxBytes(cleanBytes, "cf_clean.xlsx");
    const cleanRep = runCashFlowAudit({ xlsxModel: cleanModel });
    expect(cleanRep.overallStatus).toBe("PASS");
    expect(cleanRep.failCount).toBe(0);
    expect(cleanRep.warningCount).toBe(0);
    expect(cleanRep.passCount).toBeGreaterThanOrEqual(20);
    expect(cleanRep.metrics.latestOperatingCashFlow).toBeCloseTo(182e6, 2);
    expect(cleanRep.metrics.latestFreeCashFlow).toBeCloseTo(132e6, 2);
    expect(cleanRep.metrics.latestEndingCash).toBeCloseTo(322e6, 2);
    expect(cleanRep.checks.some((c) => c.title.includes("Working Capital Cash Bridge: ΔAccounts Receivable") && c.status === "PASS")).toBe(true);
    expect(cleanRep.checks.some((c) => c.title.includes("ASU 2016-18 Cash & Restricted Cash Reconciliation") && c.status === "PASS")).toBe(true);

    // 26-Pillar IC Deal-Room integration & EXACT 100% normalized weights!
    const dr = runExecutiveDiligenceSuite({ xlsxModel: cleanModel });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(26);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const cfPillar = dr.pillars.find((p) => p.id === "CASHFLOW_ASC230");
    expect(cfPillar).toBeDefined();
    expect(cfPillar!.status).toBe("PASS");
    expect(cfPillar!.score).toBe(100);

    // XLSX Export with live =COUNTIF & Memo
    const expBytes = exportCashFlowAuditXlsx(cleanRep, { clientName: "Summit Industrial Corp" });
    const expModel = await parseXlsxBytes(expBytes, "exp_cf.xlsx");
    expect(expModel.sheets.map((s) => s.name)).toContain("_Crossfoot_CashFlow_Audit");
    expect(expModel.sheets.map((s) => s.name)).toContain("_Crossfoot_CashFlow_Sched");
    expect(expModel.sheets[0]!.cells.get("B2")!.evaluatedValue).toBe(cleanRep.passCount);
    const memo = buildCashFlowAuditMemoMarkdown(cleanRep, { clientName: "Summit Industrial Corp" });
    expect(memo).toContain("ASC 230");
    expect(memo).toContain("Summit Industrial Corp");

    // 2. Broken Cash Flow: Working Capital Sign-Flip on AR + CapEx Sign-Flip on FCF + Restricted Cash Break + Cash Conversion Divergence Watch
    const brokenBytes = buildCleanXlsxBytes([
      {
        name: "Balance_Sheet",
        rows: [
          ["Balance Sheet (EUR in millions)", "FY 2024", "FY 2025"],
          ["Accounts Receivable", 100, 140], // +40 AR increase -> true CF impact = -40!
        ],
      },
      {
        name: "IAS7_Broken_CF",
        rows: [
          ["IAS 7 Statement of Cash Flows (EUR in millions)", "FY 2025"],
          ["Operating Activities", ""],
          ["Net Income", 100],
          ["Changes in Accounts Receivable", 40], // SIGN-FLIP (+40 instead of -40)!
          ["Net Cash Provided by Operating Activities", 30], // 140 != 30 -> OCF Break + Cash Conversion 30% < 50% WARNING!
          ["Investing Activities", ""],
          ["Capital Expenditures", -25],
          ["Net Cash Used in Investing Activities", -25],
          ["Financing Activities", ""],
          ["Dividends Paid", -10],
          ["Net Cash Used in Financing Activities", -10],
          ["Net Change in Cash", -5],
          ["Beginning Cash", 100],
          ["Ending Cash, Cash Equivalents and Restricted Cash", 95],
          ["Ending Cash and Cash Equivalents", 80],
          ["Ending Restricted Cash", 10], // 80 + 10 = 90 != 95 -> Restricted Cash Break!
          ["Free Cash Flow", 55], // 30 + 25 = 55 instead of 30 - 25 = 5 -> CapEx Sign-Flip Break!
        ],
      },
    ]);
    const brokenModel = await parseXlsxBytes(brokenBytes, "cf_broken.xlsx");
    const brokenRep = runCashFlowAudit({ xlsxModel: brokenModel });
    expect(brokenRep.currency).toBe("EUR");
    expect(brokenRep.metrics.standardLabel).toBe("IAS 7");
    expect(brokenRep.overallStatus).toBe("FAIL");
    expect(brokenRep.checks.some((c) => c.title.includes("Working Capital Sign-Flip Break: ΔAccounts Receivable") && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.title.includes("Free Cash Flow CapEx Sign-Flip Break") && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.title.includes("ASU 2016-18 Restricted Cash Reconciliation Break") && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.title.includes("Earnings Cash-Conversion Divergence Watch") && c.status === "WARNING")).toBe(true);

    // 3. CLI `crossfoot cashflow` E2E
    const dir = mkdtempSync(join(tmpdir(), "cf-v48-cashflow-"));
    try {
      const cleanPath = join(dir, "clean_cf.xlsx");
      const brokenPath = join(dir, "broken_cf.xlsx");
      const outXlsx = join(dir, "out_cf.xlsx");
      const outMemo = join(dir, "out_cf.md");
      writeFileSync(cleanPath, cleanBytes);
      writeFileSync(brokenPath, brokenBytes);

      const okCode = await runCli([
        "cashflow",
        cleanPath,
        "--client",
        "Summit Industrial Corp",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(okCode).toBe(0);
      expect(readFileSync(outMemo, "utf8")).toContain("Summit Industrial Corp");
      const failCode = await runCli(["cashflow", brokenPath, "--fail-on-red"]);
      expect(failCode).toBe(2);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("603 Canonical Institutional Excel, Sheets & ODF Functions (+10 New: IMSUB_ADD, IMSUM_ADD, IMPRODUCT_ADD, IMDIV_ADD, IMPOWER_ADD, IMSQRT_ADD, IMEXP_ADD, IMLN_ADD, IMSIN_ADD, IMCOS_ADD)", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Cplx603",
          rows: [
            ["10+7i", "3+2i", "3+4i"],
            ["8+4i", "2+i", "5+12i"],
          ],
        },
      ]),
      "cplx603.xlsx",
    );
    const sh = wb.sheets[0]!;
    const evalF = (f: string) =>
      evaluateFormula(f, {
        currentSheet: "Cplx603",
        getCellValue: (_sh, col, row) => {
          const c = sh.cells.get(`${String.fromCharCode(64 + col)}${row}`);
          const v = c?.evaluatedValue ?? c?.cachedValue ?? null;
          return { status: "OK" as const, value: typeof v === "string" || typeof v === "number" ? v : null };
        },
      });

    expect(evalF('=IMSUB_ADD("10+7i","3+2i")').value).toBe("7+5i");
    expect(evalF('=IMSUM_ADD("2+3i","4-5i","1+2i")').value).toBe("7");
    expect(evalF('=IMPRODUCT_ADD("2+3i","4-i")').value).toBe("11+10i");
    expect(evalF('=IMDIV_ADD("11+10i","4-i")').value).toBe("2+3i");
    expect(Number(evalF('=IMREAL_ADD(IMPOWER_ADD("3+4i",2))').value)).toBeCloseTo(-7, 10);
    expect(Number(evalF('=IMABS_ADD(IMSQRT_ADD("3+4i"))').value)).toBeCloseTo(Math.sqrt(5), 10);
    expect(Number(evalF('=IMREAL_ADD(IMEXP_ADD("1+0i"))').value)).toBeCloseTo(Math.E, 10);
    expect(Number(evalF('=IMREAL_ADD(IMLN_ADD("3+4i"))').value)).toBeCloseTo(Math.log(5), 10);
    expect(Number(evalF('=IMREAL_ADD(IMSIN_ADD("1+0i"))').value)).toBeCloseTo(Math.sin(1), 10);
    expect(Number(evalF('=IMREAL_ADD(IMCOS_ADD("1+0i"))').value)).toBeCloseTo(Math.cos(1), 10);

    // Multi-range ARRAYFORMULA broadcast on new *_ADD complex functions!
    const subArr = evalF("=ARRAYFORMULA(IMSUB_ADD(A1:A2, B1:B2))");
    expect(subArr.status).toBe("OK");
    expect(subArr.matrix).toEqual([["7+5i"], ["6+3i"]]);
  });

  test("Web Studio v4.8.0 DOM & Strict CSP Invariants (#open-cashflow-btn, #cashflow-panel, 26 Pillars, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(html).toContain('id="open-cashflow-btn"');
    expect(html).toContain('id="cashflow-panel"');
    expect(html).toContain('id="cashflow-summary-grid"');
    expect(html).toContain('id="cashflow-checks-tbody"');
    expect(html).toMatch(/\b(?:2[6-9]|[3-9]\d)\s+Pillars\b/);
    expect(html).toMatch(/Crossfoot v(?:[4-9]|[1-9]\d+)\.\d+\.\d+/);
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
  });
});
