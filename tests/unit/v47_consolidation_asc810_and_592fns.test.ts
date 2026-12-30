import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  buildConsolidationAuditMemoMarkdown,
  runConsolidationAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportConsolidationAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v4.7.0 — ASC 810 / ASC 323 & IFRS 10 Consolidation, NCI & Equity-Method Engine, 25-Pillar Deal-Room & 592 Canonical Functions (+10 New)", () => {
  test("Institutional ASC 810/323 Consolidation Audit verifies Consolidating Worksheet Roll-Up, IC Eliminations, Unrealized Inventory Profit, NCI Rollforward & Attribution, Equity-Method Rollforward, 25-Pillar Deal-Room & CLI", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[4-9]|[1-9]\d+)\.\d+\.\d+/);

    // 1. Clean 2-tab Institutional Consolidation Workbook: Tab 1 Consolidating Worksheet + Tab 2 Multi-Period NCI & Equity-Method Schedule
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "Consolidating_WS",
        rows: [
          ["ASC 810 Consolidating Financial Statements (USD in millions)", "", "", "", "", ""],
          ["Line Item", "Parent", "Sub US", "Sub EMEA", "Eliminations", "Consolidated"],
          ["External Revenue", 500, 300, 200, 0, 1000],
          ["Intercompany Revenue", 80, 0, 0, -80, 0],
          ["Intercompany COGS", 0, -80, 0, 80, 0],
          ["Operating Income", 120, 75, 45, 0, 240],
          ["Net Income", 90, 50, 30, 0, 170],
          ["Cash", 100, 60, 40, 0, 200],
          ["Intercompany Receivables", 45, 0, 0, -45, 0],
          ["Investment in Subsidiaries", 250, 0, 0, -250, 0],
          ["Other Assets", 405, 290, 160, 0, 855],
          ["Total Assets", 800, 350, 200, -295, 1055],
          ["Intercompany Payables", 0, 45, 0, -45, 0],
          ["External Debt & Liabilities", 300, 105, 50, 0, 455],
          ["Total Liabilities", 300, 150, 50, -45, 455],
          ["Total Equity", 500, 200, 150, -250, 600],
          ["Total Liabilities and Equity", 800, 350, 200, -295, 1055],
        ],
      },
      {
        name: "NCI_and_EquityMethod",
        rows: [
          ["ASC 810 NCI & ASC 323 Equity-Method Schedule (USD in millions)", "FY 2024", "FY 2025"],
          ["Intercompany Unrealized Profit", "", ""],
          ["Ending Intercompany Inventory", 40, 50],
          ["Intercompany Gross Margin", { value: 0.3, styleIdx: 2 }, { value: 0.3, styleIdx: 2 }],
          ["Unrealized Intercompany Profit", 12, 15],
          ["", "", ""],
          ["Non-Controlling Interest (NCI)", "", ""],
          ["Consolidated Net Income", 150, 170],
          ["Net Income Attributable to Parent", 140, 158],
          ["Subsidiary Net Income", 50, 60],
          ["NCI Ownership %", { value: 0.2, styleIdx: 2 }, { value: 0.2, styleIdx: 2 }],
          ["Beginning NCI", 80, 87],
          ["Net Income Attributable to NCI", 10, 12],
          ["NCI OCI", 2, 1],
          ["NCI Dividends Paid", -5, -6],
          ["Ending NCI", 87, 94],
          ["", "", ""],
          ["Equity-Method Investments (ASC 323)", "", ""],
          ["Affiliate Net Income", 60, 80],
          ["Equity-Method Ownership %", { value: 0.3, styleIdx: 2 }, { value: 0.3, styleIdx: 2 }],
          ["Beginning Equity-Method Investment", 100, 113],
          ["Equity in Earnings of Affiliates", 18, 24],
          ["Dividends Received from Affiliates", -4, -6],
          ["Basis Difference Amortization", -1, -1],
          ["Ending Equity-Method Investment", 113, 130],
        ],
      },
    ]);
    const cleanModel = await parseXlsxBytes(cleanBytes, "consol_clean.xlsx");
    const cleanRep = runConsolidationAudit({ xlsxModel: cleanModel });
    expect(cleanRep.overallStatus).toBe("PASS");
    expect(cleanRep.failCount).toBe(0);
    expect(cleanRep.warningCount).toBe(0);
    expect(cleanRep.passCount).toBeGreaterThanOrEqual(25);
    expect(cleanRep.metrics.hasConsolidatingWorksheet).toBe(true);
    expect(cleanRep.metrics.entityColumnCount).toBe(3);
    expect(cleanRep.metrics.latestEndNci).toBeCloseTo(94e6, 2);
    expect(cleanRep.metrics.latestEndEquityMethod).toBeCloseTo(130e6, 2);
    expect(cleanRep.metrics.latestUnrealizedIcProfit).toBeCloseTo(15e6, 2);

    // 25-Pillar IC Deal-Room integration & EXACT 100% normalized weights!
    const dr = runExecutiveDiligenceSuite({ xlsxModel: cleanModel });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(25);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const conPillar = dr.pillars.find((p) => p.id === "CONSOLIDATION_ASC810");
    expect(conPillar).toBeDefined();
    expect(conPillar!.status).toBe("PASS");
    expect(conPillar!.score).toBe(100);

    // 3-Tab XLSX Export with live =COUNTIF & Memo
    const expBytes = exportConsolidationAuditXlsx(cleanRep, { clientName: "Apex Global Holdings" });
    const expModel = await parseXlsxBytes(expBytes, "exp_consol.xlsx");
    expect(expModel.sheets.map((s) => s.name)).toContain("_Crossfoot_Consol_Audit");
    expect(expModel.sheets.map((s) => s.name)).toContain("_Crossfoot_Consol_Rollup");
    expect(expModel.sheets.map((s) => s.name)).toContain("_Crossfoot_Consol_Sched");
    expect(expModel.sheets[0]!.cells.get("B2")!.evaluatedValue).toBe(cleanRep.passCount);
    const memo = buildConsolidationAuditMemoMarkdown(cleanRep, { clientName: "Apex Global Holdings" });
    expect(memo).toContain("ASC 810");
    expect(memo).toContain("Apex Global Holdings");

    // 2. Broken Consolidation Workbook: Uneliminated IC Receivables + Roll-Up Break + Unrealized IC Profit Break + NCI Attribution Break + Negative Equity-Method Carrying Value
    const brokenBytes = buildCleanXlsxBytes([
      {
        name: "IFRS10_Broken_WS",
        rows: [
          ["IFRS 10 Consolidating Worksheet (EUR in millions)", "", "", "", ""],
          ["Line Item", "Parent", "Sub EU", "Eliminations", "Consolidated"],
          ["External Revenue", 300, 200, 0, 520], // 500 != 520 -> Roll-Up FAIL!
          ["Intercompany Receivables", 40, 0, -25, 15], // Residual 15 != 0 -> Uneliminated IC FAIL!
          ["Intercompany Payables", 0, 40, -40, 0],
        ],
      },
      {
        name: "NCI_EM_Broken",
        rows: [
          ["IFRS 10 / IAS 28 Schedule (EUR in millions)", "FY 2025"],
          ["Ending Intercompany Inventory", 50],
          ["Intercompany Gross Margin", { value: 0.4, styleIdx: 2 }],
          ["Unrealized Intercompany Profit", 10], // Expected 20 -> FAIL!
          ["Consolidated Net Income", 100],
          ["Net Income Attributable to Parent", 85],
          ["Net Income Attributable to NCI", 10], // 85 + 10 = 95 != 100 -> Attribution FAIL!
          ["Beginning Equity-Method Investment", 10],
          ["Equity in Earnings of Affiliates", -15],
          ["Ending Equity-Method Investment", -5], // Negative carrying value -> ASC 323-10-35-20 FAIL!
        ],
      },
    ]);
    const brokenModel = await parseXlsxBytes(brokenBytes, "consol_broken.xlsx");
    const brokenRep = runConsolidationAudit({ xlsxModel: brokenModel });
    expect(brokenRep.currency).toBe("EUR");
    expect(brokenRep.metrics.standardLabel).toBe("IFRS 10 / IAS 28");
    expect(brokenRep.overallStatus).toBe("FAIL");
    expect(brokenRep.checks.some((c) => c.title.includes("Consolidating Roll-Up Break") && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.title.includes("Uneliminated Intercompany Balance Break") && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.title.includes("Unrealized Intercompany Profit in Inventory Break") && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.title.includes("Consolidated Net Income Attribution Break") && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.title.includes("Negative Equity-Method Carrying Value") && c.status === "FAIL")).toBe(true);

    // 3. CLI `crossfoot consolidate` E2E
    const dir = mkdtempSync(join(tmpdir(), "cf-v47-consol-"));
    try {
      const cleanPath = join(dir, "clean_consol.xlsx");
      const brokenPath = join(dir, "broken_consol.xlsx");
      const outXlsx = join(dir, "out_consol.xlsx");
      const outMemo = join(dir, "out_consol.md");
      writeFileSync(cleanPath, cleanBytes);
      writeFileSync(brokenPath, brokenBytes);

      const okCode = await runCli([
        "consolidate",
        cleanPath,
        "--client",
        "Apex Global Holdings",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(okCode).toBe(0);
      expect(readFileSync(outMemo, "utf8")).toContain("Apex Global Holdings");
      const failCode = await runCli(["consolidate", brokenPath, "--fail-on-red"]);
      expect(failCode).toBe(2);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("592 Canonical Institutional Excel, Sheets & ODF Functions (+10 New: COMPLEX_ADD, IMABS_ADD, IMAGINARY_ADD, IMARGUMENT_ADD, IMCONJUGATE_ADD, DELTA_ADD, GESTEP_ADD, YEARFRAC_ADD, EDATE_ADD, EOMONTH_ADD)", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Eng592",
          rows: [
            ["3+4i", 10],
            ["5-12i", 20],
          ],
        },
      ]),
      "eng592.xlsx",
    );
    const sh = wb.sheets[0]!;
    const evalF = (f: string) =>
      evaluateFormula(f, {
        currentSheet: "Eng592",
        getCellValue: (_sh, col, row) => {
          const c = sh.cells.get(`${String.fromCharCode(64 + col)}${row}`);
          const v = c?.evaluatedValue ?? c?.cachedValue ?? null;
          return { status: "OK" as const, value: typeof v === "string" || typeof v === "number" ? v : null };
        },
      });

    expect(evalF('=COMPLEX_ADD(3, -4, "j")').value).toBe("3-4j");
    expect(evalF('=IMABS_ADD("5-12i")').value).toBe(13);
    expect(evalF('=IMAGINARY_ADD("7-9.5i")').value).toBe(-9.5);
    expect(Number(evalF('=IMARGUMENT_ADD("1+1i")').value)).toBeCloseTo(Math.PI / 4, 12);
    expect(evalF('=IMCONJUGATE_ADD("6-8i")').value).toBe("6+8i");
    expect(evalF("=DELTA_ADD(42, 42)").value).toBe(1);
    expect(evalF("=DELTA_ADD(42, 41)").value).toBe(0);
    expect(evalF("=GESTEP_ADD(-3, -5)").value).toBe(1);
    expect(evalF("=GESTEP_ADD(-6, -5)").value).toBe(0);
    expect(Number(evalF("=YEARFRAC_ADD(DATE(2025,1,15), DATE(2025,7,15), 1)").value)).toBeCloseTo(181 / 365, 10);
    expect(evalF("=EDATE_ADD(DATE(2024,1,31), 1)").value).toBe(45351);
    expect(evalF("=EOMONTH_ADD(DATE(2025,1,15), 1)").value).toBe(45716);

    // ARRAYFORMULA broadcast on 1-arg & 2-arg new *_ADD functions!
    const absArr = evalF("=ARRAYFORMULA(IMABS_ADD(A1:A2))");
    expect(absArr.status).toBe("OK");
    expect(absArr.matrix).toEqual([[5], [13]]);
    const stepArr = evalF("=ARRAYFORMULA(GESTEP_ADD(B1:B2, 15))");
    expect(stepArr.status).toBe("OK");
    expect(stepArr.matrix).toEqual([[0], [1]]);
  });

  test("Web Studio v4.7.0 DOM & Strict CSP Invariants (#open-consolidation-btn, #consolidation-panel, 25 Pillars, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(html).toContain('id="open-consolidation-btn"');
    expect(html).toContain('id="consolidation-panel"');
    expect(html).toContain('id="consolidation-summary-grid"');
    expect(html).toContain('id="consolidation-checks-tbody"');
    expect(html).toMatch(/\b(?:2[5-9]|[3-9]\d)\s+Pillars\b/);
    expect(html).toMatch(/Crossfoot v(?:[4-9]|[1-9]\d+)\.\d+\.\d+/);
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
  });
});
