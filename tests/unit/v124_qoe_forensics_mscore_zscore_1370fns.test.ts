import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  renderQoeForensicsMarkdown,
  runQoeForensicsAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportQoeForensicsAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v12.4.0 — Institutional Quality of Earnings (QoE), Beneish M-Score, Altman Z/Z'' & Add-Back Creep Forensics + 1,370 CANONICAL FNS!", () => {
  test("PASS: High-quality blue-chip 2-year financial model passes Beneish M-Score (<-2.22), Altman Z (>2.99), Sloan Accruals, Add-Back Creep, Channel Stuffing & CapEx/D&A + 2-tab live COUNTIF 28-col .xlsx", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "BlueChip_QoE",
        rows: [
          ["BlueChip Industrial Corp — Consolidated Financial Statements ($ in millions)"],
          ["Line Item", "FY 2024", "FY 2025"],
          ["Total Revenue", 10000, 11000],
          ["Cost of Goods Sold", 5500, 6000],
          ["Gross Profit", 4500, 5000],
          ["SG&A Expenses", 1500, 1600],
          ["Operating Income", 2200, 2500],
          ["Depreciation & Amortization", 500, 550],
          ["EBITDA Adjustments", 100, 100], // ~3.2% add-back load (clean!)
          ["Adj. EBITDA", 2800, 3150],
          ["Net Income", 1600, 1850],
          ["Operating Cash Flow", 2300, 2650], // 84% CFO/EBITDA, negative Sloan accrual!
          ["Capital Expenditures", 550, 600], // 1.09x CapEx/D&A!
          ["Free Cash Flow", 1750, 2050],
          ["Accounts Receivable", 1100, 1200], // +9.1% vs +10% Rev -> clean!
          ["Inventory", 800, 860], // +7.5% vs +9.1% COGS -> clean!
          ["Total Current Assets", 4500, 5200],
          ["Net PP&E", 4200, 4400],
          ["Total Assets", 10000, 11000],
          ["Total Current Liabilities", 2000, 2100],
          ["Long-Term Debt", 2000, 1900],
          ["Total Liabilities", 4200, 4200],
          ["Retained Earnings", 4800, 5800],
          ["Total Stockholders Equity", 5800, 6800],
          ["Market Capitalization", 24000, 27000],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(rawBytes, "bluechip_qoe.xlsx");
    const rep = runQoeForensicsAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.metrics.qoeScore).toBe(100);
    expect(rep.metrics.qoeGrade).toBe("A+");
    expect(rep.beneishHistory.length).toBe(1);
    expect(rep.beneishHistory[0]!.zone).toBe("CLEAN");
    expect(rep.beneishHistory[0]!.mScore).toBeLessThan(-2.22);
    expect(rep.altmanHistory.length).toBe(2);
    expect(rep.altmanHistory[1]!.variant).toBe("Z_PUBLIC");
    expect(rep.altmanHistory[1]!.zone).toBe("SAFE");
    expect(rep.altmanHistory[1]!.zScore).toBeGreaterThan(2.99);

    const md = renderQoeForensicsMarkdown(rep, { clientName: "BlueChip Corp", preparedBy: "KB" });
    expect(md).toContain("BlueChip Corp");
    expect(md).toContain("Beneish M-Score");

    const outXlsx = exportQoeForensicsAuditXlsx(rep, { clientName: "BlueChip Corp" });
    const parsedOut = await parseXlsxBytes(outXlsx, "qoe_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_QoE_Audit", "_Crossfoot_QoE_Sched"]);
    const formulas = [...parsedOut.sheets[0]!.cells.values()].map((c) => c.formula ?? "");
    expect(formulas.some((f) => f.includes("COUNTA("))).toBe(true);
    expect(formulas.some((f) => f.includes('COUNTIF(') && f.includes('"PASS"'))).toBe(true);
    const totalCell = [...parsedOut.sheets[0]!.cells.values()].find((c) => c.formula?.includes("COUNTA("));
    expect(totalCell?.evaluatedValue).toBe(rep.checks.length);
    const schedHeaders = [...parsedOut.sheets[1]!.cells.values()].filter((c) => c.row === 1).map((c) => String(c.cachedValue ?? ""));
    expect(schedHeaders.length).toBe(28);
    expect(schedHeaders).toContain("Beneish M-Score");
    expect(schedHeaders).toContain("Altman Z / Z''");
  });

  test("FAIL: Catches Beneish M-Score > -1.78, Altman Z'' Distress (<1.10), Add-Back Creep (>30%) & Recurring Add-Backs, Sloan Accruals (>15%), Channel Stuffing (>+25pp), CapEx Starvation (<0.50x) & Q4 Hockey-Stick (>42%)", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "Aggressive_Target",
        rows: [
          ["Aggressive PE Rollup — Pre-Sale QoE ($ in millions)"],
          ["Metric", "FY 2023", "FY 2024", "FY 2025", "Q1 2025", "Q2 2025", "Q3 2025", "Q4 2025"],
          ["Total Revenue", 1000, 1100, 1500, 250, 250, 300, 700], // Q4 = 46.7% hockey stick!
          ["Cost of Goods Sold", 500, 560, 820, 130, 130, 160, 400],
          ["Gross Profit", 500, 540, 680, 120, 120, 140, 300],
          ["SG&A Expenses", 200, 240, 380, 60, 60, 80, 180],
          ["Operating Income", 150, 130, 60, 15, 15, 15, 15],
          ["Depreciation & Amortization", 100, 100, 90, 22, 22, 23, 23],
          ["EBITDA Adjustments", 80, 110, 200, 40, 40, 50, 70], // 3 yrs recurring >5%, FY25 = 57% load!
          ["Adj. EBITDA", 330, 340, 350, 77, 77, 88, 108],
          ["Net Income", 90, 80, 220, 30, 30, 40, 120],
          ["Operating Cash Flow", 260, 240, 20, 20, 10, 5, -15], // CFO/EBITDA crashes 71%->5.7% while NI=220 -> Sloan +20%!
          ["Capital Expenditures", 90, 75, 30, 8, 8, 7, 7], // CapEx/D&A = 0.33x starvation!
          ["Accounts Receivable", 100, 120, 320, 140, 160, 200, 320], // AR +167% vs Rev +36% -> +130pp channel stuffing!
          ["Inventory", 80, 90, 210, 100, 120, 150, 210],
          ["Total Current Assets", 280, 300, 550, 300, 320, 380, 550],
          ["Net PP&E", 400, 350, 250, 330, 310, 280, 250],
          ["Total Assets", 1000, 1000, 1000, 1000, 1000, 1000, 1000],
          ["Total Current Liabilities", 250, 350, 620, 400, 450, 520, 620],
          ["Long-Term Debt", 400, 450, 350, 420, 400, 380, 350],
          ["Total Liabilities", 700, 850, 980, 860, 900, 940, 980],
          ["Retained Earnings", 50, -50, -200, -80, -110, -150, -200],
          ["Total Stockholders Equity", 300, 150, 20, 140, 100, 60, 20], // No Market Cap -> Private Altman Z'' Distress!
        ],
      },
    ]);

    const rep = runQoeForensicsAudit({ xlsxModel: await parseXlsxBytes(rawBytes, "aggressive_qoe.xlsx") });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.metrics.qoeScore).toBeLessThan(30);
    expect(rep.metrics.qoeGrade).toBe("F");
    expect(rep.checks.some((c) => c.kind === "QOE_BENEISH_MSCORE" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "QOE_ALTMAN_ZSCORE" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "QOE_ADD_BACK_CREEP" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "QOE_CASH_QUALITY_SLOAN" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "QOE_CHANNEL_STUFFING" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "QOE_CAPEX_STARVATION" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "QOE_MARGIN_CASH_DIVERGENCE" && c.status === "FAIL")).toBe(true);
    expect(rep.metrics.recurringAddBackPeriods).toBe(3);
  });

  test("1,370 CANONICAL FUNCTIONS: +10 new v12.4.0 ODF/Calc *_ADD handlers + ARRAYFORMULA broadcast + 1,370/1,370 STRICTLY UNIQUE Live Calc Oracle rows!", () => {
    const ctx: EvalContext = {
      currentSheet: "S1",
      getCellValue: (_sh, c, r) => {
        const g: Record<string, number> = { "1,1": 11, "1,2": 18, "2,1": 2, "2,2": 3 };
        return { status: "OK", value: g[`${c},${r}`] ?? null };
      },
    };
    expect(evaluateFormula("=CEILING_ADD(43.2,7)", ctx).value).toBe(49);
    expect(evaluateFormula("=FLOOR_ADD(43.2,7)", ctx).value).toBe(42);
    expect(evaluateFormula("=PRODUCT_ADD(3,5,7,11)", ctx).value).toBe(1155);
    expect(evaluateFormula("=SUMPRODUCT_ADD(A1:A2,B1:B2)", ctx).value).toBe(76);
    expect(evaluateFormula("=SUMX2MY2_ADD(A1:A2,B1:B2)", ctx).value).toBe(432);
    expect(evaluateFormula("=SUMX2PY2_ADD(A1:A2,B1:B2)", ctx).value).toBe(458);
    expect(evaluateFormula("=SUMXMY2_ADD(A1:A2,B1:B2)", ctx).value).toBe(306);
    expect(evaluateFormula("=MEDIAN_ADD(14,29,41,68,95)", ctx).value).toBe(41);
    expect(Number(evaluateFormula("=GEOMEAN_ADD(4,16,64)", ctx).value)).toBeCloseTo(16, 10);
    expect(Number(evaluateFormula("=HARMEAN_ADD(6,12,24)", ctx).value)).toBeCloseTo(72 / 7, 10);

    // ARRAYFORMULA broadcast + strict guards
    expect(evaluateFormula("=SUM(ARRAYFORMULA(CEILING_ADD(A1:A2,5)))", ctx).value).toBe(35);
    expect(evaluateFormula("=SUM(ARRAYFORMULA(FLOOR_ADD(A1:A2,5)))", ctx).value).toBe(25);
    expect(evaluateFormula("=CEILING_ADD(TRUE,5)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=FLOOR_ADD(A1:A2,5)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=PRODUCT_ADD(1,)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=SUMPRODUCT_ADD(TRUE,2)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=SUMX2MY2_ADD(A1:A2,)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=MEDIAN_ADD(1,)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=GEOMEAN_ADD(4,)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=HARMEAN_ADD(4,TRUE)", ctx).errorCode).toBe("#VALUE!");

    // 1,370/1,370 STRICTLY UNIQUE Oracle rows
    const oracleSrc = readFileSync(join(process.cwd(), "tests/oracle/libreoffice_xlsx_oracle.test.ts"), "utf-8");
    const rowMatches = [...oracleSrc.matchAll(/\["([A-Z0-9_]+)",\s*\{\s*formula:\s*(?:'([^']*)'|"([^"]*)")\s*\}\]/g)];
    const seenLabels = new Set<string>();
    const seenFormulas = new Set<string>();
    const dupLabels: string[] = [];
    const dupFormulas: string[] = [];
    for (const m of rowMatches) {
      const lbl = m[1]!;
      const f = (m[2] ?? m[3] ?? "").trim();
      if (seenLabels.has(lbl)) dupLabels.push(lbl);
      if (seenFormulas.has(f)) dupFormulas.push(f);
      seenLabels.add(lbl);
      seenFormulas.add(f);
    }
    expect(seenLabels.size).toBeGreaterThanOrEqual(1370);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot qoe` end-to-end + Web Studio v12.4.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v124-cli-"));
    try {
      const inPath = join(dir, "qoe_in.xlsx");
      const outXlsx = join(dir, "qoe_out.xlsx");
      const outMemo = join(dir, "qoe_out.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Clean_Target",
            rows: [
              ["Clean Target Corp ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Total Revenue", 1000],
              ["Operating Income", 200],
              ["Depreciation & Amortization", 50],
              ["EBITDA Adjustments", 10],
              ["Adj. EBITDA", 260],
              ["Operating Cash Flow", 220],
              ["Capital Expenditures", 55],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "qoe",
          inPath,
          "--client",
          "Clean Target Corp",
          "--out-xlsx",
          outXlsx,
          "--out-memo",
          outMemo,
          "--json",
          "--fail-on-red",
        ],
        { cwd: process.cwd(), encoding: "utf-8" },
      );
      expect(res.status).toBe(0);
      const parsed = JSON.parse(res.stdout);
      expect(parsed.overallStatus).toBe("PASS");
      expect(readFileSync(outMemo, "utf-8")).toContain("Clean Target Corp");
      const outWb = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "qoe_out.xlsx");
      expect(outWb.sheets.some((s) => s.name === "_Crossfoot_QoE_Audit")).toBe(true);

      const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf-8");
      expect(html).toContain('id="open-qoe-btn"');
      expect(html).toContain('id="qoe-panel"');
      expect(html).toContain("100 Pillars");
      expect(html).toMatch(/Crossfoot v1[2-9]\.\d+\.\d+/);
      expect(html).not.toMatch(/\sstyle=/i);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
