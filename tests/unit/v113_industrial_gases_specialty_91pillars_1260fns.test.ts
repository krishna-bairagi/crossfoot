import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  CROSSFOOT_VERSION,
  renderIndustrialGasesAuditMarkdown,
  runExecutiveDiligenceSuite,
  runIndustrialGasesSpecialtyMaterialsAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportIndustrialGasesAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { evaluateFormula, type EvalContext } from "../../packages/xlsx/src/formula.ts";

describe("Crossfoot v11.3.0 — Institutional Industrial Gases, Specialty Coatings, Adhesives & Electronic Materials (#91), 91-Pillar Deal-Room & 1,260 CANONICAL FNS!", () => {
  test("PASS: Clean Linde / Air Liquide 2-period schedule ties all 16 proofs + 2 carryforwards + 58-col 2-tab live COUNTIF .xlsx export", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "LIN_IndGases",
        rows: [
          ["Linde plc — Institutional Industrial Gases & Backlog Supplement ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["On-Site Gases Revenue", 10500, 11400],
          ["Merchant Liquid Revenue", 12000, 12600],
          ["Packaged Gases Revenue", 10500, 11000],
          ["Total Revenue", 33000, 35000],
          ["On-Site Revenue Mix %", 31.82, 32.57],
          ["Volume Growth %", 1.5, 2.0],
          ["Price / Mix Growth %", 2.5, 3.0],
          ["Energy Cost Pass-Through %", -0.5, 1.0],
          ["FX / M&A Impact %", -1.0, 0.06],
          ["Reported Revenue Growth %", 2.5, 6.06],
          ["Beginning Sale-of-Gas Backlog", 7000, 7800],
          ["New Project Signings", 2400, 2600],
          ["Project Start-Ups", 1600, 1900],
          ["Ending Sale-of-Gas Backlog", 7800, 8500],
          ["Beginning On-Site Plants", 520, 540],
          ["On-Site Plants Started", 25, 30],
          ["On-Site Plants Retired", 5, 4],
          ["Ending On-Site Plants", 540, 566],
          ["Energy Cost Pass-Through Revenue", 3000, 3200],
          ["Base Revenue ex-Pass-Through", 30000, 31800],
          ["Energy & Raw Material Cost", 9900, 10150],
          ["Energy & Raw Material % of Revenue", 30.0, 29.0],
          ["Cost of Sales", 17160, 17850],
          ["Gross Profit", 15840, 17150],
          ["Gross Margin %", 48.0, 49.0],
          ["R&D Expense", 330, 350],
          ["R&D Intensity %", 1.0, 1.0],
          ["SG&A Expense", 5610, 5950],
          ["Operating Income", 9900, 10850],
          ["Operating Margin %", 30.0, 31.0],
          ["Depreciation & Amortization", 2640, 2800],
          ["Adjusted EBITDA", 12540, 13650],
          ["Adjusted EBITDA Margin %", 38.0, 39.0],
          ["Growth CapEx", 2400, 2700],
          ["Maintenance CapEx", 2220, 2200],
          ["Total CapEx", 4620, 4900],
          ["CapEx Intensity %", 14.0, 14.0],
          ["Operating Cash Flow", 10200, 11400],
          ["Free Cash Flow", 5580, 6500],
          ["FCF Conversion %", 44.5, 47.62],
          ["NOPAT", 7920, 8680],
          ["Invested Capital", 48000, 50000],
          ["Return on Capital (ROC %)", 16.5, 17.71],
          ["Cash Dividends Paid", 2600, 2800],
          ["Dividend Coverage", 2.15, 2.32],
          ["Total Debt", 21000, 22000],
          ["Cash and Cash Equivalents", 5000, 5500],
          ["Net Debt", 16000, 16500],
          ["Net Debt / Adj. EBITDA", 1.28, 1.21],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "linde_2025.xlsx");
    const rep = runIndustrialGasesSpecialtyMaterialsAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(46);
    expect(rep.checks.some((c) => c.kind === "IGAS_CAPEX_SPLIT_PROOF" && c.unit === "MONEY" && c.status === "PASS")).toBe(true);
    expect(rep.metrics.subsector).toBe("INDUSTRIAL_GASES_ONSITE");
    expect(rep.metrics.latestTotalRevenue).toBeCloseTo(35e9, -6);
    expect(rep.metrics.latestEndBacklog).toBeCloseTo(8.5e9, -6);
    expect(rep.metrics.latestEndPlants).toBe(566);
    expect(rep.metrics.latestAdjEbitdaMarginPct).toBeCloseTo(39.0, 1);
    expect(rep.metrics.latestRocPct).toBeCloseTo(17.71, 1);

    const md = renderIndustrialGasesAuditMarkdown(rep, { clientName: "Linde plc" });
    expect(md).toContain("Industrial Gases, Specialty Coatings, Adhesives & Electronic Materials");
    expect(md).toContain("$35.00B");

    const expBytes = exportIndustrialGasesAuditXlsx(rep, { clientName: "Linde plc" });
    const expWb = await parseXlsxBytes(expBytes, "linde_audit.xlsx");
    expect(expWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_IndGas_Audit", "_Crossfoot_IndGas_Sched"]);
    const schedSheet = expWb.sheets.find((s) => s.name === "_Crossfoot_IndGas_Sched")!;
    expect([...schedSheet.cells.values()].filter((c) => c.row === 1).length).toBe(58);
  });

  test("FAIL & 5 Peer-Tiered AMBER Watches: catches Rev Mix break, Price < 0%, EBITDA < 28%, CapEx > 22%, ROC < 12% & Leverage > 3.0x", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "APD_Stress",
        rows: [
          ["Air Products & Chemicals — Stress Case ($ in millions)"],
          ["Metric", "FY 2025"],
          ["On-Site Gases Revenue", 6000],
          ["Merchant Liquid Revenue", 5000],
          ["Total Revenue", 12000], // $1B break!
          ["Volume Growth %", 1.0],
          ["Price / Mix Growth %", -1.5], // < 0% watch!
          ["Reported Revenue Growth %", -0.5],
          ["Operating Income", 2100],
          ["Depreciation & Amortization", 900],
          ["Adjusted EBITDA", 3000],
          ["Adjusted EBITDA Margin %", 25.0], // < 28% watch!
          ["Growth CapEx", 2400],
          ["Maintenance CapEx", 600],
          ["Total CapEx", 3000],
          ["CapEx Intensity %", 25.0], // > 22% watch!
          ["NOPAT", 1800],
          ["Invested Capital", 20000],
          ["Return on Capital (ROC %)", 9.0], // < 12% watch!
          ["Total Debt", 12000],
          ["Cash and Cash Equivalents", 1500],
          ["Net Debt", 10500],
          ["Net Debt / Adj. EBITDA", 3.5], // > 3.0x watch!
        ],
      },
    ]);
    const rep = runIndustrialGasesSpecialtyMaterialsAudit({ xlsxModel: await parseXlsxBytes(bytes, "apd_stress.xlsx") });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.kind === "IGAS_REV_MIX_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "IGAS_WATCH_PRICING" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "IGAS_WATCH_EBITDA_MARGIN" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "IGAS_WATCH_CAPEX_INTENSITY" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "IGAS_WATCH_ROC" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "IGAS_WATCH_LEVERAGE" && c.status === "WARNING")).toBe(true);
  });

  test("91-PILLAR IC DEAL-ROOM: exact 100% weights (9×2% + 82×1% = 100%), SPECIALTY_CHEMICALS_GASES integrated & PPE_ASC360 rebalanced to 1%", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "PPG_Coatings",
        rows: [
          ["PPG Industries — Specialty Coatings ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Performance Coatings Revenue", 10000],
          ["Industrial Coatings Revenue", 6000],
          ["Total Revenue", 16000],
          ["Cost of Sales", 9280],
          ["Gross Profit", 6720],
          ["Gross Margin %", 42.0],
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(bytes, "ppg.xlsx") });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(91);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const igasPillar = dr.pillars.find((p) => p.id === "SPECIALTY_CHEMICALS_GASES");
    expect(igasPillar?.status).toBe("PASS");
    expect(igasPillar?.weight).toBe(1);
    const ppePillar = dr.pillars.find((p) => p.id === "PPE_ASC360");
    expect(ppePillar?.weight).toBe(1);

    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(91);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
  });

  test("1,260 CANONICAL FUNCTIONS: +10 new v11.3.0 LEGACY.{POW,UMINUS,UPLUS,UNARY_PERCENT,ARRAY_CONSTRAIN,REGEXMATCH,ISURL,ISEMAIL,COUNTUNIQUE,ISDATE} + 1,260/1,260 STRICTLY UNIQUE Oracle rows!", () => {
    const grid: Record<string, number | string | null> = { A1: "LIN", B1: "AI", A2: "LIN", B2: "APD" };
    const ctx: EvalContext = {
      currentSheet: "Model",
      getCellValue: (_s: string, col: number, row: number) => ({
        status: "OK",
        value: grid[`${String.fromCharCode(64 + col)}${row}`] ?? null,
      }),
      resolveDefinedName: (name: string) => (name.toUpperCase() === "MY_RNG" ? "Model!A1:B2" : undefined),
    };

    expect(evaluateFormula("=LEGACY.POW(2,10)", ctx).value).toBe(1024);
    expect(evaluateFormula("=LEGACY.UMINUS(42.5)", ctx).value).toBe(-42.5);
    expect(evaluateFormula("=LEGACY.UPLUS(42.5)", ctx).value).toBe(42.5);
    expect(evaluateFormula("=LEGACY.UNARY_PERCENT(38.5)", ctx).value).toBeCloseTo(0.385, 8);
    expect(evaluateFormula("=LEGACY.ARRAY_CONSTRAIN(A1:B2,1,2)", ctx).matrix).toEqual([["LIN", "AI"]]);
    expect(evaluateFormula('=LEGACY.REGEXMATCH("Linde plc","^Linde")', ctx).value).toBe(true);
    expect(evaluateFormula('=LEGACY.ISURL("https://linde.com")', ctx).value).toBe(true);
    expect(evaluateFormula('=LEGACY.ISEMAIL("ir@airliquide.com")', ctx).value).toBe(true);
    expect(evaluateFormula("=LEGACY.COUNTUNIQUE(A1:B2)", ctx).value).toBe(3);
    expect(evaluateFormula('=LEGACY.ISDATE("2026-12-31")', ctx).value).toBe(true);

    // Strict guards
    expect(evaluateFormula("=LEGACY.POW(MY_RNG,2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.UMINUS(MY_RNG)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.REGEXMATCH(TRUE,\"a\")", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.ISURL(MY_RNG)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.ISEMAIL(MY_RNG)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.COUNTUNIQUE(A1:B2,)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.ISDATE(MY_RNG)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // Verify 1,260 / 1,260 STRICTLY UNIQUE LIVE CALC ORACLE ROWS!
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(1260);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot indgas` end-to-end + Web Studio v11.3.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v113-"));
    try {
      const inPath = join(dir, "ecolab.xlsx");
      const outXlsx = join(dir, "ecolab_audit.xlsx");
      const outMemo = join(dir, "ecolab_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "ECL_Water",
            rows: [
              ["Ecolab Inc. ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Industrial Water Revenue", 10000],
              ["Merchant Revenue", 6000],
              ["Total Revenue", 16000],
              ["Cost of Sales", 8800],
              ["Gross Profit", 7200],
              ["Gross Margin %", 45.0],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "indgas",
          inPath,
          "--client",
          "Ecolab Inc",
          "--out-xlsx",
          outXlsx,
          "--out-memo",
          outMemo,
          "--fail-on-red",
        ],
        { encoding: "utf-8" },
      );
      expect(res.status).toBe(0);
      expect(readFileSync(outMemo, "utf-8")).toContain("Ecolab Inc");
      const reloaded = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "ecolab_audit.xlsx");
      expect(reloaded.sheets.map((s) => s.name)).toEqual(["_Crossfoot_IndGas_Audit", "_Crossfoot_IndGas_Sched"]);

      const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf-8");
      expect(html).toContain('id="open-indgas-btn"');
      expect(html).toContain('id="indgas-panel"');
      expect(html).toMatch(/\b(?:\d{2,3})\s+Pillars/);
      expect(html).toMatch(/Crossfoot v1[1-9]\.\d+\.\d+/);
      expect(html).not.toMatch(/\sstyle="/i);
      expect(CROSSFOOT_VERSION).toMatch(/^1[1-9]\.\d+\.\d+$/);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
