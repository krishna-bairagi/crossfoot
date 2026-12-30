import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  buildEpcConstructionAggregatesAuditMemoMarkdown,
  CROSSFOOT_VERSION,
  runEpcConstructionAggregatesAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportEpcConstructionAggregatesAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v10.2.0 — HISTORIC 80-Pillar IC Deal-Room, Engineering/EPC/Aggregates (#80) & 1,150 CANONICAL FUNCTIONS!", () => {
  test("PASS: Clean 2-period EPC Infrastructure & Materials Aggregates schedule ties all 19 proofs + carryforward + 2-tab live COUNTIF 46-col .xlsx export", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Quanta_Vulcan_EPC",
        rows: [
          ["Quanta Services & Vulcan Materials — EPC Infrastructure & Aggregates Model ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Beginning Backlog ($M)", 24000, 27500],
          ["New Awards ($M)", 23500, 26500],
          ["Backlog Adjustments ($M)", 0, 500],
          ["Ending Backlog ($M)", 27500, 32500],
          ["Book-to-Bill Ratio", 23500 / 20000, 26500 / 22000],
          ["Backlog Coverage (Years)", 27500 / 20000, 32500 / 22000],
          ["Aggregates Shipments (millions of tons)", 200, 210],
          ["Aggregates ASP ($/ton)", 20, 22],
          ["Aggregates Revenue ($M)", 4000, 4620],
          ["Asphalt & Ready-Mix Revenue ($M)", 1500, 1680],
          ["Fixed-Price Contract Revenue ($M)", 6500, 7200],
          ["Cost-Plus Contract Revenue ($M)", 7500, 8000],
          ["Other Revenue ($M)", 500, 500],
          ["Total Revenue ($M)", 20000, 22000],
          ["Fixed-Price Mix (%)", 6500 / 20000, 7200 / 22000],
          ["Cost of Construction ($M)", 14800, 15840],
          ["Gross Profit ($M)", 5200, 6160],
          ["Gross Margin (%)", 5200 / 20000, 6160 / 22000],
          ["Cash Gross Profit ($M)", 6200, 7260],
          ["Cash Gross Profit per Ton ($/ton)", 6200 / 200, 7260 / 210],
          ["SG&A Expense ($M)", 1800, 1980],
          ["SG&A % of Revenue (%)", 1800 / 20000, 1980 / 22000],
          ["Operating Income ($M)", 3400, 4180],
          ["Operating Margin (%)", 3400 / 20000, 4180 / 22000],
          ["Depreciation, Depletion and Amortization ($M)", 1000, 1100],
          ["Adjusted EBITDA ($M)", 4400, 5280],
          ["Adjusted EBITDA Margin (%)", 4400 / 20000, 5280 / 22000],
          ["Operating Cash Flow ($M)", 3800, 4600],
          ["CapEx ($M)", 900, 1000],
          ["Free Cash Flow ($M)", 2900, 3600],
          ["FCF Margin (%)", 2900 / 20000, 3600 / 22000],
          ["FCF Conversion (%)", 2900 / 4400, 3600 / 5280],
          ["Costs in Excess of Billings (CIE) ($M)", 2200, 2400],
          ["Billings in Excess of Costs (BIE) ($M)", 1600, 1800],
          ["Net CIE / BIE ($M)", 600, 600],
          ["Total Debt ($M)", 6800, 6400],
          ["Cash and Cash Equivalents ($M)", 1400, 1800],
          ["Net Debt ($M)", 5400, 4600],
          ["Net Leverage (x)", 5400 / 4400, 4600 / 5280],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(bytes, "epc_clean.xlsx");
    const rep = runEpcConstructionAggregatesAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBe(41);
    expect(rep.metrics.latestEndBacklog).toBeCloseTo(32500e6, 0);
    expect(rep.metrics.latestBookToBillX).toBeCloseTo(26500 / 22000, 4);
    expect(rep.metrics.latestCashGpPerTon).toBeCloseTo(7260 / 210, 4);

    const outXlsx = exportEpcConstructionAggregatesAuditXlsx(rep, { clientName: "Quanta / Vulcan" });
    const parsedOut = await parseXlsxBytes(outXlsx, "epc_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_EPC_Audit", "_Crossfoot_EPC_Sched"]);
    const auditSh = parsedOut.sheets[0]!;
    expect(auditSh.cells.get("B10")?.formula).toContain('=COUNTIF(G15:G55,"PASS")');
    expect(auditSh.cells.get("B10")?.evaluatedValue).toBe(41);
    expect(parsedOut.sheets[1]!.colCount).toBe(46);
  });

  test("FAIL & 5 Peer-Tiered AMBER Watches: catches Backlog break, BtB < 0.95x, Fixed-Price > 60%, EBITDA < floor, CIE > 25% & Net Lev > 3.0x", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Fluor_EPC_Stress",
        rows: [
          ["Fluor Corporation (FLR) — EPC Contracting ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning Backlog ($M)", 25000],
          ["New Awards ($M)", 12000],
          ["Ending Backlog ($M)", 24000], // break: expected 25000 + 12000 - 15000 = 22000!
          ["Book-to-Bill Ratio", 0.8], // AMBER < 0.95x
          ["Fixed-Price Contract Revenue ($M)", 10500],
          ["Cost-Plus Contract Revenue ($M)", 4500],
          ["Total Revenue ($M)", 15000],
          ["Fixed-Price Mix (%)", 0.7], // AMBER > 60%
          ["Adjusted EBITDA ($M)", 750],
          ["Adjusted EBITDA Margin (%)", 0.05], // AMBER < 7% EPC floor
          ["Costs in Excess of Billings (CIE) ($M)", 4500], // AMBER 30% > 25%
          ["Net Debt ($M)", 2700],
          ["Net Leverage (x)", 3.6], // AMBER > 3.0x EPC ceiling
        ],
      },
    ]);
    const rep = runEpcConstructionAggregatesAudit({ xlsxModel: await parseXlsxBytes(bytes, "flr_stress.xlsx") });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.accountKey === "EPC_BACKLOG_ROLLFORWARD" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "EPC_BTB_WATCH" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "EPC_FIXED_PRICE_RISK_WATCH" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "EPC_EBITDA_MARGIN_WATCH" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "EPC_CIE_OVERBUILD_WATCH" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "EPC_NET_LEVERAGE_WATCH" && c.status === "WARNING")).toBe(true);
  });

  test("HISTORIC 80-PILLAR IC DEAL-ROOM: exact 100% weights (20×2% + 60×1% = 100%), EPC_CONSTRUCTION_AGGREGATES integrated & FAIRVALUE_ASC820 rebalanced to 1%", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Vulcan_Aggregates",
        rows: [
          ["Vulcan Materials Company (VMC) — Construction Aggregates ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Aggregates Shipments (millions of tons)", 220],
          ["Aggregates ASP ($/ton)", 21],
          ["Aggregates Revenue ($M)", 4620],
          ["Asphalt & Ready-Mix Revenue ($M)", 2380],
          ["Total Revenue ($M)", 7000],
          ["Cost of Sales ($M)", 4900],
          ["Gross Profit ($M)", 2100],
          ["Gross Margin (%)", 0.3],
          ["SG&A Expense ($M)", 560],
          ["Operating Income ($M)", 1540],
          ["Depreciation, Depletion and Amortization ($M)", 660],
          ["Adjusted EBITDA ($M)", 2200],
          ["Adjusted EBITDA Margin (%)", 2200 / 7000],
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(bytes, "vmc.xlsx") });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(80);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const epcPillar = dr.pillars.find((p) => p.id === "EPC_CONSTRUCTION_AGGREGATES");
    expect(epcPillar?.status).toBe("PASS");
    expect(epcPillar?.weight).toBe(1);
    const fvPillar = dr.pillars.find((p) => p.id === "FAIRVALUE_ASC820");
    expect(fvPillar?.weight).toBe(1);

    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(80);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
  });

  test("1,150 CANONICAL FUNCTIONS: +10 new v10.2.0 LEGACY.* Normal-Inv, Poisson, Student-T, Weibull & Z-Test handlers + strict empty_arg/boolean guards + 1,150/1,150 STRICTLY UNIQUE Oracle rows!", () => {
    const colS = [1, 2, 3, 4];
    const colD = [2, 3, 1, 4];
    const colC = [1200, 850, 950, 400];
    const ctx = {
      currentSheet: "Model",
      getCellValue: (_sheet: string, col: number, row: number) => ({
        status: "OK" as const,
        value:
          col === 1
            ? (colS[row - 1] ?? null)
            : col === 2
              ? (colD[row - 1] ?? null)
              : col === 3
                ? (colC[row - 1] ?? null)
                : null,
      }),
    };

    expect(Math.abs(Number(evaluateFormula("=LEGACY.NORM.S.INV(0.95)", ctx).value) - 1.6448536269514726)).toBeLessThan(1e-7);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.POISSON.DIST(4,3,FALSE)", ctx).value) - (Math.exp(-3) * 81) / 24)).toBeLessThan(1e-9);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.T.DIST(2.2,12,TRUE)", ctx).value) - 0.9759315932774888)).toBeLessThan(1e-9);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.T.DIST.2T(2.2,12)", ctx).value) - 0.04813681344502252)).toBeLessThan(1e-9);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.T.DIST.RT(2.2,12)", ctx).value) - 0.02406840672251126)).toBeLessThan(1e-9);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.T.INV(0.95,12)", ctx).value) - 1.78228755564932)).toBeLessThan(1e-7);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.T.INV.2T(0.1,12)", ctx).value) - 1.7822875556493216)).toBeLessThan(1e-7);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.T.TEST(A1:A4,B1:B4,2,2)", ctx).value) - 1)).toBeLessThan(1e-9);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.WEIBULL.DIST(3,2,3,TRUE)", ctx).value) - (1 - Math.exp(-1)))).toBeLessThan(1e-9);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.Z.TEST(C1:C4,850,250)", ctx).value) - 0.5)).toBeLessThan(1e-9);

    for (const f of [
      "=LEGACY.NORM.S.INV()",
      "=LEGACY.POISSON.DIST(4,3,)",
      "=LEGACY.T.DIST(2.2,12,)",
      "=LEGACY.T.DIST.2T(2.2,)",
      "=LEGACY.T.DIST.RT(2.2,)",
      "=LEGACY.T.INV(0.95,)",
      "=LEGACY.T.INV.2T(0.1,)",
      "=LEGACY.T.TEST(A1:A4,B1:B4,2,)",
      "=LEGACY.WEIBULL.DIST(3,2,3,)",
      "=LEGACY.Z.TEST(C1:C4,)",
      "=LEGACY.NORM.S.INV(TRUE)",
      "=LEGACY.POISSON.DIST(TRUE,3,FALSE)",
      "=LEGACY.T.DIST(TRUE,12,TRUE)",
      "=LEGACY.T.DIST.2T(TRUE,12)",
      "=LEGACY.T.DIST.RT(TRUE,12)",
      "=LEGACY.T.INV(TRUE,12)",
      "=LEGACY.T.INV.2T(TRUE,12)",
      "=LEGACY.T.TEST(TRUE,B1:B4,2,2)",
      "=LEGACY.T.TEST(A1:A4,B1:B4,TRUE,2)",
      "=LEGACY.WEIBULL.DIST(TRUE,2,3,TRUE)",
      "=LEGACY.Z.TEST(TRUE,850,250)",
      "=LEGACY.Z.TEST(C1:C4,TRUE,250)",
    ]) {
      expect(evaluateFormula(f, ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    }

    // Verify 1,150 / 1,150 STRICTLY UNIQUE LIVE CALC ORACLE ROWS!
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(1150);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot epc` end-to-end + Web Studio v10.2.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v102-"));
    try {
      const inPath = join(dir, "aecom.xlsx");
      const outXlsx = join(dir, "aecom_audit.xlsx");
      const outMemo = join(dir, "aecom_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "AECOM_EPC",
            rows: [
              ["AECOM (ACM) — Engineering & Infrastructure ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Beginning Backlog ($M)", 22000],
              ["New Awards ($M)", 18000],
              ["Ending Backlog ($M)", 24000],
              ["Book-to-Bill Ratio", 18000 / 16000],
              ["Fixed-Price Contract Revenue ($M)", 6400],
              ["Cost-Plus Contract Revenue ($M)", 9600],
              ["Total Revenue ($M)", 16000],
              ["Fixed-Price Mix (%)", 0.4],
              ["Cost of Construction ($M)", 14000],
              ["Gross Profit ($M)", 2000],
              ["Gross Margin (%)", 2000 / 16000],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "epc",
          inPath,
          "--client",
          "AECOM",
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
      expect(readFileSync(outMemo, "utf-8")).toContain("AECOM");
      const parsedXlsx = await parseXlsxBytes(readFileSync(outXlsx), "aecom_audit.xlsx");
      expect(parsedXlsx.sheets.map((s) => s.name)).toEqual(["_Crossfoot_EPC_Audit", "_Crossfoot_EPC_Sched"]);

      const memo = buildEpcConstructionAggregatesAuditMemoMarkdown(parsed, { clientName: "AECOM" });
      expect(memo).toContain("Engineering, EPC Infrastructure");

      const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
      expect(CROSSFOOT_VERSION).toMatch(/^(?:10|11|\d{2,})\.\d+\./);
      expect(html).toMatch(/Crossfoot v(?:10|11|\d{2,})\.\d+\./);
      expect(html).toContain('id="open-epc-btn"');
      expect(html).toContain('id="epc-panel"');
      expect(html).toMatch(/\((?:80|[89]\d) Pillars\)/);
      expect(html).not.toMatch(/\sstyle=/i);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
