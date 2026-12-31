import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { tmpdir } from "node:os";
import { spawnSync } from "node:child_process";
import {
  renderTicInspectionLabsAuditMarkdown,
  runExecutiveDiligenceSuite,
  runTicInspectionLabsAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportTicInspectionLabsAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { evaluateFormula, type EvalContext } from "../../packages/xlsx/src/formula.ts";

describe("Crossfoot v11.4.0 — Institutional Testing, Inspection, Certification & Environmental Labs (#92), 92-Pillar Deal-Room & 1,270 CANONICAL FNS!", () => {
  test("PASS: Clean SGS / Bureau Veritas / Eurofins 2-period TIC schedule ties all 16 proofs + 2-tab live COUNTIF 58-col .xlsx export", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "SGS_TIC",
        rows: [
          ["SGS S.A. — Institutional Testing, Inspection & Certification Schedule (CHF in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Testing & Laboratory Services Revenue", 3400, 3600],
          ["Inspection & Verification Revenue", 2100, 2240],
          ["Certification & Advisory Revenue", 1100, 1160],
          ["Total Group Revenue", 6600, 7000],
          ["Testing & Lab Mix %", "51.5%", "51.4%"],
          ["Organic Revenue Growth %", "6.2%", "6.5%"],
          ["M&A / Scope Growth %", "1.3%", "1.0%"],
          ["FX Impact %", "-2.0%", "-1.4%"],
          ["Reported Revenue Growth %", "5.5%", "6.1%"],
          ["Samples Tested (millions)", 40, 40],
          ["Revenue per Sample", 85, 90],
          ["Billable Hours (millions)", 20, 20],
          ["Average Billing Rate", 105, 112],
          ["Laboratory Utilization %", "82.5%", "84.0%"],
          ["Beginning Accredited Laboratories", 920, 950],
          ["Accredited Laboratories Opened / Acquired", 42, 48],
          ["Accredited Laboratories Closed", 12, 10],
          ["Ending Accredited Laboratories", 950, 988],
          ["Beginning Inspection Backlog", 2800, 3100],
          ["New Order Intake", 6900, 7350],
          ["Backlog Revenue Recognized", 6600, 7000],
          ["Ending Inspection Backlog", 3100, 3450],
          ["Staff & Lab Personnel Costs", 3300, 3430],
          ["Staff Cost Ratio %", "50.0%", "49.0%"],
          ["Cost of Services", 3828, 3990],
          ["Gross Profit", 2772, 3010],
          ["Gross Margin %", "42.0%", "43.0%"],
          ["Operating Income (EBIT)", 920, 1020],
          ["Amortization of Acquisition Intangibles", 80, 85],
          ["Restructuring & Non-Recurring Items", 56, 50],
          ["Adjusted EBITA", 1056, 1155],
          ["Adjusted EBITA Margin %", "16.0%", "16.5%"],
          ["Depreciation & RoU", 462, 490],
          ["Adjusted EBITDA", 1518, 1645],
          ["Adjusted EBITDA Margin %", "23.0%", "23.5%"],
          ["Total CapEx", 330, 350],
          ["CapEx Intensity %", "5.0%", "5.0%"],
          ["Lease Principal Payments", 140, 145],
          ["Operating Cash Flow (CFO)", 1350, 1460],
          ["Free Cash Flow (FCF)", 880, 965],
          ["FCF Conversion %", "83.3%", "83.5%"],
          ["Days Sales Outstanding (DSO)", 68, 66],
          ["NOPAT", 825, 912],
          ["Invested Capital", 4400, 4600],
          ["ROIC %", "18.75%", "19.83%"],
          ["Total Debt", 3900, 3850],
          ["Cash and Cash Equivalents", 1100, 1250],
          ["Net Debt", 2800, 2600],
          ["Net Debt / Adj. EBITDA", 1.84, 1.58],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(rawBytes, "sgs_tic.xlsx");
    const rep = runTicInspectionLabsAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(42);
    expect(rep.metrics.currency).toBe("CHF");
    expect(rep.metrics.subsector).toBe("GLOBAL_TIC_CERTIFICATION");
    expect(rep.metrics.latestTotalRevenue).toBeCloseTo(7000e6, -4);
    expect(rep.metrics.latestEndLabs).toBe(988);
    expect(rep.metrics.latestAdjEbitaMarginPct).toBeCloseTo(16.5, 1);
    expect(rep.metrics.latestRoicPct).toBeCloseTo(19.83, 1);

    const expBytes = exportTicInspectionLabsAuditXlsx(rep, { clientName: "SGS S.A.", preparedBy: "IC" });
    const expWb = await parseXlsxBytes(expBytes, "tic_out.xlsx");
    const auditSheet = expWb.sheets.find((s) => s.name === "_Crossfoot_TIC_Audit")!;
    const schedSheet = expWb.sheets.find((s) => s.name === "_Crossfoot_TIC_Sched")!;
    expect(auditSheet).toBeDefined();
    expect(schedSheet).toBeDefined();
    expect(auditSheet.cells.get("B10")?.formula).toContain("=COUNTA(");
    expect(auditSheet.cells.get("B11")?.formula).toContain('=COUNTIF(');
    expect([...schedSheet.cells.values()].filter((c) => c.row === 1).length).toBe(58);
    expect(typeof schedSheet.cells.get("BF2")?.cachedValue).toBe("number");
    const md = renderTicInspectionLabsAuditMarkdown(rep, { clientName: "SGS S.A." });
    expect(md).toContain("Testing, Inspection, Certification");
    expect(md).toContain("CHF 7.00B");
  });

  test("FAIL & 5 AMBER Watches: catches Rev Mix break, Organic < 3%, Lab Util < 75%, EBITA Margin < 14%, FCF Conv < 70% & Net Leverage > 3.5x", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "Eurofins_Watch",
        rows: [
          ["Eurofins Scientific — Bioanalytical Labs Stress Case (€ in millions)"],
          ["Metric", "FY 2025"],
          ["Bioanalytical Testing Revenue", 4000],
          ["Inspection Revenue", 1200],
          ["Certification Revenue", 800],
          ["Total Revenue", 6200], // $200M break!
          ["Organic Revenue Growth %", "1.5%"], // < 3% watch
          ["M&A / Scope Growth %", "2.0%"],
          ["FX Impact %", "-0.5%"],
          ["Reported Revenue Growth %", "3.0%"],
          ["Laboratory Utilization %", "68.0%"], // < 75% watch
          ["Operating Income", 700],
          ["Amortization of Acquisition Intangibles", 100],
          ["Adjusted EBITA", 800],
          ["Adjusted EBITA Margin %", "12.9%"], // < 14% watch
          ["Depreciation & RoU", 400],
          ["Adjusted EBITDA", 1200],
          ["Operating Cash Flow", 900],
          ["Total CapEx", 400],
          ["Free Cash Flow", 500],
          ["FCF Conversion %", "62.5%"], // < 70% watch
          ["Total Debt", 5000],
          ["Cash and Cash Equivalents", 500],
          ["Net Debt", 4500],
          ["Net Debt / Adj. EBITDA", 3.75], // > 3.5x watch
        ],
      },
    ]);
    const wb = await parseXlsxBytes(rawBytes, "eurofins_stress.xlsx");
    const rep = runTicInspectionLabsAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.metrics.subsector).toBe("BIOANALYTICAL_ENV_LABS");
    expect(rep.checks.some((c) => c.kind === "TIC_REV_MIX_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "TIC_WATCH_ORGANIC_GROWTH" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "TIC_WATCH_LAB_UTIL" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "TIC_WATCH_EBITA_MARGIN" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "TIC_WATCH_FCF_CONV" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "TIC_WATCH_LEVERAGE" && c.status === "WARNING")).toBe(true);
  });

  test("92-PILLAR IC DEAL-ROOM: exact 100% weights (8×2% + 84×1% = 100%), TIC_INSPECTION_LABS integrated & SBC_ASC718 rebalanced to 1%", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "Intertek_TIC",
        rows: [
          ["Intertek Group plc — TIC Schedule (£ in millions)"],
          ["Metric", "FY 2025"],
          ["Testing & Laboratory Services Revenue", 1800],
          ["Inspection & Verification Revenue", 1000],
          ["Certification & Advisory Revenue", 700],
          ["Total Group Revenue", 3500],
          ["Testing & Lab Mix %", "51.4%"],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(rawBytes, "intertek.xlsx");
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(92);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const ticPillar = dr.pillars.find((p) => p.id === "TIC_INSPECTION_LABS");
    expect(ticPillar?.status).toBe("PASS");
    expect(ticPillar?.weight).toBe(1);
    const sbcPillar = dr.pillars.find((p) => p.id === "SBC_ASC718");
    expect(sbcPillar?.weight).toBe(1);

    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(92);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
  });

  test("1,270 CANONICAL FUNCTIONS: +10 new v11.4.0 LEGACY.* handlers + strict empty_arg/boolean + 1,270/1,270 STRICTLY UNIQUE Live Calc Oracle rows!", async () => {
    const ctx: EvalContext = {
      currentSheet: "S1",
      getCellValue: (_sh, c, r) => {
        const grid: Record<string, string | number> = {
          "1,1": "Eng", "2,1": "US", "3,1": 100,
          "1,2": "Eng", "2,2": "US", "3,2": 200,
          "1,3": "Sales", "2,3": "US", "3,3": 150,
          "1,4": "Ops", "2,4": "EU", "3,4": 50,
        };
        return { status: "OK", value: grid[`${c},${r}`] ?? null };
      },
    };
    expect(evaluateFormula('=LEGACY.COUNTUNIQUEIFS(A1:A4,B1:B4,"US")', ctx).value).toBe(2);
    expect(evaluateFormula('=LEGACY.PERCENTIF(A1:A4,"Eng")', ctx).value).toBeCloseTo(0.5, 6);
    const sortRes = evaluateFormula("=LEGACY.SORTN(C1:C4,2,0,1,FALSE)", ctx);
    expect(sortRes.status).toBe("OK");
    expect(sortRes.matrix).toEqual([[200], [150]]);
    expect(evaluateFormula("=LEGACY.EPOCHTODATE(1767225600)", ctx).value).toBe(46023);
    expect(evaluateFormula('=LEGACY.ISDATE(LEGACY.EPOCHTODATE(1767225600))', ctx).value).toBe(true);
    expect(Number(evaluateFormula('=LEGACY.OPT_BS(100,0.2,0.05,0,1,100,"c")', ctx).value)).toBeCloseTo(10.45058357, 4);
    expect(Number(evaluateFormula('=LEGACY.OPT_BS_GREEKS(100,0.2,0.05,0,1,100,"c","d")', ctx).value)).toBeCloseTo(0.63683065, 4);
    expect(Number(evaluateFormula('=LEGACY.OPT_BARRIER(100,0.2,0.05,0,1,100,80,0,0,"c","i","c")', ctx).value)).toBeGreaterThan(0);
    expect(Number(evaluateFormula('=LEGACY.OPT_TOUCH(100,0.2,0.05,0,1,80,120,"d","i","c")', ctx).value)).toBeGreaterThan(0);
    expect(Number(evaluateFormula('=LEGACY.OPT_PROB_HIT(100,0.2,0.05,1,80,120)', ctx).value)).toBeGreaterThan(0);
    expect(Number(evaluateFormula('=LEGACY.OPT_PROB_INMONEY(100,0.2,0.05,1,90,110)', ctx).value)).toBeGreaterThan(0);

    // Strict empty_arg / boolean rejection
    expect(evaluateFormula('=LEGACY.COUNTUNIQUEIFS(,B1:B4,"US")', ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula('=LEGACY.PERCENTIF(A1:A4,)', ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=LEGACY.SORTN(C1:C4,,0)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=LEGACY.EPOCHTODATE(TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula('=LEGACY.OPT_BS(TRUE,0.2,0.05,0,1,100,"c")', ctx).errorCode).toBe("#VALUE!");

    // 1,270/1,270 STRICTLY UNIQUE Oracle rows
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(1270);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot tic` end-to-end + Web Studio v11.4.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v114-cli-"));
    try {
      const inPath = join(dir, "bv_tic.xlsx");
      const outXlsx = join(dir, "bv_tic_out.xlsx");
      const outMemo = join(dir, "bv_tic_out.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "BV_TIC",
            rows: [
              ["Bureau Veritas S.A. — TIC Schedule (€ in millions)"],
              ["Metric", "FY 2025"],
              ["Testing & Laboratory Services Revenue", 2800],
              ["Inspection & Verification Revenue", 2200],
              ["Certification & Advisory Revenue", 1200],
              ["Total Revenue", 6200],
              ["Testing & Lab Mix %", "45.2%"],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "tic",
          inPath,
          "--client",
          "Bureau Veritas",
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
      expect(readFileSync(outMemo, "utf-8")).toContain("Bureau Veritas");
      const outWb = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "bv_out.xlsx");
      expect(outWb.sheets.some((s) => s.name === "_Crossfoot_TIC_Audit")).toBe(true);

      const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf-8");
      expect(html).toContain("id=\"open-tic-btn\"");
      expect(html).toContain("id=\"tic-panel\"");
      expect(html).toMatch(/\b(?:\d{2,3})\s+Pillars/);
      expect(html).toMatch(/Crossfoot v1[1-9]\.\d+\.\d+/);
      expect(html).not.toMatch(/\sstyle=/i);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
