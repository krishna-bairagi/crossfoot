import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { tmpdir } from "node:os";
import { spawnSync } from "node:child_process";
import {
  renderBuildingSystemsAuditMarkdown,
  runBuildingSystemsAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportBuildingSystemsAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { evaluateFormula, type EvalContext } from "../../packages/xlsx/src/formula.ts";

describe("Crossfoot v11.5.0 — Institutional Elevators, Commercial HVAC & Building Systems (#93), 93-Pillar Deal-Room & 1,280 CANONICAL FNS!", () => {
  test("PASS: Clean Otis / KONE / Trane 2-period schedule ties all 16 proofs + 2-tab live COUNTIF 54-col .xlsx export", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "Otis_Elevators",
        rows: [
          ["Otis Worldwide Corporation — Institutional Elevators & Service Portfolio ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Service & Maintenance Revenue", 7000, 7440],
          ["Modernization Revenue", 1700, 1860],
          ["New Equipment Revenue", 5300, 5200],
          ["Total Net Sales", 14000, 14500],
          ["Service Revenue Mix %", "50.0%", "51.3%"],
          ["Organic Revenue Growth %", "3.8%", "4.2%"],
          ["M&A / Divestiture Growth %", "0.4%", "0.3%"],
          ["FX Impact %", "-0.7%", "-0.9%"],
          ["Reported Revenue Growth %", "3.5%", "3.6%"],
          ["Beginning Units Under Maintenance (thousands)", 2250, 2340],
          ["New Equipment Conversions (thousands)", 160, 175],
          ["Portfolio Cancellations (thousands)", 70, 75],
          ["Ending Units Under Maintenance (thousands)", 2340, 2440],
          ["Annual Revenue per Maintenance Unit", 3050.11, 3112.97], // Avg units 2.295M * 3050.11 = 7000M; 2.390M * 3112.97 = 7440M!
          ["Maintenance Portfolio Retention %", "94.2%", "94.5%"],
          ["New Equipment Orders", 5600, 5720],
          ["Book-to-Bill Ratio", 1.06, 1.1],
          ["Beginning New Equipment Backlog", 6400, 6700],
          ["Ending New Equipment Backlog", 6700, 7220],
          ["Cost of Products and Services", 9800, 10005],
          ["Gross Profit", 4200, 4495],
          ["Gross Margin %", "30.0%", "31.0%"],
          ["R&D Expense", 210, 217.5],
          ["R&D Intensity %", "1.5%", "1.5%"],
          ["SG&A Expense", 1750, 1812.5],
          ["Operating Income (EBIT)", 2240, 2465],
          ["Operating Margin %", "16.0%", "17.0%"],
          ["Service Segment Operating Profit", 1715, 1860],
          ["Service Segment Operating Margin %", "24.5%", "25.0%"],
          ["Depreciation & Amortization", 350, 360],
          ["EBITDA Adjustments", 80, 75],
          ["Adjusted EBITDA", 2670, 2900],
          ["Adjusted EBITDA Margin %", "19.07%", "20.0%"],
          ["Operating Cash Flow (CFO)", 1750, 1880],
          ["Total CapEx", 150, 160],
          ["Free Cash Flow (FCF)", 1600, 1720],
          ["Adjusted Net Income", 1550, 1650],
          ["FCF Conversion %", "103.2%", "104.2%"],
          ["NOPAT", 1720, 1900],
          ["Invested Capital", 6200, 6500],
          ["ROIC %", "27.74%", "29.23%"],
          ["Total Debt", 7200, 7100],
          ["Cash and Cash Equivalents", 1300, 1450],
          ["Net Debt", 5900, 5650],
          ["Net Debt / Adj. EBITDA", 2.21, 1.95],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(rawBytes, "otis_elevators.xlsx");
    const rep = runBuildingSystemsAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(42);
    expect(rep.metrics.subsector).toBe("ELEVATORS_VERTICAL_TRANSPORT");
    expect(rep.metrics.latestTotalRevenue).toBeCloseTo(14500e6, -4);
    expect(rep.metrics.latestEndMaintUnits).toBe(2_440_000);
    expect(rep.metrics.latestServiceMarginPct).toBeCloseTo(25.0, 1);
    expect(rep.metrics.latestRoicPct).toBeCloseTo(29.23, 1);

    const expBytes = exportBuildingSystemsAuditXlsx(rep, { clientName: "Otis Worldwide", preparedBy: "IC" });
    const expWb = await parseXlsxBytes(expBytes, "bldg_out.xlsx");
    const auditSheet = expWb.sheets.find((s) => s.name === "_Crossfoot_BldgSys_Audit")!;
    const schedSheet = expWb.sheets.find((s) => s.name === "_Crossfoot_BldgSys_Sched")!;
    expect(auditSheet).toBeDefined();
    expect(schedSheet).toBeDefined();
    expect(auditSheet.cells.get("B10")?.formula).toContain("=COUNTA(");
    expect(auditSheet.cells.get("B11")?.formula).toContain('=COUNTIF(');
    expect([...schedSheet.cells.values()].filter((c) => c.row === 1).length).toBe(54);
    expect(typeof schedSheet.cells.get("BB2")?.cachedValue).toBe("number");
    const md = renderBuildingSystemsAuditMarkdown(rep, { clientName: "Otis Worldwide" });
    expect(md).toContain("Elevators, HVAC");
    expect(md).toContain("$14.50B");
  });

  test("FAIL & 5 AMBER Watches: catches Rev Mix break, Retention < 92%, BtB < 0.95x, Op Margin < 12%, FCF Conv < 85% & Net Leverage > 3.0x", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "Carrier_Stress",
        rows: [
          ["Carrier Global — Commercial HVAC Stress Case ($ in millions)"],
          ["Metric", "FY 2025"],
          ["HVAC Service Revenue", 5000],
          ["Controls & Building Automation Revenue", 3000],
          ["Commercial HVAC Revenue", 12000],
          ["Total Net Sales", 20400], // $400M break!
          ["Maintenance Portfolio Retention %", "89.5%"], // < 92% watch
          ["Organic Revenue Growth %", "1.0%"], // < 2% watch
          ["New Equipment Orders", 10800],
          ["Book-to-Bill Ratio", 0.9], // < 0.95x watch
          ["Operating Income", 2200],
          ["Operating Margin %", "10.78%"], // < 12% watch
          ["Depreciation & Amortization", 600],
          ["Adjusted EBITDA", 2800],
          ["Operating Cash Flow", 1500],
          ["Total CapEx", 400],
          ["Free Cash Flow", 1100],
          ["Adjusted Net Income", 1500],
          ["FCF Conversion %", "73.3%"], // < 85% watch
          ["Total Debt", 10500],
          ["Cash and Cash Equivalents", 1200],
          ["Net Debt", 9300],
          ["Net Debt / Adj. EBITDA", 3.32], // > 3.0x watch
        ],
      },
    ]);
    const wb = await parseXlsxBytes(rawBytes, "carrier_stress.xlsx");
    const rep = runBuildingSystemsAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.metrics.subsector).toBe("COMMERCIAL_HVAC_THERMAL");
    expect(rep.checks.some((c) => c.kind === "BLDG_REV_MIX_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.filter((c) => c.kind === "BLDG_WATCH_PORTFOLIO_RETENTION").length).toBe(2);
    expect(rep.checks.some((c) => c.kind === "BLDG_WATCH_BOOK_TO_BILL" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "BLDG_WATCH_OP_MARGIN" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "BLDG_WATCH_FCF_CONV" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "BLDG_WATCH_LEVERAGE" && c.status === "WARNING")).toBe(true);
  });

  test("93-PILLAR IC DEAL-ROOM: exact 100% weights (7×2% + 86×1% = 100%), BUILDING_SYSTEMS_HVAC integrated & TAX_ASC740 rebalanced to 1%", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "Trane_HVAC",
        rows: [
          ["Trane Technologies — Commercial HVAC Schedule ($ in millions)"],
          ["Metric", "FY 2025"],
          ["HVAC Service Revenue", 6000],
          ["Controls & Building Automation Revenue", 2000],
          ["Commercial HVAC Revenue", 12000],
          ["Total Net Sales", 20000],
          ["Service Revenue Mix %", "30.0%"],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(rawBytes, "trane.xlsx");
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(93);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const bldgPillar = dr.pillars.find((p) => p.id === "BUILDING_SYSTEMS_HVAC");
    expect(bldgPillar?.status).toBe("PASS");
    expect(bldgPillar?.weight).toBe(1);
    const taxPillar = dr.pillars.find((p) => p.id === "TAX_ASC740");
    expect(taxPillar?.weight).toBe(1);

    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(93);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
  });

  test("1,280 CANONICAL FUNCTIONS: +10 new v11.5.0 LEGACY.* handlers + strict empty_arg/boolean + 1,280/1,280 STRICTLY UNIQUE Live Calc Oracle rows!", async () => {
    const ctx: EvalContext = {
      currentSheet: "S1",
      getCellValue: (_sh, c, r) => {
        const g: Record<string, string | number> = {
          "1,1": "Eng", "2,1": 10, "3,1": 2,
          "1,2": "Eng", "2,2": 20, "3,2": 4,
          "1,3": "Ops", "2,3": 30, "3,3": 6,
        };
        return { status: "OK", value: g[`${c},${r}`] ?? null };
      },
    };
    expect(evaluateFormula("=LEGACY.COLOR(128,64,32)", ctx).value).toBe(8405024);
    expect(evaluateFormula("=LEGACY.LET(x,10,y,20,x*y+5)", ctx).value).toBe(205);
    expect(evaluateFormula("=LAMBDA(x,LEGACY.ISOMITTED(x))()", ctx).value).toBe(true);
    expect(evaluateFormula("=LAMBDA(x,LEGACY.ISOMITTED(x))(42)", ctx).value).toBe(false);
    expect(evaluateFormula("=SUM(LEGACY.MAP(B1:B3,LAMBDA(x,x*2)))", ctx).value).toBe(120);
    expect(evaluateFormula("=LEGACY.REDUCE(100,B1:B3,LAMBDA(a,b,a+b))", ctx).value).toBe(160);
    expect(evaluateFormula("=SUM(LEGACY.SCAN(0,B1:B3,LAMBDA(a,b,a+b)))", ctx).value).toBe(100);
    expect(evaluateFormula("=SUM(LEGACY.BYROW(B1:C3,LAMBDA(r,SUM(r))))", ctx).value).toBe(72);
    expect(evaluateFormula("=SUM(LEGACY.BYCOL(B1:C3,LAMBDA(c,MAX(c))))", ctx).value).toBe(36);
    expect(evaluateFormula("=SUM(LEGACY.MAKEARRAY(2,3,LAMBDA(r,c,r*c)))", ctx).value).toBe(18);
    const gb = evaluateFormula("=LEGACY.GROUPBY(A1:A3,B1:B3,SUM,0,0)", ctx);
    expect(gb.status).toBe("OK");
    expect(gb.matrix?.find((r) => r[0] === "Eng")?.[1]).toBe(30);

    // Strict empty_arg & boolean guards
    expect(evaluateFormula("=LEGACY.COLOR(TRUE,64,32)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=LEGACY.COLOR(128,,32)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=LEGACY.MAKEARRAY(TRUE,3,LAMBDA(r,c,r+c))", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=LEGACY.REDUCE(,B1:B3,LAMBDA(a,b,a+b))", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=LEGACY.GROUPBY(,B1:B3,SUM)", ctx).errorCode).toBe("#VALUE!");

    // 1,280/1,280 STRICTLY UNIQUE Oracle rows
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(1280);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot bldg` end-to-end + Web Studio v11.5.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v115-cli-"));
    try {
      const inPath = join(dir, "kone_bldg.xlsx");
      const outXlsx = join(dir, "kone_out.xlsx");
      const outMemo = join(dir, "kone_out.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "KONE_Elevators",
            rows: [
              ["KONE Oyj — Vertical Transport Schedule (€ in millions)"],
              ["Metric", "FY 2025"],
              ["Service & Maintenance Revenue", 4800],
              ["Modernization Revenue", 2200],
              ["New Equipment Revenue", 4200],
              ["Total Revenue", 11200],
              ["Service Revenue Mix %", "42.9%"],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "bldg",
          inPath,
          "--client",
          "KONE Oyj",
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
      expect(readFileSync(outMemo, "utf-8")).toContain("KONE Oyj");
      const outWb = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "kone_out.xlsx");
      expect(outWb.sheets.some((s) => s.name === "_Crossfoot_BldgSys_Audit")).toBe(true);

      const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf-8");
      expect(html).toContain('id="open-bldg-btn"');
      expect(html).toContain('id="bldg-panel"');
      expect(html).toMatch(/\b(?:\d{2,3})\s+Pillars/);
      expect(html).toMatch(/Crossfoot v11\.[5-9]\.0|Crossfoot v1[2-9]\./);
      expect(html).not.toMatch(/\sstyle=/i);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
