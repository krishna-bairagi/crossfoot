import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  CROSSFOOT_VERSION,
  renderAerospaceMroAuditMarkdown,
  runAerospaceMroEnginesAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportAerospaceMroAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { evaluateFormula, type EvalContext } from "../../packages/xlsx/src/formula.ts";

describe("Crossfoot v11.2.0 (HISTORIC 90-PILLAR DEAL-ROOM & 1,250 CANONICAL FNS MILESTONE!) — Aerospace Tier-1 Aftermarket, Jet Engines, Avionics & MRO (#90)", () => {
  test("PASS: Clean GE Aerospace / Safran 2-period schedule ties all 16 proofs + 2 carryforwards + 60-col 2-tab live COUNTIF .xlsx export", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "GE_Aero_MRO",
        rows: [
          ["GE Aerospace — Institutional Propulsion & Aftermarket Supplement ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Commercial Aftermarket Revenue", 21000, 24500],
          ["Commercial OE Revenue", 9000, 10500],
          ["Defense Propulsion Revenue", 9000, 10000],
          ["Total Aerospace Revenue", 39000, 45000],
          ["Commercial Aftermarket Mix %", 53.85, 54.44],
          ["Engine Flying Hours (millions)", 80.0, 88.0],
          ["Revenue per Engine Flying Hour ($)", 150.0, 160.0],
          ["PBH / LTSA Services Revenue", 12000, 14080],
          ["Engine Shop Visits", 2000, 2200],
          ["Revenue per Shop Visit ($ in millions)", 4.5, 4.736],
          ["MRO Overhaul Revenue", 9000, 10419.2],
          ["Total Orders", 48000, 56250],
          ["Book-to-Bill", 1.23, 1.25],
          ["Beginning Backlog", 150000, 159000],
          ["Ending Backlog", 159000, 170250],
          ["Beginning Installed Engine Fleet", 44000, 45200],
          ["Engine Deliveries", 1800, 2000],
          ["Engine Retirements", 600, 500],
          ["Ending Installed Engine Fleet", 45200, 46700],
          ["Beginning LTSA Contract Asset", 9000, 9500],
          ["LTSA Additions", 6000, 6500],
          ["LTSA Cash Collected", 5500, 6000],
          ["Ending LTSA Contract Asset", 9500, 10000],
          ["LTSA Contract Asset % of Revenue", 24.36, 22.22],
          ["Cost of Sales", 25350, 28800],
          ["Gross Profit", 13650, 16200],
          ["Gross Margin %", 35.0, 36.0],
          ["Company-Funded R&D", 1950, 2250],
          ["Customer-Funded R&D", 1050, 1150],
          ["Total R&D", 3000, 3400],
          ["R&D Intensity %", 5.0, 5.0],
          ["SG&A Expense", 4200, 4500],
          ["Operating Income", 7500, 9450],
          ["Operating Margin %", 19.23, 21.0],
          ["Depreciation & Amortization", 1500, 1650],
          ["Adjusted EBITDA", 9000, 11100],
          ["Adjusted EBITDA Margin %", 23.08, 24.67],
          ["Commercial Aftermarket Operating Profit", 6300, 7840],
          ["Commercial Aftermarket Operating Margin %", 30.0, 32.0],
          ["Operating Cash Flow", 7200, 8800],
          ["Capital Expenditures", 1100, 1300],
          ["Free Cash Flow", 6100, 7500],
          ["Adjusted Net Income", 5800, 7100],
          ["FCF Conversion %", 105.17, 105.63],
          ["NOPAT", 6000, 7560],
          ["Invested Capital", 28000, 30000],
          ["ROIC %", 21.43, 26.07],
          ["Total Debt", 20000, 19500],
          ["Cash and Cash Equivalents", 13000, 14500],
          ["Net Debt", 7000, 5000],
          ["Net Debt / Adj. EBITDA", 0.78, 0.45],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "ge_aero_2025.xlsx");
    const rep = runAerospaceMroEnginesAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(48);
    expect(rep.metrics.subsector).toBe("COMMERCIAL_JET_ENGINES");
    expect(rep.metrics.latestTotalRevenue).toBeCloseTo(45e9, -6);
    expect(rep.metrics.latestAftermarketMixPct).toBeCloseTo(54.44, 1);
    expect(rep.metrics.latestBookToBill).toBeCloseTo(1.25, 2);
    expect(rep.metrics.latestEndBacklog).toBeCloseTo(170.25e9, -6);
    expect(rep.metrics.latestEndInstalledFleet).toBe(46700);
    expect(rep.metrics.latestFcfConversionPct).toBeCloseTo(105.63, 1);

    const md = renderAerospaceMroAuditMarkdown(rep, { clientName: "GE Aerospace" });
    expect(md).toContain("Aerospace Tier-1 Aftermarket, Jet Engines, Avionics & MRO");
    expect(md).toContain("$45.00B");

    const expBytes = exportAerospaceMroAuditXlsx(rep, { clientName: "GE Aerospace" });
    const expWb = await parseXlsxBytes(expBytes, "ge_aero_audit.xlsx");
    expect(expWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_AeroMRO_Audit", "_Crossfoot_AeroMRO_Sched"]);
    const schedSheet = expWb.sheets.find((s) => s.name === "_Crossfoot_AeroMRO_Sched")!;
    expect([...schedSheet.cells.values()].filter((c) => c.row === 1).length).toBe(60);
  });

  test("FAIL & 5 Peer-Tiered AMBER Watches: catches Rev Mix break, B2B < 1.0x, AM Mix < 40%, EBITDA Margin < 20%, FCF Conv < 70% & Leverage > 3.5x", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Aero_Stress",
        rows: [
          ["Rolls-Royce — Stress Case (£ in millions)"],
          ["Metric", "FY 2025"],
          ["Commercial Aftermarket Revenue", 5000],
          ["Commercial OE Revenue", 10000],
          ["Total Aerospace Revenue", 16000], // £1B mix break!
          ["Commercial Aftermarket Mix %", 31.25], // < 40% watch!
          ["Total Orders", 14400],
          ["Book-to-Bill", 0.90], // < 1.0x watch!
          ["Operating Income", 2000],
          ["Depreciation & Amortization", 800],
          ["Adjusted EBITDA", 2800],
          ["Adjusted EBITDA Margin %", 17.5], // < 20% watch!
          ["Operating Cash Flow", 2200],
          ["Capital Expenditures", 800],
          ["Free Cash Flow", 1400],
          ["Adjusted Net Income", 2500],
          ["FCF Conversion %", 56.0], // < 70% watch!
          ["Total Debt", 13000],
          ["Cash and Cash Equivalents", 1800],
          ["Net Debt", 11200],
          ["Net Debt / Adj. EBITDA", 4.0], // > 3.5x watch!
        ],
      },
    ]);
    const rep = runAerospaceMroEnginesAudit({ xlsxModel: await parseXlsxBytes(bytes, "rr_stress.xlsx") });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.kind === "AERO_REV_MIX_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "AERO_WATCH_BOOK_TO_BILL" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "AERO_WATCH_AFTERMARKET_MIX" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "AERO_WATCH_EBITDA_MARGIN" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "AERO_WATCH_FCF_CONV" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "AERO_WATCH_LEVERAGE" && c.status === "WARNING")).toBe(true);
  });

  test("HISTORIC 90-PILLAR IC DEAL-ROOM: exact 100% weights (10×2% + 80×1% = 100%), AEROSPACE_MRO_ENGINES integrated & INVENTORY_ASC330 rebalanced to 1%", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "TDG_TransDigm",
        rows: [
          ["TransDigm Group — Proprietary Aftermarket ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Commercial Aftermarket Revenue", 4800],
          ["Commercial OE Revenue", 3200],
          ["Total Aerospace Revenue", 8000],
          ["Commercial Aftermarket Mix %", 60.0],
          ["Operating Income", 3600],
          ["Depreciation & Amortization", 560],
          ["Adjusted EBITDA", 4160],
          ["Adjusted EBITDA Margin %", 52.0],
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(bytes, "tdg.xlsx") });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(90);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const aeroPillar = dr.pillars.find((p) => p.id === "AEROSPACE_MRO_ENGINES");
    expect(aeroPillar?.status).toBe("PASS");
    expect(aeroPillar?.weight).toBe(1);
    const invPillar = dr.pillars.find((p) => p.id === "INVENTORY_ASC330");
    expect(invPillar?.weight).toBe(1);

    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(90);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
  });

  test("HISTORIC 1,250 CANONICAL FUNCTIONS: +10 new v11.2.0 LEGACY.{ADD,MINUS,MULTIPLY,DIVIDE,GT,GTE,LT,LTE,EQ,NE} + 1,250/1,250 STRICTLY UNIQUE Oracle rows!", () => {
    const grid: Record<string, number | string | null> = { A1: 100, A2: 200 };
    const ctx: EvalContext = {
      currentSheet: "Model",
      getCellValue: (_s: string, col: number, row: number) => ({
        status: "OK",
        value: grid[`${String.fromCharCode(64 + col)}${row}`] ?? null,
      }),
      resolveDefinedName: (name: string) => (name.toUpperCase() === "MY_RNG" ? "Model!A1:A2" : undefined),
    };

    expect(evaluateFormula("=LEGACY.ADD(32500,14250)", ctx).value).toBe(46750);
    expect(evaluateFormula("=LEGACY.MINUS(46750,18900)", ctx).value).toBe(27850);
    expect(evaluateFormula("=LEGACY.MULTIPLY(420,135)", ctx).value).toBe(56700);
    expect(evaluateFormula("=LEGACY.DIVIDE(63000,150)", ctx).value).toBe(420);
    expect(evaluateFormula("=LEGACY.GT(46750,40000)", ctx).value).toBe(true);
    expect(evaluateFormula("=LEGACY.GTE(1.25,1.25)", ctx).value).toBe(true);
    expect(evaluateFormula("=LEGACY.LT(18.5,22.0)", ctx).value).toBe(true);
    expect(evaluateFormula("=LEGACY.LTE(2.45,3.5)", ctx).value).toBe(true);
    expect(evaluateFormula('=LEGACY.EQ("GE","GE")', ctx).value).toBe(true);
    expect(evaluateFormula('=LEGACY.NE("TDG","HEI")', ctx).value).toBe(true);

    // Strict guards (div/0, empty_arg, range, defined-name range, matrix, lambda)
    expect(evaluateFormula("=LEGACY.DIVIDE(10,0)", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula("=LEGACY.ADD(,5)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.MULTIPLY(A1:A2,2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.GT(MY_RNG,50)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.EQ(VSTACK(1,2),1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.ADD(LAMBDA(x,x),1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // Verify 1,250 / 1,250 STRICTLY UNIQUE LIVE CALC ORACLE ROWS!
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(1250);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot aeromro` end-to-end + Web Studio v11.2.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v112-"));
    try {
      const inPath = join(dir, "heico.xlsx");
      const outXlsx = join(dir, "heico_audit.xlsx");
      const outMemo = join(dir, "heico_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "HEI_Aftermarket",
            rows: [
              ["HEICO Corporation ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Commercial Aftermarket Revenue", 2800],
              ["Commercial OE Revenue", 1200],
              ["Total Aerospace Revenue", 4000],
              ["Cost of Sales", 2400],
              ["Gross Profit", 1600],
              ["Gross Margin %", 40.0],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "aeromro",
          inPath,
          "--client",
          "HEICO Corp",
          "--out-xlsx",
          outXlsx,
          "--out-memo",
          outMemo,
          "--fail-on-red",
        ],
        { encoding: "utf-8" },
      );
      expect(res.status).toBe(0);
      expect(readFileSync(outMemo, "utf-8")).toContain("HEICO Corp");
      const reloaded = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "heico_audit.xlsx");
      expect(reloaded.sheets.map((s) => s.name)).toEqual(["_Crossfoot_AeroMRO_Audit", "_Crossfoot_AeroMRO_Sched"]);

      const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf-8");
      expect(html).toContain('id="open-aeromro-btn"');
      expect(html).toContain('id="aeromro-panel"');
      expect(html).toMatch(/\b(?:\d{2,3})\s+Pillars/);
      expect(html).toMatch(/Crossfoot v\d+\.\d+\.\d+/);
      expect(html).not.toMatch(/\sstyle="/i);
      expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
