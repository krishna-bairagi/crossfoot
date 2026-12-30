import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  CROSSFOOT_VERSION,
  runExecutiveDiligenceSuite,
  runTimberForestryLumberAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportTimberForestryLumberAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v10.8.0 — Timberland, Forestry, Lumber & Wood Products REITs (#86), 86-Pillar Deal-Room & 1,210 CANONICAL FUNCTIONS!", () => {
  test("PASS: Clean 2-period Weyerhaeuser / Rayonier Timberland REIT schedule ties all 17 proofs + 2 multi-period Carryforwards + 2-tab live COUNTIF 52-col .xlsx export", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Weyerhaeuser_Timber_REIT",
        rows: [
          ["Weyerhaeuser Co. (WY) — Timberland REIT & Wood Products ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Timberlands Revenue", 2040, 2160], // 34M tons * $60 = $2,040M; 36M tons * $60 = $2,160M
          ["Wood Products Revenue", 4800, 5200], // 8,000 MMBF (8M MBF) * $600/MBF = $4,800M; 8,000 MMBF * $650/MBF = $5,200M
          ["Real Estate & ENE Revenue", 460, 540],
          ["Total Revenue", 7300, 7900],
          ["Sawlog Volume (million tons)", 23.8, 25.2],
          ["Pulpwood Volume (million tons)", 10.2, 10.8],
          ["Total Harvest Volume (million tons)", 34.0, 36.0],
          ["Sawlog Mix (%)", { value: 0.70, styleIdx: 4 }, { value: 0.70, styleIdx: 4 }],
          ["Stumpage Realization ($/ton)", 60.0, 60.0],
          ["Lumber Shipments (MMBF)", 8000, 8000],
          ["Rated Mill Capacity (MMBF)", 9600, 9600],
          ["Mill Realization ($/MBF)", 600.0, 650.0],
          ["Mill Capacity Utilization (%)", { value: 8000 / 9600, styleIdx: 4 }, { value: 8000 / 9600, styleIdx: 4 }],
          ["Log & Fiber Cost", 1825, 1975],
          ["Log & Fiber Cost (%)", { value: 0.25, styleIdx: 4 }, { value: 0.25, styleIdx: 4 }],
          ["Cost of Products Sold", 4900, 5250],
          ["Gross Profit", 2400, 2650],
          ["Gross Margin (%)", { value: 2400 / 7300, styleIdx: 4 }, { value: 2650 / 7900, styleIdx: 4 }],
          ["Operating Income", 1400, 1600],
          ["Depreciation & Amortization", 350, 370],
          ["Timber Depletion", 210, 220],
          ["Non-Cash Basis of Real Estate Sold", 140, 160],
          ["Adjusted EBITDA", 2100, 2350],
          ["Adjusted EBITDA Margin (%)", { value: 2100 / 7300, styleIdx: 4 }, { value: 2350 / 7900, styleIdx: 4 }],
          ["Beginning Timberland Acres (thousands)", 10400, 10550],
          ["Timberland Acres Acquired (thousands)", 200, 150],
          ["Timberland Acres Sold (thousands)", 50, 100],
          ["Ending Timberland Acres (thousands)", 10550, 10600],
          ["Harvest Yield (tons/acre)", 3.2458, 3.4043],
          ["Beginning Standing Timber (million tons)", 410.0, 416.0],
          ["Biological Growth (million tons)", 42.0, 44.0],
          ["Standing Timber Harvest Depletion (million tons)", 34.0, 36.0],
          ["Standing Timber Land Sales (million tons)", 2.0, 3.0],
          ["Ending Standing Timber (million tons)", 416.0, 421.0],
          ["Operating Cash Flow", 1600, 1800],
          ["Capital Expenditures", 450, 480],
          ["Adjusted FAD", 1150, 1320],
          ["Cash Dividends Paid", 750, 820],
          ["FAD Payout Ratio (%)", { value: 750 / 1150, styleIdx: 4 }, { value: 820 / 1320, styleIdx: 4 }],
          ["Diluted Shares (millions)", 730, 725],
          ["Adjusted FAD per Share ($)", 1150 / 730, 1320 / 725],
          ["Timberland Asset Value", 21100, 22260],
          ["Implied Timberland Value per Acre ($/acre)", 2000, 2100],
          ["Total Debt", 5200, 5100],
          ["Cash & Cash Equivalents", 1000, 1100],
          ["Net Debt", 4200, 4000],
          ["Net Debt / Adjusted EBITDA", 2.0, 4000 / 2350],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "weyerhaeuser.xlsx");
    const report = runTimberForestryLumberAudit({ xlsxModel: wb });
    expect(report.overallStatus).toBe("PASS");
    expect(report.failCount).toBe(0);
    expect(report.warningCount).toBe(0);
    expect(report.passCount).toBe(40);
    expect(report.metrics.subsector).toBe("TIMBERLAND_REIT");
    expect(report.metrics.latestTotalRevenue).toBeCloseTo(7_900_000_000, 0);
    expect(report.metrics.latestEndAcres).toBeCloseTo(10_600_000, 0);
    expect(report.metrics.latestNavPerAcre).toBeCloseTo(2100, 1);
    expect(report.metrics.latestFad).toBeCloseTo(1_320_000_000, 0);
    expect(report.metrics.latestNetDebtToEbitda).toBeCloseTo(4000 / 2350, 3);

    // 2-tab live COUNTIF 52-col .xlsx export!
    const expBytes = exportTimberForestryLumberAuditXlsx(report, { clientName: "Weyerhaeuser Co." });
    const parsedExp = await parseXlsxBytes(expBytes, "wy_audit.xlsx");
    expect(parsedExp.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Timber_Audit", "_Crossfoot_Timber_Sched"]);
    const auditSh = parsedExp.sheets[0]!;
    expect(auditSh.cells.get("B11")?.evaluatedValue).toBe(40); // live =COUNTIF(...,"PASS")
    expect(auditSh.cells.get("B13")?.evaluatedValue).toBe(0); // live =COUNTIF(...,"FAIL")
    const schedSh = parsedExp.sheets[1]!;
    expect(schedSh.cells.get("BF1")?.cachedValue).toBe("Net Debt / EBITDA"); // Col 58 = BF!
  });

  test("FAIL & 5 AMBER Watches: catches Rev Mix break, Acres Carryforward break, Low Mill Util, Compressed EBITDA Margin, High FAD Payout, High Leverage & Biological Over-Harvesting", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Stress_Timber_REIT",
        rows: [
          ["Rayonier Inc. — Timberland REIT Stress ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Timberlands Revenue", 400, 420],
          ["Wood Products Revenue", 300, 310],
          ["Total Revenue", 700, 999], // Rev mix break!
          ["Lumber Shipments (MMBF)", 600, 620],
          ["Rated Mill Capacity (MMBF)", 1000, 1000],
          ["Mill Capacity Utilization (%)", 60.0, 62.0], // < 75% AMBER!
          ["Operating Income", 80, 90],
          ["Depreciation & Amortization", 50, 50],
          ["Adjusted EBITDA", 130, 140], // 140/999 = 14.0% < 25% REIT floor!
          ["Adjusted EBITDA Margin (%)", 18.57, 14.01],
          ["Beginning Timberland Acres (thousands)", 2000, 2500], // Carryforward break vs 2100!
          ["Timberland Acres Acquired (thousands)", 100, 50],
          ["Ending Timberland Acres (thousands)", 2100, 2550],
          ["Beginning Standing Timber (million tons)", 80, 78],
          ["Biological Growth (million tons)", 8, 8],
          ["Standing Timber Harvest Depletion (million tons)", 10, 11], // > Growth -> Overharvest AMBER!
          ["Ending Standing Timber (million tons)", 78, 75],
          ["Operating Cash Flow", 150, 155],
          ["Capital Expenditures", 50, 55],
          ["Adjusted FAD", 100, 100],
          ["Cash Dividends Paid", 95, 110], // 110% > 90% AMBER!
          ["FAD Payout Ratio (%)", 95.0, 110.0],
          ["Total Debt", 700, 720],
          ["Cash & Cash Equivalents", 50, 60],
          ["Net Debt", 650, 660],
          ["Net Debt / Adjusted EBITDA", 5.0, 4.71], // > 4.0x REIT AMBER!
        ],
      },
    ]);
    const wb = await parseXlsxBytes(bytes, "stress.xlsx");
    const rep = runTimberForestryLumberAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.kind === "TIMBER_REV_MIX_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "TIMBER_ACRES_CARRYFORWARD_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "TIMBER_WATCH_MILL_UTIL" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "TIMBER_WATCH_EBITDA_MARGIN" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "TIMBER_WATCH_FAD_PAYOUT" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "TIMBER_WATCH_LEVERAGE" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "TIMBER_WATCH_OVERHARVEST" && c.status === "WARNING")).toBe(true);
  });

  test("86-PILLAR IC DEAL-ROOM: exact 100% weights (14×2% + 72×1% = 100%), TIMBER_FORESTRY_REITS integrated & HEDGE_ASC815 rebalanced to 1%", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "West_Fraser_Lumber",
        rows: [
          ["West Fraser Timber Co. — Lumber & OSB ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Lumber Shipments (MMBF)", 5000],
          ["Rated Mill Capacity (MMBF)", 6000],
          ["Mill Realization ($/MBF)", 500],
          ["Wood Products Revenue", 2500],
          ["Mill Capacity Utilization (%)", { value: 5000 / 6000, styleIdx: 4 }],
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(bytes, "wfg.xlsx") });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(86);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const timberPillar = dr.pillars.find((p) => p.id === "TIMBER_FORESTRY_REITS");
    expect(timberPillar?.status).toBe("PASS");
    expect(timberPillar?.weight).toBe(1);
    const hedgePillar = dr.pillars.find((p) => p.id === "HEDGE_ASC815");
    expect(hedgePillar?.weight).toBe(1);

    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(86);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
  });

  test("1,210 CANONICAL FUNCTIONS: +10 new v10.8.0 LEGACY.* handlers (EXPAND, PERCENTOF, INFO, TRIMRANGE, REGEXTEST, REGEXEXTRACT, REGEXREPLACE, SINGLE, ASC, JIS) + 1,210/1,210 STRICTLY UNIQUE Oracle rows!", () => {
    const grid: Record<string, number | string | null> = {
      A1: null, B1: null, C1: null,
      A2: null, B2: 10,   C2: 20,
      A3: null, B3: 30,   C3: 40,
    };
    const ctx = {
      currentSheet: "Model",
      currentRow: 2,
      currentCol: 2,
      getCellValue: (_s: string, col: number, row: number) => {
        const key = `${String.fromCharCode(64 + col)}${row}`;
        return { status: "OK" as const, value: grid[key] ?? null };
      },
    };

    expect(evaluateFormula('=LEGACY.EXPAND(B2:C2,2,3,"X")', ctx).matrix).toEqual([[10, 20, "X"], ["X", "X", "X"]]);
    expect(evaluateFormula("=LEGACY.PERCENTOF(B2:C2,B2:C3)", ctx).value).toBeCloseTo(30 / 100, 8);
    expect(evaluateFormula('=LEGACY.INFO("recalc")', ctx).value).toBe("Automatic");
    expect(evaluateFormula("=LEGACY.TRIMRANGE(A1:C3)", ctx).matrix).toEqual([[10, 20], [30, 40]]);
    expect(evaluateFormula('=LEGACY.REGEXTEST("WY-2025","^WY-\\d{4}$")', ctx).value).toBe(true);
    expect(evaluateFormula('=LEGACY.REGEXEXTRACT("WY-4850-MBF","\\d+")', ctx).value).toBe("4850");
    expect(evaluateFormula('=LEGACY.REGEXREPLACE("2024 vs 2025","\\d{4}","FY")', ctx).value).toBe("FY vs FY");
    expect(evaluateFormula("=LEGACY.SINGLE(B1:B3)", ctx).value).toBe(10);
    expect(evaluateFormula('=LEGACY.ASC("ＷＹ２０２５")', ctx).value).toBe("WY2025");
    expect(evaluateFormula('=LEGACY.JIS("WY2025")', ctx).value).toBe("ＷＹ２０２５");

    // Strict guard checks on new LEGACY.* handlers
    expect(evaluateFormula("=LEGACY.EXPAND(B2:C2,TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.REGEXTEST("WY","WY",TRUE)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.ASC(TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.INFO()", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // Verify 1,210 / 1,210 STRICTLY UNIQUE LIVE CALC ORACLE ROWS!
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(1210);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot timber` end-to-end + Web Studio v10.8.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v108-"));
    try {
      const inPath = join(dir, "potlatch.xlsx");
      const outXlsx = join(dir, "potlatch_audit.xlsx");
      const outMemo = join(dir, "potlatch_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "PotlatchDeltic_REIT",
            rows: [
              ["PotlatchDeltic Corp. — Timberland REIT ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Timberlands Revenue", 420],
              ["Wood Products Revenue", 680],
              ["Real Estate & ENE Revenue", 100],
              ["Total Revenue", 1200],
              ["Operating Cash Flow", 340],
              ["Capital Expenditures", 90],
              ["Adjusted FAD", 250],
              ["Cash Dividends Paid", 140],
              ["FAD Payout Ratio (%)", { value: 140 / 250, styleIdx: 4 }],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "timber",
          inPath,
          "--client",
          "PotlatchDeltic",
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
      expect(readFileSync(outMemo, "utf-8")).toContain("Timberland, Forestry & Wood Products");
      const parsedXlsx = await parseXlsxBytes(readFileSync(outXlsx), "potlatch_audit.xlsx");
      expect(parsedXlsx.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Timber_Audit", "_Crossfoot_Timber_Sched"]);

      const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
      expect(CROSSFOOT_VERSION).toMatch(/^(?:10|11|\d{2,})\.\d+\./);
      expect(html).toMatch(/Crossfoot v(?:10|11|\d{2,})\.\d+\./);
      expect(html).toContain('id="open-timber-btn"');
      expect(html).toContain('id="timber-panel"');
      expect(html).toMatch(/\((?:86|[89]\d) Pillars\)/);
      expect(html).not.toMatch(/\sstyle=/i);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
