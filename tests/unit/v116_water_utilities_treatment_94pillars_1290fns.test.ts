import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  renderWaterUtilitiesAuditMarkdown,
  runExecutiveDiligenceSuite,
  runWaterUtilitiesAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportWaterUtilitiesAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v11.6.0 — Institutional Water, Wastewater & Environmental Utilities (#94), 94-Pillar Deal-Room & 1,290 CANONICAL FNS!", () => {
  test("PASS: Clean American Water Works / Severn Trent 2-period regulated water utility schedule ties all 16 proofs + 2-tab live COUNTIF 51-col .xlsx export", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "AWK_Water_2025",
        rows: [
          ["American Water Works Company — Regulated Water & Wastewater Utility ($ in millions)"],
          ["Line Item", "FY 2024", "FY 2025"],
          ["Water Supply Revenue", 3150, 3400],
          ["Wastewater Revenue", 600, 650],
          ["Military Services Revenue", 450, 500],
          ["Total Operating Revenues", 4200, 4550],
          ["Regulated Water & Wastewater Mix %", "89.3%", "89.0%"],
          ["System Input Volume (million gallons)", 420000, 425000],
          ["Billed Water Volume (million gallons)", 350000, 362000],
          ["Non-Revenue Water Volume (million gallons)", 70000, 63000],
          ["Non-Revenue Water (NRW) %", "16.7%", "14.8%"],
          ["Effective Water Tariff ($ per kGal)", 9.0, 9.3923],
          ["Beginning Rate Base", 21500, 23600],
          ["Rate Base Capital Additions", 2800, 3100],
          ["Rate Base Acquisitions", 100, 150],
          ["Rate Base Depreciation", 800, 850],
          ["Ending Rate Base", 23600, 26000],
          ["Net Income", 970, 1066],
          ["Common Equity", 9800, 10700],
          ["Earned ROE %", "9.90%", "9.96%"],
          ["Authorized ROE %", "9.80%", "9.80%"],
          ["O&M Expense", 1428, 1501.5],
          ["O&M Efficiency Ratio %", "34.0%", "33.0%"],
          ["Cost of Water", 1680, 1774.5],
          ["Gross Profit", 2520, 2775.5],
          ["Gross Margin %", "60.0%", "61.0%"],
          ["Operating Income", 1512, 1683.5],
          ["Operating Margin %", "36.0%", "37.0%"],
          ["Depreciation & Amortization", 748, 816.5],
          ["Adj. EBITDA", 2260, 2500],
          ["Adj. EBITDA Margin %", "53.8%", "54.9%"],
          ["Growth CapEx", 800, 900],
          ["Maintenance CapEx", 2000, 2200],
          ["Total CapEx", 2800, 3100],
          ["CapEx Intensity %", "66.7%", "68.1%"],
          ["Operating Cash Flow", 1950, 2150],
          ["Free Cash Flow", -850, -950],
          ["Funds From Operations (FFO)", 1820, 2000],
          ["FFO / Total Debt %", "14.56%", "14.81%"],
          ["Total Debt", 12500, 13500],
          ["Cash and Cash Equivalents", 300, 350],
          ["Net Debt", 12200, 13150],
          ["Net Debt / Adj. EBITDA", 5.4, 5.26],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(rawBytes, "awk_water_2025.xlsx");
    const rep = runWaterUtilitiesAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(36);
    expect(rep.metrics.subsector).toBe("REGULATED_WATER_UTILITIES");
    expect(rep.metrics.latestTotalRevenue).toBe(4550e6);
    expect(rep.metrics.latestEndRateBase).toBe(26000e6);
    expect(rep.metrics.latestNrwPct).toBeCloseTo(14.8, 1);
    expect(rep.metrics.latestEarnedRoePct).toBeCloseTo(9.96, 2);
    expect(rep.metrics.latestFfoToDebtPct).toBeCloseTo(14.81, 2);

    const md = renderWaterUtilitiesAuditMarkdown(rep, { clientName: "American Water Works" });
    expect(md).toContain("American Water Works");
    expect(md).toContain("Rate Base");

    const xlsxOut = exportWaterUtilitiesAuditXlsx(rep, { clientName: "American Water Works" });
    const parsedOut = await parseXlsxBytes(xlsxOut, "water_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Water_Audit", "_Crossfoot_Water_Sched"]);
    const auditSheet = parsedOut.sheets[0]!;
    const formulas = [...auditSheet.cells.values()].map((c) => c.formula ?? "");
    expect(formulas.some((f) => f.includes("COUNTA("))).toBe(true);
    expect(formulas.some((f) => f.includes('COUNTIF(') && f.includes('"PASS"'))).toBe(true);
  });

  test("FAIL & 5 AMBER Watches: catches Rev Mix break, NRW > 20%, ROE lag > 50 bps, O&M > 38%, FFO/Debt < 12% & Net Lev > 6.0x", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "SevernTrent_Stress",
        rows: [
          ["Severn Trent plc — Regulated Water Utility Stress (£ in millions)"],
          ["Metric", "FY 2025"],
          ["Water Supply Revenue", 1200],
          ["Wastewater Revenue", 800],
          ["Total Revenue", 2150], // Break (+150 plug!)
          ["System Input Volume (million m3)", 500],
          ["Billed Water Volume (million m3)", 375],
          ["Non-Revenue Water Volume (million m3)", 125],
          ["Non-Revenue Water (NRW) %", "25.0%"], // > 20% watch
          ["Net Income", 210],
          ["Common Equity", 3000],
          ["Earned ROE %", "7.00%"], // Trails 9.50% allowed by 250 bps -> watch
          ["Authorized ROE %", "9.50%"],
          ["O&M Expense", 903],
          ["O&M Efficiency Ratio %", "42.0%"], // > 38% watch
          ["Adj. EBITDA", 950],
          ["FFO", 700],
          ["FFO / Total Debt %", "10.00%"], // < 12% watch
          ["Total Debt", 7000],
          ["Cash and Cash Equivalents", 500],
          ["Net Debt", 6500],
          ["Net Debt / Adj. EBITDA", 6.84], // > 6.0x watch
        ],
      },
    ]);
    const wb = await parseXlsxBytes(rawBytes, "severn_stress.xlsx");
    const rep = runWaterUtilitiesAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.metrics.currency).toBe("GBP");
    expect(rep.checks.some((c) => c.kind === "WATER_REV_MIX_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "WATER_WATCH_NRW_LOSS" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "WATER_WATCH_ROE_SPREAD" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "WATER_WATCH_OM_EFFICIENCY" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "WATER_WATCH_FFO_DEBT" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "WATER_WATCH_LEVERAGE" && c.status === "WARNING")).toBe(true);
  });

  test("94-PILLAR IC DEAL-ROOM: exact 100% weights (6×2% + 88×1% = 100%), WATER_UTILITIES_TREATMENT integrated & REV_REC_ASC606 rebalanced to 1%", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "Xylem_WaterTech",
        rows: [
          ["Xylem Inc. — Water Treatment & Smart Metering ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Water Supply Revenue", 2000],
          ["Water Treatment & Smart Metering Revenue", 6500],
          ["Total Revenue", 8500],
          ["Operating Income", 1275],
          ["Operating Margin %", "15.0%"],
          ["Depreciation & Amortization", 425],
          ["Adj. EBITDA", 1700],
          ["Adj. EBITDA Margin %", "20.0%"],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(rawBytes, "xylem.xlsx");
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(94);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const waterPillar = dr.pillars.find((p) => p.id === "WATER_UTILITIES_TREATMENT");
    expect(waterPillar?.status).toBe("PASS");
    expect(waterPillar?.weight).toBe(1);
    const rrPillar = dr.pillars.find((p) => p.id === "REV_REC_ASC606");
    expect(rrPillar?.weight).toBe(1);

    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(94);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
  });

  test("1,290 CANONICAL FUNCTIONS: +10 new v11.6.0 handlers (completing 100% LEGACY.* + FULLWIDTH/HALFWIDTH + BIT*_ADD) + 1,290/1,290 STRICTLY UNIQUE Live Calc Oracle rows!", () => {
    const ctx: EvalContext = {
      currentSheet: "S1",
      getCellValue: (_sh, c, r) => {
        const g: Record<string, string | number> = {
          "1,1": "Eng", "2,1": "US", "3,1": 1200,
          "1,2": "Eng", "2,2": "EU", "3,2": 950,
          "1,3": "Ops", "2,3": "EU", "3,3": 400,
        };
        return { status: "OK", value: g[`${c},${r}`] ?? null };
      },
    };
    const pb = evaluateFormula("=LEGACY.PIVOTBY(A1:A3,B1:B3,C1:C3,SUM,0,0,0,0)", ctx);
    expect(pb.status).toBe("OK");
    expect(evaluateFormula("=SUM(LEGACY.ARRAYFORMULA(C1:C3*2))", ctx).value).toBe(5100);
    expect(evaluateFormula("=LEGACY.LAMBDA(x,y,x+y*2)(10,25)", ctx).value).toBe(60);
    expect(evaluateFormula('=FULLWIDTH("AWK2026")', ctx).value).toBe("ＡＷＫ２０２６");
    expect(evaluateFormula('=HALFWIDTH("ＡＷＫ２０２６")', ctx).value).toBe("AWK2026");
    expect(evaluateFormula("=BITAND_ADD(254,173)", ctx).value).toBe(172);
    expect(evaluateFormula("=BITOR_ADD(192,43)", ctx).value).toBe(235);
    expect(evaluateFormula("=BITXOR_ADD(315,182)", ctx).value).toBe(397);
    expect(evaluateFormula("=BITLSHIFT_ADD(37,5)", ctx).value).toBe(1184);
    expect(evaluateFormula("=BITRSHIFT_ADD(9472,4)", ctx).value).toBe(592);

    // Strict empty_arg / boolean / lambda guards
    expect(evaluateFormula("=LEGACY.PIVOTBY(,B1:B3,C1:C3,SUM)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=LEGACY.ARRAYFORMULA()", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=LEGACY.LAMBDA(x,)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=BITAND_ADD(TRUE,1)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=BITLSHIFT_ADD(,2)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=FULLWIDTH(LAMBDA(x,x))", ctx).errorCode).toBe("#VALUE!");

    // 1,290/1,290 STRICTLY UNIQUE Oracle rows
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(1290);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot water` end-to-end + Web Studio v11.6.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v116-cli-"));
    try {
      const inPath = join(dir, "veolia_water.xlsx");
      const outXlsx = join(dir, "veolia_out.xlsx");
      const outMemo = join(dir, "veolia_out.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Veolia_Water",
            rows: [
              ["Veolia — Municipal Water & Desalination Concessions (€ in millions)"],
              ["Metric", "FY 2025"],
              ["Water Supply Revenue", 11000],
              ["Wastewater Revenue", 6000],
              ["Water Treatment & Smart Metering Revenue", 3000],
              ["Total Revenue", 20000],
              ["Regulated Water & Wastewater Mix %", "85.0%"],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "water",
          inPath,
          "--client",
          "Veolia Water",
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
      expect(readFileSync(outMemo, "utf-8")).toContain("Veolia Water");
      const outWb = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "veolia_out.xlsx");
      expect(outWb.sheets.some((s) => s.name === "_Crossfoot_Water_Audit")).toBe(true);

      const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf-8");
      expect(html).toContain('id="open-water-btn"');
      expect(html).toContain('id="water-panel"');
      expect(html).toMatch(/9[4-9] Pillars|1[0-9]{2} Pillars/);
      expect(html).toMatch(/Crossfoot v11\.[6-9]\.0|Crossfoot v1[2-9]\./);
      expect(html).not.toMatch(/\sstyle=/i);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
