import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  renderSpaceSatellitesAuditMarkdown,
  runExecutiveDiligenceSuite,
  runSpaceSatellitesAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportSpaceSatellitesAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("HISTORIC Crossfoot v11.7.0 — Institutional Space, Satellites & Geospatial Infra (#95), 95-Pillar Deal-Room & 1,300 CANONICAL FNS!", () => {
  test("PASS: Clean Iridium / Rocket Lab 2-period space & satellite schedule ties all 16 proofs + 2-tab live COUNTIF 53-col .xlsx export", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "Iridium_Space_2025",
        rows: [
          ["Iridium Communications — LEO Satellite Network & Connectivity ($ in millions)"],
          ["Line Item", "FY 2024", "FY 2025"],
          ["Satellite Service Revenue", 600, 648],
          ["Launch & Space Systems Revenue", 140, 152],
          ["Geospatial & Earth Observation Revenue", 80, 100],
          ["Total Revenue", 820, 900],
          ["Satellite Service Mix %", "73.2%", "72.0%"],
          ["Active Billable Subscribers (thousands)", 2000, 2160],
          ["Monthly ARPU ($)", 25.0, 25.0],
          ["Beginning Active Satellites", 66, 70],
          ["Satellites Deployed", 6, 8],
          ["Satellites Deorbited", 2, 2],
          ["Ending Active Satellites", 70, 76],
          ["Total Launches", 16, 20],
          ["Successful Launches", 16, 20],
          ["Launch Success Rate %", "100.0%", "100.0%"],
          ["Funded Backlog", 900, 1080],
          ["Unfunded Backlog", 300, 320],
          ["Beginning Backlog", 1050, 1200],
          ["New Orders & Contract Awards", 970, 1100],
          ["Backlog Revenue Recognized", 820, 900],
          ["Ending Backlog", 1200, 1400],
          ["Book-to-Bill Ratio", 1.18, 1.22],
          ["Cost of Revenue", 205, 216],
          ["Gross Profit", 615, 684],
          ["Gross Margin %", "75.0%", "76.0%"],
          ["R&D Expense", 57.4, 63.0],
          ["R&D Intensity %", "7.0%", "7.0%"],
          ["Operating Income", 246, 288],
          ["Operating Margin %", "30.0%", "32.0%"],
          ["Depreciation & Amortization", 190, 207],
          ["Adj. EBITDA", 436, 495],
          ["Adj. EBITDA Margin %", "53.2%", "55.0%"],
          ["Constellation CapEx", 50, 60],
          ["Maintenance CapEx", 32, 30],
          ["Total CapEx", 82, 90],
          ["CapEx Intensity %", "10.0%", "10.0%"],
          ["Operating Cash Flow", 360, 420],
          ["Free Cash Flow", 278, 330],
          ["FCF Conversion % of Adj. EBITDA", "63.8%", "66.7%"],
          ["Total Debt", 1600, 1650],
          ["Cash and Cash Equivalents", 120, 150],
          ["Net Debt", 1480, 1500],
          ["Net Debt / Adj. EBITDA", 3.39, 3.03],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(rawBytes, "iridium_space_2025.xlsx");
    const rep = runSpaceSatellitesAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(38);
    expect(rep.metrics.subsector).toBe("SATELLITE_COMMS_CONNECTIVITY");
    expect(rep.metrics.latestTotalRevenue).toBe(900e6);
    expect(rep.metrics.latestEndSatellites).toBe(76);
    expect(rep.metrics.latestActiveSubscribers).toBe(2_160_000);
    expect(rep.metrics.latestLaunchSuccessRatePct).toBeCloseTo(100.0, 1);
    expect(rep.metrics.latestBookToBill).toBeCloseTo(1.22, 2);
    expect(rep.metrics.latestEndBacklog).toBe(1400e6);
    expect(rep.metrics.latestAdjEbitdaMarginPct).toBeCloseTo(55.0, 1);
    expect(rep.metrics.latestNetDebtToEbitda).toBeCloseTo(3.03, 2);

    const md = renderSpaceSatellitesAuditMarkdown(rep, { clientName: "Iridium Communications" });
    expect(md).toContain("Iridium Communications");
    expect(md).toContain("Satellites in Orbit");

    const xlsxOut = exportSpaceSatellitesAuditXlsx(rep, { clientName: "Iridium Communications" });
    const parsedOut = await parseXlsxBytes(xlsxOut, "space_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Space_Audit", "_Crossfoot_Space_Sched"]);
    const auditSheet = parsedOut.sheets[0]!;
    const formulas = [...auditSheet.cells.values()].map((c) => c.formula ?? "");
    expect(formulas.some((f) => f.includes("COUNTA("))).toBe(true);
    expect(formulas.some((f) => f.includes('COUNTIF(') && f.includes('"PASS"'))).toBe(true);
  });

  test("FAIL & 5 AMBER Watches: catches Rev Mix break, Launch Success < 95%, BtB < 0.95x, SatCom EBITDA < 40%, CapEx > 35% & Net Lev > 4.0x", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "Eutelsat_Stress",
        rows: [
          ["Eutelsat OneWeb — Satellite Communications Stress (€ in millions)"],
          ["Metric", "FY 2025"],
          ["Satellite Service Revenue", 950],
          ["Launch & Space Systems Revenue", 150],
          ["Total Revenue", 1250], // Break (+150 plug!)
          ["Total Launches", 20],
          ["Successful Launches", 18],
          ["Launch Success Rate %", "90.0%"], // < 95% watch
          ["New Orders & Contract Awards", 1000],
          ["Book-to-Bill Ratio", 0.80], // < 0.95x watch
          ["Adj. EBITDA", 450],
          ["Adj. EBITDA Margin %", "36.0%"], // < 40% SatCom watch
          ["Total CapEx", 550],
          ["CapEx Intensity %", "44.0%"], // > 35% watch
          ["Total Debt", 2800],
          ["Cash and Cash Equivalents", 300],
          ["Net Debt", 2500],
          ["Net Debt / Adj. EBITDA", 5.56], // > 4.0x SatCom watch
        ],
      },
    ]);
    const wb = await parseXlsxBytes(rawBytes, "eutelsat_stress.xlsx");
    const rep = runSpaceSatellitesAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.metrics.currency).toBe("EUR");
    expect(rep.checks.some((c) => c.kind === "SPACE_REV_MIX_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "SPACE_WATCH_LAUNCH_SUCCESS" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "SPACE_WATCH_BOOK_TO_BILL" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "SPACE_WATCH_EBITDA_MARGIN" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "SPACE_WATCH_CAPEX_INTENSITY" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "SPACE_WATCH_LEVERAGE" && c.status === "WARNING")).toBe(true);
  });

  test("95-PILLAR IC DEAL-ROOM: exact 100% weights (5×2% + 90×1% = 100%), SPACE_SATELLITES_GEOSPATIAL integrated & LEASE_ASC842 rebalanced to 1%", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "RocketLab_Launch",
        rows: [
          ["Rocket Lab USA — Launch Services & Space Systems ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Launch & Space Systems Revenue", 550],
          ["Satellite Service Revenue", 50],
          ["Total Revenue", 600],
          ["Total Launches", 20],
          ["Successful Launches", 20],
          ["Launch Success Rate %", "100.0%"],
          ["Adj. EBITDA", 90],
          ["Adj. EBITDA Margin %", "15.0%"],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(rawBytes, "rocketlab.xlsx");
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(95);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const spacePillar = dr.pillars.find((p) => p.id === "SPACE_SATELLITES_GEOSPATIAL");
    expect(spacePillar?.status).toBe("PASS");
    expect(spacePillar?.weight).toBe(1);
    const leasePillar = dr.pillars.find((p) => p.id === "LEASE_ASC842");
    expect(leasePillar?.weight).toBe(1);

    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(95);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
  });

  test("HISTORIC 1,300 CANONICAL FUNCTIONS: +10 new v11.7.0 *_ADD handlers + 1,300/1,300 STRICTLY UNIQUE Live Calc Oracle rows!", () => {
    const ctx: EvalContext = {
      currentSheet: "S1",
      getCellValue: () => ({ status: "OK", value: null }),
    };
    expect(evaluateFormula("=ROUNDUP_ADD(14.231,2)", ctx).value).toBe(14.24);
    expect(evaluateFormula("=ROUNDDOWN_ADD(14.239,2)", ctx).value).toBe(14.23);
    expect(evaluateFormula("=SUMSQ_ADD(7,24,10)", ctx).value).toBe(725);
    expect(evaluateFormula("=COMBIN_ADD(14,5)", ctx).value).toBe(2002);
    expect(evaluateFormula("=PERMUT_ADD(9,4)", ctx).value).toBe(3024);
    expect(evaluateFormula("=ISOWEEKNUM_ADD(DATE(2026,7,15))", ctx).value).toBe(29);
    expect(evaluateFormula('=NUMBERVALUE_ADD("4.850,75",",",".")', ctx).value).toBe(4850.75);
    expect(Number(evaluateFormula("=PDURATION_ADD(0.06,5000,8500)", ctx).value)).toBeCloseTo(
      Math.log(8500 / 5000) / Math.log(1.06),
      10,
    );
    expect(Number(evaluateFormula("=RRI_ADD(6,4000,7200)", ctx).value)).toBeCloseTo(
      Math.pow(7200 / 4000, 1 / 6) - 1,
      10,
    );
    expect(Number(evaluateFormula("=GAUSS_ADD(1.25)", ctx).value)).toBeCloseTo(0.39435022633314465, 10);

    // Strict empty_arg / boolean / lambda guards
    expect(evaluateFormula("=ROUNDUP_ADD(,2)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=ROUNDDOWN_ADD(14.2,)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=SUMSQ_ADD(3,)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=COMBIN_ADD(TRUE,2)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=PERMUT_ADD(9,)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=ISOWEEKNUM_ADD(TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=NUMBERVALUE_ADD(LAMBDA(x,x))", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=PDURATION_ADD(,5000,8500)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=RRI_ADD(6,TRUE,7200)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=GAUSS_ADD(TRUE)", ctx).errorCode).toBe("#VALUE!");

    // HISTORIC 1,300/1,300 STRICTLY UNIQUE Oracle rows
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(1300);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot space` end-to-end + Web Studio v11.7.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v117-cli-"));
    try {
      const inPath = join(dir, "planet_geo.xlsx");
      const outXlsx = join(dir, "planet_out.xlsx");
      const outMemo = join(dir, "planet_out.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Planet_Geo",
            rows: [
              ["Planet Labs — Earth Observation & Geospatial Analytics ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Geospatial & Earth Observation Revenue", 240],
              ["Satellite Service Revenue", 40],
              ["Total Revenue", 280],
              ["Gross Profit", 168],
              ["Gross Margin %", "60.0%"],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "space",
          inPath,
          "--client",
          "Planet Labs",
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
      expect(readFileSync(outMemo, "utf-8")).toContain("Planet Labs");
      const outWb = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "planet_out.xlsx");
      expect(outWb.sheets.some((s) => s.name === "_Crossfoot_Space_Audit")).toBe(true);

      const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf-8");
      expect(html).toContain('id="open-space-btn"');
      expect(html).toContain('id="space-panel"');
      expect(html).toMatch(/9[5-9] Pillars|1[0-9]{2} Pillars/);
      expect(html).toMatch(/Crossfoot v11\.[7-9]\.0|Crossfoot v1[2-9]\./);
      expect(html).not.toMatch(/\sstyle=/i);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
