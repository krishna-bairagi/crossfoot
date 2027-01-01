import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  renderNuclearPowerStorageAuditMarkdown,
  runExecutiveDiligenceSuite,
  runNuclearPowerStorageAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportNuclearPowerStorageAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("ALL-TIME HISTORIC Crossfoot v12.2.0 — Institutional Nuclear Generation, Uranium/SWU & Grid BESS (#100), 100-PILLAR IC DEAL-ROOM (100×1%=100% EXACT!!) & 1,350 CANONICAL FNS!", () => {
  test("PASS: Clean Constellation Energy 2-period nuclear fleet + BESS schedule ties all 14 proofs + 2-tab live COUNTIF 56-col .xlsx export", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "Constellation_Nuc_2025",
        rows: [
          ["Constellation Energy — Institutional Nuclear Generation Fleet ($ in millions)"],
          ["Line Item", "FY 2024", "FY 2025"],
          ["Installed Nuclear Capacity (MW)", 22000, 22500],
          ["Nuclear Fleet Capacity Factor %", "94.0%", "95.0%"],
          ["Net Nuclear Generation (TWh)", 181.65312, 187.245], // 2024 leap 8784h: 22000*8784*0.94 = 181.65312 TWh; 2025 8760h: 22500*8760*0.95 = 187.245 TWh!
          ["Realized Power Price ($/MWh)", 55.0, 60.0],
          ["Nuclear PTC & ZEC Credits", 1009.08, 1265.3],
          ["Nuclear Generation Revenue", 11000.0, 12500.0], // 181.65312M * 55 + 1009.08M = 11000M; 187.245M * 60 + 1265.3M = 12500M!
          ["Uranium Volume Sold (M lbs)", 10.0, 12.0],
          ["Realized Uranium Price ($/lb)", 75.0, 80.0],
          ["Uranium Fuel Revenue", 750.0, 960.0],
          ["Grid BESS Storage Revenue", 1250.0, 1540.0],
          ["Other Power Revenue", 1000.0, 1000.0],
          ["Total Revenue", 14000.0, 16000.0],
          ["Core Nuclear Mix %", "92.86%", "93.75%"],
          ["BESS Deployed (GWh)", 5.0, 7.0],
          ["BESS Price ($/kWh)", 250.0, 220.0],
          ["Beginning BESS Backlog", 3000.0, 3550.0],
          ["New BESS Orders", 1800.0, 2200.0],
          ["Ending BESS Backlog", 3550.0, 4210.0],
          ["Book-to-Bill Ratio", 1.44, 1.43],
          ["Nuclear Fuel Cost ($/MWh)", 6.5, 6.8],
          ["Non-Fuel O&M Cost ($/MWh)", 18.5, 19.2],
          ["Total Generation Cost ($/MWh)", 25.0, 26.0],
          ["Direct Generation Cost", 4541.33, 4868.37],
          ["Cost of Power & Fuel", 8400.0, 9280.0],
          ["Gross Profit", 5600.0, 6720.0],
          ["Gross Margin %", "40.0%", "42.0%"],
          ["Operating Income", 3300.0, 4100.0],
          ["Depreciation & Amortization", 1100.0, 1200.0],
          ["EBITDA Adjustments", 100.0, 100.0],
          ["Adj. EBITDA", 4500.0, 5400.0],
          ["Adj. EBITDA Margin %", "32.14%", "33.75%"],
          ["Nuclear Maintenance CapEx", 1200.0, 1300.0],
          ["Growth & BESS CapEx", 800.0, 1100.0],
          ["Total CapEx", 2000.0, 2400.0],
          ["CapEx Intensity %", "14.29%", "15.0%"],
          ["Operating Cash Flow", 4700.0, 5600.0],
          ["Free Cash Flow", 2700.0, 3200.0],
          ["FCF Conversion %", "60.0%", "59.26%"],
          ["Nuclear Decommissioning Trust Fair Value", 16500.0, 17500.0],
          ["Nuclear Decommissioning ARO Liability", 15000.0, 15500.0],
          ["NDT Coverage Ratio %", "110.0%", "112.90%"],
          ["Net Underfunded ARO", 0.0, 0.0],
          ["Contracted PPA Mix %", "72.0%", "78.0%"],
          ["Merchant Mix %", "28.0%", "22.0%"],
          ["Total Debt", 8500.0, 8200.0],
          ["Unrestricted Cash", 1500.0, 1800.0],
          ["Net Debt", 7000.0, 6400.0],
          ["Net Debt / Adj. EBITDA", 1.56, 1.19],
          ["Interest Expense", 360.0, 320.0],
          ["Interest Coverage Ratio", 12.5, 16.88],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(rawBytes, "constellation_nuc_2025.xlsx");
    const rep = runNuclearPowerStorageAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(45);
    expect(rep.checks.some((c) => c.kind === "NUC_FLEET_GEN_PROOF" && c.unit === "COUNT" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "NUC_FLEET_GEN_PROOF" && c.unit === "MONEY" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "NUC_FUEL_SWU_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "NUC_BESS_BACKLOG_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "NUC_BACKLOG_CARRYFORWARD_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "NUC_UNIT_COST_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "NUC_ARO_TRUST_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "NUC_CONTRACTED_MIX_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.metrics.subsector).toBe("NUCLEAR_GENERATION");
    expect(rep.metrics.latestTotalRevenue).toBe(16000e6);
    expect(rep.metrics.latestCapacityFactorPct).toBeCloseTo(95.0, 2);

    const md = renderNuclearPowerStorageAuditMarkdown(rep, { clientName: "Constellation Energy" });
    expect(md).toContain("Constellation Energy");
    expect(md).toContain("NDT/ARO");

    const xlsxOut = exportNuclearPowerStorageAuditXlsx(rep, { clientName: "Constellation Energy" });
    const parsedOut = await parseXlsxBytes(xlsxOut, "nuc_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Nuc_Audit", "_Crossfoot_Nuc_Sched"]);
    const auditSheet = parsedOut.sheets[0]!;
    const formulas = [...auditSheet.cells.values()].map((c) => c.formula ?? "");
    expect(formulas.some((f) => f.includes("COUNTA("))).toBe(true);
    expect(formulas.some((f) => f.includes('COUNTIF(') && f.includes('"PASS"'))).toBe(true);
    const totalCell = [...auditSheet.cells.values()].find((c) => c.formula?.includes("COUNTA("));
    expect(totalCell?.evaluatedValue).toBe(rep.checks.length);
    const schedHeaders = [...parsedOut.sheets[1]!.cells.values()].filter((c) => c.row === 1).map((c) => String(c.cachedValue ?? ""));
    expect(schedHeaders.length).toBe(56);
    expect(schedHeaders).toContain("Capacity Factor %");
    expect(schedHeaders).toContain("NDT / ARO Coverage %");
  });

  test("FAIL & 5 AMBER Watches: catches Contracted+Merchant != 100%, CapFactor < 88%, NDT/ARO < 95%, EBITDA < 25%, B2B < 1.0x & Leverage > 3.5x", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "Nuclear_Stress",
        rows: [
          ["Talen Energy — Nuclear Fleet Stress ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Installed Nuclear Capacity (MW)", 2500],
          ["Nuclear Fleet Capacity Factor %", "82.0%"], // < 88% watch
          ["Net Nuclear Generation (TWh)", 17.958],
          ["Total Revenue", 2000],
          ["Adj. EBITDA", 400],
          ["Adj. EBITDA Margin %", "20.0%"], // < 25% watch
          ["Beginning BESS Backlog", 1000],
          ["New BESS Orders", 1600],
          ["Ending BESS Backlog", 600],
          ["Book-to-Bill Ratio", 0.8], // < 1.0x watch
          ["Nuclear Decommissioning Trust Fair Value", 1800],
          ["Nuclear Decommissioning ARO Liability", 2000],
          ["NDT Coverage Ratio %", "90.0%"], // < 95% watch
          ["Net Underfunded ARO", 200],
          ["Contracted PPA Mix %", "60.0%"],
          ["Merchant Mix %", "35.0%"], // Sums to 95% -> FAIL!
          ["Total Debt", 2000],
          ["Unrestricted Cash", 200],
          ["Net Debt", 1800],
          ["Net Debt / Adj. EBITDA", 4.5], // > 3.5x watch
        ],
      },
    ]);
    const wb = await parseXlsxBytes(rawBytes, "nuc_stress.xlsx");
    const rep = runNuclearPowerStorageAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.kind === "NUC_CONTRACTED_MIX_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "NUC_WATCH_CAPACITY_FACTOR" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "NUC_WATCH_NDT_COVERAGE" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "NUC_WATCH_EBITDA_MARGIN" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "NUC_WATCH_BACKLOG_BTB" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "NUC_WATCH_LEVERAGE" && c.status === "WARNING")).toBe(true);
  });

  test("ALL-TIME HISTORIC 100-PILLAR IC DEAL-ROOM: exact 100% weights (100×1% = 100% EXACT!!), NUCLEAR_POWER_STORAGE integrated & EXCEL_AST rebalanced to 1%", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "Cameco_Uranium",
        rows: [
          ["Cameco Corporation — Uranium & Nuclear Fuel Cycle (C$ in millions)"],
          ["Metric", "FY 2025"],
          ["Uranium Volume Sold (M lbs)", 30.0],
          ["Realized Uranium Price (C$/lb)", 85.0],
          ["Uranium Fuel Revenue", 2550.0],
          ["SWU Volume (M SWU)", 4.0],
          ["Realized SWU Price (C$/SWU)", 150.0],
          ["SWU Enrichment Revenue", 600.0],
          ["Total Revenue", 3150.0],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(rawBytes, "cameco.xlsx");
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    expect(dr.pillars.length).toBe(100);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    expect(dr.pillars.every((p) => p.weight === 1)).toBe(true);
    const nucPillar = dr.pillars.find((p) => p.id === "NUCLEAR_POWER_STORAGE");
    expect(nucPillar?.status).toBe("PASS");
    expect(nucPillar?.weight).toBe(1);
    const astPillar = dr.pillars.find((p) => p.id === "EXCEL_AST");
    expect(astPillar?.weight).toBe(1);

    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBe(100);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    expect(emptyDr.pillars.every((p) => p.weight === 1)).toBe(true);
  });

  test("1,350 CANONICAL FUNCTIONS: +10 new v12.2.0 ODF/Calc *_ADD handlers + ARRAYFORMULA broadcast + 1,350/1,350 STRICTLY UNIQUE Live Calc Oracle rows!", () => {
    const ctx: EvalContext = {
      currentSheet: "S1",
      getCellValue: (_sh, c, r) => {
        const g: Record<string, number> = { "1,1": 16, "1,2": 25, "2,1": -4, "2,2": -9 };
        return { status: "OK", value: g[`${c},${r}`] ?? null };
      },
    };
    expect(evaluateFormula("=SQRT_ADD(3136)", ctx).value).toBe(56);
    expect(evaluateFormula("=ABS_ADD(-942.75)", ctx).value).toBe(942.75);
    expect(Number(evaluateFormula("=PI_ADD()*17", ctx).value)).toBeCloseTo(Math.PI * 17, 10);
    expect(Number(evaluateFormula("=DEGREES_ADD(2.35)", ctx).value)).toBeCloseTo((2.35 * 180) / Math.PI, 10);
    expect(Number(evaluateFormula("=RADIANS_ADD(215)", ctx).value)).toBeCloseTo((215 * Math.PI) / 180, 10);
    expect(Number(evaluateFormula("=SIN_ADD(1.12)", ctx).value)).toBeCloseTo(Math.sin(1.12), 10);
    expect(Number(evaluateFormula("=COS_ADD(1.12)", ctx).value)).toBeCloseTo(Math.cos(1.12), 10);
    expect(Number(evaluateFormula("=TAN_ADD(0.68)", ctx).value)).toBeCloseTo(Math.tan(0.68), 10);
    expect(Number(evaluateFormula("=ASIN_ADD(0.72)", ctx).value)).toBeCloseTo(Math.asin(0.72), 10);
    expect(Number(evaluateFormula("=ACOS_ADD(0.72)", ctx).value)).toBeCloseTo(Math.acos(0.72), 10);

    // ARRAYFORMULA broadcast + strict empty_arg / boolean / lambda / range guards
    expect(evaluateFormula("=SUM(ARRAYFORMULA(SQRT_ADD(A1:A2)))", ctx).value).toBe(9);
    expect(evaluateFormula("=SUM(ARRAYFORMULA(ABS_ADD(B1:B2)))", ctx).value).toBe(13);
    expect(evaluateFormula("=SQRT_ADD(TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=ABS_ADD(A1:A2)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=PI_ADD(1)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=DEGREES_ADD()", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=RADIANS_ADD(LAMBDA(x,x))", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=SIN_ADD(TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=COS_ADD(A1:A2)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=TAN_ADD(LAMBDA(x,x))", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=ASIN_ADD(1.5)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=ACOS_ADD(-1.5)", ctx).errorCode).toBe("#NUM!");

    // 1,350/1,350 STRICTLY UNIQUE Oracle rows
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(1350);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot nuclear` end-to-end + Web Studio v12.2.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v122-cli-"));
    try {
      const inPath = join(dir, "fluence_bess.xlsx");
      const outXlsx = join(dir, "fluence_out.xlsx");
      const outMemo = join(dir, "fluence_out.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Fluence_BESS_2025",
            rows: [
              ["Fluence Energy — Grid Battery Storage BESS ($ in millions)"],
              ["Metric", "FY 2025"],
              ["BESS Deployed (GWh)", 12.0],
              ["BESS Price ($/kWh)", 250.0],
              ["Grid BESS Storage Revenue", 3000.0],
              ["Beginning BESS Backlog", 3500.0],
              ["New BESS Orders", 4200.0],
              ["Ending BESS Backlog", 4700.0],
              ["Book-to-Bill Ratio", 1.4],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "nuclear",
          inPath,
          "--client",
          "Fluence Energy",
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
      expect(readFileSync(outMemo, "utf-8")).toContain("Fluence Energy");
      const outWb = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "fluence_out.xlsx");
      expect(outWb.sheets.some((s) => s.name === "_Crossfoot_Nuc_Audit")).toBe(true);

      const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf-8");
      expect(html).toContain('id="open-nuc-btn"');
      expect(html).toContain('id="nuc-panel"');
      expect(html).toContain("100 Pillars");
      expect(html).toMatch(/Crossfoot v\d+\.\d+\.\d+/);
      expect(html).not.toMatch(/\sstyle=/i);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
