import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  renderRailcarIntermodalTerminalsAuditMarkdown,
  runExecutiveDiligenceSuite,
  runRailcarIntermodalTerminalsAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportRailcarIntermodalTerminalsAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("MEGA MILESTONE Crossfoot v12.0.0 — Institutional Railcar, Intermodal Container Leasing & Marine Port Terminals (#98), 98-Pillar Deal-Room & 1,330 CANONICAL FNS!", () => {
  test("PASS: Clean GATX / Trinity 2-period railcar leasing schedule ties all proofs + 2-tab live COUNTIF 62-col .xlsx export", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "GATX_Rail_2025",
        rows: [
          ["GATX Corporation — North American Railcar Leasing ($ in millions)"],
          ["Line Item", "FY 2024", "FY 2025"],
          ["Railcar Lease Revenue", 1200, 1344],
          ["Maintenance Services Revenue", 200, 216],
          ["Other Rail Revenue", 100, 120],
          ["Total Revenue", 1500, 1680],
          ["Lease Revenue Mix %", "80.0%", "80.0%"],
          ["Beginning Railcar Fleet", 100000, 104000],
          ["Fleet Additions", 6000, 7000],
          ["Fleet Disposals", 2000, 1000],
          ["Ending Railcar Fleet", 104000, 110000],
          ["Net Fleet Growth %", "4.0%", "5.77%"],
          ["On-Hire Railcars", 100000, 105600],
          ["Fleet Utilization %", "96.15%", "96.0%"],
          ["Avg Monthly Lease Rate ($)", 1000.0, 1060.61],
          ["Expiring Lease Rate ($)", 850.0, 900.0],
          ["Renewal Lease Rate ($)", 1020.0, 1125.0],
          ["Lease Price Index (LPI) %", "20.0%", "25.0%"],
          ["Direct Rail Operating Expenses", 525, 571.2],
          ["Fleet Maintenance Expense", 300, 322.56],
          ["Fleet Maintenance Cost Ratio %", "25.0%", "24.0%"],
          ["Gross Profit", 975, 1108.8],
          ["Gross Margin %", "65.0%", "66.0%"],
          ["Operating Income", 495, 571.2],
          ["Depreciation & Amortization", 375, 403.2],
          ["EBITDA Adjustments", 30, 33.6],
          ["Adj. EBITDA", 900, 1008],
          ["Adj. EBITDA Margin %", "60.0%", "60.0%"],
          ["Fleet Additions CapEx", 1200, 1300],
          ["Maintenance CapEx", 100, 100],
          ["Total Gross CapEx", 1300, 1400],
          ["Proceeds from Asset Dispositions", 200, 250],
          ["Net CapEx", 1100, 1150],
          ["Operating Cash Flow", 1500, 1650],
          ["Free Cash Flow", 400, 500],
          ["FCF Conversion %", "44.44%", "49.60%"],
          ["Fleet Net Book Value (NBV)", 7200, 7600],
          ["Total Debt", 4800, 5000],
          ["Fleet LTV %", "66.67%", "65.79%"],
          ["Total Equity", 2400, 2500],
          ["Total Debt / Equity", 2.0, 2.0],
          ["Unrestricted Cash", 400, 500],
          ["Net Debt", 4400, 4500],
          ["Net Debt / Adj. EBITDA", 4.89, 4.46],
          ["Interest Expense", 225, 240],
          ["Interest Coverage Ratio", 4.0, 4.2],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(rawBytes, "gatx_rail_2025.xlsx");
    const rep = runRailcarIntermodalTerminalsAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(41);
    expect(rep.checks.some((c) => c.kind === "RAIL_REV_MIX_PROOF" && c.unit === "MONEY" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "RAIL_FLEET_UTIL_PROOF" && c.unit === "MONEY" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "RAIL_FLEET_ROLLFORWARD_PROOF" && c.unit === "COUNT" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "RAIL_FLEET_CARRYFORWARD_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "RAIL_LPI_RENEWAL_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "RAIL_FLEET_LTV_PROOF" && c.unit === "PCT" && c.status === "PASS")).toBe(true);
    expect(rep.metrics.subsector).toBe("RAILCAR_LEASING_MFG");
    expect(rep.metrics.latestTotalRevenue).toBe(1680e6);
    expect(rep.metrics.latestFleetUtilPct).toBeCloseTo(96.0, 1);
    expect(rep.metrics.latestRenewalRateChangePct).toBeCloseTo(25.0, 1);
    expect(rep.metrics.latestFleetLtvPct).toBeCloseTo(65.79, 2);

    const md = renderRailcarIntermodalTerminalsAuditMarkdown(rep, { clientName: "GATX Corporation" });
    expect(md).toContain("GATX Corporation");
    expect(md).toContain("Fleet LTV");

    const xlsxOut = exportRailcarIntermodalTerminalsAuditXlsx(rep, { clientName: "GATX Corporation" });
    const parsedOut = await parseXlsxBytes(xlsxOut, "rail_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Rail_Audit", "_Crossfoot_Rail_Sched"]);
    const auditSheet = parsedOut.sheets[0]!;
    const formulas = [...auditSheet.cells.values()].map((c) => c.formula ?? "");
    expect(formulas.some((f) => f.includes("COUNTA("))).toBe(true);
    expect(formulas.some((f) => f.includes('COUNTIF(') && f.includes('"PASS"'))).toBe(true);
    const totalCell = [...auditSheet.cells.values()].find((c) => c.formula?.includes("COUNTA("));
    expect(totalCell?.evaluatedValue).toBe(rep.checks.length);
    const schedHeaders = [...parsedOut.sheets[1]!.cells.values()].filter((c) => c.row === 1).map((c) => String(c.cachedValue ?? ""));
    expect(schedHeaders.length).toBe(62);
    expect(schedHeaders).toContain("Fleet LTV %");
    expect(schedHeaders).toContain("Net Debt");
  });

  test("FAIL & 5 AMBER Watches: catches TEU Revenue break, Terminal Util < 70%, Negative LPI, EBITDA Margin < 45%, Fleet LTV > 60% & Leverage > 4.5x", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "DPWorld_Stress",
        rows: [
          ["DP World — Marine Port Terminals Stress ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Terminal Revenue", 4000],
          ["Ancillary Port Revenue", 1000],
          ["Total Revenue", 5000],
          ["TEU Throughput (millions)", 25.0],
          ["Rated Terminal Capacity (TEUs) (millions)", 40.0],
          ["Terminal Utilization %", "62.5%"], // < 70% watch
          ["Revenue per TEU ($)", 180.0], // Break (25M * 180 = 4500 vs 4000!)
          ["Expiring Lease Rate ($)", 1000],
          ["Renewal Lease Rate ($)", 920],
          ["Renewal Rate Change %", "-8.0%"], // Negative LPI watch
          ["Adj. EBITDA", 2000],
          ["Adj. EBITDA Margin %", "40.0%"], // < 45% watch
          ["Fleet Net Book Value (NBV)", 15000],
          ["Total Debt", 10500],
          ["Fleet LTV %", "70.0%"], // > 60% port terminal watch
          ["Unrestricted Cash", 500],
          ["Net Debt", 10000],
          ["Net Debt / Adj. EBITDA", 5.0], // > 4.5x port terminal watch
        ],
      },
    ]);
    const wb = await parseXlsxBytes(rawBytes, "dpworld_stress.xlsx");
    const rep = runRailcarIntermodalTerminalsAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.metrics.subsector).toBe("MARINE_PORT_TERMINALS");
    expect(rep.checks.some((c) => c.kind === "RAIL_TERMINAL_TEU_PROOF" && c.unit === "MONEY" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "RAIL_WATCH_UTILIZATION" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "RAIL_WATCH_RENEWAL_LPI" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "RAIL_WATCH_EBITDA_MARGIN" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "RAIL_WATCH_FLEET_LTV" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "RAIL_WATCH_LEVERAGE" && c.status === "WARNING")).toBe(true);
  });

  test("98-PILLAR IC DEAL-ROOM: exact 100% weights (2×2% + 96×1% = 100%), RAILCAR_INTERMODAL_TERMINALS integrated & VALUATION_DCF rebalanced to 1%", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "Triton_Containers",
        rows: [
          ["Triton International — Intermodal Container Leasing ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Container Lease Revenue", 1460],
          ["On-Hire Containers (millions)", 4.0],
          ["Ending Container Fleet (millions)", 4.1],
          ["Fleet Utilization %", "97.56%"],
          ["Avg Daily Per-Diem Rate ($)", 1.0],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(rawBytes, "triton.xlsx");
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    expect(dr.pillars.length).toBe(98);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const railPillar = dr.pillars.find((p) => p.id === "RAILCAR_INTERMODAL_TERMINALS");
    expect(railPillar?.status).toBe("PASS");
    expect(railPillar?.weight).toBe(1);
    const valPillar = dr.pillars.find((p) => p.id === "VALUATION_DCF");
    expect(valPillar?.weight).toBe(1);

    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBe(98);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
  });

  test("1,330 CANONICAL FUNCTIONS: +10 new v12.0.0 ODF/Calc *_ADD handlers + ARRAYFORMULA broadcast + 1,330/1,330 STRICTLY UNIQUE Live Calc Oracle rows!", () => {
    const ctx: EvalContext = {
      currentSheet: "S1",
      getCellValue: (_sh, c, r) => {
        const g: Record<string, number | string> = { "1,1": 2027, "1,2": 2028, "2,1": "GATX", "2,2": "DPW" };
        return { status: "OK", value: g[`${c},${r}`] ?? null };
      },
    };
    expect(evaluateFormula("=EASTERSUNDAY_ADD(2027)", ctx).value).toBe(46474);
    expect(evaluateFormula("=DAYSINMONTH_ADD(DATE(2028,2,14))", ctx).value).toBe(29);
    expect(evaluateFormula("=DAYSINYEAR_ADD(DATE(2028,6,10))", ctx).value).toBe(366);
    expect(evaluateFormula("=WEEKSINYEAR_ADD(DATE(2032,5,1))", ctx).value).toBe(53);
    expect(evaluateFormula("=ISLEAPYEAR_ADD(DATE(2028,8,15))", ctx).value).toBe(true);
    expect(evaluateFormula('=ROT13_ADD("GATX")', ctx).value).toBe("TNGK");
    expect(evaluateFormula('=DBCS_ADD("GATX")', ctx).value).toBe("ＧＡＴＸ");
    expect(evaluateFormula('=ASC_ADD("ＴＲＴＮ２０２６")', ctx).value).toBe("TRTN2026");
    expect(evaluateFormula('=JIS_ADD("DPW")', ctx).value).toBe("ＤＰＷ");
    expect(evaluateFormula("=SUM(MUNIT_ADD(7))", ctx).value).toBe(7);

    // ARRAYFORMULA broadcast + strict empty_arg / boolean / lambda / range guards
    expect(evaluateFormula("=SUM(ARRAYFORMULA(EASTERSUNDAY_ADD(A1:A2)))", ctx).value).toBe(46474 + 46859);
    expect(evaluateFormula('=TEXTJOIN(",",TRUE,ARRAYFORMULA(ROT13_ADD(B1:B2)))', ctx).value).toBe("TNGK,QCJ");
    expect(evaluateFormula("=EASTERSUNDAY_ADD(TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=EASTERSUNDAY_ADD(A1:A2)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=DAYSINMONTH_ADD()", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=DAYSINYEAR_ADD(TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=WEEKSINYEAR_ADD(LAMBDA(x,x))", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=ISLEAPYEAR_ADD(A1:A2)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=ROT13_ADD(TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=DBCS_ADD(B1:B2)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=ASC_ADD(TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=JIS_ADD(LAMBDA(x,x))", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=MUNIT_ADD(TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=MUNIT_ADD(A1:A2)", ctx).errorCode).toBe("#VALUE!");

    // 1,330/1,330 STRICTLY UNIQUE Oracle rows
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
    expect(seenLabels.size).toBe(1330);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot railcar` end-to-end + Web Studio v12.0.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v120-cli-"));
    try {
      const inPath = join(dir, "greenbrier_oem.xlsx");
      const outXlsx = join(dir, "greenbrier_out.xlsx");
      const outMemo = join(dir, "greenbrier_out.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Greenbrier_OEM",
            rows: [
              ["Greenbrier Companies — Railcar Manufacturing & Leasing ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Beginning Railcar Backlog", 3000],
              ["New Railcar Orders", 2400],
              ["Backlog Deliveries ($)", 2000],
              ["Ending Railcar Backlog", 3400],
              ["Book-to-Bill Ratio", 1.2],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "railcar",
          inPath,
          "--client",
          "Greenbrier Companies",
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
      expect(readFileSync(outMemo, "utf-8")).toContain("Greenbrier Companies");
      const outWb = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "greenbrier_out.xlsx");
      expect(outWb.sheets.some((s) => s.name === "_Crossfoot_Rail_Audit")).toBe(true);

      const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf-8");
      expect(html).toContain('id="open-rail-btn"');
      expect(html).toContain('id="rail-panel"');
      expect(html).toContain("98 Pillars");
      expect(html).toContain("Crossfoot v12.0.0");
      expect(html).not.toMatch(/\sstyle=/i);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
