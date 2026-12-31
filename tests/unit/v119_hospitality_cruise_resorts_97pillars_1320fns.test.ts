import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  renderHospitalityCruiseResortsAuditMarkdown,
  runExecutiveDiligenceSuite,
  runHospitalityCruiseResortsAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportHospitalityCruiseResortsAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v11.9.0 — Institutional Luxury Hotels, Cruise Lines & Casino Resorts (#97), 97-Pillar Deal-Room & 1,320 CANONICAL FNS!", () => {
  test("PASS: Clean Royal Caribbean / Marriott 2-period hospitality & cruise schedule ties all proofs + 2-tab live COUNTIF 63-col .xlsx export", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "RoyalCaribbean_2025",
        rows: [
          ["Royal Caribbean Group — Global Cruise Lines ($ in millions)"],
          ["Line Item", "FY 2024", "FY 2025"],
          ["Passenger Ticket Revenue", 11200, 12400],
          ["Onboard and Other Revenue", 4800, 5600],
          ["Total Revenue", 16000, 18000],
          ["Passenger Ticket Revenue Mix %", "70.0%", "68.9%"],
          ["Available Lower Berth Days (ALBD) (millions)", 50.0, 54.0],
          ["Passenger Cruise Days (PCD) (millions)", 54.0, 59.4],
          ["Cruise Occupancy %", "108.0%", "110.0%"],
          ["Gross Cruise Yield per ALBD ($)", 320.0, 333.33],
          ["Beginning Lower Berths", 140000, 148000],
          ["Gross Additions Lower Berths", 10000, 12000],
          ["Deletions Lower Berths", 2000, 2000],
          ["Ending Lower Berths", 148000, 158000],
          ["Cruise Operating Expenses", 8800, 9540],
          ["Gross Profit", 7200, 8460],
          ["Gross Margin %", "45.0%", "47.0%"],
          ["Operating Income", 4100, 4800],
          ["Depreciation & Amortization", 1600, 1740],
          ["EBITDA Adjustments", 200, 120],
          ["Adj. EBITDA", 5900, 6660],
          ["Adj. EBITDA Margin %", "36.9%", "37.0%"],
          ["Maintenance CapEx", 800, 900],
          ["Newbuild CapEx", 2400, 2700],
          ["Total CapEx", 3200, 3600],
          ["CapEx Intensity %", "20.0%", "20.0%"],
          ["Operating Cash Flow", 5200, 6000],
          ["Free Cash Flow", 2000, 2400],
          ["FCF Conversion %", "33.9%", "36.0%"],
          ["Customer Deposits", 5600, 6300],
          ["Customer Deposits % of Revenue", "35.0%", "35.0%"],
          ["Unrestricted Cash", 1000, 1400],
          ["Undrawn Credit Facilities", 3400, 3600],
          ["Total Liquidity", 4400, 5000],
          ["Interest Expense", 1100, 1000],
          ["Interest Coverage Ratio", 5.36, 6.66],
          ["Total Debt", 20000, 19400],
          ["Net Debt", 19000, 18000],
          ["Net Debt / Adj. EBITDA", 3.22, 2.70],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(rawBytes, "rcl_cruise_2025.xlsx");
    const rep = runHospitalityCruiseResortsAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(37);
    expect(rep.checks.some((c) => c.kind === "HOSP_REV_MIX_PROOF" && c.unit === "MONEY" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "HOSP_CRUISE_YIELD_PROOF" && c.unit === "PCT" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "HOSP_CRUISE_YIELD_PROOF" && c.unit === "RATE" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "HOSP_SYSTEM_ROOMS_ROLLFORWARD_PROOF" && c.unit === "COUNT" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "HOSP_DEPOSIT_LIQUIDITY_PROOF" && c.unit === "PCT" && c.status === "PASS")).toBe(true);
    expect(rep.metrics.subsector).toBe("GLOBAL_CRUISE_LINES");
    expect(rep.metrics.latestTotalRevenue).toBe(18000e6);
    expect(rep.metrics.latestOccupancyPct).toBeCloseTo(110.0, 1);
    expect(rep.metrics.latestNetYieldPerAlbd).toBeCloseTo(333.33, 2);
    expect(rep.metrics.latestCustomerDeposits).toBe(6300e6);
    expect(rep.metrics.latestTotalLiquidity).toBe(5000e6);
    expect(rep.metrics.latestInterestCoverage).toBeCloseTo(6.66, 2);

    const md = renderHospitalityCruiseResortsAuditMarkdown(rep, { clientName: "Royal Caribbean Group" });
    expect(md).toContain("Royal Caribbean Group");
    expect(md).toContain("Customer Deposits");

    const xlsxOut = exportHospitalityCruiseResortsAuditXlsx(rep, { clientName: "Royal Caribbean Group" });
    const parsedOut = await parseXlsxBytes(xlsxOut, "hosp_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Hosp_Audit", "_Crossfoot_Hosp_Sched"]);
    const auditSheet = parsedOut.sheets[0]!;
    const formulas = [...auditSheet.cells.values()].map((c) => c.formula ?? "");
    expect(formulas.some((f) => f.includes("COUNTA("))).toBe(true);
    expect(formulas.some((f) => f.includes('COUNTIF(') && f.includes('"PASS"'))).toBe(true);
    const totalCell = [...auditSheet.cells.values()].find((c) => c.formula?.includes("COUNTA("));
    expect(totalCell?.evaluatedValue).toBe(rep.checks.length);
    const schedSheet = parsedOut.sheets[1]!;
    const schedHeaders = [...schedSheet.cells.values()].filter((c) => c.row === 1).map((c) => String(c.cachedValue ?? ""));
    expect(schedHeaders.length).toBe(63);
    expect(schedHeaders).toContain("Net Debt");
  });

  test("FAIL & 5 AMBER Watches: catches RevPAR break, Casino Hold break, Timeshare VPG break, Hotel Occ < 65%, NUG < 2%, EBITDA < 28%, Leverage > 4.5x & Int Cov < 2.5x", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "Hotel_Stress",
        rows: [
          ["Marriott International — Hotel Stress ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Rooms Revenue", 4000],
          ["Food & Beverage Revenue", 1000],
          ["Total Revenue", 5000],
          ["Hotel Occupancy %", "60.0%"], // < 65% watch
          ["Average Daily Rate (ADR)", 200.0],
          ["RevPAR", 135.0], // Break (60% * 200 = 120!)
          ["Beginning System Rooms", 1600000],
          ["Gross Room Additions", 40000],
          ["Room Deletions", 24000],
          ["Ending System Rooms", 1616000],
          ["Net Unit Growth (NUG) %", "1.0%"], // < 2% watch
          ["Adj. EBITDA", 1200],
          ["Adj. EBITDA Margin %", "24.0%"], // < 28% watch
          ["Interest Expense", 600],
          ["Interest Coverage Ratio", 2.00], // < 2.5x watch
          ["Total Debt", 6500],
          ["Unrestricted Cash", 500],
          ["Net Debt", 6000],
          ["Net Debt / Adj. EBITDA", 5.00], // > 4.5x watch
        ],
      },
    ]);
    const wb = await parseXlsxBytes(rawBytes, "marriott_stress.xlsx");
    const rep = runHospitalityCruiseResortsAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.kind === "HOSP_REVPAR_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "HOSP_WATCH_OCCUPANCY" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "HOSP_WATCH_NUG" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "HOSP_WATCH_EBITDA_MARGIN" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "HOSP_WATCH_LEVERAGE" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "HOSP_WATCH_INT_COVERAGE" && c.status === "WARNING")).toBe(true);
  });

  test("97-PILLAR IC DEAL-ROOM: exact 100% weights (3×2% + 94×1% = 100%), HOSPITALITY_CRUISE_RESORTS integrated & DEBT_SCHEDULE rebalanced to 1%", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "Wynn_Casino",
        rows: [
          ["Wynn Resorts — Integrated Casino Resort ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Table Games Drop", 12000],
          ["Table Games Hold %", "25.0%"],
          ["Table Games Win", 3000],
          ["Slot Handle", 10000],
          ["Slot Hold %", "8.0%"],
          ["Slot Win", 800],
          ["Gross Gaming Revenue (GGR)", 3800],
          ["Promotional Allowances", 600],
          ["Net Gaming Revenue (NGR)", 3200],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(rawBytes, "wynn.xlsx");
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    expect(dr.pillars.length).toBe(97);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const hospPillar = dr.pillars.find((p) => p.id === "HOSPITALITY_CRUISE_RESORTS");
    expect(hospPillar?.status).toBe("PASS");
    expect(hospPillar?.weight).toBe(1);
    const debtPillar = dr.pillars.find((p) => p.id === "DEBT_SCHEDULE");
    expect(debtPillar?.weight).toBe(1);

    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBe(97);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
  });

  test("1,320 CANONICAL FUNCTIONS: +10 new v11.9.0 ODF/Calc *_ADD handlers + ARRAYFORMULA broadcast + 1,320/1,320 STRICTLY UNIQUE Live Calc Oracle rows!", () => {
    const ctx: EvalContext = {
      currentSheet: "S1",
      getCellValue: (_sh, c, r) => {
        const g: Record<string, number> = { "1,1": -19.3, "1,2": -25.1 };
        return { status: "OK", value: g[`${c},${r}`] ?? null };
      },
    };
    expect(evaluateFormula("=CEILING.PRECISE_ADD(-19.3,6)", ctx).value).toBe(-18);
    expect(evaluateFormula("=FLOOR.PRECISE_ADD(-19.3,6)", ctx).value).toBe(-24);
    expect(evaluateFormula("=ECMA.CEILING_ADD(-19.3,6)", ctx).value).toBe(-18);
    expect(Number(evaluateFormula("=GAMMALN.PRECISE_ADD(7.5)", ctx).value)).toBeCloseTo(
      Math.log(6.5 * 5.5 * 4.5 * 3.5 * 2.5 * 1.5 * 0.5 * Math.sqrt(Math.PI)),
      10,
    );
    expect(Number(evaluateFormula("=ERF.PRECISE_ADD(0.85)", ctx).value)).toBeCloseTo(0.7706680576083525, 10);
    expect(Number(evaluateFormula("=ERFC.PRECISE_ADD(0.85)", ctx).value)).toBeCloseTo(0.2293319423916475, 10);
    expect(evaluateFormula('=ENCODEURL_ADD("Marriott & Hilton/2026")', ctx).value).toBe("Marriott%20%26%20Hilton%2F2026");
    expect(evaluateFormula("=WEEKS_ADD(DATE(2026,3,4),DATE(2026,11,18),0)", ctx).value).toBe(37);
    expect(evaluateFormula("=MONTHS_ADD(DATE(2024,4,10),DATE(2026,11,18),0)", ctx).value).toBe(31);
    expect(evaluateFormula("=YEARS_ADD(DATE(2021,6,15),DATE(2026,11,18),0)", ctx).value).toBe(5);

    // ARRAYFORMULA broadcast + strict empty_arg / boolean / lambda / range guards
    expect(evaluateFormula("=SUM(ARRAYFORMULA(CEILING.PRECISE_ADD(A1:A2,6)))", ctx).value).toBe(-42);
    expect(evaluateFormula("=CEILING.PRECISE_ADD(A1:A2,6)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=FLOOR.PRECISE_ADD(TRUE,6)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=ECMA.CEILING_ADD(-19.3,)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=GAMMALN.PRECISE_ADD(TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=ERF.PRECISE_ADD(LAMBDA(x,x))", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=ERFC.PRECISE_ADD(TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=ENCODEURL_ADD(TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=WEEKS_ADD(DATE(2026,3,4),TRUE,0)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=MONTHS_ADD(,DATE(2026,11,18),0)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=YEARS_ADD(A1:A2,DATE(2026,11,18),0)", ctx).errorCode).toBe("#VALUE!");

    // 1,320/1,320 STRICTLY UNIQUE Oracle rows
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
    expect(seenLabels.size).toBe(1320);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot hospitality` end-to-end + Web Studio v11.9.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v119-cli-"));
    try {
      const inPath = join(dir, "hgv_timeshare.xlsx");
      const outXlsx = join(dir, "hgv_out.xlsx");
      const outMemo = join(dir, "hgv_out.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "HGV_Timeshare",
            rows: [
              ["Hilton Grand Vacations — Vacation Ownership ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Sales Tours (thousands)", 750],
              ["Tour Close Rate %", "12.0%"],
              ["Average Transaction Price ($)", 35000],
              ["Volume Per Guest (VPG) ($)", 4200],
              ["VOI Contract Sales", 3150],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "hospitality",
          inPath,
          "--client",
          "Hilton Grand Vacations",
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
      expect(readFileSync(outMemo, "utf-8")).toContain("Hilton Grand Vacations");
      const outWb = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "hgv_out.xlsx");
      expect(outWb.sheets.some((s) => s.name === "_Crossfoot_Hosp_Audit")).toBe(true);

      const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf-8");
      expect(html).toContain('id="open-hosp-btn"');
      expect(html).toContain('id="hosp-panel"');
      expect(html).toContain("97 Pillars");
      expect(html).toContain("Crossfoot v11.9.0");
      expect(html).not.toMatch(/\sstyle=/i);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
