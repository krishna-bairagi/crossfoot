import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  buildAirlineFleetAuditMemoMarkdown,
  runAirlineFleetAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportAirlineFleetAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v6.5.0 — 43-Pillar IC Deal-Room, DOT Form 41 / IATA Aviation & Fleet Economics Engine #43 & 780 Canonical Functions (+10 New)", () => {
  test("CROSSFOOT_VERSION is 6.5.0 and 43-Pillar Deal-Room weights sum to 100% EXACT", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[6-9]|[1-9]\d+)\.\d+\.\d+$/);
    const bytes = buildCleanXlsxBytes([
      {
        name: "Delta_Form41",
        rows: [
          ["DOT Form 41 Airline Operating & Fleet Economics ($M, ASM/RPM/Gal in millions)", "FY 2024", "FY 2025"],
          ["Available Seat Miles (ASM)", 250000, 260000],
          ["Revenue Passenger Miles (RPM)", 215000, 226200],
          ["Passenger Load Factor", "86.00%", "87.00%"],
          ["Total Passenger Revenue", 48000, 51500],
          ["Total Cargo Revenue", 1000, 1100],
          ["Other Revenue", 6000, 6400],
          ["Total Operating Revenue", 55000, 59000],
          ["Passenger Yield (cents)", 22.33, 22.77],
          ["PRASM (cents)", 19.20, 19.81],
          ["RASM (cents)", 22.00, 22.69],
          ["Aircraft Fuel Expense", 11000, 11400],
          ["Fuel Gallons Consumed", 4000, 4000],
          ["Average Fuel Price per Gallon", 2.75, 2.85],
          ["Total Operating Expenses", 48000, 51000],
          ["CASM (cents)", 19.20, 19.62],
          ["CASM-ex Fuel (cents)", 14.80, 15.23],
          ["Unit Operating Spread (cents)", 2.80, 3.07],
          ["Operating Income", 7000, 8000],
          ["Depreciation and Amortization", 2500, 2600],
          ["EBITDA", 9500, 10600],
          ["Aircraft Rent", 500, 500],
          ["EBITDAR", 10000, 11100],
          ["EBITDAR Margin", "18.18%", "18.81%"],
          ["Total Debt", 20000, 19000],
          ["Aircraft Lease Liabilities", 7000, 6500],
          ["Adjusted Total Debt", 27000, 25500],
          ["Adjusted Debt / EBITDAR", "2.70x", "2.30x"],
          ["Average Operating Aircraft", 950, 980],
          ["Block Hours", 3467500, 3684310],
          ["Daily Aircraft Utilization", 10.00, 10.30],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(bytes, "delta_v65.xlsx");
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(43);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const airPillar = dr.pillars.find((p) => p.id === "AIRLINE_FLEET_ECONOMICS")!;
    expect(airPillar.status).toBe("PASS");
    expect(airPillar.score).toBe(100);
    expect(airPillar.weight).toBeGreaterThanOrEqual(1);
    expect(airPillar.headline).toContain("LF 87.0%");
    expect(dr.airlineAudit?.overallStatus).toBe("PASS");
    expect(dr.airlineAudit?.failCount).toBe(0);
    expect(dr.airlineAudit?.warningCount).toBe(0);
    expect(dr.airlineAudit?.passCount).toBe(32);
  });

  test("Detects broken Aviation proofs & all 4 independent AMBER Risk Watches (CASM>RASM & LF<75%, Fuel>35% OpEx, Adj Debt/EBITDAR>5x, Utilization<7 hrs/day)", async () => {
    const stressBytes = buildCleanXlsxBytes([
      {
        name: "StressCarrier",
        rows: [
          ["Airline Stress Carrier ($M, ASM/RPM/Gal in millions)", "FY 2025"],
          ["Available Seat Miles (ASM)", 100000],
          ["Revenue Passenger Miles (RPM)", 70000], // LF = 70% < 75% AMBER
          ["Load Factor", "75.00%"], // FAIL: expected 70%
          ["Total Operating Revenue", 15000], // RASM = 15.00c
          ["RASM (cents)", 15.00],
          ["Aircraft Fuel Expense", 6400], // 40% of 16,000 > 35% AMBER!
          ["Total Operating Expenses", 16000], // CASM = 16.00c > RASM 15.00c AMBER!
          ["CASM (cents)", 16.00],
          ["CASM-ex Fuel (cents)", 10.50], // FAIL: expected 9.60c
          ["Operating Income", -1000],
          ["Depreciation and Amortization", 1500],
          ["EBITDA", 500],
          ["Aircraft Rent", 500],
          ["EBITDAR", 1000],
          ["Adjusted Total Debt", 6000], // 6.0x > 5.0x AMBER!
          ["Adjusted Debt / EBITDAR", "5.50x"], // FAIL: expected 6.00x
          ["Average Operating Aircraft", 200],
          ["Block Hours", 438000], // 6.00 hrs/day < 7.00 AMBER!
          ["Daily Aircraft Utilization", 6.00],
        ],
      },
    ]);
    const rep = runAirlineFleetAudit({ xlsxModel: await parseXlsxBytes(stressBytes, "stress_air.xlsx") });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.failCount).toBe(3);
    expect(rep.warningCount).toBe(4);
    expect(rep.checks.some((c) => c.accountKey === "AIR_UNIT_MARGIN_WATCH" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "AIR_FUEL_SHARE_WATCH" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "AIR_EBITDAR_LEVERAGE_WATCH" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "AIR_UTILIZATION_WATCH" && c.status === "WARNING")).toBe(true);
  });

  test("CLI `crossfoot airline` runs end-to-end with IATA metric ASK/RPK/RASK/CASK, --out-xlsx, --out-memo, --fail-on-red & 36-col 2-tab export", async () => {
    const dir = mkdtempSync(join(tmpdir(), "crossfoot_v65_cli_"));
    try {
      const inXlsx = join(dir, "lufthansa.xlsx");
      const outXlsx = join(dir, "lufthansa_audit.xlsx");
      const outMemo = join(dir, "lufthansa_memo.md");
      writeFileSync(
        inXlsx,
        buildCleanXlsxBytes([
          {
            name: "IATA_IFRS16",
            rows: [
              ["IATA / IFRS 16 Airline Metrics (EUR in millions, ASK/RPK in millions)", "FY 2025"],
              ["Available Seat Kilometers (ASK)", 200000],
              ["Revenue Passenger Kilometers (RPK)", 168000],
              ["Load Factor", "84.00%"],
              ["Total Operating Revenue", 20000],
              ["RASK (cents)", 10.00],
              ["Total Operating Expenses", 18000],
              ["CASK (cents)", 9.00],
            ],
          },
        ]),
      );
      const rc = await runCli([
        "airline",
        inXlsx,
        "--client",
        "Lufthansa Group Benchmark",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(rc).toBe(0);
      const memo = readFileSync(outMemo, "utf8");
      expect(memo).toContain("Lufthansa Group Benchmark");
      expect(memo).toContain("IATA / IFRS 16 (ASK)");
      expect(memo).toContain("**PASS**");
      const auditedWb = await parseXlsxBytes(readFileSync(outXlsx), "lufthansa_audit.xlsx");
      expect(auditedWb.sheets.some((s) => s.name === "_Crossfoot_Air_Audit")).toBe(true);
      expect(auditedWb.sheets.some((s) => s.name === "_Crossfoot_Air_Sched")).toBe(true);
      expect(auditedWb.sheets.find((s) => s.name === "_Crossfoot_Air_Sched")!.colCount).toBe(36);
      const directRep = runAirlineFleetAudit({ xlsxModel: await parseXlsxBytes(readFileSync(inXlsx), "l.xlsx") });
      expect(buildAirlineFleetAuditMemoMarkdown(directRep)).toContain("RASK 10.00c");
      expect(exportAirlineFleetAuditXlsx(directRep).length).toBeGreaterThan(2000);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("v6.5.0 780-FUNCTION MILESTONE: all +10 new LEGACY.* math/array functions evaluate accurately, reject booleans/empty_arg, flatten VSTACK & broadcast inside ARRAYFORMULA", () => {
    const ctx = { currentSheet: "S1", getCellValue: () => ({ status: "OK" as const, value: null }) };
    expect(Number(evaluateFormula("=LEGACY.SUMX2MY2(VSTACK(2,3,1,4),VSTACK(0.1,0.2,0.3,0.4))", ctx).value)).toBeCloseTo(29.7, 10);
    expect(Number(evaluateFormula("=LEGACY.SUMX2PY2(VSTACK(2,3,1,4),VSTACK(0.1,0.2,0.3,0.4))", ctx).value)).toBeCloseTo(30.3, 10);
    expect(Number(evaluateFormula("=LEGACY.SUMXMY2(VSTACK(2,3,1,4),VSTACK(0.1,0.2,0.3,0.4))", ctx).value)).toBeCloseTo(24.9, 10);
    expect(evaluateFormula("=LEGACY.SUMPRODUCT(VSTACK(1200,850,950,400),VSTACK(0.1,0.2,0.3,0.4))", ctx).value).toBe(735);
    expect(evaluateFormula("=LEGACY.PRODUCT(VSTACK(2,3),5,7)", ctx).value).toBe(210);
    expect(evaluateFormula("=LEGACY.MOD(29,6)", ctx).value).toBe(5);
    expect(evaluateFormula("=LEGACY.POWER(3,5)", ctx).value).toBe(243);
    expect(evaluateFormula("=LEGACY.LOG(64,2)", ctx).value).toBe(6);
    expect(evaluateFormula("=LEGACY.LOG10(100000)", ctx).value).toBe(5);
    expect(Number(evaluateFormula("=LEGACY.LN(20)", ctx).value)).toBeCloseTo(Math.log(20), 10);

    // Boolean & empty_arg rejections
    expect(evaluateFormula("=LEGACY.SUMX2MY2(TRUE,2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.SUMX2PY2(3,)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.SUMXMY2(,4)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.SUMPRODUCT(TRUE,2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.PRODUCT(2,,3)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.PRODUCT(TRUE,3)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.MOD(TRUE,5)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.POWER(3,)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.LOG(64,)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.LOG10(TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.LN(TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // ARRAYFORMULA broadcast on unary & multi-arg
    expect(evaluateFormula("=ARRAYFORMULA(LEGACY.LOG10(VSTACK(10,100)))", ctx).matrix).toEqual([[1], [2]]);
    expect(evaluateFormula("=ARRAYFORMULA(LEGACY.POWER(VSTACK(2,3),3))", ctx).matrix).toEqual([[8], [27]]);
    expect(evaluateFormula("=ARRAYFORMULA(LEGACY.MOD(VSTACK(10,11),4))", ctx).matrix).toEqual([[2], [3]]);
  });

  test("Web Studio v6.5.0 DOM & Strict CSP Invariants (#open-airline-btn, #airline-panel, 43 Pillars, Crossfoot v6.5.0, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(html).toContain('id="open-airline-btn"');
    expect(html).toContain('id="airline-panel"');
    expect(html).toMatch(/\b(?:4[3-9]|[5-9]\d)\s+Pillars\b/);
    expect(html).toMatch(/Crossfoot v(?:[6-9]|[1-9]\d+)\.\d+\.\d+/);
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).not.toContain(".innerHTML");
    expect(mainTs).toContain("wireAirlinePanelEvents");
  });
});
