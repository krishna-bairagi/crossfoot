import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "fs";
import { tmpdir } from "os";
import { join } from "path";
import { spawnSync } from "child_process";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportSportsEntertainmentAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import {
  buildSportsEntertainmentAuditMemoMarkdown,
  CROSSFOOT_VERSION,
  runExecutiveDiligenceSuite,
  runSportsEntertainmentAudit,
} from "../../packages/core/src/index.ts";

describe("Crossfoot v8.2.0 HISTORIC — Commercial Engine #60 Live Entertainment, Sports, Theme Parks, Cruises & Casinos + 60-Pillar Deal-Room + 950 Canonical Functions", () => {
  test("Institutional Theme Parks (Disney/Six Flags), Cruises (Royal Caribbean/Carnival), Casinos (LVS/MGM/Wynn) & Sports Franchises (MSG/F1): PASS + Breaks + 5 AMBER Watches", async () => {
    // 1. Theme Parks + Cruise Lines combined multi-sheet model
    const entBytes = buildCleanXlsxBytes([
      {
        name: "Disney_Parks_Model",
        rows: [
          ["Disney Parks & Experiences ($ in millions, Attendance in millions, Capacity in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Park Attendance", 140, 150],
          ["Park Capacity", 175, 180],
          ["Park Utilization (%)", 0.8, 0.8333],
          ["Average Ticket Price ($)", 110, 120],
          ["Admissions Revenue", 15400, 18000],
          ["In-Park Per-Cap Spend ($)", 70, 80],
          ["In-Park Revenue", 9800, 12000],
          ["Total Per-Capita Spend ($)", 180, 200],
          ["Total Park Revenue", 25200, 30000],
          ["Adjusted EBITDA", 7560, 9600],
          ["Adjusted EBITDA Margin (%)", 0.3, 0.32],
        ],
      },
      {
        name: "RoyalCaribbean_Cruise",
        rows: [
          ["Royal Caribbean Cruise Line ($ in millions, ALBDs in millions, PCDs in millions)"],
          ["Metric", "FY 2025"],
          ["Available Lower Berth Days (ALBDs)", 50],
          ["Passenger Cruise Days (PCDs)", 54], // 108% occupancy (3rd/4th berth!)
          ["Cruise Occupancy (%)", 1.08],
          ["Net Cruise Revenue", 14000],
          ["Net Yield ($/ALBD)", 280],
          ["Net Cruise Costs ex-Fuel", 8000],
          ["Net Cruise Costs ex-Fuel per ALBD", 160], // 160/280 = 57.1% < 75% watch!
        ],
      },
      {
        name: "MGM_LasVegas_Casino",
        rows: [
          ["MGM Resorts Casino Operations ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Table Games Drop", 10000],
          ["Table Games Hold (%)", 0.22],
          ["Table Games Win", 2200],
          ["Slot Handle", 40000],
          ["Slot Hold (%)", 0.08],
          ["Slot Win", 3200],
          ["Other Gaming Revenue", 100],
          ["Gross Gaming Revenue (GGR)", 5500],
          ["Property EBITDAR", 1925],
          ["Property EBITDAR Margin (%)", 0.35],
        ],
      },
    ]);
    const rEnt = runSportsEntertainmentAudit({ xlsxModel: await parseXlsxBytes(entBytes, "ent.xlsx") });
    expect(rEnt.overallStatus).toBe("PASS");
    expect(rEnt.failCount).toBe(0);
    expect(rEnt.warningCount).toBe(0);
    expect(rEnt.passCount).toBe(17); // 10 Parks (5×2) + 3 Cruise + 4 Casino = 17!

    // Export 2-tab live =COUNTIF .xlsx and verify reload
    const outXlsx = exportSportsEntertainmentAuditXlsx(rEnt, { clientName: "Disney / RCL / MGM" });
    const parsedOut = await parseXlsxBytes(outXlsx, "ent_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Ent_Audit", "_Crossfoot_Ent_Sched"]);
    expect(parsedOut.sheets[0]!.cells.get("B6")?.evaluatedValue).toBe(17);

    // 2. Sports Franchise + Stressed Casino/Cruise triggering break + all 5 independent AMBER Risk Watches!
    const stressBytes = buildCleanXlsxBytes([
      {
        name: "Sports_And_Stress",
        rows: [
          ["Sports Franchise & Cruise/Casino Stress ($ in millions, ALBDs in millions, PCDs in millions)"],
          ["Metric", "FY 2025"],
          ["Media Rights Revenue", 300],
          ["Gate Revenue", 200],
          ["Sponsorship Revenue", 100],
          ["Total Franchise Revenue", 650], // BREAK: expected 600!
          ["Player Payroll", 455], // 70% > 65% WATCH_HIGH_PAYROLL!
          ["Player Payroll (% of Revenue)", 0.7],
          ["Adjusted EBITDA", 65], // 10% < 15% WATCH_WEAK_EBITDA!
          ["Adjusted EBITDA Margin (%)", 0.1],
        ],
      },
      {
        name: "Stressed_Cruise_Casino",
        rows: [
          ["Cruise & Casino Stress ($ in millions, ALBDs in millions, PCDs in millions)"],
          ["Metric", "FY 2025"],
          ["Available Lower Berth Days (ALBDs)", 10],
          ["Passenger Cruise Days (PCDs)", 8], // 80% < 85% WATCH_LOW_UTIL!
          ["Cruise Occupancy (%)", 0.8],
          ["Net Cruise Revenue", 2000],
          ["Net Yield ($/ALBD)", 200],
          ["Net Cruise Costs ex-Fuel", 1600],
          ["Net Cruise Costs ex-Fuel per ALBD", 160], // 80% > 75% WATCH_CRUISE_COST_SQUEEZE!
          ["Table Games Drop", 1000],
          ["Table Games Hold (%)", 0.09], // < 12% WATCH_HOLD_VARIANCE!
          ["Table Games Win", 90],
        ],
      },
    ]);
    const rStress = runSportsEntertainmentAudit({ xlsxModel: await parseXlsxBytes(stressBytes, "stress_ent.xlsx") });
    expect(rStress.overallStatus).toBe("FAIL");
    expect(rStress.checks.some((c) => c.accountKey === "ENT_SPORTS_REV_BRIDGE_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "ENT_WATCH_LOW_UTIL" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "ENT_WATCH_HIGH_PAYROLL" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "ENT_WATCH_HOLD_VARIANCE" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "ENT_WATCH_CRUISE_COST_SQUEEZE" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "ENT_WATCH_WEAK_EBITDA" && c.status === "WARNING")).toBe(true);
  });

  test("HISTORIC 60-Pillar IC Deal-Room Exact 100% Weights (40×2% + 20×1% = 100%) + Non-Entertainment (Airlines/SaaS/Hotels) Rejection", async () => {
    const f1Bytes = buildCleanXlsxBytes([
      {
        name: "Formula1_EUR",
        rows: [
          ["Formula 1 Sports Franchise (€ in millions)"],
          ["Metric", "FY 2025"],
          ["Media Rights Revenue", 1200],
          ["Gate Revenue", 900],
          ["Sponsorship Revenue", 600],
          ["Total Franchise Revenue", 2700],
          ["Adjusted EBITDA", 810],
          ["Adjusted EBITDA Margin (%)", 0.3],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(f1Bytes, "f1.xlsx");
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(60);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const entPillar = dr.pillars.find((p) => p.id === "SPORTS_ENTERTAINMENT_VENUE");
    expect(entPillar?.status).toBe("PASS");
    expect(entPillar?.weight).toBe(1);
    const semiPillar = dr.pillars.find((p) => p.id === "SEMICONDUCTOR_AI_INFRA");
    expect(semiPillar?.weight).toBe(1);

    // Empty Deal-Room also sums to 100% exact across all pillars
    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(60);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);

    // Pure Airline (ASM/Load Factor) & Pure Hotel (RevPAR) MUST be rejected!
    const airBytes = buildCleanXlsxBytes([
      {
        name: "Delta_Airline",
        rows: [
          ["Airline Fleet ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Available Seat Miles (ASM)", 250000],
          ["Load Factor (%)", 0.85],
          ["PRASM ($)", 0.19],
        ],
      },
    ]);
    expect(runSportsEntertainmentAudit({ xlsxModel: await parseXlsxBytes(airBytes, "air.xlsx") }).overallStatus).toBe("INCOMPLETE");
  });

  test("HISTORIC 950 Canonical Functions: 10 new v8.2.0 LEGACY.* Depreciation, Growth & Core Date/Time handlers + ARRAYFORMULA + strict empty_arg/boolean + 950/950 unique Oracle rows", () => {
    const ctx = {
      currentSheet: "S",
      getCellValue: () => ({ status: "OK" as const, value: null }),
    };
    expect(Number(evaluateFormula("=LEGACY.DB(100000,10000,8,2,12)", ctx).value)).toBeCloseTo(18750, 6);
    expect(Number(evaluateFormula("=LEGACY.VDB(80000,8000,10,2,4,2,FALSE)", ctx).value)).toBeCloseTo(18432, 6);
    expect(Number(evaluateFormula("=LEGACY.ISPMT(0.06/12,6,36,12000)", ctx).value)).toBeCloseTo(-50, 8);
    expect(Number(evaluateFormula("=LEGACY.PDURATION(0.07,2000,3500)", ctx).value)).toBeCloseTo(Math.log(3500 / 2000) / Math.log(1.07), 8);
    expect(Number(evaluateFormula("=LEGACY.RRI(10,5000,12000)", ctx).value)).toBeCloseTo(Math.pow(12000 / 5000, 1 / 10) - 1, 8);
    expect(Number(evaluateFormula("=LEGACY.DATE(2026,7,4)", ctx).value)).toBe(46207);
    expect(Number(evaluateFormula("=LEGACY.TIME(14,30,0)", ctx).value)).toBeCloseTo((14 * 3600 + 30 * 60) / 86400, 8);
    expect(Number(evaluateFormula("=LEGACY.DAYS(DATE(2026,9,30),DATE(2026,7,1))", ctx).value)).toBe(91);
    expect(Number(evaluateFormula("=LEGACY.DAYS360(DATE(2026,1,31),DATE(2026,7,31),TRUE)", ctx).value)).toBe(180);
    expect(Number(evaluateFormula('=LEGACY.DATEDIF(DATE(2024,3,15),DATE(2026,11,20),"YM")', ctx).value)).toBe(8);

    // Strict empty_arg, boolean guards & ARRAYFORMULA broadcast!
    expect(evaluateFormula("=LEGACY.DB(,10000,8,2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.DB(100000,TRUE,8,2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.VDB(80000,TRUE,10,2,4)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.ISPMT(0.06,TRUE,36,12000)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.PDURATION(0.07,TRUE,3500)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.RRI(10,TRUE,12000)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.DATE(2026,TRUE,4)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.TIME(14,TRUE,0)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.DAYS(TRUE,DATE(2026,7,1))", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.DAYS360(TRUE,DATE(2026,7,31))", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.DATEDIF(DATE(2024,3,15),DATE(2026,11,20),TRUE)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(Number(evaluateFormula("=INDEX(ARRAYFORMULA(LEGACY.DATE(2026,7,VSTACK(4,5))),2,1)", ctx).value)).toBe(46208);

    // Verify 950/950 strictly unique Live Calc Oracle rows!!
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(950);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot entertainment` end-to-end + Web Studio v8.2.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v82-"));
    try {
      const inPath = join(dir, "lvs.xlsx");
      const outXlsx = join(dir, "lvs_audit.xlsx");
      const outMemo = join(dir, "lvs_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "LVS_Macao",
            rows: [
              ["Las Vegas Sands Casino ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Table Games Drop", 20000],
              ["Table Games Hold (%)", 0.21],
              ["Table Games Win", 4200],
              ["Slot Handle", 30000],
              ["Slot Hold (%)", 0.07],
              ["Slot Win", 2100],
              ["Gross Gaming Revenue (GGR)", 6300],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "entertainment",
          inPath,
          "--client",
          "Las Vegas Sands Corp.",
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
      expect(parsed.passCount).toBe(3);
      expect(readFileSync(outMemo, "utf8")).toContain("Crossfoot Institutional Live Entertainment, Sports, Theme Parks, Cruises & Casinos Audit Memo");
      expect(readFileSync(outMemo, "utf8")).toContain("Las Vegas Sands Corp.");
      expect(buildSportsEntertainmentAuditMemoMarkdown(parsed, { clientName: "Las Vegas Sands Corp." })).toContain("Las Vegas Sands Corp.");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }

    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(CROSSFOOT_VERSION).toMatch(/^(?:8\.[2-9]|9|\d{2,})\./);
    expect(html).toContain('id="open-entertainment-btn"');
    expect(html).toContain('id="entertainment-panel"');
    expect(html).toMatch(/(?:6\d|[7-9]\d) Pillars/);
    expect(html).not.toMatch(/\sstyle=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\b|\.outerHTML\b/);
  });
});
