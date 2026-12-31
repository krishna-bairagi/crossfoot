import { describe, expect, test } from "bun:test";
import { readFileSync, mkdtempSync, rmSync, writeFileSync, existsSync } from "node:fs";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import { tmpdir } from "node:os";
import {
  buildAutoEvOemAuditMemoMarkdown,
  runAutoEvOemAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportAutoEvOemAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v7.1.0 — Commercial Engine #49 Automotive, EV & Mobility OEM Economics + 49-Pillar Deal-Room + 840 Canonical Functions", () => {
  test("Institutional EV OEM (Tesla/BYD): Vehicle Inv Rollforward/Carryforward, Plant Util, ASP, Auto Rev Bridge, GM Total & ex-ZEV Credits, Battery Pack $/kWh & GWh, Days Supply, Warranty, BEV Mix & Finance Penetration", async () => {
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "EV_OEM_Operations",
        rows: [
          ["Meridian Motors EV OEM — Automotive & Battery Operations ($ in millions, vehicles in thousands)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Beginning Vehicle Inventory", 80, 100],
          ["Vehicles Produced", 1820, 2120],
          ["Vehicles Delivered", 1800, 2100],
          ["Ending Vehicle Inventory", 100, 120],
          ["Installed Annual Plant Capacity", 2000, 2500],
          ["Plant Utilization Rate", { value: 0.91, styleIdx: 4 }, { value: 0.848, styleIdx: 4 }],
          ["Vehicle ASP ($ in actual)", 44000, 42000],
          ["Automotive Sales Revenue", 79200, 88200],
          ["Regulatory Credits", 2000, 2400],
          ["Automotive Leasing Revenue", 1800, 2400],
          ["Total Automotive Revenue", 83000, 93000],
          ["Automotive Cost of Revenues", 66000, 74000],
          ["Total Automotive Gross Margin", { value: (83000 - 66000) / 83000, styleIdx: 4 }, { value: (93000 - 74000) / 93000, styleIdx: 4 }],
          ["Automotive Gross Margin ex-Credits", { value: (81000 - 66000) / 81000, styleIdx: 4 }, { value: (90600 - 74000) / 90600, styleIdx: 4 }],
          ["Average Battery Pack Size (kWh)", 75, 78],
          ["Battery Pack Cost per kWh ($/kWh)", 110, 100],
          ["Battery Pack Cost per Vehicle", 8250, 7800],
          ["Total Battery Deployed (GWh)", 135, 163.8],
          ["Vehicle Days Supply", (100 / 1800) * 366, (120 / 2100) * 365],
          ["New Vehicle Warranty Provision", 2160, 2310],
          ["Warranty Cost per Vehicle", 1200, 1100],
          ["BEV Deliveries", 1800, 2100],
          ["BEV Mix", { value: 1.0, styleIdx: 4 }, { value: 1.0, styleIdx: 4 }],
          ["Financed Vehicles", 900, 1155],
          ["Captive Finance Penetration", { value: 0.5, styleIdx: 4 }, { value: 0.55, styleIdx: 4 }],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(cleanBytes, "meridian_motors.xlsx");
    const rep = runAutoEvOemAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBe(25); // 12 FY24 + 13 FY25 (incl carryforward!)
    expect(rep.metrics.latestVehiclesDelivered).toBe(2100000);
    expect(rep.metrics.latestVehicleAsp).toBe(42000);

    // 49-Pillar IC Deal-Room Suite — weights MUST sum to 100% EXACT!
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(49);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const aPillar = dr.pillars.find((p) => p.id === "AUTO_EV_OEM_ECON");
    expect(aPillar?.status).toBe("PASS");
    expect(aPillar?.score).toBe(100);

    // 2-tab live =COUNTIF .xlsx export & memo
    const outBytes = exportAutoEvOemAuditXlsx(rep, {
      clientName: "Meridian Motors EV",
      engagementPeriod: "FY 2025",
      preparedBy: "KB",
      reviewer: "IC",
    });
    const parsedOut = await parseXlsxBytes(outBytes, "auto_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Auto_Audit", "_Crossfoot_Auto_Sched"]);
    const md = buildAutoEvOemAuditMemoMarkdown(rep, {
      clientName: "Meridian Motors EV",
      engagementPeriod: "FY 2025",
    });
    expect(md).toContain("Meridian Motors EV");
    expect(md).toContain("Auto Gross Margin ex-ZEV");
    expect(md).toContain("EV Battery Cost");
  });

  test("5 Independent AMBER Auto/EV Watches (Days Supply > 60d, ZEV Credit > 25% GP, GM ex-ZEV < 12%, Plant Util < 70%, Warranty > 5% ASP) + Non-Auto Rejection", async () => {
    const stressBytes = buildCleanXlsxBytes([
      {
        name: "AutoStress",
        rows: [
          ["LegacyEV Motors ($ in millions, vehicles in thousands)"],
          ["Metric", "FY 2025"],
          ["Vehicles Produced", 600],
          ["Installed Annual Plant Capacity", 1000],
          ["Plant Utilization Rate", { value: 0.6, styleIdx: 4 }], // < 70%
          ["Vehicles Delivered", 500],
          ["Ending Vehicle Inventory", 100], // 100/500*365 = 73d > 60d!
          ["Vehicle Days Supply", 73],
          ["Vehicle ASP ($ in actual)", 40000],
          ["Automotive Sales Revenue", 20000],
          ["Regulatory Credits", 1500],
          ["Total Automotive Revenue", 21500],
          ["Automotive Cost of Revenues", 18500], // Total GP = 3000 (ZEV = 50% > 25%!), GM ex-ZEV = 1500/20000 = 7.5% (< 12%!)
          ["Automotive Gross Margin ex-Credits", { value: 0.075, styleIdx: 4 }],
          ["New Vehicle Warranty Provision", 1500], // $3,000/veh = 7.5% of $40K ASP (> 5%!)
          ["Warranty Cost per Vehicle", 3000],
        ],
      },
    ]);
    const rep = runAutoEvOemAudit({ xlsxModel: await parseXlsxBytes(stressBytes, "stress.xlsx") });
    expect(rep.overallStatus).toBe("WARNING");
    expect(rep.failCount).toBe(0);
    const wKeys = new Set(rep.checks.filter((c) => c.status === "WARNING").map((c) => c.accountKey));
    expect(wKeys.has("AUTO_DAYS_SUPPLY_WATCH")).toBe(true);
    expect(wKeys.has("AUTO_CREDIT_DEPENDENCY_WATCH")).toBe(true);
    expect(wKeys.has("AUTO_GM_EX_CREDITS_WATCH")).toBe(true);
    expect(wKeys.has("AUTO_PLANT_UTIL_WATCH")).toBe(true);
    expect(wKeys.has("AUTO_WARRANTY_SPIKE_WATCH")).toBe(true);

    // Non-auto SaaS workbook MUST return INCOMPLETE!
    const saas = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "SaaS",
          rows: [
            ["CloudSaaS Inc. ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Total Revenue", 500],
            ["COGS", 100],
            ["Gross Margin", { value: 0.8, styleIdx: 4 }],
          ],
        },
      ]),
      "saas.xlsx",
    );
    expect(runAutoEvOemAudit({ xlsxModel: saas }).overallStatus).toBe("INCOMPLETE");
  });

  test("840 Canonical Functions: +10 new LEGACY.* engineering/radix/complex handlers + ARRAYFORMULA + 840/840 strictly unique Oracle rows", () => {
    const ctx = {
      currentSheet: "S1",
      getCellValue: (_s: string, col: number, row: number) => ({
        status: "OK" as const,
        value: col === 1 && row === 1 ? true : null,
      }),
    };
    expect(evaluateFormula("=LEGACY.GESTEP(9, 5)", ctx).value).toBe(1);
    expect(evaluateFormula("=LEGACY.ERF(1)", ctx).value).toBeCloseTo(0.8427007929497149, 12);
    expect(evaluateFormula("=LEGACY.ERFC(1)", ctx).value).toBeCloseTo(0.15729920705028513, 12);
    expect(evaluateFormula('=LEGACY.BIN2DEC("101010")', ctx).value).toBe(42);
    expect(evaluateFormula('=LEGACY.HEX2DEC("2A")', ctx).value).toBe(42);
    expect(evaluateFormula('=LEGACY.OCT2DEC("52")', ctx).value).toBe(42);
    expect(evaluateFormula("=LEGACY.DEC2BIN(42, 8)", ctx).value).toBe("00101010");
    expect(evaluateFormula("=LEGACY.DEC2HEX(42, 4)", ctx).value).toBe("002A");
    expect(evaluateFormula("=LEGACY.DEC2OCT(42, 4)", ctx).value).toBe("0052");
    expect(evaluateFormula("=LEGACY.COMPLEX(5, -12)", ctx).value).toBe("5-12i");

    // Strict empty_arg, boolean & ARRAYFORMULA checks
    expect(evaluateFormula("=LEGACY.GESTEP(5,)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.ERF(TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.ERFC(A1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.COMPLEX(3,)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.DEC2HEX(42,)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=ARRAYFORMULA(LEGACY.DEC2HEX(VSTACK(10, 15), 2))", ctx).matrix).toEqual([["0A"], ["0F"]]);
    expect(evaluateFormula("=ARRAYFORMULA(LEGACY.COMPLEX(VSTACK(1, 2), 3))", ctx).matrix).toEqual([["1+3i"], ["2+3i"]]);

    // 840/840 strictly unique Oracle rows
    const oracleSrc = readFileSync(join(import.meta.dir, "..", "oracle", "libreoffice_xlsx_oracle.test.ts"), "utf8");
    const rowRe = /\["([A-Z0-9_]+)",\s*\{\s*formula:\s*(?:"([^"]+)"|'([^']+)')\s*\}\]/g;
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(840);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot auto` end-to-end & Web Studio v7.1.0 CSP/DOM invariants", () => {
    const dir = mkdtempSync(join(tmpdir(), "crossfoot-v71-cli-"));
    try {
      const inPath = join(dir, "auto.xlsx");
      const outXlsx = join(dir, "auto_out.xlsx");
      const outMemo = join(dir, "auto_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "BYD_EV",
            rows: [
              ["BYD Auto EV OEM (CNY in millions, vehicles in thousands)"],
              ["Metric", "FY 2025"],
              ["Vehicles Delivered", 4000],
              ["Vehicle ASP (CNY in actual)", 150000],
              ["Automotive Sales Revenue", 600000],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        ["run", "packages/cli/src/index.ts", "auto", inPath, "--out-xlsx", outXlsx, "--out-memo", outMemo, "--json", "--fail-on-red"],
        { cwd: process.cwd(), encoding: "utf8" },
      );
      expect(res.status).toBe(0);
      const parsed = JSON.parse(res.stdout);
      expect(parsed.overallStatus).toBe("PASS");
      expect(parsed.currency).toBe("CNY");
      expect(parsed.passCount).toBe(1);
      expect(existsSync(outXlsx)).toBe(true);
      expect(existsSync(outMemo)).toBe(true);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }

    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    expect(html).toContain('id="open-auto-btn"');
    expect(html).toContain('id="auto-panel"');
    expect(html).toMatch(/\b(?:\d{2,3})\s+Pillars/);
    expect(html).toMatch(/Crossfoot v(?:[7-9]|[1-9]\d+)\./);
    expect(html).not.toMatch(/\sstyle=/i);
    const mainSrc = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(mainSrc).not.toMatch(/\.innerHTML\b|\.outerHTML\b/);
  });
});
