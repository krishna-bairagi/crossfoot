import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  CROSSFOOT_VERSION,
  buildWasteEnvAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runWasteEnvAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportWasteEnvAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v8.4.0 — Commercial Engine #62 Waste Management, Landfills & Circular Recycling + 62-Pillar Deal-Room + 970 Canonical Functions", () => {
  test("Waste Management (WM) / Republic Services (RSG) 2-Period PASS + Live =COUNTIF .xlsx Export", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "WM_SolidWaste",
        rows: [
          ["Waste Management Solid Waste & Recycling ($ in millions, except tipping fees in actuals)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Core Price (%)", 0.055, 0.060],
          ["Internal Volume Growth (%)", 0.015, 0.010],
          ["Organic Revenue Growth (%)", 0.070, 0.070],
          ["Acquisitions Growth (%)", 0.020, 0.015],
          ["Recycling Commodity & Fuel Impact (%)", 0.005, -0.005],
          ["FX Impact (%)", -0.005, 0.000],
          ["Reported Revenue Growth (%)", 0.090, 0.080],
          ["Landfill Tons Disposed (in millions)", 80, 82],
          ["Average Tipping Fee ($/ton)", 65, 68],
          ["Landfill Revenue", 5200, 5576],
          ["Collection Routes", 15000, 15500],
          ["Revenue per Route ($ in thousands)", 800, 820],
          ["Collection Revenue", 12000, 12710],
          ["Transfer Station Revenue", 1500, 1600],
          ["Recycled Tons Processed (in millions)", 15, 16],
          ["Blended Recycling Commodity Price ($/ton)", 100, 105],
          ["Recycling Revenue", 1500, 1680],
          ["Environmental Services Revenue", 800, 934],
          ["Total Revenue", 21000, 22500],
          ["Internalized Tons (in millions)", 56, 59],
          ["Total Collected Tons (in millions)", 80, 82],
          ["Waste Internalization Rate (%)", 0.70, 59 / 82],
          ["Remaining Permitted Airspace (in millions)", 2400, 2318],
          ["Remaining Landfill Life (Years)", 30.0, 2318 / 82],
          ["Beginning Closure & Post-Closure Liability", 2500, 2675],
          ["Closure Accretion Expense", 150, 160],
          ["New Capping & Closure Additions", 125, 140],
          ["Closure Cash Expenditures", 100, 115],
          ["Ending Closure & Post-Closure Liability", 2675, 2860],
          ["Operating Costs", 12600, 13275],
          ["Gross Profit", 8400, 9225],
          ["Gross Margin (%)", 0.40, 0.41],
          ["Adjusted EBITDA", 6300, 6975],
          ["Adjusted EBITDA Margin (%)", 0.30, 0.31],
          ["Operating Cash Flow", 5200, 5700],
          ["Capital Expenditures", 2680, 2800],
          ["Free Cash Flow", 2520, 2900],
          ["FCF Conversion (%)", 0.40, 2900 / 6975],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "wm_waste.xlsx");
    const rep = runWasteEnvAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(28);
    expect(rep.checks.some((c) => c.accountKey === "WASTE_ORGANIC_GROWTH_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "WASTE_REPORTED_GROWTH_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "WASTE_LANDFILL_REV_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "WASTE_ROUTE_REV_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "WASTE_RECYCLING_REV_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "WASTE_INTERNALIZATION_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "WASTE_AIRSPACE_LIFE_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "WASTE_REV_MIX_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "WASTE_CLOSURE_ROLLFORWARD_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "WASTE_CLOSURE_CARRYFORWARD_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "WASTE_FCF_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "WASTE_FCF_CONV_PROOF" && c.status === "PASS")).toBe(true);

    const xlsxOut = exportWasteEnvAuditXlsx(rep, { clientName: "Waste Management Inc.", reviewer: "KB" });
    const parsedOut = await parseXlsxBytes(xlsxOut, "waste_audit.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Waste_Audit", "_Crossfoot_Waste_Sched"]);
    const countIfCell = [...parsedOut.sheets[0]!.cells.values()].find((c) => c.formula?.includes("=COUNTIF("));
    expect(Number(countIfCell?.evaluatedValue)).toBe(rep.passCount);
  });

  test("Breaks + All 5 Independent AMBER Watches (Weak Pricing, Volume Contraction, Low Internalization, Short Airspace, Weak EBITDA)", async () => {
    const stressBytes = buildCleanXlsxBytes([
      {
        name: "Stressed_Waste",
        rows: [
          ["Regional Solid Waste ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Core Price (%)", 0.015], // < 2.5% -> WATCH
          ["Internal Volume Growth (%)", -0.035], // < -2.0% -> WATCH
          ["Organic Revenue Growth (%)", 0.010], // BREAK: should be -2.0%
          ["Landfill Tons Disposed (in millions)", 10],
          ["Remaining Permitted Airspace (in millions)", 100],
          ["Remaining Landfill Life (Years)", 10.0], // < 15 yrs -> WATCH
          ["Internalized Tons (in millions)", 4],
          ["Total Collected Tons (in millions)", 10],
          ["Waste Internalization Rate (%)", 0.40], // < 55% -> WATCH
          ["Total Revenue", 2000],
          ["Adjusted EBITDA", 380],
          ["Adjusted EBITDA Margin (%)", 0.19], // < 24% -> WATCH
        ],
      },
    ]);
    const rStress = runWasteEnvAudit({ xlsxModel: await parseXlsxBytes(stressBytes, "stress_waste.xlsx") });
    expect(rStress.overallStatus).toBe("FAIL");
    expect(rStress.checks.some((c) => c.accountKey === "WASTE_ORGANIC_GROWTH_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "WASTE_WATCH_WEAK_PRICING" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "WASTE_WATCH_VOLUME_CONTRACTION" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "WASTE_WATCH_LOW_INTERNALIZATION" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "WASTE_WATCH_SHORT_AIRSPACE" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "WASTE_WATCH_WEAK_EBITDA" && c.status === "WARNING")).toBe(true);
  });

  test("62-Pillar IC Deal-Room Exact 100% Weights (38×2% + 24×1% = 100%) + Non-Waste Rejection", async () => {
    const rsgBytes = buildCleanXlsxBytes([
      {
        name: "Republic_Services",
        rows: [
          ["Republic Services Solid Waste ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Core Price (%)", 0.055],
          ["Internal Volume Growth (%)", 0.015],
          ["Organic Revenue Growth (%)", 0.070],
          ["Landfill Tons Disposed (in millions)", 50],
          ["Average Tipping Fee ($/ton)", 60],
          ["Landfill Revenue", 3000],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(rsgBytes, "rsg.xlsx");
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(62);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const wPillar = dr.pillars.find((p) => p.id === "WASTE_ENV_CIRCULAR");
    expect(wPillar?.status).toBe("PASS");
    expect(wPillar?.weight).toBe(1);
    const utilPillar = dr.pillars.find((p) => p.id === "UTILITY_RATE_BASE");
    expect(utilPillar?.weight).toBe(1);

    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(62);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);

    // Non-waste (CPG Organic Growth with Trade Promotions) MUST be rejected!
    const cpgBytes = buildCleanXlsxBytes([
      {
        name: "PG_CPG",
        rows: [
          ["Procter & Gamble CPG ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Trade Promotions", 5000],
          ["Organic Revenue Growth (%)", 0.05],
        ],
      },
    ]);
    expect(runWasteEnvAudit({ xlsxModel: await parseXlsxBytes(cpgBytes, "cpg.xlsx") }).overallStatus).toBe("INCOMPLETE");
  });

  test("970 Canonical Functions: 10 new v8.4.0 LEGACY.* DateValue & Core Text handlers + ARRAYFORMULA + strict empty_arg/boolean + 970/970 unique Oracle rows", () => {
    const ctx = { currentSheet: "S", getCellValue: () => ({ status: "OK" as const, value: null }) };
    expect(evaluateFormula('=LEGACY.DATEVALUE("2027-11-05")', ctx)).toEqual({ status: "OK", value: 46696 });
    expect(evaluateFormula('=LEGACY.LEFT("CrossfootWaste",9)', ctx)).toEqual({ status: "OK", value: "Crossfoot" });
    expect(evaluateFormula('=LEGACY.RIGHT("CrossfootWaste",5)', ctx)).toEqual({ status: "OK", value: "Waste" });
    expect(evaluateFormula('=LEGACY.MID("CrossfootWaste",6,4)', ctx)).toEqual({ status: "OK", value: "foot" });
    expect(evaluateFormula('=LEGACY.LEN("CrossfootWaste")', ctx)).toEqual({ status: "OK", value: 14 });
    expect(evaluateFormula('=LEGACY.FIND("Waste","CrossfootWaste")', ctx)).toEqual({ status: "OK", value: 10 });
    expect(evaluateFormula('=LEGACY.SEARCH("w?ste","CrossfootWaste")', ctx)).toEqual({ status: "OK", value: 10 });
    expect(evaluateFormula('=LEGACY.SUBSTITUTE("WM-2026-WM","WM","RSG",2)', ctx)).toEqual({ status: "OK", value: "WM-2026-RSG" });
    expect(evaluateFormula('=LEGACY.REPLACE("WASTE-2025",7,4,"2027")', ctx)).toEqual({ status: "OK", value: "WASTE-2027" });
    expect(evaluateFormula('=LEGACY.TRIM("  Tipping   Fee  ")', ctx)).toEqual({ status: "OK", value: "Tipping Fee" });

    // Strict empty_arg, boolean guards & ARRAYFORMULA broadcast!
    expect(evaluateFormula("=LEGACY.DATEVALUE()", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.DATEVALUE(TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.LEFT("ABC",TRUE)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.RIGHT("ABC",TRUE)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.MID("ABC",TRUE,1)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.FIND("A","ABC",TRUE)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.SEARCH("a","ABC",TRUE)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.SUBSTITUTE("AA","A","B",TRUE)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.REPLACE("ABC",TRUE,1,"X")', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=INDEX(ARRAYFORMULA(LEGACY.LEFT(VSTACK("Alpha","Beta"),2)),2,1)', ctx)).toEqual({ status: "OK", value: "Be" });
    expect(evaluateFormula('=INDEX(ARRAYFORMULA(LEGACY.LEN(VSTACK("WM","RSG"))),2,1)', ctx)).toEqual({ status: "OK", value: 3 });

    // Verify 970/970 strictly unique Live Calc Oracle rows!!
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(970);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot waste` end-to-end + Web Studio v8.4.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v84-"));
    try {
      const inPath = join(dir, "wcn.xlsx");
      const outXlsx = join(dir, "wcn_audit.xlsx");
      const outMemo = join(dir, "wcn_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "WasteConnections",
            rows: [
              ["Waste Connections Solid Waste ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Core Price (%)", 0.065],
              ["Internal Volume Growth (%)", 0.005],
              ["Organic Revenue Growth (%)", 0.070],
              ["Operating Cash Flow", 2400],
              ["Capital Expenditures", 1100],
              ["Free Cash Flow", 1300],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "waste",
          inPath,
          "--client",
          "Waste Connections Inc.",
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
      expect(parsed.passCount).toBe(2);
      expect(readFileSync(outMemo, "utf8")).toContain("Crossfoot Institutional Waste Management, Environmental Services & Circular Recycling Audit Memo");
      expect(readFileSync(outMemo, "utf8")).toContain("Waste Connections Inc.");
      expect(buildWasteEnvAuditMemoMarkdown(parsed, { clientName: "Waste Connections Inc." })).toContain("Waste Connections Inc.");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }

    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(CROSSFOOT_VERSION).toMatch(/^(?:8\.[2-9]|9|\d{2,})\./);
    expect(html).toContain('id="open-waste-btn"');
    expect(html).toContain('id="waste-panel"');
    expect(html).toMatch(/(?:6\d|[7-9]\d) Pillars/);
    expect(html).not.toMatch(/\sstyle=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\b|\.outerHTML\b/);
  });
});
