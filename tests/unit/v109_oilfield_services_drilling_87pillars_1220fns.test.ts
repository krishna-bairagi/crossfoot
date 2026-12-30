import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  CROSSFOOT_VERSION,
  runExecutiveDiligenceSuite,
  runOilfieldServicesDrillingAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportOilfieldServicesDrillingAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v10.9.0 — Oilfield Services, Offshore Drilling & Energy Equipment (#87), 87-Pillar Deal-Room & 1,220 CANONICAL FUNCTIONS!", () => {
  test("PASS: Clean 2-period Transocean / TechnipFMC / SLB schedule ties all proofs + 2 multi-period Carryforwards + 2-tab live COUNTIF 58-col .xlsx export", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "SLB_Transocean_OFS",
        rows: [
          ["SLB / Offshore Drilling & Subsea Services ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Contract Drilling Revenue", 4000, 4400], // 10,000 active days * $400k = $4B; 10,000 * $440k = $4.4B
          ["Completion & Production Revenue", 3000, 3200], // 30 frac fleets * $100M = $3B; 32 * $100M = $3.2B
          ["Subsea & Surface Revenue", 2000, 2400],
          ["Digital & Integration Revenue", 1000, 1000],
          ["Total Revenue", 10000, 11000],
          ["North America Revenue", 3000, 3190],
          ["International Revenue", 7000, 7810],
          ["International Revenue Mix (%)", { value: 0.70, styleIdx: 4 }, { value: 0.71, styleIdx: 4 }],
          ["Active Rig Days", 10000, 10000],
          ["Available Rig Days", 12000, 11800],
          ["Average Daily Dayrate ($/day)", 400000, 440000],
          ["Rig Utilization (%)", { value: 10000 / 12000, styleIdx: 4 }, { value: 10000 / 11800, styleIdx: 4 }],
          ["Maximum Contracted Revenue", 4123.7113, 4536.0825],
          ["Revenue Efficiency (%)", { value: 0.97, styleIdx: 4 }, { value: 0.97, styleIdx: 4 }],
          ["Active Frac Fleets", 30, 32],
          ["Revenue per Active Frac Fleet", 100, 100],
          ["Beginning Rigs", 36, 37],
          ["Newbuild Rigs Added", 2, 1],
          ["Rigs Stacked / Retired", 1, 0],
          ["Ending Rigs", 37, 38],
          ["Cost of Services & Sales", 6800, 7260],
          ["Gross Profit", 3200, 3740],
          ["Gross Margin (%)", { value: 0.32, styleIdx: 4 }, { value: 0.34, styleIdx: 4 }],
          ["Operating Income", 2100, 2530],
          ["Operating Margin (%)", { value: 0.21, styleIdx: 4 }, { value: 0.23, styleIdx: 4 }],
          ["Depreciation & Amortization", 900, 970],
          ["Adjusted EBITDA", 3000, 3500],
          ["Adjusted EBITDA Margin (%)", { value: 0.30, styleIdx: 4 }, { value: 3500 / 11000, styleIdx: 4 }],
          ["Beginning Backlog", 14000, 15500],
          ["Inbound Orders", 11500, 12800],
          ["Backlog Revenue Recognized", 10000, 11000],
          ["Ending Backlog", 15500, 17300],
          ["Book-to-Bill Ratio", 1.15, 12800 / 11000],
          ["Backlog Coverage (Years)", 1.55, 17300 / 11000],
          ["Operating Cash Flow", 2600, 3100],
          ["Capital Expenditures", 900, 950],
          ["Free Cash Flow", 1700, 2150],
          ["FCF Conversion (%)", { value: 1700 / 3000, styleIdx: 4 }, { value: 2150 / 3500, styleIdx: 4 }],
          ["CapEx Intensity (%)", { value: 0.09, styleIdx: 4 }, { value: 950 / 11000, styleIdx: 4 }],
          ["NOPAT", 1680, 2024],
          ["Invested Capital", 11200, 11800],
          ["ROCE (%)", { value: 0.15, styleIdx: 4 }, { value: 2024 / 11800, styleIdx: 4 }],
          ["Total Debt", 6000, 5800],
          ["Cash & Cash Equivalents", 1500, 2300],
          ["Net Debt", 4500, 3500],
          ["Net Debt / Adjusted EBITDA", 1.50, 1.00],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "slb_rig.xlsx");
    const report = runOilfieldServicesDrillingAudit({ xlsxModel: wb });
    expect(report.overallStatus).toBe("PASS");
    expect(report.failCount).toBe(0);
    expect(report.warningCount).toBe(0);
    expect(report.passCount).toBe(46);
    expect(report.metrics.latestTotalRevenue).toBeCloseTo(11_000_000_000, 0);
    expect(report.metrics.latestAvgDayrate).toBeCloseTo(440_000, 0);
    expect(report.metrics.latestEndBacklog).toBeCloseTo(17_300_000_000, 0);
    expect(report.metrics.latestBookToBill).toBeCloseTo(12800 / 11000, 3);
    expect(report.metrics.latestNetDebtToEbitda).toBeCloseTo(1.0, 3);

    // 2-tab live COUNTIF 58-col .xlsx export!
    const expBytes = exportOilfieldServicesDrillingAuditXlsx(report, { clientName: "SLB / Transocean" });
    const parsedExp = await parseXlsxBytes(expBytes, "ofs_audit.xlsx");
    expect(parsedExp.sheets.map((s) => s.name)).toEqual(["_Crossfoot_OFS_Audit", "_Crossfoot_OFS_Sched"]);
    expect(parsedExp.sheets[0]!.cells.get("B11")?.evaluatedValue).toBe(46);
    expect(parsedExp.sheets[0]!.cells.get("B13")?.evaluatedValue).toBe(0);
    expect(parsedExp.sheets[1]!.cells.get("BF1")?.cachedValue).toBe("Net Debt / EBITDA"); // Col 58 = BF!
  });

  test("FAIL & 5 AMBER Watches: catches Rev Mix break, Backlog Carryforward break, Low Rig Util, Sub-1.0x B2B, Compressed EBITDA Margin, Negative FCF & High Leverage", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Offshore_Stress",
        rows: [
          ["Transocean Ltd. — Offshore Drilling Stress ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Contract Drilling Revenue", 2400, 2500],
          ["Subsea & Surface Revenue", 400, 400],
          ["Total Revenue", 2800, 3200], // Break!
          ["Active Rig Days", 6000, 6200],
          ["Available Rig Days", 10000, 10000],
          ["Rig Utilization (%)", 60.0, 62.0], // < 75% Offshore AMBER!
          ["Operating Income", 200, 220],
          ["Depreciation & Amortization", 500, 500],
          ["Adjusted EBITDA", 700, 720], // 22.5% < 30% Offshore AMBER!
          ["Adjusted EBITDA Margin (%)", 25.0, 22.5],
          ["Beginning Backlog", 8000, 9500], // Carryforward break vs 7200!
          ["Inbound Orders", 2000, 2200], // B2B = 0.69x < 1.0x AMBER!
          ["Backlog Revenue Recognized", 2800, 3200],
          ["Ending Backlog", 7200, 8500],
          ["Book-to-Bill Ratio", 2000 / 2800, 2200 / 3200],
          ["Operating Cash Flow", 500, 400],
          ["Capital Expenditures", 550, 500],
          ["Free Cash Flow", -50, -100], // Negative FCF AMBER!
          ["Total Debt", 4500, 4400],
          ["Cash & Cash Equivalents", 500, 400],
          ["Net Debt", 4000, 4000],
          ["Net Debt / Adjusted EBITDA", 4000 / 700, 4000 / 720], // > 3.5x Offshore AMBER!
        ],
      },
    ]);
    const wb = await parseXlsxBytes(bytes, "stress.xlsx");
    const rep = runOilfieldServicesDrillingAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.kind === "OFS_REV_MIX_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "OFS_BACKLOG_CARRYFORWARD_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "OFS_WATCH_RIG_UTIL" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "OFS_WATCH_BOOK_TO_BILL" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "OFS_WATCH_EBITDA_MARGIN" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "OFS_WATCH_FCF_CONVERSION" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "OFS_WATCH_LEVERAGE" && c.status === "WARNING")).toBe(true);
  });

  test("87-PILLAR IC DEAL-ROOM: exact 100% weights (13×2% + 74×1% = 100%), OILFIELD_SERVICES_DRILLING integrated & GOODWILL_ASC350 rebalanced to 1%", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Halliburton_OFS",
        rows: [
          ["Halliburton Co. — Oilfield Services ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Completion & Production Revenue", 13500],
          ["Drilling & Evaluation Revenue", 9500],
          ["Total Revenue", 23000],
          ["Operating Cash Flow", 3800],
          ["Capital Expenditures", 1400],
          ["Free Cash Flow", 2400],
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(bytes, "hal.xlsx") });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(87);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const ofsPillar = dr.pillars.find((p) => p.id === "OILFIELD_SERVICES_DRILLING");
    expect(ofsPillar?.status).toBe("PASS");
    expect(ofsPillar?.weight).toBe(1);
    const gwPillar = dr.pillars.find((p) => p.id === "GOODWILL_ASC350");
    expect(gwPillar?.weight).toBe(1);

    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(87);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
  });

  test("1,220 CANONICAL FUNCTIONS: +10 new v10.9.0 LEGACY.* handlers (FORECAST.ETS*, PERMUTA, DBCS, CEILING.XCL, FLOOR.XCL, PHONETIC, BAHTTEXT) + 1,220/1,220 STRICTLY UNIQUE Oracle rows!", () => {
    const grid: Record<string, number | string | null> = {
      A1: 1, B1: 100, C1: "SLB",
      A2: 2, B2: 110, C2: "HAL",
      A3: 3, B3: 120,
      A4: 4, B4: 130,
      A5: 5, B5: 140,
      A6: 6, B6: 150,
    };
    const ctx = {
      currentSheet: "Model",
      getCellValue: (_s: string, col: number, row: number) => {
        const key = `${String.fromCharCode(64 + col)}${row}`;
        return { status: "OK" as const, value: grid[key] ?? null };
      },
    };

    expect(Number(evaluateFormula("=LEGACY.FORECAST.ETS(7,B1:B6,A1:A6)", ctx).value)).toBeCloseTo(160, 0);
    expect(Number(evaluateFormula("=LEGACY.FORECAST.ETS.CONFINT(7,B1:B6,A1:A6)", ctx).value)).toBeGreaterThanOrEqual(0);
    expect(evaluateFormula("=LEGACY.FORECAST.ETS.SEASONALITY(B1:B6,A1:A6)", ctx).status).toBe("OK");
    expect(evaluateFormula("=LEGACY.FORECAST.ETS.STAT(B1:B6,A1:A6,1)", ctx).status).toBe("OK");
    expect(evaluateFormula("=LEGACY.PERMUTA(5,4)", ctx).value).toBe(625);
    expect(evaluateFormula('=LEGACY.DBCS("SLB2025")', ctx).value).toBe("ＳＬＢ２０２５");
    expect(evaluateFormula("=LEGACY.CEILING.XCL(-14.2,5)", ctx).value).toBe(-10);
    expect(evaluateFormula("=LEGACY.FLOOR.XCL(-14.2,5)", ctx).value).toBe(-15);
    expect(evaluateFormula("=LEGACY.PHONETIC(C1:C2)", ctx).value).toBe("SLBHAL");
    expect(evaluateFormula("=LEGACY.BAHTTEXT(250)", ctx).value).toBe("สองร้อยห้าสิบบาทถ้วน");

    // Strict guard checks
    expect(evaluateFormula("=LEGACY.PERMUTA(TRUE,2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.CEILING.XCL(10,TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.FLOOR.XCL(10,0)", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula("=LEGACY.BAHTTEXT(TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.DBCS(C1:C2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // Verify 1,220 / 1,220 STRICTLY UNIQUE LIVE CALC ORACLE ROWS!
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(1220);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot ofs` end-to-end + Web Studio v10.9.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v109-"));
    try {
      const inPath = join(dir, "bkr.xlsx");
      const outXlsx = join(dir, "bkr_audit.xlsx");
      const outMemo = join(dir, "bkr_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Baker_Hughes_OFS",
            rows: [
              ["Baker Hughes Co. — Oilfield Services & IET ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Oilfield Services & Equipment Revenue", 15500],
              ["Industrial & Energy Technology Revenue", 12500],
              ["Total Revenue", 28000],
              ["Operating Cash Flow", 3400],
              ["Capital Expenditures", 1200],
              ["Free Cash Flow", 2200],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "ofs",
          inPath,
          "--client",
          "Baker Hughes",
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
      expect(readFileSync(outMemo, "utf-8")).toContain("Oilfield Services, Offshore Drilling & Energy Equipment");
      const parsedXlsx = await parseXlsxBytes(readFileSync(outXlsx), "bkr_audit.xlsx");
      expect(parsedXlsx.sheets.map((s) => s.name)).toEqual(["_Crossfoot_OFS_Audit", "_Crossfoot_OFS_Sched"]);

      const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
      expect(CROSSFOOT_VERSION).toMatch(/^(?:10\.9|\d{2,}\.\d+)\./);
      expect(html).toMatch(/Crossfoot v(?:10\.9|\d{2,}\.\d+)\./);
      expect(html).toContain('id="open-ofs-btn"');
      expect(html).toContain('id="ofs-panel"');
      expect(html).toMatch(/\((?:87|[89]\d) Pillars\)/);
      expect(html).not.toMatch(/\sstyle=/i);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
