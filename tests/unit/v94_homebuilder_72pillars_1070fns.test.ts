import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  CROSSFOOT_VERSION,
  buildHomebuilderAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runHomebuilderAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportHomebuilderAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v9.4.0 — Homebuilders, Residential Developers & Building Products (#72), 72-Pillar Deal-Room & 1,070 CANONICAL FUNCTIONS!", () => {
  test("PASS: Clean D.R. Horton / Lennar 2-period schedule ties all 19 proofs (38 PASS checks including carryforwards!) + 2-tab live COUNTIF 41-col .xlsx export", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "DHI_Homebuilder",
        rows: [
          ["D.R. Horton, Inc. (DHI) — Homebuilding Operations Supplement ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Beginning Sales Backlog (homes)", 15000, 17000],
          ["Gross Home Orders (homes)", 96000, 100000],
          ["Order Cancellations (homes)", 14000, 15000],
          ["Order Cancellation Rate (%)", 14000 / 96000, 15000 / 100000],
          ["Net New Home Orders (homes)", 82000, 85000],
          ["Homes Delivered (homes)", 80000, 84000],
          ["Ending Sales Backlog (homes)", 17000, 18000],
          ["Beginning Backlog Value ($M)", 5700, 6630],
          ["Net New Orders Dollar Value ($M)", 32930, 35570],
          ["Ending Backlog Value ($M)", 6630, 7200],
          ["Backlog Average Selling Price ($K)", 390, 400],
          ["Closing Average Selling Price ($K)", 400, 416.6666667],
          ["Average Active Selling Communities", 1900, 1950],
          ["Monthly Absorption Pace (orders/comm/mo)", 82000 / (1900 * 12), 85000 / (1950 * 12)],
          ["Home Sales Revenue ($M)", 32000, 35000],
          ["Land Sales Revenue ($M)", 400, 500],
          ["Financial Services Revenue ($M)", 800, 900],
          ["Total Homebuilding Revenue ($M)", 33200, 36400],
          ["Cost of Home Sales ($M)", 24320, 26250],
          ["Homebuilding Gross Profit ($M)", 7680, 8750],
          ["Homebuilding Gross Margin (%)", 0.24, 0.25],
          ["Homebuilding SG&A Expense ($M)", 2560, 2800],
          ["Homebuilding SG&A (%)", 0.08, 0.08],
          ["Financial Services Pre-Tax Income ($M)", 320, 360],
          ["Consolidated Pre-Tax Income ($M)", 5440, 6310],
          ["Pre-Tax Margin (%)", 5440 / 33200, 6310 / 36400],
          ["Owned Lots (lots)", 140000, 145000],
          ["Optioned Lots (lots)", 460000, 485000],
          ["Total Controlled Lots (lots)", 600000, 630000],
          ["Optioned Lots Share (%)", 460000 / 600000, 485000 / 630000],
          ["Years of Land Supply (yrs)", 600000 / 80000, 630000 / 84000],
          ["Homebuilding Debt ($M)", 3000, 2800],
          ["Homebuilding Cash and Cash Equivalents ($M)", 3500, 4000],
          ["Homebuilding Net Debt ($M)", -500, -1200],
          ["Stockholders' Equity ($M)", 25000, 28000],
          ["Debt-to-Capitalization (%)", 3000 / 28000, 2800 / 30800],
        ],
      },
    ]);

    const rep = runHomebuilderAudit({ xlsxModel: await parseXlsxBytes(xlsxBytes, "dhi_clean.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBe(38); // 18 period proofs × 2 + 2 carryforward proofs = 38!
    expect(rep.metrics.latestClosings).toBe(84000);
    expect(rep.metrics.latestEndBacklogUnits).toBe(18000);
    expect(rep.metrics.latestGrossMarginPct).toBeCloseTo(0.25, 4);
    expect(rep.metrics.latestOptionedSharePct).toBeCloseTo(485000 / 630000, 4);
    expect(rep.metrics.latestDebtToCapPct).toBeCloseTo(2800 / 30800, 4);

    // 2-tab live COUNTIF 41-col .xlsx export
    const outXlsx = exportHomebuilderAuditXlsx(rep, { clientName: "D.R. Horton, Inc." });
    const parsedOut = await parseXlsxBytes(outXlsx, "dhi_audit.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_HB_Audit", "_Crossfoot_HB_Sched"]);
    expect(parsedOut.sheets[1]!.colCount).toBe(41);
    const passCell = Array.from(parsedOut.sheets[0]!.cells.values()).find((c) => c.formula?.includes("COUNTIF(") && c.formula.includes('"PASS"'));
    expect(passCell?.evaluatedValue).toBe(rep.passCount);
  });

  test("FAIL & 5 AMBER Watches: catches Backlog break, Cancel > 20%, Absorption < 2.5/mo, GM < 20%, Optioned < 40% & Debt-to-Cap > 40%", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "StressBuilder",
        rows: [
          ["Stressed Residential Homebuilder ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning Sales Backlog (homes)", 1000],
          ["Gross Home Orders (homes)", 5000],
          ["Order Cancellations (homes)", 1300],
          ["Order Cancellation Rate (%)", 0.26], // > 20% AMBER
          ["Net New Home Orders (homes)", 3700],
          ["Homes Delivered (homes)", 3500],
          ["Ending Sales Backlog (homes)", 1500], // FAIL: 1000 + 3700 - 3500 = 1200 != 1500
          ["Average Active Selling Communities", 200],
          ["Monthly Absorption Pace", 3700 / (200 * 12)], // 1.54 < 2.5 AMBER
          ["Home Sales Revenue ($M)", 1400],
          ["Cost of Home Sales ($M)", 1162],
          ["Homebuilding Gross Profit ($M)", 238],
          ["Homebuilding Gross Margin (%)", 0.17], // < 20% AMBER
          ["Owned Lots (lots)", 21000],
          ["Optioned Lots (lots)", 9000],
          ["Total Controlled Lots (lots)", 30000],
          ["Optioned Lots Share (%)", 0.30], // < 40% AMBER
          ["Homebuilding Debt ($M)", 1500],
          ["Stockholders' Equity ($M)", 1500],
          ["Debt-to-Capitalization (%)", 0.50], // > 40% AMBER
        ],
      },
    ]);
    const rep = runHomebuilderAudit({ xlsxModel: await parseXlsxBytes(xlsxBytes, "stress_hb.xlsx") });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.accountKey === "HB_BACKLOG_UNITS_ROLLFORWARD" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "HB_WATCH_HIGH_CANCEL_RATE" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "HB_WATCH_LOW_ABSORPTION" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "HB_WATCH_LOW_GROSS_MARGIN" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "HB_WATCH_LOW_OPTIONED_SHARE" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "HB_WATCH_HIGH_DEBT_TO_CAP" && c.status === "WARNING")).toBe(true);
  });

  test("72-PILLAR IC DEAL-ROOM: exact 100% weights (28×2% + 44×1% = 100%), HOMEBUILDER_RESIDENTIAL integrated & SECURITIES_ASC320 rebalanced to 1%", async () => {
    const hbBytes = buildCleanXlsxBytes([
      {
        name: "Lennar_HB",
        rows: [
          ["Lennar Corp (LEN) — Homebuilding Supplement ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Owned Lots (lots)", 90000],
          ["Optioned Lots (lots)", 310000],
          ["Total Controlled Lots (lots)", 400000],
          ["Optioned Lots Share (%)", 0.775],
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(hbBytes, "len.xlsx") });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(72);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const hbPillar = dr.pillars.find((p) => p.id === "HOMEBUILDER_RESIDENTIAL");
    expect(hbPillar?.status).toBe("PASS");
    expect(hbPillar?.weight).toBe(1);
    const s320Pillar = dr.pillars.find((p) => p.id === "SECURITIES_ASC320");
    expect(s320Pillar?.weight).toBe(1);

    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(72);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
  });

  test("1,070 CANONICAL FUNCTIONS: +10 new v9.4.0 LEGACY.* handlers + strict empty_arg + 1,070/1,070 STRICTLY UNIQUE Oracle rows!", () => {
    const grid: Record<string, number | string | null> = {
      "1,1": 1, "1,2": 2, "1,3": 3, "1,4": 4,
      "2,1": 100, "2,2": 120, "2,3": 140, "2,4": 160,
      "3,1": "Eng", "3,2": "Sales", "3,3": "Eng", "3,4": "Ops",
      "4,1": 1200, "4,2": 850, "4,3": 950, "4,4": 400,
    };
    const ctx = {
      currentSheet: "Model",
      getCellValue: (_s: string, col: number, row: number) => ({ status: "OK" as const, value: grid[`${col},${row}`] ?? null }),
      getCellFormula: (_s: string, col: number, row: number) => (col === 5 && row === 1 ? "=DOLLAR(425000,0)" : undefined),
    };

    expect(Number(evaluateFormula("=INDEX(LEGACY.LOGEST(B1:B4,A1:A4,TRUE,FALSE),1,1)", ctx).value)).toBeGreaterThan(1.1);
    expect(evaluateFormula("=LEGACY.DOLLAR(425000,0)", ctx)).toEqual({ status: "OK", value: "$425,000" });
    expect(evaluateFormula("=LEGACY.FORMULATEXT(E1)", ctx)).toEqual({ status: "OK", value: "=DOLLAR(425000,0)" });
    expect(evaluateFormula('=LEGACY.IFS(1>2,"Low",3>2,"High")', ctx)).toEqual({ status: "OK", value: "High" });
    expect(evaluateFormula('=LEGACY.SWITCH(2,1,"A",2,"Homebuilder","Other")', ctx)).toEqual({ status: "OK", value: "Homebuilder" });
    expect(evaluateFormula('=LEGACY.CONCAT("DHI","-","FY25")', ctx)).toEqual({ status: "OK", value: "DHI-FY25" });
    expect(evaluateFormula('=LEGACY.TEXTJOIN("|",TRUE,"LEN","","PHM","TOL")', ctx)).toEqual({ status: "OK", value: "LEN|PHM|TOL" });
    expect(evaluateFormula('=LEGACY.MAXIFS(D1:D4,C1:C4,"Eng")', ctx)).toEqual({ status: "OK", value: 1200 });
    expect(evaluateFormula('=LEGACY.MINIFS(D1:D4,C1:C4,"Eng")', ctx)).toEqual({ status: "OK", value: 950 });
    expect(evaluateFormula("=LEGACY.AGGREGATE(14,6,D1:D4,2)", ctx)).toEqual({ status: "OK", value: 950 });

    // Strict empty_arg guards across all 10 new LEGACY.* handlers
    for (const f of [
      "=LEGACY.LOGEST(B1:B4,)",
      "=LEGACY.DOLLAR(425000,)",
      "=LEGACY.FORMULATEXT()",
      '=LEGACY.IFS(TRUE,)',
      '=LEGACY.SWITCH(2,1,)',
      '=LEGACY.CONCAT("A",)',
      '=LEGACY.TEXTJOIN("|",TRUE,)',
      '=LEGACY.MAXIFS(D1:D4,C1:C4,)',
      '=LEGACY.MINIFS(D1:D4,C1:C4,)',
      "=LEGACY.AGGREGATE(14,6,D1:D4,)",
    ]) {
      expect(evaluateFormula(f, ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    }

    // Verify 1,070 / 1,070 STRICTLY UNIQUE LIVE CALC ORACLE ROWS!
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(1070);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot homebuilder` end-to-end + Web Studio v9.4.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v94-"));
    try {
      const inPath = join(dir, "phm.xlsx");
      const outXlsx = join(dir, "phm_audit.xlsx");
      const outMemo = join(dir, "phm_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "PulteGroup_HB",
            rows: [
              ["PulteGroup, Inc. (PHM) — Homebuilding Supplement ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Home Sales Revenue ($M)", 16000],
              ["Homes Delivered (homes)", 32000],
              ["Closing Average Selling Price ($K)", 500],
              ["Cost of Home Sales ($M)", 11520],
              ["Homebuilding Gross Profit ($M)", 4480],
              ["Homebuilding Gross Margin (%)", 0.28],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "homebuilder",
          inPath,
          "--client",
          "PulteGroup, Inc.",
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
      expect(readFileSync(outMemo, "utf-8")).toContain("PulteGroup, Inc.");
      const parsedXlsx = await parseXlsxBytes(readFileSync(outXlsx), "phm_audit.xlsx");
      expect(parsedXlsx.sheets.map((s) => s.name)).toEqual(["_Crossfoot_HB_Audit", "_Crossfoot_HB_Sched"]);

      const memo = buildHomebuilderAuditMemoMarkdown(parsed, { clientName: "PulteGroup, Inc." });
      expect(memo).toContain("Homebuilders, Residential Developers & Building Products Audit Memo");

      const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
      expect(CROSSFOOT_VERSION).toMatch(/^(?:9\.[4-9]|\d{2,})\./);
      expect(html).toMatch(/Crossfoot v(?:9\.[4-9]|\d{2,})\./);
      expect(html).toContain('id="open-homebuilder-btn"');
      expect(html).toContain('id="homebuilder-panel"');
      expect(html).toMatch(/\((?:72|[7-9]\d) Pillars\)/);
      expect(html).not.toMatch(/\sstyle=/i);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
