import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  CROSSFOOT_VERSION,
  buildLifeSciencesCroAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runLifeSciencesCroAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportLifeSciencesCroAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v9.1.0 — Life Sciences Tools, CROs, CDMOs & Diagnostics Engine (#69), 69-Pillar Deal-Room & 1,040 CANONICAL FUNCTIONS!", () => {
  test("PASS: Clean Danaher / IQVIA / Lonza 2-period schedule ties all 15 proof types (29 PASS checks) + Carryforward + 2-tab live COUNTIF 35-col .xlsx export", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "IQVIA_Danaher_LifeSci",
        rows: [
          ["IQVIA / Danaher Life Sciences Tools & CRO Supplement ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Beginning Contracted Backlog ($M)", 24000, 26000],
          ["Net New Business Awards ($M)", 10200, 11400],
          ["Backlog Revenue Recognized ($M)", 8000, 9000],
          ["Backlog FX and Scope Adjustments ($M)", -200, 100],
          ["Ending Contracted Backlog ($M)", 26000, 28500],
          ["Net Book-to-Bill Ratio (x)", 10200 / 8000, 11400 / 9000],
          ["Backlog Conversion Rate (%)", 8000 / 24000, 9000 / 26000],
          ["Backlog Cancellation Rate (%)", 0.08, 0.07],
          ["Installed Instrument Base (Units)", 20000, 22000],
          ["Annual Consumables Pull-Through ($/instrument)", 150000, 160000],
          ["Instruments Revenue ($M)", 2000, 2200],
          ["Consumables and Reagents Revenue ($M)", 3000, 3520],
          ["CRO Services Revenue ($M)", 8000, 9000],
          ["Total Life Sciences Revenue ($M)", 13000, 14720],
          ["Recurring Revenue Mix (%)", 11000 / 13000, 12520 / 14720],
          ["Utilized Bioreactor Volume (kL)", 240, 270],
          ["Total Bioreactor Capacity (kL)", 300, 320],
          ["Bioreactor Capacity Utilization (%)", 240 / 300, 270 / 320],
          ["Cost of Revenues ($M)", 5200, 5740.8],
          ["Gross Profit ($M)", 7800, 8979.2],
          ["Gross Margin (%)", 0.60, 0.61],
          ["R&D Expenses ($M)", 1300, 1472],
          ["R&D Intensity (%)", 0.10, 0.10],
          ["SG&A Expenses ($M)", 3200, 3600],
          ["Depreciation and Amortization ($M)", 700, 800],
          ["Adjusted EBITDA ($M)", 4000, 4707.2],
          ["Adjusted EBITDA Margin (%)", 4000 / 13000, 4707.2 / 14720],
          ["Operating Cash Flow ($M)", 3600, 4200],
          ["Capital Expenditures ($M)", 800, 900],
          ["Free Cash Flow ($M)", 2800, 3300],
          ["FCF Conversion (%)", 2800 / 4000, 3300 / 4707.2],
        ],
      },
    ]);

    const rep = runLifeSciencesCroAudit({ xlsxModel: await parseXlsxBytes(xlsxBytes, "lifesci_clean.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBe(29);
    expect(rep.metrics.latestEndBacklog).toBe(28500e6);
    expect(rep.metrics.latestBookToBill).toBeCloseTo(11400 / 9000, 4);
    expect(rep.metrics.latestRecurringMixPct).toBeCloseTo(12520 / 14720, 4);
    expect(rep.metrics.latestBioreactorUtilPct).toBeCloseTo(270 / 320, 4);
    expect(rep.metrics.latestFcfConversionPct).toBeCloseTo(3300 / 4707.2, 4);

    // 2-tab live COUNTIF 35-col .xlsx export
    const outXlsx = exportLifeSciencesCroAuditXlsx(rep, { clientName: "IQVIA Holdings Inc." });
    const parsedOut = await parseXlsxBytes(outXlsx, "ls_audit.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_LS_Audit", "_Crossfoot_LS_Sched"]);
    expect(parsedOut.sheets[1]!.colCount).toBe(35);
    const passCell = Array.from(parsedOut.sheets[0]!.cells.values()).find((c) => c.formula?.includes("COUNTIF(") && c.formula.includes('"PASS"'));
    expect(passCell?.evaluatedValue).toBe(rep.passCount);
  });

  test("FAIL & 5 AMBER Watches: catches Backlog break, Book-to-Bill < 1.05x, Cancellation > 15%, Recurring Mix < 60%, Bioreactor Util < 70% & FCF Conv < 50%", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "StressCRO",
        rows: [
          ["Stressed CRO & CDMO ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning Contracted Backlog ($M)", 10000],
          ["Net New Business Awards ($M)", 3600],
          ["Backlog Revenue Recognized ($M)", 4000],
          ["Ending Contracted Backlog ($M)", 9900], // Broken! Expected 9600 -> FAIL
          ["Net Book-to-Bill Ratio (x)", 0.90], // < 1.05x AMBER
          ["Backlog Cancellation Rate (%)", 0.18], // > 15% AMBER
          ["Instruments Revenue ($M)", 3500],
          ["Consumables and Reagents Revenue ($M)", 1000],
          ["CRO Services Revenue ($M)", 4000],
          ["Total Life Sciences Revenue ($M)", 8500],
          ["Recurring Revenue Mix (%)", 5000 / 8500], // 58.8% < 60% AMBER
          ["Utilized Bioreactor Volume (kL)", 120],
          ["Total Bioreactor Capacity (kL)", 200],
          ["Bioreactor Capacity Utilization (%)", 0.60], // < 70% AMBER
          ["Adjusted EBITDA ($M)", 1500],
          ["Free Cash Flow ($M)", 600],
          ["FCF Conversion (%)", 0.40], // < 50% AMBER
        ],
      },
    ]);
    const rep = runLifeSciencesCroAudit({ xlsxModel: await parseXlsxBytes(xlsxBytes, "stress_ls.xlsx") });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.accountKey === "LS_BACKLOG_ROLLFORWARD_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LS_WATCH_WEAK_BOOK_TO_BILL" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LS_WATCH_ELEVATED_CANCELLATION" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LS_WATCH_LOW_RECURRING_MIX" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LS_WATCH_LOW_BIOREACTOR_UTIL" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LS_WATCH_WEAK_FCF_CONVERSION" && c.status === "WARNING")).toBe(true);
  });

  test("69-Pillar IC Deal-Room: exact 100% weights (31×2% + 38×1% = 100%), LIFE_SCIENCES_CRO_CDMO integrated & FUND_NAV_ASC946 rebalanced to 1%", async () => {
    const lsBytes = buildCleanXlsxBytes([
      {
        name: "Lonza_CDMO",
        rows: [
          ["Lonza Biologics CDMO ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Utilized Bioreactor Volume (kL)", 180],
          ["Total Bioreactor Capacity (kL)", 225],
          ["Bioreactor Capacity Utilization (%)", 0.80],
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(lsBytes, "lonza.xlsx") });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(69);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const lsPillar = dr.pillars.find((p) => p.id === "LIFE_SCIENCES_CRO_CDMO");
    expect(lsPillar?.status).toBe("PASS");
    expect(lsPillar?.weight).toBe(1);
    const fundPillar = dr.pillars.find((p) => p.id === "FUND_NAV_ASC946");
    expect(fundPillar?.weight).toBe(1);

    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(69);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
  });

  test("1,040 CANONICAL FUNCTIONS: +10 new v9.1.0 LEGACY.* Database D* & AVERAGEA handlers + strict empty_arg + 1,040/1,040 STRICTLY UNIQUE Oracle rows!", () => {
    const grid: Record<string, number | string | null> = {
      "1,1": "Dept", "2,1": "Region", "3,1": "Amount", "4,1": "Weight", "9,1": "Dept", "10,1": "Region", "11,1": "Dept", "12,1": "Region",
      "1,2": "Eng", "2,2": "US", "3,2": 1200, "4,2": 2, "9,2": "Eng", "10,2": null, "11,2": "Eng", "12,2": "US",
      "1,3": "Sales", "2,3": "US", "3,3": 850, "4,3": 3,
      "1,4": "Eng", "2,4": "EU", "3,4": 950, "4,4": 1,
      "1,5": "Ops", "2,5": "EU", "3,5": 400, "4,5": 4,
    };
    const ctx = {
      currentSheet: "Data",
      getCellValue: (_s: string, col: number, row: number) => ({ status: "OK" as const, value: grid[`${col},${row}`] ?? null }),
    };

    expect(evaluateFormula('=LEGACY.DCOUNTA(A1:D5,"Region",I1:J2)', ctx)).toEqual({ status: "OK", value: 2 });
    expect(evaluateFormula('=LEGACY.DMAX(A1:D5,"Weight",I1:J2)', ctx)).toEqual({ status: "OK", value: 2 });
    expect(evaluateFormula('=LEGACY.DMIN(A1:D5,"Weight",I1:J2)', ctx)).toEqual({ status: "OK", value: 1 });
    expect(evaluateFormula('=LEGACY.DGET(A1:D5,"Weight",K1:L2)', ctx)).toEqual({ status: "OK", value: 2 });
    expect(evaluateFormula('=LEGACY.DPRODUCT(A1:D5,"Weight",I1:J2)', ctx)).toEqual({ status: "OK", value: 2 });
    expect(evaluateFormula('=LEGACY.DSTDEV(A1:D5,"Weight",I1:J2)', ctx).value).toBeCloseTo(Math.SQRT1_2, 10);
    expect(evaluateFormula('=LEGACY.DSTDEVP(A1:D5,"Weight",I1:J2)', ctx).value).toBeCloseTo(0.5, 10);
    expect(evaluateFormula('=LEGACY.DVAR(A1:D5,"Weight",I1:J2)', ctx).value).toBeCloseTo(0.5, 10);
    expect(evaluateFormula('=LEGACY.DVARP(A1:D5,"Weight",I1:J2)', ctx).value).toBeCloseTo(0.25, 10);
    expect(evaluateFormula("=LEGACY.AVERAGEA(A2:A3,D2:D3)", ctx)).toEqual({ status: "OK", value: 1.25 });

    // Strict empty_arg guards across all 10 LEGACY.* handlers
    for (const f of [
      "=LEGACY.DCOUNTA(A1:D5,,I1:J2)",
      "=LEGACY.DMAX(A1:D5,,I1:J2)",
      "=LEGACY.DMIN(A1:D5,,I1:J2)",
      "=LEGACY.DGET(A1:D5,,K1:L2)",
      "=LEGACY.DPRODUCT(A1:D5,,I1:J2)",
      "=LEGACY.DSTDEV(A1:D5,,I1:J2)",
      "=LEGACY.DSTDEVP(A1:D5,,I1:J2)",
      "=LEGACY.DVAR(A1:D5,,I1:J2)",
      "=LEGACY.DVARP(A1:D5,,I1:J2)",
      "=LEGACY.AVERAGEA(D2:D3,)",
    ]) {
      expect(evaluateFormula(f, ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    }

    // Verify 1,040 / 1,040 STRICTLY UNIQUE LIVE CALC ORACLE ROWS!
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(1040);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot lifesci` end-to-end + Web Studio v9.1.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v91-"));
    try {
      const inPath = join(dir, "medp.xlsx");
      const outXlsx = join(dir, "medp_audit.xlsx");
      const outMemo = join(dir, "medp_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Medpace_CRO",
            rows: [
              ["Medpace Holdings (MEDP) — Clinical Research Organization ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Beginning Contracted Backlog ($M)", 2800],
              ["Net New Business Awards ($M)", 2520],
              ["Backlog Revenue Recognized ($M)", 2100],
              ["Ending Contracted Backlog ($M)", 3220],
              ["Net Book-to-Bill Ratio (x)", 1.20],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "lifesci",
          inPath,
          "--client",
          "Medpace Holdings",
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
      expect(readFileSync(outMemo, "utf-8")).toContain("Medpace Holdings");
      const parsedXlsx = await parseXlsxBytes(readFileSync(outXlsx), "medp_audit.xlsx");
      expect(parsedXlsx.sheets.map((s) => s.name)).toEqual(["_Crossfoot_LS_Audit", "_Crossfoot_LS_Sched"]);

      const memo = buildLifeSciencesCroAuditMemoMarkdown(parsed, { clientName: "Medpace Holdings" });
      expect(memo).toContain("Life Sciences Tools, CRO, CDMO & Diagnostics Audit Memo");

      const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf-8");
      expect(CROSSFOOT_VERSION).toMatch(/^(?:9\.[1-9]|\d{2,})\./);
      expect(html).toMatch(/Crossfoot v(?:9\.[1-9]|\d{2,})\./);
      expect(html).toContain('id="open-lifesci-btn"');
      expect(html).toContain('id="lifesci-panel"');
      expect(html).toMatch(/\((?:69|[7-9]\d) Pillars\)/);
      expect(html).not.toMatch(/\sstyle=/i);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
