import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  CROSSFOOT_VERSION,
  buildRestaurantQsrAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runRestaurantQsrAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportRestaurantQsrAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v9.6.0 — Restaurants, QSR, Franchise Systems & Foodservice Chains (#74), 74-Pillar Deal-Room & 1,090 CANONICAL FUNCTIONS!", () => {
  test("PASS: Clean McDonald's / Chipotle / Yum! 2-period schedule ties all 20 proofs (39 PASS checks including unit carryforward!) + 2-tab live COUNTIF 43-col .xlsx export", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "MCD_QSR_Franchise",
        rows: [
          ["McDonald's Corporation — Global QSR & Franchise System Supplement ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Beginning Systemwide Units (units)", 40000, 41500],
          ["New Restaurant Openings (units)", 2000, 2100],
          ["Restaurant Closures (units)", 500, 400],
          ["Ending Systemwide Units (units)", 41500, 43200],
          ["Company-Operated Units (units)", 2500, 2700],
          ["Franchised Units (units)", 39000, 40500],
          ["Franchised Unit Mix (%)", 39000 / 41500, 40500 / 43200],
          ["Company-Operated Sales ($M)", 10000, 10800],
          ["Franchisee Sales ($M)", 114500, 127440],
          ["Systemwide Sales ($M)", 124500, 138240],
          ["Average Unit Volume ($ actuals)", 3000000, 3200000],
          ["Comparable Guest Traffic (%)", 0.02, 0.03],
          ["Comparable Average Ticket (%)", 0.04, 0.03],
          ["Same-Store Sales Growth (%)", 0.06, 0.06],
          ["Franchise Royalties and Fees ($M)", 14885, 16567.2],
          ["Advertising Fund & Other Revenue ($M)", 615, 632.8],
          ["Consolidated Revenue ($M)", 25500, 28000],
          ["Effective Franchise Royalty Rate (%)", 0.13, 0.13],
          ["Food and Paper Cost ($M)", 3000, 3132],
          ["Food and Paper Cost (%)", 0.30, 0.29],
          ["Restaurant Labor and Benefits ($M)", 2900, 3024],
          ["Restaurant Labor Cost (%)", 0.29, 0.28],
          ["Occupancy and Other Operating Costs ($M)", 2100, 2268],
          ["Occupancy and Other Cost (%)", 0.21, 0.21],
          ["Restaurant-Level Operating Profit ($M)", 2000, 2376],
          ["Restaurant-Level Operating Margin (%)", 0.20, 0.22],
          ["Corporate G&A Expense ($M)", 2490, 2764.8],
          ["G&A % of Systemwide Sales (%)", 0.02, 0.02],
          ["Adjusted EBITDA ($M)", 13500, 14800],
          ["Adjusted EBITDA Margin (%)", 13500 / 25500, 14800 / 28000],
          ["Operating Cash Flow ($M)", 9800, 10800],
          ["Capital Expenditures ($M)", 2400, 2600],
          ["Free Cash Flow ($M)", 7400, 8200],
          ["FCF Conversion (%)", 7400 / 13500, 8200 / 14800],
          ["Total Debt ($M)", 38000, 37000],
          ["Cash and Cash Equivalents ($M)", 4500, 5000],
          ["Net Debt ($M)", 33500, 32000],
          ["Net Leverage (x)", 33500 / 13500, 32000 / 14800],
        ],
      },
    ]);

    const rep = runRestaurantQsrAudit({ xlsxModel: await parseXlsxBytes(xlsxBytes, "mcd_clean.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBe(39); // 19 period proofs × 2 + 1 unit carryforward = 39!
    expect(rep.metrics.latestEndUnits).toBe(43200);
    expect(rep.metrics.latestAuv).toBeCloseTo(3200000, 0);
    expect(rep.metrics.latestRestaurantMarginPct).toBeCloseTo(0.22, 4);
    expect(rep.metrics.latestNetLeverageX).toBeCloseTo(32000 / 14800, 3);

    // 2-tab live COUNTIF 46-col .xlsx export
    const outXlsx = exportRestaurantQsrAuditXlsx(rep, { clientName: "McDonald's Corp" });
    const parsedOut = await parseXlsxBytes(outXlsx, "qsr_audit.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Qsr_Audit", "_Crossfoot_Qsr_Sched"]);
    expect(parsedOut.sheets[1]!.colCount).toBe(46);
    const passCell = Array.from(parsedOut.sheets[0]!.cells.values()).find((c) => c.formula?.includes("COUNTIF(") && c.formula.includes('"PASS"'));
    expect(passCell?.evaluatedValue).toBe(rep.passCount);
  });

  test("FAIL & 5 AMBER Watches: catches Unit Rollforward break, Comp < 0%, Traffic < 0%, Rest Margin < 15%, Prime Cost > 65% & Net Lev > 3.5x", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "StressCasualDining",
        rows: [
          ["Stressed Casual Dining Restaurant Group ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning Systemwide Units (units)", 800],
          ["New Restaurant Openings (units)", 20],
          ["Restaurant Closures (units)", 35],
          ["Ending Systemwide Units (units)", 810], // FAIL: 800+20-35=785 != 810
          ["Company-Operated Units (units)", 700],
          ["Franchised Units (units)", 110],
          ["Company-Operated Sales ($M)", 2000],
          ["Same-Store Sales Growth (%)", -0.03], // < 0% AMBER
          ["Comparable Guest Traffic (%)", -0.05], // < 0% AMBER
          ["Comparable Average Ticket (%)", 0.02],
          ["Food and Paper Cost ($M)", 700], // 35%
          ["Restaurant Labor and Benefits ($M)", 680], // 34% -> Prime Cost = 69% > 68% AMBER!
          ["Occupancy and Other Operating Costs ($M)", 380], // 19%
          ["Restaurant-Level Operating Profit ($M)", 240], // 12% < 15% AMBER!
          ["Restaurant-Level Operating Margin (%)", 0.12],
          ["Adjusted EBITDA ($M)", 200],
          ["Total Debt ($M)", 900],
          ["Cash and Cash Equivalents ($M)", 100],
          ["Net Debt ($M)", 800],
          ["Net Leverage (x)", 4.0], // > 3.5x company-operated threshold AMBER!
        ],
      },
    ]);
    const rep = runRestaurantQsrAudit({ xlsxModel: await parseXlsxBytes(xlsxBytes, "stress_qsr.xlsx") });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.accountKey === "QSR_UNIT_ROLLFORWARD" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "QSR_WATCH_NEG_COMP_SALES" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "QSR_WATCH_NEG_COMP_TRAFFIC" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "QSR_WATCH_LOW_REST_MARGIN" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "QSR_WATCH_HIGH_PRIME_COST" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "QSR_WATCH_HIGH_NET_LEVERAGE" && c.status === "WARNING")).toBe(true);
  });

  test("74-PILLAR IC DEAL-ROOM: exact 100% weights (26×2% + 48×1% = 100%), RESTAURANT_QSR_FRANCHISE integrated & SECURITIZATION_ASC860 rebalanced to 1%", async () => {
    const qsrBytes = buildCleanXlsxBytes([
      {
        name: "Chipotle_FastCasual",
        rows: [
          ["Chipotle Mexican Grill — Fast-Casual Restaurant Model ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Company-Operated Units (units)", 3700],
          ["Company-Operated Sales ($M)", 11100],
          ["Average Unit Volume ($ actuals)", 3000000],
          ["Food and Paper Cost ($M)", 3219],
          ["Restaurant Labor and Benefits ($M)", 2775],
          ["Occupancy and Other Operating Costs ($M)", 2109],
          ["Restaurant-Level Operating Profit ($M)", 2997],
          ["Restaurant-Level Operating Margin (%)", 0.27],
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(qsrBytes, "cmg.xlsx") });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(74);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const qsrPillar = dr.pillars.find((p) => p.id === "RESTAURANT_QSR_FRANCHISE");
    expect(qsrPillar?.status).toBe("PASS");
    expect(qsrPillar?.weight).toBe(1);
    const secPillar = dr.pillars.find((p) => p.id === "SECURITIZATION_ASC860");
    expect(secPillar?.weight).toBe(1);

    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(74);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
  });

  test("1,090 CANONICAL FUNCTIONS: +10 new v9.6.0 LEGACY.* XMATCH/ISO/Precise/Math/Workday/ERF handlers + strict empty_arg + 1,090/1,090 STRICTLY UNIQUE Oracle rows!", () => {
    const grid: Record<string, number | string | null | { err: string }> = {
      "1,1": "Eng", "1,2": { err: "#DIV/0!" }, "1,3": "Sales", "1,4": "Ops",
    };
    const ctx = {
      currentSheet: "Model",
      getCellValue: (_s: string, col: number, row: number) => {
        const v = grid[`${col},${row}`];
        if (v && typeof v === "object" && "err" in v) return { status: "ERROR" as const, errorCode: v.err };
        return { status: "OK" as const, value: (v as number | string | null) ?? null };
      },
    };

    // XMATCH skips non-matching #DIV/0! at A2 when matching "Sales" at A3!
    expect(evaluateFormula('=LEGACY.XMATCH("Sales",A1:A4,0,1)', ctx)).toEqual({ status: "OK", value: 3 });
    expect(evaluateFormula("=LEGACY.ISO.WEEKNUM(DATE(2025,1,15))", ctx)).toEqual({ status: "OK", value: 3 });
    expect(evaluateFormula("=LEGACY.ISO.CEILING(-9.3,4)", ctx)).toEqual({ status: "OK", value: -8 });
    expect(evaluateFormula("=LEGACY.CEILING.MATH(-4.3,2,1)", ctx)).toEqual({ status: "OK", value: -6 });
    expect(evaluateFormula("=LEGACY.CEILING.PRECISE(7.2,5)", ctx)).toEqual({ status: "OK", value: 10 });
    expect(evaluateFormula("=LEGACY.FLOOR.MATH(-4.3,2,1)", ctx)).toEqual({ status: "OK", value: -4 });
    expect(evaluateFormula("=LEGACY.FLOOR.PRECISE(-7.2,5)", ctx)).toEqual({ status: "OK", value: -10 });
    expect(evaluateFormula("=LEGACY.NETWORKDAYS.INTL(DATE(2025,1,6),DATE(2025,1,12),7)", ctx)).toEqual({ status: "OK", value: 5 });
    expect(evaluateFormula("=LEGACY.WORKDAY.INTL(DATE(2025,1,6),5,7)", ctx)).toEqual({ status: "OK", value: 45670 });
    const erfRes = evaluateFormula("=LEGACY.ERF.PRECISE(0.75)", ctx);
    expect(erfRes.status).toBe("OK");
    expect(Math.abs(Number(erfRes.value) - 0.7111556336535151)).toBeLessThan(1e-9);

    // Strict empty_arg & boolean guards across all 10 new LEGACY.* handlers
    for (const f of [
      '=LEGACY.XMATCH("Sales",A1:A4,)',
      "=LEGACY.ISO.WEEKNUM()",
      "=LEGACY.ISO.CEILING(4.3,)",
      "=LEGACY.CEILING.MATH(4.3,)",
      "=LEGACY.CEILING.PRECISE(4.3,)",
      "=LEGACY.FLOOR.MATH(4.3,)",
      "=LEGACY.FLOOR.PRECISE(4.3,)",
      "=LEGACY.NETWORKDAYS.INTL(DATE(2025,1,6),DATE(2025,1,12),)",
      "=LEGACY.WORKDAY.INTL(DATE(2025,1,6),5,)",
      "=LEGACY.ERF.PRECISE()",
      "=LEGACY.CEILING.MATH(TRUE,2)",
      "=LEGACY.FLOOR.PRECISE(4.3,TRUE)",
      '=LEGACY.XMATCH("Sales",A1:A4,TRUE)',
    ]) {
      expect(evaluateFormula(f, ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    }

    // Verify 1,090 / 1,090 STRICTLY UNIQUE LIVE CALC ORACLE ROWS!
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(1090);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot restaurant` end-to-end + Web Studio v9.6.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v96-"));
    try {
      const inPath = join(dir, "qsr.xlsx");
      const outXlsx = join(dir, "qsr_audit.xlsx");
      const outMemo = join(dir, "qsr_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Wingstop_Franchise",
            rows: [
              ["Wingstop Inc. (WING) — Franchise QSR Model ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Company-Operated Units (units)", 50],
              ["Franchised Units (units)", 2450],
              ["Ending Systemwide Units (units)", 2500],
              ["Franchised Unit Mix (%)", 0.98],
              ["Company-Operated Sales ($M)", 125],
              ["Franchisee Sales ($M)", 4875],
              ["Systemwide Sales ($M)", 5000],
              ["Average Unit Volume ($ actuals)", 2000000],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "restaurant",
          inPath,
          "--client",
          "Wingstop Inc.",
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
      expect(readFileSync(outMemo, "utf-8")).toContain("Wingstop Inc.");
      const parsedXlsx = await parseXlsxBytes(readFileSync(outXlsx), "qsr_audit.xlsx");
      expect(parsedXlsx.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Qsr_Audit", "_Crossfoot_Qsr_Sched"]);

      const memo = buildRestaurantQsrAuditMemoMarkdown(parsed, { clientName: "Wingstop Inc." });
      expect(memo).toContain("Restaurants, QSR, Franchise Systems & Foodservice Chains Audit Memo");

      const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
      expect(CROSSFOOT_VERSION).toMatch(/^(?:9\.[6-9]|\d{2,})\./);
      expect(html).toMatch(/Crossfoot v(?:9\.[6-9]|\d{2,})\./);
      expect(html).toContain('id="open-restaurant-btn"');
      expect(html).toContain('id="restaurant-panel"');
      expect(html).toMatch(/\((?:74|[7-9]\d) Pillars\)/);
      expect(html).not.toMatch(/\sstyle=/i);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
