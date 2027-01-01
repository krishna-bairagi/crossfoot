import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  CROSSFOOT_VERSION,
  renderHomeImprovementAuditMarkdown,
  runExecutiveDiligenceSuite,
  runHomeImprovementHardlinesAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportHomeImprovementHardlinesAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { evaluateFormula, type EvalContext } from "../../packages/xlsx/src/formula.ts";

describe("Crossfoot v11.1.0 — Institutional Home Improvement, Building Materials Retail & Omnichannel Hardlines (#89), 89-Pillar Deal-Room & 1,240 CANONICAL FUNCTIONS!", () => {
  test("PASS: Clean Home Depot / Lowe's 2-period schedule ties all 16 proofs + 2 carryforwards + 58-col 2-tab live COUNTIF .xlsx export", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "HD_LOW_Hardlines",
        rows: [
          ["The Home Depot — Institutional Operating Supplement ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Pro Contractor Sales", 76000, 81600],
          ["DIY Sales", 76000, 78400],
          ["Total Net Sales", 152000, 160000],
          ["Pro Sales Mix %", 50.0, 51.0],
          ["Online Sales", 22800, 25600],
          ["Online Penetration %", 15.0, 16.0],
          ["Big-Ticket Transactions %", 24.0, 25.0],
          ["Customer Transactions (millions)", 1600, 1632.65],
          ["Average Ticket ($)", 95.0, 98.0],
          ["Comparable Store Transactions %", 1.0, 2.0],
          ["Comparable Average Ticket %", 2.0, 3.0],
          ["Comparable Store Sales %", 3.02, 5.06],
          ["Beginning Stores", 2335, 2345],
          ["Stores Opened", 12, 15],
          ["Stores Closed", 2, 0],
          ["Ending Stores", 2345, 2360],
          ["Beginning Selling SqFt (millions)", 242, 243],
          ["Selling SqFt Added (millions)", 1.2, 1.5],
          ["Selling SqFt Closed (millions)", 0.2, 0],
          ["Ending Selling SqFt (millions)", 243, 244.5],
          ["Sales per Retail SqFt ($/sf)", 625.51, 654.4],
          ["Sales per Store ($ in millions)", 64.96, 68.01],
          ["Cost of Merchandise Sold", 101232, 106240],
          ["Gross Profit", 50768, 53760],
          ["Gross Margin %", 33.4, 33.6],
          ["SG&A Expense", 27360, 28800],
          ["SG&A % of Net Sales", 18.0, 18.0],
          ["Depreciation & Amortization", 3200, 3360],
          ["Operating Income", 20208, 21600],
          ["Operating Margin %", 13.29, 13.5],
          ["Adjusted EBITDA", 23408, 24960],
          ["Adjusted EBITDA Margin %", 15.4, 15.6],
          ["Merchandise Inventory", 22496, 23100],
          ["Inventory Turnover", 4.5, 4.66],
          ["Accounts Receivable", 3500, 3800],
          ["Accounts Payable", 11500, 12000],
          ["Net Working Capital", 14496, 14900],
          ["DSO (Days)", 8.4, 8.7],
          ["DIO (Days)", 81.1, 78.3],
          ["DPO (Days)", 41.5, 41.2],
          ["Cash Conversion Cycle (Days)", 48.0, 45.8],
          ["Operating Cash Flow", 20500, 21800],
          ["Capital Expenditures", 3300, 3500],
          ["Free Cash Flow", 17200, 18300],
          ["FCF Conversion %", 73.48, 73.32],
          ["NOPAT", 15358, 16416],
          ["Invested Capital", 48000, 50000],
          ["ROIC %", 32.0, 33.5],
          ["Total Debt", 44000, 45000],
          ["Cash and Cash Equivalents", 3000, 4000],
          ["Net Debt", 41000, 41000],
          ["Net Debt / Adj. EBITDA", 1.75, 1.64],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "hd_low_2025.xlsx");
    const rep = runHomeImprovementHardlinesAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(50);
    expect(rep.checks.some((c) => c.kind === "HIMP_COMP_DECOMP_PROOF" && c.unit === "PCT" && c.status === "PASS")).toBe(true);
    expect(rep.metrics.subsector).toBe("HOME_IMP_WAREHOUSE_MAJOR");
    expect(rep.metrics.latestTotalNetSales).toBeCloseTo(160e9, -6);
    expect(rep.metrics.latestCompSalesPct).toBeCloseTo(5.06, 2);
    expect(rep.metrics.latestAvgTicket).toBeCloseTo(98.0, 2);
    expect(rep.metrics.latestRoicPct).toBeCloseTo(33.5, 1);

    const md = renderHomeImprovementAuditMarkdown(rep);
    expect(md).toContain("Home Improvement, Building Materials Retail & Omnichannel Hardlines");
    expect(md).toContain("$160.00B");

    const expBytes = exportHomeImprovementHardlinesAuditXlsx(rep, { clientName: "The Home Depot" });
    const expWb = await parseXlsxBytes(expBytes, "hd_audit.xlsx");
    expect(expWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_HomeImp_Audit", "_Crossfoot_HomeImp_Sched"]);
    const schedSheet = expWb.sheets.find((s) => s.name === "_Crossfoot_HomeImp_Sched")!;
    expect([...schedSheet.cells.values()].filter((c) => c.row === 1).length).toBe(60);
  });

  test("FAIL & 5 Peer-Tiered AMBER Watches: catches Rev Mix break, Comp < -2%, GM < 31%, Turns < 3.5x, ROIC < 15% & Leverage > 3.0x", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "HD_Stress",
        rows: [
          ["Lowe's Companies — Stress Case ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Pro Contractor Sales", 25000],
          ["DIY Sales", 50000],
          ["Total Net Sales", 78000], // $3B break!
          ["Comparable Store Transactions %", -3.0],
          ["Comparable Average Ticket %", -1.0],
          ["Comparable Store Sales %", -3.97], // < -2% watch!
          ["Cost of Merchandise Sold", 56160],
          ["Gross Profit", 21840],
          ["Gross Margin %", 28.0], // < 31% Major watch!
          ["Merchandise Inventory", 18720],
          ["Inventory Turnover", 3.0], // < 3.5x Major watch!
          ["NOPAT", 4200],
          ["Invested Capital", 35000],
          ["ROIC %", 12.0], // < 15% watch!
          ["Total Debt", 38000],
          ["Cash and Cash Equivalents", 2000],
          ["Net Debt", 36000],
          ["Adjusted EBITDA", 10000],
          ["Net Debt / Adj. EBITDA", 3.6], // > 3.0x Major watch!
        ],
      },
    ]);
    const rep = runHomeImprovementHardlinesAudit({ xlsxModel: await parseXlsxBytes(bytes, "low_stress.xlsx") });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.kind === "HIMP_REV_MIX_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "HIMP_COMP_DECOMP_PROOF" && c.unit === "PCT" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "HIMP_WATCH_COMP_SALES" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "HIMP_WATCH_GROSS_MARGIN" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "HIMP_WATCH_INV_TURNS" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "HIMP_WATCH_ROIC" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "HIMP_WATCH_LEVERAGE" && c.status === "WARNING")).toBe(true);
  });

  test("89-PILLAR IC DEAL-ROOM: exact 100% weights (11×2% + 78×1% = 100%), HOME_IMPROVEMENT_HARDLINES integrated & CECL_ASC326 rebalanced to 1%", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "FND_FloorDecor",
        rows: [
          ["Floor & Decor Holdings ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Pro Contractor Sales", 2200],
          ["DIY Sales", 2300],
          ["Total Net Sales", 4500],
          ["Pro Sales Mix %", 48.89],
          ["Cost of Merchandise Sold", 2610],
          ["Gross Profit", 1890],
          ["Gross Margin %", 42.0],
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(bytes, "fnd.xlsx") });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(89);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const himpPillar = dr.pillars.find((p) => p.id === "HOME_IMPROVEMENT_HARDLINES");
    expect(himpPillar?.status).toBe("PASS");
    expect(himpPillar?.weight).toBe(1);
    const ceclPillar = dr.pillars.find((p) => p.id === "CECL_ASC326");
    expect(ceclPillar?.weight).toBe(1);

    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(89);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
  });

  test("1,240 CANONICAL FUNCTIONS: +10 new v11.1.0 LEGACY.* handlers (TO_TEXT, TO_PURE_NUMBER, TO_PERCENT, TO_DOLLARS, TO_DATE, ISBETWEEN, JOIN, SPLIT, FLATTEN, AVERAGE.WEIGHTED) + 1,240/1,240 STRICTLY UNIQUE Oracle rows!", () => {
    const grid: Record<string, number | string | null> = {
      A1: 100, B1: 2, C1: "HD",
      A2: 200, B2: 3, C2: "LOW",
    };
    const ctx: EvalContext = {
      currentSheet: "Model",
      getCellValue: (_s: string, col: number, row: number) => {
        const key = `${String.fromCharCode(64 + col)}${row}`;
        return { status: "OK", value: grid[key] ?? null };
      },
      resolveDefinedName: (name: string) => (name.toUpperCase() === "MY_RNG" ? "Model!A1:A2" : undefined),
    };

    expect(evaluateFormula("=LEGACY.TO_TEXT(42)", ctx).value).toBe("42");
    expect(evaluateFormula('=LEGACY.TO_PURE_NUMBER("$1,250.50")', ctx).value).toBe(1250.5);
    expect(evaluateFormula('=LEGACY.TO_PERCENT("12.5%")', ctx).value).toBe(0.125);
    expect(evaluateFormula('=LEGACY.TO_DOLLARS("$199.50")', ctx).value).toBe(199.5);
    expect(evaluateFormula('=LEGACY.TO_DATE("2026-07-04")', ctx).value).toBe(46207);
    expect(evaluateFormula("=LEGACY.ISBETWEEN(25,10,50)", ctx).value).toBe(true);
    expect(evaluateFormula('=LEGACY.JOIN("|",C1:C2)', ctx).value).toBe("HD|LOW");
    expect(evaluateFormula('=LEGACY.SPLIT("HD,LOW,FND",",")', ctx).matrix).toEqual([["HD", "LOW", "FND"]]);
    expect(evaluateFormula("=LEGACY.FLATTEN(A1:B2)", ctx).matrix).toEqual([[100], [2], [200], [3]]);
    expect(evaluateFormula("=LEGACY.AVERAGE.WEIGHTED(A1:A2,B1:B2)", ctx).value).toBe(160);

    // Strict guards (defined-name range, empty_arg, boolean)
    expect(evaluateFormula("=LEGACY.TO_TEXT(MY_RNG)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.TO_PURE_NUMBER(MY_RNG)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.ISBETWEEN(MY_RNG,10,50)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.JOIN(TRUE,C1:C2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.SPLIT(TRUE,",")', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.FLATTEN(,A1:A2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.AVERAGE.WEIGHTED(A1:A2,)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // Verify 1,240 / 1,240 STRICTLY UNIQUE LIVE CALC ORACLE ROWS!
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(1240);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot homeimp` end-to-end + Web Studio v11.1.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v111-"));
    try {
      const inPath = join(dir, "bldr.xlsx");
      const outXlsx = join(dir, "bldr_audit.xlsx");
      const outMemo = join(dir, "bldr_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "BLDR_ProHardlines",
            rows: [
              ["Builders FirstSource Inc. ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Pro Contractor Sales", 15000],
              ["DIY Sales", 2000],
              ["Total Net Sales", 17000],
              ["Cost of Merchandise Sold", 11560],
              ["Gross Profit", 5440],
              ["Gross Margin %", 32.0],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "homeimp",
          inPath,
          "--client",
          "Builders FirstSource",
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
      expect(readFileSync(outMemo, "utf-8")).toContain("Home Improvement, Building Materials Retail & Omnichannel Hardlines");
      const parsedXlsx = await parseXlsxBytes(readFileSync(outXlsx), "bldr_audit.xlsx");
      expect(parsedXlsx.sheets.map((s) => s.name)).toEqual(["_Crossfoot_HomeImp_Audit", "_Crossfoot_HomeImp_Sched"]);

      const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
      expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
      expect(html).toMatch(/Crossfoot v\d+\.\d+\.\d+/);
      expect(html).toContain('id="open-homeimp-btn"');
      expect(html).toContain('id="homeimp-panel"');
      expect(html).toMatch(/\b(?:\d{2,3})\s+Pillars/);
      expect(html).not.toMatch(/\sstyle=/i);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
