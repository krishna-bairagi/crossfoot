import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  CROSSFOOT_VERSION,
  buildLuxuryApparelAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runLuxuryApparelAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportLuxuryApparelAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v9.5.0 — Luxury Goods, Apparel, Footwear & Global Brand Houses (#73), 73-Pillar Deal-Room & 1,080 CANONICAL FUNCTIONS!", () => {
  test("PASS: Clean LVMH / Lululemon / Hermès 2-period schedule ties all 19 proofs (39 PASS checks including store carryforward!) + 2-tab live COUNTIF 40-col .xlsx export", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "LULU_LVMH_Luxury",
        rows: [
          ["Lululemon Athletica / LVMH Brand House Supplement ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Beginning Retail Stores (stores)", 700, 740],
          ["New Store Openings (stores)", 50, 45],
          ["Store Closures (stores)", 10, 5],
          ["Ending Retail Stores (stores)", 740, 780],
          ["Total Retail Square Footage (M sq ft)", 3.0, 3.2],
          ["Sales per Sq Ft ($/sqft)", 1600, 1750],
          ["Average Sales per Store ($M)", 4800 / 740, 5600 / 780],
          ["Comparable Store Sales Growth (%)", 0.08, 0.09],
          ["Retail Store Revenue ($M)", 4800, 5600],
          ["E-Commerce Revenue ($M)", 4200, 4800],
          ["Direct-to-Consumer Revenue ($M)", 9000, 10400],
          ["Wholesale Revenue ($M)", 800, 900],
          ["Licensing Revenue ($M)", 200, 200],
          ["Total Brand Revenue ($M)", 10000, 11500],
          ["DTC Penetration (%)", 0.90, 10400 / 11500],
          ["E-Commerce Penetration (%)", 0.42, 4800 / 11500],
          ["Americas Revenue ($M)", 6500, 7200],
          ["EMEA Revenue ($M)", 1500, 1800],
          ["APAC Revenue ($M)", 1500, 1900],
          ["Japan Revenue ($M)", 500, 600],
          ["Cost of Sales ($M)", 4100, 4600],
          ["Gross Profit ($M)", 5900, 6900],
          ["Gross Margin (%)", 0.59, 0.60],
          ["Marketing Expense ($M)", 600, 690],
          ["Marketing Intensity (%)", 0.06, 0.06],
          ["SG&A Expense ($M)", 3000, 3335],
          ["SG&A Ratio (%)", 0.30, 0.29],
          ["Operating Income ($M)", 2300, 2875],
          ["Operating Margin (%)", 0.23, 0.25],
          ["Merchandise Inventory ($M)", 1300, 1400],
          ["Inventory Turnover (x)", 4100 / 1300, 4600 / 1400],
          ["Days Inventory Outstanding (days)", (1300 / 4100) * 365, (1400 / 4600) * 365],
          ["Operating Cash Flow ($M)", 2200, 2700],
          ["Capital Expenditures ($M)", 600, 700],
          ["Free Cash Flow ($M)", 1600, 2000],
          ["FCF Margin (%)", 0.16, 2000 / 11500],
          ["Total Debt ($M)", 1200, 1000],
          ["Cash and Cash Equivalents ($M)", 2000, 2500],
          ["Net Debt ($M)", -800, -1500],
        ],
      },
    ]);

    const rep = runLuxuryApparelAudit({ xlsxModel: await parseXlsxBytes(xlsxBytes, "lulu_clean.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBe(39); // 19 period proofs × 2 + 1 store carryforward = 39!
    expect(rep.metrics.latestEndStores).toBe(780);
    expect(rep.metrics.latestSalesPerSqFt).toBeCloseTo(1750, 1);
    expect(rep.metrics.latestGrossMarginPct).toBeCloseTo(0.60, 4);
    expect(rep.metrics.latestEbitMarginPct).toBeCloseTo(0.25, 4);

    // 2-tab live COUNTIF 40-col .xlsx export
    const outXlsx = exportLuxuryApparelAuditXlsx(rep, { clientName: "Lululemon Athletica" });
    const parsedOut = await parseXlsxBytes(outXlsx, "lux_audit.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Lux_Audit", "_Crossfoot_Lux_Sched"]);
    expect(parsedOut.sheets[1]!.colCount).toBe(40);
    const passCell = Array.from(parsedOut.sheets[0]!.cells.values()).find((c) => c.formula?.includes("COUNTIF(") && c.formula.includes('"PASS"'));
    expect(passCell?.evaluatedValue).toBe(rep.passCount);
  });

  test("FAIL & 5 AMBER Watches: catches Store Rollforward break, Comp < 0%, GM < 50%, DIO > 150d, DTC < 40% & EBIT < 12%", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "StressLuxury",
        rows: [
          ["Stressed Apparel Brand House ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning Retail Stores (stores)", 500],
          ["New Store Openings (stores)", 20],
          ["Store Closures (stores)", 30],
          ["Ending Retail Stores (stores)", 510], // FAIL: 500+20-30=490 != 510
          ["Comparable Store Sales Growth (%)", -0.05], // < 0% AMBER
          ["Direct-to-Consumer Revenue ($M)", 700],
          ["Wholesale Revenue ($M)", 1300],
          ["Total Brand Revenue ($M)", 2000],
          ["DTC Penetration (%)", 0.35], // < 40% AMBER
          ["Cost of Sales ($M)", 1100],
          ["Gross Profit ($M)", 900],
          ["Gross Margin (%)", 0.45], // < 50% AMBER
          ["SG&A Expense ($M)", 700],
          ["Operating Income ($M)", 200],
          ["Operating Margin (%)", 0.10], // < 12% AMBER
          ["Merchandise Inventory ($M)", 550],
          ["Days Inventory Outstanding (days)", (550 / 1100) * 365], // 182.5d > 150d AMBER
        ],
      },
    ]);
    const rep = runLuxuryApparelAudit({ xlsxModel: await parseXlsxBytes(xlsxBytes, "stress_lux.xlsx") });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.accountKey === "LUX_STORE_ROLLFORWARD" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LUX_WATCH_NEG_COMP_SALES" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LUX_WATCH_LOW_GROSS_MARGIN" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LUX_WATCH_HIGH_DIO" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LUX_WATCH_LOW_DTC_SHARE" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LUX_WATCH_LOW_EBIT_MARGIN" && c.status === "WARNING")).toBe(true);
  });

  test("73-PILLAR IC DEAL-ROOM: exact 100% weights (27×2% + 46×1% = 100%), LUXURY_APPAREL_BRANDS integrated & GOV_GRANTS_ASC832 rebalanced to 1%", async () => {
    const luxBytes = buildCleanXlsxBytes([
      {
        name: "Hermes_Paris",
        rows: [
          ["Hermès International — Luxury Brand House (EUR in millions)"],
          ["Metric", "FY 2025"],
          ["Direct-to-Consumer Revenue (€M)", 13500],
          ["Wholesale Revenue (€M)", 1500],
          ["Total Brand Revenue (€M)", 15000],
          ["DTC Penetration (%)", 0.90],
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(luxBytes, "hermes.xlsx") });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(73);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const luxPillar = dr.pillars.find((p) => p.id === "LUXURY_APPAREL_BRANDS");
    expect(luxPillar?.status).toBe("PASS");
    expect(luxPillar?.weight).toBe(1);
    const ggPillar = dr.pillars.find((p) => p.id === "GOV_GRANTS_ASC832");
    expect(ggPillar?.weight).toBe(1);

    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(73);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
  });

  test("1,080 CANONICAL FUNCTIONS: +10 new v9.5.0 LEGACY.* XLOOKUP/MUNIT/CELL/DBCS handlers + strict empty_arg + 1,080/1,080 STRICTLY UNIQUE Oracle rows!", () => {
    const grid: Record<string, number | string | null> = {
      "1,1": "Eng", "1,2": "Sales", "1,3": "Ops",
      "2,1": 1200, "2,2": 850, "2,3": 400,
    };
    const ctx = {
      currentSheet: "Model",
      getCellValue: (_s: string, col: number, row: number) => ({ status: "OK" as const, value: grid[`${col},${row}`] ?? null }),
    };

    expect(evaluateFormula('=LEGACY.XLOOKUP("Ops",A1:A3,B1:B3)', ctx)).toEqual({ status: "OK", value: 400 });
    expect(evaluateFormula("=SUM(LEGACY.MUNIT(5))", ctx)).toEqual({ status: "OK", value: 5 });
    expect(evaluateFormula('=LEGACY.CELL("col",D2)', ctx)).toEqual({ status: "OK", value: 4 });
    expect(evaluateFormula('=LEGACY.LENB("LVMH_LUX")', ctx)).toEqual({ status: "OK", value: 8 });
    expect(evaluateFormula('=LEGACY.LEFTB("HERMES",4)', ctx)).toEqual({ status: "OK", value: "HERM" });
    expect(evaluateFormula('=LEGACY.RIGHTB("LULULEMON",5)', ctx)).toEqual({ status: "OK", value: "LEMON" });
    expect(evaluateFormula('=LEGACY.MIDB("RICHEMONT",2,4)', ctx)).toEqual({ status: "OK", value: "ICHE" });
    expect(evaluateFormula('=LEGACY.FINDB("VM","LVMH")', ctx)).toEqual({ status: "OK", value: 2 });
    expect(evaluateFormula('=LEGACY.SEARCHB("ker","KERING")', ctx)).toEqual({ status: "OK", value: 1 });
    expect(evaluateFormula('=LEGACY.REPLACEB("FY2025",5,2,"26")', ctx)).toEqual({ status: "OK", value: "FY2026" });

    // Strict empty_arg guards across all 10 new LEGACY.* handlers
    for (const f of [
      '=LEGACY.XLOOKUP("Ops",A1:A3,)',
      "=LEGACY.MUNIT()",
      '=LEGACY.CELL("col",)',
      "=LEGACY.LENB()",
      '=LEGACY.LEFTB("HERMES",)',
      '=LEGACY.RIGHTB("HERMES",)',
      '=LEGACY.MIDB("HERMES",2,)',
      '=LEGACY.FINDB("H","HERMES",)',
      '=LEGACY.SEARCHB("h","HERMES",)',
      '=LEGACY.REPLACEB("FY2025",5,2,)',
    ]) {
      expect(evaluateFormula(f, ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    }

    // Verify 1,080 / 1,080 STRICTLY UNIQUE LIVE CALC ORACLE ROWS!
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(1080);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot luxury` end-to-end + Web Studio v9.5.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v95-"));
    try {
      const inPath = join(dir, "deck.xlsx");
      const outXlsx = join(dir, "deck_audit.xlsx");
      const outMemo = join(dir, "deck_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Deckers_Brands",
            rows: [
              ["Deckers Outdoor Corp (DECK) — Footwear & Apparel Brand House ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Direct-to-Consumer Revenue ($M)", 2200],
              ["Wholesale Revenue ($M)", 2800],
              ["Total Brand Revenue ($M)", 5000],
              ["DTC Penetration (%)", 0.44],
              ["Cost of Sales ($M)", 2100],
              ["Gross Profit ($M)", 2900],
              ["Gross Margin (%)", 0.58],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "luxury",
          inPath,
          "--client",
          "Deckers Outdoor",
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
      expect(readFileSync(outMemo, "utf-8")).toContain("Deckers Outdoor");
      const parsedXlsx = await parseXlsxBytes(readFileSync(outXlsx), "deck_audit.xlsx");
      expect(parsedXlsx.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Lux_Audit", "_Crossfoot_Lux_Sched"]);

      const memo = buildLuxuryApparelAuditMemoMarkdown(parsed, { clientName: "Deckers Outdoor" });
      expect(memo).toContain("Luxury Goods, Apparel, Footwear & Global Brand Houses Audit Memo");

      const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
      expect(CROSSFOOT_VERSION).toMatch(/^(?:9\.[5-9]|\d{2,})\./);
      expect(html).toMatch(/Crossfoot v(?:9\.[5-9]|\d{2,})\./);
      expect(html).toContain('id="open-luxury-btn"');
      expect(html).toContain('id="luxury-panel"');
      expect(html).toMatch(/\((?:73|[7-9]\d) Pillars\)/);
      expect(html).not.toMatch(/\sstyle=/i);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
