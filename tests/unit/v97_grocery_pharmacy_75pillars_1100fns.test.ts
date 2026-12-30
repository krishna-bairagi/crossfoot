import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  CROSSFOOT_VERSION,
  buildGroceryPharmacyAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runGroceryPharmacyAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportGroceryPharmacyAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("HISTORIC Crossfoot v9.7.0 — Grocery, Warehouse Clubs, Pharmacy & C-Store (#75), 75-Pillar Deal-Room & HISTORIC 1,100 CANONICAL FUNCTIONS!", () => {
  test("PASS: Clean Costco / Walmart / Kroger / CVS / Casey's 2-period schedule ties all 19 proofs (37 PASS checks including store carryforward!) + 2-tab live COUNTIF 46-col .xlsx export", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "Costco_Kroger_Club",
        rows: [
          ["Costco Wholesale — Warehouse Club & Pharmacy Supplement ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Beginning Warehouses (stores)", 860, 890],
          ["New Warehouse Openings (stores)", 32, 30],
          ["Warehouse Closures (stores)", 2, 0],
          ["Ending Warehouses (stores)", 890, 920],
          ["Merchandise Sales ($M)", 200000, 212000],
          ["Pharmacy Sales ($M)", 20000, 22000],
          ["Fuel Sales ($M)", 30000, 31000],
          ["Membership Fee Revenue ($M)", 4800, 5200],
          ["Total Revenue ($M)", 254800, 270200],
          ["Sales per Warehouse ($M)", 254800 / 890, 270200 / 920],
          ["Comparable Traffic (%)", 0.03, 0.035],
          ["Comparable Basket (%)", 0.02, 0.025],
          ["Comparable Warehouse Sales (%)", 0.05, 0.06],
          ["Paid Household Members (in millions)", 75, 80],
          ["Membership ARPU ($)", 64.0, 65.0],
          ["Member Renewal Rate (%)", 0.925, 0.93],
          ["Retail Fuel Gallons Sold (in billions)", 4.0, 4.2],
          ["Fuel Margin ($/gal)", 0.35, 0.36],
          ["Fuel Gross Profit ($M)", 1400, 1512],
          ["Prescriptions Filled (in millions)", 250, 275],
          ["Pharmacy Revenue per Script ($)", 80.0, 80.0],
          ["Cost of Merchandise Sold ($M)", 222000, 235000],
          ["Gross Profit ($M)", 32800, 35200],
          ["Gross Margin (%)", 32800 / 254800, 35200 / 270200],
          ["SG&A Expense ($M)", 23300, 24700],
          ["SG&A Ratio (%)", 23300 / 254800, 24700 / 270200],
          ["Operating Income ($M)", 9500, 10500],
          ["Operating Margin (%)", 9500 / 254800, 10500 / 270200],
          ["Adjusted EBITDA ($M)", 11800, 13000],
          ["Merchandise Inventory ($M)", 18500, 19600],
          ["Inventory Turnover (x)", 222000 / 18500, 235000 / 19600],
          ["Days Inventory Outstanding (days)", (18500 / 222000) * 365, (19600 / 235000) * 365],
          ["Operating Cash Flow ($M)", 11200, 12500],
          ["Capital Expenditures ($M)", 4500, 4800],
          ["Free Cash Flow ($M)", 6700, 7700],
          ["FCF Margin (%)", 6700 / 254800, 7700 / 270200],
          ["Total Debt ($M)", 8000, 7500],
          ["Cash and Cash Equivalents ($M)", 11000, 13000],
          ["Net Debt ($M)", -3000, -5500],
          ["Net Leverage (x)", -3000 / 11800, -5500 / 13000],
        ],
      },
    ]);

    const rep = runGroceryPharmacyAudit({ xlsxModel: await parseXlsxBytes(xlsxBytes, "costco_clean.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBe(37); // 18 period proofs × 2 + 1 store carryforward = 37!
    expect(rep.metrics.latestEndStores).toBe(920);
    expect(rep.metrics.latestRenewalRatePct).toBeCloseTo(0.93, 4);
    expect(rep.metrics.latestGrossMarginPct).toBeCloseTo(35200 / 270200, 4);
    expect(rep.metrics.latestInvTurnover).toBeCloseTo(235000 / 19600, 2);

    // 2-tab live COUNTIF 46-col .xlsx export
    const outXlsx = exportGroceryPharmacyAuditXlsx(rep, { clientName: "Costco Wholesale" });
    const parsedOut = await parseXlsxBytes(outXlsx, "groc_audit.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Groc_Audit", "_Crossfoot_Groc_Sched"]);
    expect(parsedOut.sheets[1]!.colCount).toBe(46);
    const passCell = Array.from(parsedOut.sheets[0]!.cells.values()).find((c) => c.formula?.includes("COUNTIF(") && c.formula.includes('"PASS"'));
    expect(passCell?.evaluatedValue).toBe(rep.passCount);
  });

  test("FAIL & 5 AMBER Watches: catches Store Rollforward break, Comp < 0%, Renewal < 85%, GM < 20%, EBIT < 2.5% & Net Lev > 3.5x", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "StressGrocery",
        rows: [
          ["Stressed Supermarket & Pharmacy Chain ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning Stores (stores)", 2000],
          ["New Store Openings (stores)", 20],
          ["Store Closures (stores)", 50],
          ["Ending Stores (stores)", 2010], // FAIL: 1970 != 2010
          ["Grocery Sales ($M)", 24000],
          ["Pharmacy Sales ($M)", 6000],
          ["Total Revenue ($M)", 30000],
          ["Comparable Store Sales (%)", -0.02], // < 0% AMBER
          ["Member Renewal Rate (%)", 0.80], // < 85% AMBER
          ["Cost of Goods Sold ($M)", 24600],
          ["Gross Profit ($M)", 5400],
          ["Gross Margin (%)", 0.18], // < 20% AMBER
          ["SG&A Expense ($M)", 4800],
          ["Operating Income ($M)", 600],
          ["Operating Margin (%)", 0.02], // < 2.5% AMBER
          ["Adjusted EBITDA ($M)", 1200],
          ["Total Debt ($M)", 5000],
          ["Cash and Cash Equivalents ($M)", 200],
          ["Net Debt ($M)", 4800],
          ["Net Leverage (x)", 4.0], // > 3.5x AMBER
        ],
      },
    ]);
    const rep = runGroceryPharmacyAudit({ xlsxModel: await parseXlsxBytes(xlsxBytes, "stress_groc.xlsx") });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.accountKey === "GROC_STORE_ROLLFORWARD" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "GROC_WATCH_NEG_COMP_SALES" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "GROC_WATCH_LOW_RENEWAL_RATE" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "GROC_WATCH_LOW_GROSS_MARGIN" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "GROC_WATCH_LOW_EBIT_MARGIN" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "GROC_WATCH_HIGH_NET_LEVERAGE" && c.status === "WARNING")).toBe(true);
  });

  test("75-PILLAR IC DEAL-ROOM: exact 100% weights (25×2% + 50×1% = 100%), GROCERY_PHARMACY_CLUBS integrated & SOFTWARE_CAP_ASC350 rebalanced to 1%", async () => {
    const grocBytes = buildCleanXlsxBytes([
      {
        name: "Caseys_CStore",
        rows: [
          ["Casey's General Stores — Convenience Store & Fuel Model ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Inside Store Sales ($M)", 5400],
          ["Retail Fuel Sales ($M)", 9600],
          ["Total Revenue ($M)", 15000],
          ["Retail Fuel Gallons Sold (in billions)", 3.0],
          ["Fuel Margin (cents/gal)", 40.0],
          ["Fuel Gross Profit ($M)", 1200],
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(grocBytes, "casy.xlsx") });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(75);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const grocPillar = dr.pillars.find((p) => p.id === "GROCERY_PHARMACY_CLUBS");
    expect(grocPillar?.status).toBe("PASS");
    expect(grocPillar?.weight).toBe(1);
    const swPillar = dr.pillars.find((p) => p.id === "SOFTWARE_CAP_ASC350");
    expect(swPillar?.weight).toBe(1);

    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(75);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
  });

  test("HISTORIC 1,100 CANONICAL FUNCTIONS: +10 new v9.7.0 LEGACY.* Special/Combinatorial/Distribution handlers + strict empty_arg + 1,100/1,100 STRICTLY UNIQUE Oracle rows!", () => {
    const ctx = {
      currentSheet: "Model",
      getCellValue: () => ({ status: "OK" as const, value: null }),
    };

    const erfcRes = evaluateFormula("=LEGACY.ERFC.PRECISE(0.75)", ctx);
    expect(erfcRes.status).toBe("OK");
    expect(Math.abs(Number(erfcRes.value) - 0.2888443663464849)).toBeLessThan(1e-9);
    expect(evaluateFormula("=LEGACY.GAMMA(8)", ctx)).toEqual({ status: "OK", value: 5040 });
    expect(Math.abs(Number(evaluateFormula("=LEGACY.GAMMALN.PRECISE(8)", ctx).value) - Math.log(5040))).toBeLessThan(1e-9);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.GAUSS(0.5)", ctx).value) - 0.19146246127401312)).toBeLessThan(1e-9);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.PHI(2)", ctx).value) - Math.exp(-2) / Math.sqrt(2 * Math.PI))).toBeLessThan(1e-9);
    expect(evaluateFormula("=LEGACY.COMBINA(7,3)", ctx)).toEqual({ status: "OK", value: 84 });
    expect(evaluateFormula("=LEGACY.PERMUTATIONA(6,3)", ctx)).toEqual({ status: "OK", value: 216 });
    expect(Math.abs(Number(evaluateFormula("=LEGACY.SKEW.P(2,4,6,8,20)", ctx).value) - 36 / Math.sqrt(1000))).toBeLessThan(1e-9);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.BINOM.DIST.RANGE(10,0.4,3,5)", ctx).value) - 0.6664716288)).toBeLessThan(1e-9);
    expect(evaluateFormula("=LEGACY.MODE.SNGL(5,15,25,15,35)", ctx)).toEqual({ status: "OK", value: 15 });

    // Strict empty_arg & boolean guards across all 10 new LEGACY.* handlers
    for (const f of [
      "=LEGACY.ERFC.PRECISE()",
      "=LEGACY.GAMMA()",
      "=LEGACY.GAMMALN.PRECISE()",
      "=LEGACY.GAUSS()",
      "=LEGACY.PHI()",
      "=LEGACY.COMBINA(7,)",
      "=LEGACY.PERMUTATIONA(6,)",
      "=LEGACY.SKEW.P(2,4,)",
      "=LEGACY.BINOM.DIST.RANGE(10,0.4,)",
      "=LEGACY.MODE.SNGL(5,15,)",
      "=LEGACY.GAMMA(TRUE)",
      "=LEGACY.PHI(TRUE)",
      "=LEGACY.GAUSS(FALSE)",
      "=LEGACY.COMBINA(TRUE,3)",
      "=LEGACY.PERMUTATIONA(6,TRUE)",
      "=LEGACY.BINOM.DIST.RANGE(10,0.4,3,TRUE)",
      "=LEGACY.MODE.SNGL(TRUE,TRUE)",
      "=LEGACY.SKEW.P(TRUE,2,4)",
    ]) {
      expect(evaluateFormula(f, ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    }

    // Verify HISTORIC 1,100 / 1,100 STRICTLY UNIQUE LIVE CALC ORACLE ROWS!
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(1100);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot grocery` end-to-end + Web Studio v9.7.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v97-"));
    try {
      const inPath = join(dir, "grocery.xlsx");
      const outXlsx = join(dir, "grocery_audit.xlsx");
      const outMemo = join(dir, "grocery_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Kroger_Supermarket",
            rows: [
              ["Kroger Co. (KR) — Supermarket & Pharmacy Retail ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Grocery Sales ($M)", 115000],
              ["Pharmacy Sales ($M)", 18000],
              ["Fuel Sales ($M)", 17000],
              ["Total Revenue ($M)", 150000],
              ["Cost of Goods Sold ($M)", 116000],
              ["Gross Profit ($M)", 34000],
              ["Gross Margin (%)", 34000 / 150000],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "grocery",
          inPath,
          "--client",
          "Kroger Co.",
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
      expect(readFileSync(outMemo, "utf-8")).toContain("Kroger Co.");
      const parsedXlsx = await parseXlsxBytes(readFileSync(outXlsx), "grocery_audit.xlsx");
      expect(parsedXlsx.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Groc_Audit", "_Crossfoot_Groc_Sched"]);

      const memo = buildGroceryPharmacyAuditMemoMarkdown(parsed, { clientName: "Kroger Co." });
      expect(memo).toContain("Grocery, Warehouse Clubs, Pharmacy Chains & Convenience Retail Audit Memo");

      const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
      expect(CROSSFOOT_VERSION).toMatch(/^(?:9\.[7-9]|\d{2,})\./);
      expect(html).toMatch(/Crossfoot v(?:9\.[7-9]|\d{2,})\./);
      expect(html).toContain('id="open-grocery-btn"');
      expect(html).toContain('id="grocery-panel"');
      expect(html).toMatch(/\((?:75|[7-9]\d) Pillars\)/);
      expect(html).not.toMatch(/\sstyle=/i);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
