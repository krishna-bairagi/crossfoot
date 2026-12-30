import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  CROSSFOOT_VERSION,
  buildAutoDealershipAuditMemoMarkdown,
  runAutoDealershipAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportAutoDealershipAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v9.8.0 — Automotive Dealerships, Mobility Retailers & Aftermarket Auto Parts (#76), 76-Pillar Deal-Room & 1,110 CANONICAL FUNCTIONS!", () => {
  test("PASS: Clean AutoNation / Lithia / Penske 2-period franchise dealership schedule ties all 25 proofs (51 PASS checks incl. carryforward!) + 2-tab live COUNTIF 46-col .xlsx export", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "AutoNation_Lithia",
        rows: [
          ["AutoNation Inc. (AN) — Franchised Automotive Dealership Model ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Beginning Dealerships (stores)", 240, 250],
          ["New Dealership Acquisitions (stores)", 14, 15],
          ["Dealership Divestitures (stores)", 4, 5],
          ["Ending Dealerships (stores)", 250, 260],
          ["New Retail Vehicle Units (in thousands)", 250, 260],
          ["Used Retail Vehicle Units (in thousands)", 250, 260],
          ["Total Retail Vehicle Units (in thousands)", 500, 520],
          ["New Vehicle ASP ($)", 50000, 50000],
          ["Used Vehicle ASP ($)", 28000, 28000],
          ["New Vehicle Revenue ($M)", 12500, 13000],
          ["Used Vehicle Revenue ($M)", 7000, 7280],
          ["Parts & Service Revenue ($M)", 4800, 5100],
          ["F&I Revenue ($M)", 1400, 1456],
          ["Wholesale Vehicle Revenue ($M)", 600, 664],
          ["Total Revenue ($M)", 26300, 27500],
          ["Same-Store Sales Growth (%)", 0.035, 0.042],
          ["New Vehicle Gross Profit ($M)", 750, 780],
          ["Used Vehicle Gross Profit ($M)", 450, 468],
          ["Parts & Service Gross Profit ($M)", 2400, 2550],
          ["Parts & Service Gross Margin (%)", 0.50, 0.50],
          ["F&I Gross Profit ($M)", 1400, 1456],
          ["Wholesale Gross Profit ($M)", 50, 46],
          ["New Vehicle GPU ($)", 3000, 3000],
          ["Used Vehicle GPU ($)", 1800, 1800],
          ["F&I PRU ($)", 2800, 2800],
          ["Total GPU ($)", (750 + 450 + 1400) * 1e6 / 500000, (780 + 468 + 1456) * 1e6 / 520000],
          ["Cost of Sales ($M)", 21250, 22200],
          ["Gross Profit ($M)", 5050, 5300],
          ["Gross Margin (%)", 5050 / 26300, 5300 / 27500],
          ["SG&A Expense ($M)", 2750, 2850],
          ["SG&A % of Gross Profit (%)", 2750 / 5050, 2850 / 5300],
          ["SG&A % of Revenue (%)", 2750 / 26300, 2850 / 27500],
          ["Fixed Operations Absorption Rate (%)", 2400 / 2750, 2550 / 2850],
          ["Floorplan Interest Expense ($M)", 220, 210],
          ["Operating Income ($M)", 2300, 2450],
          ["Operating Margin (%)", 2300 / 26300, 2450 / 27500],
          ["Floorplan Interest Coverage (x)", 2300 / 220, 2450 / 210],
          ["Adjusted EBITDA ($M)", 2550, 2700],
          ["Vehicle Inventory ($M)", 3400, 3500],
          ["Inventory Turnover (x)", 21250 / 3400, 22200 / 3500],
          ["Days Inventory Outstanding (days)", (3400 / 21250) * 365, (3500 / 22200) * 365],
          ["Operating Cash Flow ($M)", 1600, 1750],
          ["Capital Expenditures ($M)", 350, 375],
          ["Free Cash Flow ($M)", 1250, 1375],
          ["FCF Margin (%)", 1250 / 26300, 1375 / 27500],
          ["Total Non-Floorplan Debt ($M)", 4200, 4100],
          ["Cash and Cash Equivalents ($M)", 500, 600],
          ["Net Non-Floorplan Debt ($M)", 3700, 3500],
          ["Net Leverage (x)", 3700 / 2550, 3500 / 2700],
        ],
      },
    ]);

    const rep = runAutoDealershipAudit({ xlsxModel: await parseXlsxBytes(xlsxBytes, "an_clean.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBe(51); // 25 period proofs × 2 + 1 dealership carryforward = 51!
    expect(rep.metrics.latestEndStores).toBe(260);
    expect(rep.metrics.latestTotalRetailUnits).toBe(520000);
    expect(rep.metrics.latestTotalGpu).toBeCloseTo(5200, 1);
    expect(rep.metrics.latestFixedAbsorptionPct).toBeCloseTo(2550 / 2850, 4);
    expect(rep.metrics.latestSgaToGpPct).toBeCloseTo(2850 / 5300, 4);

    // 2-tab live COUNTIF 46-col .xlsx export
    const outXlsx = exportAutoDealershipAuditXlsx(rep, { clientName: "AutoNation Inc." });
    const parsedOut = await parseXlsxBytes(outXlsx, "autodlr_audit.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_AutoDlr_Audit", "_Crossfoot_AutoDlr_Sched"]);
    expect(parsedOut.sheets[1]!.colCount).toBe(46);
    const passCell = Array.from(parsedOut.sheets[0]!.cells.values()).find((c) => c.formula?.includes("COUNTIF(") && c.formula.includes('"PASS"'));
    expect(passCell?.evaluatedValue).toBe(rep.passCount);
  });

  test("FAIL & 5 AMBER Watches: catches Units Mix break, Comp < 0%, SG&A % GP > 72%, Fixed Absorption < 85%, EBIT < 3.5% & Net Lev > 3.5x", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "StressDealer",
        rows: [
          ["Stressed Automotive Dealership Group ($ in millions)"],
          ["Metric", "FY 2025"],
          ["New Retail Vehicle Units (in thousands)", 100],
          ["Used Retail Vehicle Units (in thousands)", 120],
          ["Total Retail Vehicle Units (in thousands)", 230], // FAIL: 220 != 230
          ["New Vehicle Revenue ($M)", 5000],
          ["Used Vehicle Revenue ($M)", 3000],
          ["Parts & Service Revenue ($M)", 1600],
          ["F&I Revenue ($M)", 400],
          ["Total Revenue ($M)", 10000],
          ["Same-Store Sales Growth (%)", -0.04], // < 0% AMBER
          ["Parts & Service Gross Profit ($M)", 800],
          ["Cost of Sales ($M)", 8500],
          ["Gross Profit ($M)", 1500],
          ["SG&A Expense ($M)", 1200],
          ["SG&A % of Gross Profit (%)", 0.80], // > 72% AMBER
          ["Fixed Operations Absorption Rate (%)", 800 / 1200], // 66.7% < 85% AMBER
          ["Operating Income ($M)", 300],
          ["Operating Margin (%)", 0.03], // < 3.5% AMBER
          ["Adjusted EBITDA ($M)", 400],
          ["Total Debt ($M)", 1800],
          ["Cash and Cash Equivalents ($M)", 100],
          ["Net Debt ($M)", 1700],
          ["Net Leverage (x)", 4.25], // > 3.5x AMBER
        ],
      },
    ]);
    const rep = runAutoDealershipAudit({ xlsxModel: await parseXlsxBytes(xlsxBytes, "stress_dlr.xlsx") });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.accountKey === "AUTO_RETAIL_UNITS_MIX_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "AUTO_WATCH_NEG_COMP_SALES" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "AUTO_WATCH_HIGH_SGA_TO_GP" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "AUTO_WATCH_LOW_FIXED_ABSORPTION" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "AUTO_WATCH_LOW_EBIT_MARGIN" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "AUTO_WATCH_HIGH_NET_LEVERAGE" && c.status === "WARNING")).toBe(true);
  });

  test("76-PILLAR IC DEAL-ROOM: exact 100% weights (24×2% + 52×1% = 100%), AUTO_DEALERSHIPS_AFTERMARKET integrated & CAP_INTEREST_ASC835 rebalanced to 1%", async () => {
    const azoBytes = buildCleanXlsxBytes([
      {
        name: "AutoZone_Aftermarket",
        rows: [
          ["AutoZone Inc. (AZO) — Aftermarket Auto Parts Retail ($ in millions)"],
          ["Metric", "FY 2025"],
          ["DIY Auto Parts Sales ($M)", 12800],
          ["DIFM Commercial Sales ($M)", 5200],
          ["Net Sales ($M)", 18000],
          ["Cost of Sales ($M)", 8460],
          ["Gross Profit ($M)", 9540],
          ["Gross Margin (%)", 0.53],
          ["SG&A Expense ($M)", 5940],
          ["Operating Income ($M)", 3600],
          ["Operating Margin (%)", 0.20],
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(azoBytes, "azo.xlsx") });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(76);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const autoPillar = dr.pillars.find((p) => p.id === "AUTO_DEALERSHIPS_AFTERMARKET");
    expect(autoPillar?.status).toBe("PASS");
    expect(autoPillar?.weight).toBe(1);
    const ciPillar = dr.pillars.find((p) => p.id === "CAP_INTEREST_ASC835");
    expect(ciPillar?.weight).toBe(1);

    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(76);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
  });

  test("1,110 CANONICAL FUNCTIONS: +10 new v9.8.0 LEGACY.* Ranking, Quantile & Stdev handlers + strict empty_arg + 1,110/1,110 STRICTLY UNIQUE Oracle rows!", () => {
    const vals = [1200, 850, 950, 400];
    const ctx = {
      currentSheet: "Model",
      getCellValue: (_sheet: string, col: number, row: number) => ({
        status: "OK" as const,
        value: col === 1 && row >= 1 && row <= vals.length ? vals[row - 1]! : null,
      }),
    };

    expect(evaluateFormula("=LEGACY.RANK.EQ(950,A1:A4,0)", ctx)).toEqual({ status: "OK", value: 2 });
    expect(evaluateFormula("=LEGACY.RANK.AVG(850,A1:A4,1)", ctx)).toEqual({ status: "OK", value: 2 });
    expect(evaluateFormula("=LEGACY.PERCENTILE.INC(A1:A4,0.6)", ctx)).toEqual({ status: "OK", value: 930 });
    expect(evaluateFormula("=LEGACY.PERCENTILE.EXC(A1:A4,0.4)", ctx)).toEqual({ status: "OK", value: 850 });
    expect(evaluateFormula("=LEGACY.PERCENTRANK.INC(A1:A4,900,4)", ctx)).toEqual({ status: "OK", value: 0.5 });
    expect(evaluateFormula("=LEGACY.PERCENTRANK.EXC(A1:A4,900,4)", ctx)).toEqual({ status: "OK", value: 0.5 });
    expect(evaluateFormula("=LEGACY.QUARTILE.INC(A1:A4,3)", ctx)).toEqual({ status: "OK", value: 1012.5 });
    expect(evaluateFormula("=LEGACY.QUARTILE.EXC(A1:A4,2)", ctx)).toEqual({ status: "OK", value: 900 });
    expect(Math.abs(Number(evaluateFormula("=LEGACY.STDEV.S(12,18,24,30,46)", ctx).value) - Math.sqrt(170))).toBeLessThan(1e-9);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.STDEV.P(12,18,24,30,46)", ctx).value) - Math.sqrt(136))).toBeLessThan(1e-9);

    // Strict empty_arg & boolean guards across all 10 new LEGACY.* handlers
    for (const f of [
      "=LEGACY.RANK.EQ(950,A1:A4,)",
      "=LEGACY.RANK.AVG(850,A1:A4,)",
      "=LEGACY.PERCENTILE.INC(A1:A4,)",
      "=LEGACY.PERCENTILE.EXC(A1:A4,)",
      "=LEGACY.PERCENTRANK.INC(A1:A4,900,)",
      "=LEGACY.PERCENTRANK.EXC(A1:A4,900,)",
      "=LEGACY.QUARTILE.INC(A1:A4,)",
      "=LEGACY.QUARTILE.EXC(A1:A4,)",
      "=LEGACY.STDEV.S(12,18,)",
      "=LEGACY.STDEV.P(12,18,)",
      "=LEGACY.RANK.EQ(TRUE,A1:A4)",
      "=LEGACY.RANK.AVG(850,A1:A4,TRUE)",
      "=LEGACY.PERCENTILE.INC(A1:A4,TRUE)",
      "=LEGACY.PERCENTILE.EXC(A1:A4,TRUE)",
      "=LEGACY.PERCENTRANK.INC(A1:A4,TRUE)",
      "=LEGACY.PERCENTRANK.EXC(A1:A4,TRUE)",
      "=LEGACY.QUARTILE.INC(A1:A4,TRUE)",
      "=LEGACY.QUARTILE.EXC(A1:A4,TRUE)",
      "=LEGACY.STDEV.S(TRUE,12,18)",
      "=LEGACY.STDEV.P(FALSE,12,18)",
    ]) {
      expect(evaluateFormula(f, ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    }

    // Verify 1,110 / 1,110 STRICTLY UNIQUE LIVE CALC ORACLE ROWS!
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(1110);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot autodealer` end-to-end + Web Studio v9.8.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v98-"));
    try {
      const inPath = join(dir, "dealer.xlsx");
      const outXlsx = join(dir, "dealer_audit.xlsx");
      const outMemo = join(dir, "dealer_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Lithia_Motors",
            rows: [
              ["Lithia & Driveway (LAD) — Automotive Dealership ($ in millions)"],
              ["Metric", "FY 2025"],
              ["New Vehicle Revenue ($M)", 16000],
              ["Used Vehicle Revenue ($M)", 10000],
              ["Parts & Service Revenue ($M)", 4000],
              ["F&I Revenue ($M)", 1500],
              ["Total Revenue ($M)", 31500],
              ["Cost of Sales ($M)", 26500],
              ["Gross Profit ($M)", 5000],
              ["Gross Margin (%)", 5000 / 31500],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "autodealer",
          inPath,
          "--client",
          "Lithia & Driveway",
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
      expect(readFileSync(outMemo, "utf-8")).toContain("Lithia & Driveway");
      const parsedXlsx = await parseXlsxBytes(readFileSync(outXlsx), "dealer_audit.xlsx");
      expect(parsedXlsx.sheets.map((s) => s.name)).toEqual(["_Crossfoot_AutoDlr_Audit", "_Crossfoot_AutoDlr_Sched"]);

      const memo = buildAutoDealershipAuditMemoMarkdown(parsed, { clientName: "Lithia & Driveway" });
      expect(memo).toContain("Institutional Automotive Dealerships & Aftermarket Auto Parts Audit Memo");

      const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
      expect(CROSSFOOT_VERSION).toMatch(/^(?:9\.[8-9]|\d{2,})\./);
      expect(html).toMatch(/Crossfoot v(?:9\.[8-9]|\d{2,})\./);
      expect(html).toContain('id="open-autodealer-btn"');
      expect(html).toContain('id="autodealer-panel"');
      expect(html).toMatch(/\((?:76|[7-9]\d) Pillars\)/);
      expect(html).not.toMatch(/\sstyle=/i);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
