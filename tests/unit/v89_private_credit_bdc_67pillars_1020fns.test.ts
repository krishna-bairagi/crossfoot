import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  CROSSFOOT_VERSION,
  buildPrivateCreditBdcAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runPrivateCreditBdcAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportPrivateCreditBdcAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v8.9.0 — Private Credit, 1940 Act BDC & Direct Lending Engine (#67), 67-Pillar Deal-Room & 1,020 CANONICAL FUNCTIONS!", () => {
  test("PASS: Clean Ares Capital (ARCC) / Blue Owl (OBDC) 2-period schedule ties all 13 proof types (25 PASS checks) + Carryforward + 2-tab live COUNTIF .xlsx export", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "AresCapital_BDC",
        rows: [
          ["Ares Capital Corp (ARCC) — 1940 Act BDC Supplemental ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Beginning Portfolio Fair Value ($M)", 22000, 24000],
          ["Gross Investment Fundings ($M)", 6000, 7500],
          ["Sales and Repayments ($M)", 4200, 5300],
          ["Net Realized and Unrealized Gains ($M)", 200, 300],
          ["Ending Portfolio Fair Value ($M)", 24000, 26500],
          ["Ending Portfolio Amortized Cost ($M)", 24200, 26600],
          ["Portfolio FV / Cost (%)", 24000 / 24200, 26500 / 26600],
          ["Cash Interest Income ($M)", 2400, 2650],
          ["PIK Interest Income ($M)", 180, 210],
          ["Dividend and Fee Income ($M)", 220, 240],
          ["Total Investment Income ($M)", 2800, 3100],
          ["PIK Income Share (%)", 180 / 2800, 210 / 3100],
          ["Interest and Debt Financing Expenses ($M)", 680, 740],
          ["Management and Incentive Fees ($M)", 620, 680],
          ["Other Operating Expenses ($M)", 100, 120],
          ["Net Investment Income (NII) ($M)", 1400, 1560],
          ["Weighted Average Diluted Shares (M)", 600, 650],
          ["NII per Diluted Share ($)", 1400 / 600, 1560 / 650],
          ["Regular Dividends Declared per Share ($)", 1.92, 1.92],
          ["NII Dividend Coverage (%)", (1400 / 600) / 1.92, (1560 / 650) / 1.92],
          ["Total Net Assets (NAV) ($M)", 12000, 13200],
          ["Ending Common Shares Outstanding (M)", 600, 660],
          ["NAV per Share ($)", 20.0, 20.0],
          ["Non-Accrual Loans at Amortized Cost ($M)", 363, 399],
          ["Non-Accrual % at Cost (%)", 363 / 24200, 399 / 26600],
          ["Non-Accrual Loans at Fair Value ($M)", 240, 265],
          ["Non-Accrual % at Fair Value (%)", 0.01, 0.01],
          ["Total Debt ($M)", 12600, 13860],
          ["Debt-to-Equity (x)", 1.05, 1.05],
          ["1940 Act Asset Coverage Ratio (%)", (12000 + 12600) / 12600, (13200 + 13860) / 13860],
        ],
      },
    ]);
    const rep = runPrivateCreditBdcAudit({ xlsxModel: await parseXlsxBytes(xlsxBytes, "arcc_clean.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBe(25);
    expect(rep.metrics.latestPortfolioFv).toBe(26500e6);
    expect(rep.metrics.latestPikSharePct).toBeCloseTo(210 / 3100, 4);
    expect(rep.metrics.latestNiiPerShare).toBeCloseTo(1560 / 650, 4);
    expect(rep.metrics.latestDivCoveragePct).toBeCloseTo((1560 / 650) / 1.92, 4);
    expect(rep.metrics.latestNavPerShare).toBeCloseTo(20.0, 4);
    expect(rep.metrics.latestDebtToEquity).toBeCloseTo(1.05, 4);
    expect(rep.metrics.latestAssetCoveragePct).toBeCloseTo((13200 + 13860) / 13860, 4);

    // 2-tab live COUNTIF .xlsx export
    const outXlsx = exportPrivateCreditBdcAuditXlsx(rep, { clientName: "Ares Capital Corp" });
    const parsedOut = await parseXlsxBytes(outXlsx, "bdc_audit.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_BDC_Audit", "_Crossfoot_BDC_Sched"]);
    expect(parsedOut.sheets[1]!.colCount).toBe(32);
    const passCell = Array.from(parsedOut.sheets[0]!.cells.values()).find((c) => c.formula?.includes("COUNTIF(") && c.formula.includes('"PASS"'));
    expect(passCell?.evaluatedValue).toBe(rep.passCount);
  });

  test("FAIL & 5 AMBER Watches: catches NII bridge break, PIK > 10%, Non-Accrual > 3% Cost, Div Coverage < 100%, Debt/Equity > 1.25x & 1940 Act Coverage < 165%", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "StressBDC",
        rows: [
          ["Stressed Direct Lending BDC ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Ending Portfolio Fair Value ($M)", 10000],
          ["Ending Portfolio Amortized Cost ($M)", 10500],
          ["Cash Interest Income ($M)", 850],
          ["PIK Interest Income ($M)", 150], // 15% > 10% AMBER
          ["Total Investment Income ($M)", 1000],
          ["PIK Income Share (%)", 0.15],
          ["Interest and Debt Financing Expenses ($M)", 350],
          ["Management and Incentive Fees ($M)", 200],
          ["Net Investment Income (NII) ($M)", 400], // Broken! Expected 450 -> FAIL
          ["Weighted Average Diluted Shares (M)", 200],
          ["NII per Diluted Share ($)", 2.0],
          ["Regular Dividends Declared per Share ($)", 2.2],
          ["NII Dividend Coverage (%)", 2.0 / 2.2], // 90.9% < 100% AMBER
          ["Non-Accrual Loans at Amortized Cost ($M)", 420], // 4.0% > 3.0% AMBER
          ["Non-Accrual % at Cost (%)", 0.04],
          ["Total Net Assets (NAV) ($M)", 4000],
          ["Total Debt ($M)", 6400], // 1.60x > 1.25x AMBER & Asset Cov 162.5% < 165% AMBER
          ["Debt-to-Equity (x)", 1.6],
          ["1940 Act Asset Coverage Ratio (%)", 1.625],
        ],
      },
    ]);
    const rep = runPrivateCreditBdcAudit({ xlsxModel: await parseXlsxBytes(xlsxBytes, "bdc_stress.xlsx") });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.accountKey === "BDC_NII_BRIDGE_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "BDC_WATCH_HIGH_PIK" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "BDC_WATCH_HIGH_NON_ACCRUAL" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "BDC_WATCH_WEAK_DIV_COVERAGE" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "BDC_WATCH_HIGH_LEVERAGE" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "BDC_WATCH_LOW_ASSET_COVERAGE" && c.status === "WARNING")).toBe(true);
  });

  test("67-Pillar IC Deal-Room: exact 100% weights (33×2% + 34×1% = 100%), PRIVATE_CREDIT_BDC integrated & REIT_NAREIT rebalanced to 1%", async () => {
    const bdcBytes = buildCleanXlsxBytes([
      {
        name: "Blackstone_BXSL",
        rows: [
          ["Blackstone Secured Lending (BXSL) BDC ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Cash Interest Income ($M)", 1200],
          ["PIK Interest Income ($M)", 60],
          ["Total Investment Income ($M)", 1260],
          ["PIK Income Share (%)", 60 / 1260],
          ["Total Net Assets (NAV) ($M)", 5000],
          ["Total Debt ($M)", 5500],
          ["Debt-to-Equity (x)", 1.1],
          ["1940 Act Asset Coverage Ratio (%)", (5000 + 5500) / 5500],
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(bdcBytes, "bxsl.xlsx") });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(67);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const bdcPillar = dr.pillars.find((p) => p.id === "PRIVATE_CREDIT_BDC");
    expect(bdcPillar?.status).toBe("PASS");
    expect(bdcPillar?.weight).toBe(1);
    const reitPillar = dr.pillars.find((p) => p.id === "REIT_NAREIT_FFO");
    expect(reitPillar?.weight).toBe(1);

    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(67);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
  });

  test("1,020 CANONICAL FUNCTIONS: +10 new v8.9.0 LEGACY.* Array & Aggregation handlers + strict empty_arg + 1,020/1,020 STRICTLY UNIQUE Oracle rows!", () => {
    const grid: Record<string, number | string | null> = {
      "1,2": "Eng", "2,2": "US", "3,2": 1200, "4,2": 2, "10,2": null,
      "1,3": "Sales", "2,3": "US", "3,3": 850, "4,3": 3, "10,3": null,
      "1,4": "Eng", "2,4": "EU", "3,4": 950, "4,4": 1, "10,4": null,
      "1,5": "Ops", "2,5": "EU", "3,5": 400, "4,5": 4,
    };
    const ctx = {
      currentSheet: "Data",
      getCellValue: (_s: string, col: number, row: number) => ({ status: "OK" as const, value: grid[`${col},${row}`] ?? null }),
    };

    expect(evaluateFormula("=LEGACY.ROWS(A2:D5)", ctx)).toEqual({ status: "OK", value: 4 });
    expect(evaluateFormula("=LEGACY.COLUMNS(A2:D5)", ctx)).toEqual({ status: "OK", value: 4 });
    expect(evaluateFormula("=INDEX(LEGACY.TRANSPOSE(C2:D5),2,4)", ctx)).toEqual({ status: "OK", value: 4 });
    expect(evaluateFormula("=LEGACY.SUM(D2:D5,10)", ctx)).toEqual({ status: "OK", value: 20 });
    expect(evaluateFormula("=LEGACY.AVERAGE(D2:D5,10)", ctx)).toEqual({ status: "OK", value: 4 });
    expect(evaluateFormula("=LEGACY.COUNT(D2:D5,10)", ctx)).toEqual({ status: "OK", value: 5 });
    expect(evaluateFormula('=LEGACY.COUNTA(A2:A5,"ARCC")', ctx)).toEqual({ status: "OK", value: 5 });
    expect(evaluateFormula("=LEGACY.COUNTBLANK(J2:J4)", ctx)).toEqual({ status: "OK", value: 3 });
    expect(evaluateFormula("=LEGACY.MIN(D2:D5,0.5)", ctx)).toEqual({ status: "OK", value: 0.5 });
    expect(evaluateFormula("=LEGACY.MAX(D2:D5,15)", ctx)).toEqual({ status: "OK", value: 15 });

    // Strict empty_arg guards across all 10 LEGACY.* handlers
    expect(evaluateFormula("=LEGACY.ROWS()", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.COLUMNS()", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.TRANSPOSE()", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.SUM(1,,2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.AVERAGE(1,,2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.COUNT(1,,2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.COUNTA(1,,2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.COUNTBLANK()", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.MIN(1,,2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.MAX(1,,2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // Verify 1,020 / 1,020 STRICTLY UNIQUE LIVE CALC ORACLE ROWS!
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(1020);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot bdc` end-to-end + Web Studio v8.9.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v89-"));
    try {
      const inPath = join(dir, "obdc.xlsx");
      const outXlsx = join(dir, "obdc_audit.xlsx");
      const outMemo = join(dir, "obdc_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "BlueOwl_OBDC",
            rows: [
              ["Blue Owl Capital Corp (OBDC) — 1940 Act BDC ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Total Net Assets (NAV) ($M)", 6000],
              ["Total Debt ($M)", 7200],
              ["Debt-to-Equity (x)", 1.2],
              ["1940 Act Asset Coverage Ratio (%)", (6000 + 7200) / 7200],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "bdc",
          inPath,
          "--client",
          "Blue Owl Capital Corp",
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
      expect(readFileSync(outMemo, "utf8")).toContain("Crossfoot Private Credit, 1940 Act BDC & Direct Lending Audit Memo");
      expect(buildPrivateCreditBdcAuditMemoMarkdown(parsed, { clientName: "Blue Owl Capital Corp" })).toContain("Blue Owl Capital Corp");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }

    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(CROSSFOOT_VERSION).toMatch(/^(?:8\.9|9\.|[1-9]\d+\.)/);
    expect(html).toContain('id="open-bdc-btn"');
    expect(html).toContain('id="bdc-panel"');
    expect(html).toMatch(/(?:6[7-9]|[7-9]\d) Pillars/);
    expect(html).not.toMatch(/\sstyle=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\b|\.outerHTML\b/);
  });
});
