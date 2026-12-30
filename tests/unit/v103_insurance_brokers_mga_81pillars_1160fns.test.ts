import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  buildInsuranceBrokersMgaAuditMemoMarkdown,
  CROSSFOOT_VERSION,
  runExecutiveDiligenceSuite,
  runInsuranceBrokersMgaAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportInsuranceBrokersMgaAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v10.3.0 — P&C Insurance Brokers, Reinsurance & MGAs (#81), 81-Pillar Deal-Room & 1,160 CANONICAL FUNCTIONS!", () => {
  test("PASS: Clean 2-period AJG / Brown & Brown broker schedule ties all 19 proofs + producer carryforward (39 PASS checks) + 2-tab live COUNTIF 47-col .xlsx export", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Gallagher_Broker",
        rows: [
          ["Arthur J. Gallagher & Co. (AJG) — Insurance Brokerage Model ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Placed Premiums ($M)", 70000, 80000],
          ["Effective Commission Rate (%)", 0.11, 0.11],
          ["Core Commissions and Fees ($M)", 7700, 8800],
          ["Contingent Commissions ($M)", 600, 700],
          ["Contingent Mix (%)", 600 / 10000, 700 / 11400],
          ["Fiduciary Investment Income ($M)", 400, 450],
          ["Risk Consulting Fees ($M)", 1100, 1250],
          ["Other Brokerage Revenue ($M)", 200, 200],
          ["Total Brokerage Revenue ($M)", 10000, 11400],
          ["Total Revenue Growth (%)", 0.13, 0.14],
          ["Organic Growth (%)", 0.08, 0.075],
          ["M&A Growth (%)", 0.055, 0.07],
          ["FX Impact (%)", -0.005, -0.005],
          ["Client Retention (%)", 0.94, 0.945],
          ["Beginning Producers", 9500, 10000],
          ["Producers Hired", 900, 1050],
          ["Producers Departed", 400, 450],
          ["Ending Producers", 10000, 10600],
          ["Revenue per Producer ($)", 1000000, 11400e6 / 10600],
          ["Compensation and Benefits ($M)", 5400, 6156],
          ["Compensation Ratio (%)", 0.54, 0.54],
          ["Other Operating Expenses ($M)", 1400, 1596],
          ["Other Operating Expenses Ratio (%)", 0.14, 0.14],
          ["Depreciation and Amortization ($M)", 700, 798],
          ["Change in Estimated Acquisition Earnout Payables ($M)", 100, 120],
          ["Operating Income ($M)", 2400, 2730],
          ["Operating Margin (%)", 0.24, 2730 / 11400],
          ["Adjusted EBITDAC ($M)", 3200, 3648],
          ["Adjusted EBITDAC Margin (%)", 0.32, 0.32],
          ["Operating Cash Flow ($M)", 2600, 3000],
          ["CapEx ($M)", 200, 250],
          ["Free Cash Flow ($M)", 2400, 2750],
          ["FCF Margin (%)", 0.24, 2750 / 11400],
          ["FCF Conversion (%)", 2400 / 3200, 2750 / 3648],
          ["Fiduciary Assets ($M)", 8000, 9000],
          ["Fiduciary Liabilities ($M)", 8000, 9000],
          ["Fiduciary Investment Yield (%)", 400 / 8000, 450 / 9000],
          ["Total Debt ($M)", 7500, 8200],
          ["Corporate Cash and Cash Equivalents ($M)", 1100, 1400],
          ["Corporate Net Debt ($M)", 6400, 6800],
          ["Corporate Net Leverage (x)", 6400 / 3200, 6800 / 3648],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(bytes, "ajg_clean.xlsx");
    const rep = runInsuranceBrokersMgaAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBe(39);
    expect(rep.metrics.latestTotalRevenue).toBeCloseTo(11400e6, 0);
    expect(rep.metrics.latestAdjEbitdac).toBeCloseTo(3648e6, 0);
    expect(rep.metrics.latestFiduciaryAssets).toBeCloseTo(9000e6, 0);

    const outXlsx = exportInsuranceBrokersMgaAuditXlsx(rep, { clientName: "Arthur J. Gallagher" });
    const parsedOut = await parseXlsxBytes(outXlsx, "ajg_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Broker_Audit", "_Crossfoot_Broker_Sched"]);
    expect(parsedOut.sheets[0]!.cells.get("B10")?.evaluatedValue).toBe(39);
    expect(parsedOut.sheets[1]!.colCount).toBe(47);
  });

  test("FAIL & 5 AMBER Watches: catches Fiduciary parity break, Organic < 3%, Retention < 90%, Comp > 60%, EBITDAC < 24% & Net Lev > 3.5x", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "MGA_Stress",
        rows: [
          ["Specialty MGA Insurance Brokerage ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Placed Premiums ($M)", 10000],
          ["Core Commissions and Fees ($M)", 1000],
          ["Total Brokerage Revenue ($M)", 1000],
          ["Organic Growth (%)", 0.015], // AMBER < 3%
          ["Client Retention (%)", 0.87], // AMBER < 90%
          ["Compensation and Benefits ($M)", 640],
          ["Compensation Ratio (%)", 0.64], // AMBER > 60%
          ["Adjusted EBITDAC ($M)", 200],
          ["Adjusted EBITDAC Margin (%)", 0.2], // AMBER < 24%
          ["Fiduciary Assets ($M)", 1200],
          ["Fiduciary Liabilities ($M)", 1350], // FAIL: $150M trust shortfall!
          ["Corporate Net Debt ($M)", 820],
          ["Corporate Net Leverage (x)", 4.1], // AMBER > 3.5x
        ],
      },
    ]);
    const rep = runInsuranceBrokersMgaAudit({ xlsxModel: await parseXlsxBytes(bytes, "mga_stress.xlsx") });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.accountKey === "BRK_FIDUCIARY_PARITY_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "BRK_ORGANIC_GROWTH_WATCH" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "BRK_RETENTION_WATCH" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "BRK_COMP_RATIO_WATCH" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "BRK_EBITDAC_MARGIN_WATCH" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "BRK_NET_LEVERAGE_WATCH" && c.status === "WARNING")).toBe(true);
  });

  test("81-PILLAR IC DEAL-ROOM: exact 100% weights (19×2% + 62×1% = 100%), INSURANCE_BROKERS_MGA integrated & EQUITY_ASC505 rebalanced to 1%", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "BrownAndBrown_Broker",
        rows: [
          ["Brown & Brown, Inc. (BRO) — Insurance Brokerage ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Core Commissions and Fees ($M)", 4200],
          ["Contingent Commissions ($M)", 300],
          ["Fiduciary Investment Income ($M)", 100],
          ["Total Brokerage Revenue ($M)", 4600],
          ["Contingent Mix (%)", 300 / 4600],
          ["Compensation and Benefits ($M)", 2300],
          ["Compensation Ratio (%)", 0.5],
          ["Other Operating Expenses ($M)", 700],
          ["Depreciation and Amortization ($M)", 250],
          ["Operating Income ($M)", 1350],
          ["Adjusted EBITDAC ($M)", 1600],
          ["Adjusted EBITDAC Margin (%)", 1600 / 4600],
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(bytes, "bro.xlsx") });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(81);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const brkPillar = dr.pillars.find((p) => p.id === "INSURANCE_BROKERS_MGA");
    expect(brkPillar?.status).toBe("PASS");
    expect(brkPillar?.weight).toBe(1);
    const eqPillar = dr.pillars.find((p) => p.id === "EQUITY_ASC505");
    expect(eqPillar?.weight).toBe(1);

    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(81);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
  });

  test("1,160 CANONICAL FUNCTIONS: +10 new v10.3.0 LEGACY.* Forecast, GammaLn, LogNormInv, EncodeUrl, EuroConvert, Calendar & SigFig handlers + 1,160/1,160 STRICTLY UNIQUE Oracle rows!", () => {
    const colY = [1200, 850, 950, 400];
    const colX = [2, 3, 1, 4];
    const ctx = {
      currentSheet: "Model",
      getCellValue: (_sheet: string, col: number, row: number) => ({
        status: "OK" as const,
        value: col === 1 ? (colY[row - 1] ?? null) : col === 2 ? (colX[row - 1] ?? null) : null,
      }),
    };

    expect(Math.abs(Number(evaluateFormula("=LEGACY.FORECAST.LINEAR(6,A1:A4,B1:B4)", ctx).value) - 150)).toBeLessThan(1e-9);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.GAMMALN(8)", ctx).value) - Math.log(5040))).toBeLessThan(1e-9);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.LOGNORMINV(0.75,1.5,0.4)", ctx).value) - 5.869655242944108)).toBeLessThan(1e-7);
    expect(evaluateFormula('=LEGACY.ENCODEURL("Marsh & McLennan/2025")', ctx).value).toBe("Marsh%20%26%20McLennan%2F2025");
    expect(evaluateFormula('=LEGACY.EUROCONVERT(200,"DEM","EUR")', ctx).value).toBe(102.26);
    expect(evaluateFormula("=LEGACY.DAYSINMONTH(DATE(2024,2,15))", ctx).value).toBe(29);
    expect(evaluateFormula("=LEGACY.DAYSINYEAR(DATE(2024,6,1))", ctx).value).toBe(366);
    expect(evaluateFormula("=LEGACY.WEEKSINYEAR(DATE(2026,6,1))", ctx).value).toBe(53);
    expect(evaluateFormula("=LEGACY.ROUNDSIG(12345.6789,4)", ctx).value).toBe(12350);
    expect(evaluateFormula("=LEGACY.RAWSUBTRACT(10.5,3.25,1.25)", ctx).value).toBe(6);

    for (const f of [
      "=LEGACY.FORECAST.LINEAR(,A1:A4,B1:B4)",
      "=LEGACY.GAMMALN()",
      "=LEGACY.LOGNORMINV(0.75,1.5,)",
      "=LEGACY.ENCODEURL()",
      '=LEGACY.EUROCONVERT(200,"DEM",)',
      "=LEGACY.DAYSINMONTH()",
      "=LEGACY.DAYSINYEAR()",
      "=LEGACY.WEEKSINYEAR()",
      "=LEGACY.ROUNDSIG(12345,)",
      "=LEGACY.RAWSUBTRACT(10,)",
      "=LEGACY.FORECAST.LINEAR(TRUE,A1:A4,B1:B4)",
      "=LEGACY.GAMMALN(TRUE)",
      "=LEGACY.LOGNORMINV(TRUE,1.5,0.4)",
      "=LEGACY.ENCODEURL(TRUE)",
      '=LEGACY.EUROCONVERT(TRUE,"DEM","EUR")',
      "=LEGACY.DAYSINMONTH(TRUE)",
      "=LEGACY.DAYSINYEAR(TRUE)",
      "=LEGACY.WEEKSINYEAR(TRUE)",
      "=LEGACY.ROUNDSIG(TRUE,4)",
      "=LEGACY.RAWSUBTRACT(TRUE,1)",
    ]) {
      expect(evaluateFormula(f, ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    }

    // Verify 1,160 / 1,160 STRICTLY UNIQUE LIVE CALC ORACLE ROWS!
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(1160);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot broker` end-to-end + Web Studio v10.3.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v103-"));
    try {
      const inPath = join(dir, "aon.xlsx");
      const outXlsx = join(dir, "aon_audit.xlsx");
      const outMemo = join(dir, "aon_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Aon_Broker",
            rows: [
              ["Aon plc (AON) — Insurance & Reinsurance Brokerage ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Core Commissions and Fees ($M)", 12000],
              ["Contingent Commissions ($M)", 800],
              ["Fiduciary Investment Income ($M)", 400],
              ["Total Brokerage Revenue ($M)", 13200],
              ["Contingent Mix (%)", 800 / 13200],
              ["Fiduciary Assets ($M)", 10000],
              ["Fiduciary Liabilities ($M)", 10000],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "broker",
          inPath,
          "--client",
          "Aon plc",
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
      expect(readFileSync(outMemo, "utf-8")).toContain("Aon plc");
      const parsedXlsx = await parseXlsxBytes(readFileSync(outXlsx), "aon_audit.xlsx");
      expect(parsedXlsx.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Broker_Audit", "_Crossfoot_Broker_Sched"]);

      const memo = buildInsuranceBrokersMgaAuditMemoMarkdown(parsed, { clientName: "Aon plc" });
      expect(memo).toContain("Insurance Brokers");

      const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
      expect(CROSSFOOT_VERSION).toMatch(/^(?:10|11|\d{2,})\.\d+\./);
      expect(html).toMatch(/Crossfoot v(?:10|11|\d{2,})\.\d+\./);
      expect(html).toContain('id="open-broker-btn"');
      expect(html).toContain('id="broker-panel"');
      expect(html).toMatch(/\((?:81|[89]\d) Pillars\)/);
      expect(html).not.toMatch(/\sstyle=/i);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
