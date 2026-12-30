import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  CROSSFOOT_VERSION,
  buildInfoServicesRatingsAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runInfoServicesRatingsAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportInfoServicesRatingsAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v9.9.0 — B2B Information Services, Credit Rating Agencies & Financial Index Providers (#77), 77-Pillar Deal-Room & 1,120 CANONICAL FUNCTIONS!", () => {
  test("PASS: Clean S&P Global / Moody's / MSCI 2-period schedule ties all 19 proofs (40 PASS checks incl. ASV & Client carryforwards!) + 2-tab live COUNTIF 46-col .xlsx export", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "SPGI_MSCI_Ratings",
        rows: [
          ["S&P Global Inc. (SPGI) — Ratings, Indices & Market Intelligence ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Beginning ASV ($M)", 8000, 8600],
          ["New Business ASV ($M)", 1000, 1100],
          ["Cancelled ASV ($M)", 400, 430],
          ["Ending ASV ($M)", 8600, 9270],
          ["Beginning Clients (clients)", 40000, 42000],
          ["New Clients Added (clients)", 4000, 4200],
          ["Churned Clients (clients)", 2000, 2100],
          ["Ending Clients (clients)", 42000, 44100],
          ["Subscription Revenue ($M)", 8400, 9000],
          ["Ratings Issuance Revenue ($M)", 3600, 3900],
          ["Asset-Based Fee Revenue ($M)", 1500, 1650],
          ["Other Revenue ($M)", 500, 550],
          ["Total Revenue ($M)", 14000, 15100],
          ["Recurring Revenue Mix (%)", (8400 + 1500) / 14000, (9000 + 1650) / 15100],
          ["Retention Rate (%)", 1 - 400 / 8000, 1 - 430 / 8600],
          ["Rated Debt Issuance Volume ($B)", 3000, 3250],
          ["Effective Issuance Yield (bps)", 12.0, 12.0],
          ["Index-Linked ETF AUM ($B)", 6000, 6600],
          ["Index Fee Rate (bps)", 2.5, 2.5],
          ["ASV per Client ($)", (8600 * 1e6) / 42000, (9270 * 1e6) / 44100],
          ["Cost of Services ($M)", 4200, 4400],
          ["Gross Profit ($M)", 9800, 10700],
          ["Gross Margin (%)", 9800 / 14000, 10700 / 15100],
          ["SG&A Expense ($M)", 3200, 3350],
          ["Technology and Product Development ($M)", 1000, 1050],
          ["Depreciation and Amortization ($M)", 800, 820],
          ["Operating Income ($M)", 4800, 5480],
          ["Operating Margin (%)", 4800 / 14000, 5480 / 15100],
          ["Adjusted EBITDA ($M)", 5600, 6300],
          ["Adjusted EBITDA Margin (%)", 5600 / 14000, 6300 / 15100],
          ["Operating Cash Flow ($M)", 5000, 5700],
          ["Capital Expenditures ($M)", 300, 345],
          ["Free Cash Flow ($M)", 4700, 5355],
          ["FCF Margin (%)", 4700 / 14000, 5355 / 15100],
          ["FCF Conversion (%)", 4700 / 5600, 5355 / 6300],
          ["Total Debt ($M)", 11500, 11000],
          ["Cash and Cash Equivalents ($M)", 1500, 2000],
          ["Net Debt ($M)", 10000, 9000],
          ["Net Leverage (x)", 10000 / 5600, 9000 / 6300],
        ],
      },
    ]);

    const rep = runInfoServicesRatingsAudit({ xlsxModel: await parseXlsxBytes(xlsxBytes, "spgi_clean.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBe(40); // 19 period proofs × 2 + 2 carryforwards (ASV + Clients) = 40!
    expect(rep.metrics.latestEndAsv).toBe(9270 * 1e6);
    expect(rep.metrics.latestEndClients).toBe(44100);
    expect(rep.metrics.latestRetentionRatePct).toBeCloseTo(0.95, 4);
    expect(rep.metrics.latestEbitMarginPct).toBeCloseTo(5480 / 15100, 4);

    // 2-tab live COUNTIF 46-col .xlsx export
    const outXlsx = exportInfoServicesRatingsAuditXlsx(rep, { clientName: "S&P Global Inc." });
    const parsedOut = await parseXlsxBytes(outXlsx, "infosvc_audit.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_InfoSvc_Audit", "_Crossfoot_InfoSvc_Sched"]);
    expect(parsedOut.sheets[1]!.colCount).toBe(47);
    const passCell = Array.from(parsedOut.sheets[0]!.cells.values()).find((c) => c.formula?.includes("COUNTIF(") && c.formula.includes('"PASS"'));
    expect(passCell?.evaluatedValue).toBe(rep.passCount);
  });

  test("FAIL & 5 AMBER Watches: catches ASV Rollforward break, Retention < 90%, Recurring Mix < 65%, GM < 60%, EBIT < 25% & Net Lev > 3.5x", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "StressInfoSvc",
        rows: [
          ["Stressed Information Services & Ratings Group ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning ASV ($M)", 2000],
          ["New Business ASV ($M)", 200],
          ["Cancelled ASV ($M)", 250],
          ["Ending ASV ($M)", 2010], // FAIL: 1950 != 2010
          ["Subscription Revenue ($M)", 1200],
          ["Transactional Revenue ($M)", 800],
          ["Total Revenue ($M)", 2000],
          ["Recurring Revenue Mix (%)", 0.60], // < 65% AMBER
          ["Retention Rate (%)", 0.875], // < 90% AMBER
          ["Cost of Services ($M)", 900],
          ["Gross Profit ($M)", 1100],
          ["Gross Margin (%)", 0.55], // < 60% AMBER
          ["SG&A Expense ($M)", 700],
          ["Operating Income ($M)", 400],
          ["Operating Margin (%)", 0.20], // < 25% AMBER
          ["Adjusted EBITDA ($M)", 500],
          ["Total Debt ($M)", 2200],
          ["Cash and Cash Equivalents ($M)", 200],
          ["Net Debt ($M)", 2000],
          ["Net Leverage (x)", 4.0], // > 3.5x AMBER
        ],
      },
    ]);
    const rep = runInfoServicesRatingsAudit({ xlsxModel: await parseXlsxBytes(xlsxBytes, "stress_info.xlsx") });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.accountKey === "INFO_ASV_ROLLFORWARD" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "INFO_WATCH_LOW_RETENTION" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "INFO_WATCH_LOW_RECURRING_MIX" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "INFO_WATCH_LOW_GROSS_MARGIN" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "INFO_WATCH_LOW_EBIT_MARGIN" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "INFO_WATCH_HIGH_NET_LEVERAGE" && c.status === "WARNING")).toBe(true);
  });

  test("77-PILLAR IC DEAL-ROOM: exact 100% weights (23×2% + 54×1% = 100%), INFO_SERVICES_RATINGS integrated & CONVERTIBLE_ASC470 rebalanced to 1%", async () => {
    const fdsBytes = buildCleanXlsxBytes([
      {
        name: "FactSet_Research",
        rows: [
          ["FactSet Research Systems (FDS) ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Subscription Revenue ($M)", 2150],
          ["Transactional Revenue ($M)", 100],
          ["Total Revenue ($M)", 2250],
          ["Recurring Revenue Mix (%)", 2150 / 2250],
          ["Retention Rate (%)", 0.955],
          ["Cost of Services ($M)", 700],
          ["Gross Profit ($M)", 1550],
          ["Gross Margin (%)", 1550 / 2250],
          ["SG&A Expense ($M)", 800],
          ["Operating Income ($M)", 750],
          ["Operating Margin (%)", 750 / 2250],
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(fdsBytes, "fds.xlsx") });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(77);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const infoPillar = dr.pillars.find((p) => p.id === "INFO_SERVICES_RATINGS");
    expect(infoPillar?.status).toBe("PASS");
    expect(infoPillar?.weight).toBe(1);
    const convPillar = dr.pillars.find((p) => p.id === "CONVERTIBLE_ASC470");
    expect(convPillar?.weight).toBe(1);

    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(77);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
  });

  test("1,120 CANONICAL FUNCTIONS: +10 new v9.9.0 LEGACY.* Variance, Covariance, Confidence & Beta/Binom handlers + strict empty_arg + 1,120/1,120 STRICTLY UNIQUE Oracle rows!", () => {
    const colC = [1200, 850, 950, 400];
    const colD = [2, 3, 1, 4];
    const ctx = {
      currentSheet: "Model",
      getCellValue: (_sheet: string, col: number, row: number) => ({
        status: "OK" as const,
        value: col === 1 && row >= 1 && row <= 4 ? colC[row - 1]! : col === 2 && row >= 1 && row <= 4 ? colD[row - 1]! : null,
      }),
    };

    expect(evaluateFormula("=LEGACY.VAR.S(12,18,24,30,46)", ctx)).toEqual({ status: "OK", value: 170 });
    expect(evaluateFormula("=LEGACY.VAR.P(12,18,24,30,46)", ctx)).toEqual({ status: "OK", value: 136 });
    expect(evaluateFormula("=LEGACY.COVARIANCE.P(A1:A4,B1:B4)", ctx)).toEqual({ status: "OK", value: -250 });
    expect(Math.abs(Number(evaluateFormula("=LEGACY.COVARIANCE.S(A1:A4,B1:B4)", ctx).value) - -1000 / 3)).toBeLessThan(1e-9);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.CONFIDENCE.NORM(0.05,12,64)", ctx).value) - 2.939945976810081)).toBeLessThan(1e-6);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.CONFIDENCE.T(0.05,12,25)", ctx).value) - 4.953356547907356)).toBeLessThan(1e-9);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.BETA.DIST(0.6,2,5,TRUE)", ctx).value) - 0.95904)).toBeLessThan(1e-9);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.BETA.INV(0.95904,2,5)", ctx).value) - 0.6)).toBeLessThan(1e-7);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.BINOM.DIST(4,10,0.4,FALSE)", ctx).value) - 0.250822656)).toBeLessThan(1e-9);
    expect(evaluateFormula("=LEGACY.BINOM.INV(10,0.4,0.6)", ctx)).toEqual({ status: "OK", value: 4 });

    // Strict empty_arg & boolean guards across all 10 new LEGACY.* handlers
    for (const f of [
      "=LEGACY.VAR.S(12,18,)",
      "=LEGACY.VAR.P(12,18,)",
      "=LEGACY.COVARIANCE.P(A1:A4,)",
      "=LEGACY.COVARIANCE.S(A1:A4,)",
      "=LEGACY.CONFIDENCE.NORM(0.05,12,)",
      "=LEGACY.CONFIDENCE.T(0.05,12,)",
      "=LEGACY.BETA.DIST(0.6,2,5,)",
      "=LEGACY.BETA.INV(0.95,2,)",
      "=LEGACY.BINOM.DIST(4,10,0.4,)",
      "=LEGACY.BINOM.INV(10,0.4,)",
      "=LEGACY.VAR.S(TRUE,12,18)",
      "=LEGACY.VAR.P(FALSE,12,18)",
      "=LEGACY.CONFIDENCE.NORM(TRUE,12,64)",
      "=LEGACY.CONFIDENCE.T(0.05,TRUE,25)",
      "=LEGACY.BETA.DIST(TRUE,2,5,TRUE)",
      "=LEGACY.BETA.INV(TRUE,2,5)",
      "=LEGACY.BINOM.DIST(TRUE,10,0.4,FALSE)",
      "=LEGACY.BINOM.INV(10,TRUE,0.6)",
    ]) {
      expect(evaluateFormula(f, ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    }

    // Verify 1,120 / 1,120 STRICTLY UNIQUE LIVE CALC ORACLE ROWS!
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(1120);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot infoservices` end-to-end + Web Studio v9.9.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v99-"));
    try {
      const inPath = join(dir, "moodys.xlsx");
      const outXlsx = join(dir, "moodys_audit.xlsx");
      const outMemo = join(dir, "moodys_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Moodys_Ratings",
            rows: [
              ["Moody's Corporation (MCO) — Credit Ratings & Analytics ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Subscription Revenue ($M)", 4800],
              ["Ratings Issuance Revenue ($M)", 2200],
              ["Total Revenue ($M)", 7000],
              ["Recurring Revenue Mix (%)", 4800 / 7000],
              ["Retention Rate (%)", 0.94],
              ["Cost of Services ($M)", 2000],
              ["Gross Profit ($M)", 5000],
              ["Gross Margin (%)", 5000 / 7000],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "infoservices",
          inPath,
          "--client",
          "Moody's Corp",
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
      expect(readFileSync(outMemo, "utf-8")).toContain("Moody's Corp");
      const parsedXlsx = await parseXlsxBytes(readFileSync(outXlsx), "moodys_audit.xlsx");
      expect(parsedXlsx.sheets.map((s) => s.name)).toEqual(["_Crossfoot_InfoSvc_Audit", "_Crossfoot_InfoSvc_Sched"]);

      const memo = buildInfoServicesRatingsAuditMemoMarkdown(parsed, { clientName: "Moody's Corp" });
      expect(memo).toContain("Institutional B2B Information Services, Credit Ratings & Index Providers Audit Memo");

      const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
      expect(CROSSFOOT_VERSION).toMatch(/^(?:9\.9|\d{2,})\./);
      expect(html).toMatch(/Crossfoot v(?:9\.9|\d{2,})\./);
      expect(html).toContain('id="open-infoservices-btn"');
      expect(html).toContain('id="infoservices-panel"');
      expect(html).toMatch(/\((?:77|[7-9]\d) Pillars\)/);
      expect(html).not.toMatch(/\sstyle=/i);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
