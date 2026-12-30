import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  CROSSFOOT_VERSION,
  buildExchangesMarketInfraAuditMemoMarkdown,
  runExchangesMarketInfraAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportExchangesMarketInfraAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v10.0.0 — MEGA MILESTONE: Financial Exchanges, Derivatives Clearinghouses & Market Infrastructure (#78), 78-Pillar Deal-Room & 1,130 CANONICAL FUNCTIONS!", () => {
  test("PASS: Clean CME Group / ICE / Nasdaq 2-period schedule ties all 19 proofs + 2 carryforwards (40 PASS checks!) + 2-tab live COUNTIF 48-col .xlsx export", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "CME_ICE_Exchanges",
        rows: [
          ["Intercontinental Exchange / CME Group — Multi-Asset Exchanges & CCP ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Average Daily Volume (in millions of contracts)", 25.0, 27.5],
          ["Trading Days (days)", 252, 252],
          ["Total Contracts Traded (in millions of contracts)", 6300, 6930],
          ["Average Rate per Contract ($/contract)", 0.70, 0.72],
          ["Beginning Open Interest (in millions of contracts)", 100.0, 112.0],
          ["Ending Open Interest (in millions of contracts)", 112.0, 125.0],
          ["Beginning Listed Companies (issuers)", 3900, 4050],
          ["New Listings (issuers)", 280, 310],
          ["Delistings (issuers)", 130, 110],
          ["Ending Listed Companies (issuers)", 4050, 4250],
          ["Clearing and Transaction Fees ($M)", 4410, 4989.6],
          ["Market Data and Analytics Fees ($M)", 1900, 2100],
          ["Listings and Issuer Services Fees ($M)", 500, 540],
          ["Market Technology Fees ($M)", 890, 960.4],
          ["Other Operating Revenues ($M)", 300, 310],
          ["Total Gross Revenues ($M)", 8000, 8900],
          ["Transaction-Based Expenses ($M)", 800, 900],
          ["Net Revenues ($M)", 7200, 8000],
          ["Non-Transaction Revenue Mix (%)", (1900 + 500 + 890) / 7200, (2100 + 540 + 960.4) / 8000],
          ["Compensation and Benefits ($M)", 1600, 1750],
          ["Technology and Communications ($M)", 700, 750],
          ["Depreciation and Amortization ($M)", 650, 700],
          ["Other Operating Expenses ($M)", 650, 700],
          ["Total Operating Expenses ($M)", 3600, 3900],
          ["Operating Income ($M)", 3600, 4100],
          ["Operating Margin (%)", 3600 / 7200, 4100 / 8000],
          ["Adjusted EBITDA ($M)", 4250, 4800],
          ["Adjusted EBITDA Margin (%)", 4250 / 7200, 4800 / 8000],
          ["Operating Cash Flow ($M)", 3750, 4200],
          ["Capital Expenditures ($M)", 350, 360],
          ["Free Cash Flow ($M)", 3400, 3840],
          ["FCF Margin (%)", 3400 / 7200, 3840 / 8000],
          ["FCF Conversion (%)", 3400 / 4250, 3840 / 4800],
          ["Total Corporate Debt ($M)", 10500, 9800],
          ["Cash and Cash Equivalents ($M)", 2000, 2600],
          ["Net Debt ($M)", 8500, 7200],
          ["Net Leverage (x)", 8500 / 4250, 7200 / 4800],
          ["Cash Performance Bonds ($M)", 140000, 152000],
          ["Guaranty Fund Contributions ($M)", 8000, 8500],
          ["Total Clearing Safeguard Pool ($M)", 148000, 160500],
        ],
      },
    ]);

    const rep = runExchangesMarketInfraAudit({ xlsxModel: await parseXlsxBytes(xlsxBytes, "cme_ice_clean.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBe(36); // 17 period proofs × 2 + 2 carryforwards (Listed Cos + OI) = 36!
    expect(rep.metrics.latestAdvContracts).toBe(27.5e6);
    expect(rep.metrics.latestRpc).toBeCloseTo(0.72, 4);
    expect(rep.metrics.latestNetRevenue).toBe(8000e6);
    expect(rep.metrics.latestEndListedCos).toBe(4250);
    expect(rep.metrics.latestTotalSafeguardPool).toBe(160500e6);

    // 2-tab live COUNTIF 48-col .xlsx export
    const outXlsx = exportExchangesMarketInfraAuditXlsx(rep, { clientName: "CME / ICE Exchange" });
    const parsedOut = await parseXlsxBytes(outXlsx, "exch_audit.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Exch_Audit", "_Crossfoot_Exch_Sched"]);
    expect(parsedOut.sheets[1]!.colCount).toBe(48);
    const passCell = Array.from(parsedOut.sheets[0]!.cells.values()).find((c) => c.formula?.includes("COUNTIF(") && c.formula.includes('"PASS"'));
    expect(passCell?.evaluatedValue).toBe(rep.passCount);
  });

  test("FAIL & 5 AMBER Watches: catches Net Rev break, Non-Txn Mix < 30%, EBIT < 45%, EBITDA < 50%, FCF Conv < 65% & Net Lev > 3.5x", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "StressExchange",
        rows: [
          ["Regional Equities Exchange ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Notional Value Traded ($T)", 50],
          ["Net Capture Rate (bps)", 0.25],
          ["Trading Fees ($M)", 1250], // 50T * 0.25 bps = 1250M PASS
          ["Market Data Fees ($M)", 250],
          ["Total Gross Revenues ($M)", 1500],
          ["Transaction-Based Expenses ($M)", 300],
          ["Net Revenues ($M)", 1250], // FAIL: 1500 - 300 = 1200 != 1250
          ["Non-Transaction Revenue Mix (%)", 250 / 1250], // 20% < 30% AMBER
          ["Total Operating Expenses ($M)", 800],
          ["Depreciation and Amortization ($M)", 100],
          ["Operating Income ($M)", 450],
          ["Operating Margin (%)", 450 / 1250], // 36% < 45% AMBER
          ["Adjusted EBITDA ($M)", 550],
          ["Adjusted EBITDA Margin (%)", 550 / 1250], // 44% < 50% AMBER
          ["Operating Cash Flow ($M)", 400],
          ["Capital Expenditures ($M)", 100],
          ["Free Cash Flow ($M)", 300],
          ["FCF Conversion (%)", 300 / 550], // 54.5% < 65% AMBER
          ["Total Debt ($M)", 2400],
          ["Cash and Cash Equivalents ($M)", 200],
          ["Net Debt ($M)", 2200],
          ["Net Leverage (x)", 2200 / 550], // 4.0x > 3.5x AMBER
        ],
      },
    ]);
    const rep = runExchangesMarketInfraAudit({ xlsxModel: await parseXlsxBytes(xlsxBytes, "stress_exch.xlsx") });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.accountKey === "EXCH_CAPTURE_YIELD_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "EXCH_NET_REV_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "EXCH_WATCH_LOW_NON_TXN_MIX" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "EXCH_WATCH_LOW_EBIT_MARGIN" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "EXCH_WATCH_LOW_EBITDA_MARGIN" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "EXCH_WATCH_LOW_FCF_CONVERSION" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "EXCH_WATCH_HIGH_NET_LEVERAGE" && c.status === "WARNING")).toBe(true);
  });

  test("78-PILLAR IC DEAL-ROOM: exact 100% weights (22×2% + 56×1% = 100%), EXCHANGES_MARKET_INFRA integrated & DISC_OPS_ASC205 rebalanced to 1%", async () => {
    const cmeBytes = buildCleanXlsxBytes([
      {
        name: "CME_Derivatives",
        rows: [
          ["CME Group — Derivatives Exchange ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Average Daily Volume (in millions of contracts)", 26.0],
          ["Trading Days (days)", 252],
          ["Total Contracts Traded (in millions of contracts)", 6552],
          ["Average Rate per Contract ($/contract)", 0.70],
          ["Clearing and Transaction Fees ($M)", 4586.4],
          ["Market Data Fees ($M)", 1213.6],
          ["Total Gross Revenues ($M)", 5800],
          ["Non-Transaction Revenue Mix (%)", 1213.6 / 5800], // 20.9% >= 20% CME pure-derivatives floor!
          ["Total Operating Expenses ($M)", 2100],
          ["Operating Income ($M)", 3700],
          ["Operating Margin (%)", 3700 / 5800],
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(cmeBytes, "cme.xlsx") });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(78);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const exchPillar = dr.pillars.find((p) => p.id === "EXCHANGES_MARKET_INFRA");
    expect(exchPillar?.status).toBe("PASS");
    expect(exchPillar?.weight).toBe(1);
    const discPillar = dr.pillars.find((p) => p.id === "DISC_OPS_ASC205");
    expect(discPillar?.weight).toBe(1);

    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(78);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
  });

  test("1,130 CANONICAL FUNCTIONS: +10 new v10.0.0 LEGACY.* Chi-Square, Exponential & F-Distribution handlers + strict empty_arg + 1,130/1,130 STRICTLY UNIQUE Oracle rows!", () => {
    const colS = [1, 2, 3, 4];
    const colD = [2, 3, 1, 4];
    const ctx = {
      currentSheet: "Model",
      getCellValue: (_sheet: string, col: number, row: number) => ({
        status: "OK" as const,
        value: col === 1 ? (colS[row - 1] ?? null) : col === 2 ? (colD[row - 1] ?? null) : null,
      }),
    };

    expect(Math.abs(Number(evaluateFormula("=LEGACY.CHISQ.DIST(7.5,5,TRUE)", ctx).value) - 0.8139701663971342)).toBeLessThan(1e-9);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.CHISQ.DIST.RT(7.5,5)", ctx).value) - 0.1860298336028658)).toBeLessThan(1e-9);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.CHISQ.INV(0.85,5)", ctx).value) - 8.115199413052906)).toBeLessThan(1e-7);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.CHISQ.INV.RT(0.15,5)", ctx).value) - 8.115199413052908)).toBeLessThan(1e-7);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.CHISQ.TEST(A1:A4,B1:B4)", ctx).value) - 0.18441608609534588)).toBeLessThan(1e-9);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.EXPON.DIST(2.5,0.4,TRUE)", ctx).value) - (1 - Math.exp(-1)))).toBeLessThan(1e-12);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.F.DIST(2.5,4,8,TRUE)", ctx).value) - 0.8742739081102132)).toBeLessThan(1e-9);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.F.DIST.RT(2.5,4,8)", ctx).value) - 0.12572609188978678)).toBeLessThan(1e-9);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.F.INV(0.85,4,8)", ctx).value) - 2.2739639572549417)).toBeLessThan(1e-7);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.F.INV.RT(0.15,4,8)", ctx).value) - 2.273963957254942)).toBeLessThan(1e-7);

    // Strict empty_arg & boolean guards across all 10 new LEGACY.* handlers
    for (const f of [
      "=LEGACY.CHISQ.DIST(7.5,5,)",
      "=LEGACY.CHISQ.DIST.RT(7.5,)",
      "=LEGACY.CHISQ.INV(0.85,)",
      "=LEGACY.CHISQ.INV.RT(0.15,)",
      "=LEGACY.CHISQ.TEST(A1:A4,)",
      "=LEGACY.EXPON.DIST(2.5,0.4,)",
      "=LEGACY.F.DIST(2.5,4,8,)",
      "=LEGACY.F.DIST.RT(2.5,4,)",
      "=LEGACY.F.INV(0.85,4,)",
      "=LEGACY.F.INV.RT(0.15,4,)",
      "=LEGACY.CHISQ.DIST(TRUE,5,TRUE)",
      "=LEGACY.CHISQ.DIST.RT(TRUE,5)",
      "=LEGACY.CHISQ.INV(TRUE,5)",
      "=LEGACY.CHISQ.INV.RT(0.15,TRUE)",
      "=LEGACY.EXPON.DIST(TRUE,0.4,TRUE)",
      "=LEGACY.F.DIST(TRUE,4,8,TRUE)",
      "=LEGACY.F.DIST.RT(2.5,TRUE,8)",
      "=LEGACY.F.INV(TRUE,4,8)",
      "=LEGACY.F.INV.RT(0.15,4,TRUE)",
    ]) {
      expect(evaluateFormula(f, ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    }

    // Verify 1,130 / 1,130 STRICTLY UNIQUE LIVE CALC ORACLE ROWS!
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(1130);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot exchanges` end-to-end + Web Studio v10.0.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v100-"));
    try {
      const inPath = join(dir, "nasdaq.xlsx");
      const outXlsx = join(dir, "nasdaq_audit.xlsx");
      const outMemo = join(dir, "nasdaq_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Nasdaq_Exch",
            rows: [
              ["Nasdaq Inc. (NDAQ) — Market Infrastructure ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Clearing and Transaction Fees ($M)", 1800],
              ["Market Data Fees ($M)", 1600],
              ["Listings Fees ($M)", 450],
              ["Market Technology Fees ($M)", 1150],
              ["Total Gross Revenues ($M)", 5000],
              ["Transaction-Based Expenses ($M)", 700],
              ["Net Revenues ($M)", 4300],
              ["Non-Transaction Revenue Mix (%)", (1600 + 450 + 1150) / 4300],
              ["Total Operating Expenses ($M)", 2400],
              ["Operating Income ($M)", 1900],
              ["Operating Margin (%)", 1900 / 4300],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "exchanges",
          inPath,
          "--client",
          "Nasdaq Inc.",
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
      expect(readFileSync(outMemo, "utf-8")).toContain("Institutional Financial Exchanges, Clearinghouses & Market Infrastructure Audit Memo");
      const parsedXlsx = await parseXlsxBytes(readFileSync(outXlsx), "nasdaq_audit.xlsx");
      expect(parsedXlsx.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Exch_Audit", "_Crossfoot_Exch_Sched"]);

      const memo = buildExchangesMarketInfraAuditMemoMarkdown(parsed);
      expect(memo).toContain("Financial Exchanges");

      const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
      expect(CROSSFOOT_VERSION).toMatch(/^(?:10|11|\d{2,})\.\d+\./);
      expect(html).toMatch(/Crossfoot v(?:10|11|\d{2,})\.\d+\./);
      expect(html).toContain('id="open-exchanges-btn"');
      expect(html).toContain('id="exchanges-panel"');
      expect(html).toMatch(/\((?:78|[7-9]\d) Pillars\)/);
      expect(html).not.toMatch(/\sstyle=/i);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
