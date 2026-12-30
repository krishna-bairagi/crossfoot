import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "fs";
import { tmpdir } from "os";
import { join } from "path";
import { spawnSync } from "child_process";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportWealthBrokerageAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import {
  buildWealthBrokerageAuditMemoMarkdown,
  CROSSFOOT_VERSION,
  runExecutiveDiligenceSuite,
  runWealthBrokerageAudit,
} from "../../packages/core/src/index.ts";

describe("Crossfoot v7.9.0 — Commercial Engine #57 Institutional Asset & Wealth Management, Private Banking & Brokerage + 57-Pillar Deal-Room + 920 Canonical Functions", () => {
  test("Institutional Wealth/Asset Management (BlackRock/Morgan Stanley/Schwab/IBKR): 2-period PASS across all 12 proofs (mixed $B AUM & $M P&L) + Breaks + 5 AMBER Watches", async () => {
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "MS_Schwab_Wealth_Model",
        rows: [
          ["Morgan Stanley Wealth & Schwab Brokerage Model ($ in millions, AUM in billions, DARTs in thousands)"],
          ["Metric", "FY 2024", "FY 2025"],
          // AUM Rollforward ($ in billions!)
          ["Beginning AUM", 4000, 4600], // $4.0T -> $4.6T
          ["Net New Assets", 200, 276], // 5.0% -> 6.0% NNA growth
          ["Market Appreciation", 450, 524],
          ["FX Impact on AUM", -50, 0],
          ["Ending AUM", 4600, 5400], // 4000+200+450-50=4600, 4600+276+524=5400
          ["Fee-Based AUM", 2300, 2970], // 50% -> 55% fee-based mix
          ["Fee-Based AUM Mix (%)", 0.5, 0.55],
          ["Organic NNA Growth Rate (%)", 0.05, 0.06],
          // Advisory Fees ($M) & Effective Fee Rate (bps)
          ["Advisory Fees", 15050, 18000], // Avg AUM 4.3T -> 15.05B/4.3T = 35.0 bps; Avg AUM 5.0T -> 18B/5T = 36.0 bps
          ["Effective Advisory Fee Rate (bps)", 35.0, 36.0],
          // Client Cash Sweep & Margin Lending ($M)
          ["Client Cash Sweep Balances", 200000, 220000], // $200B, $220B (>2.5% of AUM!)
          ["Client Cash Sweep NII", 6000, 6600],
          ["Client Cash Sweep Yield (%)", 0.03, 0.03],
          ["Margin Loan Receivables", 50000, 60000],
          ["Margin Loan Interest Income", 3000, 3900],
          ["Margin Loan Yield (%)", 0.06, 0.065],
          // Brokerage DARTs (in thousands) & Trading Revenue ($M)
          ["DARTs", 2000, 2500], // 2.0M, 2.5M trades/day
          ["Trading Days", 252, 252],
          ["Revenue per Trade", 4.0, 4.0], // 2M*252*4 = $2016M, 2.5M*252*4 = $2520M
          ["Trading and Commission Revenue", 2016, 2520],
          // Wealth P&L ($M)
          ["Total Net Interest Income", 9000, 10500],
          ["Other Fee Revenue", 934, 980],
          ["Total Wealth Management Revenue", 27000, 32000], // 15050+9000+2016+934=27000, 18000+10500+2520+980=32000
          ["Advisor Compensation Expense", 14850, 17280],
          ["Advisor Compensation Ratio (%)", 0.55, 0.54],
          ["Total Operating Expenses", 19440, 22400],
          ["Pre-Tax Operating Income", 7560, 9600],
          ["Pre-Tax Operating Margin (%)", 0.28, 0.3],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(cleanBytes, "ms_schwab.xlsx");
    const r = runWealthBrokerageAudit({ xlsxModel: wb });
    expect(r.overallStatus).toBe("PASS");
    expect(r.failCount).toBe(0);
    expect(r.warningCount).toBe(0);
    // 11 per-period proofs × 2 periods + 1 AUM carryforward proof = 23 PASS!
    expect(r.passCount).toBe(23);
    expect(r.metrics.latestEndAum).toBe(5_400_000_000_000);
    expect(r.metrics.latestEffectiveFeeBps).toBeCloseTo(36.0, 2);
    expect(r.metrics.latestNnaGrowthPct).toBeCloseTo(0.06, 4);
    expect(r.metrics.latestCompRatioPct).toBeCloseTo(0.54, 4);
    expect(r.metrics.latestPreTaxMarginPct).toBeCloseTo(0.3, 4);

    // Export 2-tab live =COUNTIF .xlsx and verify reload
    const outXlsx = exportWealthBrokerageAuditXlsx(r, { clientName: "Morgan Stanley Wealth" });
    const parsedOut = await parseXlsxBytes(outXlsx, "wm_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Wealth_Audit", "_Crossfoot_Wealth_Sched"]);
    expect(parsedOut.sheets[0]!.cells.get("B6")?.evaluatedValue).toBe(23);

    // Stress test: break + all 5 independent AMBER Risk Watches
    const stressedBytes = buildCleanXlsxBytes([
      {
        name: "Stressed_Wealth",
        rows: [
          ["Stressed Asset Manager ($ in millions, AUM in billions)"],
          ["Metric", "FY 2025"],
          ["Beginning AUM", 1000],
          ["Net New Assets", -50], // WATCH_NET_OUTFLOWS!
          ["Market Appreciation", 80],
          ["Ending AUM", 1100], // BREAK: expected 1030!
          ["Advisory Fees", 2000], // 2B / 1.05T = 19.0 bps < 25 bps WATCH_FEE_COMPRESSION!
          ["Effective Advisory Fee Rate (bps)", 19.0],
          ["Client Cash Sweep Balances", 15000], // $15B / $1,100B = 1.36% < 2.5% WATCH_LOW_CASH_SWEEP!
          ["Total Wealth Management Revenue", 3000],
          ["Advisor Compensation Expense", 1950],
          ["Advisor Compensation Ratio (%)", 0.65], // > 60% WATCH_HIGH_COMP_RATIO!
          ["Pre-Tax Operating Income", 450],
          ["Pre-Tax Operating Margin (%)", 0.15], // < 20% WATCH_LOW_PRETAX_MARGIN!
        ],
      },
    ]);
    const rStress = runWealthBrokerageAudit({ xlsxModel: await parseXlsxBytes(stressedBytes, "stress_wm.xlsx") });
    expect(rStress.overallStatus).toBe("FAIL");
    expect(rStress.checks.some((c) => c.accountKey === "WM_AUM_ROLLFORWARD_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "WM_WATCH_NET_OUTFLOWS" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "WM_WATCH_FEE_COMPRESSION" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "WM_WATCH_HIGH_COMP_RATIO" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "WM_WATCH_LOW_PRETAX_MARGIN" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "WM_WATCH_LOW_CASH_SWEEP" && c.status === "WARNING")).toBe(true);
  });

  test("57-Pillar IC Deal-Room Exact 100% Weights (43×2% + 14×1% = 100%) + Non-Wealth Bank/PE Fund Rejection", async () => {
    const ubsBytes = buildCleanXlsxBytes([
      {
        name: "UBS_Wealth_CHF",
        rows: [
          ["UBS Global Wealth Management (CHF in billions)"],
          ["Metric", "FY 2025"],
          ["Beginning AUM", 3800],
          ["Net New Assets", 120],
          ["Market Appreciation", 180],
          ["Ending AUM", 4100],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(ubsBytes, "ubs.xlsx");
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(57);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const wmPillar = dr.pillars.find((p) => p.id === "WEALTH_BROKERAGE");
    expect(wmPillar?.status).toBe("PASS");
    expect(wmPillar?.weight).toBe(1);
    const fxPillar = dr.pillars.find((p) => p.id === "FX_TRANSLATION");
    expect(fxPillar?.weight).toBe(1);

    // Empty Deal-Room also sums to 100% exact across all pillars
    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(57);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);

    // Non-Wealth Commercial Bank (Basel III CET1) & PE Fund (ASC 946 TVPI/DPI) MUST be rejected!
    const bankBytes = buildCleanXlsxBytes([
      {
        name: "JPM_Basel3",
        rows: [
          ["JPMorgan Basel III Bank Capital ($ in millions)"],
          ["Metric", "FY 2025"],
          ["CET1 Capital", 250000],
          ["Risk-Weighted Assets (RWA)", 1700000],
          ["Total Revenue", 160000],
        ],
      },
    ]);
    expect(runWealthBrokerageAudit({ xlsxModel: await parseXlsxBytes(bankBytes, "bank.xlsx") }).overallStatus).toBe("INCOMPLETE");

    const peBytes = buildCleanXlsxBytes([
      {
        name: "PE_Fund_NAV",
        rows: [
          ["ASC 946 Buyout Fund IV NAV & TVPI ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Ending AUM", 5000],
          ["TVPI", 2.1],
          ["DPI", 0.9],
        ],
      },
    ]);
    expect(runWealthBrokerageAudit({ xlsxModel: await parseXlsxBytes(peBytes, "pe.xlsx") }).overallStatus).toBe("INCOMPLETE");
  });

  test("920 Canonical Functions: 10 new v7.9.0 LEGACY.* Bond Valuation, Duration & T-Bill handlers + ARRAYFORMULA + strict empty_arg/boolean + 920/920 unique Oracle rows", () => {
    const ctx = {
      currentSheet: "S",
      getCellValue: () => ({ status: "OK" as const, value: null }),
    };
    expect(Number(evaluateFormula("=LEGACY.PRICE(DATE(2026,2,15),DATE(2031,2,15),0.05,0.06,100,2,0)", ctx).value)).toBeCloseTo(
      95.73489858161209,
      8,
    );
    expect(Number(evaluateFormula("=LEGACY.YIELD(DATE(2026,2,15),DATE(2031,2,15),0.05,95.7349,100,2,0)", ctx).value)).toBeCloseTo(
      0.06,
      6,
    );
    expect(Number(evaluateFormula("=LEGACY.YIELDDISC(DATE(2026,2,15),DATE(2026,8,15),97.5,100,3)", ctx).value)).toBeCloseTo(
      ((100 - 97.5) / 97.5) / (181 / 365),
      8,
    );
    expect(
      Number(evaluateFormula("=LEGACY.PRICEMAT(DATE(2026,2,15),DATE(2026,8,15),DATE(2025,8,15),0.05,0.045,3)", ctx).value),
    ).toBeCloseTo((100 + 100 * 0.05) / (1 + 0.045 * (181 / 365)) - 100 * 0.05 * (184 / 365), 8);
    expect(
      Number(evaluateFormula("=LEGACY.YIELDMAT(DATE(2026,2,15),DATE(2026,8,15),DATE(2025,8,15),0.05,100.24,3)", ctx).value),
    ).toBeCloseTo(((1 + 0.05) / (100.24 / 100 + 0.05 * (184 / 365)) - 1) / (181 / 365), 8);
    expect(Number(evaluateFormula("=LEGACY.DURATION(DATE(2026,2,15),DATE(2031,2,15),0.05,0.06,2,0)", ctx).value)).toBeCloseTo(
      4.4716786075812625,
      8,
    );
    expect(Number(evaluateFormula("=LEGACY.MDURATION(DATE(2026,2,15),DATE(2031,2,15),0.05,0.06,2,0)", ctx).value)).toBeCloseTo(
      4.4716786075812625 / 1.03,
      8,
    );
    expect(Number(evaluateFormula("=LEGACY.TBILLPRICE(DATE(2026,2,15),DATE(2026,8,15),0.045)", ctx).value)).toBeCloseTo(
      100 * (1 - (0.045 * 181) / 360),
      8,
    );
    expect(Number(evaluateFormula("=LEGACY.TBILLYIELD(DATE(2026,2,15),DATE(2026,8,15),97.7375)", ctx).value)).toBeCloseTo(
      ((100 - 97.7375) / 97.7375) * (360 / 181),
      8,
    );
    expect(Number(evaluateFormula("=LEGACY.TBILLEQ(DATE(2026,2,15),DATE(2026,8,15),0.045)", ctx).value)).toBeCloseTo(
      (365 * 0.045) / (360 - 0.045 * 181),
      8,
    );

    // Uniform empty_arg, boolean guards & ARRAYFORMULA broadcast (up to 7 args!)
    expect(evaluateFormula("=LEGACY.PRICE(,DATE(2031,2,15),0.05,0.06,100,2,0)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=PRICE(DATE(2026,2,15),DATE(2031,2,15),TRUE,0.06,100,2,0)", ctx)).toEqual({
      status: "ERROR",
      errorCode: "#VALUE!",
    });
    expect(evaluateFormula("=LEGACY.DURATION(DATE(2026,2,15),DATE(2031,2,15),0.05,TRUE,2,0)", ctx)).toEqual({
      status: "ERROR",
      errorCode: "#VALUE!",
    });
    expect(evaluateFormula("=LEGACY.TBILLPRICE(DATE(2026,2,15),DATE(2026,8,15),)", ctx)).toEqual({
      status: "ERROR",
      errorCode: "#VALUE!",
    });
    expect(
      Number(
        evaluateFormula(
          "=INDEX(ARRAYFORMULA(LEGACY.PRICE(DATE(2026,2,15),DATE(2031,2,15),0.05,VSTACK(0.05,0.06),100,2,0)),2,1)",
          ctx,
        ).value,
      ),
    ).toBeCloseTo(95.73489858161209, 8);
    expect(
      Number(evaluateFormula("=INDEX(ARRAYFORMULA(LEGACY.TBILLPRICE(DATE(2026,2,15),DATE(2026,8,15),VSTACK(0.04,0.045))),2,1)", ctx).value),
    ).toBeCloseTo(100 * (1 - (0.045 * 181) / 360), 8);

    // Verify 920/920 strictly unique Live Calc Oracle rows!!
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(920);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot wealth` end-to-end + Web Studio v7.9.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v79-"));
    try {
      const inPath = join(dir, "blk.xlsx");
      const outXlsx = join(dir, "blk_audit.xlsx");
      const outMemo = join(dir, "blk_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "BlackRock_AUM",
            rows: [
              ["BlackRock Asset Management ($ in billions)"],
              ["Metric", "FY 2025"],
              ["Beginning AUM", 10000],
              ["Net New Assets", 500],
              ["Market Appreciation", 1000],
              ["Ending AUM", 11500],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "wealth",
          inPath,
          "--client",
          "BlackRock Inc.",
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
      expect(parsed.passCount).toBe(1);
      expect(readFileSync(outMemo, "utf8")).toContain("Crossfoot Institutional Asset & Wealth Management, Private Banking & Brokerage Audit Memo");
      expect(readFileSync(outMemo, "utf8")).toContain("BlackRock Inc.");
      expect(buildWealthBrokerageAuditMemoMarkdown(parsed, { clientName: "BlackRock Inc." })).toContain("BlackRock Inc.");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }

    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[7-9]|\d{2,})\./);
    expect(html).toContain('id="open-wealth-btn"');
    expect(html).toContain('id="wealth-panel"');
    expect(html).toMatch(/(?:5[7-9]|[6-9]\d) Pillars/);
    expect(html).not.toMatch(/\sstyle=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\b|\.outerHTML\b/);
  });
});
