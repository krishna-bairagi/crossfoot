import { describe, expect, test } from "bun:test";
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  buildSbcAuditMemoMarkdown,
  computeBlackScholesCallFairValue,
  runExecutiveDiligenceSuite,
  runSbcAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportSbcAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

function makeCtx(): EvalContext {
  return {
    currentSheet: "Sheet1",
    getCellValue: () => ({ status: "OK", value: null }),
  };
}

function evalNum(formula: string): number {
  const res = evaluateFormula(formula, makeCtx());
  if (res.status !== "OK" || typeof res.value !== "number") {
    throw new Error(`Expected number for ${formula}, got ${JSON.stringify(res)}`);
  }
  return res.value;
}

function evalVal(formula: string): unknown {
  const res = evaluateFormula(formula, makeCtx());
  if (res.status !== "OK") {
    throw new Error(`Expected OK for ${formula}, got ${JSON.stringify(res)}`);
  }
  return res.value;
}

describe("Crossfoot v3.8.0 — SMASHED 500 Canonical Excel Functions (+15 New) & Commercial Engine #16 (ASC 718 / IFRS 2 SBC Audit)", () => {
  test("All 15 new ODF/Calc/Sheets/Quant functions (B, ISLEAPYEAR, DAYSINMONTH/YEAR, WEEKS/WEEKSINYEAR, MONTHS, YEARS, EASTERSUNDAY, ROT13, OPT_BS, OPT_BS_GREEKS, COLOR, TO_TEXT, TO_PURE_NUMBER)", () => {
    expect(evalNum("=B(10, 0.5, 4, 6)")).toBeCloseTo(672 / 1024, 10);
    expect(evalVal("=ISLEAPYEAR(DATE(2024,1,1))")).toBe(true);
    expect(evalVal("=ISLEAPYEAR(DATE(2025,1,1))")).toBe(false);
    expect(evalNum("=DAYSINMONTH(DATE(2024,2,10))")).toBe(29);
    expect(evalNum("=DAYSINMONTH(DATE(2025,2,10))")).toBe(28);
    expect(evalNum("=DAYSINYEAR(DATE(2024,6,1))")).toBe(366);
    expect(evalNum("=DAYSINYEAR(DATE(2025,6,1))")).toBe(365);
    expect(evalNum("=WEEKSINYEAR(DATE(2026,1,1))")).toBe(53); // 2026 starts on Thursday -> 53 ISO weeks!
    expect(evalNum("=WEEKSINYEAR(DATE(2025,1,1))")).toBe(52);
    expect(evalNum("=WEEKS(DATE(2025,1,1), DATE(2025,1,22), 0)")).toBe(3);
    expect(evalNum("=MONTHS(DATE(2024,1,15), DATE(2025,3,10), 0)")).toBe(13);
    expect(evalNum("=MONTHS(DATE(2024,1,15), DATE(2025,3,10), 1)")).toBe(14);
    expect(evalNum("=YEARS(DATE(2020,6,15), DATE(2025,6,14), 0)")).toBe(4);
    expect(evalNum("=YEARS(DATE(2020,6,15), DATE(2025,6,14), 1)")).toBe(5);
    // Easter Sunday 2025 = April 20, 2025!
    expect(evalNum("=EASTERSUNDAY(2025)")).toBe(evalNum("=DATE(2025,4,20)"));
    expect(evalNum("=ORG.OPENOFFICE.EASTERSUNDAY(2024)")).toBe(evalNum("=DATE(2024,3,31)"));
    expect(evalVal('=ROT13("Crossfoot")')).toBe("Pebffsbbg");
    expect(evalVal('=ROT13(ROT13("ASC 718"))')).toBe("ASC 718");

    // OPT_BS & OPT_BS_GREEKS: Put-Call Parity C - P = S*e^-qT - K*e^-rT & Exact Analytical Greeks!
    const callP = evalNum('=OPT_BS(100, 0.2, 0.05, 0.01, 1, 100, "c")');
    const putP = evalNum('=OPT_BS(100, 0.2, 0.05, 0.01, 1, 100, "p")');
    expect(callP - putP).toBeCloseTo(100 * Math.exp(-0.01) - 100 * Math.exp(-0.05), 10);
    const deltaC = evalNum('=OPT_BS_GREEKS(100, 0.2, 0.05, 0.01, 1, 100, "c", "d")');
    const deltaP = evalNum('=OPT_BS_GREEKS(100, 0.2, 0.05, 0.01, 1, 100, "p", "d")');
    expect(deltaC - deltaP).toBeCloseTo(Math.exp(-0.01), 10);
    expect(evalNum('=OPT_BS_GREEKS(100, 0.2, 0.05, 0.01, 1, 100, "c", "g")')).toBeGreaterThan(0);
    expect(evalNum('=OPT_BS_GREEKS(100, 0.2, 0.05, 0.01, 1, 100, "c", "e")')).toBeGreaterThan(30);
    expect(evalNum('=OPT_BS_GREEKS(100, 0.2, 0.05, 0.01, 1, 100, "c", "t")')).toBeLessThan(0);

    // COLOR, TO_TEXT, TO_PURE_NUMBER
    expect(evalNum("=COLOR(255, 128, 64)")).toBe(255 * 65536 + 128 * 256 + 64);
    expect(evalVal("=TO_TEXT(42.5)")).toBe("42.5");
    expect(evalNum('=TO_PURE_NUMBER("$1,250.50")')).toBe(1250.5);
    expect(evalNum('=TO_PURE_NUMBER("21.5%")')).toBeCloseTo(0.215, 10);
  });

  test("Commercial Engine #16: ASC 718 / IFRS 2 Stock-Based Compensation, Black-Scholes FV, Activity Rollforward, Unrecognized Comp & 16-Pillar Deal-Room + CLI", async () => {
    const bsm2024 = computeBlackScholesCallFairValue(20, 20, 6.25, 0.04, 0.55, 0)!;
    const bsm2025 = computeBlackScholesCallFairValue(25, 25, 6.25, 0.042, 0.50, 0)!;
    const totFv24 = 100_000 * bsm2024;
    const totFv25 = 120_000 * bsm2025;

    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "ASC718_SBC_Audit",
        rows: [
          ["Meridian Cloud Inc. — ASC 718 Stock-Based Compensation Schedule (USD)", ""],
          [],
          ["Line Item", "FY2024", "FY2025"],
          ["Option Activity Rollforward", "", ""],
          ["Beginning Options Outstanding", 1_000_000, 950_000],
          ["Options Granted", 100_000, 120_000],
          ["Options Exercised", -100_000, -80_000],
          ["Options Forfeited", -50_000, -40_000],
          ["Ending Options Outstanding", { formula: "=SUM(B5:B8)", cachedValue: 950_000 }, { formula: "=SUM(C5:C8)", cachedValue: 950_000 }],
          ["Options Exercisable", 600_000, 650_000],
          [],
          ["Black-Scholes Valuation Assumptions", "", ""],
          ["Grant-Date Stock Price", 20, 25],
          ["Weighted-Average Exercise Price (WAEP)", 20, 25],
          ["Expected Option Term", 6.25, 6.25],
          ["Expected Volatility", { value: 0.55, styleIdx: 2 }, { value: 0.50, styleIdx: 2 }],
          ["Risk-Free Interest Rate", { value: 0.04, styleIdx: 2 }, { value: 0.042, styleIdx: 2 }],
          ["Expected Dividend Yield", { value: 0, styleIdx: 2 }, { value: 0, styleIdx: 2 }],
          ["Grant-Date Fair Value per Option", Number(bsm2024.toFixed(4)), Number(bsm2025.toFixed(4))],
          ["Total Grant-Date Fair Value", Number(totFv24.toFixed(2)), Number(totFv25.toFixed(2))],
          ["Aggregate Intrinsic Value", 0, 0],
          [],
          ["SBC Expense Allocation", "", ""],
          ["COGS SBC", 200_000, 250_000],
          ["R&D SBC", 1_000_000, 1_200_000],
          ["S&M SBC", 500_000, 600_000],
          ["G&A SBC", 300_000, 450_000],
          ["Total SBC Expense", { formula: "=SUM(B24:B27)", cachedValue: 2_000_000 }, { formula: "=SUM(C24:C27)", cachedValue: 2_500_000 }],
          [],
          ["Unrecognized Compensation Cost Rollforward", "", ""],
          ["Beginning Unrecognized Compensation", 5_000_000, Number((5_000_000 + totFv24 - 2_000_000 - 200_000).toFixed(2))],
          ["New Grants Fair Value", Number(totFv24.toFixed(2)), Number(totFv25.toFixed(2))],
          ["Forfeited Unrecognized Comp", -200_000, -150_000],
          [
            "Ending Unrecognized Compensation",
            Number((5_000_000 + totFv24 - 2_000_000 - 200_000).toFixed(2)),
            Number((5_000_000 + totFv24 - 2_000_000 - 200_000 + totFv25 - 2_500_000 - 150_000).toFixed(2)),
          ],
        ],
      },
    ]);

    const cleanWb = await parseXlsxBytes(cleanBytes, "clean_sbc_asc718.xlsx");
    const cleanRep = runSbcAudit({ xlsxModel: cleanWb });
    expect(cleanRep.overallStatus).toBe("PASS");
    expect(cleanRep.failCount).toBe(0);
    expect(cleanRep.passCount).toBeGreaterThanOrEqual(12);
    expect(cleanRep.metrics.latestTotalSbcExpense).toBe(2_500_000);
    expect(cleanRep.metrics.latestEndingOutstanding).toBe(950_000);

    // 16+-Pillar Deal-Room integration & weights sum strictly to 100%!
    const drRep = runExecutiveDiligenceSuite({ xlsxModel: cleanWb });
    expect(drRep.pillars.length).toBeGreaterThanOrEqual(16);
    expect(drRep.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const sbcPillar = drRep.pillars.find((p) => p.id === "SBC_ASC718")!;
    expect(sbcPillar.status).toBe("PASS");
    expect(sbcPillar.score).toBe(100);

    // Export SBC Audit .xlsx & Memo Markdown
    const expBytes = exportSbcAuditXlsx(cleanRep, { clientName: "Meridian Cloud" });
    const expWb = await parseXlsxBytes(expBytes, "sbc_out.xlsx");
    expect(expWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_SBC_Audit", "_Crossfoot_SBC_Schedule"]);
    const memo = buildSbcAuditMemoMarkdown(cleanRep, { clientName: "Meridian Cloud" });
    expect(memo).toContain("ASC 718 / IFRS 2");
    expect(memo).toContain("Black-Scholes-Merton");

    // Non-SBC plain P&L exclusion
    const plainPnl = buildCleanXlsxBytes([
      {
        name: "Income_Statement",
        rows: [
          ["Line Item", "FY2025"],
          ["Revenue", 100_000_000],
          ["Stock-Based Compensation", 5_000_000],
          ["Net Income", 20_000_000],
        ],
      },
    ]);
    expect(runSbcAudit({ xlsxModel: await parseXlsxBytes(plainPnl, "plain.xlsx") }).overallStatus).toBe("INCOMPLETE");

    // Broken SBC workpaper: understated BS-M fair value, rollforward break, exercisable > outstanding, departmental break!
    const badBytes = buildCleanXlsxBytes([
      {
        name: "ASC718_Broken",
        rows: [
          ["ASC 718 Stock-Based Compensation (USD)", ""],
          ["Line Item", "FY2025"],
          ["Beginning Options Outstanding", 500_000],
          ["Options Granted", 100_000],
          ["Options Forfeited", -50_000],
          ["Ending Options Outstanding", 580_000], // Wrong! 500+100-50 = 550k!
          ["Options Exercisable", 600_000], // Impossible! Exceeds 580k outstanding!
          ["Grant-Date Stock Price", 30],
          ["Exercise Price", 20],
          ["Expected Term", 5],
          ["Expected Volatility", { value: 0.45, styleIdx: 2 }],
          ["Risk-Free Rate", { value: 0.04, styleIdx: 2 }],
          ["Grant-Date Fair Value per Option", 5.00], // Wildly understated (true BSM ≈ $17.16)!
          ["COGS SBC", 100_000],
          ["R&D SBC", 400_000],
          ["Total SBC Expense", 600_000], // Wrong! 100k + 400k = 500k!
          ["Aggregate Intrinsic Value", 1_000_000], // Violates Jensen lower bound (30-20)*580k = $5.8M!
        ],
      },
    ]);
    const badRep = runSbcAudit({ xlsxModel: await parseXlsxBytes(badBytes, "bad_sbc.xlsx") });
    expect(badRep.overallStatus).toBe("FAIL");
    expect(badRep.checks.some((c) => c.kind === "SBC_BS_FAIR_VALUE_PROOF" && c.status === "FAIL")).toBe(true);
    expect(badRep.checks.some((c) => c.kind === "SBC_GRANT_ROLLFORWARD" && c.status === "FAIL")).toBe(true);
    expect(badRep.checks.some((c) => c.kind === "SBC_EXPENSE_AMORTIZATION" && c.status === "FAIL")).toBe(true);
    expect(badRep.checks.some((c) => c.kind === "SBC_WAEP_INTRINSIC_VALUE" && c.status === "FAIL")).toBe(true);

    // CLI `crossfoot sbc` end-to-end
    const dir = mkdtempSync(join(tmpdir(), "cf-sbc-cli-"));
    try {
      const cleanPath = join(dir, "clean_sbc.xlsx");
      const badPath = join(dir, "bad_sbc.xlsx");
      const outXlsx = join(dir, "audit.xlsx");
      const outMemo = join(dir, "memo.md");
      writeFileSync(cleanPath, cleanBytes);
      writeFileSync(badPath, badBytes);

      const okCode = await runCli(["sbc", cleanPath, "--out-xlsx", outXlsx, "--out-memo", outMemo, "--fail-on-red"]);
      expect(okCode).toBe(0);
      expect(existsSync(outXlsx)).toBe(true);
      expect(existsSync(outMemo)).toBe(true);

      const failCode = await runCli(["sbc", badPath, "--fail-on-red", "--json"]);
      expect(failCode).toBe(2);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("Web Studio v3.8.0 DOM & Strict CSP Invariants (#sbc-panel, 16-pillar Deal-Room, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(import.meta.dir, "../../apps/web/public/index.html"), "utf-8");
    const mainTs = readFileSync(join(import.meta.dir, "../../apps/web/src/main.ts"), "utf-8");
    expect(html).toMatch(/Crossfoot v(?:3\.(?:8|9)|(?:[4-9]|[1-9]\d+)\.\d)\./);
    expect(html).toContain('id="open-sbc-btn"');
    expect(html).toContain('id="sbc-panel"');
    expect(html).toContain('id="sbc-summary-grid"');
    expect(html).toContain('id="sbc-checks-tbody"');
    expect(html).toMatch(/\b(?:1[6-9]|[2-9]\d)\s+Pillars\b/);
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
    expect(mainTs).toContain("recomputeAndRenderSbcPanel");
  });
});
