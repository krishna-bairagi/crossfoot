import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  CROSSFOOT_VERSION,
  renderLiquidityRunwayMarkdown,
  runLiquidityRunwayAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportLiquidityRunwayAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v12.5.0 — Institutional 13-Week Direct Cash Flow (TWCF), Liquidity Runway & ASC 205-40 Stress Engine + 1,380 CANONICAL FNS!", () => {
  test("PASS: Clean 13-Week Direct Cash Flow (W1..W13) ties rollforward, carryforward, receipts/disbursements, ABL availability, covenants & survives -15%/-25% stress + 2-tab live COUNTIF 22-col .xlsx", async () => {
    const weeks = Array.from({ length: 13 }, (_, i) => `W${i + 1}`);
    const beg: number[] = [];
    const end: number[] = [];
    let c = 120;
    for (let i = 0; i < 13; i++) {
      beg.push(c);
      c = c + 40 - 34; // +6M/wk cash-generative
      end.push(c);
    }

    const rawBytes = buildCleanXlsxBytes([
      {
        name: "13W_Cash_Flow",
        rows: [
          ["Fortress Industrial Corp — 13-Week Direct Cash Flow ($ in millions)"],
          ["Line Item", ...weeks],
          ["Beginning Cash", ...beg],
          ["Customer Collections", ...weeks.map(() => 35)],
          ["Other Receipts", ...weeks.map(() => 5)],
          ["Total Operating Receipts", ...weeks.map(() => 40)],
          ["Payroll & Benefits", ...weeks.map(() => 18)],
          ["Vendor Payments", ...weeks.map(() => 12)],
          ["Rent & Utilities", ...weeks.map(() => 4)],
          ["Total Operating Disbursements", ...weeks.map(() => 34)],
          ["Ending Cash", ...end],
          ["Revolver Commitment", ...weeks.map(() => 100)],
          ["Borrowing Base", ...weeks.map(() => 90)],
          ["Revolver Drawn", ...weeks.map(() => 20)],
          ["Letters of Credit", ...weeks.map(() => 5)],
          ["Revolver Availability", ...weeks.map(() => 65)], // min(100,90) - 20 - 5 = 65
          ["Total Liquidity", ...end.map((e) => e + 65)],
          ["Minimum Cash Covenant", ...weeks.map(() => 50)],
          ["Minimum Liquidity Covenant", ...weeks.map(() => 100)],
          ["Past-Due AP", ...weeks.map(() => 8)], // < 5% of liquidity
        ],
      },
    ]);

    const rep = runLiquidityRunwayAudit({ xlsxModel: await parseXlsxBytes(rawBytes, "fortress_13w.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.metrics.cadence).toBe("WEEKLY");
    expect(rep.metrics.periodCount).toBe(13);
    expect(rep.metrics.liquidityScore).toBe(100);
    expect(rep.metrics.liquidityGrade).toBe("A+");
    expect(rep.metrics.goingConcernRisk).toBe("LOW");
    expect(rep.metrics.impliedRunwayPeriods).toBe(Number.POSITIVE_INFINITY);
    expect(rep.metrics.minEndingCash).toBe(126_000_000);
    expect(rep.metrics.minTotalLiquidity).toBe(191_000_000);

    const md = renderLiquidityRunwayMarkdown(rep, { clientName: "Fortress Industrial", preparedBy: "KB" });
    expect(md).toContain("Fortress Industrial");
    expect(md).toContain("Cash-Generative");

    const outXlsx = exportLiquidityRunwayAuditXlsx(rep, { clientName: "Fortress Industrial" });
    const parsedOut = await parseXlsxBytes(outXlsx, "13w_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_13W_Audit", "_Crossfoot_13W_Sched"]);
    const formulas = [...parsedOut.sheets[0]!.cells.values()].map((cl) => cl.formula ?? "");
    expect(formulas.some((f) => f.includes("COUNTA("))).toBe(true);
    expect(formulas.some((f) => f.includes('COUNTIF(') && f.includes('"PASS"'))).toBe(true);
    const totalCell = [...parsedOut.sheets[0]!.cells.values()].find((cl) => cl.formula?.includes("COUNTA("));
    expect(totalCell?.evaluatedValue).toBe(rep.checks.length);
    const schedHeaders = [...parsedOut.sheets[1]!.cells.values()].filter((cl) => cl.row === 1).map((cl) => String(cl.cachedValue ?? ""));
    expect(schedHeaders.length).toBe(25);
    expect(schedHeaders).toContain("Min Cash Covenant");
    expect(schedHeaders).toContain("Stress -15% Liquidity");
  });

  test("FAIL: Catches Rollforward Break, Carryforward Break, ABL Availability Break, Min Cash Breach, Zero-Cash Week, -15% Stress Breach & AP Overhang", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "Distressed_13W",
        rows: [
          ["Distressed Retail Co — 13-Week Liquidity ($ in millions)"],
          ["Metric", "W1", "W2", "W3", "W4", "W5", "W6"],
          ["Beginning Cash", 30, 20, 15, 2, -8, -18], // W3 Beg (15) != W2 End (12) carryforward break!
          ["Customer Collections", 20, 20, 20, 20, 20, 20],
          ["Total Operating Receipts", 22, 20, 20, 20, 20, 20], // W1 receipts foot break (22 vs 20)!
          ["Payroll", 18, 18, 18, 18, 18, 18],
          ["Vendor Payments", 14, 14, 14, 14, 14, 14],
          ["Total Operating Disbursements", 32, 32, 32, 30, 30, 30], // W4 disb foot break (30 vs 32)!
          ["Ending Cash", 20, 12, 2, -8, -18, -28], // W2 bridge break (20+20-32=8 vs 12) + W4 negative cash!
          ["Revolver Commitment", 50, 50, 50, 50, 50, 50],
          ["Borrowing Base", 40, 40, 40, 40, 40, 40],
          ["Revolver Drawn", 35, 35, 35, 35, 35, 35],
          ["Letters of Credit", 3, 3, 3, 3, 3, 3],
          ["Revolver Availability", 10, 2, 2, 2, 2, 2], // W1 overstated (should be 40-35-3 = 2, reported 10!)
          ["Total Liquidity", 30, 14, 4, -6, -16, -26],
          ["Minimum Cash Covenant", 15, 15, 15, 15, 15, 15],
          ["Past-Due AP", 20, 22, 25, 28, 30, 32], // Massive vendor stretch overhang!
        ],
      },
    ]);

    const rep = runLiquidityRunwayAudit({ xlsxModel: await parseXlsxBytes(rawBytes, "distressed_13w.xlsx") });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.metrics.goingConcernRisk).toBe("CRITICAL");
    expect(rep.metrics.zeroCashPeriod).toBe("W4");
    expect(rep.metrics.covenantBreachCount).toBeGreaterThanOrEqual(4);
    expect(rep.checks.some((c) => c.kind === "LIQ_RECEIPTS_FOOT" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "LIQ_DISBURSEMENTS_FOOT" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "LIQ_CASH_ROLLFORWARD" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "LIQ_REVOLVER_AVAILABILITY" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "LIQ_MIN_CASH_COVENANT" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "LIQ_ZERO_CASH_RUNWAY" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "LIQ_STRESS_GOING_CONCERN" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "LIQ_AP_OVERHANG_STRETCH" && c.status === "FAIL")).toBe(true);
  });

  test("1,380 CANONICAL FUNCTIONS: +10 new v12.5.0 ODF/Calc *_ADD statistical handlers + strict guards + 1,380/1,380 STRICTLY UNIQUE Live Calc Oracle rows!", () => {
    const ctx: EvalContext = {
      currentSheet: "S1",
      getCellValue: (_sh, c, r) => {
        const g: Record<string, number> = {
          "1,1": 1200, "1,2": 850, "1,3": 950,
          "2,1": 2, "2,2": 3, "2,3": 1,
        };
        return { status: "OK", value: g[`${c},${r}`] ?? null };
      },
    };

    expect(Number(evaluateFormula("=AVEDEV_ADD(12,18,24,30,46)", ctx).value)).toBeCloseTo(9.6, 10);
    expect(Number(evaluateFormula("=DEVSQ_ADD(12,18,24,30,46)", ctx).value)).toBeCloseTo(680, 10);
    expect(Number(evaluateFormula("=SKEW_ADD(12,18,24,30,46)", ctx).value)).toBeGreaterThan(0.5);
    expect(Number(evaluateFormula("=KURT_ADD(12,18,24,30,46)", ctx).value)).toBeCloseTo(0.7709342560553605, 8);
    expect(evaluateFormula("=TRIMMEAN_ADD(A1:A3,0.67)", ctx).value).toBe(950);
    expect(evaluateFormula("=LARGE_ADD(A1:A3,2)", ctx).value).toBe(950);
    expect(evaluateFormula("=SMALL_ADD(A1:A3,1)", ctx).value).toBe(850);
    expect(Number(evaluateFormula("=SLOPE_ADD(A1:A3,B1:B3)", ctx).value)).toBeCloseTo(-50, 10);
    expect(Number(evaluateFormula("=INTERCEPT_ADD(A1:A3,B1:B3)", ctx).value)).toBeCloseTo(1100, 10);
    expect(Number(evaluateFormula("=RSQ_ADD(A1:A3,B1:B3)", ctx).value)).toBeCloseTo(1 / 13, 10);

    // Strict empty_arg / boolean rejection across all 10 new *_ADD functions
    expect(evaluateFormula("=AVEDEV_ADD(12,)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=DEVSQ_ADD(TRUE,5)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=SKEW_ADD(1,2,)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=KURT_ADD(1,2,3,)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=TRIMMEAN_ADD(A1:A3,)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=LARGE_ADD(A1:A3,TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=SMALL_ADD(A1:A3,)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=SLOPE_ADD(A1:A3,)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=INTERCEPT_ADD(,B1:B3)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=RSQ_ADD(A1:A3,)", ctx).errorCode).toBe("#VALUE!");

    // Verify 1,380/1,380 strictly unique formulas in tests/oracle/libreoffice_xlsx_oracle.test.ts!
    const oracleSrc = readFileSync(join(process.cwd(), "tests/oracle/libreoffice_xlsx_oracle.test.ts"), "utf-8");
    const formulaMatches = [...oracleSrc.matchAll(/\[\s*"[A-Z0-9_]+",\s*\{\s*formula:\s*(['"`])(=[\s\S]*?)\1\s*\}\s*\]/g)].map((m) => m[2]!);
    expect(formulaMatches.length).toBeGreaterThanOrEqual(1380);
    expect(new Set(formulaMatches).size).toBe(formulaMatches.length);
  });

  test("CLI `crossfoot liquidity` end-to-end + Web Studio v12.5.0 DOM & Strict CSP invariants", () => {
    expect(CROSSFOOT_VERSION).toMatch(/^1[2-9]\.\d+\.\d+$/);
    const dir = mkdtempSync(join(tmpdir(), "cf_v125_liq_"));
    try {
      const inPath = join(dir, "liq_13w.xlsx");
      const outXlsx = join(dir, "liq_out.xlsx");
      const outMd = join(dir, "liq_out.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "TWCF",
            rows: [
              ["CLI Test TWCF ($ in millions)"],
              ["Line", "W1", "W2", "W3", "W4"],
              ["Beginning Cash", 50, 55, 60, 65],
              ["Total Operating Receipts", 30, 30, 30, 30],
              ["Total Operating Disbursements", 25, 25, 25, 25],
              ["Ending Cash", 55, 60, 65, 70],
              ["Minimum Cash Covenant", 20, 20, 20, 20],
            ],
          },
        ]),
      );

      const res = spawnSync(
        "bun",
        ["run", "packages/cli/src/index.ts", "liquidity", inPath, "--out-xlsx", outXlsx, "--out-memo", outMd, "--json", "--fail-on-red"],
        { cwd: process.cwd(), encoding: "utf-8" },
      );
      expect(res.status).toBe(0);
      const parsed = JSON.parse(res.stdout);
      expect(parsed.overallStatus).toBe("PASS");
      expect(parsed.metrics.periodCount).toBe(4);
      expect(readFileSync(outMd, "utf-8")).toContain("13-Week Direct Cash Flow");
      expect(readFileSync(outXlsx).length).toBeGreaterThan(1000);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }

    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf-8");
    expect(html).toContain('id="open-liq-btn"');
    expect(html).toContain('id="liq-panel"');
    expect(html).toContain('id="liq-checks-tbody"');
    expect(html).toContain("connect-src 'none'");
    expect(html).not.toMatch(/\sstyle\s*=/i);
    const mainSrc = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf-8");
    expect(mainSrc).not.toMatch(/\.innerHTML\s*=/);
  });
});
