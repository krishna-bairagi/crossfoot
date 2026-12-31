import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  buildDealRoomMemoMarkdown,
  renderCrossPillarConsistencyMarkdown,
  runCrossPillarConsistencyAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportCrossPillarConsistencyXlsx,
  exportDealRoomAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("Red-Team Round 113 Regression Suite — RT113-01..RT113-16 (Crossfoot v12.3.0)", () => {
  test("RT113-01: Deal-Room surfaces Cross-Pillar Currency/Scale Drift as CRITICAL redFlag, lists failing rows in Memo, and exports _Crossfoot_XPillar tab in IC Binder .xlsx", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "Nuclear_USD",
        rows: [
          ["Constellation Energy — Nuclear Fleet ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Installed Nuclear Capacity (MW)", 20000],
          ["Nuclear Fleet Capacity Factor %", "95.0%"],
          ["Net Nuclear Generation (TWh)", 166.44],
          ["Realized Power Price ($/MWh)", 60.0],
          ["Nuclear Generation Revenue", 9986.4],
          ["Total Revenue", 10000.0],
        ],
      },
      {
        name: "Rail_EUR",
        rows: [
          ["VTG Rail — European Railcar Leasing (€ in millions)"],
          ["Metric", "FY 2025"],
          ["Railcar Lease Revenue", 850],
          ["Maintenance & Repair Revenue", 150],
          ["Total Revenue", 1000],
          ["Lease Revenue Mix %", "85.0%"],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(rawBytes, "mixed_ccy_deal.xlsx");
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    expect(dr.crossPillarConsistency?.currencyConflictCount).toBe(1);
    expect(dr.criticalCount).toBeGreaterThanOrEqual(1);
    expect(dr.overallVerdict).toBe("HOLD_CRITICAL_BREAKS");
    expect(dr.redFlags.some((f) => f.pillarName === "Cross-Pillar Consistency" && f.priority === "CRITICAL")).toBe(true);

    const memo = buildDealRoomMemoMarkdown(dr, { clientName: "Mixed Deal" });
    expect(memo).toContain("Cross-Pillar Consistency & Contradiction Check");
    expect(memo).toContain("Reporting Currency");
    expect(memo).toContain("EUR");

    const binderBytes = exportDealRoomAuditXlsx(dr, { clientName: "Mixed Deal" });
    const binderWb = await parseXlsxBytes(binderBytes, "ic_binder.xlsx");
    expect(binderWb.sheets.some((s) => s.name === "_Crossfoot_XPillar")).toBe(true);
  });

  test("RT113-02, RT113-03, RT113-05, RT113-06, RT113-09, RT113-10, RT113-11, RT113-12, RT113-13, RT113-14: Real core schemas, per-currency grouping, sector aliases & *Ccy, explicit materiality, 3+ currencies, EV Bridge Restricted Cash, negative decimal margin, FY25A vs FY25E & 1Q25, interestExpense", () => {
    // 1. RT113-02 & RT113-14: ASC 280 SegmentAuditReport + ASC 230 CashFlowAuditReport (reportedFcf + endUnrestrictedCash) + DebtScheduleAuditReport (totalEndingDebt + totalInterestExpense) + ValuationMultiple denominatorValue
    const coreRep = runCrossPillarConsistencyAudit({
      sourceName: "core_schemas.xlsx",
      segmentAudit: {
        overallStatus: "PASS",
        currency: "USD",
        metrics: { consolidatedRevenue: 9_000_000_000, consolidatedProfit: 2_000_000_000 },
        segments: [{ period: "1Q25" }],
      },
      cashFlowAudit: {
        overallStatus: "PASS",
        currency: "USD",
        schedule: [{ period: "Q1 2025", operatingCashFlow: 2_500_000_000, reportedFcf: 1_800_000_000, endUnrestrictedCash: 1_200_000_000 }],
      },
      debtSchedule: {
        overallStatus: "PASS",
        periodEvaluated: "FY25 Q1",
        currency: "USD",
        metrics: { totalEndingDebt: 5_000_000_000, totalInterestExpense: 300_000_000 },
      },
      nucAudit: {
        overallStatus: "PASS",
        metrics: { currency: "USD" },
        schedule: [
          {
            period: "Q1 2025",
            currency: "USD",
            totalRevenue: 10_000_000_000,
            operatingIncome: 2_500_000_000,
            freeCashFlow: 2_200_000_000,
            unrestrictedCash: 1_500_000_000,
            totalDebt: 6_000_000_000,
            interestExpense: 420_000_000,
          },
        ],
      },
    });
    expect(coreRep.activePillarsHarvested).toBe(4);
    expect(coreRep.checks.some((c) => c.kind === "XPILLAR_REVENUE_TIE" && c.status === "FAIL")).toBe(true);
    expect(coreRep.checks.some((c) => c.kind === "XPILLAR_FCF_TIE" && c.status === "FAIL")).toBe(true);
    expect(coreRep.checks.some((c) => c.kind === "XPILLAR_DEBT_CASH_TIE" && c.metricName === "Unrestricted Cash" && c.status === "FAIL")).toBe(true);
    expect(coreRep.checks.some((c) => c.kind === "XPILLAR_LEVERAGE_COV_TIE" && c.metricName === "Interest Expense" && c.status === "FAIL")).toBe(true);

    // 2. RT113-03 & RT113-10: EUR anchor must NOT swallow USD-vs-USD 1,000x Debt drift, AND 3 currencies (USD/EUR/GBP) emit 2 currency conflicts!
    const multiCcyRep = runCrossPillarConsistencyAudit({
      sourceName: "three_ccy.xlsx",
      valuation: {
        overallStatus: "PASS",
        periodEvaluated: "FY 2025",
        currency: "EUR",
        evBridge: [
          { label: "Long-Term Debt", value: 1000 },
          { label: "Less: Cash and Cash Equivalents", value: -400 },
          { label: "Less: Restricted Cash", value: -50 }, // RT113-11: Must NOT overwrite Cash!
        ],
      },
      diagAudit: {
        overallStatus: "PASS",
        metrics: { currency: "USD" },
        schedule: [{ period: "FY 2025", currency: "USD", totalDebt: 10_000_000_000 }],
      },
      nucAudit: {
        overallStatus: "PASS",
        metrics: { currency: "USD" },
        schedule: [{ period: "FY 2025", currency: "USD", totalDebt: 10_000_000 }], // 1,000x USD drift!
      },
      railAudit: {
        overallStatus: "PASS",
        metrics: { currency: "GBP" },
        schedule: [{ period: "FY 2025", currency: "GBP", totalDebt: 800 }],
      },
    });
    expect(multiCcyRep.currencyConflictCount).toBe(2); // EUR vs USD AND EUR vs GBP!
    expect(multiCcyRep.scaleDriftCount).toBe(1); // USD vs USD 1,000x Total Debt drift caught!
    const valSnap = multiCcyRep.snapshots.find((s) => s.pillarId === "VALUATION_DCF")!;
    expect(valSnap.totalDebt).toBe(1000);
    expect(valSnap.cash).toBe(400); // Restricted Cash did NOT overwrite 400!

    // 3. RT113-05 & RT113-06 & RT113-12 & RT113-13: Sector aliases + per-metric *Ccy + explicit materiality ($1M catches $45M diff!) + negative decimal margin (-1.5 -> -150%) + FY 2025A vs FY 2025E WARNING
    const matRep = runCrossPillarConsistencyAudit(
      {
        sourceName: "mat_and_aliases.xlsx",
        distributionAudit: {
          overallStatus: "PASS",
          metrics: { currency: "USD" },
          schedule: [{ period: "FY 2025", currency: "USD", netSales: 10_000_000_000 }],
        },
        homeImpAudit: {
          overallStatus: "PASS",
          metrics: { currency: "USD" },
          schedule: [{ period: "FY 2025", currency: "USD", totalNetSales: 9_955_000_000 }], // $45M diff!
        },
      },
      { materiality: 1_000_000 }, // Explicit $1M materiality MUST catch $45M diff!
    );
    expect(matRep.overallStatus).toBe("FAIL");
    expect(matRep.failCount).toBe(1);

    const perMetricCcyRep = runCrossPillarConsistencyAudit({
      sourceName: "per_metric_ccy.xlsx",
      medtechDevicesAudit: {
        overallStatus: "PASS",
        currency: "USD",
        schedule: [{ period: "FY 2025", currency: "USD", totalRevenue: 5000, totalRevenueCcy: "EUR" }],
      },
      nucAudit: {
        overallStatus: "PASS",
        metrics: { currency: "USD" },
        schedule: [{ period: "FY 2025", currency: "USD", totalRevenue: 5000 }],
      },
    });
    expect(perMetricCcyRep.currencyConflictCount).toBe(1);

    const negMarginRep = runCrossPillarConsistencyAudit({
      sourceName: "neg_margin.xlsx",
      pharmaAudit: {
        overallStatus: "PASS",
        metrics: { currency: "USD" },
        schedule: [{ period: "FY 2025", currency: "USD", grossMarginPct: -1.5 }], // -150%!
      },
      nucAudit: {
        overallStatus: "PASS",
        metrics: { currency: "USD" },
        schedule: [{ period: "FY 2025", currency: "USD", grossMarginPct: -1.5 }], // -1.5%!
      },
    });
    expect(negMarginRep.checks.some((c) => c.kind === "XPILLAR_GROSS_PROFIT_TIE" && c.status === "FAIL")).toBe(true);

    const actVsEstRep = runCrossPillarConsistencyAudit({
      sourceName: "act_vs_est.xlsx",
      nucAudit: {
        overallStatus: "PASS",
        metrics: { currency: "USD" },
        schedule: [{ period: "FY 2025A", currency: "USD", totalRevenue: 10_000_000_000 }],
      },
      diagAudit: {
        overallStatus: "PASS",
        metrics: { currency: "USD" },
        schedule: [{ period: "FY 2025E", currency: "USD", totalRevenue: 11_500_000_000 }],
      },
    });
    expect(actVsEstRep.overallStatus).toBe("WARNING");
    expect(actVsEstRep.failCount).toBe(0);
    expect(actVsEstRep.warningCount).toBe(1);
  });

  test("RT113-04: LET/LAMBDA scalar parameter shadowing a range defined name succeeds across ALL v12.3.0 *_ADD functions", () => {
    const ctx: EvalContext = {
      currentSheet: "S1",
      getCellValue: () => ({ status: "OK", value: 1 }),
      resolveDefinedName: (name) => (name.toLowerCase() === "x" ? "A1:A2" : undefined),
    };
    expect(Number(evaluateFormula("=LET(x, 2.45, ATAN_ADD(x))", ctx).value)).toBeCloseTo(Math.atan(2.45), 10);
    expect(Number(evaluateFormula("=LET(x, 7, ATAN2_ADD(x, 24))", ctx).value)).toBeCloseTo(Math.atan2(24, 7), 10);
    expect(Number(evaluateFormula("=LET(x, 1.85, SINH_ADD(x))", ctx).value)).toBeCloseTo(Math.sinh(1.85), 10);
    expect(Number(evaluateFormula("=LET(x, 1.85, COSH_ADD(x))", ctx).value)).toBeCloseTo(Math.cosh(1.85), 10);
    expect(Number(evaluateFormula("=LET(x, 1.35, TANH_ADD(x))", ctx).value)).toBeCloseTo(Math.tanh(1.35), 10);
    expect(Number(evaluateFormula("=LET(x, 3.25, ASINH_ADD(x))", ctx).value)).toBeCloseTo(Math.asinh(3.25), 10);
    expect(Number(evaluateFormula("=LET(x, 4.25, ACOSH_ADD(x))", ctx).value)).toBeCloseTo(Math.acosh(4.25), 10);
    expect(Number(evaluateFormula("=LET(x, 0.84, ATANH_ADD(x))", ctx).value)).toBeCloseTo(Math.atanh(0.84), 10);
    expect(evaluateFormula("=LAMBDA(x, ROUND_ADD(x, 2))(738.455)", ctx).value).toBe(738.46);
    expect(Number(evaluateFormula("=LAMBDA(x, LOG_ADD(x, 10))(1000)", ctx).value)).toBeCloseTo(3, 10);
  });

  test("RT113-07, RT113-08, RT113-15, RT113-16: CLI rejects duplicate spreadsheets & unsafe materiality, non-overlapping periods emit warning, Markdown escapes backticks & renders engagement fields, Web Studio shares Deal-Room & matches 0n materiality", async () => {
    // 1. RT113-15 & RT113-16: Non-overlapping periods warning + engagement metadata + backtick escaping
    const nonOverlap = runCrossPillarConsistencyAudit({
      sourceName: "non_overlap.xlsx",
      nucAudit: { overallStatus: "PASS", metrics: { currency: "USD" }, schedule: [{ period: "FY 2024", currency: "USD", totalRevenue: 10e9 }] },
      diagAudit: { overallStatus: "PASS", metrics: { currency: "USD" }, schedule: [{ period: "FY 2025", currency: "USD", totalRevenue: 10e9 }] },
    });
    expect(nonOverlap.overallStatus).toBe("INCOMPLETE");
    expect(nonOverlap.warnings.length).toBeGreaterThan(0);

    const md = renderCrossPillarConsistencyMarkdown(nonOverlap, {
      clientName: "Acme `Corp`",
      engagementPeriod: "FY 2025",
      preparedBy: "KB",
      reviewer: "VP",
    });
    expect(md).toContain("Acme \\`Corp\\`");
    expect(md).toContain("FY 2025");
    expect(md).toContain("KB");
    expect(md).toContain("VP");

    const outXlsx = exportCrossPillarConsistencyXlsx(nonOverlap, { engagementPeriod: "FY 2025" });
    const parsedOut = await parseXlsxBytes(outXlsx, "xp_meta.xlsx");
    const vals = [...parsedOut.sheets[0]!.cells.values()].map((c) => String(c.cachedValue ?? ""));
    expect(vals).toContain("Period / Scope");
    expect(vals).toContain("FY 2025");

    // 2. RT113-07 & RT113-15: CLI rejects duplicate spreadsheets AND unsafe materiality (> safe integer micro-units)
    const dir = mkdtempSync(join(tmpdir(), "cf-rt113-cli-"));
    try {
      const a = join(dir, "a.xlsx");
      const b = join(dir, "b.xlsx");
      const bytes = buildCleanXlsxBytes([{ name: "S1", rows: [["Test"], ["Metric", "FY 2025"], ["Revenue", 100]] }]);
      writeFileSync(a, bytes);
      writeFileSync(b, bytes);
      const rDup = spawnSync("bun", ["run", "packages/cli/src/index.ts", "cross-check", a, b], { cwd: process.cwd(), encoding: "utf-8" });
      expect(rDup.status).toBe(1);

      const rUnsafeMat = spawnSync("bun", ["run", "packages/cli/src/index.ts", "cross-check", a, "--materiality", "1e12"], {
        cwd: process.cwd(),
        encoding: "utf-8",
      });
      expect(rUnsafeMat.status).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }

    // 3. RT113-08 & RT113-09: Web Studio #xpillar-panel reuses Deal-Room, matches 0n->undefined materiality, and includes scaleDriftFactor in Scale card
    const mainSrc = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf-8");
    const xpSection = mainSrc.slice(mainSrc.indexOf("function recomputeAndRenderXPillarPanel("));
    expect(xpSection).toContain("state.materialityMicro > 0n");
    expect(xpSection).toContain("reusedDealRoom");
    expect(xpSection).toContain("c.scaleDriftFactor !== undefined");
  });
});
