import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  buildInsuranceAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runInsuranceAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportInsuranceAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot HISTORIC Round 50 Red-Team Regression Suite (RT50-01 .. RT50-16)", () => {
  test("RT50-01 & RT50-02: Spelled-out IFRS 17 'Contractual Service Margin', 'Prior Years', '(12 months)', and multi-schedule banner section hygiene", async () => {
    const csmBytes = buildCleanXlsxBytes([
      {
        name: "IFRS17_CSM",
        rows: [
          ["IFRS 17 Contractual Service Margin Rollforward (€M)", "FY 2024", "FY 2025"],
          ["Beginning Contractual Service Margin", 800, 880],
          ["New Business Contractual Service Margin", 180, 210],
          ["Contractual Service Margin Interest Accretion", 25, 28],
          ["Changes that relate to future service", 15, 12],
          ["CSM recognized for services provided", 140, 155],
          ["Ending Contractual Service Margin", 880, 975],
        ],
      },
      {
        name: "PriorYears",
        rows: [
          ["ASC 944 Underwriting ($M)", "FY 2025"],
          ["Net Earned Premiums (12 months)", 1000],
          ["Current-Year Incurred Losses", 600],
          ["Prior Years Development", -20],
          ["Net Incurred Losses & LAE", 580],
        ],
      },
    ]);
    const wb1 = await parseXlsxBytes(csmBytes, "rt50_01.xlsx");
    const r1 = runInsuranceAudit({ xlsxModel: wb1 });
    expect(r1.overallStatus).toBe("PASS");
    expect(r1.checks.some((c) => c.accountKey === "INS_CSM_ROLLFORWARD" && c.status === "PASS")).toBe(true);
    expect(r1.checks.some((c) => c.accountKey === "INS_CSM_CARRYFORWARD" && c.status === "PASS")).toBe(true);
    expect(r1.checks.some((c) => c.accountKey === "INS_INCURRED_SUM_PROOF" && c.status === "PASS")).toBe(true);

    // RT50-02: Multi-schedule title ("Reserves & DAC") must NOT hijack Gross Loss Reserves into DAC!
    const multiBytes = buildCleanXlsxBytes([
      {
        name: "ResAndDac",
        rows: [
          ["ASC 944 Insurance Reserves & DAC ($M)", "FY 2025"],
          ["Beginning Gross Loss Reserves", 2500],
          ["Beginning Reinsurance Recoverables", 500],
          ["Beginning Net Loss Reserves", 2000],
          ["Net Incurred Losses & LAE", 600],
          ["Net Paid Losses", 480],
          ["Ending Gross Loss Reserves", 2650],
          ["Ending Reinsurance Recoverables", 530],
          ["Ending Net Loss Reserves", 2120],
          [],
          ["DAC Rollforward", ""],
          ["Beginning Balance", 300],
          ["Acquisition Costs Deferred", 110],
          ["Amortization", 90],
          ["Ending Balance", 320],
        ],
      },
    ]);
    const wb2 = await parseXlsxBytes(multiBytes, "rt50_02.xlsx");
    const r2 = runInsuranceAudit({ xlsxModel: wb2 });
    expect(r2.overallStatus).toBe("PASS");
    expect(r2.failCount).toBe(0);
    expect(r2.warnings.length).toBe(0);
    expect(r2.checks.some((c) => c.accountKey === "INS_NET_RES_ROLLFORWARD" && c.status === "PASS")).toBe(true);
    expect(r2.checks.some((c) => c.accountKey === "INS_DAC_ROLLFORWARD" && c.status === "PASS")).toBe(true);
  });

  test("RT50-03 & RT50-04: Combined Ratio 100x display fix + Excel percent-formatted catastrophe ratios > 300% + '(1.5)%' text", async () => {
    // RT50-03: Deal-Room headline must say "CR 91.5%" (NOT "CR 0.9%")!
    const normalBytes = buildCleanXlsxBytes([
      {
        name: "UW",
        rows: [
          ["ASC 944 Underwriting ($M)", "FY 2025"],
          ["Net Earned Premiums", 1000],
          ["Net Incurred Losses & LAE", 615],
          ["Underwriting & Acquisition Expenses", 300],
          ["Loss Ratio", { value: 0.615, styleIdx: 4 }],
          ["Expense Ratio", { value: 0.3, styleIdx: 4 }],
          ["Combined Ratio", { value: 0.915, styleIdx: 4 }],
        ],
      },
    ]);
    const wbNorm = await parseXlsxBytes(normalBytes, "rt50_03.xlsx");
    const drNorm = runExecutiveDiligenceSuite({ xlsxModel: wbNorm });
    const insPillar = drNorm.pillars.find((p) => p.id === "INSURANCE_ASC944")!;
    expect(insPillar.headline).toContain("CR 91.5%");
    expect(insPillar.headline).not.toContain("CR 0.9%");

    // RT50-04: Catastrophe percent-formatted cells 320% / 350% must NOT be divided by 100!
    const catBytes = buildCleanXlsxBytes([
      {
        name: "Catastrophe",
        rows: [
          ["ASC 944 Catastrophe Runoff ($M)", "FY 2025"],
          ["Net Earned Premiums", 100],
          ["Net Incurred Losses & LAE", 320],
          ["Underwriting & Acquisition Expenses", 30],
          ["Loss Ratio", { value: 3.2, styleIdx: 4 }],
          ["Expense Ratio", { value: 0.3, styleIdx: 4 }],
          ["Combined Ratio", { value: 3.5, styleIdx: 4 }],
        ],
      },
    ]);
    const wbCat = await parseXlsxBytes(catBytes, "rt50_04.xlsx");
    const repCat = runInsuranceAudit({ xlsxModel: wbCat });
    expect(repCat.failCount).toBe(0);
    expect(repCat.metrics.latestCombinedRatioPct).toBeCloseTo(3.5, 6);
    expect(repCat.checks.some((c) => c.accountKey === "INS_LOSS_RATIO_PROOF" && c.status === "PASS")).toBe(true);
    expect(repCat.checks.some((c) => c.accountKey === "INS_COMBINED_RATIO_PROOF" && c.status === "PASS")).toBe(true);
    expect(repCat.checks.some((c) => c.accountKey === "INS_COMBINED_RATIO_OVER_100_WATCH" && c.status === "WARNING")).toBe(true);
  });

  test("RT50-05 & RT50-06: Multi-word period carryforward cascade, single-cell fan-out dedup & independent Combined Ratio non-suppression", async () => {
    // RT50-05: Multi-word "FY 2024" -> "FY 2025" single End Net Reserves typo must dedup carryforward!
    const cfBytes = buildCleanXlsxBytes([
      {
        name: "ResCF",
        rows: [
          ["ASC 944 Reserves ($M)", "FY 2024", "FY 2025"],
          ["Beginning Net Loss Reserves", 2000, 2100],
          ["Net Incurred Losses & LAE", 500, 520],
          ["Net Paid Losses", 400, 420],
          ["Ending Net Loss Reserves", 2150, 2200], // FY 2024 typo +50 (expected 2100); FY 2025 Beg=2100 matches true expected!
        ],
      },
    ]);
    const drCf = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(cfBytes, "rt50_05.xlsx") });
    const insCf = drCf.pillars.find((p) => p.id === "INSURANCE_ASC944")!;
    expect(insCf.score).toBe(76); // Only 1 distinct failure (-24), NOT 52 (-48)!
    const cfFlags = drCf.redFlags.filter((f) => f.pillar === "INSURANCE_ASC944");
    expect(cfFlags.filter((f) => f.priority === "CRITICAL").length).toBe(1);
    expect(cfFlags.filter((f) => f.priority === "HIGH").length).toBe(1);

    // RT50-06A: Single typo in NET_INCURRED must NOT collapse Pillar score to 4/100!
    const fanBytes = buildCleanXlsxBytes([
      {
        name: "FanOut",
        rows: [
          ["ASC 944 ($M)", "FY 2025"],
          ["Net Earned Premiums", 1000],
          ["Current-Year Incurred Losses", 600],
          ["Prior-Year Loss Reserve Development", -10],
          ["Net Incurred Losses & LAE", 620], // Single typo +30 (true 590)!
          ["Underwriting & Acquisition Expenses", 300],
          ["Underwriting Income", 110], // True 1000 - 590 - 300 = 110
          ["Loss Ratio", 0.59], // True 590/1000
          ["Expense Ratio", 0.30],
          ["Combined Ratio", 0.89],
          ["Beginning Net Loss Reserves", 2000],
          ["Net Paid Losses", 490],
          ["Ending Net Loss Reserves", 2100], // True 2000 + 590 - 490 = 2100
        ],
      },
    ]);
    const drFan = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(fanBytes, "rt50_06a.xlsx") });
    const insFan = drFan.pillars.find((p) => p.id === "INSURANCE_ASC944")!;
    expect(insFan.score).toBe(76); // 1 root CRITICAL failure, 3 cascaded HIGH!

    // RT50-06B: Independent Combined Ratio break (+50pp) MUST stay CRITICAL even when Loss Ratio also fails!
    const indCombBytes = buildCleanXlsxBytes([
      {
        name: "IndComb",
        rows: [
          ["ASC 944 ($M)", "FY 2025"],
          ["Net Earned Premiums", 1000],
          ["Net Incurred Losses & LAE", 600],
          ["Underwriting & Acquisition Expenses", 300],
          ["Loss Ratio", 0.70], // wrong (+10pp)
          ["Expense Ratio", 0.30],
          ["Combined Ratio", 1.50], // independently broken (+50pp above 0.70+0.30)!
        ],
      },
    ]);
    const drInd = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(indCombBytes, "rt50_06b.xlsx") });
    const indFlags = drInd.redFlags.filter((f) => f.pillar === "INSURANCE_ASC944" && f.priority === "CRITICAL");
    expect(indFlags.length).toBe(2);
  });

  test("RT50-07, RT50-08, RT50-09, RT50-10, RT50-11: Error guards, Chubb/Allianz 10-K labels, exporter abs(uwExp), mixed-granularity sort & € mn/Euro/P&C$", async () => {
    // RT50-07: #DIV/0! on PRIOR_YR_DEV when NET_INCURRED omitted must NOT emit spurious Loss Ratio or UW Income FAILs!
    const errBytes = buildCleanXlsxBytes([
      {
        name: "ErrGuard",
        rows: [
          ["ASC 944 ($M)", "FY 2025"],
          ["Net Earned Premiums", 1000],
          ["Current-Year Incurred Losses", 600],
          ["Prior-Year Loss Reserve Development", { formula: "=1/0" }],
          ["Underwriting & Acquisition Expenses", 300],
          ["Underwriting Income", 110],
          ["Loss Ratio", 0.59],
          ["Expense Ratio", 0.30],
          ["Combined Ratio", 0.89],
        ],
      },
    ]);
    const rErr = runInsuranceAudit({ xlsxModel: await parseXlsxBytes(errBytes, "rt50_07.xlsx") });
    expect(rErr.checks.filter((c) => c.kind === "INS_EVAL_ERROR").length).toBe(1);
    expect(rErr.checks.filter((c) => c.kind !== "INS_EVAL_ERROR" && c.status === "FAIL").length).toBe(0);

    // RT50-08 & RT50-11: Real Chubb 10-K & Allianz European IFRS 17 (31 Dec 2024 / in € mn / Euro millions / P&C$)
    const chubbAllianzBytes = buildCleanXlsxBytes([
      {
        name: "Chubb10K",
        rows: [
          ["Chubb P&C$ Reserves Rollforward ($mm)", "FY 2025"],
          ["Gross reserves for losses and LAE, January 1", 2500],
          ["Less: Reinsurance recoverables", 500],
          ["Net reserves for losses and LAE, January 1", 2000],
          ["Losses and loss adjustment expenses incurred", 600],
          ["Losses and loss adjustment expenses paid", 480],
          ["Net reserves for losses and LAE, December 31", 2120],
          ["Plus: Reinsurance recoverables", 530],
          ["Gross reserves for losses and LAE, December 31", 2650],
          ["DAC, beginning of year", 300],
          ["Acquisition costs deferred", 110],
          ["DAC amortization", 90],
          ["DAC, end of year", 320],
        ],
      },
      {
        name: "AllianzIFRS17",
        rows: [
          ["Allianz IFRS 17 Underwriting (in € mn)", "31 Dec 2024", "31 Dec 2025"],
          ["Direct and assumed written premiums", 1200, 1300],
          ["Reinsurance premiums ceded", 200, 220],
          ["Net written premiums", 1000, 1080],
          ["Decrease in unearned premiums", 20, 10],
          ["Net earned premiums", 1020, 1090],
          ["Claims incurred", 612, 654],
          ["Underwriting expenses", -306, -327],
          ["Underwriting income", 102, 109],
          ["Calendar year combined ratio", 0.90, 0.90],
        ],
      },
    ]);
    const rReal = runInsuranceAudit({ xlsxModel: await parseXlsxBytes(chubbAllianzBytes, "rt50_08_11.xlsx") });
    expect(rReal.overallStatus).toBe("PASS");
    expect(rReal.failCount).toBe(0);
    // P&C$ is USD (NOT CAD!) and Allianz sheet is EUR scaled by 1e6!
    const chubbSched = rReal.schedule.find((s) => s.sheet === "Chubb10K")!;
    expect(chubbSched.currency).toBe("USD");
    expect(chubbSched.endNetReserves).toBe(2120 * 1e6);
    const allianzSched = rReal.schedule.find((s) => s.sheet === "AllianzIFRS17" && s.period === "31 Dec 2025")!;
    expect(allianzSched.currency).toBe("EUR");
    expect(allianzSched.netEarnedPremiums).toBe(1090 * 1e6);

    // RT50-09: exportInsuranceAuditXlsx uses Math.abs(underwritingExpenses) -> Expense Ratio = +0.30, Combined = +0.90!
    const expXlsx = exportInsuranceAuditXlsx(rReal);
    const expWb = await parseXlsxBytes(expXlsx, "rt50_09_exp.xlsx");
    const schedSheet = expWb.sheets.find((s) => s.name === "_Crossfoot_Ins_Sched")!;
    // Find Allianz 31 Dec 2025 row (row index 6 -> Excel row 6: cols N=LossRatio, O=ExpRatio, P=CombRatio)
    const expRatioCell = schedSheet.cells.get("O6");
    expect(Number(expRatioCell?.cachedValue)).toBeCloseTo(0.3, 6);

    // RT50-10: Mixed-granularity columns ["Q4 2024", "FY 2025", "Q1 2025"] MUST still run Q4 2024 -> Q1 2025 carryforward!
    const mixBytes = buildCleanXlsxBytes([
      {
        name: "MixedGran",
        rows: [
          ["ASC 944 Reserves ($M)", "Q4 2024", "FY 2025", "Q1 2025"],
          ["Beginning Net Loss Reserves", 1000, 1100, 1200], // Q1 2025 Beg=1200 breaks Q4 2024 End=1100!
          ["Net Incurred Losses & LAE", 200, 800, 210],
          ["Net Paid Losses", 100, 700, 110],
          ["Ending Net Loss Reserves", 1100, 1200, 1300],
        ],
      },
    ]);
    const rMix = runInsuranceAudit({ xlsxModel: await parseXlsxBytes(mixBytes, "rt50_10.xlsx") });
    expect(rMix.checks.some((c) => c.accountKey === "INS_NET_RES_CARRYFORWARD" && c.status === "FAIL")).toBe(true);
  });

  test("RT50-12..16: Net-basis IBNR watch, negative Case/IBNR guard, materiality:0 IEEE-754 floor, CLI non-UTF8 guard & F.INV boolean guard", async () => {
    // RT50-12: Case+IBNR matching End Net (1800) uses Net denominator (1300/1800 = 72.2% > 65% AMBER!)
    const ibnrBytes = buildCleanXlsxBytes([
      {
        name: "NetIbnr",
        rows: [
          ["ASC 944 ($M)", "FY 2025"],
          ["Ending Gross Loss Reserves", 2600],
          ["Ending Reinsurance Recoverables", 800],
          ["Ending Net Loss Reserves", 1800],
          ["Case Reserves", 500],
          ["IBNR Reserves", 1300],
        ],
      },
    ]);
    const rIbnr = runInsuranceAudit({ xlsxModel: await parseXlsxBytes(ibnrBytes, "rt50_12.xlsx") });
    expect(rIbnr.checks.some((c) => c.accountKey === "INS_HIGH_IBNR_SHARE_WATCH" && c.status === "WARNING")).toBe(true);

    // RT50-13: Negative IBNR Reserves must emit RED domain failure (not silently INCOMPLETE!)
    const negIbnrBytes = buildCleanXlsxBytes([
      {
        name: "NegIbnr",
        rows: [
          ["ASC 944 ($M)", "FY 2025"],
          ["Ending Gross Loss Reserves", 2000],
          ["Case Reserves", 2500],
          ["IBNR Reserves", -500],
        ],
      },
    ]);
    const rNeg = runInsuranceAudit({ xlsxModel: await parseXlsxBytes(negIbnrBytes, "rt50_13.xlsx") });
    expect(rNeg.overallStatus).toBe("FAIL");
    expect(rNeg.checks.some((c) => c.accountKey === "IBNR_RES_DOMAIN" && c.status === "FAIL")).toBe(true);

    // RT50-14: `--materiality 0` IEEE-754 epsilon floor (0.3 - 0.1 = 0.2 PASS!)
    const fpBytes = buildCleanXlsxBytes([
      {
        name: "FpZero",
        rows: [
          ["ASC 944 Premiums", "FY 2025"],
          ["Gross Written Premiums", 0.3],
          ["Ceded Written Premiums", 0.1],
          ["Net Written Premiums", 0.2],
        ],
      },
    ]);
    const rFp = runInsuranceAudit({ xlsxModel: await parseXlsxBytes(fpBytes, "rt50_14.xlsx") }, { materiality: 0 });
    expect(rFp.overallStatus).toBe("PASS");

    // RT50-15: CLI non-UTF8 CSV returns exit code 1 cleanly (no uncaught TypeError!)
    const dir = mkdtempSync(join(tmpdir(), "cf-rt50-"));
    try {
      const badCsv = join(dir, "bad.csv");
      writeFileSync(badCsv, Buffer.from([0xff, 0xfe, 0x80, 0x81]));
      const code = await runCli(["insurance", badCsv]);
      expect(code).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }

    // RT50-15: Computed fallback metrics.latestCombinedRatioPct when no explicit ratio rows exist
    const compRatioBytes = buildCleanXlsxBytes([
      {
        name: "CompRatios",
        rows: [
          ["ASC 944 (in Euro millions)", "FY 2025"],
          ["Net Earned Premiums", 1000],
          ["Net Incurred Losses & LAE", 620],
          ["Underwriting & Acquisition Expenses", 280],
          ["Underwriting Income", 100],
        ],
      },
    ]);
    const rComp = runInsuranceAudit({ xlsxModel: await parseXlsxBytes(compRatioBytes, "rt50_15.xlsx") });
    expect(rComp.currency).toBe("EUR");
    expect(rComp.metrics.latestCombinedRatioPct).toBeCloseTo(0.9, 6);
    expect(buildInsuranceAuditMemoMarkdown(rComp)).toContain("90.00%");

    // RT50-16: Consistent boolean rejection across F.INV / F.INV.LT / F.INV.RT / FINV / LEGACY.FINV
    const evalCtx = { currentSheet: "S", getCellValue: () => ({ status: "OK" as const, value: null }) };
    for (const f of ["=F.INV(TRUE,5,10)", "=F.INV.LT(TRUE,5,10)", "=F.INV.RT(TRUE,5,10)", "=FINV(TRUE,5,10)", "=LEGACY.FINV(TRUE,5,10)"]) {
      const res = evaluateFormula(f, evalCtx);
      expect(res.status).toBe("ERROR");
      if (res.status === "ERROR") expect(res.errorCode).toBe("#VALUE!");
    }
  });
});
