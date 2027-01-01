import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { tmpdir } from "node:os";
import {
  CROSSFOOT_VERSION,
  renderStudentLoanAbsMarkdown,
  runStudentLoanAbsAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportStudentLoanAbsAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

function buildCleanSlabsWorkbook() {
  return buildCleanXlsxBytes([
    {
      name: "FFELP Student Loan Trust",
      rows: [
        ["SLM Student Loan Trust 2026-1 (FFELP Master Trust)", "($M)"],
        ["Metric", "Value"],
        ["Loan Pool Principal Balance ($M)", 1000],
        ["Reserve Account Balance ($M)", 15],
        ["Specified Reserve Floor ($M)", 10],
        ["Capitalized Interest Account ($M)", 25],
        ["Total Trust Assets ($M)", { formula: "=B3+B4+B6", value: 1040 }],
        ["Senior Class A Notes ($M)", 920],
        ["Subordinate Class B Notes ($M)", 80],
        ["Total Notes Outstanding ($M)", { formula: "=B8+B9", value: 1000 }],
        ["Total Parity Ratio (%)", { formula: "=B7/B10*100", value: 104.0 }],
        ["Senior Parity Ratio (%)", { formula: "=B7/B8*100", value: 113.043478 }],
        ["Weighted Average Borrower Coupon (%)", 6.45],
        ["Special Allowance Payment (SAP) Spread (%)", 1.35],
        ["Floor Income Rebate (%)", 0.25],
        ["Net Asset Yield (%)", { formula: "=B13+B14-B15", value: 7.55 }],
        ["Weighted Average Note Coupon (%)", 5.65],
        ["Servicing & Admin Fee Rate (%)", 0.7],
        ["Net Excess Spread (%)", { formula: "=B16-B17-B18", value: 1.2 }],
        ["Repayment (%)", 79.5],
        ["In-School (%)", 1.5],
        ["Grace (%)", 1.0],
        ["Deferment (%)", 9.0],
        ["Forbearance (%)", 9.0],
        ["FFELP Federal Guarantee (%)", 97.5],
        ["Constant Prepayment Rate (CPR) (%)", 8.4],
        ["Constant Default Rate (CDR) (%)", 1.9],
        ["Cumulative Default Rate (%)", 4.8],
        [],
        ["Tranche", "Class", "Rating", "Principal Balance ($M)", "Coupon (%)", "WAL (Yrs)", "Legal Final Year"],
        ["Class A-1", "Class A", "AAA", 520, 5.4, 3.1, 2036],
        ["Class A-2", "Class A", "AAA", 400, 5.75, 6.4, 2042],
        ["Class B-1", "Class B", "AA", 80, 6.775, 8.9, 2048],
        ["Total Student-Loan Notes", "", "", { formula: "=SUM(D31:D33)", value: 1000 }, "", "", ""],
      ],
    },
  ]);
}

describe("Crossfoot v17.4.0 — Enterprise Super-Engine #52 (Student-Loan ABS) & 1,870 Canonical Functions", () => {
  test("1. Clean Institutional FFELP Student-Loan ABS passes 100/100 (A+) with live 2-tab .xlsx export", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const wb = await parseXlsxBytes(buildCleanSlabsWorkbook(), "slm_ffelp_2026.xlsx");
    const report = runStudentLoanAbsAudit(wb);

    expect(report.overallStatus).toBe("PASS");
    expect(report.failCount).toBe(0);
    expect(report.warningCount).toBe(0);
    expect(report.metrics.slabsScore).toBe(100);
    expect(report.metrics.slabsGrade).toBe("A+");
    expect(report.metrics.totalTrustAssets).toBe(1_040_000_000);
    expect(report.metrics.totalParityRatioPct).toBeCloseTo(104.0, 2);
    expect(report.metrics.seniorParityRatioPct).toBeCloseTo(113.04, 2);
    expect(report.metrics.netAssetYieldPct).toBeCloseTo(7.55, 2);
    expect(report.metrics.netExcessSpreadPct).toBeCloseTo(1.2, 2);
    expect(report.metrics.nonPayingSharePct).toBeCloseTo(20.5, 2);
    expect(report.tranches.length).toBe(3);
    expect(report.metrics.scheduleWeightedCouponPct).toBeCloseTo(5.65, 2);

    const outBytes = exportStudentLoanAbsAuditXlsx(report, {
      clientName: "SLM Student Loan Trust 2026-1",
      engagementPeriod: "Q1 2026",
    });
    const outWb = await parseXlsxBytes(outBytes, "slabs_audit.xlsx");
    const auditSheet = outWb.sheets.find((s) => s.name === "_Crossfoot_SLABS_Audit")!;
    const trancheSheet = outWb.sheets.find((s) => s.name === "_Crossfoot_SLABS_Tranches")!;
    expect(auditSheet.cells.get("B10")!.evaluatedValue).toBe(report.checks.length);
    expect(auditSheet.cells.get("B11")!.evaluatedValue).toBe(report.passCount);
    expect(auditSheet.cells.get("B14")!.evaluatedValue).toBe("PASS");
    expect(trancheSheet.cells.get("D5")!.formula).toBe("=SUM(D2:D4)");
    expect(trancheSheet.cells.get("D5")!.evaluatedValue).toBe(1_000_000_000);
    expect(trancheSheet.cells.get("G2")!.cachedValue).toBe(2036);

    const md = renderStudentLoanAbsMarkdown(report, { clientName: "SLM Trust 2026-1" });
    expect(md).toContain("SLM Trust 2026-1");
    expect(md).toContain("100/100 (A+)");
  });

  test("2. Detects Under-Collateralized Turbo (<100% Parity), Negative Carry Excess Spread, Forbearance >15%, Mix != 100%, Reserve Deficit & Slow CPR Extension Watch", async () => {
    const stressedBytes = buildCleanXlsxBytes([
      {
        name: "Distressed Student Loan Trust",
        rows: [
          ["Private Student Loan Trust 2024-X", "($M)"],
          ["Loan Pool Principal Balance ($M)", 940],
          ["Reserve Account Balance ($M)", 5],
          ["Specified Reserve Floor ($M)", 12],
          ["Capitalized Interest Account ($M)", 15],
          ["Total Trust Assets ($M)", 960],
          ["Senior Class A Notes ($M)", 920],
          ["Subordinate Class B Notes ($M)", 80],
          ["Total Notes Outstanding ($M)", 1000],
          ["Total Parity Ratio (%)", 96.0],
          ["Senior Parity Ratio (%)", 104.35],
          ["Weighted Average Borrower Coupon (%)", 5.8],
          ["Weighted Average Note Coupon (%)", 5.5],
          ["Servicing & Admin Fee Rate (%)", 0.7],
          ["Net Excess Spread (%)", -0.4],
          ["Repayment (%)", 52.0],
          ["In-School (%)", 5.0],
          ["Grace (%)", 3.0],
          ["Deferment (%)", 16.0],
          ["Forbearance (%)", 20.0],
          ["Constant Prepayment Rate (CPR) (%)", 1.8],
          ["Cumulative Default Rate (%)", 14.5],
        ],
      },
    ]);
    const report = runStudentLoanAbsAudit(await parseXlsxBytes(stressedBytes, "distressed_slabs.xlsx"));
    expect(report.overallStatus).toBe("FAIL");
    expect(report.failCount).toBeGreaterThanOrEqual(6);
    expect(report.checks.some((c) => c.status === "FAIL" && /Total Parity Ratio Release Floor/i.test(c.title))).toBe(true);
    expect(report.checks.some((c) => c.status === "FAIL" && /Senior Parity Ratio Floor/i.test(c.title))).toBe(true);
    expect(report.checks.some((c) => c.status === "FAIL" && /Reserve Account Funded/i.test(c.title))).toBe(true);
    expect(report.checks.some((c) => c.status === "FAIL" && /Net Excess Spread Floor/i.test(c.title))).toBe(true);
    expect(report.checks.some((c) => c.status === "FAIL" && /Borrower Status Mix Conservation/i.test(c.title))).toBe(true);
    expect(report.checks.some((c) => c.status === "FAIL" && /Borrower Forbearance Ceiling/i.test(c.title))).toBe(true);
    expect(report.checks.some((c) => c.status === "WARN" && /Extension Risk/i.test(c.title))).toBe(true);
  });

  test("3. Strict domain specificity: rejects Credit-Card Master Trust, Franchise WBS & generic SaaS models", async () => {
    const ccBytes = buildCleanXlsxBytes([
      {
        name: "Card Master Trust",
        rows: [
          ["Chase Card Master Trust", "($M)"],
          ["Principal Receivables ($M)", 12000],
          ["Seller's Interest (%)", 16.67],
          ["Monthly Payment Rate (MPR) (%)", 28.4],
          ["Net Excess Spread (%)", 10.5],
        ],
      },
    ]);
    const ccRep = runStudentLoanAbsAudit(await parseXlsxBytes(ccBytes, "ccabs.xlsx"));
    expect(ccRep.overallStatus).toBe("INCOMPLETE");
    expect(ccRep.checks.length).toBe(0);

    const wbsBytes = buildCleanXlsxBytes([
      {
        name: "WBS",
        rows: [
          ["QSR Franchise WBS", "($M)"],
          ["Systemwide Sales ($M)", 5000],
          ["Average Unit Volume ($)", 1500000],
          ["Securitized Net Cash Flow (SNCF) ($M)", 320],
        ],
      },
    ]);
    const wbsRep = runStudentLoanAbsAudit(await parseXlsxBytes(wbsBytes, "wbs.xlsx"));
    expect(wbsRep.overallStatus).toBe("INCOMPLETE");
  });

  test("4. CLI 'crossfoot slabs' end-to-end with strict parity hierarchy & flag guards", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf_v174_cli_"));
    try {
      const modelPath = join(dir, "slabs.xlsx");
      const outXlsx = join(dir, "out_slabs.xlsx");
      const outMemo = join(dir, "out_slabs.md");
      writeFileSync(modelPath, buildCleanSlabsWorkbook());

      const rcOk = await runCli([
        "slabs",
        modelPath,
        "--min-total-parity-pct",
        "101.0",
        "--min-senior-parity-pct",
        "105.0",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(rcOk).toBe(0);

      // Non-overridable 100.0% parity floor rejects 95%
      const rcBadFloor = await runCli(["slabs", modelPath, "--min-total-parity-pct", "95"]);
      expect(rcBadFloor).toBe(1);

      // Senior parity < total parity rejected
      const rcBadOrder = await runCli(["slabs", modelPath, "--min-total-parity-pct", "110", "--min-senior-parity-pct", "105"]);
      expect(rcBadOrder).toBe(1);

      // Unknown flag rejected
      const rcUnknown = await runCli(["slabs", modelPath, "--bogus-flag", "1"]);
      expect(rcUnknown).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. All +10 v17.4.0 OASIS OpenFormula COM.MICROSOFT.* Statistical Distribution & Inference handlers (1,870 canonical fns)", () => {
    const dataC: Record<number, number> = { 2: 1200, 3: 850, 4: 950, 5: 400 };
    const dataT: Record<number, number> = { 1: 100, 2: 120, 3: 140 };
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: (sheet: string, col: number, row: number) => {
        if (sheet === "Sheet1" && col === 1 && row === 1) return { status: "OK" as const, value: 5.4 };
        if (sheet === "Data" && col === 3 && dataC[row] !== undefined) return { status: "OK" as const, value: dataC[row]! };
        if (sheet === "Data" && col === 20 && dataT[row] !== undefined) return { status: "OK" as const, value: dataT[row]! };
        return { status: "OK" as const, value: null };
      },
    };
    const cases: Array<[string, string]> = [
      ["=COM.MICROSOFT.LOGNORM.DIST(5.4,1.3,0.45,TRUE)", "=LOGNORM.DIST(5.4,1.3,0.45,TRUE)"],
      ["=COM.MICROSOFT.LOGNORM.INV(0.81,1.3,0.45)", "=LOGNORM.INV(0.81,1.3,0.45)"],
      ["=COM.MICROSOFT.NEGBINOM.DIST(7,4,0.34,TRUE)", "=NEGBINOM.DIST(7,4,0.34,TRUE)"],
      ["=COM.MICROSOFT.HYPGEOM.DIST(2,7,9,26,TRUE)", "=HYPGEOM.DIST(2,7,9,26,TRUE)"],
      ["=COM.MICROSOFT.CONFIDENCE.NORM(0.04,3.1,42)", "=CONFIDENCE.NORM(0.04,3.1,42)"],
      ["=COM.MICROSOFT.CONFIDENCE.T(0.04,3.1,42)", "=CONFIDENCE.T(0.04,3.1,42)"],
      ["=COM.MICROSOFT.Z.TEST(Data!C2:C5,780,190)", "=Z.TEST(Data!C2:C5,780,190)"],
      ["=COM.MICROSOFT.COVARIANCE.P(Data!C2:C4,Data!T1:T3)", "=COVARIANCE.P(Data!C2:C4,Data!T1:T3)"],
      ["=COM.MICROSOFT.COVARIANCE.S(Data!C2:C4,Data!T1:T3)", "=COVARIANCE.S(Data!C2:C4,Data!T1:T3)"],
      ["=COM.MICROSOFT.RANK.AVG(120,Data!T1:T3,1)", "=RANK.AVG(120,Data!T1:T3,1)"],
    ];
    for (const [comF, baseF] of cases) {
      const rc = evaluateFormula(comF, ctx);
      const rb = evaluateFormula(baseF, ctx);
      expect(rc.status).toBe("OK");
      expect(rb.status).toBe("OK");
      expect(Math.abs(Number(rc.value) - Number(rb.value))).toBeLessThanOrEqual(1e-12);
    }

    // Strict empty_arg, boolean, 3D ref & single-cell range deref parity
    expect(evaluateFormula("=COM.MICROSOFT.LOGNORM.DIST(Sheet1!A1:A1,1.3,0.45,TRUE)", ctx).status).toBe("OK");
    expect(evaluateFormula("=COM.MICROSOFT.LOGNORM.INV(0.81,,0.45)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.CONFIDENCE.T(TRUE,3.1,42)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.COVARIANCE.S(Sheet1:Sheet2!A1:A3,Data!T1:T3)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.RANK.AVG(120,Data!T1:T3,)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });
});
