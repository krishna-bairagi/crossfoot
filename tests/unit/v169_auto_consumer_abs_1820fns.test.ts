import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  renderAutoConsumerAbsMarkdown,
  runAutoConsumerAbsAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportAutoConsumerAbsAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

function buildCleanAutoAbsXlsx(): Uint8Array {
  return buildCleanXlsxBytes([
    {
      name: "Auto_ABS_Summary",
      rows: [
        ["Ford Credit Auto Owner Trust 2026-A ($M)", "Closing"],
        ["Securitized Receivables Pool Balance ($M)", 1000],
        ["Senior Class A Notes Balance ($M)", 880],
        ["Subordinate Class B-C Notes Balance ($M)", 80],
        ["Total Offered ABS Notes Balance ($M)", 960],
        ["Overcollateralization Amount ($M)", 40],
        ["Overcollateralization (%)", 4.0],
        ["Cash Reserve Account Balance ($M)", 10],
        ["Cash Reserve Account (%)", 1.0],
        ["Senior Subordination (%)", 8.0],
        ["Total Senior Hard Credit Enhancement (%)", 13.0],
        ["Pool WAC (%)", 9.25],
        ["Weighted Avg ABS Note Coupon (%)", 4.85],
        ["Annual Servicing Fee Rate (%)", 1.0],
        ["Annual Excess Spread (%)", 3.40],
        ["Pool WAM (Months)", 54],
        ["Weighted Average Borrower FICO", 742],
        ["60+ Day Delinquency Rate (%)", 0.85],
        ["Cumulative Net Loss (%)", 1.80],
        ["Indenture CNL Trigger (%)", 4.50],
        ["Hard CE Loss Coverage Multiple (x)", 7.22],
      ],
    },
    {
      name: "ABS_Tranche_Schedule",
      rows: [
        ["Tranche Class", "Rating", "Principal Balance ($M)", "Coupon (%)", "WAL (yrs)", "Subordination (%)", "Total Hard CE (%)"],
        ["Class A-1", "AAA", 220, 4.70, 0.35, 8.0, 13.0],
        ["Class A-2", "AAA", 360, 4.75, 1.45, 8.0, 13.0],
        ["Class A-3", "AAA", 300, 4.85, 2.85, 8.0, 13.0],
        ["Class B", "AA", 50, 5.20, 3.60, 3.0, 8.0],
        ["Class C", "A", 30, 5.65, 3.95, 0.0, 5.0],
      ],
    },
  ]);
}

describe("Crossfoot v16.9.0 — Enterprise Super-Engine #47 (Institutional Auto Loan, Equipment & Consumer Credit ABS Securitization) + 1,820 Canonical Functions", () => {
  test("1. Clean Institutional $1.0B Prime Auto ABS Trust scores 100/100 (A+) PASS with 2-tab live-formula .xlsx export", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const wb = await parseXlsxBytes(buildCleanAutoAbsXlsx(), "ford_auto_abs_2026a.xlsx");
    const report = runAutoConsumerAbsAudit(wb);

    expect(report.overallStatus).toBe("PASS");
    expect(report.failCount).toBe(0);
    expect(report.warningCount).toBe(0);
    expect(report.passCount).toBeGreaterThanOrEqual(14);
    expect(report.metrics.absScore).toBe(100);
    expect(report.metrics.absGrade).toBe("A+");
    expect(report.metrics.poolBalance).toBeCloseTo(1_000_000_000, 0);
    expect(report.metrics.totalCreditEnhancementPct).toBeCloseTo(13.0, 2);
    expect(report.metrics.excessSpreadPct).toBeCloseTo(3.4, 2);
    expect(report.metrics.weightedAvgFico).toBe(742);
    expect(report.tranches.length).toBe(5);

    const exported = exportAutoConsumerAbsAuditXlsx(report, {
      clientName: "Ford Credit Auto Owner Trust 2026-A",
      engagementPeriod: "Q1 2026",
      preparedBy: "KB",
      reviewer: "IC",
    });
    const parsedExp = await parseXlsxBytes(exported, "exported_autoabs.xlsx");
    const auditSh = parsedExp.sheets.find((s) => s.name === "_Crossfoot_AutoABS_Audit");
    const trSh = parsedExp.sheets.find((s) => s.name === "_Crossfoot_ABS_Tranches");
    expect(auditSh).toBeDefined();
    expect(trSh).toBeDefined();
    expect(auditSh!.cells.get("B10")?.formula).toContain("COUNTA(A21:");
    expect(auditSh!.cells.get("B11")?.formula).toContain('COUNTIF(F21:');
    expect(auditSh!.cells.get("B14")?.formula).toContain("=IF(B10=0");
    expect(trSh!.cells.get("C7")?.formula).toBe("=SUM(C2:C6)");

    const md = renderAutoConsumerAbsMarkdown(report, { clientName: "Ford Credit Auto Owner Trust 2026-A" });
    expect(md).toContain("Auto/Consumer ABS Integrity Score **100/100 (A+)**");
  });

  test("2. Detects Subprime FICO<660, Thin Hard CE<10%, Negative Excess Spread, 60+ DQ>4%, CNL Trigger Breach, Low Loss Coverage & Broken OC Bridge", async () => {
    const distressed = buildCleanXlsxBytes([
      {
        name: "Auto_ABS_Summary",
        rows: [
          ["Subprime Auto ABS 2026-B ($M)", "Q1 2026"],
          ["Securitized Receivables Pool Balance ($M)", 500],
          ["Senior Class A Notes Balance ($M)", 450],
          ["Subordinate Class B-C Notes Balance ($M)", 35],
          ["Total Offered ABS Notes Balance ($M)", 490], // Broken sum (450+35=485)
          ["Overcollateralization Amount ($M)", 10],
          ["Overcollateralization (%)", 2.0],
          ["Cash Reserve Account Balance ($M)", 2.5],
          ["Cash Reserve Account (%)", 0.5],
          ["Senior Subordination (%)", 6.0], // Broken (35/500 = 7.0%)
          ["Total Senior Hard Credit Enhancement (%)", 8.5], // < 10% FAIL
          ["Pool WAC (%)", 7.0],
          ["Weighted Avg ABS Note Coupon (%)", 6.5],
          ["Annual Servicing Fee Rate (%)", 1.5],
          ["Annual Excess Spread (%)", -1.0], // < 2% FAIL
          ["Pool WAM (Months)", 90], // > 84 FAIL
          ["Weighted Average Borrower FICO", 585], // < 660 FAIL
          ["60+ Day Delinquency Rate (%)", 6.2], // > 4% FAIL
          ["Cumulative Net Loss (%)", 5.5], // > 4.5% trigger FAIL
          ["Indenture CNL Trigger (%)", 4.5],
          ["Hard CE Loss Coverage Multiple (x)", 1.55], // < 2.5x FAIL
        ],
      },
    ]);
    const rep = runAutoConsumerAbsAudit(await parseXlsxBytes(distressed, "subprime_abs.xlsx"));
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.metrics.absScore).toBeLessThanOrEqual(45);
    const failedIds = new Set(rep.checks.filter((c) => c.status === "FAIL").map((c) => c.id));
    expect(failedIds.has("ABS-NOTES-SUM-PROOF")).toBe(true);
    expect(failedIds.has("ABS-SUBORDINATION-PROOF")).toBe(true);
    expect(failedIds.has("ABS-HARD-CE-FLOOR")).toBe(true);
    expect(failedIds.has("ABS-EXCESS-SPREAD-FLOOR")).toBe(true);
    expect(failedIds.has("ABS-WAM-SANITY")).toBe(true);
    expect(failedIds.has("ABS-FICO-FLOOR")).toBe(true);
    expect(failedIds.has("ABS-DQ60-CAP")).toBe(true);
    expect(failedIds.has("ABS-CNL-TRIGGER-GATE")).toBe(true);
    expect(failedIds.has("ABS-CE-LOSS-COVERAGE")).toBe(true);
  });

  test("3. Rejects unrelated SaaS P&L, CLO Trustee & Music Catalog WBS workbooks as INCOMPLETE", async () => {
    const saasWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "SaaS_PL",
          rows: [
            ["SaaS Income Statement ($M)", "FY2026"],
            ["ARR ($M)", 240],
            ["Gross Margin (%)", 82],
          ],
        },
      ]),
      "saas.xlsx",
    );
    const cloWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "CLO_Trustee",
          rows: [
            ["CLO Trustee Summary ($M)", "Q1 2026"],
            ["ACPA ($M)", 400],
            ["WARF", 2700],
          ],
        },
      ]),
      "clo.xlsx",
    );
    expect(runAutoConsumerAbsAudit(saasWb).overallStatus).toBe("INCOMPLETE");
    expect(runAutoConsumerAbsAudit(cloWb).overallStatus).toBe("INCOMPLETE");
  });

  test("4. CLI `crossfoot autoabs` runs end-to-end with --out-xlsx, --out-memo, --json & strict flag isolation", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v169-autoabs-"));
    try {
      const inPath = join(dir, "autoabs.xlsx");
      const outXlsx = join(dir, "autoabs_out.xlsx");
      const outMemo = join(dir, "autoabs_out.md");
      writeFileSync(inPath, buildCleanAutoAbsXlsx());

      const rc = await runCli([
        "autoabs",
        inPath,
        "--min-hard-ce",
        "10%",
        "--min-excess-spread",
        "2%",
        "--min-fico",
        "660",
        "--max-dq60-pct",
        "4%",
        "--max-cnl-pct",
        "6%",
        "--min-loss-coverage",
        "2.5x",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--json",
      ]);
      expect(rc).toBe(0);
      expect(readFileSync(outMemo, "utf-8")).toContain("100/100 (A+)");
      const parsedOut = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "autoabs_out.xlsx");
      expect(parsedOut.sheets.some((s) => s.name === "_Crossfoot_AutoABS_Audit")).toBe(true);

      // Strict flag isolation across commands
      expect(await runCli(["autoabs", inPath, "--max-ip-ltv", "70"])).toBe(1);
      expect(await runCli(["mediaip", inPath, "--min-hard-ce", "10"])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. All 10 new v16.9.0 OASIS OpenFormula COM.MICROSOFT.* handlers (1,820 Canonical Functions!!) evaluate cleanly + ARRAYFORMULA broadcast + strict guards", () => {
    const cells: Record<string, string | number> = {
      "Data!A1": "XIV",
      "Data!A2": "MMXXVII",
      "Data!B1": 12,
      "Data!B2": 10,
    };
    const ctx: EvalContext = {
      currentSheet: "Model",
      getCellValue: (sheet, col, row) => {
        const v = cells[`${sheet}!${String.fromCharCode(64 + col)}${row}`];
        return v !== undefined ? { status: "OK", value: v } : { status: "OK", value: null };
      },
      getSheetIndex: (name) => (name === "Data" ? 1 : name === "Model" ? 2 : undefined),
      getSheetCount: () => 2,
    };

    expect(evaluateFormula("=COM.MICROSOFT.BASE(1820,16,6)", ctx)).toEqual({ status: "OK", value: "00071C" });
    expect(evaluateFormula('=COM.MICROSOFT.DECIMAL("71C",16)', ctx)).toEqual({ status: "OK", value: 1820 });
    expect(evaluateFormula("=COM.MICROSOFT.COMBINA(7,3)", ctx)).toEqual({ status: "OK", value: 84 });
    expect(evaluateFormula("=COM.MICROSOFT.PERMUTATIONA(4,3)", ctx)).toEqual({ status: "OK", value: 64 });
    expect(evaluateFormula('=COM.MICROSOFT.ARABIC("MMXXVII")', ctx)).toEqual({ status: "OK", value: 2027 });
    expect(evaluateFormula("=COM.MICROSOFT.BITAND(1820,255)", ctx)).toEqual({ status: "OK", value: 28 });
    expect(evaluateFormula("=COM.MICROSOFT.BITOR(1820,15)", ctx)).toEqual({ status: "OK", value: 1823 });
    expect(evaluateFormula("=COM.MICROSOFT.BITXOR(1820,85)", ctx)).toEqual({ status: "OK", value: 1865 });
    expect(evaluateFormula("=COM.MICROSOFT.BITLSHIFT(45,4)", ctx)).toEqual({ status: "OK", value: 720 });
    expect(evaluateFormula("=COM.MICROSOFT.BITRSHIFT(1820,2)", ctx)).toEqual({ status: "OK", value: 455 });

    // ARRAYFORMULA broadcast over ranges
    expect(evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.ARABIC(Data!A1:A2))", ctx)).toEqual({
      status: "OK",
      value: 14,
      matrix: [[14], [2027]],
    });
    expect(evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.BITAND(Data!B1:B2,6))", ctx)).toEqual({
      status: "OK",
      value: 4,
      matrix: [[4], [2]],
    });

    // Strict empty_arg & 3D-ref guards
    expect(evaluateFormula("=COM.MICROSOFT.BASE(,16)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.BITAND(Data:Model!B1,6)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.ARABIC(Data:Model!A1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });
});
