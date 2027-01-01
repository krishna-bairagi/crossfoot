import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { tmpdir } from "node:os";
import {
  CROSSFOOT_VERSION,
  renderCatBondIlsMarkdown,
  runCatBondIlsAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportCatBondIlsAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

function buildCleanIlsWorkbook(): Uint8Array {
  return buildCleanXlsxBytes([
    {
      name: "ILS_CatBond_SPV",
      rows: [
        ["Galileo Re Ltd. Series 2026-1 (Rule 144A Catastrophe Bond SPV) — ($ in Millions)", "Current"],
        ["Catastrophe Bond Principal Notional", 400],
        ["US Treasury MMF Collateral", 385],
        ["Cash & Accrued Collateral", 15],
        ["Total SPV Collateral Trust Assets", { formula: "=B3+B4", value: 400 }],
        ["SPV Collateral Coverage (%)", { formula: "=B5/B2*100", value: 100.0 }],
        ["Attachment Point", 1200],
        ["Exhaustion Point", 1600],
        ["Layer Width", { formula: "=B8-B7", value: 400 }],
        ["Attachment Probability (%)", 3.10],
        ["Expected Loss (%)", 2.25],
        ["Exhaustion Probability (%)", 1.45],
        ["1-in-100 Year PML", 1350],
        ["1-in-250 Year PML", 1850],
        ["Collateral Yield (%)", 5.20],
        ["Risk Spread (%)", 6.75],
        ["Total Coupon (%)", { formula: "=B15+B16", value: 11.95 }],
        ["Risk Multiple", { formula: "=B16/B11", value: 3.00 }],
        ["Net Excess Spread (%)", { formula: "=B16-B11", value: 4.50 }],
        ["Trapped Collateral", 24],
        ["Trapped Collateral (%)", { formula: "=B20/B2*100", value: 6.0 }],
        ["Extension Spread (bps)", 50],
        ["Annual Aggregate Retention Erosion (%)", 22.0],
        ["", ""],
        ["Rule 144A Cat Bond Tranche Schedule", ""],
        ["Tranche", "Class", "Trigger", "Principal Notional ($M)", "Expected Loss (%)", "Risk Spread (%)", "Risk Multiple", "Maturity"],
        ["Series 2026-A", "Class A", "PCS Index Per-Occurrence", 250, 1.80, 5.40, 3.00, 2029],
        ["Series 2026-B", "Class B", "PCS Index Annual Aggregate", 150, 3.00, 9.00, 3.00, 2029],
        ["Total Cat Bond Notional", "", "", { formula: "=SUM(D27:D28)", value: 400 }, "", "", "", ""],
      ],
    },
  ]);
}

describe("Crossfoot v17.5.0 — Enterprise Super-Engine #53 (ILS / Rule 144A Catastrophe Bonds) & 1,880 Canonical Functions", () => {
  test("1. Clean Institutional Rule 144A Catastrophe Bond SPV passes 100/100 (A+) with live 2-tab .xlsx export", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const wb = await parseXlsxBytes(buildCleanIlsWorkbook(), "galileo_re_2026.xlsx");
    const report = runCatBondIlsAudit(wb);

    expect(report.overallStatus).toBe("PASS");
    expect(report.failCount).toBe(0);
    expect(report.warningCount).toBe(0);
    expect(report.metrics.ilsScore).toBe(100);
    expect(report.metrics.ilsGrade).toBe("A+");
    expect(report.metrics.principalNotional).toBe(400_000_000);
    expect(report.metrics.collateralTrustAssets).toBe(400_000_000);
    expect(report.metrics.collateralCoveragePct).toBeCloseTo(100.0, 2);
    expect(report.metrics.layerWidth).toBe(400_000_000);
    expect(report.metrics.totalCouponPct).toBeCloseTo(11.95, 2);
    expect(report.metrics.riskMultiple).toBeCloseTo(3.0, 2);
    expect(report.metrics.netExcessSpreadPct).toBeCloseTo(4.5, 2);
    expect(report.tranches.length).toBe(2);
    expect(report.metrics.scheduleWeightedElPct).toBeCloseTo(2.25, 2);
    expect(report.metrics.scheduleWeightedSpreadPct).toBeCloseTo(6.75, 2);
    expect(report.checks.length).toBeGreaterThanOrEqual(20);

    const outBytes = exportCatBondIlsAuditXlsx(report, { clientName: "Galileo Re Ltd." });
    const parsedOut = await parseXlsxBytes(outBytes, "ils_audit.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_ILS_Audit", "_Crossfoot_ILS_Tranches"]);
    const auditSh = parsedOut.sheets[0]!;
    expect(auditSh.cells.get("B10")?.evaluatedValue).toBe(report.checks.length);
    expect(auditSh.cells.get("B11")?.evaluatedValue).toBe(report.passCount);
    expect(auditSh.cells.get("B14")?.evaluatedValue).toBe("PASS");
    const trSh = parsedOut.sheets[1]!;
    expect(trSh.cells.get("D4")?.evaluatedValue).toBe(400_000_000);

    const md = renderCatBondIlsMarkdown(report);
    expect(md).toContain("Insurance-Linked Securities (ILS)");
    expect(md).toContain("100/100 (A+)");
    expect(md).toContain("Series 2026-A");
  });

  test("2. Detects Under-Collateralized SPV (<100%), Actuarial Probability Inversion (AP < EL), Negative Carry Multiple (<1x), Inverted Seniority & High Trapping", async () => {
    const brokenBytes = buildCleanXlsxBytes([
      {
        name: "Broken_CatBond",
        rows: [
          ["Broken Re 2026-1 (Catastrophe Bond SPV) — ($ in Millions)", "Current"],
          ["Catastrophe Bond Principal Notional", 400],
          ["Total SPV Collateral Trust Assets", 370],
          ["SPV Collateral Coverage (%)", 92.5],
          ["Attachment Point", 1500],
          ["Exhaustion Point", 1200],
          ["Attachment Probability (%)", 2.0],
          ["Expected Loss (%)", 4.5],
          ["Exhaustion Probability (%)", 5.1],
          ["1-in-100 Year PML", 1800],
          ["1-in-250 Year PML", 1400],
          ["Collateral Yield (%)", 5.0],
          ["Risk Spread (%)", 3.6],
          ["Total Coupon (%)", 8.6],
          ["Risk Multiple", 0.80],
          ["Trapped Collateral", 100],
          ["Trapped Collateral (%)", 25.0],
          ["Extension Spread (bps)", 500],
          ["Annual Aggregate Retention Erosion (%)", 68.0],
          ["Tranche", "Class", "Trigger", "Principal Notional ($M)", "Expected Loss (%)", "Risk Spread (%)", "Maturity"],
          ["Class A-1", "Class A", "Indemnity", 250, 5.0, 8.0, 2029],
          ["Class B-1", "Class B", "Indemnity", 150, 2.0, 4.0, 2029],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(brokenBytes, "broken_ils.xlsx");
    const report = runCatBondIlsAudit(wb);

    expect(report.overallStatus).toBe("FAIL");
    expect(report.metrics.ilsScore).toBeLessThanOrEqual(40);
    expect(report.metrics.ilsGrade).toBe("F");
    expect(report.checks.find((c) => c.id === "ILS-02")?.status).toBe("FAIL"); // <100% collateral
    expect(report.checks.find((c) => c.id === "ILS-04")?.status).toBe("FAIL"); // Exhaustion < Attachment
    expect(report.checks.find((c) => c.id === "ILS-06")?.status).toBe("FAIL"); // AP < EL < EP
    expect(report.checks.find((c) => c.id === "ILS-08")?.status).toBe("FAIL"); // PML 250 < PML 100
    expect(report.checks.find((c) => c.id === "ILS-11")?.status).toBe("FAIL"); // Risk multiple 0.8x < 1.0x
    expect(report.checks.find((c) => c.id === "ILS-12")?.status).toBe("FAIL"); // Negative net excess spread
    expect(report.checks.find((c) => c.id === "ILS-14")?.status).toBe("WARN"); // 25% trapped > 15%
    expect(report.checks.find((c) => c.id === "ILS-15")?.status).toBe("FAIL"); // 500 bps > 360 bps spread
    expect(report.checks.find((c) => c.id === "ILS-16")?.status).toBe("WARN"); // 68% aggregate erosion > 50%
    expect(report.checks.find((c) => c.id === "ILS-20")?.status).toBe("FAIL"); // Seniority inversion
  });

  test("3. Strict domain specificity: rejects Student-Loan ABS, Credit-Card Master Trust & generic SaaS models", async () => {
    const slabsWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "FFELP_Trust",
          rows: [
            ["Navient FFELP Student Loan Trust ($M)", "Current"],
            ["Student Loan Pool Balance", 1000],
            ["Total Parity Ratio (%)", 104.0],
            ["Special Allowance Payment (SAP Spread %)", 1.35],
          ],
        },
      ]),
      "slabs.xlsx",
    );
    expect(runCatBondIlsAudit(slabsWb).overallStatus).toBe("INCOMPLETE");

    const saasWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "SaaS_KPI",
          rows: [
            ["Acme SaaS ARR & Net Dollar Retention ($M)", "FY2026"],
            ["Ending ARR", 240],
            ["Net Dollar Retention (%)", 122],
            ["LTV / CAC", 5.2],
          ],
        },
      ]),
      "saas.xlsx",
    );
    expect(runCatBondIlsAudit(saasWb).overallStatus).toBe("INCOMPLETE");
  });

  test("4. CLI 'crossfoot ils' end-to-end with strict Rule 144A 100% collateral floor & flag guards", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf_v175_ils_"));
    try {
      const inPath = join(dir, "galileo_re.xlsx");
      const outXlsx = join(dir, "ils_out.xlsx");
      const outMemo = join(dir, "ils_out.md");
      writeFileSync(inPath, buildCleanIlsWorkbook());

      const okCode = await runCli(["ils", inPath, "--out-xlsx", outXlsx, "--out-memo", outMemo, "--fail-on-red"]);
      expect(okCode).toBe(0);

      // Non-overridable 100% Rule 144A collateralization floor
      expect(await runCli(["ils", inPath, "--min-collateral-pct", "95"])).toBe(1);
      // Unknown flag rejection
      expect(await runCli(["ils", inPath, "--bogus-flag"])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. All +10 v17.5.0 OASIS OpenFormula COM.MICROSOFT.* Statistical Quantile & Variance handlers (1,880 canonical fns)", () => {
    const vals = [1200, 850, 950, 400];
    const tVals = [100, 120, 140, 160];
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: (_sh: string, col: number, row: number) => {
        if (col === 1 && row >= 1 && row <= 4) return { status: "OK" as const, value: vals[row - 1]! };
        if (col === 2 && row >= 1 && row <= 4) return { status: "OK" as const, value: tVals[row - 1]! };
        if (col === 3 && row === 1) return { status: "OK" as const, value: Infinity };
        if (col === 3 && row === 2) return { status: "OK" as const, value: 10 };
        return { status: "OK" as const, value: null };
      },
    };

    const cases: Array<[string, number]> = [
      ["=COM.MICROSOFT.PERCENTILE.INC(A1:A4,0.68)", 960],
      ["=COM.MICROSOFT.PERCENTILE.EXC(A1:A4,0.64)", 1000],
      ["=COM.MICROSOFT.QUARTILE.INC(B1:B4,3)", 145],
      ["=COM.MICROSOFT.QUARTILE.EXC(B1:B4,1)", 105],
      ["=COM.MICROSOFT.PERCENTRANK.INC(A1:A4,910,4)", 0.5333],
      ["=COM.MICROSOFT.PERCENTRANK.EXC(A1:A4,910,4)", 0.52],
      ["=COM.MICROSOFT.RANK.EQ(120,B1:B4,1)", 2],
      ["=COM.MICROSOFT.STDEV.P(A1:A4,B1:B3)", Math.sqrt(([1200, 850, 950, 400, 100, 120, 140].reduce((a, x) => a + (x - 3760 / 7) ** 2, 0)) / 7)],
      ["=COM.MICROSOFT.STDEV.S(A1:A4,B1:B3)", Math.sqrt(([1200, 850, 950, 400, 100, 120, 140].reduce((a, x) => a + (x - 3760 / 7) ** 2, 0)) / 6)],
      ["=COM.MICROSOFT.VAR.P(A1:A4,B1:B3)", ([1200, 850, 950, 400, 100, 120, 140].reduce((a, x) => a + (x - 3760 / 7) ** 2, 0)) / 7],
    ];
    for (const [formula, expected] of cases) {
      const res = evaluateFormula(formula, ctx);
      expect(res.status).toBe("OK");
      expect(Math.abs(Number(res.value) - expected)).toBeLessThanOrEqual(1e-9);
    }

    // Strict guards: 3D refs -> #VALUE!, non-finite -> #NUM!, empty_arg -> #VALUE!, booleans -> #VALUE!
    expect(evaluateFormula("=COM.MICROSOFT.PERCENTILE.INC(Sheet1:Sheet2!A1:A4,0.5)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.QUARTILE.EXC(Sheet1:Sheet2!B1:B4,1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.STDEV.P(C1:C2)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=COM.MICROSOFT.STDEV.S(10,TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.VAR.P(10,)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.RANK.EQ(120,Sheet1:Sheet2!B1:B4,1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });
});
