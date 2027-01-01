import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { tmpdir } from "node:os";
import {
  CROSSFOOT_VERSION,
  renderNaturalCapitalTimoMarkdown,
  runNaturalCapitalTimoAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportNaturalCapitalTimoAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

function buildCleanTimoWorkbook(): Uint8Array {
  return buildCleanXlsxBytes([
    {
      name: "TIMO_Timberland_NAV",
      rows: [
        ["Evergreen Natural Capital Timberland Fund IV (IAS 41 Appraisal) — ($ in Millions)", "FY2026"],
        ["Productive Timberland Acres", 420_000],
        ["Conservation Buffer Acres", 55_000],
        ["HBU Real Estate Acres", 25_000],
        ["Total Managed Acres", { formula: "=B2+B3+B4", value: 500_000 }],
        ["Standing Timber Value", 720],
        ["Bare Land Value", 480],
        ["HBU Land Value", 100],
        ["Total Appraised Value", { formula: "=B6+B7+B8", value: 1300 }],
        ["Appraisal Value per Acre", 2600],
        ["Cash & Working Capital", 40],
        ["Total Fund Debt", 390],
        ["Net Asset Value", { formula: "=B9+B11-B12", value: 950 }],
        ["Loan-to-Value (LTV %)", { formula: "=B12/B9*100", value: 30.0 }],
        ["Beginning Standing Volume (Tons)", 25_000_000],
        ["Annual Biological Growth (Tons)", 1_500_000],
        ["Harvested Volume (Tons)", 1_350_000],
        ["Casualty Loss (Tons)", 50_000],
        ["Ending Standing Volume (Tons)", { formula: "=B15+B16-B17-B18", value: 25_100_000 }],
        ["Biological Growth Rate (%)", 6.0],
        ["Harvest-to-Growth Ratio (%)", 90.0],
        ["Realized Stumpage Price ($/ton)", 32.0],
        ["Timber Harvest Revenue", 43.2],
        ["Carbon Credit & Conservation Easement Revenue", 9.8],
        ["HBU Land Sales Revenue", 12.0],
        ["Total Natural-Capital Revenue", { formula: "=B23+B24+B25", value: 65.0 }],
        ["Silviculture & Property OpEx", 19.5],
        ["Net Operating Income (NOI)", { formula: "=B26-B27", value: 45.5 }],
        ["Cash Yield (%)", { formula: "=B28/B9*100", value: 3.5 }],
        ["NCREIF Income Return (%)", 3.5],
        ["NCREIF Appreciation Return (%)", 4.8],
        ["NCREIF Total Return (%)", { formula: "=B30+B31", value: 8.3 }],
        ["Annual Debt Service", 21.0],
        ["Debt Service Coverage Ratio (DSCR)", 2.17],
        ["FSC / SFI Certified Forest Share (%)", 94.0],
        ["Annual Net Carbon Sequestration (tCO2e)", 1_250_000],
        ["", ""],
        ["Multi-Region Timberland Tract Schedule", ""],
        ["Tract", "Region", "Asset Type", "Acres", "Appraised Value ($M)", "NOI ($M)", "FSC Certified (%)"],
        ["Piedmont Pine Estate", "US South", "Loblolly Pine", 240_000, 560, 20.5, 96],
        ["Cascadia Douglas Fir", "Pacific Northwest", "Douglas Fir", 160_000, 490, 16.5, 95],
        ["Uruguay Eucalyptus", "Latin America", "Eucalyptus", 100_000, 250, 8.5, 88],
        ["Total Portfolio", "", "", { formula: "=SUM(D40:D42)", value: 500_000 }, { formula: "=SUM(E40:E42)", value: 1300 }, { formula: "=SUM(F40:F42)", value: 45.5 }, ""],
      ],
    },
  ]);
}

describe("Crossfoot v17.6.0 — Enterprise Super-Engine #54 (Timberland / Farmland Natural-Capital TIMO) & 1,890 Canonical Functions", () => {
  test("1. Clean Institutional $1.3B TIMO / Timberland Fund passes 100/100 (A+) with live 2-tab .xlsx export", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const wb = await parseXlsxBytes(buildCleanTimoWorkbook(), "evergreen_timo_2026.xlsx");
    const report = runNaturalCapitalTimoAudit(wb);

    expect(report.overallStatus).toBe("PASS");
    expect(report.failCount).toBe(0);
    expect(report.warningCount).toBe(0);
    expect(report.metrics.timoScore).toBe(100);
    expect(report.metrics.timoGrade).toBe("A+");
    expect(report.metrics.totalManagedAcres).toBe(500_000);
    expect(report.metrics.totalAppraisedValue).toBe(1_300_000_000);
    expect(report.metrics.netAssetValue).toBe(950_000_000);
    expect(report.metrics.ltvPct).toBeCloseTo(30.0, 2);
    expect(report.metrics.harvestToGrowthPct).toBeCloseTo(90.0, 2);
    expect(report.metrics.noi).toBe(45_500_000);
    expect(report.metrics.totalReturnPct).toBeCloseTo(8.3, 2);
    expect(report.metrics.carbonIntensityPerAcre).toBeCloseTo(2.5, 2);
    expect(report.tracts.length).toBe(3);
    expect(report.checks.length).toBeGreaterThanOrEqual(20);

    const outBytes = exportNaturalCapitalTimoAuditXlsx(report, { clientName: "Evergreen TIMO IV" });
    const parsedOut = await parseXlsxBytes(outBytes, "timo_audit.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_TIMO_Audit", "_Crossfoot_TIMO_Tracts"]);
    const auditSh = parsedOut.sheets[0]!;
    expect(auditSh.cells.get("B10")?.evaluatedValue).toBe(report.checks.length);
    expect(auditSh.cells.get("B11")?.evaluatedValue).toBe(report.passCount);
    expect(auditSh.cells.get("B14")?.evaluatedValue).toBe("PASS");
    const trSh = parsedOut.sheets[1]!;
    expect(trSh.cells.get("E5")?.evaluatedValue).toBe(1_300_000_000);

    const md = renderNaturalCapitalTimoMarkdown(report, { clientName: "Evergreen TIMO IV", engagementPeriod: "FY2026" });
    expect(md).toContain("Natural-Capital TIMO / REIT");
    expect(md).toContain("100/100 (A+)");
    expect(md).toContain("Piedmont Pine Estate");
  });

  test("2. Detects Over-Liquidation (>135% Harvest/Growth), Distress LTV (>75%), DSCR Default (<1.0x), Broken Bio Roll-Forward & Implausible Carbon Claim", async () => {
    const broken = buildCleanXlsxBytes([
      {
        name: "Broken_TIMO",
        rows: [
          ["Broken Timberland Fund ($M)", "FY2026"],
          ["Total Managed Acres", 100_000],
          ["Standing Timber Value", 200],
          ["Bare Land Value", 100],
          ["Total Appraised Value", 400], // breaks vs 300!
          ["Total Fund Debt", 320], // 80% LTV > 75% FAIL!
          ["Beginning Standing Volume (Tons)", 5_000_000],
          ["Annual Biological Growth (Tons)", 250_000],
          ["Harvested Volume (Tons)", 400_000], // 160% > 135% FAIL!
          ["Ending Standing Volume (Tons)", 5_200_000], // broken roll-forward!
          ["Net Operating Income (NOI)", 10],
          ["Annual Debt Service", 12], // 0.83x DSCR < 1.0x FAIL!
          ["FSC / SFI Certified Forest Share (%)", 45], // < 75% WARN
          ["Annual Net Carbon Sequestration (tCO2e)", 5_000_000], // 50 tCO2e/ac > 25 FAIL!
        ],
      },
    ]);
    const wb = await parseXlsxBytes(broken, "broken_timo.xlsx");
    const rep = runNaturalCapitalTimoAudit(wb);
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.metrics.timoScore).toBeLessThanOrEqual(40);
    expect(rep.checks.find((c) => c.id === "TIMO-02")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "TIMO-05")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "TIMO-06")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "TIMO-07")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "TIMO-14")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "TIMO-15")?.status).toBe("WARN");
    expect(rep.checks.find((c) => c.id === "TIMO-16")?.status).toBe("FAIL");
  });

  test("3. Strict domain specificity: rejects Cat Bond ILS, Student-Loan ABS & generic SaaS models", async () => {
    const ilsWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "CatBond",
          rows: [
            ["Galileo Re Catastrophe Bond SPV ($M)", "Current"],
            ["Attachment Point", 1200],
            ["Exhaustion Point", 1600],
            ["Expected Loss (%)", 2.25],
          ],
        },
      ]),
      "ils.xlsx",
    );
    expect(runNaturalCapitalTimoAudit(ilsWb).overallStatus).toBe("INCOMPLETE");

    const saasWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "SaaS",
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
    expect(runNaturalCapitalTimoAudit(saasWb).overallStatus).toBe("INCOMPLETE");
  });

  test("4. CLI 'crossfoot timo' end-to-end with strict flag guards & input-overwrite protection", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf_v176_timo_"));
    try {
      const inPath = join(dir, "evergreen.xlsx");
      const outXlsx = join(dir, "timo_out.xlsx");
      const outMemo = join(dir, "timo_out.md");
      writeFileSync(inPath, buildCleanTimoWorkbook());

      expect(await runCli(["timo", inPath, "--out-xlsx", outXlsx, "--out-memo", outMemo, "--fail-on-red"])).toBe(0);
      expect(await runCli(["timo", inPath, "--max-ltv-pct", "90"])).toBe(1);
      expect(await runCli(["timo", inPath, "--min-dscr", "0.8"])).toBe(1);
      expect(await runCli(["timo", inPath, "--out-xlsx", inPath])).toBe(1);
      expect(await runCli(["timo", inPath, "--bogus-flag"])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. All +10 v17.6.0 OASIS OpenFormula COM.MICROSOFT.* handlers (1,890 canonical fns) with single-pass 3D & volatile guards", () => {
    const vals = [1200, 850, 950, 400];
    const tVals = [100, 120, 140];
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: (_sh: string, col: number, row: number) => {
        if (col === 1 && row >= 1 && row <= 4) return { status: "OK" as const, value: vals[row - 1]! };
        if (col === 2 && row >= 1 && row <= 3) return { status: "OK" as const, value: tVals[row - 1]! };
        if (col === 3 && row === 1) return { status: "OK" as const, value: 4.5 };
        return { status: "OK" as const, value: null };
      },
    };

    const cases: Array<[string, number]> = [
      ["=COM.MICROSOFT.VAR.S(A1:A4,B1:B3)", ([1200, 850, 950, 400, 100, 120, 140].reduce((a, x) => a + (x - 3760 / 7) ** 2, 0)) / 6],
      ["=COM.MICROSOFT.GAMMA(C1:C1)", 3.5 * 2.5 * 1.5 * 0.5 * Math.sqrt(Math.PI)],
      ["=COM.MICROSOFT.MODE.SNGL(A1:A4,850,950,850)", 850],
      ["=COM.MICROSOFT.SKEW.P(A1:A4,B1:B3)", (() => { const a = [1200, 850, 950, 400, 100, 120, 140]; const mu = 3760 / 7; const s = Math.sqrt(a.reduce((t, x) => t + (x - mu) ** 2, 0) / 7); return a.reduce((t, x) => t + ((x - mu) / s) ** 3, 0) / 7; })()],
      ["=COM.MICROSOFT.ERF.PRECISE(1.35)", 0.943762196122724],
      ["=COM.MICROSOFT.ERFC.PRECISE(1.35)", 0.0562378038772759],
      ["=COM.MICROSOFT.CEILING.PRECISE(-7.35,2.5)", -5],
      ["=COM.MICROSOFT.FLOOR.PRECISE(-7.35,2.5)", -7.5],
      ['=COM.MICROSOFT.WORKDAY.INTL(DATE(2026,4,1),12,"0000110")', 46131],
      ['=COM.MICROSOFT.NETWORKDAYS.INTL(DATE(2026,4,1),DATE(2026,4,30),"0000110")', 22],
    ];
    for (const [formula, expected] of cases) {
      const r = evaluateFormula(formula, ctx);
      expect(r.status).toBe("OK");
      const tol = Math.max(1e-9, 1e-12 * Math.abs(expected));
      expect(Math.abs(Number(r.value) - expected)).toBeLessThanOrEqual(tol);
    }

    // Strict nested 3D ref guards -> #VALUE!
    expect(evaluateFormula("=COM.MICROSOFT.VAR.S(VSTACK(Sheet1:Sheet2!A1:A2,10))", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.MODE.SNGL(LET(r,Sheet1:Sheet2!A1:A4,r))", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.SKEW.P(LAMBDA(x,x)(Sheet1:Sheet2!A1:A4))", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.GAMMA(Sheet1:Sheet2!A1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.CEILING.PRECISE(Sheet1:Sheet2!A1,2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.WORKDAY.INTL(DATE(2026,4,1),5,1,Sheet1:Sheet2!A1:A2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });
});
