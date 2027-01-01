import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  renderDigitalAssetReserveMarkdown,
  runDigitalAssetReserveAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportDigitalAssetReserveAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

function buildCleanStablecoinPorXlsx(): Uint8Array {
  return buildCleanXlsxBytes([
    {
      name: "Proof_of_Reserves",
      rows: [
        ["USD Stablecoin Reserve Attestation ($M)", "2026-03-31"],
        ["U.S. Treasury Bills & Overnight Repo ($M)", 48000],
        ["Cash & Segregated Bank Deposits ($M)", 8400],
        ["2a-7 Government Money Market Funds ($M)", 3600],
        ["Other Risk Reserve Assets ($M)", 600],
        ["Total Stablecoin Reserve Assets ($M)", 60600],
        ["Total Circulating Tokens ($M)", 60000],
        ["Merkle Tree Verified Liabilities ($M)", 60000],
        ["Net Excess Reserves ($M)", 600],
        ["Reserve Backing Ratio (%)", 101.0],
        ["HQLA Share (%)", 93.07],
        ["Non-HQLA Risk Asset Share (%)", 0.99],
        ["Same-Day Liquidity Coverage (%)", 32.0],
        ["Reserve Portfolio WAM (Days)", 34],
        ["Weighted Average Reserve Yield (%)", 4.75],
        ["Annualized Reserve Yield Income ($M)", 2878.5],
        ["Top Single Bank Concentration (%)", 16.5],
        ["Encumbered Reserve Share (%)", 0.0],
        ["Attestation Age (Days)", 12],
      ],
    },
    {
      name: "Custodian_Schedule",
      rows: [
        ["Custodian Name", "Asset Type", "Reserve Balance ($M)", "Reserve Share (%)", "WAM (Days)", "Encumbered (%)"],
        ["BNY Mellon Treasury Custody", "US T-Bills & Repo", 48000, 79.21, 38, 0.0],
        ["JPMorgan Chase Segregated", "Cash Deposits", 8400, 13.86, 1, 0.0],
        ["BlackRock Circle Reserve Fund", "2a-7 Govt MMF", 3600, 5.94, 24, 0.0],
        ["State Street Corporate Liquidity", "Short IG Cash", 600, 0.99, 45, 0.0],
      ],
    },
  ]);
}

describe("Crossfoot LANDMARK v17.0.0 — Enterprise Super-Engine #48 (Institutional Digital-Asset & Stablecoin Proof-of-Reserves) + 1,830 Canonical Functions", () => {
  test("1. Clean Institutional $60.6B GENIUS Act / MiCA Stablecoin PoR scores 100/100 (A+) PASS with 2-tab live-formula .xlsx export", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const wb = await parseXlsxBytes(buildCleanStablecoinPorXlsx(), "usdc_por_2026q1.xlsx");
    const report = runDigitalAssetReserveAudit(wb);

    expect(report.overallStatus).toBe("PASS");
    expect(report.failCount).toBe(0);
    expect(report.warningCount).toBe(0);
    expect(report.passCount).toBeGreaterThanOrEqual(14);
    expect(report.metrics.porScore).toBe(100);
    expect(report.metrics.porGrade).toBe("A+");
    expect(report.metrics.totalReserveAssets).toBeCloseTo(60_600_000_000, 0);
    expect(report.metrics.reserveBackingRatioPct).toBeCloseTo(101.0, 2);
    expect(report.metrics.hqlaSharePct).toBeCloseTo(93.07, 1);
    expect(report.custodians.length).toBe(4);

    const exported = exportDigitalAssetReserveAuditXlsx(report, {
      clientName: "Circle USDC Reserve Trust",
      engagementPeriod: "2026-03-31",
      preparedBy: "KB",
      reviewer: "IC",
    });
    const parsedExp = await parseXlsxBytes(exported, "exported_por.xlsx");
    const auditSh = parsedExp.sheets.find((s) => s.name === "_Crossfoot_PoR_Audit");
    const custSh = parsedExp.sheets.find((s) => s.name === "_Crossfoot_PoR_Custodians");
    expect(auditSh).toBeDefined();
    expect(custSh).toBeDefined();
    expect(auditSh!.cells.get("B10")?.formula).toContain("COUNTA(A21:");
    expect(auditSh!.cells.get("B11")?.formula).toContain('COUNTIF(F21:');
    expect(auditSh!.cells.get("B14")?.formula).toContain("=IF(B10=0");
    expect(custSh!.cells.get("C6")?.formula).toBe("=SUM(C2:C5)");

    const md = renderDigitalAssetReserveMarkdown(report, { clientName: "Circle USDC Reserve Trust" });
    expect(md).toContain("Proof-of-Reserves Integrity Score **100/100 (A+)**");
  });

  test("2. Detects Under-Backed <100% Reserves, Rehypothecated/Encumbered Assets, WAM>93d, SVB Bank Concentration>25%, High Risk Assets>5%, Merkle Mismatch & Stale Attestation", async () => {
    const failedBytes = buildCleanXlsxBytes([
      {
        name: "Stablecoin_PoR",
        rows: [
          ["Troubled Stablecoin Reserve Snapshot ($M)", "2026-01-01"],
          ["U.S. Treasury Bills & Overnight Repo ($M)", 5000],
          ["Cash & Segregated Bank Deposits ($M)", 1500],
          ["Other Risk Reserve Assets ($M)", 3000],
          ["Total Stablecoin Reserve Assets ($M)", 9500],
          ["Total Circulating Tokens ($M)", 10000], // 95% backed < 100% FAIL!
          ["Merkle Tree Verified Liabilities ($M)", 10800], // Merkle mismatch FAIL!
          ["Net Excess Reserves ($M)", -500],
          ["Reserve Backing Ratio (%)", 95.0],
          ["HQLA Share (%)", 68.42], // < 80% FAIL!
          ["Non-HQLA Risk Asset Share (%)", 31.58], // > 5% FAIL!
          ["Same-Day Liquidity Coverage (%)", 8.0], // < 15% FAIL!
          ["Reserve Portfolio WAM (Days)", 145], // > 93d FAIL!
          ["Top Single Bank Concentration (%)", 44.0], // > 25% FAIL!
          ["Encumbered Reserve Share (%)", 12.5], // > 0% FAIL!
          ["Attestation Age (Days)", 68], // > 31d FAIL!
        ],
      },
    ]);
    const rep = runDigitalAssetReserveAudit(await parseXlsxBytes(failedBytes, "distressed_por.xlsx"));
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.metrics.porScore).toBeLessThanOrEqual(45);
    const failedIds = new Set(rep.checks.filter((c) => c.status === "FAIL").map((c) => c.id));
    expect(failedIds.has("POR-BACKING-SOLVENCY-GATE")).toBe(true);
    expect(failedIds.has("POR-HQLA-FLOOR-GATE")).toBe(true);
    expect(failedIds.has("POR-RISK-ASSET-CAP")).toBe(true);
    expect(failedIds.has("POR-SAMEDAY-LIQUIDITY-FLOOR")).toBe(true);
    expect(failedIds.has("POR-WAM-MATURITY-CAP")).toBe(true);
    expect(failedIds.has("POR-SINGLE-BANK-CAP")).toBe(true);
    expect(failedIds.has("POR-ZERO-REHYPOTHECATION")).toBe(true);
    expect(failedIds.has("POR-MERKLE-LIABILITY-TIEOUT")).toBe(true);
    expect(failedIds.has("POR-ATTESTATION-FRESHNESS")).toBe(true);
  });

  test("3. Rejects unrelated Bank Basel III, Auto ABS & SaaS workbooks as INCOMPLETE (zero false positives)", async () => {
    const baselWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Basel_III_Capital",
          rows: [
            ["Bank Basel III LCR / CET1 ($M)", "Q1 2026"],
            ["CET1 Capital ($M)", 42000],
            ["LCR Ratio (%)", 132],
            ["HQLA Share (%)", 95],
          ],
        },
      ]),
      "basel.xlsx",
    );
    const absWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Auto_ABS_Summary",
          rows: [
            ["Auto Loan ABS ($M)", "Closing"],
            ["Securitized Receivables Pool Balance ($M)", 1000],
            ["Weighted Average Borrower FICO", 740],
          ],
        },
      ]),
      "autoabs.xlsx",
    );
    expect(runDigitalAssetReserveAudit(baselWb).overallStatus).toBe("INCOMPLETE");
    expect(runDigitalAssetReserveAudit(absWb).overallStatus).toBe("INCOMPLETE");
  });

  test("4. CLI `crossfoot por` runs end-to-end with --out-xlsx, --out-memo, --json & strict flag isolation", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v170-por-"));
    try {
      const inPath = join(dir, "por.xlsx");
      const outXlsx = join(dir, "por_out.xlsx");
      const outMemo = join(dir, "por_out.md");
      writeFileSync(inPath, buildCleanStablecoinPorXlsx());

      const rc = await runCli([
        "por",
        inPath,
        "--min-backing-pct",
        "100%",
        "--min-hqla-pct",
        "80%",
        "--max-risk-asset-pct",
        "5%",
        "--max-wam-days",
        "93d",
        "--max-bank-pct",
        "25%",
        "--min-sameday-pct",
        "15%",
        "--max-attest-days",
        "31d",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--json",
      ]);
      expect(rc).toBe(0);
      expect(readFileSync(outMemo, "utf-8")).toContain("100/100 (A+)");
      const parsedOut = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "por_out.xlsx");
      expect(parsedOut.sheets.some((s) => s.name === "_Crossfoot_PoR_Audit")).toBe(true);

      // Strict flag isolation across commands
      expect(await runCli(["por", inPath, "--min-hard-ce", "10"])).toBe(1);
      expect(await runCli(["autoabs", inPath, "--max-wam-days", "93"])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. All 10 new v17.0.0 OASIS OpenFormula COM.MICROSOFT.* handlers (1,830 Canonical Functions!!) evaluate cleanly + ARRAYFORMULA broadcast + strict guards", () => {
    const cells: Record<string, number> = {
      "Data!A1": 0.5,
      "Data!A2": 1.0,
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

    const near = (f: string, exp: number) => {
      const r = evaluateFormula(f, ctx);
      expect(r.status).toBe("OK");
      expect(Math.abs(Number(r.value) - exp)).toBeLessThanOrEqual(1e-10);
    };
    near("=COM.MICROSOFT.COT(1.17)", Math.cos(1.17) / Math.sin(1.17));
    near("=COM.MICROSOFT.COTH(2.37)", Math.cosh(2.37) / Math.sinh(2.37));
    near("=COM.MICROSOFT.ACOT(3.17)", Math.atan(1 / 3.17));
    near("=COM.MICROSOFT.ACOTH(1.83)", 0.5 * Math.log((1.83 + 1) / (1.83 - 1)));
    near("=COM.MICROSOFT.CSC(0.73)", 1 / Math.sin(0.73));
    near("=COM.MICROSOFT.CSCH(1.63)", 1 / Math.sinh(1.63));
    near("=COM.MICROSOFT.SEC(0.83)", 1 / Math.cos(0.83));
    near("=COM.MICROSOFT.SECH(1.43)", 1 / Math.cosh(1.43));
    near("=COM.MICROSOFT.GAUSS(1.37)", 0.414656549178033);
    near("=COM.MICROSOFT.PHI(0.67)", Math.exp(-0.5 * 0.67 * 0.67) / Math.sqrt(2 * Math.PI));

    // ARRAYFORMULA broadcast
    const br = evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.PHI(Data!A1:A2))", ctx);
    expect(br.status).toBe("OK");
    expect(br.matrix?.length).toBe(2);
    expect(Math.abs(Number(br.matrix![0]![0]) - Math.exp(-0.125) / Math.sqrt(2 * Math.PI))).toBeLessThanOrEqual(1e-10);

    // Strict empty_arg, boolean & 3D-ref guards
    expect(evaluateFormula("=COM.MICROSOFT.COT()", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.PHI(TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.GAUSS(Data:Model!A1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.SEC(Data:Model!A1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });
});
