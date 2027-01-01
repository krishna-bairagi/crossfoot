import { describe, expect, test } from "bun:test";
import { spawnSync } from "node:child_process";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  auditColdStorageInfra,
  formatColdStorageInfraMarkdown,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportColdStorageInfraAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

function buildCleanColdStorageBytes(): Uint8Array {
  return buildCleanXlsxBytes([
    {
      name: "ColdStorage_CMBS",
      rows: [
        ["Lineage Logistics Automated Cold-Storage CMBS Portfolio", "FY2026 ($ in USD)"],
        ["Total Pallet Positions", 250_000],
        ["Occupied Pallet Positions", 215_000],
        ["Vacant Pallet Positions", 35_000],
        ["Physical Occupancy (%)", { formula: "=B3/B2", value: 0.86, styleIdx: 4 }],
        ["Economic Occupancy (%)", 88.0],
        ["Annual Pallet Throughput Turns", 14.5],
        ["Avg Monthly Rent ($/pallet/mo)", 28.0],
        ["Storage Revenue ($)", { formula: "=B2*(B6/100)*B8*12", value: 73_920_000 }],
        ["Handling & Warehouse Services Revenue ($)", 46_080_000],
        ["Transportation & Ancillary Revenue ($)", 10_000_000],
        ["Total Cold Storage Revenue ($)", { formula: "=SUM(B9:B11)", value: 130_000_000 }],
        ["Storage Revenue Share (%)", { formula: "=B9/B12", value: 73_920_000 / 130_000_000, styleIdx: 4 }],
        ["Refrigeration Power Expense ($)", 15_600_000],
        ["Warehouse Labor Expense ($)", 36_400_000],
        ["Facility Maintenance Expense ($)", 9_000_000],
        ["Property Tax and Insurance Expense ($)", 9_000_000],
        ["Total Operating Expenses ($)", { formula: "=SUM(B14:B17)", value: 70_000_000 }],
        ["Net Operating Income (NOI) ($)", { formula: "=B12-B18", value: 60_000_000 }],
        ["NOI Margin (%)", { formula: "=B19/B12", value: 60_000_000 / 130_000_000, styleIdx: 4 }],
        ["Power Intensity (kWh/pallet-yr)", 340],
        ["Power Cost to Revenue Ratio (%)", { formula: "=B14/B12", value: 0.12, styleIdx: 4 }],
        ["Maintenance CapEx ($)", 6_000_000],
        ["AFFO ($)", { formula: "=B19-B23", value: 54_000_000 }],
        ["Appraised Property Value ($)", 960_000_000],
        ["Implied Cap Rate (%)", { formula: "=B19/B25", value: 0.0625, styleIdx: 4 }],
        ["Appraised Value per Pallet ($)", { formula: "=B25/B2", value: 3840 }],
        ["Total CMBS Debt ($)", 576_000_000],
        ["CMBS LTV (%)", { formula: "=B28/B25", value: 0.6, styleIdx: 4 }],
        ["Debt Yield (%)", { formula: "=B19/B28", value: 60_000_000 / 576_000_000, styleIdx: 4 }],
        ["Annual Debt Service ($)", 36_000_000],
        ["CMBS DSCR (x)", { formula: "=B19/B31", value: 60_000_000 / 36_000_000 }],
        ["DSRA Balance ($)", 24_000_000],
        ["DSRA Months", 8.0],
        ["Customer Contract WALT (yrs)", 4.6],
        ["Fixed-Commitment Storage Share (%)", 64.0],
      ],
    },
    {
      name: "ColdStorage_Tenants",
      rows: [
        ["Tenant", "Credit Rating", "Pallet Positions", "Monthly Rent ($/pallet/mo)", "Share (%)"],
        ["Tyson Foods Inc.", "BBB", 24_000, 29.0, 9.6],
        ["Nestle North America", "AA-", 22_000, 30.0, 8.8],
        ["Walmart Cold Distribution", "AA", 20_000, 27.5, 8.0],
        ["Kroger Fresh Logistics", "BBB", 18_000, 28.0, 7.2],
      ],
    },
  ]);
}

describe("Crossfoot v20.9.0 — 84th Super-Engine (Cold-Storage & Refrigerated Warehouse CMBS) & 2,190 Canonical Functions", () => {
  test("1. Version & clean Lineage/Americold Cold-Storage CMBS portfolio scores 100/100 A+ PASS", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const wb = await parseXlsxBytes(buildCleanColdStorageBytes(), "lineage_cmbs_2026.xlsx");
    const report = auditColdStorageInfra(wb);
    expect(report.overallStatus).toBe("PASS");
    expect(report.metrics.coldStorageScore).toBe(100);
    expect(report.metrics.coldStorageGrade).toBe("A+");
    expect(report.passCount).toBe(7);
    expect(report.failCount).toBe(0);
    expect(report.metrics.totalPalletPositions).toBe(250_000);
    expect(report.metrics.economicOccupancyPct).toBeCloseTo(88.0, 2);
    expect(report.metrics.noi).toBe(60_000_000);
    expect(report.metrics.ltvPct).toBeCloseTo(60.0, 2);
    expect(report.metrics.debtYieldPct).toBeCloseTo(10.42, 1);
    expect(report.metrics.dscr).toBeCloseTo(1.67, 1);
    expect(report.metrics.igTenantSharePct).toBeCloseTo(100.0, 1);
    expect(report.metrics.maxTenantSharePct).toBeCloseTo(9.6, 1);
  });

  test("2. Adversarial Cold-Storage CMBS catches occupancy breach, thermal leakage >700 kWh, LTV>75%, DY<8%, DSCR<1.20x & subsidiary tenant concentration", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "ColdStorage_Stress",
          rows: [
            ["Distressed Cold-Storage Warehouse CMBS", "FY2026"],
            ["Total Pallet Positions", 100_000],
            ["Occupied Pallet Positions", 62_000],
            ["Vacant Pallet Positions", 38_000],
            ["Physical Occupancy (%)", 62.0],
            ["Economic Occupancy (%)", 64.0], // < 70% FAIL
            ["Storage Revenue ($)", 12_000_000],
            ["Handling & Warehouse Services Revenue ($)", 48_000_000],
            ["Total Cold Storage Revenue ($)", 60_000_000], // Storage share 20% < 25% FAIL
            ["Refrigeration Power Expense ($)", 18_000_000], // 30% > 25% FAIL
            ["Warehouse Labor Expense ($)", 32_000_000],
            ["Total Operating Expenses ($)", 50_000_000],
            ["Net Operating Income (NOI) ($)", 10_000_000], // 16.7% < 22% FAIL
            ["Power Intensity (kWh/pallet-yr)", 780], // > 700 FAIL
            ["Appraised Property Value ($)", 200_000_000],
            ["Total CMBS Debt ($)", 160_000_000], // LTV 80% > 75% FAIL, DY 6.25% < 8% FAIL
            ["Annual Debt Service ($)", 11_000_000], // DSCR 0.91x < 1.20x FAIL
            ["DSRA Months", 2.0], // < 3 mos FAIL
            ["Customer Contract WALT (yrs)", 1.1], // < 1.5 yrs FAIL
            ["Fixed-Commitment Storage Share (%)", 22.0], // < 30% FAIL
          ],
        },
        {
          name: "Tenants",
          rows: [
            ["Tenant", "Credit Rating", "Pallet Positions", "Share (%)"],
            ["Tyson Fresh Meats", "BB-", 18_000, 18.0],
            ["Tyson Poultry USA", "BB-", 12_000, 12.0], // Merged Tyson = 30% > 25% FAIL + 0% IG!
          ],
        },
      ]),
      "distressed_cold.xlsx",
    );
    const report = auditColdStorageInfra(wb);
    expect(report.overallStatus).toBe("FAIL");
    expect(report.metrics.coldStorageScore).toBeLessThanOrEqual(40);
    expect(report.checks.find((c) => c.id === "COLD-01A")?.status).toBe("FAIL");
    expect(report.checks.find((c) => c.id === "COLD-01B")?.status).toBe("FAIL");
    expect(report.checks.find((c) => c.id === "COLD-02A")?.status).toBe("FAIL");
    expect(report.checks.find((c) => c.id === "COLD-02B")?.status).toBe("FAIL");
    expect(report.checks.find((c) => c.id === "COLD-03A")?.status).toBe("FAIL");
    expect(report.checks.find((c) => c.id === "COLD-03B")?.status).toBe("FAIL");
    expect(report.checks.find((c) => c.id === "COLD-04A")?.status).toBe("FAIL");
    expect(report.metrics.maxTenantSharePct).toBeCloseTo(30.0, 1);
  });

  test("3. All 10 v20.9.0 OASIS COM.MICROSOFT.* Tail/Inverse Distribution handlers (2,190 Canonical Functions)", () => {
    const ctx: EvalContext = {
      currentSheet: "Sheet1",
      getCellValue: () => ({ status: "OK", value: null }),
    };
    const cases: Array<[string, string]> = [
      ["=COM.MICROSOFT.EXPONDIST(1.4,0.65,TRUE)", "=EXPONDIST(1.4,0.65,TRUE)"],
      ["=COM.MICROSOFT.WEIBULL(2.6,1.8,3.2,TRUE)", "=WEIBULL(2.6,1.8,3.2,TRUE)"],
      ["=COM.MICROSOFT.BETADIST(0.42,2.5,3.5)", "=BETADIST(0.42,2.5,3.5)"],
      ["=COM.MICROSOFT.BETAINV(0.64,2.5,3.5,10,50)", "=BETAINV(0.64,2.5,3.5,10,50)"],
      ["=COM.MICROSOFT.CHIDIST(9.4,7)", "=CHIDIST(9.4,7)"],
      ["=COM.MICROSOFT.CHIINV(0.15,7)", "=CHIINV(0.15,7)"],
      ["=COM.MICROSOFT.TDIST(1.72,13,2)", "=TDIST(1.72,13,2)"],
      ["=COM.MICROSOFT.TINV(0.08,13)", "=TINV(0.08,13)"],
      ["=COM.MICROSOFT.FDIST(2.35,6,14)", "=FDIST(2.35,6,14)"],
      ["=COM.MICROSOFT.FINV(0.075,6,14)", "=FINV(0.075,6,14)"],
    ];
    for (const [comF, natF] of cases) {
      const rCom = evaluateFormula(comF, ctx);
      const rNat = evaluateFormula(natF, ctx);
      expect(rCom.status).toBe("OK");
      expect(rNat.status).toBe("OK");
      expect(Math.abs(Number(rCom.value) - Number(rNat.value))).toBeLessThanOrEqual(1e-12);
    }
    // Strict guards: empty_arg, boolean on numeric arg, domain bounds, overflow string cum
    expect(evaluateFormula("=COM.MICROSOFT.EXPONDIST(,1,TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=COM.MICROSOFT.WEIBULL(TRUE,2,3,TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula('=COM.MICROSOFT.WEIBULL(1,2,3,"1e309")', ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=COM.MICROSOFT.BETADIST(0.5,2,3,10,5)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=COM.MICROSOFT.TDIST(1.5,10,3)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=COM.MICROSOFT.FINV(0,5,10)", ctx).errorCode).toBe("#NUM!");
  });

  test("4. 2-tab live-formula .xlsx exporter & Markdown IC memo preserve live COUNTA/COUNTIF/SUM/SUMPRODUCT formulas", async () => {
    const wb = await parseXlsxBytes(buildCleanColdStorageBytes(), "lineage_cmbs_2026.xlsx");
    const report = auditColdStorageInfra(wb);
    const md = formatColdStorageInfraMarkdown(report);
    expect(md).toContain("COLD-01A");
    expect(md).toContain("COLD-02B");
    expect(md).toContain("Tyson Foods Inc.");

    const outBytes = exportColdStorageInfraAuditXlsx(report, { clientName: "Lineage 2026-1 CMBS" });
    const parsed = await parseXlsxBytes(outBytes, "coldstorage_out.xlsx");
    expect(parsed.sheets.map((s) => s.name)).toEqual(["_Crossfoot_ColdStorage", "_Crossfoot_CS_Tenants"]);
    const mainSheet = parsed.sheets[0]!;
    expect(mainSheet.cells.get("B10")?.evaluatedValue).toBe(7);
    expect(mainSheet.cells.get("B11")?.evaluatedValue).toBe(7);
    expect(mainSheet.cells.get("B13")?.evaluatedValue).toBe(0);
    expect(mainSheet.cells.get("B14")?.evaluatedValue).toBe("PASS");
    const tenSheet = parsed.sheets[1]!;
    expect(tenSheet.cells.get("E7")?.evaluatedValue).toBe(84_000);
    expect(Number(tenSheet.cells.get("F7")?.evaluatedValue)).toBeCloseTo(2410000 / 84000, 4);
  });

  test("5. CLI `crossfoot coldstorage` end-to-end JSON, --out-xlsx, --out-memo & --fail-on-red", () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v209-cold-"));
    try {
      const inPath = join(dir, "lineage_cmbs.xlsx");
      const outXlsx = join(dir, "cold_out.xlsx");
      const outMemo = join(dir, "cold_memo.md");
      writeFileSync(inPath, buildCleanColdStorageBytes());

      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "coldstorage",
          inPath,
          "--json",
          "--fail-on-red",
          "--out-xlsx",
          outXlsx,
          "--out-memo",
          outMemo,
        ],
        { encoding: "utf-8" },
      );
      expect(res.status).toBe(0);
      const parsed = JSON.parse(res.stdout);
      expect(parsed.overallStatus).toBe("PASS");
      expect(parsed.metrics.coldStorageScore).toBe(100);
      expect(readFileSync(outMemo, "utf-8")).toContain("COLD-01A");
      expect(readFileSync(outXlsx).length).toBeGreaterThan(2000);

      const badFlag = spawnSync("bun", ["run", "packages/cli/src/index.ts", "coldstorage", inPath, "--bogus-flag"], {
        encoding: "utf-8",
      });
      expect(badFlag.status).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  }, 15_000);
});
