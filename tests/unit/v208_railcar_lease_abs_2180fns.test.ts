import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  CROSSFOOT_VERSION,
  auditRailcarLeaseAbs,
  formatRailcarLeaseAbsMarkdown,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportRailcarLeaseAbsAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

function buildCleanRailcarAbsBytes(): Uint8Array {
  return buildCleanXlsxBytes([
    {
      name: "Railcar_ABS_Model",
      rows: [
        ["TRL 2026-1 Railcar Operating-Lease ABS Securitization Trust", "FY2026 ($ in USD)"],
        ["Total Fleet Railcars", 8_000],
        ["On-Lease Railcars", 7_600],
        ["Idle Railcars", 400],
        ["Fleet Utilization (%)", { formula: "=B3/B2", value: 0.95 }],
        ["WA Fleet Age (yrs)", 12.5],
        ["WA Remaining Useful Life (yrs)", 28.5],
        ["Tank Car Concentration (%)", 0.48],
        ["Appraised Fleet Value (AFV $)", 800_000_000],
        ["Avg Appraised Value per Car ($)", { formula: "=B9/B2", value: 100_000 }],
        ["Avg Monthly Lease Rate ($/car/mo)", 900],
        ["Annual Railcar Lease Revenue ($)", { formula: "=B3*B11*12", value: 82_080_000 }],
        ["Ancillary Per Diem Revenue ($)", 1_920_000],
        ["Total Gross Fleet Revenue ($)", { formula: "=B12+B13", value: 84_000_000 }],
        ["Annual Full-Service Maintenance Expense ($)", 14_000_000],
        ["HM-201 Tank Qualification Reserve ($)", 4_000_000],
        ["Storage & Insurance Expense ($)", 2_000_000],
        ["Servicer Management Fee ($)", 2_000_000],
        ["Total Fleet Operating Expenses ($)", { formula: "=B15+B16+B17+B18", value: 22_000_000 }],
        ["Maintenance to Revenue Ratio (%)", { formula: "=(B15+B16)/B14", value: 18 / 84 }],
        ["Net Cash Flow (NCF $)", { formula: "=B14-B19", value: 62_000_000 }],
        ["Class A Senior ABS Notes ($)", 560_000_000],
        ["Class B Subordinate ABS Notes ($)", 64_000_000],
        ["Total ABS Notes ($)", { formula: "=B22+B23", value: 624_000_000 }],
        ["Class A Senior LTV (%)", { formula: "=B22/B9", value: 0.7 }],
        ["Total ABS LTV (%)", { formula: "=B24/B9", value: 0.78 }],
        ["Overcollateralization OC (%)", { formula: "=1-B26", value: 0.22 }],
        ["Annual Debt Service ($)", 42_000_000],
        ["ABS DSCR (x)", { formula: "=B21/B28", value: 62 / 42 }],
        ["Liquidity Reserve (LRA) Balance ($)", 27_000_000],
        ["Liquidity Reserve (LRA) Months", 9.5],
        ["Lease WALT (yrs)", 4.8],
        ["Anticipated Repayment Date (ARD yrs)", 7.0],
      ],
    },
    {
      name: "Top_Lessees",
      rows: [
        ["Railcar Lessee", "Credit Rating", "Cars", "Monthly Rent ($/mo)", "Share (%)"],
        ["ExxonMobil Chemical", "AA-", 720, 920, 0.09],
        ["Dow Chemical Inc.", "BBB", 640, 900, 0.08],
        ["Archer Daniels Midland (ADM)", "A", 560, 880, 0.07],
        ["Cargill Inc.", "A", 480, 890, 0.06],
      ],
    },
  ]);
}

describe("Crossfoot v20.8.0 — 83rd Super-Engine (Railcar & Rolling-Stock Operating-Lease ABS) & 2,180 Canonical Functions", () => {
  test("1. Version & clean Railcar ABS securitization model scores 100/100 A+ PASS", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const wb = await parseXlsxBytes(buildCleanRailcarAbsBytes(), "trl_2026_1_railcar_abs.xlsx");
    const rep = auditRailcarLeaseAbs(wb);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.watchCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(7);
    expect(rep.metrics.railcarScore).toBe(100);
    expect(rep.metrics.railcarGrade).toBe("A+");
    expect(rep.metrics.totalFleetCars).toBe(8_000);
    expect(rep.metrics.totalLtvPct).toBeCloseTo(78, 1);
    expect(rep.metrics.absDscr).toBeCloseTo(62 / 42, 3);
    expect(rep.metrics.igLesseeSharePct).toBeCloseTo(100, 1);
    expect(rep.lessees.length).toBe(4);
  });

  test("2. Adversarial Railcar ABS catches utilization breach, AAR Rule 88 >50y life, LTV>90%, DSCR Rapid Amort, LRA<6m & subsidiary lessee concentration", async () => {
    const badBytes = buildCleanXlsxBytes([
      {
        name: "Railcar_ABS_Model",
        rows: [
          ["Distressed Railcar Operating-Lease ABS Trust", "FY2026 ($ in USD)"],
          ["Total Fleet Railcars", 5_000],
          ["On-Lease Railcars", 3_500],
          ["Idle Railcars", 1_500],
          ["Fleet Utilization (%)", 0.7], // < 80% FAIL!
          ["WA Fleet Age (yrs)", 33], // > 30 FAIL!
          ["WA Remaining Useful Life (yrs)", 22], // Age + RUL = 55 > 52 AAR Rule 88 FAIL!
          ["Tank Car Concentration (%)", 0.9], // > 85% FAIL!
          ["Appraised Fleet Value (AFV $)", 300_000_000],
          ["Total Gross Fleet Revenue ($)", 40_000_000],
          ["Annual Full-Service Maintenance Expense ($)", 20_000_000], // 50% > 45% FAIL!
          ["Total Fleet Operating Expenses ($)", 22_000_000],
          ["Net Cash Flow (NCF $)", 18_000_000],
          ["Class A Senior ABS Notes ($)", 260_000_000], // 86.7% > 82% FAIL!
          ["Class B Subordinate ABS Notes ($)", 25_000_000],
          ["Total ABS Notes ($)", 285_000_000], // 95% > 90% FAIL!
          ["Annual Debt Service ($)", 20_000_000],
          ["ABS DSCR (x)", 0.9], // < 1.10 Rapid Amort FAIL!
          ["Liquidity Reserve (LRA) Months", 4.0], // < 6.0 FAIL!
          ["Lease WALT (yrs)", 1.5], // < 2.0 FAIL!
        ],
      },
      {
        name: "Top_Lessees",
        rows: [
          ["Railcar Lessee", "Credit Rating", "Cars", "Share (%)"],
          ["ExxonMobil Chemical", "AA-", 1000, 0.2],
          ["ExxonMobil Rail Logistics", "AA-", 600, 0.12], // merges -> 32% > 25% FAIL!
        ],
      },
    ]);
    const wb = await parseXlsxBytes(badBytes, "bad_railcar_abs.xlsx");
    const rep = auditRailcarLeaseAbs(wb);
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.metrics.railcarScore).toBeLessThanOrEqual(40);
    const byId = new Map(rep.checks.map((c) => [c.id, c]));
    expect(byId.get("RAILABS-01A")?.status).toBe("FAIL");
    expect(byId.get("RAILABS-02A")?.status).toBe("FAIL");
    expect(byId.get("RAILABS-02B")?.status).toBe("FAIL");
    expect(byId.get("RAILABS-03A")?.status).toBe("FAIL");
    expect(byId.get("RAILABS-03B")?.status).toBe("FAIL");
    expect(byId.get("RAILABS-04A")?.status).toBe("FAIL");
    expect(rep.metrics.maxLesseeSharePct).toBeCloseTo(32, 1);
  });

  test("3. All 10 v20.8.0 OASIS COM.MICROSOFT.* Classic Distribution handlers (2,180 Canonical Functions)", () => {
    let defCalls = 0;
    const ctx: EvalContext = {
      currentSheet: "Sheet1",
      currentCol: 1,
      currentRow: 1,
      getCellValue: (sh, col, row) => {
        if (sh === "Sheet1" && col === 1 && row === 1) return { status: "OK", value: 1.37 };
        if (sh === "Sheet1" && col === 2 && row === 1) return { status: "ERROR", errorCode: "#REF!", reason: "Circular reference" };
        return { status: "OK", value: null };
      },
      resolveDefinedName: (n) => {
        if (n.toUpperCase() === "ZVAL") {
          defCalls++;
          return "Sheet1!A1";
        }
        return undefined;
      },
    };

    expect(Number(evaluateFormula("=COM.MICROSOFT.NORMSDIST(1.37)", ctx).value)).toBeCloseTo(0.9146565492, 8);
    expect(Number(evaluateFormula("=COM.MICROSOFT.NORMDIST(128,105,16,TRUE)", ctx).value)).toBeCloseTo(0.9247120136, 8);
    expect(Number(evaluateFormula("=COM.MICROSOFT.NORMSINV(0.935)", ctx).value)).toBeCloseTo(1.5141018876, 8);
    expect(Number(evaluateFormula("=COM.MICROSOFT.NORMINV(0.87,105,16)", ctx).value)).toBeCloseTo(123.0222580646, 8);
    expect(Number(evaluateFormula("=COM.MICROSOFT.LOGNORMDIST(6.2,1.2,0.42)", ctx).value)).toBeCloseTo(0.9314955161, 8);
    expect(Number(evaluateFormula("=COM.MICROSOFT.LOGINV(0.76,1.2,0.42)", ctx).value)).toBeCloseTo(4.4666874729, 8);
    expect(Number(evaluateFormula("=COM.MICROSOFT.GAMMADIST(5.2,2.4,1.6,TRUE)", ctx).value)).toBeCloseTo(0.7599302304, 8);
    expect(Number(evaluateFormula("=COM.MICROSOFT.GAMMAINV(0.68,2.4,1.6)", ctx).value)).toBeCloseTo(4.5034093573, 8);
    expect(Number(evaluateFormula("=COM.MICROSOFT.BINOMDIST(5,14,0.32,FALSE)", ctx).value)).toBeCloseTo(0.2088306206, 8);
    expect(Number(evaluateFormula("=COM.MICROSOFT.POISSON(5,3.2,FALSE)", ctx).value)).toBeCloseTo(0.1139793835, 8);

    // Single-pass defined name, Circular preservation & 3D ref rejection
    defCalls = 0;
    expect(evaluateFormula("=COM.MICROSOFT.NORMSDIST(ZVAL)", ctx).status).toBe("OK");
    expect(defCalls).toBe(1);
    const circ = evaluateFormula("=COM.MICROSOFT.NORMSDIST(Sheet1!B1)", ctx);
    expect(circ.status).toBe("ERROR");
    expect(circ.reason).toMatch(/^Circular/i);
    expect(evaluateFormula("=COM.MICROSOFT.NORMSDIST(Sheet1:Sheet2!A1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });

  test("4. 2-tab live-formula .xlsx exporter & Markdown IC memo preserve live COUNTA/COUNTIF/SUM/SUMPRODUCT formulas", async () => {
    const wb = await parseXlsxBytes(buildCleanRailcarAbsBytes(), "trl_2026_1_railcar_abs.xlsx");
    const rep = auditRailcarLeaseAbs(wb);
    const md = formatRailcarLeaseAbsMarkdown(rep);
    expect(md).toContain("Railcar & Rolling-Stock");
    expect(md).toContain("RAILABS-01A");
    expect(md).toContain("ExxonMobil Chemical");

    const xlsxBytes = exportRailcarLeaseAbsAuditXlsx(rep, {
      clientName: "TRL 2026-1 Trust",
      engagementPeriod: "FY2026",
      preparedBy: "KB",
      reviewer: "IC",
    });
    const parsed = await parseXlsxBytes(xlsxBytes, "railcar_audit.xlsx");
    expect(parsed.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Railcar_ABS", "_Crossfoot_Railcar_Lessees"]);
    const mainSheet = parsed.sheets[0]!;
    expect(mainSheet.cells.get("B10")?.evaluatedValue).toBe(rep.checks.length);
    expect(mainSheet.cells.get("B11")?.evaluatedValue).toBe(rep.passCount);
    expect(mainSheet.cells.get("B13")?.evaluatedValue).toBe(0);
    expect(mainSheet.cells.get("B14")?.evaluatedValue).toBe("PASS");
    const lesSheet = parsed.sheets[1]!;
    expect(lesSheet.cells.get("E6")?.evaluatedValue).toBe(2400);
  });

  test("5. CLI `crossfoot railcarabs` end-to-end JSON, --out-xlsx, --out-memo & --fail-on-red", () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v208-railcar-"));
    try {
      const inPath = join(dir, "trl_2026_1.xlsx");
      const outXlsx = join(dir, "railcar_out.xlsx");
      const outMemo = join(dir, "railcar_memo.md");
      writeFileSync(inPath, buildCleanRailcarAbsBytes());

      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "railcarabs",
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
      expect(parsed.metrics.railcarScore).toBe(100);
      expect(readFileSync(outMemo, "utf-8")).toContain("RAILABS-01A");
      expect(readFileSync(outXlsx).length).toBeGreaterThan(2000);

      const badFlag = spawnSync("bun", ["run", "packages/cli/src/index.ts", "railcarabs", inPath, "--bogus-flag"], {
        encoding: "utf-8",
      });
      expect(badFlag.status).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  }, 15_000);
});
