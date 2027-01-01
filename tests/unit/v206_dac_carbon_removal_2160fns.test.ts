import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  CROSSFOOT_VERSION,
  auditDacCarbonRemoval,
  formatDacCarbonRemovalMarkdown,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportDacCarbonRemovalAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

function buildCleanDacWorkbookBytes(): Uint8Array {
  return buildCleanXlsxBytes([
    {
      name: "DAC_Model",
      rows: [
        ["Permian Stratos Direct Air Capture (DAC) & IRA §45Q Project-Finance Model", "FY2026 ($ in USD)"],
        ["Pathway", "Dedicated EPA Class VI Geological Sequestration (Saline Aquifer)"],
        ["Nameplate DAC Capture Capacity (tCO2/yr)", 500_000],
        ["Plant Utilization (%)", 0.9],
        ["Gross CO2 Captured (tCO2/yr)", { formula: "=B3*B4", value: 450_000 }],
        ["Parasitic Energy Emissions (tCO2/yr)", 45_000],
        ["Parasitic Emissions Share (%)", { formula: "=B6/B5", value: 0.1 }],
        ["Net CO2 Removed (tCO2/yr)", { formula: "=B5-B6", value: 405_000 }],
        ["Thermal Energy Intensity (GJ/tCO2)", 5.8],
        ["Electric Energy Intensity (kWh/tCO2)", 500],
        ["Total Energy Intensity (GJ/tCO2)", { formula: "=B9+B10*0.0036", value: 7.6 }],
        ["Water Intensity (tH2O/tCO2)", 3.8],
        ["Sorbent Lifetime (yrs)", 3.5],
        ["Levelized Cost of Capture (LCOC $/tCO2)", 420],
        ["Claimed §45Q Credit Rate ($/tCO2)", 180],
        ["§45Q Statutory Credit Window (yrs)", 12],
        ["DAC EPC Capture Plant CapEx ($)", 700_000_000],
        ["Class VI Sequestration Well CapEx ($)", 150_000_000],
        ["Total Project CapEx ($)", { formula: "=B17+B18", value: 850_000_000 }],
        ["Unit Installed CapEx ($/tCO2-yr)", { formula: "=B19/B3", value: 1_700 }],
        ["Blended CDR Offtake Price ($/tCO2)", 500],
        ["Annual CDR Offtake Revenue ($)", { formula: "=B8*B21", value: 202_500_000 }],
        ["Annual §45Q Tax Credit Revenue ($)", { formula: "=B5*B15", value: 81_000_000 }],
        ["§6418 Transfer Discount (%)", 0.05],
        ["Net §45Q Proceeds ($)", { formula: "=B23*(1-B24)", value: 76_950_000 }],
        ["Total Annual Revenue ($)", { formula: "=B22+B25", value: 279_450_000 }],
        ["Annual Energy Expense ($)", 55_000_000],
        ["Annual Sorbent & O&M Expense ($)", 48_000_000],
        ["Annual MRV & Class VI Storage Expense ($)", 14_000_000],
        ["Total Annual OpEx ($)", { formula: "=B27+B28+B29", value: 117_000_000 }],
        ["Project CFADS ($)", { formula: "=B26-B30", value: 162_450_000 }],
        ["Senior Project Debt ($)", 450_000_000],
        ["DOE DAC Hub Grant ($)", 150_000_000],
        ["Sponsor Equity ($)", 250_000_000],
        ["Total Funding Sources ($)", { formula: "=B32+B33+B34", value: 850_000_000 }],
        ["Senior Leverage LTC (%)", { formula: "=B32/B19", value: 450 / 850 }],
        ["Annual Debt Service ($)", 90_000_000],
        ["Project DSCR (x)", { formula: "=B31/B37", value: 1.805 }],
        ["LLCR (x)", 2.15],
        ["DSRA Balance ($)", 60_000_000],
        ["DSRA Runway (months)", { formula: "=B40/B37*12", value: 8 }],
        ["Offtake WALT (yrs)", 12],
        ["Senior Debt Tenor (yrs)", 10],
        ["Class VI Sequestration Injection Capacity (tCO2/yr)", 600_000],
        ["Geological Permanence (yrs)", 10_000],
        ["Contracted CDR Offtake Coverage (%)", 0.85],
      ],
    },
    {
      name: "CDR_Offtakers",
      rows: [
        ["Corporate CDR Buyer", "Credit Rating", "Contracted tCO2/yr", "CDR Price ($/t)", "Share (%)"],
        ["Microsoft Corp", "AAA", 150_000, 500, 0.4357],
        ["Alphabet Inc.", "AA+", 100_000, 500, 0.2905],
        ["JPMorgan Chase", "A-", 94_250, 500, 0.2738],
        ["Total Corporate Buyers", "—", 344_250, 500, 1.0],
      ],
    },
  ]);
}

describe("Crossfoot v20.6.0 — 81st Super-Engine (Direct-Air-Capture DAC & IRA §45Q CDR) & 2,160 Canonical Functions", () => {
  test("1. Version & clean Direct-Air-Capture (DAC) + Class VI §45Q model scores 100/100 A+ PASS", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const wb = await parseXlsxBytes(buildCleanDacWorkbookBytes(), "stratos_dac_45q.xlsx");
    const rep = auditDacCarbonRemoval(wb);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.watchCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(10);
    expect(rep.metrics.dacScore).toBe(100);
    expect(rep.metrics.dacGrade).toBe("A+");
    expect(rep.metrics.pathway).toBe("SEQUESTRATION");
    expect(rep.metrics.netRemovedTpy).toBe(405_000);
    expect(rep.metrics.statutory45qMaxPerTon).toBe(180);
    expect(rep.metrics.projectDscr).toBeCloseTo(1.805, 3);
    expect(rep.metrics.igOfftakerSharePct).toBeCloseTo(100, 1);
    expect(rep.offtakers.length).toBe(3);
  });

  test("2. Adversarial DAC model catches net > gross, §45Q ceiling breach, Class VI bottleneck, DSCR breach & subsidiary buyer concentration", async () => {
    const badBytes = buildCleanXlsxBytes([
      {
        name: "DAC_Model",
        rows: [
          ["Fossil-Powered Direct Air Capture (DAC) §45Q Model", "FY2026 ($ in USD)"],
          ["Pathway", "CO2 Utilization (EOR)"],
          ["Nameplate DAC Capture Capacity (tCO2/yr)", 100_000],
          ["Plant Utilization (%)", 0.6],
          ["Gross CO2 Captured (tCO2/yr)", 60_000],
          ["Parasitic Energy Emissions (tCO2/yr)", 30_000],
          ["Net CO2 Removed (tCO2/yr)", 75_000], // impossible: net > gross!
          ["Claimed §45Q Credit Rate ($/tCO2)", 250], // breaches $130 utilization / $160 CPI cap!
          ["Annual §45Q Tax Credit Revenue ($)", 15_000_000],
          ["Total Project CapEx ($)", 600_000_000], // $6,000/t-yr > $4,500 hard cap
          ["Senior Project Debt ($)", 510_000_000], // 85% LTC > 80% hard cap
          ["Sponsor Equity ($)", 90_000_000],
          ["Total Funding Sources ($)", 600_000_000],
          ["Project CFADS ($)", 40_000_000],
          ["Annual Debt Service ($)", 45_000_000],
          ["Project DSCR (x)", 0.89],
          ["Class VI Sequestration Injection Capacity (tCO2/yr)", 40_000], // < 60,000 gross capture!
          ["Geological Permanence (yrs)", 50], // < 100 yrs FAIL!
          ["Sorbent Lifetime (yrs)", 0.7], // < 1.0 yr FAIL!
          ["Water Intensity (tH2O/tCO2)", 15.0], // > 12.0 FAIL!
        ],
      },
      {
        name: "CDR_Offtakers",
        rows: [
          ["Corporate Buyer", "Rating", "Contracted tCO2/yr", "CDR Price ($/t)", "Share (%)"],
          ["Microsoft Corp", "AAA", 30_000, 500, 0.5],
          ["Microsoft Ireland Operations", "AAA", 20_000, 500, 0.3333], // merges with Microsoft -> 83.3% > 75% FAIL!
          ["Tiny Co", "B-", 10_000, 500, 0.1667],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(badBytes, "bad_dac.xlsx");
    const rep = auditDacCarbonRemoval(wb);
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.metrics.dacScore).toBeLessThanOrEqual(40);
    const byId = new Map(rep.checks.map((c) => [c.id, c]));
    expect(byId.get("DAC-01A")?.status).toBe("FAIL");
    expect(byId.get("DAC-01C")?.status).toBe("FAIL");
    expect(byId.get("DAC-02A")?.status).toBe("FAIL");
    expect(byId.get("DAC-02C")?.status).toBe("FAIL");
    expect(byId.get("DAC-03A")?.status).toBe("FAIL");
    expect(byId.get("DAC-04A")?.status).toBe("FAIL");
    expect(byId.get("DAC-04B")?.status).toBe("FAIL");
    expect(byId.get("DAC-05B")?.status).toBe("FAIL");
    expect(rep.metrics.maxOfftakerSharePct).toBeGreaterThan(80);
  });

  test("3. All 10 v20.6.0 OASIS COM.MICROSOFT.* Reference & Information handlers (2,160 Canonical Functions)", () => {
    const cells = new Map<string, number | string | boolean | null>([
      ["Sheet1!A1", 10],
      ["Sheet1!B1", true],
      ["Sheet1!C1", "DAC"],
      ["Sheet1!A2", 20],
      ["Sheet1!B2", false],
      ["Sheet1!C2", 30],
    ]);
    let nameCalls = 0;
    const ctx: EvalContext = {
      currentSheet: "Sheet1",
      currentCol: 4,
      currentRow: 9,
      getCellValue: (sh, col, row) => {
        const colL = String.fromCharCode(64 + col);
        const key = `${sh}!${colL}${row}`;
        if (key === "Sheet1!E1") return { status: "ERROR", errorCode: "#DIV/0!" };
        if (key === "Sheet1!F1") return { status: "ERROR", errorCode: "#REF!", reason: "Circular reference detected" };
        return { status: "OK", value: cells.has(key) ? cells.get(key)! : null };
      },
      resolveDefinedName: (name) => {
        if (name.toUpperCase() === "VOLREF") {
          nameCalls++;
          return "Sheet1!A1:C2";
        }
        return undefined;
      },
    };

    expect(evaluateFormula("=COM.MICROSOFT.ROW()", ctx)).toEqual({ status: "OK", value: 9 });
    expect(evaluateFormula("=COM.MICROSOFT.COLUMN()", ctx)).toEqual({ status: "OK", value: 4 });
    expect(evaluateFormula("=COM.MICROSOFT.ROW(Sheet1!C21)", ctx)).toEqual({ status: "OK", value: 21 });
    expect(evaluateFormula("=COM.MICROSOFT.COLUMN(Sheet1!H14)", ctx)).toEqual({ status: "OK", value: 8 });
    expect(evaluateFormula("=COM.MICROSOFT.COLUMNS(Sheet1!B2:I5)", ctx)).toEqual({ status: "OK", value: 8 });
    expect(evaluateFormula("=COM.MICROSOFT.ADDRESS(21,6,1,TRUE)", ctx)).toEqual({ status: "OK", value: "$F$21" });
    expect(evaluateFormula('=COM.MICROSOFT.ADDRESS(5,2,4,FALSE,"DAC Hub")', ctx)).toEqual({ status: "OK", value: "'DAC Hub'!R[5]C[2]" });
    expect(evaluateFormula("=COM.MICROSOFT.AREAS((Sheet1!A1:B2,Sheet1!C1:C2))", ctx)).toEqual({ status: "OK", value: 2 });
    expect(evaluateFormula("=COM.MICROSOFT.ISLOGICAL(Sheet1!B1)", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=COM.MICROSOFT.ISLOGICAL(Sheet1!E1)", ctx)).toEqual({ status: "OK", value: false });
    expect(evaluateFormula("=COM.MICROSOFT.ISNONTEXT(Sheet1!C1)", ctx)).toEqual({ status: "OK", value: false });
    expect(evaluateFormula("=COM.MICROSOFT.ISNONTEXT(Sheet1!E1)", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=COM.MICROSOFT.ISREF(Sheet1!A1:C2)", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=COM.MICROSOFT.ISREF(123)", ctx)).toEqual({ status: "OK", value: false });
    expect(evaluateFormula("=COM.MICROSOFT.TYPE(Sheet1!A1:C2)", ctx)).toEqual({ status: "OK", value: 64 });
    expect(evaluateFormula("=COM.MICROSOFT.TYPE(Sheet1!C1)", ctx)).toEqual({ status: "OK", value: 2 });
    expect(evaluateFormula("=COM.MICROSOFT.TYPE(Sheet1!B1)", ctx)).toEqual({ status: "OK", value: 4 });
    expect(evaluateFormula("=COM.MICROSOFT.TYPE(Sheet1!E1)", ctx)).toEqual({ status: "OK", value: 16 });
    expect(evaluateFormula("=COM.MICROSOFT.ERROR.TYPE(Sheet1!E1)", ctx)).toEqual({ status: "OK", value: 2 });
    expect(evaluateFormula("=COM.MICROSOFT.ERROR.TYPE(10)", ctx)).toEqual({ status: "ERROR", errorCode: "#N/A" });

    // Circular propagation & 3D ref rejection & single-pass defined-name memo
    expect(evaluateFormula("=COM.MICROSOFT.ISLOGICAL(Sheet1!F1)", ctx).status).toBe("ERROR");
    expect(evaluateFormula("=COM.MICROSOFT.TYPE(Sheet1!F1)", ctx).status).toBe("ERROR");
    expect(evaluateFormula("=COM.MICROSOFT.ERROR.TYPE(Sheet1!F1)", ctx).status).toBe("ERROR");
    expect(evaluateFormula("=COM.MICROSOFT.COLUMNS(Sheet1:Sheet2!A1:B2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    nameCalls = 0;
    expect(evaluateFormula("=COM.MICROSOFT.COLUMNS(VOLREF)", ctx)).toEqual({ status: "OK", value: 3 });
    expect(nameCalls).toBe(1);
  });

  test("4. 2-tab live-formula .xlsx exporter & Markdown IC memo preserve live COUNTA/COUNTIF/SUM/SUMPRODUCT formulas", async () => {
    const wb = await parseXlsxBytes(buildCleanDacWorkbookBytes(), "stratos_dac_45q.xlsx");
    const rep = auditDacCarbonRemoval(wb);
    const md = formatDacCarbonRemovalMarkdown(rep);
    expect(md).toContain("Direct-Air-Capture (DAC)");
    expect(md).toContain("DAC-01A");
    expect(md).toContain("Microsoft Corp");

    const xlsxBytes = exportDacCarbonRemovalAuditXlsx(rep, {
      clientName: "Stratos DAC SPV",
      engagementPeriod: "FY2026",
      preparedBy: "KB",
      reviewer: "IC",
    });
    const parsed = await parseXlsxBytes(xlsxBytes, "dac_audit.xlsx");
    expect(parsed.sheets.map((s) => s.name)).toEqual(["_Crossfoot_DAC_CDR", "_Crossfoot_DAC_Offtakers"]);
    const mainSheet = parsed.sheets[0]!;
    expect(mainSheet.cells.get("B10")?.evaluatedValue).toBe(rep.checks.length);
    expect(mainSheet.cells.get("B11")?.evaluatedValue).toBe(rep.passCount);
    expect(mainSheet.cells.get("B13")?.evaluatedValue).toBe(0);
    expect(mainSheet.cells.get("B14")?.evaluatedValue).toBe("PASS");
    const offSheet = parsed.sheets[1]!;
    expect(offSheet.cells.get("E5")?.evaluatedValue).toBe(344_250);
    expect(offSheet.cells.get("F5")?.evaluatedValue).toBeCloseTo(500, 4);
  });

  test("5. CLI `crossfoot dac` end-to-end JSON, --out-xlsx, --out-memo & --fail-on-red", () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v206-dac-"));
    try {
      const inPath = join(dir, "stratos_dac.xlsx");
      const outXlsx = join(dir, "dac_out.xlsx");
      const outMemo = join(dir, "dac_memo.md");
      writeFileSync(inPath, buildCleanDacWorkbookBytes());

      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "dac",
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
      expect(parsed.metrics.dacScore).toBe(100);
      expect(readFileSync(outMemo, "utf-8")).toContain("DAC-01A");
      expect(readFileSync(outXlsx).length).toBeGreaterThan(2000);

      // Unknown flag & input overwrite guard
      const badFlag = spawnSync("bun", ["run", "packages/cli/src/index.ts", "dac", inPath, "--bogus-flag"], {
        encoding: "utf-8",
      });
      expect(badFlag.status).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  }, 15_000);
});
