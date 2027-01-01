import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  CROSSFOOT_VERSION,
  auditDesalinationWater,
  formatDesalinationWaterMarkdown,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportDesalinationWaterAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

function buildCleanDesalWorkbookBytes(): Uint8Array {
  return buildCleanXlsxBytes([
    {
      name: "SWRO_IWP_Model",
      rows: [
        ["Taweelah SWRO Desalination IWP & Water Purchase Agreement (WPA) Model", "FY2026 ($ in USD)"],
        ["Nameplate SWRO Capacity (m³/day)", 600_000],
        ["Plant Availability (%)", 0.96],
        ["Annual Potable Water Output (Mm³/yr)", { formula: "=B2*B3*365/1000000", value: 210.24 }],
        ["Specific Energy Consumption (SEC kWh/m³)", 2.85],
        ["Membrane Recovery Ratio (%)", 0.45],
        ["Feed Salinity (ppm)", 42_000],
        ["Membrane Replacement Life (yrs)", 6.5],
        ["Levelized Cost of Water (LCOW $/m³)", 0.52],
        ["SWRO Plant EPC CapEx ($)", 680_000_000],
        ["Marine Intake & Outfall CapEx ($)", 160_000_000],
        ["Total Project CapEx ($)", { formula: "=B10+B11", value: 840_000_000 }],
        ["Unit Installed CapEx ($/(m³/day))", { formula: "=B12/B2", value: 1_400 }],
        ["Blended WPA Tariff ($/m³)", 0.55],
        ["WPA Capacity Charge Revenue ($)", 80_942_400],
        ["WPA Variable Charge Revenue ($)", 34_689_600],
        ["Total Annual WPA Revenue ($)", { formula: "=B15+B16", value: 115_632_000 }],
        ["Capacity Charge Share (%)", { formula: "=B15/B17", value: 0.7 }],
        ["Annual Power Expense ($)", 28_000_000],
        ["Annual Chemical & Membrane Expense ($)", 9_500_000],
        ["Annual Fixed O&M Expense ($)", 12_500_000],
        ["Total Annual OpEx ($)", { formula: "=B19+B20+B21", value: 50_000_000 }],
        ["Project CFADS ($)", { formula: "=B17-B22", value: 65_632_000 }],
        ["Senior Project Debt ($)", 480_000_000],
        ["ECA / DFI Tranche Facility ($)", 160_000_000],
        ["Sponsor Equity ($)", 200_000_000],
        ["Total Funding Sources ($)", { formula: "=B24+B25+B26", value: 840_000_000 }],
        ["Senior Leverage LTC (%)", { formula: "=(B24+B25)/B12", value: 640 / 840 }],
        ["Annual Debt Service ($)", 48_000_000],
        ["Project DSCR (x)", { formula: "=B23/B29", value: 65_632_000 / 48_000_000 }],
        ["LLCR (x)", 1.52],
        ["DSRA Balance ($)", 32_000_000],
        ["DSRA Runway (months)", { formula: "=B32/B29*12", value: 8 }],
        ["WPA Concession Tenor (yrs)", 30],
        ["Senior Debt Tenor (yrs)", 24],
      ],
    },
    {
      name: "WPA_Authorities",
      rows: [
        ["Water Authority", "Credit Rating", "Contracted m³/day", "WPA Tariff ($/m³)", "Share (%)"],
        ["EWEC (Emirates Water & Electricity)", "AA", 600_000, 0.55, 1.0],
        ["Total Water Authorities", "—", 600_000, 0.55, 1.0],
      ],
    },
  ]);
}

describe("Crossfoot v20.7.0 — 82nd Super-Engine (Desalination SWRO & Water-Reclamation IWP/WPA) & 2,170 Canonical Functions", () => {
  test("1. Version & clean SWRO Desalination IWP model scores 100/100 A+ PASS", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const wb = await parseXlsxBytes(buildCleanDesalWorkbookBytes(), "taweelah_swro_iwp.xlsx");
    const rep = auditDesalinationWater(wb);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.watchCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(9);
    expect(rep.metrics.desalScore).toBe(100);
    expect(rep.metrics.desalGrade).toBe("A+");
    expect(rep.metrics.nameplateCapacityM3Day).toBe(600_000);
    expect(rep.metrics.specificEnergyKwhPerM3).toBe(2.85);
    expect(rep.metrics.projectDscr).toBeCloseTo(1.3673, 3);
    expect(rep.metrics.igOfftakerSharePct).toBeCloseTo(100, 1);
    expect(rep.offtakers.length).toBe(1);
  });

  test("2. Adversarial SWRO IWP catches sub-osmotic SEC (<2.0 kWh/m³), low capacity charge (<35%), LTC > 88%, DSCR breach, debt > WPA tenor & non-IG offtaker", async () => {
    const badBytes = buildCleanXlsxBytes([
      {
        name: "SWRO_IWP_Model",
        rows: [
          ["Broken SWRO Desalination IWP Model", "FY2026 ($ in USD)"],
          ["Nameplate SWRO Capacity (m³/day)", 200_000],
          ["Plant Availability (%)", 0.78], // < 85% FAIL!
          ["Annual Potable Water Output (Mm³/yr)", 56.94],
          ["Specific Energy Consumption (SEC kWh/m³)", 1.45], // violates osmotic floor >= 2.0 FAIL!
          ["Membrane Recovery Ratio (%)", 0.72], // > 65% FAIL!
          ["Membrane Replacement Life (yrs)", 1.8], // < 2.5 FAIL!
          ["Total Project CapEx ($)", 900_000_000], // $4,500/(m³/d) > $3,800 FAIL!
          ["WPA Capacity Charge Revenue ($)", 15_000_000],
          ["WPA Variable Charge Revenue ($)", 45_000_000],
          ["Total Annual WPA Revenue ($)", 60_000_000], // 25% cap charge < 35% FAIL!
          ["Total Annual OpEx ($)", 35_000_000],
          ["Project CFADS ($)", 25_000_000],
          ["Senior Project Debt ($)", 810_000_000], // 90% LTC > 88% FAIL!
          ["Sponsor Equity ($)", 90_000_000],
          ["Total Funding Sources ($)", 900_000_000],
          ["Annual Debt Service ($)", 26_000_000],
          ["Project DSCR (x)", 0.96], // < 1.10 FAIL!
          ["WPA Concession Tenor (yrs)", 15],
          ["Senior Debt Tenor (yrs)", 18], // debt > WPA tenor FAIL!
        ],
      },
      {
        name: "WPA_Authorities",
        rows: [
          ["Water Authority", "Credit Rating", "Contracted m³/day", "WPA Tariff ($/m³)", "Share (%)"],
          ["Distressed Muni Water Co", "B-", 200_000, 1.05, 1.0],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(badBytes, "bad_desal.xlsx");
    const rep = auditDesalinationWater(wb);
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.metrics.desalScore).toBeLessThanOrEqual(40);
    const byId = new Map(rep.checks.map((c) => [c.id, c]));
    expect(byId.get("DESAL-01A")?.status).toBe("FAIL");
    expect(byId.get("DESAL-01B")?.status).toBe("FAIL");
    expect(byId.get("DESAL-01C")?.status).toBe("FAIL");
    expect(byId.get("DESAL-02A")?.status).toBe("FAIL");
    expect(byId.get("DESAL-02C")?.status).toBe("FAIL");
    expect(byId.get("DESAL-03A")?.status).toBe("FAIL");
    expect(byId.get("DESAL-03B")?.status).toBe("FAIL");
    expect(byId.get("DESAL-04A")?.status).toBe("FAIL");
  });

  test("3. All 10 v20.7.0 OASIS COM.MICROSOFT.* Database handlers (2,170 Canonical Functions)", () => {
    const grid: Record<string, number | string | boolean | null> = {
      "Sheet1!A1": "Plant", "Sheet1!B1": "Region", "Sheet1!C1": "SEC", "Sheet1!D1": "Cap",
      "Sheet1!A2": "SWRO1", "Sheet1!B2": "GCC", "Sheet1!C2": 2.8, "Sheet1!D2": 600,
      "Sheet1!A3": "SWRO2", "Sheet1!B3": "US",  "Sheet1!C3": 3.4, "Sheet1!D3": 200,
      "Sheet1!A4": "SWRO3", "Sheet1!B4": "GCC", "Sheet1!C4": 3.0, "Sheet1!D4": 400,
      "Sheet1!F1": "Region", "Sheet1!F2": "GCC",
      "Sheet1!H1": "Plant",  "Sheet1!H2": "SWRO1",
    };
    let nameCalls = 0;
    const ctx: EvalContext = {
      currentSheet: "Sheet1",
      currentCol: 1,
      currentRow: 1,
      getCellValue: (sh, col, row) => {
        const key = `${sh}!${String.fromCharCode(64 + col)}${row}`;
        if (key === "Sheet1!Z1") return { status: "ERROR", errorCode: "#REF!", reason: "Circular reference detected" };
        return { status: "OK", value: key in grid ? grid[key]! : null };
      },
      resolveDefinedName: (n) => {
        if (n.toUpperCase() === "DBRNG") {
          nameCalls++;
          return "Sheet1!A1:D4";
        }
        return undefined;
      },
    };

    expect(evaluateFormula('=COM.MICROSOFT.DSUM(Sheet1!A1:D4,"Cap",Sheet1!F1:F2)', ctx)).toEqual({ status: "OK", value: 1000 });
    expect(evaluateFormula('=COM.MICROSOFT.DAVERAGE(Sheet1!A1:D4,"Cap",Sheet1!F1:F2)', ctx)).toEqual({ status: "OK", value: 500 });
    expect(evaluateFormula('=COM.MICROSOFT.DCOUNT(Sheet1!A1:D4,"Cap",Sheet1!F1:F2)', ctx)).toEqual({ status: "OK", value: 2 });
    expect(evaluateFormula("=COM.MICROSOFT.DCOUNT(Sheet1!A1:D4,,Sheet1!F1:F2)", ctx)).toEqual({ status: "OK", value: 2 });
    expect(evaluateFormula('=COM.MICROSOFT.DCOUNTA(Sheet1!A1:D4,"Plant",Sheet1!F1:F2)', ctx)).toEqual({ status: "OK", value: 2 });
    expect(evaluateFormula('=COM.MICROSOFT.DMAX(Sheet1!A1:D4,"Cap",Sheet1!F1:F2)', ctx)).toEqual({ status: "OK", value: 600 });
    expect(evaluateFormula('=COM.MICROSOFT.DMIN(Sheet1!A1:D4,"Cap",Sheet1!F1:F2)', ctx)).toEqual({ status: "OK", value: 400 });
    expect(evaluateFormula('=COM.MICROSOFT.DGET(Sheet1!A1:D4,"Cap",Sheet1!H1:H2)', ctx)).toEqual({ status: "OK", value: 600 });
    expect(evaluateFormula('=COM.MICROSOFT.DGET(Sheet1!A1:D4,"Cap",Sheet1!F1:F2)', ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula('=COM.MICROSOFT.DPRODUCT(Sheet1!A1:D4,"Cap",Sheet1!F1:F2)', ctx)).toEqual({ status: "OK", value: 240_000 });
    const std = evaluateFormula('=COM.MICROSOFT.DSTDEV(Sheet1!A1:D4,"Cap",Sheet1!F1:F2)', ctx);
    expect(std.status).toBe("OK");
    expect(Number(std.value)).toBeCloseTo(Math.SQRT2 * 100, 8);
    expect(evaluateFormula('=COM.MICROSOFT.DVAR(Sheet1!A1:D4,"Cap",Sheet1!F1:F2)', ctx)).toEqual({ status: "OK", value: 20_000 });

    // Single-pass defined name & 3D ref rejection
    nameCalls = 0;
    expect(evaluateFormula('=COM.MICROSOFT.DSUM(DBRNG,"Cap",Sheet1!F1:F2)', ctx)).toEqual({ status: "OK", value: 1000 });
    expect(nameCalls).toBe(1);
    expect(evaluateFormula('=COM.MICROSOFT.DSUM(Sheet1:Sheet2!A1:D4,"Cap",Sheet1!F1:F2)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });

  test("4. 2-tab live-formula .xlsx exporter & Markdown IC memo preserve live COUNTA/COUNTIF/SUM/SUMPRODUCT formulas", async () => {
    const wb = await parseXlsxBytes(buildCleanDesalWorkbookBytes(), "taweelah_swro_iwp.xlsx");
    const rep = auditDesalinationWater(wb);
    const md = formatDesalinationWaterMarkdown(rep);
    expect(md).toContain("Desalination (SWRO)");
    expect(md).toContain("DESAL-01A");
    expect(md).toContain("EWEC");

    const xlsxBytes = exportDesalinationWaterAuditXlsx(rep, {
      clientName: "Taweelah IWP SPV",
      engagementPeriod: "FY2026",
      preparedBy: "KB",
      reviewer: "IC",
    });
    const parsed = await parseXlsxBytes(xlsxBytes, "desal_audit.xlsx");
    expect(parsed.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Desal_IWP", "_Crossfoot_Desal_Offtakers"]);
    const mainSheet = parsed.sheets[0]!;
    expect(mainSheet.cells.get("B10")?.evaluatedValue).toBe(rep.checks.length);
    expect(mainSheet.cells.get("B11")?.evaluatedValue).toBe(rep.passCount);
    expect(mainSheet.cells.get("B13")?.evaluatedValue).toBe(0);
    expect(mainSheet.cells.get("B14")?.evaluatedValue).toBe("PASS");
    const offSheet = parsed.sheets[1]!;
    expect(offSheet.cells.get("E3")?.evaluatedValue).toBe(600_000);
    expect(offSheet.cells.get("F3")?.evaluatedValue).toBeCloseTo(0.55, 4);
  });

  test("5. CLI `crossfoot desal` end-to-end JSON, --out-xlsx, --out-memo & --fail-on-red", () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v207-desal-"));
    try {
      const inPath = join(dir, "taweelah_swro.xlsx");
      const outXlsx = join(dir, "desal_out.xlsx");
      const outMemo = join(dir, "desal_memo.md");
      writeFileSync(inPath, buildCleanDesalWorkbookBytes());

      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "desal",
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
      expect(parsed.metrics.desalScore).toBe(100);
      expect(readFileSync(outMemo, "utf-8")).toContain("DESAL-01A");
      expect(readFileSync(outXlsx).length).toBeGreaterThan(2000);

      const badFlag = spawnSync("bun", ["run", "packages/cli/src/index.ts", "desal", inPath, "--bogus-flag"], {
        encoding: "utf-8",
      });
      expect(badFlag.status).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  }, 15_000);
});
