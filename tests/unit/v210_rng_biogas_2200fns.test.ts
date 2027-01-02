import { describe, expect, test } from "bun:test";
import { spawnSync } from "node:child_process";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  EPA_D3_RINS_PER_MMBTU,
  auditRngBiogas,
  formatRngBiogasMarkdown,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportRngBiogasAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

function buildCleanRngBytes(): Uint8Array {
  // Physics: 3,200 scfm * 55% CH4 * 96% recovery * 94% uptime * 525,600 * 1.012e-3 = 845,235 MMBtu/yr
  const mmbtu = 3200 * 0.55 * 0.96 * 0.94 * 525_600 * (1012 / 1_000_000);
  const rins = mmbtu * EPA_D3_RINS_PER_MMBTU;
  const gasRev = mmbtu * 3.5;
  const rinRev = rins * 2.5;
  const lcfsRev = 6_000_000;
  const sec45zRev = 4_500_000;
  const totRev = gasRev + rinRev + lcfsRev + sec45zRev;
  const upOpex = 6_500_000;
  const royOpex = 4_500_000;
  const intOpex = 1_500_000;
  const totOpex = upOpex + royOpex + intOpex;
  const ebitda = totRev - totOpex;
  const maintCapex = 1_200_000;
  const cashTax = 800_000;
  const cfads = ebitda - maintCapex - cashTax;
  const upCapex = 42_000_000;
  const intCapex = 10_000_000;
  const totCapex = upCapex + intCapex;
  const debt = 28_000_000;
  const debtSvc = 4_000_000;

  return buildCleanXlsxBytes([
    {
      name: "RNG_Project_Model",
      rows: [
        ["Opal Fuels Dairy Anaerobic Digestion RNG Project", "FY2026 ($ in USD)"],
        ["Raw Biogas Inlet Flow (scfm)", 3_200],
        ["Methane Content (CH4 %)", 55.0],
        ["Methane Recovery Efficiency (%)", 96.0],
        ["Plant Uptime (%)", 94.0],
        ["Annual RNG Output (MMBtu)", { formula: "=B2*(B3/100)*(B4/100)*(B5/100)*525600*1012/1000000", value: mmbtu }],
        ["Carbon Intensity (CI gCO2e/MJ)", -210.0], // Negative dairy AD CI is valid!
        ["Annual D3 RINs Generated", { formula: `=B6*${EPA_D3_RINS_PER_MMBTU}`, value: rins }],
        ["D3 RIN Price ($/RIN)", 2.5],
        ["Commodity Gas Price ($/MMBtu)", 3.5],
        ["Commodity Gas Revenue ($)", { formula: "=B6*B10", value: gasRev }],
        ["D3 RIN Revenue ($)", { formula: "=B8*B9", value: rinRev }],
        ["LCFS Credit Revenue ($)", lcfsRev],
        ["Section 45Z Clean Fuel Credit Revenue ($)", sec45zRev],
        ["Total RNG Project Revenue ($)", { formula: "=SUM(B11:B14)", value: totRev }],
        ["Upgrading Plant O&M Expense ($)", upOpex],
        ["Gas Rights Royalty Expense ($)", royOpex],
        ["Interconnect Compression Expense ($)", intOpex],
        ["Total Operating Expenses ($)", { formula: "=SUM(B16:B18)", value: totOpex }],
        ["Project EBITDA ($)", { formula: "=B15-B19", value: ebitda }],
        ["EBITDA Margin (%)", { formula: "=B20/B15", value: ebitda / totRev, styleIdx: 4 }],
        ["Maintenance CapEx ($)", maintCapex],
        ["Cash Taxes Paid ($)", cashTax],
        ["CFADS ($)", { formula: "=B20-B22-B23", value: cfads }],
        ["Upgrading Skid CapEx ($)", upCapex],
        ["Pipeline Interconnect CapEx ($)", intCapex],
        ["Total Project CapEx ($)", { formula: "=B25+B26", value: totCapex }],
        ["CapEx per MMBtu-yr ($/MMBtu-yr)", { formula: "=B27/B6", value: totCapex / mmbtu }],
        ["Senior Project Debt ($)", debt],
        ["Project LTC (%)", { formula: "=B29/B27", value: debt / totCapex, styleIdx: 4 }],
        ["Annual Debt Service ($)", debtSvc],
        ["Project DSCR (x)", { formula: "=B24/B31", value: cfads / debtSvc }],
        ["Project LLCR (x)", 2.45],
        ["DSRA Balance ($)", 3_000_000],
        ["DSRA Months", 9.0],
        ["Gas Rights Site Lease Tenor (yrs)", 18.0],
        ["Debt Tenor (yrs)", 10.0],
        ["Fixed-Price Offtake WALT (yrs)", 8.5],
        ["Fixed-Price Revenue Share (%)", 68.0],
      ],
    },
    {
      name: "RNG_Offtakers",
      rows: [
        ["Offtaker", "Credit Rating", "Annual Volume (MMBtu)", "Contract Price ($/MMBtu)", "Share (%)"],
        ["Shell Energy North America", "AA-", 250_000, 32.0, 30.0],
        ["SoCalGas Utility Supply", "A", 250_000, 30.0, 30.0],
        ["BP Energy Company", "A-", 200_000, 31.0, 24.0],
        ["TotalEnergies Gas & Power", "A+", 135_000, 29.0, 16.0],
      ],
    },
  ]);
}

describe("Crossfoot LANDMARK v21.0.0 — 85th Super-Engine (RNG & Biogas + EPA D3 RIN / §45Z) & 2,200 Canonical Functions!!", () => {
  test("1. Version & clean negative-CI Dairy AD RNG project scores 100/100 A+ PASS", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const wb = await parseXlsxBytes(buildCleanRngBytes(), "opal_dairy_rng_2026.xlsx");
    const report = auditRngBiogas(wb);
    expect(report.overallStatus).toBe("PASS");
    expect(report.metrics.rngScore).toBe(100);
    expect(report.metrics.rngGrade).toBe("A+");
    expect(report.passCount).toBe(7);
    expect(report.failCount).toBe(0);
    expect(report.metrics.feedstockPathway).toBe("DAIRY_AD");
    expect(report.metrics.carbonIntensityGco2Mj).toBe(-210); // Valid negative CI!
    expect(report.metrics.ltcPct).toBeCloseTo((28 / 52) * 100, 1);
    expect(report.metrics.igOfftakerSharePct).toBeCloseTo(100, 1);
    expect(report.metrics.maxOfftakerSharePct).toBeCloseTo(30, 1);
  });

  test("2. Adversarial RNG model catches uptime breach, bogus D3 RINs, §45Z CI>47.4 violation, LTC>75%, gas-rights expiry before debt & subsidiary offtaker concentration", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "RNG_Stress",
          rows: [
            ["Distressed Landfill Gas RNG Project", "FY2026"],
            ["Raw Biogas Inlet Flow (scfm)", 2_000],
            ["Methane Content (CH4 %)", 50.0],
            ["Methane Recovery Efficiency (%)", 92.0],
            ["Plant Uptime (%)", 72.0], // < 80% FAIL
            ["Annual RNG Output (MMBtu)", 500_000], // Physics says ~352k -> FAIL!
            ["Carbon Intensity (CI gCO2e/MJ)", 58.0], // > 47.4 fails §45Z!
            ["Annual D3 RINs Generated", 9_000_000], // != 500k*11.727 = 5.86M -> FAIL!
            ["Section 45Z Clean Fuel Credit Revenue ($)", 2_000_000], // Ineligible!
            ["D3 RIN Revenue ($)", 10_000_000],
            ["Total RNG Project Revenue ($)", 12_000_000],
            ["Total Operating Expenses ($)", 10_000_000],
            ["Project EBITDA ($)", 2_000_000], // 16.7% < 22% FAIL
            ["CFADS ($)", 2_000_000],
            ["Total Project CapEx ($)", 75_000_000], // $150/MMBtu > $130 FAIL
            ["Senior Project Debt ($)", 60_000_000], // LTC 80% > 75% FAIL
            ["Annual Debt Service ($)", 2_200_000], // DSCR 0.91x < 1.15x FAIL
            ["Project LLCR (x)", 1.08], // < 1.20x FAIL
            ["DSRA Months", 2.0], // < 3 mos FAIL
            ["Gas Rights Site Lease Tenor (yrs)", 7.0],
            ["Debt Tenor (yrs)", 10.0], // Rights expire BEFORE debt -> FAIL!
            ["Fixed-Price Revenue Share (%)", 15.0], // < 25% FAIL
          ],
        },
        {
          name: "Offtakers",
          rows: [
            ["Offtaker", "Credit Rating", "Annual Volume (MMBtu)", "Share (%)"],
            ["Shell Energy North America", "BB", 200_000, 40.0],
            ["Shell Trading Gas", "BB", 150_000, 30.0], // Merged Shell = 70% > 55% FAIL + 0% IG!
          ],
        },
      ]),
      "distressed_rng.xlsx",
    );
    const report = auditRngBiogas(wb);
    expect(report.overallStatus).toBe("FAIL");
    expect(report.metrics.rngScore).toBeLessThanOrEqual(40);
    expect(report.checks.find((c) => c.id === "RNG-01A")?.status).toBe("FAIL");
    expect(report.checks.find((c) => c.id === "RNG-01B")?.status).toBe("FAIL");
    expect(report.checks.find((c) => c.id === "RNG-02A")?.status).toBe("FAIL");
    expect(report.checks.find((c) => c.id === "RNG-02B")?.status).toBe("FAIL");
    expect(report.checks.find((c) => c.id === "RNG-03A")?.status).toBe("FAIL");
    expect(report.checks.find((c) => c.id === "RNG-03B")?.status).toBe("FAIL");
    expect(report.checks.find((c) => c.id === "RNG-04A")?.status).toBe("FAIL");
    expect(report.metrics.maxOfftakerSharePct).toBeCloseTo(70.0, 1);
  });

  test("3. All 10 LANDMARK v21.0.0 OASIS COM.MICROSOFT.* Hypothesis-Test, Discrete-Dist & Sum-of-Squares handlers (2,200 Canonical Functions!!)", () => {
    const grid: Record<string, number> = {
      A1: 100, A2: 120, A3: 140, A4: 160,
      B1: 1, B2: 2, B3: 3, B4: 4,
      C1: 2, C2: 3, C3: 1, C4: 4,
    };
    const ctx: EvalContext = {
      currentSheet: "Sheet1",
      getCellValue: (_sh, c, r) => {
        const col = String.fromCharCode(64 + c);
        const key = `${col}${r}`;
        return { status: "OK", value: key in grid ? grid[key]! : null };
      },
    };
    const cases: Array<[string, string]> = [
      ["=COM.MICROSOFT.CONFIDENCE(0.04,4.2,36)", "=CONFIDENCE(0.04,4.2,36)"],
      ["=COM.MICROSOFT.ZTEST(A1:A4,125,18)", "=ZTEST(A1:A4,125,18)"],
      ["=COM.MICROSOFT.TTEST(A1:A4,B1:B4,1,2)", "=TTEST(A1:A4,B1:B4,1,2)"],
      ["=COM.MICROSOFT.FTEST(A1:A4,B1:B4)", "=FTEST(A1:A4,B1:B4)"],
      ["=COM.MICROSOFT.CHITEST(C1:C4,B1:B4)", "=CHITEST(C1:C4,B1:B4)"],
      ["=COM.MICROSOFT.CRITBINOM(18,0.35,0.82)", "=CRITBINOM(18,0.35,0.82)"],
      ["=COM.MICROSOFT.HYPGEOMDIST(3,7,9,24)", "=HYPGEOMDIST(3,7,9,24)"],
      ["=COM.MICROSOFT.NEGBINOMDIST(8,5,0.42)", "=NEGBINOMDIST(8,5,0.42)"],
      ["=COM.MICROSOFT.SUMX2MY2(A1:A4,B1:B4)", "=SUMX2MY2(A1:A4,B1:B4)"],
      ["=COM.MICROSOFT.SUMX2PY2(A1:A4,B1:B4)", "=SUMX2PY2(A1:A4,B1:B4)"],
    ];
    for (const [comF, natF] of cases) {
      const rCom = evaluateFormula(comF, ctx);
      const rNat = evaluateFormula(natF, ctx);
      expect(rCom.status).toBe("OK");
      expect(rNat.status).toBe("OK");
      expect(Math.abs(Number(rCom.value) - Number(rNat.value))).toBeLessThanOrEqual(1e-12);
    }
    // Strict guards: empty_arg, boolean on numeric arg, domain bounds, shape mismatch
    expect(evaluateFormula("=COM.MICROSOFT.CONFIDENCE(,4,36)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=COM.MICROSOFT.CRITBINOM(TRUE,0.5,0.5)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=COM.MICROSOFT.HYPGEOMDIST(8,7,9,24)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=COM.MICROSOFT.NEGBINOMDIST(2,5,0)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=COM.MICROSOFT.SUMX2MY2(A1:A4,B1:B3)", ctx).errorCode).toBe("#N/A");
    expect(evaluateFormula("=COM.MICROSOFT.CHITEST(C1:C4,B1:B3)", ctx).errorCode).toBe("#N/A");
  });

  test("4. 2-tab live-formula .xlsx exporter & Markdown IC memo preserve live COUNTA/COUNTIF/SUM/SUMPRODUCT formulas", async () => {
    const wb = await parseXlsxBytes(buildCleanRngBytes(), "opal_dairy_rng_2026.xlsx");
    const report = auditRngBiogas(wb);
    const md = formatRngBiogasMarkdown(report);
    expect(md).toContain("RNG-01A");
    expect(md).toContain("RNG-01B");
    expect(md).toContain("Shell Energy North America");

    const outBytes = exportRngBiogasAuditXlsx(report, { clientName: "Opal Fuels Dairy RNG I" });
    const parsed = await parseXlsxBytes(outBytes, "rng_out.xlsx");
    expect(parsed.sheets.map((s) => s.name)).toEqual(["_Crossfoot_RNG_Biogas", "_Crossfoot_RNG_Offtakers"]);
    const mainSheet = parsed.sheets[0]!;
    expect(mainSheet.cells.get("B10")?.evaluatedValue).toBe(7);
    expect(mainSheet.cells.get("B11")?.evaluatedValue).toBe(7);
    expect(mainSheet.cells.get("B13")?.evaluatedValue).toBe(0);
    expect(mainSheet.cells.get("B14")?.evaluatedValue).toBe("PASS");
    const offSheet = parsed.sheets[1]!;
    expect(offSheet.cells.get("E7")?.evaluatedValue).toBe(835_000);
    expect(Number(offSheet.cells.get("F7")?.evaluatedValue)).toBeCloseTo(
      (250_000 * 32 + 250_000 * 30 + 200_000 * 31 + 135_000 * 29) / 835_000,
      4,
    );
  });

  test("5. CLI `crossfoot rng` end-to-end JSON, --out-xlsx, --out-memo & --fail-on-red", () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v210-rng-"));
    try {
      const inPath = join(dir, "opal_rng.xlsx");
      const outXlsx = join(dir, "rng_out.xlsx");
      const outMemo = join(dir, "rng_memo.md");
      writeFileSync(inPath, buildCleanRngBytes());

      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "rng",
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
      expect(parsed.metrics.rngScore).toBe(100);
      expect(readFileSync(outMemo, "utf-8")).toContain("RNG-01A");
      expect(readFileSync(outXlsx).length).toBeGreaterThan(2000);

      const badFlag = spawnSync("bun", ["run", "packages/cli/src/index.ts", "rng", inPath, "--bogus-flag"], {
        encoding: "utf-8",
      });
      expect(badFlag.status).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  }, 15_000);
});
