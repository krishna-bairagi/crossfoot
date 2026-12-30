import { describe, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import {
  runAutoDealershipAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

const mkWb = async (name: string, rows: Array<Array<string | number | boolean | null>>) =>
  parseXlsxBytes(buildCleanXlsxBytes([{ name, rows }]), `${name}.xlsx`);

describe("Round 88 Red-Team Regression Suite (RT88-01 .. RT88-16)", () => {
  test("RT88-01 & RT88-12: SG&A % of Gross Profit catches all 7 real dealer label variants & GAAP SG&A outranks Adjusted SG&A", async () => {
    for (const lbl of [
      "SG&A % of Gross Profit (%)",
      "SG&A as % of gross profit",
      "SG&A / Gross Profit",
      "SG&A % GP",
      "SG&A (% of gross profit)",
      "Selling, general and administrative as a % of gross profit",
    ]) {
      const rep = runAutoDealershipAudit({
        xlsxModel: await mkWb("SGA_GP_Test", [
          ["AutoNation Inc. ($ in millions)"],
          ["Metric", "FY 2025"],
          ["New vehicle revenue ($M)", 12000],
          ["Used vehicle revenue ($M)", 8000],
          ["Total revenue ($M)", 20000],
          ["Cost of sales ($M)", 15000],
          ["Gross profit ($M)", 5000],
          ["Adjusted SG&A expense ($M)", 2800], // RT88-12: lower priority than GAAP SG&A!
          ["SG&A expense ($M)", 3000],
          [lbl, 0.65], // stale formula (true = 3000/5000 = 0.60) MUST FAIL!
          ["Operating income ($M)", 2000], // ties GAAP SG&A (5000 - 3000 = 2000)
        ]),
      });
      expect(rep.checks.some((c) => c.accountKey === "AUTO_SGA_TO_GP_PROOF" && c.status === "FAIL")).toBe(true);
      expect(rep.checks.some((c) => c.accountKey === "AUTO_EBIT_BRIDGE_PROOF" && c.status === "PASS")).toBe(true);
    }
  });

  test("RT88-02, RT88-06, RT88-08 & RT88-10: Segment GP never hijacks Total GP, Group 1/Lithia/AN/Penske/CarMax/Carvana/AutoZone verbatim labels & partial GP table safety", async () => {
    // RT88-02 & RT88-10: Carvana verbatim ("Retail vehicle gross profit" must NOT hijack Total "Gross profit"!)
    const cvna = runAutoDealershipAudit({
      xlsxModel: await mkWb("Carvana_10K", [
        ["Carvana Co. (CVNA) ($ in millions)"],
        ["Metric", "FY 2025"],
        ["Retail units sold", 400000],
        ["Retail vehicle sales ($M)", 9600],
        ["Wholesale vehicle sales ($M)", 2800],
        ["Other sales and revenues ($M)", 1200],
        ["Total revenues ($M)", 13600],
        ["Retail vehicle gross profit ($M)", 1300],
        ["Wholesale vehicle gross profit ($M)", 350],
        ["Other gross profit ($M)", 1200],
        ["Gross profit ($M)", 2850],
        ["Gross margin (%)", 2850 / 13600],
        ["Retail vehicle GPU ($)", 1300 * 1e6 / 400000],
        ["Other GPU ($)", 1200 * 1e6 / 400000],
      ]),
    });
    expect(cvna.overallStatus).toBe("PASS");
    expect(cvna.schedule[0]?.grossProfit).toBe(2850 * 1e6);
    expect(cvna.checks.some((c) => c.accountKey === "AUTO_REV_MIX_PROOF" && c.status === "PASS")).toBe(true);
    expect(cvna.checks.some((c) => c.accountKey === "AUTO_GP_MIX_PROOF" && c.status === "PASS")).toBe(true);

    // RT88-06 & RT88-10: Group 1 / Lithia / AutoNation verbatim ("New vehicle retail sales", "Service, body and parts", "Customer Financial Services")
    const gpi = runAutoDealershipAudit({
      xlsxModel: await mkWb("Group1_Lithia_AN", [
        ["Group 1 Automotive (GPI) ($ in millions)"],
        ["Metric", "FY 2025"],
        ["New vehicle retail sales ($M)", 10000],
        ["Used vehicle retail sales ($M)", 6000],
        ["Wholesale sales ($M)", 500],
        ["Service, body and parts ($M)", 2800],
        ["Customer Financial Services ($M)", 700],
        ["Total revenues ($M)", 20000],
        ["Same-store retail vehicle unit sales (%)", 0.04],
      ]),
    });
    expect(gpi.overallStatus).toBe("PASS");
    expect(gpi.checks.some((c) => c.accountKey === "AUTO_REV_MIX_PROOF" && c.status === "PASS")).toBe(true);

    // RT88-08 & RT88-10: Penske partial GP table + "Total automotive and commercial revenue"
    const pag = runAutoDealershipAudit({
      xlsxModel: await mkWb("Penske_10K", [
        ["Penske Automotive Group (PAG) ($ in millions)"],
        ["Metric", "FY 2025"],
        ["New vehicle revenue ($M)", 12000],
        ["Used vehicle revenue ($M)", 9000],
        ["Parts and service revenue ($M)", 3200],
        ["Finance and insurance, net ($M)", 800],
        ["Commercial trucks ($M)", 5000],
        ["Total automotive and commercial revenue ($M)", 30000],
        ["Parts and service gross profit ($M)", 1920],
        ["Cost of sales ($M)", 25000],
        ["Gross profit ($M)", 5000],
      ]),
    });
    expect(pag.overallStatus).toBe("PASS");
    expect(pag.checks.some((c) => c.accountKey === "AUTO_GP_MIX_PROOF")).toBe(false); // no false FAIL on partial GP table!

    // RT88-10: AutoZone AP-to-Inventory working capital proof
    const azo = runAutoDealershipAudit({
      xlsxModel: await mkWb("AutoZone_WC", [
        ["AutoZone Inc. (AZO) ($ in millions)"],
        ["Metric", "FY 2025"],
        ["DIY sales ($M)", 12800],
        ["Domestic commercial sales ($M)", 5200],
        ["Net sales ($M)", 18000],
        ["Merchandise inventories ($M)", 6000],
        ["Accounts payable ($M)", 7200],
        ["Accounts payable to inventory (%)", 1.20],
      ]),
    });
    expect(azo.overallStatus).toBe("PASS");
    expect(azo.checks.some((c) => c.accountKey === "AUTO_AP_TO_INV_PROOF" && c.status === "PASS")).toBe(true);
  });

  test("RT88-07: Dealers mentioning Toyota Motor / Ford Motor / Stellantis are NOT rejected, while BMW AG & NIO Inc. OEMs ARE rejected", async () => {
    const anToyota = runAutoDealershipAudit({
      xlsxModel: await mkWb("AutoNation_ToyotaMix", [
        ["AutoNation Dealership Group — Toyota Motor & Ford Motor Brand Mix ($ in millions)"],
        ["Metric", "FY 2025"],
        ["New vehicle revenue ($M)", 10000],
        ["Used vehicle revenue ($M)", 6000],
        ["Parts & service revenue ($M)", 4000],
        ["Total revenue ($M)", 20000],
      ]),
    });
    expect(anToyota.overallStatus).toBe("PASS");

    for (const [nm, title] of [
      ["BMW_OEM", "BMW AG — Automotive Segment (€ in millions)"],
      ["NIO_OEM", "NIO Inc. — EV Manufacturer ($ in millions)"],
    ] as const) {
      const oem = runAutoDealershipAudit({
        xlsxModel: await mkWb(nm, [
          [title],
          ["Metric", "FY 2025"],
          ["New vehicle revenue ($M)", 20000],
          ["Parts & service revenue ($M)", 3000],
          ["Total revenue ($M)", 23000],
        ]),
      });
      expect(oem.overallStatus).toBe("INCOMPLETE");
    }
  });

  test("RT88-09, RT88-11 & RT88-13: SG&A sign-flip blocked, negative Other OpEx divestiture gain passes, additive floorplan interest & Fixed Absorption w/ Floorplan Int", async () => {
    // RT88-09A: SG&A = -1200 sign-flip against positive COGS must FAIL even if EBIT = 3200
    const flip = runAutoDealershipAudit({
      xlsxModel: await mkWb("AutoNation_Flip", [
        ["AutoNation Inc. ($ in millions)"],
        ["Metric", "FY 2025"],
        ["New vehicle revenue ($M)", 6000],
        ["Used vehicle revenue ($M)", 4000],
        ["Total revenue ($M)", 10000],
        ["Cost of sales ($M)", 8000],
        ["Gross profit ($M)", 2000],
        ["SG&A expense ($M)", -1200],
        ["Operating income ($M)", 3200],
      ]),
    });
    expect(flip.overallStatus).toBe("FAIL");
    expect(flip.checks.some((c) => c.accountKey === "AUTO_SGA_SIGN_ERR" && c.status === "FAIL")).toBe(true);
    expect(flip.checks.some((c) => c.accountKey === "AUTO_EBIT_BRIDGE_PROOF" && c.status === "FAIL")).toBe(true);

    // RT88-09B, RT88-11 & RT88-13: Negative Other OpEx divestiture gain + additive New+Used Floorplan Int + Fixed Absorption / (SG&A + Floorplan)
    const gainFp = runAutoDealershipAudit({
      xlsxModel: await mkWb("Lithia_GainFp", [
        ["Lithia & Driveway ($ in millions)"],
        ["Metric", "FY 2025"],
        ["New vehicle revenue ($M)", 15000],
        ["Used vehicle revenue ($M)", 10000],
        ["Parts & service revenue ($M)", 5000],
        ["Total revenue ($M)", 30000],
        ["Parts & service gross profit ($M)", 2600],
        ["Cost of sales ($M)", 25000],
        ["Gross profit ($M)", 5000],
        ["SG&A expense ($M)", 2800],
        ["Other operating expenses ($M)", -100], // $100M net gain on dealership divestiture
        ["New vehicle floorplan interest expense ($M)", 150],
        ["Used vehicle floorplan interest expense ($M)", 50],
        ["Fixed operations absorption rate (%)", 2600 / (2800 + 200)], // 86.67% > 85%
        ["Operating income ($M)", 2300], // 5000 - 2800 - (-100) = 2300
        ["Floorplan interest coverage (x)", 2300 / 200],
      ]),
    });
    expect(gainFp.overallStatus).toBe("PASS");
    expect(gainFp.checks.some((c) => c.accountKey === "AUTO_EBIT_BRIDGE_PROOF" && c.status === "PASS")).toBe(true);
    expect(gainFp.checks.some((c) => c.accountKey === "AUTO_FLOORPLAN_COVERAGE_PROOF" && c.status === "PASS")).toBe(true);
    expect(gainFp.checks.some((c) => c.accountKey === "AUTO_FIXED_ABSORPTION_PROOF" && c.status === "PASS")).toBe(true);
  });

  test("RT88-03 & RT88-15: Pillar 69 Deal-Room single-cell typo cascade dedup (NEW_UNITS, NEW_VEHICLE_REV, FIXED_OPS_GP, SGA_EXPENSE) & Web Studio card wiring", async () => {
    const baseRows = (overrides: Partial<Record<string, number>>): Array<Array<string | number>> => [
      ["AutoNation Inc. ($ in millions)"],
      ["Metric", "FY 2025"],
      ["New retail vehicle units (in thousands)", overrides.newUnits ?? 260],
      ["Used retail vehicle units (in thousands)", overrides.usedUnits ?? 260],
      ["Total retail vehicle units (in thousands)", 520],
      ["New vehicle ASP ($)", 50000],
      ["Used vehicle ASP ($)", 28000],
      ["New vehicle revenue ($M)", overrides.newRev ?? 13000],
      ["Used vehicle revenue ($M)", 7280],
      ["Parts & service revenue ($M)", 5100],
      ["F&I revenue ($M)", 1456],
      ["Wholesale vehicle revenue ($M)", 664],
      ["Total revenue ($M)", 27500],
      ["New vehicle gross profit ($M)", 780],
      ["Used vehicle gross profit ($M)", 468],
      ["Parts & service gross profit ($M)", overrides.fixedGp ?? 2550],
      ["Parts & service gross margin (%)", 0.50],
      ["F&I gross profit ($M)", 1456],
      ["Wholesale gross profit ($M)", 46],
      ["New vehicle GPU ($)", 3000],
      ["Used vehicle GPU ($)", 1800],
      ["Cost of sales ($M)", 22200],
      ["Gross profit ($M)", 5300],
      ["SG&A expense ($M)", overrides.sga ?? 2850],
      ["SG&A % of gross profit (%)", 2850 / 5300],
      ["SG&A % of revenue (%)", 2850 / 27500],
      ["Fixed operations absorption rate (%)", 2550 / 2850],
      ["Operating income ($M)", 2450],
    ];

    for (const ov of [{ newUnits: 280 }, { usedUnits: 280 }, { newRev: 14000 }, { fixedGp: 2750 }, { sga: 2950 }]) {
      const dr = runExecutiveDiligenceSuite({ xlsxModel: await mkWb("AN_Typo", baseRows(ov)) });
      const p = dr.pillars.find((x) => x.id === "AUTO_DEALERSHIPS_AFTERMARKET")!;
      expect(p.score).toBe(75);
    }

    // RT88-15: Web Studio main.ts card wiring checks OPENINGS, VEHICLE_GP & GP currency priority
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(mainTs).toContain("STORE|OPENINGS|UNITS|ASP");
    expect(mainTs).toContain("GP_MIX|VEHICLE_GP|GROSS");
  });

  test("RT88-04, RT88-05, RT88-14 & RT88-16: Formula guards — PERCENTRANK Infinity #NUM!, LEGACY.RANK.EQ boolean parity, overflow-safe PERCENTILE/QUARTILE & exact STDEV precision", () => {
    const pairVals = [-1e308, 1e308];
    const ctx = {
      currentSheet: "S",
      getCellValue: (_sheet: string, col: number, row: number) => ({
        status: "OK" as const,
        value: col === 1 ? (row === 1 ? 1 : row === 2 ? 2 : null) : col === 2 && row <= 2 ? pairVals[row - 1]! : null,
      }),
    };

    // RT88-04: Infinity x returns #NUM!, not 0!
    expect(evaluateFormula("=LEGACY.PERCENTRANK.INC(A1:A2, 1e309)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=LEGACY.PERCENTRANK.EXC(A1:A2, 1e309)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });

    // RT88-05: LEGACY.RANK.EQ & LEGACY.RANK.AVG agree on scalar boolean args[1] -> #VALUE!
    expect(evaluateFormula("=LEGACY.RANK.EQ(1, TRUE, 0)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.RANK.AVG(1, TRUE, 0)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // RT88-14: Overflow-safe interpolation on [-1e308, 1e308]
    expect(evaluateFormula("=LEGACY.PERCENTILE.INC(B1:B2, 0.5)", ctx)).toEqual({ status: "OK", value: 0 });
    expect(evaluateFormula("=LEGACY.PERCENTILE.EXC(B1:B2, 0.5)", ctx)).toEqual({ status: "OK", value: 0 });
    expect(evaluateFormula("=LEGACY.QUARTILE.INC(B1:B2, 2)", ctx)).toEqual({ status: "OK", value: 0 });

    // RT88-16: Full float64 precision for high-mean low-variance STDEV.S / STDEV.P
    const sdS = evaluateFormula("=LEGACY.STDEV.S(1000000000, 1000000001)", ctx);
    expect(sdS.status).toBe("OK");
    expect(Math.abs(Number(sdS.value) - Math.SQRT1_2)).toBeLessThan(1e-12);
    const sdP = evaluateFormula("=LEGACY.STDEV.P(1000000000, 1000000001)", ctx);
    expect(sdP.status).toBe("OK");
    expect(Math.abs(Number(sdP.value) - 0.5)).toBeLessThan(1e-12);
  });
});
