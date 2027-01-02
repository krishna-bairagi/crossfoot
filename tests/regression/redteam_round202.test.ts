import { describe, expect, test } from "bun:test";
import {
  formatPumpedHydroLdesAuditMarkdown,
  runPumpedHydroLdesAuditFromXlsx,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("Red-Team Round 202 — LANDMARK Crossfoot v21.5.0 Pumped-Hydro (#90) & 2,250-Fn COM.MICROSOFT.* Parity Regression Lock", () => {
  test("RT202-01: Non-hydro Solar + BESS workbook returns INCOMPLETE (never false-positive PASS)", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Solar_Model",
          rows: [
            ["Utility-Scale Solar PV & Li-Ion BESS Project Finance Model (USD)", "FY 2026"],
            ["Installed Capacity", 500, "MW"],
            ["Storage Duration", 4, "hours"],
            ["Energy Storage Capacity", 2000, "MWh"],
            ["Round-Trip Efficiency", 0.85],
            ["Plant Availability", 0.98],
            ["Contracted PPA Share", 0.85],
            ["PPA Revenue", 80000000],
            ["Total Operating Revenue", 80000000],
            ["Total OpEx", 15000000],
            ["EBITDA", 65000000],
            ["Total Project CapEx", 600000000],
            ["Senior Debt", 350000000],
            ["Project DSCR", 1.5],
            ["Project LLCR", 1.65],
          ],
        },
      ]),
      "solar_bess.xlsx",
    );
    const rep = runPumpedHydroLdesAuditFromXlsx(wb);
    expect(rep.overallStatus).toBe("INCOMPLETE");
    expect(rep.checks.length).toBe(0);
    expect(rep.failCount).toBe(0);
  });

  test("RT202-02: Banner physical/count parentheticals like 'Capacity (M)', 'Volume (M)', 'Turbines (K)' do NOT scale monetary figures by 1e6", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "PSH_Banner",
          rows: [
            ["Pumped-Storage Hydro Project — Annual Dispatched Volume (M) & Turbines (K) (USD)", "FY 2026"],
            ["Installed Turbine Capacity (M)", 1000],
            ["Storage Duration", 12],
            ["Reservoir Energy Capacity", 12000],
            ["Round-Trip Efficiency", 0.79],
            ["Turbine Availability", 0.97],
            ["Total Hydro Revenue", 100000000],
            ["Total OpEx", 35000000],
            ["Project EBITDA", 65000000],
          ],
        },
      ]),
      "psh_banner.xlsx",
    );
    const rep = runPumpedHydroLdesAuditFromXlsx(wb);
    expect(rep.metrics.totalRevenue).toBe(100_000_000);
    expect(rep.metrics.ebitda).toBe(65_000_000);
  });

  test("RT202-03: Multi-currency string cells (A$, C$, NZ$, HK$, S$, MX$, R$, NT$, US$, NOK) parse accurately instead of dropping to undefined", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "PSH_MultiCcy",
          rows: [
            ["Snowy Hydro 2.0 Pumped-Storage Hydropower (A$ Millions)", "FY 2026"],
            ["Installed Turbine Capacity", 1200],
            ["Storage Duration", 10],
            ["Reservoir Energy Capacity", 12000],
            ["Capacity Market Revenue", "A$80M"],
            ["Tolling / PPA Revenue", "A$120M"],
            ["Total Hydro Revenue", "A$200"],
            ["Pumping Power Cost", "C$25M"],
            ["Turbine & Civil O&M Expense", "US$20M"],
            ["Water Rights & FERC License Fees", "NOK 15M"],
            ["G&A Expense", "NZ$10M"],
            ["Total OpEx", "HK$70M"],
            ["Project EBITDA", "S$130M"],
            ["Total Project CapEx", "R$1,200M"],
            ["Senior Debt", "A$660"],
            ["Annual Debt Service", "NT$80M"],
            ["DSRA Balance", "MX$50M"],
          ],
        },
      ]),
      "multi_ccy_psh.xlsx",
    );
    const rep = runPumpedHydroLdesAuditFromXlsx(wb);
    expect(rep.currency).toBe("AUD");
    expect(rep.metrics.capacityMarketRevenue).toBe(80_000_000);
    expect(rep.metrics.tollingPpaRevenue).toBe(120_000_000);
    expect(rep.metrics.totalRevenue).toBe(200_000_000);
    expect(rep.metrics.pumpingPowerCost).toBe(25_000_000);
    expect(rep.metrics.turbineCivilOmExpense).toBe(20_000_000);
    expect(rep.metrics.waterRightsFercFees).toBe(15_000_000);
    expect(rep.metrics.gaExpense).toBe(10_000_000);
    expect(rep.metrics.totalOpex).toBe(70_000_000);
    expect(rep.metrics.ebitda).toBe(130_000_000);
    expect(rep.metrics.totalProjectCapex).toBe(1_200_000_000);
    expect(rep.metrics.seniorDebt).toBe(660_000_000);
    expect(rep.metrics.annualDebtService).toBe(80_000_000);
    expect(rep.metrics.dsraBalance).toBe(50_000_000);
  });

  test("RT202-04, RT202-05 & RT202-08: COM.MICROSOFT.FORECAST.ETS.STAT single-pass (reads===1), clean error shape, arity 3..6 & #VALUE! vs #NUM!", () => {
    const mkCtx = (overrides?: Record<string, { status: "OK"; value: number | string | boolean | null } | { status: "ERROR"; errorCode: string; reason?: string }>) => {
      let e5Reads = 0;
      const base: Record<string, { status: "OK"; value: number | string | boolean | null } | { status: "ERROR"; errorCode: string; reason?: string }> = {
        "Sheet1!A1": { status: "OK", value: 100 },
        "Sheet1!A2": { status: "OK", value: 120 },
        "Sheet1!A3": { status: "OK", value: 140 },
        "Sheet1!A4": { status: "OK", value: 160 },
        "Sheet1!B1": { status: "OK", value: 1 },
        "Sheet1!B2": { status: "OK", value: 2 },
        "Sheet1!B3": { status: "OK", value: 3 },
        "Sheet1!B4": { status: "OK", value: 4 },
        "Sheet1!C1": { status: "OK", value: 7 },
        "Sheet1!C2": { status: "OK", value: 1 },
        ...(overrides ?? {}),
      };
      const ctx: EvalContext = {
        currentSheet: "Sheet1",
        getSheetIndex: (sh) => (sh === "Sheet1" ? 1 : undefined),
        getCellValue: (sh, col, row) => {
          const colCh = String.fromCharCode(64 + col);
          const key = `${sh}!${colCh}${row}`;
          if (key === "Sheet1!E5") e5Reads++;
          return base[key] ?? { status: "OK", value: null };
        },
      };
      return { ctx, getReads: () => e5Reads };
    };

    // Single-pass volatile argument checks across all 4 argument positions!
    const p0 = mkCtx({ "Sheet1!E5": { status: "OK", value: "Sheet1!A1:A4" } });
    expect(evaluateFormula("=COM.MICROSOFT.FORECAST.ETS.STAT(INDIRECT(Sheet1!E5),Sheet1!B1:B4,7,1)", p0.ctx)).toEqual({ status: "OK", value: 0 });
    expect(p0.getReads()).toBe(1);

    const p1 = mkCtx({ "Sheet1!E5": { status: "OK", value: "Sheet1!B1:B4" } });
    expect(evaluateFormula("=COM.MICROSOFT.FORECAST.ETS.STAT(Sheet1!A1:A4,INDIRECT(Sheet1!E5),7,1)", p1.ctx)).toEqual({ status: "OK", value: 0 });
    expect(p1.getReads()).toBe(1);

    const p2 = mkCtx({ "Sheet1!E5": { status: "OK", value: "Sheet1!C1" } });
    expect(evaluateFormula("=COM.MICROSOFT.FORECAST.ETS.STAT(Sheet1!A1:A4,Sheet1!B1:B4,INDIRECT(Sheet1!E5),1)", p2.ctx)).toEqual({ status: "OK", value: 0 });
    expect(p2.getReads()).toBe(1);

    const p3 = mkCtx({ "Sheet1!E5": { status: "OK", value: "Sheet1!C2" } });
    expect(evaluateFormula("=COM.MICROSOFT.FORECAST.ETS.STAT(Sheet1!A1:A4,Sheet1!B1:B4,7,INDIRECT(Sheet1!E5))", p3.ctx)).toEqual({ status: "OK", value: 0 });
    expect(p3.getReads()).toBe(1);

    // RT202-05: Clean error shape (NO `values: []`, NO non-Circular `reason`, Circular `#REF!` preserved)
    const errNa = mkCtx({ "Sheet1!A2": { status: "ERROR", errorCode: "#N/A", reason: "na" } });
    const resNa = evaluateFormula("=COM.MICROSOFT.FORECAST.ETS.STAT(Sheet1!A1:A4,Sheet1!B1:B4,1)", errNa.ctx);
    expect(resNa).toEqual({ status: "ERROR", errorCode: "#N/A" });
    expect("values" in resNa).toBe(false);
    expect("reason" in resNa).toBe(false);

    const errCirc = mkCtx({ "Sheet1!A2": { status: "ERROR", errorCode: "#REF!", reason: "Circular reference detected" } });
    const resCirc = evaluateFormula("=COM.MICROSOFT.FORECAST.ETS.STAT(Sheet1!A1:A4,Sheet1!B1:B4,1)", errCirc.ctx);
    expect(resCirc).toEqual({ status: "ERROR", errorCode: "#REF!", reason: "Circular reference detected" });
    expect("values" in resCirc).toBe(false);

    // RT202-08: Strict arity (3..6), non-empty arg 3, #VALUE! for malformed text, #NUM! for out-of-range numbers
    const ok = mkCtx();
    expect(evaluateFormula("=COM.MICROSOFT.FORECAST.ETS.STAT(Sheet1!A1:A4,Sheet1!B1:B4)", ok.ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.FORECAST.ETS.STAT(Sheet1!A1:A4,Sheet1!B1:B4,,1)", ok.ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=COM.MICROSOFT.FORECAST.ETS.STAT(Sheet1!A1:A4,Sheet1!B1:B4,"abc")', ok.ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=COM.MICROSOFT.FORECAST.ETS.STAT(Sheet1!A1:A4,Sheet1!B1:B4,1,"abc")', ok.ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=COM.MICROSOFT.FORECAST.ETS.STAT(Sheet1!A1:A4,Sheet1!B1:B4,1,1,"abc")', ok.ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=COM.MICROSOFT.FORECAST.ETS.STAT(Sheet1!A1:A4,Sheet1!B1:B4,1,1,1,"abc")', ok.ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.FORECAST.ETS.STAT(Sheet1!A1:A4,Sheet1!B1:B4,9)", ok.ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=COM.MICROSOFT.FORECAST.ETS.STAT(Sheet1!A1:A4,Sheet1!B1:B4,0)", ok.ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
  });

  test("RT202-06 & RT202-07: 'Loan Availability' ignored; 'non investment-grade' & 'Without Investment Grade' properly blocked", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "PSH_Guards",
          rows: [
            ["Goldendale Pumped-Storage Hydropower (USD)", "FY 2026"],
            ["Installed Turbine Capacity", 1000],
            ["Storage Duration", 10],
            ["Reservoir Energy Capacity", 10000],
            ["Loan Availability", 150000000],
            ["Turbine Availability", 0.97],
            ["Without Investment Grade Offtaker Share", 0.25],
            ["Total Hydro Revenue", 200000000],
            ["Total OpEx", 70000000],
            ["Project EBITDA", 130000000],
            ["Utility Offtaker", "Credit Rating", "Contracted MW", "Annual Revenue", "Share (%)"],
            ["Alpiq Merchant Storage", "non investment-grade", 500, 100000000, 0.5],
            ["Statkraft Utility", "A-", 500, 100000000, 0.5],
          ],
        },
      ]),
      "psh_guards.xlsx",
    );
    const rep = runPumpedHydroLdesAuditFromXlsx(wb);
    expect(rep.metrics.turbineAvailabilityPct).toBeCloseTo(97, 2);
    expect(rep.offtakers[0]?.isInvestmentGrade).toBe(false);
    expect(rep.offtakers[0]?.creditRating).toBe("Sub-IG");
    expect(rep.metrics.igOfftakerSharePct).toBeCloseTo(50, 1);
    expect(rep.checks.find((c) => c.id === "HYD-07")?.status).toBe("FAIL");
  });

  test("RT202-09 & RT202-13: Zero/non-positive denominators fail cleanly in HYD-03..HYD-07; HYD-02 never emits contradictory verified detail", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "PSH_ZeroDenom",
          rows: [
            ["Stressed Pumped-Storage Hydropower (USD)", "FY 2026"],
            ["Installed Turbine Capacity", 600],
            ["Annual Dispatched Generation", 1000000],
            ["Realized Peak/Off-Peak Spread", 50],
            ["Energy Arbitrage Revenue", 10000000],
            ["Total OpEx", 10000000],
            ["Project EBITDA", -10000000],
            ["CFADS", -15000000],
            ["Total Project CapEx", 0],
            ["Senior Debt", 0],
            ["Loan-to-Cost (LTC)", 0.6],
            ["Annual Debt Service", 0],
            ["Project DSCR", 1.5],
            ["DSRA Balance", 5000000],
            ["DSRA Runway (months)", 6],
            ["FERC License Remaining Life", 30],
            ["Senior Debt Tenor", 0],
            ["Utility Offtaker", "Credit Rating", "Contracted MW", "Annual Revenue", "Share (%)"],
            ["SubIG Utility A", "BB", 0, 0, 0],
            ["SubIG Utility B", "B", 0, 0, 0],
          ],
        },
      ]),
      "zero_denom.xlsx",
    );
    const rep = runPumpedHydroLdesAuditFromXlsx(wb);
    const hyd02 = rep.checks.find((c) => c.id === "HYD-02");
    expect(hyd02?.status).toBe("FAIL");
    expect(hyd02?.detail).not.toContain("reconciliation verified");
    expect(rep.checks.find((c) => c.id === "HYD-04")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "HYD-05")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "HYD-06")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "HYD-07")?.status).toBe("FAIL");

    // HYD-03 with Total Revenue = 0 & negative EBITDA must FAIL and have zero empty `()`!
    const wbRev0 = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "PSH_RevZero",
          rows: [
            ["Pumped-Storage Hydropower (USD)", "FY 2026"],
            ["Installed Turbine Capacity", 600],
            ["Total Hydro Revenue", 0],
            ["Total OpEx", 10000000],
            ["Project EBITDA", -10000000],
            ["CFADS", -15000000],
          ],
        },
      ]),
      "rev_zero.xlsx",
    );
    const repRev0 = runPumpedHydroLdesAuditFromXlsx(wbRev0);
    const hyd03 = repRev0.checks.find((c) => c.id === "HYD-03");
    expect(hyd03?.status).toBe("FAIL");
    expect(hyd03?.detail).not.toContain("()");
  });

  test("RT202-10, RT202-11 & RT202-12: COM.MICROSOFT.PHONETIC missing sheet #REF!, ISO.WEEKNUM blank cell -> 52, CELL('address') quotes A1/TRUE sheets", () => {
    const ctx: EvalContext = {
      currentSheet: "Model",
      getSheetIndex: (sh) => (sh === "Model" ? 1 : sh === "A1" ? 2 : sh === "TRUE" ? 3 : undefined),
      getCellValue: () => ({ status: "OK", value: null }),
    };
    expect(evaluateFormula("=COM.MICROSOFT.PHONETIC(Missing!A1:A2)", ctx)).toEqual({ status: "ERROR", errorCode: "#REF!" });
    expect(evaluateFormula("=COM.MICROSOFT.ISO.WEEKNUM(Model!Z9)", ctx)).toEqual({ status: "OK", value: 52 });
    expect(evaluateFormula('=COM.MICROSOFT.ISO.WEEKNUM("")', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=COM.MICROSOFT.CELL("address",A1!B3)', ctx)).toEqual({ status: "OK", value: "'A1'!$B$3" });
    expect(evaluateFormula('=COM.MICROSOFT.CELL("address",TRUE!B3)', ctx)).toEqual({ status: "OK", value: "'TRUE'!$B$3" });
  });

  test("RT202-14: formatPumpedHydroLdesAuditMarkdown escapes backticks in sourceName and newlines/pipes in warnings", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "PSH_Md",
          rows: [
            ["Goldendale Pumped-Storage Hydropower (USD)", "FY 2026"],
            ["Installed Turbine Capacity", 1000],
            ["Storage Duration", 10],
            ["Reservoir Energy Capacity", 10000],
            ["Total Hydro Revenue", 200000000],
            ["Total OpEx", 70000000],
            ["Project EBITDA", 130000000],
          ],
        },
      ]),
      "test`hydro|v1.xlsx",
    );
    const rep = runPumpedHydroLdesAuditFromXlsx(wb);
    rep.warnings.push("First line\n# Injected Heading | pipe");
    const md = formatPumpedHydroLdesAuditMarkdown(rep);
    expect(md).toContain("- **Source:** `test'hydro\\|v1.xlsx` (XLSX)");
    expect(md).toContain("- First line # Injected Heading \\| pipe");
    expect(md).not.toContain("\n# Injected Heading");
  });
});
