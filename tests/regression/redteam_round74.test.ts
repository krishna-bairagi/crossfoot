import { describe, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import {
  runExecutiveDiligenceSuite,
  runWasteEnvAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v8.4.0 — Round 74 Independent Staff Red-Team Regression Suite (RT74-01 .. RT74-16)", () => {
  test("RT74-01: Domain-aware whole-percent voting on WM growth bridges & single-col negative/small stress sheets (no mixed units!)", async () => {
    // 1. Unlabeled whole-percent WM sheet (1.0% M&A, -0.5% Commodity, -0.5% FX must NOT vote decimal against 5.0%/6.0%/30.0%!)
    const wmWholeBytes = buildCleanXlsxBytes([
      {
        name: "WM_WholePct",
        rows: [
          ["Waste Management Solid Waste ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Core Price (%)", 5.0],
          ["Internal Volume Growth (%)", 1.0],
          ["Organic Revenue Growth (%)", 6.0],
          ["Acquisitions Growth (%)", 1.0],
          ["Commodity & Fuel Impact (%)", -0.5],
          ["FX Impact (%)", -0.5],
          ["Reported Revenue Growth (%)", 6.0],
          ["Total Revenue", 20000],
          ["Adjusted EBITDA", 6000],
          ["Adjusted EBITDA Margin (%)", 30.0],
        ],
      },
    ]);
    const rWhole = runWasteEnvAudit({ xlsxModel: await parseXlsxBytes(wmWholeBytes, "wm_whole.xlsx") });
    expect(rWhole.overallStatus).toBe("PASS");
    expect(rWhole.schedule[0]?.corePricePct).toBeCloseTo(0.05, 6);
    expect(rWhole.schedule[0]?.organicGrowthPct).toBeCloseTo(0.06, 6);
    expect(rWhole.schedule[0]?.ebitdaMarginPct).toBeCloseTo(0.30, 6);

    // 2. Unlabeled single-column stress sheet (Core 1.5, Vol -3.5, Org -2.0 -> ALL converted uniformly to whole-%!)
    const stressWholeBytes = buildCleanXlsxBytes([
      {
        name: "Stress_Whole",
        rows: [
          ["Regional Solid Waste ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Core Price (%)", 1.5],
          ["Internal Volume Growth (%)", -3.5],
          ["Organic Revenue Growth (%)", -2.0],
        ],
      },
    ]);
    const rStr = runWasteEnvAudit({ xlsxModel: await parseXlsxBytes(stressWholeBytes, "str_whole.xlsx") });
    expect(rStr.checks.some((c) => c.accountKey === "WASTE_ORGANIC_GROWTH_PROOF" && c.status === "PASS")).toBe(true);
    expect(rStr.schedule[0]?.corePricePct).toBeCloseTo(0.015, 6);
    expect(rStr.schedule[0]?.internalVolumePct).toBeCloseTo(-0.035, 6);
    expect(rStr.schedule[0]?.organicGrowthPct).toBeCloseTo(-0.02, 6);
  });

  test("RT74-02, RT74-07, RT74-15: Sub-collection summation, SEC 10-K labels (Disposal Tons, Recycling Sales, Env Solutions, RNG, Additions to PP&E, Balance beg/end), Intercompany/OpEx/FX guards & Core Price prio", async () => {
    const wm10kBytes = buildCleanXlsxBytes([
      {
        name: "WM_10K",
        rows: [
          ["Waste Management 10-K ($ in millions, except tipping fees in actuals)"],
          ["Metric", "FY 2025"],
          ["Average Yield (%)", 0.045],
          ["Core Price (%)", 0.055], // prio 3 > Average Yield prio 2!
          ["Residential Collection Revenue", 4000],
          ["Commercial Collection Revenue", 5000],
          ["Industrial Collection Revenue", 3000],
          ["Intercompany Eliminations - Collection Revenue", -500], // MUST be ignored!
          ["Disposal Tons (in millions)", 80],
          ["Average Tipping Fee ($/ton)", 65],
          ["Landfill Revenue", 5200],
          ["Recycling Commodity Sales", 1500],
          ["Environmental Solutions Revenue", 900],
          ["Landfill Gas / RNG Revenue", 400],
          ["Solid Waste Revenue", 20000], // 12000 + 5200 + 1500 + 1300 = 20000!
          ["Operating Expenses", 15000], // Total OpEx incl SG&A/D&A -> MUST NOT break GP!
          ["Cost of Operations", 12000],
          ["Gross Profit", 8000],
          ["Foreign Currency Translation", 15], // Dollar translation (no %/impact) -> MUST NOT trigger FX_GROWTH_PCT!
          ["Operating Cash Flow", 5000],
          ["Additions to Property, Plant and Equipment", 2200],
          ["Free Cash Flow", 2800],
          ["Closure & Post-Closure Liability Rollforward"],
          ["Balance, beginning of year", 2500],
          ["Environmental Remediation Accretion", 150],
          ["Closure Liability Additions", 100],
          ["Closure Cash Expenditures", 50],
          ["Balance, end of year", 2700],
        ],
      },
    ]);
    const r10k = runWasteEnvAudit({ xlsxModel: await parseXlsxBytes(wm10kBytes, "wm10k.xlsx") });
    expect(r10k.overallStatus).toBe("PASS");
    expect(r10k.schedule[0]?.corePricePct).toBeCloseTo(0.055, 6);
    expect(r10k.schedule[0]?.collectionRevenue).toBe(12_000_000_000);
    expect(r10k.schedule[0]?.envServicesRevenue).toBe(1_300_000_000);
    expect(r10k.schedule[0]?.fxGrowthPct).toBeUndefined();
    expect(r10k.checks.some((c) => c.accountKey === "WASTE_LANDFILL_REV_PROOF" && c.status === "PASS")).toBe(true);
    expect(r10k.checks.some((c) => c.accountKey === "WASTE_REV_MIX_PROOF" && c.status === "PASS")).toBe(true);
    expect(r10k.checks.some((c) => c.accountKey === "WASTE_GROSS_PROFIT_PROOF" && c.status === "PASS")).toBe(true);
    expect(r10k.checks.some((c) => c.accountKey === "WASTE_FCF_PROOF" && c.status === "PASS")).toBe(true);
    expect(r10k.checks.some((c) => c.accountKey === "WASTE_CLOSURE_ROLLFORWARD_PROOF" && c.status === "PASS")).toBe(true);
  });

  test("RT74-03, RT74-04, RT74-05, RT74-06, RT74-09, RT74-10, RT74-11: Strict sector guard, Veolia FFO acceptance, Airspace CY unit mismatch, Cross-Currency, Domain Guards, Scale & Hazmat floor", async () => {
    // 1. RT74-03: ACCEPT Veolia Waste with "FFO / Net Debt", REJECT Mining/Airline/Bank/Consulting/Walmart generic sheets!
    const veoliaBytes = buildCleanXlsxBytes([
      {
        name: "Veolia_Waste",
        rows: [
          ["Veolia Waste & Recycling (EUR in millions, except tipping fees in actuals)"],
          ["Metric", "FY 2025"],
          ["Landfill Tons Disposed (in millions)", 40],
          ["Average Tipping Fee (EUR/ton)", 70],
          ["Landfill Revenue", 2800],
          ["FFO / Net Debt (%)", 0.28],
        ],
      },
    ]);
    expect(runWasteEnvAudit({ xlsxModel: await parseXlsxBytes(veoliaBytes, "veolia.xlsx") }).overallStatus).toBe("PASS");

    for (const [name, rows] of [
      ["Newmont_Remediation", [["Newmont Gold Mine Environmental Remediation ($ in millions)"], ["Metric", "FY 2025"], ["Beginning Environmental Remediation Liability", 500], ["Ending Environmental Remediation Liability", 520], ["Total Revenue", 12000], ["Adjusted EBITDA", 2400], ["Adjusted EBITDA Margin (%)", 0.20]]],
      ["Airline_ESG", [["Delta Airlines Circular Economy ($ in millions)"], ["Metric", "FY 2025"], ["CASM ($)", 0.14], ["Operating Cash Flow", 4000], ["CapEx", 2000], ["Free Cash Flow", 2000]]],
      ["Bank_Circular", [["JPMorgan Circular Economy ($ in millions)"], ["Metric", "FY 2025"], ["Net Interest Margin (%)", 0.028], ["Total Revenue", 150000]]],
      ["Walmart_Landfill", [["Walmart Zero Landfill Sustainability ($ in millions)"], ["Metric", "FY 2025"], ["Operating Cash Flow", 35000], ["CapEx", 20000], ["Free Cash Flow", 15000]]],
    ] as const) {
      const b = buildCleanXlsxBytes([{ name, rows: rows as unknown as Array<Array<string | number>> }]);
      expect(runWasteEnvAudit({ xlsxModel: await parseXlsxBytes(b, `${name}.xlsx`) }).overallStatus).toBe("INCOMPLETE");
    }

    // 2. RT74-04: Airspace (million cubic yards) vs Disposal (million tons) emits WASTE_UNIT_MISMATCH WARNING (not bogus FAIL!)
    const airCyBytes = buildCleanXlsxBytes([
      {
        name: "WM_Airspace_CY",
        rows: [
          ["Waste Management ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Landfill Tons Disposed (in millions)", 100],
          ["Remaining Permitted Airspace (million cubic yards)", 5000],
          ["Remaining Landfill Life (Years)", 42.0],
        ],
      },
    ]);
    const rAir = runWasteEnvAudit({ xlsxModel: await parseXlsxBytes(airCyBytes, "air_cy.xlsx") });
    expect(rAir.schedule[0]?.remainingAirspace).toBe(5_000_000_000);
    expect(rAir.checks.some((c) => c.accountKey === "WASTE_UNIT_MISMATCH" && c.status === "WARNING")).toBe(true);
    expect(rAir.checks.some((c) => c.accountKey === "WASTE_AIRSPACE_LIFE_PROOF" && c.status === "FAIL")).toBe(false);

    // 3. RT74-05: Cross-currency mix & closure rollforward emit WASTE_CURRENCY_MISMATCH FAIL!
    const gflXccyBytes = buildCleanXlsxBytes([
      {
        name: "GFL_CrossCcy",
        rows: [
          ["GFL Environmental (CAD in millions)"],
          ["Metric", "FY 2025"],
          ["Collection Revenue (CAD)", 3000],
          ["Environmental Services Revenue (USD)", 1000],
          ["Total Revenue (CAD)", 4000],
          ["Beginning Closure Liability (CAD)", 500],
          ["Closure Accretion (CAD)", 50],
          ["Ending Closure Liability (USD)", 550],
        ],
      },
    ]);
    const rXccy = runWasteEnvAudit({ xlsxModel: await parseXlsxBytes(gflXccyBytes, "gfl_xccy.xlsx") });
    expect(rXccy.checks.filter((c) => c.accountKey === "WASTE_CURRENCY_MISMATCH" && c.status === "FAIL").length).toBeGreaterThanOrEqual(2);

    // 4. RT74-06: Negative Rev/Route, negative Closure Accretion, Internalized > Collected all emit FAIL domain errors; negative Recycling Price emits WARNING!
    const guardBytes = buildCleanXlsxBytes([
      {
        name: "WM_Guards",
        rows: [
          ["Waste Management ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Collection Routes", 1000],
          ["Revenue per Route", -500],
          ["Recycled Tons (in millions)", 10],
          ["Blended Recycling Commodity Price ($/ton)", -50],
          ["Recycling Revenue", -500],
          ["Internalized Tons (in millions)", 90],
          ["Total Collected Tons (in millions)", 80],
          ["Beginning Closure Liability", 2000],
          ["Closure Accretion Expense", -150],
          ["Closure Cash Expenditures", 100],
          ["Ending Closure Liability", 2050],
        ],
      },
    ]);
    const rG = runWasteEnvAudit({ xlsxModel: await parseXlsxBytes(guardBytes, "guards.xlsx") });
    expect(rG.checks.some((c) => c.accountKey === "WASTE_REV_ROUTE_DOMAIN_ERR" && c.status === "FAIL")).toBe(true);
    expect(rG.checks.some((c) => c.accountKey === "WASTE_INT_EXCEEDS_COLL_ERR" && c.status === "FAIL")).toBe(true);
    expect(rG.checks.some((c) => c.accountKey === "WASTE_CLOS_ACCRETION_DOMAIN_ERR" && c.status === "FAIL")).toBe(true);
    expect(rG.checks.some((c) => c.accountKey === "WASTE_REC_PRICE_WATCH" && c.status === "WARNING")).toBe(true);

    // 5. RT74-09 & RT74-10 & RT74-11: Unlabeled scaled Rev/Route, Q1 annualized Rev/Route, general `except` banner strip, currency-less section header, & solid-waste 24% EBITDA floor even with "Hazardous" in banner!
    const scaleQ1Bytes = buildCleanXlsxBytes([
      {
        name: "WM_Q1_Haz",
        rows: [
          ["WM Solid & Hazardous Waste ($ in thousands, except collection revenue in millions)"],
          ["Metric", "Q1 2025"],
          ["Collection Routes", 100],
          ["Revenue per Route", 800], // Unlabeled $K -> $800K/yr -> Q1 prorated = $20M!
          ["Collection Revenue ($ in millions)", 20],
          ["Operating Results (in millions)"],
          ["Landfill Tons Disposed (in millions)", 1],
          ["Average Tipping Fee ($/ton)", 60],
          ["Landfill Revenue", 60],
          ["Environmental Services Revenue", 5],
          ["Total Revenue", 85],
          ["Adjusted EBITDA", 17],
          ["Adjusted EBITDA Margin (%)", 0.20], // Solid waste dominates (80M vs 5M) -> MUST trigger <24% WATCH!
        ],
      },
    ]);
    const rSQ = runWasteEnvAudit({ xlsxModel: await parseXlsxBytes(scaleQ1Bytes, "sq.xlsx") });
    expect(rSQ.checks.some((c) => c.accountKey === "WASTE_ROUTE_REV_PROOF" && c.status === "PASS")).toBe(true);
    expect(rSQ.checks.some((c) => c.accountKey === "WASTE_LANDFILL_REV_PROOF" && c.status === "PASS")).toBe(true);
    expect(rSQ.checks.some((c) => c.accountKey === "WASTE_WATCH_WEAK_EBITDA" && c.status === "WARNING")).toBe(true);
  });

  test("RT74-08, RT74-12, RT74-14: Exact Deal-Room numeric cascade dedup, uniform LEGACY.LEFT/RIGHT empty_arg -> #VALUE! & exporter 44-col JSDoc", async () => {
    // 1. RT74-08: Single typo in Total Revenue ($25B vs $20B) cascades into GP, GM, EBITDA Margin -> only 1 CRITICAL!
    const revTypoBytes = buildCleanXlsxBytes([
      {
        name: "WM_RevTypo",
        rows: [
          ["Waste Management ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Collection Revenue", 12000],
          ["Landfill Revenue", 8000],
          ["Total Revenue", 25000], // Single typo (true 20000)
          ["Cost of Operations", 12000],
          ["Gross Profit", 8000], // True 20000 - 12000
          ["Gross Margin (%)", 0.40], // True 8000 / 20000
          ["Adjusted EBITDA", 6000],
          ["Adjusted EBITDA Margin (%)", 0.30], // True 6000 / 20000
        ],
      },
    ]);
    const drRev = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(revTypoBytes, "rev_typo.xlsx") });
    const wFlags = drRev.redFlags.filter((f) => f.pillar === "WASTE_ENV_CIRCULAR");
    expect(wFlags.filter((f) => f.priority === "CRITICAL").length).toBe(1);
    expect(wFlags.filter((f) => f.priority === "HIGH").length).toBe(3);

    // 2. RT74-08: Independent Reported Growth typo is NOT suppressed by Organic Growth break!
    const indepOrgBytes = buildCleanXlsxBytes([
      {
        name: "WM_IndepOrg",
        rows: [
          ["Waste Management ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Core Price (%)", 0.05],
          ["Internal Volume Growth (%)", 0.01],
          ["Organic Revenue Growth (%)", 0.07], // BREAK (should be 6%)
          ["Acquisitions Growth (%)", 0.02],
          ["Reported Revenue Growth (%)", 0.12], // Independent BREAK (matches neither 8% nor 9%!)
        ],
      },
    ]);
    const drOrg = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(indepOrgBytes, "indep_org.xlsx") });
    expect(drOrg.redFlags.filter((f) => f.pillar === "WASTE_ENV_CIRCULAR" && f.priority === "CRITICAL").length).toBe(2);

    // 3. RT74-12: Uniform strict empty_arg -> #VALUE! on LEGACY.LEFT & LEGACY.RIGHT
    const ctx = { currentSheet: "S", getCellValue: () => ({ status: "OK" as const, value: null }) };
    expect(evaluateFormula('=LEGACY.LEFT("ABC",)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.RIGHT("ABC",)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEFT("ABC",)', ctx)).toEqual({ status: "OK", value: "" });

    // 4. RT74-14: Accurate 44-column comment in exporter.ts
    const expSrc = readFileSync(join(process.cwd(), "packages/xlsx/src/exporter.ts"), "utf8");
    expect(expSrc).toContain("44-column institutional schedule");
  });
});
