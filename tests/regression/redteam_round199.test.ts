import { describe, expect, test } from "bun:test";
import {
  runDistrictEnergyAuditFromXlsx,
  runEvChargingInfraAuditFromXlsx,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v21.2.0 Round 199 Red-Team Regression Suite (RT199-01..RT199-14)", () => {
  test("RT199-01: Non-IG / Sub-IG / Below Investment Grade ratings NEVER invert to Investment Grade (EV + District Energy)", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "EV_Charging",
          rows: [
            ["EVgo DC Fast-Charging Portfolio (USD)", "FY 2026"],
            ["Active DCFC Stalls", 200],
            ["NEVI Network Uptime", 0.985],
            ["Stall Utilization", 0.25],
            ["Total Revenue", 20000000],
            ["Site-Host Partner", "Credit Rating", "Annual Revenue", "Share (%)"],
            ["Acme Fleet", "Non-IG", 8000000, 0.40],
            ["Beta Strip Mall", "Sub-IG", 6000000, 0.30],
            ["Gamma Depot", "Below Investment Grade", 6000000, 0.30],
          ],
        },
      ]),
      "rt199_nonig.xlsx",
    );
    const rep = runEvChargingInfraAuditFromXlsx(wb);
    expect(rep.metrics.igCounterpartySharePct).toBeCloseTo(0, 1);
    expect(rep.checks.find((c) => c.id === "EVCH-07")?.status).toBe("FAIL");

    // Backport check on District Energy too
    const wbDist = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "District_Energy",
          rows: [
            ["District Energy System (USD)", "FY 2026"],
            ["Central Plant Availability", 0.99],
            ["Total Revenue", 20000000],
            ["Customer", "Credit Rating", "Annual Revenue", "Share (%)"],
            ["Private Co", "Non-IG", 20000000, 1.0],
          ],
        },
      ]),
      "rt199_dist_nonig.xlsx",
    );
    const repDist = runDistrictEnergyAuditFromXlsx(wbDist);
    expect(repDist.metrics.igCustomerSharePct).toBeCloseTo(0, 1);
  });

  test("RT199-02 + RT199-03 + RT199-04 + RT199-05: Trailing %, ($/kWh), ¢/kWh, ($000s) CapEx/Stall, Charger Revenue/OpEx & Senior Debt Rate guards", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "EV_Model",
          rows: [
            ["EV DC Fast-Charging Network ($000s)", "FY 2026"],
            ["Active DCFC Stalls", 500],
            ["NEVI Network Uptime", 98.5],
            ["Stall Utilization", 24.0],
            ["Retail Tariff (¢/kWh)", 50],
            ["Utility Power Cost (¢/kWh)", 25],
            ["Gross Margin (¢/kWh)", 25],
            ["Charging Gross Margin %", 50.0],
            ["Charger Revenue", 12000],
            ["Fleet Subscription Revenue", 8000],
            ["Total Revenue", 20000],
            ["Utility Power Cost", 10000],
            ["Site-Host Revenue Share (%)", 12.0], // MUST NOT BE MONETARY SITE LEASE EXPENSE
            ["Charger Maintenance", 2000],
            ["Total Charger OpEx", 12000],
            ["Project EBITDA", 8000],
            ["CFADS", 7000],
            ["Net Project CapEx", 67500],
            ["Net CapEx / Stall", 135], // ($000s) -> $135,000!
            ["Gross CapEx per Stall", 180], // MUST NOT OVERWRITE Net CapEx/Stall
            ["Senior Debt", 40500],
            ["Senior Debt Rate (%)", 6.5], // MUST NOT OVERWRITE Senior Debt
            ["Annual Debt Service", 4500],
            ["Debt Service Reserve Account (Months)", 7.0],
            ["Site Lease WALT", 15.0],
            ["Senior Debt Tenor", 10.0],
            ["Contracted Fleet Revenue %", 40.0],
            ["IG Site-Host %", 85.0],
          ],
        },
      ]),
      "rt199_units.xlsx",
    );
    const rep = runEvChargingInfraAuditFromXlsx(wb);
    expect(rep.metrics.activeStalls).toBe(500);
    expect(rep.metrics.retailTariffPerKwh).toBeCloseTo(0.50, 3);
    expect(rep.metrics.utilityCostPerKwh).toBeCloseTo(0.25, 3);
    expect(rep.metrics.grossMarginPerKwh).toBeCloseTo(0.25, 3);
    expect(rep.metrics.chargingGrossMarginPct).toBeCloseTo(50.0, 1);
    expect(rep.metrics.chargingSessionRevenue).toBe(12_000_000);
    expect(rep.metrics.totalOpex).toBe(12_000_000);
    expect(rep.metrics.netCapexPerStall).toBe(135_000);
    expect(rep.metrics.seniorDebt).toBe(40_500_000);
    expect(rep.metrics.dsraMonths).toBeCloseTo(7.0, 1);
    expect(rep.metrics.siteLeaseTenorYrs).toBeCloseTo(15.0, 1);
    expect(rep.metrics.contractedFleetSharePct).toBeCloseTo(40.0, 1);
    expect(rep.metrics.igCounterpartySharePct).toBeCloseTo(85.0, 1);
    expect(rep.overallStatus).toBe("PASS");
  });

  test("RT199-06 + RT199-07 + RT199-08 + RT199-09: Nameplate 24h ceiling, hybrid GM acceptance, volume×tariff tie, CapEx/stall tie, grants>gross guard & clean INCOMPLETE", async () => {
    // 1. Nameplate ceiling violation: 150 kW * 24h = 3,600 kWh max, 5,000 kWh/day impossible!
    const wbPhys = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "EV_Physics",
          rows: [
            ["EV DCFC Network (USD)", "FY 2026"],
            ["Active DCFC Stalls", 100],
            ["Nameplate Power per Stall", 150, "kW"],
            ["Stall Utilization", 20.0],
            ["kWh per Stall per Day", 5000],
            ["Annual Energy Dispensed", 182500000],
            ["NEVI Network Uptime", 99.0],
          ],
        },
      ]),
      "rt199_phys.xlsx",
    );
    expect(runEvChargingInfraAuditFromXlsx(wbPhys).checks.find((c) => c.id === "EVCH-01")?.status).toBe("FAIL");

    // 2. Hybrid total-revenue GM (64.3%) with LCFS + Fleet rev MUST PASS EVCH-02B, while fake Net CapEx/Stall & Grants > Gross FAIL EVCH-04!
    const wbHybrid = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "EV_Hybrid",
          rows: [
            ["EV DCFC Hybrid Model (USD)", "FY 2026"],
            ["Active DCFC Stalls", 100],
            ["NEVI Network Uptime", 99.0],
            ["Stall Utilization", 25.0],
            ["Annual Energy Dispensed", 10000000],
            ["Retail Tariff per kWh", 0.45],
            ["Utility Cost per kWh", 0.25],
            ["Charging Session Revenue", 4500000],
            ["Fleet Subscription Revenue", 1500000],
            ["LCFS Credit Revenue", 1000000],
            ["Total Revenue", 7000000],
            ["Utility Power Cost", 2500000],
            ["Charging Gross Margin %", 64.29], // Matches (7M - 2.5M)/7M = 64.29%!
            ["Gross Project CapEx", 10000000],
            ["NEVI Grants", 12000000], // Grants > Gross!
            ["Site Lease Tenor", 8],
            ["Senior Debt Tenor", 10], // Negative tail -> "(Tail -2.0y)", NOT "+-2.0y"
          ],
        },
      ]),
      "rt199_hybrid.xlsx",
    );
    const repHyb = runEvChargingInfraAuditFromXlsx(wbHybrid);
    expect(repHyb.checks.find((c) => c.id === "EVCH-02B")?.status).toBe("PASS");
    expect(repHyb.checks.find((c) => c.id === "EVCH-04")?.status).toBe("FAIL");
    expect(repHyb.checks.find((c) => c.id === "EVCH-06")?.actual).toContain("(Tail -2.0y)");
    expect(repHyb.checks.find((c) => c.id === "EVCH-06")?.actual).not.toContain("+-");

    // 3. Unrelated workbook with formula error stays INCOMPLETE with failCount === 0
    const wbUnrel = await parseXlsxBytes(
      buildCleanXlsxBytes([
        { name: "SaaS_ARR", rows: [["ARR", 100], ["Err", { formula: "=1/0" }]] },
      ]),
      "rt199_unrel.xlsx",
    );
    const repUnrel = runEvChargingInfraAuditFromXlsx(wbUnrel);
    expect(repUnrel.overallStatus).toBe("INCOMPLETE");
    expect(repUnrel.failCount).toBe(0);
  });

  test("RT199-10 + RT199-11 + RT199-12 + RT199-13: COM.MICROSOFT.* odd-coupon overflow #NUM!, negative fractional serial #NUM!, omitted trailing basis & PROB ref vs literal parity", () => {
    const grid: Record<string, number | string | boolean | null> = {
      A1: null,
      B1: 1,
      C1: true,
    };
    const ctx: EvalContext = {
      currentSheet: "Sheet1",
      getCellValue: (_sh, col, row) => {
        const key = `${String.fromCharCode(64 + col)}${row}`;
        return { status: "OK", value: grid[key] ?? null };
      },
    };
    // RT199-10: Overflow date string "1e309" -> #NUM! (not #VALUE!)
    expect(evaluateFormula('=COM.MICROSOFT.ODDFPRICE("1e309",46800,44910,45150,0.055,0.062,100,2,0)', ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula('=COM.MICROSOFT.ODDLPRICE("1e309",46800,46450,0.06,0.055,100,2,0)', ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });

    // RT199-11: Negative fractional serial -0.5 -> #NUM! (not truncated to 0!)
    expect(evaluateFormula("=COM.MICROSOFT.ODDLPRICE(100,200,-0.5,0.06,0.055,100,2,0)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=COM.MICROSOFT.ODDFPRICE(100,1000,-0.5,200,0.05,0.05,100,2,0)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });

    // RT199-12: Omitted trailing optional `basis` defaults to 0 cleanly
    const rWith = evaluateFormula("=COM.MICROSOFT.ODDLPRICE(46600,46800,46450,0.06,0.055,100,2,0)", ctx);
    const rOmit = evaluateFormula("=COM.MICROSOFT.ODDLPRICE(46600,46800,46450,0.06,0.055,100,2,)", ctx);
    expect(rOmit).toEqual(rWith);

    // Excel-spec verification for COM.MICROSOFT.ODDFPRICE & COM.MICROSOFT.ODDFYIELD (Calc 24.2 stubs ODDF* as #VALUE!)
    const oddfP = evaluateFormula("=COM.MICROSOFT.ODDFPRICE(DATE(2025,2,15),DATE(2030,6,1),DATE(2025,1,10),DATE(2025,6,1),0.055,0.062,100,2,0)", ctx);
    expect(oddfP.status).toBe("OK");
    expect(Number(oddfP.value)).toBeCloseTo(96.88182918178065, 8);
    const oddfY = evaluateFormula("=COM.MICROSOFT.ODDFYIELD(DATE(2025,2,15),DATE(2030,6,1),DATE(2025,1,10),DATE(2025,6,1),0.055,96.88182918178065,100,2,0)", ctx);
    expect(oddfY.status).toBe("OK");
    expect(Number(oddfY.value)).toBeCloseTo(0.062, 6);

    // RT199-13: PROB single-cell ref A1 matches 1x1 range A1:A1 on blank/boolean cells
    expect(evaluateFormula("=COM.MICROSOFT.PROB(A1,B1,0)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=COM.MICROSOFT.PROB(A1:A1,B1:B1,0)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=COM.MICROSOFT.PROB(C1,B1,1)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=COM.MICROSOFT.PROB(TRUE,1,1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });
});
