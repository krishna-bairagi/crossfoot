import { describe, expect, test } from "bun:test";
import { runLeoSpaceInfraAuditFromXlsx } from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("Red-Team Round 201 — Crossfoot v21.4.0 LEO Space Infra (#89) & 2,240-Fn Calc Parity Lock (4,000+ Cumulative Fixes!)", () => {
  test("RT201-01, RT201-02 & RT201-12: activeSatellites guards, slash-paired revenue/OpEx/CapEx labels, Terminal CapEx, EBITDA Availability, No IG, Year & Top-1", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "LEO_Model",
          rows: [
            ["LEO Satellite Constellation Model ($M)", "FY 2026"],
            ["Active In-Orbit Satellites", 240],
            ["Satellites Launched", 500],
            ["Decommissioned Satellites", 12],
            ["Usable Satellite Capacity (Gbps)", 10000],
            ["Contracted Satellite Capacity (Gbps)", 7500],
            ["Gateway SLA Availability", 99.8],
            ["EBITDA Availability", 99.9],
            ["Satellite Useful Life (Year)", 8],
            ["Defense Revenue Share (%)", 72],
            ["Maritime / Aviation Revenue ($M)", 200],
            ["Gov / Defense Revenue ($M)", 300],
            ["Enterprise / Residential Broadband Revenue ($M)", 100],
            ["Total Space-Comms Revenue ($M)", 600],
            ["Ground / TT&C OpEx ($M)", 120],
            ["Launch / In-Orbit Insurance ($M)", 80],
            ["Total OpEx ($M)", 200],
            ["Project EBITDA ($M)", 400],
            ["CFADS ($M)", 340],
            ["Satellite Manufacturing CapEx ($M)", 900],
            ["Launch Vehicle CapEx ($M)", 400],
            ["Ground / Gateway CapEx ($M)", 200],
            ["Terminal CapEx ($M)", 50],
            ["Total Project CapEx ($M)", 1500],
            ["Senior Debt ($M)", 800],
            ["Annual Debt Service ($M)", 180],
            ["DSRA Balance ($M)", 100],
            ["ITU Spectrum License (Years)", 15],
            ["Senior Debt Tenor", 10],
            ["Wholesale Offtake WALT", 8],
            ["No IG Offtaker Share (%)", 20],
            ["IG Offtaker Share (%)", 80],
            ["Top-1 Offtaker Share (%)", 30],
          ],
        },
      ]),
      "rt201_labels.xlsx",
    );
    const rep = runLeoSpaceInfraAuditFromXlsx(wb);
    const m = rep.metrics;
    expect(m.activeSatellites).toBe(240); // NOT 10000, 500, 12, or 80!
    expect(m.usableCapacityGbps).toBe(10_000);
    expect(m.contractedCapacityGbps).toBe(7_500);
    expect(m.gatewayAvailabilityPct).toBe(99.8); // NOT 99.9!
    expect(m.satelliteUsefulLifeYrs).toBe(8);
    expect(m.contractedBacklogSharePct).toBe(72);
    expect(m.maritimeAviationRevenue).toBe(200_000_000);
    expect(m.govDefenseRevenue).toBe(300_000_000);
    expect(m.enterpriseBroadbandRevenue).toBe(100_000_000);
    expect(m.gatewayTtcOpex).toBe(120_000_000);
    expect(m.inOrbitInsuranceExpense).toBe(80_000_000);
    expect(m.groundGatewayCapex).toBe(200_000_000);
    expect(m.activeSubscribers).toBeUndefined(); // Terminal CapEx NOT subscribers!
    expect(m.spectrumLicenseLifeYrs).toBe(15);
    expect(m.igOfftakerSharePct).toBe(80); // NOT 20!
    expect(m.maxOfftakerSharePct).toBe(30);
    expect(rep.overallStatus).toBe("PASS");
  });

  test("RT201-05, RT201-06, RT201-07, RT201-08, RT201-09 & RT201-11: Negated shadow rating, ARPU $/yr vs $/mo, 0 sats fail, $B/INR M/K subs, non-LEO rejection & Subs×ARPU without TotalRev", async () => {
    // 1. Generic non-LEO cloud warehouse with "Usable Capacity (Gbps)" -> INCOMPLETE
    const cloudWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Cloud_Capacity",
          rows: [
            ["Cloud Data Warehouse Capacity Model ($M)", "FY 2026"],
            ["Usable Capacity (Gbps)", 10000],
            ["Contracted Capacity (Gbps)", 8000],
            ["Total Revenue", 500],
            ["Total OpEx", 200],
            ["EBITDA", 300],
          ],
        },
      ]),
      "cloud_generic.xlsx",
    );
    expect(runLeoSpaceInfraAuditFromXlsx(cloudWb).overallStatus).toBe("INCOMPLETE");

    // 2. Banner Subscribers (K) non-pollution, $B / INR M / K subs, ARPU ($/yr) vs ($/mo), 0 satellites FAIL, Non-IG (BBB- shadow) -> Sub-IG, Subs×ARPU without TotalRev
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "LEO_Edge",
          rows: [
            ["LEO Satellite Constellation Model — Subscribers (K)", "FY 2026"],
            ["Active In-Orbit Satellites", 0],
            ["Gateway SLA Availability", 99.8],
            ["Satellite Design Useful Life", 8],
            ["Active Subscribers", 200, "K"],
            ["ARPU ($/yr)", 1200],
            ["Enterprise Broadband Revenue", 1.5, "$B"],
            ["In-Orbit Insurance Expense", 50, "INR M"],
            ["Anchor Offtaker", "Credit Rating", "Annual Revenue", "Backlog", "Share (%)"],
            ["Shadow Carrier Corp", "Non-IG (BBB- shadow)", 500, 2000, 100],
          ],
        },
      ]),
      "rt201_edge.xlsx",
    );
    const rep = runLeoSpaceInfraAuditFromXlsx(wb);
    expect(rep.metrics.activeSatellites).toBe(0);
    expect(rep.metrics.activeSubscribers).toBe(200_000);
    expect(rep.metrics.monthlyArpu).toBeCloseTo(100, 2); // 1200/12
    expect(rep.metrics.enterpriseBroadbandRevenue).toBe(1_500_000_000); // $B -> 1.5e9
    expect(rep.metrics.inOrbitInsuranceExpense).toBe(50_000_000); // INR M -> 50e6
    expect(rep.checks.find((c) => c.id === "LEO-01")?.status).toBe("FAIL"); // 0 sats!
    expect(rep.checks.find((c) => c.id === "LEO-02")?.status).toBe("FAIL"); // 200k*100*12 = $240M vs $1.5B!
    expect(rep.offtakers[0]!.isInvestmentGrade).toBe(false);
    expect(rep.offtakers[0]!.annualRevenue).toBe(500); // NOT overwritten by Backlog=2000 and NOT 1000x polluted by Subscribers (K)!
  });

  test("RT201-03, RT201-04, RT201-10 & RT201-13: Single-pass INDIRECT, 1×1 range scalars, zero __3D_REF__ leak, nested empty_arg/boolean parity, nested OFFSET #REF! & BAHTTEXT cap", () => {
    let a1Reads = 0;
    const ctx: EvalContext = {
      currentSheet: "Sheet1",
      getCellValue: (_sh, c, r) => {
        if (c === 1 && r === 1) {
          a1Reads++;
          return { status: "OK", value: "B2" };
        }
        if (c === 1 && r === 2) return { status: "OK", value: true };
        if (c === 2 && r === 1) return { status: "OK", value: 0 };
        if (c === 2 && r === 2) return { status: "OK", value: 42 };
        return { status: "OK", value: null };
      },
      getCellFormula: () => undefined,
      getSheetIndex: (sh) => (sh === "Sheet1" ? 0 : sh === "S" ? 1 : sh === "S2" ? 2 : undefined),
    };

    // RT201-03: Strictly single-pass read of A1 & 1×1 range scalars supported!
    a1Reads = 0;
    expect(evaluateFormula("=COM.MICROSOFT.INDIRECT(A1)", ctx)).toMatchObject({ status: "OK", value: 42 });
    expect(a1Reads).toBe(1);
    expect(evaluateFormula("=COM.MICROSOFT.INDIRECT(A1:A1)", ctx)).toMatchObject({ status: "OK", value: 42 });
    expect(evaluateFormula('=COM.MICROSOFT.INDIRECT("B2",A2:A2)', ctx)).toMatchObject({ status: "OK", value: 42 });
    expect(evaluateFormula("=COM.MICROSOFT.OFFSET(B2,B1:B1,0)", ctx)).toMatchObject({ status: "OK", value: 42 });

    // RT201-04: Zero __3D_REF__ sentinel leak & consistent empty_arg / boolean #VALUE!
    for (const f of [
      '=COM.MICROSOFT.COUNTIFS(COM.MICROSOFT.INDIRECT("S:S2!A1:A2"),">0")',
      '=COM.MICROSOFT.SUMIFS(COM.MICROSOFT.INDIRECT("S:S2!A1:A2"),B1:B2,">0")',
      '=COM.MICROSOFT.AVERAGEIFS(COM.MICROSOFT.INDIRECT("S:S2!A1:A2"),B1:B2,">0")',
      '=COM.MICROSOFT.ISFORMULA(COM.MICROSOFT.INDIRECT("S:S2!A1"))',
      '=COM.MICROSOFT.AGGREGATE(9,4,COM.MICROSOFT.INDIRECT("S:S2!A1:A2"))',
    ]) {
      const r = evaluateFormula(f, ctx);
      expect(r.status).toBe("ERROR");
      expect(r.errorCode).toBe("#VALUE!");
      expect(r.reason).not.toBe("__3D_REF__");
    }
    for (const f of [
      '=COM.MICROSOFT.COUNTIFS(COM.MICROSOFT.INDIRECT("B2",),">0")',
      '=COM.MICROSOFT.SUMIFS(COM.MICROSOFT.INDIRECT("B2",),B2,">0")',
      '=COM.MICROSOFT.AVERAGEIFS(COM.MICROSOFT.INDIRECT("B2",),B2,">0")',
      '=COM.MICROSOFT.ISFORMULA(COM.MICROSOFT.INDIRECT("B2",))',
      '=COM.MICROSOFT.AGGREGATE(9,4,COM.MICROSOFT.INDIRECT("B2",))',
      '=COM.MICROSOFT.COUNTIF(COM.MICROSOFT.INDIRECT("B2",),">0")',
      '=COM.MICROSOFT.COUNTIFS(COM.MICROSOFT.OFFSET(B2,,0),">0")',
      '=COM.MICROSOFT.COUNTIF(COM.MICROSOFT.INDIRECT(TRUE),">0")',
    ]) {
      const r = evaluateFormula(f, ctx);
      expect(r.status).toBe("ERROR");
      expect(r.errorCode).toBe("#VALUE!");
    }

    // RT201-10: Nested OFFSET out-of-bounds preserves #REF!
    expect(evaluateFormula("=COM.MICROSOFT.OFFSET(COM.MICROSOFT.OFFSET(B2,-5,0),0,0)", ctx)).toEqual({
      status: "ERROR",
      errorCode: "#REF!",
    });

    // RT201-13: BAHTTEXT post-rounding satang cap >= 1e14 returns #NUM!
    expect(evaluateFormula("=COM.MICROSOFT.BAHTTEXT(99999999999999.99)", ctx)).toEqual({
      status: "ERROR",
      errorCode: "#NUM!",
    });
  });
});
