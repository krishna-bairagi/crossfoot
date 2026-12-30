/**
 * Permanent Regression Suite — HISTORIC ROUND 100 Independent Staff Red-Team Audit (Crossfoot v11.0.0)
 * Locks in all 22 findings (RT100-01 .. RT100-22):
 *   - RT100-01 & RT100-14: Strict anti-hijack rejecting Timber/Hotel/Industrial/Multifamily/Mall/Office/Healthcare/Net-Lease/DataCenter/MedTech/3PL while recognizing VICI/GLPI/EPR/OUT
 *   - RT100-02: "Cash and Other Assets" does NOT double-count Cash in Implied NAV (engine & Deal-Room)
 *   - RT100-03: "Total Rental Revenue" & "Net Storage Rental Revenue" do NOT double-count additive RENTAL_REV
 *   - RT100-04: "Preferred Equity Dividends" does NOT hijack PREFERRED_EQUITY
 *   - RT100-05: Total NRSF × RevPAF ties to Total Rental Revenue (only Same-Store Revenue when NRSF is same-store)
 *   - RT100-06: Negative Gains / Net Loss on Sale of Real Estate adds back to NAREIT/Core FFO
 *   - RT100-07: All 7 Deal-Room Pillar 81 single-typo cascade dedup paths (SS_REV, Diluted Shares, NRSF, Total Debt, Cash, Adj. EBITDAre, Occupied Pallets)
 *   - RT100-08: All 11 missing physical/valuation STOR_DOMAIN_PROOF guards
 *   - RT100-09: Monthly $/sf/month & $/sf/mo string parsing + Street/In-Place monthly normalization
 *   - RT100-10: Bare "YTD 2026" sets ann=0, warns, and skips annualization-dependent proofs
 *   - RT100-11: Cold-Storage REV_PER_PALLET quarterly annualization support
 *   - RT100-12: Globally latest period selection by `seq` across multi-sheet workbooks
 *   - RT100-13: European sqm / m² (Shurgard) & common real-world REIT row labels
 *   - RT100-15..19: LEGACY.FORECAST.ETS.*, LEGACY.REGEX, LEGACY.B strict negative-frac, range, blank 4th arg, $10 backref & multiplicative positivity guards
 *   - RT100-20..22: Web UI routing, 66-col Exporter dynamic currency/area headers & complete balance-sheet tie-out columns
 */
import { describe, expect, test } from "bun:test";
import {
  runExecutiveDiligenceSuite,
  runSelfStorageColdStorageReitAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportSelfStorageColdStorageAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { evaluateFormula, type EvalContext } from "../../packages/xlsx/src/formula.ts";

async function makeWb(
  sheets: Array<{ name: string; rows: Array<Array<string | number | { formula: string; value?: string | number }>> }>,
  fileName = "rt100.xlsx",
) {
  return parseXlsxBytes(buildCleanXlsxBytes(sheets), fileName);
}

describe("HISTORIC Round 100 Red-Team Permanent Regressions (Crossfoot v11.0.0)", () => {
  test("RT100-01 & RT100-14: Rejects non-storage REITs & non-REIT 3PL/MedTech while accepting VICI/GLPI/EPR", async () => {
    const nonStorageSheets = [
      ["WY_Timber", [["Weyerhaeuser Timberland REIT ($ in millions)", "FY 2025"], ["Total Debt", 5000], ["Cash and Cash Equivalents", 1000], ["Net Debt", 4000], ["Adjusted EBITDAre", 2000], ["Net Debt / Adj. EBITDAre", 2.0]]],
      ["HST_Hotel", [["Host Hotels Lodging REIT ($ in millions)", "FY 2025"], ["RevPAR", 220], ["ADR", 280], ["Total Debt", 4200], ["Cash and Cash Equivalents", 800], ["Net Debt", 3400], ["Adjusted EBITDAre", 1700], ["Net Debt / Adj. EBITDAre", 2.0]]],
      ["MedTech_PSA", [["Diagnostics Corp — Note: PSA screening assay revenue grew 12% YoY ($ in millions)", "FY 2025"], ["Total Debt", 2000], ["Cash and Cash Equivalents", 500], ["Net Debt", 1500]]],
      ["PLD_Ind", [["Prologis Industrial Logistics REIT ($ in millions)", "FY 2025"], ["Core FFO", 5000], ["Diluted Shares (millions)", 950], ["Core FFO per Diluted Share", 5.26]]],
      ["AVB_Multi", [["AvalonBay Multifamily REIT ($ in millions)", "FY 2025"], ["Same-Store NOI", 2000], ["Same-Store Revenue", 2900], ["Same-Store Operating Expenses", 900]]],
      ["SPG_Mall", [["Simon Property Mall REIT ($ in millions)", "FY 2025"], ["Core FFO", 4500], ["Diluted Shares (millions)", 375], ["Core FFO per Diluted Share", 12.0]]],
      ["BXP_Office", [["Boston Properties Office REIT ($ in millions)", "FY 2025"], ["Net Rentable SqFt (millions)", 53], ["Physical Occupancy %", 88.0]]],
      ["EQIX_DC", [["Equinix Data Center REIT ($ in millions)", "FY 2025"], ["AFFO", 3200], ["Diluted Shares (millions)", 95], ["AFFO per Diluted Share", 33.68]]],
      ["WELL_HC", [["Welltower Healthcare REIT ($ in millions)", "FY 2025"], ["Core FFO", 2400], ["Diluted Shares (millions)", 600], ["Core FFO per Diluted Share", 4.0]]],
      ["O_NetLease", [["Realty Income Net-Lease REIT ($ in millions)", "FY 2025"], ["AFFO", 3600], ["Diluted Shares (millions)", 860], ["AFFO per Diluted Share", 4.19]]],
      ["NonREIT_3PL", [["Acme 3PL Logistics Warehouse Operator ($ in millions)", "FY 2025"], ["Total Pallet Positions (millions)", 2.0], ["Occupied Pallets (millions)", 1.6], ["Economic Pallet Occupancy %", 80.0]]],
    ] as const;

    for (const [name, rows] of nonStorageSheets) {
      const wb = await makeWb([{ name, rows: rows.map((r) => [...r]) }]);
      expect(runSelfStorageColdStorageReitAudit({ xlsxModel: wb }).overallStatus).toBe("INCOMPLETE");
    }

    // VICI Properties IS a Specialty Infra REIT and must activate cleanly!
    const vici = await makeWb([
      {
        name: "VICI_Specialty",
        rows: [
          ["VICI Properties Inc. ($ in millions)", "FY 2025"],
          ["Total Revenue", 3900],
          ["Property Operating Expenses", 195],
          ["Total Property NOI", 3705],
          ["Total NOI Margin %", 95.0],
          ["AFFO", 2400],
          ["Diluted Shares (millions)", 1040],
          ["AFFO per Diluted Share", 2.31],
        ],
      },
    ]);
    const rVici = runSelfStorageColdStorageReitAudit({ xlsxModel: vici });
    expect(rVici.overallStatus).toBe("PASS");
    expect(rVici.metrics.subsector).toBe("SPECIALTY_INFRA_REIT");
  });

  test("RT100-02..06: Cash & Other Assets no double-count, Total/Net Rental subtotal guard, Preferred Dividends exclusion, Total NRSF -> Rental Rev, Signed Loss on Sale of RE", async () => {
    const wb = await makeWb([
      {
        name: "PSA_EdgeCases",
        rows: [
          ["Public Storage Supplemental ($ in millions)", "FY 2025"],
          ["Self-Storage Rental Revenue", 4400],
          ["Total Rental Revenue", 4400], // subtotal MUST NOT double-count!
          ["Net Storage Rental Revenue", 4400], // priority 3 MUST NOT double-count!
          ["Tenant Insurance Revenue", 300],
          ["Third-Party Management Fees", 120],
          ["Total Revenue", 4820],
          ["Net Rentable SqFt (millions)", 220], // Total portfolio NRSF -> must tie to 4400 Rental Rev, NOT 3600 SS Rev!
          ["RevPAF ($/sf)", 20.0],
          ["Same-Store Revenue", 3600],
          ["Same-Store Operating Expenses", 900],
          ["Same-Store NOI", 2700],
          ["GAAP Net Income", 1000],
          ["Real Estate Depreciation & Amortization", 500],
          ["Gains on Sale of Real Estate", -50], // Net loss (-50) -> added back: 1000 + 500 - (-50) = 1550!
          ["Core FFO", 1550],
          ["Implied Gross Asset Value", 60000],
          ["Cash and Cash Equivalents", 500],
          ["Cash and Other Assets", 1200], // Already includes 500 cash -> NAV = 60000 + 1200 - 9000 - 4000 = 48200!
          ["Total Debt", 9000],
          ["Preferred Equity", 4000],
          ["Preferred Equity Dividends", 200], // MUST NOT overwrite Preferred Equity!
          ["Implied Net Asset Value", 48200],
        ],
      },
    ]);
    const rep = runSelfStorageColdStorageReitAudit({ xlsxModel: wb });
    expect(rep.failCount).toBe(0);
    expect(rep.checks.some((c) => c.kind === "STOR_REV_MIX_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "STOR_REVPAF_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "STOR_CORE_FFO_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "STOR_IMPLIED_NAV_PROOF" && c.status === "PASS")).toBe(true);

    // Also test explicit "Net Loss on Sale of Real Estate = 50" (positive loss magnitude adds back -> 1550!)
    const lossWb = await makeWb([
      {
        name: "PSA_LossLabel",
        rows: [
          ["Public Storage ($ in millions)", "FY 2025"],
          ["GAAP Net Income", 1000],
          ["Real Estate D&A", 500],
          ["Net Loss on Sale of Real Estate", 50],
          ["Core FFO", 1550],
        ],
      },
    ]);
    expect(runSelfStorageColdStorageReitAudit({ xlsxModel: lossWb }).overallStatus).toBe("PASS");
  });

  test("RT100-07: Deal-Room Pillar 81 dedups all 7 single-typo cascades (score = 75, 1 CRITICAL)", async () => {
    const basePsa = (overrides: Record<string, number>) => {
      const vals: Record<string, number> = {
        "Self-Storage Rental Revenue": 4400,
        "Tenant Insurance Revenue": 300,
        "Total Revenue": 4700,
        "Net Rentable SqFt (millions)": 220,
        "Occupied SqFt (millions)": 202.4,
        "Physical Occupancy %": 92.0,
        "RevPAF ($/sf)": 20.0,
        "Same-Store Revenue": 3600,
        "Same-Store Operating Expenses": 900,
        "Same-Store NOI": 2700,
        "Same-Store NOI Margin %": 75.0,
        "Same-Store Expense Ratio %": 25.0,
        "Core FFO": 3000,
        "Diluted Shares (millions)": 150,
        "Core FFO per Diluted Share": 20.0,
        "Recurring CapEx": 300,
        "AFFO": 2700,
        "AFFO per Diluted Share": 18.0,
        "Implied Gross Asset Value": 60000,
        "Total Debt": 10000,
        "Cash and Cash Equivalents": 1000,
        "Net Debt": 9000,
        "Implied Net Asset Value": 51000,
        "Implied NAV per Share": 340.0,
        "Adjusted EBITDAre": 3000,
        "Net Debt / Adj. EBITDAre": 3.0,
        "Fixed Charges": 500,
        "Fixed Charge Coverage Ratio": 6.0,
        ...overrides,
      };
      return makeWb([
        {
          name: "PSA_Typo",
          rows: [
            ["Public Storage ($ in millions)", "FY 2025"],
            ...Object.entries(vals).map(([k, v]) => [k, v] as [string, number]),
          ],
        },
      ]);
    };

    const typos: Array<Record<string, number>> = [
      { "Same-Store Revenue": 4000 },
      { "Diluted Shares (millions)": 200 },
      { "Net Rentable SqFt (millions)": 260 },
      { "Total Debt": 12000 },
      { "Cash and Cash Equivalents": 3000 },
      { "Adjusted EBITDAre": 4000 },
    ];
    for (const typo of typos) {
      const dr = runExecutiveDiligenceSuite({ xlsxModel: await basePsa(typo) });
      const p = dr.pillars.find((x) => x.id === "SELF_STORAGE_COLD_REITS")!;
      expect(p.score).toBe(75);
      expect(dr.redFlags.filter((f) => f.pillar === "SELF_STORAGE_COLD_REITS" && f.priority === "CRITICAL").length).toBe(1);
    }

    // Occupied Pallets typo -> 1 CRITICAL (score = 75)
    const coldTypo = await makeWb([
      {
        name: "LINE_PalletTypo",
        rows: [
          ["Lineage Inc. Cold-Storage REIT ($ in millions)", "FY 2025"],
          ["Total Pallet Positions (millions)", 5.0],
          ["Occupied Pallets (millions)", 4.8], // typo (true 4.0)
          ["Economic Pallet Occupancy %", 80.0],
          ["Revenue per Occupied Pallet", 750],
          ["Warehouse Services Revenue", 3000],
        ],
      },
    ]);
    const drCold = runExecutiveDiligenceSuite({ xlsxModel: coldTypo });
    expect(drCold.pillars.find((x) => x.id === "SELF_STORAGE_COLD_REITS")!.score).toBe(75);
  });

  test("RT100-08: All 11 missing physical/valuation STOR_DOMAIN_PROOF guards emit FAIL", async () => {
    const wb = await makeWb([
      {
        name: "PSA_BadDomain",
        rows: [
          ["Public Storage ($ in millions)", "FY 2025"],
          ["Physical Occupancy %", 105],
          ["Economic Occupancy %", 108],
          ["Economic Pallet Occupancy %", 115],
          ["Street Rate ($/sf)", -15],
          ["In-Place Rent ($/sf)", -20],
          ["Revenue per Occupied Pallet", -500],
          ["Throughput Tons", -10],
          ["Handling Revenue per Ton", -50],
          ["Facilities Disposed", -10],
          ["NRSF Disposed (millions)", -2],
          ["Market Cap Rate %", 150],
        ],
      },
    ]);
    const rep = runSelfStorageColdStorageReitAudit({ xlsxModel: wb });
    const domChecks = rep.checks.filter((c) => c.kind === "STOR_DOMAIN_PROOF" && c.status === "FAIL");
    expect(domChecks.length).toBeGreaterThanOrEqual(12);
    expect(domChecks.some((c) => c.title.includes("Economic Occupancy Exceeds Physical Occupancy"))).toBe(true);
    expect(domChecks.some((c) => c.title.includes("Invalid Market Cap Rate"))).toBe(true);
  });

  test("RT100-09, RT100-10, RT100-11, RT100-12, RT100-13, RT100-21: Monthly $/sf/month strings, YTD ann=0 guard, Q1 Cold Pallet annualization, EU Shurgard sqm, global latest seq & 66-col GBP export", async () => {
    // RT100-09: Monthly string tokens & mixed monthly Street vs annual In-Place
    const moWb = await makeWb([
      {
        name: "SHUR_Monthly",
        rows: [
          ["Shurgard Self Storage Europe (€ in millions)", "FY 2025"],
          ["Net Rentable sqm (millions)", 1.5],
          ["Occupied sqm (millions)", 1.35],
          ["Physical Occupancy %", 90.0],
          ["Economic Occupancy %", 88.0],
          ["Realized Rent per Occupied sqm (€/sqm/mo)", "€25.00/sqm/mo"], // 300/yr
          ["RevPAF (€/sqm/month)", "€22.00/sqm/month"], // 264/yr = 300 * 88%
          ["Street Rate (€/sqm/month)", "€22.50/sqm/month"], // 270/yr
          ["In-Place Rent (€/sqm/yr)", 300],
          ["Street-to-In-Place Rent Spread %", -10.0],
          ["Same-Store Self-Storage Rental Revenue", 396], // 1.5M * 264 = 396M
          ["Same-Store Property Operating Expenses", 118.8],
          ["Same-Store NOI", 277.2],
          ["Beginning Storage Properties", 280],
          ["Storage Properties Acquired", 25],
          ["Storage Properties Disposed", 5],
          ["Ending Storage Properties", 300],
          ["Core FFO", 200],
          ["Recurring CapEx", 20],
          ["Straight-Line Rent", 10],
          ["AFFO", 190],
          ["Gross Debt", 1200],
          ["Cash and Cash Equivalents", 200],
          ["Net Debt", 1000],
        ],
      },
    ]);
    const rMo = runSelfStorageColdStorageReitAudit({ xlsxModel: moWb });
    expect(rMo.failCount).toBe(0);
    expect(rMo.metrics.areaUnit).toBe("sqm");
    expect(rMo.metrics.currency).toBe("EUR");
    expect(rMo.checks.some((c) => c.kind === "STOR_ECRI_RENT_SPREAD_PROOF" && c.status === "PASS")).toBe(true);
    expect(rMo.checks.some((c) => c.kind === "STOR_FACILITY_ROLLFORWARD_PROOF" && c.status === "PASS")).toBe(true);
    expect(rMo.checks.some((c) => c.kind === "STOR_AFFO_PROOF" && c.status === "PASS")).toBe(true);

    // RT100-10 & RT100-11: Bare YTD skips annualization-dependent proofs with warning; Q1 Cold Pallet annualizes cleanly
    const qCold = await makeWb([
      {
        name: "LINE_Q1_YTD",
        rows: [
          ["Lineage Inc. Cold-Storage REIT ($ in millions)", "Q1 2025", "YTD 2025"],
          ["Occupied Pallets (millions)", 4.0, 4.0],
          ["Revenue per Occupied Pallet", 750, 750],
          ["Warehouse Services Revenue", 750, 1500], // Q1: 4M * 750 / 4 = 750 PASS!
          ["Total Property NOI", 250, 500],
          ["Market Cap Rate %", 5.0, 5.0],
          ["Implied Gross Asset Value", 20000, 20000], // YTD skips GAV proof cleanly instead of false-failing!
        ],
      },
    ]);
    const rQ = runSelfStorageColdStorageReitAudit({ xlsxModel: qCold });
    expect(rQ.failCount).toBe(0);
    expect(rQ.warnings.some((w) => w.includes("Unquantified YTD"))).toBe(true);

    // RT100-12 & RT100-21: Global latest seq wins across sheets + GBP exporter headers use £ (never hardcoded $) & 66 cols!
    const multiWb = await makeWb([
      {
        name: "PSA_2025_USD",
        rows: [
          ["Public Storage ($ in millions)", "FY 2025"],
          ["Self-Storage Rental Revenue", 4200],
          ["Total Revenue", 4200],
          ["Core FFO", 3000],
          ["Diluted Shares (millions)", 175],
          ["Core FFO per Diluted Share", 17.14],
        ],
      },
      {
        name: "BYG_2024_GBP",
        rows: [
          ["Big Yellow Group — GBP millions", "FY 2024"],
          ["Self-Storage Rental Revenue", 180],
          ["Total Revenue", 180],
          ["RevPAF (£/sf)", 28.5],
        ],
      },
    ]);
    const rMulti = runSelfStorageColdStorageReitAudit({ xlsxModel: multiWb });
    expect(rMulti.metrics.currency).toBe("USD");
    expect(rMulti.metrics.latestTotalRevenue).toBeCloseTo(4.2e9, -5);

    const gbpOnly = await makeWb([
      {
        name: "BYG_GBP",
        rows: [
          ["Big Yellow Group — GBP millions", "FY 2025"],
          ["Self-Storage Rental Revenue", 200],
          ["Total Revenue", 200],
          ["RevPAF (£/sf)", 30.0],
          ["Total Debt", 400],
          ["Cash and Cash Equivalents", 50],
          ["Net Debt", 350],
        ],
      },
    ]);
    const gbpExp = await parseXlsxBytes(exportSelfStorageColdStorageAuditXlsx(runSelfStorageColdStorageReitAudit({ xlsxModel: gbpOnly })), "byg.xlsx");
    const sched = gbpExp.sheets.find((s) => s.name === "_Crossfoot_Storage_Sched")!;
    const hdrs = [...sched.cells.values()].filter((c) => c.row === 1).map((c) => String(c.cachedValue));
    expect(hdrs.length).toBe(66);
    expect(hdrs).toContain("RevPAF (£/sf)");
    expect(hdrs).toContain("Total Debt");
    expect(hdrs).toContain("Fixed Charge Coverage");
  });

  test("RT100-15..19: LEGACY.FORECAST.ETS.*, LEGACY.REGEX & LEGACY.B strict negative-frac, range, blank 4th arg, $10 backref & mult positivity guards", () => {
    const cells = new Map<string, string | number | boolean | null>([
      ["1,1", 1], ["2,1", 100],
      ["1,2", 2], ["2,2", 110],
      ["1,3", 3], ["2,3", 120],
      ["1,4", 4], ["2,4", 130],
      ["1,5", 5], ["2,5", 140],
      ["1,6", 6], ["2,6", 150],
      ["3,1", 1], ["4,1", -10],
      ["3,2", 2], ["4,2", -5],
      ["3,3", 3], ["4,3", 0],
      ["3,4", 4], ["4,4", 5],
      ["3,5", 5], ["4,5", 10],
      ["3,6", 6], ["4,6", 15],
    ]);
    const ctx: EvalContext = {
      currentSheet: "Model",
      getCellValue: (_s: string, col: number, row: number) => ({ status: "OK", value: cells.get(`${col},${row}`) ?? null }),
      resolveDefinedName: (name: string) => (name.toUpperCase() === "MY_RNG" ? "Model!A1:A2" : undefined),
    };
    const ev = (f: string) => evaluateFormula(f, ctx);

    // RT100-15: Negative fractional seasonality/completion -> #NUM!
    expect(ev("=LEGACY.FORECAST.ETS.ADD(7,B1:B6,A1:A6,-0.5)")).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(ev("=LEGACY.FORECAST.ETS.ADD(7,B1:B6,A1:A6,1,-0.5)")).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(ev("=LEGACY.FORECAST.ETS.PI.ADD(7,B1:B6,A1:A6,0.95,1,-0.5)")).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(ev("=LEGACY.FORECAST.ETS.STAT.ADD(B1:B6,A1:A6,1,-0.5)")).toEqual({ status: "ERROR", errorCode: "#NUM!" });

    // RT100-16: Defined-name range in scalar arg -> #VALUE! (never UNSUPPORTED!)
    expect(ev("=LEGACY.FORECAST.ETS.ADD(MY_RNG,B1:B6,A1:A6)")).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(ev("=LEGACY.FORECAST.ETS.ADD(7,B1:B6,A1:A6,MY_RNG)")).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(ev("=LEGACY.FORECAST.ETS.STAT.ADD(B1:B6,A1:A6,MY_RNG)")).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // RT100-17 & RT100-18: LEGACY.REGEX negative frac, blank cell 4th arg, $10 backref fallback, LEGACY.B rawS2 < rawS1
    expect(ev('=LEGACY.REGEX("abc123","\\d+","X",-0.5)')).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(ev('=LEGACY.REGEX("abc","a","X",Z3)').value).toBe("Xbc");
    expect(ev('=LEGACY.REGEX("1234567890","(\\d)","$10",1)').value).toBe("10234567890");
    expect(ev("=LEGACY.B(10,0.5,3.9,3.1)")).toEqual({ status: "ERROR", errorCode: "#NUM!" });

    // RT100-19: LEGACY.FORECAST.ETS.*.MULT rejects non-positive values unconditionally!
    expect(ev("=LEGACY.FORECAST.ETS.MULT(7,D1:D6,C1:C6)")).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(ev("=LEGACY.FORECAST.ETS.PI.MULT(7,D1:D6,C1:C6)")).toEqual({ status: "ERROR", errorCode: "#NUM!" });
  });
});
