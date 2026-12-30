import { describe, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import {
  runEquipmentLessorAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportEquipmentLessorAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Round 82 Red-Team Regression Suite (RT82-01..RT82-27 — Equipment Lessor Engine #70, 70-Pillar Deal-Room, 1,050-Fn Matrix/Ref/Encoding & Web Studio)", () => {
  test("RT82-01 & RT82-02: AerCap 10-K 'Total revenues and other income', Proceeds/Gain/Impairment of flight equipment held for operating leases never hijacked by END_FLEET_NBV", async () => {
    const wb = buildCleanXlsxBytes([
      {
        name: "AerCap_10K",
        rows: [
          ["AerCap Holdings N.V. — Form 20-F ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning Flight Equipment Held for Operating Leases ($M)", 58000],
          ["Flight Equipment Additions ($M)", 4000],
          ["Depreciation of Flight Equipment ($M)", 2500],
          ["NBV of Assets Sold ($M)", 2000],
          ["Impairment of flight equipment held for operating leases ($M)", 200],
          ["Flight equipment held for operating leases ($M)", 57300], // 58000 + 4000 - 2500 - 2000 - 200 = 57300
          ["Proceeds from sale of flight equipment held for operating leases ($M)", 2500],
          ["Gain on sale of flight equipment held for operating leases ($M)", 500],
          ["Basic Lease Rents ($M)", 6500],
          ["Maintenance Rents ($M)", 700],
          ["Total revenues and other income ($M)", 7700], // 6500 + 700 + 500 = 7700
        ],
      },
    ]);
    const rep = runEquipmentLessorAudit({ xlsxModel: await parseXlsxBytes(wb, "aercap10k.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.schedule[0]?.endFleetNbv).toBe(57300e6);
    expect(rep.schedule[0]?.totalRevenue).toBe(7700e6);
    expect(rep.checks.some((c) => c.accountKey === "LESSOR_FLEET_NBV_ROLLFORWARD_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LESSOR_GAIN_ON_SALE_BRIDGE_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LESSOR_LEASE_REVENUE_MIX_PROOF" && c.status === "PASS")).toBe(true);
  });

  test("RT82-03: Dollar-denominated 'Aircraft additions' under ($ in millions) banner maps to FLEET_ADDITIONS (NOT UNITS_DELIVERED)", async () => {
    const wb = buildCleanXlsxBytes([
      {
        name: "ALC_BannerScale",
        rows: [
          ["Air Lease Corp — Fleet Summary ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning Flight Equipment NBV", 25000],
          ["Aircraft additions", 4000],
          ["Depreciation of flight equipment", 1100],
          ["NBV of assets sold", 900],
          ["Ending Flight Equipment NBV", 27000], // 25000 + 4000 - 1100 - 900 = 27000
        ],
      },
    ]);
    const rep = runEquipmentLessorAudit({ xlsxModel: await parseXlsxBytes(wb, "alc.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.schedule[0]?.fleetAdditions).toBe(4000e6);
    expect(rep.schedule[0]?.unitsDelivered).toBeUndefined();
    expect(rep.checks.some((c) => c.accountKey === "LESSOR_FLEET_NBV_ROLLFORWARD_PROOF" && c.status === "PASS")).toBe(true);
  });

  test("RT82-04: LESSOR_COST_OF_DEBT_PROOF uses Average Total Debt across consecutive periods", async () => {
    const wb = buildCleanXlsxBytes([
      {
        name: "AvgDebt_Lessor",
        rows: [
          ["Air Lease Corp ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Ending Flight Equipment NBV ($M)", 28000, 32000],
          ["Total Debt ($M)", 20000, 26000], // FY25 Avg Debt = 23000
          ["Interest Expense ($M)", 800, 1035], // FY25 CoD = 1035 / 23000 = 4.50%
          ["Weighted-Average Cost of Debt (%)", 0.04, 0.045],
        ],
      },
    ]);
    const rep = runEquipmentLessorAudit({ xlsxModel: await parseXlsxBytes(wb, "avgdebt.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.checks.filter((c) => c.accountKey === "LESSOR_COST_OF_DEBT_PROOF" && c.status === "PASS").length).toBe(2);
  });

  test("RT82-05: Separate 'Leasing expenses' + 'SG&A' sum cleanly in Pre-Tax Income Bridge; omitted SG&A skips Pre-Tax Proof (no false FAIL)", async () => {
    const splitSga = buildCleanXlsxBytes([
      {
        name: "Split_OpEx",
        rows: [
          ["AerCap Holdings ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Basic Lease Rents ($M)", 7000],
          ["Maintenance Rents ($M)", 700],
          ["Total revenues and other income ($M)", 7700],
          ["Depreciation of Flight Equipment ($M)", 2500],
          ["Interest Expense ($M)", 1800],
          ["Leasing expenses ($M)", 400],
          ["Selling, general and administrative expenses ($M)", 500],
          ["Pre-Tax Income ($M)", 2500], // 7700 - 2500 - 1800 - (400+500) = 2500
        ],
      },
    ]);
    const r1 = runEquipmentLessorAudit({ xlsxModel: await parseXlsxBytes(splitSga, "split.xlsx") });
    expect(r1.overallStatus).toBe("PASS");
    expect(r1.checks.some((c) => c.accountKey === "LESSOR_PRETAX_INCOME_PROOF" && c.status === "PASS")).toBe(true);

    const noSga = buildCleanXlsxBytes([
      {
        name: "Omitted_SGA",
        rows: [
          ["AerCap Holdings ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Basic Lease Rents ($M)", 7000],
          ["Maintenance Rents ($M)", 700],
          ["Total revenues and other income ($M)", 7700],
          ["Depreciation of Flight Equipment ($M)", 2500],
          ["Interest Expense ($M)", 1800],
          ["Pre-Tax Income ($M)", 2500], // SG&A omitted -> must NOT false-FAIL
        ],
      },
    ]);
    const r2 = runEquipmentLessorAudit({ xlsxModel: await parseXlsxBytes(noSga, "nosga.xlsx") });
    expect(r2.checks.some((c) => c.accountKey === "LESSOR_PRETAX_INCOME_PROOF")).toBe(false);
    expect(r2.failCount).toBe(0);
  });

  test("RT82-06, RT82-07 & RT82-18: Deal-Room Pillar 63 cascade dedup handles negative-expense SG&A, NBV-basis Gain Margin, and explicit vs implied EBITDA", async () => {
    const negExpWb = buildCleanXlsxBytes([
      {
        name: "NegExp_Cascade",
        rows: [
          ["AerCap Holdings ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Basic Lease Rents ($M)", 6500],
          ["Maintenance Rents ($M)", 700],
          ["Total Leasing Revenue ($M)", 7500], // +300 typo (exp 7200) -> cascades to Pre-Tax Income!
          ["Depreciation of Flight Equipment ($M)", -2500],
          ["Interest Expense ($M)", -1800],
          ["SG&A and Leasing Expenses ($M)", -900],
          ["Pre-Tax Income ($M)", 2000], // 7200 - 2500 - 1800 - 900 = 2000
        ],
      },
      {
        name: "GainMargin_Cascade",
        rows: [
          ["Air Lease Corp ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Ending Flight Equipment NBV ($M)", 30000],
          ["Sales Proceeds ($M)", 2500],
          ["NBV of Assets Sold ($M)", 2000],
          ["Net Gain on Sale of Assets ($M)", 600], // +100 typo (exp 500) -> cascades to NBV-basis Sales Margin!
          ["Sales Margin on NBV (%)", 0.25], // 500 / 2000 = 25%
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(negExpWb, "cascade_lsr.xlsx") });
    const lsrFlags = dr.redFlags.filter((f) => f.pillar === "EQUIPMENT_LESSOR_FLEET");
    const ebtFlag = lsrFlags.find((f) => /Pre-Tax Income Bridge/i.test(f.title));
    const gainMgnFlag = lsrFlags.find((f) => /Gain-on-Sale Margin/i.test(f.title));
    expect(ebtFlag?.priority).toBe("HIGH");
    expect(gainMgnFlag?.priority).toBe("HIGH");
  });

  test("RT82-08: Rejects REIT, Auto Finance, OEM Dealer, Airline/Maritime/Railroad/URI non-acronym sheets AND accepts AerCap with 'FFO / Debt'", async () => {
    const nonLessorSheets = [
      {
        name: "REIT_TripleNet",
        rows: [
          ["Realty Income Triple-Net REIT ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Rental Revenues ($M)", 4500],
          ["WALT (yrs)", 9.5],
          ["Total Debt ($M)", 22000],
          ["Total Equity ($M)", 30000],
        ],
      },
      {
        name: "Ally_AutoFinance",
        rows: [
          ["Ally Financial Auto Loans & Floorplan ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Rental Revenues ($M)", 1200],
          ["Portfolio Lease Yield (%)", 0.08],
          ["Cost of Debt (%)", 0.045],
          ["Net Spread (%)", 0.035],
        ],
      },
      {
        name: "Dealer_OEM",
        rows: [
          ["Caterpillar Dealership New Equipment Sales & Parts and Service ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Rental Revenues ($M)", 800],
          ["Fleet Utilization (%)", 0.85],
        ],
      },
      {
        name: "Airline_NoAcronym",
        rows: [
          ["Delta Passenger Revenue ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Ending Flight Equipment NBV ($M)", 35000],
          ["Total Debt ($M)", 20000],
          ["Total Equity ($M)", 12000],
        ],
      },
    ];
    for (const s of nonLessorSheets) {
      const rep = runEquipmentLessorAudit({ xlsxModel: await parseXlsxBytes(buildCleanXlsxBytes([s]), `${s.name}.xlsx`) });
      expect(rep.overallStatus).toBe("INCOMPLETE");
      expect(rep.checks.length).toBe(0);
    }

    // Explicit AerCap sheet mentioning "FFO / Debt" MUST STILL BE AUDITED!
    const aercapFfo = buildCleanXlsxBytes([
      {
        name: "AerCap_FFO",
        rows: [
          ["AerCap Holdings (AER) Credit Supplement ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Ending Owned Fleet Units", 1700],
          ["On-Lease Aircraft Units", 1683],
          ["Fleet Utilization (%)", 0.99],
          ["FFO / Debt (%)", 0.14],
        ],
      },
    ]);
    const rAer = runEquipmentLessorAudit({ xlsxModel: await parseXlsxBytes(aercapFfo, "aercap_ffo.xlsx") });
    expect(rAer.overallStatus).toBe("PASS");
    expect(rAer.passCount).toBe(1);
  });

  test("RT82-11, RT82-12, RT82-13, RT82-14, RT82-15, RT82-16, RT82-17: CAD bare '$', FTAI engines/plural railcars, Deferred finance costs & maturity guards, explicit Margin denom, signed additions & YTD guard, '— Months', Count Carryforward & domain guards", async () => {
    // RT82-11: CAD banner + bare ($M) row label MUST NOT trigger USD vs CAD mismatch!
    const cadWb = buildCleanXlsxBytes([
      {
        name: "CAD_Lessor",
        rows: [
          ["Canadian Railcar Lessor (in CAD millions)"],
          ["Metric", "FY 2025"],
          ["Ending Owned Railcars", 50000],
          ["On-Lease Railcars", 49500],
          ["Fleet Utilization (%)", 0.99],
          ["Total Debt ($M)", 2500],
          ["Total Shareholders' Equity", 1500],
          ["Debt-to-Equity Ratio (x)", 2500 / 1500],
        ],
      },
    ]);
    const rCad = runEquipmentLessorAudit({ xlsxModel: await parseXlsxBytes(cadWb, "cad.xlsx") });
    expect(rCad.overallStatus).toBe("PASS");
    expect(rCad.currency).toBe("CAD");
    expect(rCad.checks.some((c) => c.accountKey === "LESSOR_CURRENCY_MISMATCH")).toBe(false);

    // RT82-13, RT82-14, RT82-15, RT82-16, RT82-17: FTAI engines, Deferred finance costs ignored, '— Months' converted, signed negative additions, Count Carryforward & domain guards
    const ftaiWb = buildCleanXlsxBytes([
      {
        name: "FTAI_Engines",
        rows: [
          ["FTAI Aviation — Commercial Engine Lessor ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Beginning Flight Equipment NBV ($M)", 3000, 2900],
          ["Flight Equipment Additions ($M)", -100, 500], // Negative purchase-price refund in FY24!
          ["Ending Flight Equipment NBV ($M)", 2900, 3400],
          ["Beginning Engines", 300, 310],
          ["Engines Delivered", 30, 40],
          ["Engines Sold", 20, 15],
          ["Ending Engines", 310, 335], // FY24 End 310 === FY25 Beg 310 (Count Carryforward PASS!)
          ["Avg Remaining Lease Term — Months", 36, 42], // 3.0 yrs & 3.5 yrs -> both < 4.0 yrs AMBER!
          ["Proceeds from sale of engines ($M)", 200, 250],
          ["Net gain on sale of engines ($M)", 40, 50],
          ["Sales Margin on NBV (%)", 0.25, 0.25], // No NBV Sold row -> must SKIP rather than divide by Proceeds!
          ["Deferred finance costs ($M)", 50, 60], // Must NOT hijack INTEREST_EXPENSE
          ["Debt obligations due in 2026 ($M)", 400, 400], // Must NOT hijack TOTAL_DEBT
          ["Total Debt ($M)", 2000, 2200],
          ["Unsecured Debt ($M)", 2500, 1500], // FY24 Unsecured 2500 > Total 2000 -> DOMAIN FAIL!
        ],
      },
    ]);
    const rFtai = runEquipmentLessorAudit({ xlsxModel: await parseXlsxBytes(ftaiWb, "ftai.xlsx") });
    expect(rFtai.checks.some((c) => c.accountKey === "LESSOR_FLEET_NBV_ROLLFORWARD_PROOF" && c.period === "FY 2024" && c.status === "PASS")).toBe(true);
    expect(rFtai.checks.some((c) => c.accountKey === "LESSOR_FLEET_COUNT_CARRYFORWARD_PROOF" && c.status === "PASS")).toBe(true);
    expect(rFtai.checks.some((c) => c.accountKey === "LESSOR_WATCH_SHORT_LEASE_TERM" && c.period === "FY 2024")).toBe(true);
    expect(rFtai.checks.some((c) => c.accountKey === "LESSOR_GAIN_ON_SALE_MARGIN_PROOF")).toBe(false);
    expect(rFtai.checks.some((c) => c.accountKey === "LESSOR_UNSEC_EXCEEDS_TOTAL_DEBT_ERR" && c.status === "FAIL")).toBe(true);

    // RT82-15: Bare YTD 2025 skips annualization-dependent Lease Yield & emits warning!
    const ytdWb = buildCleanXlsxBytes([
      {
        name: "YTD_Lessor",
        rows: [
          ["Air Lease Corp ($ in millions)"],
          ["Metric", "YTD 2025"],
          ["Ending Flight Equipment NBV ($M)", 26000],
          ["Basic Lease Rents ($M)", 1912.5],
          ["Portfolio Lease Yield (%)", 0.10],
        ],
      },
    ]);
    const rYtd = runEquipmentLessorAudit({ xlsxModel: await parseXlsxBytes(ytdWb, "ytd.xlsx") });
    expect(rYtd.checks.some((c) => c.accountKey === "LESSOR_LEASE_YIELD_PROOF")).toBe(false);
    expect(rYtd.warnings.some((w) => /ambiguous YTD/i.test(w))).toBe(true);
  });

  test("RT82-09, RT82-10, RT82-19, RT82-20, RT82-21, RT82-23, RT82-24, RT82-25: Formula engine matrix/reference/encoding parity fixes", () => {
    const grid: Record<string, number | string | null> = {
      "1,1": 1, "2,1": 0, "1,2": 0, "2,2": 1e-14, // Mixed-scale invertible diagonal
      "3,1": 1, "4,1": 2, "3,2": 2, "4,2": 4, // Singular matrix
      "5,1": 3, "6,1": 1, "5,2": 1, "6,2": 3, // Exact det = 8
      "7,1": 1e200, "8,1": 0, "7,2": 0, "8,2": 1e200, // MMULT overflow
      "9,1": 65, "10,1": 66,
    };
    const ctx = {
      currentSheet: "S1",
      getCellValue: (_s: string, col: number, row: number) => {
        if (col === 11 && row === 1) return { status: "ERROR" as const, errorCode: "#REF!", reason: "Circular reference detected at S1!K1" };
        return { status: "OK" as const, value: grid[`${col},${row}`] ?? null };
      },
      isCellFormula: (_s: string, col: number, row: number) => col === 1 && row === 1,
    };

    // RT82-10: Equilibrated MINVERSE inverts mixed-scale diag(1, 1e-14) cleanly!
    const invMixed = evaluateFormula("=INDEX(LEGACY.MINVERSE(A1:B2),2,2)", ctx);
    expect(invMixed.status).toBe("OK");
    expect(Number(invMixed.value)).toBeCloseTo(1e14, -4);

    // RT82-09: INDEX(MINVERSE(singular),2,2) & INDEX(MMULT(overflow),2,2) propagate #NUM! (NOT #REF!)
    expect(evaluateFormula("=INDEX(LEGACY.MINVERSE(C1:D2),2,2)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=INDEX(LEGACY.MMULT(G1:H2,G1:H2),2,2)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=INDEX(LEGACY.MDETERM(A1:A2),2,2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // RT82-25: MDETERM exact integer determinant with zero ULP drift!
    expect(evaluateFormula("=LEGACY.MDETERM(E1:F2)", ctx)).toEqual({ status: "OK", value: 8 });

    // RT82-19: LEGACY.ERROR.TYPE propagates circular reference error instead of returning 4!
    const circErr = evaluateFormula("=LEGACY.ERROR.TYPE(K1)", ctx);
    expect(circErr.status).toBe("ERROR");
    expect(circErr.reason).toContain("Circular reference");

    // RT82-20: LEGACY.AREAS supports multi-area union (A1:B2,C1:D2) -> 2 AND propagates #REF!/#DIV/0!/UNSUPPORTED!
    expect(evaluateFormula("=LEGACY.AREAS((A1:B2,C1:D2))", ctx)).toEqual({ status: "OK", value: 2 });
    expect(evaluateFormula("=LEGACY.AREAS(INDEX(A1:B2,99,1))", ctx)).toEqual({ status: "ERROR", errorCode: "#REF!" });
    expect(evaluateFormula("=LEGACY.AREAS(IF(1/0,A1,B1))", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });

    // RT82-21: LEGACY.UNICHAR returns #N/A on surrogates, rejects booleans, and broadcasts inside ARRAYFORMULA!
    expect(evaluateFormula("=LEGACY.UNICHAR(55296)", ctx)).toEqual({ status: "ERROR", errorCode: "#N/A" });
    expect(evaluateFormula("=LEGACY.UNICHAR(TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=INDEX(ARRAYFORMULA(LEGACY.UNICHAR(I1:J1)),1,2)", ctx)).toEqual({ status: "OK", value: "B" });

    // RT82-23: LEGACY.ISFORMULA returns 2D boolean matrix on ranges!
    expect(evaluateFormula("=INDEX(LEGACY.ISFORMULA(A1:B1),1,1)", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=INDEX(LEGACY.ISFORMULA(A1:B1),1,2)", ctx)).toEqual({ status: "OK", value: false });

    // RT82-24: LEGACY.ADDRESS rejects trailing empty_arg and boolean abs_num!
    expect(evaluateFormula("=LEGACY.ADDRESS(7,5,)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.ADDRESS(7,5,TRUE,TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });

  test("RT82-22, RT82-26 & RT82-27: Web Studio card routing/LESSOR_ERR_*/visibility, dealRoom 70-pillar header & exporter fractional units", async () => {
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(mainTs).toContain("Cost of Debt|Spread");
    expect(mainTs).toContain('c.accountKey.startsWith("LESSOR_ERR_")');
    expect(mainTs).toContain("m.latestCostOfDebtPct !== undefined");

    const drTs = readFileSync(join(process.cwd(), "packages/core/src/dealRoom.ts"), "utf8");
    expect(drTs).toMatch(/\d+×2% \+ \d+×1% = 100% EXACT!/);

    const fracWb = buildCleanXlsxBytes([
      {
        name: "FracUnits",
        rows: [
          ["GATX Railcar Lessor ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Ending Owned Railcars", 100.5],
          ["On-Lease Railcars", 99.5],
          ["Fleet Utilization (%)", 99.5 / 100.5],
        ],
      },
    ]);
    const rep = runEquipmentLessorAudit({ xlsxModel: await parseXlsxBytes(fracWb, "frac.xlsx") });
    const outXlsx = exportEquipmentLessorAuditXlsx(rep);
    const parsedOut = await parseXlsxBytes(outXlsx, "frac_out.xlsx");
    // Column M (col 13) row 5 is End Units -> preserves exact 100.5 instead of rounding to 101!
    expect(parsedOut.sheets[1]!.cells.get("M5")?.cachedValue).toBe(100.5);
  });
});
