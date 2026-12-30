import { describe, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import {
  buildAirlineFleetAuditMemoMarkdown,
  runAirlineFleetAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportAirlineFleetAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot Round 55 Red-Team Regression Suite (RT55-01 .. RT55-19)", () => {
  test("RT55-01 & RT55-02: No 'c' collision in CASM/CASK/Cost/CAD/CHF, unit string parsing ('$0.185/ASM', '18.50 cents', '$2.85/gal'), unlabeled UNIT_SPREAD inheritance & zero-decimal JPY (JAL/ANA) support", async () => {
    // RT55-01: $/ASM numeric & string values on CASM / RASM / Unit Spread
    const dollarBytes = buildCleanXlsxBytes([
      {
        name: "DollarUnits",
        rows: [
          ["DOT Form 41 Airline ($M, ASM in millions)", "FY 2025"],
          ["Available Seat Miles (ASM)", 100000],
          ["Total Operating Revenue", 18500],
          ["RASM", "$0.185/ASM"],
          ["Total Operating Expenses", 16500],
          ["CASM", 0.165], // MUST scale to 16.50c, NOT stay 0.165c because of 'C' in CASM!
          ["Unit Operating Spread (RASM - CASM)", 0.02], // inherits dollar-to-cents -> 2.00c!
          ["Fuel Gallons Consumed", 1000],
          ["Average Fuel Price per Gallon", "$2.85/gal"],
          ["Aircraft Fuel Expense", 2850],
        ],
      },
    ]);
    const dRep = runAirlineFleetAudit({ xlsxModel: await parseXlsxBytes(dollarBytes, "dol.xlsx") });
    expect(dRep.overallStatus).toBe("PASS");
    expect(dRep.failCount).toBe(0);
    expect(dRep.checks.some((c) => c.accountKey === "AIR_RASM_PROOF" && c.status === "PASS")).toBe(true);
    expect(dRep.checks.some((c) => c.accountKey === "AIR_CASM_PROOF" && c.status === "PASS")).toBe(true);
    expect(dRep.checks.some((c) => c.accountKey === "AIR_UNIT_SPREAD_PROOF" && c.status === "PASS")).toBe(true);
    expect(dRep.checks.some((c) => c.accountKey === "AIR_FUEL_COST_PROOF" && c.status === "PASS")).toBe(true);

    // RT55-02: Zero-decimal JPY (JAL/ANA) keeps ¥18.50/ASK without 100x multiplication & formats with ¥!
    const jpyBytes = buildCleanXlsxBytes([
      {
        name: "JAL_IFRS16",
        rows: [
          ["IATA / IFRS 16 Airline Metrics (JPY in millions, ASK in millions)", "FY 2025"],
          ["Available Seat Kilometers (ASK)", 1000],
          ["Total Operating Revenue", 18500],
          ["RASK", 18.5],
          ["Total Operating Expenses", 16000],
          ["CASK", 16.0],
        ],
      },
    ]);
    const jRep = runAirlineFleetAudit({ xlsxModel: await parseXlsxBytes(jpyBytes, "jal.xlsx") });
    expect(jRep.overallStatus).toBe("PASS");
    expect(jRep.failCount).toBe(0);
    const jMemo = buildAirlineFleetAuditMemoMarkdown(jRep);
    expect(jMemo).toContain("RASK ¥18.50");
    expect(jMemo).toContain("CASK ¥16.00");
    const jExp = await parseXlsxBytes(exportAirlineFleetAuditXlsx(jRep), "jal_exp.xlsx");
    const sched = jExp.sheets.find((s) => s.name === "_Crossfoot_Air_Sched")!;
    expect(sched.cells.get("O3")?.cachedValue).toBe("RASM / RASK (¥)");
  });

  test("RT55-03 & RT55-04: Interim Q1/H1/9M/month Adjusted Debt / Annualized EBITDAR + Exact Calendar Days (leap 2024=366, Q1 2025=90, Q3 2025=92, Feb 2024=29, Jan 2025=31)", async () => {
    const qBytes = buildCleanXlsxBytes([
      {
        name: "CalendarPeriods",
        rows: [
          ["DOT Form 41 Quarterly & Monthly Fleet ($M)", "Q1 2025", "Q3 2025", "Feb 2024", "Jan 2025"],
          ["Available Seat Miles (ASM)", 50000, 55000, 15000, 16000],
          ["EBITDAR", 1500, 2000, 500, 600], // Q1 ann=6000, Q3 ann=8000, Feb ann=6000, Jan ann=7200
          ["Adjusted Total Debt", 24000, 24000, 24000, 24000],
          ["Adjusted Debt / EBITDAR", "4.00x", "3.00x", "4.00x", "3.33x"],
          ["Average Operating Aircraft", 100, 100, 100, 100],
          ["Block Hours", 90000, 92000, 29000, 31000], // exact 10.00 hrs/day for 90, 92, 29, 31 days!
          ["Daily Aircraft Utilization", 10.0, 10.0, 10.0, 10.0],
        ],
      },
    ]);
    const rep = runAirlineFleetAudit({ xlsxModel: await parseXlsxBytes(qBytes, "cal.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBe(8);
    expect(rep.schedule.map((s) => s.daysInPeriod)).toEqual([90, 92, 29, 31]);
  });

  test("RT55-07, RT55-08, RT55-09, RT55-10: Plural/paren volume scales, separate section money vs volume scale, 10-K collisions (CASM-ex special, Fuel Hedge/Burn, Ending Fleet, Mainline, Other OpEx, 7x Rent), complete domain guards & non-airline rejection", async () => {
    // RT55-07 + RT55-08: Realistic 10-K with ASMs (in billions), Fuel Hedge/Burn, Ending Fleet, Mainline vs Consolidated, 7x Rent
    const tenK = buildCleanXlsxBytes([
      {
        name: "Delta_10K",
        rows: [
          ["Airline Operating Summary — ASMs (in billions), ($M)", "FY 2025"],
          ["Mainline ASM", 200],
          ["Consolidated Available Seat Miles (ASM)", 250],
          ["Revenue Passenger Miles (RPM)", 215],
          ["Passenger Load Factor", "86.00%"],
          ["Other Passenger Revenue", 5000],
          ["Total Passenger Revenue", 50000],
          ["Total Operating Revenue", 55000],
          ["Aircraft Fuel Hedge Gain", 200],
          ["Aircraft Fuel Burn (M gal)", 4000],
          ["Average Fuel Price per Gallon", 2.75],
          ["Aircraft Fuel and Related Taxes", 11000],
          ["Other Operating Expenses", 4000],
          ["Total Operating Expenses", 48000],
          ["CASM-ex Fuel, Profit Sharing and Special Items", 13.5], // MUST be excluded (non-GAAP!)
          ["CASM-ex Fuel (cents)", 14.8], // (48000 - 11000) / 250000 * 100 = 14.80c!
          ["Operating Income", 7000],
          ["Depreciation, Amortization and Impairment", 2500],
          ["Adjusted EBITDA", 10200],
          ["EBITDA", 9500],
          ["Aircraft Rent", 500],
          ["EBITDAR", 10000],
          ["Total Debt", 20000],
          ["Adjusted Total Debt (7x Rent)", 23500], // 20000 + 7*500 = 23500!
          ["Adjusted Net Debt / EBITDAR", "1.80x"], // MUST NOT false-fail against gross Adjusted Debt!
          ["Ending Fleet Count", 1010],
          ["Average Operating Aircraft", 950],
          ["Fleet Operations (in thousands)", ""],
          ["Block Hours", 3467.5], // 3,467,500 hrs / (950 * 365) = 10.00 hrs/day!
          ["Daily Aircraft Utilization", 10.0],
        ],
      },
    ]);
    const kRep = runAirlineFleetAudit({ xlsxModel: await parseXlsxBytes(tenK, "dal10k.xlsx") });
    expect(kRep.overallStatus).toBe("PASS");
    expect(kRep.failCount).toBe(0);
    expect(kRep.checks.some((c) => c.accountKey === "AIR_CASM_EX_FUEL_PROOF" && c.status === "PASS")).toBe(true);
    expect(kRep.checks.some((c) => c.accountKey === "AIR_FUEL_COST_PROOF" && c.status === "PASS")).toBe(true);
    expect(kRep.checks.some((c) => c.accountKey === "AIR_ADJ_DEBT_PROOF" && c.status === "PASS")).toBe(true);
    expect(kRep.checks.some((c) => c.accountKey === "AIR_UTILIZATION_PROOF" && c.status === "PASS")).toBe(true);

    // RT55-09: Complete domain guards (RPM>ASM, Fuel>OpEx, TotalRev<=0, TotalDebt<0, LeaseLiab<0, Util>24, LoadFactor=1.05)
    const badDom = buildCleanXlsxBytes([
      {
        name: "BadAir",
        rows: [
          ["DOT Form 41 Airline ($M, ASM in millions)", "FY 2025"],
          ["Available Seat Miles (ASM)", 100],
          ["Revenue Passenger Miles (RPM)", 110], // RPM > ASM -> FAIL
          ["Load Factor", 1.05], // unformatted 1.05 -> 105% -> FAIL (NOT 1.05%!)
          ["Total Operating Revenue", 0], // <= 0 -> FAIL
          ["Total Operating Expenses", 100],
          ["Aircraft Fuel Expense", 120], // Fuel > OpEx -> FAIL
          ["Total Debt", -500], // < 0 -> FAIL
          ["Aircraft Lease Liabilities", -200], // < 0 -> FAIL
          ["Daily Aircraft Utilization", 28.5], // > 24 -> FAIL
        ],
      },
    ]);
    const domRep = runAirlineFleetAudit({ xlsxModel: await parseXlsxBytes(badDom, "bad_air.xlsx") });
    expect(domRep.overallStatus).toBe("FAIL");
    expect(domRep.checks.some((c) => c.accountKey === "RPM_EXCEEDS_ASM_DOMAIN")).toBe(true);
    expect(domRep.checks.some((c) => c.accountKey === "FUEL_EXCEEDS_OPEX_DOMAIN")).toBe(true);
    expect(domRep.checks.some((c) => c.accountKey === "LOAD_FACTOR_DOMAIN")).toBe(true);
    expect(domRep.checks.some((c) => c.accountKey === "TOTAL_REV_DOMAIN")).toBe(true);
    expect(domRep.checks.some((c) => c.accountKey === "TOTAL_DEBT_DOMAIN")).toBe(true);
    expect(domRep.checks.some((c) => c.accountKey === "AIRCRAFT_LEASE_LIAB_DOMAIN")).toBe(true);
    expect(domRep.checks.some((c) => c.accountKey === "DAILY_UTILIZATION_DOMAIN")).toBe(true);

    // RT55-10: Restaurant/Casino EBITDAR & Power Plant Load Factor do NOT false-positive into Aviation Engine!
    const casinoBytes = buildCleanXlsxBytes([
      {
        name: "Casino_EBITDAR",
        rows: [
          ["Regional Casino Group ($M)", "FY 2025"],
          ["Total Revenue", 1200],
          ["EBITDA", 300],
          ["EBITDAR", 400],
          ["EBITDAR Margin", "33.33%"],
          ["Adjusted Total Debt", 2000],
          ["Adjusted Debt / EBITDAR", "5.00x"],
        ],
      },
    ]);
    expect(runAirlineFleetAudit({ xlsxModel: await parseXlsxBytes(casinoBytes, "casino.xlsx") }).overallStatus).toBe("INCOMPLETE");
  });

  test("RT55-11, RT55-13, RT55-14, RT55-17, RT55-18, RT55-19: Deal-Room AIR_UNIT_SPREAD_PROOF cascade fix, source refs on spread, targeted Watch 4A/4C refs, CLI usage & 43-pillar comments", async () => {
    // RT55-11: RASM typo -> Unit Spread propagates (rasmActual - casmActual) => 1 CRITICAL + 1 HIGH (score 76!)
    const spreadCasc = buildCleanXlsxBytes([
      {
        name: "SpreadCasc",
        rows: [
          ["DOT Form 41 Airline ($M, ASM in millions)", "FY 2025"],
          ["Available Seat Miles (ASM)", 1000],
          ["Total Operating Revenue", 200], // true RASM = 20.00c
          ["RASM (cents)", 22.0], // +2c typo!
          ["Total Operating Expenses", 180], // true CASM = 18.00c
          ["CASM (cents)", 18.0],
          ["Unit Operating Spread (cents)", 4.0], // = 22 - 18 = 4.0c (propagated from RASM cell!)
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(spreadCasc, "sc.xlsx") });
    const airPillar = dr.pillars.find((p) => p.id === "AIRLINE_FLEET_ECONOMICS")!;
    expect(airPillar.score).toBe(76);
    const airFlags = dr.redFlags.filter((f) => f.pillar === "AIRLINE_FLEET_ECONOMICS");
    expect(airFlags.filter((f) => f.priority === "CRITICAL").length).toBe(1);
    expect(airFlags.filter((f) => f.priority === "HIGH").length).toBe(1);

    // RT55-13 + RT55-18: Unit spread without RASM/CASM rows attaches totRev/totOpEx/asm refs; LF-only Watch 4A excludes totRev/totOpEx
    const refCheck = buildCleanXlsxBytes([
      {
        name: "Refs",
        rows: [
          ["DOT Form 41 Airline ($M, ASM in millions)", "FY 2025"],
          ["Available Seat Miles (ASM)", 1000],
          ["Revenue Passenger Miles (RPM)", 700], // LF 70% < 75% AMBER (RASM 20 > CASM 18 so margin OK!)
          ["Load Factor", "70.00%"],
          ["Total Operating Revenue", 200],
          ["Total Operating Expenses", 180],
          ["Unit Operating Spread (cents)", 2.0],
        ],
      },
    ]);
    const rRep = runAirlineFleetAudit({ xlsxModel: await parseXlsxBytes(refCheck, "refs.xlsx") });
    const spChk = rRep.checks.find((c) => c.accountKey === "AIR_UNIT_SPREAD_PROOF")!;
    expect(spChk.refs.some((r) => r.address === "B5")).toBe(true); // Total Operating Revenue
    expect(spChk.refs.some((r) => r.address === "B6")).toBe(true); // Total Operating Expenses
    const w4a = rRep.checks.find((c) => c.accountKey === "AIR_UNIT_MARGIN_WATCH")!;
    expect(w4a.refs.some((r) => r.address === "B5")).toBe(false); // Unrelated revenue excluded!
    expect(w4a.refs.some((r) => r.address === "B4")).toBe(true); // Load Factor included!

    // RT55-17 & RT55-19: CLI help includes `crossfoot airline` & dealRoom header lists 43 pillars cleanly
    const cliSrc = readFileSync(join(process.cwd(), "packages/cli/src/index.ts"), "utf8");
    expect(cliSrc).toContain("crossfoot airline <model.xlsx|csv|tsv>");
    const drSrc = readFileSync(join(process.cwd(), "packages/core/src/dealRoom.ts"), "utf8");
    expect(drSrc).toContain("36. DOT Form 41 / IATA Aviation");
    expect(drSrc).toMatch(/\/\/ ── Pillar (?:3[7-9]|[4-9]\d): Multi-Currency ASC 830 FX/);
  });

  test("RT55-05, RT55-06, RT55-12, RT55-15: ARRAYFORMULA(LEGACY.LOG(1-arg)), POWER/LEGACY.POWER(0,-1) -> #DIV/0!, Excel SUMPRODUCT range booleans=0, exact MOD(1.2,0.2)=0 & LOG(1000,10)=3", () => {
    const ctx = { currentSheet: "S1", getCellValue: () => ({ status: "OK" as const, value: null }) };
    // RT55-05: 1-arg LEGACY.LOG inside ARRAYFORMULA
    expect(evaluateFormula("=ARRAYFORMULA(LEGACY.LOG(VSTACK(10,100)))", ctx).matrix).toEqual([[1], [2]]);
    // RT55-06: POWER(0, -1) and LEGACY.POWER(0, -1) -> #DIV/0!
    expect(evaluateFormula("=POWER(0,-1)", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula("=LEGACY.POWER(0,-1)", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    // RT55-12: SUMPRODUCT / LEGACY.SUMPRODUCT ignore booleans inside array/range args (0, not 1)
    expect(evaluateFormula("=SUMPRODUCT(VSTACK(TRUE,2),VSTACK(10,5))", ctx).value).toBe(10);
    expect(evaluateFormula("=LEGACY.SUMPRODUCT(VSTACK(TRUE,2),VSTACK(10,5))", ctx).value).toBe(10);
    // RT55-15: MOD floating-point snap & LOG(1000,10) exact 3
    expect(evaluateFormula("=LEGACY.MOD(1.2,0.2)", ctx).value).toBe(0);
    expect(evaluateFormula("=MOD(0.6,0.2)", ctx).value).toBe(0);
    expect(evaluateFormula("=LEGACY.LOG(1000,10)", ctx).value).toBe(3);
  });
});
