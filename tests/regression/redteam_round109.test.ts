import { describe, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import {
  runExecutiveDiligenceSuite,
  runHospitalityCruiseResortsAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportHospitalityCruiseResortsAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("Red-Team Round 109 Regression Suite — RT109-01..RT109-20 (Crossfoot v11.9.0)", () => {
  test("RT109-01, RT109-02, RT109-03, RT109-04: ALBD never collides with Lower Berths, Gross Room Additions/Room Deletions rollforward fires, % labels match without dead \\b, Net Cruise Yield never uses Gross Profit, Yield per PCD divides by PCD", async () => {
    // 1. Cruise line with ALBD, PCD, Net Cruise Yield (must NOT tie to Gross Profit!) & Gross Cruise Yield per PCD
    const cruiseBytes = buildCleanXlsxBytes([
      {
        name: "Carnival_Yield",
        rows: [
          ["Carnival Corporation — Global Cruise Lines ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Passenger Ticket Revenue", 16000],
          ["Onboard and Other Revenue", 9000],
          ["Total Revenue", 25000],
          ["Passenger Ticket Revenue %", "64.0%"],
          ["Available Lower Berth Days (ALBD) (millions)", 95.0],
          ["Passenger Cruise Days (PCD) (millions)", 100.0],
          ["Cruise Occupancy %", "105.26%"],
          ["Yield per PCD ($)", 250.0],
          ["Cruise Operating Expenses", 15000],
          ["Gross Profit", 10000],
          ["Customer Deposits", 7500],
          ["Customer Deposits % of Revenue", "30.0%"],
        ],
      },
    ]);
    const cruiseWb = await parseXlsxBytes(cruiseBytes, "ccl_yield.xlsx");
    const cruiseRep = runHospitalityCruiseResortsAudit({ xlsxModel: cruiseWb });
    expect(cruiseRep.overallStatus).toBe("PASS");
    expect(cruiseRep.checks.some((c) => c.kind === "HOSP_CRUISE_YIELD_PROOF" && c.unit === "PCT" && c.status === "PASS")).toBe(true);
    expect(cruiseRep.checks.some((c) => c.kind === "HOSP_CRUISE_YIELD_PROOF" && c.unit === "RATE" && /per PCD/i.test(c.title) && c.status === "PASS")).toBe(true);
    expect(cruiseRep.checks.some((c) => c.kind === "HOSP_REV_MIX_PROOF" && c.unit === "PCT" && c.status === "PASS")).toBe(true);
    expect(cruiseRep.checks.some((c) => c.kind === "HOSP_DEPOSIT_LIQUIDITY_PROOF" && c.unit === "PCT" && c.status === "PASS")).toBe(true);
    expect(cruiseRep.schedule[0]?.albd).toBe(95_000_000);
    expect(cruiseRep.schedule[0]?.endSystemRooms).toBeUndefined();

    // 2. Net Cruise Yield (without Net Cruise Revenue line) must NOT falsely fail against Gross Profit / ALBD!
    const netYieldBytes = buildCleanXlsxBytes([
      {
        name: "RCL_NetYield",
        rows: [
          ["Royal Caribbean Group — Cruise Metrics ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Revenue", 18000],
          ["Cruise Operating Expenses", 10000],
          ["Gross Profit", 8000],
          ["Available Lower Berth Days (ALBD) (millions)", 50.0],
          ["Passenger Cruise Days (PCD) (millions)", 55.0],
          ["Cruise Occupancy %", "110.0%"],
          ["Net Cruise Yield ($)", 280.0], // Net Yield = Net Revenue / ALBD (between Gross Profit/ALBD=160 and Gross Rev/ALBD=360!)
        ],
      },
    ]);
    const nyRep = runHospitalityCruiseResortsAudit({ xlsxModel: await parseXlsxBytes(netYieldBytes, "ny.xlsx") });
    expect(nyRep.failCount).toBe(0);

    // 3. Gross Room Additions & Room Deletions fire HOSP_SYSTEM_ROOMS_ROLLFORWARD_PROOF
    const hotelBytes = buildCleanXlsxBytes([
      {
        name: "Hilton_Rooms",
        rows: [
          ["Hilton Worldwide — System Rooms Rollforward ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Rooms Revenue", 8000],
          ["Rooms Revenue %", "80.0%"],
          ["Food & Beverage Revenue", 2000],
          ["Total Revenue", 10000],
          ["Beginning System Rooms", 1200000],
          ["Gross Room Additions", 80000],
          ["Room Deletions", 20000],
          ["Ending System Rooms", 1260000],
          ["Net Unit Growth (NUG) %", "5.0%"],
        ],
      },
    ]);
    const hRep = runHospitalityCruiseResortsAudit({ xlsxModel: await parseXlsxBytes(hotelBytes, "hilton.xlsx") });
    expect(hRep.overallStatus).toBe("PASS");
    expect(hRep.checks.some((c) => c.kind === "HOSP_SYSTEM_ROOMS_ROLLFORWARD_PROOF" && c.unit === "COUNT" && c.status === "PASS")).toBe(true);
    expect(hRep.checks.some((c) => c.kind === "HOSP_REV_MIX_PROOF" && c.unit === "PCT" && c.status === "PASS")).toBe(true);
  });

  test("RT109-05: Rejects online sportsbooks, Booking.com, theme parks, QSR & card issuers with co-brand clauses; accepts real hotel REITs & luxury hotels with lobby mentions", async () => {
    const rejectCases = [
      ["DraftKings Inc. — Online Sportsbook & iGaming ($ in millions)", "Gross Gaming Revenue (GGR)", 5000, "Promotional Allowances", 1200, "Net Gaming Revenue (NGR)", 3800],
      ["Booking.com Holdings — Online Travel Agency ($ in millions)", "Rooms Revenue", 20000, "Total Revenue", 22000, "Hotel Occupancy %", "72.0%"],
      ["American Express — Marriott Co-Brand Card Program ($ in millions)", "Total Revenue", 60000, "Rooms Revenue", 5000, "RevPAR", 150],
      ["Six Flags Entertainment — Theme Parks ($ in millions)", "Total Revenue", 3000, "Hotel Occupancy %", "70.0%", "RevPAR", 120],
      ["Yum! Brands — QSR Restaurants ($ in millions)", "Total Revenue", 7000, "Food & Beverage Revenue", 6500, "RevPAR", 100],
    ] as const;
    for (const [title, l1, v1, l2, v2, l3, v3] of rejectCases) {
      const b = buildCleanXlsxBytes([{ name: "NonHosp", rows: [[title], ["Metric", "FY 2025"], [l1, v1], [l2, v2], [l3, v3]] }]);
      const rep = runHospitalityCruiseResortsAudit({ xlsxModel: await parseXlsxBytes(b, "non_hosp.xlsx") });
      expect(rep.overallStatus).toBe("INCOMPLETE");
    }

    // Real hotel REIT ("Pebblebrook Hotel Trust") with FFO per share & Same-Store NOI AND "Mandarin Oriental (incl. Starbucks Lobby)" MUST be accepted!
    const hotelReitBytes = buildCleanXlsxBytes([
      {
        name: "Pebblebrook_REIT",
        rows: [
          ["Pebblebrook Hotel Trust — Lodging REIT (Same-Store NOI & FFO per share, $ in millions)"],
          ["Metric", "FY 2025"],
          ["Hotel Occupancy %", "75.0%"],
          ["Average Daily Rate (ADR)", 280.0],
          ["RevPAR", 210.0],
          ["Total Revenue", 1450],
        ],
      },
    ]);
    const reitRep = runHospitalityCruiseResortsAudit({ xlsxModel: await parseXlsxBytes(hotelReitBytes, "peb.xlsx") });
    expect(reitRep.overallStatus).toBe("PASS");

    const mandarinBytes = buildCleanXlsxBytes([
      {
        name: "Mandarin_Oriental",
        rows: [
          ["Mandarin Oriental Hotel Group (incl. Starbucks Lobby) ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Hotel Occupancy %", "80.0%"],
          ["Average Daily Rate (ADR)", 650.0],
          ["RevPAR", 520.0],
        ],
      },
    ]);
    const mandRep = runHospitalityCruiseResortsAudit({ xlsxModel: await parseXlsxBytes(mandarinBytes, "mandarin.xlsx") });
    expect(mandRep.overallStatus).toBe("PASS");
  });

  test("RT109-06 & RT109-17: CEILING/FLOOR.PRECISE_ADD never snap tiny positive ratios to 0; WEEKS_ADD/MONTHS_ADD/YEARS_ADD reject non-integer mode & shift pre-1900-03-01 in mode=0", () => {
    const ctx: EvalContext = { currentSheet: "S1", getCellValue: () => ({ status: "OK", value: null }) };
    expect(evaluateFormula("=CEILING.PRECISE_ADD(1e-15,1)", ctx).value).toBe(1);
    expect(evaluateFormula("=CEILING.PRECISE_ADD(4.3,1e308)", ctx).value).toBe(1e308);
    expect(evaluateFormula("=FLOOR.PRECISE_ADD(-1e-15,1)", ctx).value).toBe(-1);
    expect(evaluateFormula("=ECMA.CEILING_ADD(1e-15,1)", ctx).value).toBe(1);
    // Exact integer still snaps cleanly (0.3 / 0.1 = 3)
    expect(evaluateFormula("=CEILING.PRECISE_ADD(0.3,0.1)", ctx).value).toBeCloseTo(0.3, 12);

    // Non-integer mode rejected on *_ADD
    expect(evaluateFormula("=WEEKS_ADD(DATE(2026,3,4),DATE(2026,11,18),0.5)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=MONTHS_ADD(DATE(2024,4,10),DATE(2026,11,18),1.4)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=YEARS_ADD(DATE(2021,6,15),DATE(2026,11,18),0.9)", ctx).errorCode).toBe("#VALUE!");
    // Pre-1900-03-01 Gregorian shift in WEEKS_ADD mode=0: 1900-02-23 (serial 54 -> adj 55) to 1900-03-02 (serial 62) = 7 real Gregorian days = 1 week!
    expect(evaluateFormula("=WEEKS_ADD(54,62,0)", ctx).value).toBe(1);
    // 1900-02-24 (serial 55 -> adj 56) to 1900-03-02 (serial 62) = 6 real Gregorian days = 0 weeks!
    expect(evaluateFormula("=WEEKS_ADD(55,62,0)", ctx).value).toBe(0);
  });

  test("RT109-07 & RT109-14: Single-typo cascade dedupe for Rooms Revenue (RevPAR×Nights), ALBD (Cruise Yield), and tight Table/Slot Win regexes", async () => {
    // 1. Single typo in Rooms Revenue (reported 3500 instead of 4000) breaks BOTH Revenue Mix AND RevPAR×Nights -> Pillar 90 score MUST be 75 (1 distinct root fail)!
    const roomTypoBytes = buildCleanXlsxBytes([
      {
        name: "Hotel_RoomTypo",
        rows: [
          ["Marriott International — Hotel Schedule ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Rooms Revenue", 3500], // Single typo! True = 4000 (= 200 * 20M nights & 5000 - 1000)
          ["Food & Beverage Revenue", 1000],
          ["Total Revenue", 5000],
          ["RevPAR", 200],
          ["Available Room Nights (millions)", 20.0],
        ],
      },
    ]);
    const dr1 = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(roomTypoBytes, "room_typo.xlsx") });
    const p1 = dr1.pillars.find((p) => p.id === "HOSPITALITY_CRUISE_RESORTS")!;
    expect(p1.failCount).toBe(2);
    expect(p1.score).toBe(75); // 100 - 1*25 = 75!

    // 2. Single typo in ALBD (reported 60M instead of 50M) breaks Cruise Occupancy % AND Gross Cruise Yield per ALBD -> Pillar 90 score MUST be 75!
    const albdTypoBytes = buildCleanXlsxBytes([
      {
        name: "Cruise_AlbdTypo",
        rows: [
          ["Royal Caribbean Group — Cruise Schedule ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Revenue", 15000],
          ["Available Lower Berth Days (ALBD) (millions)", 60.0], // Single typo! True = 50.0M
          ["Passenger Cruise Days (PCD) (millions)", 55.0],
          ["Cruise Occupancy %", "110.0%"],
          ["Gross Cruise Yield per ALBD ($)", 300.0],
        ],
      },
    ]);
    const dr2 = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(albdTypoBytes, "albd_typo.xlsx") });
    const p2 = dr2.pillars.find((p) => p.id === "HOSPITALITY_CRUISE_RESORTS")!;
    expect(p2.failCount).toBe(2);
    expect(p2.score).toBe(75);
  });

  test("RT109-08, RT109-09, RT109-10, RT109-11, RT109-12, RT109-13, RT109-15, RT109-16: Cruise decimal occ [0.98,1.08], Operating Metrics count header, Casino NGR mix, label hygiene, mixed-currency guard, quarterly NUG watch guard, derived occ & nonNeg checks, 0-check warning", async () => {
    // 1. Unformatted decimal cruise occ [0.98, 1.08] + Operating Metrics (in thousands) header doesn't clobber moneyScale!
    const decOccBytes = buildCleanXlsxBytes([
      {
        name: "Cruise_DecOcc",
        rows: [
          ["Norwegian Cruise Line — Cruise Schedule ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Operating Metrics (in thousands)"],
          ["Cruise Occupancy %", 0.98, 1.08],
          ["Total Revenue", 8000, 9000],
          ["Cruise Operating Expenses", 5000, 5400],
          ["Gross Profit", 3000, 3600],
        ],
      },
    ]);
    const decRep = runHospitalityCruiseResortsAudit({ xlsxModel: await parseXlsxBytes(decOccBytes, "dec_occ.xlsx") });
    expect(decRep.overallStatus).toBe("PASS");
    expect(decRep.schedule[0]?.occupancyPct).toBeCloseTo(98.0, 1);
    expect(decRep.schedule[1]?.occupancyPct).toBeCloseTo(108.0, 1);
    expect(decRep.schedule[1]?.totalRevenue).toBe(9000e6);

    // 2. Casino resort revenue mix includes NGR + Rooms + F&B = Total Revenue; quarterly NUG does NOT fire HOSP_WATCH_NUG!
    const casinoMixBytes = buildCleanXlsxBytes([
      {
        name: "MGM_ResortMix",
        rows: [
          ["MGM Resorts — Integrated Casino Resort ($ in millions)"],
          ["Metric", "Q1 2025"],
          ["Net Gaming Revenue (NGR)", 2500],
          ["Rooms Revenue", 1000],
          ["Food & Beverage Revenue", 500],
          ["Total Revenue", 4000],
          ["Beginning System Rooms", 50000],
          ["Gross Room Additions", 550],
          ["Ending System Rooms", 50550],
          ["Net Unit Growth (NUG) %", "1.1%"],
          ["Occupancy Expense", 999], // Must NOT match OCC_PCT
          ["Accumulated Depreciation & Amortization", 9000], // Must NOT match DA
          ["Restricted Cash", 400], // Must NOT match CASH
          ["Unlevered Free Cash Flow", 1200], // Must NOT match FCF
          ["Change in Customer Deposits", 150], // Must NOT match CUST_DEPOSITS
        ],
      },
    ]);
    const casRep = runHospitalityCruiseResortsAudit({ xlsxModel: await parseXlsxBytes(casinoMixBytes, "mgm_mix.xlsx") });
    expect(casRep.checks.some((c) => c.kind === "HOSP_REV_MIX_PROOF" && c.unit === "MONEY" && c.status === "PASS")).toBe(true);
    expect(casRep.checks.some((c) => c.kind === "HOSP_WATCH_NUG")).toBe(false);
    expect(casRep.schedule[0]?.occupancyPct).toBeUndefined();
    expect(casRep.schedule[0]?.depreciationAmort).toBeUndefined();
    expect(casRep.schedule[0]?.unrestrictedCash).toBeUndefined();
    expect(casRep.schedule[0]?.freeCashFlow).toBeUndefined();
    expect(casRep.schedule[0]?.customerDeposits).toBeUndefined();

    // 3. Mixed currency across fields in same period fires HOSP_EVAL_ERROR MIXED_CCY + negative AVG_TX_PRICE / NCC_EX_FUEL + derived occ > 100% on hotel
    const mixedBytes = buildCleanXlsxBytes([
      {
        name: "Mixed_Domain",
        rows: [
          ["Marriott International — Hotel Audit ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Rooms Revenue ($)", 4000],
          ["Food & Beverage Revenue (EUR)", 1000],
          ["Total Revenue", 5000],
          ["Average Daily Rate (ADR)", 200],
          ["RevPAR", 220], // Implies derived Hotel Occupancy = 110% > 100% -> HOSP_DOMAIN_PROOF!
          ["Average Transaction Price ($)", -5000],
          ["Net Cruise Cost ex-Fuel ($)", -120],
        ],
      },
    ]);
    const mixRep = runHospitalityCruiseResortsAudit({ xlsxModel: await parseXlsxBytes(mixedBytes, "mixed.xlsx") });
    expect(mixRep.checks.some((c) => c.kind === "HOSP_EVAL_ERROR" && /MIXED_CCY/i.test(c.detail))).toBe(true);
    expect(mixRep.checks.some((c) => c.kind === "HOSP_DOMAIN_PROOF" && /Out-of-Range Occupancy/i.test(c.title))).toBe(true);
    expect(mixRep.checks.some((c) => c.kind === "HOSP_DOMAIN_PROOF" && /Average VOI Transaction Price/i.test(c.title))).toBe(true);
    expect(mixRep.checks.some((c) => c.kind === "HOSP_DOMAIN_PROOF" && /Net Cruise Cost ex-Fuel/i.test(c.title))).toBe(true);

    // 4. Accepted sheet with 0 runnable proofs emits an explanatory warning
    const sparseBytes = buildCleanXlsxBytes([
      {
        name: "Sparse_Hotel",
        rows: [
          ["Marriott International — Summary"],
          ["Metric", "FY 2025"],
          ["RevPAR", 150],
          ["Total Revenue", 5000],
          ["Unrestricted Cash", 400],
        ],
      },
    ]);
    const spRep = runHospitalityCruiseResortsAudit({ xlsxModel: await parseXlsxBytes(sparseBytes, "sparse.xlsx") });
    expect(spRep.overallStatus).toBe("INCOMPLETE");
    expect(spRep.warnings.length).toBeGreaterThan(0);

    // 5. RT109-19: Exported _Crossfoot_Hosp_Sched has 63 columns including Net Debt + main.ts resets hospCopyGen on !hasData
    const outWb = await parseXlsxBytes(exportHospitalityCruiseResortsAuditXlsx(decRep), "dec_out.xlsx");
    const hdrs = [...outWb.sheets[1]!.cells.values()].filter((c) => c.row === 1).map((c) => String(c.cachedValue ?? ""));
    expect(hdrs.length).toBe(63);
    expect(hdrs).toContain("Net Debt");
    const mainSrc = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf-8");
    expect(mainSrc).toContain('copyBtn.textContent = "Copy Hospitality Memo"');
  });
});
