import { describe, expect, test } from "bun:test";
import {
  parseFinancialNumber,
  runAirportInfraConcessionAuditFromPdf,
  runAirportInfraConcessionAuditFromXlsx,
  type PdfExtractionResult,
  type PdfNumericCell,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("Red-Team Round 204 — Crossfoot v21.7.0 Airport-Hub PPP (#92) & 2,270-Fn COM.MICROSOFT.* Parity Regression Lock", () => {
  test("RT204-02, RT204-11 & RT204-12: Exact binary fractional CEILING/FLOOR.XCL bounds + 1e308/0.5, single-pass multi-cell #VALUE! before matrixErrors, and IMTANH..IMATANH elementwise array spill", () => {
    const vals: Record<string, number | string | boolean | null> = {
      "Sheet1!A1": "1+0i",
      "Sheet1!A2": "#DIV/0!",
      "Sheet1!B1": "0.5+0i",
      "Sheet1!B2": "0.25+0i",
    };
    const ctx: EvalContext = {
      currentSheet: "Sheet1",
      getSheetIndex: (sh) => (sh === "Sheet1" ? 1 : undefined),
      getCellValue: (sh, col, row) => {
        const key = `${sh}!${String.fromCharCode(64 + col)}${row}`;
        const v = vals[key] ?? null;
        if (typeof v === "string" && v.startsWith("#")) return { status: "ERROR", errorCode: v };
        return { status: "OK", value: v };
      },
    };

    // RT204-02: Both COM.MICROSOFT.* and non-COM CEILING.XCL/FLOOR.XCL preserve CEILING >= num and FLOOR <= num
    expect(evaluateFormula("=COM.MICROSOFT.CEILING.XCL(6e14, 0.5)", ctx)).toEqual({ status: "OK", value: 6e14 });
    expect(evaluateFormula("=COM.MICROSOFT.FLOOR.XCL(6e14, 0.5)", ctx)).toEqual({ status: "OK", value: 6e14 });
    expect(evaluateFormula("=COM.MICROSOFT.CEILING.XCL(1e16, 0.5)", ctx)).toEqual({ status: "OK", value: 1e16 });
    expect(evaluateFormula("=COM.MICROSOFT.FLOOR.XCL(1e16, 0.5)", ctx)).toEqual({ status: "OK", value: 1e16 });
    expect(evaluateFormula("=COM.MICROSOFT.CEILING.XCL(-6e14, 0.5)", ctx)).toEqual({ status: "OK", value: -6e14 });
    expect(evaluateFormula("=COM.MICROSOFT.FLOOR.XCL(-6e14, 0.5)", ctx)).toEqual({ status: "OK", value: -6e14 });
    expect(evaluateFormula("=COM.MICROSOFT.CEILING.XCL(1e308, 0.5)", ctx)).toEqual({ status: "OK", value: 1e308 });
    expect(evaluateFormula("=COM.MICROSOFT.FLOOR.XCL(1e308, 0.5)", ctx)).toEqual({ status: "OK", value: 1e308 });
    expect(evaluateFormula("=CEILING.XCL(6e14, 0.5)", ctx)).toEqual({ status: "OK", value: 6e14 });
    expect(evaluateFormula("=FLOOR.XCL(6e14, 0.5)", ctx)).toEqual({ status: "OK", value: 6e14 });
    expect(evaluateFormula("=CEILING.XCL(1e308, 0.5)", ctx)).toEqual({ status: "OK", value: 1e308 });
    expect(evaluateFormula("=FLOOR.XCL(1e308, 0.5)", ctx)).toEqual({ status: "OK", value: 1e308 });

    // RT204-11: evalComScalarSinglePass checks multi-cell r.matrix (#VALUE!) BEFORE r.matrixErrors
    expect(evaluateFormula("=COM.MICROSOFT.IMTANH(OFFSET(Sheet1!A1,0,0,2,1))", ctx)).toEqual({
      status: "ERROR",
      errorCode: "#VALUE!",
    });
    expect(evaluateFormula("=COM.MICROSOFT.CEILING.XCL(OFFSET(Sheet1!A1,0,0,2,1), 1)", ctx)).toEqual({
      status: "ERROR",
      errorCode: "#VALUE!",
    });

    // RT204-12: COM.MICROSOFT.IMTANH..IMATANH registered in ELEMENTWISE_UNARY_FNS (array context spills cleanly)
    const arrCtx: EvalContext = { ...ctx, _arrayContext: true };
    for (const fn of [
      "COM.MICROSOFT.IMTANH",
      "COM.MICROSOFT.IMCOTH",
      "COM.MICROSOFT.IMASIN",
      "COM.MICROSOFT.IMACOS",
      "COM.MICROSOFT.IMATAN",
      "COM.MICROSOFT.IMASINH",
      "COM.MICROSOFT.IMACOSH",
      "COM.MICROSOFT.IMATANH",
    ]) {
      const res = evaluateFormula(`=${fn}(Sheet1!B1:B2)`, arrCtx);
      expect(res.status).toBe("OK");
      expect(Array.isArray(res.matrix)).toBe(true);
      expect(res.matrix?.length).toBe(2);
    }
  });

  test("RT204-01, RT204-04, RT204-05, RT204-06 & RT204-10: '(in M PAX)' banner non-corruption, Non-Aero Rev/PAX scoping, Terminal CapEx, partial non-aero APT-02B & k ATMs / kr currency / negated-banner metadata", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Airport_Summary",
          rows: [
            ["Nordic Gateway Airport Concession (in M PAX) — Not In Millions", "FY 2026"],
            ["Terminal Design Capacity (M PAX)", 40],
            ["Annual Passengers (M PAX)", 32],
            ["Contact Gates", 58],
            ["Air Transport Movements (k ATMs)", 260],
            ["O&D Traffic Share (%)", 68],
            ["Aeronautical Revenue/PAX", 18.75],
            ["Non-Aeronautical Revenue/PAX", 12.50],
            ["Aeronautical Revenue", "kr 600,000,000"],
            ["Non-Aeronautical Revenue", "kr 400,000,000"],
            ["Total Airport Revenue", "kr 1,000,000,000"],
            ["Total OpEx", "kr 420,000,000"],
            ["Project EBITDA", "kr 580,000,000"],
            ["Terminal CapEx", "kr 1,800,000,000"],
            ["Runway & Airside CapEx", "kr 700,000,000"],
            ["Total Project CapEx", "kr 2,500,000,000"],
            ["Senior Debt", "kr 1,500,000,000"],
            ["Annual Debt Service", "kr 260,000,000"],
            ["CFADS", "kr 480,000,000"],
            ["Concession Remaining Life (Years)", 35],
            ["Senior Debt Tenor (Years)", 22],
          ],
        },
      ]),
      "nordic_airport_rt204.xlsx",
    );

    const rep = runAirportInfraConcessionAuditFromXlsx(wb);
    // RT204-01 & RT204-10: (in M PAX) does NOT scale monetary rows by 1e6; k ATMs scales 260 -> 260,000; kr parses cleanly
    expect(rep.metrics.designCapacityPax).toBeCloseTo(40_000_000, 0);
    expect(rep.metrics.annualPassengers).toBeCloseTo(32_000_000, 0);
    expect(rep.metrics.airTransportMovements).toBeCloseTo(260_000, 0);
    expect(rep.metrics.aeronauticalRevenue).toBeCloseTo(600_000_000, 0);
    expect(rep.metrics.totalRevenue).toBeCloseTo(1_000_000_000, 0);
    // RT204-04: Non-Aero Rev/PAX never overwrites total or aero rev/pax; scoped math passes cleanly
    const apt02 = rep.checks.find((c) => c.id === "APT-02");
    expect(apt02?.status).toBe("PASS");
    // RT204-05: Terminal CapEx captured into terminalBuildingCapex & ties with Total Project CapEx
    expect(rep.metrics.terminalBuildingCapex).toBeCloseTo(1_800_000_000, 0);
    expect(rep.checks.find((c) => c.id === "APT-04")?.status).toBe("PASS");
    // RT204-06: Partial/aggregated Non-Aeronautical Revenue drives APT-02B share = 40% PASS
    expect(rep.metrics.nonAeroSharePct).toBeCloseTo(40, 1);
    const apt02b = rep.checks.find((c) => c.id === "APT-02B");
    if (apt02b) expect(apt02b.status).toBe("PASS");
  });

  test("RT204-03: Non-airport workbooks (Bank ATMs, Hotel, Cruise, Rail, Airline, SaaS) return INCOMPLETE", async () => {
    const cases: Array<{ name: string; rows: Array<Array<string | number>> }> = [
      {
        name: "Retail_Bank_ATMs",
        rows: [
          ["Regional Retail Bank — ATM Fleet & Branch Network (USD Millions)", "FY 2026"],
          ["Active ATMs", 1450],
          ["Total Revenue", 820],
          ["Total OpEx", 410],
          ["EBITDA", 410],
          ["Senior Debt", 900],
        ],
      },
      {
        name: "Airline_Fleet_Ops",
        rows: [
          ["SkyBlue Airlines — Passenger Carrier Operating Model (USD Millions)", "FY 2026"],
          ["Annual Passengers (M PAX)", 42],
          ["Available Seat Miles (ASM)", 65000],
          ["Fuel Expense", 1800],
          ["Aircraft Lease Expense", 620],
          ["Total Revenue", 5400],
          ["EBITDA", 950],
          ["Senior Debt", 3200],
        ],
      },
      {
        name: "Luxury_Hotel_REIT",
        rows: [
          ["Grand Resort Hotel Portfolio (USD Millions)", "FY 2026"],
          ["Total Revenue", 310],
          ["Total OpEx", 160],
          ["EBITDA", 150],
          ["Senior Debt", 750],
        ],
      },
      {
        name: "Cruise_Line_Ops",
        rows: [
          ["Oceanic Cruise Lines — Berth & Passenger Revenue (USD Millions)", "FY 2026"],
          ["Annual Passengers", 2400000],
          ["Total Revenue", 2900],
          ["Total OpEx", 1900],
          ["EBITDA", 1000],
        ],
      },
      {
        name: "B2B_SaaS_Model",
        rows: [
          ["CloudOps SaaS ARR Model (USD Millions)", "FY 2026"],
          ["ARR", 120],
          ["Total Revenue", 115],
          ["Total OpEx", 95],
          ["EBITDA", 20],
        ],
      },
    ];

    for (const c of cases) {
      const wb = await parseXlsxBytes(buildCleanXlsxBytes([{ name: c.name, rows: c.rows }]), `${c.name}.xlsx`);
      const rep = runAirportInfraConcessionAuditFromXlsx(wb);
      expect(rep.overallStatus).toBe("INCOMPLETE");
    }
  });

  test("RT204-07: PDF per-table % scaling, PAX (M) scaling, and latest-period column selection on multi-period KPI tables", () => {
    const mk = (page: number, rowIndex: number, colIndex: number, rowLabel: string, colHeader: string, rawText: string): PdfNumericCell => ({
      id: `p${page}-${rowIndex}-${colIndex}`,
      page,
      rowIndex,
      colIndex,
      rowLabel,
      colHeader,
      rawText,
      parsed: parseFinancialNumber(rawText)!,
      bbox: { page, x: colIndex * 80, y: rowIndex * 14, w: 60, h: 12, pageWidth: 612, pageHeight: 792 },
      appliedScale: 1n,
      scaleSource: "none",
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none",
      extractionConfidence: "EXACT",
    });

    const kpiRows: Array<[string, string, string]> = [
      ["Terminal Design Capacity (M PAX)", "30", "35"],
      ["Annual Passengers (M PAX)", "22", "28"],
      ["Contact Gates", "40", "48"],
      ["Air Transport Movements", "190,000", "230,000"],
      ["Aeronautical Revenue", "360", "480"],
      ["Retail & Duty-Free Revenue", "200", "270"],
      ["Parking & Ground Access Revenue", "80", "110"],
      ["Cargo & Real Estate Revenue", "30", "40"],
      ["Total Airport Revenue", "670", "900"],
      ["Total OpEx", "310", "390"],
      ["Project EBITDA", "360", "510"],
      ["CFADS", "300", "430"],
      ["Total Project CapEx", "2,000", "2,100"],
      ["Senior Debt", "1,300", "1,250"],
      ["Annual Debt Service", "220", "220"],
      ["Concession Remaining Life (Years)", "34", "32"],
      ["Senior Debt Tenor (Years)", "20", "18"],
    ];

    const pdf: PdfExtractionResult = {
      fileName: "airport_multi_period.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 2,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      narrativeClaims: [],
      allNumericCells: [],
      warnings: [],
      tables: [
        {
          id: "t1",
          page: 1,
          title: "Metro International Airport Concession — Financial Summary (USD Millions)",
          bannerScale: 1n,
          headers: ["Metric", "FY2024", "FY2026"],
          rows: kpiRows.map(([label, v24, v26], idx) => ({
            rowIndex: idx,
            label,
            isSubtotal: false,
            isTotal: false,
            underlineKind: "none" as const,
            cells: [
              mk(1, idx, 1, label, "FY2024", v24),
              mk(1, idx, 2, label, "FY2026", v26),
            ],
          })),
        },
        {
          id: "t2",
          page: 2,
          title: "Anchor Airline Schedule — Decimal Shares",
          bannerScale: 1n,
          headers: ["Airline", "Share"],
          rows: [
            {
              rowIndex: 0,
              label: "Lufthansa (BBB-)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [mk(2, 0, 1, "Lufthansa (BBB-)", "Share", "0.35")],
            },
            {
              rowIndex: 1,
              label: "SWISS (BBB-)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [mk(2, 1, 1, "SWISS (BBB-)", "Share", "0.25")],
            },
            {
              rowIndex: 2,
              label: "Delta Air Lines (BBB-)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [mk(2, 2, 1, "Delta Air Lines (BBB-)", "Share", "0.40")],
            },
          ],
        },
      ],
    };

    const rep = runAirportInfraConcessionAuditFromPdf(pdf);
    expect(rep.overallStatus).not.toBe("INCOMPLETE");
    // Latest period column (FY2026) selected, PAX (M) scaled to 35M / 28M, and decimal carrier shares scaled to 35% / 25% / 40%
    expect(rep.metrics.designCapacityPax).toBeCloseTo(35_000_000, 0);
    expect(rep.metrics.annualPassengers).toBeCloseTo(28_000_000, 0);
    expect(rep.metrics.totalRevenue).toBeCloseTo(900_000_000, 0);
    // SWISS + Lufthansa canonicalized into "lufthansa" = 60% concentration
    expect(rep.metrics.maxCarrierSharePct).toBeCloseTo(60, 1);
  });

  test("RT204-08, RT204-09 & RT204-13: Per-sheet carrier % scaling, negative-share clamping, SWISS/Delta Connection/American Eagle aliases + single-letter guard, APT-01 Gates/ATMs notes, & CLI fail* threshold clamping", async () => {
    // 1. Per-sheet decimal vs percentage scaling + negative-share clamping + alias & single-letter guard
    const wbAliasing = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Airport_Summary",
          rows: [
            ["Transatlantic Hub Airport Concession (USD)", "FY 2026"],
            ["Terminal Design Capacity", 30000000],
            ["Annual Passengers", 24000000],
            ["Contact Gates", 45],
            ["Air Transport Movements", 210000],
            ["O&D Traffic Share (%)", 65],
            ["Aeronautical Revenue", 420000000],
            ["Retail & Duty-Free Revenue", 240000000],
            ["Parking & Ground Access Revenue", 100000000],
            ["Cargo & Real Estate Revenue", 40000000],
            ["Total Airport Revenue", 800000000],
            ["Total OpEx", 350000000],
            ["Project EBITDA", 450000000],
            ["CFADS", 380000000],
            ["Total Project CapEx", 1800000000],
            ["Senior Debt", 1000000000],
            ["Annual Debt Service", 240000000],
            ["Concession Remaining Life (Years)", 32],
            ["Senior Debt Tenor (Years)", 20],
          ],
        },
        {
          name: "Carriers_Decimal",
          rows: [
            ["Airline", "Credit Rating", "Share (%)"],
            ["Delta Connection", "BBB-", 0.20],
            ["Delta Air Lines", "BBB-", 0.15],
            ["American Eagle", "BB+", 0.15],
          ],
        },
        {
          name: "Carriers_Pct",
          rows: [
            ["Airline", "Credit Rating", "Share (%)"],
            ["SWISS International", "BBB-", 20],
            ["Airline A", "BBB", 15],
            ["A Airlines", "BBB", 15],
            ["Ghost Carrier", "B", -5],
          ],
        },
      ]),
      "airport_rt204_carriers.xlsx",
    );

    const repA = runAirportInfraConcessionAuditFromXlsx(wbAliasing);
    // Delta Connection + Delta Air Lines merge into "delta" (35%); SWISS -> "lufthansa" (20%); American Eagle -> "american" (15%)
    expect(repA.carriers.filter((c) => c.carrierGroup === "delta").length).toBe(2);
    expect(repA.carriers.some((c) => c.carrierGroup === "lufthansa")).toBe(true);
    expect(repA.carriers.some((c) => c.carrierGroup === "american")).toBe(true);
    // Single-letter guard: "Airline A" !== "A Airlines"
    const airlineA = repA.carriers.find((c) => c.carrier === "Airline A");
    const aAirlines = repA.carriers.find((c) => c.carrier === "A Airlines");
    expect(airlineA?.carrierGroup).not.toBe(aAirlines?.carrierGroup);
    // Negative share flagged in APT-NEG AND clamped to 0 when summing ig/group shares
    expect(repA.checks.some((c) => c.id === "APT-NEG" && c.status === "FAIL")).toBe(true);
    expect(repA.metrics.maxCarrierSharePct).toBeCloseTo(35, 1);
    // APT-01 includes Gates & ATMs notes in detail
    const apt01 = repA.checks.find((c) => c.id === "APT-01");
    expect(apt01?.detail).toMatch(/Gates/i);
    expect(apt01?.detail).toMatch(/ATM/i);

    // RT204-13: Overriding minDscr below default fail threshold (1.15) auto-clamps fail threshold so DSCR=1.08 is PASS/WATCH, not FAIL!
    const wbStrict = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Airport_Summary",
          rows: [
            ["Regional Airport Concession (USD)", "FY 2026"],
            ["Terminal Design Capacity", 10000000],
            ["Annual Passengers", 8000000],
            ["Contact Gates", 18],
            ["Air Transport Movements", 85000],
            ["Total Airport Revenue", 200000000],
            ["Total OpEx", 90000000],
            ["Project EBITDA", 110000000],
            ["CFADS", 108000000],
            ["Total Project CapEx", 500000000],
            ["Senior Debt", 300000000],
            ["Annual Debt Service", 100000000],
            ["Concession Remaining Life (Years)", 25],
            ["Senior Debt Tenor (Years)", 15],
          ],
        },
      ]),
      "airport_rt204_clamp.xlsx",
    );
    const repClamped = runAirportInfraConcessionAuditFromXlsx(wbStrict, { minDscr: 1.05 });
    expect(repClamped.checks.find((c) => c.id === "APT-05")?.status).toBe("PASS");
  });
});
