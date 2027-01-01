import { describe, expect, test } from "bun:test";
import {
  auditSafBiorefinery,
  detectRowScaleOverride,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  parseXlsxBytes,
  evaluateFormula,
} from "../../packages/xlsx/src/index.ts";

describe("Round 192 Red-Team Regressions (LANDMARK SAF Biorefinery #80 + 2,150 Canonical Functions)", () => {
  test("RT192-06/07/08/09/10/11: Single-pass volatile eval, dynamic error/Circular propagation, COM.MICROSOFT.{INDEX,CHOOSE} ranges, CHOOSE matrix guard, SUMIF/AVERAGEIF error criteria & horizontal INDEX refNode", () => {
    let volReads = 0;
    const grid: Record<string, { status: "OK"; value: number | string | boolean | null } | { status: "ERROR"; errorCode: string; reason?: string }> = {
      "1,2": { status: "OK", value: "Eng" }, "2,2": { status: "OK", value: "US" }, "3,2": { status: "OK", value: 1200 }, "4,2": { status: "OK", value: 2 },
      "1,3": { status: "OK", value: "Sales" }, "2,3": { status: "OK", value: "US" }, "3,3": { status: "OK", value: 850 }, "4,3": { status: "OK", value: 3 },
      "1,4": { status: "OK", value: "Eng" }, "2,4": { status: "OK", value: "EU" }, "3,4": { status: "OK", value: 950 }, "4,4": { status: "OK", value: 1 },
      "1,5": { status: "OK", value: "Ops" }, "2,5": { status: "OK", value: "EU" }, "3,5": { status: "OK", value: 400 }, "4,5": { status: "OK", value: 4 },
      "5,1": { status: "OK", value: 100 }, "6,1": { status: "OK", value: "Low" },
      "5,2": { status: "OK", value: 500 }, "6,2": { status: "OK", value: "Mid" },
      "5,3": { status: "OK", value: 1000 }, "6,3": { status: "OK", value: "High" },
      "7,2": { status: "OK", value: "1" }, // G2 = text "1"
      "8,2": { status: "OK", value: 2 },
      "10,2": { status: "ERROR", errorCode: "#REF!", reason: "Circular reference detected at Sheet1!J2" },
      "10,3": { status: "ERROR", errorCode: "#DIV/0!" },
    };
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: (_sheet: string, col: number, row: number) => {
        if (col === 10 && row === 1) {
          volReads++;
          return { status: "OK" as const, value: 0 };
        }
        return grid[`${col},${row}`] ?? { status: "OK" as const, value: null };
      },
      resolveDefinedName: (name: string) => {
        if (name.toUpperCase() === "MY_HORIZ") return "Sheet1!G2:H2";
        return undefined;
      },
    };

    // RT192-06: Single-pass evaluation (strictly 1 read of J1!)
    volReads = 0;
    expect(evaluateFormula('=COM.MICROSOFT.COUNTIF(OFFSET(A2,J1,0,4,1),"Eng")', ctx)).toEqual({ status: "OK", value: 2 });
    expect(volReads).toBe(1);
    volReads = 0;
    expect(evaluateFormula('=COM.MICROSOFT.SUMIF(OFFSET(B2,J1,0,4,1),"US",C2:C5)', ctx)).toEqual({ status: "OK", value: 2050 });
    expect(volReads).toBe(1);
    volReads = 0;
    expect(evaluateFormula("=COM.MICROSOFT.ROWS(OFFSET(A2,-5,J1,4,1))", ctx)).toEqual({ status: "ERROR", errorCode: "#REF!" });
    expect(volReads).toBe(1);
    volReads = 0;
    expect(evaluateFormula("=COM.MICROSOFT.LOOKUP(100,OFFSET(E1,-5,J1,3,1),F1:F3)", ctx)).toEqual({ status: "ERROR", errorCode: "#REF!" });
    expect(volReads).toBe(1);

    // RT192-07: Preserve #REF!/#DIV/0!/Circular errors & support COM.MICROSOFT.{INDEX,CHOOSE} ranges!
    expect(evaluateFormula('=COM.MICROSOFT.COUNTIF(OFFSET(A2,-5,0,4,1),"US")', ctx)).toEqual({ status: "ERROR", errorCode: "#REF!" });
    expect(evaluateFormula('=COM.MICROSOFT.SUMIF(IF(1/0,B2:B5,A2:A5),"US",C2:C5)', ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    const circAvg = evaluateFormula('=COM.MICROSOFT.AVERAGEIF(IF(J2,B2:B5,A2:A5),"US",C2:C5)', ctx);
    expect(circAvg.status).toBe("ERROR");
    expect(circAvg.reason).toMatch(/^Circular\b/i);
    expect(evaluateFormula('=COM.MICROSOFT.COUNTIF(COM.MICROSOFT.INDEX(A2:D5,0,2),"US")', ctx)).toEqual({ status: "OK", value: 2 });
    expect(evaluateFormula('=COM.MICROSOFT.COUNTIF(COM.MICROSOFT.CHOOSE(1,B2:B5,A2:A5),"US")', ctx)).toEqual({ status: "OK", value: 2 });

    // RT192-08: COM.MICROSOFT.LOOKUP preserves Circular reason & never skips circular lookup_vector cell!
    const lkCirc1 = evaluateFormula("=COM.MICROSOFT.ISERROR(COM.MICROSOFT.LOOKUP(100,E1:E3,J2:J2))", ctx);
    expect(lkCirc1.status).toBe("ERROR");
    expect(lkCirc1.reason).toMatch(/^Circular\b/i);
    const lkCirc2 = evaluateFormula("=COM.MICROSOFT.LOOKUP(100,J2:J2,F1:F1)", ctx);
    expect(lkCirc2.status).toBe("ERROR");
    expect(lkCirc2.reason).toMatch(/^Circular\b/i);

    // RT192-09: COM.MICROSOFT.CHOOSE never leaks multi-cell matrix in non-array context!
    expect(evaluateFormula("=COM.MICROSOFT.CHOOSE(1,OFFSET(C2,0,0,2,1),D2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // RT192-10: COM.MICROSOFT.SUMIF & AVERAGEIF match error criteria "#DIV/0!"!
    expect(evaluateFormula('=COM.MICROSOFT.SUMIF(J3,"#DIV/0!",C2:C2)', ctx)).toEqual({ status: "OK", value: 1200 });
    expect(evaluateFormula('=COM.MICROSOFT.AVERAGEIF(J3,"#DIV/0!",C2:C2)', ctx)).toEqual({ status: "OK", value: 1200 });

    // RT192-11: Horizontal 1xN COM.MICROSOFT.INDEX preserves refNode (so text cell "1" is ignored in PRODUCT -> 5, or stays ref)!
    expect(evaluateFormula("=COM.MICROSOFT.PRODUCT(COM.MICROSOFT.INDEX(G2:H2,1),5)", ctx)).toEqual({ status: "OK", value: 5 });
    expect(evaluateFormula("=COM.MICROSOFT.PRODUCT(COM.MICROSOFT.INDEX(MY_HORIZ,1),5)", ctx)).toEqual({ status: "OK", value: 5 });
  });

  test("RT192-03/04/05/13/19: Statutory §45Z nearest-0.1 rounding, non-USD & CI=50/$0 handling, fuel-only PPA price basis, $/L-yr CapEx, airline group merge & safYieldPct", async () => {
    // RT192-05: $/L-yr in decimal.ts and XLSX
    expect(detectRowScaleOverride("Unit Biorefinery CapEx ($/L-yr)")).toBe(1n);
    expect(detectRowScaleOverride("Unit Biorefinery CapEx ($/gal-yr)")).toBe(1n);

    // RT192-03 (CI=17.5 -> EF = round(0.65, 0.1) = 0.7 -> $1.225/gal!) + RT192-04 (fuel-only $4.60 airline PPA!) + RT192-05 ($/L-yr) + RT192-13 (United Airlines + United Cargo) + RT192-19 (safYieldPct)
    const bytes = buildCleanXlsxBytes([
      {
        name: "SAF Biorefinery",
        rows: [
          ["HEFA-SPK Sustainable Aviation Fuel (SAF) Biorefinery ($ in millions)", "FY2027"],
          ["Nameplate SAF Capacity (MMgy)", 100],
          ["Biorefinery Utilization (%)", 90],
          ["Annual SAF Output (MMgy)", 90],
          ["SAF Slate Yield (%)", 65],
          ["Lifecycle Carbon Intensity (kg CO2e/MMBtu)", 17.5],
          ["IRA §45Z Clean Fuel PTC ($/gal)", 1.225],
          ["Total Project CapEx ($M)", 1000],
          ["Unit Biorefinery CapEx ($/L-yr)", 2.64172], // 2.64172 * 3.785411784 = $10.00/gal-yr!
          ["Base Jet-A Benchmark Price ($/gal)", 2.50],
          ["SAF Green Premium ($/gal)", 2.10],
          ["LCFS & RINs Environmental Credits ($/gal)", 1.175],
          ["Blended SAF Realized Price ($/gal)", 7.00],
        ],
      },
      {
        name: "Offtakers",
        rows: [
          ["Airline Offtaker", "Rating", "Contracted MMgy", "SAF Price ($/gal)", "Share (%)"],
          ["United Airlines", "BBB-", 45, 4.60, 50],
          ["United Cargo", "BBB-", 27, 4.60, 30],
          ["Delta Air Lines", "BBB-", 18, 4.60, 20],
        ],
      },
    ]);
    const rep = auditSafBiorefinery(await parseXlsxBytes(bytes, "stat_45z.xlsx"));
    expect(rep.checks.find((c) => c.id === "SAF-01B")?.status).toBe("PASS");
    expect(rep.metrics.statutory45zMaxPerGal).toBeCloseTo(1.225, 3);
    expect(rep.metrics.unitCapexPerGalYr).toBeCloseTo(10.0, 2);
    expect(rep.checks.find((c) => c.id === "SAF-01C")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.id === "SAF-05A")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.id === "SAF-01A")?.actual).toContain("SAF Yield 65.0%");
    // RT192-13: United Airlines (50%) + United Cargo (30%) = 80% consolidated top buyer!
    expect(rep.metrics.maxOfftakerSharePct).toBeCloseTo(80.0, 1);

    // RT192-03: EUR workbook does NOT apply USD $1.75 cap, and CI=50 with $0 claimed is WATCH (not FAIL)!
    const eurBytes = buildCleanXlsxBytes([
      {
        name: "EUR SAF",
        rows: [
          ["Rotterdam HEFA Sustainable Aviation Fuel (SAF) Biorefinery (€ in millions)", "FY2027"],
          ["Lifecycle Carbon Intensity (kg CO2e/MMBtu)", 30.0],
          ["IRA §45Z Clean Fuel PTC (€/gal)", 1.50],
        ],
      },
    ]);
    const eurRep = auditSafBiorefinery(await parseXlsxBytes(eurBytes, "eur_saf.xlsx"));
    expect(eurRep.currency).toBe("EUR");
    expect(eurRep.checks.find((c) => c.id === "SAF-01B")?.status).toBe("PASS");

    const zeroCi50 = buildCleanXlsxBytes([
      {
        name: "SAF CI50",
        rows: [
          ["HEFA Sustainable Aviation Fuel (SAF) Biorefinery ($M)", "FY2027"],
          ["Lifecycle Carbon Intensity (kg CO2e/MMBtu)", 50.0],
          ["IRA §45Z Clean Fuel PTC ($/gal)", 0.0],
        ],
      },
    ]);
    expect(auditSafBiorefinery(await parseXlsxBytes(zeroCi50, "ci50.xlsx")).checks.find((c) => c.id === "SAF-01B")?.status).toBe("WATCH");

    // RT192-19: Stricter custom thresholds scale hard-fail bands symmetrically!
    const strictRep = auditSafBiorefinery(
      await parseXlsxBytes(
        buildCleanXlsxBytes([
          {
            name: "SAF Strict",
            rows: [
              ["HEFA Sustainable Aviation Fuel (SAF) Biorefinery ($M)", "FY2027"],
              ["Nameplate SAF Capacity (MMgy)", 100],
              ["Total Project CapEx ($M)", 1800],
              ["Senior Project Debt ($M)", 1350],
              ["DSRA Runway (months)", 4.0],
              ["Airline Offtake WALT (years)", 4.5],
            ],
          },
        ]),
        "strict.xlsx",
      ),
      { maxCapexPerGalYr: 5, maxLeverageLtcPct: 40, minDsraMos: 12, minOfftakeWaltYrs: 10 },
    );
    expect(strictRep.checks.find((c) => c.id === "SAF-01C")?.status).toBe("FAIL");
    expect(strictRep.checks.find((c) => c.id === "SAF-02C")?.status).toBe("FAIL");
    expect(strictRep.checks.find((c) => c.id === "SAF-03B")?.status).toBe("FAIL");
    expect(strictRep.checks.find((c) => c.id === "SAF-03C")?.status).toBe("FAIL");
  });

  test("RT192-01/02/12/14/15/16/17/18: PDF colIndex fix, KPI row guard, mixed weights & unrated table, anchor precision, hijack guards, envRev & OpEx WATCH, Terminal A3 & bpd/$/bbl", async () => {
    // RT192-02 + RT192-15 + RT192-18: KPI row ["Airline Offtaker Allocation", "50.0 MMgy"] doesn't swallow sheet, distractors blocked, unrelated "Airline Peer Comps" error excluded, bpd & $/bbl supported!
    const kpiBytes = buildCleanXlsxBytes([
      {
        name: "SAF Biorefinery",
        rows: [
          ["Fischer-Tropsch FT-SPK Biorefinery ($M)", "FY2027"],
          ["Airline Offtaker Allocation", "50.0 MMgy"],
          ["Biorefinery Utilization Shortfall", 12],
          ["Feedstock Coverage Shortfall", 8],
          ["§45Z Credit ($ in millions)", 22],
          ["§45Z Clean Fuel Credit Transfer Rate (%)", 92],
          ["Airline Offtake WALT Reserve ($M)", 5],
          ["Lifecycle Carbon Intensity (kg CO2e/MMBtu)", 15.0],
          ["Project DSCR (x)", 1.65],
          ["Loan Life Coverage Ratio (LLCR)", 1.85],
        ],
      },
      {
        name: "Airline Peer Comps",
        rows: [["DAL", { formula: "=1/0" }]],
      },
      {
        name: "Offtakers",
        rows: [
          ["Airline Offtaker", "Rating", "Contracted bpd", "SAF ($/bbl)"],
          ["Carrier Alpha", "A-", 1000, 294],
          ["Carrier Beta", "A", 1000, 294],
        ],
      },
    ]);
    const kpiRep = auditSafBiorefinery(await parseXlsxBytes(kpiBytes, "ft_spk.xlsx"));
    expect(kpiRep.overallStatus).toBe("PASS");
    expect(kpiRep.metrics.projectDscr).toBeCloseTo(1.65, 2);
    expect(kpiRep.metrics.utilizationPct).toBeUndefined();
    expect(kpiRep.metrics.claimed45zCreditPerGal).toBeUndefined();
    expect(kpiRep.offtakers.length).toBe(2);
    expect(kpiRep.offtakers[0]!.contractedMmgy).toBeCloseTo(15.33, 2);
    expect(kpiRep.offtakers[0]!.pricePerGal).toBeCloseTo(7.0, 2);

    // RT192-14: Negated SAF models return INCOMPLETE; valid "HEFA Sustainable Fuel Plant" parses!
    for (const title of [
      "Conventional Crude Oil Refinery — Not a SAF Biorefinery ($M)",
      "Coal-to-Liquids Plant (No e-SAF; feedstock gasification) ($M)",
      "Conventional Refinery (without HEFA-SPK; feedstock Jet-A) ($M)",
      "Ethanol-Only Plant (no SAF production; ineligible for §45Z) ($M)",
    ]) {
      const b = buildCleanXlsxBytes([{ name: "Model", rows: [[title, "FY2027"], ["Project DSCR (x)", 1.6]] }]);
      expect(auditSafBiorefinery(await parseXlsxBytes(b, "neg.xlsx")).overallStatus).toBe("INCOMPLETE");
    }

    // RT192-16: Broken annualEnvCreditRevenue triggers SAF-02A FAIL; omitted OpEx triggers SAF-02B WATCH!
    const envBroken = buildCleanXlsxBytes([
      {
        name: "SAF",
        rows: [
          ["HEFA Sustainable Aviation Fuel (SAF) Biorefinery ($M)", "FY2027"],
          ["Annual SAF Output (MMgy)", 100],
          ["LCFS & RINs Environmental Credits ($/gal)", 1.0],
          ["Annual LCFS & RINs Revenue ($M)", 999],
        ],
      },
    ]);
    expect(auditSafBiorefinery(await parseXlsxBytes(envBroken, "env.xlsx")).checks.find((c) => c.id === "SAF-02A")?.status).toBe("FAIL");

    // RT192-01 + RT192-17: PDF offtaker positional fallback (1-based colIndex) & "Terminal A3 Aviation" NOT hijacked as Moody's "A3"!
    const mkCell = (colIndex: number, raw: string, val: number, isPercent = false) => ({
      id: `c-${colIndex}`,
      page: 1,
      rowIndex: 0,
      colIndex,
      rowLabel: "Terminal A3 Aviation",
      colHeader: "",
      rawText: raw,
      bbox: { page: 1, x: 80 + colIndex * 60, y: 100, w: 50, h: 12, pageWidth: 612, pageHeight: 792 },
      parsed: {
        raw,
        valueMicro: BigInt(Math.round(val * 1_000_000)),
        displayedValueMicro: BigInt(Math.round(val * 1_000_000)),
        unitStepMicro: 1_000_000n,
        scaleMultiplier: 1n,
        displayedDecimals: 2,
        isPercent,
        isBps: false,
        isZeroDash: false,
        isNegativeParen: false,
        localeUsed: "US" as const,
        interval: { lo: 0n, hi: 0n, loInclusive: true, hiInclusive: true },
      },
      appliedScale: 1n,
      scaleSource: "none" as const,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      extractionConfidence: "EXACT" as const,
    });
    const pdfOff: PdfExtractionResult = {
      fileName: "saf_off.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [
        {
          id: "t1",
          page: 1,
          title: "HEFA-SPK Sustainable Aviation Fuel (SAF) Offtakers",
          bannerScale: 1n,
          headers: ["Airline Offtaker", "Contracted MMgy", "SAF Price ($/gal)", "Share (%)"],
          rows: [
            {
              rowIndex: 0,
              label: "Terminal A3 Aviation",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [mkCell(1, "50", 50), mkCell(2, "7.00", 7.0), mkCell(3, "100%", 100, true)],
            },
          ],
        },
      ],
      narrativeClaims: [],
      allNumericCells: [],
      warnings: [],
    };
    const pdfRep = auditSafBiorefinery(pdfOff);
    expect(pdfRep.offtakers.length).toBe(1);
    expect(pdfRep.offtakers[0]!.contractedMmgy).toBeCloseTo(50, 2);
    expect(pdfRep.offtakers[0]!.pricePerGal).toBeCloseTo(7.0, 2);
    expect(pdfRep.offtakers[0]!.sharePct).toBeCloseTo(100, 1);
    expect(pdfRep.offtakers[0]!.creditRating).toBeUndefined(); // "Terminal A3 Aviation" NOT hijacked!
  });
});
