import { describe, expect, test } from "bun:test";
import {
  auditSolarTaxCreditTransfer,
  detectRowScaleOverride,
  formatSolarTaxCreditTransferMarkdown,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportSolarTaxCreditTransferAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Red-Team Round 189 Regression Suite (Crossfoot v20.2.0 — Solar §6418 #77 + 2,120 Fns)", () => {
  test("RT189-01 & RT189-03: Non-USD C$/Wdc & C$/MWh currency detection + word-bounded banner scale & (in USD) reset", async () => {
    const cadBytes = buildCleanXlsxBytes([
      {
        name: "Main M Solar 6418",
        rows: [
          ["Solar PV & §6418 Model (C$ in millions)", "FY2027"],
          ["DC Nameplate Capacity (MWdc)", 200],
          ["AC Nameplate Capacity (MWac)", 160],
          ["EPC CapEx per Wdc (C$/Wdc)", 1.55],
          ["Solar PPA Strike (C$/MWh)", 62.0],
          ["Operating Expenses (in CAD)", ""],
          ["Annual O&M Expense", 2_500_000],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(cadBytes, "cad_solar.xlsx");
    const rep = auditSolarTaxCreditTransfer(wb);
    expect(rep.currency).toBe("CAD");
    // Operating Expenses (in CAD) reset section scale from 1e6 -> 1 (not 2.5e12!)
    expect(rep.metrics.annualOmExpense).toBe(2_500_000);
    // "Main M Solar 6418" sheet name must not trigger 1e6 banner scale!
    const mainMBytes = buildCleanXlsxBytes([
      {
        name: "Main M Solar 6418",
        rows: [
          ["Solar §6418 Exact Units", "FY2027"],
          ["DC Nameplate Capacity (MWdc)", 200],
          ["AC Nameplate Capacity (MWac)", 160],
          ["Annual Solar Revenue", 30_000_000],
        ],
      },
    ]);
    const repM = auditSolarTaxCreditTransfer(await parseXlsxBytes(mainMBytes, "mainm.xlsx"));
    expect(repM.metrics.annualSolarRevenue).toBe(30_000_000);
  });

  test("RT189-02 & RT189-07: Complete SOLX-NEG bounds + PPA Revenue tie + Buyer WA Price tie + Base/Effective ITC & Dual-Fee conflicts", async () => {
    const negBytes = buildCleanXlsxBytes([
      {
        name: "Solar_6418_Neg",
        rows: [
          ["Solar §6418 Negative & Conflict Stress ($ in millions)", "FY2027"],
          ["DC Nameplate Capacity (MWdc)", 200],
          ["AC Nameplate Capacity (MWac)", 160],
          ["Annual P50 Generation (GWh)", 450],
          ["Base §48E ITC Rate (%)", -10],
          ["Energy Community Adder (%)", 15],
          ["Effective §48E ITC Rate (%)", 40],
          ["Gross §48E Tax Credit ($M)", 100],
          ["§6418 Transfer Purchase Price (¢/$)", 94],
          ["Broker & Recapture Insurance Fees (%)", -2.0],
          ["Net §6418 Transfer Proceeds ($M)", 96],
          ["Bridge Advance Rate (%)", -10],
          ["5-Year IRC §50 Recapture Insurance Coverage (%)", -50],
          ["Solar PPA Strike ($/MWh)", -40],
          ["Annual Solar Revenue ($M)", 999],
          ["Annual O&M Expense ($M)", -5],
          ["Project CFADS ($M)", 994],
          ["Corporate Buyer", "Rating", "Credit Allocation ($M)", "Price (¢/$)", "Share (%)"],
          ["Buyer One", "AAA", 100, -50, 100],
        ],
      },
    ]);
    const rep = auditSolarTaxCreditTransfer(await parseXlsxBytes(negBytes, "neg.xlsx"));
    expect(rep.overallStatus).toBe("FAIL");
    const neg = rep.checks.find((c) => c.id === "SOLX-NEG");
    expect(neg?.status).toBe("FAIL");
    expect(neg?.detail).toContain("Annual O&M Expense");
    expect(neg?.detail).toContain("Transfer Fees & Ins");
    expect(neg?.detail).toContain("Bridge Advance Rate");
    expect(neg?.detail).toContain("Recapture Insurance");
    expect(neg?.detail).toContain("Base ITC Rate");
    expect(neg?.detail).toContain("PPA Strike");
    expect(neg?.detail).toContain("Buyer Buyer One transfer price");
    expect(rep.checks.find((c) => c.id === "SOLX-03A")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "SOLX-03B")?.status).toBe("FAIL");

    // Dual-fee conflict + Base-vs-Effective without adders + Buyer WA Price break + PPA Revenue break
    const conflictBytes = buildCleanXlsxBytes([
      {
        name: "Solar_6418_Conflict",
        rows: [
          ["Solar §6418 Conflict Model ($ in millions)", "FY2027"],
          ["DC Nameplate Capacity (MWdc)", 200],
          ["AC Nameplate Capacity (MWac)", 160],
          ["Annual P50 Generation (GWh)", 500],
          ["Base §48E ITC Rate (%)", 30],
          ["Effective §48E ITC Rate (%)", 40], // no adders -> FAIL!
          ["Gross §48E Tax Credit ($M)", 100],
          ["§6418 Transfer Purchase Price (¢/$)", 94],
          ["Broker & Recapture Insurance Fees (%)", 2.0],
          ["Broker & Recapture Insurance Fees ($M)", 10.0], // conflicts with 2% ($2M) -> FAIL!
          ["Net §6418 Transfer Proceeds ($M)", 84.0],
          ["Solar PPA Strike ($/MWh)", 50.0], // 500 GWh * 50 = $25M
          ["Annual Solar Revenue ($M)", 99.0], // breaks against $25M -> FAIL!
          ["Annual O&M Expense ($M)", 5.0],
          ["Project CFADS ($M)", 94.0],
          ["Corporate Buyer", "Rating", "Credit Allocation ($M)", "Price (¢/$)", "Share (%)"],
          ["Microsoft Corp", "AAA", 100, 80.0, 100], // 80¢ != 94¢ headline -> FAIL!
        ],
      },
    ]);
    const cRep = auditSolarTaxCreditTransfer(await parseXlsxBytes(conflictBytes, "conflict.xlsx"));
    expect(cRep.checks.find((c) => c.id === "SOLX-02A")?.status).toBe("FAIL");
    expect(cRep.checks.find((c) => c.id === "SOLX-02D")?.status).toBe("FAIL");
    expect(cRep.checks.find((c) => c.id === "SOLX-03A")?.status).toBe("FAIL");
    expect(cRep.checks.find((c) => c.id === "SOLX-04A")?.status).toBe("FAIL");
    expect(cRep.checks.find((c) => c.id === "SOLX-05A")?.status).toBe("FAIL");
  });

  test("RT189-04, RT189-05, RT189-08 & RT189-09: Unformatted decimal %, kWdc/MWh units, anchoring exclusion, label hijacks & buyer-only gate", async () => {
    const unitBytes = buildCleanXlsxBytes([
      {
        name: "Solar_6418_Units",
        rows: [
          ["Solar PV §6418 Unformatted Decimals & Units ($ in millions)", "FY2027"],
          ["DC Nameplate Capacity (kWdc)", "250000 kWdc"], // 250 MWdc
          ["AC Nameplate Capacity (kWac)", "200000 kWac"], // 200 MWac
          ["P50 Capacity Factor (%)", 0.25], // 25.0%
          ["Annual P50 Generation", "547500 MWh"], // 547.5 GWh
          ["Annual PV Degradation (%)", 0.005], // 0.50%
          ["EPC Cost per kWdc ($/kWdc)", "1000 $/kWdc"], // $1.00/Wdc
          ["Base §48E ITC Rate (%)", 0.30], // 30%
          ["Energy Community Adder (%)", 0.10], // 10%
          ["Domestic Content Adder", 12.0], // monetary under $M banner -> must NOT become 12% adder!
          ["Effective §48E ITC Rate (%)", 0.40], // 40%
          ["Gross Tax Credit Basis ($M)", 280], // must map to eligibleTaxBasis, NOT grossTaxCredit!
          ["Gross §48E Tax Credit ($M)", 112],
          ["Broker & Recapture Insurance Fees (%)", 0.03], // 3%
          ["Bridge Advance Rate (%)", 0.85], // 85%
          ["5-Year IRC §50 Recapture Insurance Coverage (%)", 1.0], // 100%
        ],
      },
    ]);
    const uRep = auditSolarTaxCreditTransfer(await parseXlsxBytes(unitBytes, "units.xlsx"));
    expect(uRep.metrics.dcCapacityMw).toBeCloseTo(250, 3);
    expect(uRep.metrics.acCapacityMw).toBeCloseTo(200, 3);
    expect(uRep.metrics.p50CapacityFactorPct).toBeCloseTo(25.0, 2);
    expect(uRep.metrics.annualP50GenGwh).toBeCloseTo(547.5, 2);
    expect(uRep.metrics.annualDegradationPct).toBeCloseTo(0.5, 3);
    expect(uRep.metrics.epcCostPerWdc).toBeCloseTo(1.0, 3);
    expect(uRep.metrics.baseItcRatePct).toBeCloseTo(30.0, 2);
    expect(uRep.metrics.energyCommunityAdderPct).toBeCloseTo(10.0, 2);
    expect(uRep.metrics.domesticContentAdderPct).toBeUndefined();
    expect(uRep.metrics.eligibleTaxBasis).toBeCloseTo(280e6, -3);
    expect(uRep.metrics.grossTaxCredit).toBeCloseTo(112e6, -3);
    expect(uRep.metrics.transferFeeAndInsurancePct).toBeCloseTo(3.0, 2);
    expect(uRep.metrics.bridgeAdvanceRatePct).toBeCloseTo(85.0, 2);
    expect(uRep.metrics.recaptureInsuranceCoveragePct).toBeCloseTo(100.0, 2);

    // Non-solar Offshore Wind §48E transferability workbook MUST be rejected (INCOMPLETE)
    const owBytes = buildCleanXlsxBytes([
      {
        name: "Offshore_Wind_48E",
        rows: [
          ["Offshore Wind §48E Tax-Credit Transferability Model ($M)", "FY2027"],
          ["Base §48E ITC Rate (%)", 30],
          ["Energy Community Adder (%)", 10],
          ["Effective §48E ITC Rate (%)", 40],
        ],
      },
    ]);
    const owRep = auditSolarTaxCreditTransfer(await parseXlsxBytes(owBytes, "ow.xlsx"));
    expect(owRep.overallStatus).toBe("INCOMPLETE");

    // 2 summary metrics + 3 buyers must NOT return INCOMPLETE
    const buyerOnlyBytes = buildCleanXlsxBytes([
      {
        name: "Solar_6418_Buyers",
        rows: [
          ["Solar PV §6418 Tax-Credit Transfer Buyer Allocation ($ in millions)", "FY2027"],
          ["Gross §48E Tax Credit ($M)", 100],
          ["§6418 Transfer Purchase Price (¢/$)", 93],
          ["Corporate Buyer", "Tax-Credit Buyer Group", "Rating", "Credit Allocation ($M)", "Share (%)"],
          ["Microsoft Corp", "BigTech", "AAA", 50, 50],
          ["JPMorgan Chase", "Banks", "A+", 50, 50],
        ],
      },
    ]);
    const bRep = auditSolarTaxCreditTransfer(await parseXlsxBytes(buyerOnlyBytes, "buyers.xlsx"));
    expect(bRep.overallStatus).toBe("PASS");
    expect(bRep.buyers[0]!.buyer).toBe("Microsoft Corp"); // NOT hijacked by "Tax-Credit Buyer Group"!
  });

  test("RT189-06, RT189-10, RT189-11 & RT189-16: PDF buyer rating/split/dedup/colHeader, decimal.ts overrides, Markdown injection & exporter WA price", async () => {
    // RT189-10: decimal.ts overrides
    expect(detectRowScaleOverride("EPC Cost per Wdc (CN¥/Wdc)")).toBe(1n);
    expect(detectRowScaleOverride("EPC Cost per Wdc (¢/Wdc)")).toBe(1n);
    expect(detectRowScaleOverride("EPC Unit Cost ($/Wdc)")).toBe(1n);
    expect(detectRowScaleOverride("EPC Cost per kWdc ($/kWdc)")).toBe(1n);
    expect(detectRowScaleOverride("Installed DC Capacity (MWdc)")).toBe(1n);
    expect(detectRowScaleOverride("Interconnection AC Capacity (MWac)")).toBe(1n);
    expect(detectRowScaleOverride("Total Solar Capacity (MWdc)")).toBe(1n);
    expect(detectRowScaleOverride("Annual P50 Solar Generation (GWh)")).toBe(1n);
    expect(detectRowScaleOverride("Transfer Price ($/$1.00)")).toBe(1n);

    // RT189-06: PDF buyer rating extraction (no "A" hijack from "A Power Corp (BB-)", Moody's Baa1, split BBB-/Ba1 -> Non-IG, Weighted Average skip, table dedup)
    const mkCell = (colIndex: number, colHeader: string, raw: string, val: number, isPercent = false, appliedScale = 1_000_000n) => ({
      id: `c-${colIndex}-${raw}`,
      page: 1,
      rowIndex: 0,
      colIndex,
      rowLabel: "",
      colHeader,
      rawText: raw,
      bbox: { page: 1, x: colIndex * 80, y: 100, w: 60, h: 12, pageWidth: 612, pageHeight: 792 },
      parsed: {
        raw,
        valueMicro: BigInt(Math.round(val * Number(appliedScale) * 1_000_000)),
        displayedValueMicro: BigInt(Math.round(val * 1_000_000)),
        unitStepMicro: 1_000_000n,
        scaleMultiplier: appliedScale,
        displayedDecimals: 2,
        isPercent,
        isBps: false,
        isZeroDash: false,
        isNegativeParen: val < 0,
        localeUsed: "US" as const,
        interval: { lo: 0n, hi: 0n, loInclusive: true, hiInclusive: true },
      },
      appliedScale,
      scaleSource: appliedScale > 1n ? ("banner" as const) : ("none" as const),
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      extractionConfidence: "EXACT" as const,
    });
    const pdfMock: PdfExtractionResult = {
      fileName: '=HYPERLINK("http://evil")_solar.pdf',
      sha256Hex: "0".repeat(64),
      pageCount: 2,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [
        {
          id: "t-buyers-1",
          page: 1,
          title: "Solar PV §6418 Corporate Tax-Credit Buyer Schedule ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Corporate Buyer", "Rating", "Credit Allocation ($M)", "Transfer Price (¢/$)", "Share (%)"],
          rows: [
            {
              rowIndex: 0,
              label: "A Power Corp (BB-)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mkCell(0, "Credit Allocation ($M)", "40.0", 40.0),
                mkCell(1, "Transfer Price (¢/$)", "92.0", 92.0, false, 1n),
                mkCell(2, "Share (%)", "40.0%", 40.0, true, 1n),
              ],
            },
            {
              rowIndex: 1,
              label: "Split Corp (BBB- / Ba1)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mkCell(0, "Credit Allocation ($M)", "30.0", 30.0),
                mkCell(1, "Transfer Price (¢/$)", "93.0", 93.0, false, 1n),
                mkCell(2, "Share (%)", "30.0%", 30.0, true, 1n),
              ],
            },
            {
              rowIndex: 2,
              label: '=cmd|"calc"!A0 Utility (Baa1)',
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mkCell(0, "Credit Allocation ($M)", "30.0", 30.0),
                mkCell(1, "Transfer Price (¢/$)", "94.0", 94.0, false, 1n),
                mkCell(2, "Share (%)", "30.0%", 30.0, true, 1n),
              ],
            },
            {
              rowIndex: 3,
              label: "Weighted Average",
              isSubtotal: true,
              isTotal: false,
              underlineKind: "single",
              cells: [mkCell(1, "Transfer Price (¢/$)", "92.9", 92.9, false, 1n)],
            },
          ],
        },
        {
          id: "t-buyers-2",
          page: 2,
          title: "Solar PV §6418 Corporate Tax-Credit Buyer Schedule Duplicate ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Corporate Buyer", "Credit Allocation ($M)", "Share (%)"],
          rows: [
            {
              rowIndex: 0,
              label: "Duplicate Buyer (AAA)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [mkCell(0, "Credit Allocation ($M)", "100.0", 100.0), mkCell(1, "Share (%)", "100.0%", 100.0, true, 1n)],
            },
          ],
        },
      ],
      narrativeClaims: [],
      allNumericCells: [],
      warnings: [],
    };
    const pRep = auditSolarTaxCreditTransfer(pdfMock);
    expect(pRep.buyers.length).toBe(3); // Weighted Average skipped, duplicate table deduped!
    expect(pRep.buyers[0]!.creditRating).toBe("BB-");
    expect(pRep.buyers[0]!.isInvestmentGrade).toBe(false);
    expect(pRep.buyers[1]!.creditRating).toBe("BBB- / Ba1");
    expect(pRep.buyers[1]!.isInvestmentGrade).toBe(false); // conservative worst-of!
    expect(pRep.buyers[2]!.creditRating).toBe("Baa1");
    expect(pRep.buyers[2]!.isInvestmentGrade).toBe(true); // Moody's IG!
    expect(pRep.metrics.igBuyerSharePct).toBeCloseTo(30.0, 1);

    // RT189-11: Markdown formula-injection neutralization
    const md = formatSolarTaxCreditTransferMarkdown(pRep);
    expect(md).toContain("'=HYPERLINK");
    expect(md).toContain("'=cmd");

    // RT189-16: Exporter live SUMPRODUCT WA price formula on buyer total row
    const xlsxBytes = exportSolarTaxCreditTransferAuditXlsx(pRep);
    const parsedOut = await parseXlsxBytes(xlsxBytes, "out.xlsx");
    const buyerSheet = parsedOut.sheets[1]!;
    expect(buyerSheet.cells.get("F5")?.formula).toBe("=SUMPRODUCT(E2:E4,F2:F4)/SUM(E2:E4)");
    expect(Number(buyerSheet.cells.get("F5")?.evaluatedValue)).toBeCloseTo(92.9, 2);
  });

  test("RT189-12, RT189-13 & RT189-14: COM.MICROSOFT.{LEFT,RIGHT,MID,CHAR,UPPER} negative float, non-finite #NUM! & no matrixErrors:undefined leak", () => {
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: (_sheet: string, col: number, row: number) => {
        if (col === 1 && row === 1) return { status: "OK" as const, value: "solar" };
        if (col === 1 && row === 2) return { status: "OK" as const, value: "credit" };
        if (col === 3 && row === 1) return { status: "OK" as const, value: Number.POSITIVE_INFINITY };
        return { status: "OK" as const, value: 0 };
      },
    };
    // RT189-12: negative fractional num_chars in MID -> #VALUE! (matching LEFT/RIGHT)
    expect(evaluateFormula('=COM.MICROSOFT.MID("abc",1,-0.5)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=COM.MICROSOFT.MID("abc",0.5,2)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    // RT189-13: non-finite numeric args -> #NUM! across LEFT/RIGHT/MID/CHAR
    expect(evaluateFormula('=COM.MICROSOFT.LEFT("abc",C1)', ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula('=COM.MICROSOFT.RIGHT("abc",C1)', ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula('=COM.MICROSOFT.MID("abc",C1,2)', ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula('=COM.MICROSOFT.MID("abc",1,C1)', ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=COM.MICROSOFT.CHAR(C1)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    // RT189-14: clean ARRAYFORMULA broadcast never leaks own property `matrixErrors: undefined`
    const arr = evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.UPPER(A1:A2))", ctx);
    expect(arr.status).toBe("OK");
    expect(arr.matrix).toEqual([["SOLAR"], ["CREDIT"]]);
    expect("matrixErrors" in arr).toBe(false);
  });
});
