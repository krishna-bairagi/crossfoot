import { describe, expect, test } from "bun:test";
import {
  parseFinancialNumber,
  runPrimeBrokerageMarginAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportPrimeBrokerageMarginAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("Round 142 Permanent Red-Team Regression Suite (RT142-01 .. RT142-18)", () => {
  test("RT142-01 + RT142-02 + RT142-13 + RT142-17: Illegal 0-debit Rule 15c3-3 rehypothecation, insolvent NAV false-PASS suppression, TIMS solvency & critical score cap <= 55", async () => {
    // 1. Illegal rehypothecation of fully-paid customer securities ($0 margin debit!)
    const rehypoWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Prime_Segregation",
          rows: [
            ["Long Market Value", 100000000],
            ["Short Market Value", 0],
            ["Free Cash Balance", 20000000],
            ["Margin Debit Balance", 0],
            ["Net Asset Value (NAV)", 120000000],
            ["Rehypothecated Collateral", 50000000],
          ],
        },
      ]),
      "rehypo_zero_debit.xlsx",
    );
    const r1 = runPrimeBrokerageMarginAudit({ xlsxModel: rehypoWb });
    expect(r1.overallStatus).toBe("FAIL");
    expect(r1.checks.find((c) => c.id === "PRIME-REHYPO-15C33-CAP")?.status).toBe("FAIL");
    expect(r1.metrics.primeScore).toBeLessThanOrEqual(55);

    // 2. Insolvent / negative NAV fund MUST NOT get false PASS on gross/util/excess gates!
    const insolventWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Prime_Insolvent",
          rows: [
            ["Net Asset Value (NAV)", -20000000],
            ["Long Market Value", 100000000],
            ["Short Market Value", 120000000],
            ["Gross Market Value", 220000000],
            ["Gross Exposure (%)", -1100],
            ["Portfolio Margin Requirement", 15000000],
            ["Margin Utilization (%)", 50],
            ["Excess Liquidity Buffer (%)", 50],
          ],
        },
      ]),
      "insolvent.xlsx",
    );
    const r2 = runPrimeBrokerageMarginAudit({ xlsxModel: insolventWb });
    expect(r2.checks.find((c) => c.id === "PRIME-GROSS-EXP-CAP")?.status).toBe("FAIL");
    expect(r2.checks.find((c) => c.id === "PRIME-MARGIN-UTIL-CAP")?.status).toBe("FAIL");
    expect(r2.checks.find((c) => c.id === "PRIME-EXCESS-BUFFER-FLOOR")?.status).toBe("FAIL");
    expect(r2.metrics.primeScore).toBeLessThanOrEqual(55);

    // 3. TIMS Stress Loss > NAV caught even when marginRequirement is absent!
    const timsWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Prime_TIMS",
          rows: [
            ["Net Asset Value (NAV)", 100000000],
            ["Long Market Value", 200000000],
            ["Short Market Value", 150000000],
            ["TIMS Stress Loss", 140000000],
          ],
        },
      ]),
      "tims_only.xlsx",
    );
    const r3 = runPrimeBrokerageMarginAudit({ xlsxModel: timsWb });
    expect(r3.overallStatus).toBe("FAIL");
    expect(r3.checks.find((c) => c.id === "PRIME-TIMS-SOLVENCY")?.status).toBe("FAIL");
    expect(r3.metrics.primeScore).toBeLessThanOrEqual(55);
  });

  test("RT142-03 + RT142-05 + RT142-07 + RT142-12 + RT142-14: 100% single-prime concentration, case-insensitive merge, Prime-before-Book headers, per-book calls/negatives, long-only books & export round-trip", async () => {
    // 1. 3 books ALL at same Prime Broker (mixed case) + Prime Broker column BEFORE Book column!
    const concWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Prime_SinglePB",
          rows: [
            ["Net Asset Value (NAV)", 200],
            ["Gross Market Value", 400],
            ["Prime Broker", "Book", "Long MV", "Short MV", "Gross MV", "Margin Requirement", "Excess Margin"],
            ["Goldman Sachs PB", "Tech", 120, 80, 200, 40, 20],
            ["goldman sachs pb", "Health", 80, 40, 120, 30, -15], // Negative excess margin -> per-book margin call!
            ["GOLDMAN SACHS PB", "LongOnly", 80, "—", 80, 20, 10], // Zero-dash short = 0!
          ],
        },
      ]),
      "single_pb.xlsx",
    );
    const rep = runPrimeBrokerageMarginAudit({ xlsxModel: concWb });
    expect(rep.checks.find((c) => c.id === "PRIME-BOOK-DUPES")).toBeUndefined(); // Prime Broker did NOT hijack bookName!
    expect(rep.checks.find((c) => c.id === "PRIME-COUNTERPARTY-CONC")?.status).toBe("FAIL");
    expect(rep.metrics.maxSinglePrimeSharePct).toBeCloseTo(100.0, 2);
    expect(rep.checks.some((c) => c.id.startsWith("PRIME-BOOK-CALL-"))).toBe(true);

    // 2. Round-trip idempotency: re-auditing Crossfoot's own exported book schedule must NOT include "Total Multi-Prime Portfolio"!
    const cleanWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Prime_Clean",
          rows: [
            ["Net Asset Value (NAV)", 500000000],
            ["Long Market Value", 600000000],
            ["Short Market Value", 300000000],
            ["Gross Market Value", 900000000],
            ["Portfolio Margin Requirement", 200000000],
            ["Book", "Prime Broker", "Long MV", "Short MV", "Gross MV", "Margin Requirement"],
            ["Tech", "GS PB", 300000000, 150000000, 450000000, 100000000],
            ["Macro", "MS PB", 300000000, 150000000, 450000000, 100000000],
          ],
        },
      ]),
      "clean_pb.xlsx",
    );
    const cleanRep = runPrimeBrokerageMarginAudit({ xlsxModel: cleanWb });
    expect(cleanRep.overallStatus).toBe("PASS");
    const expBytes = exportPrimeBrokerageMarginAuditXlsx(cleanRep);
    const expWb = await parseXlsxBytes(expBytes, "reimport.xlsx");
    const reRep = runPrimeBrokerageMarginAudit({ xlsxModel: expWb });
    expect(reRep.books.length).toBe(2);
    expect(reRep.books.some((b) => /total/i.test(b.bookName))).toBe(false);
  });

  test("RT142-04 + RT142-06 + RT142-10 + RT142-11 + RT142-15 + RT142-16: ($ in thousands) row scale, zero-dash multi-period no stale fallback, HTB Borrow Fee Rate regex, sub-25bps (%) rates & PDF own-table scale", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Prime_Scale_Rates",
          rows: [
            ["Prime Summary ($ in millions)", "", ""],
            ["Metric", "FY2025", "FY2026"],
            ["Net Asset Value (NAV)", 400, 500],
            ["Long Market Value", 500, 600],
            ["Short Market Value ($ in thousands)", 300000, 400000], // $400M, NOT $400B!
            ["Margin Debit Balance", 200, "—"], // Paid down to $0 in FY2026 -> MUST NOT fall back to FY2025 $200M!
            ["Margin Debit Financing Rate (%)", 0.2, 0.2], // 20 bps labeled (%) -> stays 0.20%, NOT 20%!
            ["HTB Short Market Value", 50, 60],
            ["HTB Borrow Fee Rate (%)", 8.0, 8.5], // Matches htbFeeRatePct!
            ["HTB Stock Loan Fees", 4.0, 5.1],
          ],
        },
      ]),
      "scale_rates.xlsx",
    );
    const rep = runPrimeBrokerageMarginAudit({ xlsxModel: wb });
    expect(rep.metrics.shortMarketValue).toBeCloseTo(400e6, -3);
    expect(rep.metrics.marginDebit).toBe(0);
    expect(rep.metrics.debitFinancingRatePct).toBeCloseTo(0.2, 3);
    expect(rep.metrics.htbFeeRatePct).toBeCloseTo(8.5, 2);
    expect(rep.checks.find((c) => c.id === "PRIME-HTB-COST-PROOF")?.status).toBe("PASS");

    // RT142-16: PDF table 2 with own bannerScale = 1,000n must NOT inherit docScale = 1,000,000n from table 1!
    const pdf: PdfExtractionResult = {
      fileName: "mixed_scale_pb.pdf",
      sha256Hex: "4".repeat(64),
      pageCount: 2,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      allNumericCells: [],
      warnings: [],
      tables: [
        {
          id: "T1",
          page: 1,
          title: "Summary ($ in millions)",
          bannerScale: 1_000_000n,
          bannerText: "($ in millions)",
          headers: ["FY2026"],
          rows: [
            {
              rowIndex: 0,
              label: "Net Asset Value (NAV)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                {
                  id: "c1",
                  page: 1,
                  rowIndex: 0,
                  colIndex: 0,
                  rowLabel: "Net Asset Value (NAV)",
                  colHeader: "FY2026",
                  rawText: "200",
                  parsed: parseFinancialNumber("200", { bannerScale: 1_000_000n })!,
                  bbox: { page: 1, x: 0, y: 0, w: 40, h: 10, pageWidth: 612, pageHeight: 792 },
                  appliedScale: 1_000_000n,
                  scaleSource: "banner",
                  isSubtotal: false,
                  isTotal: false,
                  underlineKind: "none",
                  extractionConfidence: "EXACT",
                },
              ],
            },
          ],
        },
        {
          id: "T2",
          page: 2,
          title: "Margin Detail ($ in thousands)",
          bannerScale: 1_000n,
          bannerText: "($ in thousands)",
          headers: ["FY2026"],
          rows: [
            {
              rowIndex: 0,
              label: "Portfolio Margin Requirement",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                {
                  id: "c2",
                  page: 2,
                  rowIndex: 0,
                  colIndex: 0,
                  rowLabel: "Portfolio Margin Requirement",
                  colHeader: "FY2026",
                  rawText: "90,000",
                  parsed: parseFinancialNumber("90,000")!,
                  bbox: { page: 2, x: 0, y: 0, w: 40, h: 10, pageWidth: 612, pageHeight: 792 },
                  appliedScale: 1n,
                  scaleSource: "none",
                  isSubtotal: false,
                  isTotal: false,
                  underlineKind: "none",
                  extractionConfidence: "EXACT",
                },
              ],
            },
            {
              rowIndex: 1,
              label: "Excess Margin",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                {
                  id: "c3",
                  page: 2,
                  rowIndex: 1,
                  colIndex: 0,
                  rowLabel: "Excess Margin",
                  colHeader: "FY2026",
                  rawText: "110,000",
                  parsed: parseFinancialNumber("110,000")!,
                  bbox: { page: 2, x: 0, y: 0, w: 40, h: 10, pageWidth: 612, pageHeight: 792 },
                  appliedScale: 1n,
                  scaleSource: "none",
                  isSubtotal: false,
                  isTotal: false,
                  underlineKind: "none",
                  extractionConfidence: "EXACT",
                },
              ],
            },
          ],
        },
      ],
      narrativeClaims: [],
    };
    const pdfRep = runPrimeBrokerageMarginAudit({ pdfModel: pdf });
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.metrics.marginRequirement).toBeCloseTo(90e6, -3); // $90M, NOT $90B!
  });

  test("RT142-08 + RT142-09 + RT142-18: All 10 v15.2.0 *_ADD handlers propagate matrixErrors, unwrap 1x1 matrix/range & return #VALUE! (never UNSUPPORTED) on multi-cell ranges", () => {
    const grid = new Map<string, number | string | boolean | null>([
      ["A1", 2.5],
      ["B1", 10],
      ["C1", 105],
      ["D1", 0.25],
      ["E1", 46188], // 2026-06-15
    ]);
    const colLetter = (c: number) => String.fromCharCode(64 + c);
    const ctx: EvalContext = {
      currentSheet: "Sheet1",
      getCellValue: (_s, col, row) => ({ status: "OK", value: grid.get(`${colLetter(col)}${row}`) ?? null }),
      getSheetIndex: (s) => (s.toLowerCase() === "sheet1" ? 1 : undefined),
    };

    // matrixErrors propagation before matrix rejection
    expect(evaluateFormula("=ROUNDBANK_ADD(3.24,HSTACK(1,1/0))", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula('=OPT_BS_ADD(HSTACK(105,1/0),0.25,0.04,0,1,100,"c")', ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula('=OPT_BS_GREEKS_ADD(105,0.25,0.04,0,1,100,"c",HSTACK("d",1/0))', ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });

    // 1x1 matrix & 1x1 range unwrap
    expect(evaluateFormula("=ROUNDBANK_ADD(HSTACK(2.5),0)", ctx)).toEqual({ status: "OK", value: 2 });
    expect(evaluateFormula("=ROUNDBANK_ADD(A1:A1,0)", ctx)).toEqual({ status: "OK", value: 2 });
    expect(evaluateFormula("=PERMUTA_ADD(B1:B1,2)", ctx)).toEqual({ status: "OK", value: 100 });
    expect(evaluateFormula("=USDOLLAR_ADD(B1:B1,2)", ctx)).toEqual({ status: "OK", value: "$10.00" });
    expect(evaluateFormula("=WEEKNUM_OOO_ADD(E1:E1,2)", ctx)).toEqual({ status: "OK", value: 25 });
    const bs1x1 = evaluateFormula('=OPT_BS_ADD(C1:C1,HSTACK(0.25),0.04,0,1,100,HSTACK("c"))', ctx);
    expect(bs1x1.status).toBe("OK");
    expect(Number(bs1x1.value)).toBeCloseTo(15.0823147, 5);

    // Multi-cell ranges return #VALUE!, NEVER UNSUPPORTED!
    expect(evaluateFormula("=ROUNDBANK_ADD(2.5,A1:B1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=G_DURATION_ADD(0.04,A1:B1,1500)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=WEEKNUM_OOO_ADD(A1:B1,2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=USDOLLAR_ADD(A1:B1,2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=PERMUTA_ADD(A1:B1,2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=CEILING.XCL_ADD(A1:B1,5)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=FLOOR.XCL_ADD(A1:B1,5)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=B_ADD(A1:B1,0.4,2,4)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });
});
