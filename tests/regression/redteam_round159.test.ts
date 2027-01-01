import { describe, expect, test } from "bun:test";
import {
  parseFinancialNumber,
  runAutoConsumerAbsAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("Red-Team Round 159 Regressions (Crossfoot v16.9.0 — Auto/Consumer ABS & 1,820 Canonical Functions)", () => {
  test("RT159-01 & RT159-02: Undercollateralized/insolvent pools, negative poolBalance, and zero-CNL fabricated 99x coverage all FAIL", async () => {
    const insolventWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Auto_ABS_Summary",
          rows: [
            ["Auto Loan ABS 2026-X ($M)", "Closing"],
            ["Securitized Receivables Pool Balance ($M)", 1000],
            ["Senior Class A Notes Balance ($M)", 950],
            ["Subordinate Class B-C Notes Balance ($M)", 150],
            ["Total Offered ABS Notes Balance ($M)", 1100], // > 1000 insolvent!
            ["Overcollateralization (%)", 4.0], // Fabricated OC% with OC$ omitted!
            ["Cash Reserve Account Balance ($M)", 10],
            ["Cash Reserve Account (%)", 1.0],
            ["Senior Subordination (%)", 15.0],
            ["Total Senior Hard Credit Enhancement (%)", 20.0],
          ],
        },
      ]),
      "insolvent_abs.xlsx",
    );
    const insRep = runAutoConsumerAbsAudit(insolventWb);
    expect(insRep.overallStatus).toBe("FAIL");
    expect(insRep.checks.find((c) => c.id === "ABS-SOLVENCY-POOL-COVERAGE")?.status).toBe("FAIL");
    expect(insRep.checks.find((c) => c.id === "ABS-OC-PCT-PROOF")?.status).toBe("FAIL");

    const negPoolWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Auto_ABS_Summary",
          rows: [
            ["Auto Loan ABS ($M)", "Closing"],
            ["Securitized Receivables Pool Balance ($M)", -1000],
            ["Total Offered ABS Notes Balance ($M)", 960],
            ["Overcollateralization (%)", 4.0],
            ["Total Senior Hard Credit Enhancement (%)", 13.0],
            ["Weighted Average Borrower FICO", 740],
          ],
        },
      ]),
      "neg_pool.xlsx",
    );
    const negRep = runAutoConsumerAbsAudit(negPoolWb);
    expect(negRep.overallStatus).toBe("FAIL");
    expect(negRep.checks.find((c) => c.id === "ABS-POOL-BALANCE-POS")?.status).toBe("FAIL");
    expect(negRep.checks.find((c) => c.id === "ABS-OC-PCT-PROOF")?.status).toBe("FAIL");

    // RT159-02: Zero CNL with fabricated 99x coverage fails proof
    const zeroCnlWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Auto_ABS_Summary",
          rows: [
            ["Auto Loan ABS ($M)", "Closing"],
            ["Securitized Receivables Pool Balance ($M)", 1000],
            ["Total Offered ABS Notes Balance ($M)", 960],
            ["Total Senior Hard Credit Enhancement (%)", 13.0],
            ["Cumulative Net Loss (%)", 0.0],
            ["Hard CE Loss Coverage Multiple (x)", 99.0],
            ["Weighted Average Borrower FICO", 740],
          ],
        },
      ]),
      "zero_cnl.xlsx",
    );
    const zeroCnlRep = runAutoConsumerAbsAudit(zeroCnlWb);
    expect(zeroCnlRep.overallStatus).toBe("FAIL");
    expect(zeroCnlRep.checks.find((c) => c.id === "ABS-LOSS-COVERAGE-PROOF")?.status).toBe("FAIL");
  });

  test("RT159-03, RT159-04 & RT159-10: Sibling Tranche_Schedule & PDF Offered Notes scanned; WAL/CE/Sub/Class-A/multi-table/blank-row/'Senior Class'/Advance-Rate hardened", async () => {
    const siblingWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Auto_ABS_Summary",
          rows: [
            ["Auto Loan ABS ($M)", "Closing"],
            ["Securitized Receivables Pool Balance ($M)", 1000],
            ["Senior Class A Notes Balance ($M)", 880],
            ["Subordinate Class B-C Notes Balance ($M)", 80],
            ["Total Offered ABS Notes Balance ($M)", 960],
          ],
        },
        {
          name: "Tranche_Schedule",
          rows: [
            ["Tranche Class", "Principal Balance ($M)", "Coupon (%)", "Advance Rate (%)", "WAL (yrs)", "Subordination (%)", "Total Hard CE (%)"],
            ["Senior Class", 950, 4.75, 92.0, -2.5, 8.0, 2.0], // Negative WAL, CE < Sub, Class A mismatch vs 880, Coupon must be 4.75 not 92!
            [],
            ["Class B", 10, 5.5, 96.0, 0.0, 0.0, -5.0], // Blank row above shouldn't truncate; WAL=0 & CE=-5 FAIL!
          ],
        },
      ]),
      "sibling_tranches.xlsx",
    );
    const rep = runAutoConsumerAbsAudit(siblingWb);
    expect(rep.tranches.length).toBe(2);
    expect(rep.tranches[0]!.trancheName).toBe("Senior Class");
    expect(rep.tranches[0]!.couponPct).toBeCloseTo(4.75, 2);
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.id.endsWith("-WAL") && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.id.endsWith("-CE-SUB") && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.id.endsWith("-CE") && c.status === "FAIL")).toBe(true);
    expect(rep.checks.find((c) => c.id === "ABS-SCHED-HEADLINE-CLASS-A")?.status).toBe("FAIL");

    // Multi-table PDF with Page 2 Offered Notes Summary
    const mkPdfCell = (rawText: string, colIndex: number) => ({
      id: `c-${colIndex}-${rawText}`,
      page: 1,
      rowIndex: 0,
      colIndex,
      rowLabel: "",
      colHeader: "",
      rawText,
      parsed: parseFinancialNumber(rawText)!,
      bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
      appliedScale: 1n,
      scaleSource: "none" as const,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      extractionConfidence: "EXACT" as const,
    });
    const pdfModel: PdfExtractionResult = {
      fileName: "auto_abs_presale.pdf",
      sha256Hex: "pdf123",
      pageCount: 2,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      warnings: [],
      narrativeClaims: [],
      allNumericCells: [],
      tables: [
        {
          id: "t1",
          page: 1,
          title: "Auto Loan ABS Summary",
          bannerScale: 1_000_000n,
          bannerText: "($ in millions)",
          headers: ["Closing"],
          rows: [
            { rowIndex: 0, label: "Securitized Receivables Pool Balance ($M)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkPdfCell("1000", 0)] },
            { rowIndex: 1, label: "Total Offered ABS Notes Balance ($M)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkPdfCell("960", 0)] },
            { rowIndex: 2, label: "Weighted Average Borrower FICO", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkPdfCell("740", 0)] },
          ],
        },
        {
          id: "t2",
          page: 2,
          title: "Offered Notes Summary",
          bannerScale: 1_000_000n,
          bannerText: "($ in millions)",
          headers: ["Principal Balance ($M)", "Coupon (%)", "Subordination (%)", "Total Hard CE (%)"],
          rows: [
            { rowIndex: 0, label: "Class A-1", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkPdfCell("480", 0), mkPdfCell("4.8%", 1), mkPdfCell("8.0%", 2), mkPdfCell("13.0%", 3)] },
            { rowIndex: 1, label: "Class A-1", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkPdfCell("480", 0), mkPdfCell("4.8%", 1), mkPdfCell("8.0%", 2), mkPdfCell("13.0%", 3)] },
          ],
        },
      ],
    };
    const pdfRep = runAutoConsumerAbsAudit({ pdfModel });
    expect(pdfRep.tranches.length).toBe(2);
    expect(pdfRep.checks.some((c) => c.id.startsWith("ABS-SCHED-DUP-TRANCHE-") && c.status === "FAIL")).toBe(true);
  });

  test("RT159-05, RT159-06, RT159-07, RT159-08 & RT159-09: Negative CE/Spread components, CMBS/RMBS/Credit-Card rejection, decimal % & raw ($) scale isolation", async () => {
    // RT159-05: Negative Sub (-5%) & negative Servicing (-2%) FAIL; omitted Reserve with unexplained CE gap FAILs
    const negCompWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Auto_ABS",
          rows: [
            ["Auto Loan ABS ($M)", "Closing"],
            ["Securitized Receivables Pool Balance ($M)", 1000],
            ["Senior Subordination (%)", -5.0],
            ["Overcollateralization (%)", 15.0],
            ["Cash Reserve Account (%)", 3.0],
            ["Total Senior Hard Credit Enhancement (%)", 13.0],
            ["Pool WAC (%)", 7.0],
            ["Weighted Avg ABS Note Coupon (%)", 6.0],
            ["Annual Servicing Fee Rate (%)", -2.0],
            ["Annual Excess Spread (%)", 3.0],
          ],
        },
      ]),
      "neg_comp.xlsx",
    );
    const negCompRep = runAutoConsumerAbsAudit(negCompWb);
    expect(negCompRep.checks.find((c) => c.id === "ABS-HARD-CE-BRIDGE")?.status).toBe("FAIL");
    expect(negCompRep.checks.find((c) => c.id === "ABS-EXCESS-SPREAD-PROOF")?.status).toBe("FAIL");

    // RT159-06: CMBS, RMBS & Retail Credit Card portfolios rejected as INCOMPLETE
    for (const [name, sheetName, title] of [
      ["cmbs.xlsx", "CMBS_Pool", "CMBS Conduit 2026-C1 Summary ($M)"],
      ["rmbs.xlsx", "Loan_Tape", "Prime RMBS Trust 2026-1 ($M)"],
      ["card.xlsx", "Consumer_Portfolio", "Retail Credit Card Portfolio ($M)"],
    ] as const) {
      const wb = await parseXlsxBytes(
        buildCleanXlsxBytes([
          {
            name: sheetName,
            rows: [
              [title, "Q1 2026"],
              ["Securitized Pool Balance ($M)", 1000],
              ["Weighted Average FICO", 740],
              ["60+ Day Delinquency Rate (%)", 1.5],
              ["Cumulative Net Loss (%)", 0.5],
            ],
          },
        ]),
        name,
      );
      expect(runAutoConsumerAbsAudit(wb).overallStatus).toBe("INCOMPLETE");
    }

    // RT159-08 & RT159-09: Unformatted decimal percentages (0.13, 0.04, 0.034, 0.018) + raw ($) cell not double-scaled by row-2 ($M) + dollar row not colliding with % rules
    const decWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Auto_ABS_Summary",
          rows: [
            ["Auto Loan ABS Summary", "Closing"],
            ["Securitized Receivables Pool Balance ($M)", 1000],
            ["Cash Reserve Account ($)", 10_000_000], // Raw dollars!
            ["Subordination Amount ($M)", 80], // Dollar row must NOT match subordinationPct!
            ["Overcollateralization (%)", 0.04],
            ["Total Senior Hard Credit Enhancement (%)", 0.13],
            ["Annual Excess Spread (%)", 0.034],
            ["Cumulative Net Loss (%)", 0.018],
          ],
        },
      ]),
      "dec_and_raw.xlsx",
    );
    const decRep = runAutoConsumerAbsAudit(decWb);
    expect(decRep.metrics.poolBalance).toBeCloseTo(1_000_000_000, 0);
    expect(decRep.metrics.reserveAccountAmount).toBeCloseTo(10_000_000, 0);
    expect(decRep.metrics.subordinationPct).toBeUndefined();
    expect(decRep.metrics.overcollateralizationPct).toBeCloseTo(4.0, 2);
    expect(decRep.metrics.totalCreditEnhancementPct).toBeCloseTo(13.0, 2);
    expect(decRep.metrics.excessSpreadPct).toBeCloseTo(3.4, 2);
    expect(decRep.metrics.cumulativeNetLossPct).toBeCloseTo(1.8, 2);
  });

  test("RT159-11: COM.MICROSOFT.DECIMAL handles numeric inputs >= 1e11 cleanly without scientific notation #NUM!", () => {
    const ctx: EvalContext = {
      currentSheet: "Model",
      getCellValue: () => ({ status: "OK", value: 0 }),
    };
    expect(evaluateFormula("=COM.MICROSOFT.DECIMAL(100000000000,10)", ctx)).toEqual({ status: "OK", value: 100000000000 });
    expect(evaluateFormula("=COM.MICROSOFT.DECIMAL(100000000000,16)", ctx)).toEqual({ status: "OK", value: 17592186044416 });
  });
});
