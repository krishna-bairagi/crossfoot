import { describe, expect, test } from "bun:test";
import {
  detectRowScaleOverride,
  runCreditCardMasterTrustAudit,
  runCreditCardMasterTrustAuditFromPdf,
  type PdfExtractionResult,
  type PdfNumericCell,
} from "../../packages/core/src/index.ts";
import { buildCleanXlsxBytes, evaluateFormula, parseXlsxBytes } from "../../packages/xlsx/src/index.ts";

function mkPdfCell(
  colIndex: number,
  colHeader: string,
  rowLabel: string,
  rawText: string,
  valueMicro: bigint,
  opts: {
    scaleSource?: PdfNumericCell["scaleSource"];
    appliedScale?: bigint;
    scaleMultiplier?: bigint;
    isPercent?: boolean;
  } = {},
): PdfNumericCell {
  return {
    id: `c_${colIndex}_${rawText}`,
    page: 1,
    rowIndex: 0,
    colIndex,
    rowLabel,
    colHeader,
    rawText,
    parsed: {
      raw: rawText,
      valueMicro,
      displayedValueMicro: valueMicro,
      unitStepMicro: 10_000n,
      displayedDecimals: 2,
      scaleMultiplier: opts.scaleMultiplier ?? 1n,
      isNegativeParen: false,
      isPercent: opts.isPercent ?? rawText.includes("%"),
      isBps: false,
      isZeroDash: false,
      localeUsed: "US",
      interval: { lo: valueMicro, hi: valueMicro, loInclusive: true, hiInclusive: true },
    },
    bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
    appliedScale: opts.appliedScale ?? 1n,
    scaleSource: opts.scaleSource ?? "none",
    isSubtotal: false,
    isTotal: false,
    underlineKind: "none",
    extractionConfidence: "EXACT",
  };
}

describe("Red-Team Round 163 Regression Suite (v17.3.0 Credit-Card Master Trust ABS & 1,860 Fns — RT163-01..RT163-13)", () => {
  test("RT163-01 & RT163-05: PDF tranche parser aligns by colIndex/colHeader, extracts Class/Rating from row label, and honors column/row ($M) scale when bannerScale === 1", () => {
    const pdf: PdfExtractionResult = {
      fileName: "comet_master_trust.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      narrativeClaims: [],
      allNumericCells: [],
      warnings: [],
      tables: [
        {
          id: "p1_t1",
          page: 1,
          title: "COMET Credit Card Master Trust Summary",
          bannerScale: 1n,
          headers: ["Metric", "Value ($M)"],
          rows: [
            {
              rowIndex: 0,
              label: "Principal Receivables ($M)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [mkPdfCell(1, "Value ($M)", "Principal Receivables ($M)", "1,000", 1_000_000_000n)],
            },
            {
              rowIndex: 1,
              label: "Total Invested Notes ($M)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [mkPdfCell(1, "Value ($M)", "Total Invested Notes ($M)", "900", 900_000_000n)],
            },
            {
              rowIndex: 2,
              label: "Seller's Interest ($M)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [mkPdfCell(1, "Value ($M)", "Seller's Interest ($M)", "100", 100_000_000n)],
            },
            {
              rowIndex: 3,
              label: "Monthly Payment Rate (MPR)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [mkPdfCell(1, "Value ($M)", "Monthly Payment Rate (MPR)", "24.5%", 24_500_000n, { isPercent: true })],
            },
          ],
        },
        {
          id: "p1_t2",
          page: 1,
          title: "Master Trust Note Schedule",
          bannerScale: 1n,
          headers: ["Series / Tranche", "Class", "Rating", "Invested Balance ($M)", "Coupon (%)", "Subordination (%)"],
          rows: [
            {
              rowIndex: 0,
              label: "Series 2024-1 Class A AAA",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mkPdfCell(3, "Invested Balance ($M)", "Series 2024-1 Class A AAA", "700", 700_000_000n),
                mkPdfCell(4, "Coupon (%)", "Series 2024-1 Class A AAA", "4.80%", 4_800_000n, { isPercent: true }),
                mkPdfCell(5, "Subordination (%)", "Series 2024-1 Class A AAA", "22.22%", 22_220_000n, { isPercent: true }),
              ],
            },
            {
              rowIndex: 1,
              label: "Series 2024-2 Class B A",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mkPdfCell(3, "Invested Balance ($M)", "Series 2024-2 Class B A", "200", 200_000_000n),
                mkPdfCell(4, "Coupon (%)", "Series 2024-2 Class B A", "5.50%", 5_500_000n, { isPercent: true }),
                mkPdfCell(5, "Subordination (%)", "Series 2024-2 Class B A", "0.00%", 0n, { isPercent: true }),
              ],
            },
          ],
        },
      ],
    };

    const rep = runCreditCardMasterTrustAuditFromPdf(pdf);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.principalReceivables).toBe(1_000_000_000);
    expect(rep.metrics.sellersInterestAmount).toBe(100_000_000);
    expect(rep.tranches.length).toBe(2);
    expect(rep.tranches[0]!.trancheClass).toBe("Class A");
    expect(rep.tranches[0]!.rating).toBe("AAA");
    expect(rep.tranches[0]!.investedBalance).toBe(700_000_000);
    expect(rep.tranches[0]!.couponPct).toBeCloseTo(4.8, 2);
    expect(rep.tranches[0]!.subordinationPct).toBeCloseTo(22.22, 2);
    expect(rep.metrics.scheduleTotalInvested).toBe(900_000_000);
  });

  test("RT163-02: Percent rows ('Seller's Interest (%)', 'Seller's Interest Share', 'Subordinated Notes (%)') never misclassify as MONEY", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Card Master Trust",
        rows: [
          ["Chase Master Trust", "($M)"],
          ["Principal Receivables ($M)", 1000],
          ["Total Invested Notes ($M)", 900],
          ["Seller's Interest (%)", "10.0%"],
          ["Seller's Interest Share", "10.0%"],
          ["Seller's Interest ($M)", 100],
          ["Subordinated Notes (%)", 20],
          ["Total Trust Receivables (%)", 100],
          ["Monthly Payment Rate (MPR) (%)", 24.0],
        ],
      },
    ]);
    const rep = runCreditCardMasterTrustAudit(await parseXlsxBytes(bytes, "rt163_02.xlsx"));
    expect(rep.metrics.sellersInterestAmount).toBe(100_000_000);
    expect(rep.metrics.sellersInterestPct).toBeCloseTo(10.0, 2);
    expect(rep.metrics.subordinateNotesAmount).toBeUndefined();
    expect(rep.metrics.totalTrustReceivables).toBeUndefined();
    expect(rep.overallStatus).toBe("PASS");
  });

  test("RT163-03: detectRowScaleOverride never strips $M PDF banner from dollar Base Rate Loans/Interest/Facility, Delinquency dollars, or Portfolio Yield ($M)", () => {
    expect(detectRowScaleOverride("Base Rate Loans ($M)")).toBeUndefined();
    expect(detectRowScaleOverride("Base Rate Interest Expense")).toBeUndefined();
    expect(detectRowScaleOverride("Base Rate Facility ($MM)")).toBeUndefined();
    expect(detectRowScaleOverride("30+ Day Delinquencies")).toBeUndefined();
    expect(detectRowScaleOverride("60+ Day Delinquencies")).toBeUndefined();
    expect(detectRowScaleOverride("Portfolio Yield ($M)")).toBeUndefined();
    expect(detectRowScaleOverride("Total System Units ($M)")).toBeUndefined();
    // Genuine rates & counts stay unscaled at 1n
    expect(detectRowScaleOverride("Monthly Payment Rate (MPR)")).toBe(1n);
    expect(detectRowScaleOverride("60+ Day Delinquency (%)")).toBe(1n);
    expect(detectRowScaleOverride("Master Trust Base Rate")).toBe(1n);
    expect(detectRowScaleOverride("Total System Units")).toBe(1n);
  });

  test("RT163-04: Bare footnote (B)/(M)/(K) and (USD) in tranche names do not corrupt scale; ($ in millions) scales properly", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Card Master Trust",
        rows: [
          ["Citi Card Master Trust"],
          ["Principal Receivables ($ in millions)", 1000],
          ["Total Invested Notes ($ in millions)", 900],
          ["Seller's Interest ($ in millions)", 100],
          ["Monthly Payment Rate (%)", 25.0],
          [],
          ["Series / Tranche", "Class", "Invested Balance ($M)", "Coupon (%)"],
          ["Series 2024-1 Class A (USD)", "Class A", 700, 5.0],
          ["Series 2024-2 Class B (B)", "Class B", 200, 6.0],
        ],
      },
    ]);
    const rep = runCreditCardMasterTrustAudit(await parseXlsxBytes(bytes, "rt163_04.xlsx"));
    expect(rep.metrics.principalReceivables).toBe(1_000_000_000);
    expect(rep.metrics.totalInvestedNotes).toBe(900_000_000);
    expect(rep.tranches[0]!.investedBalance).toBe(700_000_000);
    expect(rep.tranches[1]!.investedBalance).toBe(200_000_000);
    expect(rep.overallStatus).toBe("PASS");
  });

  test("RT163-06: Auto ABS / ABL with Base Rate & Dilution cannot bypass disqualifier without explicit CCABS anchor", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Auto Loan ABS Securitization",
        rows: [
          ["Auto Loan ABS Securitization", "($M)"],
          ["Weighted Average FICO", 740],
          ["Cumulative Net Loss (CNL) (%)", 1.5],
          ["Overcollateralization Ratio (%)", 105],
          ["Base Rate (%)", 6.0],
          ["Gross Charge-Off Rate (%)", 3.0],
          ["Net Charge-Off Rate (%)", 1.8],
          ["Current Excess Spread (%)", 4.2],
          ["Portfolio Yield (%)", 12.0],
        ],
      },
    ]);
    const rep = runCreditCardMasterTrustAudit(await parseXlsxBytes(bytes, "rt163_06.xlsx"));
    expect(rep.overallStatus).toBe("INCOMPLETE");
    expect(rep.checks.length).toBe(0);
  });

  test("RT163-07: Parenthesized percent negatives '(-0.5%)'/'(0.5%)', unformatted 0.85 DQ, malformed '(1)(2)', and MONEY skipping % columns", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Card Master Trust",
        rows: [
          ["Master Trust Stress", "($M)", ""],
          ["Principal Receivables ($M)", 1000, ""],
          ["Total Invested Notes ($M)", 900, ""],
          ["Seller's Interest", "10.0%", 100],
          ["Current Excess Spread", "(-0.5%)", ""],
          ["3-Month Rolling Excess Spread", "(0.5%)", ""],
          ["60+ Day Delinquency", 0.85, ""],
          ["Dilution Rate", "(1)(2)", ""],
          ["Monthly Payment Rate (MPR)", 25.0, ""],
        ],
      },
    ]);
    const rep = runCreditCardMasterTrustAudit(await parseXlsxBytes(bytes, "rt163_07.xlsx"));
    expect(rep.metrics.sellersInterestAmount).toBe(100_000_000);
    expect(rep.metrics.currentExcessSpreadPct).toBeCloseTo(-0.5, 4);
    expect(rep.metrics.threeMonthExcessSpreadPct).toBeCloseTo(-0.5, 4);
    expect(rep.metrics.delinquency60PlusPct).toBeCloseTo(0.85, 4);
    expect(rep.metrics.dilutionRatePct).toBeUndefined();
    expect(rep.checks.find((c) => /60\+ Day Delinquency Ceiling/i.test(c.title))!.status).toBe("PASS");
    expect(rep.checks.find((c) => /Early Amortization/i.test(c.title))!.status).toBe("FAIL");
  });

  test("RT163-08 & RT163-10: 'Cash Collateral Reserve (%)' & 'Reserve Fund ($M)' match; negative Subordination & negative tranche balance fail properly without corrupting weighted coupon", async () => {
    const cleanResBytes = buildCleanXlsxBytes([
      {
        name: "Card Master Trust",
        rows: [
          ["Master Trust CE", "($M)"],
          ["Principal Receivables ($M)", 1000],
          ["Total Invested Notes ($M)", 900],
          ["Class A Invested Amount ($M)", 720],
          ["Subordinate Notes ($M)", 180],
          ["Class A Subordination (%)", 20.0],
          ["Reserve Fund ($M)", 27],
          ["Cash Collateral Reserve (%)", 3.0],
          ["Class A Total Credit Enhancement (%)", 23.0],
          ["Seller's Interest ($M)", 100],
          ["Monthly Payment Rate (%)", 25.0],
        ],
      },
    ]);
    const cleanRep = runCreditCardMasterTrustAudit(await parseXlsxBytes(cleanResBytes, "rt163_08.xlsx"));
    expect(cleanRep.overallStatus).toBe("PASS");
    expect(cleanRep.metrics.cashCollateralReserveAmount).toBe(27_000_000);
    expect(cleanRep.metrics.cashCollateralReservePct).toBeCloseTo(3.0, 2);

    const negBytes = buildCleanXlsxBytes([
      {
        name: "Card Master Trust",
        rows: [
          ["Master Trust Neg", "($M)"],
          ["Principal Receivables ($M)", 1000],
          ["Total Invested Notes ($M)", 900],
          ["Subordinate Notes ($M)", -90],
          ["Class A Subordination (%)", -10],
          ["Seller's Interest ($M)", 100],
          ["Monthly Payment Rate (%)", 25.0],
          [],
          ["Series / Tranche", "Class", "Invested Balance ($M)", "Coupon (%)"],
          ["Series A1", "Class A", 1000, 5.0],
          ["Series B1", "Class B", -100, 10.0],
        ],
      },
    ]);
    const negRep = runCreditCardMasterTrustAudit(await parseXlsxBytes(negBytes, "rt163_10.xlsx"));
    expect(negRep.checks.find((c) => /Class A Subordination %/i.test(c.title))!.status).toBe("FAIL");
    expect(negRep.metrics.scheduleWeightedCouponPct).toBeCloseTo(5.0, 4);
  });

  test("RT163-09: Dodd-Frank Reg RR 5.0% Seller's Interest floor uses statutory Total Invested Notes denominator (17 CFR §246.5)", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Card Master Trust",
        rows: [
          ["Reg RR Boundary Trust", "($M)"],
          ["Principal Receivables ($M)", 1000],
          ["Total Invested Notes ($M)", 952],
          ["Seller's Interest ($M)", 48],
          ["Monthly Payment Rate (%)", 22.0],
        ],
      },
    ]);
    const rep = runCreditCardMasterTrustAudit(await parseXlsxBytes(bytes, "rt163_09.xlsx"));
    const regRr = rep.checks.find((c) => /Reg RR/i.test(c.title))!;
    // 48 / 952 = 5.042% >= 5.0% (WATCH within 150 bps buffer, NEVER a false FAIL!)
    expect(regRr.status).toBe("WARN");
    expect(regRr.actualValue).toBeCloseTo((48 / 952) * 100, 2);
    expect(regRr.detail).toContain("Investor Interest");
  });

  test("RT163-11: detectTrancheHeaderCols rejects Excess Spread / Portfolio Yield summary tables as tranche schedules", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Card Master Trust",
        rows: [
          ["COMET Summary", "($M)", ""],
          ["Trust Series", "Principal Balance ($M)", "Excess Spread (%)"],
          ["COMET 2024", 900, 9.0],
          [],
          ["Principal Receivables ($M)", 1000, ""],
          ["Total Invested Notes ($M)", 900, ""],
          ["Seller's Interest ($M)", 100, ""],
          ["Monthly Payment Rate (%)", 24.0, ""],
        ],
      },
    ]);
    const rep = runCreditCardMasterTrustAudit(await parseXlsxBytes(bytes, "rt163_11.xlsx"));
    expect(rep.tranches.length).toBe(0);
    expect(rep.overallStatus).toBe("PASS");
  });

  test("RT163-12: COM.MICROSOFT.BINOM.DIST.RANGE handles exact O(1) p=0 and p=1 boundaries for n > 100,000", () => {
    const ctx = { currentSheet: "Sheet1", getCellValue: () => ({ status: "OK" as const, value: 0 }) };
    expect(evaluateFormula("=COM.MICROSOFT.BINOM.DIST.RANGE(1000000,0,0,5)", ctx)).toEqual({ status: "OK", value: 1 });
    expect(evaluateFormula("=COM.MICROSOFT.BINOM.DIST.RANGE(1000000,0,1,5)", ctx)).toEqual({ status: "OK", value: 0 });
    expect(evaluateFormula("=COM.MICROSOFT.BINOM.DIST.RANGE(1000000,1,1000000,1000000)", ctx)).toEqual({ status: "OK", value: 1 });
    expect(evaluateFormula("=COM.MICROSOFT.BINOM.DIST.RANGE(1000000,1,0,999999)", ctx)).toEqual({ status: "OK", value: 0 });
  });
});
