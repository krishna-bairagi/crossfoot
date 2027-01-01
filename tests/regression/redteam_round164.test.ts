import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { tmpdir } from "node:os";
import {
  detectRowScaleOverride,
  runStudentLoanAbsAudit,
  runStudentLoanAbsAuditFromPdf,
  type PdfExtractionResult,
  type PdfNumericCell,
} from "../../packages/core/src/index.ts";
import { buildCleanXlsxBytes, evaluateFormula, parseXlsxBytes } from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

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
    currency?: string;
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
      currency: opts.currency,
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

describe("Red-Team Round 164 Regression Suite (v17.4.0 Student-Loan ABS & 1,870 Fns — RT164-01..RT164-15)", () => {
  test("RT164-01: Unformatted decimal-ratio convention scales Forbearance (0.20 -> 20%), Cum Default (0.18 -> 18%), WAC (0.062 -> 6.2%) & status buckets consistently", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "FFELP Student Loan Trust",
        rows: [
          ["FFELP Student Loan Trust 2026", "($M)"],
          ["Repayment Status", 0.65],
          ["In-School Status", 0.05],
          ["Grace Period Share", 0.03],
          ["Deferment Status", 0.07],
          ["Forbearance Status", 0.2],
          ["Cumulative Default Rate", 0.18],
          ["Weighted Average Borrower Coupon", 0.062],
          ["Net Asset Yield", 0.065],
        ],
      },
    ]);
    const rep = runStudentLoanAbsAudit(await parseXlsxBytes(bytes, "rt164_01.xlsx"));
    expect(rep.metrics.repaymentPct).toBeCloseTo(65, 2);
    expect(rep.metrics.forbearancePct).toBeCloseTo(20, 2);
    expect(rep.metrics.nonPayingSharePct).toBeCloseTo(35, 2);
    expect(rep.metrics.cumulativeDefaultPct).toBeCloseTo(18, 2);
    expect(rep.metrics.wacPct).toBeCloseTo(6.2, 2);
    expect(rep.checks.find((c) => /Borrower Status Mix/i.test(c.title))!.status).toBe("PASS");
    expect(rep.checks.find((c) => /Forbearance Ceiling/i.test(c.title))!.status).toBe("FAIL");
    expect(rep.checks.find((c) => /Cumulative Default/i.test(c.title))!.status).toBe("FAIL");
  });

  test("RT164-02: 'Capitalized Interest Reserve Account' matches capitalizedInterestBalance without being shadowed by reserveAccountBalance", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "FFELP Trust",
        rows: [
          ["FFELP Student Loan Trust", "($M)"],
          ["Loan Pool Balance ($M)", 970],
          ["Reserve Account Balance ($M)", 20],
          ["Capitalized Interest Reserve Account ($M)", 10],
          ["Total Trust Assets ($M)", 1000],
          ["Total Notes Outstanding ($M)", 960],
          ["Total Parity Ratio (%)", 104.17],
        ],
      },
    ]);
    const rep = runStudentLoanAbsAudit(await parseXlsxBytes(bytes, "rt164_02.xlsx"));
    expect(rep.metrics.reserveAccountBalance).toBe(20_000_000);
    expect(rep.metrics.capitalizedInterestBalance).toBe(10_000_000);
    expect(rep.overallStatus).toBe("PASS");
  });

  test("RT164-03 & RT164-04: PDF KV skips currency columns for PCT, and PDF tranche parser reads classCol/ratingCol & 'Jul 2045' legal final year without matching issuance year", () => {
    const pdf: PdfExtractionResult = {
      fileName: "slm_trust.pdf",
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
          title: "FFELP Student Loan Trust Summary",
          bannerScale: 1_000_000n,
          headers: ["Status", "Balance ($M)", "Share (%)"],
          rows: [
            {
              rowIndex: 0,
              label: "Loan Pool Balance ($M)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [mkPdfCell(1, "Balance ($M)", "Loan Pool Balance ($M)", "$500.0", 500_000_000_000_000n, { currency: "USD", scaleSource: "banner", appliedScale: 1_000_000n })],
            },
            {
              rowIndex: 1,
              label: "Total Notes Outstanding ($M)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [mkPdfCell(1, "Balance ($M)", "Total Notes Outstanding ($M)", "$500.0", 500_000_000_000_000n, { currency: "USD", scaleSource: "banner", appliedScale: 1_000_000n })],
            },
            {
              rowIndex: 2,
              label: "Forbearance (%)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mkPdfCell(1, "Balance ($M)", "Forbearance (%)", "$42.5", 42_500_000n, { currency: "USD" }),
                mkPdfCell(2, "Share (%)", "Forbearance (%)", "8.5%", 8_500_000n, { isPercent: true }),
              ],
            },
            {
              rowIndex: 3,
              label: "FFELP Federal Guarantee (%)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [mkPdfCell(2, "Share (%)", "FFELP Federal Guarantee (%)", "97.5%", 97_500_000n, { isPercent: true })],
            },
          ],
        },
        {
          id: "p1_t2",
          page: 1,
          title: "Tranche Schedule",
          bannerScale: 1n,
          headers: ["Tranche", "Class", "Rating", "Balance", "Coupon", "WAL", "Legal Final"],
          rows: [
            {
              rowIndex: 0,
              label: "Series 2024-A Note 1",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mkPdfCell(1, "Class", "Series 2024-A Note 1", "Class A", 0n),
                mkPdfCell(2, "Rating", "Series 2024-A Note 1", "AAA", 0n),
                mkPdfCell(3, "Balance", "Series 2024-A Note 1", "$500,000,000", 500_000_000_000_000n, { currency: "USD" }),
                mkPdfCell(4, "Coupon", "Series 2024-A Note 1", "5.25%", 5_250_000n, { isPercent: true }),
                mkPdfCell(5, "WAL", "Series 2024-A Note 1", "4.10", 4_100_000n),
                mkPdfCell(6, "Legal Final", "Series 2024-A Note 1", "Jul 2045", 0n),
              ],
            },
          ],
        },
      ],
    };
    const rep = runStudentLoanAbsAuditFromPdf(pdf);
    expect(rep.metrics.forbearancePct).toBeCloseTo(8.5, 2);
    expect(rep.tranches.length).toBe(1);
    expect(rep.tranches[0]!.trancheClass).toBe("Class A");
    expect(rep.tranches[0]!.rating).toBe("AAA");
    expect(rep.tranches[0]!.legalFinalYear).toBe(2045);
  });

  test("RT164-05: Duplicate backup tranche sheet does not double-count, and 'Total Class A' subtotal does not truncate Class B", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Summary",
        rows: [
          ["FFELP Student Loan Trust", "($M)"],
          ["Loan Pool Balance ($M)", 620],
          ["Total Notes Outstanding ($M)", 600],
          ["Senior Class A Notes ($M)", 500],
          ["Subordinate Class B Notes ($M)", 100],
          ["Total Parity Ratio (%)", 103.33],
          [],
          ["Tranche", "Class", "Principal Balance ($M)", "Coupon (%)"],
          ["Class A-1", "Class A", 500, 5.2],
          ["Total Class A", "", 500, ""],
          ["Class B-1", "Class B", 100, 6.4],
        ],
      },
      {
        name: "Notes_Backup",
        rows: [
          ["Tranche", "Class", "Principal Balance ($M)", "Coupon (%)"],
          ["Class A-1", "Class A", 500, 5.2],
          ["Class B-1", "Class B", 100, 6.4],
        ],
      },
    ]);
    const rep = runStudentLoanAbsAudit(await parseXlsxBytes(bytes, "rt164_05.xlsx"));
    expect(rep.tranches.length).toBe(2);
    expect(rep.metrics.scheduleTotalNotes).toBe(600_000_000);
    expect(rep.overallStatus).toBe("PASS");
  });

  test("RT164-06 & RT164-07 & RT164-08: Literal full-dollar & '$255M' & '(in $M)', negative drag rebate/servicing, 'Weighted Avg Note Coupon', Parity Target exclusion & KV N/A stop", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "FFELP Trust ($M)",
        rows: [
          ["FFELP Student Loan Trust"],
          ["Total Parity Ratio Target (%)", 106.0, "", ""],
          ["Loan Pool Balance (in $M)", "$250,000,000", "", ""],
          ["Reserve Account Balance (in $M)", 5, "", ""],
          ["Total Trust Assets", "$255M", "", ""],
          ["Total Notes Outstanding", "N/A", "Total Parity Ratio (%)", 104.08],
          ["Weighted Average Borrower Coupon (%)", 5.5, "", ""],
          ["Special Allowance Payment (SAP) Spread (%)", 1.2, "", ""],
          ["Floor Income Rebate (%)", -0.35, "", ""],
          ["Net Asset Yield (%)", 6.35, "", ""],
          ["Weighted Avg Note Coupon (%)", 5.0, "", ""],
          ["Servicing & Admin Fee Rate (%)", -0.5, "", ""],
          ["Net Excess Spread (%)", 0.85, "", ""],
        ],
      },
    ]);
    const rep = runStudentLoanAbsAudit(await parseXlsxBytes(bytes, "rt164_06_08.xlsx"));
    expect(rep.metrics.loanPoolBalance).toBe(250_000_000);
    expect(rep.metrics.totalTrustAssets).toBe(255_000_000);
    expect(rep.metrics.totalNotesOutstanding).toBeUndefined(); // Did NOT steal 104.08 across "N/A" and another label!
    expect(rep.metrics.totalParityRatioPct).toBeCloseTo(104.08, 2); // Did NOT steal Target 106.0!
    expect(rep.metrics.weightedAvgNoteCouponPct).toBeCloseTo(5.0, 2);
    expect(rep.checks.find((c) => /Net Asset Yield/i.test(c.title))!.status).toBe("PASS");
    expect(rep.checks.find((c) => /Net Excess Spread % =/i.test(c.title))!.status).toBe("PASS");
  });

  test("RT164-09 & RT164-13: Negative notes/buckets/CDR fail, bad tranche coupon cites coupon cell ref, and RMBS mortgage pools are rejected", async () => {
    const badBytes = buildCleanXlsxBytes([
      {
        name: "FFELP Bad",
        rows: [
          ["FFELP Student Loan Trust", "($M)"],
          ["Total Notes Outstanding ($M)", -500],
          ["In-School (%)", 40],
          ["Deferment (%)", -10],
          ["Constant Default Rate (CDR) (%)", -5],
          [],
          ["Tranche", "Class", "Principal Balance ($M)", "Coupon (%)"],
          ["Class A-1", "Class A", 500, 5.0],
          ["Class B-1", "Class B", 100, 35.0],
        ],
      },
    ]);
    const badRep = runStudentLoanAbsAudit(await parseXlsxBytes(badBytes, "rt164_09.xlsx"));
    expect(badRep.checks.some((c) => c.status === "FAIL" && /Total Notes Outstanding Validity/i.test(c.title))).toBe(true);
    expect(badRep.checks.find((c) => /Non-Paying Borrower Share/i.test(c.title))!.status).toBe("FAIL");
    expect(badRep.checks.find((c) => /CDR/i.test(c.title))!.status).toBe("FAIL");
    const trCheck = badRep.checks.find((c) => /Tranche Schedule Parameter Validity/i.test(c.title))!;
    expect(trCheck.status).toBe("FAIL");
    expect(trCheck.refs.some((r) => r.address === "D9")).toBe(true);

    const rmbsBytes = buildCleanXlsxBytes([
      {
        name: "Residential Mortgage RMBS 2024-1",
        rows: [
          ["Residential Mortgage RMBS 2024-1", "($M)"],
          ["Loan Pool Balance ($M)", 500],
          ["Total Notes Outstanding ($M)", 480],
          ["Forbearance (%)", 4.2],
          ["CPR (%)", 9.5],
          ["CDR (%)", 0.8],
        ],
      },
    ]);
    const rmbsRep = runStudentLoanAbsAudit(await parseXlsxBytes(rmbsBytes, "rmbs.xlsx"));
    expect(rmbsRep.overallStatus).toBe("INCOMPLETE");
  });

  test("RT164-10: detectRowScaleOverride exempts Student-Loan ABS ratio labels including '- Student Loans' while protecting dollar loans", () => {
    expect(detectRowScaleOverride("In-School Share")).toBe(1n);
    expect(detectRowScaleOverride("Total Parity")).toBe(1n);
    expect(detectRowScaleOverride("Forbearance")).toBe(1n);
    expect(detectRowScaleOverride("SAP Spread")).toBe(1n);
    expect(detectRowScaleOverride("Floor Income Rebate")).toBe(1n);
    expect(detectRowScaleOverride("DOE Guarantee")).toBe(1n);
    expect(detectRowScaleOverride("Forbearance Rate - Student Loans")).toBe(1n);
    expect(detectRowScaleOverride("Base Rate Loans ($M)")).toBeUndefined();
    expect(detectRowScaleOverride("Total Unitranche Principal")).toBeUndefined();
  });

  test("RT164-11 & RT164-12: Volatile OFFSET inside COM.MICROSOFT.COVARIANCE.P evaluates defined name once, and Infinity in range returns #NUM!", () => {
    let calls = 0;
    const ctx = {
      currentSheet: "Sheet1",
      resolveDefinedName: (name: string) => {
        if (name === "VOL_IDX") {
          calls++;
          return String(calls % 2);
        }
        return undefined;
      },
      getCellValue: (_sheet: string, col: number, row: number) => {
        if (col === 1 && row === 1) return { status: "OK" as const, value: 10 };
        if (col === 1 && row === 2) return { status: "OK" as const, value: 20 };
        if (col === 1 && row === 3) return { status: "OK" as const, value: 30 };
        if (col === 2 && row === 1) return { status: "OK" as const, value: 1 };
        if (col === 2 && row === 2) return { status: "OK" as const, value: 2 };
        if (col === 3 && row === 1) return { status: "OK" as const, value: Infinity };
        if (col === 3 && row === 2) return { status: "OK" as const, value: 5 };
        return { status: "OK" as const, value: null };
      },
    };
    const rCov = evaluateFormula("=COM.MICROSOFT.COVARIANCE.P(OFFSET(A1,VOL_IDX,0,2,1),B1:B2)", ctx);
    expect(rCov.status).toBe("OK");
    expect(calls).toBe(1);

    const rInf = evaluateFormula("=COM.MICROSOFT.COVARIANCE.P(C1:C2,B1:B2)", ctx);
    expect(rInf).toEqual({ status: "ERROR", errorCode: "#NUM!" });
  });

  test("RT164-14: CLI 'crossfoot slabs' enforces --max-non-paying-pct >= --max-forbearance-pct", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf_rt164_cli_"));
    try {
      const p = join(dir, "s.xlsx");
      writeFileSync(p, buildCleanXlsxBytes([{ name: "S", rows: [["A", 1]] }]));
      expect(await runCli(["slabs", p, "--max-forbearance-pct", "40"])).toBe(1);
      expect(await runCli(["slabs", p, "--max-forbearance-pct", "25", "--max-non-paying-pct", "10"])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
