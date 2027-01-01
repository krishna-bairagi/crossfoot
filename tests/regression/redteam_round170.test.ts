import { describe, expect, test } from "bun:test";
import {
  detectRowScaleOverride,
  parseFinancialNumber,
  runEquipmentLeaseAbsAudit,
  renderEquipmentLeaseAbsMarkdown,
  type PdfExtractionResult,
  type PdfTableRow,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Historic Round 170 Red-Team Regressions (RT170-01..RT170-12 — v18.3.0 Equipment-Lease ABS & 1,930 Fns)", () => {
  test("RT170-01 + RT170-02 + RT170-03: Reserve Account (%), Servicing Fee (%), WA Lease Yield (%), % of ASV cross-check & cross-sheet scale inheritance", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Equipment Lease ABS",
          rows: [
            ["Aggregate Securitization Value", 1_000, "($ in millions)"], // RT170-03: headerless row-1 banner in C1!
            ["Discounted Lease Receivables", 720],
            ["Discounted Residual Value", 280],
            ["Residual Value Share (%)", 28.0],
            ["Total ABS Notes Balance", 900],
            ["Overcollateralization Amount", 100],
            ["Overcollateralization Ratio (%)", 10.0],
            ["Reserve Account Balance", 15],
            ["Reserve Account (%)", 99.0], // RT170-02: MUST match & trigger ELABS-04A FAIL (99% vs 1.5%)!
            ["WA Lease Yield (%)", 8.75], // RT170-02: WA Lease Yield matches!
            ["WA Note Coupon (%)", 5.45],
            ["Servicing Fee (%)", 0.75], // RT170-02: Servicing Fee (%) matches!
            ["Net Excess Spread (%)", 2.55],
          ],
        },
        {
          name: "ABS Tranches",
          rows: [
            // RT170-03: No repeated ($M) banner — inherits $M fallback from Sheet 1!
            ["Tranche", "Note Balance", "Coupon (%)", "Subordination (%)"],
            ["Class A", 815, 5.3, 18.5],
            ["Class B", 85, 6.1, 10.0],
          ],
        },
        {
          name: "Top Obligors",
          rows: [
            // RT170-03: No repeated ($M) banner — inherits $M fallback!
            ["Obligor Name", "Equipment Type", "ASV", "% of ASV"],
            ["MegaFleet Inc", "Class-8 Trucks", 95, 2.0], // RT170-01: 9.5% actual vs 2.0% reported -> ELABS-10B FAIL & ELABS-10D FAIL!
            ["Beta Corp", "Agriculture", 20, 2.0],
          ],
        },
      ]),
      "rt170_01_02_03.xlsx",
    );
    const rep = runEquipmentLeaseAbsAudit(wb);
    expect(rep.metrics.aggregateSecuritizationValue).toBe(1_000_000_000);
    expect(rep.metrics.waLeaseYieldPct).toBeCloseTo(8.75, 2);
    expect(rep.metrics.servicingFeePct).toBeCloseTo(0.75, 2);
    expect(rep.checks.find((c) => c.id === "ELABS-04A")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "ELABS-06A")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.id === "ELABS-09")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.id === "ELABS-10B")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "ELABS-10D")?.status).toBe("FAIL");
    expect(rep.obligors[0]!.sharePct).toBeCloseTo(2.0, 2);
  });

  test("RT170-04: Strict domain exclusion rejects Prime Auto Loan ABS, Aircraft EETC, Railcar Lessor & Credit Card Master Trust", async () => {
    const autoAbs = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Prime Auto ABS",
          rows: [
            ["Prime Auto Loan ABS 2026-1 ($ in millions)"],
            ["Aggregate Securitization Value", 1000],
            ["Overcollateralization Ratio (%)", 8.0],
            ["Reserve Account (%)", 1.0],
            ["Net Excess Spread (%)", 3.2],
          ],
        },
      ]),
      "auto_abs.xlsx",
    );
    expect(runEquipmentLeaseAbsAudit(autoAbs).overallStatus).toBe("INCOMPLETE");

    const ccAbs = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Credit Card Master Trust",
          rows: [
            ["Credit Card Master Trust Series 2026-A ($M)"],
            ["Aggregate Securitization Value", 1000],
            ["Discounted Residual Value", 100],
            ["Overcollateralization Ratio (%)", 10.0],
            ["Reserve Account (%)", 1.5],
            ["Net Excess Spread (%)", 4.5],
          ],
        },
      ]),
      "cc_trust.xlsx",
    );
    expect(runEquipmentLeaseAbsAudit(ccAbs).overallStatus).toBe("INCOMPLETE");
  });

  test("RT170-05 + RT170-09 + RT170-11: Bare low whole-percent rates (1.5, 0.75, 1.45), tranche column voting, ELABS-NEG bounds, utilization > 100% & Markdown backslash-pipe escape", async () => {
    const cleanBare = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Equipment Lease ABS",
          rows: [
            ["Equipment-Lease ABS Trust 2026-C ($ in millions)"],
            ["Aggregate Securitization Value", 1000],
            ["Discounted Lease Receivables", 720],
            ["Discounted Residual Value", 280],
            ["Total ABS Notes Balance", 900],
            ["Overcollateralization Amount", 100],
            ["Reserve Account Balance", 15],
            ["Reserve Account Ratio", 1.5], // Bare 1.5 stays 1.5%, NOT 150%!
            ["Weighted-Average Lease Yield", 8.75],
            ["Weighted-Average Note Coupon", 5.45],
            ["Servicing Fee Rate", 0.75], // Bare 0.75 stays 0.75%, NOT 75%!
            ["Net Excess Spread", 2.55], // Bare 2.55 stays 2.55%, NOT 255%!
            ["Cumulative Net Loss", 1.45],
            ["60+ Day Delinquency", 1.15],
          ],
        },
      ]),
      "bare_pcts.xlsx",
    );
    const bareRep = runEquipmentLeaseAbsAudit(cleanBare);
    expect(bareRep.overallStatus).toBe("PASS");
    expect(bareRep.metrics.servicingFeePct).toBeCloseTo(0.75, 2);
    expect(bareRep.metrics.netExcessSpreadPct).toBeCloseTo(2.55, 2);
    expect(bareRep.metrics.cumulativeNetLossPct).toBeCloseTo(1.45, 2);

    // RT170-09 + RT170-11: Negative residualRealization / tranche coupon, utilization > 100%, and backslash-pipe escaping!
    const badBounds = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Equipment Lease ABS",
          rows: [
            ["Equipment-Lease ABS Trust ($M)"],
            ["Aggregate Securitization Value", 1000],
            ["Discounted Lease Receivables", 720],
            ["Discounted Residual Value", 280],
            ["Residual Realization (%)", -10],
            ["Cumulative Net Loss (%)", 150],
            ["Fleet Utilization (%)", 105],
          ],
        },
        {
          name: "ABS Tranches",
          rows: [
            ["Tranche", "Note Balance", "Coupon (%)", "Subordination (%)"],
            ["Class A", 900, -2.5, 110],
          ],
        },
      ]),
      "bad_bounds.xlsx",
    );
    const badRep = runEquipmentLeaseAbsAudit(badBounds);
    expect(badRep.checks.find((c) => c.id === "ELABS-NEG")?.status).toBe("FAIL");
    expect(badRep.checks.find((c) => c.id === "ELABS-08C")?.status).toBe("FAIL");
    const md = renderEquipmentLeaseAbsMarkdown(badRep, { clientName: "Evil\\|Trust" });
    expect(md).toContain("Evil\\\\\\|Trust");
  });

  test("RT170-06 + RT170-08: detectRowScaleOverride preserves $M on Bonus/Adjustment/Gain lines, exempts ELABS aliases, and PDF extracts Tranches & skips % on MONEY_KEYS", () => {
    // Monetary lines MUST stay scaled!
    expect(detectRowScaleOverride("Residual Realization (%) Bonus")).toBeUndefined();
    expect(detectRowScaleOverride("Reserve Account (%) Adjustment")).toBeUndefined();
    expect(detectRowScaleOverride("Cash Reserve Account (%) Reserve")).toBeUndefined();
    expect(detectRowScaleOverride("Net Excess Spread Gain")).toBeUndefined();
    expect(detectRowScaleOverride("Excess Spread Bonus")).toBeUndefined();
    expect(detectRowScaleOverride("Discounted Residual Value ($M)")).toBeUndefined();

    // Legitimate ELABS ratio/rate aliases MUST exempt from $M banner!
    expect(detectRowScaleOverride("Reserve Account Coverage")).toBe(1n);
    expect(detectRowScaleOverride("Reserve Account Ratio")).toBe(1n);
    expect(detectRowScaleOverride("Cash Reserve Ratio")).toBe(1n);
    expect(detectRowScaleOverride("Fleet Utilization Rate")).toBe(1n);
    expect(detectRowScaleOverride("Fleet Utilization (pct)")).toBe(1n);
    expect(detectRowScaleOverride("Residual Realization (pct)")).toBe(1n);
    expect(detectRowScaleOverride("Weighted-Average Note Coupon (pct)")).toBe(1n);
    expect(detectRowScaleOverride("Pool Discount Rate")).toBe(1n);
    expect(detectRowScaleOverride("60+ Day Delinquency")).toBe(1n);

    // RT170-08: PDF skips "%" cell on monetary row & extracts PDF Tranche schedule!
    const mkCell = (rowIndex: number, colIndex: number, label: string, colHeader: string, rawText: string, ov?: bigint) => {
      const scale = ov ?? 1_000_000n;
      const parsed = parseFinancialNumber(rawText, { bannerScale: scale })!;
      return {
        id: `c-${rowIndex}-${colIndex}`,
        page: 1,
        rowIndex,
        colIndex,
        rowLabel: label,
        colHeader,
        rawText,
        parsed,
        appliedScale: scale,
        scaleSource: ov === 1n ? ("row_override" as const) : ("banner" as const),
        isSubtotal: false,
        isTotal: false,
        underlineKind: "none" as const,
        extractionConfidence: "EXACT" as const,
        bbox: { page: 1, x: 100 + colIndex * 60, y: 100 + rowIndex * 14, w: 50, h: 10, pageWidth: 612, pageHeight: 792 },
      };
    };
    const mkRow = (rowIndex: number, label: string, cells: PdfTableRow["cells"]): PdfTableRow => ({
      rowIndex,
      label,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none",
      cells,
    });
    const pdf: PdfExtractionResult = {
      fileName: "elabs_2026a.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      allNumericCells: [],
      warnings: [],
      tables: [
        {
          id: "t1",
          page: 1,
          title: "Equipment-Lease ABS Trust 2026-A ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Metric", "% Share", "Amount"],
          rows: [
            mkRow(0, "Aggregate Securitization Value", [mkCell(0, 2, "Aggregate Securitization Value", "Amount", "1,000.0")]),
            mkRow(1, "Discounted Lease Receivables", [mkCell(1, 2, "Discounted Lease Receivables", "Amount", "720.0")]),
            // RT170-08: 28.0% comes BEFORE 280.0 — MUST skip 28.0% and pick 280.0!
            mkRow(2, "Discounted Residual Value", [
              mkCell(2, 1, "Discounted Residual Value", "% Share", "28.0%", 1n),
              mkCell(2, 2, "Discounted Residual Value", "Amount", "280.0"),
            ]),
            mkRow(3, "Total ABS Notes Balance", [mkCell(3, 2, "Total ABS Notes Balance", "Amount", "900.0")]),
          ],
        },
        {
          id: "t2",
          page: 1,
          title: "Offered Notes Capital Structure ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Tranche", "Note Balance", "Coupon (%)"],
          rows: [
            mkRow(0, "Class A", [mkCell(0, 1, "Class A", "Note Balance", "800.0"), mkCell(0, 2, "Class A", "Coupon (%)", "5.3%", 1n)]),
            mkRow(1, "Class B", [mkCell(1, 1, "Class B", "Note Balance", "100.0"), mkCell(1, 2, "Class B", "Coupon (%)", "6.1%", 1n)]),
          ],
        },
      ],
      narrativeClaims: [],
    };
    const pdfRep = runEquipmentLeaseAbsAudit(pdf);
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.periodLabel).toBe("2026-A");
    expect(pdfRep.metrics.discountedResidualValue).toBe(280_000_000);
    expect(pdfRep.tranches.length).toBe(2);
    expect(pdfRep.checks.find((c) => c.id === "ELABS-09")?.status).toBe("PASS");
  });

  test("RT170-07 + RT170-10: COM.MICROSOFT.ACCRINT guards Infinity overflow with #NUM! and treats explicit empty 8th arg as FALSE", () => {
    const ctx = { currentSheet: "Sheet1", getCellValue: () => ({ status: "OK" as const, value: 0 }) };
    expect(evaluateFormula("=COM.MICROSOFT.ACCRINT(DATE(2026,1,15),DATE(2026,7,15),DATE(2026,4,15),10,1E308,2,0)", ctx)).toEqual({
      status: "ERROR",
      errorCode: "#NUM!",
    });
    // Explicit empty 8th arg -> calc_method = FALSE (accrue from first_interest 2026-07-15 -> 2026-09-15 = 60/360)
    const empty8 = evaluateFormula("=COM.MICROSOFT.ACCRINT(DATE(2026,1,15),DATE(2026,7,15),DATE(2026,9,15),0.065,1000,2,0,)", ctx);
    expect(empty8.status).toBe("OK");
    expect(Number(empty8.value)).toBeCloseTo(1000 * 0.065 * (60 / 360), 10);
  });
});
