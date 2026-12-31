/**
 * Round 123 Permanent Independent Staff Red-Team Regression Suite (RT123-01 .. RT123-18)
 * Crossfoot v13.3.0 — 1,460 Canonical Functions + Institutional IPO & ECM Valuation, Greenshoe & Item 506 Dilution Engine
 */

import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  detectRowScaleOverride,
  parseFinancialNumber,
  runIpoEcmAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportIpoEcmAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Round 123 Permanent Red-Team Regression Suite (RT123-01 .. RT123-18)", () => {
  test("RT123-01 + RT123-02 + RT123-03: PDF row scale override for Offer Price / Range / EV Multiples / Float + mixed ($ in thousands, shares in millions) + raw shares + (in thousands)", async () => {
    // RT123-01
    expect(detectRowScaleOverride("Offer Price")).toBe(1n);
    expect(detectRowScaleOverride("Offer Price ($)")).toBe(1n);
    expect(detectRowScaleOverride("Filing Price Range Low")).toBe(1n);
    expect(detectRowScaleOverride("Pro Forma NTBV / Sh")).toBe(1n);
    expect(detectRowScaleOverride("Dilution / Sh")).toBe(1n);
    expect(detectRowScaleOverride("EV / NTM Revenue")).toBe(1n);
    expect(detectRowScaleOverride("Public Free Float")).toBe(1n);

    // RT123-02: "($ in thousands, shares in millions)" -> moneyScale = 1e3, shareScale = 1e6
    const wbMixed = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "IPO Mixed",
          rows: [
            ["IPO Summary ($ in thousands, shares in millions)", "Midpoint"],
            ["Offer Price", "$20.00"],
            ["Primary Shares", 15.0],
            ["Primary Gross Proceeds", 300000.0], // $300M in thousands!
          ],
        },
      ]),
      "mixed.xlsx",
    );
    const mixRep = runIpoEcmAudit({ xlsxModel: wbMixed });
    expect(mixRep.overallStatus).toBe("PASS");
    expect(mixRep.metrics.primaryGrossProceeds).toBeCloseTo(300e6, 0);

    // RT123-03: Raw share count on dollar-only banner + "(in thousands)" row tag
    const wbRawSh = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "IPO Raw",
          rows: [
            ["IPO S-1 ($ in millions, except per share data)", "Offer"],
            ["Offer Price", "$20.00"],
            ["Primary Shares", 15000000],
            ["Primary Gross Proceeds", 300.0],
          ],
        },
      ]),
      "raw_sh.xlsx",
    );
    expect(runIpoEcmAudit({ xlsxModel: wbRawSh }).overallStatus).toBe("PASS");

    const wbRowK = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "IPO RowK",
          rows: [
            ["IPO S-1 ($ in millions, except per share data)", "Offer"],
            ["Offer Price", "$20.00"],
            ["Primary Shares (in thousands)", 15000],
            ["Primary Gross Proceeds", 300.0],
          ],
        },
      ]),
      "row_k.xlsx",
    );
    expect(runIpoEcmAudit({ xlsxModel: wbRowK }).overallStatus).toBe("PASS");
  });

  test("RT123-04 + RT123-05 + RT123-06 + RT123-07: Combined & Secondary-only discounts, Greenshoe/Lockup/Dilution % checks, capped local tolerance & Over-Repayment Debt FAIL", async () => {
    // RT123-04: 100% Secondary IPO
    const wbSecOnly = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Secondary IPO",
          rows: [
            ["Secondary IPO Offering ($ and shares in millions)", "Offer"],
            ["Offer Price", "$20.00"],
            ["Primary Shares", 0],
            ["Secondary Shares", 10],
            ["Total Base Offering Shares", 10],
            ["Secondary Gross Proceeds", 200],
            ["Total Base Offering Gross Proceeds", 200],
            ["Gross Spread %", "6.0%"],
            ["Underwriting Discount", 12],
            ["Net Proceeds to Issuer", 0],
          ],
        },
      ]),
      "sec_only.xlsx",
    );
    expect(runIpoEcmAudit({ xlsxModel: wbSecOnly }).overallStatus).toBe("PASS");

    // RT123-04: Combined S-1 Cover-Page Total Discount ($24M = 6% of $400M Base) with Issuer Net Proceeds deducting only Issuer's $18M share
    const wbComb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Combined Discount IPO",
          rows: [
            ["IPO S-1 Cover ($ and shares in millions)", "Offer"],
            ["Offer Price", "$20.00"],
            ["Primary Shares", 15],
            ["Secondary Shares", 5],
            ["Total Base Offering Shares", 20],
            ["Primary Gross Proceeds", 300],
            ["Secondary Gross Proceeds", 100],
            ["Total Base Offering Gross Proceeds", 400],
            ["Gross Spread %", "6.0%"],
            ["Underwriting Discount", 24],
            ["Offering Expenses", 7],
            ["Net Proceeds to Issuer", 275],
          ],
        },
      ]),
      "comb_disc.xlsx",
    );
    expect(runIpoEcmAudit({ xlsxModel: wbComb }).overallStatus).toBe("PASS");

    // RT123-05: Falsified Greenshoe %, Insider Lock-Up % & Immediate Dilution % MUST FAIL!
    const wbFalsePct = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "IPO False Pct",
          rows: [
            ["IPO S-1 ($ and shares in millions)", "Offer"],
            ["Offer Price", "$20.00"],
            ["Primary Shares", 20],
            ["Total Base Offering Shares", 20],
            ["Greenshoe Shares", 3],
            ["Greenshoe %", "10.0%"], // Actual: 15% -> FAIL!
            ["Pre-IPO Shares Outstanding", 80],
            ["Post-IPO Basic Shares Outstanding", 100],
            ["Public Free Float %", "20.0%"],
            ["Insider Lock-Up %", "50.0%"], // Actual: 80% -> FAIL!
            ["Pro Forma NTBV per Share", "$5.00"],
            ["Immediate Dilution per Share", "$15.00"],
            ["Immediate Dilution %", "25.0%"], // Actual: 75% -> FAIL!
          ],
        },
      ]),
      "false_pct.xlsx",
    );
    const fpRep = runIpoEcmAudit({ xlsxModel: wbFalsePct });
    expect(fpRep.overallStatus).toBe("FAIL");
    expect(fpRep.failCount).toBe(3);

    // RT123-06: $200M Net Proceeds error on $100B mega-IPO MUST FAIL (capped local tolerance!)
    const wbMega = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Mega IPO",
          rows: [
            ["Mega IPO ($ and shares in millions)", "Offer"],
            ["Offer Price", "$100.00"],
            ["Primary Shares", 100],
            ["Primary Gross Proceeds", 10000],
            ["Gross Spread %", "5.0%"],
            ["Underwriting Discount", 500],
            ["Offering Expenses", 50],
            ["Net Proceeds to Issuer", 9650], // $200M error vs $9,450M!
            ["Pre-IPO Shares Outstanding", 900],
            ["Post-IPO Basic Shares Outstanding", 1000],
            ["Post-IPO Market Cap", 100000],
          ],
        },
      ]),
      "mega.xlsx",
    );
    expect(runIpoEcmAudit({ xlsxModel: wbMega }).overallStatus).toBe("FAIL");

    // RT123-07: Over-Repayment (Debt Repayment $250M > Pre-IPO Debt $100M) MUST FAIL!
    const wbOverRepay = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "OverRepay IPO",
          rows: [
            ["IPO S-1 ($ and shares in millions)", "Offer"],
            ["Offer Price", "$20.00"],
            ["Primary Shares", 15],
            ["Primary Gross Proceeds", 300],
            ["Gross Spread %", "6.0%"],
            ["Underwriting Discount", 18],
            ["Offering Expenses", 7],
            ["Net Proceeds to Issuer", 275],
            ["Use of Proceeds", ""],
            ["Debt Repayment", 250],
            ["Working Capital", 25],
            ["Total Use of Proceeds", 275],
            ["Pre-IPO Cash", 50],
            ["Pre-IPO Debt", 100],
            ["Pro Forma Cash", 75],
            ["Pro Forma Debt", 0],
          ],
        },
      ]),
      "over_repay.xlsx",
    );
    expect(runIpoEcmAudit({ xlsxModel: wbOverRepay }).checks.some((c) => c.status === "FAIL" && /Over-Repayment/i.test(c.title))).toBe(true);
  });

  test("RT123-08..RT123-17: Uses section boundary & atomic footing, preferredCol rank, ISDATE(DATE_ADD), PDF fallback, plain Spread/Float %, sanity guards, NZ$/MX$/NT$, Basic MCap & JPY exporter", async () => {
    // RT123-08 + RT123-09 + RT123-10 + RT123-13 + RT123-16
    const wbEdge = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "IPO Edge",
          rows: [
            ["NZ IPO ($ and shares in millions) NZ$", "Low", "Midpoint", "High", "Pricing Notes"],
            ["Offer Price", "$18.00", "$20.00", "$22.00", "Base"],
            ["Primary Shares", 15, 15, 15, "New"],
            ["Primary Gross Proceeds", 270, 300, 330, "Gross"],
            ["Gross Spread %", 0.5, 0.5, 0.5, "50 bps"], // RT123-13: plain 0.5 -> 0.5% (NOT 50%!)
            ["Underwriting Discount", 1.35, 1.5, 1.65, "Spread"],
            ["Net Proceeds to Issuer", 268.65, 298.5, 328.35, "Net"],
            ["Use of Proceeds", "", "", "", ""],
            ["Note: Estimated Allocation", 12, 12, 12, "Memo"],
            ["R&D Expansion", 268.65, 298.5, 328.35, "Core"],
            ["Total Uses", 268.65, 298.5, 328.35, "Sum"],
            ["Historical Financials", "", "", "", ""],
            ["FY2024 Marketing Expense", 50, 50, 50, "Hist"],
            ["Pre-IPO Shares Outstanding", 85, 85, 85, "Pre"],
            ["Post-IPO Basic Shares Outstanding", 100, 100, 100, "Basic"],
            ["TSM Dilutive Options", 5, 5, 5, "TSM"],
            ["Post-IPO Fully Diluted Shares Outstanding", 105, 105, 105, "FD"],
            ["Post-IPO Market Cap", 1800, 2000, 2200, "Basic MCap"], // RT123-16: Basic Market Cap!
          ],
        },
      ]),
      "edge.xlsx",
    );
    const eRep = runIpoEcmAudit({ xlsxModel: wbEdge });
    expect(eRep.overallStatus).toBe("PASS");
    expect(eRep.metrics.currency).toBe("NZD");
    expect(eRep.metrics.offerPrice).toBe(20);

    // RT123-09: Broken Total Use of Proceeds footing emits explicit statedTotalUses failure with ref!
    const wbBadFoot = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "IPO BadFoot",
          rows: [
            ["IPO S-1 ($ and shares in millions)", "Offer"],
            ["Net Proceeds to Issuer", 275],
            ["Use of Proceeds", ""],
            ["Debt Repayment", 100],
            ["R&D", 175],
            ["Total Use of Proceeds", 999],
          ],
        },
      ]),
      "bad_foot.xlsx",
    );
    const bfRep = runIpoEcmAudit({ xlsxModel: wbBadFoot });
    const footChk = bfRep.checks.find((c) => /Schedule Footing/.test(c.title));
    expect(footChk?.status).toBe("FAIL");
    expect(footChk?.actualValue).toBeCloseTo(999e6, 0);

    // RT123-11: ISDATE(DATE_ADD(...)) & ISDATE(DATEVALUE_ADD(...)) return true!
    const fCtx = { currentSheet: "S1", getCellValue: () => ({ status: "OK" as const, value: null }) };
    expect(evaluateFormula("=ISDATE(DATE_ADD(2027,8,15))", fCtx).value).toBe(true);
    expect(evaluateFormula('=ISDATE(DATEVALUE_ADD("2027-08-15"))', fCtx).value).toBe(true);

    // RT123-12: Fallback to pdfDoc when xlsxModel has no IPO table
    const nonIpoWb = await parseXlsxBytes(
      buildCleanXlsxBytes([{ name: "P&L", rows: [["Income Statement", "FY25"], ["Revenue", 100]] }]),
      "pl.xlsx",
    );
    const mkPdfCell = (r: number, label: string, raw: string, scale: bigint) => ({
      id: `c-${r}`,
      page: 1,
      rowIndex: r,
      colIndex: 0,
      rowLabel: label,
      colHeader: "Midpoint",
      rawText: raw,
      parsed: parseFinancialNumber(raw, { bannerScale: detectRowScaleOverride(label) ?? scale })!,
      bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
      appliedScale: detectRowScaleOverride(label) ?? scale,
      scaleSource: "banner" as const,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      extractionConfidence: "EXACT" as const,
    });
    const ipoPdf: PdfExtractionResult = {
      fileName: "s1.pdf",
      sha256Hex: "aa",
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      allNumericCells: [],
      tables: [
        {
          id: "t1",
          page: 1,
          title: "IPO S-1 Offering Summary ($ and shares in millions)",
          bannerScale: 1_000_000n,
          headers: ["Metric", "Midpoint"],
          rows: [
            { rowIndex: 0, label: "Offer Price", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkPdfCell(0, "Offer Price", "$20.00", 1_000_000n)] },
            { rowIndex: 1, label: "Primary Shares", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkPdfCell(1, "Primary Shares", "15", 1_000_000n)] },
            { rowIndex: 2, label: "Primary Gross Proceeds", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkPdfCell(2, "Primary Gross Proceeds", "300", 1_000_000n)] },
          ],
        },
      ],
      narrativeClaims: [],
      warnings: [],
    };
    expect(runIpoEcmAudit({ xlsxModel: nonIpoWb, pdfDoc: ipoPdf }).overallStatus).toBe("PASS");

    // RT123-14: Inverted price range, negative offer price, negative use of proceeds & generic M&A Tender Offer rejection
    const wbTender = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Tender",
          rows: [
            ["Merger Tender Offer Summary ($M)", "Deal"],
            ["Offer Price", "$45.00"],
            ["Pre-IPO Debt", 200],
            ["Pro Forma Debt", 200],
          ],
        },
      ]),
      "tender.xlsx",
    );
    expect(runIpoEcmAudit({ xlsxModel: wbTender }).overallStatus).toBe("INCOMPLETE");

    const wbBadSanity = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "IPO Bad",
          rows: [
            ["IPO S-1 ($ and shares in millions)", "Offer"],
            ["Filing Price Range Low", "$22.00"],
            ["Filing Price Range High", "$18.00"],
            ["Offer Price", "-$20.00"],
            ["Use of Proceeds", ""],
            ["Debt Repayment", 300],
            ["Negative Offset", -25],
          ],
        },
      ]),
      "bad_sanity.xlsx",
    );
    const bsRep = runIpoEcmAudit({ xlsxModel: wbBadSanity });
    expect(bsRep.overallStatus).toBe("FAIL");
    expect(bsRep.failCount).toBeGreaterThanOrEqual(3);

    // RT123-17: Exporter Unit column + live COUNTIF on column J
    const expBytes = exportIpoEcmAuditXlsx(eRep);
    const expWb = await parseXlsxBytes(expBytes, "exp_ipo.xlsx");
    const formulas = [...expWb.sheets[0]!.cells.values()].map((c) => c.formula || "").join(" ");
    expect(formulas).toContain("=COUNTIF(J");
  });

  test("RT123-15 + RT123-18: CLI `crossfoot ipo` allows --greenshoe-pct 0 & HK$/EUR --offer-price; rejects --materiality 0x10", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-rt123-cli-"));
    try {
      const p = join(dir, "ipo.xlsx");
      writeFileSync(
        p,
        buildCleanXlsxBytes([
          {
            name: "IPO",
            rows: [
              ["IPO S-1 ($ and shares in millions)", "Offer"],
              ["Offer Price", "$20.00"],
              ["Primary Shares", 15],
              ["Primary Gross Proceeds", 300],
            ],
          },
        ]),
      );
      expect(await runCli(["ipo", p, "--greenshoe-pct", "0"])).toBe(0);
      expect(await runCli(["ipo", p, "--offer-price", "HK$20.00"])).toBe(0);
      expect(await runCli(["ipo", p, "--materiality", "0x10"])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
