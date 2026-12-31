import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { unzipSync, strFromU8 } from "fflate";
import {
  detectRowScaleOverride,
  formatConvertibleArbPrice,
  formatConvertibleArbShares,
  parseFinancialNumber,
  renderConvertibleArbMarkdown,
  runConvertibleArbAudit,
  type PdfExtractionResult,
  type PdfNumericCell,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportConvertibleArbAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Round 130 Permanent Red-Team Regression Suite (RT130-01 .. RT130-20)", () => {
  test("RT130-01 + RT130-02 + RT130-07 + RT130-08: % of Par quotes, decimal.ts monetary lines, smart rate normalization & zero false positives on generic/put sheets", async () => {
    // RT130-01: Bond Price (% of Par) = 108.0 -> $1,080, Bond Floor (% of Par) = 81.29 -> $812.90!
    const yHalf = 0.035;
    const floorPct = ((12.5 * ((1 - Math.pow(1 + yHalf, -10)) / yHalf) + 1000 * Math.pow(1 + yHalf, -10)) / 1000) * 100;
    const parPctWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "ParQuotes",
          rows: [
            ["Convertible Quote Model"],
            ["Par Face Value", 1000],
            ["Underlying Stock Price", 50],
            ["Conversion Price", 62.5],
            ["Conversion Ratio", 16],
            ["Parity Value", 800],
            ["Bond Price (% of Par)", 108.0],
            ["Bond Floor (% of Par)", Number(floorPct.toFixed(2))],
            ["Convertible Coupon Rate", { value: 0.025, styleIdx: 4 }],
            ["Maturity (Years)", 5],
            ["Risk-Free Rate", { value: 0.04, styleIdx: 4 }],
            ["Credit Spread", { value: 0.03, styleIdx: 4 }],
            ["Current Yield", { value: 25 / 1080, styleIdx: 4 }],
          ],
        },
      ]),
      "par_quotes.xlsx",
    );
    const parRep = runConvertibleArbAudit({ xlsxModel: parPctWb });
    expect(parRep.overallStatus).toBe("PASS");
    expect(parRep.metrics.bondPrice).toBeCloseTo(1080, 2);
    expect(parRep.metrics.bondFloorValue).toBeCloseTo((floorPct / 100) * 1000, 1);

    // RT130-02: Monetary adjustment/total/cost lines keep table banner scale (return undefined!)
    for (const lbl of [
      "Bond Floor Adjustment ($M)",
      "Bond Floor Value ($M)",
      "Bond Floor ($M)",
      "Conversion Price Adjustment ($M)",
      "Conversion Price Reset Cost ($M)",
      "Conversion Price ($M)",
      "Bond Price Discount ($M)",
      "Total Bond Price ($M)",
      "Bond Price ($M)",
      "Soft-Call Trigger Price Hedge Cost ($M)",
      "Capped Call Cap Price Fee ($M)",
    ]) {
      expect(detectRowScaleOverride(lbl)).toBeUndefined();
    }
    expect(detectRowScaleOverride("Conversion Price")).toBe(1n);
    expect(detectRowScaleOverride("Soft-Call Trigger Price")).toBe(1n);

    // RT130-07: Raw decimal IV=1.15 doesn't disable decimal scaling of Coupon=0.025/Rf=0.04; sub-1% coupon=0.75 cross-checked against $7.50/bond; busted parity 0.45 -> 45%!
    const decWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "DecRates",
          rows: [
            ["Par Face Value", 1000],
            ["Underlying Stock Price", 22.5],
            ["Conversion Price", 50],
            ["Conversion Ratio", 20],
            ["Parity Value", 450],
            ["Parity % of Par", 0.45],
            ["Convertible Bond Price", 900],
            ["Convertible Coupon Rate", 0.025],
            ["Annual Coupon per Bond", 25],
            ["Risk-Free Rate", 0.04],
            ["Credit Spread", 0.03],
            ["Straight Credit Yield", 0.07],
            ["Implied Volatility", 1.15],
          ],
        },
      ]),
      "dec_rates.xlsx",
    );
    const decRep = runConvertibleArbAudit({ xlsxModel: decWb });
    expect(decRep.metrics.couponRatePct).toBeCloseTo(2.5, 4);
    expect(decRep.metrics.parityPctOfPar).toBeCloseTo(45.0, 4);
    expect(decRep.metrics.impliedVolPct).toBeCloseTo(115.0, 4);
    expect(decRep.failCount).toBe(0);

    const sub1Wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Sub1",
          rows: [
            ["Par Face Value", 1000],
            ["Conversion Price", 50],
            ["Convertible Coupon Rate", 0.75],
            ["Annual Coupon per Bond", 7.5],
            ["Risk-Free Rate", { value: 0.0425, styleIdx: 4 }],
          ],
        },
      ]),
      "sub1.xlsx",
    );
    const sub1Rep = runConvertibleArbAudit({ xlsxModel: sub1Wb });
    expect(sub1Rep.metrics.couponRatePct).toBeCloseTo(0.75, 4);
    expect(sub1Rep.failCount).toBe(0);

    // RT130-08: Generic corporate variance ("EBITDA Delta") & Equity Put Option return INCOMPLETE (zero false positives!)
    const genWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Variance",
          rows: [
            ["EBITDA Delta", -15.2],
            ["Revenue Delta", -4.5],
            ["Payback Period (Years)", 3.2],
            ["Net Proceeds", 120],
            ["Underwriting Fees", 4.5],
          ],
        },
      ]),
      "variance.xlsx",
    );
    expect(runConvertibleArbAudit({ xlsxModel: genWb }).overallStatus).toBe("INCOMPLETE");

    const putWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "PutOption",
          rows: [
            ["Stock Price", 100],
            ["Delta", -0.45],
            ["Gamma", 0.02],
            ["Vega", 0.15],
          ],
        },
      ]),
      "put.xlsx",
    );
    expect(runConvertibleArbAudit({ xlsxModel: putWb }).overallStatus).toBe("INCOMPLETE");
  });

  test("RT130-03 + RT130-04 + RT130-05 + RT130-06: Formula hardening for NEGBINOMDIST_ADD, HYPGEOMDIST_ADD, GAMMADIST_ADD & BINOMDIST_ADD", () => {
    const ctx = { currentSheet: "S", getCellValue: () => ({ status: "OK" as const, value: null }) };

    // RT130-03: NEGBINOMDIST_ADD extreme counts never return NaN or catastrophic 1!
    for (const f of [
      "=NEGBINOMDIST_ADD(1e308,1e308,0.5)",
      "=NEGBINOMDIST_ADD(1e307,1e307,0.5)",
      "=NEGBINOMDIST_ADD(1e306,1e306,0.5)",
      "=NEGBINOMDIST_ADD(1e308,1,1e-308)",
      "=NEGBINOMDIST_ADD(1e100,1e100,0.5)",
    ]) {
      const r = evaluateFormula(f, ctx);
      expect(r.status).toBe("OK");
      expect(Number.isFinite(Number(r.value))).toBe(true);
      expect(Number(r.value)).toBeGreaterThanOrEqual(0);
      expect(Number(r.value)).toBeLessThan(1e-10);
    }

    // RT130-04: HYPGEOMDIST_ADD huge finite counts never return NaN!
    for (const f of [
      "=HYPGEOMDIST_ADD(1e307,1e307,1e307,2e307)",
      "=HYPGEOMDIST_ADD(5e306,1e307,1e307,2e307)",
    ]) {
      const r = evaluateFormula(f, ctx);
      expect(r.status).toBe("OK");
      expect(Number.isFinite(Number(r.value))).toBe(true);
      expect(Number(r.value)).toBeGreaterThanOrEqual(0);
      expect(Number(r.value)).toBeLessThan(1e-10);
    }

    // RT130-05: GAMMADIST_ADD extreme cumulative/PDF return exact 1 / 0 (not #NUM!)
    expect(evaluateFormula("=GAMMADIST_ADD(1e300,2,1e-200,TRUE)", ctx).value).toBe(1);
    expect(evaluateFormula("=GAMMADIST_ADD(1e300,99,1e-200,TRUE)", ctx).value).toBe(1);
    expect(evaluateFormula("=GAMMADIST_ADD(1e-300,1e308,1,FALSE)", ctx).value).toBe(0);
    expect(evaluateFormula("=GAMMADIST_ADD(1e-300,1e7,1,FALSE)", ctx).value).toBe(0);

    // RT130-06: BINOMDIST_ADD O(1) boundaries above 100,000 trials return exact 1/0/1!
    expect(evaluateFormula("=BINOMDIST_ADD(0,100001,0,FALSE)", ctx).value).toBe(1);
    expect(evaluateFormula("=BINOMDIST_ADD(0,100001,1,FALSE)", ctx).value).toBe(0);
    expect(evaluateFormula("=BINOMDIST_ADD(100001,100001,0.5,TRUE)", ctx).value).toBe(1);
  });

  test("RT130-09 + RT130-10 + RT130-11: totalShortShares not dollar-scaled, EUR vs unlabeled sheet isolation, ratchet below row 8 & PDF ratchet/suffix parity", async () => {
    // RT130-09: Unscaled Total Short Shares = 5000 under ($ in millions) stays 5000 (not 5B!)
    const shWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "SmallDeal",
          rows: [
            ["Small Convertible ($ in millions)"],
            ["Par Face Value", 1000],
            ["Total Convertible Issue Size", 5],
            ["Conversion Price", 100],
            ["Conversion Ratio", 10],
            ["Convertible Delta", 0.1],
            ["Short Shares per Bond", 1],
            ["Total Short Hedge Shares", 5000],
          ],
        },
      ]),
      "small.xlsx",
    );
    const shRep = runConvertibleArbAudit({ xlsxModel: shWb });
    expect(shRep.overallStatus).toBe("PASS");
    expect(shRep.metrics.totalShortShares).toBe(5000);

    // RT130-10: Implicit-USD monetary sheet blocked from merging into explicit EUR primary sheet!
    const eurWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "EUR_Terms",
          rows: [
            ["EUR Convertible (€)"],
            ["Par Face Value", 1000],
            ["Conversion Price", 50],
            ["Convertible Bond Price", 1080],
          ],
        },
        {
          name: "Unlabeled_Hedge",
          rows: [
            ["Hedge Summary"],
            ["Total Convertible Issue Size", 500_000_000],
            ["Short Sale Proceeds", 200_000_000],
          ],
        },
      ]),
      "eur.xlsx",
    );
    const eurRep = runConvertibleArbAudit({ xlsxModel: eurWb });
    expect(eurRep.metrics.currency).toBe("EUR");
    expect(eurRep.metrics.totalIssueSize).toBeUndefined();
    expect(eurRep.warnings.some((w) => w.includes("Unlabeled_Hedge"))).toBe(true);

    // RT130-11: Ratchet table starting at row 12 is detected & catches bogus ratchet ratio/value!
    const deepWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "DeepRatchet",
          rows: [
            ["Convertible Summary"],
            ["Par Face Value", 1000],
            ["Underlying Stock Price", 45],
            ["Conversion Price", 50],
            ["Conversion Ratio", 20],
            ["Parity Value", 900],
            ["Convertible Bond Price", 1080],
            ["Line 8 spacer", ""],
            ["Line 9 spacer", ""],
            ["Line 10 spacer", ""],
            ["Make-Whole Schedule", ""],
            ["Ratchet Item", "Tier 1", "Tier 2"],
            ["Takeout Stock Price", 40, 50],
            ["Make-Whole Additional Shares", 5, 3],
            ["Total Ratchet Conversion Ratio", 99, 23], // Tier 1 bogus!
            ["Make-Whole Ratchet Value", 9999, 1150], // Tier 1 bogus!
          ],
        },
      ]),
      "deep_ratchet.xlsx",
    );
    const deepRep = runConvertibleArbAudit({ xlsxModel: deepWb });
    expect(deepRep.ratchetSchedule.length).toBe(2);
    expect(deepRep.overallStatus).toBe("FAIL");
    expect(deepRep.checks.some((c) => c.category === "Make-Whole Ratchet Table" && c.status === "FAIL")).toBe(true);

    // RT130-11 PDF: inline "$1.08K" suffix preserved + PDF ratchet table extracted!
    const mk = (r: number, lbl: string, txt: string): PdfNumericCell => ({
      id: `p1-${r}-${txt}`,
      page: 1,
      rowIndex: r,
      colIndex: 0,
      rowLabel: lbl,
      colHeader: "Value",
      rawText: txt,
      parsed: parseFinancialNumber(txt, { bannerScale: 1n })!,
      bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
      appliedScale: 1n,
      scaleSource: "suffix",
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none",
      extractionConfidence: "EXACT",
    });
    const pdfDoc: PdfExtractionResult = {
      fileName: "pdf_ratchet.pdf",
      sha256Hex: "f".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [
        {
          id: "t1",
          page: 1,
          title: "Convertible Terms (US$)",
          bannerScale: 1n,
          headers: ["Term", "Value"],
          rows: [
            { rowIndex: 0, label: "Par Face Value", cells: [mk(0, "Par Face Value", "$1K")], isSubtotal: false, isTotal: false, underlineKind: "none" },
            { rowIndex: 1, label: "Conversion Price", cells: [mk(1, "Conversion Price", "50")], isSubtotal: false, isTotal: false, underlineKind: "none" },
            { rowIndex: 2, label: "Conversion Ratio", cells: [mk(2, "Conversion Ratio", "20")], isSubtotal: false, isTotal: false, underlineKind: "none" },
            { rowIndex: 3, label: "Convertible Bond Price", cells: [mk(3, "Convertible Bond Price", "$1.08K")], isSubtotal: false, isTotal: false, underlineKind: "none" },
          ],
        },
        {
          id: "t2",
          page: 1,
          title: "Make-Whole Ratchet",
          bannerScale: 1n,
          headers: ["Item", "Tier 1", "Tier 2"],
          rows: [
            { rowIndex: 0, label: "Takeout Stock Price", cells: [mk(0, "Takeout Stock Price", "40"), mk(0, "Takeout Stock Price", "50")], isSubtotal: false, isTotal: false, underlineKind: "none" },
            { rowIndex: 1, label: "Make-Whole Additional Shares", cells: [mk(1, "Make-Whole Additional Shares", "5"), mk(1, "Make-Whole Additional Shares", "3")], isSubtotal: false, isTotal: false, underlineKind: "none" },
            { rowIndex: 2, label: "Total Ratchet Conversion Ratio", cells: [mk(2, "Total Ratchet Conversion Ratio", "25"), mk(2, "Total Ratchet Conversion Ratio", "23")], isSubtotal: false, isTotal: false, underlineKind: "none" },
            { rowIndex: 3, label: "Make-Whole Ratchet Value", cells: [mk(3, "Make-Whole Ratchet Value", "1000"), mk(3, "Make-Whole Ratchet Value", "1150")], isSubtotal: false, isTotal: false, underlineKind: "none" },
          ],
        },
      ],
      narrativeClaims: [],
      allNumericCells: [],
      warnings: [],
    };
    const pdfRep = runConvertibleArbAudit({ pdfDoc });
    expect(pdfRep.metrics.bondPrice).toBeCloseTo(1080, 2);
    expect(pdfRep.ratchetSchedule.length).toBe(2);
    expect(pdfRep.overallStatus).toBe("PASS");
  });

  test("RT130-12 + RT130-13 + RT130-14 + RT130-15: Negative bond/delta fails, fractional maturity stub PV, exact materiality:0, quoted % numFmt & string '#N/A'", async () => {
    // RT130-12: Negative bondPrice fails Conversion Premium Discipline; negative delta fails Short Hedge; softCall<100 & cap<convPrice emit clear reasons
    const negWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "NegCB",
          rows: [
            ["Par Face Value", 1000],
            ["Underlying Stock Price", 50],
            ["Conversion Price", 62.5],
            ["Conversion Ratio", 16],
            ["Parity Value", 800],
            ["Convertible Bond Price", -100],
            ["Soft-Call Trigger (%)", 80],
            ["Soft-Call Trigger Price", 50],
            ["Capped Call Cap Price", 55],
            ["Capped Call Effective Conversion Premium", 10],
            ["Convertible Delta", -0.5],
            ["Short Shares per Bond", -8],
          ],
        },
      ]),
      "neg_cb.xlsx",
    );
    const negRep = runConvertibleArbAudit({ xlsxModel: negWb });
    expect(negRep.checks.find((c) => c.title.includes("Conversion Premium Discipline"))?.status).toBe("FAIL");
    expect(negRep.checks.find((c) => c.title.includes("Short Hedge Shares per Bond"))?.status).toBe("FAIL");
    expect(negRep.checks.find((c) => c.title.includes("Soft-Call Trigger Price"))?.detail).toContain("< 100%");
    expect(negRep.checks.find((c) => c.title.includes("Capped Call Effective"))?.detail).toContain("below Conversion Price");

    // RT130-13: Fractional maturity 0.2y stub computes exact PV (~996.15), NOT 1000; 10000y negative yield never emits Infinity expectedValue!
    const stubPv = 20 * ((1 - Math.pow(1.03, -0.4)) / 0.03) + 1000 * Math.pow(1.03, -0.4);
    const stubWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Stub",
          rows: [
            ["Par Face Value", 1000],
            ["Conversion Price", 50],
            ["Convertible Coupon Rate", { value: 0.04, styleIdx: 4 }],
            ["Maturity (Years)", 0.2],
            ["Risk-Free Rate", { value: 0.04, styleIdx: 4 }],
            ["Credit Spread", { value: 0.02, styleIdx: 4 }],
            ["Bond Floor", Number(stubPv.toFixed(2))],
          ],
        },
      ]),
      "stub.xlsx",
    );
    expect(runConvertibleArbAudit({ xlsxModel: stubWb }).overallStatus).toBe("PASS");

    // RT130-14: materiality: 0 catches $400 break on $500M issue!
    const matWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Mat0",
          rows: [
            ["Par Face Value", 1000],
            ["Conversion Price", 50],
            ["Total Convertible Issue Size", 500_000_000],
            ["Underwriting Fees", 10_000_000],
            ["Net Convertible Proceeds", 490_000_400],
          ],
        },
      ]),
      "mat0.xlsx",
    );
    expect(runConvertibleArbAudit({ xlsxModel: matWb }, { materiality: 0 }).overallStatus).toBe("FAIL");

    // RT130-15: Literal string "#N/A" in Notes does NOT trigger Excel Formula Error Gate; quoted '0.00"%"' does NOT 100x-scale!
    const strNaWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "CleanNotes",
          rows: [
            ["Par Face Value", 1000],
            ["Conversion Price", 50],
            ["Conversion Ratio", 20],
            ["Notes", "#N/A"],
          ],
        },
      ]),
      "notes.xlsx",
    );
    // Simulate quoted "%" numFmt cell
    const cpnCell = { sheet: "CleanNotes", address: "B5", row: 5, col: 2, rawType: "number" as const, cachedValue: 2.5, evaluatedValue: 2.5, numFmt: '0.00"%"', numFmtScale: 1n, isPercentFmt: false, staleCheckStatus: "OK" as const };
    strNaWb.sheets[0]!.cells.set("A5", { sheet: "CleanNotes", address: "A5", row: 5, col: 1, rawType: "string", cachedValue: "Convertible Coupon Rate", evaluatedValue: "Convertible Coupon Rate", numFmtScale: 1n, isPercentFmt: false, staleCheckStatus: "OK" });
    strNaWb.sheets[0]!.cells.set("B5", cpnCell);
    const strRep = runConvertibleArbAudit({ xlsxModel: strNaWb });
    expect(strRep.overallStatus).toBe("PASS");
    expect(strRep.metrics.couponRatePct).toBeCloseTo(2.5, 4);
  });

  test("RT130-16 + RT130-17 + RT130-18 + RT130-19 + RT130-20: Currency/Markdown escaping, \u200B formula-injection neutralization, JPY PRICE 2-dec style, CLI sci-notation & Web formatters", async () => {
    const cleanWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "CB",
          rows: [
            ["Par Face Value", 1000],
            ["Conversion Price", 50],
            ["Conversion Ratio", 20],
            ["Convertible Bond Price", 105.25],
          ],
        },
      ]),
      "cb.xlsx",
    );
    // RT130-16: Untrusted opts.currency with pipes/newlines sanitized cleanly in Markdown!
    const repInj = runConvertibleArbAudit({ xlsxModel: cleanWb, sourceName: "[evil](https://x) <script>" }, { currency: "USD|INJ\n# HDR" });
    const md = renderConvertibleArbMarkdown(repInj);
    expect(md).not.toContain("\n# HDR");
    expect(md).not.toContain("USD|INJ");
    expect(md).not.toContain("<script>");
    expect(md).toContain("&lt;script&gt;");

    // RT130-17 & RT130-18: \u200B=CMD|... neutralized with leading "'" AND JPY Bond Price uses styleIdx 5 (not integer style 8)!
    const repJpy = runConvertibleArbAudit({ xlsxModel: cleanWb, sourceName: "\u200B=CMD|' /C calc'!A0" }, { currency: "JPY" });
    const xlsxBytes = exportConvertibleArbAuditXlsx(repJpy, { clientName: "\u200B=1+1" });
    const unzipped = unzipSync(xlsxBytes);
    const sheetXml = strFromU8(unzipped["xl/worksheets/sheet1.xml"]!);
    expect(sheetXml).toContain("&apos;=CMD|");
    expect(sheetXml).toContain("&apos;=1+1");
    expect(sheetXml).toContain('<c r="B12" s="5"><v>105.25</v></c>');

    // RT130-19: CLI accepts scientific notation (--materiality 1e6) & optional leading + (--min-carry-pct +1.5%)
    const dir = mkdtempSync(join(tmpdir(), "cf-rt130-"));
    try {
      const p = join(dir, "cb.xlsx");
      writeFileSync(p, buildCleanXlsxBytes([{ name: "S", rows: [["Par Face Value", 1000], ["Conversion Price", 50], ["Conversion Ratio", 20]] }]));
      expect(await runCli(["convarb", p, "--materiality", "1e6", "--min-carry-pct", "+1.5%"])).toBe(0);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }

    // RT130-20: Currency-aware PRICE formatter & Math.abs()-safe SHARES formatter
    expect(formatConvertibleArbPrice(1080, "USD")).toBe("$1,080.00");
    expect(formatConvertibleArbPrice(1080.5, "EUR")).toBe("€1,080.50");
    expect(formatConvertibleArbShares(-2_500_000)).toBe("-2.50M sh");
    expect(formatConvertibleArbShares(-5_000)).toBe("-5.00K sh");
  });
});
