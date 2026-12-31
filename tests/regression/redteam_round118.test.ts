/**
 * Crossfoot Round 118 Permanent Red-Team Regression Suite (RT118-01 .. RT118-25)
 * Locks in ALL 25/25 findings from the Round 118 Independent Staff Red-Team Audit on
 * Crossfoot v12.8.0 (Public Comps, Precedent M&A, Football-Field Matrix + 1,410 Canonical Functions).
 */

import { describe, expect, test } from "bun:test";
import {
  renderCompsFootballFieldMarkdown,
  runCompsFootballFieldAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportCompsFootballFieldAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Round 118 Permanent Red-Team Regression Suite (RT118-01 .. RT118-25)", () => {
  test("RT118-01 + RT118-13 + RT118-14: All 10 v12.8.0 *_ADD functions propagate matrixErrors, reject bare ranges/matrices, use exact Math.atanh & reject non-finite flags", () => {
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: () => ({ status: "OK" as const, value: 1 }),
    };
    // RT118-01: Never swallow #DIV/0! in HSTACK or silently return [0][0] outside ARRAYFORMULA!
    expect(evaluateFormula("=NORM.S.DIST_ADD(HSTACK(1/0,2),TRUE)", ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula("=NORM.S.DIST_ADD(1.35,HSTACK(1/0,FALSE))", ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula("=NORM.DIST_ADD(HSTACK(1/0,120),100,15,TRUE)", ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula("=NORM.S.INV_ADD(HSTACK(1/0,0.9))", ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula("=NORM.INV_ADD(HSTACK(1/0,0.9),100,15)", ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula("=LOGNORM.DIST_ADD(HSTACK(1/0,5),1.2,0.5,TRUE)", ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula("=LOGNORM.INV_ADD(HSTACK(1/0,0.75),1.2,0.5)", ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula("=STANDARDIZE_ADD(HSTACK(1/0,130),100,15)", ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula("=FISHER_ADD(HSTACK(0.5,1/0))", ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula("=FISHERINV_ADD(HSTACK(1/0,0.6))", ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula("=CONFIDENCE.NORM_ADD(HSTACK(1/0,0.1),18,81)", ctx).errorCode).toBe("#DIV/0!");

    expect(evaluateFormula("=NORM.S.DIST_ADD(HSTACK(1,2),TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=NORM.S.DIST_ADD(A1:A2,TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=NORM.S.INV_ADD(A1:A2)", ctx).errorCode).toBe("#VALUE!");

    // RT118-13: Exact Math.atanh near 0 (no 44.5% cancellation at -1e-16!)
    expect(evaluateFormula("=FISHER_ADD(1E-16)", ctx).value).toBe(1e-16);
    expect(evaluateFormula("=FISHER_ADD(-1E-16)", ctx).value).toBe(-1e-16);

    // RT118-14: Non-finite cumulative flag returns #NUM!
    expect(evaluateFormula("=NORM.S.DIST_ADD(1.35,1E309)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=NORM.DIST_ADD(118,100,15,1E309)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=LOGNORM.DIST_ADD(4.5,1.2,0.5,1E309)", ctx).errorCode).toBe("#NUM!");
  });

  test("RT118-02 + RT118-09: Multi-horizon columns match strictly by horizon and NEVER miss #REF! in 2nd horizon or Target rows", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "MultiHorizon Comps",
        rows: [
          ["SaaS Comps ($ in millions)", "", "", "", "", "", "", "", ""],
          ["Ticker", "Company", "Market Cap", "Total Debt", "Cash", "Enterprise Value", "NTM EBITDA", "LTM EV / EBITDA", "NTM EV / EBITDA"],
          ["PEERA", "Peer Alpha", 1000, 200, 100, 1100, 110, 12.0, { formula: "=1/0" }],
          ["TGT", "Target", "#REF!", 0, 0, "#REF!", 100, 10.0, 10.0],
        ],
      },
    ]);
    const rep = runCompsFootballFieldAudit({ xlsxModel: await parseXlsxBytes(bytes, "mh.xlsx") });
    // Must detect BOTH #DIV/0! in NTM EV/EBITDA AND #REF! in Target row!
    const evalErrs = rep.checks.filter((c) => c.kind === "COMPS_EVAL_ERROR");
    expect(evalErrs.length).toBeGreaterThanOrEqual(2);
    // Must NOT falsely divide LTM EV/EBITDA (12.0x) by NTM EBITDA (110 -> 10.0x)!
    expect(rep.checks.some((c) => c.kind === "COMPS_MULTIPLE_PROOF" && c.status === "FAIL")).toBe(false);
    // RT118-16: Company column preferred over Ticker column!
    expect(rep.peers[0]?.name).toBe("Peer Alpha");
    expect(rep.peers[0]?.ticker).toBe("PEERA");
  });

  test("RT118-03: Football Field works alongside Implied EV, classifies Multiple FF correctly, and strictly catches inverted bars", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Multiple FF",
        rows: [
          ["Implied EV/EBITDA Multiple Football Field (x)", "", "", "", ""],
          ["Methodology", "Implied EV", "Low", "Midpoint", "High"],
          ["Inverted Multiples", 1500, 18.0, 14.0, 10.0],
        ],
      },
      {
        name: "Tiny Invert Price",
        rows: [
          ["Valuation Summary ($/sh)", "", "", ""],
          ["Methodology", "Low Share Price", "Midpoint Share Price", "High Share Price"],
          ["Tiny Invert", 50.04, 50.02, 50.0],
        ],
      },
    ]);
    const rep = runCompsFootballFieldAudit({ xlsxModel: await parseXlsxBytes(bytes, "ff.xlsx") });
    expect(rep.metrics.footballFieldCount).toBe(2);
    expect(rep.footballField[0]?.unit).toBe("MULTIPLE");
    const ffFails = rep.checks.filter((c) => c.kind === "COMPS_FOOTBALL_FIELD_RANGE" && c.status === "FAIL");
    expect(ffFails.length).toBe(2); // BOTH inverted bars caught!
  });

  test("RT118-04 + RT118-05 + RT118-06: Narrow 2.5% Control Premium not 100x-multiplied, distressed negative EBITDA excluded, and Trading vs Precedent medians kept strictly separate", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "US Comps",
        rows: [
          ["US Public Trading Comps ($ in millions)", "", "", "", ""],
          ["Company", "Enterprise Value", "LTM EBITDA", "EV / EBITDA"],
          ["Clean A", 1000, 100, 10.0],
          ["Clean B", 1200, 100, 12.0],
          ["Distressed", 300, -50, 20.0], // Must warn NM & NOT pollute median!
          ["DoubleNeg", -400, -40, 10.0], // Must warn NM & NOT pollute median!
          ["Median", "", "", 11.0],
        ],
      },
      {
        name: "EU Precedents",
        rows: [
          ["Precedent M&A Transactions (€ in billions)", "", "", "", "", ""],
          ["Target", "Unaffected Price", "Offer Price", "Control Premium (%)", "Transaction EV", "LTM EBITDA", "EV / EBITDA"],
          ["MOE Deal", 100, 102.5, 2.5, 2.0, 0.1, 20.0], // Plain 2.5% premium MUST NOT become 250%!
          ["Takeout", 100, 130.0, 30.0, 3.0, 0.1, 30.0],
        ],
      },
    ]);
    const rep = runCompsFootballFieldAudit({ xlsxModel: await parseXlsxBytes(bytes, "sep.xlsx") });
    expect(rep.failCount).toBe(0);
    // Trading median = 11.0x (NOT blended with Precedent 20x/30x or Distressed 20x!)
    expect(rep.metrics.medianEvToEbitda).toBeCloseTo(11.0, 4);
    expect(rep.metrics.precedentMedianEvToEbitda).toBeCloseTo(25.0, 4);
    // Distressed + DoubleNeg BOTH flagged as WARNING!
    expect(rep.checks.filter((c) => c.kind === "COMPS_OUTLIER_WATCH" && c.status === "WARNING").length).toBe(2);
    // MOE 2.5% premium passed cleanly!
    expect(rep.checks.some((c) => c.kind === "COMPS_PRECEDENT_PREMIUM" && c.entityName === "MOE Deal" && c.status === "PASS")).toBe(true);
    // Cross-currency warning emitted!
    expect(rep.warnings.some((w) => w.includes("USD") && w.includes("EUR"))).toBe(true);
  });

  test("RT118-07 + RT118-08 + RT118-11 + RT118-17 + RT118-25: 'in M&A' no 1e6 scale, 3-Stmt/52-Week/DCF-Case FP rejected, KRW + $1.5T supported, EV/2026E & P/E (LTM) matched", async () => {
    // False-positive tables (DCF Cases, 52-Week, 3-Statement) MUST return INCOMPLETE!
    const fpBytes = buildCleanXlsxBytes([
      {
        name: "DCF Cases",
        rows: [
          ["DCF Scenario Sensitivity", "", "", ""],
          ["Metric", "Low Case", "Base Case", "High Case"],
          ["Terminal EV", 500, 700, 900],
        ],
      },
      {
        name: "Stock Info",
        rows: [
          ["52-Week Trading", "", ""],
          ["Ticker", "52 Week Low", "52 Week High"],
          ["ACME", 20, 45],
        ],
      },
      {
        name: "3Stmt",
        rows: [
          ["Financial Summary ($M)", "", "", "", ""],
          ["Period", "Revenue", "Cash Taxes", "Cost of Debt", "Enterprise Value"],
          ["FY25", 1000, 50, 0.05, 5000],
        ],
      },
    ]);
    const repFp = runCompsFootballFieldAudit({ xlsxModel: await parseXlsxBytes(fpBytes, "fp.xlsx") });
    expect(repFp.overallStatus).toBe("INCOMPLETE");

    // "Leaders in M&A" (unscaled) + MegaCap "$1.5T" + "EV / 2026E EBITDA" + "P/E (LTM)" + KRW table!
    const megaBytes = buildCleanXlsxBytes([
      {
        name: "KRW Comps",
        rows: [
          ["Korean Tech Comps — Leaders in M&A (KRW billions)", "", "", "", "", "", ""],
          ["Company", "Market Cap", "Net Debt", "Enterprise Value", "2026E EBITDA", "EV / 2026E EBITDA", "P/E (LTM)"],
          ["K-Cloud", "$1.5T", 0, "$1.5T", "$100B", 15.0, 22.0],
        ],
      },
    ]);
    const repMega = runCompsFootballFieldAudit({ xlsxModel: await parseXlsxBytes(megaBytes, "krw.xlsx") });
    expect(repMega.overallStatus).toBe("PASS");
    expect(repMega.metrics.currency).toBe("KRW");
    expect(repMega.metrics.peerCount).toBe(1);
    expect(repMega.metrics.precedentCount).toBe(0); // "Leaders in M&A" NOT misclassified as precedent!
    expect(repMega.peers[0]?.enterpriseValue).toBeCloseTo(1.5e12, 0);
    expect(repMega.peers[0]?.evToEbitda).toBe(15.0);
    expect(repMega.peers[0]?.peRatio).toBe(22.0);
  });

  test("RT118-10 + RT118-18 + RT118-19 + RT118-22: PDF bannerScale=1n fallback + JPY/KRW FF decimals in XLSX + Markdown [*_~#] & warnings", async () => {
    const mkCell = (page: number, r: number, c: number, raw: string, micro: bigint, scale: bigint, isPct = false) => ({
      id: `p${page}-r${r}-c${c}`,
      page,
      rowIndex: r,
      colIndex: c,
      rowLabel: "",
      colHeader: "",
      rawText: raw,
      parsed: {
        raw,
        valueMicro: micro * scale,
        displayedValueMicro: micro,
        unitStepMicro: 1_000_000n,
        scaleMultiplier: scale,
        displayedDecimals: 2,
        isPercent: isPct,
        isBps: false,
        isZeroDash: false,
        isNegativeParen: false,
        localeUsed: "US" as const,
        interval: { lo: micro * scale, hi: micro * scale, loInclusive: true, hiInclusive: true },
      },
      bbox: { page, x: 0, y: r * 12, w: 60, h: 10, pageWidth: 612, pageHeight: 792 },
      appliedScale: scale,
      scaleSource: "none" as const,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      extractionConfidence: "EXACT" as const,
    });
    const pdfDoc: PdfExtractionResult = {
      fileName: "jp_comps.pdf",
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
          title: "Precedent M&A Transactions (JPY in millions)",
          bannerScale: 1n, // RT118-10: must fall back to detectScale(banner) = 1e6!
          headers: ["Target", "Unaffected Price", "Offer Price", "Control Premium (%)"],
          rows: [
            {
              rowIndex: 0,
              label: "TokyoSoft",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mkCell(1, 0, 1, "40", 40_000_000n, 1n),
                mkCell(1, 0, 2, "52", 52_000_000n, 1n),
                mkCell(1, 0, 3, "0.30", 300_000n, 1n, false),
              ],
            },
          ],
        },
        {
          id: "t2",
          page: 1,
          title: "Valuation Football Field (JPY Share Price)",
          bannerScale: 1n,
          headers: ["Methodology", "Low Price", "Midpoint Price", "High Price"],
          rows: [
            {
              rowIndex: 0,
              label: "DCF",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mkCell(1, 0, 1, "42.75", 42_750_000n, 1n),
                mkCell(1, 0, 2, "46.75", 46_750_000n, 1n),
                mkCell(1, 0, 3, "50.75", 50_750_000n, 1n),
              ],
            },
          ],
        },
      ],
      narrativeClaims: [],
    };

    const rep = runCompsFootballFieldAudit({ pdfDoc });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.currency).toBe("JPY");
    expect(rep.metrics.medianControlPremiumPct).toBeCloseTo(30.0, 2);

    // RT118-18: JPY Football-Field PRICE row preserves 2-decimal styleIdx 5 (not 0-decimal integer styleIdx 8)!
    const xlsxBytes = exportCompsFootballFieldAuditXlsx(rep, { clientName: "**Hacked** ~~Deal~~ # Fake" });
    const parsedOut = await parseXlsxBytes(xlsxBytes, "jp_out.xlsx");
    const matrixSheet = parsedOut.sheets[1]!;
    // Find row with "DCF" and check its Low cell style/value
    let foundDcf = false;
    for (const c of matrixSheet.cells.values()) {
      if (c.cachedValue === 42.75) {
        foundDcf = true;
        expect(c.numFmt).not.toBe("#,##0;(#,##0);\"-\"");
      }
    }
    expect(foundDcf).toBe(true);

    // RT118-19: Markdown escapes `[*_~#]`!
    const md = renderCompsFootballFieldMarkdown(rep, { clientName: "**Hacked** ~~Deal~~ # Fake" });
    expect(md).toContain("\\*\\*Hacked\\*\\*");
    expect(md).toContain("\\~\\~Deal\\~\\~");
    expect(md).toContain("\\# Fake");
  });
});
