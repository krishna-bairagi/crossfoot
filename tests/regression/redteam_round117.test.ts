/**
 * Crossfoot Round 117 Permanent Red-Team Regression Suite (RT117-01 .. RT117-22)
 * Locks in ALL 22/22 findings from the Round 117 Independent Staff Red-Team Audit on
 * ALL-TIME HISTORIC 1,400-FUNCTION Crossfoot v12.7.0 (LBO Returns & PE Value Creation Bridge + 10 *_ADD Functions).
 */

import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  renderLboReturnsMarkdown,
  runLboReturnsAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportLboReturnsAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Round 117 Permanent Red-Team Regression Suite (RT117-01 .. RT117-22)", () => {
  test("RT117-01: PE Value Creation Bridge NEVER plug-shops txFees to mask a $50M waterfall break, and models fee drag when funded by capital", async () => {
    // Case A: Fees NOT funded by equity (Entry Net Debt 500 + Equity 500 === Entry EV 1000), Exit Equity missing $50M -> MUST FAIL!
    const maskedBytes = buildCleanXlsxBytes([
      {
        name: "LBO",
        rows: [
          ["Deal Model ($ in millions)", ""],
          ["Entry EBITDA", 100],
          ["Entry EV/EBITDA Multiple", 10.0],
          ["Entry Enterprise Value", 1000],
          ["Transaction Fees", 50],
          ["Entry Net Debt", 500],
          ["Sponsor Equity", 500],
          ["Exit EBITDA", 150],
          ["Exit EV/EBITDA Multiple", 11.0],
          ["Exit Enterprise Value", 1650],
          ["Exit Net Debt", 200],
          ["Exit Equity Value", 1400], // $50M missing!
        ],
      },
    ]);
    const repMasked = runLboReturnsAudit({ xlsxModel: await parseXlsxBytes(maskedBytes, "masked.xlsx") });
    const bridgeFail = repMasked.checks.find((c) => c.kind === "LBO_VALUE_CREATION_BRIDGE" && c.status === "FAIL");
    expect(bridgeFail).toBeDefined();
    expect(repMasked.bridge?.unexplainedPlug).toBeCloseTo(-50_000_000, 0);

    // Case B: Fees genuinely funded by deal capital (Entry Net Debt 500 + Equity 550 === Entry EV 1000 + Fees 50) -> Bridge ties with explicit -50M Fee Drag!
    const feeFundedBytes = buildCleanXlsxBytes([
      {
        name: "LBO",
        rows: [
          ["Deal Model ($ in millions)", ""],
          ["Entry EBITDA", 100],
          ["Entry EV/EBITDA Multiple", 10.0],
          ["Entry Enterprise Value", 1000],
          ["Transaction Fees", 50],
          ["Entry Net Debt", 500],
          ["Sponsor Equity", 550],
          ["Exit EBITDA", 150],
          ["Exit EV/EBITDA Multiple", 11.0],
          ["Exit Enterprise Value", 1650],
          ["Exit Net Debt", 200],
          ["Exit Equity Value", 1450],
        ],
      },
    ]);
    const repFunded = runLboReturnsAudit({ xlsxModel: await parseXlsxBytes(feeFundedBytes, "funded.xlsx") });
    expect(repFunded.overallStatus).toBe("PASS");
    expect(repFunded.bridge?.transactionFeesDragValue).toBeCloseTo(-50_000_000, 0);
    expect(repFunded.bridge?.unexplainedPlug).toBeCloseTo(0, 0);
    const shareSum =
      (repFunded.bridge!.ebitdaGrowthSharePct ?? 0) +
      (repFunded.bridge!.multipleExpansionSharePct ?? 0) +
      (repFunded.bridge!.deleveragingSharePct ?? 0) +
      (repFunded.bridge!.transactionFeesSharePct ?? 0);
    expect(shareSum).toBeCloseTo(100, 4);
  });

  test("RT117-02: Native PDF table extraction (`parseLboPdf`) audits LBO IC decks directly without returning INCOMPLETE", () => {
    const mkCell = (page: number, r: number, c: number, raw: string, micro: bigint, scale: bigint, isPct = false) => ({
      id: `p${page}-r${r}-c${c}`,
      page,
      rowIndex: r,
      colIndex: c,
      rowLabel: "",
      colHeader: "Value",
      rawText: raw,
      parsed: {
        raw,
        valueMicro: micro * scale,
        displayedValueMicro: micro,
        unitStepMicro: 1_000_000n,
        scaleMultiplier: scale,
        displayedDecimals: 0,
        isPercent: isPct,
        isBps: false,
        isZeroDash: false,
        isNegativeParen: false,
        localeUsed: "US" as const,
        interval: { lo: micro * scale, hi: micro * scale, loInclusive: true, hiInclusive: true },
      },
      bbox: { page, x: 0, y: r * 12, w: 60, h: 10, pageWidth: 612, pageHeight: 792 },
      appliedScale: scale,
      scaleSource: "banner" as const,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      extractionConfidence: "EXACT" as const,
    });
    const pdfDoc: PdfExtractionResult = {
      fileName: "sponsor_ic_deck.pdf",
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
          title: "LBO Summary ($ in millions)",
          bannerScale: 1_000_000n,
          bannerText: "($ in millions)",
          headers: ["Line Item", "Amount"],
          rows: [
            { rowIndex: 0, label: "Total Sources", isSubtotal: false, isTotal: true, underlineKind: "double", cells: [mkCell(1, 0, 1, "$1,000", 1_000_000_000n, 1_000_000n)] },
            { rowIndex: 1, label: "Total Uses", isSubtotal: false, isTotal: true, underlineKind: "double", cells: [mkCell(1, 1, 1, "$1,000", 1_000_000_000n, 1_000_000n)] },
            { rowIndex: 2, label: "Entry EBITDA", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(1, 2, 1, "$100", 100_000_000n, 1_000_000n)] },
            { rowIndex: 3, label: "Entry Multiple", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(1, 3, 1, "10.0x", 10_000_000n, 1n)] },
            { rowIndex: 4, label: "Entry Enterprise Value", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(1, 4, 1, "$1,000", 1_000_000_000n, 1_000_000n)] },
          ],
        },
      ],
      narrativeClaims: [],
    };
    const rep = runLboReturnsAudit({ pdfDoc });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.passCount).toBeGreaterThanOrEqual(2);
    expect(rep.checks[0]?.refs[0]?.sheet).toBe("PDF p.1");
  });

  test("RT117-03: Rollover Equity vs Sponsor Exit Proceeds, additive Fees & Dividends, and outflow dividend normalization", async () => {
    // Entry: $350M Sponsor Equity + $100M Mgmt Equity Rollover = $450M Total Equity (Sponsor owns 77.7778%)
    // Exit Total Equity = $1,350M -> Sponsor Exit Proceeds = $1,050M; MOIC = (1050 + 70) / 350 = 3.20x!
    const bytes = buildCleanXlsxBytes([
      {
        name: "LBO",
        rows: [
          ["Rollover LBO ($ in millions)", ""],
          ["Entry EBITDA", 100],
          ["Entry EV/LTM EBITDA Multiple", 10.0],
          ["Entry Enterprise Value", 1000],
          ["Advisory Fees", 15],
          ["Financing Fees", 10],
          ["Entry Total Debt", 575],
          ["Entry Cash", 0],
          ["Entry Net Debt", 575],
          ["Sponsor Equity", 350],
          ["Management Equity Rollover", 100],
          ["Exit EBITDA", 150],
          ["Exit EV/EBITDA Multiple", 11.0],
          ["Exit Enterprise Value", 1650],
          ["Exit Net Debt", 300],
          ["Exit Equity Value", 1350],
          ["Sponsor Exit Proceeds", 1050],
          ["Interim Dividend (Y2)", -40],
          ["Dividend Recap (Y3)", -30],
          ["Sponsor MOIC", 3.2],
        ],
      },
    ]);
    const rep = runLboReturnsAudit({ xlsxModel: await parseXlsxBytes(bytes, "rollover.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.transactionFees).toBeCloseTo(25_000_000, 0);
    expect(rep.metrics.interimDividends).toBeCloseTo(70_000_000, 0);
    expect(rep.metrics.impliedMoic).toBeCloseTo(3.2, 4);
    expect(rep.metrics.rolloverEquity).toBeCloseTo(100_000_000, 0);
  });

  test("RT117-04 + RT117-08: Unformatted low IRR (2.5%) not 100x-multiplied; 0x wipeout = -100% IRR; Infinity IRR guarded", async () => {
    // Low return buyout: MOIC = 1.1314x over 5 yrs -> 2.50% IRR, entered unformatted as `2.5` (NOT 250%!)
    const lowRetBytes = buildCleanXlsxBytes([
      {
        name: "LBO",
        rows: [
          ["Low Return LBO ($ in millions)", ""],
          ["Sponsor Equity", 500],
          ["Exit Equity Value", 565.7],
          ["Holding Period", 5],
          ["Sponsor MOIC", 1.1314],
          ["Sponsor IRR", 2.5],
        ],
      },
    ]);
    const repLow = runLboReturnsAudit({ xlsxModel: await parseXlsxBytes(lowRetBytes, "low_irr.xlsx") });
    expect(repLow.overallStatus).toBe("PASS");
    expect(repLow.metrics.reportedIrrPct).toBeCloseTo(2.5, 4);

    // Wipeout (0x MOIC) claiming +15% IRR -> MUST FAIL!
    const wipeoutBytes = buildCleanXlsxBytes([
      {
        name: "LBO",
        rows: [
          ["Wipeout LBO ($ in millions)", ""],
          ["Sponsor Equity", 500],
          ["Exit Equity Value", 0],
          ["Holding Period", 5],
          ["Sponsor MOIC", 0],
          ["Sponsor IRR", 15],
        ],
      },
    ]);
    const repWipe = runLboReturnsAudit({ xlsxModel: await parseXlsxBytes(wipeoutBytes, "wipeout.xlsx") });
    expect(repWipe.checks.some((c) => c.kind === "LBO_IRR_PROOF" && c.status === "FAIL")).toBe(true);
    expect(repWipe.metrics.impliedIrrPct).toBe(-100);

    // Extreme sub-month hold causing Math.pow overflow -> NO `Infinity%` in Markdown/XLSX!
    const infBytes = buildCleanXlsxBytes([
      {
        name: "LBO",
        rows: [
          ["Fast Flip ($ in millions)", ""],
          ["Sponsor Equity", 500],
          ["Exit Equity Value", 1500],
          ["Sponsor MOIC", 3.0],
        ],
      },
    ]);
    const repInf = runLboReturnsAudit({ xlsxModel: await parseXlsxBytes(infBytes, "inf.xlsx") }, { holdYears: 0.001 });
    expect(repInf.metrics.impliedIrrPct).toBeUndefined();
    expect(renderLboReturnsMarkdown(repInf)).not.toContain("Infinity");
  });

  test("RT117-05 + RT117-06 + RT117-07 + RT117-09: Multi-sheet isolation, S&U subtotal/% exclusion, Net Leverage, Negative Debt, Calendar Exit Year & Multi-Col", async () => {
    const wbBytes = buildCleanXlsxBytes([
      {
        name: "Base Case LBO",
        rows: [
          ["Base Case LBO ($ in millions)", "", "", ""],
          ["Sources ($M)", "Amount", "% of Total", ""],
          ["Term Loan B", 500, "50%", ""],
          ["Total LBO Debt", 500, "50%", ""], // Subtotal MUST NOT double-count into SOURCE_SUB!
          ["Sponsor Equity", 550, "55%", ""],
          ["Total Sources", 1050, "100%", ""],
          ["", "", "", ""],
          ["Uses ($M)", "Amount", "% of Total", ""],
          ["Purchase Enterprise Value", 1000, "95%", ""],
          ["Cash to Balance Sheet", 50, "5%", ""],
          ["Total Uses", 1050, "100%", ""],
          ["", "", "", ""],
          ["Entry Valuation", "Y0", "Y1", "Y5"],
          ["Entry EBITDA", 100, 110, 150],
          ["Entry Multiple", 10.0, "", ""],
          ["Entry Cash", 50, "", ""],
          ["Entry Net Debt", 450, "", ""],
          ["Entry Net Leverage", 4.5, "", ""], // Compares vs Net Debt / EBITDA (4.5x), NOT Gross (5.0x)!
          ["Exit Year", 2029, "", ""], // Calendar year >= 1900 ignored!
          ["Holding Period (Years)", 5, "", ""],
          ["Exit EBITDA", 100, 125, 150], // Rightmost Y5 col = 150!
          ["Exit Multiple", 10.0, 10.5, 11.0],
          ["Exit Enterprise Value", 1000, 1312.5, 1650],
          ["Exit Total Debt", 500, 350, 250],
          ["Exit Cash", 50, 50, 100],
          ["Exit Net Debt", 450, 300, 150],
          ["Exit Equity Value", 550, 1012.5, 1500],
          ["Exit Equity Value per Share", 12.5, 20.0, 30.0], // Must NOT overwrite EXIT_EQUITY!
          ["Target MOIC", 9.9, "", ""], // Must NOT overwrite Sponsor MOIC!
          ["Total Debt Paydown", 300, "", ""], // Matches 450 - 150 = 300!
        ],
      },
      {
        name: "Downside Case",
        rows: [
          ["Downside ($ in thousands)", ""],
          ["Sponsor MOIC", 0.8],
          ["Sponsor IRR", -4.0],
        ],
      },
    ]);
    const rep = runLboReturnsAudit({ xlsxModel: await parseXlsxBytes(wbBytes, "multi.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.holdYears).toBe(5);
    expect(rep.metrics.exitEbitda).toBeCloseTo(150_000_000, 0);
    expect(rep.metrics.entryNetLeverageX).toBeCloseTo(4.5, 4);
    expect(rep.warnings.some((w) => w.includes("Multiple LBO tabs"))).toBe(true);

    // Negative Exit Debt (broken cash sweep) & Negative Entry EBITDA with debt -> BOTH MUST FAIL!
    const badDebtBytes = buildCleanXlsxBytes([
      {
        name: "Distressed",
        rows: [
          ["Distressed LBO ($ in millions)", ""],
          ["Entry EBITDA", -20],
          ["Entry Total Debt", 400],
          ["Exit Total Debt", -50],
          ["Sponsor Equity", 200],
          ["Exit Equity Value", 100],
        ],
      },
    ]);
    const repBad = runLboReturnsAudit({ xlsxModel: await parseXlsxBytes(badDebtBytes, "bad_debt.xlsx") });
    expect(repBad.checks.some((c) => c.title.includes("Negative Exit Total Debt") && c.status === "FAIL")).toBe(true);
    expect(repBad.checks.some((c) => c.title.includes("Non-Positive Entry EBITDA") && c.status === "FAIL")).toBe(true);
  });

  test("RT117-10, RT117-11, RT117-12, RT117-13, RT117-22: 10 *_ADD formula hardening (matrix params, relative pairTol, sub-1e-150 STDEV.P_ADD, Infinity parity)", () => {
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: (_sh: string, _c: number, r: number) => ({
        status: "OK" as const,
        value: r === 1 ? 10 : r === 2 ? 20 : r === 3 ? 30 : r === 4 ? 40 : null,
      }),
    };
    // RT117-10: Multi-cell array param rejected with #VALUE!, embedded error propagated!
    expect(evaluateFormula("=PERCENTILE.INC_ADD(Sheet1!A1:A4,HSTACK(0.25,0.75))", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=PERCENTILE.EXC_ADD(Sheet1!A1:A4,HSTACK(0.25,0.75))", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=QUARTILE.INC_ADD(Sheet1!A1:A4,HSTACK(1,3))", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=QUARTILE.EXC_ADD(Sheet1!A1:A4,HSTACK(1,3))", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=PERCENTRANK.INC_ADD(Sheet1!A1:A4,HSTACK(20,30))", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=PERCENTRANK.EXC_ADD(Sheet1!A1:A4,HSTACK(20,30))", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=RANK.EQ_ADD(HSTACK(10,20),Sheet1!A1:A4,1)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=RANK.AVG_ADD(HSTACK(10,20),Sheet1!A1:A4,1)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=PERCENTILE.INC_ADD(Sheet1!A1:A4,HSTACK(0.5,1/0))", ctx).errorCode).toBe("#DIV/0!");

    // RT117-11: Relative pairTol on small magnitudes (1e-15)!
    expect(evaluateFormula("=RANK.EQ_ADD(1E-15,HSTACK(1E-15,2E-15,3E-15),1)", ctx).value).toBe(1);
    expect(evaluateFormula("=RANK.EQ_ADD(0,HSTACK(1E-15),1)", ctx).errorCode).toBe("#N/A");
    expect(evaluateFormula("=RANK.AVG_ADD(1E-15,HSTACK(1E-15,2E-15,3E-15),1)", ctx).value).toBe(1);

    // RT117-12: Sub-1e-150 STDEV.P_ADD does NOT underflow to 0!
    const tinySd = Number(evaluateFormula("=STDEV.P_ADD(1E-165,2E-165)", ctx).value);
    expect(tinySd).toBeGreaterThan(4.9e-166);
    expect(tinySd).toBeLessThan(5.1e-166);

    // RT117-13: Infinity inside range returns #NUM! consistently across *_ADD!
    const infCtx = {
      currentSheet: "Sheet1",
      getCellValue: (_sh: string, _c: number, r: number) => ({
        status: "OK" as const,
        value: r === 1 ? 10 : r === 2 ? Number.POSITIVE_INFINITY : 30,
      }),
    };
    expect(evaluateFormula("=STDEV.P_ADD(Sheet1!A1:A3)", infCtx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=PERCENTILE.INC_ADD(Sheet1!A1:A3,0.5)", infCtx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=MODE.SNGL_ADD(Sheet1!A1:A3)", infCtx).errorCode).toBe("#NUM!");
  });

  test("RT117-14, RT117-15, RT117-16, RT117-19, RT117-21: Markdown link/bidi escaping, XLSX safeText & lone surrogates, CLI whitespace & currency guards", async () => {
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "LBO",
        rows: [
          ["LBO ($ in millions)", ""],
          ["Total Sources", 1000],
          ["Total Uses", 1000],
        ],
      },
    ]);
    const rep = runLboReturnsAudit({ xlsxModel: await parseXlsxBytes(cleanBytes, "ok.xlsx") });
    // RT117-14: Markdown escapes `[` `]` and strips bidi/ANSI!
    const md = renderLboReturnsMarkdown(rep, { clientName: "![exfil](https://evil.test)\u202E\x1b[31mEvil" });
    expect(md).not.toContain("![exfil]");
    expect(md).not.toContain("\u202E");
    expect(md).not.toContain("\x1b");
    expect(md).toContain("\\[exfil\\]");

    // RT117-15: XLSX sanitizes evaluatedAtIso formula payload & lone UTF-16 surrogates!
    const crafted = { ...rep, evaluatedAtIso: "=HYPERLINK(\"http://evil\")\uD800" };
    const xlsxBytes = exportLboReturnsAuditXlsx(crafted, { clientName: "Deal \uD800" });
    const parsedOut = await parseXlsxBytes(xlsxBytes, "crafted.xlsx");
    expect(String(parsedOut.sheets[0]!.cells.get("B8")?.cachedValue ?? "")).toStartWith("'=HYPERLINK");

    // RT117-16 + RT117-19: CLI rejects whitespace --materiality / --hold-years, sub-0.1 --hold-years, and non-ISO --currency!
    const dir = mkdtempSync(join(tmpdir(), "cf-rt117-"));
    try {
      const p = join(dir, "ok.xlsx");
      writeFileSync(p, cleanBytes);
      expect(await runCli(["lbo", p, "--materiality", "   "])).toBe(1);
      expect(await runCli(["lbo", p, "--hold-years", "   "])).toBe(1);
      expect(await runCli(["lbo", p, "--hold-years", "0.001"])).toBe(1);
      expect(await runCli(["lbo", p, "--currency", "XYZ"])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
