/**
 * Round 122 Permanent Independent Staff Red-Team Regression Suite (RT122-01 .. RT122-24)
 * Crossfoot v13.2.0 — 1,450 Canonical Functions + Institutional NWC Peg, CCC & Closing Purchase Price True-Up Engine
 */

import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  detectRowScaleOverride,
  parseFinancialNumber,
  runNwcPegTrueUpAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportNwcPegTrueUpAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Round 122 Permanent Red-Team Regression Suite (RT122-01 .. RT122-24)", () => {
  test("RT122-01 + RT122-02: PDF NWC never double-scales or fabricates NWC on generic BS; DSO/DIO/DPO exempt from row scale; footnote (b)/(m)/(k) never rescales sheet", async () => {
    expect(detectRowScaleOverride("DSO (Days Sales Outstanding)")).toBe(1n);
    expect(detectRowScaleOverride("DIO")).toBe(1n);
    expect(detectRowScaleOverride("DPO")).toBe(1n);
    expect(detectRowScaleOverride("Cash Conversion Cycle (CCC)")).toBe(1n);

    const makeCell = (rowIdx: number, colIdx: number, rowLabel: string, raw: string, bannerScale: bigint) => {
      const override = detectRowScaleOverride(rowLabel);
      const scale = override ?? bannerScale;
      const parsed = parseFinancialNumber(raw, { bannerScale: scale })!;
      return {
        id: `c-${rowIdx}-${colIdx}`,
        page: 1,
        rowIndex: rowIdx,
        colIndex: colIdx,
        rowLabel,
        colHeader: "Closing ($mm)",
        rawText: raw,
        parsed,
        bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
        appliedScale: scale,
        scaleSource: (override ? "row_override" : "banner") as "row_override" | "banner",
        isSubtotal: false,
        isTotal: false,
        underlineKind: "none" as const,
        extractionConfidence: "EXACT" as const,
      };
    };

    // Generic scaled Balance Sheet PDF MUST return INCOMPLETE (never fabricated "NWC Schedule"!)
    const bsPdf: PdfExtractionResult = {
      fileName: "bs.pdf",
      sha256Hex: "00",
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
          title: "Consolidated Balance Sheet ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Line Item", "Closing ($mm)"],
          rows: [
            { rowIndex: 0, label: "Cash", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [makeCell(0, 0, "Cash", "15", 1_000_000n)] },
            { rowIndex: 1, label: "Accounts Receivable", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [makeCell(1, 0, "Accounts Receivable", "50", 1_000_000n)] },
            { rowIndex: 2, label: "Total Current Assets", isSubtotal: false, isTotal: true, underlineKind: "double", cells: [makeCell(2, 0, "Total Current Assets", "65", 1_000_000n)] },
          ],
        },
      ],
      narrativeClaims: [],
      warnings: [],
    };
    expect(runNwcPegTrueUpAudit({ pdfDoc: bsPdf }).overallStatus).toBe("INCOMPLETE");

    // Genuine NWC PDF table with ($ in millions) MUST NOT double-scale AR ($50M) or scale DSO (50d)!
    const nwcPdf: PdfExtractionResult = {
      fileName: "nwc.pdf",
      sha256Hex: "11",
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      allNumericCells: [],
      tables: [
        {
          id: "t2",
          page: 1,
          title: "Net Working Capital Schedule ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Metric", "Closing ($mm)"],
          rows: [
            { rowIndex: 0, label: "Accounts Receivable", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [makeCell(0, 0, "Accounts Receivable", "50", 1_000_000n)] },
            { rowIndex: 1, label: "LTM Revenue", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [makeCell(1, 0, "LTM Revenue", "365", 1_000_000n)] },
            { rowIndex: 2, label: "DSO (Days Sales Outstanding)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [makeCell(2, 0, "DSO (Days Sales Outstanding)", "50.0", 1_000_000n)] },
          ],
        },
      ],
      narrativeClaims: [],
      warnings: [],
    };
    const pdfRep = runNwcPegTrueUpAudit({ pdfDoc: nwcPdf });
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.metrics.accountsReceivable).toBeCloseTo(50e6, 0);
    expect(pdfRep.metrics.computedDsoDays).toBeCloseTo(50, 1);

    // RT122-02: Footnote markers `(b)` / `(m)` / `(k)` in rows 1..8 NEVER trigger 1e9/1e6/1e3 scaling!
    const wbFoot = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "NWC",
          rows: [
            ["Working Capital Peg (USD)", "Closing"],
            ["Accounts Receivable (b)", 50],
            ["Accounts Payable (m)", 30],
            ["Unadjusted Net Working Capital (k)", 20],
            ["Target NWC Peg", 20],
            ["Closing NWC Adjustment", 0],
          ],
        },
      ]),
      "footnote.xlsx",
    );
    const footRep = runNwcPegTrueUpAudit({ xlsxModel: wbFoot });
    expect(footRep.overallStatus).toBe("PASS");
    expect(footRep.metrics.targetNwcPeg).toBe(20);
    expect(footRep.metrics.accountsReceivable).toBe(50);
  });

  test("RT122-03 + RT122-04 + RT122-05 + RT122-06: Negative liabilities, EU decimals, generic BS rejection & Jan-25/FY25/LTM headers", async () => {
    // RT122-03: Outflow/negative current liabilities sign convention
    const wbNegLiab = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "NWC",
          rows: [
            ["NWC Schedule ($ in millions)", "Closing"],
            ["Accounts Receivable", 50],
            ["Inventory", 30],
            ["Total Operating Current Assets", 80],
            ["Accounts Payable", -30],
            ["Accrued Expenses", -10],
            ["Total Operating Current Liabilities", -40],
            ["Unadjusted Net Working Capital", 40],
            ["LTM Revenue", 365],
            ["LTM COGS", 219],
            ["DSO", 50.0],
            ["DIO", 50.0],
            ["DPO", 50.0],
            ["Cash Conversion Cycle (CCC)", 50.0],
          ],
        },
      ]),
      "neg_liab.xlsx",
    );
    const negRep = runNwcPegTrueUpAudit({ xlsxModel: wbNegLiab });
    expect(negRep.overallStatus).toBe("PASS");
    expect(negRep.failCount).toBe(0);
    expect(negRep.metrics.computedDpoDays).toBeCloseTo(50, 1);
    expect(negRep.metrics.computedCccDays).toBeCloseTo(50, 1);

    // RT122-04: EU number format in text cells ("1.234,56" / "45,1")
    const wbEu = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "NWC EU",
          rows: [
            ["Net Working Capital Schedule (EUR)", "Closing"],
            ["Accounts Receivable", "1.234,56"],
            ["LTM Revenue", "10.000,00"],
            ["DSO", "45,1"],
          ],
        },
      ]),
      "eu.xlsx",
    );
    const euRep = runNwcPegTrueUpAudit({ xlsxModel: wbEu });
    expect(euRep.overallStatus).toBe("PASS");
    expect(euRep.metrics.accountsReceivable).toBeCloseTo(1234.56, 2);
    expect(euRep.metrics.reportedDsoDays).toBeCloseTo(45.1, 1);

    // RT122-05: Generic Balance Sheet rejected cleanly as INCOMPLETE
    const wbBs = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Balance Sheet",
          rows: [
            ["Acme Corp Balance Sheet ($M)", "FY2025"],
            ["Current Assets", ""],
            ["Cash and Cash Equivalents", 50],
            ["Accounts Receivable", 40],
            ["Inventory", 20],
            ["Total Current Assets", 110],
            ["Current Liabilities", ""],
            ["Short-Term Debt", 15],
            ["Accounts Payable", 25],
            ["Total Current Liabilities", 40],
          ],
        },
      ]),
      "generic_bs.xlsx",
    );
    expect(runNwcPegTrueUpAudit({ xlsxModel: wbBs }).overallStatus).toBe("INCOMPLETE");

    // RT122-06: Jan-25 / Feb-25 / Mar-25 accepted & FY25E excluded from trailing peg
    const wbHdrs = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "NWC Peg",
          rows: [
            ["Line Item", "Jan-25", "Feb-25", "Mar-25", "FY25E", "Target Peg", "Closing"],
            ["Adjusted Net Working Capital", 30, 40, 50, 99, 40, 42],
            ["Closing NWC Adjustment", "", "", "", "", "", 2],
          ],
        },
      ]),
      "hdrs.xlsx",
    );
    const hdrRep = runNwcPegTrueUpAudit({ xlsxModel: wbHdrs });
    expect(hdrRep.periods.map((p) => p.periodLabel)).toEqual(["Jan-25", "Feb-25", "Mar-25"]);
    expect(hdrRep.metrics.computedTrailingPeg).toBeCloseTo(40, 2);
    expect(hdrRep.failCount).toBe(0);
  });

  test("RT122-07 + RT122-15..RT122-21 + RT122-24: Section boundaries, Restricted Cash, Closing Variance, Signed Debt-Like, Plain Pct, Full Error Scan, Split AR/Inv & Negative Peg", async () => {
    // RT122-07 + RT122-16 + RT122-17 + RT122-18 + RT122-19 + RT122-21
    const wbComplex = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "NWC Full",
          rows: [
            ["Line Item", "Q1 2025", "Q2 2025", "Target Peg", "Closing", "Closing Variance"],
            ["Operating Current Assets", "", "", "", "", ""],
            ["Trade Receivables", "", "", "", 35, ""],
            ["Other Receivables", "", "", "", 15, ""],
            ["Raw Materials", "", "", "", 10, ""],
            ["Finished Goods", "", "", "", 20, ""],
            ["Total Operating Current Assets", "", "", "", 80, ""],
            ["Operating Current Liabilities", "", "", "", "", ""],
            ["Accounts Payable", "", "", "", 68, ""],
            ["Total Operating Current Liabilities", "", "", "", 68, ""],
            ["Unadjusted Net Working Capital", "", "", "", 12, ""],
            ["QoE Normalization Adjustments", "", "", "", "", ""],
            ["Stale AR Write-off", "", "", "", 0, ""],
            ["Debt-Like Items", "", "", "", "", ""],
            ["Unfunded Pension", "", "", "", 10, ""],
            ["Deferred Tax Asset Offset", "", "", "", -2, ""],
            ["Total Debt-Like Items", "", "", "", 8, ""],
            ["Headline Enterprise Value", "", "", "", 200, ""],
            ["Restricted Cash", "", "", "", 15, ""],
            ["Closing Cash", "", "", "", 10, ""],
            ["Closing Debt", "", "", "", 50, ""],
            ["Adjusted Net Working Capital", 10, 14, 12, 12, 999],
            ["Closing NWC Adjustment", "", "", "", 0, ""],
            ["Adjusted Closing Equity Purchase Price", "", "", "", 152, ""],
            ["LTM Revenue", "", "", "", 1000, ""],
            ["Adjusted NWC % of Revenue", "", "", "", 1.2, ""],
          ],
        },
      ]),
      "complex.xlsx",
    );
    const cRep = runNwcPegTrueUpAudit({ xlsxModel: wbComplex });
    expect(cRep.overallStatus).toBe("PASS");
    expect(cRep.failCount).toBe(0);
    expect(cRep.metrics.closingCash).toBe(10);
    expect(cRep.metrics.closingNwc).toBe(12);
    expect(cRep.metrics.totalDebtLikeItems).toBe(8);
    expect(cRep.metrics.reportedNwcPctOfRevenue).toBeCloseTo(1.2, 2);

    // RT122-15: Subsequent $0 Restricted Cash does NOT clear earlier $15M Cash contamination!
    const wbCashHide = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "NWC Cash",
          rows: [
            ["NWC Schedule", "Closing"],
            ["Operating Current Assets", ""],
            ["Cash and Cash Equivalents", 15],
            ["Restricted Cash", 0],
            ["Accounts Receivable", 50],
            ["Total Operating Current Assets", 65],
          ],
        },
      ]),
      "cash_hide.xlsx",
    );
    expect(runNwcPegTrueUpAudit({ xlsxModel: wbCashHide }).checks.some((c) => c.status === "FAIL" && /Cash Included Inside/.test(c.title))).toBe(true);

    // RT122-20: Unmatched memo row formula error still triggers fail-closed NWC_EVAL_ERROR!
    const wbErr = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "NWC Err",
          rows: [
            ["NWC Peg Schedule", "Closing"],
            ["Target NWC Peg", 40],
            ["Closing NWC", 42],
            ["Unrelated Memo Row", "#DIV/0!"],
          ],
        },
      ]),
      "err.xlsx",
    );
    const errRep = runNwcPegTrueUpAudit({ xlsxModel: wbErr });
    expect(errRep.overallStatus).toBe("FAIL");
    expect(errRep.checks.some((c) => c.kind === "NWC_EVAL_ERROR")).toBe(true);

    // RT122-24: Negative-peg shortfall watch triggers when Closing NWC (-15) is >15% worse than Negative Peg (-10)
    const wbNegPeg = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "SaaS NWC",
          rows: [
            ["SaaS NWC Peg Schedule", "Closing"],
            ["Target NWC Peg", -10],
            ["Closing NWC", -15],
            ["Closing NWC Adjustment", -5],
          ],
        },
      ]),
      "neg_peg.xlsx",
    );
    const npRep = runNwcPegTrueUpAudit({ xlsxModel: wbNegPeg });
    expect(npRep.checks.some((c) => c.status === "WARNING" && /Shortfall/.test(c.title))).toBe(true);

    // RT122-24: Exporter uses numeric cells (ZERO literal `'-$` inlineStr apostrophe artifacts!)
    const exported = await parseXlsxBytes(exportNwcPegTrueUpAuditXlsx(npRep), "exp.xlsx");
    const auditTextCells = [...exported.sheets[0]!.cells.values()]
      .map((c) => c.cachedValue)
      .filter((v): v is string => typeof v === "string");
    expect(auditTextCells.some((s) => /^'[-+]/.test(s))).toBe(false);
  });

  test("RT122-08..RT122-14: Formula hardening across T.TEST_ADD, F.TEST_ADD, CHISQ.TEST_ADD, PROB_ADD, ERROR.TYPE_ADD, FORECAST.LINEAR_ADD & Z.TEST_ADD", () => {
    const colLetters = (c: number) => String.fromCharCode(64 + c);
    const vals: Record<string, number> = {
      A1: 1, A2: 2, A3: 3, A4: 4,
      B1: 100, B2: 120, B3: 140, B4: 160,
      C1: 1, C2: 2, C3: 3, C4: 4,
      D1: 0.1, D2: 0.2, D3: 0.3, D4: 0.4,
      E1: 2, E2: 3, E3: 1, E4: 4,
    };
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: (_s: string, col: number, row: number) => {
        const k = `${colLetters(col)}${row}`;
        return { status: "OK" as const, value: vals[k] !== undefined ? vals[k]! : null };
      },
      resolveDefinedName: (name: string) => {
        const up = name.toUpperCase();
        if (up === "MYE") return "Sheet1!E1:E4";
        if (up === "MYC") return "Sheet1!C1:C4";
        if (up === "MYD") return "Sheet1!D1:D4";
        return undefined;
      },
    };

    // RT122-08: Dynamic array VSTACK expansion in T.TEST_ADD & F.TEST_ADD (plus paired dim mismatch -> #N/A!)
    expect(evaluateFormula("=T.TEST_ADD(VSTACK(1,2,3),VSTACK(4,5,6),2,3)", ctx).status).toBe("OK");
    expect(evaluateFormula("=T.TEST_ADD(VSTACK(1,2),VSTACK(4,5,6),2,1)", ctx).errorCode).toBe("#N/A");
    expect(evaluateFormula("=F.TEST_ADD(VSTACK(1,2,3),VSTACK(4,5,9))", ctx).status).toBe("OK");

    // RT122-09: Defined-name ranges in CHISQ.TEST_ADD & PROB_ADD
    expect(evaluateFormula("=CHISQ.TEST_ADD(MyE,MyC)", ctx).status).toBe("OK");
    expect(Number(evaluateFormula("=PROB_ADD(MyC,MyD,2,3)", ctx).value)).toBeCloseTo(0.5, 10);

    // RT122-10: ERROR.TYPE_ADD handles VSTACK matrixErrors and uninvoked LAMBDA -> 14
    expect(Number(evaluateFormula("=ERROR.TYPE_ADD(VSTACK(SQRT(-1),1))", ctx).value)).toBe(6);
    expect(Number(evaluateFormula("=ERROR.TYPE_ADD(VSTACK(1/0,5))", ctx).value)).toBe(2);
    expect(Number(evaluateFormula("=ERROR.TYPE_ADD(LAMBDA(x,x))", ctx).value)).toBe(14);

    // RT122-11: CHISQ.TEST_ADD rejects Infinity / NaN with #NUM!
    expect(evaluateFormula("=CHISQ.TEST_ADD(VSTACK(1e309,2),VSTACK(1,2))", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=CHISQ.TEST_ADD(VSTACK(1e309,2),VSTACK(1e309,2))", ctx).errorCode).toBe("#NUM!");

    // RT122-12: FORECAST.LINEAR_ADD ARRAYFORMULA rejects boolean & Infinity even when y=0
    const flBool = evaluateFormula("=ARRAYFORMULA(FORECAST.LINEAR_ADD(VSTACK(5,TRUE),B1:B4,C1:C4))", ctx);
    expect(flBool.matrixErrors?.["1,0"]).toBe("#VALUE!");
    const flInf = evaluateFormula("=ARRAYFORMULA(FORECAST.LINEAR_ADD(VSTACK(5,1e309),VSTACK(0,0,0,0),C1:C4))", ctx);
    expect(flInf.matrixErrors?.["1,0"]).toBe("#NUM!");

    // RT122-13 & RT122-14: Z.TEST_ADD & PROB_ADD reject non-finite inputs with #NUM!
    expect(evaluateFormula("=Z.TEST_ADD(VSTACK(1e309,2),2,1)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=PROB_ADD(VSTACK(1,2,1e309),VSTACK(0.5,0.5,0),1,2)", ctx).errorCode).toBe("#NUM!");
  });

  test("RT122-22: CLI `crossfoot nwc` strict flag validation (rejects $, $M, 0x10, 1,,,2, 0x168, bad out extensions; accepts €40M & 40MM)", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-rt122-cli-"));
    try {
      const p = join(dir, "nwc.xlsx");
      writeFileSync(
        p,
        buildCleanXlsxBytes([
          {
            name: "NWC",
            rows: [
              ["NWC Schedule ($ in millions)", "Closing"],
              ["Target NWC Peg", 40],
              ["Closing NWC", 42],
              ["Closing NWC Adjustment", 2],
            ],
          },
        ]),
      );
      expect(await runCli(["nwc", p, "--peg", "$"])).toBe(1);
      expect(await runCli(["nwc", p, "--peg", "$M"])).toBe(1);
      expect(await runCli(["nwc", p, "--collar", "M"])).toBe(1);
      expect(await runCli(["nwc", p, "--peg", "0x10"])).toBe(1);
      expect(await runCli(["nwc", p, "--peg", "1,,,2"])).toBe(1);
      expect(await runCli(["nwc", p, "--days-basis", "0x168"])).toBe(1);
      expect(await runCli(["nwc", p, "--out-xlsx", join(dir, "bad.txt")])).toBe(1);
      expect(await runCli(["nwc", p, "--out-memo", join(dir, "bad.exe")])).toBe(1);
      expect(await runCli(["nwc", p, "--peg", "€40M"])).toBe(0);
      expect(await runCli(["nwc", p, "--peg", "40MM", "--days-basis", "360"])).toBe(0);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
