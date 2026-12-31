import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  detectRowScaleOverride,
  parseFinancialNumber,
  runDividendRecapAudit,
  type PdfExtractionResult,
  type PdfNumericCell,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportDividendRecapAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot Round 127 Red-Team Regression Suite (RT127-01 .. RT127-25)", () => {
  test("RT127-01 & RT127-02: Un-refinanced pre-recap debt included in PF debt (catches insolvent incremental recap) & EV <= 0 triggers immediate §548 FAIL", async () => {
    const wbIncr = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Incremental_Recap",
          rows: [
            ["Incremental Dividend Recapitalization ($ in millions)"],
            ["Line Item", "Amount"],
            ["New OpCo Term Loan", 100],
            ["Sponsor Cash Dividend", 100],
            ["Pre-Recap Debt", 500],
            ["Pro Forma OpCo Debt", 600],
            ["Pro Forma Total Debt", 600],
            ["Enterprise Value", 550],
          ],
        },
      ]),
      "incr_insolvent.xlsx",
    );
    const repIncr = runDividendRecapAudit({ xlsxModel: wbIncr });
    expect(repIncr.overallStatus).toBe("FAIL");
    expect(repIncr.metrics.pfOpcoDebt).toBe(600_000_000);
    expect(repIncr.metrics.solvencySurplus).toBe(-50_000_000);
    expect(repIncr.checks.some((c) => c.category === "Solvency / §548" && c.status === "FAIL")).toBe(true);

    const wbNegEv = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Neg_EV_Recap",
          rows: [
            ["Dividend Recapitalization ($ in millions)"],
            ["Line Item", "Amount"],
            ["New OpCo Term Loan", 200],
            ["Sponsor Cash Dividend", 200],
            ["Pro Forma Total Debt", 200],
            ["Enterprise Value", -50],
          ],
        },
      ]),
      "neg_ev.xlsx",
    );
    const repNegEv = runDividendRecapAudit({ xlsxModel: wbNegEv });
    expect(repNegEv.overallStatus).toBe("FAIL");
    expect(repNegEv.checks.some((c) => c.category === "Solvency / §548" && c.status === "FAIL")).toBe(true);
  });

  test("RT127-03, RT127-04, RT127-05, RT127-06, RT127-13: detectRowScaleOverride, tranche '(B)' scale isolation, bare '($)' keeps banner scale, PIK/Cushion % voting, & C$/A$ currency detection", async () => {
    // RT127-03: detectRowScaleOverride covers all Dividend Recap multiples/rates/tenors
    for (const lbl of [
      "Sponsor DPI",
      "Realized Cash-Out Multiple",
      "Pro Forma OpCo Leverage",
      "Pro Forma Consolidated Gross Leverage",
      "Pro Forma Consolidated Net Leverage",
      "Pre-Recap Gross Leverage",
      "Pro Forma Cash Interest Coverage",
      "Pro Forma Total Interest Coverage",
      "PIK Toggle Rate",
      "PIK Toggle Coupon",
      "PIK Coupon",
      "HoldCo PIK Tenor",
    ]) {
      expect(detectRowScaleOverride(lbl)).toBe(1n);
    }

    // RT127-04, RT127-05, RT127-13: Tranche "(B)" does NOT hijack ($ in millions), bare ($) preserves millions, C$ detected as CAD!
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "CAD_Recap",
          rows: [
            ["Apex Dividend Recapitalization (C$ in millions)"],
            ["Line Item", "Amount"],
            ["New OpCo Term Loan (B)", 400],
            ["New HoldCo PIK Notes", 100],
            ["Sponsor Cash Dividend ($)", 200],
            ["Existing Debt Refinanced", 300],
            ["Enterprise Value ($)", 900],
          ],
        },
      ]),
      "cad_recap.xlsx",
    );
    const rep = runDividendRecapAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.currency).toBe("CAD");
    expect(rep.metrics.newOpcoDebt).toBe(400_000_000);
    expect(rep.metrics.sponsorDividend).toBe(200_000_000);
    expect(rep.metrics.enterpriseValue).toBe(900_000_000);

    // RT127-06: Unformatted decimal 0.12 PIK Rate not flipped to 0.12% by monetary PIK Notes = 80 / Equity Cushion = 90!
    const wbDec = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Dec_PIK",
          rows: [
            ["HoldCo PIK Toggle Schedule ($ in millions)"],
            ["Line Item", "Year 1", "Year 2"],
            ["New HoldCo PIK Notes", 80, null],
            ["Post-Recap Equity Cushion", 90, null],
            ["HoldCo PIK Rate", 0.12, 0.12],
            ["Opening HoldCo PIK Balance", 80, 89.6],
            ["Accrued PIK Interest", 9.6, 10.752],
            ["Ending HoldCo PIK Balance", 89.6, 100.352],
          ],
        },
      ]),
      "dec_pik.xlsx",
    );
    const repDec = runDividendRecapAudit({ xlsxModel: wbDec });
    expect(repDec.overallStatus).toBe("PASS");
    expect(repDec.metrics.pikRatePct).toBeCloseTo(12, 4);
  });

  test("RT127-07, RT127-14, RT127-15, RT127-16, RT127-17, RT127-18, RT127-19, RT127-20, RT127-21: Semi-annual & negative PIK, hidden sheet isolation, currency merge guard, signed cashUsed & rollover S&U, maturity check, fixed-interest tranche, Year col skip, multi-page PDF merge & exporter final balance", async () => {
    // Semi-annual PIK schedule + negative liability convention + independent maturity check + hidden broken tab + EUR mismatch tab
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "DivRecap_Live",
          rows: [
            ["Dividend Recapitalization ($ in millions)"],
            ["Line Item", "Year", "Amount"],
            ["New OpCo Term Loan (8.5% Fixed Interest)", 2026, 400],
            ["New HoldCo PIK Notes", 2026, 100],
            ["Balance Sheet Cash Used", 2026, -50],
            ["Total Sources", 2026, 450],
            ["Sponsor Cash Dividend", 2026, 150],
            ["Existing Debt Refinanced", 2026, 300],
            ["Total Uses", 2026, 450],
            ["PIK Balance at Maturity", 2026, 112.36],
          ],
        },
        {
          name: "PIK_Semi",
          rows: [
            ["HoldCo PIK Semi-Annual Schedule ($ in millions)"],
            ["Line Item", "H1 2026", "H2 2026"],
            ["HoldCo PIK Rate", { value: 0.12, styleIdx: 4 }, { value: 0.12, styleIdx: 4 }],
            ["Opening HoldCo PIK Balance", -100, -106],
            ["Accrued PIK Interest", -6, -6.36],
            ["Ending HoldCo PIK Balance", -106, -112.36],
          ],
        },
        {
          name: "Other_EUR",
          rows: [
            ["Dividend Recap EUR Tab (€ in millions)"],
            ["Line Item", "Amount"],
            ["LTM Adjusted EBITDA", 80],
            ["Sponsor Cash Dividend", 200],
          ],
        },
      ]),
      "rt127_multi.xlsx",
    );
    // Mark an additional hidden sheet with a formula error — MUST NOT fail the audit!
    wb.sheets.push({
      name: "Archive_Draft",
      hidden: true,
      rowCount: 2,
      colCount: 2,
      cells: new Map([
        [
          "B2",
          {
            sheet: "Archive_Draft",
            address: "B2",
            row: 2,
            col: 2,
            rawType: "error",
            cachedValue: "#DIV/0!",
            evaluatedValue: "#DIV/0!",
            numFmtScale: 1n,
            isPercentFmt: false,
            staleCheckStatus: "EVAL_ERROR",
          },
        ],
      ]),
      headersByCol: new Map(),
      labelsByRow: new Map(),
    });

    const rep = runDividendRecapAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.newOpcoDebt).toBe(400_000_000); // RT127-19: skipped Year 2026 & matched "(8.5% Fixed Interest)"
    expect(rep.metrics.cashUsed).toBe(-50_000_000); // RT127-16: signed cashUsed
    expect(rep.metrics.ltmEbitda).toBeUndefined(); // RT127-15: EUR tab not mixed into USD primary
    expect(rep.warnings.some((w) => w.includes("currency mismatch"))).toBe(true);
    expect(rep.checks.some((c) => c.category === "PIK Compounding" && c.status === "PASS")).toBe(true); // RT127-18

    // RT127-21: Exporter references final ending row (=E3), NOT =MAX(E2:E3) when balance declines!
    const wbDecl = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "PIK_Decline",
          rows: [
            ["HoldCo PIK Schedule ($ in millions)"],
            ["Line Item", "Year 1", "Year 2"],
            ["Opening HoldCo PIK Balance", 100, 80],
            ["Accrued PIK Interest", 12, 9.6],
            ["Ending HoldCo PIK Balance", 112, 89.6],
          ],
        },
      ]),
      "pik_decl.xlsx",
    );
    const repDecl = runDividendRecapAudit({ xlsxModel: wbDecl });
    const exWb = await parseXlsxBytes(exportDividendRecapAuditXlsx(repDecl), "ex.xlsx");
    expect(exWb.sheets[1]!.cells.get("E4")?.formula).toBe("=E3");
    expect(Number(exWb.sheets[1]!.cells.get("E4")?.cachedValue)).toBeCloseTo(89_600_000, 0);

    // RT127-20: Multi-page PDF merge (Page 1 S&U + Page 2 RP Basket breach)
    const mk = (page: number, r: number, lbl: string, txt: string): PdfNumericCell => ({
      id: `p${page}-r${r}`,
      page,
      rowIndex: r,
      colIndex: 0,
      rowLabel: lbl,
      colHeader: "Amount",
      rawText: txt,
      parsed: parseFinancialNumber(txt, { bannerScale: 1_000_000n })!,
      bbox: { page, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
      appliedScale: 1_000_000n,
      scaleSource: "banner",
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none",
      extractionConfidence: "EXACT",
    });
    const r1 = [
      { rowIndex: 0, label: "New OpCo Term Loan", cells: [mk(1, 0, "New OpCo Term Loan", "400")], isSubtotal: false, isTotal: false, underlineKind: "none" as const },
      { rowIndex: 1, label: "Sponsor Cash Dividend", cells: [mk(1, 1, "Sponsor Cash Dividend", "400")], isSubtotal: false, isTotal: false, underlineKind: "none" as const },
    ];
    const r2 = [
      { rowIndex: 0, label: "Available Restricted Payments Basket", cells: [mk(2, 0, "Available Restricted Payments Basket", "100")], isSubtotal: false, isTotal: false, underlineKind: "none" as const },
    ];
    const pdfDoc: PdfExtractionResult = {
      fileName: "two_page_recap.pdf",
      sha256Hex: "a".repeat(64),
      pageCount: 2,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [
        { id: "t1", page: 1, title: "Dividend Recap Sources & Uses ($ in millions)", bannerScale: 1_000_000n, headers: ["Line Item", "Amount"], rows: r1 },
        { id: "t2", page: 2, title: "Restricted Payments Basket ($ in millions)", bannerScale: 1_000_000n, headers: ["Line Item", "Amount"], rows: r2 },
      ],
      narrativeClaims: [],
      allNumericCells: [...r1, ...r2].flatMap((x) => x.cells),
      warnings: [],
    };
    const pdfRep = runDividendRecapAudit({ pdfDoc });
    expect(pdfRep.overallStatus).toBe("FAIL");
    expect(pdfRep.checks.some((c) => c.category === "RP Basket Covenant" && c.status === "FAIL")).toBe(true);
  });

  test("RT127-08, RT127-09, RT127-10, RT127-11, RT127-22, RT127-23: Core Aggregation *_ADD hardening (LAMBDA, COUNT/COUNTA errors & '', SUM_ADD 1e308 cancellation, COUNTBLANK_ADD 3D ref/undefined, no '0x10' hex coercion)", () => {
    const grid: Record<string, { status: "OK" | "ERROR"; value?: number | string | null; errorCode?: string }> = {
      "2,1": { status: "ERROR", errorCode: "#DIV/0!" },
      "2,2": { status: "OK", value: 42 },
      "2,3": { status: "OK", value: undefined },
      "2,4": { status: "OK", value: "" },
      "1,2": { status: "OK", value: null },
      "1,3": { status: "OK", value: "" },
      "1,4": { status: "OK", value: "txt" },
    };
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: (_sh: string, col: number, row: number) =>
        grid[`${col},${row}`] ?? { status: "OK" as const, value: null },
    };

    // RT127-08: LAMBDA rejected across SUM_ADD, AVERAGE_ADD, MIN_ADD, MAX_ADD
    expect(evaluateFormula("=SUM_ADD(LAMBDA(x,x))", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=AVERAGE_ADD(LAMBDA(x,x))", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=MIN_ADD(LAMBDA(x,x))", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=MAX_ADD(LAMBDA(x,x))", ctx).errorCode).toBe("#VALUE!");

    // RT127-09: COUNT_ADD skips errors; COUNTA_ADD counts errors
    expect(Number(evaluateFormula("=COUNT_ADD(B1:B2)", ctx).value)).toBe(1);
    expect(Number(evaluateFormula("=COUNTA_ADD(B1:B2)", ctx).value)).toBe(2);
    expect(Number(evaluateFormula("=COUNT_ADD(HSTACK(1,2,1/0))", ctx).value)).toBe(2);
    expect(Number(evaluateFormula("=COUNTA_ADD(HSTACK(1,1/0))", ctx).value)).toBe(2);

    // RT127-10: COUNTA_ADD counts "" in ranges & matrices
    expect(Number(evaluateFormula("=COUNTA_ADD(B4)", ctx).value)).toBe(1);
    expect(Number(evaluateFormula("=COUNTA_ADD(A2:A4)", ctx).value)).toBe(2);
    expect(Number(evaluateFormula('=COUNTA_ADD(HSTACK(1,2,""))', ctx).value)).toBe(3);

    // RT127-11: SUM_ADD 1e308 cancellation-aware balanced sum
    expect(Number(evaluateFormula("=SUM_ADD(1e308,1e308,-1e308)", ctx).value)).toBe(1e308);

    // RT127-22: COUNTBLANK_ADD single-cell 3D ref -> #VALUE! & undefined single-cell -> 1
    expect(evaluateFormula("=COUNTBLANK_ADD(Sheet1:Sheet3!A1)", ctx).errorCode).toBe("#VALUE!");
    expect(Number(evaluateFormula("=COUNTBLANK_ADD(B3)", ctx).value)).toBe(1);

    // RT127-23: Hex string "0x10" NOT coerced to 16
    expect(evaluateFormula('=SUM_ADD("0x10")', ctx).errorCode).toBe("#VALUE!");
    expect(Number(evaluateFormula('=COUNT_ADD("0x10")', ctx).value)).toBe(0);
  });

  test("RT127-12 & RT127-25: CLI divrecap accepts decimal --materiality and rejects dotfile .xlsx / .md outputs", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-rt127-"));
    try {
      const p = join(dir, "recap.xlsx");
      writeFileSync(
        p,
        buildCleanXlsxBytes([
          {
            name: "Recap",
            rows: [
              ["Dividend Recapitalization ($ in millions)"],
              ["Line Item", "Amount"],
              ["New OpCo Term Loan", 400],
              ["Sponsor Cash Dividend", 400],
            ],
          },
        ]),
      );
      expect(await runCli(["divrecap", p, "--materiality", "0.5"])).toBe(0);
      expect(await runCli(["divrecap", p, "--out-xlsx", join(dir, ".xlsx")])).toBe(1);
      expect(await runCli(["divrecap", p, "--out-memo", join(dir, ".md")])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
