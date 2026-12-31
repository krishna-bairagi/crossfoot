import { describe, expect, test } from "bun:test";
import {
  parseFinancialNumber,
  renderEndowmentSpendingMarkdown,
  runEndowmentSpendingAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportEndowmentSpendingAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot Round 147 Red-Team Permanent Regressions (RT147-01 .. RT147-24)", () => {
  test("RT147-01: Formula Integrity Gate scans companion Asset_Allocation sheet contributing rows/fields", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Endowment_Policy",
        rows: [
          ["Meridian Endowment ($ in millions)", "FY2026"],
          ["Beginning Endowment NAV", 40_000],
          ["Net Investment Return", 4_200],
          ["New Gifts & Contributions", 400],
          ["Annual Spending Distribution", 1_900],
          ["Ending Endowment NAV", 42_700],
          ["Effective Spending Rate (%)", 4.75],
        ],
      },
      {
        name: "Asset_Allocation",
        rows: [
          ["Asset Class", "Market Value ($M)", "Actual Weight (%)"],
          ["Public Equities", 23_485, 55],
          ["Private Equity", 19_215, 45],
          ["Total Portfolio", 42_700, 100],
          ["Broken Helper", { formula: "=1/0", value: "#DIV/0!" }, ""],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(bytes, "rt147_01.xlsx");
    const rep = runEndowmentSpendingAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.kind === "SWF_EVAL_ERROR" && c.sheetName === "Asset_Allocation")).toBe(true);
    expect(rep.metrics.swfScore).toBeLessThanOrEqual(55);
  });

  test("RT147-02, RT147-04, RT147-06, RT147-15, RT147-16, RT147-17: Historic 1,700-Fn *_ADD hardening", () => {
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: (sh: string, col: number, row: number) => {
        if (sh.toLowerCase() === "sheet1" && col === 1 && row === 1) return { status: "OK" as const, value: 100 };
        if (sh.toLowerCase() === "sheet1" && col === 1 && row === 2) return { status: "OK" as const, value: 200 };
        if (sh.toLowerCase() === "sheet1" && col === 2 && row === 1) return { status: "OK" as const, value: "A" };
        if (sh.toLowerCase() === "sheet1" && col === 2 && row === 2) return { status: "OK" as const, value: "B" };
        if (sh.toLowerCase() === "sheet1" && col === 3 && row === 1) return { status: "OK" as const, value: 46204 };
        if (sh.toLowerCase() === "sheet1" && col === 3 && row === 2) return { status: "OK" as const, value: 42 };
        if (sh.toLowerCase() === "sheet1" && col === 4 && row === 1) return { status: "OK" as const, value: "cio@yale.edu" };
        if (sh.toLowerCase() === "sheet1" && col === 5 && row === 1) return { status: "OK" as const, value: "https://endowment.yale.edu" };
        return { status: "OK" as const, value: null };
      },
      isDateCell: (sh: string, col: number, row: number) => sh.toLowerCase() === "sheet1" && col === 3 && row === 1,
      resolveDefinedName: (name: string) => (name.toUpperCase() === "MYDATE" ? "DATE(2026,6,30)" : undefined),
    };

    // RT147-02: AVERAGE.WEIGHTED_ADD must propagate embedded matrixErrors from VSTACK
    expect(evaluateFormula("=AVERAGE.WEIGHTED_ADD(VSTACK(10,1/0),VSTACK(1,3))", ctx)).toEqual({
      status: "ERROR",
      errorCode: "#DIV/0!",
    });
    expect(evaluateFormula("=AVERAGE.WEIGHTED_ADD(VSTACK(10,20),VSTACK(1,#REF!))", ctx)).toEqual({
      status: "ERROR",
      errorCode: "#REF!",
    });

    // RT147-04: GROUPBY recognizes PERCENTOF_ADD eta-lambda
    const gb = evaluateFormula("=GROUPBY(B1:B2,A1:A2,PERCENTOF_ADD,0,0)", ctx);
    expect(gb.status).toBe("OK");
    expect(gb.matrix?.length).toBe(2);
    expect(Number(gb.matrix?.[0]?.[1])).toBeCloseTo(1 / 3, 10);
    expect(Number(gb.matrix?.[1]?.[1])).toBeCloseTo(2 / 3, 10);

    // RT147-06: ARRAYFORMULA(ISDATE_ADD(range)) preserves cell date metadata
    const arrDate = evaluateFormula("=ARRAYFORMULA(ISDATE_ADD(C1:C2))", ctx);
    expect(arrDate.status).toBe("OK");
    expect(arrDate.matrix).toEqual([[true], [false]]);

    // RT147-15: Case-insensitive & undefined-safe same-sheet 1x1 range unwrap across *_ADD
    expect(evaluateFormula("=GTE_ADD(Sheet1!A1:sheet1!A1,50)", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=GTE_ADD(Sheet1!A1:A1,50)", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=GTE_ADD(A1:Sheet1!A1,50)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=ISBETWEEN_ADD(Sheet1!A1:sheet1!A1,50,150)", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=ISDATE_ADD(Sheet1!C1:sheet1!C1)", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=ISEMAIL_ADD(Sheet1!D1:sheet1!D1)", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=ISURL_ADD(Sheet1!E1:sheet1!E1)", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=EPOCHTODATE_ADD(Sheet1!A1:sheet1!A1)", ctx).status).toBe("OK");

    // RT147-16: ISDATE_ADD defined names, wrapper calls (IFERROR/VSTACK/LET), and date1 - date2 duration = FALSE
    expect(evaluateFormula("=ISDATE_ADD(MYDATE)", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=ISDATE_ADD(IFERROR(DATE(2026,6,30),0))", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=ISDATE_ADD(VSTACK(DATE(2026,6,30)))", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=ISDATE_ADD(LET(d,DATE(2026,6,30),d))", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=ISDATE_ADD(DATE(2026,6,30)-7)", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=ISDATE_ADD(DATE(2026,6,30)-DATE(2026,6,1))", ctx)).toEqual({ status: "OK", value: false });

    // RT147-17: PERCENTOF_ADD returns #NUM! on Infinity overflow
    expect(evaluateFormula("=PERCENTOF_ADD(1e308,1e-308)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
  });

  test("RT147-03: Zero false positives on PE FoF, Budget_Pacing marketing & Pension_Endowment_LDI (and no assetClasses leak)", async () => {
    const peFof = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Fund_Summary",
          rows: [
            ["PE Fund-of-Funds Summary ($M)", "FY2026"],
            ["Total Liquid Assets", 500],
            ["Unfunded Commitments", 200],
            ["Asset Class", "Market Value", "Actual Weight (%)"],
            ["Buyout Funds", 300, 60],
            ["Venture Funds", 200, 40],
          ],
        },
      ]),
      "pe_fof.xlsx",
    );
    const repPe = runEndowmentSpendingAudit({ xlsxModel: peFof });
    expect(repPe.overallStatus).toBe("INCOMPLETE");
    expect(repPe.assetClasses).toEqual([]);
    expect(repPe.warnings.length).toBeGreaterThan(0);

    const mktPacing = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Budget_Pacing",
          rows: [
            ["Category", "Market Value", "Actual Weight (%)"],
            ["Paid Search", 100, 50],
            ["Events", 100, 50],
            ["Total", 200, 100],
          ],
        },
      ]),
      "mkt_pacing.xlsx",
    );
    const repMkt = runEndowmentSpendingAudit({ xlsxModel: mktPacing });
    expect(repMkt.overallStatus).toBe("INCOMPLETE");
    expect(repMkt.assetClasses).toEqual([]);

    const pensionLdi = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Pension_Endowment_LDI",
          rows: [
            ["Asset Class", "Market Value", "Actual Weight (%)"],
            ["Long Duration Gilts", 600, 60],
            ["Return Seeking Equities", 400, 40],
          ],
        },
      ]),
      "pension_ldi.xlsx",
    );
    const repLdi = runEndowmentSpendingAudit({ xlsxModel: pensionLdi });
    expect(repLdi.overallStatus).toBe("INCOMPLETE");
    expect(repLdi.assetClasses).toEqual([]);
  });

  test("RT147-05: CLI `crossfoot vdebt` strictly rejects SWF-only flags", async () => {
    const rc = await runCli(["vdebt", "nonexistent.xlsx", "--max-spending-rate-pct", "5"]);
    expect(rc).toBe(1);
  });

  test("RT147-07, RT147-08, RT147-09, RT147-12, RT147-13, RT147-14, RT147-18, RT147-19, RT147-20, RT147-21, RT147-22, RT147-23: Full SWF/Endowment hardening", async () => {
    // RT147-07: Material NAV roll-forward break caps grade at <= 55 (not A!)
    const navBreak = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Endowment_Policy",
          rows: [
            ["Meridian Endowment ($ in millions)", "FY2026"],
            ["Beginning Endowment NAV", 40_000],
            ["Net Investment Return", 4_200],
            ["New Gifts & Contributions", 400],
            ["Annual Spending Distribution", 1_900],
            ["Ending Endowment NAV", 43_200], // +$500M break!
            ["Effective Spending Rate (%)", 4.75],
            ["CPI Inflation (%)", 2.5],
            ["Nominal Investment Return (%)", 10.5],
            ["Real Investment Return (%)", 8.0],
            ["Net Real Corpus Growth (%)", 3.25],
          ],
        },
      ]),
      "nav_break.xlsx",
    );
    const repBreak = runEndowmentSpendingAudit({ xlsxModel: navBreak });
    expect(repBreak.overallStatus).toBe("FAIL");
    expect(repBreak.metrics.swfScore).toBeLessThanOrEqual(55);

    // RT147-08 + RT147-09 + RT147-19: Section subtotals skipped, header collisions rejected, targetWeightPct footed, negative weight caught
    const allocComplex = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Endowment_Policy",
          rows: [
            ["Prepared by: SAR", ""],
            ["Yale Endowment ($ in millions)", "FY99", "FY2026", "Target (2030)"],
            ["Fiscal Year 2026", 1999, 2026, 2030],
            ["Beginning Endowment NAV", 1_000, 1_000, 5_000],
            ["Annual Spending Distribution", 50, 50, 225],
            ["Ending Endowment NAV", 1_000, 1_000, 5_000],
            ["Effective Spending Rate (%)", 5.0, 5.0, 4.5],
            ["Total Portfolio Return (Nominal)", 8.0, 10.0, 9.0],
            ["Long-Term Inflation Assumption (%)", 3.0, 8.0, 2.5],
            ["Admin & Management Fee %", 0.5, 0.5, 0.5],
            // Exact compounded Fisher hurdle: (1.05)(1.08)(1.005) - 1 = 13.967%
            ["Required Nominal Return Hurdle (%)", 8.5, 13.97, 7.5],
            ["Illiquid %", 30, 40, 50],
            ["", "", "", ""],
            ["Policy Parameters", "", "", ""],
            ["Spending Rate Floor (%)", 4.0, "", ""],
            ["Spending Rate Ceiling (%)", 5.5, "", ""],
          ],
        },
        {
          name: "FY2024_History",
          rows: [
            ["Historical Archive ($ in millions)", "FY2024"],
            ["Unfunded Private Commitments", 9_999],
          ],
        },
        {
          name: "Asset_Allocation",
          rows: [
            ["Asset Class", "Market Value (%)", "Weight Drift", "Target Weight (%)", "Actual Weight (%)", "Market Value ($M)"],
            ["Public Equities", 40, 5, 50, 40, 400],
            ["Fixed Income", 20, -2, 30, 20, 200],
            ["Total Liquid Assets", 60, 3, 80, 60, 600],
            ["Private Equity", 40, 0, 20, 40, 400],
            ["Total Portfolio", 100, 0, 100, 100, 1_000],
          ],
        },
      ]),
      "complex_swf.xlsx",
    );
    const repComplex = runEndowmentSpendingAudit({ xlsxModel: allocComplex });
    // RT147-20: Currency must be USD (not SAR from "Prepared by: SAR"!)
    expect(repComplex.metrics.currency).toBe("USD");
    // RT147-12: "Fiscal Year 2026" NOT matched as gifts; Illiquid %, Admin & Management Fee %, Total Portfolio Return (Nominal) ALL extracted!
    expect(repComplex.metrics.newGiftsContributions).toBeUndefined();
    expect(repComplex.metrics.illiquidAllocationPct).toBeCloseTo(40, 2);
    expect(repComplex.metrics.adminFeePct).toBeCloseTo(0.5, 2);
    expect(repComplex.metrics.nominalReturnPct).toBeCloseTo(10, 2);
    // RT147-13: FY2026 chosen over FY99 & Target (2030), AND standalone Policy Parameters block extracted!
    expect(repComplex.metrics.effectiveSpendingRatePct).toBeCloseTo(5.0, 2);
    expect(repComplex.metrics.spendingFloorPct).toBeCloseTo(4.0, 2);
    expect(repComplex.metrics.spendingCeilingPct).toBeCloseTo(5.5, 2);
    // RT147-14: FY2024_History unfunded commitments did NOT bleed into Endowment_Policy!
    expect(repComplex.metrics.unfundedCommitments).toBeUndefined();
    // RT147-18: Exact compounded Fisher hurdle (13.97%) PASSES SWF-HURDLE-PROOF!
    expect(repComplex.checks.find((c) => c.id === "SWF-HURDLE-PROOF")?.status).toBe("PASS");
    // RT147-08 + RT147-09 + RT147-19: "Total Liquid Assets" skipped, MV=$1B (not $100M), actualWt=40/20/40 (not drift!), targetWt footed!
    expect(repComplex.assetClasses.map((a) => a.assetClass)).toEqual(["Public Equities", "Fixed Income", "Private Equity"]);
    expect(repComplex.metrics.bookTotalMv).toBeCloseTo(1_000_000_000, -3);
    expect(repComplex.checks.find((c) => c.id === "SWF-ALLOC-FOOT-TGT-WT")?.status).toBe("PASS");
    expect(repComplex.checks.find((c) => c.id === "SWF-ALLOC-FOOT-MV")?.status).toBe("PASS");

    // RT147-21 + RT147-23: Exporter includes CPI & Illiquid Assets across cols B..D, and Markdown escapes links/pipes!
    const xOut = await parseXlsxBytes(exportEndowmentSpendingAuditXlsx(repComplex), "rt147_exp.xlsx");
    expect(Number(xOut.sheets[0]?.cells.get("C17")?.cachedValue)).toBeCloseTo(0.08, 4);
    const md = renderEndowmentSpendingMarkdown(repComplex, { clientName: "[evil](https://x.test) | `code`" });
    expect(md).not.toContain("[evil](https://x.test)");
    expect(md).toContain("\\[evil\\]");
  });

  test("RT147-10 & RT147-11: PDF `Category` label alignment & downward `applyTableScaleOverrides` bannerScale=1n honored", () => {
    const mkCell = (colIndex: number, colHeader: string, rawText: string, rowIndex: number, rowLabel: string) => ({
      id: `c-${rowIndex}-${colIndex}`,
      page: 1,
      rowIndex,
      rowLabel,
      colIndex,
      colHeader,
      rawText,
      parsed: parseFinancialNumber(rawText)!,
      bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
      rowBbox: { page: 1, x: 0, y: 0, w: 100, h: 10, pageWidth: 612, pageHeight: 792 },
      appliedScale: 1n,
      scaleSource: "none" as const,
      isBold: false,
      isUnderlined: false,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      extractionConfidence: "EXACT" as const,
    });
    const mkRow = (rowIndex: number, label: string, cells: ReturnType<typeof mkCell>[]) => ({
      rowIndex,
      label,
      cells,
      isSubtotal: false,
      isTotal: /^total/i.test(label),
      underlineKind: "none" as const,
    });
    const pdf: PdfExtractionResult = {
      fileName: "swf_override.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [
        {
          id: "t1",
          page: 1,
          title: "Endowment Spending Summary ($ in millions)",
          bannerScale: 1n,
          headers: ["Metric", "FY2026"],
          rows: [
            mkRow(0, "Beginning Endowment NAV", [mkCell(0, "FY2026", "40,000", 0, "Beginning Endowment NAV")]),
            mkRow(1, "Annual Spending Distribution", [mkCell(0, "FY2026", "1,900", 1, "Annual Spending Distribution")]),
            mkRow(2, "Effective Spending Rate (%)", [mkCell(0, "FY2026", "4.75%", 2, "Effective Spending Rate (%)")]),
          ],
        },
        {
          id: "t2",
          page: 1,
          title: "Asset Class Breakdown",
          bannerScale: 1n,
          headers: ["Category", "Market Value", "Actual Weight (%)"],
          rows: [
            mkRow(0, "Public Equities", [mkCell(0, "", "24000", 0, "Public Equities"), mkCell(1, "", "60%", 0, "Public Equities")]),
            mkRow(1, "Private Equity", [mkCell(0, "", "16000", 1, "Private Equity"), mkCell(1, "", "40%", 1, "Private Equity")]),
            mkRow(2, "Total Portfolio", [mkCell(0, "", "40000", 2, "Total Portfolio"), mkCell(1, "", "100%", 2, "Total Portfolio")]),
          ],
        },
      ],
      narrativeClaims: [],
      allNumericCells: [],
      warnings: [],
    };
    const rep = runEndowmentSpendingAudit({ pdfModel: pdf });
    expect(rep.overallStatus).toBe("PASS");
    // RT147-11: bannerScale=1n honored (NOT re-multiplied by 1e6 from title!)
    expect(rep.metrics.beginningNav).toBe(40_000);
    // RT147-10: "Category" header aligned so both rows extracted!
    expect(rep.assetClasses.length).toBe(2);
    expect(rep.metrics.bookTotalMv).toBe(40_000);
  });
});
