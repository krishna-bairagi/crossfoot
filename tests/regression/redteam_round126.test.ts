import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  detectRowScaleOverride,
  parseFinancialNumber,
  renderProjectFinanceMarkdown,
  runProjectFinanceAudit,
  type PdfExtractionResult,
  type PdfNumericCell,
} from "../../packages/core/src/index.ts";
import { buildCleanXlsxBytes, evaluateFormula, exportProjectFinanceAuditXlsx, parseXlsxBytes } from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot Round 126 Red-Team Regression Suite (RT126-01 .. RT126-22)", () => {
  test("RT126-01, RT126-02, RT126-03: DSRA Required not shadowed by DSRA Balance, negative outflow lock-up leakage caught, & tight covenant tolerance catches $1M breach", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "PF_Covenants",
          rows: [
            ["Project Finance Debt Service ($ in millions)"],
            ["Line Item", "Year 1", "Year 2"],
            ["CFADS", 500, 500],
            ["Total Debt Service", 350, 450],
            ["Period DSCR", 1.43, 1.11],
            ["Equity Distributions", 100, -1.0],
            ["Debt Service Reserve Account Required", 20, null],
            ["DSRA Balance", 10, null],
          ],
        },
      ]),
      "rt126_cov.xlsx",
    );
    const rep = runProjectFinanceAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.metrics.dsraRequired).toBe(20_000_000);
    expect(rep.metrics.dsraBalance).toBe(10_000_000);
    expect(rep.checks.some((c) => c.category === "DSRA Reserve" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.category === "Lock-Up Breach" && c.status === "FAIL" && c.actualValue === 1_000_000)).toBe(true);
  });

  test("RT126-04 & RT126-05: PDF extraction never double-scales inline row scale tokens & aligns non-whitelisted label headers + 1-indexed colIndex", () => {
    const mk = (r: number, c: number, lbl: string, hdr: string, txt: string, scale: bigint): PdfNumericCell => ({
      id: `p1-r${r}-c${c}`,
      page: 1,
      rowIndex: r,
      colIndex: c,
      rowLabel: lbl,
      colHeader: hdr,
      rawText: txt,
      parsed: parseFinancialNumber(txt.replace(/[x×]$/i, ""), { bannerScale: scale })!,
      bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
      appliedScale: scale,
      scaleSource: "banner",
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none",
      extractionConfidence: "EXACT",
    });
    const rows = [
      { rowIndex: 0, label: "Project Revenue ($ in thousands)", cells: [mk(0, 0, "Project Revenue ($ in thousands)", "Year 1", "70,000", 1_000n), mk(0, 1, "Project Revenue ($ in thousands)", "Year 2", "75,000", 1_000n)], isSubtotal: false, isTotal: false, underlineKind: "none" as const },
      { rowIndex: 1, label: "Operating Expenses", cells: [mk(1, 0, "Operating Expenses", "Year 1", "15,000", 1_000n), mk(1, 1, "Operating Expenses", "Year 2", "15,000", 1_000n)], isSubtotal: false, isTotal: false, underlineKind: "none" as const },
      { rowIndex: 2, label: "CFADS", cells: [mk(2, 0, "CFADS", "Year 1", "55,000", 1_000n), mk(2, 1, "CFADS", "Year 2", "60,000", 1_000n)], isSubtotal: false, isTotal: false, underlineKind: "none" as const },
      { rowIndex: 3, label: "Total Debt Service", cells: [mk(3, 0, "Total Debt Service", "Year 1", "35,000", 1_000n), mk(3, 1, "Total Debt Service", "Year 2", "35,000", 1_000n)], isSubtotal: false, isTotal: false, underlineKind: "none" as const },
      { rowIndex: 4, label: "Period DSCR", cells: [mk(4, 0, "Period DSCR", "Year 1", "1.57x", 1n), mk(4, 1, "Period DSCR", "Year 2", "1.71x", 1n)], isSubtotal: false, isTotal: false, underlineKind: "none" as const },
    ];
    const pdfDoc: PdfExtractionResult = {
      fileName: "rt126_pdf.pdf",
      sha256Hex: "e".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [{ id: "t1", page: 1, title: "Project Finance Schedule ($ in thousands)", bannerScale: 1_000n, headers: ["Category", "Year 1", "Year 2"], rows }],
      narrativeClaims: [],
      allNumericCells: rows.flatMap((r) => r.cells),
      warnings: [],
    };
    const rep = runProjectFinanceAudit({ pdfDoc });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.periods.length).toBe(2);
    expect(rep.periods[0]!.cfads).toBe(55_000_000);
    expect(rep.periods[1]!.cfads).toBe(60_000_000);
  });

  test("RT126-06: streamNpv LLCR respects loan-life filter (debtService > 0), quarterly frequency, period gaps & 0% discount rate", async () => {
    // Quarterly with 2 debt quarters + 2 tail quarters at 8% annual (=2% quarterly)
    const wbQ = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Quarterly_PF",
          rows: [
            ["Project Finance Quarterly Debt Sizing ($ in millions)"],
            ["Line Item", "Q1 2026", "Q2 2026", "Q3 2026", "Q4 2026"],
            ["CFADS", 10, 10, 10, 10],
            ["Total Debt Service", 7, 7, 0, 0],
            ["Senior Project Debt", 15, null, null, null],
            ["Senior Debt Interest Rate", { value: 0.08, styleIdx: 4 }, null, null, null],
            ["LLCR", Number(((10 / 1.02 + 10 / Math.pow(1.02, 2)) / 15).toFixed(4)), null, null, null],
          ],
        },
      ]),
      "q_pf.xlsx",
    );
    const repQ = runProjectFinanceAudit({ xlsxModel: wbQ });
    expect(repQ.overallStatus).toBe("PASS");
    expect(repQ.metrics.llcrX).toBeCloseTo((10 / 1.02 + 10 / Math.pow(1.02, 2)) / 15, 3);

    // Period gap (Year 1 and Year 3) + 0% discount rate
    const wbGap = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Gap_PF",
          rows: [
            ["Project Finance Model ($ in millions)"],
            ["Line Item", "Year 1", "Year 3"],
            ["CFADS", 100, 100],
            ["Total Debt Service", 60, 60],
            ["Senior Project Debt", 100, null],
            ["Senior Debt Interest Rate", { value: 0.1, styleIdx: 4 }, null],
            ["LLCR", Number(((100 / 1.1 + 100 / Math.pow(1.1, 3)) / 100).toFixed(4)), null],
          ],
        },
      ]),
      "gap_pf.xlsx",
    );
    const repGap = runProjectFinanceAudit({ xlsxModel: wbGap });
    expect(repGap.metrics.llcrX).toBeCloseTo((100 / 1.1 + 100 / Math.pow(1.1, 3)) / 100, 3);
    const repZero = runProjectFinanceAudit({ xlsxModel: wbGap }, { discountRatePct: 0 });
    expect(repZero.metrics.npvCfadsLoanLife).toBeCloseTo(200_000_000, 0);
  });

  test("RT126-07, RT126-08, RT126-09, RT126-15, RT126-16: Row ($) override, multi-sheet merge, year-like data cell '2025', semi-annual headers & cross-kind suffix rejection", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "CashFlows",
          rows: [
            ["Project Finance Cash Flows ($ in millions)"],
            ["Line Item", "H1 2026", "H2 2026"],
            ["Project Revenue", "2025", 70],
            ["Operating Expenses ($)", 15000000, 15000000],
            ["CFADS", 2010, 55],
            ["Total Debt Service", 35, 35],
            ["Period DSCR", 57.43, 1.57],
          ],
        },
        {
          name: "Sources_Uses",
          rows: [
            ["Project Finance Capitalization ($ in millions)"],
            ["Metric", "Value"],
            ["Total Project Cost", 500],
            ["Senior Project Debt", 250],
            ["Tax Equity Commitment", 100],
            ["Sponsor Equity", 50],
            ["Required DSRA", 20],
            ["DSRA Balance", 5],
          ],
        },
      ]),
      "multi_pf.xlsx",
    );
    const rep = runProjectFinanceAudit({ xlsxModel: wb });
    expect(rep.periods.length).toBe(2);
    expect(rep.periods[0]!.periodLabel).toBe("H1 2026");
    expect(rep.periods[0]!.revenue).toBe(2_025_000_000);
    expect(rep.periods[0]!.opex).toBe(15_000_000);
    expect(rep.checks.some((c) => c.category === "CFADS Waterfall" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.category === "Sources & Uses" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.category === "DSRA Reserve" && c.status === "FAIL")).toBe(true);

    // RT126-16: Reject "%" in MONEY and "x" in MONEY
    const wbBadKind = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "BadKind",
          rows: [
            ["Project Finance ($ in millions)"],
            ["Line Item", "Year 1"],
            ["CFADS", "50%"],
            ["Total Debt Service", "35x"],
            ["Period DSCR", "143%"],
          ],
        },
      ]),
      "bad_kind.xlsx",
    );
    const repBad = runProjectFinanceAudit({ xlsxModel: wbBadKind });
    expect(repBad.overallStatus).toBe("INCOMPLETE");
  });

  test("RT126-11, RT126-12, RT126-13, RT126-14, RT126-19, RT126-20, RT126-22: Mixed Flip %, row hijack guards, tax credit sign, [0,100] flip bounds, negative debt, Common Equity, exporter & no -0.00x", async () => {
    // Mixed formatted IRR (0.085%) + unformatted Pre-Flip (99/1) + Common Equity + PTC Tax Credit (-5) + Row hijack traps
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "PF_Clean_Edge",
          rows: [
            ["Project Finance Debt Sizing ($ in millions)"],
            ["Line Item", "Year 1", "Year 2", "Year 3", "Year 4", "Year 5", "Summary"],
            ["Project Revenue", 70, 72, null, null, null, null],
            ["Operating Expenses", 15, 15, null, null, null, null],
            ["Major Maintenance Reserve Balance", 10, 12, null, null, null, null],
            ["Cash Taxes", -5, -3, null, null, null, null],
            ["CFADS", 60, 60, null, null, null, null],
            ["Total Debt Service", 35, 35, null, null, null, null],
            ["Target DSCR", 1.35, 1.35, null, null, null, null],
            ["Period DSCR", 1.71, 1.71, null, null, null, null],
            ["Cash Available for Equity Distribution", 25, 25, null, null, null, null],
            ["Equity Distributions", 0, 0, null, null, null, null],
            ["Total Project Cost", null, null, null, null, null, 500],
            ["Senior Project Debt", null, null, null, null, null, -250],
            ["Common Equity", null, null, null, null, null, 250],
            ["Tax Equity Target IRR", { value: 0.085, styleIdx: 4 }, null, null, null, null, null],
            ["Pre-Flip Tax Equity Allocation", 99, null, null, null, null, null],
            ["Pre-Flip Sponsor Allocation", 1, null, null, null, null, null],
          ],
        },
      ]),
      "edge_pf.xlsx",
    );
    const rep = runProjectFinanceAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.totalProjectCost).toBe(500_000_000); // read from col G (RT126-22)
    expect(rep.metrics.seniorProjectDebt).toBe(250_000_000);
    expect(rep.metrics.preFlipTaxEquityPct).toBe(99);
    expect(rep.metrics.preFlipSponsorPct).toBe(1);
    const md = renderProjectFinanceMarkdown(rep);
    expect(md).not.toContain("-0.00×");

    // Out-of-bounds flip allocation (105% + -5% = 100%) MUST FAIL!
    const wbOob = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "OOB_Flip",
          rows: [
            ["Project Finance Tax Equity Flip"],
            ["Metric", "Value"],
            ["Pre-Flip Tax Equity Allocation", "105%"],
            ["Pre-Flip Sponsor Allocation", "-5%"],
          ],
        },
      ]),
      "oob_flip.xlsx",
    );
    const repOob = runProjectFinanceAudit({ xlsxModel: wbOob });
    expect(repOob.overallStatus).toBe("FAIL");

    // RT126-19: detectRowScaleOverride
    expect(detectRowScaleOverride("Target Flip IRR")).toBe(1n);
    expect(detectRowScaleOverride("Project Gearing")).toBe(1n);

    // RT126-20: Exporter includes OpEx/Taxes/Sources/Flip & guards empty SUM cols
    const exported = exportProjectFinanceAuditXlsx(rep);
    const exWb = await parseXlsxBytes(exported, "ex_pf.xlsx");
    expect(exWb.sheets.length).toBe(2);
    expect(exWb.sheets[1]!.cells.get("C1")?.cachedValue).toContain("OpEx");
    expect(exWb.sheets[1]!.cells.get("L4")?.cachedValue).toBe("SUMMARY");
  });

  test("RT126-10 & RT126-18: DGET_ADD Infinity #NUM!, string relational >F, no hex '0x10' coercion, error propagation & 3D range #VALUE!", () => {
    const grid: Record<string, number | string | null> = {
      "1,1": "Dept", "2,1": "Amt", "3,1": "IRR_CF",
      "1,2": "Eng", "2,2": 16, "3,2": 100,
      "1,3": "Sales", "2,3": 32, "3,3": 200,
      "1,4": "Inf", "2,4": 1, "3,4": Number.POSITIVE_INFINITY,
      "5,1": "Dept", "5,2": "Inf",
      "6,1": "Dept", "6,2": ">F",
      "7,1": "Amt", "7,2": "0x10",
    };
    const ctx = {
      currentSheet: "Data",
      getCellValue: (_sh: string, col: number, row: number) => ({
        status: "OK" as const,
        value: grid[`${col},${row}`] ?? null,
      }),
    };
    // RT126-10: DGET_ADD Infinity -> #NUM!
    expect(evaluateFormula('=DGET_ADD(A1:C4,"IRR_CF",E1:E2)', ctx).errorCode).toBe("#NUM!");
    // RT126-18: String relational ">F" matches "Sales" (200)
    expect(Number(evaluateFormula('=DSUM_ADD(A1:C3,"IRR_CF",F1:F2)', ctx).value)).toBe(200);
    // RT126-18: Hex string "0x10" MUST NOT match numeric 16!
    expect(Number(evaluateFormula('=DSUM_ADD(A1:C3,"IRR_CF",G1:G2)', ctx).value)).toBe(0);
    // RT126-18: Error propagation on args[0]/args[1]/args[2]
    expect(evaluateFormula('=DSUM_ADD(1/0,"IRR_CF",F1:F2)', ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula('=DSUM(A1:C3,HSTACK(1/0,2),F1:F2)', ctx).errorCode).toBe("#DIV/0!");
    // RT126-18: 3D range rejected with #VALUE!
    expect(evaluateFormula('=DCOUNT_ADD(Sheet1:Sheet3!A1:C3,"IRR_CF",F1:F2)', ctx).errorCode).toBe("#VALUE!");
  });

  test("RT126-17: CLI rejects inverted lockup < default DSCR and allows --discount-rate 0", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-rt126-"));
    try {
      const p = join(dir, "m.xlsx");
      writeFileSync(
        p,
        buildCleanXlsxBytes([
          {
            name: "PF",
            rows: [
              ["Project Finance ($ in millions)"],
              ["Line Item", "Year 1", "Year 2"],
              ["CFADS", 50, 52],
              ["Total Debt Service", 35, 35],
              ["Period DSCR", 1.43, 1.49],
            ],
          },
        ]),
      );
      expect(await runCli(["projfin", p, "--lockup-dscr", "1.0", "--default-dscr", "1.3"])).toBe(1);
      expect(await runCli(["projfin", p, "--default-dscr", "1.3"])).toBe(1);
      expect(await runCli(["projfin", p, "--discount-rate", "0"])).toBe(0);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
