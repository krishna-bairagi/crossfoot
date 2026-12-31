import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  detectRowScaleOverride,
  parseFinancialNumber,
  runSpinoffCarveoutAudit,
  type PdfExtractionResult,
  type PdfNumericCell,
} from "../../packages/core/src/index.ts";
import { buildCleanXlsxBytes, evaluateFormula, parseXlsxBytes } from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot Round 128 Red-Team Regression Suite (RT128-01 .. RT128-23)", () => {
  test("RT128-01, RT128-02, RT128-17: CLI --taxable works, taxFreeSection355:false skips §361(b) & §355 checks, NZD supported & (CHF m) scaled", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-rt128-"));
    try {
      const p = join(dir, "taxable_so.xlsx");
      writeFileSync(
        p,
        buildCleanXlsxBytes([
          {
            name: "Taxable_Spinoff",
            rows: [
              ["Taxable Spin-Off Model (CHF m)"],
              ["Line Item", "Amount"],
              ["Parent Consolidated Revenue", 5000],
              ["RemainCo Revenue", 3400],
              ["SpinCo Revenue", 1600],
              ["Cash Dividend Upstreamed to RemainCo", 1000],
              ["Parent Tax Basis in SpinCo", 500],
              ["Distributed SpinCo Ownership", { value: 0.7, styleIdx: 4 }],
              ["Retained SpinCo Ownership", { value: 0.3, styleIdx: 4 }],
            ],
          },
        ]),
      );
      expect(await runCli(["spinoff", p, "--taxable", "--fail-on-red"])).toBe(0);
      expect(await runCli(["spinoff", p, "--taxable", "--currency", "NZD"])).toBe(0);

      const wb = await parseXlsxBytes(
        buildCleanXlsxBytes([
          {
            name: "CHF_Spinoff",
            rows: [
              ["Swiss Spin-Off Model (CHF m)"],
              ["Line Item", "Amount"],
              ["Parent Consolidated Revenue", 5000],
              ["RemainCo Revenue", 3400],
              ["SpinCo Revenue", 1600],
            ],
          },
        ]),
        "chf.xlsx",
      );
      const rep = runSpinoffCarveoutAudit({ xlsxModel: wb });
      expect(rep.metrics.currency).toBe("CHF");
      expect(rep.metrics.parentRevenue).toBe(5_000_000_000);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("RT128-03, RT128-04, RT128-14, RT128-15, RT128-19: Strict [0,100] §355 ownership bounds, signed TSA stranded cost roll-forward, mixed-precision % reconciliation, TSA merge & gap continuity, & indented 1-period table", async () => {
    // RT128-03: 125% distributed & 100.2% / -0.2% MUST FAIL
    const wb125 = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "OOB_125",
          rows: [
            ["Spin-Off Model"],
            ["Line Item", "Amount"],
            ["Distributed SpinCo Ownership", "125%"],
          ],
        },
      ]),
      "oob125.xlsx",
    );
    expect(runSpinoffCarveoutAudit({ xlsxModel: wb125 }).overallStatus).toBe("FAIL");

    const wbNegRet = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "OOB_NegRet",
          rows: [
            ["Spin-Off Model"],
            ["Line Item", "Amount"],
            ["Distributed SpinCo Ownership", "100.2%"],
            ["Retained SpinCo Ownership", "-0.2%"],
          ],
        },
      ]),
      "oobneg.xlsx",
    );
    expect(runSpinoffCarveoutAudit({ xlsxModel: wbNegRet }).overallStatus).toBe("FAIL");

    // RT128-04: Negative ending stranded cost & sign flip MUST FAIL
    const wbNegTsa = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Neg_TSA",
          rows: [
            ["TSA Stranded Cost Schedule ($ in millions)"],
            ["Line Item", "Year 1", "Year 2"],
            ["Opening Stranded Costs", 10, 5],
            ["Stranded Cost Mitigation Savings", 5, 0],
            ["Ending Stranded Costs", -5, -5],
          ],
        },
      ]),
      "neg_tsa.xlsx",
    );
    expect(runSpinoffCarveoutAudit({ xlsxModel: wbNegTsa }).overallStatus).toBe("FAIL");

    // RT128-14: Formatted 98% + unformatted 2 -> 98% + 2% = 100% PASS!
    const wbMixed = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Mixed_Pct",
          rows: [
            ["Spin-Off Ownership"],
            ["Line Item", "Amount"],
            ["Distributed SpinCo Ownership", { value: 0.98, styleIdx: 4 }],
            ["Retained SpinCo Ownership", 2],
          ],
        },
      ]),
      "mixed.xlsx",
    );
    const repMixed = runSpinoffCarveoutAudit({ xlsxModel: wbMixed });
    expect(repMixed.overallStatus).toBe("PASS");
    expect(repMixed.metrics.retainedOwnershipPct).toBeCloseTo(2, 4);

    // RT128-15: Missing Year 2 ending does NOT compare Year 3 opening vs Year 1 ending, AND TSA fee preserved on merge!
    const wbGap = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Primary_TSA",
          rows: [
            ["Spin-Off TSA Fees ($ in millions)"],
            ["Line Item", "Year 1", "Year 2", "Year 3"],
            ["TSA Fees", 12, 6, 0],
            ["Distributed SpinCo Ownership", { value: 0.85, styleIdx: 4 }, null, null],
          ],
        },
        {
          name: "Secondary_Stranded",
          rows: [
            ["TSA Stranded Cost Run-Off ($ in millions)"],
            ["Line Item", "Year 1", "Year 2", "Year 3"],
            ["Opening Stranded Costs", 25, null, 5],
            ["Stranded Cost Mitigation Savings", 10, null, 5],
            ["Ending Stranded Costs", 15, null, 0],
          ],
        },
      ]),
      "gap_tsa.xlsx",
    );
    const repGap = runSpinoffCarveoutAudit({ xlsxModel: wbGap });
    expect(repGap.overallStatus).toBe("PASS");
    expect(repGap.tsaSchedule[0]!.tsaFee).toBe(12_000_000);

    // RT128-19: Indented 1-period TSA table in Col B
    const wbInd = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Indented_TSA",
          rows: [
            [null, "Spin-Off TSA ($ in millions)", null],
            [null, "Opening Stranded Costs", 25],
            [null, "Stranded Cost Mitigation Savings", 10],
            [null, "Ending Stranded Costs", 15],
          ],
        },
      ]),
      "ind.xlsx",
    );
    expect(runSpinoffCarveoutAudit({ xlsxModel: wbInd }).overallStatus).toBe("PASS");
  });

  test("RT128-08, RT128-09, RT128-10, RT128-13, RT128-16, RT128-18, RT128-20: No SOTP dis-synergy double-count, signed RemainCo net cash & downstream injection, share scale 'except shares in millions' / '(M)', §355 banner regex, mixed-sign dis-synergy, detectRowScaleOverride & multi-table same-page PDF", async () => {
    // RT128-08 + RT128-10 + RT128-13 + RT128-16
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "S355_Deal",
          rows: [
            ["§355 Transaction Summary ($ in billions, except shares in millions)"],
            ["Line Item", "Amount"],
            ["Parent Consolidated EBITDA", 1.0],
            ["Stranded Corporate Costs", 0.025],
            ["Incremental Public-Co Costs", 0.015],
            ["Total Annual Dis-Synergies", 0.04],
            ["RemainCo Standalone EBITDA", 0.68],
            ["SpinCo Standalone EBITDA", 0.28],
            ["RemainCo Target Multiple", 12.0],
            ["SpinCo Target Multiple", 11.5],
            ["RemainCo Implied EV", 8.16],
            ["SpinCo Implied EV", 3.22],
            ["Capitalized Dis-Synergies", 0.4], // Memo line — MUST NOT be double-subtracted!
            ["Combined Post-Spin EV", 11.38],
            ["Parent Diluted Shares (M)", 400],
            ["Distribution Ratio", 0.25],
            ["SpinCo Shares Distributed", 100],
          ],
        },
      ]),
      "s355.xlsx",
    );
    const rep = runSpinoffCarveoutAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.parentDilutedShares).toBe(400_000_000);
    expect(rep.metrics.spincoSharesDistributed).toBe(100_000_000);
    expect(rep.warnings.some((w) => w.includes("already deduct annual dis-synergies"))).toBe(true);

    // RT128-09: Signed RemainCo net cash (-250) & negative downstream equity injection (-100) NOT treated as §361(b) boot!
    const wbSigned = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Signed_Debt",
          rows: [
            ["Spin-Off Debt Allocation ($ in millions)"],
            ["Line Item", "Amount"],
            ["Parent Pre-Spin Debt", 500],
            ["SpinCo Debt Raised", 750],
            ["Cash Dividend Upstreamed to RemainCo", 750],
            ["RemainCo Pro Forma Debt", -250],
          ],
        },
      ]),
      "signed_debt.xlsx",
    );
    expect(runSpinoffCarveoutAudit({ xlsxModel: wbSigned }).overallStatus).toBe("PASS");

    const wbInj = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Downstream_Inj",
          rows: [
            ["Spin-Off Capitalization ($ in millions)"],
            ["Line Item", "Amount"],
            ["Cash Dividend Upstreamed to RemainCo", -100],
            ["Parent Tax Basis in SpinCo", 80],
          ],
        },
      ]),
      "inj.xlsx",
    );
    expect(runSpinoffCarveoutAudit({ xlsxModel: wbInj }).overallStatus).toBe("PASS");

    // RT128-16: Signed dis-synergy cost offset (25 + -15 = 10)
    const wbOff = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Offset_DisSyn",
          rows: [
            ["Spin-Off Dis-Synergies ($ in millions)"],
            ["Line Item", "Amount"],
            ["Stranded Corporate Costs", 25],
            ["Incremental Public-Co Costs", -15],
            ["Total Annual Dis-Synergies", 10],
          ],
        },
      ]),
      "off.xlsx",
    );
    expect(runSpinoffCarveoutAudit({ xlsxModel: wbOff }).overallStatus).toBe("PASS");

    // RT128-18: detectRowScaleOverride
    for (const lbl of [
      "RemainCo Debt / EBITDA",
      "SpinCo Debt / EBITDA",
      "RemainCo Pro Forma Debt / EBITDA",
      "RemainCo Standalone Multiple",
      "SpinCo Standalone Leverage",
      "Parent Pre-Spin Leverage",
    ]) {
      expect(detectRowScaleOverride(lbl)).toBe(1n);
    }

    // RT128-20: Same-page multi-table PDF gets distinct sheetNames (Page_1_T1 / Page_1_T2)
    const mk = (r: number, lbl: string, txt: string): PdfNumericCell => ({
      id: `p1-r${r}`,
      page: 1,
      rowIndex: r,
      colIndex: 0,
      rowLabel: lbl,
      colHeader: "Amount",
      rawText: txt,
      parsed: parseFinancialNumber(txt, { bannerScale: 1_000_000n })!,
      bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
      appliedScale: 1_000_000n,
      scaleSource: "banner",
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none",
      extractionConfidence: "EXACT",
    });
    const pdfDoc: PdfExtractionResult = {
      fileName: "two_tbl_p1.pdf",
      sha256Hex: "c".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [
        {
          id: "t1",
          page: 1,
          title: "Spin-Off Dividend ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Line Item", "Amount"],
          rows: [{ rowIndex: 0, label: "Cash Dividend Upstreamed to RemainCo", cells: [mk(0, "Cash Dividend Upstreamed to RemainCo", "750")], isSubtotal: false, isTotal: false, underlineKind: "none" }],
        },
        {
          id: "t2",
          page: 1,
          title: "Spin-Off Tax Basis ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Line Item", "Amount"],
          rows: [{ rowIndex: 0, label: "Parent Tax Basis in SpinCo", cells: [mk(0, "Parent Tax Basis in SpinCo", "850")], isSubtotal: false, isTotal: false, underlineKind: "none" }],
        },
      ],
      narrativeClaims: [],
      allNumericCells: [],
      warnings: [],
    };
    const pdfRep = runSpinoffCarveoutAudit({ pdfDoc });
    expect(pdfRep.overallStatus).toBe("PASS");
    const refSheets = new Set(pdfRep.checks.flatMap((c) => c.refs.map((r) => r.sheet)));
    expect(refSheets.has("Page_1_T1")).toBe(true);
    expect(refSheets.has("Page_1_T2")).toBe(true);
  });

  test("RT128-05, RT128-06, RT128-07, RT128-11, RT128-12: Conditional & Quantile *_ADD hardening (non-matching errors, 1e308 cancellation, 3D refs, hex rejection, lazy non-finite)", () => {
    const grid: Record<string, { status: "OK" | "ERROR"; value?: number | string | null; errorCode?: string }> = {
      "1,2": { status: "OK", value: "Eng" }, "2,2": { status: "OK", value: "US" }, "5,2": { status: "OK", value: -1000 },
      "1,3": { status: "OK", value: "Sales" }, "2,3": { status: "OK", value: "US" }, "5,3": { status: "OK", value: 400 },
      "1,4": { status: "OK", value: "Eng" }, "2,4": { status: "OK", value: "EU" }, "5,4": { status: "OK", value: 500 },
      "1,5": { status: "OK", value: "Ops" }, "2,5": { status: "OK", value: "EU" }, "5,5": { status: "OK", value: 600 },
      "1,6": { status: "OK", value: "Sales" }, "2,6": { status: "OK", value: "EU" }, "5,6": { status: "ERROR", errorCode: "#DIV/0!" },
      "1,7": { status: "ERROR", errorCode: "#N/A" }, "2,7": { status: "OK", value: "EU" }, "5,7": { status: "OK", value: 100 },
      "1,8": { status: "OK", value: "Big" }, "5,8": { status: "OK", value: 1e308 },
      "1,9": { status: "OK", value: "Big" }, "5,9": { status: "OK", value: 1e308 },
      "1,10": { status: "OK", value: "Big" }, "5,10": { status: "OK", value: -1e308 },
      "5,11": { status: "OK", value: 16 },
      "1,12": { status: "OK", value: "Inf" }, "5,12": { status: "OK", value: Number.POSITIVE_INFINITY },
    };
    const ctx = {
      currentSheet: "Data",
      getCellValue: (_sh: string, col: number, row: number) =>
        grid[`${col},${row}`] ?? { status: "OK" as const, value: null },
    };

    // RT128-05: Errors in non-matching rows ignored; COUNTIF_ADD can even count "#N/A"!
    expect(Number(evaluateFormula('=SUMIF_ADD(A2:A6,"Eng",E2:E6)', ctx).value)).toBe(-500);
    expect(Number(evaluateFormula('=SUMIFS_ADD(E2:E6,A2:A6,"Eng",B2:B6,"EU")', ctx).value)).toBe(500);
    expect(Number(evaluateFormula('=AVERAGEIF_ADD(A2:A6,"Eng",E2:E6)', ctx).value)).toBe(-250);
    expect(Number(evaluateFormula('=COUNTIF_ADD(A2:A7,"Eng")', ctx).value)).toBe(2);
    expect(Number(evaluateFormula('=COUNTIF_ADD(A2:A7,"#N/A")', ctx).value)).toBe(1);
    expect(Number(evaluateFormula('=COUNTIFS_ADD(A2:A7,"Eng",B2:B7,"EU")', ctx).value)).toBe(1);

    // RT128-06: SUMIF_ADD & SUMIFS_ADD 1e308 cancellation-aware balanced sum
    expect(Number(evaluateFormula('=SUMIF_ADD(A8:A10,"Big",E8:E10)', ctx).value)).toBe(1e308);
    expect(Number(evaluateFormula('=SUMIFS_ADD(E8:E10,A8:A10,"Big")', ctx).value)).toBe(1e308);

    // RT128-07: PERCENTILE_ADD & QUARTILE_ADD reject 3D sheet ranges with #VALUE!
    expect(evaluateFormula("=PERCENTILE_ADD(Sheet1:Sheet3!E2:E5,0.5)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=QUARTILE_ADD(Sheet1:Sheet3!E2:E5,2)", ctx).errorCode).toBe("#VALUE!");

    // RT128-11: Hex literal strings rejected
    expect(Number(evaluateFormula('=COUNTIF_ADD(E11:E11,"0x10")', ctx).value)).toBe(0);
    expect(Number(evaluateFormula('=SUMIF_ADD(E11:E11,">0x0F",E11:E11)', ctx).value)).toBe(0);
    expect(evaluateFormula('=PERCENTILE_ADD(E2:E5,"0x0")', ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula('=QUARTILE_ADD(E2:E5,"0x3")', ctx).errorCode).toBe("#VALUE!");

    // RT128-12: COUNTIFS_ADD lazy non-finite check ignores non-matching Infinity row!
    expect(Number(evaluateFormula('=COUNTIFS_ADD(A2:A12,"Ops",E2:E12,">0")', ctx).value)).toBe(1);
  });
});
