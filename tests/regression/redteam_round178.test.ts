/**
 * Regression Suite — Round 178 Independent Staff Red-Team Audit (Crossfoot v19.1.0)
 * Permanently locks ALL 12 findings (RT178-01..RT178-12) across Semiconductor-Fab CHIPS/EUV Engine (#66),
 * detectRowScaleOverride, exporter, and ARRAYFORMULA scalar single-pass for COM.MICROSOFT.* handlers!
 */
import { describe, expect, test } from "bun:test";
import {
  detectRowScaleOverride,
  parseFinancialNumber,
  renderSemiconductorFabMarkdown,
  runSemiconductorFabAudit,
  type PdfExtractionResult,
  type XlsxWorkbookModel,
} from "../../packages/core/src/index.ts";
import { buildCleanXlsxBytes, evaluateFormula, parseXlsxBytes, type EvalContext } from "../../packages/xlsx/src/index.ts";

async function parseRows(
  sheets: Array<{ name: string; rows: Array<Array<string | number | { formula: string; value?: number | string }>> }>,
  fileName = "rt178_semifab.xlsx",
): Promise<XlsxWorkbookModel> {
  return parseXlsxBytes(buildCleanXlsxBytes(sheets), fileName);
}

describe("Round 178 Staff Red-Team Regressions (Crossfoot v19.1.0)", () => {
  test("RT178-01: SFAB-01B catches $2.5B unfunded CapEx gap when Total Funding Sources ties to sources but falls short of Total Fab CapEx", async () => {
    const wb = await parseRows([
      {
        name: "SemiFab_Gap",
        rows: [
          ["Arizona 2nm Semiconductor Fab CHIPS Model ($ in millions)", "FY2027"],
          ["Total Fab CapEx", 25000],
          ["Sponsor Equity", 8000],
          ["Senior Project Debt", 6500],
          ["CHIPS Direct Grant", 3500],
          ["Section 48D ITC Credit", 2500],
          ["Customer Prepayments", 2000],
          ["Total Funding Sources", 22500], // Ties to sources sum, but $2.5B short of $25B CapEx!
        ],
      },
    ]);
    const rep = runSemiconductorFabAudit(wb);
    const byId = new Map(rep.checks.map((c) => [c.id, c]));
    expect(byId.get("SFAB-01A")?.status).toBe("PASS");
    expect(byId.get("SFAB-01B")?.status).toBe("FAIL");
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.metrics.semifabScore).toBeLessThanOrEqual(50);
  });

  test("RT178-02 & RT178-07: SFAB-02 catches reported subsidy > 65% / > 100% (plus SFAB-NEG) & SFAB-03 catches reported EUV share breach > 92%", async () => {
    const wb = await parseRows([
      {
        name: "SemiFab_UpperBounds",
        rows: [
          ["Semiconductor Fab CHIPS & EUV Model ($ in millions)", "FY2027"],
          ["Total Fab CapEx", 20000],
          ["CHIPS Direct Grant", 6000],
          ["Public Subsidy Ratio (%)", 120], // >100% invalid -> SFAB-NEG FAIL + SFAB-02 FAIL
          ["EUV Tool CapEx", 14000], // 70% computed
          ["EUV CapEx Share (%)", 95], // >92% reported -> SFAB-03A FAIL + SFAB-03 FAIL!
        ],
      },
    ]);
    const rep = runSemiconductorFabAudit(wb);
    const byId = new Map(rep.checks.map((c) => [c.id, c]));
    expect(byId.get("SFAB-NEG")?.status).toBe("FAIL");
    expect(byId.get("SFAB-NEG")?.detail).toContain("Subsidy Share");
    expect(byId.get("SFAB-02")?.status).toBe("FAIL");
    expect(byId.get("SFAB-03")?.status).toBe("FAIL");
    expect(byId.get("SFAB-03")?.actualValue).toBe(95);
  });

  test("RT178-03 & RT178-08: SFAB-07D catches over-sold fab capacity (>100%) & offtake mismatch; column-level decimal detection keeps bare 1% as 1% and 2.5% as 2.5%", async () => {
    // 1. Over-sold fab (4x 30% = 120% > 100%) -> SFAB-07D FAIL!
    const wbOver = await parseRows([
      {
        name: "SemiFab_OverSold",
        rows: [
          ["Semiconductor Fab CHIPS Offtake Model ($ in millions)", "FY2027"],
          ["Total Fab CapEx", 20000],
          ["CHIPS Direct Grant", 4000],
          ["Take-or-Pay Offtake Coverage (%)", 70],
          ["", ""],
          ["Offtaker", "Offtake Share (%)"],
          ["Cust A", 30],
          ["Cust B", 30],
          ["Cust C", 30],
          ["Cust D", 30],
        ],
      },
    ]);
    const repOver = runSemiconductorFabAudit(wbOver);
    expect(repOver.checks.find((c) => c.id === "SFAB-07D")?.status).toBe("FAIL");
    expect(repOver.overallStatus).toBe("FAIL");

    // 2. Bare `1` (=1%) in [45, 35, 1] stays 1% (not 100%), and bare `2.5` subsidy stays 2.5% (FAIL < 10%)!
    const wbDec = await parseRows([
      {
        name: "SemiFab_BarePct",
        rows: [
          ["Semiconductor Fab CHIPS Model ($ in millions)", "FY2027"],
          ["Total Fab CapEx", 20000],
          ["Public Subsidy Ratio", 2.5], // bare 2.5% (<10% FAIL, NOT 250%!)
          ["Wafer Fab Utilization (%)", "85%"],
          ["Leading-Edge Die Yield (%)", "82%"],
          ["Take-or-Pay Offtake Coverage (%)", "81%"],
          ["", ""],
          ["Offtaker", "Offtake Share (%)"],
          ["Alpha", 45],
          ["Beta", 35],
          ["Gamma", 1], // 1%, NOT 100%!
        ],
      },
    ]);
    const repDec = runSemiconductorFabAudit(wbDec);
    expect(repDec.metrics.subsidySharePct).toBeCloseTo(2.5, 2);
    expect(repDec.checks.find((c) => c.id === "SFAB-02")?.status).toBe("FAIL");
    expect(repDec.metrics.maxOfftakerSharePct).toBeCloseTo(45.0, 2);
    expect(repDec.checks.find((c) => c.id === "SFAB-07D")?.status).toBe("PASS");
  });

  test("RT178-04: Qualifier rows (Maximum, Prior Year, Projected, Budget Variance, Application Fee, Carryforward, Future, Before Taxes) NEVER shadow real metrics", async () => {
    const wb = await parseRows([
      {
        name: "SemiFab_Qualifiers",
        rows: [
          ["Semiconductor Fab CHIPS Act Model ($ in millions)", "FY2027"],
          ["Maximum Offtake Coverage (%)", 90],
          ["Maximum Fab Utilization (%)", 95],
          ["Prior Year Die Yield (%)", 90],
          ["Projected Fab DSCR (x)", 2.5],
          ["Total Fab CapEx Budget Variance", 1200],
          ["CHIPS Direct Grant Application Fee", 5],
          ["Section 48D ITC Credit Carryforward", 200],
          ["EUV Tool CapEx Commitment (Future)", 5000],
          ["Fab CFADS Before Taxes", 4000],
          ["Historical Annual Debt Service", 500],
          // Real rows below:
          ["Total Fab CapEx", 20000],
          ["CHIPS Direct Grant", 3000],
          ["Section 48D ITC Credit", 3000],
          ["EUV Tool CapEx", 14000],
          ["Wafer Fab Utilization (%)", 55], // FAIL
          ["Leading-Edge Die Yield (%)", 45], // FAIL
          ["Take-or-Pay Offtake Coverage (%)", 30], // FAIL
          ["Fab CFADS", 1200],
          ["Annual Debt Service", 1600], // 0.75x FAIL
        ],
      },
    ]);
    const rep = runSemiconductorFabAudit(wb);
    expect(rep.metrics.totalFabCapex).toBe(20_000_000_000);
    expect(rep.metrics.chipsDirectGrant).toBe(3_000_000_000);
    expect(rep.metrics.itc48dCredit).toBe(3_000_000_000);
    expect(rep.metrics.euvToolCapex).toBe(14_000_000_000);
    expect(rep.metrics.fabUtilizationPct).toBeCloseTo(55, 2);
    expect(rep.metrics.waferYieldPct).toBeCloseTo(45, 2);
    expect(rep.metrics.offtakeCoveragePct).toBeCloseTo(30, 2);
    expect(rep.metrics.fabDscrX).toBeCloseTo(0.75, 2);
  });

  test("RT178-05: ARRAYFORMULA with scalar volatile/defined-name/OFFSET args evaluates strictly ONCE across COM.MICROSOFT.* handlers", () => {
    let defLookups = 0;
    let cellReads = 0;
    const ctx: EvalContext = {
      currentSheet: "Sheet1",
      getCellValue: (sh, col, row) => {
        if (sh === "Sheet1" && col === 1 && row === 1) {
          cellReads++;
          // Returns 0.5 on 1st read (valid), 1.5 on 2nd read (#NUM!) to prove strictly single-pass!
          return { status: "OK", value: cellReads === 1 ? 0.5 : 1.5 };
        }
        return { status: "OK", value: null };
      },
      resolveDefinedName: (name) => {
        if (name.toUpperCase() === "VOL_X") {
          defLookups++;
          return "0.28";
        }
        return undefined;
      },
    };

    const r1 = evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.ACOS(VOL_X))", ctx);
    expect(r1.status).toBe("OK");
    expect(r1.value as number).toBeCloseTo(Math.acos(0.28), 12);
    expect(defLookups).toBe(1);

    const r2 = evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.ACOS(OFFSET(A1,0,0)))", ctx);
    expect(r2.status).toBe("OK");
    expect(r2.value as number).toBeCloseTo(Math.acos(0.5), 12);
    expect(cellReads).toBe(1);
  });

  test("RT178-06, RT178-09, RT178-10, RT178-11 & RT178-12: WSPM scaling & detectSheetScale isolation, dual-table CapEx break, monetary Subsidy Stack override, CNY currency symbol & exclusion guard", async () => {
    // RT178-06 & RT178-10: detectRowScaleOverride
    expect(detectRowScaleOverride("Wafer Capacity (k WSPM)")).toBe(1_000n);
    expect(detectRowScaleOverride("Wafer Starts per Month (000s)")).toBe(1_000n);
    expect(detectRowScaleOverride("Subsidy Stack")).toBeUndefined();
    expect(detectRowScaleOverride("Public Subsidy Support")).toBeUndefined();
    expect(detectRowScaleOverride("Public Subsidy Ratio (%)")).toBe(1n);

    // RT178-06: Installed WSPM (000s) does NOT pollute monetary sheet scale (CapEx stays $20B, not $20T!) & WSPM scales 45 -> 45,000!
    const wbWspm = await parseRows([
      {
        name: "Fab_Exact",
        rows: [
          ["Semiconductor Fab CHIPS Act Model", "FY2027"],
          ["Installed WSPM (000s)", 45],
          ["Total Fab CapEx", 20_000_000_000],
          ["CHIPS Direct Grant", 5_000_000_000],
          ["", ""],
          ["Fab Module", "Wafer Capacity (k WSPM)"],
          ["Mod 1", 25],
          ["Mod 2", 20],
        ],
      },
    ]);
    const repWspm = runSemiconductorFabAudit(wbWspm, { currency: "CNY" });
    expect(repWspm.metrics.totalFabCapex).toBe(20_000_000_000);
    expect(repWspm.metrics.waferCapacityWspm).toBe(45_000);
    expect(repWspm.checks.find((c) => c.id === "SFAB-07C")?.status).toBe("PASS");
    // RT178-11: CNY renders "CNY " (not "$") in memo!
    expect(renderSemiconductorFabMarkdown(repWspm)).toContain("CNY 20.00B");

    // RT178-06 PDF: "45k" WSPM extracts as 45,000 (not 45)
    const pdf: PdfExtractionResult = {
      fileName: "fab_k.pdf",
      sha256Hex: "3".repeat(64),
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
          title: "Semiconductor Fab CHIPS Summary ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Metric", "FY2027"],
          rows: [
            {
              rowIndex: 0,
              label: "Wafer Start Capacity (WSPM)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                {
                  id: "c0",
                  page: 1,
                  rowIndex: 0,
                  colIndex: 1,
                  rowLabel: "Wafer Start Capacity (WSPM)",
                  colHeader: "FY2027",
                  rawText: "45k",
                  parsed: parseFinancialNumber("45k", { locale: "US", bannerScale: 1n, allowYearLikeNumber: true })!,
                  appliedScale: 1_000n,
                  scaleSource: "suffix",
                  isSubtotal: false,
                  isTotal: false,
                  underlineKind: "none",
                  extractionConfidence: "EXACT",
                  bbox: { page: 1, x: 100, y: 100, w: 60, h: 10, pageWidth: 612, pageHeight: 792 },
                },
              ],
            },
            {
              rowIndex: 1,
              label: "Wafer Fab Utilization (%)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                {
                  id: "c1",
                  page: 1,
                  rowIndex: 1,
                  colIndex: 1,
                  rowLabel: "Wafer Fab Utilization (%)",
                  colHeader: "FY2027",
                  rawText: "85%",
                  parsed: parseFinancialNumber("85%", { locale: "US", bannerScale: 1n, allowYearLikeNumber: true })!,
                  appliedScale: 1n,
                  scaleSource: "row_override",
                  isSubtotal: false,
                  isTotal: false,
                  underlineKind: "none",
                  extractionConfidence: "EXACT",
                  bbox: { page: 1, x: 100, y: 120, w: 60, h: 10, pageWidth: 612, pageHeight: 792 },
                },
              ],
            },
          ],
        },
      ],
      narrativeClaims: [],
    };
    expect(runSemiconductorFabAudit(pdf).metrics.waferCapacityWspm).toBe(45_000);

    // RT178-09: Dual-table CapEx does NOT let EUV sub-table hide $5B Total Fab CapEx break
    const wbDual = await parseRows([
      {
        name: "Dual_Capex",
        rows: [
          ["Semiconductor Fab CHIPS & EUV Model ($ in millions)", "FY2027"],
          ["Total Fab CapEx", 25000],
          ["EUV Tool CapEx", 17500],
          ["", ""],
          ["Fab Module", "CapEx ($M)"],
          ["Phase 1", 10000],
          ["Phase 2", 10000], // Sums to $20B vs $25B Total Fab CapEx ($5B break!)
          ["", ""],
          ["Tool Package", "CapEx ($M)"],
          ["ASML EUV", 10000],
          ["Etch & Dep", 7500], // Ties to $17.5B EUV Tool CapEx
        ],
      },
    ]);
    const repDual = runSemiconductorFabAudit(wbDual);
    expect(repDual.checks.find((c) => c.id === "SFAB-07A")?.status).toBe("FAIL");

    // RT178-12: Non-SemiFab CCP workbook mentioning "Semiconductor Fab Lease" deep in row 10 is still rejected!
    const wbExcl = await parseRows([
      {
        name: "CCP_Clearing",
        rows: [
          ["QCCP Clearinghouse PFMI Disclosure ($ in millions)", "Q4 2026"],
          ["Cover-2 Stress Loss", 2000],
          ["Skin-in-the-Game (SITG)", 120],
          ["Mutualized Default Fund", 2380],
          ["Qualifying Liquid Resources", 5500],
          ["Note 1", "Misc"],
          ["Note 2", "Misc"],
          ["Note 3", "Misc"],
          ["Note 4", "Misc"],
          ["Semiconductor Fab Collateral Note", 100],
          ["CHIPS Act Reference", 50],
        ],
      },
    ]);
    expect(runSemiconductorFabAudit(wbExcl).overallStatus).toBe("INCOMPLETE");
  });
});
