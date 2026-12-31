import { describe, expect, test } from "bun:test";
import {
  formatCreMoney,
  parseFinancialNumber,
  renderCreDebtConstructionMarkdown,
  runCreDebtConstructionAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import { buildCleanXlsxBytes, evaluateFormula, parseXlsxBytes } from "../../packages/xlsx/src/index.ts";

describe("Red-Team Round 153 — CRE Debt / Construction Loan Super-Engine #41 & 1,760-Fn COM.MICROSOFT.* Hardening (RT153-01..RT153-15)", () => {
  test("RT153-01, RT153-07, RT153-12, RT153-13: COM.MICROSOFT.* 3D cross-sheet MAXIFS/MINIFS, XMATCH top-level error, XOR Infinity matrix & ISDATE propagation", () => {
    const ctx = {
      currentSheet: "S1",
      resolveDefinedName: (n: string) => (n === "R3D" ? "S1:S2!A1:A2" : undefined),
      getCellValue: (sh: string, col: number, row: number) => {
        if (sh.toLowerCase() === "s1" && col === 1 && row === 1) return { status: "OK" as const, value: "a" };
        if (sh.toLowerCase() === "s1" && col === 1 && row === 2) return { status: "OK" as const, value: "b" };
        if (sh.toLowerCase() === "s1" && col === 2 && row === 1) return { status: "OK" as const, value: 10 };
        if (sh.toLowerCase() === "s1" && col === 2 && row === 2) return { status: "OK" as const, value: 20 };
        if (sh.toLowerCase() === "s1" && col === 3 && row === 1) return { status: "OK" as const, value: Infinity };
        return { status: "OK" as const, value: null };
      },
    };
    // RT153-01: Cross-sheet 3D ranges & 3D criteria reject cleanly with #VALUE!
    expect(evaluateFormula('=COM.MICROSOFT.MAXIFS(S1!B1:S2!B2,S1!A1:A2,"a")', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=COM.MICROSOFT.MINIFS(S1!B1:S2!B2,S1!A1:A2,"a")', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.MAXIFS(S1!B1:B2,S1!A1:A2,S1:S2!A1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.MAXIFS(S1!B1:B2,S1!A1:A2,R3D)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // RT153-07: XMATCH preserves top-level error in lookup_array (not swallowed as #N/A)
    expect(evaluateFormula('=COM.MICROSOFT.XMATCH("a",1/0)', ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula('=COM.MICROSOFT.XMATCH("a",IF(TRUE,#REF!,S1!A1:A2))', ctx)).toEqual({ status: "ERROR", errorCode: "#REF!" });

    // RT153-12: COM.MICROSOFT.XOR rejects Infinity inside evaluated matrices
    expect(evaluateFormula("=COM.MICROSOFT.XOR(HSTACK(S1!C1,TRUE))", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });

    // RT153-13: ISDATE recognizes COM.MICROSOFT.{IFS,SWITCH,IFNA}
    expect(evaluateFormula("=ISDATE(COM.MICROSOFT.IFS(TRUE,DATE(2026,7,1)))", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=ISDATE(COM.MICROSOFT.SWITCH(1,1,DATE(2026,7,1)))", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=ISDATE(COM.MICROSOFT.IFNA(NA(),DATE(2026,7,1)))", ctx)).toEqual({ status: "OK", value: true });
  });

  test("RT153-02 & RT153-04: AIA G702/G703 'Original Budget | Change Orders | Revised Budget' picks Revised Budget & ignores dollar 'Retainage ($)'", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "CRE_Debt_Summary",
          rows: [
            ["Midtown Tower Construction Loan (USD in millions)", "Draw #5"],
            ["Total Project Cost ($M)", 12.0],
            ["Senior Construction Loan ($M)", 8.0],
            ["Sponsor Equity Commitment ($M)", 4.0],
            ["Costs Incurred to Date ($M)", 6.0],
            ["Remaining Cost to Complete ($M)", 6.0],
            ["Remaining Unfunded Loan Availability ($M)", 6.0],
          ],
        },
        {
          name: "Draw_Schedule",
          rows: [
            ["Cost Line", "Original Budget ($M)", "Change Orders ($M)", "Revised Budget ($M)", "Drawn to Date ($M)", "Remaining ($M)", "Retainage ($)"],
            ["Core & Shell", 4.0, 1.0, 5.0, 3.0, 2.0, "$300,000"],
            ["MEP & Fit-Out", 6.0, 1.0, 7.0, 3.0, 4.0, "$300,000"],
            ["Total Project Costs", 10.0, 2.0, 12.0, 6.0, 6.0, "$600,000"],
          ],
        },
      ]),
      "rt153_02_04.xlsx",
    );
    const rep = runCreDebtConstructionAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.creDebtScore).toBe(100);
    expect(rep.metrics.scheduleTotalBudget).toBe(12_000_000);
    expect(rep.drawLines[0]!.retainagePct).toBeUndefined();
    expect(rep.checks.find((c) => c.id === "CREDEBT-DRAW-HEADLINE-BUD")?.status).toBe("PASS");
  });

  test("RT153-03: Mezzanine Debt Yield / Mezzanine LTV never hijack mezzanineLoanCommitment, debtYieldPct, or stabilizedLtvPct", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "CRE_Debt_Summary",
          rows: [
            ["Harbor Industrial Construction ($M)", "Q3 2026"],
            ["Total Project Cost ($M)", 100.0],
            ["Senior Construction Loan ($M)", 60.0],
            ["Mezzanine Debt Yield", 8.5], // Must NOT bind mezzanineLoanCommitment!
            ["Mezzanine Debt Yield (%)", 5.0], // Must NOT hijack Whole-Loan Debt Yield!
            ["Total Debt Commitment ($M)", 60.0],
            ["Sponsor Equity Commitment ($M)", 40.0],
            ["Stabilized NOI ($M)", 5.7],
            ["Whole-Loan Debt Yield (%)", 9.5],
          ],
        },
      ]),
      "rt153_03.xlsx",
    );
    const rep = runCreDebtConstructionAudit({ xlsxModel: wb });
    expect(rep.metrics.mezzanineLoanCommitment).toBeUndefined();
    expect(rep.metrics.debtYieldPct).toBe(9.5);
    expect(rep.checks.find((c) => c.id === "CREDEBT-DEBT-YIELD-GATE")?.status).toBe("PASS");
    expect(rep.overallStatus).toBe("PASS");
  });

  test("RT153-05, RT153-10, RT153-11: Negative Debt Service, Non-Positive NOI, Negative Current Draw & 2x Fabricated Stabilized Value FAIL and cap score <= 55", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "CRE_Debt_Summary",
          rows: [
            ["Bad Inputs CRE ($M)", "Q3 2026"],
            ["Total Project Cost ($M)", 100.0],
            ["Senior Construction Loan ($M)", 60.0],
            ["Total Debt Commitment ($M)", 60.0],
            ["Sponsor Equity Commitment ($M)", 40.0],
            ["Stabilized NOI ($M)", -5.0],
            ["Exit Cap Rate (%)", 6.0],
            ["As-Stabilized Value ($M)", 100.0],
            ["Annual Debt Service ($M)", -1.0],
            ["Senior Annual Debt Service ($M)", -5.0],
            ["Mezzanine Annual Debt Service ($M)", 2.0],
          ],
        },
        {
          name: "Draw_Schedule",
          rows: [
            ["Cost Line", "Revised Budget ($M)", "Drawn to Date ($M)", "Current Draw ($M)", "Remaining ($M)"],
            ["Concrete", 10.0, 5.0, -1.0, 5.0],
          ],
        },
      ]),
      "rt153_05_10.xlsx",
    );
    const rep = runCreDebtConstructionAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.metrics.creDebtScore).toBeLessThanOrEqual(55);
    expect(rep.checks.find((c) => c.id === "CREDEBT-NOI-NONPOS")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "CREDEBT-STAB-VALUE-PROOF")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "CREDEBT-DS-NONPOS")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "CREDEBT-SENDS-NEG")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "CREDEBT-DRAW-NEG-CUR-2")?.status).toBe("FAIL");

    // RT153-11: Fabricated 2x Stabilized Value MUST cap score <= 55 (not 93/100 A!)
    const fabWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "CRE_Debt_Summary",
          rows: [
            ["Fabricated Valuation ($M)", "Q3 2026"],
            ["Total Project Cost ($M)", 100.0],
            ["Senior Construction Loan ($M)", 60.0],
            ["Total Debt Commitment ($M)", 60.0],
            ["Sponsor Equity Commitment ($M)", 40.0],
            ["Stabilized NOI ($M)", 7.0],
            ["Exit Cap Rate (%)", 7.0],
            ["As-Stabilized Value ($M)", 200.0], // True value = $100M!
            ["Whole-Loan LTC (%)", 60.0],
            ["Stabilized Debt Yield (%)", 11.67],
          ],
        },
      ]),
      "rt153_11.xlsx",
    );
    const fabRep = runCreDebtConstructionAudit({ xlsxModel: fabWb });
    expect(fabRep.checks.find((c) => c.id === "CREDEBT-STAB-VALUE-PROOF")?.status).toBe("FAIL");
    expect(fabRep.metrics.creDebtScore).toBeLessThanOrEqual(55);
  });

  test("RT153-06 & RT153-09: --materiality cannot mask an Out-of-Balance Loan & per-SF ($/SF) rows are never scaled by $M banners", async () => {
    const oobWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "CRE_Debt_Summary",
          rows: [
            ["Out of Balance Tower ($M)", "Draw #6"],
            ["Total Project Cost ($M)", 100.0],
            ["Costs Incurred to Date ($M)", 50.0],
            ["Remaining Cost to Complete ($M)", 50.0],
            ["Remaining Unfunded Loan Availability ($M)", 40.1], // -$9.9M out of balance!
          ],
        },
      ]),
      "rt153_06.xlsx",
    );
    const rep = runCreDebtConstructionAudit({ xlsxModel: oobWb, options: { materiality: 10_000_000 } });
    expect(rep.checks.find((c) => c.id === "CREDEBT-IN-BALANCE-GATE")?.status).toBe("FAIL");
    expect(rep.overallStatus).toBe("FAIL");

    const psfWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "CRE_Debt_Summary",
          rows: [
            ["Industrial Park (USD in millions)", "Draw #3"],
            ["Cost to Complete ($/SF)", 125], // Must be ignored (per-SF metric!)
            ["Remaining Cost to Complete ($M)", 20.0],
            ["Remaining Unfunded Loan Availability ($M)", 20.0],
          ],
        },
      ]),
      "rt153_09.xlsx",
    );
    const psfRep = runCreDebtConstructionAudit({ xlsxModel: psfWb });
    expect(psfRep.metrics.costToComplete).toBe(20_000_000);
    expect(psfRep.checks.find((c) => c.id === "CREDEBT-IN-BALANCE-GATE")?.status).toBe("PASS");
  });

  test("RT153-08: PDF KV tables & narrative claims reject currency/scale on % fields and multiples (x) on non-multiple fields", () => {
    const bbox = { page: 1, x: 0, y: 0, w: 50, h: 10, pageWidth: 612, pageHeight: 792 };
    let cid = 0;
    const mkCell = (rawText: string, colHeader = "Q3 2026") => {
      const parsed = parseFinancialNumber(rawText.replace(/\s*(?:x|bps)\s*$/i, "").trim())!;
      return {
        id: `c${++cid}`,
        page: 1,
        rowIndex: 0,
        colIndex: 1,
        rowLabel: "",
        colHeader,
        rawText,
        parsed,
        bbox,
        appliedScale: 1n,
        scaleSource: "none" as const,
        isSubtotal: false,
        isTotal: false,
        underlineKind: "none" as const,
        extractionConfidence: "EXACT" as const,
      };
    };
    const mkRow = (rowIndex: number, label: string, rawText: string) => ({
      rowIndex,
      label,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      cells: [mkCell(rawText)],
    });
    const pdfModel: PdfExtractionResult = {
      fileName: "cre_pdf_guards.pdf",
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
          id: "T1",
          page: 1,
          title: "Construction Loan Summary (USD in millions)",
          headers: ["Metric", "Q3 2026"],
          bannerScale: 1_000_000n,
          rows: [
            mkRow(0, "Total Project Cost", "100.0"),
            mkRow(1, "Senior Construction Loan", "60.0"),
            mkRow(2, "Sponsor Equity Commitment", "40.0"),
            mkRow(3, "Stabilized Debt Yield", "$8.5M"), // Currency/scale on % field -> MUST BE REJECTED!
            mkRow(4, "Whole-Loan LTC", "$50M"), // Currency/scale on % field -> MUST BE REJECTED!
          ],
        },
      ],
      narrativeClaims: [
        {
          id: "N1",
          page: 1,
          label: "Stabilized LTV",
          contextSnippet: "Stabilized LTV 1.25x",
          rawText: "1.25x", // Multiple on % field -> MUST BE REJECTED!
          parsed: parseFinancialNumber("1.25")!,
          bbox,
        },
      ],
    };
    const rep = runCreDebtConstructionAudit({ pdfModel });
    expect(rep.metrics.debtYieldPct).toBeUndefined();
    expect(rep.metrics.stabilizedLtvPct).toBeUndefined();
    expect(rep.metrics.ltcPct).toBeCloseTo(60, 2); // Derived cleanly from 60/100, NOT $50M!
    expect(rep.overallStatus).toBe("PASS");
  });

  test("RT153-14 & RT153-15: Generic PE_LBO_Debt rejected as INCOMPLETE, CRE subtitle with P&L accepted, and CHF/CAD/INR currency formatting accurate", async () => {
    const lboWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "PE_LBO_Debt",
          rows: [
            ["Sponsor Buyout Debt Stack ($M)", "FY2026"],
            ["Total Debt ($M)", 100.0],
            ["Loan-to-Value (%)", 60.0],
            ["Debt Service Coverage Ratio (x)", 1.8],
          ],
        },
      ]),
      "lbo.xlsx",
    );
    expect(runCreDebtConstructionAudit({ xlsxModel: lboWb }).overallStatus).toBe("INCOMPLETE");

    const crePnlWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Summary",
          rows: [
            ["Income Statement / P&L & Construction Loan Pro Forma (CHF in millions)", "Q3 2026"],
            ["Total Project Cost", 100.0],
            ["Total Debt Commitment", 65.0],
            ["Sponsor Equity Commitment", 35.0],
            ["Whole-Loan LTC (%)", 65.0],
            ["Stabilized NOI", 7.0],
            ["Exit Cap Rate (%)", 5.0],
            ["As-Stabilized Value", 140.0],
            ["Stabilized LTV (%)", 46.43],
          ],
        },
      ]),
      "zurich_cre.xlsx",
    );
    const rep = runCreDebtConstructionAudit({ xlsxModel: crePnlWb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.currency).toBe("CHF");
    expect(formatCreMoney(100_000_000, "CHF")).toBe("CHF 100.00M");
    expect(formatCreMoney(50_000_000, "CAD")).toBe("C$50.00M");
    expect(formatCreMoney(25_000_000, "INR")).toBe("₹25.00M");
    const md = renderCreDebtConstructionMarkdown(rep);
    expect(md).toContain("CHF 100.00M");
    expect(md).not.toContain("$100.00M");
  });
});
