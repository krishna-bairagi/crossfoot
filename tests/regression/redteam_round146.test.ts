import { describe, expect, test } from "bun:test";
import {
  parseFinancialNumber,
  runVentureDebtAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportVentureDebtAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v15.6.0 Round 146 Permanent Red-Team Regression Suite (RT146-01 .. RT146-20)", () => {
  test("RT146-01 + RT146-02 + RT146-03 + RT146-05 + RT146-06 + RT146-07 + RT146-08: Monthly Net Burn, Hyphenated Last-Round, ($) Banner Preservation, 48m Month Shorthand, Multi-Word Tranche Total, FCF Margin & Dollar Origination Fee", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "Venture_Debt_Facility",
        rows: [
          ["Stratos Venture Debt ($ in millions)"],
          ["Total Facility Commitment ($)", 50], // RT146-03: ($) MUST NOT collapse 1,000,000x!
          ["Drawn Principal ($)", 30],
          ["Undrawn Availability ($)", 20],
          ["Last Equity Round Size ($)", 100],
          ["Debt-to-Last-Equity-Round (%)", 30.0], // RT146-02: Hyphenated label MUST fire VDEBT-LAST-ROUND-PROOF!
          ["Base Rate (Prime)", 7.5],
          ["Free Cash Flow Margin (%)", 15.0], // RT146-07: MUST NOT hijack cashMarginPct!
          ["Contribution Margin (%)", 68.0],
          ["Cash Margin (%)", 3.25],
          ["Cash Coupon Rate (%)", 10.75],
          ["Origination Fee", 0.5], // RT146-08: Unformatted $0.5M on ($ in millions) sheet MUST NOT become 50%!
          ["End-of-Term (EOT) Fee (%)", 5.0],
          ["End-of-Term (EOT) Fee Amount ($)", 1.5],
          ["Total Facility Term", "48m"], // RT146-05: 48m -> 48 months, NOT 48,000,000!
          ["Interest-Only Period", "18m"],
          ["Amortization Period", "30m"],
          ["Effective All-In Yield (%)", 12.6],
          ["Unrestricted Cash ($)", 45],
          ["Monthly Net Burn ($)", 2.0], // RT146-01: MUST extract 2e6 & run VDEBT-RUNWAY-PROOF!
          ["Cash Runway", "22.5m"],
        ],
      },
      {
        name: "Tranche_Book",
        rows: [
          ["Tranche Schedule ($ in millions)"],
          ["Tranche", "Milestone", "Commitment ($)", "Drawn ($)", "Undrawn ($)"],
          ["Tranche A", "Close", 30, 30, 0],
          ["Tranche B", "ARR >= $45M", 20, 0, 20],
          ["Total Facility Commitment", "", 50, 30, 20], // RT146-06: Multi-word total MUST stop table loop!
        ],
      },
    ]);

    const wb = await parseXlsxBytes(xlsxBytes, "rt146_clean.xlsx");
    const rep = runVentureDebtAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.totalCommitment).toBeCloseTo(50e6, 0);
    expect(rep.metrics.monthlyNetBurn).toBeCloseTo(2e6, 0);
    expect(rep.metrics.termMonths).toBe(48);
    expect(rep.metrics.ioMonths).toBe(18);
    expect(rep.metrics.cashRunwayMonths).toBeCloseTo(22.5, 1);
    expect(rep.metrics.originationFeePct).toBeUndefined();
    expect(rep.metrics.cashMarginPct).toBeCloseTo(3.25, 2);
    expect(rep.tranches.length).toBe(2);
    expect(rep.metrics.trancheTotalCommitment).toBeCloseTo(50e6, 0);
    expect(rep.checks.some((c) => c.id === "VDEBT-RUNWAY-PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.id === "VDEBT-LAST-ROUND-PROOF" && c.status === "PASS")).toBe(true);

    // RT146-18: Exported string formula B14 must include cached string value "PASS"!
    const expWb = await parseXlsxBytes(exportVentureDebtAuditXlsx(rep), "rt146_exp.xlsx");
    expect(expWb.sheets[0]!.cells.get("B14")?.cachedValue).toBe("PASS");
  });

  test("RT146-04: PDF Table 2 without banner (actual dollars) does NOT inherit Table 1 $M docScale", () => {
    const mkBox = (x: number, y: number, w: number, h: number) => ({ page: 1, x, y, w, h, pageWidth: 612, pageHeight: 792 });
    const mkRow = (rowIndex: number, label: string, raw: string, bannerScale: bigint) => ({
      rowIndex,
      label,
      labelBBox: mkBox(10, 100 + rowIndex * 14, 90, 12),
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      cells: [
        {
          id: `c-${bannerScale}-${rowIndex}`,
          page: 1,
          rowIndex,
          colIndex: 1,
          rowLabel: label,
          colHeader: "FY2026",
          rawText: raw,
          parsed: parseFinancialNumber(raw, { bannerScale })!,
          bbox: mkBox(150, 100 + rowIndex * 14, 80, 12),
          appliedScale: bannerScale,
          scaleSource: bannerScale > 1n ? ("banner" as const) : ("none" as const),
          isSubtotal: false,
          isTotal: false,
          underlineKind: "none" as const,
          extractionConfidence: "EXACT" as const,
        },
      ],
    });
    const pdf: PdfExtractionResult = {
      fileName: "mixed_scale.pdf",
      sha256Hex: "b".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      narrativeClaims: [],
      allNumericCells: [],
      warnings: [],
      tables: [
        {
          id: "t1",
          page: 1,
          title: "Summary ($ in millions)",
          bannerScale: 1_000_000n,
          bannerText: "$ in millions",
          headers: ["Metric", "FY2026"],
          rows: [mkRow(0, "Total Facility Commitment", "50", 1_000_000n)],
        },
        {
          id: "t2",
          page: 1,
          title: "Loan Balances (Exact)",
          bannerScale: 1n,
          headers: ["Metric", "FY2026"],
          rows: [
            mkRow(0, "Drawn Principal", "30,000,000", 1n),
            mkRow(1, "Undrawn Availability", "20,000,000", 1n),
            mkRow(2, "Facility Utilization (%)", "60.00%", 1n),
          ],
        },
      ],
    };
    const rep = runVentureDebtAudit({ pdfModel: pdf });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.drawnPrincipal).toBeCloseTo(30e6, 0);
    expect(rep.metrics.utilizationPct).toBeCloseTo(60.0, 2);
  });

  test("RT146-09 + RT146-10 + RT146-12 + RT146-13 + RT146-14 + RT146-15 + RT146-16: Cash-flow positive borrower, tightened yield band + negative rates, 0-drawn bogus IO FAIL, explicit sheet tranche priority, mixed basis warning, corporate bond INCOMPLETE & critical warrant dilution cap", async () => {
    // RT146-09: Cash-flow positive borrower (monthlyNetBurn = -1.5M) must NOT trigger distress runway FAIL!
    const cfPosWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Venture_Debt_Profitable",
          rows: [
            ["Profitable SaaS Venture Debt ($ in millions)"],
            ["Total Facility Commitment", 40],
            ["Drawn Principal", 20],
            ["Undrawn Availability", 20],
            ["Unrestricted Cash", 6],
            ["Monthly Net Burn", -1.5], // Cash-generating!
          ],
        },
      ]),
      "cf_pos.xlsx",
    );
    const cfRep = runVentureDebtAudit({ xlsxModel: cfPosWb });
    expect(cfRep.checks.some((c) => c.id === "VDEBT-RUNWAY-GATE")).toBe(false);
    expect(cfRep.warnings.some((w) => /cash-flow positive/i.test(w))).toBe(true);

    // RT146-10 + RT146-12 + RT146-13 + RT146-14 + RT146-16
    const edgeWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Overview", // Non-explicit sheet #1 with incidental tranche table (RT146-13!)
          rows: [
            ["Tranche", "Commitment", "Drawn", "Undrawn"],
            ["T1 Summary", 10, 5, 5],
          ],
        },
        {
          name: "Venture_Debt_Main",
          rows: [
            ["Venture Debt Edge Cases ($ in millions)"],
            ["Total Facility Commitment", 50],
            ["Drawn Principal", 0], // RT146-12: 0-drawn with non-zero IO payment MUST FAIL!
            ["Undrawn Availability", 50],
            ["Post-Money Enterprise Value", 250],
            ["Loan-to-Enterprise-Value (LTV %)", 20.0], // Commitment basis (50/250)
            ["Annual Recurring Revenue (ARR)", 40],
            ["Debt-to-ARR Multiple (x)", 0.0], // Drawn basis (0/40) -> RT146-14 mixed basis warning!
            ["Cash Coupon Rate (%)", 10.75],
            ["Origination Fee (%)", -5.0], // RT146-10 negative fee FAIL!
            ["End-of-Term (EOT) Fee (%)", 5.0],
            ["Total Facility Term (months)", 48],
            ["Interest-Only Period (months)", 18],
            ["Effective All-In Yield (%)", 11.4], // Omitted EOT fee -> MUST FAIL tightened band!
            ["Monthly IO Interest Payment", 5.0], // RT146-12 bogus payment on 0-drawn MUST FAIL!
            ["Warrant Dilution (%)", 6.0], // RT146-16 critical dilution FAIL -> score <= 55!
          ],
        },
        {
          name: "Venture_Debt_Tranches",
          rows: [
            ["Tranche Schedule ($ in millions)"],
            ["Tranche", "Commitment", "Drawn", "Undrawn"],
            ["Tranche A", 30, 0, 30],
            ["Tranche B", 20, 0, 20],
            ["Total", 50, 0, 50],
          ],
        },
      ]),
      "edge_vdebt.xlsx",
    );
    const edgeRep = runVentureDebtAudit({ xlsxModel: edgeWb });
    const fails = new Set(edgeRep.checks.filter((c) => c.status === "FAIL").map((c) => c.id));
    expect(fails.has("VDEBT-ORIG-FEE-NEG")).toBe(true);
    expect(fails.has("VDEBT-EFF-YIELD-PROOF")).toBe(true);
    expect(fails.has("VDEBT-MONTHLY-IO-PROOF")).toBe(true);
    expect(fails.has("VDEBT-WARRANT-DILUTION-GATE")).toBe(true);
    expect(edgeRep.metrics.vdebtScore).toBeLessThanOrEqual(55);
    // Explicit Venture_Debt_Tranches must beat non-explicit Overview for primary tranche totals!
    expect(edgeRep.metrics.trancheTotalCommitment).toBeCloseTo(50e6, 0);
    expect(edgeRep.warnings.some((w) => /Mixed debt sizing basis/i.test(w))).toBe(true);

    // RT146-15: Generic Corporate Bond Schedule must return INCOMPLETE (NOT Venture Debt PASS!)
    const corpBondWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "EUR_Corporate_Bonds",
          rows: [
            ["EUR Corporate Bond Schedule (€ in millions)"],
            ["Cash Coupon Rate (%)", 4.5],
            ["Effective Yield (%)", 4.75],
            ["Exit Fee (%)", 0.5],
            ["Facility Term (months)", 60],
          ],
        },
      ]),
      "corp_bond.xlsx",
    );
    expect(runVentureDebtAudit({ xlsxModel: corpBondWb }).overallStatus).toBe("INCOMPLETE");
  });

  test("RT146-11 + RT146-17: ARRAYFORMULA(ADD_ADD(SUM(3D))) & defined-name wrapping SUM(3D) return #VALUE! (not UNSUPPORTED), and ETS resolves OFFSET/INDIRECT uniformly", () => {
    const dataS = [1, 2, 3, 4];
    const dataT = [100, 120, 140, 160];
    const ctx: EvalContext = {
      currentSheet: "S1",
      getCellValue: (sh, col, row) => {
        if (sh === "Data" && col === 19 && row >= 1 && row <= 4) return { status: "OK", value: dataS[row - 1]! };
        if (sh === "Data" && col === 20 && row >= 1 && row <= 4) return { status: "OK", value: dataT[row - 1]! };
        if (col === 1 && row === 1) return { status: "OK", value: 23 };
        return { status: "OK", value: 1 };
      },
      resolveDefinedName: (name) => (name.toUpperCase() === "THREEDREF" ? "SUM(S1:S2!A1)" : undefined),
    };

    expect(evaluateFormula("=ARRAYFORMULA(ADD_ADD(SUM(S1:S2!A1),5))", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=ADD_ADD(THREEDREF,1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=FORECAST.ETS.PI.MULT_ADD(THREEDREF,Data!T1:T4,Data!S1:S4,0.85,0)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=FORECAST.ETS.PI.MULT_ADD(OFFSET(A1,0,0,1,1),Data!T1:T4,Data!S1:S4,0.85,0)", ctx)).toEqual({ status: "OK", value: 0 });
    expect(evaluateFormula("=FORECAST.ETS.PI.MULT_ADD(OFFSET(A1,0,0,1,2),Data!T1:T4,Data!S1:S4,0.85,0)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });
});
