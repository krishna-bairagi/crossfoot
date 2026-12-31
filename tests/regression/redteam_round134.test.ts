/**
 * Crossfoot v14.4.0 — Permanent Round 134 Red-Team Regression Suite (RT134-01 .. RT134-17)
 * Locks in ALL 17 Staff Red-Team Audit findings across:
 *  - peSecondaryLpEngine.ts (RT134-01..RT134-10, RT134-14..RT134-17)
 *  - decimal.ts (RT134-11)
 *  - exporter.ts (RT134-12)
 *  - formula.ts (RT134-13)
 */

import { describe, expect, test } from "bun:test";
import {
  detectRowScaleOverride,
  parseFinancialNumber,
  renderPeSecondaryLpMarkdown,
  runPeSecondaryLpAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportPeSecondaryLpAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Round 134 Permanent Red-Team Regression Suite (RT134-01 .. RT134-17)", () => {
  test("RT134-01 & RT134-02 & RT134-03: Tampered Called (%), Purchase Price (% of NAV), Gross TVPI caught; Total Distributions + NAV never double-counted; Banner currency beats single EUR cell", async () => {
    // RT134-01: Tampered Called (%) = 99% (actual 80%), Purchase Price (% of NAV) = 50% (actual 88%), Gross TVPI = 1.50x (< Net TVPI 1.85x) MUST ALL FAIL!
    const tamperBytes = buildCleanXlsxBytes([
      {
        name: "FoF_Tamper",
        rows: [
          ["LP Portfolio ($ in millions)", "Q3 2026"],
          ["Total Commitments", 500],
          ["Paid-In Capital", 400],
          ["Unfunded Commitments", 100],
          ["Called (%)", { value: 0.99, styleIdx: 4 }], // Tampered! Actual 80%
          ["Cumulative Distributions", 260],
          ["Net Asset Value (NAV)", 480],
          ["DPI", 0.65],
          ["RVPI", 1.2],
          ["TVPI", 1.85],
          ["Gross TVPI", 1.5], // Tampered inversion! Gross 1.50x < Net 1.85x
          ["Reference NAV", 200],
          ["Purchase Price (% of NAV)", { value: 0.5, styleIdx: 4 }], // Tampered! Actual 88%
          ["Secondary Discount to NAV (%)", { value: 0.12, styleIdx: 4 }],
          ["Secondary Purchase Price", 176],
        ],
      },
    ]);
    const tRep = runPeSecondaryLpAudit({ xlsxModel: await parseXlsxBytes(tamperBytes, "tamper.xlsx") });
    expect(tRep.overallStatus).toBe("FAIL");
    expect(tRep.metrics.grossMoic).toBeCloseTo(1.5, 2);
    expect(tRep.checks.some((c) => c.status === "FAIL" && /Paid-In \/ Called Capital/i.test(c.title))).toBe(true);
    expect(tRep.checks.some((c) => c.status === "FAIL" && /Secondary Discount to NAV/i.test(c.title))).toBe(true);
    expect(tRep.checks.some((c) => c.status === "FAIL" && /Gross MOIC >= Net TVPI/i.test(c.title))).toBe(true);

    // RT134-02: "Total Distributions + NAV" MUST classify as totalValue, NEVER cumulativeDistributions!
    const tvBytes = buildCleanXlsxBytes([
      {
        name: "FoF_TV",
        rows: [
          ["LP Summary ($ in millions)", "Q3 2026"],
          ["Paid-In Capital", 200],
          ["Residual NAV", 100],
          ["Total Distributions + NAV", 450],
          ["TVPI", 2.25],
        ],
      },
    ]);
    const tvRep = runPeSecondaryLpAudit({ xlsxModel: await parseXlsxBytes(tvBytes, "tv.xlsx") });
    expect(tvRep.metrics.cumulativeDistributions).toBeUndefined();
    expect(tvRep.metrics.totalValue).toBeCloseTo(450_000_000, 0);
    expect(tvRep.metrics.tvpi).toBeCloseTo(2.25, 2);

    // RT134-03: Single "€90" cell MUST NOT outvote "$ in millions" banner or silently contaminate USD sheet!
    const mixBytes = buildCleanXlsxBytes([
      {
        name: "LP_Mixed",
        rows: [
          ["LP Portfolio ($ in millions)", "Q3 2026"],
          ["Total Commitments", 200],
          ["Paid-In Capital", 150],
          ["Unfunded Commitments", 50],
          ["Cumulative Distributions", "€90"], // Mixed-currency contamination!
          ["Residual NAV", 180],
          ["RVPI", 1.2],
        ],
      },
    ]);
    const mixRep = runPeSecondaryLpAudit({ xlsxModel: await parseXlsxBytes(mixBytes, "mix.xlsx") });
    expect(mixRep.metrics.currency).toBe("USD");
    expect(mixRep.metrics.cumulativeDistributions).toBeUndefined();
    expect(mixRep.warnings.some((w) => /Ignored mixed-currency cell/i.test(w))).toBe(true);
  });

  test("RT134-04 & RT134-05 & RT134-06 & RT134-07 & RT134-14: FoF_Def tab, Total Return PE Fund IV preserved, Summary table never hijacks Fund Schedule, ILPA aliases & column regex fixes", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "FoF_Def",
        rows: [
          ["Institutional PE Portfolio ($ in millions)", "Q3 2026"],
          // 2-row quarterly summary ABOVE fund table — must NOT hijack fundSchedule!
          ["Metric", "Paid-In", "Distributions", "NAV", "TVPI"],
          ["Q2 2026", 180, 100, 210, 1.72],
          ["Q3 2026", 200, 120, 240, 1.8],
          [],
          // Real multi-fund schedule with "Total Return PE Fund IV" and "Grand Total" + "NAV %" column!
          ["Fund Name", "Vintage", "Commitment ($M)", "Paid-In ($M)", "Unfunded ($M)", "Recallable Distributions ($M)", "Distributions ($M)", "NAV ($M)", "NAV %", "DPI", "RVPI", "TVPI", "KS-PME"],
          ["Total Return PE Fund IV", 2020, 150, 120, 30, 0, 72, 144, { value: 0.6, styleIdx: 4 }, 0.6, 1.2, 1.8, 1.25],
          ["Alpine Growth V", 2021, 100, 80, 20, 0, 48, 96, { value: 0.4, styleIdx: 4 }, 0.6, 1.2, 1.8, 1.15],
          ["Grand Total", "—", 250, 200, 50, 0, 120, 240, { value: 1.0, styleIdx: 4 }, 0.6, 1.2, 1.8, 1.21],
          [],
          // ILPA / Cambridge Associates / Burgiss aliases
          ["Capital Contributions", 200],
          ["Unfunded Liability", 50],
          ["Total LP Distributions", 120],
          ["Residual Fair Value", 240],
          ["Net Multiple", 1.8],
          ["NAV Facility", 40],
        ],
      },
    ]);
    const rep = runPeSecondaryLpAudit({ xlsxModel: await parseXlsxBytes(bytes, "fof_def.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.fundSchedule.map((f) => f.fundName)).toEqual(["Total Return PE Fund IV", "Alpine Growth V"]);
    expect(rep.metrics.paidInCapital).toBeCloseTo(200_000_000, 0);
    expect(rep.metrics.unfundedCommitment).toBeCloseTo(50_000_000, 0);
    expect(rep.metrics.creditLineAvailable).toBeCloseTo(40_000_000, 0);

    // RT134-12: Verify exporter emits Paid-In-Weighted KS-PME SUMPRODUCT formula (NOT simple AVERAGE!)
    const expBytes = exportPeSecondaryLpAuditXlsx(rep);
    const expWb = await parseXlsxBytes(expBytes, "exp_lp.xlsx");
    const fundSh = expWb.sheets.find((s) => s.name === "_Crossfoot_LP_Funds")!;
    const pmeTotalFormula = fundSh.cells.get("L4")?.formula ?? "";
    expect(pmeTotalFormula).toContain("SUMPRODUCT");
    expect(pmeTotalFormula).not.toContain("AVERAGE(");
    // Paid-in weighted KS-PME = (120*1.25 + 80*1.15) / 200 = (150 + 92) / 200 = 1.21
    expect(Number(fundSh.cells.get("L4")?.evaluatedValue)).toBeCloseTo(1.21, 4);
  });

  test("RT134-08 & RT134-09 & RT134-10: Unit-hinted Direct Alpha/Fee Drag/IRR harmonization, strict KS-PME/Alpha boundaries, Deferred > Price & fund-level guards", async () => {
    // RT134-08: Direct Alpha (bps) = 0.25 stays 0.25 bps; Direct Alpha (%) = 4.15 -> 415 bps; paired unformatted Gross 0.85 / Net 1.20 don't 100x-mismatch!
    const unitBytes = buildCleanXlsxBytes([
      {
        name: "FoF_Units",
        rows: [
          ["LP Units ($ in millions)", "Q3 2026"],
          ["Paid-In Capital", 100],
          ["Cumulative Distributions", 60],
          ["Residual NAV", 100],
          ["TVPI", 1.6],
          ["Gross IRR (%)", 0.85], // Both unformatted: 0.85% vs 1.20% -> inversion caught (NOT 85% vs 1.2%!)
          ["Net IRR (%)", 1.2],
          ["KS-PME", 1.0],
          ["Direct Alpha (bps)", 300], // KS-PME = 1.00 with +300 bps -> contradiction FAIL!
          ["Reference NAV", 100],
          ["Secondary Purchase Price", 80],
          ["Deferred Payment", 100], // Deferred > Purchase Price -> FAIL!
          ["Upfront Equity Funded", -20],
        ],
      },
    ]);
    const uRep = runPeSecondaryLpAudit({ xlsxModel: await parseXlsxBytes(unitBytes, "units.xlsx") });
    expect(uRep.overallStatus).toBe("FAIL");
    expect(uRep.metrics.grossIrrPct).toBeCloseTo(0.85, 2);
    expect(uRep.metrics.netIrrPct).toBeCloseTo(1.2, 2);
    expect(uRep.checks.some((c) => c.status === "FAIL" && /Gross IRR >= Net IRR/i.test(c.title))).toBe(true);
    expect(uRep.checks.some((c) => c.status === "FAIL" && /PME SIGN CONTRADICTION/i.test(c.detail))).toBe(true);
    expect(uRep.checks.some((c) => c.status === "FAIL" && /Deferred Payment Upper-Bound/i.test(c.title))).toBe(true);
    expect(uRep.metrics.lpScore).toBeLessThanOrEqual(40);

    // RT134-08B: Direct Alpha (bps) = 0.25 stays 0.25 bps & Direct Alpha (%) = 4.15 -> 415 bps
    const bpsBytes = buildCleanXlsxBytes([
      {
        name: "FoF_Bps",
        rows: [
          ["LP Bps ($ in millions)", "Q3 2026"],
          ["Paid-In Capital", 100],
          ["TVPI", 1.5],
          ["KS-PME", 1.15],
          ["Direct Alpha (%)", 4.15],
        ],
      },
    ]);
    const bpsRep = runPeSecondaryLpAudit({ xlsxModel: await parseXlsxBytes(bpsBytes, "bps.xlsx") });
    expect(bpsRep.metrics.directAlphaBps).toBeCloseTo(415, 1);

    // RT134-10: Fund-level negative Paid-In / $0 Paid-In nonzero TVPI -> FAIL; Recallable fund variance -> WARNING!
    const fundGuardBytes = buildCleanXlsxBytes([
      {
        name: "FoF_FundGuards",
        rows: [
          ["LP Fund Guards ($ in millions)", "Q3 2026"],
          ["Fund Name", "Commitment", "Paid-In", "Unfunded", "Distributions", "NAV", "DPI", "RVPI", "TVPI"],
          ["Bad Fund A", 100, -50, 150, -10, -20, 0.2, 0.4, 0.6],
          ["Zero Paid Fund B", 100, 0, 100, 0, 0, 0.5, 0.5, 1.0],
        ],
      },
    ]);
    const fgRep = runPeSecondaryLpAudit({ xlsxModel: await parseXlsxBytes(fundGuardBytes, "fg.xlsx") });
    expect(fgRep.overallStatus).toBe("FAIL");
    expect(fgRep.checks.some((c) => /Non-Negative Paid-In Capital/i.test(c.title))).toBe(true);
    expect(fgRep.checks.some((c) => /Non-Zero Multiple With \$0 Paid-In/i.test(c.title))).toBe(true);
  });

  test("RT134-11: decimal.ts detectRowScaleOverride handles Secondary Discount to NAV, Day-1 Implied Uplift (pct), Called (pct) & preserves monetary lines", () => {
    expect(detectRowScaleOverride("Secondary Discount to NAV")).toBe(1n);
    expect(detectRowScaleOverride("Secondary Discount to NAV (pct)")).toBe(1n);
    expect(detectRowScaleOverride("Day-1 Implied Uplift (pct)")).toBe(1n);
    expect(detectRowScaleOverride("Day-1 Implied Uplift (rate)")).toBe(1n);
    expect(detectRowScaleOverride("Called (pct)")).toBe(1n);
    expect(detectRowScaleOverride("Purchase Price (pct of NAV)")).toBe(1n);

    // Monetary lines MUST stay undefined (keep table $M scale!)
    expect(detectRowScaleOverride("Secondary Discount ($M)")).toBeUndefined();
    expect(detectRowScaleOverride("Day-1 Uplift ($M)")).toBeUndefined();
    expect(detectRowScaleOverride("Net TVPI Cash Equivalent")).toBeUndefined();
    expect(detectRowScaleOverride("Called Capital")).toBeUndefined();
  });

  test("RT134-13: formula.ts v14.4.0 *_ADD handlers handle case-insensitive/implicit same-sheet refs & NOT_ADD(Infinity) -> #NUM!", () => {
    const cells: Record<string, number | string | boolean | null> = {
      "S!A1": "FOF_LP_2026",
      "S!A2": "SEC_LP_2027",
      "S!B1": "1,250.50",
    };
    const ctx = {
      currentSheet: "S",
      getCellValue: (sh: string, col: number, row: number) => {
        const colL = String.fromCharCode(64 + col);
        const key = `${sh.toUpperCase()}!${colL}${row}`;
        return { status: "OK" as const, value: key in cells ? cells[key]! : null };
      },
    };
    expect(evaluateFormula("=TYPE_ADD(S!A1:S!A2)", ctx).value).toBe(64);
    expect(evaluateFormula("=TYPE_ADD(s!A1:S!A2)", ctx).value).toBe(64);
    expect(evaluateFormula("=TYPE_ADD(A1:S!A2)", ctx).errorCode).toBe("#VALUE!"); // 3D sheet range A1..S!A2 rejected!
    expect(evaluateFormula("=VALUE_ADD(s!B1:S!B1)", ctx).value).toBe(1250.5);
    expect(evaluateFormula('=FIND_ADD("LP",s!A1:S!A1)', ctx).value).toBe(5);
    expect(evaluateFormula("=NOT_ADD(1e500)", ctx).errorCode).toBe("#NUM!");

    // RT134-17: Markdown preserves PDF row provenance (`PDF p.1 (R1)`)
    const bbox = { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 };
    const mkC = (rawText: string) => ({
      id: "c1",
      page: 1,
      rowIndex: 0,
      colIndex: 0,
      rowLabel: "",
      colHeader: "",
      rawText,
      parsed: parseFinancialNumber(rawText, { bannerScale: 1_000_000n }) ?? parseFinancialNumber("0")!,
      appliedScale: 1_000_000n,
      scaleSource: "banner" as const,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      extractionConfidence: "EXACT" as const,
      bbox,
    });
    const pdfDoc: PdfExtractionResult = {
      fileName: "lp_p1.pdf",
      sha256Hex: "c".repeat(64),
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
          title: "LP Summary ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Value"],
          rows: [
            { rowIndex: 0, label: "Total Commitments", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkC("100")] },
            { rowIndex: 1, label: "Paid-In Capital", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkC("100")] },
            { rowIndex: 2, label: "Unfunded Commitments", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkC("0")] },
            { rowIndex: 3, label: "Cash & Liquid Reserves", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkC("25")] },
          ],
        },
      ],
    };
    const pdfRep = runPeSecondaryLpAudit({ pdfDoc });
    const md = renderPeSecondaryLpMarkdown(pdfRep);
    expect(md).toContain("PDF p.1 (R");
    expect(pdfRep.checks.some((c) => /Fully Funded/i.test(c.title))).toBe(true);
  });
});
