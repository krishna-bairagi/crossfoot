import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  detectRowScaleOverride,
  detectScaleBanner,
  runFranchiseWbsAudit,
  runFranchiseWbsAuditFromPdf,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Red-Team Round 162 Regressions (Crossfoot HISTORIC v17.2.0 — 50th Super-Engine Franchise WBS & 1,850 Canonical Functions)", () => {
  test("RT162-01 & RT162-02: PDF $M banner exempts unit counts/AUV/leverage/ARD years; detectSheetScale handles >96-char sheets & CHF M", async () => {
    expect(detectRowScaleOverride("Total System Units")).toBe(1n);
    expect(detectRowScaleOverride("Franchised Units")).toBe(1n);
    expect(detectRowScaleOverride("Senior WBS Leverage (Debt/SNCF) (x)")).toBe(1n);
    expect(detectRowScaleOverride("Remaining Years to ARD")).toBe(1n);
    expect(detectRowScaleOverride("Average Unit Volume ($)")).toBe(1n);
    expect(detectRowScaleOverride("Average Unit Volume ($K)")).toBe(1_000n);
    expect(detectScaleBanner("Swiss QSR WBS (CHF M)")).toBe(1_000_000n);

    // PDF with ($ in millions) banner where extractor banner-scaled units/leverage/ARD/AUV($K) -> must un-scale cleanly!
    const pdf: PdfExtractionResult = {
      fileName: "qsr_wbs.pdf",
      sha256Hex: "abc",
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      allNumericCells: [],
      tables: [
        {
          page: 1,
          title: "Global QSR Whole-Business Securitization (WBS)",
          bannerText: "($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Metric", "Q1 2026"],
          rows: [
            { label: "Total System Units", cells: [{ colIndex: 0, rawText: "5,000", scaleSource: "banner", parsed: { valueMicro: 5_000_000_000_000_000n, scaleMultiplier: 1_000_000n, isPercent: false, isBps: false } as never } as never] } as never,
            { label: "Average Unit Volume ($K)", cells: [{ colIndex: 0, rawText: "1,400", scaleSource: "banner", parsed: { valueMicro: 1_400_000_000_000_000n, scaleMultiplier: 1_000_000n, isPercent: false, isBps: false } as never } as never] } as never,
            { label: "Systemwide Sales", cells: [{ colIndex: 0, rawText: "7,000", scaleSource: "banner", parsed: { valueMicro: 7_000_000_000_000_000n, scaleMultiplier: 1_000_000n, isPercent: false, isBps: false } as never } as never] } as never,
            { label: "Securitized Net Cash Flow (SNCF)", cells: [{ colIndex: 0, rawText: "450", scaleSource: "banner", parsed: { valueMicro: 450_000_000_000_000n, scaleMultiplier: 1_000_000n, isPercent: false, isBps: false } as never } as never] } as never,
            { label: "Total WBS Notes Par Outstanding", cells: [{ colIndex: 0, rawText: "2,400", scaleSource: "banner", parsed: { valueMicro: 2_400_000_000_000_000n, scaleMultiplier: 1_000_000n, isPercent: false, isBps: false } as never } as never] } as never,
            { label: "Senior WBS Leverage (Debt/SNCF) (x)", cells: [{ colIndex: 0, rawText: "5.33", scaleSource: "banner", parsed: { valueMicro: 5_330_000_000_000n, scaleMultiplier: 1_000_000n, isPercent: false, isBps: false } as never } as never] } as never,
            { label: "Remaining Years to ARD", cells: [{ colIndex: 0, rawText: "4.5", scaleSource: "banner", parsed: { valueMicro: 4_500_000_000_000n, scaleMultiplier: 1_000_000n, isPercent: false, isBps: false } as never } as never] } as never,
          ],
        } as never,
      ],
      narrativeClaims: [],
      warnings: [],
    };
    const pdfRep = runFranchiseWbsAuditFromPdf(pdf);
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.metrics.totalUnits).toBe(5000);
    expect(pdfRep.metrics.avgUnitVolume).toBe(1_400_000);
    expect(pdfRep.metrics.seniorWbsLeverage).toBeCloseTo(5.3333, 2);
    expect(pdfRep.metrics.yearsToArd).toBeCloseTo(4.5, 4);

    // RT162-02 & RT162-09: Long sheet header (>96 chars across rows 1..5) with NO row-level ($M) + Total Units (000s) + CHF M!
    const sheetBannerBytes = buildCleanXlsxBytes([
      {
        name: "Swiss_WBS",
        rows: [
          ["Alpine QSR Master Issuer Whole-Business Securitization (CHF M)", "FY2026 Quarterly Servicer Report"],
          ["Total System Units (000s)", 1.0],
          ["Average Unit Volume (AUV)", 1.0],
          ["Systemwide Sales", 1000],
          ["Securitized Net Cash Flow (SNCF)", 120],
          ["Total WBS Notes Par Outstanding", 600],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(sheetBannerBytes, "swiss_wbs.xlsx");
    const rep = runFranchiseWbsAudit(wb);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.currency).toBe("CHF");
    expect(rep.metrics.totalUnits).toBe(1000);
    expect(rep.metrics.avgUnitVolume).toBe(1_000_000);
    expect(rep.metrics.systemwideSales).toBe(1_000_000_000);
  });

  test("RT162-03, RT162-04, RT162-05 & RT162-06: Monotonic trigger validation, per-check tolerance ($17M IRA/amort fraud fails), Par×Coupon interest check & omitted-line bypasses", async () => {
    const cleanWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "WBS",
          rows: [
            ["Global QSR Whole-Business Securitization (WBS) ($M)", "Q1 2026"],
            ["Systemwide Sales ($M)", 7000],
            ["Effective Franchise Royalty Rate (%)", 5.5],
            ["Franchise Royalty Revenue ($M)", 402], // +$17M fraud (vs $385M) must FAIL even on $7B sales!
            ["Securitized Net Cash Flow (SNCF) ($M)", 450],
            ["Annual Senior WBS Interest Expense ($M)", 120],
            ["Scheduled Principal Amortization ($M)", 24],
            ["Total Annual P&I Debt Service ($M)", 127], // -$17M fraud (vs $144M) must FAIL!
            ["Interest Reserve Account Required ($M)", 30],
            ["Interest Reserve Account Funded ($M)", 13], // -$17M IRA shortfall (57%!) must FAIL!
            ["Total WBS Notes Par Outstanding ($M)", 2400],
          ],
        },
        {
          name: "Tranches",
          rows: [
            ["Note Series", "Class", "Par Outstanding ($M)", "Coupon (%)", "Annual Interest ($M)", "Scheduled Amortization ($M)", "ARD Year"],
            ["Series 2024-1 A-2", "Class A-2 Senior", 2400, 10.0, 24, 7, 2031], // 2400 * 10% = $240M vs $24M (10x understated!) & amort 7 != 24!
          ],
        },
      ]),
      "rt162_fraud.xlsx",
    );
    const rep = runFranchiseWbsAudit(cleanWb);
    expect(rep.overallStatus).toBe("FAIL");
    const failed = new Set(rep.checks.filter((c) => c.status === "FAIL").map((c) => c.id));
    expect(failed.has("WBS-ROYALTY-REVENUE-PROOF")).toBe(true);
    expect(failed.has("WBS-TOTAL-PI-PROOF")).toBe(true);
    expect(failed.has("WBS-IRA-FUNDING-PROOF")).toBe(true);
    expect(failed.has("WBS-TRANCHE-COUPON-PROOF")).toBe(true);
    expect(failed.has("WBS-SCHEDULE-AMORT-PROOF")).toBe(true);

    // RT162-03: Inverted triggers in SDK must FAIL (never PASS + 35/100 F!), and CLI must reject with exit code 1!
    const invRep = runFranchiseWbsAudit(cleanWb, { cashTrapDscr: 1.0, rapidAmortDscr: 1.2, managerTermDscr: 2.5 });
    expect(invRep.overallStatus).toBe("FAIL");
    expect(invRep.checks.find((c) => c.id === "WBS-INDENTURE-TRIGGERS")?.status).toBe("FAIL");
    const dir = mkdtempSync(join(tmpdir(), "cf-rt162-"));
    try {
      const p = join(dir, "w.xlsx");
      writeFileSync(p, buildCleanXlsxBytes([]));
      expect(await runCli(["wbs", p, "--cash-trap-dscr", "1.0", "--rapid-amort-dscr", "1.2", "--manager-term-dscr", "2.5"])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }

    // RT162-06: Pure-royalty inflated SNCF + Total P&I < Interest + P&I DSCR > IO DSCR all FAIL even when optional lines omitted!
    const bypassWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "WBS_Bypass",
          rows: [
            ["Brand Whole-Business Securitization ($M)", "Q1 2026"],
            ["Franchise Royalty Revenue ($M)", 100],
            ["Securitized Net Cash Flow (SNCF) ($M)", 500], // 5x inflated vs royalties!
            ["Annual Senior WBS Interest Expense ($M)", 120],
            ["Total Annual P&I Debt Service ($M)", 50], // < Annual Interest!
            ["P&I DSCR (x)", 10.0],
            ["IO DSCR (x)", 4.17],
          ],
        },
      ]),
      "bypass.xlsx",
    );
    const bypassRep = runFranchiseWbsAudit(bypassWb);
    const bFail = new Set(bypassRep.checks.filter((c) => c.status === "FAIL").map((c) => c.id));
    expect(bFail.has("WBS-SNCF-WATERFALL-PROOF")).toBe(true);
    expect(bFail.has("WBS-TOTAL-PI-PROOF")).toBe(true);
    expect(bFail.has("WBS-DSCR-ORDERING-PROOF")).toBe(true);
  });

  test("RT162-08, RT162-10, RT162-11, RT162-12 & RT162-14: Non-WBS QSR/SNCF/ARD rejection, Mix>100% & neg SNCF FAIL, contractual franchised royalty base, SSS -0.5% & shared tranche header", async () => {
    // RT162-08: Reject plain McDonald's 10-K, SNCF French Rail & ARD Logistics as INCOMPLETE!
    const nonWbs: Array<[string, Parameters<typeof buildCleanXlsxBytes>[0]]> = [
      [
        "mcd_10k.xlsx",
        [{ name: "MCD_10K", rows: [["McDonald's Corp 10-K Operating Model ($M)", "FY2026"], ["Total System Units", 41000], ["Average Unit Volume ($M)", 3.2], ["Systemwide Sales ($M)", 131200], ["Franchise Royalty Revenue ($M)", 5900], ["Interest Expense ($M)", 1400]] }],
      ],
      [
        "sncf_rail.xlsx",
        [{ name: "SNCF_Green_Bond", rows: [["SNCF Réseau Green Bond Financing (€M)", "FY2026"], ["Interest Expense (€M)", 420], ["Total Debt Par (€M)", 12000]] }],
      ],
      [
        "ard_logistics.xlsx",
        [{ name: "ARD_Corp", rows: [["ARD Logistics Corporate Model ($M)", "FY2026"], ["Interest Expense ($M)", 85], ["Total Debt ($M)", 1500]] }],
      ],
    ];
    for (const [name, sheets] of nonWbs) {
      const wb = await parseXlsxBytes(buildCleanXlsxBytes(sheets), name);
      const rep = runFranchiseWbsAudit(wb);
      expect(rep.overallStatus).toBe("INCOMPLETE");
      expect(rep.checks.length).toBe(0);
    }

    // RT162-10: Franchised Mix = 150% and standalone negative SNCF = -50 must FAIL!
    const badMixWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Bad_Mix",
          rows: [
            ["Brand Whole-Business Securitization ($M)", "Q1 2026"],
            ["Franchised Mix (%)", 150.0],
            ["Securitized Net Cash Flow (SNCF) ($M)", -50],
            ["Systemwide Sales ($M)", 1000],
          ],
        },
      ]),
      "bad_mix.xlsx",
    );
    const badMixRep = runFranchiseWbsAudit(badMixWb);
    expect(badMixRep.overallStatus).toBe("FAIL");
    expect(badMixRep.checks.some((c) => c.id === "WBS-FRANCHISED-MIX-FLOOR" && c.status === "FAIL")).toBe(true);
    expect(badMixRep.checks.some((c) => c.id === "WBS-NONNEGATIVE-BALANCE-PROOF" && c.status === "FAIL")).toBe(true);

    // RT162-11, RT162-12 & RT162-14: Contractual Franchise Royalty Rate on 80%-franchised sales + SSS -0.5% (NOT -50%!) + standalone "Series" tranche table above summary!
    const singleWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "QSR_WBS_Single",
          rows: [
            ["Brand Whole-Business Securitization ($M)", "Q1 2026"],
            ["Series", "Class", "Par Outstanding ($M)", "Coupon (%)", "Annual Interest ($M)", "Scheduled Amortization ($M)", "ARD Year"],
            ["2021-1 Manager G&A Expenses", "Class A-2 Senior", 1000, 5.0, 50, 10, 2030],
            ["Total System Units", 5000],
            ["Franchised Units", 4000],
            ["Franchised Mix (%)", 80.0],
            ["Average Unit Volume (AUV) ($M)", 1.0],
            ["Systemwide Sales ($M)", 5000],
            ["Same-Store Sales Growth (%)", -0.5],
            ["Franchise Royalty Rate (%)", 5.5],
            ["Franchise Royalty Revenue ($M)", 220], // 4000 * $1M * 5.5% = $220M!
            ["Securitized Net Cash Flow (SNCF) ($M)", 220],
            ["Annual Senior WBS Interest Expense ($M)", 50],
            ["Scheduled Principal Amortization ($M)", 10],
            ["Total Annual P&I Debt Service ($M)", 60],
            ["Total WBS Notes Par Outstanding ($M)", 1000],
          ],
        },
      ]),
      "single_wbs.xlsx",
    );
    const singleRep = runFranchiseWbsAudit(singleWb);
    expect(singleRep.overallStatus).toBe("PASS");
    expect(singleRep.metrics.sameStoreSalesPct).toBeCloseTo(-0.5, 4);
    expect(singleRep.metrics.managerGnaExpenses).toBeUndefined();
    expect(singleRep.metrics.annualInterestExpense).toBe(50_000_000);
    expect(singleRep.metrics.scheduledAmortization).toBe(10_000_000);
  });

  test("RT162-07 & RT162-13: COM.MICROSOFT.T.TEST single-eval on volatile IF(..., VSTACK) + case-insensitive & implicit-sheet 1x1/3D range handling", () => {
    const grid: Record<string, number> = {
      "Sheet1!A1": 0.915,
      "Sheet1!B1": 10, "Sheet1!B2": 20, "Sheet1!B3": 30,
      "Sheet1!C1": 12, "Sheet1!C2": 19, "Sheet1!C3": 31,
      "Sheet1!D1": 2,
    };
    const ctx: EvalContext = {
      currentSheet: "Sheet1",
      getCellValue: (sheet, col, row) => {
        const key = `${sheet.toLowerCase() === "sheet1" ? "Sheet1" : sheet}!${String.fromCharCode(64 + col)}${row}`;
        return { status: "OK", value: grid[key] ?? null };
      },
      resolveDefinedName: (name) => (name === "MixedCaseSingle" ? "sheet1!A1:Sheet1!A1" : name === "MixedCaseTwo" ? "sheet1!D1:Sheet1!D1" : undefined),
      getSheetIndex: (n) => (n.toLowerCase() === "sheet1" ? 1 : n.toLowerCase() === "sheet2" ? 2 : undefined),
      getSheetCount: () => 2,
    };

    // RT162-13: Mixed-case & implicit-end-sheet 1x1 same-sheet ranges MUST succeed; cross-sheet 3D MUST fail!
    expect(evaluateFormula("=COM.MICROSOFT.NORM.S.DIST(MixedCaseSingle,TRUE)", ctx).status).toBe("OK");
    expect(evaluateFormula("=COM.MICROSOFT.NORM.S.DIST(Sheet1!A1:A1,TRUE)", ctx).status).toBe("OK");
    expect(evaluateFormula("=COM.MICROSOFT.NORM.S.INV(MixedCaseSingle)", ctx).status).toBe("OK");
    expect(evaluateFormula("=COM.MICROSOFT.T.DIST(MixedCaseSingle,13,TRUE)", ctx).status).toBe("OK");
    expect(evaluateFormula("=COM.MICROSOFT.T.TEST(B1:B3,C1:C3,MixedCaseTwo,3)", ctx).status).toBe("OK");
    expect(evaluateFormula("=COM.MICROSOFT.NORM.S.DIST(Sheet1!A1:Sheet2!A1,TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=COM.MICROSOFT.T.TEST(sheet1!B1:Sheet1!B3,C1:C3,2,3)", ctx).status).toBe("OK");

    // RT162-07: Volatile IF(RAND()>0.5, B1:B3, VSTACK(10,20,30)) evaluates RAND() ONCE!
    const origRand = Math.random;
    let randCalls = 0;
    const seq = [0.1, 0.9];
    Math.random = () => seq[randCalls++] ?? 0.9;
    try {
      const r1 = evaluateFormula("=COM.MICROSOFT.T.TEST(IF(RAND()>0.5,B1:B3,VSTACK(10,20,30)),C1:C3,2,3)", ctx);
      expect(r1.status).toBe("OK");
      expect(randCalls).toBe(1);
    } finally {
      Math.random = origRand;
    }
  });
});
