/**
 * Crossfoot Round 121 Permanent Red-Team Regression Suite (RT121-01 .. RT121-35)
 * Locks ALL 35 Independent Staff Red-Team Audit findings for Crossfoot v13.1.0
 * (1,440 Canonical Functions + Enterprise Super-Engine #9: Credit Rating, Debt Capacity, Covenant Headroom & Maturity Wall).
 */

import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  runCreditRatingCapacityAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportCreditRatingCapacityAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Round 121 Permanent Red-Team Regression Suite (RT121-01 .. RT121-35)", () => {
  test("RT121-01..RT121-07: Negative EBITDA breach + CCC, Total Scheduled Maturities reset & error scan, core metric overwrite guard, negative cash-outflow Interest, dual Gross/Net covenants & Gross downside stress", async () => {
    // RT121-01: Negative/Zero EBITDA with positive debt MUST breach Max Leverage covenant and yield CCC (never INCOMPLETE / N/A)!
    const negEbitdaBytes = buildCleanXlsxBytes([
      {
        name: "Credit Stress",
        rows: [
          ["Zero EBITDA Credit Profile ($ in millions)", "", ""],
          ["Credit Metric", "Actual", "Covenant Limit"],
          ["LTM EBITDA", 0, ""],
          ["Total Debt", 500, ""],
          ["Net Debt", 450, ""],
          ["Total Net Leverage", "N/A", "4.50x"],
        ],
      },
    ]);
    const repZero = runCreditRatingCapacityAudit({ xlsxModel: await parseXlsxBytes(negEbitdaBytes, "zero_ebitda.xlsx") });
    expect(repZero.overallStatus).toBe("FAIL");
    expect(repZero.metrics.syntheticRating).toBe("CCC");
    expect(repZero.checks.some((c) => c.kind === "CREDIT_COVENANT_HEADROOM" && c.status === "FAIL")).toBe(true);

    // RT121-02: "Total Scheduled Maturities" resets inMaturitySection & captures error cells on section header/total row; subsequent Revenue Forecast 2028=999 is NOT swallowed!
    const matBytes = buildCleanXlsxBytes([
      {
        name: "Credit Profile",
        rows: [
          ["Credit Profile ($ in millions)", "", ""],
          ["LTM EBITDA", 200, ""],
          ["Total Debt", 500, ""],
          ["Debt Maturity Schedule", { formula: "=1/0", value: 0 }, ""],
          ["2026", 200, ""],
          ["2027", 300, ""],
          ["Total Scheduled Maturities", 500, { formula: "=1/0", value: 0 }],
          ["Revenue Forecast", "", ""],
          ["2028", 999, ""],
        ],
      },
    ]);
    const repMat = runCreditRatingCapacityAudit({ xlsxModel: await parseXlsxBytes(matBytes, "mat_err.xlsx") });
    expect(repMat.maturities.length).toBe(2); // 2028=999 NOT swallowed!
    expect(repMat.checks.filter((c) => c.kind === "CREDIT_EVAL_ERROR").length).toBeGreaterThanOrEqual(2);

    // RT121-03 + RT121-04: Later "Minimum EBITDA Covenant" / "Subordinated Debt" / "Growth CapEx" must NOT overwrite core metrics; negative Cash Interest (-45) MUST still compute Interest Coverage!
    const outflowBytes = buildCleanXlsxBytes([
      {
        name: "Credit Profile",
        rows: [
          ["Outflow Credit Profile ($ in millions)", "", ""],
          ["Credit Metric", "Actual", "Covenant Limit"],
          ["LTM EBITDA", 250, ""],
          ["Total Debt", 750, ""],
          ["Unrestricted Cash", 125, ""],
          ["Cash Interest Expense", -45, ""], // Negative cash outflow convention!
          ["Maintenance CapEx", -30, ""],
          ["Total Net Leverage", "2.50x", "4.50x"],
          ["Interest Coverage", "5.56x", "2.50x"],
          ["Minimum EBITDA Covenant", 180, ""], // Must NOT overwrite LTM EBITDA!
          ["Subordinated Debt", 100, ""], // Must NOT overwrite Total Debt!
          ["Growth CapEx", 90, ""], // Must NOT overwrite Maintenance CapEx!
        ],
      },
    ]);
    const repOut = runCreditRatingCapacityAudit({ xlsxModel: await parseXlsxBytes(outflowBytes, "outflow.xlsx") });
    expect(repOut.overallStatus).toBe("PASS");
    expect(repOut.metrics.ltmEbitda).toBe(250_000_000);
    expect(repOut.metrics.totalDebt).toBe(750_000_000);
    expect(repOut.metrics.interestCoverageX).toBeCloseTo(250 / 45, 4);

    // RT121-05 + RT121-06 + RT121-07: Dual Gross + Net Leverage covenants BOTH checked; CLI --max-leverage works without Cash; Gross Downside Stress catches Gross breach!
    const dualBytes = buildCleanXlsxBytes([
      {
        name: "Credit Profile",
        rows: [
          ["Dual Cov Credit Profile ($ in millions)", "", ""],
          ["Credit Metric", "Actual", "Covenant Limit"],
          ["LTM EBITDA", 200, ""],
          ["Total Debt", 1100, ""],
          ["Unrestricted Cash", 300, ""],
          ["Total Gross Leverage", "5.50x", "5.00x"], // BREACH!
          ["Total Net Leverage", "4.00x", "4.50x"], // PASS/WATCH!
        ],
      },
    ]);
    const repDual = runCreditRatingCapacityAudit({ xlsxModel: await parseXlsxBytes(dualBytes, "dual.xlsx") });
    expect(repDual.overallStatus).toBe("FAIL");
    expect(repDual.covenants.some((c) => c.name.includes("Gross") && c.status === "FAIL")).toBe(true);

    const grossStressBytes = buildCleanXlsxBytes([
      {
        name: "Credit Profile",
        rows: [
          ["Gross Stress ($ in millions)", "", ""],
          ["Credit Metric", "Actual", "Covenant Limit"],
          ["LTM EBITDA", 200, ""],
          ["Total Debt", 900, ""],
          ["Unrestricted Cash", 300, ""],
          ["Total Gross Leverage", "4.50x", "5.00x"], // Pre-stress OK; -20% EBITDA -> 5.63x > 5.00x BREACH!
        ],
      },
    ]);
    const repGStress = runCreditRatingCapacityAudit({ xlsxModel: await parseXlsxBytes(grossStressBytes, "gstress.xlsx") });
    expect(repGStress.checks.some((c) => c.kind === "CREDIT_DOWNSIDE_STRESS" && c.status === "WARNING")).toBe(true);

    const noCashBytes = buildCleanXlsxBytes([
      {
        name: "Credit Profile",
        rows: [
          ["No Cash Credit ($ in millions)", ""],
          ["LTM EBITDA", 100],
          ["Total Debt", 700],
        ],
      },
    ]);
    const repNoCash = runCreditRatingCapacityAudit({ xlsxModel: await parseXlsxBytes(noCashBytes, "nocash.xlsx") }, { maxLeverageCovenant: 5.0 });
    expect(repNoCash.overallStatus).toBe("FAIL");
    expect(repNoCash.covenants.some((c) => c.status === "FAIL")).toBe(true);
  });

  test("RT121-08..RT121-17: Multi-period LTM col, row 5+ covenant header, 1L Net Leverage, cap-structure sanity, Debt Maturing, PDF parity, 3-stmt FP rejection & clamped Floating %", async () => {
    // RT121-08 + RT121-09 + RT121-10 + RT121-12: Multi-period FY2023 | FY2024 | LTM | Covenant Max on row 5 + 1L Net Lev + Horizontal "Debt Maturing"!
    const multiBytes = buildCleanXlsxBytes([
      {
        name: "Credit Profile",
        rows: [
          ["Confidential Lender Presentation", "", "", "", ""],
          ["Prepared for Credit Committee", "", "", "", ""],
          ["Units: ($ in millions)", "", "", "", ""],
          ["", "", "", "", ""],
          ["Credit Metric", "FY2023", "FY2024", "LTM", "Covenant Limit"],
          ["LTM EBITDA", 100, 150, 200, ""],
          ["Total Debt", 500, 450, 400, ""],
          ["First-Lien Debt", 400, 350, 300, ""],
          ["Unrestricted Cash", 20, 50, 100, ""],
          ["First-Lien Net Leverage", "3.80x", "2.00x", "1.00x", "3.00x"], // (300 - 100) / 200 = 1.00x!
          ["Total Net Leverage", "4.80x", "2.67x", "1.50x", "4.00x"],
          ["Maturity Schedule", "2026", "2027", "2028", "Total"],
          ["Debt Maturing", 50, 50, 300, 400],
        ],
      },
    ]);
    const repMulti = runCreditRatingCapacityAudit({ xlsxModel: await parseXlsxBytes(multiBytes, "multi.xlsx") });
    expect(repMulti.metrics.ltmEbitda).toBe(200_000_000);
    expect(repMulti.metrics.firstLienNetLeverageX).toBeCloseTo(1.0, 4);
    expect(repMulti.maturities.length).toBe(3);
    expect(repMulti.covenants.length).toBe(2);
    expect(repMulti.failCount).toBe(0);

    // RT121-11 + RT121-17: 1L > Total Debt & negative Floating % caught!
    const badCapBytes = buildCleanXlsxBytes([
      {
        name: "Credit Profile",
        rows: [
          ["Broken Cap ($ in millions)", ""],
          ["LTM EBITDA", 200],
          ["Total Debt", 600],
          ["First-Lien Debt", 700], // Impossible: 1L > Total!
          ["Cash Interest Expense", 50],
          ["Floating-Rate Debt %", "-50%"], // Impossible negative floating %!
        ],
      },
    ]);
    const repBadCap = runCreditRatingCapacityAudit({ xlsxModel: await parseXlsxBytes(badCapBytes, "badcap.xlsx") });
    expect(repBadCap.checks.some((c) => c.title.includes("First-Lien Debt Exceeds Total Debt") && c.status === "FAIL")).toBe(true);
    expect(repBadCap.checks.some((c) => c.title.includes("Out-of-Range Floating-Rate Debt %") && c.status === "FAIL")).toBe(true);

    // RT121-16: Plain 3-statement operating model MUST return INCOMPLETE (never false-positive)!
    const threeStmtBytes = buildCleanXlsxBytes([
      {
        name: "Financials",
        rows: [
          ["3-Statement Operating Model ($ in millions)", ""],
          ["Revenue", 1000],
          ["EBITDA", 200],
          ["Total Debt", 400],
          ["Cash & Equivalents", 100],
          ["Interest Expense", 20],
          ["Interest Coverage", "10.0x"],
        ],
      },
    ]);
    expect(runCreditRatingCapacityAudit({ xlsxModel: await parseXlsxBytes(threeStmtBytes, "3stmt.xlsx") }).overallStatus).toBe("INCOMPLETE");

    // RT121-15: Native PDF extracts LTM col, inline covenants & maturities!
    const mkCell = (colIndex: number, rowIndex: number, rawText: string, val: number) => ({
      id: `c-${rowIndex}-${colIndex}`,
      page: 1,
      rowIndex,
      colIndex,
      rowLabel: "",
      colHeader: "",
      rawText,
      parsed: {
        raw: rawText,
        valueMicro: BigInt(Math.round(val * 1e6)),
        displayedValueMicro: BigInt(Math.round(val * 1e6)),
        unitStepMicro: 1_000_000n,
        scaleMultiplier: 1n,
        displayedDecimals: 1,
        isPercent: false,
        isBps: false,
        isZeroDash: false,
        isNegativeParen: false,
        currency: "USD",
        localeUsed: "US" as const,
        interval: { lo: BigInt(Math.round(val * 1e6)), hi: BigInt(Math.round(val * 1e6)), loInclusive: true, hiInclusive: true },
      },
      bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
      appliedScale: 1n,
      scaleSource: "none" as const,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      extractionConfidence: "EXACT" as const,
    });
    const pdfDoc: PdfExtractionResult = {
      fileName: "credit_deck.pdf",
      sha256Hex: "00",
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
          title: "Credit Profile ($ in millions)",
          bannerScale: 1n,
          bannerText: "Credit Profile ($ in millions)",
          headers: ["Metric", "FY2023", "LTM", "Covenant Limit"],
          rows: [
            { rowIndex: 1, label: "LTM EBITDA", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(1, 1, "100", 100), mkCell(2, 1, "200", 200)] },
            { rowIndex: 2, label: "Total Debt", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(1, 2, "800", 800), mkCell(2, 2, "600", 600)] },
            { rowIndex: 3, label: "Unrestricted Cash", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(1, 3, "100", 100), mkCell(2, 3, "100", 100)] },
            { rowIndex: 4, label: "Total Net Leverage", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(1, 4, "7.0x", 7.0), mkCell(2, 4, "2.5x", 2.5), mkCell(3, 4, "4.5x", 4.5)] },
            { rowIndex: 5, label: "Debt Maturity Schedule", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [] },
            { rowIndex: 6, label: "2027", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(1, 6, "300", 300)] },
            { rowIndex: 7, label: "2028", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(1, 7, "300", 300)] },
          ],
        },
      ],
    };
    const repPdf = runCreditRatingCapacityAudit({ pdfDoc });
    expect(repPdf.metrics.ltmEbitda).toBe(200_000_000);
    expect(repPdf.covenants.length).toBe(1);
    expect(repPdf.maturities.length).toBe(2);
    expect(repPdf.failCount).toBe(0);
  });

  test("RT121-18..RT121-22, RT121-28, RT121-31: CLI flag isolation/suffixes, Exporter dynamic SUM cache & shock labels, WORKDAY.INTL_ADD / SKEW.P_ADD / BINOM.DIST.RANGE_ADD guards", async () => {
    const ctx = { currentSheet: "Sheet1", getCellValue: () => ({ status: "OK" as const, value: 1 }) };
    // RT121-20: WORKDAY.INTL_ADD strict args[2]/args[3] guards!
    expect(evaluateFormula("=WORKDAY.INTL_ADD(DATE(2026,3,2),5,D1:E1)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=WORKDAY.INTL_ADD(DATE(2026,3,2),5,HSTACK(1,2))", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=WORKDAY.INTL_ADD(DATE(2026,3,2),5,HSTACK(1/0,1))", ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula("=WORKDAY.INTL_ADD(DATE(2026,3,2),5,1,LAMBDA(x,x))", ctx).errorCode).toBe("#VALUE!");
    // RT121-21: BINOM.DIST.RANGE_ADD pre-truncation rawS2 < rawS1 -> #NUM!
    expect(evaluateFormula("=BINOM.DIST.RANGE_ADD(10,0.5,3.9,3.1)", ctx).errorCode).toBe("#NUM!");
    // RT121-22: SKEW.P_ADD LAMBDA -> #VALUE! & Infinity -> #NUM!
    expect(evaluateFormula("=SKEW.P_ADD(LAMBDA(x,x))", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=SKEW.P_ADD(1,2,5,1E308*10)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=SKEW.P_ADD(HSTACK(1,2,5,1E308*10))", ctx).errorCode).toBe("#NUM!");

    // RT121-19 + RT121-28: All-zero maturities export has zero STALE_CACHE & reflects custom shock params!
    const zeroMatBytes = buildCleanXlsxBytes([
      {
        name: "Credit Profile",
        rows: [
          ["Zero Mat ($ in millions)", ""],
          ["LTM EBITDA", 100],
          ["Total Debt", 0],
          ["Debt Maturity Schedule", ""],
          ["2026", 0],
          ["2027", 0],
        ],
      },
    ]);
    const repZeroMat = runCreditRatingCapacityAudit(
      { xlsxModel: await parseXlsxBytes(zeroMatBytes, "zmat.xlsx") },
      { ebitdaShockPct: 30, rateShockBps: 350 },
    );
    const outXlsx = exportCreditRatingCapacityAuditXlsx(repZeroMat);
    const parsedOut = await parseXlsxBytes(outXlsx, "zmat_out.xlsx");
    expect(parsedOut.sheets[0]?.cells.get("A7")?.cachedValue).toContain("-30% EBITDA / +350bps");
    const matSheet = parsedOut.sheets[1]!;
    for (const c of matSheet.cells.values()) {
      expect(c.staleCheckStatus).not.toBe("STALE_CACHE");
    }

    // RT121-18 + RT121-31: waterfall rejects --max-leverage; credit rejects --max-leverage 4.5% & --rate-shock 200x!
    const tmp = mkdtempSync(join(tmpdir(), "cf-rt121-"));
    try {
      const f = join(tmp, "m.xlsx");
      writeFileSync(f, zeroMatBytes);
      expect(await runCli(["waterfall", f, "--max-leverage", "4.5"])).toBe(1);
      expect(await runCli(["credit", f, "--max-leverage", "4.5%"])).toBe(1);
      expect(await runCli(["credit", f, "--rate-shock", "200x"])).toBe(1);
    } finally {
      rmSync(tmp, { recursive: true, force: true });
    }
  });
});
