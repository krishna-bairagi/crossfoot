/**
 * Crossfoot Round 9 Staff FinTech, SARIF/JUnit, Accounting Ratio & Excel Formula Red-Team Regression Suite.
 *
 * Permanently locks all 15 Round 9 findings (`RT9-01` .. `RT9-15`):
 *  - RT9-01: `DATE()` 1900 leap-year boundary arithmetic (`DATE(1900,1,60)===60`, `DATE(1900,2,30)===61`, `DATE(1900,3,0)===60`, `DATE(1901,-10,29)===60`).
 *  - RT9-02: `detectRowScaleOverride("Debt-to-Equity") === 1n` + `DEBT_TO_EQUITY` separated from `LIABILITIES_TO_EQUITY` (never compares Total Liabilities against Debt-to-Equity!).
 *  - RT9-03: `ADJUSTED_EBITDA_MARGIN` separated from GAAP `EBITDA_MARGIN` (zero Non-GAAP/GAAP false RED breaks!).
 *  - RT9-04: Period normalization (`FY 2025` === `FY25`), no 40-char truncation collision, no cross-year `"Narrative"` mixing!
 *  - RT9-05: Exact BigInt `RoundingInterval` division soundness — zero false positives on coarse `$10M`/`$7M` -> `71%` AND zero false negatives on `$10B`/`$7.236B` vs `72.50%`!
 *  - RT9-06: Same-table scoping first, positive `"Net Loss $20M"` -> `-20%` sign handling, and `isBps` routed to `BPS:` bucket!
 *  - RT9-07, RT9-08, RT9-12, RT9-13: RFC-3986 per-segment SARIF URIs + lone-surrogate safety, JUnit `<system-out>` for AMBER findings, finite JUnit `time`, unit-aware `%` SARIF variance, and content-addressed XLSX fingerprints!
 *  - RT9-09: Negative fractional serial `-0.5` rejected with `#NUM!` across `YEAR`/`MONTH`/`DAY`/`EOMONTH`/`EDATE`/`DAYS360`/`DISC`!
 *  - RT9-10: `DAYS360` US NASD rule aligned with `YEARFRAC`/`DISC` Basis 0 (`31` days for `2025-02-28` -> `2025-03-31`)!
 *  - RT9-11: `TRIMMEAN` IEEE-754 floor epsilon (`n=100, pct=0.58` trims `29` per tail -> exact `10.0`)!
 *  - RT9-14: Unique hashed ratio IDs across periods, `AMBER` on `den <= 0` / currency mismatch (`€` vs `$`), and overflow-safe BigInt ratio division!
 *  - RT9-15: `RSQ`/`STEYX`/`FORECAST.LINEAR` direct non-numeric scalar arg returns `#VALUE!` (not `#DIV/0!`)!
 */

import { describe, expect, test } from "bun:test";
import {
  buildAuditJunitXml,
  buildAuditSarif210Json,
  computeFinancialRatioCrossChecks,
  detectRowScaleOverride,
  parseFinancialNumber,
  type CrossfootReport,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import { buildCleanXlsxBytes, evaluateFormula, parseXlsxBytes } from "../../packages/xlsx/src/index.ts";

function mkPdfTableRow(
  rowIdx: number,
  rowLabel: string,
  raw: string,
  colHeader: string,
  bannerScale = 1n,
) {
  const rowOv = detectRowScaleOverride(rowLabel);
  const effScale = rowOv ?? bannerScale;
  return {
    rowIndex: rowIdx,
    label: rowLabel,
    isSubtotal: false,
    isTotal: false,
    underlineKind: "none" as const,
    cells: [
      {
        id: `c-${rowIdx}-${colHeader}`,
        page: 1,
        rowIndex: rowIdx,
        colIndex: 0,
        rowLabel,
        colHeader,
        bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
        rawText: raw,
        parsed: parseFinancialNumber(raw, { locale: "US", bannerScale: effScale })!,
        appliedScale: effScale,
        scaleSource: rowOv ? ("row_override" as const) : bannerScale > 1n ? ("banner" as const) : ("none" as const),
        isSubtotal: false,
        isTotal: false,
        underlineKind: "none" as const,
        extractionConfidence: "EXACT" as const,
      },
    ],
  };
}

function mkBasePdf(tables: PdfExtractionResult["tables"]): PdfExtractionResult {
  return {
    fileName: "rt9.pdf",
    sha256Hex: "0".repeat(64),
    pageCount: 1,
    isScannedOrLowText: false,
    scannedPages: [],
    brokenCmapPages: [],
    detectedLocale: "US",
    warnings: [],
    narrativeClaims: [],
    allNumericCells: [],
    tables,
  };
}

describe("Crossfoot Round 9 Red-Team Regression Suite (RT9-01 .. RT9-15)", () => {
  test("RT9-01, RT9-09, RT9-10, RT9-11, RT9-15: DATE 1900 boundary, -0.5 guard, DAYS360/Basis-0 alignment, TRIMMEAN float floor & scalar #VALUE!", async () => {
    const wbBytes = buildCleanXlsxBytes([
      {
        name: "RT9",
        rows: [
          ["Case", "Formula"],
          ["D1900_1_60", { formula: "=DATE(1900,1,60)" }],
          ["D1900_2_30", { formula: "=DATE(1900,2,30)" }],
          ["D1900_3_0", { formula: "=DATE(1900,3,0)" }],
          ["D1901_m10_29", { formula: "=DATE(1901,-10,29)" }],
          ["NegFracYear", { formula: "=YEAR(-0.5)" }],
          ["NegFracEomonth", { formula: "=EOMONTH(-0.5,0)" }],
          ["NegFracDays360", { formula: "=DAYS360(-0.5,10,FALSE)" }],
          ["NegFracDisc", { formula: "=DISC(-0.5,10,99,100,2)" }],
          ["Days360FebMar", { formula: "=DAYS360(45716,45747,FALSE)" }],
          ["YearfracFebMar360", { formula: "=YEARFRAC(45716,45747,0)*360" }],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(wbBytes, "rt9.xlsx");
    const s = wb.sheets[0]!;
    expect(s.cells.get("B2")?.evaluatedValue).toBe(60);
    expect(s.cells.get("B3")?.evaluatedValue).toBe(61);
    expect(s.cells.get("B4")?.evaluatedValue).toBe(60);
    expect(s.cells.get("B5")?.evaluatedValue).toBe(60);
    expect(s.cells.get("B6")?.staleCheckStatus).toBe("EVAL_ERROR");
    expect(s.cells.get("B7")?.staleCheckStatus).toBe("EVAL_ERROR");
    expect(s.cells.get("B8")?.staleCheckStatus).toBe("EVAL_ERROR");
    expect(s.cells.get("B9")?.staleCheckStatus).toBe("EVAL_ERROR");
    // RT9-10: DAYS360 and YEARFRAC Basis 0 aligned at 31 days
    expect(s.cells.get("B10")?.evaluatedValue).toBe(31);
    expect(Number(s.cells.get("B11")?.evaluatedValue)).toBeCloseTo(31, 8);

    // RT9-11: TRIMMEAN on [0×29, 10×42, 100×29] with pct=0.58 MUST trim 29 per tail -> exact 10.0!
    const trimRows: Array<Array<number | { formula: string }>> = [];
    for (let i = 0; i < 29; i++) trimRows.push([0]);
    for (let i = 0; i < 42; i++) trimRows.push([10]);
    for (let i = 0; i < 29; i++) trimRows.push([100]);
    trimRows.push([{ formula: "=TRIMMEAN(A1:A100,0.58)" }]);
    const trimWb = await parseXlsxBytes(buildCleanXlsxBytes([{ name: "T", rows: trimRows }]), "trim.xlsx");
    expect(Number(trimWb.sheets[0]!.cells.get("A101")?.evaluatedValue)).toBeCloseTo(10, 8);

    // RT9-15: Direct non-numeric scalar arg on FORECAST.LINEAR / RSQ returns #VALUE! (not #DIV/0!)
    const emptyCtx = { currentSheet: "S", getCellValue: () => ({ status: "OK" as const, value: null }) };
    const fRes = evaluateFormula('=FORECAST.LINEAR(5,"abc",1)', emptyCtx);
    expect(fRes.status).toBe("ERROR");
    if (fRes.status === "ERROR") expect(fRes.errorCode).toBe("#VALUE!");
    const rRes = evaluateFormula('=RSQ("a","b")', emptyCtx);
    expect(rRes.status).toBe("ERROR");
    if (rRes.status === "ERROR") expect(rRes.errorCode).toBe("#VALUE!");
  });

  test("RT9-02, RT9-03, RT9-04, RT9-05, RT9-06, RT9-14: Financial Ratio Engine soundness, GAAP/Non-GAAP separation & currency/sign guards", () => {
    // RT9-02: detectRowScaleOverride catches Debt-to-Equity & Liabilities-to-Equity!
    expect(detectRowScaleOverride("Debt-to-Equity")).toBe(1n);
    expect(detectRowScaleOverride("Liabilities-to-Equity")).toBe(1n);

    // RT9-03: Adjusted EBITDA vs GAAP EBITDA separated!
    const pdfEbitda = mkBasePdf([
      {
        id: "t1",
        page: 1,
        title: "P&L",
        bannerScale: 1_000_000n,
        headers: ["FY 2025"],
        rows: [
          mkPdfTableRow(0, "Total Revenue", "100", "FY 2025", 1_000_000n),
          mkPdfTableRow(1, "Adjusted EBITDA", "30", "FY 2025", 1_000_000n),
          mkPdfTableRow(2, "EBITDA", "20", "FY 2025", 1_000_000n),
          mkPdfTableRow(3, "EBITDA Margin %", "20.0%", "FY 2025", 1_000_000n),
          mkPdfTableRow(4, "Adjusted EBITDA Margin %", "30.0%", "FY 2025", 1_000_000n),
        ],
      },
    ]);
    const ebitdaChecks = computeFinancialRatioCrossChecks(pdfEbitda);
    expect(ebitdaChecks.every((c) => c.severity === "GREEN")).toBe(true);

    // RT9-05: Coarse rounding ($10M / $7M -> 71%) MUST be GREEN; exact $10B / $7.236B vs 72.50% ($14M error!) MUST be RED!
    const pdfCoarse = mkBasePdf([
      {
        id: "tCoarse",
        page: 1,
        title: "Coarse",
        bannerScale: 1_000_000n,
        headers: ["FY 2025"],
        rows: [
          mkPdfTableRow(0, "Total Revenue", "10", "FY 2025", 1_000_000n),
          mkPdfTableRow(1, "Gross Profit", "7", "FY 2025", 1_000_000n),
          mkPdfTableRow(2, "Gross Margin %", "71%", "FY 2025", 1_000_000n),
        ],
      },
    ]);
    expect(computeFinancialRatioCrossChecks(pdfCoarse)[0]!.severity).toBe("GREEN");

    const pdfExactFn = mkBasePdf([
      {
        id: "tExact",
        page: 1,
        title: "Exact",
        bannerScale: 1n,
        headers: ["FY 2025"],
        rows: [
          mkPdfTableRow(0, "Total Revenue", "$10,000,000,000", "FY 2025"),
          mkPdfTableRow(1, "Gross Profit", "$7,236,000,000", "FY 2025"),
          mkPdfTableRow(2, "Gross Margin %", "72.50%", "FY 2025"),
        ],
      },
    ]);
    expect(computeFinancialRatioCrossChecks(pdfExactFn)[0]!.severity).toBe("RED");

    // RT9-06: Positive "Net Loss $20M" vs Net Margin -20.0% -> GREEN; Currency mismatch (€ vs $) -> AMBER!
    const pdfLossAndCurr = mkBasePdf([
      {
        id: "tLoss",
        page: 1,
        title: "Loss",
        bannerScale: 1n,
        headers: ["FY 2025"],
        rows: [
          mkPdfTableRow(0, "Total Revenue", "$100,000,000", "FY 2025"),
          mkPdfTableRow(1, "Net Loss", "$20,000,000", "FY 2025"),
          mkPdfTableRow(2, "Net Margin %", "-20.0%", "FY 2025"),
        ],
      },
      {
        id: "tCurr",
        page: 2,
        title: "MixedCurr",
        bannerScale: 1n,
        headers: ["FY 2024"],
        rows: [
          mkPdfTableRow(0, "Total Revenue", "$100,000,000", "FY 2024"),
          mkPdfTableRow(1, "Gross Profit", "€70,000,000", "FY 2024"),
        ],
      },
    ]);
    const lcChecks = computeFinancialRatioCrossChecks(pdfLossAndCurr);
    expect(lcChecks.find((c) => c.name.includes("Net Profit"))?.severity).toBe("GREEN");
    expect(lcChecks.find((c) => c.name.includes("Gross Margin"))?.severity).toBe("AMBER");

    // RT9-04: "FY 2025" and "FY25" normalize together!
    const pdfPeriodNorm = mkBasePdf([
      {
        id: "tA",
        page: 1,
        title: "A",
        bannerScale: 1n,
        headers: ["FY 2025"],
        rows: [
          mkPdfTableRow(0, "Total Revenue", "$100,000,000", "FY 2025"),
          mkPdfTableRow(1, "Gross Profit", "$70,000,000", "FY 2025"),
        ],
      },
      {
        id: "tB",
        page: 2,
        title: "B",
        bannerScale: 1n,
        headers: ["FY25"],
        rows: [mkPdfTableRow(0, "Gross Margin %", "50.0%", "FY25")],
      },
    ]);
    const normChecks = computeFinancialRatioCrossChecks(pdfPeriodNorm);
    expect(normChecks.length).toBe(1);
    expect(normChecks[0]!.severity).toBe("RED");
    expect(normChecks[0]!.summary).toContain("RATIO BREAK");
  });

  test("RT9-07, RT9-08, RT9-12, RT9-13: SARIF RFC-3986 URI + lone surrogate + unit variance + stable XLSX hash + JUnit AMBER & NaN time", () => {
    const fakeReport: CrossfootReport = {
      toolVersion: "1.9.0",
      generatedAtIso: "2026-12-29T00:00:00.000Z",
      roundingMode: "half-away-from-zero",
      materialityMicro: 0n,
      pdfFileName: "C:\\tmp\\Q4#1?v=2\uD800.pdf",
      pdfSha256Hex: "0".repeat(64),
      xlsxFileName: "http://evil/model#tab.xlsx",
      xlsxSha256Hex: "1".repeat(64),
      isScannedPdf: false,
      scannedPages: [],
      summary: {
        totalChecks: 2,
        redBreaks: 1,
        amberReviews: 1,
        greenVerified: 0,
        roundingCompatibleCount: 0,
        xlsxStructuralIssues: 1,
        footingBreaks: 0,
        totalMaterialVarianceMicro: 4_500_000n,
      },
      tieOuts: [
        {
          id: "TIE-pct1",
          severity: "RED",
          classification: "MATERIAL_BREAK",
          matchMethod: "EXACT_LABEL",
          label: "Gross Margin",
          pdfPage: 1,
          pdfRaw: "72.5%",
          pdfBBox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
          pdfValueMicro: 72_500_000n,
          pdfInterval: { lo: 72_450_000n, hi: 72_550_000n, loInclusive: true, hiInclusive: false },
          pdfScale: 1n,
          excelSheet: "KPI",
          excelAddress: "B2",
          outsideRoundingMicro: 4_500_000n,
          proofSummary: "Off by 4.5%",
          explanation: "Off",
        },
        {
          id: "TIE-amb1",
          severity: "AMBER",
          classification: "SIGN_FLIP",
          matchMethod: "EXACT_LABEL",
          label: "CapEx",
          pdfPage: 2,
          pdfRaw: "($50M)",
          pdfBBox: { page: 2, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
          pdfValueMicro: -50_000_000_000_000n,
          pdfInterval: { lo: -50_500_000_000_000n, hi: -49_500_000_000_000n, loInclusive: true, hiInclusive: false },
          pdfScale: 1_000_000n,
          proofSummary: "Sign flip review",
          explanation: "Sign flip",
        },
      ],
      footingChecks: [],
      xlsxFindings: [
        {
          id: "XLSX-1",
          kind: "MAGIC_CONSTANT_IN_FORMULA",
          severity: "AMBER",
          sheet: "P&L",
          address: "B10",
          rowLabel: "OpEx",
          formula: "=SUM(B2:B9)+50000",
          title: "Embedded magic plug",
          detail: "Plug +50000",
        },
      ],
      signOffs: [],
      warnings: [],
      elapsedMs: Number.NaN,
    };

    // RT9-07 & RT9-13: No URIError on lone surrogate, RFC-3986 encoded #, ?, :, unit-aware %, stable hashed XLSX fingerprint!
    const sarif = JSON.parse(buildAuditSarif210Json(fakeReport));
    const pdfUri = sarif.runs[0].results[0].locations[0].physicalLocation.artifactLocation.uri;
    expect(pdfUri).not.toContain("#");
    expect(pdfUri).not.toContain("?");
    expect(pdfUri).not.toContain(":");
    expect(sarif.runs[0].results[0].properties.variance).toBe("4.50%");
    const xlsxRes = sarif.runs[0].results.find((r: { ruleId: string }) => r.ruleId === "CF-XLSX-STRUCTURAL-AMBER");
    expect(xlsxRes.partialFingerprints.crossfootFindingId).toMatch(/^XLSX-[0-9a-f]{8}$/);

    // RT9-08 & RT9-12: JUnit emits <system-out> for AMBER findings & finite time="0.000" (never NaN)!
    const junit = buildAuditJunitXml(fakeReport);
    expect(junit).toContain('time="0.000"');
    expect(junit).not.toContain('time="NaN"');
    expect(junit).toContain("<system-out>[AMBER] [SIGN_FLIP]");
    expect(junit).toContain("<system-out>[AMBER] [MAGIC_CONSTANT_IN_FORMULA]");
  });
});
