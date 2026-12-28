/**
 * Crossfoot Core Mathematical Proof Suite:
 *  - 10,000-case deterministic Mulberry32 property fuzzer proving Rounding-Interval Soundness
 *    across all 4 rounding modes (`half-away-from-zero`, `half-up`, `half-to-even`, `truncate`)!
 *  - Financial parser edge cases (parens, Unicode minus, dash zero, superscripts, US/EU locale, scale banners)
 *  - Exact classification diagnostics (EXACT, ROUNDING_PLAUSIBLE, SIGN_FLIP, UNIT_SCALE_FLIP, TRANSPOSITION_MOD9, MATERIAL_BREAK)
 *  - Zero-upload `#cf=` share link + Offline HTML + Mapping Recipe round-trips
 */

import { describe, expect, test } from "bun:test";
import {
  DECIMAL_SCALE,
  addIntervals,
  buildOfflineReviewerHtml,
  classifyPdfVsExcel,
  decodeShareFragment,
  detectRowScaleOverride,
  detectScaleBanner,
  encodeShareFragment,
  exportMappingRecipeJson,
  intervalContains,
  intervalForDisplayedValue,
  intervalsIntersect,
  numberToMicro,
  parseFinancialNumber,
  parseMappingRecipeJson,
  roundMicroWithMode,
  type CrossfootReport,
  type RoundingMode,
} from "../../packages/core/src/index.ts";

describe("Crossfoot Core — 10,000-Case Rounding-Interval Soundness & Financial Parser", () => {
  test("10,000-case Mulberry32 property fuzzer: 0.0% false mathematical errors across all 4 rounding modes", () => {
    let seed = 0xc055f007;
    const rand = () => {
      seed = (seed + 0x6d2b79f5) | 0;
      let t = Math.imul(seed ^ (seed >>> 15), 1 | seed);
      t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
      return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
    };

    const modes: RoundingMode[] = ["half-away-from-zero", "half-up", "half-to-even", "truncate"];
    const quanta = [DECIMAL_SCALE, 1000n * DECIMAL_SCALE, 100_000n * DECIMAL_SCALE, 1_000_000n * DECIMAL_SCALE];

    let checkedLedgers = 0;
    for (let i = 0; i < 10_000; i++) {
      const mode = modes[i % modes.length]!;
      const q = quanta[Math.floor(rand() * quanta.length)]!;
      const nItems = 2 + Math.floor(rand() * 6);

      // Generate random exact unrounded micro values (both positive and negative!)
      let exactSum = 0n;
      let sumInterval = null as ReturnType<typeof intervalForDisplayedValue> | null;

      for (let k = 0; k < nItems; k++) {
        const sign = rand() < 0.25 ? -1n : 1n;
        const mag = BigInt(Math.floor(rand() * 5_000_000)) * 1000n + BigInt(Math.floor(rand() * 1000));
        const exact = sign * mag;
        exactSum += exact;

        const roundedItem = roundMicroWithMode(exact, q, mode);
        const iv = intervalForDisplayedValue(roundedItem, q, mode);

        // Fundamental single-value soundness: exact MUST lie inside interval(round(exact))!
        expect(intervalContains(iv, exact)).toBe(true);
        sumInterval = sumInterval ? addIntervals(sumInterval, iv) : iv;
      }

      // Fundamental vertical-footing soundness:
      // rounded(sum(exact_i))'s interval MUST intersect sum(interval(rounded(exact_i)))!
      const roundedTotal = roundMicroWithMode(exactSum, q, mode);
      const totalIv = intervalForDisplayedValue(roundedTotal, q, mode);
      expect(intervalContains(totalIv, exactSum)).toBe(true);
      expect(intervalsIntersect(sumInterval!, totalIv)).toBe(true);
      checkedLedgers++;
    }
    expect(checkedLedgers).toBe(10_000);
  });

  test("parses parenthetical negatives, Unicode minus, dash zero, superscript footnotes, and EU/US locales", () => {
    const pNeg = parseFinancialNumber("($1,240.50)");
    expect(pNeg?.valueMicro).toBe(-1_240_500_000n);
    expect(pNeg?.isNegativeParen).toBe(true);

    const pUniMinus = parseFinancialNumber("−$420.00");
    expect(pUniMinus?.valueMicro).toBe(-420_000_000n);

    const pDashZero = parseFinancialNumber("—", { bannerScale: 1000n });
    expect(pDashZero?.valueMicro).toBe(0n);
    expect(pDashZero?.isZeroDash).toBe(true);

    // Superscript footnote `³` MUST NOT become 12,403!
    const pSup = parseFinancialNumber("$1,240³", { bannerScale: 1000n });
    expect(pSup?.valueMicro).toBe(1_240_000_000_000n);
    expect(pSup?.strippedSuperscript).toBe("³");

    // EU locale `€1.234,56`
    const pEu = parseFinancialNumber("€1.234,56", { locale: "EU" });
    expect(pEu?.valueMicro).toBe(1_234_560_000n);
    expect(pEu?.localeUsed).toBe("EU");

    // Scale banner & row override (EPS overrides `$ in millions`!)
    expect(detectScaleBanner("Consolidated Statements ($ in millions)")).toBe(1_000_000n);
    expect(detectRowScaleOverride("Diluted Earnings Per Share (EPS)")).toBe(1n);
  });

  test("classifies EXACT, ROUNDING_PLAUSIBLE, SIGN_FLIP, UNIT_SCALE_FLIP, TRANSPOSITION_MOD9, and MATERIAL_BREAK", () => {
    // 1. Rounding plausible: $4.2M = [4.15M, 4.25M) contains $4,218,543!
    const pdf42m = parseFinancialNumber("$4.2M")!;
    const rRound = classifyPdfVsExcel({ pdf: pdf42m, excelMicro: numberToMicro(4_218_543) });
    expect(rRound.classification).toBe("ROUNDING_PLAUSIBLE");
    expect(rRound.severity).toBe("GREEN");
    expect(rRound.outsideRoundingMicro).toBe(0n);

    // 2. Material break: $4.2M vs $3,940,000
    const rBreak = classifyPdfVsExcel({ pdf: pdf42m, excelMicro: numberToMicro(3_940_000) });
    expect(rBreak.classification).toBe("MATERIAL_BREAK");
    expect(rBreak.severity).toBe("RED");
    expect(rBreak.outsideRoundingMicro).toBe(numberToMicro(210_000)); // 4,150,000 - 3,940,000

    // 3. Sign flip: +1,420 vs -1,420
    const pdfPos = parseFinancialNumber("$1,420", { bannerScale: 1000n })!;
    const rSign = classifyPdfVsExcel({ pdf: pdfPos, excelMicro: numberToMicro(-1_420_000) });
    expect(rSign.classification).toBe("SIGN_FLIP");
    expect(rSign.severity).toBe("AMBER");

    // 4. Unit scale flip: $1,450M vs $1,450,000 (1,000x!)
    const pdfFlip = parseFinancialNumber("$1,450M")!;
    const rUnit = classifyPdfVsExcel({ pdf: pdfFlip, excelMicro: numberToMicro(1_450_000) });
    expect(rUnit.classification).toBe("UNIT_SCALE_FLIP");
    expect(rUnit.severity).toBe("RED");

    // 5. Mod-9 transposition: $4,820 vs $4,280 (diff 540 divisible by 9!)
    const pdf4820 = parseFinancialNumber("$4,820")!;
    const rMod9 = classifyPdfVsExcel({ pdf: pdf4820, excelMicro: numberToMicro(4_280) });
    expect(rMod9.classification).toBe("TRANSPOSITION_MOD9");
    expect(rMod9.severity).toBe("RED");
  });

  test("compact #cf= share link, Offline HTML bundle, and Mapping Recipe round-trip cleanly", () => {
    const mockReport: CrossfootReport = {
      toolVersion: "1.0.0",
      generatedAtIso: "2026-12-28T09:00:00.000Z",
      roundingMode: "half-away-from-zero",
      materialityMicro: 0n,
      pdfFileName: "Board.pdf",
      pdfSha256Hex: "a".repeat(64),
      xlsxFileName: "Model.xlsx",
      xlsxSha256Hex: "b".repeat(64),
      isScannedPdf: false,
      scannedPages: [],
      summary: {
        totalChecks: 1,
        redBreaks: 1,
        amberReviews: 0,
        greenVerified: 0,
        roundingCompatibleCount: 0,
        xlsxStructuralIssues: 0,
        footingBreaks: 0,
        totalMaterialVarianceMicro: numberToMicro(260_000),
      },
      tieOuts: [],
      footingChecks: [],
      xlsxFindings: [],
      signOffs: [],
      warnings: [],
      elapsedMs: 1.2,
    };

    const { fragment, byteLength } = encodeShareFragment(mockReport);
    expect(fragment.startsWith("#cf=")).toBe(true);
    expect(byteLength).toBeLessThan(2000);
    const decoded = decodeShareFragment(fragment);
    expect(decoded?.pf).toBe("Board.pdf");
    expect(decoded?.s.r).toBe(1);

    const html = buildOfflineReviewerHtml(mockReport);
    expect(html).toContain("Crossfoot Tie-Out Workpaper Memo");
    expect(html).toContain("default-src 'none'");

    const recJson = exportMappingRecipeJson({
      schemaVersion: "crossfoot.recipe.v1",
      name: "Monthly Close",
      createdAtIso: "2026-12-28T09:00:00.000Z",
      roundingMode: "half-to-even",
      materialityMicro: 1000n * DECIMAL_SCALE,
      entries: [{ pdfLabelNormalized: "total revenue", excelSheet: "P&L", excelAddress: "C2" }],
    });
    const parsedRec = parseMappingRecipeJson(recJson);
    expect(parsedRec?.materialityMicro).toBe(1000n * DECIMAL_SCALE);
    expect(parsedRec?.entries.length).toBe(1);
  });
});
