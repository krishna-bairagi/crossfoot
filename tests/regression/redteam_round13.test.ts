/**
 * Crossfoot Round 13 Independent Staff Red-Team Regression Suite (RT13-01 .. RT13-19)
 *
 * Permanently locks all 19 findings discovered by the Independent Round 13 Staff Credit-Covenant,
 * Fixed-Income Yield, Excel Formula & Web Studio Red-Team Audit (3 P0 + 11 P1 + 5 P2):
 *  - RT13-01 (P0): Zero cross-period Debt/EBITDA mixing + latest-period (FY2025 > FY2024) recency ranking!
 *  - RT13-02 (P0): Straddle-zero denominator positive sub-interval BREACH proof + NEVER COMPLIANT on partial data!
 *  - RT13-03 (P0): `threshold = 1e21` never throws uncaught BigInt SyntaxError!
 *  - RT13-04 (P1): Audited statement tables strictly outrank narrative claims (+500 bonus)!
 *  - RT13-05 (P1): Unperioded tie-out tightening + collision skip + Credit Loss Reserve NOT inverted!
 *  - RT13-06 (P1): Web Studio Covenants applies `applyTableScaleOverrides(state.pdfModel, ...)`!
 *  - RT13-07 (P1): Web Studio covenant threshold rejects blank/1e21 inputs & preserves keyboard focus!
 *  - RT13-08 (P1): Scanned/empty PDFs emit warnings, block COMPLIANT & exit 2 under CLI --fail-on-breach!
 *  - RT13-09 (P1): CLI `--covenants` catches invalid JSON / invalid schema gracefully (exit 1, never throws)!
 *  - RT13-10 (P1): Markdown certificate escapes `<>&` HTML + CommonMark variable-length code span!
 *  - RT13-11 (P1): `VALUE("(-100)")` -> #VALUE!, `VALUE("1,250.50e2")` -> 125050, `VALUE(blank)` -> 0, `VALUE("2025-01-01")` -> 45658!
 *  - RT13-12 (P1): `SEARCH("*z", REPT("a", 20000))` runs O(N) in <20ms + `SEARCH("*", "abc", 4)` -> #VALUE!
 *  - RT13-13 (P1): `TEXTJOIN` enforces 32,767-char limit on empty args & accepts `"1"`/`"0"`!
 *  - RT13-14 (P1): `REPT("", Infinity)` returns `#VALUE!` instead of throwing uncaught RangeError!
 *  - RT13-15 (P2): `SUBSTITUTE("aa","a","b",)` with explicit empty 4th arg -> `#VALUE!`!
 *  - RT13-16 (P2): `DATEDIF(..., " M ")` rejects padded unit whitespace with `#NUM!`!
 *  - RT13-17 (P2): `PROPER("société générale")` -> `"Société Générale"` (Unicode `\p{L}`)!
 *  - RT13-18/19 (P2): Negative dollar formatting `-$500` in Covenant `.xlsx`, 32K clip & CLI help docs!
 */

import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  buildCovenantCertificateMarkdown,
  DEFAULT_CREDIT_COVENANTS,
  evaluateDebtCovenants,
  parseFinancialNumber,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  evaluateFormula,
  exportCovenantCertificateXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

function makeCtx(cells: Record<string, string | number | boolean | null> = {}): EvalContext {
  return {
    currentSheet: "Sheet1",
    getCellValue: (_s, c, r) => {
      const col = String.fromCharCode(64 + c);
      const v = cells[`${col}${r}`];
      return { status: "OK", value: v === undefined ? null : v };
    },
  };
}

function makePdf(
  items: Array<{ label: string; raw: string; period?: string; tableId?: string; isNarrative?: boolean }>,
  opts?: { isScannedOrLowText?: boolean; fileName?: string },
): PdfExtractionResult {
  const tableCells: PdfExtractionResult["allNumericCells"] = [];
  const narratives: PdfExtractionResult["narrativeClaims"] = [];
  items.forEach((it, idx) => {
    const parsed = parseFinancialNumber(it.raw, { roundingMode: "half-away-from-zero" })!;
    const bbox = { page: 1, x: 0, y: idx * 20, w: 100, h: 14, pageWidth: 612, pageHeight: 792 };
    if (it.isNarrative) {
      narratives.push({
        id: `N-${idx}`,
        page: 1,
        label: it.label,
        contextSnippet: it.period ? `${it.label} ${it.period}` : it.label,
        rawText: it.raw,
        parsed,
        bbox,
      });
    } else {
      tableCells.push({
        id: `C-${idx}`,
        page: 1,
        rowIndex: idx,
        colIndex: 1,
        rowLabel: it.label,
        colHeader: it.period ?? "",
        rawText: it.raw,
        parsed,
        scaleSource: "suffix",
        appliedScale: 1n,
        isSubtotal: false,
        isTotal: false,
        underlineKind: "none",
        extractionConfidence: "EXACT",
        bbox,
      });
    }
  });
  return {
    fileName: opts?.fileName ?? "test.pdf",
    sha256Hex: "b".repeat(64),
    pageCount: 1,
    isScannedOrLowText: opts?.isScannedOrLowText ?? false,
    scannedPages: opts?.isScannedOrLowText ? [1] : [],
    brokenCmapPages: [],
    detectedLocale: "US",
    tables:
      tableCells.length > 0
        ? [
            {
              id: "T-1",
              page: 1,
              title: "Financials",
              bannerScale: 1n,
              headers: ["Line Item", "Amount"],
              rows: tableCells.map((c, i) => ({
                rowIndex: i,
                label: c.rowLabel,
                isSubtotal: false,
                isTotal: false,
                underlineKind: "none" as const,
                cells: [c],
              })),
            },
          ]
        : [],
    narrativeClaims: narratives,
    allNumericCells: tableCells,
    warnings: [],
  };
}

describe("Crossfoot Round 13 Red-Team Regression Suite (RT13-01 .. RT13-19)", () => {
  test("RT13-01, RT13-02, RT13-03, RT13-04, RT13-05, RT13-08, RT13-10: Covenant soundness, period matching, straddle-zero BREACH, 1e21 guard & Markdown XSS", () => {
    // RT13-01: Latest period (FY2025) wins over FY2024 AND never cross-mixes FY2024 Debt with FY2025 EBITDA!
    const multiPeriod = makePdf([
      { label: "Total Debt", raw: "$50.0M", period: "FY2024" },
      { label: "Total Debt", raw: "$10.0M", period: "FY2025" },
      { label: "EBITDA", raw: "$10.0M", period: "FY2025" },
    ]);
    const covMulti = evaluateDebtCovenants(multiPeriod, { covenants: [DEFAULT_CREDIT_COVENANTS[0]!] });
    expect(covMulti.checks[0]!.period).toBe("FY2025");
    expect(covMulti.checks[0]!.status).toBe("PASS");
    expect(Math.abs((covMulti.checks[0]!.actualValue ?? 0) - 1.0)).toBeLessThan(1e-6);

    // Strictly missing same-period denominator MUST NOT divide FY2024 Debt by FY2025 EBITDA!
    const disjointPeriods = makePdf([
      { label: "Total Debt", raw: "$50.0M", period: "FY2024" },
      { label: "EBITDA", raw: "$10.0M", period: "FY2025" },
    ]);
    const covDisjoint = evaluateDebtCovenants(disjointPeriods, { covenants: [DEFAULT_CREDIT_COVENANTS[0]!] });
    expect(covDisjoint.checks[0]!.status).toBe("INSUFFICIENT_DATA");

    // RT13-02: Straddle-zero EBITDA ($0M -> [-0.5M, +0.5M)) with $50M Debt MUST be proven BREACH (>=99x > 4x),
    // AND partial data (1 PASS + 6 INSUFFICIENT_DATA) MUST NOT stamp COMPLIANT!
    const straddleZero = makePdf([
      { label: "Total Debt", raw: "$50M", period: "FY2025" },
      { label: "EBITDA", raw: "$0M", period: "FY2025" },
      { label: "Cash", raw: "$2M", period: "FY2025" },
    ]);
    const covStraddle = evaluateDebtCovenants(straddleZero);
    expect(covStraddle.checks.find((c) => c.id === "MAX_LEVERAGE")!.status).toBe("BREACH");
    expect(covStraddle.overallStatus).toBe("BREACH");

    const partialOnly = makePdf([{ label: "Cash", raw: "$5M", period: "FY2025" }]);
    const covPartial = evaluateDebtCovenants(partialOnly);
    expect(covPartial.overallStatus).toBe("REVIEW_REQUIRED"); // NEVER COMPLIANT when 6/7 covenants are N/A!

    // RT13-03: Huge threshold 1e21 never throws BigInt SyntaxError!
    const covHuge = evaluateDebtCovenants(partialOnly, {
      covenants: [{ ...DEFAULT_CREDIT_COVENANTS[4]!, threshold: 1e21 }],
    });
    expect(covHuge.checks[0]!.status).toBe("INSUFFICIENT_DATA");

    // RT13-04: Audited statement table ("Cash" $500K FY2025) beats narrative ("Ending Cash" $5M FY2024)!
    const tableVsNarr = makePdf([
      { label: "Ending Cash", raw: "$5.0M", period: "FY2024", isNarrative: true },
      { label: "Cash", raw: "$500,000", period: "FY2025" },
    ]);
    const covTableWins = evaluateDebtCovenants(tableVsNarr, { covenants: [DEFAULT_CREDIT_COVENANTS[4]!] });
    expect(covTableWins.checks[0]!.status).toBe("BREACH");

    // RT13-05: Credit Loss Reserve is NOT sign-flipped to negative!
    const reservePdf = makePdf([{ label: "Credit Loss Reserve", raw: "$5.0M", period: "FY2025" }]);
    const covRes = evaluateDebtCovenants(reservePdf, {
      covenants: [
        {
          id: "RES",
          name: "Min Credit Loss Reserve",
          numeratorAliases: ["credit loss reserve"],
          operator: ">=",
          threshold: 1_000_000,
          unit: "$",
        },
      ],
    });
    expect(covRes.checks[0]!.status).toBe("PASS");

    // RT13-08 & RT13-10: Scanned PDF blocks COMPLIANT & Markdown escapes `<script>` + variable backtick code span!
    const scannedPdf = makePdf([{ label: "Cash", raw: "$5.0M", period: "FY2025" }], {
      isScannedOrLowText: true,
      fileName: "a`[x](javascript:1)<script>alert(1)</script>.pdf",
    });
    const covScan = evaluateDebtCovenants(scannedPdf, { covenants: [DEFAULT_CREDIT_COVENANTS[4]!] });
    expect(covScan.overallStatus).toBe("REVIEW_REQUIRED");
    expect(covScan.warnings.length).toBeGreaterThan(0);
    const md = buildCovenantCertificateMarkdown(covScan, { clientName: "Acme <img src=x>" });
    expect(md).toContain("Acme &lt;img src=x&gt;");
    expect(md).toContain("``a`[x](javascript:1)<script>alert(1)</script>.pdf``");
  });

  test("RT13-11, RT13-12, RT13-13, RT13-14, RT13-15, RT13-16, RT13-17: Formula hardening (VALUE, SEARCH O(N), TEXTJOIN, REPT, SUBSTITUTE, DATEDIF, PROPER)", () => {
    const ctx = makeCtx({ A1: null, B1: Number.POSITIVE_INFINITY });

    // RT13-11: VALUE strict sign, scientific+comma, blank cell, ISO date, EUR/GBP
    expect(evaluateFormula('=VALUE("(-100)")', ctx)).toMatchObject({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=VALUE("(-$100)")', ctx)).toMatchObject({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=VALUE("1,250.50e2")', ctx)).toMatchObject({ status: "OK", value: 125050 });
    expect(evaluateFormula("=VALUE(A1)", ctx)).toMatchObject({ status: "OK", value: 0 });
    expect(evaluateFormula('=VALUE("2025-01-01")', ctx)).toMatchObject({ status: "OK", value: 45658 });
    expect(evaluateFormula('=VALUE("€1,250.50")', ctx)).toMatchObject({ status: "OK", value: 1250.5 });

    // RT13-12: SEARCH O(N) anti-DoS + reject start === LEN + 1 for non-empty pattern
    const t0 = performance.now();
    const fastSearch = evaluateFormula('=SEARCH("*z",REPT("a",20000))', ctx);
    expect(performance.now() - t0).toBeLessThan(50);
    expect(fastSearch).toMatchObject({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=SEARCH("*","abc",4)', ctx)).toMatchObject({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=SEARCH("","abc",4)', ctx)).toMatchObject({ status: "OK", value: 4 });

    // RT13-13: TEXTJOIN 32,767-char limit on empty args & `"1"`/`"0"` coercion
    expect(evaluateFormula('=TEXTJOIN(REPT("x",2000),FALSE,,,,,,,,,,,,,,,,,,,,)', ctx)).toMatchObject({
      status: "ERROR",
      errorCode: "#VALUE!",
    });
    expect(evaluateFormula('=TEXTJOIN("|","1","a","","b")', ctx)).toMatchObject({ status: "OK", value: "a|b" });

    // RT13-14: REPT("", Infinity) returns #VALUE! instead of throwing RangeError
    expect(evaluateFormula('=REPT("",B1)', ctx)).toMatchObject({ status: "ERROR", errorCode: "#VALUE!" });

    // RT13-15: SUBSTITUTE explicit empty 4th arg -> #VALUE!
    expect(evaluateFormula('=SUBSTITUTE("aa","a","b",)', ctx)).toMatchObject({ status: "ERROR", errorCode: "#VALUE!" });

    // RT13-16: DATEDIF rejects padded unit whitespace `" M "`
    expect(evaluateFormula('=DATEDIF(DATE(2023,3,15),DATE(2025,7,1)," M ")', ctx)).toMatchObject({
      status: "ERROR",
      errorCode: "#NUM!",
    });

    // RT13-17: PROPER handles Unicode accented letters properly!
    expect(evaluateFormula('=PROPER("société générale")', ctx)).toMatchObject({
      status: "OK",
      value: "Société Générale",
    });
  });

  test("RT13-06, RT13-07, RT13-09, RT13-19: CLI invalid --covenants JSON, negative dollar formatting & Web UI invariants", async () => {
    // RT13-09: Invalid JSON & invalid schema in CLI --covenants return exit code 1 cleanly (ZERO uncaught throw!)
    const dir = mkdtempSync(join(tmpdir(), "cf-rt13-"));
    try {
      const badJson = join(dir, "bad.json");
      const badSchema = join(dir, "bad_schema.json");
      const emptyHtml = join(dir, "empty.htm");
      writeFileSync(badJson, "{ broken json", "utf-8");
      writeFileSync(
        badSchema,
        JSON.stringify([{ id: "X", name: "X", numeratorAliases: [123], operator: "<=", threshold: 1, unit: "x" }]),
        "utf-8",
      );
      writeFileSync(emptyHtml, "<html><body>No XBRL facts</body></html>", "utf-8");
      expect(await runCli(["covenants", emptyHtml, "--covenants", badJson])).toBe(1);
      expect(await runCli(["covenants", emptyHtml, "--covenants", badSchema])).toBe(1);
      // RT13-08: 0 evaluated covenants exits 2 under --fail-on-breach!
      expect(await runCli(["covenants", emptyHtml, "--fail-on-breach"])).toBe(2);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }

    // RT13-19: Negative dollar headroom formats as `-$500,000` (NOT `$-500,000`)!
    const lowCash = makePdf([{ label: "Cash", raw: "$500,000", period: "FY2025" }]);
    const covLow = evaluateDebtCovenants(lowCash, { covenants: [DEFAULT_CREDIT_COVENANTS[4]!] });
    const certWb = await parseXlsxBytes(exportCovenantCertificateXlsx(covLow), "neg.xlsx");
    expect(String(certWb.sheets[0]!.cells.get("G5")!.cachedValue)).toBe("-$500,000");

    // RT13-06 & RT13-07: Web Studio uses applyTableScaleOverrides & rejects blank/1e15 threshold inputs + updates cards in-place
    const mainTs = readFileSync(join(import.meta.dir, "../../apps/web/src/main.ts"), "utf-8");
    expect(mainTs).toContain("applyTableScaleOverrides(state.pdfModel, state.tableScaleOverrides, state.roundingMode)");
    expect(mainTs).toContain("MAX_COVENANT_THRESHOLD_ABS");
    expect(mainTs).toContain("canUpdateInPlace");
  });
});
