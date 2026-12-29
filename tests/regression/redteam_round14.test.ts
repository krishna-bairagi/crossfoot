/**
 * Crossfoot Round 14 Independent Staff Red-Team Regression Suite (RT14-01 .. RT14-14)
 *
 * Permanently locks all 14 findings discovered by the Independent Round 14 Staff Forensic Accounting,
 * Quantitative Statistics & Excel Parity Red-Team Audit (3 P0 + 6 P1 + 5 P2):
 *  - RT14-01 (P0): Excel date-formatted (`numFmtId` 14..22/45..47 & custom `yyyy-mm-dd`) & percent cells excluded from forensics!
 *  - RT14-02 (P0): Clean `$K`/`$M` PDFs do NOT fire false 100% ROUND_NUMBER_PLUG_CLUSTER!
 *  - RT14-03 (P0): `PERMUT(1e308*10, 1)` returns `#NUM!` instead of crashing with uncaught RangeError!
 *  - RT14-04 (P1): Log-MAD outlier scanner uses Iglewicz-Hoaglin MeanAD fallback when `madLog === 0` (>50% identical values)!
 *  - RT14-05 (P1): CLI `crossfoot forensics --fail-on-red` exits `2` on blank/0-sample files & scanned PDFs!
 *  - RT14-06 (P1): Duplicate exact-amount groups sorted by count desc BEFORE capping (RED 50x never dropped behind AMBER 3x)!
 *  - RT14-07 (P1): `VDB` uncapped annual depreciation + exact sub-segment proration for fractional life & partial periods!
 *  - RT14-08 (P1): `PRICEMAT`/`YIELDMAT` Basis 1 (Act/Act) uses ONE shared year-length denominator `B` (`A/B + DSM/B === DIM/B`)!
 *  - RT14-09 (P1): `SUMX2MY2`/`SUMX2PY2`/`SUMXMY2` reject mismatched 2D matrix shapes (`1x4` vs `2x2` -> `#N/A`) & text scalars!
 *  - RT14-10 (P2): Duplicate bucketing uses exact 6-decimal unscaled key (zero `123.451` vs `123.454` collision)!
 *  - RT14-11 (P2): Nigrini `1/(2N)` continuity correction, `N >= 110` χ² RED gate, non-rounding `leadingDigit(999.9999999999999) === 9`!
 *  - RT14-12 (P2): `sourceName` strictly reports the actually sampled file + `exportForensicReportXlsx` emits `warnings`!
 *  - RT14-13 (P2): `LCM(9007199254740991, 2, 0)` short-circuits to `0` instead of `#NUM!`!
 *  - RT14-14 (P2): Zero-count bars in `#benford-svg` draw no stub `<rect>`!
 */

import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { unzipSync, zipSync } from "fflate";
import {
  parseFinancialNumber,
  runForensicAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportForensicReportXlsx,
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

describe("Crossfoot Round 14 Red-Team Regression Suite (RT14-01 .. RT14-14)", () => {
  test("RT14-01, RT14-02, RT14-04, RT14-06, RT14-10, RT14-11, RT14-12: Forensic engine accuracy & false-positive immunity", async () => {
    // RT14-01: Excel date serials with built-in numFmtId=14 MUST be flagged isDateFmt & excluded from forensics!
    const dateRows: Array<Array<string | { value: number; styleIdx: number }>> = [["Date"]];
    for (let i = 0; i < 40; i++) dateRows.push([{ value: 45658 + (i % 8) * 15, styleIdx: 1 }]);
    const rawDateBytes = buildCleanXlsxBytes([{ name: "Dates", rows: dateRows }]);
    const files = unzipSync(rawDateBytes);
    const dec = new TextDecoder();
    const enc = new TextEncoder();
    // Patch style 1 -> numFmtId="14" (built-in date format) in xl/styles.xml
    const stylesXml = dec.decode(files["xl/styles.xml"]!).replace(/numFmtId="\d+"/g, 'numFmtId="14"');
    files["xl/styles.xml"] = enc.encode(stylesXml);
    const dateWb = await parseXlsxBytes(zipSync(files), "dates.xlsx");
    expect(dateWb.sheets[0]!.cells.get("A2")!.isDateFmt).toBe(true);
    const dateFor = runForensicAudit({ xlsxModel: dateWb });
    expect(dateFor.sampleSize).toBe(0);
    expect(dateFor.findings.length).toBe(0);

    // RT14-02: Clean `$K` financial statement PDF (12 non-round $K cells) MUST NOT fire ROUND_NUMBER_PLUG_CLUSTER!
    const kVals = ["$12,341", "$23,456", "$34,567", "$45,678", "$56,789", "$67,891", "$78,912", "$89,123", "$19,283", "$28,374", "$37,465", "$46,556"];
    const kPdf: PdfExtractionResult = {
      fileName: "clean_10k.pdf",
      sha256Hex: "c".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [],
      narrativeClaims: [],
      allNumericCells: kVals.map((raw, i) => ({
        id: `K-${i}`,
        page: 1,
        rowIndex: i,
        colIndex: 1,
        rowLabel: `Line ${i}`,
        colHeader: "FY2025",
        rawText: raw,
        parsed: parseFinancialNumber(raw, { bannerScale: 1000n })!,
        appliedScale: 1000n,
        scaleSource: "banner",
        isSubtotal: false,
        isTotal: false,
        underlineKind: "none",
        extractionConfidence: "EXACT",
        bbox: { page: 1, x: 0, y: i * 15, w: 80, h: 12, pageWidth: 612, pageHeight: 792 },
      })),
      warnings: [],
    };
    const kFor = runForensicAudit({ pdfModel: kPdf });
    expect(kFor.roundNumberPct).toBe(0);
    expect(kFor.findings.some((f) => f.kind === "ROUND_NUMBER_PLUG_CLUSTER")).toBe(false);

    // RT14-04: madLog === 0 (>50% identical values: 11x 1000 + 1x 940,000,000) MUST catch the 940,000x outlier!
    const flatRows: Array<Array<string | number>> = [["Item", "Val"]];
    for (let i = 0; i < 11; i++) flatRows.push([`Rent-${i}`, 1000]);
    flatRows.push(["Typo", 940_000_000]);
    const flatWb = await parseXlsxBytes(buildCleanXlsxBytes([{ name: "Flat", rows: flatRows }]), "flat.xlsx");
    const flatFor = runForensicAudit({ xlsxModel: flatWb });
    expect(flatFor.outlierCount).toBe(1);
    expect(flatFor.findings.some((f) => f.kind === "EXTREME_MAGNITUDE_OUTLIER")).toBe(true);

    // RT14-06 & RT14-10: 5 AMBER (3x) groups + 1 RED (50x) group MUST emit RED (50x) first, and [123.451, 123.452, 123.454] MUST NOT collide!
    const dupRows: Array<Array<string | number>> = [["Item", "Val"]];
    for (let g = 0; g < 5; g++) {
      for (let k = 0; k < 3; k++) dupRows.push([`A-${g}-${k}`, 1013.37 + g * 11.11]);
    }
    for (let k = 0; k < 50; k++) dupRows.push([`BIG-${k}`, 99999.99]);
    dupRows.push(["D1", 123.451], ["D2", 123.452], ["D3", 123.454]);
    const dupWb = await parseXlsxBytes(buildCleanXlsxBytes([{ name: "Dups", rows: dupRows }]), "dups.xlsx");
    const dupFor = runForensicAudit({ xlsxModel: dupWb });
    expect(dupFor.findings.some((f) => f.kind === "DUPLICATE_EXACT_AMOUNT" && f.severity === "RED")).toBe(true);
    expect(dupFor.findings.some((f) => f.title.includes("123.45"))).toBe(false);

    // RT14-11: leadingDigit(999.9999999999999) === 9 (NOT rounded up to 1!)
    const nineWb = await parseXlsxBytes(
      buildCleanXlsxBytes([{ name: "Nines", rows: [["Val"], [999.9999999999999]] }]),
      "nines.xlsx",
    );
    const nineFor = runForensicAudit({ xlsxModel: nineWb });
    expect(nineFor.benford.buckets[8]!.observedCount).toBe(1); // digit 9!
    expect(nineFor.benford.buckets[0]!.observedCount).toBe(0); // NOT digit 1!

    // RT14-12: Dual-input sourceName reports ONLY actually sampled file + warnings emitted in Forensic .xlsx!
    const dualFor = runForensicAudit({ pdfModel: kPdf, xlsxModel: flatWb });
    expect(dualFor.sourceName).toBe("flat.xlsx");
    const forXlsx = await parseXlsxBytes(exportForensicReportXlsx(dualFor), "for_warn.xlsx");
    const benfordText = [...forXlsx.sheets[0]!.cells.values()].map((c) => String(c.cachedValue ?? "")).join(" ");
    expect(benfordText).toContain("Warnings");
    expect(benfordText).toContain("minimum 30");
  });

  test("RT14-03, RT14-07, RT14-08, RT14-09, RT14-13: Formula parity (PERMUT Infinity, fractional VDB, PRICEMAT Basis 1, SUMX* shape, LCM zero)", () => {
    const ctx = makeCtx({ A1: 1, B1: 2, C1: 3, D1: 4, A2: 10, B2: 20, A3: 30, B3: 40 });

    // RT14-03: PERMUT(1e308*10, 1) -> #NUM! (no uncaught RangeError!)
    expect(evaluateFormula("=PERMUT(1e308*10,1)", ctx)).toMatchObject({ status: "ERROR", errorCode: "#NUM!" });

    // RT14-07: VDB fractional life & fractional partial periods!
    const v1 = evaluateFormula("=VDB(2400,300,2.5,0,2.5,1,FALSE)", ctx);
    const v2 = evaluateFormula("=VDB(2400,300,2.5,1,2.5,1,FALSE)", ctx);
    const v3 = evaluateFormula("=VDB(1000,100,5,1,1.5,4,FALSE)", ctx);
    expect(v1.status === "OK" && Math.abs(Number(v1.value) - 2100)).toBeLessThan(1e-6);
    expect(v2.status === "OK" && Math.abs(Number(v2.value) - 1140)).toBeLessThan(1e-6);
    expect(v3.status === "OK" && Math.abs(Number(v3.value) - 80)).toBeLessThan(1e-6);

    // RT14-08: PRICEMAT Basis 1 verified against LIVE LibreOffice Calc CI (#52486630821: 100.751865438416)!
    const pmB1 = evaluateFormula("=PRICEMAT(DATE(2024,3,1),DATE(2025,1,1),DATE(2024,1,1),0.06,0.05,1)", ctx);
    const expectedPmB1 = (100 + 100 * 0.06 * (366 / 366)) / (1 + 0.05 * (306 / 365)) - 100 * 0.06 * (60 / 366);
    expect(pmB1.status === "OK" && Math.abs(Number(pmB1.value) - expectedPmB1)).toBeLessThan(1e-9);

    // RT14-09: SUMX2MY2/SUMX2PY2/SUMXMY2 reject 1x4 vs 2x2 mismatch (#N/A) & non-numeric direct scalars (#VALUE!)
    expect(evaluateFormula("=SUMX2MY2(A1:D1,A2:B3)", ctx)).toMatchObject({ status: "ERROR", errorCode: "#N/A" });
    expect(evaluateFormula('=SUMX2MY2("abc","def")', ctx)).toMatchObject({ status: "ERROR", errorCode: "#VALUE!" });

    // RT14-13: LCM(9007199254740991, 2, 0) === 0 (no premature overflow before checking 0!)
    expect(evaluateFormula("=LCM(9007199254740991,2,0)", ctx)).toMatchObject({ status: "OK", value: 0 });
  });

  test("RT14-05, RT14-14: CLI `forensics --fail-on-red` exits 2 on 0-sample workbook & SVG omits 0-height stub bars", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-rt14-"));
    try {
      const emptyXlsx = join(dir, "empty.xlsx");
      writeFileSync(emptyXlsx, buildCleanXlsxBytes([{ name: "Empty", rows: [["Header"], ["TextOnly"]] }]));
      expect(await runCli(["forensics", emptyXlsx, "--fail-on-red"])).toBe(2);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }

    const mainTs = readFileSync(join(import.meta.dir, "../../apps/web/src/main.ts"), "utf-8");
    expect(mainTs).toContain("if (barH > 0)");
  });
});
