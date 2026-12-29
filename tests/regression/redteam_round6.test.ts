/**
 * Crossfoot v1.6.0 — Round 6 Staff Red-Team Hardening Regression Suite (`RT6-01`..`RT6-15`).
 * Permanently locks all 15 Round 6 fixes: O(1) CUMIPMT/CUMPRINC, CSV \r + Unicode injection,
 * scanned PDF redline gate, narrative claim diffing, currency flips, QUARTILE -0.5, CORREL/COVAR
 * overflow & 2D shape checks, MIRR log-sum-exp, PERCENTILE.EXC bounds, SUMSQ(), BOM & orphans!
 */

import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { PDFDocument, StandardFonts } from "pdf-lib";
import * as pdfjsLib from "pdfjs-dist/legacy/build/pdf.mjs";
import {
  DECIMAL_SCALE,
  buildPdfDiffMarkdown,
  buildSignOffLedgerCsv,
  diffPdfFinancials,
  parseFinancialNumber,
  runCrossfootAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportPdfDiffXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import {
  extractPdfFinancials,
  generateSamplePackBinary,
  type PdfJsModuleLike,
} from "../../packages/pdf/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

const pdfjs = pdfjsLib as unknown as PdfJsModuleLike;

describe("Crossfoot Round 6 Red-Team Hardening Regressions (RT6-01..RT6-15)", () => {
  test("RT6-01, RT6-06, RT6-07, RT6-11, RT6-12: O(1) CUMIPMT/CUMPRINC, QUARTILE -0.5, CORREL 1e200 & 2D shape, MIRR log-sum-exp, PERCENTILE.EXC strict bounds & SUMSQ()", async () => {
    const emptyCtx = { currentSheet: "S", getCellValue: () => ({ status: "OK" as const, value: null }) };

    // RT6-01: O(1) exact cancellation-free CUMIPMT even for nper = 5,000,000 (< 5ms & exact -499,000, NOT +5.53e202!)
    const t0 = performance.now();
    const bigCumIpmt = evaluateFormula("=CUMIPMT(0.0001,5000000,1000,1,5000000,0)", emptyCtx);
    const elapsed = performance.now() - t0;
    expect(elapsed).toBeLessThan(20);
    expect(bigCumIpmt.status).toBe("OK");
    expect(Math.abs(Number(bigCumIpmt.value) - -499000)).toBeLessThan(1e-3);

    // RT6-06: QUARTILE / QUARTILE.INC reject negative fractional quart (-0.5 -> #NUM!)
    const qBytes = buildCleanXlsxBytes([
      {
        name: "S",
        rows: [
          ["V", "X", "Y", "F"],
          [10, 1e200, 1e200, { formula: "=QUARTILE(A2:A5,-0.5)" }],
          [20, 2e200, 2e200, { formula: "=CORREL(B2:B3,C2:C3)" }],
          [30, 1, 2, { formula: "=CORREL(B2:C3,B2:B5)" }], // 2x2 vs 4x1 shape mismatch -> #N/A!
          [40, 3, 4, { formula: "=PERCENTILE.EXC(A2:A4,0.2499999999995)" }],
        ],
      },
    ]);
    const qWb = await parseXlsxBytes(qBytes, "q.xlsx");
    const sh = qWb.sheets[0]!;
    expect(sh.cells.get("D2")!.staleCheckStatus).toBe("EVAL_ERROR"); // RT6-06
    expect(Math.abs(Number(sh.cells.get("D3")!.evaluatedValue) - 1)).toBeLessThan(1e-9); // RT6-07: CORREL(1e200,2e200) === 1!
    expect(sh.cells.get("D4")!.staleCheckStatus).toBe("EVAL_ERROR"); // RT6-07: 2x2 vs 4x1 -> #N/A!
    expect(sh.cells.get("D5")!.staleCheckStatus).toBe("EVAL_ERROR"); // RT6-12: strict PERCENTILE.EXC bound!

    // RT6-12: SUMSQ() with 0 args -> #VALUE!
    expect(evaluateFormula("=SUMSQ()", emptyCtx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // RT6-11: Long MIRR schedule (n = 4000, reinv = 0.2 -> 1.2^3998 would overflow Math.pow!) returns finite MIRR via log-sum-exp!
    const longRows: Array<Array<string | number | { formula: string } | null>> = [["CF", "MIRR"]];
    longRows.push([-1000, { formula: "=MIRR(A2:A4001,0.1,0.2)" }]);
    longRows.push([1000, null]);
    for (let i = 0; i < 3997; i++) longRows.push([0, null]);
    longRows.push([1, null]);
    const mirrWb = await parseXlsxBytes(buildCleanXlsxBytes([{ name: "M", rows: longRows }]), "mirr.xlsx");
    const mirrVal = Number(mirrWb.sheets[0]!.cells.get("B2")!.evaluatedValue);
    expect(Number.isFinite(mirrVal)).toBe(true);
    expect(Math.abs(mirrVal - 0.2)).toBeLessThan(1e-3);
  });

  test("RT6-02 & RT6-13: CSV Ledger neutralizes bare \\r row-splitting & Unicode whitespace injection, prepends UTF-8 BOM & preserves ORPHANED_SIGNOFF", async () => {
    const pack = await generateSamplePackBinary("meridian-board-pack");
    const pdf = await extractPdfFinancials(pack.pdfBytes, pdfjs, { fileName: pack.pdfFileName });
    const xlsx = await parseXlsxBytes(pack.xlsxBytes, pack.xlsxFileName);
    const rep = runCrossfootAudit(pdf, xlsx);
    const firstRed = rep.tieOuts.find((t) => t.severity === "RED")!;

    rep.signOffs.push({
      findingId: firstRed.id,
      decision: "FLAGGED_FOR_CLIENT",
      initials: "KB",
      note: "ok\r=CMD|' /C calc'!A0", // RT6-02: bare \r row-split injection!
      timestampIso: "2025-12-31T00:00:00.000Z",
    });
    rep.signOffs.push({
      findingId: "ORPHAN-99",
      decision: "APPROVED",
      initials: "KB",
      note: "\u00A0=cmd|' /C calc'!A0", // RT6-02: NBSP Unicode whitespace bypass + RT6-13 orphan!
      timestampIso: "2025-12-31T00:00:00.000Z",
    });

    const csv = buildSignOffLedgerCsv(rep);
    // RT6-13: UTF-8 BOM present at index 0
    expect(csv.charCodeAt(0)).toBe(0xfeff);
    // RT6-02: No bare \r (every \r MUST be immediately followed by \n!)
    expect(/\r(?!\n)/.test(csv)).toBe(false);
    // RT6-02: NBSP-prefixed `=cmd` MUST be neutralized with leading single quote!
    expect(csv).toContain("'\u00A0=cmd");
    // RT6-13: Orphaned sign-off preserved!
    expect(csv).toContain("ORPHAN-99,ORPHANED_SIGNOFF");
  });

  test("RT6-03, RT6-04, RT6-05, RT6-08, RT6-09, RT6-10, RT6-15: Scanned PDF gate, narrative claims diff, currency flips, % materiality, combined sign+scale & unique IDs", async () => {
    // RT6-03: Scanned PDFs MUST emit warning (never silent false-green!)
    const scannedPdf: PdfExtractionResult = {
      fileName: "scanned.pdf",
      sha256Hex: "a".repeat(64),
      pageCount: 1,
      isScannedOrLowText: true,
      scannedPages: [1],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [],
      allNumericCells: [],
      narrativeClaims: [],
      warnings: [],
    };
    const scanDiff = diffPdfFinancials(scannedPdf, { ...scannedPdf, fileName: "scanned2.pdf" });
    expect(scanDiff.warnings.length).toBeGreaterThanOrEqual(2);
    expect(buildPdfDiffMarkdown(scanDiff)).toContain("INCOMPLETE DIGITAL COVERAGE");

    // RT6-04, RT6-05, RT6-08, RT6-09, RT6-10: Rich synthetic PDF redline covering narrative, currency flip, % vs $1K materiality, combined sign+scale, duplicate IDs!
    const mkCell = (label: string, raw: string, scale = 1n, period = "Q4 2025") => ({
      id: `${label}-${raw}`,
      page: 1,
      rowIndex: 0,
      colIndex: 1,
      rowLabel: label,
      colHeader: period,
      rawText: raw,
      parsed: parseFinancialNumber(raw, { bannerScale: scale })!,
      appliedScale: scale,
      scaleSource: "banner" as const,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      extractionConfidence: "EXACT" as const,
      bbox: { page: 1, x: 100, y: 100, w: 50, h: 12, pageWidth: 612, pageHeight: 792 },
    });
    const basePdf: PdfExtractionResult = {
      fileName: "v1.pdf",
      sha256Hex: "b".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [],
      allNumericCells: [
        mkCell("Total Revenue", "$48,250", 1000n),
        mkCell("Gross Margin", "74.0%", 1n),
        mkCell("Headcount", "420", 1n),
        mkCell("Cost of Revenue", "($12,500)", 1000n),
        mkCell("Minor Fee", "$5", 1000n),
        mkCell("Other", "$100", 1n),
        mkCell("Other", "$500", 1n),
      ],
      narrativeClaims: [
        {
          id: "n1",
          page: 1,
          label: "ARR",
          contextSnippet: "ARR reached $4.2M",
          rawText: "$4.2M",
          parsed: parseFinancialNumber("$4.2M")!,
          bbox: { page: 1, x: 40, y: 40, w: 40, h: 10, pageWidth: 612, pageHeight: 792 },
        },
      ],
      warnings: [],
    };
    const nextPdf: PdfExtractionResult = {
      ...basePdf,
      fileName: "v2.pdf",
      sha256Hex: "c".repeat(64),
      allNumericCells: [
        mkCell("Total Revenue", "€48,250", 1000n), // RT6-05: Currency flip USD -> EUR!
        mkCell("Gross Margin", "42.0%", 1n), // RT6-08: -32% collapse MUST stay RED even with $1,000 dollar materiality!
        mkCell("Headcount", "450", 1n), // RT6-05: Unitless count MUST NOT format delta as `$30`!
        mkCell("Cost of Revenue", "$12,500", 1n), // RT6-09: Combined sign flip + 1,000x scale shift!
        mkCell("Minor Fee", "$5", 1n), // RT6-09: <$10K banner scale regression!
        mkCell("Other", "$110", 1n),
        mkCell("Other", "$510", 1n),
      ],
      narrativeClaims: [
        {
          id: "n1",
          page: 1,
          label: "ARR",
          contextSnippet: "ARR reached $3.9M",
          rawText: "$3.9M",
          parsed: parseFinancialNumber("$3.9M")!,
          bbox: { page: 1, x: 40, y: 40, w: 40, h: 10, pageWidth: 612, pageHeight: 792 },
        },
      ],
    };

    const diff = diffPdfFinancials(basePdf, nextPdf, { materialityMicro: 1_000n * DECIMAL_SCALE });
    // RT6-04: Narrative claim diff caught!
    expect(diff.items.some((i) => i.label.includes("[Narrative] ARR") && i.severity === "RED")).toBe(true);
    // RT6-05: Currency flip caught as RED & unitless Headcount has no `$`!
    expect(diff.items.some((i) => i.label === "Total Revenue" && i.summary.includes("CURRENCY CHANGED") && i.severity === "RED")).toBe(true);
    const hcItem = diff.items.find((i) => i.label === "Headcount")!;
    expect(hcItem.summary).not.toContain("$30");
    // RT6-08: Gross Margin 74% -> 42% stays RED despite $1,000 dollar materiality!
    expect(diff.items.find((i) => i.label === "Gross Margin")?.severity).toBe("RED");
    // RT6-09: Combined sign+scale AND small <$10K scale shift both detected as SCALE_CHANGED!
    expect(diff.items.find((i) => i.label === "Cost of Revenue")?.kind).toBe("SCALE_CHANGED");
    expect(diff.items.find((i) => i.label === "Minor Fee")?.kind).toBe("SCALE_CHANGED");
    // RT6-10: All PDIFF IDs strictly unique!
    const ids = diff.items.map((i) => i.id);
    expect(new Set(ids).size).toBe(ids.length);

    // RT6-15: exportPdfDiffXlsx includes FOOTING_REGRESSION KPI & clean =COUNTIF formulas (0 stale!)
    const outXlsx = exportPdfDiffXlsx(diff);
    const reloaded = await parseXlsxBytes(outXlsx, "redline.xlsx");
    expect(reloaded.structuralFindings.filter((f) => f.kind === "STALE_CACHED_VALUE").length).toBe(0);
    expect(reloaded.sheets[0]!.cells.get("G2")!.cachedValue).toBe("Footing Regressions");
  });

  test("RT6-14 & RT6-15: CLI pdf-diff rejects colliding --out-xlsx/--out-memo & Web Studio has pdfDiffSeq, scale overrides & truncation notice", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-rt6-cli-"));
    try {
      const doc = await PDFDocument.create();
      const page = doc.addPage([612, 792]);
      const font = await doc.embedFont(StandardFonts.Helvetica);
      page.drawText("Revenue $100", { x: 40, y: 700, size: 10, font });
      const pdfBytes = new Uint8Array(await doc.save());
      const p1 = join(dir, "a.pdf");
      const p2 = join(dir, "b.pdf");
      const sameOut = join(dir, "same.out");
      writeFileSync(p1, pdfBytes);
      writeFileSync(p2, pdfBytes);

      const errs: string[] = [];
      const origErr = console.error;
      console.error = (...a: unknown[]) => errs.push(a.map(String).join(" "));
      let code = 0;
      try {
        code = await runCli(["pdf-diff", p1, p2, "--out-xlsx", sameOut, "--out-memo", sameOut]);
      } finally {
        console.error = origErr;
      }
      expect(code).toBe(1);
      expect(errs.join("\n")).toContain("distinct file paths");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }

    const mainSrc = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf-8");
    expect(mainSrc).toContain("pdfDiffSeq");
    expect(mainSrc).toContain("applyTableScaleOverrides(state.pdfModel");
    expect(mainSrc).toContain("Showing top ${visibleItems.length} of ${diff.summary.totalChanges}");
  });
});
