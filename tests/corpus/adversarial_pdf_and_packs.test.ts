/**
 * Adversarial Real `pdf-lib` + `pdfjs-dist` Corpus & All 4 Real Binary Commercial Deal Packs!
 *
 * Verifies:
 *  1. Split kerning tokens (`$` + `(` + `1,240` + `)`) reconstructed cleanly
 *  2. Rotated page (`/Rotate 90`) normalized to canonical top-left bboxes
 *  3. Elevated superscript footnote (`$1,240` + elevated small `3`) excluded (NOT `12,403`!)
 *  4. Vector `getOperatorList()` single underline (subtotal) vs double underline (grand total)
 *  5. Scanned / blank-text PDF hard gate (`isScannedOrLowText === true`, NEVER passes silently!)
 *  6. Mid-table row unit override (`($ in millions)` banner + `Diluted EPS $2.45` -> `$2.45`!)
 *  7. All 4 real commercial deal packs (Meridian, Northstar 10-Q, Apex EU IFRS, Vanguard Q4 vs Q3 Rollover)
 *     + real `exportTickmarkedPdf` valid multi-page annotated PDF output!
 */

import { describe, expect, test } from "bun:test";
import { PDFDocument, StandardFonts, degrees } from "pdf-lib";
import * as pdfjsLegacy from "pdfjs-dist/legacy/build/pdf.mjs";
import {
  computeRolloverDiff,
  numberToMicro,
  runCrossfootAudit,
} from "../../packages/core/src/index.ts";
import { parseXlsxBytes } from "../../packages/xlsx/src/index.ts";
import {
  exportTickmarkedPdf,
  extractPdfFinancials,
  generateSamplePackBinary,
  type PdfJsModuleLike,
} from "../../packages/pdf/src/index.ts";

const pdfjs = pdfjsLegacy as unknown as PdfJsModuleLike;

describe("Crossfoot PDF Spatial Engine — Adversarial pdf-lib Corpus & 4 Commercial Packs", () => {
  test("Adversarial PDF #1–#4: split kerning, elevated superscript, vector single/double underline & mid-table EPS override", async () => {
    const pdf = await PDFDocument.create();
    const font = await pdf.embedFont(StandardFonts.Helvetica);
    const bold = await pdf.embedFont(StandardFonts.HelveticaBold);
    const p1 = pdf.addPage([612, 792]);

    p1.drawText("Adversarial Income Summary", { x: 48, y: 740, size: 13, font: bold });
    p1.drawText("($ in millions)", { x: 48, y: 720, size: 9.5, font });
    p1.drawText("Metric", { x: 48, y: 694, size: 10, font: bold });
    p1.drawText("FY2025", { x: 380, y: 694, size: 10, font: bold });

    // Split kerning tokens: `$` + `(` + `1,240` + `)` drawn separately!
    p1.drawText("Restructuring Charge", { x: 48, y: 666, size: 10, font });
    p1.drawText("$", { x: 380, y: 666, size: 10, font });
    p1.drawText("(", { x: 386, y: 666, size: 10, font });
    p1.drawText("1,240", { x: 390, y: 666, size: 10, font });
    p1.drawText(")", { x: 416, y: 666, size: 10, font });

    // Elevated superscript `3` right next to `$500`!
    p1.drawText("Inventory Reserve", { x: 48, y: 642, size: 10, font });
    p1.drawText("$500", { x: 380, y: 642, size: 10, font });
    p1.drawText("3", { x: 403, y: 646.5, size: 6.5, font });

    // Subtotal with single vector underline
    p1.drawText("Subtotal Adjustments", { x: 48, y: 616, size: 10, font: bold });
    p1.drawText("($740)", { x: 380, y: 616, size: 10, font: bold });
    p1.drawLine({ start: { x: 375, y: 610 }, end: { x: 440, y: 610 }, thickness: 0.8 });

    // Grand total with DOUBLE vector underline!
    p1.drawText("Total Net Impact", { x: 48, y: 590, size: 10, font: bold });
    p1.drawText("($740)", { x: 380, y: 590, size: 10, font: bold });
    p1.drawLine({ start: { x: 375, y: 584 }, end: { x: 440, y: 584 }, thickness: 0.8 });
    p1.drawLine({ start: { x: 375, y: 581 }, end: { x: 440, y: 581 }, thickness: 0.8 });

    // Mid-table row scale override: Diluted EPS MUST NOT be multiplied by 1,000,000!
    p1.drawText("Diluted EPS (per share)", { x: 48, y: 556, size: 10, font });
    p1.drawText("$2.45", { x: 380, y: 556, size: 10, font });

    const bytes = new Uint8Array(await pdf.save());
    const extracted = await extractPdfFinancials(bytes, pdfjs, { fileName: "adversarial.pdf" });

    expect(extracted.isScannedOrLowText).toBe(false);
    const restr = extracted.allNumericCells.find((c) => c.rowLabel.includes("Restructuring"))!;
    expect(restr.parsed.valueMicro).toBe(numberToMicro(-1_240_000_000));

    const inv = extracted.allNumericCells.find((c) => c.rowLabel.includes("Inventory"))!;
    expect(inv.parsed.valueMicro).toBe(numberToMicro(500_000_000)); // NOT 5,003M!

    const sub = extracted.allNumericCells.find((c) => c.rowLabel.includes("Subtotal"))!;
    expect(sub.underlineKind).toBe("single");
    expect(sub.isSubtotal).toBe(true);

    const tot = extracted.allNumericCells.find((c) => c.rowLabel.includes("Total Net"))!;
    expect(tot.underlineKind).toBe("double");
    expect(tot.isTotal).toBe(true);

    const eps = extracted.allNumericCells.find((c) => c.rowLabel.includes("Diluted EPS"))!;
    expect(eps.parsed.valueMicro).toBe(numberToMicro(2.45));
    expect(eps.scaleSource).toBe("row_override");
  });

  test("Adversarial PDF #5 & #6: /Rotate 90 page & Scanned/Blank-Text Hard Gate", async () => {
    // /Rotate 90 page
    const rotPdf = await PDFDocument.create();
    const font = await rotPdf.embedFont(StandardFonts.Helvetica);
    const rp = rotPdf.addPage([612, 792]);
    rp.setRotation(degrees(90));
    rp.drawText("Total Revenue", { x: 100, y: 500, size: 11, font });
    rp.drawText("$9,500", { x: 300, y: 500, size: 11, font });
    const rotBytes = new Uint8Array(await rotPdf.save());
    const rotEx = await extractPdfFinancials(rotBytes, pdfjs, { fileName: "rotated.pdf" });
    expect(rotEx.isScannedOrLowText).toBe(false);
    expect(rotEx.allNumericCells.length).toBeGreaterThanOrEqual(1);
    const b = rotEx.allNumericCells[0]!.bbox;
    expect(b.pageWidth).toBe(792); // Swapped canonical dimensions!
    expect(b.x).toBeGreaterThanOrEqual(0);
    expect(b.y).toBeGreaterThanOrEqual(0);

    // Scanned / Blank-text PDF -> MUST trip hard gate!
    const scanPdf = await PDFDocument.create();
    scanPdf.addPage([612, 792]); // Zero text items!
    const scanBytes = new Uint8Array(await scanPdf.save());
    const scanEx = await extractPdfFinancials(scanBytes, pdfjs, { fileName: "scanned.pdf" });
    expect(scanEx.isScannedOrLowText).toBe(true);
    expect(scanEx.scannedPages).toEqual([1]);
  });

  test("All 4 Real Commercial Binary Packs catch every planted financial trap & export valid tickmarked PDF", async () => {
    // 1. Meridian Board Pack
    const p1 = await generateSamplePackBinary("meridian-board-pack");
    const pdf1 = await extractPdfFinancials(p1.pdfBytes, pdfjs, { fileName: p1.pdfFileName, locale: p1.locale });
    const xls1 = await parseXlsxBytes(p1.xlsxBytes, p1.xlsxFileName);
    const rep1 = runCrossfootAudit(pdf1, xls1);

    expect(rep1.tieOuts.some((t) => t.label.includes("ARR") && t.classification === "MATERIAL_BREAK")).toBe(true);
    expect(rep1.tieOuts.some((t) => t.label.includes("Gross Margin") && t.classification === "ROUNDING_PLAUSIBLE")).toBe(true);
    expect(rep1.tieOuts.some((t) => t.label.includes("NRR") && t.classification === "MATERIAL_BREAK")).toBe(true);
    expect(rep1.tieOuts.some((t) => t.label.includes("Cash") && t.classification === "UNIT_SCALE_FLIP")).toBe(true);
    expect(rep1.footingChecks.some((f) => f.kind === "VERTICAL_FOOTING" && f.severity === "RED")).toBe(true);
    expect(rep1.xlsxFindings.some((x) => x.kind === "SKIPPED_TRAILING_ROW")).toBe(true);
    expect(rep1.xlsxFindings.some((x) => x.kind === "HARDCODED_OVERRIDE")).toBe(true);

    // Export tickmarked PDF via pdf-lib -> must load cleanly & contain appended Executive Exception Memo page!
    const tickBytes = await exportTickmarkedPdf(p1.pdfBytes, rep1);
    const reloaded = await PDFDocument.load(tickBytes);
    expect(reloaded.getPageCount()).toBeGreaterThan(pdf1.pageCount);

    // 2. Northstar Q3 10-Q
    const p2 = await generateSamplePackBinary("northstar-10q");
    const pdf2 = await extractPdfFinancials(p2.pdfBytes, pdfjs, { fileName: p2.pdfFileName });
    const xls2 = await parseXlsxBytes(p2.xlsxBytes, p2.xlsxFileName);
    const rep2 = runCrossfootAudit(pdf2, xls2);

    expect(rep2.footingChecks.some((f) => f.kind === "BALANCE_SHEET_IDENTITY" && f.severity === "RED")).toBe(true);
    expect(rep2.tieOuts.some((t) => t.label === "Inventory" && t.classification === "EXACT_MATCH")).toBe(true);
    expect(rep2.xlsxFindings.some((x) => x.kind === "DOUBLE_COUNTED_SUBTOTAL")).toBe(true);
    expect(rep2.xlsxFindings.some((x) => x.kind === "STALE_CACHED_VALUE")).toBe(true);

    // 3. Apex EU IFRS
    const p3 = await generateSamplePackBinary("apex-ifrs-eu");
    const pdf3 = await extractPdfFinancials(p3.pdfBytes, pdfjs, { fileName: p3.pdfFileName, locale: "AUTO" });
    expect(pdf3.detectedLocale).toBe("EU");
    const xls3 = await parseXlsxBytes(p3.xlsxBytes, p3.xlsxFileName);
    const rep3 = runCrossfootAudit(pdf3, xls3);
    expect(rep3.tieOuts.some((t) => t.label.includes("Capital Expenditures") && t.classification === "SIGN_FLIP")).toBe(true);
    expect(rep3.tieOuts.some((t) => t.label.includes("EBITDA Margin") && t.classification === "ROUNDING_PLAUSIBLE")).toBe(true);

    // 4. Vanguard Q4 vs Prior Q3 Rollover Diff
    const p4 = await generateSamplePackBinary("vanguard-rollover");
    const curRep = runCrossfootAudit(
      await extractPdfFinancials(p4.pdfBytes, pdfjs, { fileName: p4.pdfFileName }),
      await parseXlsxBytes(p4.xlsxBytes, p4.xlsxFileName),
    );
    const priorRep = runCrossfootAudit(
      await extractPdfFinancials(p4.priorPdfBytes!, pdfjs, { fileName: "Vanguard_Q3.pdf" }),
      await parseXlsxBytes(p4.priorXlsxBytes!, "Vanguard_Q3.xlsx"),
    );
    const rollover = computeRolloverDiff(priorRep, curRep);
    expect(rollover.items.some((i) => i.kind === "PRIOR_RESTATED")).toBe(true);
    expect(rollover.items.some((i) => i.kind === "PERSISTENT_OVERRIDE")).toBe(true);
  }, 30_000);
});
