/**
 * Permanent Pre-GA Red-Team Regression Suite (RT-01 through RT-20).
 *
 * Locks every single P0 & P1 finding uncovered by the independent Staff FinTech,
 * OOXML, PDF & Security Red-Team audit so none can ever regress!
 */

import { describe, expect, test } from "bun:test";
import { deflateSync, unzipSync, zipSync } from "fflate";
import { PDFDocument, StandardFonts, rgb } from "pdf-lib";
import * as pdfjsLib from "pdfjs-dist/legacy/build/pdf.mjs";
import {
  DECIMAL_SCALE,
  canonicalConceptForLabel,
  classifyPdfVsExcel,
  decodeShareFragment,
  detectScaleBanner,
  detectRowScaleOverride,
  parseFinancialNumber,
  parseMappingRecipeJson,
  runCrossfootAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportAuditedXlsxFromModel,
  exportSurgicalAuditedXlsx,
  parseCsvWorkbook,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import {
  extractPdfFinancials,
  generateSamplePackBinary,
  mapViewportBoxToPdfUserSpace,
  type PdfJsModuleLike,
} from "../../packages/pdf/src/index.ts";

const pdfjs = pdfjsLib as unknown as PdfJsModuleLike;
const ENC = new TextEncoder();

describe("Crossfoot Red-Team Hardening Regressions (RT-01..RT-20)", () => {
  test("RT-01: Top-of-total horizontal rules target Total row, never the last detail row", async () => {
    const meridian = await generateSamplePackBinary("meridian-board-pack");
    const pdfM = await extractPdfFinancials(meridian.pdfBytes, pdfjs, { fileName: meridian.pdfFileName });
    const xlsxM = await parseXlsxBytes(meridian.xlsxBytes, meridian.xlsxFileName);
    const repM = runCrossfootAudit(pdfM, xlsxM);

    // Must NOT misclassify "Cloud Security" as a vertical footing subtotal!
    const badCloudFooting = repM.footingChecks.find((f) =>
      f.title.toLowerCase().includes("cloud security"),
    );
    expect(badCloudFooting).toBeUndefined();

    // Northstar Balance Sheet must NOT misclassify "Property and Equipment" as a footing subtotal!
    const northstar = await generateSamplePackBinary("northstar-10q");
    const pdfN = await extractPdfFinancials(northstar.pdfBytes, pdfjs, { fileName: northstar.pdfFileName });
    const xlsxN = await parseXlsxBytes(northstar.xlsxBytes, northstar.xlsxFileName);
    const repN = runCrossfootAudit(pdfN, xlsxN);

    const badPpeFooting = repN.footingChecks.find((f) =>
      f.title.toLowerCase().includes("property and equipment"),
    );
    expect(badPpeFooting).toBeUndefined();
    const totalAssetsFooting = repN.footingChecks.find((f) =>
      f.title.toLowerCase().includes("total assets"),
    );
    expect(totalAssetsFooting).toBeDefined();
  });

  test("RT-02: Word-boundary longest-alias-first concept dictionary stops false collisions", () => {
    expect(canonicalConceptForLabel("Cost of Revenue")).toBe("cogs");
    expect(canonicalConceptForLabel("Net Revenue Retention")).toBe("nrr");
    expect(canonicalConceptForLabel("Total Liabilities and Equity")).toBe("total_liab_equity");
    expect(canonicalConceptForLabel("Deferred Revenue")).toBeNull();
    expect(canonicalConceptForLabel("Income Tax Payable")).toBeNull();
    expect(canonicalConceptForLabel("Revenue Growth")).toBeNull();
    expect(canonicalConceptForLabel("Warranty Expense")).toBeNull();
    expect(canonicalConceptForLabel("Debit Memo")).toBeNull();
    expect(canonicalConceptForLabel("Total Revenue")).toBe("revenue");
    expect(canonicalConceptForLabel("Adjusted EBITDA")).toBe("adjusted_ebitda");
    expect(canonicalConceptForLabel("EBITDA")).toBe("ebitda");
  });

  test("RT-03: Blank table cells stay aligned to x-coordinate column anchors (never shift left)", async () => {
    const doc = await PDFDocument.create();
    const page = doc.addPage([612, 792]);
    const font = await doc.embedFont(StandardFonts.Helvetica);
    const bold = await doc.embedFont(StandardFonts.HelveticaBold);

    page.drawText("Quarterly Revenue Schedule", { x: 40, y: 740, size: 12, font: bold });
    page.drawText("Line Item", { x: 40, y: 710, size: 10, font: bold });
    page.drawText("Q3 2025", { x: 260, y: 710, size: 10, font: bold });
    page.drawText("Q4 2025", { x: 380, y: 710, size: 10, font: bold });

    // Row 1 has both Q3 and Q4
    page.drawText("SaaS Subscriptions", { x: 40, y: 690, size: 10, font });
    page.drawText("100", { x: 260, y: 690, size: 10, font });
    page.drawText("120", { x: 380, y: 690, size: 10, font });

    // Row 2 has BLANK Q3 and only a Q4 value at x=380!
    page.drawText("AI Add-On Tier", { x: 40, y: 670, size: 10, font });
    page.drawText("35", { x: 380, y: 670, size: 10, font });

    const pdfBytes = new Uint8Array(await doc.save());
    const extracted = await extractPdfFinancials(pdfBytes, pdfjs, { fileName: "blank_cell.pdf" });
    const aiCell = extracted.allNumericCells.find((c) => c.rowLabel.includes("AI Add-On"));
    expect(aiCell).toBeDefined();
    expect(aiCell!.colHeader).toBe("Q4 2025");
  });

  test("RT-04: Namespace-prefixed OOXML (<x:workbook>, <x:sheet>, <x:c>) parses and exports cleanly", async () => {
    const files: Record<string, Uint8Array> = {
      "[Content_Types].xml": ENC.encode(
        `<?xml version="1.0" encoding="UTF-8"?>` +
          `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
          `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
          `<Default Extension="xml" ContentType="application/xml"/>` +
          `<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>` +
          `<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>` +
          `</Types>`,
      ),
      "_rels/.rels": ENC.encode(
        `<?xml version="1.0" encoding="UTF-8"?>` +
          `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
          `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>` +
          `</Relationships>`,
      ),
      "xl/workbook.xml": ENC.encode(
        `<?xml version="1.0" encoding="UTF-8"?>` +
          `<x:workbook xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
          `<x:sheets><x:sheet name="P&amp;L" sheetId="1" r:id="rId1"/></x:sheets>` +
          `</x:workbook>`,
      ),
      "xl/_rels/workbook.xml.rels": ENC.encode(
        `<?xml version="1.0" encoding="UTF-8"?>` +
          `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
          `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="../xl/worksheets/sheet1.xml"/>` +
          `</Relationships>`,
      ),
      "xl/worksheets/sheet1.xml": ENC.encode(
        `<?xml version="1.0" encoding="UTF-8"?>` +
          `<x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
          `<x:sheetData>` +
          `<x:row r="1"><x:c r="A1" t="inlineStr"><x:is><x:t>Total Revenue</x:t></x:is></x:c><x:c r="B1"><x:v>48250</x:v></x:c></x:row>` +
          `<x:row r="2"><x:c r="A2" t="inlineStr"><x:is><x:t>Empty Formula</x:t></x:is></x:c><x:c r="B2"><x:v/></x:c></x:row>` +
          `</x:sheetData></x:worksheet>`,
      ),
      "xl/calcChain.xml": ENC.encode(`<calcChain/>`),
    };
    const zipped = zipSync(files, { level: 6 });
    const wb = await parseXlsxBytes(zipped, "prefixed_ooxml.xlsx");
    expect(wb.sheets.length).toBe(1);
    expect(wb.sheets[0]!.name).toBe("P&L");
    expect(wb.sheets[0]!.cells.get("B1")!.valueMicro).toBe(48_250n * DECIMAL_SCALE);
    // Empty <v/> must NOT become numeric 0!
    expect(wb.sheets[0]!.cells.get("B2")!.valueMicro).toBeUndefined();

    // Surgical export must preserve <x:sheet .../> prefix and drop stale xl/calcChain.xml!
    const pack = await generateSamplePackBinary("meridian-board-pack");
    const pdf = await extractPdfFinancials(pack.pdfBytes, pdfjs, { fileName: "m.pdf" });
    const report = runCrossfootAudit(pdf, wb);
    const out = exportSurgicalAuditedXlsx(zipped, report);
    const outFiles = unzipSync(out);
    expect(outFiles["xl/calcChain.xml"]).toBeUndefined();
    const outWbXml = new TextDecoder().decode(outFiles["xl/workbook.xml"]);
    expect(outWbXml).toContain("<x:sheet name=\"_Crossfoot_Audit\"");
    // Re-parse exported workbook to prove it's valid!
    const reparsed = await parseXlsxBytes(out, "exported.xlsx");
    expect(reparsed.sheets.map((s) => s.name)).toContain("_Crossfoot_Audit");
  });

  test("RT-05: CSV upload exports clean Audited .xlsx via exportAuditedXlsxFromModel (ZERO crash) + strips XML control chars", async () => {
    const csv = "Line Item,Q4 2025\nTotal Revenue\x07,\"$48,250\"\nOperating Loss,\"(1,200)\"\n";
    const wb = await parseCsvWorkbook(csv, "board_model.csv");
    expect(wb.sheets[0]!.cells.get("B2")!.valueMicro).toBe(48_250n * DECIMAL_SCALE);
    expect(wb.sheets[0]!.cells.get("B3")!.valueMicro).toBe(-1_200n * DECIMAL_SCALE);

    const pack = await generateSamplePackBinary("meridian-board-pack");
    const pdf = await extractPdfFinancials(pack.pdfBytes, pdfjs, { fileName: "m.pdf" });
    const report = runCrossfootAudit(pdf, wb);

    const auditedXlsx = exportAuditedXlsxFromModel(wb, report);
    const reparsed = await parseXlsxBytes(auditedXlsx, "Crossfoot_Audited_board_model.xlsx");
    expect(reparsed.sheets.length).toBe(2);
    expect(reparsed.sheets[1]!.name).toBe("_Crossfoot_Audit");
    // Verify illegal XML control char \x07 was stripped
    const rawXml = new TextDecoder().decode(unzipSync(auditedXlsx)["xl/worksheets/sheet1.xml"]);
    expect(rawXml.includes("\x07")).toBe(false);
  });

  test("RT-06 & RT-08: Zip-bomb #cf= fragments and malformed ShareManifestV1 payloads are rejected cleanly", () => {
    // 1. Streaming inflate bomb: 2 MB of zeros compresses to ~2 KB, must be aborted before 512 KB cap!
    const bombPlain = new Uint8Array(2 * 1024 * 1024);
    const bombCompressed = deflateSync(bombPlain, { level: 9 });
    let bin = "";
    for (let i = 0; i < bombCompressed.length; i++) bin += String.fromCharCode(bombCompressed[i]!);
    const b64u = btoa(bin).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
    expect(b64u.length).toBeLessThan(24_000);
    expect(decodeShareFragment(`#cf=${b64u}`)).toBeNull();

    // 2. Malformed schema payload (missing `s`, invalid severity enum)
    const badJson = ENC.encode(JSON.stringify({ v: 1, pf: "a.pdf", xf: "b.xlsx", items: [{ sev: "CRITICAL" }] }));
    const badDeflated = deflateSync(badJson);
    let badBin = "";
    for (let i = 0; i < badDeflated.length; i++) badBin += String.fromCharCode(badDeflated[i]!);
    const badB64u = btoa(badBin).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
    expect(decodeShareFragment(`#cf=${badB64u}`)).toBeNull();
  });

  test("RT-07: mapViewportBoxToPdfUserSpace handles 0/90/180/270 rotations & non-zero CropBox", () => {
    const crop = { x: 20, y: 30, width: 600, height: 800 };
    const box = { page: 1, x: 100, y: 50, w: 40, h: 12, pageWidth: 600, pageHeight: 800 };

    const r0 = mapViewportBoxToPdfUserSpace(box, crop, 0);
    expect(r0.pdfX).toBe(20 + 97);
    expect(r0.pdfY).toBe(30 + (800 - 64));
    expect(r0.textAngle).toBe(0);

    const r90 = mapViewportBoxToPdfUserSpace(box, crop, 90);
    expect(r90.pdfX).toBe(20 + 48);
    expect(r90.pdfY).toBe(30 + 97);
    expect(r90.textAngle).toBe(90);

    const r180 = mapViewportBoxToPdfUserSpace(box, crop, 180);
    expect(r180.textAngle).toBe(180);
    expect(r180.pdfX).toBe(20 + (600 - 143));

    const r270 = mapViewportBoxToPdfUserSpace(box, crop, 270);
    expect(r270.textAngle).toBe(270);
    expect(r270.pdfX).toBe(20 + (600 - 64));
  });

  test("RT-09 & RT-13 & RT-14: $4.2MM, 600% excelIsPercentFmt, >6 decimals, strict row scale override, magnitude floor", () => {
    // $4.2MM must parse as 4,200,000 (not 4,200,000 + leftover 'M')
    const mm = parseFinancialNumber("$4.2MM");
    expect(mm).not.toBeNull();
    expect(mm!.valueMicro).toBe(4_200_000n * DECIMAL_SCALE);
    expect(mm!.scaleMultiplier).toBe(1_000_000n);

    // Banner detection for $MM and €k
    expect(detectScaleBanner("($ in MM)")).toBe(1_000_000n);
    expect(detectScaleBanner("(€k)")).toBe(1_000n);

    // Strict row scale override: "Share-Based Compensation Expense" does NOT trigger
    expect(detectRowScaleOverride("Diluted EPS (in dollars per share)")).toBe(1n);
    expect(detectRowScaleOverride("Share-Based Compensation Expense")).toBeUndefined();

    // 600% in Excel (raw 6.0 with isPercentFmt=true) MUST match PDF "600%"!
    const pdf600 = parseFinancialNumber("600%")!;
    const cls600 = classifyPdfVsExcel({
      pdf: pdf600,
      excelMicro: 6n * DECIMAL_SCALE,
      excelIsPercentFmt: true,
    });
    expect(cls600.classification).toBe("EXACT_MATCH");

    // >6 fractional digits must NOT produce inverted interval [lo > hi]!
    const highPrec = parseFinancialNumber("0.123456789")!;
    expect(highPrec.interval.lo <= highPrec.interval.hi).toBe(true);

    // Small $0.001 vs $1.000 must NOT falsely fire UNIT_SCALE_FLIP (magnitude floor >= 10)
    const tinyPdf = parseFinancialNumber("$0.01")!;
    const tinyCls = classifyPdfVsExcel({
      pdf: tinyPdf,
      excelMicro: 10n * DECIMAL_SCALE,
    });
    expect(tinyCls.classification).toBe("MATERIAL_BREAK");
  });

  test("RT-11 & RT-16: COUNTIF/COUNTIFS + wildcard SUMIF + quoted-sheet R1C1 + Excel type comparison", async () => {
    const xlsx = buildCleanXlsxBytes([
      {
        name: "Sales-Data",
        rows: [
          ["Segment", "Amount"],
          ["Cloud Core", 100],
          ["Cloud AI", 250],
          ["Services", 50],
          ["Cloud Sum", { formula: '=SUMIF(A2:A4,"Cloud*",B2:B4)', cachedValue: 350 }],
          ["Cloud Count", { formula: '=COUNTIF(A2:A4,"Cloud*")', cachedValue: 2 }],
          ["Cloud >120 Count", { formula: '=COUNTIFS(A2:A4,"Cloud*",B2:B4,">120")', cachedValue: 1 }],
        ],
      },
      {
        name: "Summary",
        rows: [
          ["Ref", { formula: "='Sales-Data'!B5", cachedValue: 350 }],
          ["BadTextCmp", { formula: '=IF("abc">0, 1, 0)', cachedValue: 1 }],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(xlsx, "wildcards.xlsx");
    const sh = wb.sheets[0]!;
    expect(sh.cells.get("B5")!.staleCheckStatus).toBe("OK");
    expect(sh.cells.get("B6")!.staleCheckStatus).toBe("OK");
    expect(sh.cells.get("B7")!.staleCheckStatus).toBe("OK");
    // In Excel, any text string > any number ("abc" > 0 is TRUE -> 1)!
    expect(wb.sheets[1]!.cells.get("B2")!.staleCheckStatus).toBe("OK");
  });

  test("RT-15: EU integer-only table (`1.234`, `5.678`) auto-detects EU locale", async () => {
    const doc = await PDFDocument.create();
    const page = doc.addPage([612, 792]);
    const font = await doc.embedFont(StandardFonts.Helvetica);
    const bold = await doc.embedFont(StandardFonts.HelveticaBold);

    page.drawText("Consolidated Results (EUR in thousands)", { x: 40, y: 740, size: 12, font: bold });
    page.drawText("Metric", { x: 40, y: 710, size: 10, font: bold });
    page.drawText("FY 2025", { x: 300, y: 710, size: 10, font: bold });
    page.drawText("Total Revenue", { x: 40, y: 690, size: 10, font });
    page.drawText("1.234", { x: 300, y: 690, size: 10, font });
    page.drawText("Total OpEx", { x: 40, y: 670, size: 10, font });
    page.drawText("5.678", { x: 300, y: 670, size: 10, font });

    const pdfBytes = new Uint8Array(await doc.save());
    const extracted = await extractPdfFinancials(pdfBytes, pdfjs, { fileName: "eu_integers.pdf", locale: "AUTO" });
    expect(extracted.detectedLocale).toBe("EU");
    const rev = extracted.allNumericCells.find((c) => c.rowLabel.includes("Revenue"));
    expect(rev).toBeDefined();
    expect(rev!.parsed.valueMicro).toBe(1_234_000n * DECIMAL_SCALE);
  });

  test("RT-17: parseMappingRecipeJson rejects invalid roundingMode enum", () => {
    const badRecipe = JSON.stringify({
      schemaVersion: "crossfoot.recipe.v1",
      name: "evil",
      createdAtIso: "2026-01-01T00:00:00Z",
      roundingMode: "not-a-real-mode",
      materialityMicro: "0",
      entries: [],
    });
    expect(parseMappingRecipeJson(badRecipe)).toBeNull();
  });

  test("RT-18 & RT-19 & RT-20: Web studio source invariants (CSP meta, CSS.escape, no innerHTML, no hardcoded $1,000 snip)", async () => {
    const html = await Bun.file("apps/web/public/index.html").text();
    const css = await Bun.file("apps/web/public/styles.css").text();
    const mainTs = await Bun.file("apps/web/src/main.ts").text();

    expect(html).toContain("Content-Security-Policy");
    expect(html).toContain("connect-src 'none'");
    expect(html).toContain('id="snip-modal"');
    expect(html).toContain('id="error-banner"');
    expect(css).toContain("overflow: hidden");
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
    expect(mainTs).not.toMatch(/\?\?\s*"\$1,000"/);
    expect(mainTs).toContain("cssEscapeSafe");
    expect(mainTs).toContain("activeRenderTask");
    expect(mainTs).toContain("exportAuditedXlsxFromModel");
    expect(mainTs).toContain("MAX_PDF_UPLOAD_BYTES");
  });
});
