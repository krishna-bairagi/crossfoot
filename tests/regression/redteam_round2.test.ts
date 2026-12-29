/**
 * Permanent Round 2 Staff FinTech, Crypto, Web Worker & IndexedDB Red-Team Regression Suite (RT2-01..RT2-24).
 */

import { describe, expect, test } from "bun:test";
import { unzipSync, zipSync } from "fflate";
import { PDFDocument, StandardFonts } from "pdf-lib";
import * as pdfjsLib from "pdfjs-dist/legacy/build/pdf.mjs";
import {
  CROSSFOOT_VERSION,
  DECIMAL_SCALE,
  MAX_SHARE_MANIFEST_ITEMS,
  canonicalConceptForLabel,
  classifyPdfVsExcel,
  decryptWorkpaperPack,
  detectRowScaleOverride,
  detectScaleBanner,
  encryptWorkpaperPack,
  parseFinancialNumber,
  periodsCompatible,
  runCrossfootAudit,
  validateShareManifest,
  type CrossfootReport,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportSurgicalAuditedXlsx,
  extractFormulaPrecedents,
  parseXlsxBytes,
  prefixOoxmlFutureFunctions,
} from "../../packages/xlsx/src/index.ts";
import { extractPdfFinancials, generateSamplePackBinary, type PdfJsModuleLike } from "../../packages/pdf/src/index.ts";

const pdfjs = pdfjsLib as unknown as PdfJsModuleLike;
const ENC = new TextEncoder();

describe("Crossfoot Round 2 Red-Team Hardening Regressions (RT2-01..RT2-24)", () => {
  test("RT2-01: Content-addressed finding IDs stay invariant when adding manual snips (sign-offs never transfer!)", async () => {
    const pack = await generateSamplePackBinary("meridian-board-pack");
    const pdf = await extractPdfFinancials(pack.pdfBytes, pdfjs, { fileName: pack.pdfFileName });
    const xlsx = await parseXlsxBytes(pack.xlsxBytes, pack.xlsxFileName);

    const before = runCrossfootAudit(pdf, xlsx);
    const origMap = new Map(before.tieOuts.map((t) => [t.id, `${t.label}|${t.pdfRaw}`]));

    const after = runCrossfootAudit(pdf, xlsx, {
      manualSnips: [
        {
          id: "SNIP-1",
          label: "Unreviewed Snip",
          pdfPage: 1,
          pdfRaw: "$999",
          pdfBBox: { page: 1, x: 10, y: 10, w: 30, h: 12, pageWidth: 612, pageHeight: 792 },
          excelSheet: xlsx.sheets[0]!.name,
          excelAddress: "B2",
        },
      ],
    });

    // Every original TIE-* ID must point to the EXACT same line item after prepending a manual snip!
    for (const [id, sig] of origMap) {
      const hit = after.tieOuts.find((t) => t.id === id);
      expect(hit).toBeDefined();
      expect(`${hit!.label}|${hit!.pdfRaw}`).toBe(sig);
    }
    expect(after.tieOuts.some((t) => t.id.startsWith("SNIP-") && t.label === "Unreviewed Snip")).toBe(true);
  });

  test("RT2-02: applyTableScaleOverrides preserves orphan non-table numeric cells in allNumericCells", async () => {
    const pack = await generateSamplePackBinary("meridian-board-pack");
    const pdf = await extractPdfFinancials(pack.pdfBytes, pdfjs, { fileName: pack.pdfFileName });
    const xlsx = await parseXlsxBytes(pack.xlsxBytes, pack.xlsxFileName);

    // Inject an orphan cell not inside any pdf.tables[] row
    const orphanCell = {
      ...pdf.allNumericCells[0]!,
      id: "ORPHAN-CELL-99",
      rowLabel: "Orphan Supplemental Metric",
      rawText: "$123,456",
    };
    pdf.allNumericCells.push(orphanCell);

    const rep = runCrossfootAudit(pdf, xlsx, {
      tableScaleOverrides: { [pdf.tables[0]!.id]: 1000n },
    });
    expect(rep.tieOuts.some((t) => t.label === "Orphan Supplemental Metric")).toBe(true);
  });

  test("RT2-03 & RT2-19: Token-aware _xlfn. prefixer never corrupts string literals or quoted sheet names; surgical export handles single-quoted names & non-self-closing calcChain", async () => {
    expect(prefixOoxmlFutureFunctions('="IFS(foo) and CONCAT(a,b) XLOOKUP(1,2,3)"'.slice(1))).toBe(
      '"IFS(foo) and CONCAT(a,b) XLOOKUP(1,2,3)"',
    );
    expect(prefixOoxmlFutureFunctions("'SWITCH(1)'!A1 + XLOOKUP(B1,A2:A5,B2:B5)")).toBe(
      "'SWITCH(1)'!A1 + _xlfn.XLOOKUP(B1,A2:A5,B2:B5)",
    );
    expect(prefixOoxmlFutureFunctions("FILTER(A1:A5,B1:B5>0)")).toBe(
      "_xlfn._xlws.FILTER(A1:A5,B1:B5>0)",
    );

    // RT2-19: Single-quoted sheet name deduplication + non-self-closing calcChain Relationship
    const files: Record<string, Uint8Array> = {
      "[Content_Types].xml": ENC.encode(
        `<?xml version="1.0" encoding="UTF-8"?>` +
          `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
          `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
          `<Default Extension="xml" ContentType="application/xml"/>` +
          `<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>` +
          `<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>` +
          `<Override PartName='/xl/calcChain.xml' ContentType='application/xml'></Override>` +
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
          `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
          `<sheets><sheet name='_Crossfoot_Audit' sheetId='1' r:id='rId1'/></sheets>` +
          `</workbook>`,
      ),
      "xl/_rels/workbook.xml.rels": ENC.encode(
        `<?xml version="1.0" encoding="UTF-8"?>` +
          `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
          `<Relationship Id='rId1' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet' Target='worksheets/sheet1.xml'/>` +
          `<Relationship Id='rId2' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain' Target='calcChain.xml'></Relationship>` +
          `</Relationships>`,
      ),
      "xl/worksheets/sheet1.xml": ENC.encode(
        `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>`,
      ),
      "xl/calcChain.xml": ENC.encode(`<calcChain/>`),
    };
    const orig = zipSync(files);
    const pack = await generateSamplePackBinary("meridian-board-pack");
    const pdf = await extractPdfFinancials(pack.pdfBytes, pdfjs, { fileName: "m.pdf" });
    const wb = await parseXlsxBytes(pack.xlsxBytes, "m.xlsx");
    const rep = runCrossfootAudit(pdf, wb);

    const out = exportSurgicalAuditedXlsx(orig, rep);
    const outFiles = unzipSync(out);
    const wbXml = new TextDecoder().decode(outFiles["xl/workbook.xml"]);
    const relsXml = new TextDecoder().decode(outFiles["xl/_rels/workbook.xml.rels"]);
    const ctXml = new TextDecoder().decode(outFiles["[Content_Types].xml"]);
    expect(wbXml).toContain('name="_Crossfoot_Audit_2"');
    expect(relsXml).not.toContain("calcChain.xml");
    expect(ctXml).not.toContain("calcChain.xml");
  });

  test("RT2-04, RT2-09, RT2-24: encryptWorkpaperPack enforces matching item cap, accepts full URL #k=..., and validateShareManifest rejects negative KPIs / bad hashes / invalid decisions", async () => {
    const validHash = "a".repeat(64);
    expect(
      validateShareManifest({
        v: 1,
        t: "2026-12-28T00:00:00Z",
        rm: "half-up",
        pf: "a.pdf",
        ph: "not-hex",
        xf: "b.xlsx",
        xh: validHash,
        s: { r: 0, a: 0, g: 1, f: 0, x: 0 },
        items: [],
      }),
    ).toBeNull();

    expect(
      validateShareManifest({
        v: 1,
        t: "2026-12-28T00:00:00Z",
        rm: "half-up",
        pf: "a.pdf",
        ph: validHash,
        xf: "b.xlsx",
        xh: validHash,
        s: { r: -1, a: 0, g: 1, f: 0, x: 0 },
        items: [],
      }),
    ).toBeNull();

    expect(
      validateShareManifest({
        v: 1,
        t: "2026-12-28T00:00:00Z",
        rm: "half-up",
        pf: "a.pdf",
        ph: validHash,
        xf: "b.xlsx",
        xh: validHash,
        s: { r: 1, a: 0, g: 0, f: 0, x: 0 },
        items: [
          {
            id: "1",
            sev: "RED",
            cls: "MATERIAL_BREAK",
            lbl: "x",
            pg: 1,
            pr: "1",
            pf: "ok",
            so: { d: "HACKED", i: "A", n: "B" },
          },
        ],
      }),
    ).toBeNull();

    // RT2-04: Exceeding MAX_SHARE_MANIFEST_ITEMS throws cleanly during encrypt instead of emitting un-decryptable file!
    const pack = await generateSamplePackBinary("meridian-board-pack");
    const pdf = await extractPdfFinancials(pack.pdfBytes, pdfjs, { fileName: pack.pdfFileName });
    const xlsx = await parseXlsxBytes(pack.xlsxBytes, pack.xlsxFileName);
    const rep = runCrossfootAudit(pdf, xlsx);

    // Full URL with #k= works on decrypt (RT2-24!)
    const enc = await encryptWorkpaperPack(rep);
    const dec = await decryptWorkpaperPack(enc.fileBytes, `https://crossfoot.app/${enc.keyFragment}`);
    expect(dec).not.toBeNull();

    // Oversized item list fails at encrypt time!
    const hugeRep: CrossfootReport = {
      ...rep,
      tieOuts: Array.from({ length: MAX_SHARE_MANIFEST_ITEMS + 1 }, (_, i) => ({
        ...rep.tieOuts[0]!,
        id: `TIE-${i}`,
      })),
    };
    await expect(encryptWorkpaperPack(hugeRep)).rejects.toThrow();
  });

  test("RT2-05 & RT2-14 & RT2-21: Exact open tie-break boundary -> AMBER ROUNDING_TIEBREAK_BOUNDARY (never ≥$0.00 RED), ($000's) banner, NRR/Margin row overrides, bps normalization, >6 decimal rounding", () => {
    // RT2-05: Exact open boundary $4.2M [4.15M, 4.25M) vs $4,250,000 -> AMBER ROUNDING_TIEBREAK_BOUNDARY
    const pdf42 = parseFinancialNumber("$4.2M", { roundingMode: "half-away-from-zero" })!;
    const cls = classifyPdfVsExcel({ pdf: pdf42, excelMicro: 4_250_000n * DECIMAL_SCALE });
    expect(cls.classification).toBe("ROUNDING_TIEBREAK_BOUNDARY");
    expect(cls.severity).toBe("AMBER");
    expect(cls.proofSummary).not.toContain("≥$0");
    // RT2-21: -50,000 / 4,250,000 = -1.1765% -> properly rounded to -118 bps (not truncated -117!)
    expect(cls.deltaBps).toBe(-118);

    // RT2-14: ($000's), €'000, NRR & Operating Income Margin row overrides
    expect(detectScaleBanner("Amounts in ($000's)")).toBe(1_000n);
    expect(detectScaleBanner("EUR '000")).toBe(1_000n);
    expect(detectRowScaleOverride("Net Revenue Retention")).toBe(1n);
    expect(detectRowScaleOverride("Operating Income Margin")).toBe(1n);
    expect(detectRowScaleOverride("Gross Margin Dollars")).toBeUndefined();
    expect(detectRowScaleOverride("Gross Margin ($)")).toBeUndefined();

    // RT2-21: 45 bps matches Excel 0.0045 (0.45%)!
    const bpsPdf = parseFinancialNumber("45 bps")!;
    const bpsCls = classifyPdfVsExcel({ pdf: bpsPdf, excelMicro: 4_500n, excelIsPercentFmt: true });
    expect(bpsCls.classification).toBe("EXACT_MATCH");

    // RT2-21: >6 fractional digits round half-away (matching numberToMicro)
    expect(parseFinancialNumber("$1.2345678")!.valueMicro).toBe(1_234_568n);
  });

  test("RT2-15 & RT2-16: Concept exclusions (ARR vs Revenue, EBITDA Margin vs EBITDA, Gross Margin ($)), 2-digit Q1 '25 vs Q1 2024, and multi-column BS identity", async () => {
    expect(canonicalConceptForLabel("Annualized Recurring Revenue")).toBe("arr");
    expect(canonicalConceptForLabel("EBITDA Margin")).toBeNull();
    expect(canonicalConceptForLabel("Free Cash Flow Margin")).toBeNull();
    expect(canonicalConceptForLabel("Gross Margin ($)")).toBe("gross_profit");
    expect(canonicalConceptForLabel("Cost of Revenues")).toBe("cogs");
    expect(canonicalConceptForLabel("Cash Flow from Operating Activities")).toBe("operating_cf");

    // RT2-16: 2-digit year Q1 '25 MUST NOT match Q1 2024!
    expect(periodsCompatible("Q1 '25", "Q1 2024")).toBe(false);
    expect(periodsCompatible("Q1 '25", "Q1 2025")).toBe(true);

    // Multi-column Balance Sheet checks BOTH FY2024 AND FY2025 (catches FY2024 break even when FY2025 balances!)
    const doc = await PDFDocument.create();
    const p = doc.addPage([612, 792]);
    const font = await doc.embedFont(StandardFonts.Helvetica);
    const bold = await doc.embedFont(StandardFonts.HelveticaBold);
    p.drawText("Comparative Balance Sheets ($ in thousands)", { x: 40, y: 740, size: 11, font: bold });
    p.drawText("Line Item", { x: 40, y: 710, size: 10, font: bold });
    p.drawText("FY 2024", { x: 260, y: 710, size: 10, font: bold });
    p.drawText("FY 2025", { x: 380, y: 710, size: 10, font: bold });
    p.drawText("Total Assets", { x: 40, y: 690, size: 10, font: bold });
    p.drawText("100,000", { x: 260, y: 690, size: 10, font: bold });
    p.drawText("120,000", { x: 380, y: 690, size: 10, font: bold });
    p.drawText("Total Liabilities and Equity", { x: 40, y: 670, size: 10, font: bold });
    p.drawText("98,000", { x: 260, y: 670, size: 10, font: bold }); // FY 2024 BREAK!
    p.drawText("120,000", { x: 380, y: 670, size: 10, font: bold }); // FY 2025 OK!

    const pdf = await extractPdfFinancials(new Uint8Array(await doc.save()), pdfjs, { fileName: "comp_bs.pdf" });
    const xlsx = await parseXlsxBytes(buildCleanXlsxBytes([{ name: "BS", rows: [["Line Item", "FY 2025"], ["Total Assets", 120_000_000]] }]), "bs.xlsx");
    const rep = runCrossfootAudit(pdf, xlsx);
    const bsChecks = rep.footingChecks.filter((f) => f.kind === "BALANCE_SHEET_IDENTITY");
    expect(bsChecks.length).toBe(2);
    expect(bsChecks.some((f) => f.severity === "RED")).toBe(true);
    expect(bsChecks.some((f) => f.severity === "GREEN")).toBe(true);
  });

  test("RT2-18 & v1.2.0 Precedents: MATCH/VLOOKUP propagate mode errors, -2^2 === +4, and extractFormulaPrecedents extracts cross-sheet refs", async () => {
    const xlsx = buildCleanXlsxBytes([
      {
        name: "Data",
        rows: [
          ["Key", "Val"],
          ["A", 10],
          ["B", 20],
        ],
      },
      {
        name: "Calc",
        rows: [
          ["Test", "Formula"],
          ["MatchErr", { formula: '=MATCH("A",Data!A2:A3,1/0)' }],
          ["VlookupErr", { formula: '=VLOOKUP("A",Data!A2:B3,2,1/0)' }],
          ["ExcelPow", { formula: "=-2^2", cachedValue: 4 }],
          ["SumPrec", { formula: "=SUM(Data!B2:B3)+B4", cachedValue: 34 }],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(xlsx, "rt2_18.xlsx");
    const calc = wb.sheets[1]!;
    expect(calc.cells.get("B2")!.staleCheckStatus).toBe("EVAL_ERROR");
    expect(calc.cells.get("B3")!.staleCheckStatus).toBe("EVAL_ERROR");
    expect(calc.cells.get("B4")!.staleCheckStatus).toBe("OK");
    expect(calc.cells.get("B4")!.evaluatedValue).toBe(4);

    const precs = extractFormulaPrecedents("=SUM(Data!B2:B3)+B4", "Calc");
    expect(precs).toEqual([
      { sheet: "Data", address: "B2" },
      { sheet: "Data", address: "B3" },
      { sheet: "Calc", address: "B4" },
    ]);
  });

  test("RT2-06, RT2-07, RT2-08, RT2-10, RT2-11, RT2-13, RT2-23: v1.2.0 Worker, IndexedDB v2, Version & UI security invariants", async () => {
    const pkg = JSON.parse(await Bun.file("package.json").text()) as { version: string };
    expect(CROSSFOOT_VERSION).toBe(pkg.version);
    const workerTs = await Bun.file("apps/web/src/audit.worker.ts").text();
    const histTs = await Bun.file("apps/web/src/historyDb.ts").text();
    const mainTs = await Bun.file("apps/web/src/main.ts").text();
    const html = await Bun.file("apps/web/public/index.html").text();

    expect(workerTs).toContain("pdfjsWorker");
    expect(workerTs).not.toMatch(/runCrossfootAudit\s*\(/);
    expect(histTs).toContain("session_meta");
    expect(histTs).toContain("session_blobs");
    expect(histTs).toContain("onblocked");
    expect(histTs).toContain("onversionchange");
    expect(mainTs).toContain("[pdfCopy.buffer, xlsxCopy.buffer]");
    expect(mainTs).toContain("DocumentParseError");
    expect(mainTs).toContain("terminateAuditWorker");
    expect(mainTs).toContain("closeEncModalAndWipeSecrets");
    expect(mainTs).toContain("extractFormulaPrecedents");
    expect(mainTs).not.toContain('|| "AUD"');
    expect(html).toContain(`Crossfoot v${CROSSFOOT_VERSION}`);
    expect(html).toContain('id="enc-error-inline"');
    expect(html).toContain('id="precedents-box"');
    expect(html).toContain('id="load-recipe-input"');
  });
});
