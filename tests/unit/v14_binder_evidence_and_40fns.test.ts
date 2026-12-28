/**
 * Crossfoot v1.4.0 Test Suite — Multi-Document PBC Binder, Cross-PDF Contradictions,
 * Cropped Visual Evidence Snips in AES-256-GCM / Offline HTML, 40 Financial Excel Functions & CLI `binder`.
 */

import { describe, expect, test } from "bun:test";
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { PDFDocument, StandardFonts } from "pdf-lib";
import * as pdfjsLib from "pdfjs-dist/legacy/build/pdf.mjs";
import {
  buildBinderMemoMarkdown,
  buildOfflineReviewerHtml,
  decryptWorkpaperPack,
  encryptWorkpaperPack,
  isSafeEvidenceDataUrl,
  runBinderAudit,
  runCrossfootAudit,
  validateShareManifest,
} from "../../packages/core/src/index.ts";
import {
  exportBinderAuditedXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import {
  extractPdfFinancials,
  generateSamplePackBinary,
  type PdfJsModuleLike,
} from "../../packages/pdf/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

const pdfjs = pdfjsLib as unknown as PdfJsModuleLike;

async function buildContradictingInvestorMemoPdf(): Promise<Uint8Array> {
  const doc = await PDFDocument.create();
  const page = doc.addPage([612, 792]);
  const font = await doc.embedFont(StandardFonts.Helvetica);
  const bold = await doc.embedFont(StandardFonts.HelveticaBold);
  page.drawText("Meridian Cloud — Q4 2025 Investor Memo ($ in thousands)", { x: 40, y: 740, size: 12, font: bold });
  page.drawText("Metric", { x: 40, y: 706, size: 10, font: bold });
  page.drawText("Q4 2025", { x: 340, y: 706, size: 10, font: bold });
  // Contradicts Board Deck's $48,250K Revenue (prints stale $47,800K!)
  page.drawText("Total Revenue", { x: 40, y: 684, size: 10, font });
  page.drawText("$47,800", { x: 340, y: 684, size: 10, font });
  page.drawText("Cost of Revenue", { x: 40, y: 664, size: 10, font });
  page.drawText("$12,500", { x: 340, y: 664, size: 10, font });
  page.drawText("Gross Profit", { x: 40, y: 644, size: 10, font: bold });
  page.drawText("$35,300", { x: 340, y: 644, size: 10, font: bold });
  return new Uint8Array(await doc.save());
}

describe("Crossfoot v1.4.0 — Multi-PDF PBC Binder, Evidence Crops & CLI Binder", () => {
  test("Multi-Document PBC Binder catches Cross-PDF contradictions between Board Deck & Investor Memo and exports Binder .xlsx + Memo", async () => {
    const pack = await generateSamplePackBinary("meridian-board-pack");
    const memoBytes = await buildContradictingInvestorMemoPdf();

    const pdf1 = await extractPdfFinancials(pack.pdfBytes, pdfjs, { fileName: pack.pdfFileName });
    const pdf2 = await extractPdfFinancials(memoBytes, pdfjs, { fileName: "Meridian_Investor_Memo.pdf" });
    const xlsx = await parseXlsxBytes(pack.xlsxBytes, pack.xlsxFileName);

    const binder = runBinderAudit([pdf1, pdf2], xlsx, {
      engagement: { clientName: "Meridian Cloud", engagementPeriod: "Q4 2025" },
    });

    expect(binder.summary.pdfCount).toBe(2);
    expect(binder.summary.crossPdfConflicts).toBeGreaterThanOrEqual(1);
    const revConflict = binder.crossPdfConflicts.find((c) =>
      c.label.toLowerCase().includes("revenue"),
    );
    expect(revConflict).toBeDefined();
    expect(revConflict!.severity).toBe("RED");

    const md = buildBinderMemoMarkdown(binder);
    expect(md).toContain("Cross-PDF Contradictions");
    expect(md).toContain("Meridian_Investor_Memo.pdf");

    const binderXlsx = exportBinderAuditedXlsx(pack.xlsxBytes, binder);
    const reloaded = await parseXlsxBytes(binderXlsx, "binder.xlsx");
    expect(reloaded.sheets.some((s) => s.name === "_Crossfoot_Binder")).toBe(true);
  });

  test("Cropped visual PDF evidence snips round-trip cleanly in AES-256-GCM .cfoot.enc & Offline HTML while rejecting SVG/XSS data URLs", async () => {
    const validPng = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=";
    const evilSvg = "data:image/svg+xml;base64,PHN2ZyBvbmxvYWQ9YWxlcnQoMSk+PC9zdmc+";
    const evilJs = "javascript:alert(1)";

    expect(isSafeEvidenceDataUrl(validPng)).toBe(true);
    expect(isSafeEvidenceDataUrl(evilSvg)).toBe(false);
    expect(isSafeEvidenceDataUrl(evilJs)).toBe(false);

    const pack = await generateSamplePackBinary("meridian-board-pack");
    const pdf = await extractPdfFinancials(pack.pdfBytes, pdfjs, { fileName: pack.pdfFileName });
    const xlsx = await parseXlsxBytes(pack.xlsxBytes, pack.xlsxFileName);
    const rep = runCrossfootAudit(pdf, xlsx);
    const redId = rep.tieOuts.find((t) => t.severity === "RED")!.id;

    // Valid PNG passes into both AES-256-GCM .cfoot.enc AND Offline HTML; evil SVG is dropped!
    const crops = { [redId]: validPng, "FAKE-EVIL": evilSvg };
    const enc = await encryptWorkpaperPack(rep, { evidenceCrops: crops });
    const dec = await decryptWorkpaperPack(enc.fileBytes, enc.keyFragment);
    expect(dec).not.toBeNull();
    const hitItem = dec!.items.find((i) => i.id === redId);
    expect(hitItem?.img).toBe(validPng);

    // Manifest validator MUST reject tampered SVG data URLs!
    const poisoned = structuredClone(dec!);
    poisoned.items[0]!.img = evilSvg;
    expect(validateShareManifest(poisoned)).toBeNull();

    // Offline HTML includes CSP `img-src data:` and the valid crop thumbnail
    const html = buildOfflineReviewerHtml(rep, { evidenceCrops: crops });
    expect(html).toContain("img-src data:;");
    expect(html).toContain(validPng);
    expect(html).not.toContain(evilSvg);
  });

  test("Headless CLI `crossfoot binder` audits multiple PDFs against 1 Excel workbook and exports Binder .xlsx + Memo", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-cli-binder-"));
    try {
      const pack = await generateSamplePackBinary("meridian-board-pack");
      const memoBytes = await buildContradictingInvestorMemoPdf();
      const pdf1 = join(dir, "board.pdf");
      const pdf2 = join(dir, "memo.pdf");
      const xlsx = join(dir, "master.xlsx");
      const outXlsx = join(dir, "binder_audited.xlsx");
      const outMemo = join(dir, "binder_memo.md");
      writeFileSync(pdf1, pack.pdfBytes);
      writeFileSync(pdf2, memoBytes);
      writeFileSync(xlsx, pack.xlsxBytes);

      const logs: string[] = [];
      const origLog = console.log;
      console.log = (...a: unknown[]) => logs.push(a.map(String).join(" "));
      let code = 0;
      try {
        code = await runCli([
          "binder",
          "--xlsx",
          xlsx,
          pdf1,
          pdf2,
          "--client",
          "Meridian Cloud",
          "--out-xlsx",
          outXlsx,
          "--out-memo",
          outMemo,
          "--fail-on-red",
          "--json",
        ]);
      } finally {
        console.log = origLog;
      }

      expect(code).toBe(2);
      expect(existsSync(outXlsx)).toBe(true);
      expect(existsSync(outMemo)).toBe(true);
      const parsed = JSON.parse(logs.join("\n")) as { summary: { pdfCount: number; crossPdfConflicts: number } };
      expect(parsed.summary.pdfCount).toBe(2);
      expect(parsed.summary.crossPdfConflicts).toBeGreaterThanOrEqual(1);
      expect(readFileSync(outMemo, "utf-8")).toContain("Cross-PDF Contradictions");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
