/**
 * Crossfoot v1.6.0 Test Suite — PDF-to-PDF Financial Redline Diff, SOX/PCAOB Sign-Off Ledger CSV
 * (with OWASP CSV formula-injection neutralization), 60 Financial Excel Functions & CLI `pdf-diff`.
 */

import { describe, expect, test } from "bun:test";
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { PDFDocument, StandardFonts } from "pdf-lib";
import * as pdfjsLib from "pdfjs-dist/legacy/build/pdf.mjs";
import {
  buildPdfDiffMarkdown,
  buildSignOffLedgerCsv,
  diffPdfFinancials,
  runCrossfootAudit,
} from "../../packages/core/src/index.ts";
import {
  exportPdfDiffXlsx,
  parseXlsxBytes,
  prefixOoxmlFutureFunctions,
} from "../../packages/xlsx/src/index.ts";
import {
  extractPdfFinancials,
  generateSamplePackBinary,
  type PdfJsModuleLike,
} from "../../packages/pdf/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

const pdfjs = pdfjsLib as unknown as PdfJsModuleLike;

async function buildPdfTable(title: string, rows: Array<[string, string]>): Promise<Uint8Array> {
  const doc = await PDFDocument.create();
  const page = doc.addPage([612, 792]);
  const font = await doc.embedFont(StandardFonts.Helvetica);
  const bold = await doc.embedFont(StandardFonts.HelveticaBold);
  page.drawText(title, { x: 40, y: 740, size: 12, font: bold });
  page.drawText("Line Item", { x: 40, y: 706, size: 10, font: bold });
  page.drawText("Q4 2025", { x: 340, y: 706, size: 10, font: bold });
  let y = 684;
  for (const [label, val] of rows) {
    const isTotal = label.toLowerCase().includes("total") || label.toLowerCase().includes("gross profit");
    page.drawText(label, { x: 40, y, size: 10, font: isTotal ? bold : font });
    page.drawText(val, { x: 340, y, size: 10, font: isTotal ? bold : font });
    y -= 20;
  }
  return new Uint8Array(await doc.save());
}

describe("Crossfoot v1.6.0 — PDF-to-PDF Redline Diff, Sign-Off CSV Ledger & 60 Excel Functions", () => {
  test("diffPdfFinancials catches SIGN_FLIPPED, SCALE_CHANGED, VALUE_CHANGED, LINE_REMOVED, LINE_ADDED & exports live =COUNTIF Redline .xlsx", async () => {
    const v1Bytes = await buildPdfTable("Meridian Cloud — Q4 2025 Draft v1 ($ in thousands)", [
      ["Total Revenue", "$48,250"],
      ["Cost of Revenue", "($12,500)"],
      ["Operating Income", "$9,400"],
      ["Deferred Revenue", "$6,100"],
    ]);
    const v2Bytes = await buildPdfTable("Meridian Cloud — Q4 2025 Printer Proof v2 ($ in thousands)", [
      ["Total Revenue", "$48,250M"], // 1,000x SCALE_CHANGED!
      ["Cost of Revenue", "$12,500"], // Dropped parens SIGN_FLIPPED!
      ["Operating Income", "$9,100"], // Material VALUE_CHANGED!
      ["Other Income", "$500"], // LINE_ADDED (and Deferred Revenue LINE_REMOVED!)
    ]);

    const p1 = await extractPdfFinancials(v1Bytes, pdfjs, { fileName: "draft_v1.pdf", locale: "US" });
    const p2 = await extractPdfFinancials(v2Bytes, pdfjs, { fileName: "proof_v2.pdf", locale: "US" });
    const diff = diffPdfFinancials(p1, p2);

    expect(diff.summary.scaleChangedCount).toBe(1);
    expect(diff.summary.signFlippedCount).toBe(1);
    expect(diff.summary.valueChangedCount).toBe(1);
    expect(diff.summary.linesRemovedCount).toBe(1);
    expect(diff.summary.linesAddedCount).toBe(1);
    expect(diff.items.some((i) => i.kind === "SCALE_CHANGED" && i.severity === "RED")).toBe(true);
    expect(diff.items.some((i) => i.kind === "SIGN_FLIPPED" && i.severity === "RED")).toBe(true);

    const md = buildPdfDiffMarkdown(diff);
    expect(md).toContain("SIGN_FLIPPED");
    expect(md).toContain("SCALE_CHANGED");

    const diffXlsx = exportPdfDiffXlsx(diff);
    const reloaded = await parseXlsxBytes(diffXlsx, "pdf_diff.xlsx");
    const sh = reloaded.sheets.find((s) => s.name === "_Crossfoot_PDF_Diff")!;
    expect(sh).toBeDefined();
    expect(sh.cells.get("B2")!.formula).toContain("COUNTIF");
    expect(sh.cells.get("B2")!.evaluatedValue).toBe(diff.summary.redCount);
    expect(sh.cells.get("D2")!.evaluatedValue).toBe(1);
    expect(sh.cells.get("F2")!.evaluatedValue).toBe(1);
  });

  test("buildSignOffLedgerCsv exports complete audit ledger and neutralizes OWASP CSV formula injection (=, +, -, @)", async () => {
    const pack = await generateSamplePackBinary("meridian-board-pack");
    const pdf = await extractPdfFinancials(pack.pdfBytes, pdfjs, { fileName: pack.pdfFileName });
    const xlsx = await parseXlsxBytes(pack.xlsxBytes, pack.xlsxFileName);
    const rep = runCrossfootAudit(pdf, xlsx);
    const firstRed = rep.tieOuts.find((t) => t.severity === "RED")!;
    rep.signOffs.push({
      findingId: firstRed.id,
      decision: "FLAGGED_FOR_CLIENT",
      initials: "KB",
      note: '=HYPERLINK("http://evil.com","click")',
      timestampIso: "2025-12-31T23:59:59.000Z",
    });

    const csv = buildSignOffLedgerCsv(rep);
    expect(csv).toContain("Finding_ID,Category,Severity");
    expect(csv).toContain("FLAGGED_FOR_CLIENT,KB");
    // Formula injection MUST be prefixed with leading single quote!
    expect(csv).toContain(`"'=HYPERLINK(""http://evil.com"",""click"")"`);
    expect(csv).toContain(rep.pdfSha256Hex);
  });

  test("ECMA-376 _xlfn. prefixes for PERCENTILE.EXC/QUARTILE.INC/COVARIANCE.S/COVARIANCE.P + CLI `pdf-diff` & `--out-signoffs`", async () => {
    expect(prefixOoxmlFutureFunctions("PERCENTILE.EXC(A1:A5,0.5)")).toBe("_xlfn.PERCENTILE.EXC(A1:A5,0.5)");
    expect(prefixOoxmlFutureFunctions("QUARTILE.INC(A1:A5,3)")).toBe("_xlfn.QUARTILE.INC(A1:A5,3)");
    expect(prefixOoxmlFutureFunctions("COVARIANCE.S(A1:A5,B1:B5)")).toBe("_xlfn.COVARIANCE.S(A1:A5,B1:B5)");
    expect(prefixOoxmlFutureFunctions("COVARIANCE.P(A1:A5,B1:B5)")).toBe("_xlfn.COVARIANCE.P(A1:A5,B1:B5)");

    const dir = mkdtempSync(join(tmpdir(), "cf-cli-pdfdiff-"));
    try {
      const p1 = join(dir, "v1.pdf");
      const p2 = join(dir, "v2.pdf");
      const outXlsx = join(dir, "redline.xlsx");
      const outMemo = join(dir, "redline.md");
      writeFileSync(p1, await buildPdfTable("Draft v1 ($ in thousands)", [["Cost of Revenue", "($12,500)"]]));
      writeFileSync(p2, await buildPdfTable("Proof v2 ($ in thousands)", [["Cost of Revenue", "$12,500"]]));

      const logs: string[] = [];
      const origLog = console.log;
      console.log = (...a: unknown[]) => logs.push(a.map(String).join(" "));
      let code = 0;
      try {
        code = await runCli(["pdf-diff", p1, p2, "--out-xlsx", outXlsx, "--out-memo", outMemo, "--fail-on-red", "--json"]);
      } finally {
        console.log = origLog;
      }
      expect(code).toBe(2);
      expect(existsSync(outXlsx)).toBe(true);
      expect(existsSync(outMemo)).toBe(true);
      const parsed = JSON.parse(logs.join("\n")) as { summary: { signFlippedCount: number } };
      expect(parsed.summary.signFlippedCount).toBe(1);

      // Also test `audit --out-signoffs`
      const pack = await generateSamplePackBinary("meridian-board-pack");
      const apdf = join(dir, "deck.pdf");
      const axlsx = join(dir, "model.xlsx");
      const outCsv = join(dir, "ledger.csv");
      writeFileSync(apdf, pack.pdfBytes);
      writeFileSync(axlsx, pack.xlsxBytes);
      const acode = await runCli(["audit", apdf, axlsx, "--out-signoffs", outCsv]);
      expect(acode).toBe(0);
      expect(existsSync(outCsv)).toBe(true);
      expect(readFileSync(outCsv, "utf-8")).toContain("Finding_ID,Category,Severity");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
