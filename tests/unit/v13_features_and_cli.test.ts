/**
 * Crossfoot v1.3.0 Test Suite — Horizontal Cross-Footing, Cash Flow Identities,
 * Branded Partner Exception Memo PDF/XLSX/Markdown & Headless CLI (`audit`, `rollover`, `decrypt`).
 */

import { describe, expect, test } from "bun:test";
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { PDFDocument, StandardFonts } from "pdf-lib";
import * as pdfjsLib from "pdfjs-dist/legacy/build/pdf.mjs";
import {
  buildExecutiveMemoMarkdown,
  runCrossfootAudit,
} from "../../packages/core/src/index.ts";
import { buildCleanXlsxBytes, exportSurgicalAuditedXlsx, parseXlsxBytes } from "../../packages/xlsx/src/index.ts";
import {
  exportTickmarkedPdf,
  extractPdfFinancials,
  generateSamplePackBinary,
  type PdfJsModuleLike,
} from "../../packages/pdf/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

const pdfjs = pdfjsLib as unknown as PdfJsModuleLike;

describe("Crossfoot v1.3.0 — Horizontal Cross-Footing, Cash Flow Identity, Partner Memo & CLI", () => {
  test("Horizontal Cross-Footing (Q1+Q2+Q3+Q4 = FY 2025) passes valid rows, catches planted row break, and skips non-additive Margin/Cash rows", async () => {
    const doc = await PDFDocument.create();
    const p = doc.addPage([612, 792]);
    const font = await doc.embedFont(StandardFonts.Helvetica);
    const bold = await doc.embedFont(StandardFonts.HelveticaBold);

    p.drawText("Quarterly Revenue & OpEx Breakdown ($ in thousands)", { x: 36, y: 740, size: 11, font: bold });
    p.drawText("Line Item", { x: 36, y: 710, size: 9, font: bold });
    p.drawText("Q1", { x: 210, y: 710, size: 9, font: bold });
    p.drawText("Q2", { x: 280, y: 710, size: 9, font: bold });
    p.drawText("Q3", { x: 350, y: 710, size: 9, font: bold });
    p.drawText("Q4", { x: 420, y: 710, size: 9, font: bold });
    p.drawText("FY 2025", { x: 495, y: 710, size: 9, font: bold });

    // Row 1: Revenue — 100 + 110 + 120 + 130 = 460 (PASS!)
    p.drawText("Total Revenue", { x: 36, y: 690, size: 9, font });
    p.drawText("100", { x: 210, y: 690, size: 9, font });
    p.drawText("110", { x: 280, y: 690, size: 9, font });
    p.drawText("120", { x: 350, y: 690, size: 9, font });
    p.drawText("130", { x: 420, y: 690, size: 9, font });
    p.drawText("460", { x: 495, y: 690, size: 9, font });

    // Row 2: R&D — 20 + 20 + 25 + 25 = 90, but FY prints 95 (BREAK!)
    p.drawText("Research and Development", { x: 36, y: 670, size: 9, font });
    p.drawText("20", { x: 210, y: 670, size: 9, font });
    p.drawText("20", { x: 280, y: 670, size: 9, font });
    p.drawText("25", { x: 350, y: 670, size: 9, font });
    p.drawText("25", { x: 420, y: 670, size: 9, font });
    p.drawText("95", { x: 495, y: 670, size: 9, font });

    // Row 3: Ending Cash — point-in-time balance, MUST be skipped from horizontal sum!
    p.drawText("Ending Cash Balance", { x: 36, y: 650, size: 9, font });
    p.drawText("50", { x: 210, y: 650, size: 9, font });
    p.drawText("55", { x: 280, y: 650, size: 9, font });
    p.drawText("60", { x: 350, y: 650, size: 9, font });
    p.drawText("70", { x: 420, y: 650, size: 9, font });
    p.drawText("70", { x: 495, y: 650, size: 9, font });

    const pdf = await extractPdfFinancials(new Uint8Array(await doc.save()), pdfjs, { fileName: "hcross.pdf" });
    const xlsx = await parseXlsxBytes(buildCleanXlsxBytes([{ name: "P&L", rows: [["Line Item", "FY 2025"], ["Total Revenue", 460_000]] }]), "hcross.xlsx");
    const rep = runCrossfootAudit(pdf, xlsx);

    const hChecks = rep.footingChecks.filter((f) => f.kind === "HORIZONTAL_CROSSFOOT");
    expect(hChecks.some((f) => f.title.includes("Total Revenue") && f.severity === "GREEN")).toBe(true);
    expect(hChecks.some((f) => f.title.includes("Research and Development") && f.severity === "RED")).toBe(true);
    expect(hChecks.some((f) => f.title.includes("Ending Cash"))).toBe(false);
  });

  test("Cash Flow Statement Identity (Operating + Investing + Financing = Net Change & Beginning + Net Change = Ending Cash)", async () => {
    const doc = await PDFDocument.create();
    const p = doc.addPage([612, 792]);
    const font = await doc.embedFont(StandardFonts.Helvetica);
    const bold = await doc.embedFont(StandardFonts.HelveticaBold);

    p.drawText("Consolidated Statements of Cash Flows ($ in thousands)", { x: 40, y: 740, size: 11, font: bold });
    p.drawText("Line Item", { x: 40, y: 710, size: 10, font: bold });
    p.drawText("FY 2025", { x: 350, y: 710, size: 10, font: bold });
    p.drawText("Operating Cash Flow", { x: 40, y: 690, size: 10, font });
    p.drawText("15,000", { x: 350, y: 690, size: 10, font });
    p.drawText("Investing Cash Flow", { x: 40, y: 670, size: 10, font });
    p.drawText("(4,000)", { x: 350, y: 670, size: 10, font });
    p.drawText("Financing Cash Flow", { x: 40, y: 650, size: 10, font });
    p.drawText("(2,000)", { x: 350, y: 650, size: 10, font });
    p.drawText("Net Change in Cash", { x: 40, y: 630, size: 10, font: bold });
    p.drawText("9,000", { x: 350, y: 630, size: 10, font: bold }); // 15000 - 4000 - 2000 = 9000 (GREEN!)
    p.drawText("Beginning Cash Balance", { x: 40, y: 610, size: 10, font });
    p.drawText("10,000", { x: 350, y: 610, size: 10, font });
    p.drawText("Ending Cash Balance", { x: 40, y: 590, size: 10, font: bold });
    p.drawText("18,500", { x: 350, y: 590, size: 10, font: bold }); // 10000 + 9000 = 19000 != 18500 (RED BREAK!)

    const pdf = await extractPdfFinancials(new Uint8Array(await doc.save()), pdfjs, { fileName: "cf.pdf" });
    const xlsx = await parseXlsxBytes(buildCleanXlsxBytes([{ name: "CF", rows: [["Line Item", "FY 2025"], ["Operating Cash Flow", 15_000_000]] }]), "cf.xlsx");
    const rep = runCrossfootAudit(pdf, xlsx);

    const cfChecks = rep.footingChecks.filter((f) => f.kind === "CASH_FLOW_TIE");
    expect(cfChecks.length).toBe(2);
    expect(cfChecks.some((c) => c.title.includes("Cash Flow Identity") && c.severity === "GREEN")).toBe(true);
    expect(cfChecks.some((c) => c.title.includes("Cash Rollforward") && c.severity === "RED")).toBe(true);
  });

  test("Branded Partner Exception Memo PDF + Live =COUNTIF _Crossfoot_Audit XLSX + Markdown Memo", async () => {
    const pack = await generateSamplePackBinary("meridian-board-pack");
    const pdf = await extractPdfFinancials(pack.pdfBytes, pdfjs, { fileName: pack.pdfFileName });
    const xlsx = await parseXlsxBytes(pack.xlsxBytes, pack.xlsxFileName);
    const rep = runCrossfootAudit(pdf, xlsx, {
      engagement: {
        clientName: "Meridian Cloud Inc.",
        engagementPeriod: "Q4 2025",
        preparedBy: "KB",
        reviewer: "VP-FIN",
      },
    });

    const md = buildExecutiveMemoMarkdown(rep);
    expect(md).toContain("Meridian Cloud Inc.");
    expect(md).toContain("Q4 2025");
    expect(md).toContain("Open Unresolved Material Breaks");

    const tickPdfBytes = await exportTickmarkedPdf(pack.pdfBytes, rep);
    const loadedPdf = await PDFDocument.load(tickPdfBytes);
    expect(loadedPdf.getPageCount()).toBeGreaterThanOrEqual(2);

    const auditedXlsx = exportSurgicalAuditedXlsx(pack.xlsxBytes, rep);
    const reloaded = await parseXlsxBytes(auditedXlsx, "audited.xlsx");
    const auditSh = reloaded.sheets.find((s) => s.name === "_Crossfoot_Audit")!;
    expect(auditSh.cells.get("D1")!.cachedValue).toBe("Meridian Cloud Inc.");
    expect(auditSh.cells.get("B4")!.formula).toContain("COUNTIF(");
    expect(auditSh.cells.get("B4")!.staleCheckStatus).toBe("OK");
  });

  test("Headless CLI end-to-end: audit (--fail-on-red + all 5 exports), rollover, and decrypt", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-cli-e2e-"));
    try {
      const pack = await generateSamplePackBinary("vanguard-rollover");
      const curPdf = join(dir, "q4.pdf");
      const curXlsx = join(dir, "q4.xlsx");
      const priorPdf = join(dir, "q3.pdf");
      const priorXlsx = join(dir, "q3.xlsx");
      writeFileSync(curPdf, pack.pdfBytes);
      writeFileSync(curXlsx, pack.xlsxBytes);
      writeFileSync(priorPdf, pack.priorPdfBytes!);
      writeFileSync(priorXlsx, pack.priorXlsxBytes!);

      const outXlsx = join(dir, "out.xlsx");
      const outPdf = join(dir, "out.pdf");
      const outHtml = join(dir, "out.html");
      const outMemo = join(dir, "out.md");
      const outEnc = join(dir, "out.cfoot.enc");

      // Capture console output cleanly to extract #k= key (RT3-12: emitted cleanly to stderr!)
      const logs: string[] = [];
      const errLogs: string[] = [];
      const origLog = console.log;
      const origErr = console.error;
      console.log = (...a: unknown[]) => logs.push(a.map(String).join(" "));
      console.error = (...a: unknown[]) => errLogs.push(a.map(String).join(" "));
      let code = 0;
      try {
        code = await runCli([
          "audit",
          curPdf,
          curXlsx,
          "--client",
          "Vanguard SaaS",
          "--period",
          "Q4 2025",
          "--fail-on-red",
          "--out-xlsx",
          outXlsx,
          "--out-pdf",
          outPdf,
          "--out-html",
          outHtml,
          "--out-memo",
          outMemo,
          "--out-enc",
          outEnc,
        ]);
      } finally {
        console.log = origLog;
        console.error = origErr;
      }

      // Vanguard has a planted RED break -> --fail-on-red exits with code 2!
      expect(code).toBe(2);
      expect(existsSync(outXlsx)).toBe(true);
      expect(existsSync(outPdf)).toBe(true);
      expect(existsSync(outHtml)).toBe(true);
      expect(existsSync(outMemo)).toBe(true);
      expect(existsSync(outEnc)).toBe(true);
      expect(readFileSync(outMemo, "utf-8")).toContain("Vanguard SaaS");

      // Extract #k=... key from stderr and test `crossfoot decrypt`!
      const keyMatch = /#k=[A-Za-z0-9\-_]+/.exec(errLogs.join("\n"));
      expect(keyMatch).not.toBeNull();
      const decLogs: string[] = [];
      console.log = (...a: unknown[]) => decLogs.push(a.map(String).join(" "));
      let decCode = 1;
      try {
        decCode = await runCli(["decrypt", outEnc, "--key", keyMatch![0]!]);
      } finally {
        console.log = origLog;
      }
      expect(decCode).toBe(0);
      expect(JSON.parse(decLogs.join("\n")).pf).toBe("q4.pdf");

      // Test `crossfoot rollover --json`!
      const rollLogs: string[] = [];
      console.log = (...a: unknown[]) => rollLogs.push(a.map(String).join(" "));
      let rollCode = 1;
      try {
        rollCode = await runCli([
          "rollover",
          "--prior-pdf",
          priorPdf,
          "--prior-xlsx",
          priorXlsx,
          "--pdf",
          curPdf,
          "--xlsx",
          curXlsx,
          "--json",
        ]);
      } finally {
        console.log = origLog;
      }
      expect(rollCode).toBe(0);
      const rollJson = JSON.parse(rollLogs.join("\n")) as { items: unknown[] };
      expect(rollJson.items.length).toBeGreaterThan(0);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
