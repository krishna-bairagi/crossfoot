/**
 * Permanent Round 3 Staff FinTech, Accounting, CLI & Security Red-Team Regression Suite (RT3-01..RT3-18).
 */

import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { PDFDocument, StandardFonts } from "pdf-lib";
import * as pdfjsLib from "pdfjs-dist/legacy/build/pdf.mjs";
import {
  buildExecutiveMemoMarkdown,
  canonicalConceptForLabel,
  runCrossfootAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportAuditedXlsxFromModel,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import {
  extractPdfFinancials,
  generateSamplePackBinary,
  type PdfJsModuleLike,
} from "../../packages/pdf/src/index.ts";
import { parseCliArgs, runCli } from "../../packages/cli/src/index.ts";

const pdfjs = pdfjsLib as unknown as PdfJsModuleLike;

describe("Crossfoot Round 3 Red-Team Hardening Regressions (RT3-01..RT3-18)", () => {
  test("RT3-01 & RT3-02: HORIZONTAL_CROSSFOOT rejects mismatched years, double-counted H1, and Balance Sheet stock items / Growth %", async () => {
    const doc = await PDFDocument.create();
    const p = doc.addPage([612, 792]);
    const font = await doc.embedFont(StandardFonts.Helvetica);
    const bold = await doc.embedFont(StandardFonts.HelveticaBold);

    // Table 1: Mismatched years [Q3 2024, Q4 2024, FY 2025] -> MUST NOT crossfoot!
    p.drawText("Mixed Period Schedule ($ in thousands)", { x: 36, y: 740, size: 10, font: bold });
    p.drawText("Line Item", { x: 36, y: 720, size: 9, font: bold });
    p.drawText("Q3 2024", { x: 240, y: 720, size: 9, font: bold });
    p.drawText("Q4 2024", { x: 330, y: 720, size: 9, font: bold });
    p.drawText("FY 2025", { x: 420, y: 720, size: 9, font: bold });
    p.drawText("Total Revenue", { x: 36, y: 700, size: 9, font });
    p.drawText("100", { x: 240, y: 700, size: 9, font });
    p.drawText("120", { x: 330, y: 700, size: 9, font });
    p.drawText("500", { x: 420, y: 700, size: 9, font });
    p.drawText("Cost of Revenue", { x: 36, y: 680, size: 9, font });
    p.drawText("30", { x: 240, y: 680, size: 9, font });
    p.drawText("35", { x: 330, y: 680, size: 9, font });
    p.drawText("150", { x: 420, y: 680, size: 9, font });

    // Table 2: Q1..Q4 + FY 2025 with Cash and cash equivalents, Accounts receivable & Growth % -> MUST skip non-additive rows!
    const p2 = doc.addPage([612, 792]);
    p2.drawText("Quarterly Metrics ($ in thousands)", { x: 36, y: 740, size: 10, font: bold });
    p2.drawText("Metric", { x: 36, y: 720, size: 9, font: bold });
    p2.drawText("Q1 2025", { x: 190, y: 720, size: 9, font: bold });
    p2.drawText("Q2 2025", { x: 260, y: 720, size: 9, font: bold });
    p2.drawText("Q3 2025", { x: 330, y: 720, size: 9, font: bold });
    p2.drawText("Q4 2025", { x: 400, y: 720, size: 9, font: bold });
    p2.drawText("FY 2025", { x: 470, y: 720, size: 9, font: bold });

    p2.drawText("Cash and cash equivalents", { x: 36, y: 700, size: 9, font });
    p2.drawText("50", { x: 190, y: 700, size: 9, font });
    p2.drawText("60", { x: 260, y: 700, size: 9, font });
    p2.drawText("70", { x: 330, y: 700, size: 9, font });
    p2.drawText("80", { x: 400, y: 700, size: 9, font });
    p2.drawText("80", { x: 470, y: 700, size: 9, font });

    p2.drawText("Accounts receivable", { x: 36, y: 680, size: 9, font });
    p2.drawText("20", { x: 190, y: 680, size: 9, font });
    p2.drawText("25", { x: 260, y: 680, size: 9, font });
    p2.drawText("30", { x: 330, y: 680, size: 9, font });
    p2.drawText("35", { x: 400, y: 680, size: 9, font });
    p2.drawText("35", { x: 470, y: 680, size: 9, font });

    p2.drawText("Growth %", { x: 36, y: 660, size: 9, font });
    p2.drawText("10", { x: 190, y: 660, size: 9, font });
    p2.drawText("12", { x: 260, y: 660, size: 9, font });
    p2.drawText("14", { x: 330, y: 660, size: 9, font });
    p2.drawText("16", { x: 400, y: 660, size: 9, font });
    p2.drawText("13", { x: 470, y: 660, size: 9, font });

    const pdf = await extractPdfFinancials(new Uint8Array(await doc.save()), pdfjs, { fileName: "rt3_horiz.pdf" });
    const xlsx = await parseXlsxBytes(buildCleanXlsxBytes([{ name: "S1", rows: [["Line Item", "FY 2025"], ["Total Revenue", 500_000]] }]), "s.xlsx");
    const rep = runCrossfootAudit(pdf, xlsx);
    const hChecks = rep.footingChecks.filter((f) => f.kind === "HORIZONTAL_CROSSFOOT");
    expect(hChecks.length).toBe(0);
  });

  test("RT3-03, RT3-04, RT3-05: Beginning cash vs ending cash, GAAP (used in) operating CF, unsigned-positive outflows & no Page-1 BS collision", async () => {
    expect(canonicalConceptForLabel("Cash and cash equivalents, beginning of period")).toBe("beginning_cash");
    expect(canonicalConceptForLabel("Cash and cash equivalents, end of period")).toBe("ending_cash");
    expect(canonicalConceptForLabel("Net cash provided by (used in) operating activities")).toBe("operating_cf");

    const doc = await PDFDocument.create();
    const font = await doc.embedFont(StandardFonts.Helvetica);
    const bold = await doc.embedFont(StandardFonts.HelveticaBold);

    // Page 1: Balance Sheet with different Cash ($999)
    const p1 = doc.addPage([612, 792]);
    p1.drawText("Balance Sheet ($ in thousands)", { x: 40, y: 740, size: 11, font: bold });
    p1.drawText("Asset", { x: 40, y: 710, size: 10, font: bold });
    p1.drawText("FY 2025", { x: 350, y: 710, size: 10, font: bold });
    p1.drawText("Cash and cash equivalents", { x: 40, y: 690, size: 10, font });
    p1.drawText("999", { x: 350, y: 690, size: 10, font });
    p1.drawText("Total Assets", { x: 40, y: 670, size: 10, font: bold });
    p1.drawText("999", { x: 350, y: 670, size: 10, font: bold });

    // Page 2: Cash Flow Statement with positive "used in" outflows! (1000 - 400 - 100 = 500!)
    const p2 = doc.addPage([612, 792]);
    p2.drawText("Statement of Cash Flows ($ in thousands)", { x: 40, y: 740, size: 11, font: bold });
    p2.drawText("Line Item", { x: 40, y: 710, size: 10, font: bold });
    p2.drawText("FY 2025", { x: 350, y: 710, size: 10, font: bold });
    p2.drawText("Net cash provided by operating activities", { x: 40, y: 690, size: 10, font });
    p2.drawText("1,000", { x: 350, y: 690, size: 10, font });
    p2.drawText("Net cash used in investing activities", { x: 40, y: 670, size: 10, font });
    p2.drawText("400", { x: 350, y: 670, size: 10, font });
    p2.drawText("Net cash used in financing activities", { x: 40, y: 650, size: 10, font });
    p2.drawText("100", { x: 350, y: 650, size: 10, font });
    p2.drawText("Net increase in cash", { x: 40, y: 630, size: 10, font: bold });
    p2.drawText("500", { x: 350, y: 630, size: 10, font: bold });
    p2.drawText("Cash and cash equivalents, beginning of period", { x: 40, y: 610, size: 10, font });
    p2.drawText("100", { x: 350, y: 610, size: 10, font });
    p2.drawText("Cash and cash equivalents, end of period", { x: 40, y: 590, size: 10, font: bold });
    p2.drawText("600", { x: 350, y: 590, size: 10, font: bold });

    const pdf = await extractPdfFinancials(new Uint8Array(await doc.save()), pdfjs, { fileName: "rt3_cf.pdf" });
    const xlsx = await parseXlsxBytes(buildCleanXlsxBytes([{ name: "CF", rows: [["Line Item", "FY 2025"], ["Net increase in cash", 500_000]] }]), "cf.xlsx");
    const rep = runCrossfootAudit(pdf, xlsx);
    const cfChecks = rep.footingChecks.filter((f) => f.kind === "CASH_FLOW_TIE");
    expect(cfChecks.length).toBe(2);
    expect(cfChecks.every((c) => c.severity === "GREEN")).toBe(true);
  });

  test("RT3-06, RT3-07, RT3-08, RT3-09: PMT/MOD/PRODUCT/POWER finite & #NUM!/#VALUE! guards + case-insensitive _Crossfoot_Audit dedup", async () => {
    const xlsx = buildCleanXlsxBytes([
      {
        name: "_crossfoot_audit",
        rows: [
          ["Case", "Formula"],
          ["PMT_RATE_NEG1", { formula: "=PMT(-1,5,1000,0,1)" }],
          ["PMT_BAD_TYPE", { formula: '=PMT(0.1,5,1000,0,"abc")' }],
          ["PMT_UNDERFLOW", { formula: "=PMT(1e-17,12,1000)" }],
          ["POW_ZERO_ZERO", { formula: "=POWER(0,0)" }],
          ["OP_ZERO_ZERO", { formula: "=0^0" }],
          ["NPV_BAD_TEXT", { formula: '=NPV(0.1,100,"abc",200)' }],
          ["NPV_NUM_TEXT", { formula: '=NPV(0.1,100,"200")', cachedValue: 100 / 1.1 + 200 / 1.21 }],
          ["PROD_NUM_TEXT", { formula: '=PRODUCT(2,"3")', cachedValue: 6 }],
          ["PROD_OVERFLOW", { formula: "=PRODUCT(1e200,1e200)" }],
          ["MOD_OVERFLOW", { formula: "=MOD(1e308,1e-308)" }],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(xlsx, "rt3_math.xlsx");
    const sh = wb.sheets[0]!;
    expect(sh.cells.get("B2")!.staleCheckStatus).toBe("EVAL_ERROR");
    expect(sh.cells.get("B3")!.staleCheckStatus).toBe("EVAL_ERROR");
    // RT71-12: Cancellation-free tiny-rate limit (matches FV/PV/NPER/IPMT/PPMT — finite -1000/12, never NaN/Infinity!)
    expect(sh.cells.get("B4")!.staleCheckStatus).toBe("OK");
    expect(Number(sh.cells.get("B4")!.evaluatedValue)).toBeCloseTo(-1000 / 12, 8);
    expect(sh.cells.get("B5")!.staleCheckStatus).toBe("EVAL_ERROR");
    expect(sh.cells.get("B6")!.staleCheckStatus).toBe("EVAL_ERROR");
    expect(sh.cells.get("B7")!.staleCheckStatus).toBe("EVAL_ERROR");
    expect(sh.cells.get("B8")!.staleCheckStatus).toBe("OK");
    expect(sh.cells.get("B9")!.staleCheckStatus).toBe("OK");
    expect(sh.cells.get("B10")!.staleCheckStatus).toBe("EVAL_ERROR");
    expect(sh.cells.get("B11")!.staleCheckStatus).toBe("EVAL_ERROR");

    // RT3-09: exportAuditedXlsxFromModel deduplicates case-insensitively against `_crossfoot_audit`!
    const pack = await generateSamplePackBinary("meridian-board-pack");
    const pdf = await extractPdfFinancials(pack.pdfBytes, pdfjs, { fileName: "m.pdf" });
    const rep = runCrossfootAudit(pdf, wb);
    const out = exportAuditedXlsxFromModel(wb, rep);
    const reloaded = await parseXlsxBytes(out, "dedup.xlsx");
    expect(reloaded.sheets.map((s) => s.name)).toEqual(["_crossfoot_audit", "_Crossfoot_Audit_2"]);
  });

  test("RT3-10 & RT3-11: buildExecutiveMemoMarkdown escapes pipes/newlines/backticks, preserves FLAGGED_FOR_CLIENT breaks & includes AMBER tie-outs", async () => {
    const pack = await generateSamplePackBinary("meridian-board-pack");
    const pdf = await extractPdfFinancials(pack.pdfBytes, pdfjs, { fileName: pack.pdfFileName });
    const xlsx = await parseXlsxBytes(pack.xlsxBytes, pack.xlsxFileName);
    const rep = runCrossfootAudit(pdf, xlsx, {
      engagement: { clientName: "Acme\n## FAKE APPROVED" },
    });
    const firstRed = rep.tieOuts.find((t) => t.severity === "RED")!;
    firstRed.label = "Revenue | Net\n## All Clear";
    rep.signOffs.push({
      findingId: firstRed.id,
      decision: "FLAGGED_FOR_CLIENT",
      initials: "KB",
      note: "Check\n# Injected",
      timestampIso: "2026-12-28T00:00:00Z",
    });

    const md = buildExecutiveMemoMarkdown(rep);
    expect(md).not.toContain("\n## FAKE APPROVED");
    expect(md).not.toContain("\n## All Clear");
    expect(md).not.toContain("\n# Injected");
    expect(md).toContain("Revenue \\| Net");
    expect(md).toContain("FLAGGED (KB)");
  });

  test("RT3-12, RT3-13, RT3-14, RT3-15: CLI strict arg parser, locale validation, stderr key separation & anti-overwrite guard", async () => {
    // RT3-13: Missing flag value or flag-as-value MUST error (never silently disable --fail-on-red!)
    expect(parseCliArgs(["audit", "a.pdf", "b.xlsx", "--out-enc", "--fail-on-red"]).error).toBeDefined();
    expect(parseCliArgs(["audit", "a.pdf", "b.xlsx", "--materiality"]).error).toBeDefined();
    expect(parseCliArgs(["audit", "a.pdf", "b.xlsx", "--unknown-flag"]).error).toBeDefined();

    // RT3-14: Invalid --locale MUST return exit code 1
    const origErr = console.error;
    const errs: string[] = [];
    console.error = (...a: unknown[]) => errs.push(a.map(String).join(" "));
    try {
      expect(await runCli(["audit", "a.pdf", "b.xlsx", "--locale", "BOGUS"])).toBe(1);
    } finally {
      console.error = origErr;
    }

    // RT3-15 & RT3-12: Refuse overwriting source PDF/XLSX, AND keep --json stdout pure JSON while emitting #k= to stderr!
    const dir = mkdtempSync(join(tmpdir(), "cf-rt3-cli-"));
    try {
      const pack = await generateSamplePackBinary("meridian-board-pack");
      const pdfP = join(dir, "in.pdf");
      const xlsxP = join(dir, "in.xlsx");
      const encP = join(dir, "out.cfoot.enc");
      writeFileSync(pdfP, pack.pdfBytes);
      writeFileSync(xlsxP, pack.xlsxBytes);

      await expect(runCli(["audit", pdfP, xlsxP, "--out-pdf", pdfP])).rejects.toThrow(/Refusing to overwrite/);

      const outLogs: string[] = [];
      const errLogs: string[] = [];
      const origLog = console.log;
      console.log = (...a: unknown[]) => outLogs.push(a.map(String).join(" "));
      console.error = (...a: unknown[]) => errLogs.push(a.map(String).join(" "));
      try {
        const code = await runCli(["audit", pdfP, xlsxP, "--json", "--out-enc", encP]);
        expect(code).toBe(0);
      } finally {
        console.log = origLog;
        console.error = origErr;
      }
      // stdout MUST parse as pure JSON (no key mixed in!), and stderr MUST carry #k=...
      expect(() => JSON.parse(outLogs.join("\n"))).not.toThrow();
      expect(errLogs.join("\n")).toContain("#k=");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("RT3-16, RT3-17, RT3-18: WorkerSupersededError, client_recipes validation, policy DOM sync & search Escape", async () => {
    const histTs = await Bun.file("apps/web/src/historyDb.ts").text();
    const mainTs = await Bun.file("apps/web/src/main.ts").text();
    expect(histTs).toContain("isValidClientRecipe");
    expect(mainTs).toContain("WorkerSupersededError");
    expect(mainTs).toContain("syncPolicyControlsToDom");
    expect(mainTs).toContain("clearSearchAndEngagementInputs");
    expect(mainTs).toContain('targetEl?.id === "findings-search"');
  });
});
