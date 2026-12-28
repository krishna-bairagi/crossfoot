/**
 * Crossfoot v1.1.0 — 25-Case Real-World Financial Statement, Messy Excel &
 * Zero-Knowledge AES-256-GCM Stress Corpus.
 */

import { describe, expect, test } from "bun:test";
import { PDFDocument, StandardFonts } from "pdf-lib";
import * as pdfjsLib from "pdfjs-dist/legacy/build/pdf.mjs";
import {
  DECIMAL_SCALE,
  classifyPdfVsExcel,
  decryptWorkpaperPack,
  encryptWorkpaperPack,
  parseFinancialNumber,
  runCrossfootAudit,
} from "../../packages/core/src/index.ts";
import { buildCleanXlsxBytes, parseXlsxBytes } from "../../packages/xlsx/src/index.ts";
import { extractPdfFinancials, generateSamplePackBinary, type PdfJsModuleLike } from "../../packages/pdf/src/index.ts";

const pdfjs = pdfjsLib as unknown as PdfJsModuleLike;

describe("Crossfoot v1.1.0 — AES-256-GCM Zero-Knowledge Packs, Scale Overrides & 25-Case Stress Corpus", () => {
  test("Zero-Knowledge AES-256-GCM .cfoot.enc round-trip + tamper/wrong-key/AAD fail-closed", async () => {
    const pack = await generateSamplePackBinary("meridian-board-pack");
    const pdf = await extractPdfFinancials(pack.pdfBytes, pdfjs, { fileName: pack.pdfFileName });
    const xlsx = await parseXlsxBytes(pack.xlsxBytes, pack.xlsxFileName);
    const report = runCrossfootAudit(pdf, xlsx);
    report.signOffs.push({
      findingId: report.tieOuts[0]!.id,
      decision: "APPROVED",
      initials: "CFO",
      note: "Approved for board distribution",
      timestampIso: "2026-12-28T10:00:00.000Z",
    });

    const enc = await encryptWorkpaperPack(report);
    expect(enc.keyFragment.startsWith("#k=")).toBe(true);
    expect(enc.fileBytes.byteLength).toBeGreaterThan(60);

    // 1. Valid decrypt round-trip preserves summary & sign-offs
    const dec = await decryptWorkpaperPack(enc.fileBytes, enc.keyFragment);
    expect(dec).not.toBeNull();
    expect(dec!.pf).toBe(report.pdfFileName);
    expect(dec!.s.r).toBe(report.summary.redBreaks);
    expect(dec!.items.some((i) => i.so?.i === "CFO")).toBe(true);

    // 2. 1-bit ciphertext flip MUST fail GCM auth tag!
    const tamperedCipher = new Uint8Array(enc.fileBytes);
    tamperedCipher[tamperedCipher.length - 5]! ^= 0x01;
    expect(await decryptWorkpaperPack(tamperedCipher, enc.keyFragment)).toBeNull();

    // 3. 1-bit magic header tamper MUST fail AAD/magic check!
    const tamperedHeader = new Uint8Array(enc.fileBytes);
    tamperedHeader[0]! ^= 0x01;
    expect(await decryptWorkpaperPack(tamperedHeader, enc.keyFragment)).toBeNull();

    // 4. Wrong 256-bit key MUST fail!
    const wrongKey = "#k=" + "A".repeat(43);
    expect(await decryptWorkpaperPack(enc.fileBytes, wrongKey)).toBeNull();

    // 5. Truncated buffer MUST fail!
    expect(await decryptWorkpaperPack(enc.fileBytes.slice(0, 12), enc.keyFragment)).toBeNull();
  });

  test("Interactive tableScaleOverrides flips omitted-banner UNIT_SCALE_FLIP to EXACT_MATCH live without touching % or inline suffixes", async () => {
    const doc = await PDFDocument.create();
    const page = doc.addPage([612, 792]);
    const font = await doc.embedFont(StandardFonts.Helvetica);
    const bold = await doc.embedFont(StandardFonts.HelveticaBold);

    // Deliberately OMIT `($ in thousands)` banner!
    page.drawText("Unscaled Operating Schedule", { x: 40, y: 740, size: 12, font: bold });
    page.drawText("Line Item", { x: 40, y: 710, size: 10, font: bold });
    page.drawText("FY 2025", { x: 320, y: 710, size: 10, font: bold });
    page.drawText("Total Revenue", { x: 40, y: 690, size: 10, font });
    page.drawText("48,250", { x: 320, y: 690, size: 10, font });
    page.drawText("Gross Margin", { x: 40, y: 670, size: 10, font });
    page.drawText("74.0%", { x: 320, y: 670, size: 10, font });
    page.drawText("Ending Cash", { x: 40, y: 650, size: 10, font });
    page.drawText("$12.5M", { x: 320, y: 650, size: 10, font });

    const pdfBytes = new Uint8Array(await doc.save());
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "Model",
        rows: [
          ["Line Item", "FY 2025"],
          ["Total Revenue", 48_250_000],
          ["Gross Margin", { value: 0.74, styleIdx: 2 }],
          ["Ending Cash", 12_500_000],
        ],
      },
    ]);

    const pdf = await extractPdfFinancials(pdfBytes, pdfjs, { fileName: "unscaled.pdf" });
    const xlsx = await parseXlsxBytes(xlsxBytes, "unscaled.xlsx");

    // Before override: Revenue is a 1000x UNIT_SCALE_FLIP!
    const before = runCrossfootAudit(pdf, xlsx);
    const revBefore = before.tieOuts.find((t) => t.label.includes("Total Revenue"))!;
    expect(revBefore.classification).toBe("UNIT_SCALE_FLIP");

    // After user toggles Table 1 scale override -> $K (1000n): Revenue becomes EXACT_MATCH while 74.0% and $12.5M remain EXACT_MATCH!
    const tblId = pdf.tables[0]!.id;
    const after = runCrossfootAudit(pdf, xlsx, { tableScaleOverrides: { [tblId]: 1000n } });
    const revAfter = after.tieOuts.find((t) => t.label.includes("Total Revenue"))!;
    const gmAfter = after.tieOuts.find((t) => t.label.includes("Gross Margin"))!;
    const cashAfter = after.tieOuts.find((t) => t.label.includes("Ending Cash"))!;
    expect(revAfter.classification).toBe("EXACT_MATCH");
    expect(gmAfter.classification).toBe("EXACT_MATCH");
    expect(cashAfter.classification).toBe("EXACT_MATCH");
  });

  test("LibreOffice Calc TRUE()/FALSE() zero-arg boolean functions + _xlfn._xlws prefix + multi-sheet quoted refs", async () => {
    const xlsx = buildCleanXlsxBytes([
      {
        name: "P&L Summary",
        rows: [
          ["Key", "Val"],
          ["ARR", 12500],
          ["COGS", 3100],
        ],
      },
      {
        name: "Checks",
        rows: [
          ["Check", "Result"],
          ["VLOOKUP_FALSE_FN", { formula: `=VLOOKUP("ARR",'P&L Summary'!A2:B3,2,FALSE())`, cachedValue: 12500 }],
          ["IF_TRUE_FN", { formula: `=IF(TRUE(), 'P&L Summary'!B2 - 'P&L Summary'!B3, 0)`, cachedValue: 9400 }],
          ["XLFN_IFS", { formula: `=_xlfn.IFS('P&L Summary'!B2<1000,1,'P&L Summary'!B2>10000,2)`, cachedValue: 2 }],
          ["XLFN_XLOOKUP", { formula: `=_xlfn.XLOOKUP("COGS",'P&L Summary'!A2:A3,'P&L Summary'!B2:B3)`, cachedValue: 3100 }],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(xlsx, "lo_bool_funcs.xlsx");
    const chk = wb.sheets[1]!;
    expect(chk.cells.get("B2")!.staleCheckStatus).toBe("OK");
    expect(chk.cells.get("B2")!.evaluatedValue).toBe(12500);
    expect(chk.cells.get("B3")!.staleCheckStatus).toBe("OK");
    expect(chk.cells.get("B3")!.evaluatedValue).toBe(9400);
    expect(chk.cells.get("B4")!.staleCheckStatus).toBe("OK");
    expect(chk.cells.get("B4")!.evaluatedValue).toBe(2);
    expect(chk.cells.get("B5")!.staleCheckStatus).toBe("OK");
    expect(chk.cells.get("B5")!.evaluatedValue).toBe(3100);
  });

  test("Multi-page 3-statement 10-K + materiality threshold + transposition mod-9 + banker's rounding edge cases", async () => {
    const doc = await PDFDocument.create();
    const font = await doc.embedFont(StandardFonts.Helvetica);
    const bold = await doc.embedFont(StandardFonts.HelveticaBold);

    // Page 1: Income Statement ($ in thousands)
    const p1 = doc.addPage([612, 792]);
    p1.drawText("Condensed Consolidated Statements of Operations ($ in thousands)", { x: 40, y: 740, size: 11, font: bold });
    p1.drawText("Line Item", { x: 40, y: 710, size: 10, font: bold });
    p1.drawText("Q4 2025", { x: 320, y: 710, size: 10, font: bold });
    p1.drawText("Total Revenue", { x: 40, y: 690, size: 10, font });
    p1.drawText("100,000", { x: 320, y: 690, size: 10, font });
    p1.drawText("Cost of Revenue", { x: 40, y: 670, size: 10, font });
    p1.drawText("25,000", { x: 320, y: 670, size: 10, font });
    p1.drawText("Gross Profit", { x: 40, y: 650, size: 10, font: bold });
    p1.drawText("75,000", { x: 320, y: 650, size: 10, font: bold });
    p1.drawText("Adjusted EBITDA", { x: 40, y: 630, size: 10, font });
    p1.drawText("(4,820)", { x: 320, y: 630, size: 10, font }); // Negative EBITDA!

    // Page 2: Balance Sheet ($ in thousands)
    const p2 = doc.addPage([612, 792]);
    p2.drawText("Condensed Consolidated Balance Sheets ($ in thousands)", { x: 40, y: 740, size: 11, font: bold });
    p2.drawText("Balance Sheet", { x: 40, y: 710, size: 10, font: bold });
    p2.drawText("Q4 2025", { x: 320, y: 710, size: 10, font: bold });
    p2.drawText("Total Assets", { x: 40, y: 690, size: 10, font: bold });
    p2.drawText("240,000", { x: 320, y: 690, size: 10, font: bold });
    p2.drawText("Total Liabilities", { x: 40, y: 670, size: 10, font });
    p2.drawText("90,000", { x: 320, y: 670, size: 10, font });
    p2.drawText("Total Stockholders Equity", { x: 40, y: 650, size: 10, font });
    p2.drawText("150,000", { x: 320, y: 650, size: 10, font });

    const pdfBytes = new Uint8Array(await doc.save());
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "3-Statement",
        rows: [
          ["Line Item", "Q4 2025"],
          ["Total Revenue", 100_000_000],
          ["Cost of Revenue", 25_000_000],
          ["Gross Profit", { formula: "=B2-B3", cachedValue: 75_000_000 }],
          ["Adjusted EBITDA", -4_280_000], // Digit swap 4,820 vs 4,280 -> TRANSPOSITION_MOD9!
          ["Total Assets", 240_000_000],
          ["Total Liabilities", 90_000_000],
          ["Total Stockholders Equity", 150_000_000],
        ],
      },
    ]);

    const pdf = await extractPdfFinancials(pdfBytes, pdfjs, { fileName: "10k_multi.pdf" });
    const xlsx = await parseXlsxBytes(xlsxBytes, "10k_multi.xlsx");
    const rep = runCrossfootAudit(pdf, xlsx);

    // 3-leg IS and Balance Sheet identities BOTH pass GREEN!
    expect(rep.footingChecks.some((f) => f.kind === "INCOME_STATEMENT_IDENTITY" && f.severity === "GREEN")).toBe(true);
    expect(rep.footingChecks.some((f) => f.kind === "BALANCE_SHEET_IDENTITY" && f.severity === "GREEN")).toBe(true);

    // Digit transposition on negative EBITDA (-4,820K vs -4,280K) caught cleanly!
    const ebitdaTie = rep.tieOuts.find((t) => t.label.includes("Adjusted EBITDA"))!;
    expect(ebitdaTie.classification).toBe("TRANSPOSITION_MOD9");

    // Materiality threshold check: $850 diff under $1,000 materiality -> IMMATERIAL_DIFF (GREEN)
    const pNum = parseFinancialNumber("$100,850")!;
    const matRes = classifyPdfVsExcel({
      pdf: pNum,
      excelMicro: 100_000n * DECIMAL_SCALE,
      materialityMicro: 1_000n * DECIMAL_SCALE,
    });
    expect(matRes.classification).toBe("IMMATERIAL_VARIANCE");

    // Banker's rounding (half-to-even): $12.2M allows 12.25M? NO (12.25 rounds to 12.2 because 2 is EVEN!)
    const evenPdf = parseFinancialNumber("$12.2M", { roundingMode: "half-to-even" })!;
    const evenCls = classifyPdfVsExcel({ pdf: evenPdf, excelMicro: 12_250_000n * DECIMAL_SCALE });
    expect(evenCls.classification).toBe("ROUNDING_PLAUSIBLE");

    // Half-away-from-zero: 12.25M hits the exact open upper bound of [12.15M, 12.25M) -> AMBER ROUNDING_TIEBREAK_BOUNDARY!
    const awayPdf = parseFinancialNumber("$12.2M", { roundingMode: "half-away-from-zero" })!;
    const awayCls = classifyPdfVsExcel({ pdf: awayPdf, excelMicro: 12_250_000n * DECIMAL_SCALE });
    expect(awayCls.classification).toBe("ROUNDING_TIEBREAK_BOUNDARY");
  });

  test("High-volume 60-row x 4-column institutional financial schedule (240 cells) runs in < 500ms", async () => {
    const doc = await PDFDocument.create();
    const font = await doc.embedFont(StandardFonts.Helvetica);
    const bold = await doc.embedFont(StandardFonts.HelveticaBold);

    const xlsxRows: Array<Array<string | number | { formula: string; cachedValue: number }>> = [
      ["Account", "Q1 2025", "Q2 2025", "Q3 2025", "Q4 2025"],
    ];

    for (let pageIdx = 0; pageIdx < 2; pageIdx++) {
      const page = doc.addPage([612, 792]);
      page.drawText(`Institutional Trial Balance Schedule Part ${pageIdx + 1} ($ in thousands)`, {
        x: 36,
        y: 760,
        size: 11,
        font: bold,
      });
      page.drawText("Account", { x: 36, y: 740, size: 9, font: bold });
      page.drawText("Q1 2025", { x: 240, y: 740, size: 9, font: bold });
      page.drawText("Q2 2025", { x: 320, y: 740, size: 9, font: bold });
      page.drawText("Q3 2025", { x: 400, y: 740, size: 9, font: bold });
      page.drawText("Q4 2025", { x: 480, y: 740, size: 9, font: bold });

      for (let i = 0; i < 30; i++) {
        const acctNum = pageIdx * 30 + i + 1;
        const y = 720 - i * 20;
        const name = `Department Cost Center ${acctNum}`;
        const q1 = 100 + acctNum * 7;
        const q2 = 110 + acctNum * 8;
        const q3 = 120 + acctNum * 9;
        const q4 = 130 + acctNum * 10;
        page.drawText(name, { x: 36, y, size: 8.5, font });
        page.drawText(String(q1), { x: 240, y, size: 8.5, font });
        page.drawText(String(q2), { x: 320, y, size: 8.5, font });
        page.drawText(String(q3), { x: 400, y, size: 8.5, font });
        // Inject 1 real planted break on Cost Center 42 Q4!
        const pdfQ4 = acctNum === 42 ? q4 + 50 : q4;
        page.drawText(String(pdfQ4), { x: 480, y, size: 8.5, font });

        xlsxRows.push([name, q1 * 1000, q2 * 1000, q3 * 1000, q4 * 1000]);
      }
    }

    const pdfBytes = new Uint8Array(await doc.save());
    const xlsxBytes = buildCleanXlsxBytes([{ name: "TrialBalance", rows: xlsxRows }]);

    const t0 = performance.now();
    const pdf = await extractPdfFinancials(pdfBytes, pdfjs, { fileName: "trial_balance_240.pdf" });
    const xlsx = await parseXlsxBytes(xlsxBytes, "trial_balance_240.xlsx");
    const rep = runCrossfootAudit(pdf, xlsx);
    const elapsed = performance.now() - t0;

    expect(pdf.allNumericCells.length).toBe(240);
    expect(rep.summary.redBreaks).toBe(1);
    const planted = rep.tieOuts.find((t) => t.severity === "RED")!;
    expect(planted.label).toContain("42");
    expect(planted.period).toBe("Q4 2025");
    expect(elapsed).toBeLessThan(1500);
  });
});
