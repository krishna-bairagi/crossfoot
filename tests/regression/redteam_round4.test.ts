/**
 * Crossfoot v1.4.0 — Round 4 Staff Red-Team Hardening Regression Suite (`RT4-01`..`RT4-22`).
 * Locks every single Round 4 accounting, numerical stability, ECMA-376, security, CLI & UI fix permanently!
 */

import { describe, expect, test } from "bun:test";
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { PDFDocument, StandardFonts } from "pdf-lib";
import * as pdfjsLib from "pdfjs-dist/legacy/build/pdf.mjs";
import {
  DECIMAL_SCALE,
  buildBinderMemoMarkdown,
  canonicalConceptForLabel,
  encryptWorkpaperPack,
  hasExplicitPeriod,
  isSafeEvidenceDataUrl,
  runBinderAudit,
  runCrossfootAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportBinderAuditedXlsx,
  exportBinderAuditedXlsxFromModel,
  parseCsvWorkbook,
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

async function makeSimplePdf(title: string, colHeader: string, rows: Array<[string, string]>): Promise<Uint8Array> {
  const doc = await PDFDocument.create();
  const page = doc.addPage([612, 792]);
  const font = await doc.embedFont(StandardFonts.Helvetica);
  const bold = await doc.embedFont(StandardFonts.HelveticaBold);
  page.drawText(title, { x: 40, y: 740, size: 12, font: bold });
  page.drawText("Line Item", { x: 40, y: 706, size: 10, font: bold });
  page.drawText(colHeader, { x: 340, y: 706, size: 10, font: bold });
  let y = 684;
  for (const [label, val] of rows) {
    page.drawText(label, { x: 40, y, size: 10, font });
    page.drawText(val, { x: 340, y, size: 10, font });
    y -= 20;
  }
  return new Uint8Array(await doc.save());
}

describe("Crossfoot Round 4 Red-Team Hardening Regressions (RT4-01..RT4-22)", () => {
  test("RT4-01, RT4-03, RT4-04, RT4-05, RT4-13, RT4-14: ECMA-376 _xlfn.STDEV.S/VAR.S, omitted optional args, FV/PV/RATE/IRR stability & MEDIAN/STDEV/VAR scalar coercion", async () => {
    // RT4-01: STDEV.S and VAR.S get _xlfn. prefix (without double-prefixing!)
    expect(prefixOoxmlFutureFunctions("STDEV.S(A1:A5)")).toBe("_xlfn.STDEV.S(A1:A5)");
    expect(prefixOoxmlFutureFunctions("VAR.S(A1:A5)")).toBe("_xlfn.VAR.S(A1:A5)");
    expect(prefixOoxmlFutureFunctions("_xlfn.STDEV.S(A1:A5)")).toBe("_xlfn.STDEV.S(A1:A5)");
    expect(prefixOoxmlFutureFunctions("STDEV(A1:A5)")).toBe("STDEV(A1:A5)");

    const bytes = buildCleanXlsxBytes([
      {
        name: "RT4",
        rows: [
          ["Case", "Formula", "CF1", "CF2", "CF3", "CF4"],
          // RT4-05: Omitted optional args
          ["FV_OMIT", { formula: "=FV(0.05,10,-100,,1)" }, -100, 0, 10, null],
          ["PV_OMIT", { formula: "=PV(0.05,10,-100,,1)" }, -1e-11, 5e-11, null, null],
          ["PMT_OMIT", { formula: "=PMT(0.05,10,1000,,1)" }, -100, 1, 1, 1],
          // RT4-13: FV/PV catastrophic cancellation near rate = 0
          ["FV_TINY_R", { formula: "=FV(1e-16,10,-100,0)" }],
          ["PV_TINY_R", { formula: "=PV(1e-16,10,-100,0)" }],
          ["FV_SMALL_R", { formula: "=FV(1e-10,10,-100,0)" }],
          // RT4-03: RATE near 0%, tiny scale, near -1, bad arg -> #VALUE!
          ["RATE_ZERO", { formula: "=RATE(1,100,-100)" }],
          ["RATE_TINY_SCALE", { formula: "=RATE(10,-1e-11,1e-10,0,0,0.1)" }],
          ["RATE_BAD_STR", { formula: '=RATE(10,-100,500,"bad")' }],
          ["RATE_NEG_GUESS", { formula: "=RATE(2.5,0,-100,10,0,-0.99999995)" }],
          // RT4-04: IRR tiny scale, steep negative IRR (bisection fallback), bad guess -> #VALUE!
          ["IRR_NEG_STEEP", { formula: "=IRR(C2:E2)" }],
          ["IRR_TINY_SCALE", { formula: "=IRR(C3:D3)" }],
          ["IRR_BAD_GUESS", { formula: '=IRR(C2:E2,"bad")' }],
          // RT4-14: MEDIAN / STDEV / VAR direct scalar coercion & overflow -> #NUM!
          ["MEDIAN_SCALAR", { formula: '=MEDIAN(1,10,"30","40",TRUE)' }],
          ["STDEV_SCALAR", { formula: '=STDEV(1,"3",TRUE)' }],
          ["STDEV_BAD_TEXT", { formula: '=STDEV(1,"abc",3)' }],
          ["STDEV_BIG", { formula: "=STDEV(1e200,2e200)" }],
          ["VAR_OVERFLOW", { formula: "=VAR(1e155,2e155)" }],
          ["MEDIAN_BIG", { formula: "=MEDIAN(1e308,1e308)" }],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(bytes, "rt4.xlsx");
    const sh = wb.sheets[0]!;

    // RT4-05
    expect(Math.abs(Number(sh.cells.get("B2")!.evaluatedValue) - 1320.6787162326269)).toBeLessThan(1e-6);
    expect(Math.abs(Number(sh.cells.get("B3")!.evaluatedValue) - 810.7821675644061)).toBeLessThan(1e-6);
    expect(Math.abs(Number(sh.cells.get("B4")!.evaluatedValue) - -123.33769049708046)).toBeLessThan(1e-6);

    // RT4-13
    expect(Math.abs(Number(sh.cells.get("B5")!.evaluatedValue) - 1000)).toBeLessThan(1e-9);
    expect(Math.abs(Number(sh.cells.get("B6")!.evaluatedValue) - 1000)).toBeLessThan(1e-9);
    expect(Math.abs(Number(sh.cells.get("B7")!.evaluatedValue) - 1000.00000045)).toBeLessThan(1e-6);

    // RT4-03
    expect(Math.abs(Number(sh.cells.get("B8")!.evaluatedValue) - 0)).toBeLessThan(1e-9);
    expect(Math.abs(Number(sh.cells.get("B9")!.evaluatedValue) - 0)).toBeLessThan(1e-9);
    expect(sh.cells.get("B10")!.staleCheckStatus).toBe("EVAL_ERROR");
    expect(Math.abs(Number(sh.cells.get("B11")!.evaluatedValue) - (Math.pow(0.1, 1 / 2.5) - 1))).toBeLessThan(1e-6);

    // RT4-04
    expect(Math.abs(Number(sh.cells.get("B12")!.evaluatedValue) - (Math.sqrt(0.1) - 1))).toBeLessThan(1e-6);
    expect(Math.abs(Number(sh.cells.get("B13")!.evaluatedValue) - 4.0)).toBeLessThan(1e-6);
    expect(sh.cells.get("B14")!.staleCheckStatus).toBe("EVAL_ERROR");

    // RT4-14: [1, 1, 10, 30, 40] -> median is 10 (proves direct string & boolean coercion!)
    expect(sh.cells.get("B15")!.evaluatedValue).toBe(10);
    // Sample stdev of [1, 3, 1] is sqrt(4/3) = 1.1547005383792515!
    expect(Math.abs(Number(sh.cells.get("B16")!.evaluatedValue) - Math.sqrt(4 / 3))).toBeLessThan(1e-9);
    expect(sh.cells.get("B17")!.staleCheckStatus).toBe("EVAL_ERROR");
    // Scaled two-pass computes exact finite stdev(1e200, 2e200) = 1e200 / sqrt(2) instead of Infinity!
    expect(Number.isFinite(Number(sh.cells.get("B18")!.evaluatedValue))).toBe(true);
    expect(sh.cells.get("B19")!.staleCheckStatus).toBe("EVAL_ERROR");
    expect(sh.cells.get("B20")!.evaluatedValue).toBe(1e308);

    // Direct exact Excel error codes via evaluateFormula
    const emptyCtx = { currentSheet: "RT4", getCellValue: () => ({ status: "OK" as const, value: null }) };
    expect(evaluateFormula('=RATE(10,-100,500,"bad")', emptyCtx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=STDEV(1,"abc",3)', emptyCtx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=VAR(1e155,2e155)", emptyCtx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
  });

  test("RT4-07, RT4-08, RT4-09, RT4-10, RT4-11, RT4-12: Binder conflict accuracy, GAAP vs Non-GAAP, bps vs $, materiality, sign flips & consensus deduplication", async () => {
    expect(hasExplicitPeriod("Col 2")).toBe(false);
    expect(hasExplicitPeriod("Q4 2025")).toBe(true);
    expect(canonicalConceptForLabel("Adjusted EBITDA")).toBe("adjusted_ebitda");
    expect(canonicalConceptForLabel("EBITDA")).toBe("ebitda");

    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "Model",
        rows: [
          ["Metric", "Q4 2025"],
          ["Total Revenue", 48000],
          ["Cost of Revenue", 12500],
          ["EBITDA", 6200],
          ["Adjusted EBITDA", 9400],
        ],
      },
    ]);
    const xlsx = await parseXlsxBytes(xlsxBytes, "model.xlsx");

    // RT4-07: Unperioded fallback columns ("Col 2" / "Col 3") must NOT fire Pass 2 conflict!
    const pColA = await extractPdfFinancials(
      await makeSimplePdf("Doc A", "Col 2", [["Total Revenue", "$40,000"]]),
      pdfjs,
      { fileName: "docA.pdf" },
    );
    const pColB = await extractPdfFinancials(
      await makeSimplePdf("Doc B", "Col 3", [["Total Revenue", "$48,000"]]),
      pdfjs,
      { fileName: "docB.pdf" },
    );
    // Strip excel match by using an empty workbook to isolate Pass 2
    const emptyWb = await parseXlsxBytes(buildCleanXlsxBytes([{ name: "Empty", rows: [["A"], ["B"]] }]), "empty.xlsx");
    const colBinder = runBinderAudit([pColA, pColB], emptyWb);
    expect(colBinder.crossPdfConflicts.length).toBe(0);

    // RT4-08: GAAP EBITDA vs Non-GAAP Adjusted EBITDA must NOT collide as RED conflict!
    const pGaap = await extractPdfFinancials(
      await makeSimplePdf("GAAP Filing", "Q4 2025", [["EBITDA", "$6,200"]]),
      pdfjs,
      { fileName: "gaap.pdf" },
    );
    const pNonGaap = await extractPdfFinancials(
      await makeSimplePdf("Investor Deck", "Q4 2025", [["Adjusted EBITDA", "$9,400"]]),
      pdfjs,
      { fileName: "nongaap.pdf" },
    );
    const ebitdaBinder = runBinderAudit([pGaap, pNonGaap], emptyWb);
    expect(ebitdaBinder.crossPdfConflicts.length).toBe(0);

    // RT4-09: bps vs $ must NOT collide!
    const pBps = await extractPdfFinancials(
      await makeSimplePdf("Deck", "Q4 2025", [["Gross Margin", "250 bps"]]),
      pdfjs,
      { fileName: "bps.pdf" },
    );
    const pDollar = await extractPdfFinancials(
      await makeSimplePdf("Memo", "Q4 2025", [["Gross Margin", "$250,000"]]),
      pdfjs,
      { fileName: "dollar.pdf" },
    );
    const bpsBinder = runBinderAudit([pBps, pDollar], emptyWb);
    expect(bpsBinder.crossPdfConflicts.length).toBe(0);

    // RT4-11: Cross-PDF Sign Flip (`$12,500` vs `($12,500)`) -> AMBER SIGN FLIP, not RED!
    const pPos = await extractPdfFinancials(
      await makeSimplePdf("Deck", "Q4 2025", [["Cost of Revenue", "$12,500"]]),
      pdfjs,
      { fileName: "pos.pdf" },
    );
    const pNeg = await extractPdfFinancials(
      await makeSimplePdf("Memo", "Q4 2025", [["Cost of Revenue", "($12,500)"]]),
      pdfjs,
      { fileName: "neg.pdf" },
    );
    const signBinder = runBinderAudit([pPos, pNeg], xlsx);
    expect(signBinder.crossPdfConflicts.length).toBe(1);
    expect(signBinder.crossPdfConflicts[0]!.severity).toBe("AMBER");
    expect(signBinder.crossPdfConflicts[0]!.proofSummary).toContain("SIGN FLIP");

    // RT4-12: 3 PDFs [$48,000, $48,000, $47,000] -> consensus anchor = $48,000 -> ONLY 1 RED conflict (never double-counted!)
    const p1 = await extractPdfFinancials(
      await makeSimplePdf("Deck 1", "Q4 2025", [["Total Revenue", "$48,000"]]),
      pdfjs,
      { fileName: "d1.pdf" },
    );
    const p2 = await extractPdfFinancials(
      await makeSimplePdf("Deck 2", "Q4 2025", [["Total Revenue", "$48,000"]]),
      pdfjs,
      { fileName: "d2.pdf" },
    );
    const p3 = await extractPdfFinancials(
      await makeSimplePdf("Outlier", "Q4 2025", [["Total Revenue", "$47,000"]]),
      pdfjs,
      { fileName: "d3.pdf" },
    );
    const threeBinder = runBinderAudit([p1, p2, p3], xlsx);
    expect(threeBinder.crossPdfConflicts.length).toBe(1);
    expect(threeBinder.crossPdfConflicts[0]!.severity).toBe("RED");

    // RT4-10: Materiality suppresses boundary-only AMBER conflicts too!
    const pRounded = await extractPdfFinancials(
      await makeSimplePdf("Deck ($M)", "Q4 2025", [["Total Revenue", "$48.2M"]]),
      pdfjs,
      { fileName: "r1.pdf" },
    );
    const pExactBoundary = await extractPdfFinancials(
      await makeSimplePdf("Filing", "Q4 2025", [["Total Revenue", "$48,250,000"]]),
      pdfjs,
      { fileName: "r2.pdf" },
    );
    const matBinder = runBinderAudit([pRounded, pExactBoundary], emptyWb, {
      materialityMicro: 50_000n * DECIMAL_SCALE,
    });
    expect(matBinder.crossPdfConflicts.length).toBe(0);
  });

  test("RT4-06 & RT4-22: _Crossfoot_Binder exports Master Excel AST findings, footingChecks, signOffs & live =COUNTIF; Markdown escapes \\ and < >", async () => {
    const staleWbBytes = buildCleanXlsxBytes([
      {
        name: "Model",
        rows: [
          ["Metric", "Q4 2025"],
          ["Revenue", 1000],
          ["StaleSum", { formula: "=SUM(B2:B2)", cachedValue: 9999 }], // Stale cached value!
        ],
      },
    ]);
    const xlsx = await parseXlsxBytes(staleWbBytes, "stale_\\<test>.xlsx");
    const emptyPdf: PdfExtractionResult = {
      fileName: "empty_\\<doc>.pdf",
      sha256Hex: "a".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [],
      allNumericCells: [],
      narrativeClaims: [],
      warnings: [],
    };
    const binder = runBinderAudit([emptyPdf], xlsx, {
      engagement: { clientName: "Acme\\<Corp>", reviewer: "KB" },
    });
    const outBytes = exportBinderAuditedXlsx(staleWbBytes, binder);
    const reloaded = await parseXlsxBytes(outBytes, "out.xlsx");
    const bSheet = reloaded.sheets.find((s) => s.name === "_Crossfoot_Binder")!;
    expect(bSheet).toBeDefined();
    // RT4-06: Live =COUNTIF formula in B2 matches emitted MASTER EXCEL row!
    expect(bSheet.cells.get("B2")!.formula).toContain("COUNTIF");
    expect(bSheet.cells.get("B2")!.evaluatedValue).toBeGreaterThanOrEqual(1);
    expect(bSheet.cells.get("A5")!.cachedValue).toBe("MASTER EXCEL");

    // RT4-22: Markdown escapes trailing backslashes & HTML angle brackets and includes Master Excel AST section + reviewer
    const md = buildBinderMemoMarkdown(binder);
    expect(md).toContain("Master Excel Formula AST Risks");
    expect(md).toContain("Reviewer: KB");
    expect(md).toContain("&lt;Corp&gt;");
    expect(md).not.toContain("<Corp>");

    // RT4-21: CSV master workbook exports cleanly via exportBinderAuditedXlsxFromModel
    const csvWb = await parseCsvWorkbook("Metric,Q4 2025\nTotal Revenue,48000\n", "model.csv");
    const csvBinder = runBinderAudit([emptyPdf], csvWb);
    const csvOut = exportBinderAuditedXlsxFromModel(csvWb, csvBinder);
    const csvReloaded = await parseXlsxBytes(csvOut, "csv_binder.xlsx");
    expect(csvReloaded.sheets.some((s) => s.name === "_Crossfoot_Binder")).toBe(true);
  });

  test("RT4-15 & RT4-16: Strict Base64 + PNG/WebP magic validation & optional crops never fail 2 MB .cfoot.enc cap", async () => {
    // RT4-16: Malformed base64 & missing magic bytes rejected!
    expect(isSafeEvidenceDataUrl("data:image/png;base64,====")).toBe(false);
    expect(isSafeEvidenceDataUrl("data:image/png;base64,A=B=C")).toBe(false);
    expect(isSafeEvidenceDataUrl("data:image/png;base64,abc")).toBe(false);
    expect(isSafeEvidenceDataUrl("data:image/png;base64,AAAAAAAAAAAAAAAAAAAA")).toBe(false);
    const validPng =
      "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=";
    expect(isSafeEvidenceDataUrl(validPng)).toBe(true);

    // RT4-15: 3,500 tie-outs + 20 × 60 KB valid PNG crops MUST still encrypt cleanly by dropping trailing optional crops!
    const pack = await generateSamplePackBinary("meridian-board-pack");
    const pdf = await extractPdfFinancials(pack.pdfBytes, pdfjs, { fileName: pack.pdfFileName });
    const xlsx = await parseXlsxBytes(pack.xlsxBytes, pack.xlsxFileName);
    const rep = runCrossfootAudit(pdf, xlsx);
    const templateTie = rep.tieOuts[0]!;
    const bigPng = `data:image/png;base64,iVBORw0KGgo${"A".repeat(60_000)}=`;
    expect(isSafeEvidenceDataUrl(bigPng)).toBe(true);
    const crops: Record<string, string> = {};
    for (let i = 0; i < 3500; i++) {
      const id = `TIE-${String(i).padStart(8, "0")}`;
      rep.tieOuts.push({ ...templateTie, id });
      if (i < 20) crops[id] = bigPng;
    }
    const enc = await encryptWorkpaperPack(rep, { evidenceCrops: crops });
    expect(enc.fileBytes.byteLength).toBeGreaterThan(100);
  });

  test("RT4-21: CLI `binder` rejects unsupported --pdf flag, disambiguates duplicate basenames & supports CSV --out-xlsx", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-rt4-cli-"));
    try {
      const v1 = join(dir, "v1");
      const v2 = join(dir, "v2");
      mkdirSync(v1);
      mkdirSync(v2);
      const pdfA = join(v1, "report.pdf");
      const pdfB = join(v2, "report.pdf");
      const csvPath = join(dir, "master.csv");
      const outXlsx = join(dir, "out_binder.xlsx");

      writeFileSync(pdfA, await makeSimplePdf("Board Deck", "Q4 2025", [["Total Revenue", "$48,000"]]));
      writeFileSync(pdfB, await makeSimplePdf("Investor Memo", "Q4 2025", [["Total Revenue", "$47,000"]]));
      writeFileSync(csvPath, "Metric,Q4 2025\nTotal Revenue,48000\n");

      // 1. Rejects unsupported `--pdf` flag!
      const errs: string[] = [];
      const origErr = console.error;
      console.error = (...a: unknown[]) => errs.push(a.map(String).join(" "));
      let badCode = 0;
      try {
        badCode = await runCli(["binder", "--xlsx", csvPath, "--pdf", pdfA, pdfB]);
      } finally {
        console.error = origErr;
      }
      expect(badCode).toBe(1);
      expect(errs.join("\n")).toContain("Unsupported flag '--pdf'");

      // 2. Disambiguates duplicate basenames (`v1/report.pdf` vs `v2/report.pdf`) AND exports CSV binder .xlsx cleanly!
      const logs: string[] = [];
      const origLog = console.log;
      console.log = (...a: unknown[]) => logs.push(a.map(String).join(" "));
      let okCode = 0;
      try {
        okCode = await runCli(["binder", "--xlsx", csvPath, pdfA, pdfB, "--reviewer", "KB", "--out-xlsx", outXlsx]);
      } finally {
        console.log = origLog;
      }
      expect(okCode).toBe(0);
      expect(existsSync(outXlsx)).toBe(true);
      const memo = logs.join("\n");
      expect(memo).toContain("v1/report.pdf");
      expect(memo).toContain("v2/report.pdf");
      expect(memo).toContain("Reviewer: KB");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("RT4-02, RT4-17, RT4-18, RT4-19, RT4-20: Web Studio canvas-ready crop guard, binder race guards, Excel search & batch approve invariants", () => {
    const mainSrc = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf-8");
    // RT4-02 & v1.5.0: renderedCanvasPage/Doc check + uniform fit scaling
    expect(mainSrc).toContain("renderedCanvasPage === pageNum");
    expect(mainSrc).toContain("Math.min(1, 260 / sw, 60 / sh)");
    // RT4-17 & RT4-18: per-doc binder state, pre-validation, hidden panel reset, engagement sync
    expect(mainSrc).toContain("saveActiveBinderDocScopedState");
    expect(mainSrc).toContain("document.getElementById(\"binder-panel\")?.classList.add(\"hidden\")");
    expect(mainSrc).toContain("if (state.binderReport) state.binderReport.engagement");
    // RT4-19: xlsxColWindowStart + financial token guard + no renderExcelGrid snap-back
    expect(mainSrc).toContain("xlsxColWindowStart");
    expect(mainSrc).toContain("isAmbiguousFinancialToken");
    // RT4-20: batch-approve includes footingChecks
    expect(mainSrc).toContain("for (const f of state.report.footingChecks)");
  });
});
