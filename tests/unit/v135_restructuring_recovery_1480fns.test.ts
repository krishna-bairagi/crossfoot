/**
 * Crossfoot v13.5.0 — 1,480 CANONICAL FUNCTIONS! (100-Pillar IC Deal-Room [100×1%=100%])
 * Enterprise Platform Super-Engine #13: Institutional Chapter 11 Restructuring,
 * Distressed Debt Recovery Waterfall, Absolute Priority Rule (§1129(b) APR) & Fulcrum Security Audit Engine
 * + 10 Depreciation & Mixed-Type Stats *_ADD handlers (SLN_ADD, DDB_ADD, SYD_ADD, DB_ADD, VDB_ADD,
 *   ISPMT_ADD, STDEVA_ADD, STDEVPA_ADD, VARA_ADD, VARPA_ADD) + 1,480/1,480 Live Calc Oracle Rows!
 */
import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  parseFinancialNumber,
  renderRestructuringRecoveryMarkdown,
  runRestructuringRecoveryAudit,
  type PdfExtractionResult,
  type PdfNumericCell,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportRestructuringRecoveryAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

function buildCleanCh11Xlsx(): Uint8Array {
  // Clean Institutional Chapter 11 Plan of Reorganization (POR) Recovery Waterfall ($ in millions):
  // Reorg EBITDA = $120M × 6.5x = $780M Reorg EV
  // Excess Cash = $40M, Admin & Professional Fees = $20M -> Total Distributable Value = $800M
  // Pro Forma Exit Debt = $350M, Exit Cash = $50M -> Exit Net Debt = $300M -> Exit Net Leverage = 2.50x (<= 4.5x PASS)
  // Implied Reorganized Equity Value = $800M - $350M = $450M
  // Creditor Claims ($1,200M total -> 66.7% blended recovery, >= 50% no deep-insolvency watch):
  //   Rank 1: DIP Financing           $100M -> Cash $100M                         -> Total $100M (100.0%)
  //   Rank 2: 1st Lien Term Loan      $500M -> New Debt $350M + New Equity $150M  -> Total $500M (100.0%) [33.33% New Eq]
  //   Rank 3: 2nd Lien Secured Notes  $400M -> New Equity $200M (FULCRUM 50.0%!)  -> Total $200M (50.0%)  [44.44% New Eq? Wait: $450M eq = 150+300? Let's make exact!]
  // Let's keep Cash + New Debt + New Equity = $800M EXACTLY:
  //   Exit Debt = $350M, Implied Reorg Equity = $450M (sum = $800M; Cash paid = $0 or Cash = $40M Excess? No, Cash Recovery is funded by Excess Cash / Exit Debt; let's make Cash=$100M DIP paid from Exit Facility or simply Exit Debt=$350M where $100M Cash + $250M New Debt + $450M New Equity = $800M!):
  //   Rank 1: DIP Financing           $100M -> Cash $100M                                -> Total $100M (100.0%) | New Eq 0.0%
  //   Rank 2: 1st Lien Term Loan      $500M -> New Debt $250M + New Equity $250M         -> Total $500M (100.0%) | New Eq 55.56%
  //   Rank 3: 2nd Lien Notes (Fulcrum)$400M -> New Equity $200M                          -> Total $200M (50.0%)  | New Eq 44.44%
  //   Rank 4: General Unsecured (GUC) $200M -> $0                                        -> Total $0    (0.0%)   | New Eq 0.0%
  //   Total Claims = $1,200M | Total Recovery = $800M (66.7%) | Total New Equity = $450M (100.0%)!
  return buildCleanXlsxBytes([
    {
      name: "Ch11_Recovery",
      rows: [
        ["Apex Manufacturing — Chapter 11 Plan of Reorganization & APR Recovery Waterfall ($ in millions)", "", "", "", "", "", "", "", ""],
        ["Reorg EBITDA", 120],
        ["Exit EV / EBITDA Multiple", 6.5],
        ["Reorganization Enterprise Value", { formula: "B2*B3", value: 780 }],
        ["Excess Cash", 40],
        ["Admin & Professional Fees", 20],
        ["Total Distributable Value", { formula: "B4+B5-B6", value: 800 }],
        ["Pro Forma Exit Debt", 350],
        ["Exit Cash", 50],
        ["Exit Net Leverage", { formula: "(B8-B9)/B2", value: 2.5 }],
        ["Implied Reorganized Equity Value", { formula: "B7-B8", value: 450 }],
        [],
        ["Creditor Class", "Rank", "Allowed Claim", "Cash Recovery", "New Debt", "New Equity", "Total Recovery", "Recovery %", "New Equity %"],
        ["DIP Financing Facility", 1, 100, 100, 0, 0, { formula: "D14+E14+F14", value: 100 }, { formula: "G14/C14", value: 1.0, styleIdx: 2 }, { formula: "F14/$B$11", value: 0, styleIdx: 2 }],
        ["1st Lien Senior Secured Term Loan", 2, 500, 0, 250, 250, { formula: "D15+E15+F15", value: 500 }, { formula: "G15/C15", value: 1.0, styleIdx: 2 }, { formula: "F15/$B$11", value: 250 / 450, styleIdx: 2 }],
        ["2nd Lien Secured Notes", 3, 400, 0, 0, 200, { formula: "D16+E16+F16", value: 200 }, { formula: "G16/C16", value: 0.5, styleIdx: 2 }, { formula: "F16/$B$11", value: 200 / 450, styleIdx: 2 }],
        ["General Unsecured Claims (GUCs)", 4, 200, 0, 0, 0, { formula: "D17+E17+F17", value: 0 }, { formula: "G17/C17", value: 0, styleIdx: 2 }, { formula: "F17/$B$11", value: 0, styleIdx: 2 }],
        ["Total Allowed Claims", "", { formula: "SUM(C14:C17)", value: 1200 }, { formula: "SUM(D14:D17)", value: 100 }, { formula: "SUM(E14:E17)", value: 250 }, { formula: "SUM(F14:F17)", value: 450 }, { formula: "SUM(G14:G17)", value: 800 }, { formula: "G18/C18", value: 800 / 1200, styleIdx: 2 }, { formula: "SUM(I14:I17)", value: 1.0, styleIdx: 2 }],
      ],
    },
  ]);
}

function buildTamperedAprCh11Xlsx(): Uint8Array {
  // Catches §1129(b) APR Gifting Violation (GUCs paid $50M while 2L only gets 37.5%),
  // Over-Recovery (1L gets 110%), Over-Levered Emergence (Exit Net Leverage 6.0x > 4.5x Chapter 22 Watch),
  // Deep Insolvency (<50% coverage Watch), Broken New Equity Split (115% != 100%), & Formula Error (=1/0)!
  return buildCleanXlsxBytes([
    {
      name: "Broken_Ch11",
      rows: [
        ["Distressed Co — Chapter 11 Restructuring Waterfall ($ in millions)", "", "", "", "", "", "", "", ""],
        ["Reorg EBITDA", 80],
        ["Exit EV / EBITDA Multiple", 5.0],
        ["Reorganization Enterprise Value", 450], // Wrong: should be 400
        ["Admin & Professional Fees", 20],
        ["Total Distributable Value", 380], // True = 400 - 20 = 380 (matches recomputed)
        ["Pro Forma Exit Debt", 500],
        ["Exit Cash", 20],
        ["Exit Net Leverage", 6.0], // > 4.5x Chapter 22 Watch!
        ["Implied Reorganized Equity Value", 100], // Wrong: should be 0
        ["Formula Break", { formula: "1/0" }],
        [],
        ["Creditor Class", "Rank", "Allowed Claim", "Cash Recovery", "New Debt", "New Equity", "Total Recovery", "Recovery %", "New Equity %"],
        ["1st Lien Term Loan", 1, 200, 220, 0, 0, 220, "110.0%", "0.0%"], // Over-recovery >100%!
        ["2nd Lien Notes", 2, 400, 0, 0, 110, 110, "27.5%", "65.0%"], // Impaired!
        ["General Unsecured Claims (GUCs)", 3, 400, 0, 0, 50, 50, "12.5%", "50.0%"], // APR Gifting Violation! & 65+50=115% != 100%!
        ["Total Allowed Claims", "", 1000, 220, 0, 160, 380, "38.0%", "115.0%"], // 38% < 50% Deep Insolvency Watch!
      ],
    },
  ]);
}

describe("Crossfoot v13.5.0 — 1,480 CANONICAL FUNCTIONS & Institutional Chapter 11 Restructuring & APR Recovery Waterfall Engine", () => {
  test("clean Chapter 11 POR waterfall achieves PASS (100/100 A+), exact fulcrum identification, APR compliance, Reorg Equity split & 2-tab live .xlsx", async () => {
    const model = await parseXlsxBytes(buildCleanCh11Xlsx(), "apex_ch11.xlsx");
    const rep = runRestructuringRecoveryAudit({ xlsxModel: model, sourceName: "apex_ch11.xlsx" });

    expect(rep.version).toMatch(/^(?:1[3-9]|[2-9]\d)\./);
    expect(CROSSFOOT_VERSION).toMatch(/^(?:1[3-9]|[2-9]\d)\./);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(15);
    expect(rep.metrics.rxScore).toBe(100);
    expect(rep.metrics.rxGrade).toBe("A+");
    expect(rep.metrics.reorgEv).toBeCloseTo(780_000_000, -3);
    expect(rep.metrics.distributableValue).toBeCloseTo(800_000_000, -3);
    expect(rep.metrics.impliedReorgEquity).toBeCloseTo(450_000_000, -3);
    expect(rep.metrics.exitNetLeverageX).toBeCloseTo(2.5, 4);
    expect(rep.metrics.totalAllowedClaims).toBeCloseTo(1_200_000_000, -3);
    expect(rep.metrics.fulcrumClassName).toBe("2nd Lien Secured Notes");
    expect(rep.metrics.fulcrumRecoveryPct).toBeCloseTo(50.0, 2);
    expect(rep.metrics.aprViolationCount).toBe(0);
    expect(rep.tranches.length).toBe(4);
    expect(rep.tranches[2]!.isFulcrum).toBe(true);
    expect(rep.tranches[2]!.deficiencyClaim).toBeCloseTo(200_000_000, -3);

    const md = renderRestructuringRecoveryMarkdown(rep, { clientName: "Apex Manufacturing" });
    expect(md).toContain("Crossfoot Institutional Chapter 11 Restructuring");
    expect(md).toContain("100/100 (Grade A+)");
    expect(md).toContain("**FULCRUM**");

    const xlsxOut = exportRestructuringRecoveryAuditXlsx(rep, { clientName: "Apex Manufacturing" });
    const parsedOut = await parseXlsxBytes(xlsxOut, "rx_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_RX_Audit", "_Crossfoot_RX_Waterfall"]);
    const f1 = [...parsedOut.sheets[0]!.cells.values()].map((c) => c.formula || "").join(" ");
    expect(f1).toContain("=COUNTA(");
    expect(f1).toContain("=COUNTIF(");
    const f2 = [...parsedOut.sheets[1]!.cells.values()].map((c) => c.formula || "").join(" ");
    expect(f2).toContain("=SUM(");
  });

  test("tampered Chapter 11 waterfall catches §1129(b) APR gifting violation, over-recovery, Chapter 22 exit leverage watch, deep insolvency, broken equity split & formula error", async () => {
    const model = await parseXlsxBytes(buildTamperedAprCh11Xlsx(), "broken_ch11.xlsx");
    const rep = runRestructuringRecoveryAudit({ xlsxModel: model });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.failCount).toBeGreaterThanOrEqual(5);
    expect(rep.warningCount).toBeGreaterThanOrEqual(2);
    expect(rep.metrics.aprViolationCount).toBeGreaterThanOrEqual(1);
    expect(rep.checks.some((c) => c.kind === "RX_EVAL_ERROR" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => /Absolute Priority Rule \(APR\) Violation/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => /Over-Recovery Breach/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => /Chapter 22 Risk Watch/i.test(c.title) && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => /Deep Insolvency Watch/i.test(c.title) && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => /Ownership Footing/i.test(c.title) && c.status === "FAIL")).toBe(true);
  });

  test("PDF parity works cleanly and plain Balance Sheet returns INCOMPLETE (zero false positives)", async () => {
    const bs = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Balance_Sheet",
          rows: [
            ["Consolidated Balance Sheet ($ in millions)", "FY2025"],
            ["Cash and Equivalents", 250],
            ["Total Assets", 2100],
            ["Total Liabilities", 1100],
            ["Total Equity", 1000],
          ],
        },
      ]),
      "plain_bs.xlsx",
    );
    expect(runRestructuringRecoveryAudit({ xlsxModel: bs }).overallStatus).toBe("INCOMPLETE");

    const mk = (r: number, c: number, lbl: string, hdr: string, txt: string): PdfNumericCell => ({
      id: `p1-r${r}-c${c}`,
      page: 1,
      rowIndex: r,
      colIndex: c,
      rowLabel: lbl,
      colHeader: hdr,
      rawText: txt,
      parsed: parseFinancialNumber(txt, { bannerScale: txt.endsWith("%") ? 1n : 1_000_000n })!,
      bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
      appliedScale: txt.endsWith("%") ? 1n : 1_000_000n,
      scaleSource: "banner",
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none",
      extractionConfidence: "EXACT",
    });
    const rows = [
      { rowIndex: 0, label: "1st Lien Term Loan", cells: [mk(0, 0, "1st Lien Term Loan", "Allowed Claim", "300"), mk(0, 1, "1st Lien Term Loan", "Total Recovery", "300"), mk(0, 2, "1st Lien Term Loan", "Recovery %", "100.0%")], isSubtotal: false, isTotal: false, underlineKind: "none" as const },
      { rowIndex: 1, label: "Senior Unsecured Notes", cells: [mk(1, 0, "Senior Unsecured Notes", "Allowed Claim", "200"), mk(1, 1, "Senior Unsecured Notes", "Total Recovery", "100"), mk(1, 2, "Senior Unsecured Notes", "Recovery %", "50.0%")], isSubtotal: false, isTotal: false, underlineKind: "none" as const },
      { rowIndex: 2, label: "Total Allowed Claims", cells: [mk(2, 0, "Total Allowed Claims", "Allowed Claim", "500"), mk(2, 1, "Total Allowed Claims", "Total Recovery", "400"), mk(2, 2, "Total Allowed Claims", "Recovery %", "80.0%")], isSubtotal: false, isTotal: true, underlineKind: "double" as const },
    ];
    const pdfDoc: PdfExtractionResult = {
      fileName: "por_disclosure.pdf",
      sha256Hex: "b".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [
        {
          id: "t1",
          page: 1,
          title: "Chapter 11 Recovery Waterfall ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Allowed Claim", "Total Recovery", "Recovery %"],
          rows,
        },
      ],
      narrativeClaims: [],
      allNumericCells: rows.flatMap((r) => r.cells),
      warnings: [],
    };
    const pdfRep = runRestructuringRecoveryAudit({ pdfDoc });
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.metrics.totalAllowedClaims).toBeCloseTo(500_000_000, -3);
    expect(pdfRep.metrics.fulcrumClassName).toBe("Senior Unsecured Notes");
    expect(pdfRep.checks.every((c) => c.refs.every((r) => r.sourceKind === "pdf"))).toBe(true);
  });

  test("1,480 CANONICAL FUNCTIONS — all 10 new v13.5.0 Depreciation & Mixed-Type Stats *_ADD handlers + ARRAYFORMULA + strict guards + 1,480/1,480 unique oracle rows", () => {
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: () => ({ status: "OK" as const, value: null }),
    };

    expect(Number(evaluateFormula("=SLN_ADD(75000,15000,10)", ctx).value)).toBeCloseTo(6000, 9);
    expect(Number(evaluateFormula("=DDB_ADD(75000,15000,10,3,2)", ctx).value)).toBeCloseTo(9600, 9);
    expect(Number(evaluateFormula("=SYD_ADD(75000,15000,10,3)", ctx).value)).toBeCloseTo(960000 / 110, 9);
    expect(Number(evaluateFormula("=DB_ADD(75000,15000,10,3,12)", ctx).value)).toBeCloseTo(8092.946175, 6);
    expect(Number(evaluateFormula("=VDB_ADD(75000,15000,10,2,4,2,FALSE)", ctx).value)).toBeCloseTo(17280, 9);
    expect(Number(evaluateFormula("=ISPMT_ADD(0.08/12,12,60,120000)", ctx).value)).toBeCloseTo(-640, 9);
    expect(Number(evaluateFormula("=STDEVA_ADD(12,24,36,48,TRUE)", ctx).value)).toBeCloseTo(Math.sqrt(348.2), 9);
    expect(Number(evaluateFormula("=STDEVPA_ADD(12,24,36,48,TRUE)", ctx).value)).toBeCloseTo(Math.sqrt(278.56), 9);
    expect(Number(evaluateFormula("=VARA_ADD(12,24,36,48,TRUE)", ctx).value)).toBeCloseTo(348.2, 9);
    expect(Number(evaluateFormula("=VARPA_ADD(12,24,36,48,TRUE)", ctx).value)).toBeCloseTo(278.56, 9);

    // Strict empty_arg, boolean, matrixErrors, LAMBDA & non-finite guards
    expect(evaluateFormula("=SLN_ADD(TRUE,15000,10)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=DDB_ADD(75000,15000,10,3,HSTACK(1/0,2))", ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula("=SYD_ADD(75000,15000,10,1e309)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=DB_ADD(75000,15000,10,3,1e309)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=VDB_ADD(75000,15000,10,2,4,LAMBDA(x,x))", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=ISPMT_ADD(0.08,12,,120000)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=STDEVA_ADD(12,24,1e309)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=VARA_ADD(12,,36)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=VARPA_ADD(12,LAMBDA(x,x))", ctx).errorCode).toBe("#VALUE!");

    // ARRAYFORMULA broadcast on Depreciation *_ADD
    const arrSln = evaluateFormula("=ARRAYFORMULA(SLN_ADD(HSTACK(50000,100000), 10000, 10))", ctx);
    expect(arrSln.status).toBe("OK");
    expect(arrSln.matrix).toEqual([[4000, 9000]]);

    // Verify 1,480/1,480 strictly unique oracle rows
    const oracleSrc = readFileSync(join(import.meta.dir, "../oracle/libreoffice_xlsx_oracle.test.ts"), "utf8");
    const formulas = [...oracleSrc.matchAll(/\{\s*formula:\s*(?:"([^"]+)"|'([^']+)')\s*\}/g)].map((m) => (m[1] ?? m[2])!);
    expect(formulas.length).toBeGreaterThanOrEqual(1480);
    expect(new Set(formulas).size).toBe(formulas.length);
  });

  test("CLI `crossfoot rx` end-to-end + Web Studio v13.5.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v135-rx-"));
    try {
      const cleanPath = join(dir, "apex_ch11.xlsx");
      const brokenPath = join(dir, "broken_ch11.xlsx");
      const outXlsx = join(dir, "rx_out.xlsx");
      const outMemo = join(dir, "rx_out.md");
      writeFileSync(cleanPath, buildCleanCh11Xlsx());
      writeFileSync(brokenPath, buildTamperedAprCh11Xlsx());

      expect(await runCli(["rx", cleanPath, "--out-xlsx", outXlsx, "--out-memo", outMemo, "--fail-on-red"])).toBe(0);
      expect(readFileSync(outMemo, "utf8")).toContain("Crossfoot Institutional Chapter 11 Restructuring");
      const outWb = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "rx_out.xlsx");
      expect(outWb.sheets.length).toBe(2);

      expect(await runCli(["rx", brokenPath, "--fail-on-red"])).toBe(2);
      expect(await runCli(["rx", cleanPath, "--bogus-flag"])).toBe(1);
      expect(await runCli(["rx", cleanPath, "--exit-multiple", "0"])).toBe(1);
      expect(await runCli(["rx", cleanPath, "--out-xlsx", join(dir, "bad.txt")])).toBe(1);

      const html = readFileSync(join(import.meta.dir, "../../apps/web/public/index.html"), "utf8");
      expect(html).toContain('id="open-rx-btn"');
      expect(html).toContain('id="rx-panel"');
      expect(html).toMatch(/Crossfoot v(?:1[3-9]|[2-9]\d)\.\d+\.\d+/);
      expect(html).not.toMatch(/\sstyle="/);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
