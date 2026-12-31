import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  parseFinancialNumber,
  renderDividendRecapMarkdown,
  runDividendRecapAudit,
  type PdfExtractionResult,
  type PdfNumericCell,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportDividendRecapAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

function buildCleanDivRecapXlsx(): Uint8Array {
  return buildCleanXlsxBytes([
    {
      name: "Dividend_Recap_Model",
      rows: [
        ["Apex Industrial Dividend Recapitalization & HoldCo PIK Toggle Model ($ in millions)"],
        ["Line Item", "Amount", "Notes"],
        ["New OpCo Term Loan", 450, "SOFR + 400bps"],
        ["New HoldCo PIK Notes", 100, "12.0% PIK Toggle"],
        ["Balance Sheet Cash Used", 25, "Excess cash"],
        ["Total Sources", { formula: "B3+B4+B5", value: 575 }, null],
        ["Sponsor Cash Dividend", 200, "Special dividend"],
        ["Existing Debt Refinanced", 350, "Prior 1L TLB"],
        ["Call Premium", 10, "101/102 call"],
        ["Financing & Advisory Fees", 15, "OID & arranger fees"],
        ["Total Uses", { formula: "B7+B8+B9+B10", value: 575 }, null],
        ["Original Sponsor Equity", 300, "2022 LBO basis"],
        ["Prior Dividends", 25, "2024 distribution"],
        ["Realized DPI", { formula: "(B7+B13)/B12", value: 225 / 300 }, "0.75x"],
        ["Cash-Out % of Original Equity", { formula: "B7/B12", value: 200 / 300, styleIdx: 4 }, null],
        ["LTM Adjusted EBITDA", 100, null],
        ["Enterprise Value", 950, "9.5x EV/EBITDA"],
        ["Pre-Recap Debt", 350, null],
        ["Pro Forma OpCo Debt", { formula: "B3", value: 450 }, null],
        ["Pro Forma Total Debt", { formula: "B3+B4", value: 550 }, null],
        ["Pro Forma Cash", 50, null],
        ["Pro Forma Net Debt", { formula: "B20-B21", value: 500 }, null],
        ["Pro Forma OpCo Leverage", { formula: "B19/B16", value: 4.5 }, null],
        ["Pro Forma Consolidated Gross Leverage", { formula: "B20/B16", value: 5.5 }, null],
        ["Pro Forma Consolidated Net Leverage", { formula: "B22/B16", value: 5.0 }, null],
        ["Pro Forma Cash Interest", 36, null],
        ["HoldCo PIK Interest", 12, "Year 1 accrual"],
        ["Pro Forma Cash Interest Coverage", { formula: "B16/B26", value: 100 / 36 }, null],
        ["Pro Forma Total Interest Coverage", { formula: "B16/(B26+B27)", value: 100 / 48 }, null],
        ["HoldCo PIK Rate", { value: 0.12, styleIdx: 4 }, null],
        ["Post-Recap Equity Cushion", { formula: "B17-B22", value: 450 }, null],
        ["Available Restricted Payments Basket", 250, "Builder + General RP"],
      ],
    },
    {
      name: "HoldCo_PIK_Schedule",
      rows: [
        ["HoldCo PIK Toggle Accrual Schedule ($ in millions)"],
        ["Line Item", "Year 1", "Year 2", "Year 3"],
        ["HoldCo PIK Rate", { value: 0.12, styleIdx: 4 }, { value: 0.12, styleIdx: 4 }, { value: 0.12, styleIdx: 4 }],
        ["Opening HoldCo PIK Balance", 100, { formula: "B6", value: 112 }, { formula: "C6", value: 125.44 }],
        ["Accrued PIK Interest", { formula: "B4*B3", value: 12 }, { formula: "C4*C3", value: 13.44 }, { formula: "D4*D3", value: 15.0528 }],
        ["Ending HoldCo PIK Balance", { formula: "B4+B5", value: 112 }, { formula: "C4+C5", value: 125.44 }, { formula: "D4+D5", value: 140.4928 }],
      ],
    },
  ]);
}

function buildBrokenDivRecapXlsx(): Uint8Array {
  return buildCleanXlsxBytes([
    {
      name: "Broken_DivRecap",
      rows: [
        ["Aggressive Dividend Recapitalization ($ in millions)"],
        ["Line Item", "Amount"],
        ["New OpCo Term Loan", 500],
        ["New HoldCo PIK Notes", 250],
        ["Total Sources", 750],
        ["Sponsor Cash Dividend", 400],
        ["Existing Debt Refinanced", 300],
        ["Financing & Advisory Fees", 20],
        ["Total Uses", 720], // $30M S&U imbalance!
        ["Original Sponsor Equity", 300], // 1.33x DPI -> full de-risking WATCH!
        ["LTM Adjusted EBITDA", 100],
        ["Enterprise Value", 700], // PF Net Debt = 750 - 20 = 730 > 700 EV -> §548 Insolvency FAIL!
        ["Pro Forma Total Debt", 750], // 7.50x Gross Lev -> Elevated Leverage WATCH!
        ["Pro Forma Cash", 20],
        ["Pro Forma Cash Interest", 85], // 1.18x Cash Int Cov < 1.25x -> Distressed FAIL!
        ["Available Restricted Payments Basket", 250], // $400M > $250M -> RP Basket Breach FAIL!
        ["Broken Ref", { formula: "1/0", value: "#DIV/0!" }],
      ],
    },
  ]);
}

describe("Crossfoot v13.7.0 — ALL-TIME HISTORIC 1,500 CANONICAL FUNCTIONS & Institutional Dividend Recapitalization Engine", () => {
  test("clean Dividend Recap & HoldCo PIK schedule achieves PASS (100/100 A+), ties S&U/DPI/Leverage/Coverage/PIK/§548/RP Basket & exports 2-tab live .xlsx", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^(?:1[3-9]|[2-9]\d)\./);
    const wb = await parseXlsxBytes(buildCleanDivRecapXlsx(), "apex_divrecap.xlsx");
    const rep = runDividendRecapAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.divRecapScore).toBe(100);
    expect(rep.metrics.divRecapGrade).toBe("A+");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(20);
    expect(rep.metrics.sponsorDividend).toBe(200_000_000);
    expect(rep.metrics.realizedDpiX).toBeCloseTo(0.75, 4);
    expect(rep.metrics.pfGrossLeverageX).toBeCloseTo(5.5, 4);
    expect(rep.metrics.pfCashInterestCovX).toBeCloseTo(100 / 36, 4);
    expect(rep.metrics.solvencySurplus).toBe(450_000_000);
    expect(rep.metrics.endingPikBalance).toBeCloseTo(140_492_800, 0);
    expect(rep.pikSchedule.length).toBe(3);

    const md = renderDividendRecapMarkdown(rep, { clientName: "Apex Industrial", engagementPeriod: "2026 Recap" });
    expect(md).toContain("100/100 (Grade A+)");
    expect(md).toContain("HoldCo PIK Toggle Accrual & Compounding Schedule");

    const xlsxBytes = exportDividendRecapAuditXlsx(rep, { clientName: "Apex Industrial" });
    const parsedOut = await parseXlsxBytes(xlsxBytes, "divrecap_audit.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_DivRecap_Audit", "_Crossfoot_PIK_Schedule"]);
    expect(parsedOut.sheets[0]!.cells.get("B12")?.formula).toContain("COUNTA(");
    expect(parsedOut.sheets[0]!.cells.get("B13")?.formula).toContain('COUNTIF(');
    expect(parsedOut.sheets[1]!.cells.get("D5")?.formula).toContain("SUM(");
  });

  test("broken Dividend Recap flags S&U imbalance, §548 insolvency, RP Basket breach, <1.25x cash coverage, >1.0x DPI de-risking & formula error", async () => {
    const wb = await parseXlsxBytes(buildBrokenDivRecapXlsx(), "broken_divrecap.xlsx");
    const rep = runDividendRecapAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.kind === "DR_EVAL_ERROR" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.category === "Sources & Uses" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.category === "Solvency / §548" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.category === "RP Basket Covenant" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.category === "Interest Coverage" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.category === "Credit Governance" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.category === "Leverage Covenant" && c.status === "WARNING")).toBe(true);
  });

  test("PDF parity works cleanly and generic Balance Sheet returns INCOMPLETE (zero false positives)", async () => {
    const bs = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Balance_Sheet",
          rows: [
            ["Consolidated Balance Sheet ($ in millions)"],
            ["Line Item", "FY2025"],
            ["Cash and Equivalents", 120],
            ["Total Assets", 950],
            ["Total Liabilities", 450],
            ["Total Equity", 500],
          ],
        },
      ]),
      "generic_bs.xlsx",
    );
    expect(runDividendRecapAudit({ xlsxModel: bs }).overallStatus).toBe("INCOMPLETE");

    const mk = (r: number, c: number, lbl: string, hdr: string, txt: string, scale: bigint): PdfNumericCell => ({
      id: `p1-r${r}-c${c}`,
      page: 1,
      rowIndex: r,
      colIndex: c,
      rowLabel: lbl,
      colHeader: hdr,
      rawText: txt,
      parsed: parseFinancialNumber(txt.replace(/[x×]$/i, ""), { bannerScale: scale })!,
      bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
      appliedScale: scale,
      scaleSource: "banner",
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none",
      extractionConfidence: "EXACT",
    });
    const rows = [
      { rowIndex: 0, label: "New OpCo Term Loan", cells: [mk(0, 0, "New OpCo Term Loan", "Amount", "400", 1_000_000n)], isSubtotal: false, isTotal: false, underlineKind: "none" as const },
      { rowIndex: 1, label: "HoldCo PIK Notes", cells: [mk(1, 0, "HoldCo PIK Notes", "Amount", "100", 1_000_000n)], isSubtotal: false, isTotal: false, underlineKind: "none" as const },
      { rowIndex: 2, label: "Sponsor Cash Dividend", cells: [mk(2, 0, "Sponsor Cash Dividend", "Amount", "200", 1_000_000n)], isSubtotal: false, isTotal: false, underlineKind: "none" as const },
      { rowIndex: 3, label: "Existing Debt Refinanced", cells: [mk(3, 0, "Existing Debt Refinanced", "Amount", "300", 1_000_000n)], isSubtotal: false, isTotal: false, underlineKind: "none" as const },
      { rowIndex: 4, label: "Available Restricted Payments Basket", cells: [mk(4, 0, "Available Restricted Payments Basket", "Amount", "250", 1_000_000n)], isSubtotal: false, isTotal: false, underlineKind: "none" as const },
    ];
    const pdfDoc: PdfExtractionResult = {
      fileName: "divrecap_cim.pdf",
      sha256Hex: "f".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [{ id: "t1", page: 1, title: "Dividend Recapitalization Sources & Uses ($ in millions)", bannerScale: 1_000_000n, headers: ["Line Item", "Amount"], rows }],
      narrativeClaims: [],
      allNumericCells: rows.flatMap((r) => r.cells),
      warnings: [],
    };
    const pdfRep = runDividendRecapAudit({ pdfDoc });
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.checks.every((c) => c.refs.every((r) => r.sourceKind === "pdf"))).toBe(true);
  });

  test("ALL-TIME HISTORIC 1,500 CANONICAL FUNCTIONS — all 10 final v13.7.0 Core Aggregation *_ADD handlers + strict guards + 1,500/1,500 strictly unique oracle rows!", () => {
    const grid: Record<string, number | string | boolean | null> = {
      "1,1": 10, "1,2": null, "1,3": "", "1,4": "txt", "1,5": Number.POSITIVE_INFINITY,
    };
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: (_sh: string, col: number, row: number) => ({
        status: "OK" as const,
        value: grid[`${col},${row}`] ?? null,
      }),
    };

    expect(Number(evaluateFormula("=SUM_ADD(111,222,333,444,555)", ctx).value)).toBe(1665);
    expect(Number(evaluateFormula("=AVERAGE_ADD(111,222,333,444,555)", ctx).value)).toBe(333);
    expect(Number(evaluateFormula('=COUNT_ADD(111,222,333,444,555,"skip")', ctx).value)).toBe(5);
    expect(Number(evaluateFormula('=COUNTA_ADD(111,222,333,444,555,"inc")', ctx).value)).toBe(6);
    expect(Number(evaluateFormula("=MIN_ADD(111,222,333,444,555)", ctx).value)).toBe(111);
    expect(Number(evaluateFormula("=MAX_ADD(111,222,333,444,555)", ctx).value)).toBe(555);
    expect(Number(evaluateFormula("=COUNTBLANK_ADD(A1:A4)", ctx).value)).toBe(2);
    expect(Number(evaluateFormula("=AVERAGEA_ADD(111,222,333,444,TRUE)", ctx).value)).toBeCloseTo(222.2, 8);
    expect(Number(evaluateFormula("=MAXA_ADD(111,222,333,444,TRUE)", ctx).value)).toBe(444);
    expect(Number(evaluateFormula("=MINA_ADD(111,222,333,444,TRUE)", ctx).value)).toBe(1);

    // Strict empty_arg, LAMBDA, 3D range & non-finite guards on *_ADD
    expect(evaluateFormula("=SUM_ADD(1,,2)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=AVERAGE_ADD(1,,2)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=COUNTBLANK_ADD()", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=COUNTBLANK_ADD(Sheet1:Sheet3!A1:A4)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=COUNTA_ADD(LAMBDA(x,x))", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=SUM_ADD(A1:A5)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=AVERAGEA_ADD(A1:A5)", ctx).errorCode).toBe("#NUM!");

    // Verify 1,500/1,500 strictly unique oracle rows!!
    const oracleSrc = readFileSync(join(import.meta.dir, "../oracle/libreoffice_xlsx_oracle.test.ts"), "utf8");
    const formulas = [...oracleSrc.matchAll(/\{\s*formula:\s*(?:"([^"]+)"|'([^']+)')\s*\}/g)].map((m) => (m[1] ?? m[2])!);
    expect(formulas.length).toBeGreaterThanOrEqual(1500);
    expect(new Set(formulas).size).toBe(formulas.length);
  });

  test("CLI `crossfoot divrecap` end-to-end + Web Studio v13.7.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v137-dr-"));
    try {
      const cleanPath = join(dir, "apex_divrecap.xlsx");
      const brokenPath = join(dir, "broken_divrecap.xlsx");
      const outXlsx = join(dir, "dr_out.xlsx");
      const outMemo = join(dir, "dr_out.md");
      writeFileSync(cleanPath, buildCleanDivRecapXlsx());
      writeFileSync(brokenPath, buildBrokenDivRecapXlsx());

      expect(await runCli(["divrecap", cleanPath, "--out-xlsx", outXlsx, "--out-memo", outMemo, "--fail-on-red"])).toBe(0);
      expect(readFileSync(outMemo, "utf8")).toContain("Crossfoot Institutional Dividend Recapitalization");
      const outWb = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "dr_out.xlsx");
      expect(outWb.sheets.length).toBe(2);

      expect(await runCli(["divrecap", brokenPath, "--fail-on-red"])).toBe(2);
      expect(await runCli(["divrecap", cleanPath, "--bogus-flag"])).toBe(1);
      expect(await runCli(["divrecap", cleanPath, "--max-leverage", "0"])).toBe(1);
      expect(await runCli(["divrecap", cleanPath, "--out-xlsx", join(dir, "bad.txt")])).toBe(1);

      const html = readFileSync(join(import.meta.dir, "../../apps/web/public/index.html"), "utf8");
      expect(html).toContain('id="open-divrecap-btn"');
      expect(html).toContain('id="divrecap-panel"');
      expect(html).toMatch(/Crossfoot v(?:1[3-9]|[2-9]\d)\./);
      expect(html).not.toMatch(/\sstyle="/);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
