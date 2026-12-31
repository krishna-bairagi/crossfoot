/**
 * Crossfoot v13.6.0 — 1,490 CANONICAL FUNCTIONS! (100-Pillar IC Deal-Room [100×1%=100%])
 * Enterprise Platform Super-Engine #14: Institutional Project Finance, Infrastructure Debt Sizing,
 * DSCR / LLCR / PLCR, Distribution Lock-Up Trap, DSRA & Tax Equity Flip Audit Engine
 * + 10 Database *_ADD handlers (DSUM_ADD, DAVERAGE_ADD, DCOUNT_ADD, DCOUNTA_ADD, DMAX_ADD,
 *   DMIN_ADD, DGET_ADD, DPRODUCT_ADD, DSTDEV_ADD, DVAR_ADD) + 1,490/1,490 Live Calc Oracle Rows!
 */
import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  parseFinancialNumber,
  renderProjectFinanceMarkdown,
  runProjectFinanceAudit,
  type PdfExtractionResult,
  type PdfNumericCell,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportProjectFinanceAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

function buildCleanProjFinXlsx(): Uint8Array {
  // Clean 4-Year Solar + BESS Project Finance Debt Sizing & Tax Equity Flip Model ($ in millions):
  // Sources & Uses: Senior Project Debt $250M + Tax Equity $150M + Sponsor Equity $100M = Total Project Cost $500M (Gearing 50.0%)
  // Annual CFADS = Rev - OpEx - Maint CapEx - Cash Taxes:
  //   Y1: 70 - 15 - 3 - 2 = $50M | DS = 20 + 15 = $35M -> DSCR = 1.43x | EqDist = $15M
  //   Y2: 72 - 15 - 3 - 2 = $52M | DS = 21 + 14 = $35M -> DSCR = 1.49x | EqDist = $17M
  //   Y3: 74 - 16 - 3 - 3 = $52M | DS = 22 + 13 = $35M -> DSCR = 1.49x | EqDist = $17M
  //   Y4: 75 - 16 - 3 - 3 = $53M | DS = 23 + 12 = $35M -> DSCR = 1.51x | EqDist = $18M
  // Min DSCR = 1.43x (>= 1.15x lock-up PASS), Avg DSCR = 1.48x
  // NPV of Loan-Life CFADS = $375M -> LLCR = 375 / 250 = 1.50x (>= 1.25x PASS)
  // NPV of Project-Life CFADS = $450M -> PLCR = 450 / 250 = 1.80x (>= LLCR 1.50x PASS)
  // DSRA Required = $17.5M (6-mo DS), DSRA Balance = $17.5M (PASS)
  // Tax Equity Flip: Pre-Flip 99% / 1% (= 100%), Post-Flip 5% / 95% (= 100%), Target Flip IRR 8.5%
  return buildCleanXlsxBytes([
    {
      name: "Project_Finance",
      rows: [
        ["SunGrid 300MW Solar + BESS — Project Finance & Tax Equity Flip Model ($ in millions)", "Year 1", "Year 2", "Year 3", "Year 4"],
        ["Project Revenue", 70, 72, 74, 75],
        ["Operating Expenses", 15, 15, 16, 16],
        ["Maintenance CapEx", 3, 3, 3, 3],
        ["Cash Taxes", 2, 2, 3, 3],
        ["CFADS", { formula: "B2-B3-B4-B5", value: 50 }, { formula: "C2-C3-C4-C5", value: 52 }, { formula: "D2-D3-D4-D5", value: 52 }, { formula: "E2-E3-E4-E5", value: 53 }],
        ["Scheduled Principal", 20, 21, 22, 23],
        ["Cash Interest", 15, 14, 13, 12],
        ["Total Debt Service", { formula: "B7+B8", value: 35 }, { formula: "C7+C8", value: 35 }, { formula: "D7+D8", value: 35 }, { formula: "E7+E8", value: 35 }],
        ["Period DSCR", { formula: "B6/B9", value: 50 / 35 }, { formula: "C6/C9", value: 52 / 35 }, { formula: "D6/D9", value: 52 / 35 }, { formula: "E6/E9", value: 53 / 35 }],
        ["Equity Distributions", 15, 17, 17, 18],
        [],
        ["Total Project Cost", 500],
        ["Senior Project Debt", 250],
        ["Tax Equity Commitment", 150],
        ["Sponsor Equity", 100],
        ["Debt Gearing %", { formula: "B14/B13", value: 0.5, styleIdx: 2 }],
        ["Minimum DSCR", { formula: "MIN(B10:E10)", value: 50 / 35 }],
        ["Average DSCR", { formula: "AVERAGE(B10:E10)", value: (50 + 52 + 52 + 53) / (4 * 35) }],
        ["NPV of CFADS (Loan Life)", 375],
        ["NPV of CFADS (Project Life)", 450],
        ["LLCR", { formula: "B20/B14", value: 1.5 }],
        ["PLCR", { formula: "B21/B14", value: 1.8 }],
        ["Required DSRA", 17.5],
        ["DSRA Balance", 17.5],
        ["Pre-Flip Tax Equity Allocation", { value: 0.99, styleIdx: 2 }],
        ["Pre-Flip Sponsor Allocation", { value: 0.01, styleIdx: 2 }],
        ["Post-Flip Tax Equity Allocation", { value: 0.05, styleIdx: 2 }],
        ["Post-Flip Sponsor Allocation", { value: 0.95, styleIdx: 2 }],
        ["Tax Equity Target IRR", { value: 0.085, styleIdx: 2 }],
      ],
    },
  ]);
}

function buildBrokenProjFinXlsx(): Uint8Array {
  // Catches DSCR Lock-Up breach (Y2 1.10x < 1.15x) WITH prohibited Equity Distribution ($4M FAIL!),
  // DSCR Event of Default (Y3 0.95x < 1.05x FAIL!), PLCR < LLCR inversion (FAIL!),
  // DSRA underfunding ($10M < $20M FAIL!), Pre-Flip sum != 100% (105% FAIL!) & Formula Error (=1/0)!
  return buildCleanXlsxBytes([
    {
      name: "Broken_PF",
      rows: [
        ["Stressed Wind Project — Project Finance Model ($ in millions)", "Year 1", "Year 2", "Year 3"],
        ["Project Revenue", 60, 54, 48],
        ["Operating Expenses", 15, 15, 15],
        ["Maintenance CapEx", 5, 5, 5],
        ["CFADS", 40, 34, 28], // Note Y2=34 vs DS=31 (1.10x Lock-Up!), Y3=28 vs DS=30 (0.93x Default!)
        ["Scheduled Principal", 18, 19, 18],
        ["Cash Interest", 12, 12, 12],
        ["Total Debt Service", 30, 31, 30],
        ["Period DSCR", 1.33, 1.10, 0.93],
        ["Equity Distributions", 10, 4, 0], // Y2 distributes $4M while locked up!
        ["Senior Project Debt", 200],
        ["NPV of CFADS (Loan Life)", 240], // LLCR = 1.20x < 1.25x Watch!
        ["NPV of CFADS (Project Life)", 220], // PLCR = 1.10x < LLCR 1.20x Tail FAIL!
        ["LLCR", 1.20],
        ["PLCR", 1.10],
        ["Required DSRA", 20],
        ["DSRA Balance", 10], // Underfunded FAIL!
        ["Pre-Flip Tax Equity Allocation", "99.0%"],
        ["Pre-Flip Sponsor Allocation", "6.0%"], // Sums to 105% FAIL!
        ["Broken Cell", { formula: "1/0" }],
      ],
    },
  ]);
}

describe("Crossfoot v13.6.0 — 1,490 CANONICAL FUNCTIONS & Institutional Project Finance, Debt Sizing & Tax Equity Flip Engine", () => {
  test("clean Project Finance model achieves PASS (100/100 A+), exact CFADS/DSCR/LLCR/PLCR/DSRA/Flip proofs & 2-tab live .xlsx", async () => {
    const model = await parseXlsxBytes(buildCleanProjFinXlsx(), "sungrid_pf.xlsx");
    const rep = runProjectFinanceAudit({ xlsxModel: model, sourceName: "sungrid_pf.xlsx" });

    expect(rep.version).toMatch(/^(?:1[3-9]|[2-9]\d)\./);
    expect(CROSSFOOT_VERSION).toMatch(/^(?:1[3-9]|[2-9]\d)\./);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(20);
    expect(rep.metrics.pfScore).toBe(100);
    expect(rep.metrics.pfGrade).toBe("A+");
    expect(rep.metrics.minDscrX).toBeCloseTo(50 / 35, 4);
    expect(rep.metrics.llcrX).toBeCloseTo(1.5, 4);
    expect(rep.metrics.plcrX).toBeCloseTo(1.8, 4);
    expect(rep.metrics.gearingPct).toBeCloseTo(50.0, 2);
    expect(rep.metrics.lockedUpPeriodCount).toBe(0);
    expect(rep.metrics.defaultPeriodCount).toBe(0);
    expect(rep.periods.length).toBe(4);

    const md = renderProjectFinanceMarkdown(rep, { clientName: "SunGrid Solar + BESS" });
    expect(md).toContain("Crossfoot Institutional Project Finance");
    expect(md).toContain("100/100 (Grade A+)");
    expect(md).toContain("SunGrid Solar + BESS");

    const xlsxOut = exportProjectFinanceAuditXlsx(rep, { clientName: "SunGrid Solar + BESS" });
    const parsedOut = await parseXlsxBytes(xlsxOut, "pf_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_PF_Audit", "_Crossfoot_PF_Periods"]);
    const f1 = [...parsedOut.sheets[0]!.cells.values()].map((c) => c.formula || "").join(" ");
    expect(f1).toContain("=COUNTA(");
    expect(f1).toContain("=COUNTIF(");
    const f2 = [...parsedOut.sheets[1]!.cells.values()].map((c) => c.formula || "").join(" ");
    expect(f2).toContain("=SUM(");
    expect(f2).toContain("=MIN(");
  });

  test("broken Project Finance model flags DSCR lock-up leakage, Event of Default, PLCR < LLCR inversion, DSRA shortfall, Pre-Flip != 100% & formula error", async () => {
    const model = await parseXlsxBytes(buildBrokenProjFinXlsx(), "broken_pf.xlsx");
    const rep = runProjectFinanceAudit({ xlsxModel: model });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.failCount).toBeGreaterThanOrEqual(6);
    expect(rep.warningCount).toBeGreaterThanOrEqual(2);
    expect(rep.metrics.lockedUpPeriodCount).toBe(2);
    expect(rep.metrics.defaultPeriodCount).toBe(1);
    expect(rep.checks.some((c) => c.kind === "PF_EVAL_ERROR" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => /Prohibited Equity Distribution During DSCR Lock-Up/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => /DSCR Event of Default Breach/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => /Project Tail Coverage Consistency/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => /DSRA.*Funding Adequacy/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => /Pre-Flip Partnership Allocation Footing/i.test(c.title) && c.status === "FAIL")).toBe(true);
  });

  test("PDF parity works cleanly and generic Balance Sheet returns INCOMPLETE (zero false positives)", async () => {
    const bs = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Balance_Sheet",
          rows: [
            ["Balance Sheet ($ in millions)", "FY2025"],
            ["Cash and Equivalents", 120],
            ["Total Assets", 950],
            ["Total Liabilities", 450],
            ["Total Equity", 500],
          ],
        },
      ]),
      "generic_bs.xlsx",
    );
    expect(runProjectFinanceAudit({ xlsxModel: bs }).overallStatus).toBe("INCOMPLETE");

    const mk = (r: number, c: number, lbl: string, hdr: string, txt: string): PdfNumericCell => {
      const cleanTxt = txt.replace(/[x×]$/i, "");
      const isMult = /[x×]$/i.test(txt);
      return {
        id: `p1-r${r}-c${c}`,
        page: 1,
        rowIndex: r,
        colIndex: c,
        rowLabel: lbl,
        colHeader: hdr,
        rawText: txt,
        parsed: parseFinancialNumber(cleanTxt, { bannerScale: isMult ? 1n : 1_000_000n })!,
        bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
        appliedScale: isMult ? 1n : 1_000_000n,
        scaleSource: "banner",
        isSubtotal: false,
        isTotal: false,
        underlineKind: "none",
        extractionConfidence: "EXACT",
      };
    };
    const rows = [
      { rowIndex: 0, label: "CFADS", cells: [mk(0, 0, "CFADS", "Year 1", "50"), mk(0, 1, "CFADS", "Year 2", "56")], isSubtotal: false, isTotal: false, underlineKind: "none" as const },
      { rowIndex: 1, label: "Total Debt Service", cells: [mk(1, 0, "Total Debt Service", "Year 1", "35"), mk(1, 1, "Total Debt Service", "Year 2", "35")], isSubtotal: false, isTotal: false, underlineKind: "none" as const },
      { rowIndex: 2, label: "Period DSCR", cells: [mk(2, 0, "Period DSCR", "Year 1", "1.43x"), mk(2, 1, "Period DSCR", "Year 2", "1.60x")], isSubtotal: false, isTotal: false, underlineKind: "none" as const },
    ];
    const pdfDoc: PdfExtractionResult = {
      fileName: "pf_im.pdf",
      sha256Hex: "d".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [{ id: "t1", page: 1, title: "Project Finance Debt Service Coverage ($ in millions)", bannerScale: 1_000_000n, headers: ["Year 1", "Year 2"], rows }],
      narrativeClaims: [],
      allNumericCells: rows.flatMap((r) => r.cells),
      warnings: [],
    };
    const pdfRep = runProjectFinanceAudit({ pdfDoc });
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.metrics.minDscrX).toBeCloseTo(50 / 35, 3);
    expect(pdfRep.checks.every((c) => c.refs.every((r) => r.sourceKind === "pdf"))).toBe(true);
  });

  test("1,490 CANONICAL FUNCTIONS — all 10 new v13.6.0 Database *_ADD handlers + strict guards + 1,490/1,490 unique oracle rows", () => {
    const grid: Record<string, number | string | null> = {
      "1,1": "Dept", "2,1": "Region", "3,1": "Amount", "4,1": "IRR_CF",
      "1,2": "Eng", "2,2": "US", "3,2": 1200, "4,2": -1000,
      "1,3": "Sales", "2,3": "US", "3,3": 850, "4,3": 400,
      "1,4": "Eng", "2,4": "EU", "3,4": 950, "4,4": 500,
      "1,5": "Ops", "2,5": "EU", "3,5": 400, "4,5": 600,
      "6,1": "Dept", "7,1": "Region",
      "6,2": "Eng", "7,2": null,
      "8,1": "Dept", "9,1": "Region",
      "8,2": "Eng", "9,2": "US",
      "1,6": "Inf", "2,6": "US", "3,6": Number.POSITIVE_INFINITY, "4,6": Number.POSITIVE_INFINITY,
      "10,1": "Dept", "10,2": "Inf",
    };
    const ctx = {
      currentSheet: "Data",
      getCellValue: (_sh: string, col: number, row: number) => ({
        status: "OK" as const,
        value: grid[`${col},${row}`] ?? null,
      }),
    };

    expect(Number(evaluateFormula('=DSUM_ADD(A1:D5,"IRR_CF",F1:G2)', ctx).value)).toBe(-500);
    expect(Number(evaluateFormula('=DAVERAGE_ADD(A1:D5,"IRR_CF",F1:G2)', ctx).value)).toBe(-250);
    expect(Number(evaluateFormula('=DCOUNT_ADD(A1:D5,"IRR_CF",F1:G2)', ctx).value)).toBe(2);
    expect(Number(evaluateFormula('=DCOUNTA_ADD(A1:D5,"IRR_CF",F1:G2)', ctx).value)).toBe(2);
    expect(Number(evaluateFormula('=DMAX_ADD(A1:D5,"IRR_CF",F1:G2)', ctx).value)).toBe(500);
    expect(Number(evaluateFormula('=DMIN_ADD(A1:D5,"IRR_CF",F1:G2)', ctx).value)).toBe(-1000);
    expect(Number(evaluateFormula('=DGET_ADD(A1:D5,"IRR_CF",H1:I2)', ctx).value)).toBe(-1000);
    expect(Number(evaluateFormula('=DPRODUCT_ADD(A1:D5,"IRR_CF",F1:G2)', ctx).value)).toBe(-500000);
    expect(Number(evaluateFormula('=DSTDEV_ADD(A1:D5,"IRR_CF",F1:G2)', ctx).value)).toBeCloseTo(750 * Math.SQRT2, 8);
    expect(Number(evaluateFormula('=DVAR_ADD(A1:D5,"IRR_CF",F1:G2)', ctx).value)).toBeCloseTo(1125000, 6);

    // Strict empty_arg, LAMBDA, matrixErrors & non-finite guards on *_ADD
    expect(evaluateFormula('=DSUM_ADD(A1:D5,,F1:G2)', ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula('=DCOUNT_ADD(A1:D5,,F1:G2)', ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula('=DSUM_ADD(A1:D5,LAMBDA(x,x),F1:G2)', ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula('=DSUM_ADD(A1:D5,HSTACK(1/0,2),F1:G2)', ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula('=DSUM_ADD(A1:D6,"IRR_CF",J1:J2)', ctx).errorCode).toBe("#NUM!");

    // Verify 1,490/1,490 strictly unique oracle rows
    const oracleSrc = readFileSync(join(import.meta.dir, "../oracle/libreoffice_xlsx_oracle.test.ts"), "utf8");
    const formulas = [...oracleSrc.matchAll(/\{\s*formula:\s*(?:"([^"]+)"|'([^']+)')\s*\}/g)].map((m) => (m[1] ?? m[2])!);
    expect(formulas.length).toBeGreaterThanOrEqual(1490);
    expect(new Set(formulas).size).toBe(formulas.length);
  });

  test("CLI `crossfoot projfin` end-to-end + Web Studio v13.6.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v136-pf-"));
    try {
      const cleanPath = join(dir, "sungrid_pf.xlsx");
      const brokenPath = join(dir, "broken_pf.xlsx");
      const outXlsx = join(dir, "pf_out.xlsx");
      const outMemo = join(dir, "pf_out.md");
      writeFileSync(cleanPath, buildCleanProjFinXlsx());
      writeFileSync(brokenPath, buildBrokenProjFinXlsx());

      expect(await runCli(["projfin", cleanPath, "--out-xlsx", outXlsx, "--out-memo", outMemo, "--fail-on-red"])).toBe(0);
      expect(readFileSync(outMemo, "utf8")).toContain("Crossfoot Institutional Project Finance");
      const outWb = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "pf_out.xlsx");
      expect(outWb.sheets.length).toBe(2);

      expect(await runCli(["projfin", brokenPath, "--fail-on-red"])).toBe(2);
      expect(await runCli(["projfin", cleanPath, "--bogus-flag"])).toBe(1);
      expect(await runCli(["projfin", cleanPath, "--lockup-dscr", "0"])).toBe(1);
      expect(await runCli(["projfin", cleanPath, "--out-xlsx", join(dir, "bad.txt")])).toBe(1);

      const html = readFileSync(join(import.meta.dir, "../../apps/web/public/index.html"), "utf8");
      expect(html).toContain('id="open-pf-btn"');
      expect(html).toContain('id="pf-panel"');
      expect(html).toMatch(/Crossfoot v(?:1[3-9]|[2-9]\d)\./);
      expect(html).not.toMatch(/\sstyle="/);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
