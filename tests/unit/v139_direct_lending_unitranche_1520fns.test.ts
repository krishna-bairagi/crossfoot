import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  parseFinancialNumber,
  renderDirectLendingMarkdown,
  runDirectLendingUnitrancheAudit,
  type PdfExtractionResult,
  type PdfNumericCell,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportDirectLendingAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

function buildCleanUnitrancheXlsx(): Uint8Array {
  return buildCleanXlsxBytes([
    {
      name: "Unitranche_FOLO_Model",
      rows: [
        ["Apex Private Credit — Unitranche FOLO AAL Deal Pricing Model ($ in millions)"],
        ["Line Item", "Amount", "Notes"],
        ["Adjusted EBITDA", 100, "LTM Borrower Adjusted EBITDA"],
        ["Unrestricted Cash", 50, "Closing balance sheet cash"],
        ["First-Out Principal", 200, "Commercial bank senior piece"],
        ["Last-Out Principal", 300, "Private credit fund subordinated AAL piece"],
        ["Total Unitranche Principal", { formula: "B5+B6", value: 500 }, "5.0x total unitranche"],
        ["First-Out Share", { value: 0.4, styleIdx: 4 }, "40% FO"],
        ["Last-Out Share", { value: 0.6, styleIdx: 4 }, "60% LO"],
        ["First-Out Leverage", { formula: "B5/B3", value: 2.0 }, "0.0x - 2.0x attachment"],
        ["Total Unitranche Leverage", { formula: "B7/B3", value: 5.0 }, "2.0x - 5.0x LO detachment"],
        ["Unitranche Net Leverage", { formula: "(B7-B4)/B3", value: 4.5 }, "4.5x net"],
        ["Term SOFR Rate", { value: 0.0525, styleIdx: 4 }, "5.25% SOFR"],
        ["SOFR Floor", { value: 0.01, styleIdx: 4 }, "1.00% floor"],
        ["Effective Base Rate", { formula: "MAX(B13,B14)", value: 0.0525, styleIdx: 4 }, "5.25%"],
        ["Unitranche Spread", { value: 0.06, styleIdx: 4 }, "S+600 bps blended"],
        ["All-In Unitranche Coupon", { formula: "B15+B16", value: 0.1125, styleIdx: 4 }, "11.25%"],
        ["Annual Gross Unitranche Interest", { formula: "B7*B17", value: 56.25 }, "$56.25M"],
        ["First-Out Spread", { value: 0.03, styleIdx: 4 }, "S+300 bps FO bank"],
        ["AAL Fee Skim", { formula: "B16-B19", value: 0.03, styleIdx: 4 }, "300 bps skim to LO"],
        ["First-Out All-In Yield", { formula: "B15+B19", value: 0.0825, styleIdx: 4 }, "8.25%"],
        ["First-Out Annual Interest", { formula: "B5*B21", value: 16.5 }, "$16.50M"],
        ["Last-Out Enhanced Spread", { formula: "B16+(B5/B6)*(B16-B19)", value: 0.08, styleIdx: 4 }, "S+800 bps LO"],
        ["Last-Out Enhanced Yield", { formula: "B15+B23", value: 0.1325, styleIdx: 4 }, "13.25%"],
        ["Last-Out Annual Interest", { formula: "B6*B24", value: 39.75 }, "$39.75M"],
        ["Original Issue Discount (%)", { value: 0.0225, styleIdx: 4 }, "2.25 pts OID"],
        ["OID Dollar Discount", { formula: "B7*B26", value: 11.25 }, "$11.25M"],
        ["Upfront Arrangement Fees", 3.75, "$3.75M"],
        ["Net Funded Proceeds", { formula: "B7-B27-B28", value: 485 }, "$485M net"],
        ["Assumed Takeout Term", 3, "3-year takeout"],
        ["Yield-to-3Y-Takeout", { formula: "B17+B26/B30", value: 0.12, styleIdx: 4 }, "12.00% YTM-3Y"],
        ["DDTL Total Commitment", 100, "$100M DDTL"],
        ["DDTL Drawn Balance", 25, "$25M drawn at close"],
        ["DDTL Undrawn Availability", { formula: "B32-B33", value: 75 }, "$75M undrawn"],
        ["DDTL Ticking Fee Rate", { value: 0.01, styleIdx: 4 }, "100 bps unused"],
        ["DDTL Annual Ticking Fee", { formula: "B34*B35", value: 0.75 }, "$0.75M/yr"],
        ["Maintenance CapEx", 8, "$8M"],
        ["Cash Income Taxes", 12, "$12M"],
        ["Scheduled Principal Amortization", 5, "1% amort"],
        ["Fixed Charge Coverage Ratio (FCCR)", { formula: "(B3-B37-B38)/(B18+B39)", value: 80 / 61.25 }, "1.31x FCCR"],
        ["Max Total Leverage Covenant", 6.5, "6.50x max maintenance"],
        ["Leverage Covenant Cushion", { formula: "(B41-B11)/B41", value: 1.5 / 6.5, styleIdx: 4 }, "23.08% headroom"],
        ["Call Protection Price", { value: 1.02, styleIdx: 4 }, "102% Year 1 call"],
        ["Prepayment Penalty", { formula: "B7*(B43-1)", value: 10 }, "$10M penalty"],
        ["Enforcement Recovery Pool", 350, "Downside collateral value"],
        ["First-Out Recovery", { formula: "MIN(B5,B45)", value: 200 }, "100% FO recovery"],
        ["First-Out Recovery %", { formula: "B46/B5", value: 1.0, styleIdx: 4 }, "100%"],
        ["Last-Out Recovery", { formula: "MIN(B6,MAX(0,B45-B46))", value: 150 }, "50% LO recovery"],
        ["Last-Out Recovery %", { formula: "B48/B6", value: 0.5, styleIdx: 4 }, "50%"],
        ["Total Unitranche Recovery", { formula: "B46+B48", value: 350 }, "$350M conserved"],
      ],
    },
    {
      name: "DDTL_Draw_Schedule",
      rows: [
        ["Multi-Period DDTL Draw & Interest Schedule ($ in millions)"],
        ["Line Item", "Year 1", "Year 2", "Year 3"],
        ["Opening Drawn Debt", 525, { formula: "B6", value: 550 }, { formula: "C6", value: 570 }],
        ["New DDTL Draws", 30, 25, 20],
        ["Scheduled Amortization", 5, 5, 5],
        ["Ending Drawn Debt", { formula: "B3+B4-B5", value: 550 }, { formula: "C3+C4-C5", value: 570 }, { formula: "D3+D4-D5", value: 585 }],
        ["Undrawn DDTL", 45, 20, 0],
        ["Cash Interest Expense", 60, 63, 65],
        ["DDTL Ticking Fee", 0.45, 0.2, 0],
        ["Total Cash Debt Service", { formula: "B8+B9", value: 60.45 }, { formula: "C8+C9", value: 63.2 }, { formula: "D8+D9", value: 65 }],
      ],
    },
  ]);
}

function buildBrokenUnitrancheXlsx(): Uint8Array {
  return buildCleanXlsxBytes([
    {
      name: "Broken_Unitranche",
      rows: [
        ["Broken Direct Lending Unitranche ($ in millions)"],
        ["Line Item", "Amount"],
        ["Adjusted EBITDA", 80],
        ["First-Out Principal", 250], // 3.125x -> WATCH!
        ["Last-Out Principal", 300],
        ["Total Unitranche Principal", 520], // Break: 250+300=550 != 520 -> FAIL!
        ["Term SOFR Rate", { value: 0.05, styleIdx: 4 }],
        ["SOFR Floor", { value: 0.01, styleIdx: 4 }],
        ["Effective Base Rate", { value: 0.05, styleIdx: 4 }],
        ["Unitranche Spread", { value: 0.06, styleIdx: 4 }],
        ["All-In Unitranche Coupon", { value: 0.11, styleIdx: 4 }],
        ["Annual Gross Unitranche Interest", 57.2],
        ["First-Out Spread", { value: 0.03, styleIdx: 4 }],
        ["First-Out All-In Yield", { value: 0.08, styleIdx: 4 }],
        ["First-Out Annual Interest", 20],
        ["Last-Out Enhanced Spread", { value: 0.095, styleIdx: 4 }], // Break: 6% + (250/300)*3% = 8.50% != 9.50% -> FAIL!
        ["Last-Out Enhanced Yield", { value: 0.145, styleIdx: 4 }],
        ["Last-Out Annual Interest", 43.5], // Break: 20 + 43.5 = 63.5 != 57.2 -> FAIL!
        ["Fixed Charge Coverage Ratio (FCCR)", 0.95], // Below 1.15x -> FAIL!
        ["Max Total Leverage Covenant", 6.0],
        ["Total Unitranche Leverage", 6.5], // Exceeds 6.0x -> FAIL!
        ["Enforcement Recovery Pool", 200],
        ["First-Out Recovery", 150], // Priority violation: FO gets 200 first! -> FAIL!
        ["Last-Out Recovery", 50], // LO gets 0 while FO is impaired! -> FAIL!
        ["Broken Cell", { formula: "1/0", value: "#DIV/0!" }],
      ],
    },
  ]);
}

describe("Crossfoot v13.9.0 — 1,520 CANONICAL FUNCTIONS & Institutional Direct Lending Unitranche FOLO AAL Engine", () => {
  test("clean Unitranche FOLO AAL & DDTL model achieves PASS (100/100 A+), proves AAL skim conservation & exports 2-tab live .xlsx", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^(?:1[3-9]|[2-9]\d)\./);
    const wb = await parseXlsxBytes(buildCleanUnitrancheXlsx(), "apex_unitranche.xlsx");
    const rep = runDirectLendingUnitrancheAudit({ xlsxModel: wb });

    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.unitrancheScore).toBe(100);
    expect(rep.metrics.unitrancheGrade).toBe("A+");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(28);
    expect(rep.metrics.totalUnitranchePrincipal).toBe(500_000_000);
    expect(rep.metrics.allInUnitrancheCouponPct).toBeCloseTo(11.25, 4);
    expect(rep.metrics.lastOutEnhancedSpreadPct).toBeCloseTo(8.0, 4);
    expect(rep.metrics.lastOutEnhancedYieldPct).toBeCloseTo(13.25, 4);
    expect(rep.metrics.yieldToTakeoutPct).toBeCloseTo(12.0, 4);
    expect(rep.metrics.fccrX).toBeCloseTo(80 / 61.25, 3);
    expect(rep.ddtlSchedule.length).toBe(3);

    const md = renderDirectLendingMarkdown(rep, { clientName: "Apex Credit", preparedBy: "KB" });
    expect(md).toContain("Direct Lending & Unitranche FOLO AAL Audit Memo");
    expect(md).toContain("Apex Credit");
    expect(md).toContain("13.25%");

    const expBytes = exportDirectLendingAuditXlsx(rep, { clientName: "Apex Credit", engagementPeriod: "Q4 2026" });
    const parsedExp = await parseXlsxBytes(expBytes, "unitranche_out.xlsx");
    const auditSheet = parsedExp.sheets.find((s) => s.name === "_Crossfoot_Unitranche_Audit");
    const ddtlSheet = parsedExp.sheets.find((s) => s.name === "_Crossfoot_DDTL_Schedule");
    expect(auditSheet).toBeDefined();
    expect(ddtlSheet).toBeDefined();
    expect(auditSheet!.cells.get("B8")?.formula).toMatch(/^=COUNTA\(/);
    expect(auditSheet!.cells.get("B8")?.evaluatedValue).toBe(rep.checks.length);
    expect(auditSheet!.cells.get("B9")?.evaluatedValue).toBe(rep.passCount);
    expect(ddtlSheet!.cells.get("C5")?.formula).toBe("=SUM(C2:C4)");
    expect(ddtlSheet!.cells.get("C5")?.evaluatedValue).toBe(75_000_000);
    expect(ddtlSheet!.cells.get("E5")?.formula).toBe("=E4");
    expect(ddtlSheet!.cells.get("E5")?.evaluatedValue).toBe(585_000_000);
  });

  test("broken Unitranche FOLO model triggers FAIL on principal split, AAL skim leak, FCCR breach, leverage breach, AAL priority violation & formula error", async () => {
    const wb = await parseXlsxBytes(buildBrokenUnitrancheXlsx(), "broken_unitranche.xlsx");
    const rep = runDirectLendingUnitrancheAudit({ xlsxModel: wb });

    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.failCount).toBeGreaterThanOrEqual(7);
    expect(rep.metrics.unitrancheScore).toBeLessThanOrEqual(69);
    expect(rep.checks.some((c) => c.kind === "DL_EVAL_ERROR" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "DL_FOLO_STRUCTURE" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "DL_AAL_SKIM_YIELD" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "DL_DDTL_COVENANTS" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "DL_AAL_ENFORCEMENT" && c.status === "FAIL")).toBe(true);
  });

  test("PDF Direct Lending Unitranche parity extracts FOLO split, AAL skim & FCCR cleanly", () => {
    const rows: Array<[string, string]> = [
      ["Adjusted EBITDA", "100.0"],
      ["First-Out Principal", "200.0"],
      ["Last-Out Principal", "300.0"],
      ["Total Unitranche Principal", "500.0"],
      ["Term SOFR Rate", "5.25%"],
      ["SOFR Floor", "1.00%"],
      ["Effective Base Rate", "5.25%"],
      ["Unitranche Spread", "6.00%"],
      ["All-In Unitranche Coupon", "11.25%"],
      ["First-Out Spread", "3.00%"],
      ["Last-Out Enhanced Spread", "8.00%"],
      ["Last-Out Enhanced Yield", "13.25%"],
      ["Fixed Charge Coverage Ratio (FCCR)", "1.78"],
    ];
    const mk = (r: number, lbl: string, txt: string, scale: bigint): PdfNumericCell => ({
      id: `p1-r${r}`,
      page: 1,
      rowIndex: r,
      colIndex: 0,
      rowLabel: lbl,
      colHeader: "Amount",
      rawText: txt,
      parsed: parseFinancialNumber(txt, { bannerScale: scale })!,
      bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
      appliedScale: scale,
      scaleSource: "banner",
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none",
      extractionConfidence: "EXACT",
    });
    const tableRows = rows.map(([label, rawText], idx) => {
      const scale = rawText.endsWith("%") || label.includes("FCCR") ? 1n : 1_000_000n;
      return {
        rowIndex: idx,
        label,
        cells: [mk(idx, label, rawText, scale)],
        isSubtotal: false,
        isTotal: false,
        underlineKind: "none" as const,
      };
    });
    const pdfDoc: PdfExtractionResult = {
      fileName: "unitranche_ic_memo.pdf",
      sha256Hex: "c".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [{ id: "t1", page: 1, title: "Unitranche FOLO Deal Summary ($ in millions)", bannerScale: 1_000_000n, headers: ["Line Item", "Amount"], rows: tableRows }],
      narrativeClaims: [],
      allNumericCells: tableRows.flatMap((r) => r.cells),
      warnings: [],
    };
    const rep = runDirectLendingUnitrancheAudit({ pdfDoc, sourceName: pdfDoc.fileName });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.unitrancheScore).toBe(100);
    expect(rep.failCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(8);
  });

  test("CLI `crossfoot unitranche` executes clean/broken models, exports .xlsx/.md, validates flags & supports decimal materiality", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v139-cli-"));
    try {
      const cleanPath = join(dir, "clean_unitranche.xlsx");
      const brokenPath = join(dir, "broken_unitranche.xlsx");
      const outXlsx = join(dir, "audit.xlsx");
      const outMemo = join(dir, "memo.md");
      writeFileSync(cleanPath, buildCleanUnitrancheXlsx());
      writeFileSync(brokenPath, buildBrokenUnitrancheXlsx());

      const rcClean = await runCli([
        "unitranche",
        cleanPath,
        "--max-fo-leverage",
        "2.5x",
        "--max-total-leverage",
        "6.0x",
        "--min-fccr",
        "1.15x",
        "--materiality",
        "0.5",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(rcClean).toBe(0);
      expect(readFileSync(outMemo, "utf-8")).toContain("Direct Lending & Unitranche FOLO AAL Audit Memo");
      const parsedOut = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "audit.xlsx");
      expect(parsedOut.sheets.some((s) => s.name === "_Crossfoot_Unitranche_Audit")).toBe(true);

      const rcBroken = await runCli(["unitranche", brokenPath, "--fail-on-red", "--json"]);
      expect(rcBroken).toBe(2);

      // Inverted FO > Total leverage must fail fast with exit code 1
      const rcInv = await runCli(["unitranche", cleanPath, "--max-fo-leverage", "6.5", "--max-total-leverage", "5.0"]);
      expect(rcInv).toBe(1);

      // Dotfile .xlsx output must fail fast with exit code 1
      const rcDot = await runCli(["unitranche", cleanPath, "--out-xlsx", join(dir, ".xlsx")]);
      expect(rcDot).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("ALL 10 new v13.9.0 *_ADD Statistical & Distribution handlers (1,520 canonical fns!) match exact values & reject invalid inputs", () => {
    const grid: Record<string, number | string | null> = {
      "1,1": -1000,
      "1,2": 400,
      "1,3": 500,
      "1,4": 600,
    };
    const ctx = {
      currentSheet: "S",
      getCellValue: (_sh: string, col: number, row: number) => ({
        status: "OK" as const,
        value: grid[`${col},${row}`] ?? null,
      }),
    };

    const cases: Array<[string, number]> = [
      ["=STDEV_ADD(111,222,333,444,555)", Math.sqrt(30802.5)],
      ["=VAR_ADD(111,222,333,444,555)", 30802.5],
      ["=RANK_ADD(400,A1:A4,1)", 2],
      ["=MODE_ADD(111,222,333,222,555)", 222],
      ["=PERCENTRANK_ADD(A1:A4,450,4)", 0.5],
      ["=NORMSDIST_ADD(0.75)", 0.7733726476231317],
      ["=NORMDIST_ADD(115,100,15,TRUE)", 0.8413447460685429],
      ["=NORMSINV_ADD(0.925)", 1.4395314709384563],
      ["=NORMINV_ADD(0.85,100,15)", 115.54650084240685],
      ["=POISSON_ADD(4,2.5,FALSE)", (Math.exp(-2.5) * Math.pow(2.5, 4)) / 24],
    ];
    for (const [formula, expected] of cases) {
      const r = evaluateFormula(formula, ctx);
      expect(r.status).toBe("OK");
      expect(Math.abs(Number(r.value) - expected)).toBeLessThanOrEqual(1e-10);
    }

    // Strict *_ADD edge-case validation
    expect(evaluateFormula("=STDEV_ADD(1,,3)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=VAR_ADD(TRUE,2,3)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=RANK_ADD(400,A1:A4,)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=MODE_ADD(1,2,3)", ctx).errorCode).toBe("#N/A");
    expect(evaluateFormula("=PERCENTRANK_ADD(A1:A4,450,)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=NORMSDIST_ADD(TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=NORMSDIST_ADD(0.5,TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=NORMDIST_ADD(100,100,0,TRUE)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=NORMSINV_ADD(1.0)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=NORMINV_ADD(0.5,100,-1)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=POISSON_ADD(-1,2.5,FALSE)", ctx).errorCode).toBe("#NUM!");

    // Verify 1,520/1,520 strictly unique oracle rows + Web Studio DOM & Strict CSP!
    const oracleSrc = readFileSync(join(import.meta.dir, "../oracle/libreoffice_xlsx_oracle.test.ts"), "utf8");
    const formulas = [...oracleSrc.matchAll(/\{\s*formula:\s*(?:"([^"]+)"|'([^']+)')\s*\}/g)].map((m) => (m[1] ?? m[2])!);
    expect(formulas.length).toBeGreaterThanOrEqual(1520);
    expect(new Set(formulas).size).toBe(formulas.length);

    const html = readFileSync(join(import.meta.dir, "../../apps/web/public/index.html"), "utf8");
    expect(html).toContain('id="open-unitranche-btn"');
    expect(html).toContain('id="unitranche-panel"');
    expect(html).toMatch(/Crossfoot v(?:1[3-9]|[2-9]\d)\.\d+\.\d+/);
    expect(html).not.toMatch(/\sstyle="/);
  });
});
