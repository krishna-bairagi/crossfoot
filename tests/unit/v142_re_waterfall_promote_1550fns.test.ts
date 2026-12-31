import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  parseFinancialNumber,
  renderReWaterfallMarkdown,
  runReWaterfallPromoteAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportReWaterfallAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

/**
 * Clean Institutional PERE Multifamily Development JV Waterfall Fixture ($ in Millions):
 * - Capital Stack: Land $30M + Hard $110M + Soft $22M + Contingency $8M = Total Dev Cost $170M
 * - Financing: Senior Construction Loan $102M + Mezzanine Debt $8.5M = Total Debt $110.5M (LTC 65.0%)
 * - Equity: LP Equity $53.55M (90.0%) + GP Co-Invest $5.95M (10.0%) = Total Equity $59.5M (Sources $170M = Uses $170M!)
 * - Stabilized Exit: Stabilized NOI $12.75M -> Yield on Cost 7.50%; Exit Cap Rate 5.50% -> Dev Spread 200 bps
 * - Gross Exit Valuation = $12.75M / 5.50% = $231.818182M
 * - Selling Costs $4.636364M, Debt Payoff $110.5M, Interim Operating CF $3.318182M -> Net Distributable Proceeds = $120.00M
 * - Project Profit = $60.50M, Project EM = 120 / 59.5 = 2.0168x, Project IRR = 21.5%
 * - 4-Tier Waterfall (Preferred Return 8.0%):
 *   - Tier 1 (Return of Capital + 8% Pref): 90/10 -> Total $74.0M (LP $66.6M, GP $7.4M)
 *   - Tier 2 (GP Catch-Up): 50/50 -> Total $6.0M (LP $3.0M, GP $3.0M)
 *   - Tier 3 (12% to 18% IRR Hurdle): 75/25 -> Total $24.0M (LP $18.0M, GP $6.0M)
 *   - Tier 4 (Residual >18% IRR): 60/40 -> Total $16.0M (LP $9.6M, GP $6.4M)
 * - Totals: LP Dist = $97.20M (LP EM = 1.8151x, LP IRR = 18.8%), GP Dist = $22.80M (GP EM = 3.8319x, GP IRR = 39.2%)
 * - GP Promote ($) = $22.80M - ($120M * 10%) = $10.80M; Effective GP Profit Share = ($22.80M - $5.95M) / $60.50M = 27.85%
 */
async function buildCleanReWaterfallWorkbook(overrides?: Record<string, number>) {
  const v = {
    land: 30,
    hard: 110,
    soft: 22,
    cont: 8,
    totalDevCost: 170,
    seniorDebt: 102,
    mezzDebt: 8.5,
    totalDebt: 110.5,
    ltc: 0.65,
    lpEq: 53.55,
    gpEq: 5.95,
    totEq: 59.5,
    lpShare: 0.9,
    gpShare: 0.1,
    noi: 12.75,
    yoc: 0.075,
    exitCap: 0.055,
    spreadBps: 200,
    grossExit: 12.75 / 0.055,
    sellCosts: 4.636364,
    debtPayoff: 110.5,
    interimCf: 120 - (12.75 / 0.055 - 4.636364 - 110.5),
    netProceeds: 120,
    projProfit: 60.5,
    projEm: 120 / 59.5,
    projIrr: 0.215,
    prefPct: 0.08,
    lpDist: 97.2,
    gpDist: 22.8,
    lpEm: 97.2 / 53.55,
    gpEm: 22.8 / 5.95,
    lpIrr: 0.188,
    gpIrr: 0.392,
    gpPromote: 10.8,
    gpProfitShare: (22.8 - 5.95) / 60.5,
    t4GpDist: 6.4,
    t4TotDist: 16.0,
    ...overrides,
  };

  const bytes = buildCleanXlsxBytes([
    {
      name: "JV_Waterfall",
      rows: [
        ["Harborview Multifamily Development JV — Waterfall & Promote Model ($ in Millions)", "", "", "", "", "", ""],
        ["Capital Stack & Development Yield", "Amount", "", "", "", "", ""],
        ["Land Acquisition Cost", v.land],
        ["Hard Construction Costs", v.hard],
        ["Soft Costs & Carry", v.soft],
        ["Construction Contingency", v.cont],
        ["Total Development Cost", v.totalDevCost],
        ["Senior Construction Loan", v.seniorDebt],
        ["Mezzanine Debt", v.mezzDebt],
        ["Total Construction Debt", v.totalDebt],
        ["Loan-to-Cost (LTC %)", { value: v.ltc, styleIdx: 4 }],
        ["LP Capital Contribution", v.lpEq],
        ["GP Co-Invest", v.gpEq],
        ["Total JV Equity", v.totEq],
        ["LP Ownership (%)", { value: v.lpShare, styleIdx: 4 }],
        ["GP Co-Invest Share (%)", { value: v.gpShare, styleIdx: 4 }],
        ["Stabilized NOI", v.noi],
        ["Yield on Cost (%)", { value: v.yoc, styleIdx: 4 }],
        ["Exit Cap Rate (%)", { value: v.exitCap, styleIdx: 4 }],
        ["Development Spread (bps)", v.spreadBps],
        ["Gross Exit Valuation", v.grossExit],
        ["Selling Costs", v.sellCosts],
        ["Debt Payoff", v.debtPayoff],
        ["Interim Operating Cash Flow", v.interimCf],
        ["Net Distributable Proceeds", v.netProceeds],
        ["Project Net Profit", v.projProfit],
        ["Project Equity Multiple (EM)", v.projEm],
        ["Project IRR", { value: v.projIrr, styleIdx: 4 }],
        ["Preferred Return Rate (%)", { value: v.prefPct, styleIdx: 4 }],
        ["Total LP Distributions", v.lpDist],
        ["Total GP Distributions", v.gpDist],
        ["LP Equity Multiple (EM)", v.lpEm],
        ["GP Equity Multiple (EM)", v.gpEm],
        ["LP Net IRR", { value: v.lpIrr, styleIdx: 4 }],
        ["GP Net IRR", { value: v.gpIrr, styleIdx: 4 }],
        ["GP Promote ($)", v.gpPromote],
        ["Effective GP Profit Share (%)", { value: v.gpProfitShare, styleIdx: 4 }],
        [],
        ["Waterfall Tier", "Hurdle IRR", "LP Split", "GP Split", "Tier Total", "LP Dist", "GP Dist"],
        ["Tier 1 — ROC & 8% Pref", { value: 0.08, styleIdx: 4 }, { value: 0.9, styleIdx: 4 }, { value: 0.1, styleIdx: 4 }, 74.0, 66.6, 7.4],
        ["Tier 2 — GP Catch-Up", { value: 0.12, styleIdx: 4 }, { value: 0.5, styleIdx: 4 }, { value: 0.5, styleIdx: 4 }, 6.0, 3.0, 3.0],
        ["Tier 3 — 12%-18% Promote", { value: 0.18, styleIdx: 4 }, { value: 0.75, styleIdx: 4 }, { value: 0.25, styleIdx: 4 }, 24.0, 18.0, 6.0],
        ["Tier 4 — Residual >18%", { value: 0.25, styleIdx: 4 }, { value: 0.6, styleIdx: 4 }, { value: 0.4, styleIdx: 4 }, v.t4TotDist, 9.6, v.t4GpDist],
      ],
    },
  ]);

  const wb = await parseXlsxBytes(bytes, "harborview_jv_waterfall.xlsx");
  return { bytes, wb };
}

describe("Crossfoot v14.2.0 — HISTORIC 1,550 CANONICAL FNS & 20th Enterprise Super-Engine (RE Development Waterfall & LP/GP Promote)", () => {
  test("passes 100/100 (A+) on a clean institutional 4-tier PERE Development JV Waterfall + 2-tab live .xlsx export", async () => {
    const { wb } = await buildCleanReWaterfallWorkbook();
    const rep = runReWaterfallPromoteAudit({ xlsxModel: wb, sourceName: "harborview_jv_waterfall.xlsx" });

    expect(rep.version).toBe(CROSSFOOT_VERSION);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(25);
    expect(rep.metrics.reScore).toBe(100);
    expect(rep.metrics.reGrade).toBe("A+");
    expect(rep.metrics.yieldOnCostPct).toBeCloseTo(7.5, 2);
    expect(rep.metrics.devSpreadBps).toBeCloseTo(200, 1);
    expect(rep.metrics.gpPromoteDollars).toBeCloseTo(10_800_000, 0);
    expect(rep.waterfallTiers.length).toBe(4);

    const md = renderReWaterfallMarkdown(rep, { clientName: "Harborview Partners JV", engagementPeriod: "5-Year Dev" });
    expect(md).toContain("Crossfoot Institutional Real Estate Development Waterfall & Promote Audit Memo");
    expect(md).toContain("Harborview Partners JV");
    expect(md).toContain("$10.80M");
    expect(md).toContain("Tier 4");

    const xlsxBytes = exportReWaterfallAuditXlsx(rep, { clientName: "Harborview Partners JV" });
    const outWb = await parseXlsxBytes(xlsxBytes, "out.xlsx");
    expect(outWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_RE_Waterfall_Audit", "_Crossfoot_Waterfall_Tiers"]);
    expect(outWb.sheets[0]!.cells.get("B8")?.evaluatedValue).toBe(rep.checks.length);
    expect(outWb.sheets[0]!.cells.get("B9")?.evaluatedValue).toBe(rep.passCount);
    expect(outWb.sheets[1]!.cells.get("E6")?.evaluatedValue).toBeCloseTo(120_000_000, 0);
  });

  test("catches Waterfall Cash Leakage, GP Clawback Breach (LP below Pref while GP took Promote) & caps score to <= 40 (F)", async () => {
    const { wb } = await buildCleanReWaterfallWorkbook({
      // Inject $5M waterfall leakage in Tier 4 + LP IRR below 8% Pref while GP took $10.8M promote!
      t4GpDist: 1.4,
      lpIrr: 0.062,
      gpIrr: 0.145,
    });
    const rep = runReWaterfallPromoteAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.title.includes("Tier Total Distribution") && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.title.includes("GP CLAWBACK BREACH") && c.status === "FAIL")).toBe(true);
    expect(rep.metrics.reScore).toBeLessThanOrEqual(40);
    expect(rep.metrics.reGrade).toBe("F");
  });

  test("returns INCOMPLETE on generic non-RE corporate financial statements & supports PDF + CLI `crossfoot rewaterfall`", async () => {
    const genericBytes = buildCleanXlsxBytes([
      {
        name: "IncomeStatement",
        rows: [
          ["Metric ($M)", "FY2025"],
          ["Revenue", 400],
          ["Gross Profit", 240],
          ["EBITDA", 95],
          ["Net Income", 55],
        ],
      },
    ]);
    const genRep = runReWaterfallPromoteAudit({ xlsxModel: await parseXlsxBytes(genericBytes, "gen.xlsx") });
    expect(genRep.overallStatus).toBe("INCOMPLETE");

    // PDF extraction test
    const mkRow = (idx: number, label: string, rawText: string) => ({
      rowIndex: idx,
      label,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      cells: [
        {
          id: `r-${idx}`,
          page: 1,
          rowIndex: idx,
          colIndex: 1,
          rowLabel: label,
          colHeader: "Model",
          rawText,
          parsed: parseFinancialNumber(rawText)!,
          bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
          appliedScale: 1n,
          scaleSource: "none" as const,
          isSubtotal: false,
          isTotal: false,
          underlineKind: "none" as const,
          extractionConfidence: "EXACT" as const,
        },
      ],
    });
    const pdfDoc: PdfExtractionResult = {
      fileName: "jv_om.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      narrativeClaims: [],
      allNumericCells: [],
      warnings: [],
      tables: [
        {
          id: "t1",
          page: 1,
          title: "JV Development Summary ($ in Millions)",
          bannerScale: 1_000_000n,
          headers: ["Metric", "Value"],
          rows: [
            mkRow(1, "Total Development Cost", "100.0"),
            mkRow(2, "Total Debt", "65.0"),
            mkRow(3, "Total Equity", "35.0"),
            mkRow(4, "LP Equity", "31.5"),
            mkRow(5, "GP Co-Invest", "3.5"),
            mkRow(6, "LP Ownership (%)", "90.0%"),
            mkRow(7, "GP Co-Invest Share (%)", "10.0%"),
            mkRow(8, "Net Distributable Proceeds", "70.0"),
            mkRow(9, "Total LP Distributions", "58.0"),
            mkRow(10, "Total GP Distributions", "12.0"),
            mkRow(11, "GP Promote ($)", "5.0"),
          ],
        },
      ],
    };
    const pdfRep = runReWaterfallPromoteAudit({ pdfDoc });
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.metrics.gpPromoteDollars).toBeCloseTo(5_000_000, 0);

    // CLI end-to-end test including all 3 new numeric flags
    const dir = mkdtempSync(join(tmpdir(), "cf_rewf_cli_"));
    try {
      const { bytes } = await buildCleanReWaterfallWorkbook();
      const inPath = join(dir, "jv.xlsx");
      const outXlsx = join(dir, "out_jv.xlsx");
      const outMemo = join(dir, "out_jv.md");
      writeFileSync(inPath, bytes);
      const rc = await runCli([
        "rewaterfall",
        inPath,
        "--max-ltc-pct",
        "70",
        "--min-dev-spread-bps",
        "150",
        "--min-gp-coinvest-pct",
        "5",
        "--client",
        "Harborview JV",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(rc).toBe(0);
      expect(readFileSync(outMemo, "utf-8")).toContain("Harborview JV");
      const outParsed = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "out_jv.xlsx");
      expect(outParsed.sheets.map((s) => s.name)).toEqual(["_Crossfoot_RE_Waterfall_Audit", "_Crossfoot_Waterfall_Tiers"]);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("HISTORIC 1,550 CANONICAL FUNCTIONS — all 10 new v14.2.0 Statistical, Database & Text *_ADD handlers + ARRAYFORMULA + Web Studio DOM", () => {
    const dbGrid: Record<string, string | number | null> = {
      "S!A1": "Dept", "S!B1": "Val", "S!C1": "Dept",
      "S!A2": "Dev", "S!B2": 100, "S!C2": "Dev",
      "S!A3": "Dev", "S!B3": 200,
      "S!A4": "Ops", "S!B4": 500,
      "S!D1": 10, "S!D2": 20, "S!D3": 30,
      "S!E1": 15, "S!E2": 25, "S!E3": 40,
      "S!F1": 65, "S!F2": 66,
    };
    const ctx = {
      currentSheet: "S",
      getCellValue: (sheet: string, col: number, row: number) => {
        const colL = String.fromCharCode(64 + col);
        const v = dbGrid[`${sheet}!${colL}${row}`];
        return { status: "OK" as const, value: v ?? null };
      },
    };

    const pairs: Array<[string, string]> = [
      ["=CONFIDENCE_ADD(0.05,18.5,81)", "=CONFIDENCE(0.05,18.5,81)"],
      ["=ZTEST_ADD(S!D1:D3,18,10)", "=ZTEST(S!D1:D3,18,10)"],
      ["=TTEST_ADD(S!D1:D3,S!E1:E3,2,3)", "=TTEST(S!D1:D3,S!E1:E3,2,3)"],
      ["=STDEVP_ADD(14,22,31,45,63)", "=STDEVP(14,22,31,45,63)"],
      ["=VARP_ADD(14,22,31,45,63)", "=VARP(14,22,31,45,63)"],
      ['=DSTDEVP_ADD(S!A1:B4,"Val",S!C1:C2)', '=DSTDEVP(S!A1:B4,"Val",S!C1:C2)'],
      ['=DVARP_ADD(S!A1:B4,"Val",S!C1:C2)', '=DVARP(S!A1:B4,"Val",S!C1:C2)'],
      ["=CHAR_ADD(87)", "=CHAR(87)"],
      ['=CODE_ADD("Waterfall")', '=CODE("Waterfall")'],
      ['=CLEAN_ADD("JV"&CHAR(7)&"Promote")', '=CLEAN("JV"&CHAR(7)&"Promote")'],
    ];
    for (const [addF, baseF] of pairs) {
      const rA = evaluateFormula(addF, ctx);
      const rB = evaluateFormula(baseF, ctx);
      expect(rA.status).toBe("OK");
      expect(rB.status).toBe("OK");
      if (typeof rB.value === "string") expect(rA.value).toBe(rB.value);
      else expect(Math.abs(Number(rA.value) - Number(rB.value))).toBeLessThanOrEqual(1e-12);
    }

    // Broadcast & strict guards
    expect(evaluateFormula("=ARRAYFORMULA(CHAR_ADD(S!F1:F2))", ctx).matrix).toEqual([["A"], ["B"]]);
    expect(evaluateFormula("=ARRAYFORMULA(CONFIDENCE_ADD(0.05,S!D1:D2,81))", ctx).matrix?.length).toBe(2);
    expect(evaluateFormula("=CHAR_ADD(S:S2!F1:F1)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=CONFIDENCE_ADD(TRUE,10,50)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=TTEST_ADD(VSTACK(TRUE,10,20),S!E1:E3,2,3)", ctx).status).toBe("OK");

    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf-8");
    expect(html).toContain('id="open-rewaterfall-btn"');
    expect(html).toContain('id="rewaterfall-panel"');
    expect(html).toMatch(/Crossfoot v(?:1[4-9]|[2-9]\d)\.\d+\.\d+/);
  });
});
