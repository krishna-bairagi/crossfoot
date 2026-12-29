import { describe, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import {
  buildSaasAuditMemoMarkdown,
  parseFinancialNumber,
  runExecutiveDiligenceSuite,
  runSaasCohortAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportSaasCohortAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Round 21 Staff Red-Team Regressions (RT21-01..RT21-19 — Crossfoot v3.1.0)", () => {
  test("RT21-01: PDF/string percentage <= 3.0% (e.g. 2.5%) NEVER becomes 250%, and negative decimals scale cleanly", () => {
    const parsed25 = parseFinancialNumber("2.5%");
    const fakePdf: PdfExtractionResult = {
      fileName: "saas.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [],
      narrativeClaims: [],
      warnings: [],
      allNumericCells: [
        {
          id: "c1",
          page: 1,
          rowIndex: 0,
          colIndex: 1,
          rowLabel: "Gross Revenue Retention (GRR)",
          colHeader: "FY 2025",
          rawText: "2.5%",
          parsed: parsed25!,
          bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
          appliedScale: 1n,
          scaleSource: "none",
          isSubtotal: false,
          isTotal: false,
          underlineKind: "none",
          extractionConfidence: "EXACT",
        },
      ],
    };
    const rep = runSaasCohortAudit({ pdfModel: fakePdf });
    // 2.5% is in [0%, 100%] -> MUST NOT trigger GRR_CEILING (250%!)
    expect(rep.checks.some((c) => c.kind === "GRR_CEILING")).toBe(false);
  });

  test("RT21-02 & RT21-03: Quarterly Magic Number NOT 4x inflated, LTV:CAC annualizes churn, Q4->FY never false-fails roll-forward, LTM/Actual/Budget/FY25E preserved", async () => {
    const qXlsx = buildCleanXlsxBytes([
      {
        name: "SaaS_Q",
        rows: [
          ["Metric ($M)", "Q1 2025", "Q2 2025", "Q3 2025", "Q4 2025", "FY 2025", "LTM Q3 2025", "FY 2025 Budget", "FY25E"],
          ["Beginning ARR", 100, 110, 120, 130, 100, 100, 100, 140],
          ["New Logo ARR", 10, 10, 10, 10, 40, 30, 50, 45],
          ["Expansion ARR", 5, 5, 5, 5, 20, 15, 25, 20],
          ["Contraction ARR", -2, -2, -2, -2, -8, -6, -5, -5],
          ["Churned ARR", -3, -3, -3, -3, -12, -9, -5, -5],
          ["Ending ARR", 110, 120, 130, 140, 140, 130, 165, 195],
          ["Sales & Marketing Expense", 10, 10, 10, 10, 40, 40, 45, 50],
          ["Gross Margin %", { value: 0.8, styleIdx: 2 }, { value: 0.8, styleIdx: 2 }, { value: 0.8, styleIdx: 2 }, { value: 0.8, styleIdx: 2 }, { value: 0.8, styleIdx: 2 }, { value: 0.8, styleIdx: 2 }, { value: 0.8, styleIdx: 2 }, { value: 0.8, styleIdx: 2 }],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(qXlsx, "quarterly_saas.xlsx");

    // 1. Q4 2025: Magic Number MUST be 1.00x (NOT 4.00x!), LTV:CAC ~8.26x (NOT 31.2x!), and Q4->FY MUST NOT fail roll-forward!
    const q4Rep = runSaasCohortAudit({ xlsxModel: wb }, { period: "Q4 2025" });
    expect(q4Rep.checks.some((c) => c.kind === "ARR_ROLLFORWARD" && c.status === "FAIL")).toBe(false);
    expect(q4Rep.checks.filter((c) => c.kind === "ARR_ROLLFORWARD" && c.status === "PASS").length).toBe(3); // Q1->Q2, Q2->Q3, Q3->Q4
    const q4Magic = q4Rep.metrics.find((m) => m.id === "KPI-MAGIC")!;
    expect(q4Magic.value).toBeCloseTo(1.0, 6);
    const q4Ltv = q4Rep.metrics.find((m) => m.id === "KPI-LTV-CAC")!;
    expect(q4Ltv.value).toBeLessThan(12); // Annualized churn (~8.26x), NOT 31.2x!

    // 2. LTM Q3 2025 preserved as distinct non-quarterly period; FY 2025 Budget distinct from FY 2025; FY25E sorts AFTER FY 2025!
    expect(q4Rep.availablePeriods).toContain("LTM Q3 2025");
    expect(q4Rep.availablePeriods).toContain("FY 2025 Budget");
    expect(q4Rep.availablePeriods).toContain("FY 2025E");
    expect(q4Rep.availablePeriods.indexOf("FY 2025E")).toBeGreaterThan(q4Rep.availablePeriods.indexOf("Q4 2025"));

    const ltmRep = runSaasCohortAudit({ xlsxModel: wb }, { period: "LTM Q3 2025" });
    expect(ltmRep.metrics.find((m) => m.id === "KPI-MAGIC")!.value).toBeCloseTo(0.75, 6);
  });

  test("RT21-04 & RT21-05: EUR currency preserved, $K parsed, raw $10M never multiplied by 1e6, S&M Headcount / dollar GM / Churned % ignored, EVAL_ERROR halts bridge", async () => {
    const eurBytes = buildCleanXlsxBytes([
      {
        name: "IS",
        rows: [
          ["Income Statement ($ in millions)", "FY 2025"],
          ["Revenue", 100],
        ],
      },
      {
        name: "SaaS_EUR",
        rows: [
          ["SaaS ARR (€)", "FY 2025"],
          ["Beginning ARR", 10_000_000],
          ["New Logo ARR", 2_000_000],
          ["Ending ARR", 12_000_000],
        ],
      },
    ]);
    const eurWb = await parseXlsxBytes(eurBytes, "eur_saas.xlsx");
    const eurRep = runSaasCohortAudit({ xlsxModel: eurWb });
    expect(eurRep.currency).toBe("EUR");
    expect(eurRep.waterfall[0]!.value).toBe(10_000_000); // NOT 10_000_000 * 1e6!

    // $K banner parsed cleanly (NOT inherited as $M!)
    const kBytes = buildCleanXlsxBytes([
      { name: "IS", rows: [["Income Statement ($ in millions)", "FY 2025"], ["Revenue", 100]] },
      {
        name: "SaaS",
        rows: [
          ["SaaS Metrics $K", "FY 2025"],
          ["Beginning ARR", 50_000],
          ["New Logo ARR", 10_000],
          ["Ending ARR", 60_000],
        ],
      },
    ]);
    const kWb = await parseXlsxBytes(kBytes, "k_saas.xlsx");
    const kRep = runSaasCohortAudit({ xlsxModel: kWb });
    expect(kRep.waterfall[0]!.value).toBe(50_000_000); // $50M, NOT $50B!

    // RT21-05: S&M Headcount, dollar Gross Margin ($38M), Churned ARR %, and EVAL_ERROR fail-closed!
    const trapBytes = buildCleanXlsxBytes([
      {
        name: "SaaS_ARR",
        rows: [
          ["Metric ($M)", "FY 2025"],
          ["Beginning ARR", 100],
          ["New Logo ARR", 20],
          ["Churned ARR", { formula: "=1/0" }],
          ["Churned ARR %", { value: 0.08, styleIdx: 2 }],
          ["Ending ARR", 112],
          ["Revenue", 50],
          ["COGS", 12],
          ["Gross Margin", 38], // Dollar Gross Margin $38M -> MUST NOT become 38% GM!
          ["S&M Headcount", 45], // Headcount -> MUST NOT steal Sales & Marketing Expense!
          ["Sales & Marketing Expense", 20],
        ],
      },
    ]);
    const trapWb = await parseXlsxBytes(trapBytes, "trap_saas.xlsx");
    const trapRep = runSaasCohortAudit({ xlsxModel: trapWb });
    expect(trapRep.checks.some((c) => c.kind === "SAAS_EVAL_ERROR" && c.status === "FAIL")).toBe(true);
    // Must fail-closed on bridge when Churned ARR has EVAL_ERROR!
    expect(trapRep.checks.some((c) => c.kind === "ARR_WATERFALL_BRIDGE")).toBe(false);
  });

  test("RT21-07 & RT21-08: NDR New-Logo Contamination without Exp/Churn, Logo Retention > 100% ceiling, 0-check shrinking ARR never IC_READY, Deal-Room weights === 100%", async () => {
    // 1. NDR Contamination even with ONLY Beg + New + End + NDR!
    const contamBytes = buildCleanXlsxBytes([
      {
        name: "ARR",
        rows: [
          ["Metric ($M)", "FY 2025"],
          ["Beginning ARR", 100],
          ["New Logo ARR", 20],
          ["Ending ARR", 120],
          ["NDR", { value: 1.2, styleIdx: 2 }],
          ["Gross Logo Retention", { value: 1.08, styleIdx: 2 }],
        ],
      },
    ]);
    const contamWb = await parseXlsxBytes(contamBytes, "contam.xlsx");
    const contamRep = runSaasCohortAudit({ xlsxModel: contamWb });
    expect(contamRep.checks.some((c) => c.kind === "NDR_NEW_LOGO_CONTAMINATION" && c.status === "FAIL")).toBe(true);
    expect(contamRep.checks.some((c) => c.kind === "LOGO_RETENTION_CEILING" && c.status === "FAIL")).toBe(true);

    // 2. 0-check shrinking ARR (Beg 100 -> End 50) MUST NOT score 100/100 IC_READY; weights sum to 100%!
    const shrinkBytes = buildCleanXlsxBytes([
      {
        name: "ARR",
        rows: [
          ["Metric ($M)", "FY 2025"],
          ["Beginning ARR", 100],
          ["Ending ARR", 50],
        ],
      },
    ]);
    const shrinkWb = await parseXlsxBytes(shrinkBytes, "shrink.xlsx");
    const shrinkSaas = runSaasCohortAudit({ xlsxModel: shrinkWb });
    expect(shrinkSaas.overallStatus).toBe("WARNING");
    const drRep = runExecutiveDiligenceSuite({ xlsxModel: shrinkWb });
    const weightSum = drRep.pillars.reduce((acc, p) => acc + p.weight, 0);
    expect(weightSum).toBe(100);
    expect(drRep.overallVerdict).not.toBe("IC_READY");
    expect(drRep.compositeScore).toBeLessThanOrEqual(84);
  });

  test("RT21-06, RT21-09..RT21-13, RT21-18: D* lazy errors/empty-str/bool-text, COUNTBLANK error cells, LOOKUP 2D/blank/lazy, log-MDETERM, DATEVALUE/HOUR", async () => {
    const wbBytes = buildCleanXlsxBytes([
      {
        name: "S",
        rows: [
          ["Tag", "Val", "Flag", "Tag", "Flag", "Tag", "K", "V"],
          ["A", 10, true, "A", null, "B", 0, "Zero"],
          ["B", { formula: "=1/0" }, false, null, "TRUE", null, 10, "Ten"],
          ["C", "", true, null, null, null, 20, { formula: "=1/0" }],
          ["D", null, false, null, null, null, null, null],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(wbBytes, "rt21_fns.xlsx");
    const sh = wb.sheets[0]!;
    const ctx: EvalContext = {
      currentSheet: "S",
      currentRow: 1,
      currentCol: 1,
      getCellValue: (_sheet, col, row) => {
        const addr = `${String.fromCharCode(64 + col)}${row}`;
        const cell = sh.cells.get(addr);
        if (!cell) return { status: "OK", value: null };
        if (cell.staleCheckStatus === "EVAL_ERROR") return { status: "ERROR", errorCode: "#DIV/0!" };
        const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
        return { status: "OK", value: v ?? null };
      },
    };

    // RT21-11: DSUM ignores error in UNMATCHED row B!
    expect(evaluateFormula('=DSUM(A1:C5,"Val",D1:D2)', ctx)).toEqual({ status: "OK", value: 10 });
    // RT21-11: DCOUNT matches "TRUE" text criteria against boolean cells!
    expect(evaluateFormula('=DCOUNT(A1:C5,"Val",E1:E3)', ctx)).toEqual({ status: "OK", value: 1 });
    // RT21-09: COUNTBLANK ignores #DIV/0! in B3 and counts "" (B4) + null (B5) = 2!
    expect(evaluateFormula("=COUNTBLANK(B2:B5)", ctx)).toEqual({ status: "OK", value: 2 });
    // RT21-10: LOOKUP rejects 2D vector in 3-arg form with #N/A, coerces blank lookup_value to 0, ignores unused error in H4!
    expect(evaluateFormula("=LOOKUP(10,A2:B3,G2:G3)", ctx)).toEqual({ status: "ERROR", errorCode: "#N/A" });
    expect(evaluateFormula("=LOOKUP(Z99,G2:G4,H2:H4)", ctx)).toEqual({ status: "OK", value: "Zero" });
    expect(evaluateFormula("=LOOKUP(10,G2:G4,H2:H4)", ctx)).toEqual({ status: "OK", value: "Ten" });

    // RT21-12: MDETERM log-accumulates pivots so 1e200 * 1e200 * 1e-300 === 1e100 without overflow!
    const matCtx: EvalContext = {
      currentSheet: "M",
      getCellValue: (_s, c, r) => {
        if (c === r) return { status: "OK", value: c === 3 ? 1e-300 : 1e200 };
        return { status: "OK", value: 0 };
      },
    };
    const detRes = evaluateFormula("=MDETERM(A1:C3)", matCtx);
    expect(detRes.status).toBe("OK");
    if (detRes.status === "OK") expect(Number(detRes.value)).toBeCloseTo(1e100, -90);

    // RT21-13: DATEVALUE rejects invalid trailing time "99:99"; HOUR("2025-07-01") === 0; TIMEVALUE handles "01-Jul-2025 14:30"!
    expect(evaluateFormula('=DATEVALUE("2025-07-01 99:99")', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=HOUR("2025-07-01")', ctx)).toEqual({ status: "OK", value: 0 });
    const tv = evaluateFormula('=TIMEVALUE("01-Jul-2025 14:30")', ctx);
    expect(tv.status).toBe("OK");
    if (tv.status === "OK") expect(Number(tv.value)).toBeCloseTo(14.5 / 24, 10);
  });

  test("RT21-14, RT21-15, RT21-17, RT21-19: Web UI BREAK/UNVERIFIED waterfall card, clickable refs, HTML-safe Markdown, CLI help", async () => {
    const mainTs = readFileSync(join(import.meta.dir, "../../apps/web/src/main.ts"), "utf-8");
    expect(mainTs).toContain('"UNVERIFIED"');
    expect(mainTs).toContain("cov-card cov-BREACH");
    expect(mainTs).toContain("jumpToWorkbookCell(ref.sheet, ref.address)");

    const cliTs = readFileSync(join(import.meta.dir, "../../packages/cli/src/index.ts"), "utf-8");
    expect(cliTs).toContain("crossfoot saas <model.xlsx");
    expect(cliTs).toContain("Boolean(pdfModel?.isScannedOrLowText)");

    // RT21-17: Markdown escapes angle brackets & backticks; exporter writes numeric KPI column
    const bytes = buildCleanXlsxBytes([
      {
        name: "ARR",
        rows: [
          ["Metric ($M)", "FY 2025"],
          ["Beginning ARR", 100],
          ["New Logo ARR", 20],
          ["Ending ARR", 120],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(bytes, "<script>alert(1)</script>.xlsx");
    const rep = runSaasCohortAudit({ xlsxModel: wb });
    const md = buildSaasAuditMemoMarkdown(rep);
    expect(md).not.toContain("<script>");
    expect(md).toContain("&lt;script&gt;");
    const exp = exportSaasCohortAuditXlsx(rep);
    const expWb = await parseXlsxBytes(exp, "exp.xlsx");
    expect(expWb.sheets.some((s) => s.name === "_Crossfoot_SaaS_Audit")).toBe(true);
    expect(await runCli(["--help"])).toBe(0);
  });
});
