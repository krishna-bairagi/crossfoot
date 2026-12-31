import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  CROSSFOOT_VERSION,
  renderNarrativeFactCheckMarkdown,
  runNarrativeFactCheck,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportNarrativeFactCheckXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v12.6.0 — Institutional Board Deck & Earnings Release Narrative Fact-Check Engine + 1,390 CANONICAL FNS!", () => {
  test("PASS: Accurate Board Deck / Earnings Release verifies monetary, margin %, YoY growth %, leverage/coverage multiples & bps deltas + 2-tab live COUNTIF .xlsx", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "Financial_Model",
        rows: [
          ["Meridian Cloud Corp — Consolidated Financials ($ in millions)"],
          ["Line Item", "FY 2024", "FY 2025"],
          ["Total Revenue", 1000, 1100], // +10.0% YoY
          ["Cost of Goods Sold", 460, 490],
          ["Gross Profit", 540, 610], // GM 54.00% -> 55.45% (+145 bps)
          ["Operating Income", 250, 295], // OpM 26.82%
          ["Depreciation & Amortization", 75, 80],
          ["Adj. EBITDA", 345, 385], // +11.59% YoY, Margin 34.5% -> 35.0% (+50 bps)
          ["Interest Expense", 35, 40], // Interest coverage = 385/40 = 9.625x
          ["Net Income", 180, 225],
          ["Operating Cash Flow", 280, 325],
          ["Capital Expenditures", 70, 76], // FCF = 249 (22.64% margin)
          ["Cash and Cash Equivalents", 180, 230],
          ["Total Debt", 650, 692], // Net Debt = 462 -> Net Leverage = 462/385 = 1.20x, Total Leverage = 1.80x
        ],
      },
    ]);

    const narrative = [
      "FY 2025 Executive Summary:",
      "Revenue grew 10.0% to $1.10 billion while gross margin expanded 145 bps to 55.5%.",
      "Adj. EBITDA reached $385M (35.0% EBITDA margin), up 11.6% YoY, and free cash flow was $249 million.",
      "We ended the year with Net Debt of $462M, Net Leverage of 1.2x, and Interest Coverage of 9.6x.",
      "In FY 2024, revenue was $1.00 billion with gross margin of 54.0%.",
    ].join("\n");

    const rep = runNarrativeFactCheck({
      xlsxModel: await parseXlsxBytes(rawBytes, "meridian.xlsx"),
      narrativeText: narrative,
      narrativeSourceName: "Q4_Board_Deck.md",
    });

    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.metrics.totalClaims).toBeGreaterThanOrEqual(10);
    expect(rep.metrics.factCheckScore).toBe(100);
    expect(rep.metrics.factCheckGrade).toBe("A+");

    const md = renderNarrativeFactCheckMarkdown(rep, { clientName: "Meridian Cloud", preparedBy: "KB" });
    expect(md).toContain("Meridian Cloud");
    expect(md).toContain("100/100");

    const outXlsx = exportNarrativeFactCheckXlsx(rep, { clientName: "Meridian Cloud" });
    const parsedOut = await parseXlsxBytes(outXlsx, "factcheck_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_FactCheck", "_Crossfoot_ModelTruth"]);
    const formulas = [...parsedOut.sheets[0]!.cells.values()].map((c) => c.formula ?? "");
    expect(formulas.some((f) => f.includes("COUNTA("))).toBe(true);
    expect(formulas.some((f) => f.includes('COUNTIF(I') && f.includes('"PASS"'))).toBe(true);
    const totalCell = [...parsedOut.sheets[0]!.cells.values()].find((c) => c.formula?.includes("COUNTA("));
    expect(totalCell?.evaluatedValue).toBe(rep.checks.length);
  });

  test("FAIL: Catches Monetary Contradiction, Margin Overstatement, Growth Direction Reversal, Leverage Understatement, Currency Conflict & Unsubstantiated Metric", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "Model_Truth",
        rows: [
          ["Target Corp ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Total Revenue", 1000, 920], // -8.0% YoY DECLINE!
          ["Cost of Goods Sold", 500, 506],
          ["Gross Profit", 500, 414], // GM 50% -> 45% (-500 bps contraction!)
          ["Adj. EBITDA", 250, 184], // 20.0% margin
          ["Cash and Cash Equivalents", 40, 20],
          ["Total Debt", 700, 756], // Net Debt = 736 -> Net Leverage = 4.00x!
        ],
      },
    ]);

    const badDeck = [
      "Revenue grew 12.0% to $1.15 billion in FY 2025.",
      "Gross margin expanded 150 bps to 52.0%, while Adj. EBITDA reached €250M.",
      "Net leverage stood at 2.1x and ARR was $400M.", // ARR missing -> WARNING!
    ].join("\n");

    const rep = runNarrativeFactCheck({
      xlsxModel: await parseXlsxBytes(rawBytes, "target.xlsx"),
      narrativeText: badDeck,
    });

    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.failCount).toBeGreaterThanOrEqual(5);
    expect(rep.warningCount).toBeGreaterThanOrEqual(1);
    expect(rep.checks.some((c) => c.kind === "NFC_GROWTH_YOY_CLAIM" && c.status === "FAIL" && c.detail.includes("DIRECTION REVERSAL"))).toBe(true);
    expect(rep.checks.some((c) => c.kind === "NFC_MONEY_CLAIM" && c.status === "FAIL" && c.detail.includes("Currency conflict"))).toBe(true);
    expect(rep.checks.some((c) => c.kind === "NFC_MARGIN_PCT_CLAIM" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "NFC_BASIS_POINT_DELTA_CLAIM" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "NFC_MULTIPLE_RATIO_CLAIM" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "NFC_UNVERIFIED_CLAIM" && c.status === "WARNING")).toBe(true);
  });

  test("1,390 CANONICAL FUNCTIONS: +10 new v12.6.0 ODF/Calc *_ADD regression/covariance/variance handlers + strict guards + 1,390/1,390 STRICTLY UNIQUE Live Calc Oracle rows!", () => {
    const ctx: EvalContext = {
      currentSheet: "S1",
      getCellValue: (_sh, c, r) => {
        const g: Record<string, number> = {
          "1,1": 1200, "1,2": 850, "1,3": 950, "1,4": 400,
          "2,1": 2, "2,2": 3, "2,3": 1, "2,4": 4,
        };
        return { status: "OK", value: g[`${c},${r}`] ?? null };
      },
    };

    expect(Number(evaluateFormula("=STEYX_ADD(A2:A4,B2:B4)", ctx).value)).toBeCloseTo(Math.sqrt(320000 / 7), 8);
    expect(Number(evaluateFormula("=FORECAST_ADD(6,A2:A4,B2:B4)", ctx).value)).toBeCloseTo(1300 / 7, 8);
    expect(Number(evaluateFormula("=CORREL_ADD(A2:A4,B2:B4)", ctx).value)).toBeCloseTo(-Math.sqrt(529 / 721), 8);
    expect(Number(evaluateFormula("=PEARSON_ADD(A2:A4,B2:B4)", ctx).value)).toBeCloseTo(-Math.sqrt(529 / 721), 8);
    expect(Number(evaluateFormula("=COVAR_ADD(A2:A4,B2:B4)", ctx).value)).toBeCloseTo(-2300 / 9, 8);
    expect(Number(evaluateFormula("=COVARIANCE.P_ADD(A2:A4,B2:B4)", ctx).value)).toBeCloseTo(-2300 / 9, 8);
    expect(Number(evaluateFormula("=COVARIANCE.S_ADD(B1:B4,A1:A4)", ctx).value)).toBeCloseTo(-1000 / 3, 8);
    expect(evaluateFormula("=VAR.S_ADD(15,25,35,45,80)", ctx).value).toBe(625);
    expect(evaluateFormula("=VAR.P_ADD(15,25,35,45,80)", ctx).value).toBe(500);
    expect(evaluateFormula("=STDEV.S_ADD(15,25,35,45,80)", ctx).value).toBe(25);

    // Strict empty_arg / boolean / non-numeric scalar rejection
    expect(evaluateFormula("=STEYX_ADD(A2:A4,)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=FORECAST_ADD(TRUE,A2:A4,B2:B4)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=CORREL_ADD(TRUE,FALSE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula('=PEARSON_ADD("abc",1)', ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=COVAR_ADD(TRUE,B2:B4)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=COVARIANCE.P_ADD(A2:A4,)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=COVARIANCE.S_ADD(TRUE,FALSE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=VAR.S_ADD(15,)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=VAR.P_ADD(TRUE,25)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=STDEV.S_ADD(15,)", ctx).errorCode).toBe("#VALUE!");

    // Verify 1,390/1,390 strictly unique Live Calc Oracle rows!
    const oracleSrc = readFileSync(join(process.cwd(), "tests/oracle/libreoffice_xlsx_oracle.test.ts"), "utf-8");
    const formulaMatches = [...oracleSrc.matchAll(/\[\s*"[A-Z0-9_]+",\s*\{\s*formula:\s*(['"`])(=[\s\S]*?)\1\s*\}\s*\]/g)].map((m) => m[2]!);
    expect(formulaMatches.length).toBeGreaterThanOrEqual(1390);
    expect(new Set(formulaMatches).size).toBe(formulaMatches.length);
  });

  test("CLI `crossfoot factcheck` end-to-end + Web Studio v12.6.0 DOM & Strict CSP invariants", () => {
    expect(CROSSFOOT_VERSION).toMatch(/^1[2-9]\.\d+\.\d+$/);
    const dir = mkdtempSync(join(tmpdir(), "cf_v126_nfc_"));
    try {
      const modelPath = join(dir, "model.xlsx");
      const deckPath = join(dir, "deck.md");
      const outXlsx = join(dir, "fc.xlsx");
      const outMd = join(dir, "fc.md");
      writeFileSync(
        modelPath,
        buildCleanXlsxBytes([
          {
            name: "Summary",
            rows: [
              ["Acme Corp ($ in millions)"],
              ["Line", "FY 2024", "FY 2025"],
              ["Total Revenue", 500, 600],
              ["Adj. EBITDA", 150, 180],
            ],
          },
        ]),
      );
      writeFileSync(deckPath, "Revenue grew 20.0% to $600M with Adj. EBITDA of $180M (30.0% EBITDA margin).", "utf-8");

      const res = spawnSync(
        "bun",
        ["run", "packages/cli/src/index.ts", "factcheck", modelPath, deckPath, "--out-xlsx", outXlsx, "--out-memo", outMd, "--json", "--fail-on-red"],
        { cwd: process.cwd(), encoding: "utf-8" },
      );
      expect(res.status).toBe(0);
      const parsed = JSON.parse(res.stdout);
      expect(parsed.overallStatus).toBe("PASS");
      expect(parsed.metrics.verifiedPass).toBe(4);
      expect(readFileSync(outMd, "utf-8")).toContain("Narrative Fact-Check Memo");
      expect(readFileSync(outXlsx).length).toBeGreaterThan(1000);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }

    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf-8");
    expect(html).toContain('id="open-nfc-btn"');
    expect(html).toContain('id="nfc-panel"');
    expect(html).toContain('id="nfc-narrative-input"');
    expect(html).toContain("connect-src 'none'");
    expect(html).not.toMatch(/\sstyle\s*=/i);
    const mainSrc = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf-8");
    expect(mainSrc).not.toMatch(/\.innerHTML\s*=/);
  });
});
