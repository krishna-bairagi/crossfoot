import { describe, expect, test } from "bun:test";
import { buildCleanXlsxBytes, evaluateFormula, exportNarrativeFactCheckXlsx, parseCsvWorkbook, parseXlsxBytes, type EvalContext } from "../../packages/xlsx/src/index.ts";
import { renderNarrativeFactCheckMarkdown, runNarrativeFactCheck } from "../../packages/core/src/index.ts";

describe("Red-Team Round 116 Regressions (RT116-01 .. RT116-23) — Narrative Fact-Check & 1,390 Canonical Fns", () => {
  test("RT116-01, RT116-02, RT116-06 & RT116-07: Abbreviation-safe sentence splitting (Adj. EBITDA, vs.), anchored margin lookahead, multi-period positional binding & '2024 revenue' / 'Full-year 2024'", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "Model",
        rows: [
          ["Meridian Corp ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025", "Q1 2025", "Q4 2025"],
          ["Total Revenue", 1000, 1100, 250, 300],
          ["Gross Profit", 540, 610, 135, 168],
          ["Adj. EBITDA", 345, 385, 85, 108],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(rawBytes, "meridian.xlsx");

    const prose = [
      // RT116-01: Adj. EBITDA & vs. MUST NOT split sentences and detach periods!
      "In FY 2024, Adj. EBITDA was $345M.",
      "Q4 2025 vs. Q1 2025: revenue was $300M in Q4 2025.",
      // RT116-02: "(35% margin)" within 35 chars MUST NOT drop Adj. EBITDA or Revenue!
      "Adj. EBITDA of $385M (35.0% margin).",
      // RT116-06: Multi-period sentences bind each claim to its own period!
      "In FY 2024, revenue was $1.00B; in FY 2025, revenue was $1.10B.",
      "Revenue grew from $1.00B in FY 2024 to $1.10B in FY 2025.",
      // RT116-07: Leading year & Full-year prefix!
      "2024 revenue was $1.00B and Full-year 2024 gross margin was 54.0%.",
    ].join("\n");

    const rep = runNarrativeFactCheck({ xlsxModel: wb, narrativeText: prose });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.metrics.totalClaims).toBeGreaterThanOrEqual(9);
    expect(rep.checks.some((c) => c.metricKey === "ADJ_EBITDA" && c.period === "FY 2024" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.metricKey === "ADJ_EBITDA" && c.period === "FY 2025" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.metricKey === "REVENUE" && c.period === "Q4 2025" && c.status === "PASS")).toBe(true);
  });

  test("RT116-03, RT116-04, RT116-08 & RT116-09: EU decimal parsing, CSV inlineSuffixScaled no double-scaling, EVAL_ERROR skip & classifyTruthRow ratio exclusions", async () => {
    // RT116-03: EU locale strings ("1.250,50", "250,25")
    const euBytes = buildCleanXlsxBytes([
      {
        name: "EU_Model",
        rows: [
          ["EuroCorp (€ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Revenue", "1.250,50"],
          ["Adj. EBITDA", "250,25"],
          ["Free cash flow conversion", "85,00"], // RT116-09: MUST NOT hijack FCF!
          ["Total debt / EBITDA", "2,50"], // RT116-09: MUST NOT hijack TOTAL_DEBT!
          ["Cash paid for income taxes", "99,00"], // RT116-09: MUST NOT hijack INCOME_TAX!
          ["Other operating income", "999,00"], // RT116-09: MUST NOT hijack OP_INCOME!
          ["Operating income before depreciation", "250,25"], // RT116-09: MUST NOT hijack OP_INCOME!
        ],
      },
    ]);
    const euWb = await parseXlsxBytes(euBytes, "eu.xlsx");
    const euRep = runNarrativeFactCheck({
      xlsxModel: euWb,
      narrativeText: "Revenue reached €1,250.5M with Adj. EBITDA of €250.25M.",
    });
    expect(euRep.overallStatus).toBe("PASS");
    expect(euRep.modelTruth[0]!.revenue).toBeCloseTo(1_250_500_000, 0);
    expect(euRep.modelTruth[0]!.fcf).toBeUndefined();
    expect(euRep.modelTruth[0]!.totalDebt).toBeUndefined();
    expect(euRep.modelTruth[0]!.operatingIncome).toBeUndefined();

    // RT116-04: CSV with inlineSuffixScaled "$1.1B" under "($ in millions)" must NOT double-scale!
    const csvWb = await parseCsvWorkbook("Acme ($ in millions),,\nMetric,FY 2024,FY 2025\nTotal Revenue,$1.0B,$1.1B\n", "acme.csv");
    const csvRep = runNarrativeFactCheck({ xlsxModel: csvWb, narrativeText: "Revenue was $1.10B in FY 2025." });
    expect(csvRep.overallStatus).toBe("PASS");
    expect(csvRep.modelTruth.find((t) => t.period === "FY 2025")!.revenue).toBe(1_100_000_000);

    // RT116-08: Broken formula with stale cachedValue must be skipped with warning!
    const errWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Broken",
          rows: [
            ["Broken Corp ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Total Revenue", { formula: "=1/0", value: 999 }],
            ["Net Revenue", 500],
          ],
        },
      ]),
      "broken.xlsx",
    );
    const errRep = runNarrativeFactCheck({ xlsxModel: errWb, narrativeText: "Revenue was $500M in FY 2025." });
    expect(errRep.overallStatus).toBe("PASS");
    expect(errRep.warnings.some((w) => w.includes("Skipped broken formula cell"))).toBe(true);
  });

  test("RT116-05, RT116-15, RT116-16, RT116-17, RT116-18, RT116-20, RT116-22 & RT116-23: Negative money/losses/Net Cash, CAD ISO, flat YoY, margin % delta, NaN tolerance, currency conflict variance undefined, PDF [p.N] & 23-col Truth tab", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "LossMaker",
        rows: [
          ["GrowthCo ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Total Revenue", 500, 500], // Flat YoY (0%)
          ["Gross Profit", 250, 257.5], // GM 50.0% -> 51.5% (+1.5% / +150 bps)
          ["Operating Income", -40, -30],
          ["Net Income", -50, -45],
          ["Free Cash Flow", -30, -25],
          ["Cash and Cash Equivalents", 150, 200],
          ["Total Debt", 150, 150], // Net Debt = -50 -> Net Cash of $50M!
          ["Interest Expense", 10, 10],
          ["ARR", 480, 520],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(rawBytes, "growthco.xlsx");
    const prose = [
      "[p.3] Revenue was flat YoY at $500M while gross margin expanded 1.5%.",
      "Operating loss of $30 million, net loss of -$45M, free cash flow was ($25M), and net cash of $50M.",
    ].join("\n");

    // RT116-16: NaN / negative tolerances fall back safely to defaults (never cause spurious FAIL)!
    const rep = runNarrativeFactCheck(
      { xlsxModel: wb, narrativeText: prose, narrativeSourceName: "deck.pdf" },
      { moneyTolerancePct: Number.NaN, pctTolerancePp: -5 },
    );
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.checks.some((c) => c.sourceLocation === "deck.pdf p.3")).toBe(true); // RT116-18
    expect(rep.checks.some((c) => c.metricKey === "NET_INCOME" && c.claimedValue === -45_000_000 && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.metricKey === "FCF" && c.claimedValue === -25_000_000 && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.metricKey === "NET_DEBT" && c.claimedValue === -50_000_000 && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.metricKey === "GROSS_MARGIN_BPS" && c.claimedValue === 150 && c.status === "PASS")).toBe(true);

    // RT116-17 + RT116-15 + RT116-22: Currency conflict (CAD vs USD) has variance === undefined; "$0B" vs $500M MUST FAIL!
    const badRep = runNarrativeFactCheck({
      xlsxModel: wb,
      narrativeText: "Revenue of CAD 500M. Revenue of $0B.",
    });
    const cadCheck = badRep.checks.find((c) => c.detail.includes("Currency conflict"));
    expect(cadCheck?.status).toBe("FAIL");
    expect(cadCheck?.variance).toBeUndefined();
    const zeroCheck = badRep.checks.find((c) => c.claimText.includes("$0B"));
    expect(zeroCheck?.status).toBe("FAIL");

    // RT116-20 & RT116-23: Markdown uses "pp" on PCT variance; exporter has 23-col _Crossfoot_ModelTruth!
    const md = renderNarrativeFactCheckMarkdown(rep);
    expect(md).toContain("pp");
    const outXlsx = exportNarrativeFactCheckXlsx(rep);
    const parsedOut = await parseXlsxBytes(outXlsx, "out_rt116.xlsx");
    const truthHeaders = [...parsedOut.sheets[1]!.cells.values()].filter((c) => c.row === 1).map((c) => String(c.cachedValue ?? ""));
    expect(truthHeaders.length).toBe(23);
    expect(truthHeaders).toContain("Interest Expense");
    expect(truthHeaders).toContain("Total Leverage (x)");
    expect(truthHeaders).toContain("ARR");
  });

  test("RT116-10, RT116-11 & RT116-14: Formula parity — VAR.P_ADD(LAMBDA) #VALUE!, ARRAYFORMULA(FORECAST_ADD(TRUE,...)) #VALUE!, COVAR_ADD string/Infinity guards & single-eval", () => {
    const ctx: EvalContext = {
      currentSheet: "S1",
      getCellValue: (_sh, c, r) => {
        const g: Record<string, number> = {
          "3,3": 850, "3,4": 950, "3,5": 400,
          "4,3": 3, "4,4": 1, "4,5": 4,
        };
        return { status: "OK", value: g[`${c},${r}`] ?? null };
      },
    };

    // RT116-10: VAR.P_ADD rejects LAMBDA with #VALUE!
    expect(evaluateFormula("=VAR.P_ADD(LAMBDA(x,x))", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=VAR.P_ADD(HSTACK(1,2),LAMBDA(x,x))", ctx).errorCode).toBe("#VALUE!");

    // RT116-11: ARRAYFORMULA(FORECAST_ADD(HSTACK(TRUE,6),...)) returns #VALUE! for boolean element!
    const afRes = evaluateFormula("=ARRAYFORMULA(FORECAST_ADD(HSTACK(TRUE,6),C3:C5,D3:D5))", ctx);
    expect(afRes.matrixErrors?.["0,0"]).toBe("#VALUE!");

    // RT116-14: Direct numeric strings -> #VALUE! and non-finite Infinity -> #NUM! (NOT #DIV/0! or 0!)
    expect(evaluateFormula('=COVAR_ADD("3","4")', ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula('=FORECAST_ADD(6,"3","4")', ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=COVAR_ADD(1E308+1E308,1)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=COVAR_ADD(HSTACK(1,2),HSTACK(3,1E308*2))", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=STEYX_ADD(HSTACK(1,2,3),HSTACK(4,5,1E308*2))", ctx).errorCode).toBe("#NUM!");
  });
});
