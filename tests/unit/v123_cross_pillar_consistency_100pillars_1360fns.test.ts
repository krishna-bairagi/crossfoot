import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  buildDealRoomMemoMarkdown,
  renderCrossPillarConsistencyMarkdown,
  runCrossPillarConsistencyAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportCrossPillarConsistencyXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v12.3.0 — Cross-Pillar Institutional Consistency & Contradiction Engine, 100-Pillar Deal-Room (100×1%=100%!) & 1,360 CANONICAL FNS!", () => {
  test("PASS: Clean multi-pillar workbook ties across Nuclear/BESS + Cash Flow + Valuation EV + 2-tab live COUNTIF 18-col .xlsx export", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "Constellation_Nuc",
        rows: [
          ["Constellation Energy — Nuclear Fleet ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Installed Nuclear Capacity (MW)", 20000],
          ["Nuclear Fleet Capacity Factor %", "95.0%"],
          ["Net Nuclear Generation (TWh)", 166.44],
          ["Realized Power Price ($/MWh)", 60.0],
          ["Nuclear Generation Revenue", 9986.4],
          ["Other Power Revenue", 13.6],
          ["Total Revenue", 10000.0],
          ["Cost of Power & Fuel", 6000.0],
          ["Gross Profit", 4000.0],
          ["Gross Margin %", "40.0%"],
          ["Operating Income", 2500.0],
          ["Depreciation & Amortization", 1000.0],
          ["Adj. EBITDA", 3500.0],
          ["Adj. EBITDA Margin %", "35.0%"],
          ["Operating Cash Flow", 3200.0],
          ["Total CapEx", 1200.0],
          ["Free Cash Flow", 2000.0],
          ["Total Debt", 8000.0],
          ["Unrestricted Cash", 1500.0],
          ["Net Debt", 6500.0],
        ],
      },
      {
        name: "Valuation_EV",
        rows: [
          ["Valuation & Enterprise Value Summary ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Equity Value (Market Cap)", 45000],
          ["Total Debt", 8000],
          ["Cash and Cash Equivalents", 1500],
          ["Enterprise Value", 51500],
          ["Total Revenue", 10000],
          ["Adj. EBITDA", 3500],
          ["EV / Revenue", 5.15],
          ["EV / EBITDA", 14.71],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(rawBytes, "constellation_multi.xlsx");
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    expect(dr.pillars.length).toBe(100);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    expect(dr.pillars.every((p) => p.weight === 1)).toBe(true);

    const xp = dr.crossPillarConsistency!;
    expect(xp).toBeDefined();
    expect(xp.overallStatus).toBe("PASS");
    expect(xp.failCount).toBe(0);
    expect(xp.activePillarsHarvested).toBeGreaterThanOrEqual(2);
    expect(xp.checks.some((c) => c.kind === "XPILLAR_REVENUE_TIE" && c.status === "PASS")).toBe(true);
    expect(xp.checks.some((c) => c.kind === "XPILLAR_EBITDA_TIE" && c.status === "PASS")).toBe(true);
    expect(xp.checks.some((c) => c.kind === "XPILLAR_DEBT_CASH_TIE" && c.status === "PASS")).toBe(true);

    const drMemo = buildDealRoomMemoMarkdown(dr, { clientName: "Constellation Energy" });
    expect(drMemo).toContain("Cross-Pillar Consistency");

    const xpMemo = renderCrossPillarConsistencyMarkdown(xp, { clientName: "Constellation Energy" });
    expect(xpMemo).toContain("Constellation Energy");

    const outXlsx = exportCrossPillarConsistencyXlsx(xp, { clientName: "Constellation Energy" });
    const parsedOut = await parseXlsxBytes(outXlsx, "xpillar_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_XPillar_Audit", "_Crossfoot_XPillar_Matrix"]);
    const formulas = [...parsedOut.sheets[0]!.cells.values()].map((c) => c.formula ?? "");
    expect(formulas.some((f) => f.includes("COUNTA("))).toBe(true);
    expect(formulas.some((f) => f.includes('COUNTIF(') && f.includes('"PASS"'))).toBe(true);
    const totalCell = [...parsedOut.sheets[0]!.cells.values()].find((c) => c.formula?.includes("COUNTA("));
    expect(totalCell?.evaluatedValue).toBe(xp.checks.length);
    const matrixHeaders = [...parsedOut.sheets[1]!.cells.values()].filter((c) => c.row === 1).map((c) => String(c.cachedValue ?? ""));
    expect(matrixHeaders.length).toBe(19);
    expect(matrixHeaders).toContain("Interest Expense");
  });

  test("FAIL: Catches Revenue/EBITDA/Net Debt Contradictions, 1,000× Scale Drift, and USD vs EUR Currency Conflict across pillars", () => {
    // 1. Direct contradiction + 1,000x scale drift across two synthetic pillar reports
    const repDrift = runCrossPillarConsistencyAudit({
      sourceName: "drift_pack.xlsx",
      nucAudit: {
        overallStatus: "PASS",
        metrics: { currency: "USD" },
        schedule: [
          {
            period: "FY 2025",
            currency: "USD",
            totalRevenue: 10_000_000_000,
            adjEbitda: 3_500_000_000,
            netDebt: 6_500_000_000,
          },
        ],
      },
      diagAudit: {
        overallStatus: "PASS",
        metrics: { currency: "USD" },
        schedule: [
          {
            period: "FY 2025",
            currency: "USD",
            totalRevenue: 10_000_000, // 1,000x scale drift!
            adjEbitda: 4_200_000_000, // $700M EBITDA contradiction!
            netDebt: 8_000_000_000, // $1.5B Net Debt contradiction!
          },
        ],
      },
    });
    expect(repDrift.overallStatus).toBe("FAIL");
    expect(repDrift.scaleDriftCount).toBe(1);
    expect(repDrift.checks.some((c) => c.kind === "XPILLAR_REVENUE_TIE" && c.scaleDriftFactor === 1000 && c.status === "FAIL")).toBe(true);
    expect(repDrift.checks.some((c) => c.kind === "XPILLAR_EBITDA_TIE" && c.status === "FAIL")).toBe(true);
    expect(repDrift.checks.some((c) => c.kind === "XPILLAR_DEBT_CASH_TIE" && c.status === "FAIL")).toBe(true);

    // 2. Currency conflict (USD vs EUR)
    const repCcy = runCrossPillarConsistencyAudit({
      sourceName: "ccy_conflict.xlsx",
      nucAudit: {
        overallStatus: "PASS",
        metrics: { currency: "USD" },
        schedule: [{ period: "FY 2025", currency: "USD", totalRevenue: 5_000_000_000 }],
      },
      railAudit: {
        overallStatus: "PASS",
        metrics: { currency: "EUR" },
        schedule: [{ period: "FY 2025", currency: "EUR", totalRevenue: 5_000_000_000 }],
      },
    });
    expect(repCcy.overallStatus).toBe("FAIL");
    expect(repCcy.currencyConflictCount).toBe(1);
    expect(repCcy.checks.some((c) => c.kind === "XPILLAR_CURRENCY_SCALE_TIE" && c.unit === "TEXT" && c.status === "FAIL")).toBe(true);
  });

  test("1,360 CANONICAL FUNCTIONS: +10 new v12.3.0 ODF/Calc *_ADD handlers + ARRAYFORMULA broadcast + 1,360/1,360 STRICTLY UNIQUE Live Calc Oracle rows!", () => {
    const ctx: EvalContext = {
      currentSheet: "S1",
      getCellValue: (_sh, c, r) => {
        const g: Record<string, number> = { "1,1": 1.234, "1,2": 2.567, "2,1": 100, "2,2": 1000 };
        return { status: "OK", value: g[`${c},${r}`] ?? null };
      },
    };
    expect(Number(evaluateFormula("=ATAN_ADD(2.45)", ctx).value)).toBeCloseTo(Math.atan(2.45), 10);
    expect(Number(evaluateFormula("=ATAN2_ADD(7,24)", ctx).value)).toBeCloseTo(Math.atan2(24, 7), 10);
    expect(Number(evaluateFormula("=SINH_ADD(1.85)", ctx).value)).toBeCloseTo(Math.sinh(1.85), 10);
    expect(Number(evaluateFormula("=COSH_ADD(1.85)", ctx).value)).toBeCloseTo(Math.cosh(1.85), 10);
    expect(Number(evaluateFormula("=TANH_ADD(1.35)", ctx).value)).toBeCloseTo(Math.tanh(1.35), 10);
    expect(Number(evaluateFormula("=ASINH_ADD(3.25)", ctx).value)).toBeCloseTo(Math.asinh(3.25), 10);
    expect(Number(evaluateFormula("=ACOSH_ADD(4.25)", ctx).value)).toBeCloseTo(Math.acosh(4.25), 10);
    expect(Number(evaluateFormula("=ATANH_ADD(0.84)", ctx).value)).toBeCloseTo(Math.atanh(0.84), 10);
    expect(evaluateFormula("=ROUND_ADD(738.455,2)", ctx).value).toBe(738.46);
    expect(Number(evaluateFormula("=LOG_ADD(15625,5)", ctx).value)).toBeCloseTo(6, 10);

    // ARRAYFORMULA broadcast + strict guards (empty_arg, boolean, whitespace, range, lambda, domain)
    expect(Number(evaluateFormula("=SUM(ARRAYFORMULA(ROUND_ADD(A1:A2,1)))", ctx).value)).toBeCloseTo(3.8, 10);
    expect(Number(evaluateFormula("=SUM(ARRAYFORMULA(LOG_ADD(B1:B2,10)))", ctx).value)).toBeCloseTo(5, 10);
    expect(Number(evaluateFormula("=SUM(ARRAYFORMULA(LOG_ADD(B1:B2)))", ctx).value)).toBeCloseTo(5, 10);
    expect(evaluateFormula('=ATAN_ADD(" ")', ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=ATAN2_ADD(0,0)", ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula("=ATAN2_ADD(TRUE,1)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=SINH_ADD(A1:A2)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=COSH_ADD(LAMBDA(x,x))", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=ACOSH_ADD(0.5)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=ATANH_ADD(1)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=ROUND_ADD(1.23,)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=LOG_ADD(100,1)", ctx).errorCode).toBe("#NUM!");

    // 1,360/1,360 STRICTLY UNIQUE Oracle rows
    const oracleSrc = readFileSync(join(process.cwd(), "tests/oracle/libreoffice_xlsx_oracle.test.ts"), "utf-8");
    const rowMatches = [...oracleSrc.matchAll(/\["([A-Z0-9_]+)",\s*\{\s*formula:\s*(?:'([^']*)'|"([^"]*)")\s*\}\]/g)];
    const seenLabels = new Set<string>();
    const seenFormulas = new Set<string>();
    const dupLabels: string[] = [];
    const dupFormulas: string[] = [];
    for (const m of rowMatches) {
      const lbl = m[1]!;
      const f = (m[2] ?? m[3] ?? "").trim();
      if (seenLabels.has(lbl)) dupLabels.push(lbl);
      if (seenFormulas.has(f)) dupFormulas.push(f);
      seenLabels.add(lbl);
      seenFormulas.add(f);
    }
    expect(seenLabels.size).toBeGreaterThanOrEqual(1360);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot cross-check` end-to-end + Web Studio v12.3.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v123-cli-"));
    try {
      const inPath = join(dir, "multi_pillar.xlsx");
      const outXlsx = join(dir, "xp_out.xlsx");
      const outMemo = join(dir, "xp_out.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Quest_Lab",
            rows: [
              ["Quest Diagnostics — Clinical Labs ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Routine Clinical Testing Revenue", 6000],
              ["Esoteric Testing Revenue", 4000],
              ["Total Net Revenue", 10000],
              ["Adj. EBITDA", 2200],
              ["Total Debt", 4500],
              ["Unrestricted Cash", 500],
              ["Net Debt", 4000],
            ],
          },
          {
            name: "Valuation_Summary",
            rows: [
              ["Valuation Summary ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Equity Value (Market Cap)", 18000],
              ["Total Debt", 4500],
              ["Cash and Cash Equivalents", 500],
              ["Enterprise Value", 22000],
              ["Total Revenue", 10000],
              ["Adj. EBITDA", 2200],
              ["EV / Revenue", 2.2],
              ["EV / EBITDA", 10.0],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "cross-check",
          inPath,
          "--client",
          "Quest Diagnostics",
          "--out-xlsx",
          outXlsx,
          "--out-memo",
          outMemo,
          "--json",
          "--fail-on-red",
        ],
        { cwd: process.cwd(), encoding: "utf-8" },
      );
      expect(res.status).toBe(0);
      const parsed = JSON.parse(res.stdout);
      expect(parsed.overallStatus).toBe("PASS");
      expect(readFileSync(outMemo, "utf-8")).toContain("Quest Diagnostics");
      const outWb = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "xp_out.xlsx");
      expect(outWb.sheets.some((s) => s.name === "_Crossfoot_XPillar_Audit")).toBe(true);

      const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf-8");
      expect(html).toContain('id="open-xpillar-btn"');
      expect(html).toContain('id="xpillar-panel"');
      expect(html).toContain("100 Pillars");
      expect(html).toMatch(/Crossfoot v\d+\.\d+\.\d+/);
      expect(html).not.toMatch(/\sstyle=/i);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
