import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  CROSSFOOT_VERSION,
  runExecutiveDiligenceSuite,
  runLifeAnnuityReinsuranceAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportLifeAnnuityReinsuranceAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot HISTORIC v10.7.0 — Institutional Life Insurance, Annuities & Reinsurance (#85), 85-Pillar Deal-Room & 1,200 CANONICAL FUNCTIONS!", () => {
  test("PASS: Clean 2-period MetLife / Athene life & annuity schedule ties all Revenue Mix, Investment Yield, Net Spread, Benefit/Expense Ratio, Operating Income, AUM & DAC Rollforward/Carryforward, Surrender Rate, ROE, BVPS, NAIC RBC, FCF & Leverage proofs + 2-tab live COUNTIF 46-col .xlsx export", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "MetLife_Annuity",
        rows: [
          ["MetLife / Athene — Institutional Life Insurance & Annuity Model ($ in millions, except per share)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Net Premiums Earned", 42000, 44000],
          ["Policy Fees & Universal Life Charges", 6000, 6500],
          ["Net Investment Income", 21000, 23100],
          ["Total Revenue", 69000, 73600],
          ["Policyholder Benefits & Claims", 46200, 48400],
          ["Policyholder Benefits Ratio (%)", { value: 46200 / 42000, styleIdx: 4 }, { value: 48400 / 44000, styleIdx: 4 }],
          ["Operating Expenses", 11800, 12400],
          ["DAC Amortization", 2000, 2200],
          ["Expense Ratio (%)", { value: 13800 / 69000, styleIdx: 4 }, { value: 14600 / 73600, styleIdx: 4 }],
          ["Adjusted Operating Income", 9000, 10600],
          ["General Account Invested Assets", 420000, 440000],
          ["Net Investment Yield (%)", { value: 0.05, styleIdx: 4 }, { value: 0.0525, styleIdx: 4 }],
          ["Cost of Funds / Crediting Rate (%)", { value: 0.036, styleIdx: 4 }, { value: 0.0375, styleIdx: 4 }],
          ["Net Investment Spread (%)", { value: 0.014, styleIdx: 4 }, { value: 0.015, styleIdx: 4 }],
          ["Beginning AUM", 400000, 420000],
          ["Annuity Sales & Deposits", 45000, 50000],
          ["Surrenders & Withdrawals", 32000, 35000],
          ["Market & Net Investment Return", 7000, 5000],
          ["Ending AUM", 420000, 440000],
          ["Surrender Rate (%)", { value: 32000 / 400000, styleIdx: 4 }, { value: 35000 / 420000, styleIdx: 4 }],
          ["Beginning DAC", 18000, 19000],
          ["DAC Deferrals", 3000, 3200],
          ["Ending DAC", 19000, 20000],
          ["Adjusted Stockholders' Equity ex-AOCI", 60000, 64000],
          ["Adjusted Operating ROE (%)", { value: 9000 / 60000, styleIdx: 4 }, { value: 10600 / 64000, styleIdx: 4 }],
          ["Diluted Shares Outstanding (M)", 750, 720],
          ["Book Value per Share ex-AOCI ($/sh)", 80.0, 64000 / 720],
          ["Total Adjusted Capital (TAC)", 21000, 23000],
          ["Company Action Level (CAL)", 5000, 5200],
          ["NAIC RBC Ratio (%)", { value: 21000 / 5000, styleIdx: 4 }, { value: 23000 / 5200, styleIdx: 4 }],
          ["HoldCo Free Cash Flow", 6300, 7420],
          ["FCF Conversion (%)", { value: 0.70, styleIdx: 4 }, { value: 0.70, styleIdx: 4 }],
          ["Total Corporate Debt", 15000, 16000],
          ["Financial Leverage Ratio (%)", { value: 15000 / 75000, styleIdx: 4 }, { value: 16000 / 80000, styleIdx: 4 }],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(bytes, "metlife_clean.xlsx");
    const rep = runLifeAnnuityReinsuranceAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBe(30); // 14 proofs x 2 periods + AUM Carryforward + DAC Carryforward = 30!
    expect(rep.metrics.latestNetInvestmentSpreadPct).toBeCloseTo(1.5, 2);
    expect(rep.metrics.latestNaicRbcRatioPct).toBeCloseTo(442.31, 1);

    const exported = exportLifeAnnuityReinsuranceAuditXlsx(rep, { clientName: "MetLife Inc." });
    const parsedExp = await parseXlsxBytes(exported, "met_export.xlsx");
    expect(parsedExp.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Life_Audit", "_Crossfoot_Life_Sched"]);
    const auditSh = parsedExp.sheets[0]!;
    expect(auditSh.cells.get("B10")?.formula).toContain("=COUNTA(");
    expect(auditSh.cells.get("B11")?.evaluatedValue).toBe(30);
    expect(parsedExp.sheets[1]!.cells.get("BC1")?.cachedValue).toBe("Fin Leverage %");
  });

  test("PASS: European Solvency II + IFRS 17 CSM Rollforward + FAIL & all 5 AMBER Watches + P&C Rejection", async () => {
    const euBytes = buildCleanXlsxBytes([
      {
        name: "Allianz_Life_IFRS17",
        rows: [
          ["Allianz Life — IFRS 17 & Solvency II (€ in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning CSM", 50000],
          ["New Business CSM", 4500],
          ["CSM Interest Accretion", 1500],
          ["CSM Release", 5000],
          ["Ending CSM", 51000],
          ["Eligible Own Funds", 35000],
          ["Solvency Capital Requirement (SCR)", 16000],
          ["Solvency II Coverage Ratio (%)", { value: 35000 / 16000, styleIdx: 4 }], // 218.75% >= 175% PASS!
        ],
      },
    ]);
    const euRep = runLifeAnnuityReinsuranceAudit({ xlsxModel: await parseXlsxBytes(euBytes, "allianz.xlsx") });
    expect(euRep.overallStatus).toBe("PASS");
    expect(euRep.checks.find((c) => c.kind === "LIFE_CSM_ROLLFORWARD_PROOF")?.status).toBe("PASS");
    expect(euRep.checks.find((c) => c.kind === "LIFE_SOLVENCY_II_PROOF")?.status).toBe("PASS");

    // Stressed annuity insurer triggering FAIL + all 5 AMBER Watches
    const stressBytes = buildCleanXlsxBytes([
      {
        name: "Stressed_Annuity",
        rows: [
          ["Brighthouse / Annuity Retirement — Stressed ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Net Investment Yield (%)", { value: 0.044, styleIdx: 4 }],
          ["Cost of Funds (%)", { value: 0.038, styleIdx: 4 }],
          ["Net Investment Spread (%)", { value: 0.008, styleIdx: 4 }], // FAIL: 4.4% - 3.8% = 0.6% != 0.8%, AND < 1.0% WATCH!
          ["Beginning AUM", 100000],
          ["Surrenders & Withdrawals", 15000],
          ["Surrender Rate (%)", { value: 0.15, styleIdx: 4 }], // > 12% WATCH!
          ["Adjusted Operating Income", 400],
          ["Adjusted Equity ex-AOCI", 6000],
          ["Adjusted Operating ROE (%)", { value: 400 / 6000, styleIdx: 4 }], // 6.67% < 10% WATCH!
          ["Total Adjusted Capital (TAC)", 3000],
          ["Company Action Level (CAL)", 1000],
          ["NAIC RBC Ratio (%)", { value: 3.0, styleIdx: 4 }], // 300% < 350% WATCH!
          ["Total Corporate Debt", 4000],
          ["Financial Leverage Ratio (%)", { value: 4000 / 10000, styleIdx: 4 }], // 40% > 30% WATCH!
        ],
      },
    ]);
    const stRep = runLifeAnnuityReinsuranceAudit({ xlsxModel: await parseXlsxBytes(stressBytes, "stress.xlsx") });
    expect(stRep.overallStatus).toBe("FAIL");
    expect(stRep.checks.some((c) => c.kind === "LIFE_NET_SPREAD_PROOF" && c.status === "FAIL")).toBe(true);
    expect(stRep.checks.some((c) => c.kind === "LIFE_SPREAD_COMPRESSION_WATCH" && c.status === "WARNING")).toBe(true);
    expect(stRep.checks.some((c) => c.kind === "LIFE_SURRENDER_SPIKE_WATCH" && c.status === "WARNING")).toBe(true);
    expect(stRep.checks.some((c) => c.kind === "LIFE_CAPITAL_BUFFER_WATCH" && c.status === "WARNING")).toBe(true);
    expect(stRep.checks.some((c) => c.kind === "LIFE_ROE_WATCH" && c.status === "WARNING")).toBe(true);
    expect(stRep.checks.some((c) => c.kind === "LIFE_LEVERAGE_WATCH" && c.status === "WARNING")).toBe(true);

    // Pure P&C insurance sheet rejected cleanly
    const pcBytes = buildCleanXlsxBytes([
      {
        name: "Chubb_PC",
        rows: [
          ["P&C Insurance Underwriting ($M)"],
          ["Metric", "FY 2025"],
          ["Net Written Premiums", 40000],
          ["Combined Ratio (%)", 0.88],
          ["Catastrophe Losses", 2200],
        ],
      },
    ]);
    expect(runLifeAnnuityReinsuranceAudit({ xlsxModel: await parseXlsxBytes(pcBytes, "pc.xlsx") }).overallStatus).toBe("NOT_DETECTED");
  });

  test("85-PILLAR IC DEAL-ROOM: exact 100% weights (15×2% + 70×1% = 100%), LIFE_ANNUITY_REINSURANCE integrated & SEGMENT_ASC280 rebalanced to 1%", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Athene_SRE",
        rows: [
          ["Apollo / Athene — Retirement Services ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Spread-Related Earnings (SRE)", 3200],
          ["Fee-Related Earnings (FRE)", 800],
          ["Adjusted Operating Income", 4000],
          ["Net Investment Yield (%)", { value: 0.056, styleIdx: 4 }],
          ["Cost of Funds (%)", { value: 0.040, styleIdx: 4 }],
          ["Net Investment Spread (%)", { value: 0.016, styleIdx: 4 }],
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(bytes, "athene.xlsx") });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(85);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const lifePillar = dr.pillars.find((p) => p.id === "LIFE_ANNUITY_REINSURANCE");
    expect(lifePillar?.status).toBe("PASS");
    expect(lifePillar?.weight).toBe(1);
    const segPillar = dr.pillars.find((p) => p.id === "SEGMENT_ASC280");
    expect(segPillar?.weight).toBe(1);

    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(85);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
  });

  test("HISTORIC 1,200 CANONICAL FUNCTIONS: +10 new v10.7.0 LEGACY.* Array-Shaping handlers (VSTACK, HSTACK, TAKE, DROP, TOCOL, TOROW, CHOOSEROWS, CHOOSECOLS, WRAPROWS, WRAPCOLS) + 1,200/1,200 STRICTLY UNIQUE Oracle rows!", () => {
    const grid: Record<string, number> = {
      A1: 1, B1: 2,
      A2: 3, B2: 4,
      A3: 5, B3: 6,
      C1: 10, C2: 20, C3: 30,
    };
    const ctx = {
      currentSheet: "Model",
      getCellValue: (_s: string, col: number, row: number) => {
        const key = `${String.fromCharCode(64 + col)}${row}`;
        return { status: "OK" as const, value: grid[key] ?? null };
      },
    };

    expect(evaluateFormula("=LEGACY.VSTACK(A1:B1,A2:B2)", ctx).matrix).toEqual([[1, 2], [3, 4]]);
    expect(evaluateFormula("=LEGACY.HSTACK(A1:B2,C1:C2)", ctx).matrix).toEqual([[1, 2, 10], [3, 4, 20]]);
    expect(evaluateFormula("=LEGACY.TAKE(A1:B3,2)", ctx).matrix).toEqual([[1, 2], [3, 4]]);
    expect(evaluateFormula("=LEGACY.DROP(A1:B3,2)", ctx).matrix).toEqual([[5, 6]]);
    expect(evaluateFormula("=LEGACY.TOCOL(A1:B2)", ctx).matrix).toEqual([[1], [2], [3], [4]]);
    expect(evaluateFormula("=LEGACY.TOROW(A1:B2)", ctx).matrix).toEqual([[1, 2, 3, 4]]);
    expect(evaluateFormula("=LEGACY.CHOOSEROWS(A1:B3,1,3)", ctx).matrix).toEqual([[1, 2], [5, 6]]);
    expect(evaluateFormula("=LEGACY.CHOOSECOLS(A1:C2,1,3)", ctx).matrix).toEqual([[1, 10], [3, 20]]);
    expect(evaluateFormula('=LEGACY.WRAPROWS(C1:C3,2,"")', ctx).matrix).toEqual([[10, 20], [30, ""]]);
    expect(evaluateFormula('=LEGACY.WRAPCOLS(C1:C3,2,"")', ctx).matrix).toEqual([[10, 30], [20, ""]]);

    // Strict guard checks
    expect(evaluateFormula("=LEGACY.CHOOSEROWS(A1:B3,)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.WRAPROWS(C1:C3,TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // Verify HISTORIC 1,200 / 1,200 STRICTLY UNIQUE LIVE CALC ORACLE ROWS!
    const oracleSrc = readFileSync(join(process.cwd(), "tests/oracle/libreoffice_xlsx_oracle.test.ts"), "utf8");
    const rowRe = /^\s*\["([A-Z0-9_]+)",\s*\{\s*formula:\s*(?:"([^"]+)"|'([^']+)')\s*\}\],/gm;
    const seenLabels = new Set<string>();
    const seenFormulas = new Set<string>();
    const dupLabels: string[] = [];
    const dupFormulas: string[] = [];
    let m: RegExpExecArray | null;
    while ((m = rowRe.exec(oracleSrc)) !== null) {
      const lbl = m[1]!;
      const f = m[2] ?? m[3]!;
      if (seenLabels.has(lbl)) dupLabels.push(lbl);
      if (seenFormulas.has(f)) dupFormulas.push(f);
      seenLabels.add(lbl);
      seenFormulas.add(f);
    }
    expect(seenLabels.size).toBeGreaterThanOrEqual(1200);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot life` end-to-end + Web Studio v10.7.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v107-"));
    try {
      const inPath = join(dir, "rga.xlsx");
      const outXlsx = join(dir, "rga_audit.xlsx");
      const outMemo = join(dir, "rga_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "RGA_Reinsurance",
            rows: [
              ["Reinsurance Group of America (RGA) — Global Life Reinsurance ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Net Premiums Earned", 18000],
              ["Net Investment Income", 4500],
              ["Total Revenue", 22500],
              ["Total Adjusted Capital (TAC)", 8000],
              ["Company Action Level (CAL)", 2000],
              ["NAIC RBC Ratio (%)", { value: 4.0, styleIdx: 4 }],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "life",
          inPath,
          "--client",
          "RGA",
          "--out-xlsx",
          outXlsx,
          "--out-memo",
          outMemo,
          "--json",
          "--fail-on-red",
        ],
        { encoding: "utf-8" },
      );
      expect(res.status).toBe(0);
      const parsed = JSON.parse(res.stdout);
      expect(parsed.overallStatus).toBe("PASS");
      expect(readFileSync(outMemo, "utf-8")).toContain("Life Insurance, Annuities & Reinsurance");
      const parsedXlsx = await parseXlsxBytes(readFileSync(outXlsx), "rga_audit.xlsx");
      expect(parsedXlsx.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Life_Audit", "_Crossfoot_Life_Sched"]);

      const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
      expect(CROSSFOOT_VERSION).toMatch(/^(?:10|11|\d{2,})\.\d+\./);
      expect(html).toMatch(/Crossfoot v(?:10|11|\d{2,})\.\d+\./);
      expect(html).toContain('id="open-life-btn"');
      expect(html).toContain('id="life-panel"');
      expect(html).toMatch(/\((?:85|[89]\d) Pillars\)/);
      expect(html).not.toMatch(/\sstyle=/i);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
