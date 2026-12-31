import { describe, expect, test } from "bun:test";
import { readFileSync, mkdtempSync, rmSync, writeFileSync, existsSync } from "node:fs";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import { tmpdir } from "node:os";
import {
  buildUtilityRateBaseAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runUtilityRateBaseAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportUtilityRateBaseAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v6.8.0 — Commercial Engine #46 FERC/ASC 980 Utilities & Power + 46-Pillar Deal-Room + 810 Canonical Functions", () => {
  test("Institutional NextEra/Duke FERC Rate Base, Allowed ROE/WACC, Revenue Requirement, Leap-Year Capacity Factor, Heat Rate & FFO/Debt (2-Period PASS + Watches)", async () => {
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "FERC_RateBase",
        rows: [
          ["Meridian Electric Utility FERC Rate Base ($ in millions, MW actual, MWh in thousands, MMBTU in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Beginning Rate Base", 40000, 44000],
          ["Regulated CapEx", 6500, 7200],
          ["Regulated Depreciation", 2000, 2200],
          ["ADIT Change", 500, 500],
          ["Ending Rate Base", 44000, 48500],
          ["Average Rate Base", 42000, 46250],
          ["Regulated Equity Ratio", { value: 0.52, styleIdx: 4 }, { value: 0.52, styleIdx: 4 }],
          ["Regulated Debt Ratio", { value: 0.48, styleIdx: 4 }, { value: 0.48, styleIdx: 4 }],
          ["Allowed ROE", { value: 0.1, styleIdx: 4 }, { value: 0.1, styleIdx: 4 }],
          ["Embedded Cost of Debt", { value: 0.05, styleIdx: 4 }, { value: 0.05, styleIdx: 4 }],
          ["Allowed Rate of Return (WACC)", { value: 0.076, styleIdx: 4 }, { value: 0.076, styleIdx: 4 }],
          ["Allowed Return on Rate Base", 42000 * 0.076, 46250 * 0.076],
          ["O&M Expense", 3800, 4000],
          ["Income Tax Expense", 700, 780],
          ["Regulated Revenue Requirement", 3800 + 2000 + 42000 * 0.076 + 700, 4000 + 2200 + 46250 * 0.076 + 780],
          ["Regulated Net Income", 42000 * 0.52 * 0.098, 46250 * 0.52 * 0.099],
          ["Earned ROE", { value: 0.098, styleIdx: 4 }, { value: 0.099, styleIdx: 4 }],
          ["Nameplate Capacity", 10000, 10000],
          ["Net Generation", 10000 * 8784 * 0.5 / 1000, 10000 * 8760 * 0.52 / 1000], // FY24 leap 8,784h, FY25 8,760h!
          ["Capacity Factor", { value: 0.5, styleIdx: 4 }, { value: 0.52, styleIdx: 4 }],
          ["Generation Revenue", (10000 * 8784 * 0.5 * 55) / 1e6, (10000 * 8760 * 0.52 * 58) / 1e6],
          ["Realized Power Price ($/MWh)", 55, 58],
          ["Fuel Consumed", (10000 * 8784 * 0.5 * 7.2) / 1e6, (10000 * 8760 * 0.52 * 7.1) / 1e6],
          ["Thermal Heat Rate (BTU/kWh)", 7200, 7100],
          ["Fuel Expense", (10000 * 8784 * 0.5 * 24) / 1e6, (10000 * 8760 * 0.52 * 25) / 1e6],
          ["Fuel Cost per MWh", 24, 25],
          ["Funds From Operations (FFO)", 5000, 5600],
          ["Total Debt", 28000, 30000],
          ["FFO / Total Debt", { value: 5000 / 28000, styleIdx: 4 }, { value: 5600 / 30000, styleIdx: 4 }],
          ["EBITDA", 6200, 6800],
          ["Interest Expense", 1400, 1500],
          ["Interest Coverage", 6200 / 1400, 6800 / 1500],
          ["Common Dividends Paid", 1400, 1550],
          ["Dividend Payout Ratio", { value: 1400 / (42000 * 0.52 * 0.098), styleIdx: 4 }, { value: 1550 / (46250 * 0.52 * 0.099), styleIdx: 4 }],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(cleanBytes, "meridian_electric.xlsx");
    const rep = runUtilityRateBaseAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBe(27); // 13 FY24 + 14 FY25 (incl carryforward!)
    expect(rep.schedule[0]?.hoursInPeriod).toBe(8784);
    expect(rep.schedule[1]?.hoursInPeriod).toBe(8760);

    // 48-Pillar Deal-Room Suite — weights MUST sum to 100% EXACT!
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(48);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const uPillar = dr.pillars.find((p) => p.id === "UTILITY_RATE_BASE");
    expect(uPillar?.status).toBe("PASS");
    expect(uPillar?.score).toBe(100);

    // 2-tab .xlsx export & memo
    const outBytes = exportUtilityRateBaseAuditXlsx(rep, { clientName: "Meridian Electric", preparedBy: "KB" });
    const parsedOut = await parseXlsxBytes(outBytes, "util_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Util_Audit", "_Crossfoot_Util_Sched"]);
    const md = buildUtilityRateBaseAuditMemoMarkdown(rep, { clientName: "Meridian Electric", preparedBy: "KB" });
    expect(md).toContain("Meridian Electric");
    expect(md).toContain("FFO / Debt");
  });

  test("4 Independent AMBER Utility Watches (ROE Lag, FFO/Debt < 13%, Capacity Factor < 20% & Heat Rate > 11,000, Payout > 80%)", async () => {
    const warnBytes = buildCleanXlsxBytes([
      {
        name: "StressUtil",
        rows: [
          ["Pacific Grid FERC Utility ($ in millions, MW actual, MWh actual, MMBTU actual)"],
          ["Metric", "FY 2025"],
          ["Beginning Rate Base", 10000],
          ["Regulated CapEx", 500],
          ["Regulated Depreciation", 800],
          ["Ending Rate Base", 9700], // Rate base contraction!
          ["Allowed ROE", { value: 0.1, styleIdx: 4 }],
          ["Earned ROE", { value: 0.075, styleIdx: 4 }], // 250 bps regulatory lag!
          ["Nameplate Capacity (MW)", 100],
          ["Net Generation (MWh)", 100 * 8760 * 0.15],
          ["Capacity Factor", { value: 0.15, styleIdx: 4 }], // < 20%
          ["Thermal Heat Rate (BTU/kWh)", 12500], // > 11,000
          ["FFO", 500],
          ["Total Debt", 5000],
          ["FFO / Total Debt", { value: 0.1, styleIdx: 4 }], // < 13%
          ["EBITDA", 700],
          ["Interest Expense", 300],
          ["Interest Coverage", 700 / 300], // < 3.0x
          ["Regulated Net Income", 400],
          ["Common Dividends Paid", 360],
          ["Dividend Payout Ratio", { value: 0.9, styleIdx: 4 }], // > 80%
        ],
      },
    ]);
    const rep = runUtilityRateBaseAudit({ xlsxModel: await parseXlsxBytes(warnBytes, "stress.xlsx") });
    expect(rep.overallStatus).toBe("WARNING");
    expect(rep.failCount).toBe(0);
    const wKeys = new Set(rep.checks.filter((c) => c.status === "WARNING").map((c) => c.accountKey));
    expect(wKeys.has("UTIL_ROE_LAG_WATCH")).toBe(true);
    expect(wKeys.has("UTIL_CREDIT_WATCH")).toBe(true);
    expect(wKeys.has("UTIL_GEN_WATCH")).toBe(true);
    expect(wKeys.has("UTIL_PAYOUT_WATCH")).toBe(true);
  });

  test("810 Canonical Functions: +10 new LEGACY.* inverse-hyp/angle/rounding/PI handlers + ARRAYFORMULA + 810/810 strictly unique Oracle rows", () => {
    const ctx = {
      currentSheet: "S1",
      getCellValue: (_s: string, col: number, row: number) => ({
        status: "OK" as const,
        value: col === 1 && row === 1 ? -0 : col === 2 && row === 1 ? true : null,
      }),
    };
    expect(evaluateFormula("=LEGACY.ASINH(1.5)", ctx).value).toBeCloseTo(Math.asinh(1.5), 12);
    expect(evaluateFormula("=LEGACY.ACOSH(2.5)", ctx).value).toBeCloseTo(Math.acosh(2.5), 12);
    expect(evaluateFormula("=LEGACY.ATANH(0.6)", ctx).value).toBeCloseTo(Math.atanh(0.6), 12);
    expect(evaluateFormula("=LEGACY.DEGREES(1.5)", ctx).value).toBeCloseTo((1.5 * 180) / Math.PI, 12);
    expect(evaluateFormula("=LEGACY.RADIANS(135)", ctx).value).toBeCloseTo((135 * Math.PI) / 180, 12);
    expect(evaluateFormula("=LEGACY.CEILING(17.3,5)", ctx).value).toBe(20);
    expect(evaluateFormula("=LEGACY.FLOOR(17.3,5)", ctx).value).toBe(15);
    expect(evaluateFormula("=LEGACY.EVEN(7.2)", ctx).value).toBe(8);
    expect(evaluateFormula("=LEGACY.ODD(8.2)", ctx).value).toBe(9);
    expect(evaluateFormula("=LEGACY.PI()", ctx).value).toBeCloseTo(Math.PI, 15);

    // Strict arity, empty_arg, boolean, domain & ARRAYFORMULA checks
    expect(evaluateFormula("=LEGACY.PI(1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.ACOSH(0.5)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=LEGACY.ATANH(1)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=LEGACY.EVEN(TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.EVEN(B1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.CEILING(10,)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=ARRAYFORMULA(LEGACY.EVEN(VSTACK(1.2, 4.1)))", ctx).matrix).toEqual([[2], [6]]);
    expect(evaluateFormula("=ARRAYFORMULA(LEGACY.CEILING(VSTACK(1.2, 6.1), 5))", ctx).matrix).toEqual([[5], [10]]);

    // 810/810 strictly unique Oracle rows
    const oracleSrc = readFileSync(join(import.meta.dir, "..", "oracle", "libreoffice_xlsx_oracle.test.ts"), "utf8");
    const rowRe = /\["([A-Z0-9_]+)",\s*\{\s*formula:\s*(?:"([^"]+)"|'([^']+)')\s*\}\]/g;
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(810);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot utility` end-to-end & Web Studio v6.8.0 CSP/DOM invariants", () => {
    const dir = mkdtempSync(join(tmpdir(), "crossfoot-v68-cli-"));
    try {
      const inPath = join(dir, "util.xlsx");
      const outXlsx = join(dir, "util_out.xlsx");
      const outMemo = join(dir, "util_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "WindIPP",
            rows: [
              ["NorthWind Renewable Power ($ in millions, MW actual, MWh in thousands)"],
              ["Metric", "FY 2025"],
              ["Nameplate Capacity", 1000],
              ["Net Generation", 3504],
              ["Capacity Factor", { value: 0.4, styleIdx: 4 }],
              ["Generation Revenue", 175.2],
              ["Realized Power Price ($/MWh)", 50],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        ["run", "packages/cli/src/index.ts", "utility", inPath, "--out-xlsx", outXlsx, "--out-memo", outMemo, "--json", "--fail-on-red"],
        { cwd: process.cwd(), encoding: "utf8" },
      );
      expect(res.status).toBe(0);
      const parsed = JSON.parse(res.stdout);
      expect(parsed.overallStatus).toBe("PASS");
      expect(parsed.passCount).toBe(2);
      expect(existsSync(outXlsx)).toBe(true);
      expect(existsSync(outMemo)).toBe(true);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }

    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    expect(html).toContain('id="open-utility-btn"');
    expect(html).toContain('id="utility-panel"');
    expect(html).toMatch(/\b(?:\d{2,3})\s+Pillars/);
    expect(html).toMatch(/Crossfoot v(?:[7-9]|[1-9]\d+)\./);
    expect(html).not.toMatch(/\sstyle=/i);
    const mainSrc = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(mainSrc).not.toMatch(/\.innerHTML\b|\.outerHTML\b/);
  });
});
