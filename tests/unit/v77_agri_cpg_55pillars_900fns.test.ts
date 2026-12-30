import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "fs";
import { tmpdir } from "os";
import { join } from "path";
import { spawnSync } from "child_process";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportAgriCpgAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import {
  buildAgriCpgAuditMemoMarkdown,
  CROSSFOOT_VERSION,
  runAgriCpgAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";

describe("Crossfoot v7.7.0 — Commercial Engine #55 Agriculture, Timberland, Food Processing & CPG + 55-Pillar Deal-Room + HISTORIC 900 Canonical Functions", () => {
  test("Institutional CPG (Nestlé/PepsiCo/P&G), Agribusiness (ADM/Bunge) & Timberland (Weyerhaeuser): 2-period PASS across all 12 proofs + Breaks + 5 AMBER Watches", async () => {
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "Nestle_ADM_WY_Model",
        rows: [
          ["Nestle, ADM & Weyerhaeuser Agri/CPG Model ($ in millions, Bushels in millions, Acres in thousands, Timber Volume in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          // CPG Growth Bridge & Brand Economics
          ["Volume/Mix Growth (%)", 0.02, 0.025],
          ["Price/Mix Growth (%)", 0.03, 0.02],
          ["Organic Revenue Growth (%)", 0.05, 0.045],
          ["FX Impact (%)", -0.01, -0.005],
          ["M&A Impact (%)", 0.005, 0.0],
          ["Reported Net Sales Growth (%)", 0.045, 0.04],
          ["Gross Sales", 100000, 105000],
          ["Trade Promotions", 15000, 15750],
          ["Trade Promotion % of Gross Sales", 0.15, 0.15],
          ["Net Sales", 85000, 89250],
          ["Brand A&P Spend", 7650, 8032.5],
          ["Brand A&P % of Net Sales", 0.09, 0.09],
          ["Cost of Goods Sold", 42500, 43732.5],
          ["Gross Profit", 42500, 45517.5],
          ["Gross Margin (%)", 0.5, 0.51],
          ["Adjusted EBITDA", 17000, 18742.5],
          ["Adjusted EBITDA Margin (%)", 0.2, 0.21],
          // Agribusiness Crush, Crop Yield & Timberland
          ["Oilseed Crush Volume (in millions)", 400, 420], // 400M, 420M bushels
          ["Crush Margin per Bushel ($/bu)", 1.5, 1.6],
          ["Total Crush Margin", 600, 672], // 400M*1.5=$600M, 420M*1.6=$672M
          ["Harvested Acres (in thousands)", 500, 520], // 500K, 520K acres
          ["Crop Yield (bu/acre)", 180, 185],
          ["Total Crop Production (in millions)", 90, 96.2], // 500K*180=90M, 520K*185=96.2M bushels
          ["Timber Harvest Volume (in millions)", 30, 32], // 30M, 32M tons
          ["Realized Stumpage Price ($/ton)", 45, 48],
          ["Timberland Harvest Revenue", 1350, 1536], // 30M*45=$1350M, 32M*48=$1536M
          // Inventory Turnover & Shrinkage
          ["Inventory", 8500, 8746.5],
          ["Inventory Turnover (x)", 5.0, 5.0],
          ["Perishable Shrinkage Cost", 1275, 1338.75],
          ["Perishable Shrinkage (%)", 0.015, 0.015],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(cleanBytes, "nestle_adm_wy.xlsx");
    const r = runAgriCpgAudit({ xlsxModel: wb });
    expect(r.overallStatus).toBe("PASS");
    expect(r.failCount).toBe(0);
    expect(r.warningCount).toBe(0);
    expect(r.passCount).toBe(26); // 13 proofs (incl. Gross Profit Bridge!) × 2 periods = 26!
    expect(r.metrics.latestOrganicGrowthPct).toBeCloseTo(0.045, 4);
    expect(r.metrics.latestTradePromoPct).toBeCloseTo(0.15, 4);
    expect(r.metrics.latestCrushMarginPerUnit).toBe(1.6);
    expect(r.metrics.latestStumpagePrice).toBe(48);

    // Export 2-tab live =COUNTIF .xlsx and verify reload
    const outXlsx = exportAgriCpgAuditXlsx(r, { clientName: "Nestle / ADM / WY" });
    const parsedOut = await parseXlsxBytes(outXlsx, "agri_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_AgriCPG_Audit", "_Crossfoot_AgriCPG_Sched"]);
    expect(parsedOut.sheets[0]!.cells.get("B6")?.evaluatedValue).toBe(26);

    // Stress test: break + all 5 independent AMBER Risk Watches
    const stressedBytes = buildCleanXlsxBytes([
      {
        name: "Stressed_CPG",
        rows: [
          ["Stressed CPG Food Co ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Volume/Mix Growth (%)", -0.04], // < -2% WATCH_VOLUME_DECLINE!
          ["Price/Mix Growth (%)", 0.06],
          ["Organic Revenue Growth (%)", 0.03], // BREAK: expected 2.0%!
          ["Gross Sales", 10000],
          ["Trade Promotions", 2500],
          ["Trade Promotion % of Gross Sales", 0.25], // > 22% WATCH_HIGH_TRADE_PROMO!
          ["Net Sales", 7500],
          ["Brand A&P Spend", 300],
          ["Brand A&P % of Net Sales", 0.04], // < 5% WATCH_LOW_AP_SUPPORT!
          ["Gross Profit", 1500],
          ["Gross Margin (%)", 0.2], // < 25% WATCH_THIN_GROSS_MARGIN!
          ["Perishable Shrinkage Cost", 300],
          ["Perishable Shrinkage (%)", 0.04], // > 3% WATCH_HIGH_SHRINKAGE!
        ],
      },
    ]);
    const rStress = runAgriCpgAudit({ xlsxModel: await parseXlsxBytes(stressedBytes, "stress_cpg.xlsx") });
    expect(rStress.overallStatus).toBe("FAIL");
    expect(rStress.checks.some((c) => c.accountKey === "AGRI_ORGANIC_GROWTH_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "AGRI_WATCH_HIGH_TRADE_PROMO" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "AGRI_WATCH_LOW_AP_SUPPORT" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "AGRI_WATCH_VOLUME_DECLINE" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "AGRI_WATCH_THIN_GROSS_MARGIN" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "AGRI_WATCH_HIGH_SHRINKAGE" && c.status === "WARNING")).toBe(true);
  });

  test("55-Pillar IC Deal-Room Exact 100% Weights (45×2% + 10×1% = 100%) + Non-Agri/CPG SaaS Rejection", async () => {
    const uniBytes = buildCleanXlsxBytes([
      {
        name: "Unilever_EUR",
        rows: [
          ["Unilever Consumer Packaged Goods (€ in millions)"],
          ["Metric", "FY 2025"],
          ["Volume/Mix Growth (%)", 0.02],
          ["Price/Mix Growth (%)", 0.03],
          ["Organic Revenue Growth (%)", 0.05],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(uniBytes, "unilever.xlsx");
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(55);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const agriPillar = dr.pillars.find((p) => p.id === "AGRI_CPG_ECON");
    expect(agriPillar?.status).toBe("PASS");
    expect(agriPillar?.weight).toBe(1);
    const capPillar = dr.pillars.find((p) => p.id === "CAP_TABLE");
    expect(capPillar?.weight).toBe(1);

    // Empty Deal-Room also sums to 100% exact across all pillars
    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(55);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);

    // Non-Agri/CPG SaaS sheet MUST be rejected (INCOMPLETE)
    const saasBytes = buildCleanXlsxBytes([
      {
        name: "SaaS_ARR",
        rows: [
          ["Enterprise SaaS ARR & NDR ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Net Sales", 500],
          ["Gross Profit", 400],
          ["Gross Margin (%)", 0.8],
        ],
      },
    ]);
    expect(runAgriCpgAudit({ xlsxModel: await parseXlsxBytes(saasBytes, "saas.xlsx") }).overallStatus).toBe("INCOMPLETE");
  });

  test("HISTORIC 900 Canonical Functions: 10 new v7.7.0 LEGACY.* Financial Analysis ToolPak handlers + ARRAYFORMULA + strict empty_arg/boolean + 900/900 unique Oracle rows", () => {
    const cfs = [-1000, 400, 500, 600];
    const dates = [45658, 45748, 45839, 46023];
    const ctx = {
      currentSheet: "S",
      getCellValue: (_s: string, col: number, row: number) => {
        const idx = row - 1;
        if (col === 1 && idx >= 0 && idx < cfs.length) return { status: "OK" as const, value: cfs[idx]! };
        if (col === 2 && idx >= 0 && idx < dates.length) return { status: "OK" as const, value: dates[idx]! };
        return { status: "OK" as const, value: null };
      },
    };
    const expXnpv = -1000 + 400 / Math.pow(1.08, 90 / 365) + 500 / Math.pow(1.08, 181 / 365) + 600 / 1.08;
    expect(Number(evaluateFormula("=LEGACY.XNPV(0.08,A1:A4,B1:B4)", ctx).value)).toBeCloseTo(expXnpv, 8);
    expect(Number(evaluateFormula("=LEGACY.XIRR(A1:A4,B1:B4,0.2)", ctx).value)).toBeCloseTo(0.9707481581088211, 6);
    expect(Number(evaluateFormula("=LEGACY.ACCRINT(DATE(2026,1,1),DATE(2026,7,1),DATE(2026,4,1),0.06,1000,2,3)", ctx).value)).toBeCloseTo(
      1000 * 0.06 * (90 / 365),
      8,
    );
    expect(Number(evaluateFormula("=LEGACY.ACCRINTM(DATE(2026,1,1),DATE(2026,7,1),0.05,1000,3)", ctx).value)).toBeCloseTo(
      1000 * 0.05 * (181 / 365),
      8,
    );
    expect(Number(evaluateFormula("=LEGACY.EFFECT(0.08,4)", ctx).value)).toBeCloseTo(Math.pow(1.02, 4) - 1, 10);
    expect(Number(evaluateFormula("=LEGACY.NOMINAL(0.08243216,4)", ctx).value)).toBeCloseTo(0.08, 8);
    expect(Number(evaluateFormula("=LEGACY.CUMIPMT(0.06/12,60,50000,1,12,0)", ctx).value)).toBeCloseTo(-2759.5225554, 5);
    expect(Number(evaluateFormula("=LEGACY.CUMPRINC(0.06/12,60,50000,1,12,0)", ctx).value)).toBeCloseTo(-8840.1583624, 5);
    expect(Number(evaluateFormula("=LEGACY.DOLLARDE(102.16,32)", ctx).value)).toBeCloseTo(102.5, 10);
    expect(Number(evaluateFormula("=LEGACY.DOLLARFR(102.5,32)", ctx).value)).toBeCloseTo(102.16, 10);

    // Strict empty_arg, boolean guards & ARRAYFORMULA broadcast
    expect(evaluateFormula("=LEGACY.EFFECT(,4)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.NOMINAL(TRUE,4)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.CUMIPMT(0.005,60,50000,1,12,)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.DOLLARDE(102.16,)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.XNPV(TRUE,A1:A4,B1:B4)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(Number(evaluateFormula("=INDEX(ARRAYFORMULA(LEGACY.DOLLARDE(VSTACK(101.16,102.16),32)),2,1)", ctx).value)).toBeCloseTo(
      102.5,
      10,
    );
    expect(Number(evaluateFormula("=INDEX(ARRAYFORMULA(LEGACY.EFFECT(VSTACK(0.04,0.08),4)),2,1)", ctx).value)).toBeCloseTo(
      Math.pow(1.02, 4) - 1,
      10,
    );

    // Verify HISTORIC 900/900 strictly unique Live Calc Oracle rows!!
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(900);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot agricpg` end-to-end + Web Studio v7.7.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v77-"));
    try {
      const inPath = join(dir, "pepsi.xlsx");
      const outXlsx = join(dir, "pepsi_audit.xlsx");
      const outMemo = join(dir, "pepsi_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "PepsiCo_CPG",
            rows: [
              ["PepsiCo Organic Growth ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Volume/Mix Growth (%)", 0.015],
              ["Price/Mix Growth (%)", 0.035],
              ["Organic Revenue Growth (%)", 0.05],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "agricpg",
          inPath,
          "--client",
          "PepsiCo Inc.",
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
      expect(parsed.passCount).toBe(1);
      expect(readFileSync(outMemo, "utf8")).toContain("Crossfoot Agriculture, Timberland, Food Processing & CPG Audit Memo");
      expect(readFileSync(outMemo, "utf8")).toContain("PepsiCo Inc.");
      expect(buildAgriCpgAuditMemoMarkdown(parsed, { clientName: "PepsiCo Inc." })).toContain("PepsiCo Inc.");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }

    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[7-9]|\d{2,})\./);
    expect(html).toContain('id="open-agricpg-btn"');
    expect(html).toContain('id="agricpg-panel"');
    expect(html).toMatch(/(?:5[5-9]|[6-9]\d) Pillars/);
    expect(html).not.toMatch(/\sstyle=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\b|\.outerHTML\b/);
  });
});
