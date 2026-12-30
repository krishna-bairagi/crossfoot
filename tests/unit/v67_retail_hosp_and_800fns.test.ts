import { describe, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import { mkdtempSync, rmSync, writeFileSync, existsSync } from "node:fs";
import { tmpdir } from "node:os";
import {
  buildRetailHospitalityAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runRetailHospitalityAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportRetailHospitalityAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v6.7.0 — Commercial Engine #45 Retail, E-Commerce & Hospitality Unit Economics + 45-Pillar Deal-Room + 800 Canonical Functions", () => {
  test("Institutional Walmart/Target Retail Store Rollforward, Comp Sales (Current/Prior & Traffic×Ticket), Sales/SqFt, 4-Wall EBITDA & Inventory GMROI (2-Period PASS + Breaks + AMBER Watches)", async () => {
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "Retail_KPIs",
        rows: [
          ["Horizon Retail Corp ($ in millions, sq ft in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Beginning Store Count", 1000, 1040],
          ["Store Openings", 60, 75],
          ["Store Closings", 20, 15],
          ["Net Store Additions", 40, 60],
          ["Ending Store Count", 1040, 1100],
          ["Average Store Count", 1020, 1070],
          ["Total Selling Sq Ft", 50, 55],
          ["Net Sales", 25000, 29700],
          ["Sales per Sq Ft", 500, 540],
          ["Comp Traffic Growth", { value: 0.03, styleIdx: 4 }, { value: 0.04, styleIdx: 4 }],
          ["Comp Ticket Growth", { value: 0.02, styleIdx: 4 }, { value: 0.03, styleIdx: 4 }],
          ["Same-Store Sales Growth", { value: 1.03 * 1.02 - 1, styleIdx: 4 }, { value: 1.04 * 1.03 - 1, styleIdx: 4 }],
          ["Cost of Goods Sold (COGS)", 17500, 20493],
          ["Gross Profit", 7500, 9207],
          ["Gross Margin", { value: 0.3, styleIdx: 4 }, { value: 0.31, styleIdx: 4 }],
          ["Store Operating Expenses", 4250, 4752],
          ["4-Wall Store EBITDA", 3250, 4455],
          ["4-Wall Store EBITDA Margin", { value: 0.13, styleIdx: 4 }, { value: 0.15, styleIdx: 4 }],
          ["Average Merchandise Inventory", 3500, 3900],
          ["Inventory Turnover", 17500 / 3500, 20493 / 3900],
          ["GMROI", 7500 / 3500, 9207 / 3900],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(cleanBytes, "horizon_retail.xlsx");
    const rep = runRetailHospitalityAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBe(23); // 11 checks FY24 + 12 checks FY25 (including carryforward)
    expect(rep.metrics.latestEndStores).toBe(1100);
    expect(rep.metrics.latestSalesPerArea).toBe(540);
    expect(rep.metrics.latestFourWallEbitdaMargin).toBeCloseTo(0.15, 6);
    expect(rep.metrics.latestGmroi).toBeCloseTo(9207 / 3900, 4);

    // Export 2-tab binary .xlsx & verify tabs + markdown memo
    const xlsxOut = exportRetailHospitalityAuditXlsx(rep, { clientName: "Horizon Retail" });
    const parsedOut = await parseXlsxBytes(xlsxOut, "out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Ret_Audit", "_Crossfoot_Ret_Sched"]);
    const md = buildRetailHospitalityAuditMemoMarkdown(rep, { clientName: "Horizon Retail" });
    expect(md).toContain("Horizon Retail");
    expect(md).toContain("GMROI");

    // Verify 4 AMBER Watches fire cleanly (Negative Comp + Store Contraction + Compressed 4-Wall + Slow Turns/Sub-1x GMROI)
    const warnBytes = buildCleanXlsxBytes([
      {
        name: "DistressedRetail",
        rows: [
          ["MallCo Retail ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning Store Count", 500],
          ["Store Openings", 5],
          ["Store Closings", 45],
          ["Net Store Additions", -40],
          ["Ending Store Count", 460],
          ["Prior Comparable Store Sales", 1000],
          ["Current Comparable Store Sales", 920],
          ["Same-Store Sales Growth", { value: -0.08, styleIdx: 4 }],
          ["Net Sales", 1000],
          ["COGS", 750],
          ["Gross Profit", 250],
          ["Store Operating Expenses", 190],
          ["4-Wall Store EBITDA", 60],
          ["4-Wall Store EBITDA Margin", { value: 0.06, styleIdx: 4 }],
          ["Average Inventory", 500],
          ["Inventory Turnover", 1.5],
          ["GMROI", 0.5],
        ],
      },
    ]);
    const warnRep = runRetailHospitalityAudit({ xlsxModel: await parseXlsxBytes(warnBytes, "warn.xlsx") });
    expect(warnRep.overallStatus).toBe("WARNING");
    expect(warnRep.failCount).toBe(0);
    const warnKeys = new Set(warnRep.checks.filter((c) => c.status === "WARNING").map((c) => c.accountKey));
    expect(warnKeys.has("RET_COMP_WATCH")).toBe(true);
    expect(warnKeys.has("RET_UNIT_ECON_WATCH")).toBe(true);
    expect(warnKeys.has("RET_INV_WATCH")).toBe(true);
  });

  test("E-Commerce Marketplace (GMV / Take Rate / AOV) & USALI Hospitality (Occupancy / ADR / RevPAR) + 45-Pillar Deal-Room 100% Exact Weights", async () => {
    const comboBytes = buildCleanXlsxBytes([
      {
        name: "Marketplace",
        rows: [
          ["ShopFlow E-Commerce ($ in millions, orders in millions)"],
          ["Metric", "FY 2025"],
          ["Gross Merchandise Value (GMV)", 50000],
          ["Marketplace Revenue", 4500],
          ["Take Rate", { value: 0.09, styleIdx: 4 }],
          ["Total Orders", 400],
          ["Average Order Value (AOV)", 125],
        ],
      },
      {
        name: "Marriott_USALI",
        rows: [
          ["Grand Hotels USALI Lodging ($ in millions, room nights in thousands)"],
          ["Metric", "FY 2025"],
          ["Available Room Nights", 10000],
          ["Occupied Room Nights", 7200],
          ["Occupancy Rate", { value: 0.72, styleIdx: 4 }],
          ["Rooms Revenue", 1620],
          ["Average Daily Rate (ADR)", 225],
          ["RevPAR", 162],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(comboBytes, "ecom_hosp.xlsx");
    const rep = runRetailHospitalityAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.passCount).toBe(5); // Take Rate, AOV, Occupancy, ADR, RevPAR
    expect(rep.metrics.latestTakeRate).toBeCloseTo(0.09, 6);
    expect(rep.metrics.latestAov).toBe(125);
    expect(rep.metrics.latestAdr).toBe(225);
    expect(rep.metrics.latestRevpar).toBe(162);

    // 45-Pillar Institutional IC Deal-Room Suite — weights MUST sum to 100% EXACT!
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(45);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const retPillar = dr.pillars.find((p) => p.id === "RETAIL_HOSPITALITY_UNIT_ECON");
    expect(retPillar?.status).toBe("PASS");
    expect(retPillar?.score).toBe(100);
    expect(retPillar?.weight).toBeGreaterThanOrEqual(1);
  });

  test("800 Canonical Functions: 10 new v6.7.0 LEGACY.* Trig & Hyperbolic handlers + ARRAYFORMULA broadcast + strict boolean/empty_arg guards + 800/800 Oracle rows unique", () => {
    const ctx = {
      currentSheet: "S1",
      getCellValue: (_s: string, col: number, row: number) => ({
        status: "OK" as const,
        value: col === 1 && row === 1 ? 0.5 : col === 1 && row === 2 ? -0 : col === 2 && row === 1 ? true : null,
      }),
    };
    expect(evaluateFormula("=LEGACY.SIN(0.75)", ctx).value).toBeCloseTo(Math.sin(0.75), 12);
    expect(evaluateFormula("=LEGACY.COS(0.75)", ctx).value).toBeCloseTo(Math.cos(0.75), 12);
    expect(evaluateFormula("=LEGACY.TAN(0.5)", ctx).value).toBeCloseTo(Math.tan(0.5), 12);
    expect(evaluateFormula("=LEGACY.ASIN(0.6)", ctx).value).toBeCloseTo(Math.asin(0.6), 12);
    expect(evaluateFormula("=LEGACY.ACOS(0.6)", ctx).value).toBeCloseTo(Math.acos(0.6), 12);
    expect(evaluateFormula("=LEGACY.ATAN(1.5)", ctx).value).toBeCloseTo(Math.atan(1.5), 12);
    expect(evaluateFormula("=LEGACY.ATAN2(3,4)", ctx).value).toBeCloseTo(Math.atan2(4, 3), 12);
    expect(evaluateFormula("=LEGACY.SINH(1.25)", ctx).value).toBeCloseTo(Math.sinh(1.25), 12);
    expect(evaluateFormula("=LEGACY.COSH(1.25)", ctx).value).toBeCloseTo(Math.cosh(1.25), 12);
    expect(evaluateFormula("=LEGACY.TANH(0.75)", ctx).value).toBeCloseTo(Math.tanh(0.75), 12);

    // Domain, empty_arg, boolean & -0 guards
    expect(evaluateFormula("=LEGACY.ASIN(1.5)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=LEGACY.ACOS(-1.5)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=LEGACY.ATAN2(0,0)", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula("=LEGACY.SIN(TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.SIN(B1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.ATAN2(1,)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    const negZeroSinh = evaluateFormula("=LEGACY.SINH(A2)", ctx);
    expect(negZeroSinh.status).toBe("OK");
    if (negZeroSinh.status === "OK") expect(Object.is(negZeroSinh.value, 0)).toBe(true);

    // ARRAYFORMULA broadcast
    const arrSin = evaluateFormula("=ARRAYFORMULA(LEGACY.SIN(VSTACK(0, 0.5)))", ctx);
    expect(arrSin.matrix?.length).toBe(2);
    expect(Number(arrSin.matrix?.[0]?.[0])).toBe(0);
    expect(Number(arrSin.matrix?.[1]?.[0])).toBeCloseTo(Math.sin(0.5), 12);
    const arrAt2 = evaluateFormula("=ARRAYFORMULA(LEGACY.ATAN2(VSTACK(1,0),VSTACK(0,1)))", ctx);
    expect(Number(arrAt2.matrix?.[0]?.[0])).toBe(0);
    expect(Number(arrAt2.matrix?.[1]?.[0])).toBeCloseTo(Math.PI / 2, 12);

    // Verify 800/800 Oracle rows strictly unique
    const oracleSrc = readFileSync(
      join(import.meta.dir, "..", "oracle", "libreoffice_xlsx_oracle.test.ts"),
      "utf8",
    );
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(800);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot retail` end-to-end (--json, --out-xlsx, --out-memo, --fail-on-red) & Web Studio CSP/DOM invariants", () => {
    const dir = mkdtempSync(join(tmpdir(), "crossfoot-v67-cli-"));
    try {
      const inPath = join(dir, "hotel.xlsx");
      const outXlsx = join(dir, "hotel_out.xlsx");
      const outMemo = join(dir, "hotel_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Hilton_USALI",
            rows: [
              ["Hilton Worldwide USALI ($ in millions, room nights in thousands)"],
              ["Metric", "FY 2025"],
              ["Available Room Nights", 10000],
              ["Occupied Room Nights", 7500],
              ["Occupancy Rate", { value: 0.75, styleIdx: 4 }],
              ["Rooms Revenue", 1500],
              ["ADR", 200],
              ["RevPAR", 150],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        ["run", "packages/cli/src/index.ts", "retail", inPath, "--out-xlsx", outXlsx, "--out-memo", outMemo, "--json", "--fail-on-red"],
        { cwd: process.cwd(), encoding: "utf8" },
      );
      expect(res.status).toBe(0);
      const parsed = JSON.parse(res.stdout);
      expect(parsed.overallStatus).toBe("PASS");
      expect(parsed.passCount).toBe(3);
      expect(existsSync(outXlsx)).toBe(true);
      expect(existsSync(outMemo)).toBe(true);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }

    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    expect(html).toContain('id="open-retail-btn"');
    expect(html).toContain('id="retail-panel"');
    expect(html).toMatch(/\b(?:4[5-9]|[5-9]\d)\s+Pillars\b/);
    expect(html).toMatch(/Crossfoot v(?:6\.[7-9]|(?:[7-9]|[1-9]\d+)\.\d+)\.\d+/);
    expect(html).not.toMatch(/\sstyle=/i);
    const mainSrc = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(mainSrc).not.toMatch(/\.innerHTML\b|\.outerHTML\b/);
  });
});
