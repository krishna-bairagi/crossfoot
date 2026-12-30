import { describe, expect, test } from "bun:test";
import { readFileSync } from "fs";
import { join } from "path";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportAgriCpgAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import {
  buildAgriCpgAuditMemoMarkdown,
  runAgriCpgAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";

describe("Crossfoot Round 67 Red-Team Regression Suite (RT67-01 .. RT67-24)", () => {
  test("RT67-01 & RT67-02: Out-of-bounds decimal 1.80 triggers DOMAIN_ERR (no whole-pct poison) & sheet-level whole-pct voting prevents FY24/FY25 flips", async () => {
    const oobBytes = buildCleanXlsxBytes([
      {
        name: "OOB_Decimal",
        rows: [
          ["CPG Domain Guard ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Volume/Mix Growth (%)", 0.02],
          ["Price/Mix Growth (%)", 0.03],
          ["Organic Revenue Growth (%)", 0.05],
          ["Gross Sales", 10000],
          ["Trade Promotions", 1500],
          ["Trade Promotion % of Gross Sales", 1.8], // 180% -> DOMAIN_ERR, MUST NOT flip column to whole-pct!
          ["Net Sales", 8500],
          ["Brand A&P Spend", 850],
          ["Brand A&P % of Net Sales", 1.8], // 180% -> DOMAIN_ERR, MUST NOT fire LOW_AP_SUPPORT!
          ["Perishable Shrinkage Cost", 170],
          ["Perishable Shrinkage (%)", 1.8], // 180% -> DOMAIN_ERR, MUST NOT falsely pass 2% vs 1.8%!
        ],
      },
    ]);
    const rOob = runAgriCpgAudit({ xlsxModel: await parseXlsxBytes(oobBytes, "oob.xlsx") });
    expect(rOob.checks.some((c) => c.accountKey === "AGRI_TRADE_PROMO_PCT_DOMAIN_ERR" && c.status === "FAIL")).toBe(true);
    expect(rOob.checks.some((c) => c.accountKey === "AGRI_AP_PCT_DOMAIN_ERR" && c.status === "FAIL")).toBe(true);
    expect(rOob.checks.some((c) => c.accountKey === "AGRI_SHRINKAGE_PCT_DOMAIN_ERR" && c.status === "FAIL")).toBe(true);
    expect(rOob.checks.some((c) => c.accountKey === "AGRI_WATCH_LOW_AP_SUPPORT")).toBe(false);
    const orgCheck = rOob.checks.find((c) => c.accountKey === "AGRI_ORGANIC_GROWTH_PROOF");
    expect(orgCheck?.status).toBe("PASS");
    expect(Number(orgCheck?.actual)).toBeCloseTo(0.05, 5);

    // RT67-02: Consistent sheet-level whole-percent across FY 2024 & FY 2025 (no per-column flip!)
    const wholePctBytes = buildCleanXlsxBytes([
      {
        name: "WholePct_Consistent",
        rows: [
          ["Nestle CPG Growth"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Volume/Mix Growth (%)", -1.0, 0.5],
          ["Price/Mix Growth (%)", 2.0, 1.0],
          ["Organic Revenue Growth (%)", 1.0, 1.5],
        ],
      },
    ]);
    const rWhole = runAgriCpgAudit({ xlsxModel: await parseXlsxBytes(wholePctBytes, "whole.xlsx") });
    expect(rWhole.overallStatus).toBe("PASS");
    const fy25Org = rWhole.checks.find((c) => c.period === "FY 2025" && c.accountKey === "AGRI_ORGANIC_GROWTH_PROOF");
    expect(Number(fy25Org?.actual)).toBeCloseTo(0.015, 5);
  });

  test("RT67-03 & RT67-04: AGRI_GROSS_PROFIT_PROOF catches $7.5B COGS break & zero-dash '-' parses as numeric 0", async () => {
    const gpBreakBytes = buildCleanXlsxBytes([
      {
        name: "CPG_GP_Break",
        rows: [
          ["CPG Gross Profit Break ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Gross Sales", 100000],
          ["Trade Promotions", 15000],
          ["Net Sales", 85000],
          ["Cost of Goods Sold", 50000],
          ["Gross Profit", 42500], // Expected 35000 -> $7.5B BREAK!
          ["Gross Margin (%)", 0.5],
        ],
      },
    ]);
    const rGp = runAgriCpgAudit({ xlsxModel: await parseXlsxBytes(gpBreakBytes, "gp_break.xlsx") });
    expect(rGp.overallStatus).toBe("FAIL");
    expect(rGp.checks.some((c) => c.accountKey === "AGRI_GROSS_PROFIT_PROOF" && c.status === "FAIL")).toBe(true);

    // RT67-04: Zero-dash "-" MUST evaluate as 0 (exposing 5% growth break & $200M waterfall break!)
    const zeroDashBytes = buildCleanXlsxBytes([
      {
        name: "ZeroDash_CPG",
        rows: [
          ["CPG Zero Dash ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Volume/Mix Growth (%)", "-"],
          ["Price/Mix Growth (%)", 0.03],
          ["Organic Revenue Growth (%)", 0.08], // BREAK: 0 + 3% = 3% vs 8%!
          ["Gross Sales", 1000],
          ["Trade Promotions", "-"],
          ["Net Sales", 800], // BREAK: 1000 - 0 = 1000 vs 800!
        ],
      },
    ]);
    const rZero = runAgriCpgAudit({ xlsxModel: await parseXlsxBytes(zeroDashBytes, "zero_dash.xlsx") });
    expect(rZero.overallStatus).toBe("FAIL");
    expect(rZero.checks.some((c) => c.accountKey === "AGRI_ORGANIC_GROWTH_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rZero.checks.some((c) => c.accountKey === "AGRI_GROSS_TO_NET_PROOF" && c.status === "FAIL")).toBe(true);
  });

  test("RT67-05, RT67-07, RT67-08, RT67-09, RT67-10 & RT67-11: Institutional 10-K/20-F labels, scale isolation, compounded bridge, Avg Inv turnover & priority guards", async () => {
    const instBytes = buildCleanXlsxBytes([
      {
        name: "Unilever_ADM_WY",
        rows: [
          ["Unilever, ADM & Weyerhaeuser (Fee Harvest Volume in millions, $ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Agribusiness Segment (Processing Volume in thousands)", "", ""], // MUST NOT mutate moneyScale!
          ["Underlying volume growth (UVG)", 0.02, 0.02],
          ["Underlying price growth (UPG)", 0.06, 0.06],
          ["Underlying sales growth (USG)", 0.0812, 0.0812], // Multiplicative 1.02*1.06-1 = 8.12%!
          ["Foreign exchange", -0.12, -0.12],
          ["Acquisitions and divestitures", 0.02, 0.02],
          ["Reported net sales growth", -0.029515, -0.029515], // Multiplicative 1.0812*0.88*1.02-1!
          ["Gross Sales", 10000, 10000],
          ["Slotting fees", 1500, 1500],
          ["Trade promotions (%)", 0.15, 0.15],
          ["Total net revenues", 8500, 8500],
          ["A&P ($M)", 850, 850],
          ["A&P Spend YoY (%)", 0.05, 0.05], // MUST be skipped!
          ["Advertising / Promotion (%)", 0.1, 0.1],
          ["Cost of Goods Sold", 4000, 5000],
          ["Total Inventory", 800, 1200],
          ["Inventory Turnover (x)", 5.0, 5.0], // FY25 = 5000 / ((800+1200)/2) = 5.0x Avg Inventory!
          ["EBITDA", 1500, 1500],
          ["Adjusted EBITDA", 1700, 1700],
          ["Adjusted EBITDA Margin (%)", 0.2, 0.2], // Adjusted EBITDA wins over GAAP EBITDA!
          ["Gross Margin Change (bps)", 120, 120], // MUST be skipped!
          ["Oilseed Crush Volume (M metric tons)", 10, 10],
          ["Oilseed Crush Margin ($/metric ton)", 55, 55],
          ["Gross Processing Margin", 550, 550],
          ["Harvested Acres (in thousands)", 500, 500],
          ["Crop Yield (bu/ac)", 180, 180],
          ["Total Crop Production (millions of bushels)", 90, 90],
          ["Fee Harvest Volume", 30, 30], // 30M tons from banner!
          ["Average Realized Log Price ($/ton)", 45, 45],
          ["Timberlands Revenue", 1350, 1350],
          ["Food Waste Cost", 170, 170],
          ["Food Waste (%)", 0.02, 0.02],
        ],
      },
    ]);
    const rInst = runAgriCpgAudit({ xlsxModel: await parseXlsxBytes(instBytes, "inst_cpg.xlsx") });
    expect(rInst.overallStatus).toBe("PASS");
    expect(rInst.failCount).toBe(0);
    expect(rInst.checks.some((c) => c.accountKey === "AGRI_REPORTED_GROWTH_BRIDGE_PROOF" && c.status === "PASS")).toBe(true);
    expect(rInst.checks.some((c) => c.accountKey === "AGRI_INV_TURN_PROOF" && c.period === "FY 2025" && c.status === "PASS")).toBe(true);
    expect(rInst.checks.some((c) => c.accountKey === "AGRI_CRUSH_MARGIN_PROOF" && c.status === "PASS")).toBe(true);
    expect(rInst.checks.some((c) => c.accountKey === "AGRI_CROP_YIELD_PROOF" && c.status === "PASS")).toBe(true);
    expect(rInst.checks.some((c) => c.accountKey === "AGRI_TIMBER_REV_PROOF" && c.status === "PASS")).toBe(true);
    expect(rInst.checks.some((c) => c.accountKey === "AGRI_SHRINKAGE_PCT_PROOF" && c.status === "PASS")).toBe(true);
  });

  test("RT67-06: Strict rejection of Oilfield Drilling Rig, Pharma GTN, Discount Retail Shrinkage & Cloud Software", async () => {
    const cases: Array<{ name: string; rows: Array<Array<string | number>> }> = [
      {
        name: "Offshore_Drilling",
        rows: [
          ["Offshore Drilling Fleet ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Rig Utilization (%)", 0.88],
          ["Net Sales", 2000],
          ["Gross Profit", 900],
          ["Gross Margin (%)", 0.45],
        ],
      },
      {
        name: "Pharma_GTN",
        rows: [
          ["Pharmaceutical Gross-to-Net Bridge ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Gross Product Sales", 10000],
          ["Trade Allowances", 3000],
          ["Net Product Sales", 7000],
        ],
      },
      {
        name: "Discount_Retail",
        rows: [
          ["Discount Retail & Grocery Operations ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Gross Sales", 50000],
          ["Net Sales", 49000],
          ["Inventory Shrinkage", 500],
        ],
      },
      {
        name: "Cloud_Software",
        rows: [
          ["Enterprise Cloud Software ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Organic Revenue Growth (%)", 0.22],
          ["Net Sales", 1500],
          ["Gross Profit", 1200],
          ["Gross Margin (%)", 0.8],
        ],
      },
    ];
    for (const tc of cases) {
      const b = buildCleanXlsxBytes([tc]);
      expect(runAgriCpgAudit({ xlsxModel: await parseXlsxBytes(b, `${tc.name}.xlsx`) }).overallStatus).toBe("INCOMPLETE");
    }
  });

  test("RT67-12, RT67-14, RT67-15, RT67-16, RT67-17, RT67-18, RT67-19 & RT67-20: Deal-Room cascade precision, YIELD_UNIT formatting, neutral Excel style, unit mismatches, DKK subheader & chrono order", async () => {
    // RT67-12: Wrong trade promo cascades to Trade Promo % ONLY when implied matches, and NEVER falsely demotes unrelated A&P break!
    const drBytes = buildCleanXlsxBytes([
      {
        name: "CPG_Cascade",
        rows: [
          ["CPG Cascade ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Gross Sales", 10000],
          ["Trade Promotions", 2000], // Wrong (actual 1500 implied by Net Sales 8500!)
          ["Trade Promotion % of Gross Sales", 0.15], // Matches implied 1500/10000 -> cascading HIGH!
          ["Net Sales", 8500],
          ["Brand A&P Spend", 1000],
          ["Brand A&P % of Net Sales", 0.05], // Unrelated break (11.76% vs 5%, implied 1000/8000=12.5% != 5%) -> stays CRITICAL!
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(drBytes, "cascade_cpg.xlsx") });
    const tpFlag = dr.redFlags.find((f) => f.pillar === "AGRI_CPG_ECON" && f.title.includes("Trade Promotion Spend %"));
    const apFlag = dr.redFlags.find((f) => f.pillar === "AGRI_CPG_ECON" && f.title.includes("Brand A&P Marketing %"));
    expect(tpFlag?.priority).toBe("HIGH");
    expect(apFlag?.priority).toBe("CRITICAL");

    // RT67-14, RT67-15, RT67-16, RT67-17, RT67-19, RT67-20
    const edgeBytes = buildCleanXlsxBytes([
      {
        name: "Agri_Edges",
        rows: [
          ["European Farm & Timber (€ in millions, Acres in thousands, Timber Volume in millions)"],
          ["Metric", "3M 2025", "Q3 2025", "FY 2026E"],
          ["Organic Revenue Growth (%)", 0.03, 0.05, ""],
          ["Harvested Hectares (in thousands)", 500, 500, ""],
          ["Crop Yield (bu/acre)", -10, 180, 192], // Negative yield -> YIELD_UNIT (no €!), & Hectares × bu/acre -> UNIT_MISMATCH!
          ["Total Crop Production (in millions)", 90, 90, ""],
          ["Timber Harvest Volume (in millions MBF)", 30, 30, ""],
          ["Realized Stumpage Price (€/ton)", -45, 45, 52], // Negative stumpage -> DOMAIN_ERR; MBF × €/ton -> UNIT_MISMATCH!
          ["Timberland Harvest Revenue", -1350, 1350, ""],
        ],
      },
    ]);
    const rEdge = runAgriCpgAudit({ xlsxModel: await parseXlsxBytes(edgeBytes, "agri_edges.xlsx") });
    expect(rEdge.metrics.latestPeriod).toBe("FY 2026E"); // RT67-19: forecast-only period retained!
    expect(rEdge.metrics.latestOrganicGrowthPct).toBeCloseTo(0.05, 4); // RT67-20: Q3 2025 > 3M 2025!
    expect(rEdge.checks.some((c) => c.accountKey === "AGRI_YIELD_DOMAIN_ERR" && c.unit === "YIELD_UNIT")).toBe(true);
    expect(rEdge.checks.some((c) => c.accountKey === "AGRI_CROP_UNIT_MISMATCH" && c.status === "FAIL")).toBe(true);
    expect(rEdge.checks.some((c) => c.accountKey === "AGRI_STUMPAGE_DOMAIN_ERR" && c.status === "FAIL")).toBe(true);
    expect(rEdge.checks.some((c) => c.accountKey === "AGRI_TIMBER_UNIT_MISMATCH" && c.status === "FAIL")).toBe(true);
    const memo = buildAgriCpgAuditMemoMarkdown(rEdge);
    expect(memo).toContain("| -10.00 |");
    expect(memo).not.toContain("-€10.00");

    // RT67-15: Exported schedule tab uses currency-neutral styleIdx 5 (not $#,##0.0000 styleIdx 6!) and includes Shrinkage Cost column!
    const expXlsx = exportAgriCpgAuditXlsx(rEdge);
    const parsedExp = await parseXlsxBytes(expXlsx, "edge_out.xlsx");
    const schedHeaders = [...parsedExp.sheets[1]!.cells.values()].filter((c) => c.row === 4).map((c) => String(c.cachedValue));
    expect(schedHeaders).toContain("Shrinkage Cost");
    const yieldCell = parsedExp.sheets[1]!.cells.get("Y5");
    expect(yieldCell?.numFmt ?? "").not.toContain("$");

    // RT67-18: DKK structural subheader detected (triggers cross-currency warning against USD sheet!)
    const dkkBytes = buildCleanXlsxBytes([
      {
        name: "Carlsberg_MultiCcy",
        rows: [
          ["Global Beverage CPG ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Carlsberg Segment (in DKK)", ""],
          ["Gross Sales", 10000],
          ["Trade Promotions", 1500],
          ["Net Sales", 8500],
        ],
      },
    ]);
    const rDkk = runAgriCpgAudit({ xlsxModel: await parseXlsxBytes(dkkBytes, "dkk.xlsx") });
    expect(rDkk.warnings.some((w) => w.includes("DKK"))).toBe(true);
  });

  test("RT67-13, RT67-21, RT67-22 & RT67-23: Exact cancellation-free DOLLARDE, LEGACY.XNPV/XIRR negative-date & 2D-shape guards, Web Studio state.materialityMicro & warnings", () => {
    const emptyCtx = { currentSheet: "S", getCellValue: () => ({ status: "OK" as const, value: null }) };
    // RT67-21: Exact cancellation-free DOLLARDE!
    expect(evaluateFormula("=LEGACY.DOLLARDE(102.16,32)", emptyCtx)).toEqual({ status: "OK", value: 102.5 });
    expect(evaluateFormula("=LEGACY.DOLLARDE(102.08,16)", emptyCtx)).toEqual({ status: "OK", value: 102.5 });
    expect(evaluateFormula("=LEGACY.DOLLARDE(102.16,16)", emptyCtx)).toEqual({ status: "OK", value: 103 });
    expect(evaluateFormula("=LEGACY.DOLLARDE(102.3,10)", emptyCtx)).toEqual({ status: "OK", value: 105 });
    expect(evaluateFormula("=LEGACY.DOLLARDE(1.1,16)", emptyCtx)).toEqual({ status: "OK", value: 1.625 });

    // RT67-22: Negative serial dates & 2D shape mismatch rejected with #NUM!
    expect(evaluateFormula("=LEGACY.XNPV(0.08,VSTACK(-100,120),VSTACK(-10,355))", emptyCtx)).toEqual({
      status: "ERROR",
      errorCode: "#NUM!",
    });
    expect(evaluateFormula("=LEGACY.XIRR(VSTACK(-100,120),VSTACK(-10,355))", emptyCtx)).toEqual({
      status: "ERROR",
      errorCode: "#NUM!",
    });
    const gridCtx = {
      currentSheet: "S",
      getCellValue: (_s: string, col: number, row: number) => {
        if (row === 1 && col === 1) return { status: "OK" as const, value: -100 };
        if (row === 1 && col === 2) return { status: "OK" as const, value: 120 };
        if (col === 3 && row === 1) return { status: "OK" as const, value: 45658 };
        if (col === 3 && row === 2) return { status: "OK" as const, value: 46023 };
        return { status: "OK" as const, value: null };
      },
    };
    expect(evaluateFormula("=LEGACY.XNPV(0.08,A1:B1,C1:C2)", gridCtx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=LEGACY.XIRR(A1:B1,C1:C2)", gridCtx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });

    // RT67-13 & RT67-23: Web Studio uses state.materialityMicro (no #materiality-input!) & surfaces warnings in #agricpg-panel
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(mainTs).toContain("Audit Notices & Halts");
    expect(mainTs).not.toContain('getElementById("materiality-input")');
  });
});
