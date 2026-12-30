import { describe, expect, test } from "bun:test";
import { spawnSync } from "node:child_process";
import {
  runExecutiveDiligenceSuite,
  runTimberForestryLumberAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportTimberForestryLumberAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Round 98 Red-Team Regression Suite (RT98-01 .. RT98-19)", () => {
  test("RT98-01, RT98-02, RT98-03, RT98-04, RT98-05: Adj. EBITDA parsing, C$ currency, '000 MBF / Harvest MMBF / IAS 41 monetary standing timber / SEKm, negative currency & inline $4.2B & Gross Profit depletion row-order guard", async () => {
    // RT98-01 & RT98-02: "Adj. EBITDA" + "C$ millions" + "'000 MBF"
    const cadWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "West_Fraser_CAD",
          rows: [
            ["West Fraser Timber Co. (C$ millions)"],
            ["Metric", "FY 2025"],
            ["Lumber Shipments ('000 MBF)", 2000], // 2,000 * 1,000 = 2,000,000 MBF
            ["Mill Realization (C$/MBF)", 300],
            ["Wood Products Revenue", 600], // 2M MBF * 300 = C$600M!
            ["Operating Income", 200],
            ["Depreciation & Amortization", 110],
            ["Adj. EBITDA", 310], // RT98-01: MUST match!
            ["Adj. EBITDA Margin (%)", 51.67],
          ],
        },
      ]),
      "wfg_cad.xlsx",
    );
    const cadRep = runTimberForestryLumberAudit({ xlsxModel: cadWb });
    expect(cadRep.metrics.currency).toBe("CAD");
    expect(cadRep.schedule[0]!.adjEbitda).toBeCloseTo(310e6, 0);
    expect(cadRep.checks.find((c) => c.kind === "TIMBER_WOOD_SHIP_REV_PROOF")?.status).toBe("PASS");
    expect(cadRep.checks.find((c) => c.kind === "TIMBER_EBITDA_BRIDGE_PROOF")?.status).toBe("PASS");

    // RT98-03(b) & (c): Harvest Volume (MMBF) + IAS 41 SEKm monetary Biological Assets
    const pnwWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "SCA_IAS41_PNW",
          rows: [
            ["Svenska Cellulosa (SCA) — Forestry & Biological Assets (SEKm)"],
            ["Metric", "FY 2025"],
            ["Total Harvest Volume (MMBF)", 10], // 10,000 MBF
            ["Stumpage Realization (SEK/MBF)", 500],
            ["Timberlands Revenue", 5], // 10,000 * 500 = 5,000,000 SEK = 5 SEKm!
            ["Beginning Biological Assets (SEKm)", 100000],
            ["Biological Growth (SEKm)", 6000],
            ["Biological Harvest Depletion (SEKm)", 4000],
            ["Ending Biological Assets (SEKm)", 102000],
          ],
        },
      ]),
      "sca_sek.xlsx",
    );
    const pnwRep = runTimberForestryLumberAudit({ xlsxModel: pnwWb });
    expect(pnwRep.metrics.currency).toBe("SEK");
    expect(pnwRep.checks.find((c) => c.kind === "TIMBER_HARVEST_REV_PROOF")?.status).toBe("PASS");
    expect(pnwRep.checks.find((c) => c.kind === "TIMBER_STANDING_ROLLFORWARD_PROOF")?.status).toBe("PASS");

    // RT98-04: Negative currency "-$45.20", inline "$4.2B" no double-scale, EU "0,850"
    const negWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Negative_FAD_InlineB",
          rows: [
            ["Weyerhaeuser Co. — Cash Flow ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Timberlands Revenue", 1200],
            ["Wood Products Revenue", 3000],
            ["Total Revenue", "$4.2B"], // Must NOT become 4.2e15!
            ["Operating Cash Flow", 50],
            ["Capital Expenditures", 95.2],
            ["Adjusted FAD", "-$45.20"], // Negative currency string!
            ["Cash Dividends Paid", 120],
          ],
        },
      ]),
      "neg_fad.xlsx",
    );
    const negRep = runTimberForestryLumberAudit({ xlsxModel: negWb });
    expect(negRep.checks.find((c) => c.kind === "TIMBER_REV_MIX_PROOF")?.status).toBe("PASS");
    expect(negRep.schedule[0]!.fad).toBeCloseTo(-45.2e6, 0);
    // RT98-07: Uncovered dividend watch fires on FAD <= 0!
    expect(negRep.checks.some((c) => c.kind === "TIMBER_WATCH_FAD_PAYOUT" && c.status === "WARNING")).toBe(true);

    // RT98-05: Timber Depletion BELOW Gross Profit must NOT silently mask double-counted depletion in Gross Profit!
    const gpWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Depletion_DoubleCount",
          rows: [
            ["Rayonier Inc. — Timberlands ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Timberlands Revenue", 600],
            ["Wood Products Revenue", 400],
            ["Total Revenue", 1000],
            ["Cost of Products Sold", 700],
            ["Gross Profit", 250], // Misstated (300 - 50 double-counted depletion!)
            ["Operating Income", 150],
            ["Timber Depletion", 50], // Presented BELOW Gross Profit as EBITDA add-back!
            ["Adjusted EBITDA", 200],
          ],
        },
      ]),
      "gp_dc.xlsx",
    );
    const gpRep = runTimberForestryLumberAudit({ xlsxModel: gpWb });
    expect(gpRep.checks.find((c) => c.kind === "TIMBER_GROSS_PROFIT_PROOF")?.status).toBe("FAIL");
  });

  test("RT98-06, RT98-07, RT98-08, RT98-09, RT98-10, RT98-11, RT98-16, RT98-17, RT98-18: Decoupled materiality, EBITDA<=0 watch, YTD/gap carryforward, Chip-n-Saw & ST+LT Debt, metric m3/ha & unit:YIELD, HBU+CapRate, multi-sheet ccy, 58-col exporter & CLI help", async () => {
    // RT98-06: `--materiality 1000` must NOT disable % or leverage proofs!
    const matWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Mat_Isolation",
          rows: [
            ["Weyerhaeuser Co. ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Timberlands Revenue", 500],
            ["Wood Products Revenue", 500],
            ["Total Revenue", 1000],
            ["Cost of Products Sold", 700],
            ["Gross Profit", 300],
            ["Gross Margin (%)", 95.0], // Clearly broken vs 30%!
            ["Adjusted EBITDA", -20], // RT98-07: Negative EBITDA distressed leverage watch!
            ["Total Debt", 400],
            ["Cash & Cash Equivalents", 50],
            ["Net Debt", 350],
          ],
        },
      ]),
      "mat.xlsx",
    );
    const matRep = runTimberForestryLumberAudit({ xlsxModel: matWb }, { materiality: 1000 });
    expect(matRep.checks.find((c) => c.kind === "TIMBER_GROSS_PROFIT_PROOF" && c.unit === "PCT")?.status).toBe("FAIL");
    expect(matRep.checks.some((c) => c.kind === "TIMBER_WATCH_LEVERAGE" && c.status === "WARNING")).toBe(true);

    // RT98-08, RT98-09, RT98-10: YTD excluded from FY carryforward, FY22->FY25 gap skipped, Chip-n-Saw additive, ST+LT Debt combined, metric 8.5 m3/ha does NOT false-positive!
    const advWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Nordic_Metric_Forestry",
          rows: [
            ["Stora Enso Oyj — Integrated Forestry (EURm)"],
            ["Metric", "FY 2022", "YTD 2025", "FY 2025"],
            ["Sawlog Volume (million m3)", 6.0, 4.5, 6.0],
            ["Chip-n-Saw Volume (million m3)", 1.5, 1.0, 1.5],
            ["Pulpwood Volume (million m3)", 1.0, 0.8, 1.0],
            ["Total Harvest Volume (million m3)", 8.5, 6.3, 8.5],
            ["Beginning Timberland Hectares (thousands)", 1000, 1020, 1020],
            ["Ending Timberland Hectares (thousands)", 1000, 1020, 1000],
            ["Harvest Yield (m3/ha)", 8.5, 6.18, 8.42], // Healthy metric 8.5 m3/ha (< 10 m3/ha)!
            ["Short-Term Debt", 100, 100, 100],
            ["Total Long-Term Debt", 900, 900, 900],
            ["Cash & Cash Equivalents", 200, 200, 200],
            ["Net Debt", 800, 800, 800], // 100 + 900 - 200 = 800!
          ],
        },
      ]),
      "stora.xlsx",
    );
    const advRep = runTimberForestryLumberAudit({ xlsxModel: advWb });
    expect(advRep.checks.filter((c) => c.kind === "TIMBER_ACRES_CARRYFORWARD_PROOF").length).toBe(0);
    expect(advRep.checks.filter((c) => c.kind === "TIMBER_SAWLOG_MIX_PROOF").every((c) => c.status === "PASS")).toBe(true);
    expect(advRep.checks.filter((c) => c.kind === "TIMBER_NET_DEBT_PROOF").every((c) => c.status === "PASS")).toBe(true);
    expect(advRep.checks.some((c) => c.kind === "TIMBER_WATCH_OVERHARVEST")).toBe(false);

    // RT98-11: Real HBU Land Portfolio with Cap Rate is ACCEPTED; Non-timber Healthcare REIT with FAD is REJECTED!
    const hbuWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "HBU_Land_Portfolio",
          rows: [
            ["Land Portfolio & HBU Summary ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Beginning Timberland Acres (thousands)", 1000],
            ["HBU Land Sales (thousands)", 20],
            ["Ending Timberland Acres (thousands)", 980],
            ["Timberland Asset Value", 1960],
            ["Implied Value per Acre ($/acre)", 2000],
            ["Cap Rate (%)", 4.5],
          ],
        },
      ]),
      "hbu.xlsx",
    );
    expect(runTimberForestryLumberAudit({ xlsxModel: hbuWb }).overallStatus).toBe("PASS");

    const hcReitWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Healthcare_REIT_FAD",
          rows: [
            ["Welltower Healthcare REIT ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Same-Store NOI", 2000],
            ["FFO per Share ($)", 4.20],
            ["Funds Available for Distribution (FAD)", 1500],
            ["Cash Dividends Paid", 1100],
            ["FAD Payout Ratio (%)", 73.33],
          ],
        },
      ]),
      "hc_reit.xlsx",
    );
    expect(runTimberForestryLumberAudit({ xlsxModel: hcReitWb }).overallStatus).toBe("INCOMPLETE");

    // RT98-16 & RT98-17: Multi-sheet CAD + USD uses latest sheet currency & 58-col exporter includes Warnings!
    const multiWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Canadian_Ops",
          rows: [
            ["West Fraser Canada (C$ millions)"],
            ["Metric", "FY 2024"],
            ["Timberlands Revenue", 400],
            ["Wood Products Revenue", 600],
            ["Total Revenue", 1000],
          ],
        },
        {
          name: "US_Ops",
          rows: [
            ["West Fraser US ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Timberlands Revenue", 500],
            ["Wood Products Revenue", 700],
            ["Total Revenue", 1200],
          ],
        },
      ]),
      "multi.xlsx",
    );
    const multiRep = runTimberForestryLumberAudit({ xlsxModel: multiWb });
    expect(multiRep.metrics.currency).toBe("USD");
    expect(multiRep.checks[0]!.currency).toBe("CAD");
    expect(multiRep.checks[1]!.currency).toBe("USD");
    const expBytes = exportTimberForestryLumberAuditXlsx(multiRep);
    const expWb = await parseXlsxBytes(expBytes, "exp.xlsx");
    expect(expWb.sheets[1]!.cells.get("BF1")?.cachedValue).toBe("Net Debt / EBITDA");

    // RT98-18: CLI `--help` documents `crossfoot timber`
    const helpRes = spawnSync("bun", ["run", "packages/cli/src/index.ts", "--help"], { encoding: "utf-8" });
    expect(helpRes.stdout).toContain("crossfoot timber");
  });

  test("RT98-12 & RT98-19: Pillar 79 Deal-Room single-typo cascade dedup (TIMBERLANDS_REV -> HARVEST_REV & WOOD_PRODUCTS_REV -> WOOD_SHIP_REV)", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "WY_SingleTypo",
          rows: [
            ["Weyerhaeuser Co. — Timberland REIT ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Timberlands Revenue", 2999], // Single typo (should be 2000)! Breaks REV_MIX AND HARVEST_REV!
            ["Wood Products Revenue", 3000],
            ["Total Revenue", 5000],
            ["Total Harvest Volume (million tons)", 40.0],
            ["Stumpage Realization ($/ton)", 50.0], // 40M * $50 = $2,000M
          ],
        },
      ]),
      "wy_typo.xlsx",
    );
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    const p = dr.pillars.find((x) => x.id === "TIMBER_FORESTRY_REITS")!;
    expect(p.score).toBe(75); // 1 distinct root-cause break (NOT 50!)
    const flags = dr.redFlags.filter((f) => f.pillar === "TIMBER_FORESTRY_REITS");
    expect(flags.filter((f) => f.priority === "CRITICAL").length).toBe(1);
    expect(flags.filter((f) => f.priority === "HIGH").length).toBe(1);
  });

  test("RT98-13: LEGACY.PERCENTOF direct bool/text rejection, LEGACY.EXPAND arg4 error propagation & trailing empty=0, LEGACY.SINGLE 2D rejection, LEGACY.REGEX*/ASC/JIS strict bool/matrix rejection", () => {
    const grid: Record<string, number | string | null> = {
      A1: 1, B1: 2,
      A2: 3, B2: 4,
    };
    const ctx = {
      currentSheet: "Model",
      getCellValue: (_s: string, col: number, row: number) => {
        const key = `${String.fromCharCode(64 + col)}${row}`;
        return { status: "OK" as const, value: grid[key] ?? null };
      },
    };
    expect(evaluateFormula("=LEGACY.PERCENTOF(TRUE,100)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.PERCENTOF("abc",100)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.EXPAND(1,1,1,1/0)", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula("=LEGACY.EXPAND(A1:A1,2,2,)", ctx).matrix).toEqual([[1, 0], [0, 0]]);
    expect(evaluateFormula("=LEGACY.SINGLE(A1:B2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.SINGLE(A1:A2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" }); // Missing currentRow!
    expect(evaluateFormula('=LEGACY.REGEXTEST(TRUE,"TRUE")', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.REGEXEXTRACT(TRUE,"T")', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.REGEXREPLACE(TRUE,"T","F")', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.ASC(A1:B2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.JIS(A1:B2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });
});
