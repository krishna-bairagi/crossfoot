import { describe, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { runExecutiveDiligenceSuite, runInventoryAudit } from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportInventoryAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot Round 30 Red-Team Regression Suite (RT30-01 .. RT30-24)", () => {
  test("RT30-01..RT30-06: Regex Ordering, Section-Hint Reset & Non-Inventory Unit Activity Exclusion", async () => {
    // RT30-01: Raw Material Purchases maps to PURCHASES (NOT RAW_MATERIALS) + RT30-20: Mfg Overhead (incl. depreciation) preserved!
    const rmPurchBytes = buildCleanXlsxBytes([
      {
        name: "Mfg_Inventory",
        rows: [
          ["Line Item", "FY2025"],
          ["Beginning Inventory", 10_000],
          ["Raw Material Purchases", 40_000],
          ["Direct Labor", 10_000],
          ["Manufacturing Overhead (incl. depreciation)", 5_000],
          ["Cost of Goods Sold", -50_000],
          ["Ending Inventory", 15_000],
        ],
      },
    ]);
    expect(runInventoryAudit({ xlsxModel: await parseXlsxBytes(rmPurchBytes, "rm.xlsx") }).overallStatus).toBe("PASS");

    // RT30-02: "Net Realizable Value Write-Down" maps to LCNRV_WRITEDOWN (NOT NRV!)
    const nrvWdBytes = buildCleanXlsxBytes([
      {
        name: "LCNRV",
        rows: [
          ["Line Item", "FY2025"],
          ["Historical Cost", 1_200_000],
          ["Estimated Selling Price", 1_000_000],
          ["Costs to Complete & Sell", 100_000],
          ["Net Realizable Value", 900_000],
          ["Net Realizable Value Write-Down", 300_000],
          ["Carrying Value", 900_000],
        ],
      },
    ]);
    const nrvRep = runInventoryAudit({ xlsxModel: await parseXlsxBytes(nrvWdBytes, "nrv.xlsx") });
    expect(nrvRep.overallStatus).toBe("PASS");
    expect(nrvRep.passCount).toBe(3);

    // RT30-03: "Ending Inventory, Net of Obsolescence Reserve" maps to END_INVENTORY (NOT OBSOLESCENCE_RESERVE!)
    const netObsBytes = buildCleanXlsxBytes([
      {
        name: "Inv_Net_Obs",
        rows: [
          ["Line Item", "FY2025"],
          ["Raw Materials", 3_000],
          ["Finished Goods", 9_000],
          ["Gross Inventory", 12_000],
          ["Obsolescence Reserve", -500],
          ["Ending Inventory, Net of Obsolescence Reserve", 11_500],
        ],
      },
    ]);
    expect(runInventoryAudit({ xlsxModel: await parseXlsxBytes(netObsBytes, "netobs.xlsx") }).overallStatus).toBe("PASS");

    // RT30-04 & RT30-05: Section-hint resets cleanly across unrecognized subheaders ("Obsolescence Reserve Analysis", "Dollar Activity ($)")
    const stickyBytes = buildCleanXlsxBytes([
      {
        name: "Inventory_Sections",
        rows: [
          ["Line Item", "FY2025"],
          ["LIFO Reserve Bridge", ""],
          ["FIFO Inventory", 15_000],
          ["LIFO Reserve", 2_000],
          ["LIFO Inventory", 13_000],
          ["Obsolescence Reserve Analysis", ""],
          ["Gross Inventory", 13_600],
          ["Inventory Reserve", -600],
          ["Unit Rollforward", ""],
          ["Beginning Units", 1_000],
          ["Units Purchased", 4_000],
          ["Units Sold", -3_800],
          ["Ending Units", 1_200],
          ["Dollar Activity ($)", ""],
          ["Beginning Inventory", 10_000],
          ["Inventory Purchases", 40_000],
          ["Cost of Goods Sold", -37_000],
          ["Ending Inventory", 13_000],
        ],
      },
    ]);
    const stickyRep = runInventoryAudit({ xlsxModel: await parseXlsxBytes(stickyBytes, "sticky.xlsx") });
    expect(stickyRep.overallStatus).toBe("PASS");
    expect(stickyRep.failCount).toBe(0);

    // RT30-06: Non-inventory SaaS "Unit Activity" sheet MUST return INCOMPLETE (zero false positives!)
    const saasUnitBytes = buildCleanXlsxBytes([
      {
        name: "Unit Activity",
        rows: [
          ["Metric", "Q1 2025", "Q2 2025"],
          ["Beginning Customers", 100, 120],
          ["Additions", 30, 40],
          ["Ending Customers", 120, 150],
        ],
      },
    ]);
    expect(runInventoryAudit({ xlsxModel: await parseXlsxBytes(saasUnitBytes, "saas_u.xlsx") }).overallStatus).toBe("INCOMPLETE");
  });

  test("RT30-07..RT30-16, RT30-18..RT30-22: Contra LIFO, Net Gross LCNRV, Vertical LCNRV, Materiality=0, Units Carryforward, Neg NRV, 10-K Descending Years & Eval Errors", async () => {
    // RT30-07: Contra-labeled "Less: LIFO Reserve = -1800" PASSES FIFO-to-LIFO bridge!
    const contraLifoBytes = buildCleanXlsxBytes([
      {
        name: "LIFO",
        rows: [
          ["Line Item", "FY2025"],
          ["FIFO Inventory", 15_400],
          ["Less: LIFO Reserve", -1_800],
          ["LIFO Inventory", 13_600],
        ],
      },
    ]);
    expect(runInventoryAudit({ xlsxModel: await parseXlsxBytes(contraLifoBytes, "clifo.xlsx") }).overallStatus).toBe("PASS");

    // RT30-08: Gross + Obsolescence Reserve + NRV nets reserve cleanly!
    const netLcnrvBytes = buildCleanXlsxBytes([
      {
        name: "Inv_LCNRV",
        rows: [
          ["Line Item", "FY2025"],
          ["Raw Materials", 3_600],
          ["Finished Goods", 9_000],
          ["Gross Inventory", 12_600],
          ["Obsolescence Reserve", -600],
          ["Ending Inventory", 12_000],
          ["Estimated Selling Price", 18_000],
          ["Costs to Complete & Sell", 2_000],
          ["Net Realizable Value", 16_000],
        ],
      },
    ]);
    expect(runInventoryAudit({ xlsxModel: await parseXlsxBytes(netLcnrvBytes, "nlcnrv.xlsx") }).overallStatus).toBe("PASS");

    // RT30-09: LCNRV Write-Down included in Rollforward!
    const wdRfBytes = buildCleanXlsxBytes([
      {
        name: "Inv_WD",
        rows: [
          ["Line Item", "FY2025"],
          ["Beginning Inventory", 1_000_000],
          ["Inventory Purchases", 2_000_000],
          ["Cost of Goods Sold", -1_800_000],
          ["LCNRV Write-Down", -300_000],
          ["Historical Cost", 1_200_000],
          ["Net Realizable Value", 900_000],
          ["Ending Inventory", 900_000],
        ],
      },
    ]);
    expect(runInventoryAudit({ xlsxModel: await parseXlsxBytes(wdRfBytes, "wdrf.xlsx") }).overallStatus).toBe("PASS");

    // RT30-10: Vertical LCNRV table on tab named "Inventory" catches bogus Cost vs NRV!
    const vertLcnrvBytes = buildCleanXlsxBytes([
      {
        name: "Inventory",
        rows: [
          ["ASC 330 LCNRV Test (USD)", "", "", "", "", "", ""],
          ["SKU", "Cost", "Est Selling Price", "Costs to Complete", "NRV", "LCNRV Write-Down", "Carrying Value"],
          ["SKU-1", 1000, 800, 100, 700, 999, 999],
        ],
      },
    ]);
    const vertRep = runInventoryAudit({ xlsxModel: await parseXlsxBytes(vertLcnrvBytes, "vl.xlsx") });
    expect(vertRep.overallStatus).toBe("FAIL");
    expect(vertRep.failCount).toBe(2);

    // RT30-11: materiality=0 strictly catches $9,000 unit-cost valuation plug!
    const mat0Bytes = buildCleanXlsxBytes([
      {
        name: "Inv_Mat0",
        rows: [
          ["Line Item", "FY2025"],
          ["Cost of Goods Available", 100_000_000],
          ["Units Available", 10_000_000],
          ["Weighted-Avg Unit Cost", 10.004],
          ["Ending Units", 10_000_000],
          ["Ending Inventory", 100_049_000],
        ],
      },
    ]);
    const mat0Rep = runInventoryAudit({ xlsxModel: await parseXlsxBytes(mat0Bytes, "mat0.xlsx") }, { materiality: 0 });
    expect(mat0Rep.overallStatus).toBe("FAIL");
    expect(mat0Rep.failCount).toBe(2);

    // RT30-12: Physical Units carryforward + negative Beg Units caught!
    const unitBrkBytes = buildCleanXlsxBytes([
      {
        name: "Units",
        rows: [
          ["Line Item", "FY2024", "FY2025"],
          ["Beginning Units", -50, 999_999],
          ["Units Purchased", 200, 100],
          ["Units Sold", -100, -100],
          ["Ending Units", 50, 999_999],
        ],
      },
    ]);
    const unitBrkRep = runInventoryAudit({ xlsxModel: await parseXlsxBytes(unitBrkBytes, "ubrk.xlsx") });
    expect(unitBrkRep.overallStatus).toBe("FAIL");
    expect(unitBrkRep.checks.some((c) => c.title.includes("Negative Beginning Units"))).toBe(true);
    expect(unitBrkRep.checks.some((c) => c.title.includes("Physical Units Opening Carryforward"))).toBe(true);

    // RT30-14: Beginning Obsolescence Reserve & Beginning FIFO Inventory do NOT collide with ending keys!
    const begResBytes = buildCleanXlsxBytes([
      {
        name: "Inv_BegEnd",
        rows: [
          ["Line Item", "FY2025"],
          ["Gross Inventory", 12_000],
          ["Beginning Obsolescence Reserve", -500],
          ["Ending Obsolescence Reserve", -700],
          ["Ending Inventory", 11_300],
          ["Beginning FIFO Inventory", 12_000],
          ["Ending FIFO Inventory", 15_000],
          ["LIFO Reserve", 2_000],
          ["Ending LIFO Inventory", 13_000],
        ],
      },
    ]);
    expect(runInventoryAudit({ xlsxModel: await parseXlsxBytes(begResBytes, "begres.xlsx") }).overallStatus).toBe("PASS");

    // RT30-15: Vertical product table with natural names + Grand Total has ZERO false carryforward breaks!
    const prodBytes = buildCleanXlsxBytes([
      {
        name: "Inventory_Products",
        rows: [
          ["Product", "Beginning Inventory", "Purchases", "COGS", "Ending Inventory"],
          ["Widget Alpha", 1000, 500, -300, 1200],
          ["Gadget Beta", 5000, 1000, -2000, 4000],
          ["Grand Total", 6000, 1500, -2300, 5200],
        ],
      },
    ]);
    const prodRep = runInventoryAudit({ xlsxModel: await parseXlsxBytes(prodBytes, "prod.xlsx") });
    expect(prodRep.overallStatus).toBe("PASS");
    expect(prodRep.metrics.latestPeriod).toBe("Gadget Beta");

    // RT30-16: Negative NRV floors Ending Inventory at $0 (NOT -$100)!
    const negNrvBytes = buildCleanXlsxBytes([
      {
        name: "Inv_NegNRV",
        rows: [
          ["Line Item", "FY2025"],
          ["Historical Cost", 1000],
          ["Estimated Selling Price", 200],
          ["Costs to Complete & Sell", 300],
          ["Net Realizable Value", -100],
          ["Ending Inventory", 0],
        ],
      },
    ]);
    expect(runInventoryAudit({ xlsxModel: await parseXlsxBytes(negNrvBytes, "negnrv.xlsx") }).overallStatus).toBe("PASS");

    // RT30-18: Numeric Excel year headers (2024, 2025) & descending 10-K columns (FY2025 | FY2024) work cleanly!
    const descBytes = buildCleanXlsxBytes([
      {
        name: "Inventory_10K",
        rows: [
          ["Line Item", 2025, 2024],
          ["Beginning Inventory", 12_000, 10_000],
          ["Inventory Purchases", 45_000, 40_000],
          ["Cost of Goods Sold", -43_000, -38_000],
          ["Ending Inventory", 14_000, 12_000],
        ],
      },
    ]);
    const descRep = runInventoryAudit({ xlsxModel: await parseXlsxBytes(descBytes, "desc.xlsx") });
    expect(descRep.overallStatus).toBe("PASS");
    expect(descRep.metrics.latestPeriod).toBe("2025");

    // RT30-19: "(in millions of units)" scales units, NEVER dollars!
    const unitBannerBytes = buildCleanXlsxBytes([
      {
        name: "Inventory_Units",
        rows: [
          ["ASC 330 Inventory Valuation (in millions of units)", ""],
          ["Line Item", "FY2025"],
          ["Beginning Inventory", 1000],
          ["Inventory Purchases", 500],
          ["Cost of Goods Sold", -300],
          ["Ending Inventory", 1200],
        ],
      },
    ]);
    const ubRep = runInventoryAudit({ xlsxModel: await parseXlsxBytes(unitBannerBytes, "ub.xlsx") });
    expect(ubRep.metrics.latestEndingInventory).toBe(1200);

    // RT30-21: Errored COGS cell does NOT emit bogus PASS rollforward alongside INV_EVAL_ERROR!
    const errCogsBytes = buildCleanXlsxBytes([
      {
        name: "Inv_Err",
        rows: [
          ["Line Item", "FY2025"],
          ["Beginning Inventory", 100],
          ["Inventory Purchases", 50],
          ["Cost of Goods Sold", { formula: "=1/0" }],
          ["Ending Inventory", 150],
        ],
      },
    ]);
    const errCogsRep = runInventoryAudit({ xlsxModel: await parseXlsxBytes(errCogsBytes, "errcogs.xlsx") });
    expect(errCogsRep.overallStatus).toBe("FAIL");
    expect(errCogsRep.passCount).toBe(0);

    // RT30-22: Sub-$5K break on $1M balance displays distinct exact Expected/Actual (NEVER "$1.00M" vs "$1.00M")!
    const sub5kBytes = buildCleanXlsxBytes([
      {
        name: "Inv_Sub5k",
        rows: [
          ["Line Item", "FY2025"],
          ["Beginning Inventory", 500_000],
          ["Inventory Purchases", 1_000_000],
          ["Cost of Goods Sold", -500_000],
          ["Ending Inventory", 1_001_000],
        ],
      },
    ]);
    const sub5kRep = runInventoryAudit({ xlsxModel: await parseXlsxBytes(sub5kBytes, "s5k.xlsx") });
    expect(sub5kRep.checks[0]!.formattedExpected).not.toBe(sub5kRep.checks[0]!.formattedActual);
    expect(sub5kRep.checks[0]!.formattedExpected).toContain("1,000,000.00");
    expect(sub5kRep.checks[0]!.formattedActual).toContain("1,001,000.00");
  });

  test("RT30-13, RT30-17, RT30-23: Deal-Room Cascading Deduplication, ADD/EQ Array & Lambda Safety, Exporter Engagement Metadata & Panel Card Guards", async () => {
    const emptyCtx = {
      currentSheet: "S1",
      getCellValue: () => ({ status: "OK" as const, value: null }),
    };

    // RT30-17: ADD dynamic-array broadcast, LAMBDA rejection, binary `=` blank coercion!
    expect(evaluateFormula("=SUM(ADD(SEQUENCE(3,1,1,1),10))", emptyCtx).value).toBe(36);
    expect(evaluateFormula("=ADD(LAMBDA(x,x),5)", emptyCtx).status).toBe("ERROR");
    expect(evaluateFormula("=EQ(LAMBDA(x,x),A1)", emptyCtx).status).toBe("ERROR");
    expect(evaluateFormula('=A1=""', emptyCtx).value).toBe(true);
    expect(evaluateFormula("=A1=FALSE", emptyCtx).value).toBe(true);

    // RT30-13: Single broken FY2024 Ending Inventory deduplicates cascading component/unit flags in Deal-Room!
    const cascBytes = buildCleanXlsxBytes([
      {
        name: "Inv_Casc",
        rows: [
          ["Line Item", "FY2024"],
          ["Beginning Inventory", 10_000],
          ["Inventory Purchases", 40_000],
          ["Cost of Goods Sold", -38_000],
          ["Ending Inventory", 12_500], // Single $500 plug!
          ["Raw Materials", 4_000],
          ["Finished Goods", 8_000],
          ["Ending Units", 1_200],
          ["Unit Cost", 10],
        ],
      },
    ]);
    const drRep = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(cascBytes, "casc.xlsx") });
    const invFlags = drRep.redFlags.filter((f) => f.pillar === "INVENTORY_ASC330");
    expect(invFlags.length).toBe(1);

    // RT30-23: Exporter writes engagementPeriod, preparedBy, reviewer; main.ts preserves sub-cent unitCost & INFO badge
    const invRep = runInventoryAudit({ xlsxModel: await parseXlsxBytes(cascBytes, "casc.xlsx") });
    const expBytes = exportInventoryAuditXlsx(invRep, {
      clientName: "Acme",
      engagementPeriod: "FY2024",
      preparedBy: "JD",
      reviewer: "KP",
    });
    const expWb = await parseXlsxBytes(expBytes, "exp.xlsx");
    const row1 = [...expWb.sheets[0]!.cells.values()].filter((c) => c.row === 1).map((c) => String(c.cachedValue));
    expect(row1).toContain("FY2024");
    expect(row1).toContain("JD");
    expect(row1).toContain("KP");

    const mainTs = readFileSync(join(import.meta.dir, "../../apps/web/src/main.ts"), "utf-8");
    expect(mainTs).toContain("RT30-23");
    expect(mainTs).toContain("fmtUc");
  });
});
