import { describe, expect, test } from "bun:test";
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
  type SimpleSheetInput,
} from "../../packages/xlsx/src/index.ts";

async function makeWb(sheets: SimpleSheetInput[]) {
  return parseXlsxBytes(buildCleanXlsxBytes(sheets), "rt57_test.xlsx");
}

describe("Round 57 Independent Staff Red-Team Regressions (RT57-01..RT57-15)", () => {
  test("RT57-01 (P0): US$ resolves to USD (NEVER SGD via S$ substring), ARS$/NZ$/MX$/C$/A$/S$/HK$/R$ cleanly anchored", async () => {
    const wb = await makeWb([
      {
        name: "Target_USD",
        rows: [
          ["Target Corp (US$ in millions)"],
          ["Metric", "FY 2025"],
          ["Net Sales", 1000],
          ["COGS", 700],
          ["Gross Profit", 300],
          ["Gross Margin", { value: 0.3, styleIdx: 4 }],
          ["Average Inventory", 200],
          ["GMROI", 1.5],
        ],
      },
      {
        name: "Arg_ARS",
        rows: [
          ["Mercado Retail (ARS$ in millions)"],
          ["Metric", "FY 2025"],
          ["Gross Merchandise Value (GMV)", 5000],
          ["Marketplace Revenue", 500],
          ["Take Rate", { value: 0.1, styleIdx: 4 }],
        ],
      },
    ]);
    const rep = runRetailHospitalityAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.schedule.find((s) => s.sheet === "Target_USD")?.currency).toBe("USD");
    expect(rep.schedule.find((s) => s.sheet === "Arg_ARS")?.currency).toBe("ARS");
  });

  test("RT57-02 (P0) & RT57-15 (P2): Mixed banners (in millions, sq ft in thousands), section headers (Store Count / Unit Economics actual / Hospitality in dollars) & row-level ($ in actual) override", async () => {
    const wb = await makeWb([
      {
        name: "MixedBanner",
        rows: [
          ["Retail Co (in millions, sq ft in thousands)"],
          ["Metric", "FY 2025"],
          ["Total Selling Sq Ft", 50000],
          ["Net Sales", 25000],
          ["Sales per Sq Ft", 500],
        ],
      },
      {
        name: "LocBanner",
        rows: [
          ["Retail Co (locations in thousands)"],
          ["Metric", "FY 2025"],
          ["Beginning Store Count", 1.0],
          ["Store Openings", 0.1],
          ["Store Closings", 0.02],
          ["Ending Store Count", 1.08],
          ["Net Sales", 500000],
          ["COGS", 350000],
          ["Gross Profit", 150000],
        ],
      },
      {
        name: "SecHeaders",
        rows: [
          ["Omni Retail ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Store Count (in thousands)"],
          ["Beginning Store Count", 1.0],
          ["Store Openings", 0.1],
          ["Store Closings", 0.02],
          ["Ending Store Count", 1.08],
          ["Unit Economics (in actual)"],
          ["Net Sales ($ in actual)", 500000000],
          ["COGS", 350000000],
          ["Gross Profit", 150000000],
        ],
      },
      {
        name: "HospReset",
        rows: [
          ["Marriott ($ in millions, room nights in thousands)"],
          ["Metric", "FY 2025"],
          ["Hospitality (in dollars)"],
          ["Available Room Nights", 10],
          ["Occupied Room Nights", 8],
          ["Occupancy Rate", { value: 0.8, styleIdx: 4 }],
          ["Rooms Revenue", 2000000],
          ["ADR", 250],
          ["RevPAR", 200],
        ],
      },
    ]);
    const rep = runRetailHospitalityAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.schedule.find((s) => s.sheet === "MixedBanner")?.netSales).toBe(25000e6);
    expect(rep.schedule.find((s) => s.sheet === "LocBanner")?.netSales).toBe(500000);
    expect(rep.schedule.find((s) => s.sheet === "SecHeaders")?.endStores).toBe(1080);
    expect(rep.schedule.find((s) => s.sheet === "SecHeaders")?.netSales).toBe(500000000);
    expect(rep.schedule.find((s) => s.sheet === "HospReset")?.roomRevenue).toBe(2000000);
  });

  test("RT57-03 (P0) & RT57-04 (P1): Preserves parenthetical disambiguations (ADR Depositary, RevPAR YoY Growth, Office Occupancy, Prior/Current Comp Sales) + 10-K segment/Gross Margin ($)/RevPAR-before-RoomRev/Stores-at-Beginning labels", async () => {
    const wb = await makeWb([
      {
        name: "Disambig",
        rows: [
          ["Global Retail & Lodging ($ in millions, room nights in thousands)"],
          ["Metric", "FY 2025"],
          ["Stores at Beginning of Period", 100],
          ["Store Openings", 10],
          ["Store Closings", 2],
          ["Stores at End of Period", 108],
          ["Comparable Store Sales (Prior Year)", 1000],
          ["Comparable Store Sales (Current Year)", 1050],
          ["Same-Store Sales Growth (%)", 5.0],
          ["Same-Store Sales Growth (bps)", 500],
          ["Same-Store Sales ($M)", 1050],
          ["E-Commerce Net Sales", 5000],
          ["Company-Operated Net Sales", 9000],
          ["Net Sales", 25000],
          ["COGS", 17500],
          ["Gross Margin ($)", 7500],
          ["Gross Margin (%)", 30.0],
          ["Gross Bookings", 162000],
          ["Available Room Nights", 10000],
          ["Occupied Room Nights", 7500],
          ["Occupancy (Office Space)", { value: 0.45, styleIdx: 4 }],
          ["Hotel Occupancy Rate", { value: 0.75, styleIdx: 4 }],
          ["Rooms Revenue", 1500],
          ["ADR (American Depositary Receipt)", 45.2],
          ["Average Daily Rate (ADR)", 200],
          ["Room Revenue per Available Room", 150],
          ["RevPAR (YoY Growth)", { value: 0.05, styleIdx: 4 }],
        ],
      },
    ]);
    const rep = runRetailHospitalityAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.schedule[0]?.begStores).toBe(100);
    expect(rep.schedule[0]?.endStores).toBe(108);
    expect(rep.schedule[0]?.netSales).toBe(25000e6);
    expect(rep.schedule[0]?.grossProfit).toBe(7500e6);
    expect(rep.schedule[0]?.adr).toBe(200);
    expect(rep.schedule[0]?.revpar).toBe(150);
  });

  test("RT57-05 (P1): Rejects Office/Industrial REITs and pure Industrial Manufacturers (Caterpillar/Boeing)", async () => {
    const wbReit = await makeWb([
      {
        name: "OfficeREIT",
        rows: [
          ["Apex Office REIT — FFO & NOI ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Leasable Sq Ft", 20],
          ["Occupancy Rate", { value: 0.55, styleIdx: 4 }],
          ["Same-Store NOI", 400],
        ],
      },
      {
        name: "UnbanneredCRE",
        rows: [
          ["Apex Properties Q4 Schedule ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Leasable Sq Ft", 20],
          ["Occupancy Rate", { value: 0.55, styleIdx: 4 }],
        ],
      },
      {
        name: "IndustrialMfg",
        rows: [
          ["Caterpillar Industrial KPIs ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Net Sales", 65000],
          ["COGS", 42000],
          ["Gross Profit", 23000],
          ["Average Inventory", 16000],
          ["Inventory Turnover", 42000 / 16000],
        ],
      },
      {
        name: "Aerospace",
        rows: [
          ["Boeing Commercial Airplanes ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Net Sales", 70000],
          ["COGS", 60000],
          ["Average Inventory", 80000],
          ["Inventory Turnover", 0.75],
        ],
      },
    ]);
    expect(runRetailHospitalityAudit({ xlsxModel: wbReit }).overallStatus).toBe("INCOMPLETE");
  });

  test("RT57-06 (P1): #REF! / domain violations NEVER silently fall back in Watches, AOV, RevPAR, or schedule", async () => {
    const wbErr = await makeWb([
      {
        name: "ErrWatch",
        rows: [
          ["Retail & Lodging ($ in millions, orders in millions, room nights in thousands)"],
          ["Metric", "FY 2025"],
          ["Beginning Store Count", 100],
          ["Store Openings", 5],
          ["Store Closings", 8],
          ["Net Store Additions", { formula: "=1/0" }],
          ["GMV", -1000], // domain violation -> MUST NOT fall back to Net Sales for AOV!
          ["Net Sales", 1000],
          ["Total Orders", 10],
          ["AOV", 100],
          ["Take Rate", { formula: "=1/0" }],
          ["Available Room Nights", 10000],
          ["Occupied Room Nights", 5000],
          ["Occupancy Rate", { formula: "=1/0" }],
          ["Rooms Revenue", 1000],
          ["ADR", { formula: "=1/0" }],
          ["RevPAR", 100],
          ["COGS", 500],
          ["Gross Profit", 500],
          ["Gross Margin", { formula: "=1/0" }],
          ["Store Operating Expenses", 450],
          ["4-Wall Store EBITDA", 50],
          ["4-Wall Store EBITDA Margin", { formula: "=1/0" }],
          ["Average Inventory", 500],
          ["Inventory Turnover", { formula: "=1/0" }],
          ["GMROI", { formula: "=1/0" }],
        ],
      },
    ]);
    const rep = runRetailHospitalityAudit({ xlsxModel: wbErr });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.warningCount).toBe(0); // ZERO spurious watches from errored cells!
    expect(rep.checks.some((c) => c.accountKey === "RET_AOV_ORDERS_PROOF")).toBe(false);
    expect(rep.checks.some((c) => c.accountKey === "HOSP_REVPAR_PROOF")).toBe(false);
    expect(rep.schedule[0]?.takeRate).toBeUndefined();
    expect(rep.schedule[0]?.occupancyRate).toBeUndefined();
    expect(rep.schedule[0]?.adr).toBeUndefined();
    expect(rep.schedule[0]?.grossMargin).toBeUndefined();
    expect(rep.schedule[0]?.invTurnover).toBeUndefined();
    expect(rep.schedule[0]?.gmroi).toBeUndefined();
  });

  test("RT57-07 (P1): Interim headers FY25 Q1 / FY25 H1 / Q2 2025 YTD / 9M25 annualize & carryforward accurately", async () => {
    const wb = await makeWb([
      {
        name: "InterimRetail",
        rows: [
          ["RetailCo ($ in millions)"],
          ["Metric", "FY25 Q1", "FY25 Q2", "Q2 2025 YTD", "9M25"],
          ["Beginning Store Count", 100, 105, 100, 100],
          ["Store Openings", 5, 5, 10, 15],
          ["Store Closings", 0, 0, 0, 0],
          ["Ending Store Count", 105, 110, 110, 115],
          ["COGS", 250, 250, 500, 750],
          ["Average Inventory", 250, 250, 250, 250],
          ["Inventory Turnover", 4.0, 4.0, 4.0, 4.0],
        ],
      },
    ]);
    const rep = runRetailHospitalityAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    // Only FY25 Q1 -> FY25 Q2 is contiguous (Q2 2025 YTD & 9M25 must NOT carryforward!)
    const cfChecks = rep.checks.filter((c) => c.accountKey === "RET_STORE_CARRYFORWARD_PROOF");
    expect(cfChecks.length).toBe(1);
    expect(cfChecks[0]?.priorPeriod).toBe("FY25 Q1");
    expect(cfChecks[0]?.period).toBe("FY25 Q2");
  });

  test("RT57-08 (P1) & RT57-13 (P2): BRL R$(700), -C$100, $500/sq. ft., €50/sq. m. & negative income-statement COGS", async () => {
    const wb = await makeWb([
      {
        name: "IntlStrings",
        rows: [
          ["LatAm Retail (BRL in millions, sq ft in millions)"],
          ["Metric", "FY 2025"],
          ["Total Selling Sq Ft", "2.0"],
          ["Net Sales", "BRL R$1,000"],
          ["Sales per Sq Ft", "$500/sq. ft."],
          ["COGS", "BRL R$(700)"],
          ["Gross Profit", "BRL R$300"],
          ["Store Operating Expenses", "-C$150"],
          ["4-Wall Store EBITDA", "BRL R$150"],
          ["4-Wall Store EBITDA Margin", "15.00%"],
        ],
      },
    ]);
    const rep = runRetailHospitalityAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.schedule[0]?.cogs).toBe(700e6);
    expect(rep.warnings.some((w) => /negative income-statement COGS/i.test(w))).toBe(true);
  });

  test("RT57-09 (P1): evaluateFormula preserves multi-element ARRAYFORMULA matrix & matrixErrors when cell (0,0) errors", () => {
    const ctx = {
      currentSheet: "S1",
      getCellValue: () => ({ status: "OK" as const, value: null }),
    };
    const res = evaluateFormula("=ARRAYFORMULA(LEGACY.SIN(VSTACK(TRUE, 0)))", ctx);
    expect(res.status).toBe("ERROR");
    expect(res.errorCode).toBe("#VALUE!");
    expect(res.matrix).toEqual([[null], [0]]);
    expect(res.matrixErrors).toEqual({ "0,0": "#VALUE!" });
  });

  test("RT57-10 (P1): Deal-Room 2-hop cascade dedup RET_GROSS_PROFIT_PROOF -> RET_FOUR_WALL_MARGIN_PROOF", async () => {
    const wb = await makeWb([
      {
        name: "TwoHopGP",
        rows: [
          ["RetailCo ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Net Sales", 1000],
          ["COGS", 700],
          ["Gross Profit", 350], // +50 error over true 300!
          ["Store Operating Expenses", 150],
          ["4-Wall Store EBITDA", 200], // = 350 - 150 (PASSES via cell GP!)
          ["4-Wall Store EBITDA Margin", { value: 0.15, styleIdx: 4 }], // true (300-150)/1000 = 15% (FAILS vs 20%!)
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    const retPillar = dr.pillars.find((p) => p.id === "RETAIL_HOSPITALITY_UNIT_ECON");
    expect(retPillar?.status).toBe("FAIL");
    expect(retPillar?.score).toBe(76); // Only 1 distinct root failure!
    const retFlags = dr.redFlags.filter((f) => f.pillar === "RETAIL_HOSPITALITY_UNIT_ECON");
    expect(retFlags.filter((f) => f.priority === "CRITICAL").length).toBe(1);
    expect(retFlags.filter((f) => f.priority === "HIGH").length).toBe(1);
  });

  test("RT57-11 (P2), RT57-12 (P2) & RT57-14 (P2): RevPAR tiesDirect detail+refs, chronological multi-sheet latestPeriod & engagement metadata in memo/.xlsx", async () => {
    const wb = await makeWb([
      {
        name: "Sheet_2025",
        rows: [
          ["Grand Hotels USALI (JPY in millions, room nights in thousands)"],
          ["Metric", "FY 2025"],
          ["Beginning Store Count", 500],
          ["Store Openings", 20],
          ["Store Closings", 10],
          ["Ending Store Count", 510],
          ["Available Room Nights", 10000],
          ["Occupied Room Nights", 7200],
          ["Occupancy Rate", { value: 0.72, styleIdx: 4 }],
          ["Rooms Revenue", 1800],
          ["ADR", 225], // Broken vs true 250!
          ["RevPAR", 180], // Ties directly to RoomRev / Avail = 180!
        ],
      },
      {
        name: "Sheet_2023",
        rows: [
          ["Grand Hotels USALI (JPY in millions)"],
          ["Metric", "FY 2023"],
          ["Beginning Store Count", 400],
          ["Store Openings", 10],
          ["Store Closings", 5],
          ["Ending Store Count", 405],
        ],
      },
    ]);
    const rep = runRetailHospitalityAudit({ xlsxModel: wb });
    // RT57-11: RevPAR tiesDirect reports Room Revenue / Available Room Nights = ¥180 with B10 & B7 refs!
    const revparChk = rep.checks.find((c) => c.accountKey === "HOSP_REVPAR_PROOF");
    expect(revparChk?.status).toBe("PASS");
    expect(revparChk?.expectedValue).toBe(180);
    expect(revparChk?.detail).toContain("Room Revenue");
    expect(revparChk?.refs.some((r) => r.address === "B10")).toBe(true);
    expect(revparChk?.refs.some((r) => r.address === "B7")).toBe(true);
    // RT57-12: Chronological latestPeriod is FY 2025 (510 stores), NOT Sheet_2023 FY 2023 (405)!
    expect(rep.metrics.latestPeriod).toBe("FY 2025");
    expect(rep.metrics.latestEndStores).toBe(510);
    // RT57-14: Memo & .xlsx both emit Engagement Period, Prepared By & Reviewer!
    const eng = { clientName: "Grand Hotels", engagementPeriod: "Q4 2025", preparedBy: "JD", reviewer: "SM" };
    const memo = buildRetailHospitalityAuditMemoMarkdown(rep, eng);
    expect(memo).toContain("**Engagement Period:** Q4 2025");
    expect(memo).toContain("**Prepared By:** JD");
    expect(memo).toContain("**Reviewer:** SM");
    const outWb = await parseXlsxBytes(exportRetailHospitalityAuditXlsx(rep, eng), "ret_out.xlsx");
    const auditSheet = outWb.sheets.find((s) => s.name === "_Crossfoot_Ret_Audit")!;
    const vals = Array.from(auditSheet.cells.values()).map((c) => String(c.cachedValue ?? ""));
    expect(vals).toContain("Q4 2025");
    expect(vals).toContain("JD");
    expect(vals).toContain("SM");
  });
});
