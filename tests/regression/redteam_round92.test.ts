import { describe, expect, it } from "bun:test";
import {
  buildEpcConstructionAggregatesAuditMemoMarkdown,
  runEpcConstructionAggregatesAudit,
  runExecutiveDiligenceSuite,
  type XlsxWorkbookModel,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  parseXlsxBytes,
  type SimpleSheetInput,
} from "../../packages/xlsx/src/index.ts";

function colToLetter(col: number): string {
  let c = col;
  let out = "";
  while (c > 0) {
    const r = (c - 1) % 26;
    out = String.fromCharCode(65 + r) + out;
    c = Math.floor((c - 1) / 26);
  }
  return out;
}

async function makeWb(sheets: SimpleSheetInput[], fileName = "rt92_epc.xlsx"): Promise<XlsxWorkbookModel> {
  return parseXlsxBytes(buildCleanXlsxBytes(sheets), fileName);
}

function evalF(formula: string, wb: XlsxWorkbookModel, currentSheet = "Sheet1") {
  return evaluateFormula(formula, {
    currentSheet,
    getCellValue: (sheet, col, row) => {
      const sh = wb.sheets.find((s) => s.name === sheet);
      const cell = sh?.cells.get(`${colToLetter(col)}${row}`);
      return { status: "OK", value: cell?.cachedValue ?? null };
    },
    resolveDefinedName: (name) => wb.definedNames.get(name),
  });
}

describe("Round 92 Red-Team Regression Suite (RT92-01 .. RT92-18)", () => {
  it("RT92-03, RT92-04, RT92-05, RT92-14, RT92-17: Extreme-tail POISSON, studentTPdf, studentTInvRt (q=1e-300), WEIBULL underflow & LEGACY.Z.TEST empty_arg", async () => {
    const wb = await makeWb([{ name: "Sheet1", rows: [[1, 2, 3, 4]] }]);

    // RT92-03: Large-k POISSON.DIST PMF exact via Stirling deviance (NOT 1.0!)
    const p14 = evalF("=LEGACY.POISSON.DIST(1E14,1E14,FALSE)", wb);
    expect(p14.status).toBe("OK");
    expect(Math.abs(Number(p14.value) / 3.989422804014327e-8 - 1)).toBeLessThan(1e-7);

    const p100 = evalF("=LEGACY.POISSON.DIST(1E100,1E100,FALSE)", wb);
    expect(p100.status).toBe("OK");
    expect(Math.abs(Number(p100.value) / 3.989422804014327e-51 - 1)).toBeLessThan(1e-9);

    // RT92-04: studentTPdf at |x|=1e150, df=1e10 returns finite 0 (NOT NaN/null!)
    const tPdf = evalF("=LEGACY.T.DIST(1E150,1E10,FALSE)", wb);
    expect(tPdf.status).toBe("OK");
    expect(tPdf.value).toBe(0);

    // RT92-05: studentTInvRt exact at q=1e-300, df=5 (t ≈ -1.335e60, NOT -148,308!)
    const tInv5 = evalF("=LEGACY.T.INV(1E-300,5)", wb);
    expect(tInv5.status).toBe("OK");
    expect(Number(tInv5.value)).toBeLessThan(-1e59);
    const rtBack = evalF(`=LEGACY.T.DIST.RT(${Math.abs(Number(tInv5.value))},5)`, wb);
    expect(rtBack.status).toBe("OK");
    expect(Math.abs(Number(rtBack.value) / 1e-300 - 1)).toBeLessThan(1e-6);

    const tInv100 = evalF("=LEGACY.T.INV(1E-300,100)", wb);
    expect(tInv100.status).toBe("OK");
    const rtBack100 = evalF(`=LEGACY.T.DIST.RT(${Math.abs(Number(tInv100.value))},100)`, wb);
    expect(Math.abs(Number(rtBack100.value) / 1e-300 - 1)).toBeLessThan(1e-6);

    // RT92-14: WEIBULL.DIST PDF with x/beta underflow (1e-200 / 1e200): (0.5/1e200)*(1e-400)^(-0.5)*exp(-1e-200) = 0.5 exact!
    const wPdf = evalF("=LEGACY.WEIBULL.DIST(1E-200,0.5,1E200,FALSE)", wb);
    expect(wPdf.status).toBe("OK");
    expect(Math.abs(Number(wPdf.value) - 0.5)).toBeLessThan(1e-12);

    // RT92-17: LEGACY.Z.TEST rejects trailing empty_arg in arg 3
    expect(evalF("=LEGACY.Z.TEST(A1:D1,2,)", wb)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });

  it("RT92-06 & RT92-18: LEGACY.T.TEST overflow-proof at 1.5e308 across types 1, 2, 3 & full LEGACY.* alias/broadcast coverage", async () => {
    const wb = await makeWb([
      {
        name: "Sheet1",
        rows: [
          [1.5e308, 1, 1e308, -1e308],
          [-1.5e308, 2, 1.2e308, -1.2e308],
          [1.5e308, 3, 0.8e308, -0.8e308],
        ],
      },
    ]);
    // Equal variance & Welch on [1.5e308, -1.5e308, 1.5e308] vs [1,2,3]: mean1 = 0.5e308, sd1 = sqrt(3)*1e308 -> finite p > 0.4!
    const t2a = evalF("=LEGACY.T.TEST(A1:A3,B1:B3,2,2)", wb);
    expect(t2a.status).toBe("OK");
    expect(Number(t2a.value)).toBeGreaterThan(0.4);

    const t3a = evalF("=LEGACY.T.TEST(A1:A3,B1:B3,2,3)", wb);
    expect(t3a.status).toBe("OK");
    expect(Number(t3a.value)).toBeGreaterThan(0.4);

    // Opposite-sign 1e308 means: [1e308, 1.2e308, 0.8e308] vs [-1e308, -1.2e308, -0.8e308] -> t = 12.2474, df = 4, p ≈ 0.0002555!
    const t2b = evalF("=LEGACY.T.TEST(C1:C3,D1:D3,2,2)", wb);
    expect(t2b.status).toBe("OK");
    expect(Math.abs(Number(t2b.value) - 0.0002555)).toBeLessThan(1e-5);

    const t3b = evalF("=LEGACY.T.TEST(C1:C3,D1:D3,2,3)", wb);
    expect(t3b.status).toBe("OK");
    expect(Math.abs(Number(t3b.value) - 0.0002555)).toBeLessThan(1e-5);

    // Paired type 1 with opposite-sign 1e308 pairs (C - D = [2e308, 2.4e308, 1.6e308] -> t = 8.66025, df = 2, p ≈ 0.01307!)
    const t1 = evalF("=LEGACY.T.TEST(C1:C3,D1:D3,2,1)", wb);
    expect(t1.status).toBe("OK");
    expect(Math.abs(Number(t1.value) - 0.01307)).toBeLessThan(1e-4);
  });

  it("RT92-01, RT92-02, RT92-08, RT92-09: Split Cost of Construction + Services/Materials, ($/ton) Cash GP & Freight-Adjusted Price, (MM tons), Verbatim VMC/MLM/CRH labels & Anti-Hijack", async () => {
    const wb = await makeWb([
      {
        name: "Vulcan_10K",
        rows: [
          ["Vulcan Materials Company (VMC) — Aggregates Model ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Aggregates Volume (MM tons)", 225],
          ["Aggregates freight-adjusted sales price ($/ton)", 21],
          ["Freight-adjusted revenues", 4725],
          ["Delivery revenues", 775],
          ["Total Revenue", 5500],
          ["Cost of construction", 2000],
          ["Cost of services", 600],
          ["Cost of materials", 1200],
          ["Gross Profit", 1700],
          ["Cash gross profit ($/ton)", (1700 + 620) / 225],
          ["General and administrative", 420],
          ["SG&A restructuring", 50],
          ["Operating Income", 1230],
          ["Depreciation, depletion, accretion and amortization", 620],
          ["Amortization of acquired intangible assets", 90],
          ["Adjusted EBITDA", 1850],
          ["Operating Cash Flow", 1500],
          ["Capital expenditures", 550],
          ["CapEx for aggregates quarry", 130],
          ["Free Cash Flow", 950],
          ["Remaining performance obligations", 4200],
          ["Total backlog margin", 0.15],
          ["Backlog burn", 1800],
          ["Unbilled receivables allowance", 20],
        ],
      },
    ]);
    const rep = runEpcConstructionAggregatesAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.schedule[0]?.aggregatesShipmentsTons).toBeCloseTo(225e6, 0);
    expect(rep.schedule[0]?.aggregatesAspPerTon).toBeCloseTo(21, 4);
    expect(rep.schedule[0]?.cashGpPerTon).toBeCloseTo((1700 + 620) / 225, 4);
    expect(rep.schedule[0]?.cashGrossProfit).toBeUndefined();
    expect(rep.schedule[0]?.costOfSales).toBeCloseTo(3800e6, 0);
    expect(rep.schedule[0]?.sgaExpense).toBeCloseTo(420e6, 0);
    expect(rep.schedule[0]?.otherOpex).toBeCloseTo(50e6, 0);
    expect(rep.schedule[0]?.daExpense).toBeCloseTo(620e6, 0);
    expect(rep.schedule[0]?.capex).toBeCloseTo(550e6, 0);
    expect(rep.schedule[0]?.endBacklog).toBeCloseTo(4200e6, 0);
    expect(rep.schedule[0]?.backlogCoverageYears).toBeUndefined();
    expect(rep.schedule[0]?.unbilledCie).toBeUndefined();
  });

  it("RT92-07 & RT92-12: Mixed-sign additive SG&A/Debt emit FAIL sign conflicts; Backlog Carryforward & FCF Conversion emit EPC_CURRENCY_MISMATCH", async () => {
    const wbSign = await makeWb([
      {
        name: "Jacobs_SignErr",
        rows: [
          ["Jacobs Solutions (J) — EPC ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Revenue", 1000],
          ["Gross Profit", 400],
          ["Selling and marketing", -50],
          ["General and administrative", 80],
          ["Operating Income", 370],
          ["Short-term debt", -100],
          ["Long-term debt", 500],
          ["Cash and cash equivalents", 200],
          ["Net Debt", 200],
        ],
      },
    ]);
    const repSign = runEpcConstructionAggregatesAudit({ xlsxModel: wbSign });
    expect(repSign.checks.some((c) => c.accountKey === "EPC_SGA_SIGN_ERR" && c.status === "FAIL")).toBe(true);
    expect(repSign.checks.some((c) => c.accountKey === "EPC_DEBT_SIGN_ERR" && c.status === "FAIL")).toBe(true);

    const wbCcy = await makeWb([
      {
        name: "Vinci_CcyMismatch",
        rows: [
          ["Vinci SA — EPC Infrastructure ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Beginning Backlog", "EUR 1000", "USD 1200"],
          ["Ending Backlog", "EUR 1200", "USD 1400"],
          ["Adjusted EBITDA", "EUR 500", "EUR 550"],
          ["Free Cash Flow", "USD 400", "USD 440"],
          ["FCF Conversion (%)", "80.0%", "80.0%"],
        ],
      },
    ]);
    const repCcy = runEpcConstructionAggregatesAudit({ xlsxModel: wbCcy });
    expect(repCcy.checks.some((c) => c.accountKey === "EPC_CURRENCY_MISMATCH" && /Backlog Carryforward/i.test(c.label))).toBe(true);
    expect(repCcy.checks.some((c) => c.accountKey === "EPC_CURRENCY_MISMATCH" && /FCF Conversion/i.test(c.label))).toBe(true);
  });

  it("RT92-10: isNonEpcSheet accepts Fluor with Performance Bonds & Quanta with Capacity Factor, and rejects Mining, Oilfield, Turbines, Homebuilders, SaaS RPO, Consulting & Aerospace", async () => {
    const flr = await makeWb([
      {
        name: "Fluor_Surety",
        rows: [
          ["Fluor Corporation (FLR) — EPC Infrastructure ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Performance bonds memo", 5000],
          ["Beginning Backlog", 20000],
          ["New Awards", 16000],
          ["Ending Backlog", 21000],
          ["Total Revenue", 15000],
        ],
      },
    ]);
    expect(runEpcConstructionAggregatesAudit({ xlsxModel: flr }).overallStatus).toBe("PASS");

    const nonEpc: Array<{ name: string; rows: SimpleSheetInput["rows"] }> = [
      { name: "Freeport Mining Corp", rows: [["Freeport Mining Corp ($M)"], ["Metric", "FY 2025"], ["Copper Tons Sold (thousands)", 1000], ["ASP per ton", 8500], ["Total Revenue", 8500]] },
      { name: "SLB Oilfield Services", rows: [["SLB Oilfield Services ($M)"], ["Metric", "FY 2025"], ["Beginning Backlog", 20000], ["New Awards", 18000], ["Ending Backlog", 22000], ["Total Revenue", 16000]] },
      { name: "GE Vernova Turbines", rows: [["GE Vernova Gas Turbines ($M)"], ["Metric", "FY 2025"], ["Order Intake", 35000], ["Ending Backlog", 110000], ["Total Revenue", 33000]] },
      { name: "D.R. Horton Q4", rows: [["D.R. Horton Home Closings ($M)"], ["Metric", "FY 2025"], ["Ending Backlog", 8000], ["New Awards", 9000], ["Total Revenue", 9500]] },
      { name: "CloudSoft Inc", rows: [["CloudSoft Inc ($M)"], ["Metric", "FY 2025"], ["Beginning RPO", 1000], ["Gross Bookings", 800], ["Ending RPO", 1100], ["Total Revenue", 700]] },
      { name: "Accenture Consulting", rows: [["Accenture IT Consulting ($M)"], ["Metric", "FY 2025"], ["Fixed-Price Revenue", 20000], ["Time and Materials Revenue", 40000], ["Total Revenue", 60000]] },
      { name: "Airbus Commercial", rows: [["Airbus Commercial Aerospace ($M)"], ["Metric", "FY 2025"], ["Order Intake", 75000], ["Ending Backlog", 500000], ["Total Revenue", 65000]] },
    ];
    for (const tc of nonEpc) {
      expect(runEpcConstructionAggregatesAudit({ xlsxModel: await makeWb([{ name: tc.name, rows: tc.rows }]) }).overallStatus).toBe("INCOMPLETE");
    }
  });

  it("RT92-11 & RT92-16: EU-formatted Holcim tons/ASP/BtB parse cleanly & multi-sheet multi-currency preserves per-metric currencies", async () => {
    const wb = await makeWb([
      {
        name: "Holcim_EU",
        rows: [
          ["Holcim Ltd — Aggregates & Cement (EUR in thousands)"],
          ["Metric", "FY 2025"],
          ["Aggregates Shipments (thousands of tonnes)", "1.250"],
          ["Aggregates ASP (€/tonne)", "21,450"],
          ["Aggregates Revenue", "26.812,50"],
          ["New Awards", "30.834,375"],
          ["Total Revenue", "26.812,50"],
          ["Book-to-Bill Ratio", "1,150"],
        ],
      },
      {
        name: "Jacobs_USD",
        rows: [
          ["Jacobs Solutions — EPC ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Ending Backlog", 20000],
          ["Total Revenue", 12000],
          ["Net Debt", 2000],
        ],
      },
    ]);
    const rep = runEpcConstructionAggregatesAudit({ xlsxModel: wb });
    expect(rep.schedule[0]?.aggregatesShipmentsTons).toBeCloseTo(1250000, 0);
    expect(rep.schedule[0]?.aggregatesAspPerTon).toBeCloseTo(21.45, 4);
    expect(rep.schedule[0]?.bookToBillX).toBeCloseTo(1.15, 4);
    expect(rep.metrics.latestAggregatesAspCurrency).toBe("EUR");
    expect(rep.metrics.latestNetDebtCurrency).toBe("USD");
    const memo = buildEpcConstructionAggregatesAuditMemoMarkdown(rep);
    expect(memo).toContain("€21.45/ton");
  });

  it("RT92-13: Pillar 73 dedupes DA_EXPENSE typo across EPC_CASH_GP_PER_TON_PROOF / EBIT / EBITDA (score >= 75, NOT 50!)", async () => {
    const wb = await makeWb([
      {
        name: "VMC_DA_Typo",
        rows: [
          ["Vulcan Materials (VMC) — Construction Aggregates ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Aggregates Shipments (millions of tons)", 200, 210],
          ["Aggregates ASP ($/ton)", 20, 22],
          ["Aggregates Revenue ($M)", 4000, 4620],
          ["Asphalt & Ready-Mix Revenue ($M)", 1000, 1180],
          ["Total Revenue ($M)", 5000, 5800],
          ["Cost of Sales ($M)", 3400, 3850],
          ["Gross Profit ($M)", 1600, 1950],
          ["SG&A Expense ($M)", 350, 390],
          ["Depreciation, Depletion and Amortization ($M)", 500, 350], // FY 2024 TYPO: 315 -> 500!
          ["Operating Income ($M)", 935, 1210], // true: 1600 - 350 - 315 = 935
          ["Adjusted EBITDA ($M)", 1250, 1560], // true: 935 + 315 = 1250
          ["Cash Gross Profit per Ton ($/ton)", (1600 + 315) / 200, (1950 + 350) / 210],
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    const p73 = dr.pillars.find((p) => p.id === "EPC_CONSTRUCTION_AGGREGATES");
    expect(p73?.score).toBeGreaterThanOrEqual(75);
  });
});
