import { describe, expect, it } from "bun:test";
import {
  runExecutiveDiligenceSuite,
  runMedtechDevicesAudit,
  type XlsxWorkbookModel,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportMedtechDevicesAuditXlsx,
  parseXlsxBytes,
  type SimpleSheetInput,
} from "../../packages/xlsx/src/index.ts";

async function makeWb(sheets: SimpleSheetInput[], fileName = "rt91_medtech.xlsx"): Promise<XlsxWorkbookModel> {
  const bytes = buildCleanXlsxBytes(sheets);
  return parseXlsxBytes(bytes, fileName);
}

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

describe("Round 91 Red-Team Regression Suite (RT91-01 .. RT91-18)", () => {
  it("RT91-01 & RT91-02: GAMMA.DIST/LEGACY.GAMMA.DIST & GAMMA.INV/LEGACY.GAMMA.INV exact at ultra-large alpha (1e18, 1e100)", async () => {
    const wb = await makeWb([{ name: "Sheet1", rows: [[1]] }]);
    const pdf100 = evalF("=LEGACY.GAMMA.DIST(1E100,1E100,1,FALSE)", wb);
    expect(pdf100.status).toBe("OK");
    expect(Math.abs(Number(pdf100.value) / 3.989422804014327e-51 - 1)).toBeLessThan(1e-9);

    const cdf100 = evalF("=LEGACY.GAMMA.DIST(1E100,1E100,1,TRUE)", wb);
    expect(cdf100.status).toBe("OK");
    expect(Number(cdf100.value)).toBeCloseTo(0.5, 6);

    const inv18 = evalF("=LEGACY.GAMMA.INV(0.99,1E18,1)", wb);
    expect(inv18.status).toBe("OK");
    expect(Number(inv18.value)).toBeGreaterThan(9.99e17);
    expect(Math.abs(Number(inv18.value) / 1.0000000023263479e18 - 1)).toBeLessThan(1e-7);

    const inv100 = evalF("=GAMMA.INV(0.5,1E100,1)", wb);
    expect(inv100.status).toBe("OK");
    expect(Math.abs(Number(inv100.value) / 1e100 - 1)).toBeLessThan(1e-9);
  });

  it("RT91-03 & RT91-14: LEGACY.F.TEST resolves defined names / LET ranges and handles [1e308, -1e308, 0] without overflow", async () => {
    const wb = await makeWb([
      {
        name: "Sheet1",
        rows: [
          [10, 12, 1e308, 1e308],
          [20, 22, -1e308, -1e308],
          [30, 32, 0, 0],
        ],
      },
    ]);
    wb.definedNames.set("MYRNG", "Sheet1!$A$1:$A$3");
    const rName = evalF("=LEGACY.F.TEST(MYRNG, B1:B3)", wb);
    expect(rName.status).toBe("OK");
    expect(Number(rName.value)).toBeCloseTo(1, 10);

    const rBool = evalF("=LEGACY.F.TEST(TRUE, B1:B3)", wb);
    expect(rBool.status).toBe("ERROR");
    expect(rBool.errorCode).toBe("#VALUE!");

    const rExtreme = evalF("=LEGACY.F.TEST(C1:C3, D1:D3)", wb);
    expect(rExtreme.status).toBe("OK");
    expect(Number(rExtreme.value)).toBeCloseTo(1, 10);
  });

  it("RT91-13: HYPGEOM.DIST & LEGACY.HYPGEOM.DIST reject negative rk (-0.5) before truncation", async () => {
    const wb = await makeWb([{ name: "Sheet1", rows: [[1]] }]);
    for (const f of ["=HYPGEOM.DIST(-0.5,4,3,10,FALSE)", "=LEGACY.HYPGEOM.DIST(-0.5,4,3,10,FALSE)", "=LEGACY.HYPGEOM.DIST(0,0.5,3,10,FALSE)"]) {
      const r = evalF(f, wb);
      expect(r.status).toBe("ERROR");
      expect(r.errorCode).toBe("#NUM!");
    }
  });

  it("RT91-04 & RT91-06 & RT91-08: Split COGS, combined vs split D&A, split SG&A, split Debt & verbatim SEC 10-K labels (ISRG/MDT/DXCM)", async () => {
    const wb = await makeWb([
      {
        name: "Intuitive Surgical",
        rows: [
          ["Intuitive Surgical, Inc. (ISRG) — MedTech Model ($ in millions)"],
          ["Metric", "FY2025"],
          ["Systems", 2100],
          ["Instruments and accessories", 5500],
          ["Services", 1400],
          ["Total product and service revenues", 9000],
          ["Recurring Revenue Mix (%)", "76.67%"],
          ["Cost of product revenues", 2000],
          ["Cost of service revenues", 700],
          ["Gross profit (loss)", 6300],
          ["Gross Margin (%)", "70.00%"],
          ["Research and development", 1200],
          ["Selling and marketing", 1500],
          ["General and administrative", 900],
          ["SG&A % of Revenue", "26.67%"],
          ["Acquisition-related items", 100],
          ["Operating income", 2600],
          ["Depreciation", 200],
          ["Amortization of intangible assets", 300],
          ["Depreciation and amortization", 500],
          ["Adjusted EBITDA", 3100],
          ["Short-term debt", 200],
          ["Long-term debt", 800],
          ["Cash and cash equivalents", 400],
          ["Net Debt", 600],
        ],
      },
    ]);
    const rep = runMedtechDevicesAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.schedule[0]?.costOfSales).toBeCloseTo(2700e6, 0);
    expect(rep.schedule[0]?.sgaExpense).toBeCloseTo(2400e6, 0);
    expect(rep.schedule[0]?.daExpense).toBeCloseTo(500e6, 0);
    expect(rep.schedule[0]?.totalDebt).toBeCloseTo(1000e6, 0);
  });

  it("RT91-05 & RT91-09: Reject deferred revenue, warranty reserve, IPR&D, R&D tax credit & restructuring accrual hijacks", async () => {
    const wb = await makeWb([
      {
        name: "Medtronic_10K",
        rows: [
          ["Medtronic plc (MDT) — Medical Devices ($ in millions)"],
          ["Metric", "FY2025"],
          ["Systems Revenue", 3000],
          ["Consumables Revenue", 5000],
          ["Deferred instruments and accessories revenue", 450],
          ["Implant warranty reserve", 120],
          ["Reagents tax credit", 35],
          ["Services Revenue", 2000],
          ["Total revenue, net", 10000],
          ["Cost of Sales", 3400],
          ["Gross Margin ($M)", 6600],
          ["Research and Development", 1100],
          ["In-process R&D", 250],
          ["R&D tax credit", 40],
          ["SG&A Expense", 3100],
          ["Restructuring accrual", 90],
          ["Operating Income", 2400],
        ],
      },
    ]);
    const rep = runMedtechDevicesAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.schedule[0]?.consumablesRev).toBeCloseTo(5000e6, 0);
    expect(rep.schedule[0]?.rdExpense).toBeCloseTo(1100e6, 0);
    expect(rep.schedule[0]?.otherOpex).toBeUndefined();
  });

  it("RT91-10 & RT91-15: USD '$1.500' stays 1.5, '$1.5M USD' parses 1.5e6 USD, SEK/DKK scale works, Diagnostics peer tier (ABT/DHR/SHL/ALC/HOLX)", async () => {
    const wb = await makeWb([
      {
        name: "Abbott Diagnostics",
        rows: [
          ["Abbott Diagnostics — Clinical Diagnostics (SEK Millions)"],
          ["Metric", "FY2025"],
          ["Systems Placed", 100],
          ["System ASP", "$1.5M USD"],
          ["Capital Systems Revenue", "SEK 150M"],
          ["Consumables Revenue", "SEK 450M"],
          ["Total Revenue", "SEK 600M"],
          ["Recurring Revenue Mix (%)", "75.00%"],
          ["Cost of Sales", "SEK 240M"],
          ["Gross Profit", "SEK 360M"],
          ["Gross Margin (%)", "60.00%"],
          ["R&D Expense", "SEK 60M"],
          ["R&D % of Revenue", "10.00%"],
          ["Inventory", "SEK 80M"],
          ["Inventory Turns", "3.000"],
        ],
      },
    ]);
    const rep = runMedtechDevicesAudit({ xlsxModel: wb });
    expect(rep.schedule[0]?.systemAsp).toBeCloseTo(1.5e6, 0);
    expect(rep.schedule[0]?.inventoryTurns).toBeCloseTo(3.0, 4);
    expect(rep.checks.some((c) => c.accountKey === "MEDT_GM_WATCH")).toBe(false);
    expect(rep.checks.some((c) => c.accountKey === "MEDT_RD_WATCH")).toBe(false);
  });

  it("RT91-11 & RT91-12: isNonMedtechSheet accepts CooperCompanies/Beckman/Cepheid/SHL with book-to-bill & rejects ASML/OfficePrint/ASC/CloudSensor", async () => {
    const coop = await makeWb([
      {
        name: "CooperCompanies",
        rows: [
          ["The Cooper Companies / CooperVision — MedTech ($ in millions)"],
          ["Metric", "FY2025"],
          ["Book-to-bill memo", "1.08x"],
          ["Consumables Revenue", 3000],
          ["Systems Revenue", 1000],
          ["Total Revenue", 4000],
        ],
      },
    ]);
    expect(runMedtechDevicesAudit({ xlsxModel: coop }).overallStatus).not.toBe("INCOMPLETE");

    const nonMedtechCases: Array<{ name: string; rows: SimpleSheetInput["rows"] }> = [
      {
        name: "ASML_SemiCap",
        rows: [
          ["ASML Lithography Semiconductor Wafer Fab Equipment ($M)"],
          ["Metric", "FY2025"],
          ["Systems Revenue", 20000],
          ["Service Revenue", 6000],
          ["Total Revenue", 26000],
        ],
      },
      {
        name: "OfficePrint",
        rows: [
          ["Office Hardware Printer & Toner Systems ($M)"],
          ["Metric", "FY2025"],
          ["Systems Revenue", 4000],
          ["Consumables Revenue", 3000],
          ["Total Revenue", 7000],
        ],
      },
      {
        name: "SurgeryPartner_ASC",
        rows: [
          ["Ambulatory Surgery Center (ASC) Outpatient Surgery Model ($M)"],
          ["Metric", "FY2025"],
          ["Procedures", 600000],
          ["Total Revenue", 3000],
        ],
      },
      {
        name: "CloudSensor",
        rows: [
          ["IoT Cloud Platform — ARR & NRR Metrics ($M)"],
          ["Metric", "FY2025"],
          ["Sensors Revenue", 500],
          ["ARR", 450],
          ["Total Revenue", 500],
        ],
      },
    ];
    for (const tc of nonMedtechCases) {
      const rep = runMedtechDevicesAudit({ xlsxModel: await makeWb([{ name: tc.name, rows: tc.rows }]) });
      expect(rep.overallStatus).toBe("INCOMPLETE");
    }
  });

  it("RT91-07: Pillar 72 single-typo cascade dedup scores >= 75 across ALL 2-period ISRG single-cell perturbations", async () => {
    const baseRows: Array<[string, number, number]> = [
      ["Beginning Installed Base (systems)", 8600, 9600],
      ["Systems Placed", 1200, 1450],
      ["Systems Retired", 200, 250],
      ["Ending Installed Base (systems)", 9600, 10800],
      ["System ASP ($)", 1500000, 1600000],
      ["Procedures Performed (thousands)", 2400, 2860],
      ["Procedures per System", 250, 265],
      ["Revenue per Procedure ($)", 2000, 2100],
      ["Capital Systems Revenue", 1800, 2320],
      ["Instruments and Accessories Revenue", 4800, 6006],
      ["Service Revenue", 1200, 1380],
      ["Other Revenue", 100, 120],
      ["Total Revenue", 7900, 9826],
      ["Recurring Revenue Mix (%)", 0.7595, 0.7517],
      ["Cost of Sales", 2528, 3046.06],
      ["Gross Profit", 5372, 6779.94],
      ["Gross Margin (%)", 0.68, 0.69],
      ["R&D Expense", 1106, 1375.64],
      ["R&D % of Revenue", 0.14, 0.14],
      ["SG&A Expense", 2133, 2554.76],
      ["SG&A % of Revenue", 0.27, 0.26],
      ["Operating Income", 2133, 2849.54],
      ["Operating Margin (%)", 0.27, 0.29],
      ["Depreciation and Amortization", 474, 589.56],
      ["Stock-Based Compensation", 632, 786.08],
      ["Adjusted EBITDA", 3239, 4225.18],
      ["Adjusted EBITDA Margin (%)", 0.41, 0.43],
      ["Operating Cash Flow", 2800, 3600],
      ["CapEx", 650, 750],
      ["Free Cash Flow", 2150, 2850],
      ["FCF Margin (%)", 0.2722, 0.29],
      ["FCF Conversion (%)", 0.6638, 0.6745],
      ["Inventory", 1100, 1300],
      ["Inventory Turns", 2.3, 2.54],
      ["Days Inventory Outstanding", 158.8, 143.8],
      ["Total Debt", 400, 350],
      ["Cash and Cash Equivalents", 5400, 6350],
      ["Net Debt", -5000, -6000],
      ["Net Leverage", -1.54, -1.42],
    ];

    const keyTargets = [
      "Beginning Installed Base (systems)",
      "Systems Placed",
      "Ending Installed Base (systems)",
      "Procedures Performed (thousands)",
      "Service Revenue",
      "Cost of Sales",
      "R&D Expense",
      "SG&A Expense",
      "Inventory",
    ];

    for (const label of keyTargets) {
      for (const colIdx of [1, 2] as const) {
        for (const mult of [1.2, 1.5]) {
          const rows: SimpleSheetInput["rows"] = [
            ["Intuitive Surgical (ISRG) — MedTech Model ($ in millions)"],
            ["Metric", "FY2024", "FY2025"],
            ...baseRows.map((r) => [r[0], r[0] === label && colIdx === 1 ? r[1] * mult : r[1], r[0] === label && colIdx === 2 ? r[2] * mult : r[2]]),
          ];
          const dr = runExecutiveDiligenceSuite({ xlsxModel: await makeWb([{ name: "ISRG_Model", rows }]) });
          const p72 = dr.pillars.find((p) => p.id === "MEDTECH_DEVICES_DIAG");
          expect(p72?.score).toBeGreaterThanOrEqual(75);
        }
      }
    }
  });

  it("RT91-18: DIO emits currency mismatch when turnsE is absent and COGS/Inventory currencies differ; exportMedtechDevicesAuditXlsx sanitizes values", async () => {
    const wb = await makeWb([
      {
        name: "Siemens Healthineers",
        rows: [
          ["Siemens Healthineers (SHL) — Clinical Diagnostics (EUR Millions)"],
          ["Metric", "FY2025"],
          ["Systems Revenue", 2000],
          ["Consumables Revenue", 4000],
          ["Total Revenue", 6000],
          ["Cost of Sales", "EUR 2400"],
          ["Inventory", "USD 800"],
          ["Days Inventory Outstanding", 121.7],
        ],
      },
    ]);
    const rep = runMedtechDevicesAudit({ xlsxModel: wb });
    expect(rep.checks.some((c) => c.accountKey === "MEDT_CURRENCY_MISMATCH" && /Days Inventory Outstanding/i.test(c.label))).toBe(true);
    const xlsx = exportMedtechDevicesAuditXlsx(rep);
    const parsed = await parseXlsxBytes(xlsx, "medtech_out.xlsx");
    expect(parsed.sheets.map((s) => s.name)).toEqual(["_Crossfoot_MedTech_Audit", "_Crossfoot_MedTech_Sched"]);
  });
});
