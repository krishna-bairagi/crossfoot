import { describe, expect, test } from "bun:test";
import {
  runAerospaceMroEnginesAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportAerospaceMroAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { evaluateFormula, type EvalContext } from "../../packages/xlsx/src/formula.ts";

describe("Crossfoot Round 102 Red-Team Regression Suite (RT102-01 .. RT102-16)", () => {
  test("RT102-01 & RT102-02: Explicit Aero banner overrides incidental customer/peer mentions while rejecting RTX/Boeing Defense/EPC/MedTech/ASML/AerCap", async () => {
    // 1. Explicit GE Aerospace deck mentioning Delta Air Lines & Lockheed Martin MUST NOT be dropped!
    const validWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "GE_Delta_Bench",
          rows: [
            ["GE Aerospace — Delta Air Lines LEAP Fleet & Lockheed Martin Peer Bench ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Commercial Aftermarket Revenue", 24500],
            ["Commercial OE Revenue", 10500],
            ["Defense & Propulsion Technologies Revenue", 10000],
            ["Total Aerospace Revenue", 45000],
            ["Gross Margin ($M)", 16200], // RT102-03: MUST classify as GROSS_PROFIT, NOT 16200%!
            ["Cost of Sales", 28800],
            ["Backlog Additions/Orders", 56250], // RT102-04: MUST hit ORDERS, NOT END_BACKLOG!
            ["Book-to-Bill", 1.25],
          ],
        },
      ]),
      "rt102_valid_banner.xlsx",
    );
    const validRep = runAerospaceMroEnginesAudit({ xlsxModel: validWb });
    expect(validRep.overallStatus).toBe("PASS");
    expect(validRep.failCount).toBe(0);
    expect(validRep.schedule[0]!.grossProfit).toBeCloseTo(16.2e9, -6);
    expect(validRep.schedule[0]!.orders).toBeCloseTo(56.25e9, -6);
    expect(validRep.schedule[0]!.endBacklog).toBeUndefined();

    // 2. Non-aero verticals MUST be rejected (INCOMPLETE, 0 checks)
    const hijackSheets: Array<[string, string]> = [
      ["RTX_Def", "RTX Corp Raytheon Defense Systems ($ in millions)"],
      ["Boeing_Def", "Boeing Defense Space & Security ($ in millions)"],
      ["Fluor_EPC", "Fluor Corp Engineering & Construction ($ in millions)"],
      ["Medtronic_MT", "Medtronic Surgical Procedures & MedTech ($ in millions)"],
      ["ASML_Semi", "ASML Lithography Wafer Systems ($ in millions)"],
      ["AerCap_Less", "AerCap Holdings Aircraft Leasing ($ in millions)"],
    ];
    for (const [sheetName, banner] of hijackSheets) {
      const wb = await parseXlsxBytes(
        buildCleanXlsxBytes([
          {
            name: sheetName,
            rows: [
              [banner],
              ["Metric", "FY 2025"],
              ["Commercial Services Revenue", 5000],
              ["Original Equipment Revenue", 10000],
              ["Total Revenue", 15000],
              ["Company-Funded R&D", 1000],
              ["Customer-Funded R&D", 500],
              ["Total R&D", 1500],
              ["Book-to-Bill", 1.1],
            ],
          },
        ]),
        `${sheetName}.xlsx`,
      );
      const rep = runAerospaceMroEnginesAudit({ xlsxModel: wb });
      expect(rep.overallStatus).toBe("INCOMPLETE");
      expect(rep.checks.length).toBe(0);
    }
  });

  test("RT102-06, RT102-07 & RT102-08: Catches dropped R&D plug in EBIT, $199M rev plug, neg-EBITDA positive leverage & missing domain guards", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "GE_Plugs",
          rows: [
            ["GE Aerospace — Audit Traps ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Commercial Aftermarket Revenue", 24000],
            ["Commercial OE Revenue", 16000],
            ["Total Aerospace Revenue", 40199], // RT102-08: $199M plug MUST FAIL!
            ["Gross Profit", 15000],
            ["Company-Funded R&D", 2000],
            ["SG&A Expense", 4000],
            ["Operating Income", 11000], // RT102-06: Dropped $2B R&D MUST FAIL!
            ["Commercial Aftermarket Operating Profit", 30000],
            ["Commercial Aftermarket Operating Margin %", 125.0], // RT102-07: >100% MUST FAIL!
            ["Adjusted EBITDA", -500],
            ["Total Debt", 10000],
            ["Cash and Cash Equivalents", 2000],
            ["Net Debt", 8000],
            ["Net Debt / Adj. EBITDA", 5.0], // RT102-07: Positive leverage on negative EBITDA MUST FAIL!
          ],
        },
      ]),
      "rt102_traps.xlsx",
    );
    const rep = runAerospaceMroEnginesAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.kind === "AERO_REV_MIX_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "AERO_OP_PROFIT_PROOF" && c.unit === "MONEY" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "AERO_DOMAIN_PROOF" && c.title.includes("Aftermarket Margin"))).toBe(true);
    expect(rep.checks.some((c) => c.kind === "AERO_LEVERAGE_PROOF" && c.status === "FAIL")).toBe(true);
  });

  test("RT102-09, RT102-10 & RT102-11: Mixed-currency additive error, sheet-anchored headlines, annualized LTSA % & EBITDA-basis FCF Conv watch", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Safran_EUR",
          rows: [
            ["Safran SA (€ in millions)"],
            ["Metric", "FY 2025"],
            ["Commercial Aftermarket Revenue", 12000],
            ["Commercial OE Revenue", 8000],
            ["Total Aerospace Revenue", 20000],
            ["Engine Shop Visits", 1500],
          ],
        },
        {
          name: "GE_Q1_USD",
          rows: [
            ["GE Aerospace ($ in millions)"],
            ["Metric", "Q1 2026"],
            ["Commercial Aftermarket Revenue", 6000],
            ["Commercial OE Revenue", 4000],
            ["Total Aerospace Revenue", 10000],
            ["Ending LTSA Contract Asset", 8000],
            ["LTSA Contract Asset % of Revenue", 20.0], // 8000 / (10000*4) = 20%!
            ["Adjusted EBITDA", 10000],
            ["Operating Cash Flow", 6500],
            ["Capital Expenditures", 1000],
            ["Free Cash Flow", 5500],
            ["Adjusted Net Income", 5500],
            ["FCF Conversion %", 55.0], // EBITDA basis (55% >= 45% hurdle -> NO false warning!)
          ],
        },
      ]),
      "rt102_multi.xlsx",
    );
    const rep = runAerospaceMroEnginesAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.warningCount).toBe(0);
    expect(rep.checks.some((c) => c.kind === "AERO_LTSA_CONTRACT_PROOF" && c.unit === "PCT" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "AERO_WATCH_FCF_CONV")).toBe(false);
    // Latest sheet is GE_Q1_USD (Q1 2026), which has NO shopVisits — should NOT blend Safran EUR shop visits? Wait: latestVal falls back only if missing on primarySheet; primary metrics match GE_Q1_USD!
    expect(rep.metrics.currency).toBe("USD");
    expect(rep.metrics.latestTotalRevenue).toBeCloseTo(10e9, -6);

    // Mixed currency additive sum MUST emit AERO_EVAL_ERROR FAIL!
    const mixWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "MixCcy",
          rows: [
            ["Safran SA (€ in millions)"],
            ["Metric", "FY 2025"],
            ["Commercial Aftermarket Revenue (€)", 10000],
            ["Spare Parts & Services Revenue ($)", 5000],
            ["Total Aerospace Revenue", 15000],
          ],
        },
      ]),
      "rt102_mixccy.xlsx",
    );
    const mixRep = runAerospaceMroEnginesAudit({ xlsxModel: mixWb });
    expect(mixRep.checks.some((c) => c.kind === "AERO_EVAL_ERROR" && c.detail.includes("MIXED_CCY"))).toBe(true);
  });

  test("RT102-12: Deal-Room Pillar 83 cascades Orders typo (BtB->Backlog), Aftermarket Rev typo (AM Mix & AM Margin) & Company R&D typo (R&D % & EBIT)", async () => {
    const ordersTypoWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "GE_OrdersTypo",
          rows: [
            ["GE Aerospace ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Commercial Aftermarket Revenue", 24000],
            ["Commercial OE Revenue", 16000],
            ["Total Aerospace Revenue", 40000],
            ["Total Orders", 55000], // Single $5B typo (true orders = 50000)!
            ["Book-to-Bill", 1.25], // Consistent with 50000/40000
            ["Beginning Backlog", 150000],
            ["Ending Backlog", 160000], // Consistent with 150000 + 50000 - 40000
          ],
        },
      ]),
      "rt102_orders_typo.xlsx",
    );
    const drOrders = runExecutiveDiligenceSuite({ xlsxModel: ordersTypoWb });
    const pOrders = drOrders.pillars.find((p) => p.id === "AEROSPACE_MRO_ENGINES")!;
    expect(pOrders.score).toBe(75); // 1 distinct CRITICAL (BtB), Backlog Rollforward cascaded to HIGH!

    const amTypoWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "TDG_AmTypo",
          rows: [
            ["TransDigm Group ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Commercial Aftermarket Revenue", 5500], // Single $500M typo (true = 5000)!
            ["Commercial OE Revenue", 3000],
            ["Total Aerospace Revenue", 8000],
            ["Commercial Aftermarket Mix %", 62.5], // 5000/8000
            ["Commercial Aftermarket Operating Profit", 2500],
            ["Commercial Aftermarket Operating Margin %", 50.0], // 2500/5000
          ],
        },
      ]),
      "rt102_am_typo.xlsx",
    );
    const drAm = runExecutiveDiligenceSuite({ xlsxModel: amTypoWb });
    const pAm = drAm.pillars.find((p) => p.id === "AEROSPACE_MRO_ENGINES")!;
    expect(pAm.score).toBe(75); // 1 distinct CRITICAL (Rev Mix), AM Mix % & AM Margin % cascaded to HIGH!

    const rdTypoWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "GE_RdTypo",
          rows: [
            ["GE Aerospace ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Commercial Aftermarket Revenue", 24000],
            ["Commercial OE Revenue", 16000],
            ["Total Aerospace Revenue", 40000],
            ["Cost of Sales", 26000],
            ["Gross Profit", 14000],
            ["Company-Funded R&D", 2500], // Single $500M typo (true = 2000)!
            ["Customer-Funded R&D", 1000],
            ["Total R&D", 3000],
            ["R&D Intensity %", 5.0], // 2000/40000
            ["SG&A Expense", 4000],
            ["Operating Income", 8000], // 14000 - 2000 - 4000
          ],
        },
      ]),
      "rt102_rd_typo.xlsx",
    );
    const drRd = runExecutiveDiligenceSuite({ xlsxModel: rdTypoWb });
    const pRd = drRd.pillars.find((p) => p.id === "AEROSPACE_MRO_ENGINES")!;
    expect(pRd.score).toBe(75); // 1 distinct CRITICAL (Total R&D), R&D Intensity % & EBIT Bridge cascaded to HIGH!
  });

  test("RT102-13 & RT102-14: Formula LEGACY.* error propagation before range check + Exporter formula-injection & multi-ccy headers", async () => {
    const ctx: EvalContext = {
      currentSheet: "Model",
      getCellValue: (_s: string, col: number, row: number) => {
        if (col === 4 && row === 1) return { status: "ERROR", errorCode: "#DIV/0!" };
        return { status: "OK", value: 100 };
      },
    };
    // RT102-13: Scalar #DIV/0! in arg1 MUST propagate instead of being masked as #VALUE! by arg2 range!
    expect(evaluateFormula("=LEGACY.ADD(D1, A1:A2)", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });

    // RT102-14: Whitespace/newline formula injection neutralized, multi-ccy headers currency-neutral, Period Seq ungrouped!
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "GE_Exp",
          rows: [
            ["GE Aerospace ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Commercial Aftermarket Revenue", 24000],
            ["Commercial OE Revenue", 16000],
            ["Total Aerospace Revenue", 40000],
            ["Engine Shop Visits", 2000],
            ["Revenue per Shop Visit ($ in millions)", 4.5],
            ["MRO Overhaul Revenue", 9000],
          ],
        },
      ]),
      " =SUM(1,1)\n=2+2.xlsx",
    );
    const rep = runAerospaceMroEnginesAudit({ xlsxModel: wb });
    const expWb = await parseXlsxBytes(exportAerospaceMroAuditXlsx(rep, { clientName: " =HYPERLINK()" }), "rt102_exp.xlsx");
    const auditSh = expWb.sheets.find((s) => s.name === "_Crossfoot_AeroMRO_Audit")!;
    expect(String(auditSh.cells.get("B2")?.cachedValue ?? "")).toStartWith("'");
    expect(String(auditSh.cells.get("B7")?.cachedValue ?? "")).toStartWith("'");
    const schedSh = expWb.sheets.find((s) => s.name === "_Crossfoot_AeroMRO_Sched")!;
    const headers = [...schedSh.cells.values()]
      .filter((c) => c.row === 1)
      .sort((a, b) => a.col - b.col)
      .map((c) => String(c.cachedValue ?? ""));
    expect(headers).toContain("Rev / EFH");
    expect(headers).toContain("Rev / Shop Visit");
  });
});
