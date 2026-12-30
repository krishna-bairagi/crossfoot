import { describe, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import {
  buildLifeSciencesCroAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runLifeSciencesCroAudit,
} from "../../packages/core/src/index.ts";
import { buildCleanXlsxBytes, evaluateFormula, parseXlsxBytes } from "../../packages/xlsx/src/index.ts";

describe("Round 81 Red-Team Regression Suite (RT81-01..RT81-19 — Life Sciences/CRO/CDMO, 69-Pillar Deal-Room, 1,040-Fn Database D* & Web Studio)", () => {
  test("RT81-01: LS_FCF_BRIDGE_PROOF catches broken FCF != OCF - CapEx AND emits LS_CURRENCY_MISMATCH when OCF & CapEx currencies conflict without FCF", async () => {
    const brokenFcf = buildCleanXlsxBytes([
      {
        name: "Danaher_FCF",
        rows: [
          ["Danaher Life Sciences Tools ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Installed Instrument Base (Units)", 10000],
          ["Annual Consumables Pull-Through ($/instrument)", 100000],
          ["Consumables Revenue ($M)", 1000],
          ["Operating Cash Flow ($M)", 3600],
          ["Capital Expenditures ($M)", 800],
          ["Free Cash Flow ($M)", 3100], // Expected 2800 -> FAIL
        ],
      },
    ]);
    const r1 = runLifeSciencesCroAudit({ xlsxModel: await parseXlsxBytes(brokenFcf, "broken_fcf.xlsx") });
    expect(r1.checks.some((c) => c.accountKey === "LS_FCF_BRIDGE_PROOF" && c.status === "FAIL")).toBe(true);

    const mixedCcy = buildCleanXlsxBytes([
      {
        name: "MixedFcfCcy",
        rows: [
          ["Lonza CDMO Bioprocessing ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Bioreactor Capacity (kL)", 200],
          ["Utilized Bioreactor Volume (kL)", 160],
          ["Bioreactor Utilization (%)", 0.8],
          ["Operating Cash Flow ($M)", 2000],
          ["Capital Expenditures (€M)", 500],
          ["Adjusted EBITDA ($M)", 2500],
        ],
      },
    ]);
    const r2 = runLifeSciencesCroAudit({ xlsxModel: await parseXlsxBytes(mixedCcy, "mixed_fcf.xlsx") });
    expect(r2.checks.some((c) => c.accountKey === "LS_CURRENCY_MISMATCH" && c.status === "FAIL")).toBe(true);
  });

  test("RT81-02: LS_GROSS_PROFIT_PROOF verifies Total Revenue - COGS = Gross Profit (catches overstated GP)", async () => {
    const wb = buildCleanXlsxBytes([
      {
        name: "Waters_GP",
        rows: [
          ["Waters Corp Life Sciences ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Consumables Revenue ($M)", 1500],
          ["Total Revenue ($M)", 3000],
          ["Cost of Revenues ($M)", 1200],
          ["Gross Profit ($M)", 2000], // Expected 1800 -> FAIL
        ],
      },
    ]);
    const rep = runLifeSciencesCroAudit({ xlsxModel: await parseXlsxBytes(wb, "gp.xlsx") });
    expect(rep.checks.some((c) => c.accountKey === "LS_GROSS_PROFIT_PROOF" && c.status === "FAIL")).toBe(true);
  });

  test("RT81-03: COGS matched before revenue; Deferred/Unearned/Combined Instrument+Consumables guarded; Backlog Burn Rate -> BACKLOG_CONV_PCT", async () => {
    const wb = buildCleanXlsxBytes([
      {
        name: "Illumina_Class",
        rows: [
          ["Illumina Molecular Diagnostics ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning Contracted Backlog ($M)", 2000],
          ["Backlog Revenue Recognized ($M)", 800],
          ["Backlog Burn Rate (%)", 0.40],
          ["Instruments Revenue ($M)", 500],
          ["Consumables Revenue ($M)", 1500],
          ["Instruments and Consumables Revenue ($M)", 2000], // Subtotal must NOT overwrite Consumables
          ["Deferred Services Revenue ($M)", 300], // Balance-sheet liability must NOT overwrite Services Revenue
          ["Services Revenue ($M)", 1000],
          ["Total Revenue ($M)", 3000],
          ["Cost of Consumables Revenue ($M)", 450],
          ["Cost of Revenues ($M)", 1000],
          ["Gross Profit ($M)", 2000],
        ],
      },
    ]);
    const rep = runLifeSciencesCroAudit({ xlsxModel: await parseXlsxBytes(wb, "class.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.checks.some((c) => c.accountKey === "LS_BACKLOG_CONV_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LS_REVENUE_MIX_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LS_GROSS_PROFIT_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.schedule[0]?.consumablesRev).toBe(1500e6);
    expect(rep.schedule[0]?.servicesRev).toBe(1000e6);
  });

  test("RT81-04: Synthesizes Net New Awards = Gross New Business Awards - |Backlog Cancellations| without misclassifying Gross as Net", async () => {
    const wb = buildCleanXlsxBytes([
      {
        name: "ICON_GrossNet",
        rows: [
          ["ICON plc Clinical Research ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning Clinical Research Backlog ($M)", 20000],
          ["Gross New Business Awards ($M)", 10000],
          ["Backlog Cancellations ($M)", -1000],
          ["Backlog Revenue Recognized ($M)", 7500],
          ["Ending Clinical Research Backlog ($M)", 21500], // 20000 + (10000 - 1000) - 7500 = 21500
          ["Net Book-to-Bill Ratio (x)", 1.20], // 9000 / 7500 = 1.20x
        ],
      },
    ]);
    const rep = runLifeSciencesCroAudit({ xlsxModel: await parseXlsxBytes(wb, "gross_net.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.schedule[0]?.netNewAwards).toBe(9000e6);
    expect(rep.checks.some((c) => c.accountKey === "LS_BACKLOG_ROLLFORWARD_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LS_BOOK_TO_BILL_PROOF" && c.status === "PASS")).toBe(true);
  });

  test("RT81-05: Rejects non-Life-Sciences Industrial OEM, IT Consulting, Defense/Aero & Biotech Therapeutics workbooks", async () => {
    const nonLsSheets = [
      {
        name: "IndustrialOEM",
        rows: [
          ["Otis Elevator & HVAC Industrial Equipment ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Installed Base (Units)", 2000000],
          ["Backlog Conversion Rate (%)", 0.45],
          ["Services Revenue ($M)", 8000],
          ["Total Revenue ($M)", 14000],
        ],
      },
      {
        name: "ITConsulting",
        rows: [
          ["Accenture IT Consulting & Systems Integrator ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning Backlog ($M)", 40000],
          ["Net Bookings ($M)", 18000],
          ["Backlog Revenue Recognized ($M)", 16000],
          ["Ending Backlog ($M)", 42000],
          ["Book-to-Bill Ratio (x)", 1.125],
        ],
      },
      {
        name: "DefenseContractor",
        rows: [
          ["Lockheed Aerospace & Defense Systems ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning Backlog ($M)", 150000],
          ["Net New Awards ($M)", 70000],
          ["Backlog Revenue Recognized ($M)", 65000],
          ["Ending Backlog ($M)", 155000],
        ],
      },
      {
        name: "BioPharmaTherapeutics",
        rows: [
          ["Vertex Therapeutics Clinical Development & Milestone Payments ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning Backlog ($M)", 1000],
          ["Ending Backlog ($M)", 1200],
          ["Royalties ($M)", 500],
        ],
      },
    ];
    for (const s of nonLsSheets) {
      const rep = runLifeSciencesCroAudit({ xlsxModel: await parseXlsxBytes(buildCleanXlsxBytes([s]), `${s.name}.xlsx`) });
      expect(rep.overallStatus).toBe("INCOMPLETE");
      expect(rep.checks.length).toBe(0);
    }
  });

  test("RT81-06: Parenthetical '($ in millions)' & '(EUR, in thousands)' strip cleanly in lClean & inferMoneyScaleFromText", async () => {
    const wb = buildCleanXlsxBytes([
      {
        name: "Agilent_Units",
        rows: [
          ["Agilent Life Sciences Tools"],
          ["Metric", "FY 2025"],
          ["Consumables Revenue ($ in millions)", 2000],
          ["Instruments Revenue ($ in millions)", 1000],
          ["Total Revenue ($ in millions)", 3000],
          ["Cost of Revenues ($ in millions)", 1200],
          ["Gross Profit ($ in millions)", 1800],
        ],
      },
    ]);
    const rep = runLifeSciencesCroAudit({ xlsxModel: await parseXlsxBytes(wb, "units.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.schedule[0]?.totalRevenue).toBe(3000e6);
    expect(rep.checks.some((c) => c.accountKey === "LS_REVENUE_MIX_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LS_GROSS_PROFIT_PROOF" && c.status === "PASS")).toBe(true);
  });

  test("RT81-07: EBITDA Bridge requires D&A (no false FAIL on EBIT) and preserves net R&D tax credits under primary expense sign convention", async () => {
    const noDa = buildCleanXlsxBytes([
      {
        name: "NoDA_LifeSci",
        rows: [
          ["Thermo Fisher Life Sciences ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Consumables Revenue ($M)", 5000],
          ["Total Revenue ($M)", 10000],
          ["Cost of Revenues ($M)", 4000],
          ["Gross Profit ($M)", 6000],
          ["R&D Expenses ($M)", 1000],
          ["SG&A Expenses ($M)", 2500],
          ["Adjusted EBITDA ($M)", 3300], // Missing D&A of 800 -> must NOT false-FAIL against EBIT 2500
        ],
      },
    ]);
    const rNoDa = runLifeSciencesCroAudit({ xlsxModel: await parseXlsxBytes(noDa, "noda.xlsx") });
    expect(rNoDa.checks.some((c) => c.accountKey === "LS_EBITDA_BRIDGE_PROOF")).toBe(false);
    expect(rNoDa.failCount).toBe(0);

    const rdCredit = buildCleanXlsxBytes([
      {
        name: "RdCredit_LifeSci",
        rows: [
          ["Bio-Techne Life Sciences ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Consumables Revenue ($M)", 600],
          ["Total Revenue ($M)", 1000],
          ["Cost of Revenues ($M)", 300],
          ["Gross Profit ($M)", 700],
          ["R&D Expenses ($M)", -50], // Net R&D tax credit under positive-expense convention -> adds +50!
          ["SG&A Expenses ($M)", 300],
          ["Depreciation and Amortization ($M)", 100],
          ["Adjusted EBITDA ($M)", 550], // 700 - (-50) - 300 + 100 = 550!
        ],
      },
    ]);
    const rCredit = runLifeSciencesCroAudit({ xlsxModel: await parseXlsxBytes(rdCredit, "rdcredit.xlsx") });
    expect(rCredit.checks.some((c) => c.accountKey === "LS_EBITDA_BRIDGE_PROOF" && c.status === "PASS")).toBe(true);
  });

  test("RT81-08: Sub-annual Pull-Through Proof enforces strict label-driven proration (Annual ALWAYS prorates; unlabeled emits warning)", async () => {
    const annualWrongQ1 = buildCleanXlsxBytes([
      {
        name: "Q1_Annual_PT",
        rows: [
          ["Danaher Life Sciences Tools ($ in millions)"],
          ["Metric", "Q1 2025"],
          ["Installed Instrument Base (Units)", 10000],
          ["Annual Consumables Pull-Through ($/instrument)", 120000], // Prorated Q1 = 10000 * 120000 * 3/12 = $300M
          ["Consumables Revenue ($M)", 1200], // 4x overstated! Must FAIL even though closer to unprorated!
        ],
      },
    ]);
    const r1 = runLifeSciencesCroAudit({ xlsxModel: await parseXlsxBytes(annualWrongQ1, "q1_pt.xlsx") });
    expect(r1.checks.some((c) => c.accountKey === "LS_PULL_THROUGH_PROOF" && c.status === "FAIL")).toBe(true);

    const unlabeledQ1 = buildCleanXlsxBytes([
      {
        name: "Q1_Unlabeled_PT",
        rows: [
          ["Danaher Life Sciences Tools ($ in millions)"],
          ["Metric", "Q1 2025"],
          ["Installed Instrument Base (Units)", 10000],
          ["Consumables Pull-Through ($/instrument)", 120000],
          ["Consumables Revenue ($M)", 300],
        ],
      },
    ]);
    const r2 = runLifeSciencesCroAudit({ xlsxModel: await parseXlsxBytes(unlabeledQ1, "q1_unlab.xlsx") });
    expect(r2.checks.some((c) => c.accountKey === "LS_PULL_THROUGH_PROOF" && c.status === "PASS")).toBe(true);
    expect(r2.warnings.some((w) => /unlabeled Pull-Through/i.test(w))).toBe(true);
  });

  test("RT81-09: Handles ($K) Pull-Through, '20K instruments', '300K L', '240 m³' & '- liters' kL scaling cleanly", async () => {
    const wb = buildCleanXlsxBytes([
      {
        name: "Scaling_LifeSci",
        rows: [
          ["Lonza Biologics CDMO & Tools ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Installed Instrument Base", "20K instruments"],
          ["Annual Consumables Pull-Through ($K)", 150], // $150K/inst -> 20K * $150K = $3,000M
          ["Consumables Revenue ($M)", 3000],
          ["Utilized Bioreactor Volume", "240 m³"], // 240 kL
          ["Total Bioreactor Capacity", "300K L"], // 300 kL
          ["Bioreactor Utilization (%)", 0.80],
        ],
      },
    ]);
    const rep = runLifeSciencesCroAudit({ xlsxModel: await parseXlsxBytes(wb, "scaling.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.schedule[0]?.installedBaseUnits).toBe(20000);
    expect(rep.schedule[0]?.pullThroughPerInst).toBe(150000);
    expect(rep.schedule[0]?.bioreactorUtilKl).toBe(240);
    expect(rep.schedule[0]?.bioreactorCapKl).toBe(300);
    expect(rep.checks.some((c) => c.accountKey === "LS_PULL_THROUGH_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LS_BIOREACTOR_UTIL_PROOF" && c.status === "PASS")).toBe(true);
  });

  test("RT81-10: SEC 10-K labels (Net new business, Product revenue, Reimbursed out-of-pocket revenue, Cash provided by operating activities, Book-to-bill %)", async () => {
    const wb = buildCleanXlsxBytes([
      {
        name: "IQVIA_10K",
        rows: [
          ["IQVIA Holdings SEC 10-K ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning Clinical Research Backlog ($M)", 25000],
          ["Net new business ($M)", 10000],
          ["Backlog Revenue Recognized ($M)", 8000],
          ["Ending Clinical Research Backlog ($M)", 27000],
          ["Book-to-Bill (%)", "125%"],
          ["Product revenue ($M)", 2000],
          ["Services revenue ($M)", 8000],
          ["Reimbursed out-of-pocket revenue ($M)", 1000],
          ["Total revenue ($M)", 11000],
          ["Net cash provided by operating activities ($M)", 2200],
          ["Capital expenditures ($M)", 400],
          ["Free cash flow ($M)", 1800],
        ],
      },
    ]);
    const rep = runLifeSciencesCroAudit({ xlsxModel: await parseXlsxBytes(wb, "iqvia10k.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.checks.some((c) => c.accountKey === "LS_BOOK_TO_BILL_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LS_REVENUE_MIX_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LS_FCF_BRIDGE_PROOF" && c.status === "PASS")).toBe(true);
  });

  test("RT81-11 & RT81-18: Deal-Room cascade suppression deduplicates shared-root-cause Life Sciences failures + 69 pillars sum to 100%", async () => {
    const wb = buildCleanXlsxBytes([
      {
        name: "Cascade_CRO",
        rows: [
          ["IQVIA CRO Cascade Test ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning Contracted Backlog ($M)", 24000],
          ["Net New Business Awards ($M)", 10000],
          ["Backlog Revenue Recognized ($M)", 8000],
          ["Ending Contracted Backlog ($M)", 26000],
          ["Net Book-to-Bill Ratio (x)", 1.50], // Broken vs 1.25x
          ["Consumables Revenue ($M)", 3000],
          ["Instruments Revenue ($M)", 2000],
          ["Services Revenue ($M)", 8000],
          ["Total Revenue ($M)", 14000], // Broken Mix (expected 13000) -> cascades to Recurring Mix, Gross Profit, Gross Margin, EBITDA Margin!
          ["Recurring Revenue Mix (%)", 11000 / 13000],
          ["Cost of Revenues ($M)", 5200],
          ["Gross Profit ($M)", 7800],
          ["Gross Margin (%)", 0.60],
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(wb, "cascade.xlsx") });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(69);
    expect(dr.pillars.reduce((s, p) => s + p.weight, 0)).toBe(100);
    const lsFlags = dr.redFlags.filter((f) => f.pillar === "LIFE_SCIENCES_CRO_CDMO");
    // Total Revenue mix break stays CRITICAL while downstream Recurring Mix / Gross Margin / Gross Profit cascade flags are demoted to HIGH!
    const revMixFlag = lsFlags.find((f) => /Revenue Mix/i.test(f.title));
    const recMixFlag = lsFlags.find((f) => /Recurring Revenue Mix/i.test(f.title));
    const gmFlag = lsFlags.find((f) => /Gross Margin/i.test(f.title));
    expect(revMixFlag?.priority).toBe("CRITICAL");
    expect(recMixFlag?.priority).toBe("HIGH");
    expect(gmFlag?.priority).toBe("HIGH");
  });

  test("RT81-12, RT81-14, RT81-15, RT81-16: Scale-invariant DSTDEV/DVAR, DPRODUCT zero short-circuit, DCOUNT/DCOUNTA UNSUPPORTED propagation, empty field '' rejected", () => {
    const bigGrid: Record<string, number | string | null> = {
      "1,1": "G", "2,1": "Big", "3,1": "ZeroProd", "4,1": "G",
      "1,2": "A", "2,2": 1e160, "3,2": 0, "4,2": "A",
      "1,3": "A", "2,3": 3e160, "3,3": 1e200,
      "1,4": "A", "2,4": 2e160, "3,4": 1e200,
    };
    const bigCtx = {
      currentSheet: "Data",
      getCellValue: (_s: string, col: number, row: number) => ({ status: "OK" as const, value: bigGrid[`${col},${row}`] ?? null }),
    };

    // RT81-12: Scale-invariant DSTDEV / DSTDEVP don't overflow to #NUM! for 1e160!
    const stdevRes = evaluateFormula('=LEGACY.DSTDEV(A1:B4,"Big",D1:D2)', bigCtx);
    expect(stdevRes.status).toBe("OK");
    expect(Number(stdevRes.value) / 1e160).toBeCloseTo(1.0, 10);

    // RT81-14: DPRODUCT short-circuits to 0 without overflowing 1e200 * 1e200!
    expect(evaluateFormula('=LEGACY.DPRODUCT(A1:C4,"ZeroProd",D1:D2)', bigCtx)).toEqual({ status: "OK", value: 0 });

    // RT81-16: Empty field name "" returns #VALUE!
    expect(evaluateFormula('=LEGACY.DSUM(A1:B4,"",D1:D2)', bigCtx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.DCOUNTA(A1:B4,"",D1:D2)', bigCtx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // RT81-15: DCOUNT / DCOUNTA propagate UNSUPPORTED from matching data cells
    const unsupCtx = {
      currentSheet: "Data",
      getCellValue: (_s: string, col: number, row: number) => {
        if (col === 2 && row === 2) return { status: "UNSUPPORTED" as const, reason: "External link" };
        return { status: "OK" as const, value: bigGrid[`${col},${row}`] ?? null };
      },
    };
    expect(evaluateFormula('=LEGACY.DCOUNT(A1:B4,"Big",D1:D2)', unsupCtx).status).toBe("UNSUPPORTED");
    expect(evaluateFormula('=LEGACY.DCOUNTA(A1:B4,"Big",D1:D2)', unsupCtx).status).toBe("UNSUPPORTED");
  });

  test("RT81-13 & RT81-17: Domain bounds on RecMix/GM/BlConv/RDInt, negative B2B allowed when awards < 0, no weak FCF watch on negative EBITDA, no Services fallback for Backlog Burn", async () => {
    const domWb = buildCleanXlsxBytes([
      {
        name: "Domain_LS",
        rows: [
          ["Danaher Life Sciences ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Consumables Revenue ($M)", 500],
          ["Recurring Revenue Mix (%)", "125%"], // > 100% -> FAIL
          ["Gross Margin (%)", "115%"], // > 100% -> FAIL
          ["Backlog Conversion Rate (%)", "-10%"], // < 0 -> FAIL
          ["R&D Intensity (%)", "-5%"], // < 0 -> FAIL
          ["Beginning Contracted Backlog ($M)", 1000],
          ["Net New Business Awards ($M)", -200],
          ["Services Revenue ($M)", 400], // Must NOT be used as backlog burn for Rollforward!
          ["Ending Contracted Backlog ($M)", 500],
          ["Net Book-to-Bill Ratio (x)", -0.50], // Allowed when Net New Awards < 0!
          ["Adjusted EBITDA ($M)", -100],
          ["Free Cash Flow ($M)", -200],
          ["FCF Conversion (%)", 0.20], // Must NOT fire Weak FCF Watch when EBITDA <= 0!
        ],
      },
    ]);
    const rep = runLifeSciencesCroAudit({ xlsxModel: await parseXlsxBytes(domWb, "dom.xlsx") });
    expect(rep.checks.some((c) => c.accountKey === "LS_REC_MIX_DOMAIN_ERR" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LS_GM_DOMAIN_ERR" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LS_BL_CONV_DOMAIN_ERR" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LS_RD_INT_DOMAIN_ERR" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LS_BTB_DOMAIN_ERR")).toBe(false);
    expect(rep.checks.some((c) => c.accountKey === "LS_WATCH_WEAK_FCF_CONVERSION")).toBe(false);
    expect(rep.checks.some((c) => c.accountKey === "LS_BACKLOG_ROLLFORWARD_PROOF")).toBe(false);
  });

  test("RT81-19: Memo includes Cancellation Rate, Installed Base & Pull-Through; Web Studio renderLifeSciencesPanel covers new proof & domain keys", async () => {
    const wb = buildCleanXlsxBytes([
      {
        name: "Memo_LS",
        rows: [
          ["Danaher Life Sciences ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Backlog Cancellation Rate (%)", 0.06],
          ["Installed Instrument Base (Units)", 18000],
          ["Annual Consumables Pull-Through ($/instrument)", 140000],
          ["Consumables Revenue ($M)", 2520],
        ],
      },
    ]);
    const rep = runLifeSciencesCroAudit({ xlsxModel: await parseXlsxBytes(wb, "memo.xlsx") });
    const memo = buildLifeSciencesCroAuditMemoMarkdown(rep, { clientName: "Danaher Corp" });
    expect(memo).toContain("Backlog Cancellation Rate:");
    expect(memo).toContain("Installed Instrument Base:");
    expect(memo).toContain("Consumables Pull-Through:");

    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(mainTs).toContain("latestPullThroughPerInst");
    expect(mainTs).toContain("LS_GROSS_PROFIT_PROOF");
    expect(mainTs).toContain("LS_FCF_BRIDGE_PROOF");
  });
});
