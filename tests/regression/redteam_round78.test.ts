import { describe, expect, test } from "bun:test";
import {
  buildDataCenterInfraAuditMemoMarkdown,
  runDataCenterInfraAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v8.8.0 — Round 78 Independent Staff Red-Team Regression Suite (RT78-01 .. RT78-24)", () => {
  test("RT78-01, RT78-03, RT78-09, RT78-10, RT78-11 & RT78-13: Suffixed interim headers (Q1 2026E, 1Q26, 1H26E, 9M26A), AFFO per Diluted/Common Share, $/kW-mo banner/string parsing, $K/$B share scales & LTM/Annualized EBITDA", async () => {
    const qBytes = buildCleanXlsxBytes([
      {
        name: "EQIX_Interim",
        rows: [
          ["Equinix Supplemental ($ in millions, pricing $/kW-mo)"],
          ["Metric", "Q1 2026E", "1Q26", "1H26E", "9M26A"],
          ["Ending Operational IT Load", 120, 120, 120, 120],
          ["Billed Critical IT Load", 100, 100, 100, 100],
          ["Monthly Recurring Revenue per kW", "$200/kW-mo", "$200 / kW", 200, 200],
          ["Colocation Revenue ($M)", 60, 60, 120, 180],
          ["Net Debt ($M)", 10000, 10000, 10000, 10000],
          ["Annualized Adjusted EBITDA ($M)", 2000, 2000, 2000, 2000],
          ["Net Debt / Annualized EBITDA (x)", 5.0, 5.0, 5.0, 5.0],
          ["Adjusted Funds from Operations (AFFO) ($M)", 550, 550, 1100, 1650],
          ["Diluted Weighted Average Shares", 100, 100, 100, 100],
          ["Adjusted Funds from Operations (AFFO) per Diluted Share", 5.5, 5.5, 11.0, 16.5],
        ],
      },
    ]);
    const rep = runDataCenterInfraAudit({ xlsxModel: await parseXlsxBytes(qBytes, "rt78_interim.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.schedule.map((s) => s.monthsInPeriod)).toEqual([3, 3, 6, 9]);
    expect(rep.schedule[0]!.endOpMw).toBe(120);
    expect(rep.schedule[0]!.mrrPerKw).toBe(200);
    expect(rep.schedule[1]!.mrrPerKw).toBe(200);
    expect(rep.schedule[0]!.affoPerShare).toBeCloseTo(5.5, 4);
    expect(rep.checks.filter((c) => c.accountKey === "DC_COLO_REV_PROOF").every((c) => c.status === "PASS")).toBe(true);
    expect(rep.checks.filter((c) => c.accountKey === "DC_NET_LEVERAGE_PROOF").every((c) => c.status === "PASS")).toBe(true);
    expect(rep.checks.filter((c) => c.accountKey === "DC_AFFO_PS_PROOF").every((c) => c.status === "PASS")).toBe(true);

    // RT78-11: ($ in thousands) and ($ in billions) share scale parity
    const kBytes = buildCleanXlsxBytes([
      {
        name: "DLR_K",
        rows: [
          ["Digital Realty Data Center ($ in thousands)"],
          ["Metric", "FY 2025"],
          ["Billed Critical IT Load (MW)", 100],
          ["Adjusted Funds From Operations (AFFO)", 2000000],
          ["Diluted Shares", 300000],
          ["AFFO per Common Share", 6.67],
        ],
      },
    ]);
    const kRep = runDataCenterInfraAudit({ xlsxModel: await parseXlsxBytes(kBytes, "rt78_k.xlsx") });
    expect(kRep.checks.some((c) => c.accountKey === "DC_AFFO_PS_PROOF" && c.status === "PASS")).toBe(true);

    const bBytes = buildCleanXlsxBytes([
      {
        name: "DLR_B",
        rows: [
          ["Digital Realty Data Center ($ in billions)"],
          ["Metric", "FY 2025"],
          ["Billed Critical IT Load (MW)", 100],
          ["Adjusted Funds From Operations (AFFO)", 2.0],
          ["Diluted Shares", 300000000],
          ["AFFO per Diluted Share", 6.67],
        ],
      },
    ]);
    const bRep = runDataCenterInfraAudit({ xlsxModel: await parseXlsxBytes(bBytes, "rt78_b.xlsx") });
    expect(bRep.checks.some((c) => c.accountKey === "DC_AFFO_PS_PROOF" && c.status === "PASS")).toBe(true);
  });

  test("RT78-04, RT78-05, RT78-12, RT78-14, RT78-19, RT78-20, RT78-21, RT78-22, RT78-23 & RT78-24: NOI bundling, cross-sector FP/FN, PUE strictness, date-in-title, symmetric % vote, AUD $#,##0, EBITDAre, GWh/MWh unit & PPA credit", async () => {
    // RT78-04: Omitting Power Expense with generic "Total Property Operating Expenses" MUST FAIL (not proximity-guess PASS!)
    const omitPwr = buildCleanXlsxBytes([
      {
        name: "OmitPwr",
        rows: [
          ["Data Center NOI ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Billed Critical IT Load (MW)", 100],
          ["Total Data Center Revenue ($M)", 1000],
          ["Power Expense ($M)", 200],
          ["Total Property Operating Expenses ($M)", 300],
          ["Data Center NOI ($M)", 700], // Wrong! Omitted Power Expense ($200M) -> expected 500M!
        ],
      },
    ]);
    expect(runDataCenterInfraAudit({ xlsxModel: await parseXlsxBytes(omitPwr, "omit.xlsx") }).checks.some((c) => c.accountKey === "DC_NOI_BRIDGE_PROOF" && c.status === "FAIL")).toBe(true);

    // RT78-24: Negative PPA credit with positive Site OpEx increases NOI cleanly
    const ppaCredit = buildCleanXlsxBytes([
      {
        name: "PpaCredit",
        rows: [
          ["Data Center PPA ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Billed Critical IT Load (MW)", 100],
          ["Total Data Center Revenue ($M)", 1000],
          ["Power & Utility Expenses ($M)", -50],
          ["Site Operating Expenses ($M)", 300],
          ["Data Center NOI ($M)", 750],
        ],
      },
    ]);
    expect(runDataCenterInfraAudit({ xlsxModel: await parseXlsxBytes(ppaCredit, "ppa.xlsx") }).checks.some((c) => c.accountKey === "DC_NOI_BRIDGE_PROOF" && c.status === "PASS")).toBe(true);

    // RT78-05: Reject Tower REIT, Solar IPP, Semi Fab; ACCEPT Iron Mountain consolidated & Applied Digital & Equinix!
    const tower = buildCleanXlsxBytes([
      {
        name: "CrownTower",
        rows: [
          ["Crown Castle Macro Tower REIT ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Colocation Revenue ($M)", 4000],
          ["Site Operating Expenses ($M)", 1200],
          ["AFFO ($M)", 2800],
          ["Diluted Shares (M)", 400],
          ["AFFO per Share ($)", 7.0],
        ],
      },
    ]);
    expect(runDataCenterInfraAudit({ xlsxModel: await parseXlsxBytes(tower, "tower.xlsx") }).overallStatus).toBe("INCOMPLETE");

    const solarIpp = buildCleanXlsxBytes([
      {
        name: "SunGridIPP",
        rows: [
          ["SunGrid Power Generation ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Installed Capacity (MW)", 2000],
          ["Capacity Utilization (%)", 0.35],
          ["Net Debt ($M)", 4000],
          ["Adjusted EBITDA ($M)", 800],
          ["Net Debt / EBITDA (x)", 5.0],
        ],
      },
    ]);
    expect(runDataCenterInfraAudit({ xlsxModel: await parseXlsxBytes(solarIpp, "solar.xlsx") }).overallStatus).toBe("INCOMPLETE");

    const irmMixed = buildCleanXlsxBytes([
      {
        name: "IRM_DataCenter",
        rows: [
          ["Iron Mountain Consolidated ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Self-Storage & Records Management Revenue ($M)", 4000],
          ["Billed Critical IT Load (MW)", 250],
          ["Monthly Recurring Revenue per kW ($/kW-mo)", 180],
          ["Colocation Revenue ($M)", 540],
        ],
      },
    ]);
    expect(runDataCenterInfraAudit({ xlsxModel: await parseXlsxBytes(irmMixed, "irm.xlsx") }).overallStatus).toBe("PASS");

    const eqixNative = buildCleanXlsxBytes([
      {
        name: "Equinix_Supp",
        rows: [
          ["Equinix Supplemental — May 15, 2026 ($ in millions)"], // RT78-14 date in title!
          ["Metric", "FY 2024", "FY 2025"],
          ["Operating Capacity (MW)", 1000, 1100],
          ["Billed Critical IT Load (MW)", 850, 935],
          ["Cabinet Billing Utilization (%)", 0.85, 0.85],
          ["Net Debt ($M)", 12000, 13000],
          ["Adjusted EBITDAre ($M)", 3000, 3250],
          ["Net Debt / Adjusted EBITDAre (x)", 4.0, 4.0],
        ],
      },
    ]);
    const eqRep = runDataCenterInfraAudit({ xlsxModel: await parseXlsxBytes(eqixNative, "eqix_native.xlsx") });
    expect(eqRep.overallStatus).toBe("PASS");
    expect(eqRep.schedule.length).toBe(2);

    // RT78-12, RT78-22 & RT78-23: No Billed MW PUE fallback, MW-vs-MWh mismatch FAIL, GWh parsing, MWh error unit & no kWh leak into MW capacity!
    const pueStrict = buildCleanXlsxBytes([
      {
        name: "PueStrict",
        rows: [
          ["Data Center Power ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Ending Operational IT Load (MW)", 200],
          ["Billed Critical IT Load (MW)", 100],
          ["Total Facility Power (MW)", 195],
          ["Power Usage Effectiveness (PUE)", 1.30], // IT_LOAD_POWER absent -> MUST NOT divide 195/100=1.95!
        ],
      },
    ]);
    expect(runDataCenterInfraAudit({ xlsxModel: await parseXlsxBytes(pueStrict, "pue_strict.xlsx") }).failCount).toBe(0);

    const pueMismatch = buildCleanXlsxBytes([
      {
        name: "PueUnit",
        rows: [
          ["Data Center Energy ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Power & Energy (kWh)"],
          ["Total Facility Power", "1.5 GWh"], // 1500 MWh
          ["Critical IT Load Power (MW)", 100], // MW vs MWh -> DC_PUE_UNIT_MISMATCH!
          ["IT Load Rollforward"],
          ["Ending Operational IT Load", 100], // MUST stay 100 MW, not 0.1 MW!
          ["Billed Critical IT Load", 85],
          ["Capacity Utilization (%)", 0.85],
        ],
      },
    ]);
    const pmRep = runDataCenterInfraAudit({ xlsxModel: await parseXlsxBytes(pueMismatch, "pue_unit.xlsx") });
    expect(pmRep.checks.some((c) => c.accountKey === "DC_PUE_UNIT_MISMATCH" && c.status === "FAIL")).toBe(true);
    expect(pmRep.schedule[0]!.endOpMw).toBe(100);
    expect(pmRep.checks.some((c) => c.accountKey === "DC_UTILIZATION_PROOF" && c.status === "PASS")).toBe(true);

    // RT78-23: Negative Facility Power in kWh reports POWER_MWH unit ("MWh", not "MW")
    const negKwh = buildCleanXlsxBytes([
      {
        name: "NegKwh",
        rows: [
          ["Data Center Energy (kWh)"],
          ["Metric", "FY 2025"],
          ["Total Facility Power (kWh)", -500],
          ["Power Usage Effectiveness (PUE)", 1.3],
        ],
      },
    ]);
    const nkRep = runDataCenterInfraAudit({ xlsxModel: await parseXlsxBytes(negKwh, "neg_kwh.xlsx") });
    const fpErr = nkRep.checks.find((c) => c.accountKey === "DC_FAC_PWR_DOMAIN_ERR")!;
    expect(fpErr.unit).toBe("POWER_MWH");
    expect(buildDataCenterInfraAuditMemoMarkdown(nkRep)).toContain("-0.5 MWh");

    // RT78-19 & RT78-20: Symmetric % vote (1 whole vs 1 dec stays decimal) + reject Annualized Revenue per kW & combined Colo+Interconnect!
    const symAndLabels = buildCleanXlsxBytes([
      {
        name: "SymPct",
        rows: [
          ["NextDC Data Center (A$ in millions)"],
          ["Metric", "FY 2025"],
          ["Ending Operational IT Load (MW)", 100],
          ["Billed Critical IT Load (MW)", 85],
          ["Capacity Utilization (%)", 0.85],
          ["Annualized Revenue per kW (A$)", 2400], // MUST NOT match MRR_PER_KW!
          ["Colocation and Interconnection Revenues (A$M)", 900], // MUST NOT match INTERCONNECT_REV!
          ["Total Data Center Revenue (A$M)", 1000],
          ["Power Expense (A$M)", 200],
          ["Power Expense (% of Revenue)", 20], // 1 whole vs 1 dec -> tie stays decimal!
        ],
      },
    ]);
    const slRep = runDataCenterInfraAudit({ xlsxModel: await parseXlsxBytes(symAndLabels, "sym.xlsx") });
    expect(slRep.schedule[0]!.utilizationPct).toBeCloseTo(0.85, 4);
    expect(slRep.schedule[0]!.mrrPerKw).toBeUndefined();
    expect(slRep.schedule[0]!.interconnectRev).toBeUndefined();
    expect(slRep.checks.some((c) => c.accountKey === "DC_UTILIZATION_PROOF" && c.status === "PASS")).toBe(true);
    expect(slRep.currency).toBe("AUD");
  });

  test("RT78-15: Deal-Room Pillar 59 cascade dedup handles duplicate period header columns & explicitly bundled Property OpEx", async () => {
    const dupColBytes = buildCleanXlsxBytes([
      {
        name: "DupPeriodDC",
        rows: [
          ["Equinix Data Center ($ in millions)"],
          ["Metric", "FY 2026", "FY 2026"],
          ["Billed Critical IT Load (MW)", 100, 100],
          ["Colocation Revenue ($M)", 700, 700],
          ["Interconnection Revenue ($M)", 300, 300],
          ["Total Data Center Revenue ($M)", 950, 1000], // Col 1 broken (expected 1000); Col 2 clean!
          ["Power Expense ($M)", 150, 200],
          ["Site Operating Expenses ($M)", 250, 250],
          ["Data Center NOI ($M)", 600, 550], // Col 1 = 1000 - 150 - 250 (cascades from Rev Mix!); Col 2 clean!
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(dupColBytes, "rt78_15.xlsx") });
    const noiFlag = dr.redFlags.find((f) => f.pillar === "DATA_CENTER_DIGITAL_INFRA" && /NOI.*Bridge/i.test(f.title));
    expect(noiFlag).toBeDefined();
    expect(noiFlag!.priority).toBe("HIGH"); // Cascading -> HIGH (-8pt), NOT CRITICAL (-25pt)!
    const dcPillar = dr.pillars.find((p) => p.id === "DATA_CENTER_DIGITAL_INFRA")!;
    expect(dcPillar.score).toBe(67); // 100 - 25 (indep Rev Mix) - 8 (cascading NOI) = 67!
  });

  test("RT78-02, RT78-06, RT78-07, RT78-08, RT78-16, RT78-17 & RT78-18: Formula Lookup/Ref parity (R[1]C1 INDIRECT, allowErrors in VLOOKUP/HLOOKUP/INDEX/MATCH, 2D MATCH #N/A, exact '>150' key, INDEX 0/neg/2D, LOOKUP VSTACK, LEGACY.OFFSET bool & ROW error/INDEX propagation)", () => {
    const grid: Record<string, { status: "OK"; value: number | string | boolean | null } | { status: "ERROR"; errorCode: string }> = {
      "1,1": { status: "OK", value: "Eng" }, "2,1": { status: "OK", value: 100 }, "3,1": { status: "ERROR", errorCode: "#DIV/0!" },
      "1,2": { status: "OK", value: "Sales" }, "2,2": { status: "OK", value: 200 }, "3,2": { status: "OK", value: "ok" },
      "1,3": { status: "OK", value: "Ops" }, "2,3": { status: "OK", value: 300 }, "3,3": { status: "OK", value: 99 },
      "1,4": { status: "OK", value: ">10" }, "2,4": { status: "OK", value: 400 }, "3,4": { status: "OK", value: 55 },
    };
    const ctx = {
      currentSheet: "Data",
      currentRow: 1,
      currentCol: 1,
      getCellValue: (_s: string, col: number, row: number) => grid[`${col},${row}`] ?? { status: "OK" as const, value: null },
      getSheetIndex: (sh: string) => (sh === "Data" ? 0 : undefined),
    };

    // RT78-02: Positive & zero relative R1C1 INDIRECT / LEGACY.INDIRECT work cleanly!
    expect(evaluateFormula('=INDIRECT("Data!R[1]C1",FALSE)', ctx).value).toBe("Sales");
    expect(evaluateFormula('=LEGACY.INDIRECT("Data!R[1]C1",FALSE)', ctx).value).toBe("Sales");
    expect(evaluateFormula('=INDIRECT("Data!R[0]C1",FALSE)', ctx).value).toBe("Eng");

    // RT78-06: Unrelated #DIV/0! in C1 must NOT break VLOOKUP/HLOOKUP/INDEX/MATCH on valid rows!
    expect(evaluateFormula('=LEGACY.VLOOKUP("Eng",Data!A1:C4,2,FALSE)', ctx)).toEqual({ status: "OK", value: 100 });
    expect(evaluateFormula('=LEGACY.HLOOKUP("Eng",Data!A1:C4,2,FALSE)', ctx)).toEqual({ status: "OK", value: "Sales" });
    expect(evaluateFormula("=LEGACY.INDEX(Data!A1:C4,2,2)", ctx)).toEqual({ status: "OK", value: 200 });
    expect(evaluateFormula('=LEGACY.MATCH("ok",Data!C1:C4,0)', ctx)).toEqual({ status: "OK", value: 2 });

    // RT78-07: 2D MATCH -> #N/A; literal ">10" matches ">10" (NOT relational >10!), ">150" does NOT match 200!
    expect(evaluateFormula('=LEGACY.MATCH("Sales",Data!A1:B4,0)', ctx)).toEqual({ status: "ERROR", errorCode: "#N/A" });
    expect(evaluateFormula('=LEGACY.VLOOKUP(">10",Data!A1:B4,2,FALSE)', ctx)).toEqual({ status: "OK", value: 400 });
    expect(evaluateFormula('=LEGACY.VLOOKUP(">150",Data!B1:B4,1,FALSE)', ctx)).toEqual({ status: "ERROR", errorCode: "#N/A" });
    expect(evaluateFormula('=LEGACY.MATCH(">150",Data!B1:B4,0)', ctx)).toEqual({ status: "ERROR", errorCode: "#N/A" });

    // RT78-08: INDEX negative -> #VALUE!, 2-arg 2D -> #REF!, 0-index returns full column/row slice!
    expect(evaluateFormula("=LEGACY.INDEX(Data!A1:B4,-1,1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.INDEX(Data!A1:B4,2)", ctx)).toEqual({ status: "ERROR", errorCode: "#REF!" });
    expect(evaluateFormula("=SUM(LEGACY.INDEX(Data!A1:B4,0,2))", ctx)).toEqual({ status: "OK", value: 1000 });

    // RT78-16: LOOKUP / LEGACY.LOOKUP accepts VSTACK dynamic arrays!
    expect(evaluateFormula('=LEGACY.LOOKUP(2,VSTACK(1,2,3),VSTACK("a","b","c"))', ctx)).toEqual({ status: "OK", value: "b" });

    // RT78-17: LEGACY.OFFSET rejects booleans; ISREF(LEGACY.CHOOSE(TRUE,...)) -> false
    expect(evaluateFormula("=LEGACY.OFFSET(Data!A1,TRUE,0)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=ISREF(LEGACY.CHOOSE(TRUE,Data!A1,Data!B1))", ctx)).toEqual({ status: "OK", value: false });

    // RT78-18: ROW propagates #DIV/0! and #REF! AND resolves INDEX/OFFSET(INDEX(...))!
    expect(evaluateFormula("=LEGACY.ROW(1/0)", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula("=LEGACY.ROW(OFFSET(Data!A1,-5,0))", ctx)).toEqual({ status: "ERROR", errorCode: "#REF!" });
    expect(evaluateFormula('=LEGACY.ROW(INDIRECT("NO_SHEET!A1"))', ctx)).toEqual({ status: "ERROR", errorCode: "#REF!" });
    expect(evaluateFormula("=LEGACY.ROW(INDEX(Data!A1:B4,3,2))", ctx)).toEqual({ status: "OK", value: 3 });
    expect(evaluateFormula("=OFFSET(INDEX(Data!A1:B4,2,2),1,0)", ctx).value).toBe(300);
  });
});
