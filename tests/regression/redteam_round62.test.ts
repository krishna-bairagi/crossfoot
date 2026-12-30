import { describe, expect, test } from "bun:test";
import {
  buildDealRoomMemoMarkdown,
  runDefenseAeroAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportDefenseAeroAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot HISTORIC Round 62 Red-Team Regression Suite (RT62-01 .. RT62-18)", () => {
  test("RT62-01 & RT62-17: exportDefenseAeroAuditXlsx uses 0.00% styleIdx 4 for all 8 percentage columns and neutralizes formula-leading strings", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Def_Export",
        rows: [
          ["Vanguard Defense ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Funded Backlog", 650],
          ["Unfunded Backlog", 350],
          ["Total Ending Backlog", 1000],
          ["Funded Backlog Share", 0.65],
          ["Fixed-Price (FFP) Contract Mix", 0.6],
          ["Cost-Plus Contract Mix", 0.4],
          ["Total Contract Value", 1000],
          ["Cumulative Costs Incurred", 600],
          ["Total Estimated EAC Cost", 1200],
          ["Program EAC Margin", -0.2],
        ],
      },
    ]);
    const rep = runDefenseAeroAudit({ xlsxModel: await parseXlsxBytes(bytes, "def_exp.xlsx") });
    const out = exportDefenseAeroAuditXlsx(rep, { clientName: "=CMD()", preparedBy: "+ADMIN" });
    const expWb = await parseXlsxBytes(out, "out.xlsx");
    const sched = expWb.sheets.find((s) => s.name === "_Crossfoot_Defense_Sched")!;
    // Funded Share % is col M (row 5), FFP Mix % is col N (row 5), EAC Margin % is col V (row 5)
    expect(sched.cells.get("M5")?.isPercentFmt).toBe(true);
    expect(sched.cells.get("N5")?.isPercentFmt).toBe(true);
    expect(sched.cells.get("V5")?.isPercentFmt).toBe(true);
    const audit = expWb.sheets.find((s) => s.name === "_Crossfoot_Defense_Audit")!;
    expect(audit.cells.get("B2")?.cachedValue).toBe("'=CMD()");
    expect(audit.cells.get("B3")?.cachedValue).toBe("'+ADMIN");
    // Negative percentage cell in Expected/Actual is neutralized with leading apostrophe
    const eacRow = [...audit.cells.values()].find((c) => c.cachedValue === "DEF_EAC_MARGIN_PROOF")?.row;
    expect(eacRow).toBeDefined();
    expect(String(audit.cells.get(`F${eacRow}`)?.cachedValue ?? "")).toStartWith("'-");
  });

  test("RT62-02: Majority-vote whole-pct prevents 1 unformatted FCF Conversion=105 from poisoning decimal rates, and standalone FCF Conversion=1.25 stays 125%", async () => {
    // Case A: 3 decimal rates (0.60, 0.60, 0.40) + 1 unformatted whole-pct FCF Conversion (105)
    const bA = buildCleanXlsxBytes([
      {
        name: "MixVotes",
        rows: [
          ["Vanguard Defense ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Funded Backlog", 60],
          ["Unfunded Backlog", 40],
          ["Total Ending Backlog", 100],
          ["Funded Backlog Share", 0.6],
          ["Fixed-Price (FFP) Contract Mix", 0.6],
          ["Cost-Plus Contract Mix", 0.4],
          ["Free Cash Flow", 105],
          ["GAAP Net Income", 100],
          ["FCF Conversion", 105],
        ],
      },
    ]);
    const rA = runDefenseAeroAudit({ xlsxModel: await parseXlsxBytes(bA, "a.xlsx") });
    expect(rA.failCount).toBe(0);
    expect(rA.checks.find((c) => c.accountKey === "DEF_FUNDED_RATIO_PROOF")?.status).toBe("PASS");
    expect(rA.checks.find((c) => c.accountKey === "DEF_CONTRACT_MIX_PROOF")?.status).toBe("PASS");
    expect(rA.checks.find((c) => c.accountKey === "DEF_FCF_CONV_PROOF")?.status).toBe("PASS");

    // Case B: Standalone unformatted decimal FCF Conversion = 1.25 (125%) -> MUST NOT divide by 100!
    const bB = buildCleanXlsxBytes([
      {
        name: "FcfDec",
        rows: [
          ["Vanguard Defense ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Free Cash Flow", 1250],
          ["GAAP Net Income", 1000],
          ["FCF Conversion", 1.25],
        ],
      },
    ]);
    const rB = runDefenseAeroAudit({ xlsxModel: await parseXlsxBytes(bB, "b.xlsx") });
    expect(rB.overallStatus).toBe("PASS");
    expect(rB.checks.find((c) => c.accountKey === "DEF_FCF_CONV_PROOF")?.status).toBe("PASS");
    expect(rB.checks.some((c) => c.accountKey === "DEF_LOW_FCF_CONV_WATCH")).toBe(false);
  });

  test("RT62-03: DEF_CONTRACT_MIX_PROOF allows FFP+CP+Commercial (<100%) and catches FFP+T&M / CP+T&M (>100%)", async () => {
    // 1. FFP 50% + CP 35% + Commercial 15% -> no false FAIL
    const bComm = buildCleanXlsxBytes([
      {
        name: "CommMix",
        rows: [
          ["Aerospace Defense ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Fixed-Price (FFP) Contract Mix", 0.5],
          ["Cost-Plus Contract Mix", 0.35],
          ["Commercial Contract Mix", 0.15],
          ["Funded Backlog", 60],
          ["Unfunded Backlog", 40],
          ["Total Ending Backlog", 100],
        ],
      },
    ]);
    const rComm = runDefenseAeroAudit({ xlsxModel: await parseXlsxBytes(bComm, "comm.xlsx") });
    expect(rComm.failCount).toBe(0);
    expect(rComm.checks.some((c) => c.accountKey === "DEF_CONTRACT_MIX_PROOF")).toBe(false);

    // 2. CP 60% + T&M 50% = 110% (no FFP) -> MUST FAIL DEF_CONTRACT_MIX_PROOF!
    const bOver = buildCleanXlsxBytes([
      {
        name: "OverMix",
        rows: [
          ["Defense Contractor ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Cost-Plus Contract Mix", 0.6],
          ["Time & Materials (T&M) Contract Mix", 0.5],
        ],
      },
    ]);
    const rOver = runDefenseAeroAudit({ xlsxModel: await parseXlsxBytes(bOver, "over.xlsx") });
    expect(rOver.checks.some((c) => c.accountKey === "DEF_CONTRACT_MIX_PROOF" && c.status === "FAIL")).toBe(true);
  });

  test("RT62-04 & RT62-05: Forward-loss reserve on profitable program FAILs, negative reserve FAILs, tight remaining-loss tol, implied cumRev, and DEF_EAC_CUM_REV_PROOF uses computed % complete & halts on cumCosts>EAC", async () => {
    // 1. Profitable program with non-zero Forward-Loss Reserve -> FAIL!
    const bProf = buildCleanXlsxBytes([
      {
        name: "ProfLoss",
        rows: [
          ["Defense Program ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Contract Value", 1000],
          ["Total Estimated EAC Cost", 800],
          ["Forward-Loss Reserve", 50],
        ],
      },
    ]);
    const rProf = runDefenseAeroAudit({ xlsxModel: await parseXlsxBytes(bProf, "prof.xlsx") });
    expect(rProf.checks.some((c) => c.accountKey === "DEF_FWD_LOSS_PROOF" && c.status === "FAIL")).toBe(true);

    // 2. Negative Forward-Loss Reserve (-200) -> FAIL DOMAIN_NEG
    const bNeg = buildCleanXlsxBytes([
      {
        name: "NegLoss",
        rows: [
          ["Defense Program ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Contract Value", 1000],
          ["Total Estimated EAC Cost", 1200],
          ["Forward-Loss Reserve", -200],
        ],
      },
    ]);
    const rNeg = runDefenseAeroAudit({ xlsxModel: await parseXlsxBytes(bNeg, "neg.xlsx") });
    expect(rNeg.checks.some((c) => c.accountKey === "FWD_LOSS_RES_ERR" && c.status === "FAIL")).toBe(true);

    // 3. Remaining unincurred loss = $5M on $5B loss contract with $0 reserve -> MUST FAIL (no $25M tol inflation!)
    const bTight = buildCleanXlsxBytes([
      {
        name: "TightTol",
        rows: [
          ["Defense Program ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Contract Value", 10000],
          ["Total Estimated EAC Cost", 15000],
          ["Cumulative Costs Incurred", 14985],
          ["Cumulative Program Revenue Recognized", 9990],
          ["Forward-Loss Reserve", 0],
        ],
      },
    ]);
    const rTight = runDefenseAeroAudit({ xlsxModel: await parseXlsxBytes(bTight, "tight.xlsx") });
    expect(rTight.checks.some((c) => c.accountKey === "DEF_FWD_LOSS_PROOF" && c.status === "FAIL")).toBe(true);

    // 4. Omitted Cum Rev still infers lossToDate (1080 - 900 = 180 -> remaining = 20 PASS!)
    const bImp = buildCleanXlsxBytes([
      {
        name: "ImpRev",
        rows: [
          ["Defense Program ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Contract Value", 1000],
          ["Total Estimated EAC Cost", 1200],
          ["Cumulative Costs Incurred", 1080],
          ["Forward-Loss Reserve", 20],
        ],
      },
    ]);
    const rImp = runDefenseAeroAudit({ xlsxModel: await parseXlsxBytes(bImp, "imp.xlsx") });
    expect(rImp.checks.find((c) => c.accountKey === "DEF_FWD_LOSS_PROOF")?.status).toBe("PASS");

    // 5. Broken reported Percent Complete (75% vs 60% actual) does NOT mask $150M overstated Cum Rev (750 vs 600)!
    const bMask = buildCleanXlsxBytes([
      {
        name: "MaskRev",
        rows: [
          ["Defense Program ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Contract Value", 1000],
          ["Cumulative Costs Incurred", 600],
          ["Total Estimated EAC Cost", 1000],
          ["Program Percent Complete", 0.75],
          ["Cumulative Program Revenue Recognized", 750],
        ],
      },
    ]);
    const rMask = runDefenseAeroAudit({ xlsxModel: await parseXlsxBytes(bMask, "mask.xlsx") });
    expect(rMask.checks.find((c) => c.accountKey === "DEF_EAC_PCT_COMPLETE_PROOF")?.status).toBe("FAIL");
    expect(rMask.checks.find((c) => c.accountKey === "DEF_EAC_CUM_REV_PROOF")?.status).toBe("FAIL");

    // 6. Cum Costs > Total EAC Cost emits CUM_COSTS_ERR and halts impossible 120% EAC proofs
    const bOverEac = buildCleanXlsxBytes([
      {
        name: "OverEac",
        rows: [
          ["Defense Program ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Contract Value", 1000],
          ["Cumulative Costs Incurred", 600],
          ["Total Estimated EAC Cost", 500],
          ["Program Percent Complete", 1.0],
          ["Cumulative Program Revenue Recognized", 1000],
        ],
      },
    ]);
    const rOverEac = runDefenseAeroAudit({ xlsxModel: await parseXlsxBytes(bOverEac, "overeac.xlsx") });
    expect(rOverEac.checks.some((c) => c.accountKey === "CUM_COSTS_ERR" && c.status === "FAIL")).toBe(true);
    expect(rOverEac.checks.some((c) => c.accountKey === "DEF_EAC_PCT_COMPLETE_PROOF")).toBe(false);
    expect(rOverEac.checks.some((c) => c.accountKey === "DEF_EAC_CUM_REV_PROOF")).toBe(false);
  });

  test("RT62-06, RT62-07, RT62-09, RT62-10, RT62-11, RT62-12, RT62-13 & RT62-14: Matchers, Construction rejection, Palantir GovCon allowance, Q1 FY25 / 3M / TTM, Book-to-Bill %, BRL/HK$ & negative NI watch", async () => {
    // 1. Construction/EPC MUST return INCOMPLETE
    const bEpc = buildCleanXlsxBytes([
      {
        name: "Bechtel_EPC",
        rows: [
          ["Bechtel Construction & EPC Model ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Contract Value", 1000],
          ["Cumulative Costs Incurred", 400],
          ["Total Estimated Cost at Completion", 800],
          ["Percent Complete", 0.5],
          ["Cumulative Revenue Recognized", 500],
        ],
      },
    ]);
    expect(runDefenseAeroAudit({ xlsxModel: await parseXlsxBytes(bEpc, "epc.xlsx") }).overallStatus).toBe("INCOMPLETE");

    // 2. Palantir GovCon SaaS + Funded/Unfunded + Total Funded and Unfunded Backlog + Adjusted FCF lower prio + FFP (%) + bare Revenue/OpInc + Book-to-Bill "120%" + Q1 FY25 + BRL currency
    const bGov = buildCleanXlsxBytes([
      {
        name: "GovCon_SaaS",
        rows: [
          ["Palantir GovCon SaaS (R$ in millions)"],
          ["Metric", "FY 2024", "TTM 2025", "Q1 FY25"],
          ["Beginning Total Backlog", 90, 115, 100],
          ["New Contract Orders", 120, 120, 30],
          ["Cost-Plus Total Revenue", 40, 40, 10],
          ["Revenue", 100, 100, 25],
          ["Book-to-Bill Ratio", "120%", "120%", "120%"],
          ["Funded Backlog", 60, 70, 65],
          ["Unfunded Backlog", 50, 65, 40],
          ["Total Funded and Unfunded Backlog", 110, 135, 105],
          ["Funded Backlog (%)", 60 / 110, 70 / 135, 65 / 105],
          ["Backlog-to-Revenue Coverage (yrs)", 9.9, 1.35, 1.05], // FY24 9.9 FAIL -> impliedBkCov uses computed 1.10!
          ["FFP (%)", 0.55, 0.55, 0.55],
          ["Cost-Plus (%)", 0.35, 0.35, 0.35],
          ["T&M (%)", 0.1, 0.1, 0.1],
          ["Adjusted Operating Margin", 0.25, 0.25, 0.25],
          ["Operating Income", 12, 12, 3],
          ["Operating Margin", 0.12, 0.12, 0.12],
          ["Operating Cash Flow", 20, 20, 5],
          ["CapEx", 5, 5, 1],
          ["Adjusted Free Cash Flow", 99, 99, 99],
          ["Free Cash Flow", 15, 15, 4],
          ["GAAP Net Income", -50, 16, 4], // Negative NI in FY24 -> NO spurious DEF_LOW_FCF_CONV_WATCH!
          ["FCF Conversion", -0.3, 15 / 16, 1.0],
        ],
      },
    ]);
    const rGov = runDefenseAeroAudit({ xlsxModel: await parseXlsxBytes(bGov, "govcon.xlsx") });
    expect(rGov.currency).toBe("BRL");
    expect(rGov.metrics.periodCount).toBe(3);
    // No false carryforward from FY 2024 -> TTM 2025!
    expect(rGov.checks.some((c) => c.accountKey === "DEF_BACKLOG_CARRY_PROOF")).toBe(false);
    // Only 1 intentional FAIL (FY24 Backlog Coverage 9.9 vs 1.10)
    expect(rGov.failCount).toBe(1);
    expect(rGov.schedule.find((s) => s.period === "FY 2024")?.backlogCoverageYrs).toBeCloseTo(1.1, 2);
    // No spurious DEF_LOW_FCF_CONV_WATCH on FY 2024 Net Income = -50!
    expect(rGov.checks.some((c) => c.accountKey === "DEF_LOW_FCF_CONV_WATCH" && c.period === "FY 2024")).toBe(false);
  });

  test("RT62-08, RT62-15, RT62-16 & RT62-18: LEGACY.IMSUM/IMPRODUCT matrix flattening, IMPOWER overflow #NUM!, Deal-Room materiality=0 & passedBkRoll cascade precision + mdCell escaping", async () => {
    const ctx = {
      currentSheet: "S",
      getCellValue: (_s: string, c: number, r: number) => ({
        status: "OK" as const,
        value: c === 1 && r === 1 ? "3+4i" : c === 1 && r === 2 ? "1+2i" : null,
      }),
    };
    expect(evaluateFormula("=LEGACY.IMSUM(VSTACK(A1,A2))", ctx)).toEqual({ status: "OK", value: "4+6i" });
    expect(evaluateFormula("=LEGACY.IMSUM(HSTACK(A1,A2))", ctx)).toEqual({ status: "OK", value: "4+6i" });
    expect(evaluateFormula("=LEGACY.IMPRODUCT(VSTACK(A1,A2))", ctx)).toEqual({ status: "OK", value: "-5+10i" });
    expect(evaluateFormula('=IMPOWER("2+i","1E309")', ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=IMPRODUCT(1,)", ctx)).toEqual({ status: "OK", value: "1" });
    expect(evaluateFormula("=LEGACY.IMPRODUCT(1,)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // Deal-Room RT62-15: Under materiality=0, Backlog Coverage off by 0.04 yrs is NOT falsely demoted!
    const casBytes = buildCleanXlsxBytes([
      {
        name: "Def_Cascade",
        rows: [
          ["Vanguard Defense ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Funded Backlog", 60],
          ["Unfunded Backlog", 60],
          ["Total Ending Backlog", 999],
          ["Defense Revenue", 40],
          ["Backlog-to-Revenue Coverage (yrs)", 3.04], // off by 0.04 yrs from true 120/40 = 3.00 -> independent break under materiality=0!
        ],
      },
    ]);
    const deal = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(casBytes, "cas.xlsx") }, { materiality: 0 });
    const covFlag = deal.redFlags.find((f) => f.pillar === "DEFENSE_AERO_CONTRACTS" && f.title.includes("Coverage"));
    expect(covFlag?.priority).toBe("CRITICAL");

    // RT62-16: mdCell escapes <, >, `
    const md = buildDealRoomMemoMarkdown(deal, { clientName: "<script>`x`</script>" });
    expect(md).toContain("&lt;script&gt;\\`x\\`&lt;/script&gt;");
  });
});
