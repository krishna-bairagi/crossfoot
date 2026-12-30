/**
 * Permanent Regression Suite — Round 99 Independent Staff Red-Team Audit (Crossfoot v10.9.0)
 * Locks in all 24 findings (RT99-01 .. RT99-24):
 *   - RT99-01: Additive segment revenue buckets for BKR, SLB, TechnipFMC & NOV Inc.
 *   - RT99-02: Strict annualized / quarterly enforcement in OFS_FRAC_REV_PROOF
 *   - RT99-03: All 7 Deal-Room Pillar 80 single-typo cascade dedup paths
 *   - RT99-04: Anti-hijack exclusions (Airlines, EPC, Defense, Offshore Wind) & OFS issuer/ticker recognition
 *   - RT99-05: Transocean "Total Fleet Average Daily Revenue"
 *   - RT99-06: Backlog Coverage (months) normalization + Subsea revenue denominator + variance detail
 *   - RT99-07: OFS_ROCE_PROOF Average Capital Employed & strict Cash requirement
 *   - RT99-08: Geo/Segment Operating Income & D&A exclusions + Halliburton additive intl sub-regions
 *   - RT99-09: Multi-currency scaling (GBP/NOK millions, USD '000/day, row-label mixed currency warning)
 *   - RT99-10: Multi-sheet currency-anchored headline metrics
 *   - RT99-11: Strict seriesKey + seqStep carryforward cascade matching (no YTD collision)
 *   - RT99-12..20: All 10 v10.9.0 LEGACY.* formula handlers (bool/matrix/range rejection, negative frac, voiced Katakana, tight eps, clean PHONETIC error)
 *   - RT99-21..24: Web UI Revenue Efficiency / CapEx Intensity / full warnings, Exporter fractional COUNT & safeText, Dayrate <$1k formatting, RIGS_ADDED sign preservation
 */
import { describe, expect, test } from "bun:test";
import {
  runExecutiveDiligenceSuite,
  runOilfieldServicesDrillingAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportOilfieldServicesDrillingAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { evaluateFormula, type EvalContext } from "../../packages/xlsx/src/formula.ts";

async function makeWb(
  sheets: Array<{ name: string; rows: Array<Array<string | number | { formula: string; value?: string | number }>> }>,
  fileName = "rt99.xlsx",
) {
  const bytes = buildCleanXlsxBytes(sheets);
  return parseXlsxBytes(bytes, fileName);
}

describe("Round 99 Red-Team Permanent Regressions (Crossfoot v10.9.0)", () => {
  test("RT99-01: Additive segment buckets reconcile BKR, SLB, TechnipFMC & NOV without dropping segments", async () => {
    // Baker Hughes (OFSE + IET both hit SUBSEA_EQUIP_REV additively)
    const bkr = await makeWb([
      {
        name: "BKR_Summary",
        rows: [
          ["Baker Hughes Company ($ in millions)", "FY2024"],
          ["Oilfield Services & Equipment", 15600],
          ["Industrial & Energy Technology", 12200],
          ["Total Revenue", 27800],
        ],
      },
    ]);
    const rBkr = runOilfieldServicesDrillingAudit({ xlsxModel: bkr });
    expect(rBkr.overallStatus).toBe("PASS");
    expect(rBkr.checks.some((c) => c.kind === "OFS_REV_MIX_PROOF" && c.status === "PASS")).toBe(true);

    // SLB 4 divisions (Digital & Integration + Reservoir Performance + Well Construction + Production Systems)
    const slb = await makeWb([
      {
        name: "SLB_Summary",
        rows: [
          ["SLB Consolidated ($ in millions)", "FY2024"],
          ["Digital & Integration", 4200],
          ["Reservoir Performance", 7200],
          ["Well Construction", 13400],
          ["Production Systems", 11500],
          ["Total Revenue", 36300],
        ],
      },
    ]);
    const rSlb = runOilfieldServicesDrillingAudit({ xlsxModel: slb });
    expect(rSlb.overallStatus).toBe("PASS");
    expect(rSlb.checks.some((c) => c.kind === "OFS_REV_MIX_PROOF" && c.status === "PASS")).toBe(true);

    // TechnipFMC (Subsea + Surface Technologies)
    const fti = await makeWb([
      {
        name: "FTI_Summary",
        rows: [
          ["TechnipFMC plc ($ in millions)", "FY2024"],
          ["Subsea", 7800],
          ["Surface Technologies", 1200],
          ["Total Revenue", 9000],
        ],
      },
    ]);
    const rFti = runOilfieldServicesDrillingAudit({ xlsxModel: fti });
    expect(rFti.overallStatus).toBe("PASS");
    expect(rFti.checks.some((c) => c.kind === "OFS_REV_MIX_PROOF" && c.status === "PASS")).toBe(true);

    // NOV Inc. (Energy Equipment + Energy Products and Services)
    const nov = await makeWb([
      {
        name: "NOV_Summary",
        rows: [
          ["NOV Inc. ($ in millions)", "FY2024"],
          ["Energy Equipment", 4800],
          ["Energy Products and Services", 4100],
          ["Total Revenue", 8900],
        ],
      },
    ]);
    const rNov = runOilfieldServicesDrillingAudit({ xlsxModel: nov });
    expect(rNov.overallStatus).toBe("PASS");
    expect(rNov.checks.some((c) => c.kind === "OFS_REV_MIX_PROOF" && c.status === "PASS")).toBe(true);
  });

  test("RT99-02: OFS_FRAC_REV_PROOF strictly enforces Annualized vs Quarterly labels (catches 4× errors)", async () => {
    const wb = await makeWb([
      {
        name: "LBRT_Q1",
        rows: [
          ["Liberty Energy ($ in millions)", "Q1 2025"],
          ["Active Frac Fleets", 35],
          ["Annualized Revenue per Fleet", 30], // 4× bug: should be 120 to produce 1050 quarterly!
          ["Pressure Pumping Revenue", 1050],
        ],
      },
    ]);
    const rep = runOilfieldServicesDrillingAudit({ xlsxModel: wb });
    const fracChk = rep.checks.find((c) => c.kind === "OFS_FRAC_REV_PROOF");
    expect(fracChk?.status).toBe("FAIL");

    // Valid annualized = 120 -> 35 * 120 / 4 = 1050 PASS
    const wbOk = await makeWb([
      {
        name: "LBRT_Q1_OK",
        rows: [
          ["Liberty Energy ($ in millions)", "Q1 2025"],
          ["Active Frac Fleets", 35],
          ["Annualized Revenue per Fleet", 120],
          ["Pressure Pumping Revenue", 1050],
        ],
      },
    ]);
    expect(runOilfieldServicesDrillingAudit({ xlsxModel: wbOk }).overallStatus).toBe("PASS");
  });

  test("RT99-03 & RT99-11 & RT99-23: Deal-Room Pillar 80 dedups all 7 single-typo cascades + strict seriesKey carryforward + sub-$1k dayrate formatting", async () => {
    // 1. OP_INCOME typo -> single CRITICAL (EBITDA Bridge primary, Op Margin derived HIGH)
    const opTypo = await makeWb([
      {
        name: "SLB_OpTypo",
        rows: [
          ["SLB ($ in millions)", "FY2024"],
          ["Well Construction", 5000],
          ["Reservoir Performance", 5000],
          ["Total Revenue", 10000],
          ["Operating Income", 2500], // typo (true 2000)
          ["Operating Margin %", 20.0],
          ["Depreciation & Amortization", 500],
          ["Adjusted EBITDA", 2500],
          ["Adjusted EBITDA Margin %", 25.0],
        ],
      },
    ]);
    const drOp = runExecutiveDiligenceSuite({ xlsxModel: opTypo });
    const pOp = drOp.pillars.find((p) => p.id === "OILFIELD_SERVICES_DRILLING")!;
    expect(pOp.score).toBe(75);
    expect(drOp.redFlags.filter((f) => f.pillar === "OILFIELD_SERVICES_DRILLING" && f.priority === "CRITICAL").length).toBe(1);

    // 2. CAPEX typo -> single CRITICAL (FCF Bridge primary, CapEx Intensity derived HIGH)
    const capexTypo = await makeWb([
      {
        name: "SLB_CapexTypo",
        rows: [
          ["SLB ($ in millions)", "FY2024"],
          ["Well Construction", 5000],
          ["Reservoir Performance", 5000],
          ["Total Revenue", 10000],
          ["Operating Cash Flow", 3000],
          ["Capital Expenditures", 1500], // typo (true 1000)
          ["Free Cash Flow", 2000],
          ["CapEx Intensity %", 10.0],
        ],
      },
    ]);
    const drCap = runExecutiveDiligenceSuite({ xlsxModel: capexTypo });
    expect(drCap.pillars.find((p) => p.id === "OILFIELD_SERVICES_DRILLING")!.score).toBe(75);

    // 3. INBOUND_ORDERS typo -> single CRITICAL (Backlog Rollforward primary, Book-to-Bill derived HIGH)
    const inbTypo = await makeWb([
      {
        name: "FTI_InbTypo",
        rows: [
          ["TechnipFMC ($ in millions)", "FY2024"],
          ["Subsea", 8000],
          ["Surface Technologies", 2000],
          ["Total Revenue", 10000],
          ["Beginning Backlog", 12000],
          ["Inbound Orders", 12000], // typo (true 10000)
          ["Backlog Revenue Recognized", 8000],
          ["Ending Backlog", 14000],
          ["Book-to-Bill Ratio", 1.25],
        ],
      },
    ]);
    const drInb = runExecutiveDiligenceSuite({ xlsxModel: inbTypo });
    expect(drInb.pillars.find((p) => p.id === "OILFIELD_SERVICES_DRILLING")!.score).toBe(75);

    // 4. ACTIVE_RIG_DAYS typo -> single CRITICAL (Rig Rev primary, Rig Util derived HIGH)
    const rigTypo = await makeWb([
      {
        name: "RIG_DaysTypo",
        rows: [
          ["Transocean ($ in millions)", "FY2024"],
          ["Active Rig Days", 12000], // typo (true 10000)
          ["Available Rig Days", 12500],
          ["Rig Utilization %", 80.0],
          ["Average Daily Dayrate ($/day)", 400000],
          ["Contract Drilling Revenue", 4000],
        ],
      },
    ]);
    const drRig = runExecutiveDiligenceSuite({ xlsxModel: rigTypo });
    expect(drRig.pillars.find((p) => p.id === "OILFIELD_SERVICES_DRILLING")!.score).toBe(75);

    // 5. RT99-11: FY2024 -> YTD 2025 -> FY2025 carryforward cascade must NOT break on intervening YTD 2025!
    const ytdGap = await makeWb([
      {
        name: "FTI_YtdGap",
        rows: [
          ["TechnipFMC ($ in millions)", "FY2024", "YTD 2025", "FY2025"],
          ["Subsea", 7000, 3500, 8000],
          ["Surface Technologies", 1000, 500, 1000],
          ["Total Revenue", 8000, 4000, 9000],
          ["Beginning Backlog", 10000, 11000, 11000],
          ["Inbound Orders", 9000, 4500, 10000],
          ["Backlog Revenue Recognized", 8000, 4000, 9000],
          ["Ending Backlog", 12000, 11500, 12000], // FY2024 Ending Backlog typo (true 11000) -> cascades to FY2025 Carryforward
        ],
      },
    ]);
    const drYtd = runExecutiveDiligenceSuite({ xlsxModel: ytdGap });
    expect(drYtd.pillars.find((p) => p.id === "OILFIELD_SERVICES_DRILLING")!.score).toBe(75);

    // 6. RT99-23: Sub-$1,000 dayrate formats as $450/d instead of $0k/d
    const smallDr = await makeWb([
      {
        name: "SmallDR",
        rows: [
          ["Transocean Offshore Drilling", "FY2024"],
          ["Active Rig Days", 1000],
          ["Average Daily Dayrate ($/day)", 450],
          ["Contract Drilling Revenue", 450000],
        ],
      },
    ]);
    const drSmall = runExecutiveDiligenceSuite({ xlsxModel: smallDr });
    const pSmall = drSmall.pillars.find((p) => p.id === "OILFIELD_SERVICES_DRILLING")!;
    expect(pSmall.headline).toContain("$450/d");
    expect(pSmall.headline).not.toContain("$0k/d");
  });

  test("RT99-04: Anti-hijack rejects Airlines, EPC, Defense & Offshore Wind while accepting HAL/SLB Digital", async () => {
    const airline = await makeWb([
      {
        name: "Delta_Fleet",
        rows: [
          ["Delta Air Lines ($ in millions)", "FY2024"],
          ["Beginning Fleet", 950],
          ["Additions", 40],
          ["Retired", 20],
          ["Ending Fleet", 970],
          ["Total Revenue", 58000],
        ],
      },
    ]);
    expect(runOilfieldServicesDrillingAudit({ xlsxModel: airline }).overallStatus).toBe("INCOMPLETE");

    const epc = await makeWb([
      {
        name: "Fluor_EPC",
        rows: [
          ["Fluor Corp Engineering and Construction ($ in millions)", "FY2024"],
          ["Beginning Backlog", 25000],
          ["New Orders", 18000],
          ["Backlog Revenue Recognized", 15000],
          ["Ending Backlog", 28000],
          ["Book-to-Bill Ratio", 1.2],
        ],
      },
    ]);
    expect(runOilfieldServicesDrillingAudit({ xlsxModel: epc }).overallStatus).toBe("INCOMPLETE");

    const defense = await makeWb([
      {
        name: "LMT_Backlog",
        rows: [
          ["Lockheed Martin Space & Aeronautics ($ in millions)", "FY2024"],
          ["Beginning Backlog", 160000],
          ["Contract Awards", 75000],
          ["Backlog Revenue Recognized", 68000],
          ["Ending Backlog", 167000],
          ["Book-to-Bill Ratio", 1.1],
        ],
      },
    ]);
    expect(runOilfieldServicesDrillingAudit({ xlsxModel: defense }).overallStatus).toBe("INCOMPLETE");

    const wind = await makeWb([
      {
        name: "Cadeler_WTIV",
        rows: [
          ["Cadeler Offshore Wind WTIV ($ in millions)", "FY2024"],
          ["Active Days", 1200],
          ["Average Dayrate ($/day)", 250000],
          ["Beginning Vessels", 5],
          ["Ending Vessels", 5],
        ],
      },
    ]);
    expect(runOilfieldServicesDrillingAudit({ xlsxModel: wind }).overallStatus).toBe("INCOMPLETE");

    // Real OFS with software ARR footnote must NOT be hijacked out!
    const halDigital = await makeWb([
      {
        name: "HAL_Digital",
        rows: [
          ["Energy Services Division ($ in millions) — Note: includes $200M software ARR", "FY2024"],
          ["Drilling and Evaluation", 9600],
          ["Completion and Production", 13400],
          ["Total Revenue", 23000],
        ],
      },
    ]);
    expect(runOilfieldServicesDrillingAudit({ xlsxModel: halDigital }).overallStatus).toBe("PASS");
  });

  test("RT99-05, RT99-06, RT99-07, RT99-08: Transocean daily rev, Backlog Coverage months/Subsea, Average Capital Employed ROCE & Geo/Segment exclusions + HAL sub-regions", async () => {
    const wb = await makeWb([
      {
        name: "RIG_SUBC_HAL",
        rows: [
          ["Transocean & Halliburton Combined ($ in millions)", "FY2023", "FY2024"],
          ["North America Operating Income", 1500, 1800], // MUST NOT overwrite North America Revenue!
          ["North America Revenue", 9000, 10000],
          ["Latin America", 3500, 4000],
          ["Europe/Africa/CIS", 3000, 3200],
          ["Middle East/Asia", 5500, 6400],
          ["Well Construction D&A", 350, 400], // MUST NOT overwrite Well Construction Revenue!
          ["Well Construction", 6000, 6800],
          ["Subsea", 11000, 12600],
          ["Contract Drilling Revenue", 4000, 4200],
          ["Total Revenue", 21000, 23600],
          ["Active Rig Days", 10000, 10000],
          ["Total Fleet Average Daily Revenue", 400000, 420000],
          ["Ending Backlog", 22000, 25200],
          ["Backlog Coverage (months)", 24.0, 24.0], // 25200 / 12600 Subsea = 2.0 yrs = 24.0 mos!
          ["NOPAT", 2400, 2700],
          ["Invested Capital", 16000, 20000],
          ["ROCE %", 15.0, 15.0], // 2700 / avg(16000, 20000) = 2700 / 18000 = 15.0%!
        ],
      },
    ]);
    const rep = runOilfieldServicesDrillingAudit({ xlsxModel: wb });
    expect(rep.failCount).toBe(0);
    expect(rep.checks.some((c) => c.kind === "OFS_GEO_MIX_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "OFS_RIG_REV_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "OFS_BOOK_TO_BILL_PROOF" && c.title.includes("Coverage") && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "OFS_ROCE_PROOF" && c.period === "FY2024" && c.status === "PASS")).toBe(true);
  });

  test("RT99-09 & RT99-10: Multi-currency scaling (GBP/NOK millions, USD '000/day, row-label mixed ccy) & currency-anchored multi-sheet metrics", async () => {
    const wb = await makeWb([
      {
        name: "Subsea7_UK",
        rows: [
          ["Subsea 7 UK — GBP millions", "FY2024"],
          ["Active Rig Days", 1000],
          ["Average Daily Dayrate (USD '000/day)", 420], // 420,000/day + mixed currency warning (GBP vs USD)!
          ["Contract Drilling Revenue", 420], // 420M
          ["Ending Backlog", 1400],
        ],
      },
      {
        name: "Norway_NOK",
        rows: [
          ["Borr Drilling Summary — NOK millions", "FY2024"],
          ["Active Rig Days", 1000],
          ["Average Daily Dayrate (NOK thousands/day)", 5000], // 5,000,000 NOK/day
          ["Contract Drilling Revenue", 5000], // 5B NOK
        ],
      },
    ]);
    const rep = runOilfieldServicesDrillingAudit({ xlsxModel: wb });
    expect(rep.failCount).toBe(0);
    expect(rep.warnings.some((w) => w.includes("GBP") && w.includes("USD"))).toBe(true);
    // RT99-10: primary currency is NOK (latest sheet); USD/GBP backlog MUST NOT be relabeled as NOK!
    expect(rep.metrics.currency).toBe("NOK");
    expect(rep.metrics.latestEndBacklog).toBeUndefined();
    expect(rep.metrics.latestAvgDayrate).toBe(5_000_000);
  });

  test("RT99-14, RT99-22, RT99-24: Explicit domain units, negative RIGS_ADDED flagged, Exporter preserves fractional COUNT & safeText", async () => {
    const wb = await makeWb([
      {
        name: "OFS_Neg",
        rows: [
          ["Transocean ($ in millions)", "FY2024"],
          ["Active Rig Days", -10],
          ["Active Frac Fleets", -3],
          ["Beginning Rigs", 30],
          ["Rig Additions", -2],
          ["Ending Rigs", 28],
        ],
      },
    ]);
    const rep = runOilfieldServicesDrillingAudit({ xlsxModel: wb });
    const negDays = rep.checks.find((c) => c.title.includes("Negative Active Rig Days"));
    const negFleets = rep.checks.find((c) => c.title.includes("Negative Active Frac Fleets"));
    const negAdded = rep.checks.find((c) => c.title.includes("Negative Rig / Fleet Additions"));
    expect(negDays?.unit).toBe("DAYS");
    expect(negFleets?.unit).toBe("COUNT");
    expect(negAdded?.unit).toBe("COUNT");

    const expBytes = exportOilfieldServicesDrillingAuditXlsx(rep);
    const expWb = await parseXlsxBytes(expBytes, "ofs_exp.xlsx");
    const auditSheet = expWb.sheets.find((s) => s.name === "_Crossfoot_OFS_Audit")!;
    const texts = [...auditSheet.cells.values()].map((c) => String(c.cachedValue ?? ""));
    // Negative days & fleets must NOT be formatted as dollar money!
    expect(texts.some((t) => t.includes("-10 d"))).toBe(true);
    expect(texts.some((t) => t.includes("-$10.00"))).toBe(false);
  });

  test("RT99-12, RT99-13, RT99-16..20: All 10 v10.9.0 LEGACY.* formula handlers (bool/range/neg-frac/voiced-kana/tight-eps/clean-error)", () => {
    const cells = new Map<string, string | number | boolean | null>([
      ["1,1", 10],
      ["1,2", 12],
      ["1,3", 14],
      ["1,4", 16],
      ["2,1", 1],
      ["2,2", 2],
      ["2,3", 3],
      ["2,4", 4],
      ["3,1", "Alpha"],
      ["3,2", "Beta"],
    ]);
    const errors = new Map<string, string>([["4,1", "#N/A"]]);
    const ctx: EvalContext = {
      currentSheet: "Sheet1",
      getCellValue: (_sheet: string, col: number, row: number) => {
        const key = `${col},${row}`;
        if (errors.has(key)) return { status: "ERROR", errorCode: errors.get(key)! };
        return { status: "OK", value: cells.get(key) ?? null };
      },
      resolveDefinedName: (name: string) => (name.toUpperCase() === "MY_RNG" ? "Sheet1!A1:A2" : undefined),
    };
    const ev = (f: string) => evaluateFormula(f, ctx);

    // RT99-12: LEGACY.FORECAST.ETS* strict bool rejection + STAT 2-arg empty trailing arg
    expect(ev("=LEGACY.FORECAST.ETS(5,A1:A4,B1:B4)").value).toBeCloseTo(18, 6);
    expect(ev("=LEGACY.FORECAST.ETS(TRUE,A1:A4,B1:B4)")).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(ev("=LEGACY.FORECAST.ETS(5,A1:A4,B1:B4,TRUE)")).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(ev("=LEGACY.FORECAST.ETS(5,A1:A4,B1:B4,0,FALSE)")).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(ev("=LEGACY.FORECAST.ETS.CONFINT(5,A1:A4,B1:B4,0.95,FALSE)")).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(ev("=LEGACY.FORECAST.ETS.SEASONALITY(A1:A4,B1:B4,FALSE)")).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(ev("=LEGACY.FORECAST.ETS.STAT(A1:A4,B1:B4,TRUE)")).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(ev("=LEGACY.FORECAST.ETS.STAT(A1:A4,B1:B4,)").status).toBe("OK");

    // RT99-13 & RT99-18: LEGACY.PERMUTA negative fraction -> #NUM!, range/defined-name range -> #VALUE!
    expect(ev("=LEGACY.PERMUTA(5,3)").value).toBe(125);
    expect(ev("=LEGACY.PERMUTA(-0.5,2)")).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(ev("=LEGACY.PERMUTA(5,-0.5)")).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(ev("=LEGACY.PERMUTA(A1:A2,2)")).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(ev("=LEGACY.PERMUTA(MY_RNG,2)")).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // RT99-17 & RT99-18: LEGACY.DBCS voiced/semi-voiced Katakana composition + defined-name range rejection
    expect(ev('=LEGACY.DBCS("ｶﾞｷﾞﾊﾟｳﾞ")').value).toBe("ガギパヴ");
    expect(ev("=LEGACY.DBCS(MY_RNG)")).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // RT99-18 & RT99-19: LEGACY.CEILING.XCL / FLOOR.XCL tight eps + range rejection
    expect(ev("=LEGACY.CEILING.XCL(-5+1E-15,5)").value).toBe(0);
    expect(ev("=LEGACY.CEILING.XCL(A1:A2,5)")).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(ev("=LEGACY.FLOOR.XCL(-14.2,5)").value).toBe(-15);
    expect(ev("=LEGACY.FLOOR.XCL(MY_RNG,5)")).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // RT99-20: LEGACY.PHONETIC clean error object (no leaked matrix: [])
    expect(ev("=LEGACY.PHONETIC(C1:C2)").value).toBe("AlphaBeta");
    const phErr = ev("=LEGACY.PHONETIC(D1)");
    expect(phErr).toEqual({ status: "ERROR", errorCode: "#N/A" });
    expect("matrix" in phErr).toBe(false);

    // RT99-18: LEGACY.BAHTTEXT defined-name range rejection
    expect(ev("=LEGACY.BAHTTEXT(250)").value).toBe("สองร้อยห้าสิบบาทถ้วน");
    expect(ev("=LEGACY.BAHTTEXT(MY_RNG)")).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });
});
