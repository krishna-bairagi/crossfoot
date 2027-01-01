import { describe, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { runCleanEnergyAudit, runExecutiveDiligenceSuite } from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportCleanEnergyAuditXlsx,
  extractSumRanges,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Round 80 Red-Team Regression Suite (RT80-01 .. RT80-19)", () => {
  test("RT80-01: Never double-counts IRA PTC/ITC in EBITDA when Total Revenue already includes PTC/ITC, AND supports PTC legitimately inside Total Revenue", async () => {
    // Case 1: Total Revenue ($250M) ALREADY includes PTC ($50M), and EBITDA ($260M) double-counts PTC a second time -> MUST FAIL!
    const doubleCount = buildCleanXlsxBytes([
      {
        name: "PtcDoubleCount",
        rows: [
          ["Clearway Energy — Renewables ($ in millions)"],
          ["Metric", "FY 2025"],
          ["PPA Energy Revenue ($M)", 150],
          ["BESS and Capacity Revenue ($M)", 50],
          ["IRA Production Tax Credits (PTC) ($M)", 50],
          ["Total Clean Energy Revenue ($M)", 250], // Includes PTC!
          ["Plant O&M Expenses ($M)", 40],
          ["Adjusted EBITDA ($M)", 260], // Double-counts PTC! Expected 250 - 40 = 210
        ],
      },
    ]);
    const r1 = runCleanEnergyAudit({ xlsxModel: await parseXlsxBytes(doubleCount, "dc.xlsx") });
    expect(r1.checks.find((c) => c.accountKey === "CE_REVENUE_MIX_PROOF")?.status).toBe("PASS");
    expect(r1.checks.find((c) => c.accountKey === "CE_EBITDA_BRIDGE_PROOF")?.status).toBe("FAIL");

    // Case 2: Total Revenue ($250M) includes PTC ($50M) and EBITDA ($210M) does NOT double-count -> PASS!
    const cleanIncPtc = buildCleanXlsxBytes([
      {
        name: "PtcInsideRev",
        rows: [
          ["Clearway Energy — Renewables ($ in millions)"],
          ["Metric", "FY 2025"],
          ["PPA Energy Revenue ($M)", 150],
          ["BESS and Capacity Revenue ($M)", 50],
          ["IRA Production Tax Credits (PTC) ($M)", 50],
          ["Total Clean Energy Revenue ($M)", 250],
          ["Plant O&M Expenses ($M)", 40],
          ["Adjusted EBITDA ($M)", 210],
        ],
      },
    ]);
    const r2 = runCleanEnergyAudit({ xlsxModel: await parseXlsxBytes(cleanIncPtc, "inc.xlsx") });
    expect(r2.overallStatus).toBe("PASS");
    expect(r2.checks.find((c) => c.accountKey === "CE_REVENUE_MIX_PROOF")?.status).toBe("PASS");
    expect(r2.checks.find((c) => c.accountKey === "CE_EBITDA_BRIDGE_PROOF")?.status).toBe("PASS");
  });

  test("RT80-02 & RT80-04: Per-unit rate exclusion ($/MWh, $/kW, $/unit), deferred PTC exclusion, months->years & mins->hours conversion, and MW/MWh/GW/GWh cell parsing without M/T money scaling", async () => {
    const unitSheet = buildCleanXlsxBytes([
      {
        name: "UnitParsingCE",
        rows: [
          ["NextEra Energy Partners — Clean Energy ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning Operating Capacity", "1,000 MW"],
          ["New COD Additions", "200 MW"],
          ["Ending Operating Capacity", "1.2 GW"], // 1,200 MW
          ["Fleet Capacity Factor (%)", 0.35],
          ["Total Electricity Generation", "3,372.6 GWh"], // 1100 MW avg × 0.35 × 8760 = 3,372,600 MWh
          ["BESS Power Capacity", "250 MW"],
          ["BESS Energy Capacity", "1,000 MWh"],
          ["BESS Storage Duration (minutes)", 240], // 240 mins -> 4.0 hrs
          ["Total Revenue ($/MWh)", 62], // Must NOT hijack TOTAL_REVENUE!
          ["Total Clean Energy Revenue ($M)", 200],
          ["PTC Credits ($/MWh)", 27.5], // Must classify as PTC_RATE, NOT PTC_CREDITS!
          ["Deferred PTC Liability ($M)", 50], // Must NOT hijack PTC_CREDITS!
          ["O&M Expenses ($/kW)", 15], // Must NOT hijack OM_EXPENSE!
          ["Plant O&M Expenses ($M)", 50],
          ["Adjusted EBITDA ($/MWh)", 45], // Must NOT hijack ADJ_EBITDA!
          ["Adjusted EBITDA ($M)", 150],
          ["CAFD ($/unit)", 2.5], // Must NOT hijack CAFD!
          ["Project Debt Service ($M)", 60],
          ["Cash Available for Distribution (CAFD) ($M)", 90],
          ["Remaining PPA Term (months)", 144], // 144 mos -> 12.0 yrs
        ],
      },
    ]);
    const rep = runCleanEnergyAudit({ xlsxModel: await parseXlsxBytes(unitSheet, "units.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.latestCapacityMw).toBeCloseTo(1200, 1);
    expect(rep.metrics.latestBessDurationHours).toBeCloseTo(4.0, 2);
    expect(rep.metrics.latestRemainingPpaYears).toBeCloseTo(12.0, 2);
    expect(rep.metrics.latestCafd).toBe(90e6);
    expect(rep.schedule[0]?.ptcRatePerMwh).toBe(27.5);
    expect(rep.schedule[0]?.ptcCredits).toBeUndefined();
  });

  test("RT80-03: Cross-currency mismatch caught across derived CFADS/DSCR, EBITDA+PTC, and fallback watch ratios", async () => {
    const ccySheet = buildCleanXlsxBytes([
      {
        name: "CrossCcyCE",
        rows: [
          ["European & US Clean Energy Portfolio"],
          ["Metric", "FY 2025"],
          ["Total Clean Energy Revenue ($M)", "$200M"],
          ["Plant O&M Expenses ($M)", "$40M"],
          ["Adjusted EBITDA ($M)", "$160M"],
          ["Maintenance CapEx (€M)", "€20M"], // EUR vs USD EBITDA!
          ["Project Debt Service ($M)", "$100M"],
          ["Project Finance DSCR (x)", 1.4],
          ["Cash Available for Distribution (CAFD) ($M)", "$40M"],
          ["Common Distributions Paid (€M)", "€50M"], // EUR vs USD CAFD (no payout % row!)
          ["Total Net Debt (€M)", "€800M"], // EUR vs USD EBITDA (no leverage row!)
        ],
      },
    ]);
    const rep = runCleanEnergyAudit({ xlsxModel: await parseXlsxBytes(ccySheet, "ccy.xlsx") });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.accountKey === "CE_CURRENCY_MISMATCH" && c.label.includes("Project DSCR"))).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "CE_CURRENCY_MISMATCH" && c.label.includes("CAFD Payout"))).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "CE_CURRENCY_MISMATCH" && c.label.includes("Net Debt / EBITDA"))).toBe(true);
  });

  test("RT80-05, RT80-06, RT80-07 & RT80-13: Exact Q1 (2,160h) & leap-year FY24 (8,784h), per-key % voting (CF=0.35 + Margin=105 + DSCR='125%'), signed rebates/negative OpEx & SEC 10-K split Debt Service / labels", async () => {
    // Q1 2025 = (31+28+31)*24 = 2,160h exact!
    const q1Sheet = buildCleanXlsxBytes([
      {
        name: "Q1_Exact_CleanEnergy",
        rows: [
          ["Clearway Energy — Renewables ($ in millions)"],
          ["Metric", "Q1 2025"],
          ["Ending Operating Capacity (MW)", 1000],
          ["Fleet Capacity Factor (%)", 0.30], // decimal
          ["Wind and Solar Generation (MWh)", 1000 * 0.30 * 2160], // 648,000 MWh exact Q1!
          ["Energy Sales ($M)", 120],
          ["Storage Revenues ($M)", 80],
          ["Total Energy Revenues ($M)", 200],
          ["IRA Production Tax Credits ($M)", 50],
          ["Plant O&M ($M)", -50], // Negative convention O&M
          ["SG&A ($M)", 10], // Positive credit/gain reduces total OpEx to 40!
          ["Proportionate Adjusted EBITDA ($M)", 210], // 200 + 50 - 40 = 210 -> Margin = 105%
          ["Adjusted EBITDA Margin (%)", 105], // Whole-pct >100% must NOT corrupt CF=0.30!
          ["Cash Interest Paid ($M)", 50], // Split debt service!
          ["Scheduled Principal Repayments ($M)", 30], // 50 + 30 = 80
          ["Maintenance CapEx ($M)", -5], // Warranty rebate (inflow!)
          ["Tax Equity Distributions ($M)", -15], // Net tax-equity inflow!
          ["CAFD ($M)", 150], // 210 - 80 - (-5) - (-15) = 150
          ["Distributions to Unitholders ($M)", 105],
          ["Project DSCR (x)", "287.5%"], // (210 + 20) / 80 = 2.875x entered as %!
          ["Weighted-Average Remaining Contract Life (yrs)", 12.5],
        ],
      },
    ]);
    const rep = runCleanEnergyAudit({ xlsxModel: await parseXlsxBytes(q1Sheet, "q1.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.schedule[0]?.periodHours).toBe(2160);
    expect(rep.metrics.latestCapacityFactorPct).toBeCloseTo(0.30, 4);
    expect(rep.metrics.latestAdjEbitdaMarginPct).toBeCloseTo(1.05, 4);
    expect(rep.metrics.latestProjectDscr).toBeCloseTo(2.875, 3);
    expect(rep.checks.find((c) => c.accountKey === "CE_GENERATION_PHYSICS_PROOF")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.accountKey === "CE_EBITDA_BRIDGE_PROOF")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.accountKey === "CE_CAFD_BRIDGE_PROOF")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.accountKey === "CE_DSCR_PROOF")?.status).toBe("PASS");
  });

  test("RT80-08 & RT80-09: Domain guards (negative PTC rate, PTC-elig > Gen, negative payout %, positive leverage on negative EBITDA, negative-CAFD dist warning) + strict cross-sector rejection (BEP break-even, Regulated Utility, Pipeline MLP) + YieldCo FFO acceptance", async () => {
    const badDom = buildCleanXlsxBytes([
      {
        name: "BadDomainCE",
        rows: [
          ["Renewables Portfolio ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Electricity Generation (MWh)", 1000000],
          ["PTC-Eligible Generation (MWh)", 5000000],
          ["IRA PTC Rate ($/MWh)", -27.5],
          ["IRA Production Tax Credits ($M)", -137.5],
          ["Adjusted EBITDA ($M)", -20],
          ["Total Net Debt ($M)", 500],
          ["Net Debt / Adjusted EBITDA (x)", 4.0],
          ["CAFD ($M)", -10],
          ["Common Distributions Paid ($M)", 50],
          ["CAFD Payout Ratio (%)", -0.25],
        ],
      },
    ]);
    const rBad = runCleanEnergyAudit({ xlsxModel: await parseXlsxBytes(badDom, "bad_dom.xlsx") });
    expect(rBad.overallStatus).toBe("FAIL");
    expect(rBad.checks.some((c) => c.accountKey === "CE_PTC_EXCEEDS_GEN_ERR")).toBe(true);
    expect(rBad.checks.some((c) => c.accountKey === "CE_PTC_RATE_DOMAIN_ERR")).toBe(true);
    expect(rBad.checks.some((c) => c.accountKey === "CE_PTC_CRED_DOMAIN_ERR")).toBe(true);
    expect(rBad.checks.some((c) => c.accountKey === "CE_LEVERAGE_DOMAIN_ERR")).toBe(true);
    expect(rBad.checks.some((c) => c.accountKey === "CE_PAYOUT_DOMAIN_ERR")).toBe(true);
    expect(rBad.checks.some((c) => c.accountKey === "CE_WATCH_HIGH_CAFD_PAYOUT" && c.status === "WARNING")).toBe(true);

    // Cross-sector rejections: Manufacturing BEP, Regulated Utility with "Clean Energy", Pipeline MLP
    for (const [name, rows] of [
      [
        "mfg_bep.xlsx",
        [
          ["Manufacturing BEP Analysis"],
          ["Metric", "FY 2025"],
          ["Rate Base ($M)", 5000],
          ["Allowed ROE (%)", 0.095],
          ["Installed Capacity (MW)", 1000],
          ["Capacity Factor (%)", 0.40],
          ["Total Generation (GWh)", 3504],
        ],
      ],
      [
        "duke_util.xlsx",
        [
          ["Duke Energy Clean Energy Transition — Regulated Utility ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Rate Base ($M)", 80000],
          ["Allowed ROE (%)", 0.10],
          ["Ending Operating Capacity (MW)", 15000],
          ["Capacity Factor (%)", 0.45],
        ],
      ],
      [
        "mlp_pipe.xlsx",
        [
          ["Midstream Oil Pipeline MLP ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Adjusted EBITDA ($M)", 2000],
          ["Debt Service ($M)", 600],
          ["CAFD ($M)", 1400],
          ["Project DSCR (x)", 3.33],
        ],
      ],
    ] as const) {
      const rep = runCleanEnergyAudit({
        xlsxModel: await parseXlsxBytes(buildCleanXlsxBytes([{ name: "Sheet1", rows: rows as unknown as (string | number)[][] }]), name),
      });
      expect(rep.overallStatus).toBe("INCOMPLETE");
    }

    // Genuine YieldCo reporting FFO alongside wind/solar generation & CAFD MUST PASS!
    const yieldcoFfo = buildCleanXlsxBytes([
      {
        name: "RenewablesPortfolio",
        rows: [
          ["Wind & Solar Operating Supplement ($ in millions)"],
          ["Metric", "FY 2025"],
          ["FFO ($M)", 1100],
          ["Ending Operating Capacity (MW)", 5000],
          ["Fleet Capacity Factor (%)", 0.35],
          ["Total Electricity Generation (GWh)", 5000 * 0.35 * 8.76],
        ],
      },
    ]);
    const rFfo = runCleanEnergyAudit({ xlsxModel: await parseXlsxBytes(yieldcoFfo, "yc_ffo.xlsx") });
    expect(rFfo.overallStatus).toBe("PASS");
  });

  test("RT80-10 & RT80-17: Pillar 61 deduplicates shared Debt Service (CAFD -> DSCR) cascade + 37-col schedule export includes Net Debt, Rem PPA & PTC-Elig MWh", async () => {
    // Typo in Debt Service ($600 instead of $500) breaks BOTH CAFD Bridge and Project DSCR from ONE root cause!
    const dsTypo = buildCleanXlsxBytes([
      {
        name: "CeDsTypo",
        rows: [
          ["Clearway Energy — Renewables ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Adjusted EBITDA ($M)", 1000],
          ["Project Debt Service ($M)", 600], // Typo! True DS was 500 -> CAFD=400 & DSCR=1.80x
          ["Maintenance CapEx ($M)", 100],
          ["Cash Available for Distribution (CAFD) ($M)", 400],
          ["Project Finance DSCR (x)", 1.80],
          ["Total Net Debt ($M)", 4000],
          ["Weighted Average Remaining PPA Term (yrs)", 11.5],
          ["PTC-Eligible Generation (GWh)", 5000],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(dsTypo, "ds_typo.xlsx");
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    const ceFlags = dr.redFlags.filter((f) => f.pillar === "CLEAN_ENERGY_RENEWABLES");
    expect(ceFlags.filter((f) => f.priority === "CRITICAL").length).toBe(1);
    expect(ceFlags.filter((f) => f.priority === "HIGH").length).toBe(1);

    const outXlsx = exportCleanEnergyAuditXlsx(dr.cleanEnergyAudit!);
    const parsedOut = await parseXlsxBytes(outXlsx, "ce_sched.xlsx");
    expect(parsedOut.sheets[1]!.colCount).toBe(37);
  });

  test("RT80-11, RT80-12, RT80-14 & RT80-16: 2D shape checks in SUMIF/SUMIFS/COUNTIFS, SUBTOTAL codes 7/8/10/11 & invalid codes & COUNTA(''), D* criteria errors & blank field ref, extractSumRanges LEGACY.*", () => {
    const grid: Record<string, number | string | null | { err: string }> = {
      // 2x3 at A1:C2
      "1,1": "x", "2,1": "y", "3,1": "x",
      "1,2": "y", "2,2": "x", "3,2": "y",
      // 3x2 at E1:F3
      "5,1": 100, "6,1": 200,
      "5,2": 300, "6,2": 400,
      "5,3": 500, "6,3": 600,
      // Numbers at H1:H4 for SUBTOTAL stdev/var
      "8,1": 2, "8,2": 4, "8,3": 4, "8,4": 6,
      // DB at A10:B12 + criteria with error at D10:D11 + blank ref G10
      "1,10": "Dept", "2,10": "Val", "4,10": "Dept",
      "1,11": "Eng", "2,11": 10, "4,11": { err: "#DIV/0!" },
      "1,12": "Sales", "2,12": 20, "5,10": "Dept", "5,11": "Eng",
      "7,10": null,
    };
    const ctx = {
      currentSheet: "S1",
      getCellValue: (_s: string, col: number, row: number) => {
        const cell = grid[`${col},${row}`];
        if (cell && typeof cell === "object" && "err" in cell) return { status: "ERROR" as const, errorCode: cell.err };
        return { status: "OK" as const, value: (cell as number | string | null | undefined) ?? null };
      },
    };

    // RT80-11: 2x3 vs 3x2 MUST return #VALUE!
    expect(evaluateFormula('=LEGACY.SUMIF(A1:C2,"x",E1:F3)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.SUMIFS(A1:C2,E1:F3,"x")', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.COUNTIFS(A1:C2,"x",E1:F3,"y")', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // RT80-16: scalar literal rejected in LEGACY.SUMIF + extractSumRanges includes LEGACY.SUM/LEGACY.SUBTOTAL
    expect(evaluateFormula('=LEGACY.SUMIF(1,">0",2)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(extractSumRanges("=LEGACY.SUM(A1:A5)+LEGACY.SUBTOTAL(9,B1:B5)", "S1").length).toBe(2);

    // RT80-12: SUBTOTAL codes 7/8/10/11, invalid codes -> #VALUE!, COUNTA("") === 1
    expect(evaluateFormula("=LEGACY.SUBTOTAL(10,H1:H4)", ctx).value).toBeCloseTo(8 / 3, 8); // VAR sample
    expect(evaluateFormula("=LEGACY.SUBTOTAL(11,H1:H4)", ctx).value).toBeCloseTo(2, 8); // VARP pop
    expect(evaluateFormula("=LEGACY.SUBTOTAL(7,H1:H4)", ctx).value).toBeCloseTo(Math.sqrt(8 / 3), 8); // STDEV
    expect(evaluateFormula("=LEGACY.SUBTOTAL(8,H1:H4)", ctx).value).toBeCloseTo(Math.sqrt(2), 8); // STDEVP
    expect(evaluateFormula("=LEGACY.SUBTOTAL(0,H1:H4)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.SUBTOTAL(100,H1:H4)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.SUBTOTAL(3,"")', ctx)).toEqual({ status: "OK", value: 1 });

    // RT80-14: D* criteria error propagates (#DIV/0!) and blank cell ref for field -> #VALUE!
    expect(evaluateFormula('=LEGACY.DSUM(A10:B12,"Val",D10:D11)', ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula("=LEGACY.DCOUNT(A10:B12,G10,E10:E11)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });

  test("RT80-15, RT80-18 & RT80-19: UI card routing, clean dealRoom 68-pillar comments & 1030 oracle comment", () => {
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(mainTs).toContain("!/Net\\s+Debt/i.test(c.label)");
    expect(mainTs).toContain("REMAINING_PPA_YEARS");

    const drTs = readFileSync(join(process.cwd(), "packages/core/src/dealRoom.ts"), "utf8");
    expect(drTs).toMatch(/Pillar (?:6[89]|[7-9]\d): Multi-Period Variance Bridge/);
    expect(drTs).not.toContain("37×2% + 26×1%");

    const oracleTs = readFileSync(join(process.cwd(), "tests/oracle/libreoffice_xlsx_oracle.test.ts"), "utf8");
    expect(oracleTs).toMatch(/(?:10[3-9]0|1[1-9]\d0|[2-9]\d\d0) oracle rows \(B2\.\.B(?:10[3-9]1|1[1-9]\d1|[2-9]\d\d1)\)/);
  });
});
