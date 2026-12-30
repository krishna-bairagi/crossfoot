import { describe, expect, test } from "bun:test";
import { readFileSync } from "fs";
import { join } from "path";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportHealthcareHospitalAuditXlsx,
  parseCsvWorkbook,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import {
  buildHealthcareHospitalAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runHealthcareHospitalAudit,
} from "../../packages/core/src/index.ts";

describe("Crossfoot Round 66 Red-Team Regression Suite (RT66-01 .. RT66-16)", () => {
  test("RT66-01 & RT66-02: Deal-Room Pillar 47 never self-suppresses HC_MLR_PROOF & cascades HC_PMPM_COST_PROOF -> HC_DCP_PROOF using exact keys", async () => {
    // RT66-01: Standalone MLR break MUST score 76 (NOT 100!) and emit CRITICAL -> HOLD_CRITICAL_BREAKS
    const mlrBreakBytes = buildCleanXlsxBytes([
      {
        name: "UNH_MLR_Break",
        rows: [
          ["UnitedHealth Group ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Premium Revenue", 300000],
          ["Medical Claims Expense", 255000],
          ["Medical Loss Ratio (MLR %)", 0.8], // Expected 0.85!
        ],
      },
    ]);
    const dr1 = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(mlrBreakBytes, "mlr_break.xlsx") });
    const hc1 = dr1.pillars.find((p) => p.id === "HEALTHCARE_HOSPITAL_PAYER")!;
    expect(hc1.status).toBe("FAIL");
    expect(hc1.score).toBe(76);
    expect(dr1.overallVerdict).toBe("HOLD_CRITICAL_BREAKS");
    const mlrFlag = dr1.redFlags.find((f) => f.pillar === "HEALTHCARE_HOSPITAL_PAYER" && f.title.includes("Medical Loss Ratio"));
    expect(mlrFlag?.priority).toBe("CRITICAL");

    // RT66-02: Upstream PMPM medical claims break cascades cleanly to DCP (demoting DCP to HIGH, single distinct score penalty = 76)
    const cascadeBytes = buildCleanXlsxBytes([
      {
        name: "Payer_Cascade",
        rows: [
          ["Payer Model ($ in millions, Members in millions)"],
          ["Metric", "FY 2025"],
          ["Ending Medical Members", 50],
          ["PMPM Medical Cost ($)", 420],
          ["Medical Claims Expense", 265000], // Expected 50*420*12=252000 -> FAIL!
          ["Medical Claims Payable (IBNR)", 34520.55], // 50d of 252000, not 265000 -> cascading FAIL!
          ["Days Claims Payable (DCP)", 50.0],
        ],
      },
    ]);
    const dr2 = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(cascadeBytes, "cascade.xlsx") });
    const hc2 = dr2.pillars.find((p) => p.id === "HEALTHCARE_HOSPITAL_PAYER")!;
    expect(hc2.status).toBe("FAIL");
    expect(hc2.score).toBe(76); // 1 distinct root break (not 52!)
    const pmpmFlag = dr2.redFlags.find((f) => f.pillar === "HEALTHCARE_HOSPITAL_PAYER" && f.title.includes("PMPM Medical Claims Cost"));
    const dcpFlag = dr2.redFlags.find((f) => f.pillar === "HEALTHCARE_HOSPITAL_PAYER" && f.title.includes("Days Claims Payable"));
    expect(pmpmFlag?.priority).toBe("CRITICAL");
    expect(dcpFlag?.priority).toBe("HIGH");
  });

  test("RT66-03 & RT66-16: Web Studio summary cards match exact accountKeys, route ERR/DOMAIN_ERR checks & guard async clipboard race", () => {
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(mainTs).toContain('"HC_PMPM_REV_PROOF"');
    expect(mainTs).toContain('"HC_PMPM_COST_PROOF"');
    expect(mainTs).toContain('"HC_OCR_PROOF"');
    expect(mainTs).toContain('"HC_DCP_PROOF"');
    expect(mainTs).toContain('"HC_OCCUPANCY_PROOF"');
    expect(mainTs).toContain('"HC_ERR_MLR"');
    expect(mainTs).toContain('"HC_IBNR_DOMAIN_ERR"');
    expect(mainTs).toContain("healthcareCopyGen");
    expect(mainTs).not.toContain('"HC_PMPM_PREMIUM_PROOF"');
    expect(mainTs).not.toContain('"HC_BED_OCCUPANCY_PROOF"');
  });

  test("RT66-04 & RT66-14: NETWORKDAYS/WORKDAY dynamic holiday matrix error propagation, LEGACY radix 2nd empty_arg & 3-arg ARRAYFORMULA broadcast", () => {
    const emptyCtx = { currentSheet: "S", getCellValue: () => ({ status: "OK" as const, value: null }) };
    // RT66-04: #DIV/0! inside VSTACK dynamic holiday matrix MUST propagate!
    expect(evaluateFormula("=LEGACY.WORKDAY(DATE(2026,1,5),12,VSTACK(DATE(2026,1,19),1/0))", emptyCtx)).toEqual({
      status: "ERROR",
      errorCode: "#DIV/0!",
    });
    expect(evaluateFormula("=LEGACY.NETWORKDAYS(DATE(2026,1,5),DATE(2026,1,23),VSTACK(DATE(2026,1,19),1/0))", emptyCtx)).toEqual({
      status: "ERROR",
      errorCode: "#DIV/0!",
    });
    // RT66-14: LEGACY radix empty 2nd arg -> #VALUE!
    expect(evaluateFormula('=LEGACY.BIN2HEX("101",)', emptyCtx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.OCT2BIN("75",)', emptyCtx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    // RT66-14: 3-arg ARRAYFORMULA broadcast for LEGACY.NETWORKDAYS & LEGACY.WORKDAY keeping args[2] as shared holiday!
    expect(
      evaluateFormula(
        "=INDEX(ARRAYFORMULA(LEGACY.NETWORKDAYS(VSTACK(DATE(2026,1,5),DATE(2026,1,12)),DATE(2026,1,23),DATE(2026,1,19))),2,1)",
        emptyCtx,
      ),
    ).toEqual({ status: "OK", value: 9 });
    expect(
      evaluateFormula(
        "=INDEX(ARRAYFORMULA(LEGACY.WORKDAY(VSTACK(DATE(2026,1,5),DATE(2026,1,12)),5,DATE(2026,1,19))),2,1)",
        emptyCtx,
      ),
    ).toEqual({ status: "OK", value: 46042 }); // Jan 12 + 5 workdays skipping Jan 19 -> Jan 20 (46042)!
  });

  test("RT66-05: Strict non-healthcare rejection for P&C/Reinsurance (IBNR + Benefit Expenses) & Theme Parks (Total Admissions + Occupancy)", async () => {
    const pcBytes = buildCleanXlsxBytes([
      {
        name: "Chubb_PC_Insurance",
        rows: [
          ["Chubb Property & Casualty Insurance ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Net Premiums Earned", 45000],
          ["Benefit Expenses", 27000],
          ["IBNR Reserve", 1500],
          ["Combined Ratio (%)", 0.88],
        ],
      },
    ]);
    expect(runHealthcareHospitalAudit({ xlsxModel: await parseXlsxBytes(pcBytes, "chubb_ibnr.xlsx") }).overallStatus).toBe("INCOMPLETE");

    const parkBytes = buildCleanXlsxBytes([
      {
        name: "SixFlags_Theme_Park",
        rows: [
          ["Six Flags Hotel & Theme Park ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Admissions", 25000],
          ["Occupancy Rate (%)", 0.72],
        ],
      },
    ]);
    expect(runHealthcareHospitalAudit({ xlsxModel: await parseXlsxBytes(parkBytes, "sixflags.xlsx") }).overallStatus).toBe("INCOMPLETE");
  });

  test("RT66-06 & RT66-11: Leap-year FY 2024 (366d), Q1 2025 (90d), date-header quarterly cadence, FY24E->FY25E carryforward & Q2->Q4 gap rejection", async () => {
    // Leap year FY 2024 (366d) DCP = 100.0d & Q1 2025 (90d) Hospital Occupancy = 75.00%
    const calendarBytes = buildCleanXlsxBytes([
      {
        name: "Calendar_Exact",
        rows: [
          ["Hospital & Payer ($ in millions, Patient Days in thousands)"],
          ["Metric", "FY 2024", "Q1 2025"],
          ["Medical Claims Expense", 36600, 9000],
          ["Medical Claims Payable (IBNR)", 10000, 4500],
          ["Days Claims Payable (DCP)", 100.0, 45.0],
          ["Staffed Beds", 10000, 10000],
          ["Inpatient Patient Days", 2745, 675], // 10000*366*0.75=2745K; 10000*90*0.75=675K
          ["Bed Occupancy Rate (%)", 0.75, 0.75],
        ],
      },
    ]);
    const rCal = runHealthcareHospitalAudit({ xlsxModel: await parseXlsxBytes(calendarBytes, "cal.xlsx") });
    expect(rCal.overallStatus).toBe("PASS");
    expect(rCal.failCount).toBe(0);

    // Date-header quarterly series (Mar 31, 2025 | Jun 30, 2025 -> 3m cadence!) + FY24E -> FY25E carryforward
    const dateBytes = buildCleanXlsxBytes([
      {
        name: "Quarterly_Dates",
        rows: [
          ["Payer Quarterly ($ in millions, Members in millions)"],
          ["Metric", "Mar 31, 2025", "Jun 30, 2025"],
          ["Beginning Medical Members", 10, 10],
          ["Ending Medical Members", 10, 10],
          ["PMPM Premium ($)", 500, 500],
          ["Premium Revenue", 15000, 15000], // 10M * 500 * 3 mo = 15,000M!
        ],
      },
      {
        name: "Estimate_Suffixes",
        rows: [
          ["Payer Estimates (Members in millions)"],
          ["Metric", "FY24E", "FY25E"],
          ["Beginning Medical Members", 48, 50],
          ["Ending Medical Members", 50, 52],
          ["Medical Loss Ratio (MLR %)", 0.84, 0.85],
        ],
      },
    ]);
    const rDates = runHealthcareHospitalAudit({ xlsxModel: await parseXlsxBytes(dateBytes, "dates.xlsx") });
    expect(rDates.overallStatus).toBe("PASS");
    expect(rDates.checks.some((c) => c.accountKey === "HC_MEMBER_CARRYFORWARD_PROOF" && c.period === "FY25E" && c.status === "PASS")).toBe(true);
    expect(rDates.checks.filter((c) => c.accountKey === "HC_PMPM_REV_PROOF" && c.status === "PASS").length).toBe(2);
  });

  test("RT66-07, RT66-08 & RT66-09: (PMPM) & ($/AdjAdm) labels, Member Months no money-scale poisoning, single-letter M/K & Beds scale, CSV bps MLR & classifier collisions", async () => {
    const unitBytes = buildCleanXlsxBytes([
      {
        name: "UNH_HCA_Units",
        rows: [
          ["UNH & HCA ($M, Members in M, Admissions in K, Patient Days in K, Beds in K)"],
          ["Metric", "FY 2025"],
          ["Member Months (in millions)", ""], // Non-numeric subheader MUST NOT poison money scale!
          ["Ending Medical Members", 50],
          ["Premium Revenue (PMPM)", 500],
          ["Medical Claims (PMPM)", 420],
          ["PMPM Margin", 80],
          ["Premiums", 300000],
          ["Medical Claims Expense", 252000],
          ["Medical Cost Ratio", 0.84],
          ["MLR YoY (%)", 0.012], // MUST be skipped (not shadow MCR!)
          ["Staffed Beds", 40], // 40K beds
          ["Licensed Beds", 45], // Lower priority than Staffed Beds!
          ["Inpatient Days", 10950], // 10,950K patient days = 75% of 40K*365
          ["Hospital Bed Occupancy (%)", 0.75],
          ["Hospital Occupancy Expense", 450], // MUST be skipped!
          ["Adjusted Inpatient Admissions", 3600], // 3,600K adj admissions
          ["Gross Patient Service Revenue", 200000], // MUST NOT shadow Net Patient Service Revenue!
          ["Net Patient Service Revenue", 64800],
          ["Net Patient Service Revenue ($/AdjAdm)", 18000],
          ["Salaries & Benefits per Adjusted Admission", 8125], // MUST NOT shadow Salaries & Benefits!
          ["Salaries and Benefits", 29160],
          ["Labor Cost (% of Rev)", 0.45],
        ],
      },
    ]);
    const rUnits = runHealthcareHospitalAudit({ xlsxModel: await parseXlsxBytes(unitBytes, "units.xlsx") });
    expect(rUnits.overallStatus).toBe("PASS");
    expect(rUnits.failCount).toBe(0);
    expect(rUnits.checks.some((c) => c.accountKey === "HC_PMPM_REV_PROOF" && c.status === "PASS")).toBe(true);
    expect(rUnits.checks.some((c) => c.accountKey === "HC_PMPM_MARGIN_PROOF" && c.status === "PASS")).toBe(true);
    expect(rUnits.checks.some((c) => c.accountKey === "HC_OCCUPANCY_PROOF" && c.status === "PASS")).toBe(true);
    expect(rUnits.checks.some((c) => c.accountKey === "HC_REV_PER_ADJ_ADM_PROOF" && c.status === "PASS")).toBe(true);
    expect(rUnits.checks.some((c) => c.accountKey === "HC_LABOR_PCT_PROOF" && c.status === "PASS")).toBe(true);

    // RT66-08(d): CSV `8500 bps` MLR parsed cleanly as 85.00%
    const csvWb = await parseCsvWorkbook(
      "Metric,FY 2025\nPremium Revenue,$300000M\nMedical Claims Expense,$255000M\nMedical Loss Ratio (MLR),8500 bps\n",
      "payer_bps.csv",
    );
    const rBps = runHealthcareHospitalAudit({ xlsxModel: csvWb });
    expect(rBps.overallStatus).toBe("PASS");
    expect(rBps.checks.some((c) => c.accountKey === "HC_MLR_PROOF" && c.status === "PASS")).toBe(true);
  });

  test("RT66-10, RT66-12, RT66-13 & RT66-15: Domain guards, negative IBNR FAIL (no false watch), dual-denominator HCA Labor/Uncomp, cell-level EUR, memo escaping & 2-dec ALOS", async () => {
    // RT66-10: Decimal MLR=1.80 MUST fail HC_MLR_DOMAIN_ERR (NOT rewrite to 1.80%) & negative IBNR MUST fail HC_IBNR_DOMAIN_ERR (NOT fire DCP watch!)
    const domBytes = buildCleanXlsxBytes([
      {
        name: "Domain_Guards",
        rows: [
          ["Payer Domain Test ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Premium Revenue", 10000],
          ["Medical Claims Expense", 8500],
          ["Medical Loss Ratio (MLR)", 1.8], // 180% -> DOMAIN_ERR, must NOT vote whole-pct!
          ["Operating Cost Ratio", 0.14],
          ["Combined Ratio", 1.94], // Must NOT pass HC_COMBINED_RATIO_PROOF when MLR is invalid!
          ["Medical Claims Payable (IBNR)", -500], // Negative IBNR -> DOMAIN_ERR, must NOT fire HC_WATCH_DCP_THIN!
        ],
      },
    ]);
    const rDom = runHealthcareHospitalAudit({ xlsxModel: await parseXlsxBytes(domBytes, "dom.xlsx") });
    expect(rDom.checks.some((c) => c.accountKey === "HC_MLR_DOMAIN_ERR" && c.status === "FAIL")).toBe(true);
    expect(rDom.checks.some((c) => c.accountKey === "HC_COMBINED_RATIO_PROOF")).toBe(false);
    expect(rDom.checks.some((c) => c.accountKey === "HC_IBNR_DOMAIN_ERR" && c.status === "FAIL")).toBe(true);
    expect(rDom.checks.some((c) => c.accountKey === "HC_WATCH_DCP_THIN")).toBe(false);

    // RT66-12 & RT66-13 & RT66-15: Cell-level EUR without banner ccy, dual-denominator Total Revenues fallback, 2-dec ALOS display & memo escaping + latestLaborPct
    const hcaDualBytes = buildCleanXlsxBytes([
      {
        name: "European_HCA",
        rows: [
          ["European Hospital Group (Admissions in K, Patient Days in K)"],
          ["Metric", "FY 2025"],
          ["Net Patient Service Revenue", "€65000M"],
          ["Total Operating Revenues", "€70000M"],
          ["Salaries and Benefits", "€31500M"],
          ["Labor % of Revenue", 0.45], // 31500/70000 = 45.00% (Total Rev denominator!)
          ["Uncompensated Care", "€3500M"],
          ["Uncompensated Care % of Revenue", 0.05], // 3500/70000 = 5.00%
          ["Inpatient Admissions", 1000],
          ["Inpatient Patient Days", 5040], // ALOS = 5.04d
          ["Average Length of Stay (ALOS)", 4.96], // FAIL by 0.08d -> MUST display 5.04d vs 4.96d (not 5.0d vs 5.0d!)
        ],
      },
    ]);
    const rDual = runHealthcareHospitalAudit({ xlsxModel: await parseXlsxBytes(hcaDualBytes, "euro_dual.xlsx") });
    expect(rDual.currency).toBe("EUR");
    expect(rDual.checks.some((c) => c.accountKey === "HC_LABOR_PCT_PROOF" && c.status === "PASS")).toBe(true);
    expect(rDual.checks.some((c) => c.accountKey === "HC_UNCOMP_CARE_PROOF" && c.status === "PASS")).toBe(true);
    expect(rDual.checks.some((c) => c.accountKey === "HC_ALOS_PROOF" && c.status === "FAIL")).toBe(true);
    const memo = buildHealthcareHospitalAuditMemoMarkdown({ ...rDual, currency: "EUR\n- **Injected:** FAIL" });
    expect(memo).toContain("5.04d");
    expect(memo).toContain("4.96d");
    expect(memo).toContain("Latest Hospital Labor % of Revenue:** 45.00%");
    expect(memo).not.toContain("\n- **Injected:**");

    const xlsxOut = exportHealthcareHospitalAuditXlsx(rDual);
    const parsedExp = await parseXlsxBytes(xlsxOut, "dual_out.xlsx");
    const alosRowValues = [...parsedExp.sheets[0]!.cells.values()].map((c) => String(c.cachedValue ?? ""));
    expect(alosRowValues).toContain("5.04d");
    expect(alosRowValues).toContain("4.96d");
  });
});
