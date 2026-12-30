import { describe, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import {
  buildStaffingConsultingAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runStaffingConsultingAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v8.3.0 — Round 73 Independent Staff Red-Team Regression Suite (RT73-01 .. RT73-20)", () => {
  test("RT73-01, RT73-02, RT73-03, RT73-12: Exact PRO_ERR_* Web routing, single-col Mar 31 FY-end (12m), SEC 'Year Ended' headers & strict whole-pct voting", async () => {
    // 1. RT73-01 & RT73-20: Web Studio PRO_ERR_* regex matches actual ProKeys (BEG_HC, END_HC, TOTAL_REV) & pnlCard includes latestEbitdaMarginPct
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(mainTs).toContain("PRO_ERR_(?:BEG_HC|HIRES|ATTRITION_|END_HC)");
    expect(mainTs).toContain("TOTAL_REV|REV_PER_FTE");
    expect(mainTs).toContain("m.latestEbitdaMarginPct !== undefined");

    // 2. RT73-02: Single-column Infosys Mar 31 FY-end stays 12 months (NOT misclassified as 3M quarter!)
    const infosysBytes = buildCleanXlsxBytes([
      {
        name: "Infosys_20F",
        rows: [
          ["Infosys Limited IT Services ($ in millions)"],
          ["Metric", "Mar 31, 2025"],
          ["Beginning Headcount", 317240],
          ["Gross Hires", 52000],
          ["Attrition", 48000],
          ["Ending Headcount", 321240],
          ["Attrition Rate (%)", 48000 / 319240],
          ["IT Services Revenue", 19200],
          ["Ending Backlog", 28800],
          ["Backlog Coverage (Months)", 18.0],
        ],
      },
    ]);
    const rInf = runStaffingConsultingAudit({ xlsxModel: await parseXlsxBytes(infosysBytes, "infosys.xlsx") });
    expect(rInf.schedule[0]?.monthsInPeriod).toBe(12);
    expect(rInf.overallStatus).toBe("PASS");
    expect(rInf.checks.some((c) => c.accountKey === "PRO_ATTRITION_RATE_PROOF" && c.status === "PASS")).toBe(true);
    expect(rInf.checks.some((c) => c.accountKey === "PRO_BACKLOG_COVERAGE_PROOF" && c.status === "PASS")).toBe(true);

    // 3. RT73-12: SEC 10-K/20-F "Year Ended Aug 31, 2025" & "Three Months Ended Mar 31, 2025"
    const secBytes = buildCleanXlsxBytes([
      {
        name: "Accenture_10K",
        rows: [
          ["Accenture Consulting ($ in millions)"],
          ["Metric", "Year Ended Aug 31, 2025", "Three Months Ended Mar 31, 2025"],
          ["New Bookings", 72000, 19200],
          ["Net Revenues", 64000, 16000],
          ["Book-to-Bill Ratio (x)", 1.125, 1.2],
          ["Ending Backlog", 96000, 96000],
          ["Backlog Coverage (Months)", 18.0, 18.0],
        ],
      },
    ]);
    const rSec = runStaffingConsultingAudit({ xlsxModel: await parseXlsxBytes(secBytes, "acn10k.xlsx") });
    expect(rSec.schedule.length).toBe(2);
    expect(rSec.schedule.find((s) => s.period.includes("Year Ended"))?.monthsInPeriod).toBe(12);
    expect(rSec.schedule.find((s) => s.period.includes("Three Months"))?.monthsInPeriod).toBe(3);
    expect(rSec.overallStatus).toBe("PASS");

    // 4. RT73-03: Out-of-bounds decimal 3.5 (350%) in decimal sheet triggers PRO_UTIL_DOMAIN_ERR & mixed 0.80 stays 80%!
    const pctBytes = buildCleanXlsxBytes([
      {
        name: "Decimal_Check",
        rows: [
          ["Advisory Firm ($ in thousands)"],
          ["Metric", "FY 2025"],
          ["Consultant Utilization (%)", 3.5],
          ["Gross Margin (%)", 0.35],
          ["Adjusted EBITDA Margin (%)", 0.20],
        ],
      },
    ]);
    const rPct = runStaffingConsultingAudit({ xlsxModel: await parseXlsxBytes(pctBytes, "pct.xlsx") });
    expect(rPct.checks.some((c) => c.accountKey === "PRO_UTIL_DOMAIN_ERR" && c.status === "FAIL")).toBe(true);

    const mixedBytes = buildCleanXlsxBytes([
      {
        name: "Mixed_Check",
        rows: [
          ["Advisory Firm ($ in thousands)"],
          ["Metric", "FY 2025"],
          ["Consultant Utilization (%)", 0.80],
          ["Attrition Rate (%)", 2.0],
          ["Gross Margin (%)", 2.5],
        ],
      },
    ]);
    const rMix = runStaffingConsultingAudit({ xlsxModel: await parseXlsxBytes(mixedBytes, "mix.xlsx") });
    expect(rMix.schedule[0]?.utilizationPct).toBeCloseTo(0.80, 6);
    expect(rMix.checks.some((c) => c.accountKey === "PRO_GM_DOMAIN_ERR" && c.status === "FAIL")).toBe(true);
  });

  test("RT73-04, RT73-05, RT73-06: Classifier precision/recall, strict non-consulting rejection, Accenture Federal & EPAM SaaS Advisory acceptance, scale collision fix", async () => {
    // 1. RT73-04: Reject Capital Additions / Restructuring Separations / Employee Benefits; accept IT Services Revenue / Cost of IT Services / Realized Hourly Rate
    const cogBytes = buildCleanXlsxBytes([
      {
        name: "Cognizant_IT",
        rows: [
          ["Cognizant IT Services ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Capital Additions", 180],
          ["Restructuring Separations", 250],
          ["Employee Benefits", 4500],
          ["Billable Hours (in millions)", 100],
          ["Realized Hourly Rate ($/hr)", 200],
          ["IT Services Revenue", 20000],
          ["Cost of IT Services", 13000],
          ["Gross Profit", 7000],
          ["Gross Margin (%)", 0.35],
        ],
      },
    ]);
    const rCog = runStaffingConsultingAudit({ xlsxModel: await parseXlsxBytes(cogBytes, "cog.xlsx") });
    expect(rCog.overallStatus).toBe("PASS");
    expect(rCog.schedule[0]?.hires).toBeUndefined();
    expect(rCog.schedule[0]?.attritionCount).toBeUndefined();
    expect(rCog.schedule[0]?.endHeadcount).toBeUndefined();
    expect(rCog.schedule[0]?.totalRevenue).toBe(20_000_000_000);
    expect(rCog.schedule[0]?.costOfServices).toBe(13_000_000_000);

    // 2. RT73-05: Reject Hospital, Mining, Hotel, Manufacturing; ACCEPT Accenture Federal & EPAM SaaS Advisory!
    for (const [name, rows] of [
      ["Metro_Hospital", [["Metro Hospital System"], ["Metric", "FY 2025"], ["Licensed Beds", 500], ["Inpatient Admissions", 20000], ["Beginning Headcount", 1000], ["Gross Hires", 200], ["Attrition", 100], ["Ending Headcount", 1100]]],
      ["Apex_Gold_Mine", [["Apex Gold Mine"], ["Metric", "FY 2025"], ["Tonnes Milled", 500000], ["AISC ($/oz)", 1200], ["Beginning Headcount", 1000], ["Gross Hires", 200], ["Attrition", 100], ["Ending Headcount", 1100]]],
      ["Grand_Hotel", [["Grand Hotel Group"], ["Metric", "FY 2025"], ["RevPAR ($)", 180], ["ADR ($)", 225], ["Beginning Headcount", 1000], ["Gross Hires", 200], ["Attrition", 100], ["Ending Headcount", 1100]]],
      ["Acme_Widgets", [["Acme Widgets Corp"], ["Metric", "FY 2025"], ["Units Produced", 100000], ["Capital Additions", 50], ["Gross Margin (%)", 0.30]]],
    ] as const) {
      const b = buildCleanXlsxBytes([{ name, rows: rows as unknown as Array<Array<string | number>> }]);
      expect(runStaffingConsultingAudit({ xlsxModel: await parseXlsxBytes(b, `${name}.xlsx`) }).overallStatus).toBe("INCOMPLETE");
    }

    const fedBytes = buildCleanXlsxBytes([
      {
        name: "Accenture_Federal",
        rows: [
          ["Accenture Federal Consulting ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Billable Headcount", 10000],
          ["Available Hours per FTE", 2000],
          ["Consultant Utilization (%)", 0.80],
          ["Total Billable Hours (in millions)", 16],
          ["Realized Bill Rate ($/hr)", 150],
          ["Consulting Revenue", 2400],
          ["Funded Backlog", 3600],
        ],
      },
    ]);
    expect(runStaffingConsultingAudit({ xlsxModel: await parseXlsxBytes(fedBytes, "fed.xlsx") }).overallStatus).toBe("PASS");

    const epamBytes = buildCleanXlsxBytes([
      {
        name: "EPAM_SaaS_Advisory",
        rows: [
          ["EPAM IT Services & SaaS Advisory ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Billable Headcount", 20000],
          ["Available Hours per FTE", 2000],
          ["Consultant Utilization (%)", 0.78],
          ["Total Billable Hours (in millions)", 31.2],
        ],
      },
    ]);
    expect(runStaffingConsultingAudit({ xlsxModel: await parseXlsxBytes(epamBytes, "epam.xlsx") }).overallStatus).toBe("PASS");

    // 3. RT73-06: "($ in millions, except per-hour rates in actuals)" preserves $1M scale!
    const ftiScaleBytes = buildCleanXlsxBytes([
      {
        name: "FTI_Scale",
        rows: [
          ["FTI Consulting ($ in millions, except per-hour rates in actuals)"],
          ["Metric", "FY 2025"],
          ["Total Billable Hours (in millions)", 7.5],
          ["Realized Bill Rate ($/hr)", 250],
          ["Consulting Revenue", 1875],
        ],
      },
    ]);
    const rFti = runStaffingConsultingAudit({ xlsxModel: await parseXlsxBytes(ftiScaleBytes, "fti_scale.xlsx") });
    expect(rFti.overallStatus).toBe("PASS");
    expect(rFti.schedule[0]?.totalRevenue).toBe(1_875_000_000);
  });

  test("RT73-07, RT73-08, RT73-09, RT73-11: Fine-grained Deal-Room cascades, complete domain guards, multi-currency & cross-currency mismatch, dual margin watch", async () => {
    // 1. RT73-07: HC rollforward break cascades into Attrition & Rev/FTE; independent Bill-to-Pay GM & P&L typos stay CRITICAL!
    const hcCascadeBytes = buildCleanXlsxBytes([
      {
        name: "HC_Cascade",
        rows: [
          ["Accenture Advisory ($ in thousands)"],
          ["Metric", "FY 2025"],
          ["Beginning Headcount", 1000],
          ["Gross Hires", 200],
          ["Attrition", 100],
          ["Ending Headcount", 1200], // BREAK: should be 1100
          ["Attrition Rate (%)", 100 / 1050], // True rate using 1100 -> fails vs 1200
          ["Consulting Revenue", 210000],
          ["Revenue per FTE ($ in thousands)", 210000 / 1050], // True RPF using 1100 -> fails vs 1200
        ],
      },
    ]);
    const drHc = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(hcCascadeBytes, "hc_cas.xlsx") });
    const proFlags = drHc.redFlags.filter((f) => f.pillar === "STAFFING_CONSULTING_PRO");
    expect(proFlags.filter((f) => f.priority === "CRITICAL").length).toBe(1);
    expect(proFlags.filter((f) => f.priority === "HIGH").length).toBeGreaterThanOrEqual(2);

    const indepBytes = buildCleanXlsxBytes([
      {
        name: "Indep_Breaks",
        rows: [
          ["Robert Half Staffing ($ in thousands)"],
          ["Metric", "FY 2025"],
          ["Total Billable Hours (in thousands)", 1000],
          ["Realized Bill Rate ($/hr)", 999], // Typo (true 200) -> breaks BILLING_REV
          ["Hourly Pay Rate ($/hr)", 130],
          ["Hourly Bill-to-Pay Spread ($/hr)", 50], // Independent typo
          ["Bill-to-Pay Gross Margin (%)", 0.50], // Independent typo (NOT suppressed by Spread!)
          ["Consulting Revenue", 200000],
          ["New Bookings", 240000],
          ["Book-to-Bill Ratio (x)", 5.0], // Independent typo (NOT suppressed by BILLING_REV!)
          ["Cost of Services", 130000],
          ["Gross Profit", 999999], // Independent typo
          ["Adjusted EBITDA", 40000],
          ["Adjusted EBITDA Margin (%)", 0.80], // Independent typo
        ],
      },
    ]);
    const drInd = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(indepBytes, "indep.xlsx") });
    const critTitles = drInd.redFlags.filter((f) => f.pillar === "STAFFING_CONSULTING_PRO" && f.priority === "CRITICAL").map((f) => f.title);
    expect(critTitles.some((t) => t.includes("Bill-to-Pay Gross Margin"))).toBe(true);
    expect(critTitles.some((t) => t.includes("Book-to-Bill"))).toBe(true);
    expect(critTitles.some((t) => t.includes("Gross Profit"))).toBe(true);
    expect(critTitles.some((t) => t.includes("Adjusted EBITDA Margin"))).toBe(true);

    // 2. RT73-08: Negative bookings/backlog/BtB/months + >100% Bill-to-Pay GM all trigger DOMAIN_ERR!
    const domBytes = buildCleanXlsxBytes([
      {
        name: "Domain_Errs",
        rows: [
          ["Robert Half Consulting ($ in thousands)"],
          ["Metric", "FY 2025"],
          ["New Bookings", -500],
          ["Consulting Revenue", 1000],
          ["Book-to-Bill Ratio (x)", -0.5],
          ["Ending Backlog", -1000],
          ["Backlog Coverage (Months)", -12],
          ["Bill-to-Pay Gross Margin (%)", 1.50],
        ],
      },
    ]);
    const rDom = runStaffingConsultingAudit({ xlsxModel: await parseXlsxBytes(domBytes, "dom.xlsx") });
    expect(rDom.overallStatus).toBe("FAIL");
    expect(rDom.checks.some((c) => c.accountKey === "PRO_BOOKINGS_DOMAIN_ERR")).toBe(true);
    expect(rDom.checks.some((c) => c.accountKey === "PRO_BTB_DOMAIN_ERR")).toBe(true);
    expect(rDom.checks.some((c) => c.accountKey === "PRO_BACKLOG_DOMAIN_ERR")).toBe(true);
    expect(rDom.checks.some((c) => c.accountKey === "PRO_BACKLOG_MOS_DOMAIN_ERR")).toBe(true);
    expect(rDom.checks.some((c) => c.accountKey === "PRO_BP_MARGIN_DOMAIN_ERR")).toBe(true);

    // 3. RT73-09: DKK currency detection + Cross-currency Bill Rate (USD) vs Revenue (EUR) FAIL!
    const dkkBytes = buildCleanXlsxBytes([
      {
        name: "Netcompany_DKK",
        rows: [
          ["Netcompany Consulting (DKK millions)"],
          ["Metric", "FY 2025"],
          ["Total Billable Hours (in millions)", 5],
          ["Realized Bill Rate (DKK/hr)", 1000],
          ["Consulting Revenue", 5000],
        ],
      },
    ]);
    const rDkk = runStaffingConsultingAudit({ xlsxModel: await parseXlsxBytes(dkkBytes, "dkk.xlsx") });
    expect(rDkk.currency).toBe("DKK");
    expect(rDkk.overallStatus).toBe("PASS");

    const xCcyBytes = buildCleanXlsxBytes([
      {
        name: "Randstad_CrossCcy",
        rows: [
          ["Randstad Staffing (EUR millions)"],
          ["Metric", "FY 2025"],
          ["Total Billable Hours (in millions)", 10],
          ["Realized Bill Rate (USD/hr)", 80],
          ["Staffing Revenue", 800],
        ],
      },
    ]);
    const rXCcy = runStaffingConsultingAudit({ xlsxModel: await parseXlsxBytes(xCcyBytes, "xccy.xlsx") });
    expect(rXCcy.checks.some((c) => c.accountKey === "PRO_CURRENCY_MISMATCH" && c.status === "FAIL")).toBe(true);

    // 4. RT73-11: Dual Gross Margin + EBITDA Margin breach reports BOTH metrics in detail!
    const dualMgnBytes = buildCleanXlsxBytes([
      {
        name: "Dual_Margin_Watch",
        rows: [
          ["Huron Consulting ($ in thousands)"],
          ["Metric", "FY 2025"],
          ["Consulting Revenue", 100000],
          ["Cost of Services", 82000],
          ["Gross Profit", 18000],
          ["Gross Margin (%)", 0.18],
          ["Adjusted EBITDA", 5000],
          ["Adjusted EBITDA Margin (%)", 0.05],
        ],
      },
    ]);
    const rDual = runStaffingConsultingAudit({ xlsxModel: await parseXlsxBytes(dualMgnBytes, "dual.xlsx") });
    const thinWatch = rDual.checks.find((c) => c.accountKey === "PRO_WATCH_THIN_MARGIN");
    expect(thinWatch?.detail).toContain("Gross Margin");
    expect(thinWatch?.detail).toContain("Adjusted EBITDA Margin");
  });

  test("RT73-10, RT73-13..RT73-19: Formula date/time validation, tight tolerances, INR crores, unlabeled scaled RPF, section moneyTol, chrono latest & memo escaping", async () => {
    // 1. RT73-10 & RT73-18: Reject impossible dates in TIMEVALUE, support date-time strings in LEGACY.YEAR/WEEKDAY, reject trailing empty_arg in LEGACY.WEEKDAY/WEEKNUM
    const ctx = { currentSheet: "S", getCellValue: () => ({ status: "OK" as const, value: null }) };
    expect(evaluateFormula('=LEGACY.TIMEVALUE("2027-99-99 12:00")', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.TIMEVALUE("2027-02-30 12:00")', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.YEAR("2027-08-19 14:30")', ctx)).toEqual({ status: "OK", value: 2027 });
    expect(evaluateFormula('=LEGACY.YEAR("19-Aug-2027")', ctx)).toEqual({ status: "OK", value: 2027 });
    expect(evaluateFormula('=LEGACY.WEEKDAY("2027-08-19 14:30",2)', ctx)).toEqual({ status: "OK", value: 4 });
    expect(evaluateFormula("=LEGACY.WEEKDAY(DATE(2027,8,19),)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=LEGACY.WEEKNUM(DATE(2027,8,19),)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });

    // 2. RT73-13: Tight actuals HC tolerance & userMat respected on REV_PER_FTE
    const tightBytes = buildCleanXlsxBytes([
      {
        name: "Boutique_Actuals",
        rows: [
          ["Boutique Advisory Consulting"],
          ["Metric", "FY 2025"],
          ["Beginning Headcount", 100],
          ["Gross Hires", 20],
          ["Attrition", 10],
          ["Ending Headcount", 114], // 4-FTE error -> MUST FAIL on actuals!
          ["Consulting Revenue", 22800000],
          ["Revenue per FTE", 200300], // $300 error vs materiality 1 -> MUST FAIL!
        ],
      },
    ]);
    const rTight = runStaffingConsultingAudit({ xlsxModel: await parseXlsxBytes(tightBytes, "tight.xlsx") }, { materiality: 1 });
    expect(rTight.checks.some((c) => c.accountKey === "PRO_HEADCOUNT_ROLLFORWARD_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rTight.checks.some((c) => c.accountKey === "PRO_REV_PER_FTE_PROOF" && c.status === "FAIL")).toBe(true);

    // 3. RT73-14: Unlabeled Revenue per FTE inside ($ in thousands) sheet passes + INR crores supported!
    const unlabeledRpfBytes = buildCleanXlsxBytes([
      {
        name: "Unlabeled_RPF",
        rows: [
          ["Accenture Advisory ($ in thousands)"],
          ["Metric", "FY 2025"],
          ["Ending Headcount", 1000],
          ["Consulting Revenue", 200000],
          ["Revenue per FTE", 200],
        ],
      },
    ]);
    expect(runStaffingConsultingAudit({ xlsxModel: await parseXlsxBytes(unlabeledRpfBytes, "rpf.xlsx") }).overallStatus).toBe("PASS");

    const tcsBytes = buildCleanXlsxBytes([
      {
        name: "TCS_INR",
        rows: [
          ["TCS IT Services (INR crores)"],
          ["Metric", "FY 2025"],
          ["New Bookings", 300000],
          ["IT Services Revenue", 250000],
          ["Book-to-Bill Ratio (x)", 1.2],
        ],
      },
    ]);
    const rTcs = runStaffingConsultingAudit({ xlsxModel: await parseXlsxBytes(tcsBytes, "tcs.xlsx") });
    expect(rTcs.currency).toBe("INR");
    expect(rTcs.schedule[0]?.totalRevenue).toBe(2_500_000_000_000);
    expect(rTcs.overallStatus).toBe("PASS");

    // 4. RT73-15 & RT73-17 & RT73-19: Section moneyTol updated, chronological latestPeriod across reverse-ordered sheets, full Markdown escaping
    const multiSheetBytes = buildCleanXlsxBytes([
      {
        name: "FY2025_Consulting",
        rows: [
          ["Accenture Advisory"],
          ["Metric", "FY 2025"],
          ["Financial Summary ($ in millions)"],
          ["Consultant Utilization (%)", 0.85],
          ["Consulting Revenue", 1000],
          ["Cost of Services", 650],
          ["Gross Profit", 350],
        ],
      },
      {
        name: "FY2024_Consulting",
        rows: [
          ["Accenture Advisory ($ in millions)"],
          ["Metric", "FY 2024"],
          ["Consultant Utilization (%)", 0.78],
          ["Consulting Revenue", 900],
          ["Cost of Services", 585],
          ["Gross Profit", 315],
        ],
      },
    ]);
    const rMulti = runStaffingConsultingAudit({ xlsxModel: await parseXlsxBytes(multiSheetBytes, "ms.xlsx") });
    expect(rMulti.schedule[0]?.moneyTol).toBe(15000);
    expect(rMulti.metrics.latestPeriod).toBe("FY 2025");
    expect(rMulti.metrics.latestUtilizationPct).toBeCloseTo(0.85, 6);
    const memo = buildStaffingConsultingAuditMemoMarkdown(rMulti, { clientName: "Acme <script>`test`\\|corp" });
    expect(memo).toContain("&lt;script&gt;\\`test\\`\\\\\\|corp");
  });
});
