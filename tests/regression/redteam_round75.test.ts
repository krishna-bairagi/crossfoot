import { describe, expect, test } from "bun:test";
import {
  buildEdtechEduAuditMemoMarkdown,
  runEdtechEduAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot Round 75 Red-Team Regression Suite (RT75-01 .. RT75-18)", () => {
  test("RT75-01 & RT75-02: EVAL_ERROR live formula errors emitted as EDU_ERR_* & string-suffixed cells parsed before whitespace strip", async () => {
    const errBytes = buildCleanXlsxBytes([
      {
        name: "EduErrors",
        rows: [
          ["Coursera Online Learning ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Daily Active Users (actuals)", 100],
          ["Monthly Active Users (actuals)", 0],
          ["DAU/MAU Stickiness (%)", { formula: "=B3/B4" }],
          ["Total Revenue ($M)", { formula: "=1/0" }],
        ],
      },
    ]);
    const errRep = runEdtechEduAudit({ xlsxModel: await parseXlsxBytes(errBytes, "err.xlsx") });
    expect(errRep.overallStatus).toBe("FAIL");
    expect(errRep.checks.some((c) => c.accountKey === "EDU_ERR_DAU_MAU_PCT" && c.status === "FAIL")).toBe(true);
    expect(errRep.checks.some((c) => c.accountKey === "EDU_ERR_TOTAL_REV" && c.status === "FAIL")).toBe(true);

    // RT75-02: "1,000 students", "100 subs", "1000 bps", "60 USD"
    const strBytes = buildCleanXlsxBytes([
      {
        name: "EduStrings",
        rows: [
          ["Duolingo EdTech"],
          ["Metric", "FY 2025"],
          ["Monthly Active Users (actuals)", "1,000 students"],
          ["Paid Subscribers (actuals)", "100 subs"],
          ["Paid Subscriber Conversion (%)", "1000 bps"],
          ["Annual ARPU ($/user)", "60 USD"],
          ["Subscription Revenue (actuals)", "6000 USD"],
        ],
      },
    ]);
    const strRep = runEdtechEduAudit({ xlsxModel: await parseXlsxBytes(strBytes, "str.xlsx") });
    expect(strRep.overallStatus).toBe("PASS");
    expect(strRep.checks.some((c) => c.accountKey === "EDU_PAID_CONV_PROOF" && c.status === "PASS")).toBe(true);
    expect(strRep.checks.some((c) => c.accountKey === "EDU_SUB_REV_PROOF" && c.status === "PASS")).toBe(true);
  });

  test("RT75-03 & RT75-04: S&M/Title IV/Instructor Rev Share label variants match + Spotify/Roblox rejected while EdTech SaaS & Adtalem clinical schools pass", async () => {
    const lblBytes = buildCleanXlsxBytes([
      {
        name: "AdtalemEdu",
        rows: [
          ["Adtalem Global Education ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Clinical Partners (Licensed Beds)", 1200],
          ["Enterprise ARR ($M)", 40],
          ["Tuition Revenue ($M)", 100],
          ["Total Revenue ($M)", 120],
          ["Title IV Federal Aid Revenue ($M)", 75],
          ["Title IV Aid %", 0.75],
          ["Instructor Payouts ($M)", 24],
          ["Instructor Rev Share (%)", 0.20],
          ["Sales and Marketing ($M)", 30],
          ["S&M % of Revenue", 0.25],
          ["Adjusted EBITDA ($M)", 30],
          ["Adjusted EBITDA Margin (%)", 0.25],
        ],
      },
    ]);
    const lblRep = runEdtechEduAudit({ xlsxModel: await parseXlsxBytes(lblBytes, "adtalem.xlsx") });
    expect(lblRep.overallStatus).toBe("PASS");
    expect(lblRep.checks.some((c) => c.accountKey === "EDU_TITLE_IV_PCT_PROOF" && c.status === "PASS")).toBe(true);
    expect(lblRep.checks.some((c) => c.accountKey === "EDU_REV_SHARE_PROOF" && c.status === "PASS")).toBe(true);
    expect(lblRep.checks.some((c) => c.accountKey === "EDU_SM_INTENSITY_PROOF" && c.status === "PASS")).toBe(true);
    // RT75-18: Memo includes latestEbitdaMarginPct!
    expect(buildEdtechEduAuditMemoMarkdown(lblRep)).toContain("Latest Adjusted EBITDA Margin:** 25.00%");

    // Skillshare Courses banner passes
    const coursesBytes = buildCleanXlsxBytes([
      {
        name: "Skillshare",
        rows: [
          ["Skillshare Courses Platform"],
          ["Metric", "FY 2025"],
          ["Daily Active Users (actuals)", 200000],
          ["Monthly Active Users (actuals)", 800000],
          ["DAU/MAU Stickiness (%)", 0.25],
        ],
      },
    ]);
    expect(runEdtechEduAudit({ xlsxModel: await parseXlsxBytes(coursesBytes, "courses.xlsx") }).overallStatus).toBe("PASS");

    // Spotify & Roblox rejected!
    const spotBytes = buildCleanXlsxBytes([
      {
        name: "SpotifyAudio",
        rows: [
          ["Spotify Audio Subscription Model ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Daily Active Users (actuals)", 200000000],
          ["Monthly Active Users (actuals)", 600000000],
          ["Paid Subscribers (actuals)", 240000000],
          ["Paid Subscriber Conversion (%)", 0.40],
          ["Monthly ARPU ($/user)", 5],
          ["Subscription Revenue ($M)", 14400],
        ],
      },
    ]);
    expect(runEdtechEduAudit({ xlsxModel: await parseXlsxBytes(spotBytes, "spot.xlsx") }).overallStatus).toBe("INCOMPLETE");

    const rblxBytes = buildCleanXlsxBytes([
      {
        name: "Roblox",
        rows: [
          ["Roblox Gaming Platform"],
          ["Metric", "FY 2025"],
          ["Daily Active Users (actuals)", 80000000],
          ["Monthly Active Users (actuals)", 200000000],
          ["DAU/MAU Stickiness (%)", 0.40],
          ["Paid Subscribers (actuals)", 20000000],
          ["Paid Subscriber Conversion (%)", 0.10],
        ],
      },
    ]);
    expect(runEdtechEduAudit({ xlsxModel: await parseXlsxBytes(rblxBytes, "rblx.xlsx") }).overallStatus).toBe("INCOMPLETE");
  });

  test("RT75-05, RT75-06, RT75-07, RT75-08, RT75-09, RT75-10, RT75-12, RT75-14 & RT75-18: ARPU cadence, domain guards, IPEDS cohort retention, Tuition+Sub split, Title IV statutory denominator, user scale, whole-pct voting & single Q-end date", async () => {
    // RT75-05: Annual ARPU disallows × 12m mask on FY, and scales × 3/12 on Q1!
    const annArpuBadBytes = buildCleanXlsxBytes([
      {
        name: "Duolingo",
        rows: [
          ["Duolingo EdTech ($ in millions)"],
          ["Metric", "FY 2025", "Q1 2025"],
          ["Paid Subscribers (actuals)", 1000000, 1000000],
          ["Annual ARPU ($/user)", 10, 240],
          ["Subscription Revenue ($M)", 120, 60], // FY FAIL (10M vs 120M), Q1 PASS (240*3/12 = 60M)!
        ],
      },
    ]);
    const annRep = runEdtechEduAudit({ xlsxModel: await parseXlsxBytes(annArpuBadBytes, "ann.xlsx") });
    expect(annRep.checks.some((c) => c.period === "FY 2025" && c.accountKey === "EDU_SUB_REV_PROOF" && c.status === "FAIL")).toBe(true);
    expect(annRep.checks.some((c) => c.period === "Q1 2025" && c.accountKey === "EDU_SUB_REV_PROOF" && c.status === "PASS")).toBe(true);

    // RT75-06: Domain guards (Paid Subs > MAU, negative grads/drops, outflow > pool, Title IV > Rev, IPEDS grad-excluded cohort, pool retention refs)
    const domBytes = buildCleanXlsxBytes([
      {
        name: "SchoolDomain",
        rows: [
          ["For-Profit University ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Monthly Active Users (actuals)", 1000],
          ["Paid Subscribers (actuals)", 5000], // FAIL: Paid Subs > MAU
          ["Beginning Enrollments (actuals)", 10000],
          ["New Student Starts (actuals)", 2000],
          ["Graduates (actuals)", -1000], // FAIL
          ["Student Drops (actuals)", -500], // FAIL
          ["Total Revenue ($M)", 100],
          ["Title IV Federal Aid Revenue ($M)", 115], // FAIL: Title IV > Rev
        ],
      },
    ]);
    const domRep = runEdtechEduAudit({ xlsxModel: await parseXlsxBytes(domBytes, "dom.xlsx") });
    expect(domRep.checks.some((c) => c.accountKey === "EDU_PAID_SUBS_EXCEEDS_MAU_ERR" && c.status === "FAIL")).toBe(true);
    expect(domRep.checks.some((c) => c.accountKey === "EDU_GRADS_DOMAIN_ERR" && c.status === "FAIL")).toBe(true);
    expect(domRep.checks.some((c) => c.accountKey === "EDU_DROPS_DOMAIN_ERR" && c.status === "FAIL")).toBe(true);
    expect(domRep.checks.some((c) => c.accountKey === "EDU_TITLE_IV_EXCEEDS_REV_ERR" && c.status === "FAIL")).toBe(true);

    // IPEDS grad-excluded cohort retention + pool retention refs & no false low-retention warning
    const ipedsBytes = buildCleanXlsxBytes([
      {
        name: "IPEDSCohort",
        rows: [
          ["Higher Education University ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Beginning Enrollments (actuals)", 10000, 9000],
          ["New Student Starts (actuals)", 2000, 4500],
          ["Graduates (actuals)", 2000, 0],
          ["Student Drops (actuals)", 1000, 2700],
          ["Ending Enrollments (actuals)", 9000, 10800],
          ["Student Retention Rate (%)", 0.875, ""], // FY24 IPEDS (10000-1000-2000)/(10000-2000)=0.875! FY25 beg-only=0.70, pool=1-2700/13500=0.80 (>=75% -> no warn!)
        ],
      },
    ]);
    const ipedsRep = runEdtechEduAudit({ xlsxModel: await parseXlsxBytes(ipedsBytes, "ipeds.xlsx") });
    expect(ipedsRep.overallStatus).toBe("PASS");
    expect(ipedsRep.checks.some((c) => c.accountKey === "EDU_RETENTION_PROOF" && c.status === "PASS")).toBe(true);
    expect(ipedsRep.checks.some((c) => c.accountKey === "EDU_WATCH_LOW_RETENTION")).toBe(false);

    // RT75-07 & RT75-10: Hybrid school with Tuition Revenue + Subscription Revenue + Degrees Revenue & Statutory Tuition 90/10!
    const hybBytes = buildCleanXlsxBytes([
      {
        name: "HybridEdu",
        rows: [
          ["Grand Canyon Education ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Tuition Revenue ($M)", 120],
          ["Subscription Revenue ($M)", 80],
          ["Degrees Revenue ($M)", 50],
          ["Total Revenue ($M)", 250],
          ["Title IV Federal Aid Revenue ($M)", 96],
          ["Title IV Share (%)", 0.80], // Statutory 96 / 120 = 80%!
        ],
      },
    ]);
    const hybRep = runEdtechEduAudit({ xlsxModel: await parseXlsxBytes(hybBytes, "hyb.xlsx") });
    expect(hybRep.overallStatus).toBe("PASS");
    expect(hybRep.checks.some((c) => c.accountKey === "EDU_REV_MIX_PROOF" && c.status === "PASS")).toBe(true);
    expect(hybRep.checks.some((c) => c.accountKey === "EDU_TITLE_IV_PCT_PROOF" && c.status === "PASS")).toBe(true);

    // RT75-08: Explicit ($/student) row MUST NOT be silently multiplied by $K sheet scale!
    const rpsErrBytes = buildCleanXlsxBytes([
      {
        name: "RpsScale",
        rows: [
          ["Higher Education University ($ in thousands)"],
          ["Metric", "FY 2025"],
          ["Ending Enrollments (actuals)", 10000],
          ["Total Revenue ($K)", 100000],
          ["Revenue per Enrolled Student ($/student)", 10], // Off by 1000x -> MUST FAIL!
        ],
      },
    ]);
    const rpsErrRep = runEdtechEduAudit({ xlsxModel: await parseXlsxBytes(rpsErrBytes, "rps.xlsx") });
    expect(rpsErrRep.checks.some((c) => c.accountKey === "EDU_REV_PER_STUDENT_PROOF" && c.status === "FAIL")).toBe(true);

    // RT75-09: Short user scale token ("users in M") passes; unlabeled scaled subs emits WARNING ambiguity!
    const shortScaleBytes = buildCleanXlsxBytes([
      {
        name: "DuolM",
        rows: [
          ["Duolingo KPIs ($M, users in M)"],
          ["Metric", "FY 2025"],
          ["Paid Subscribers", 9.5],
          ["Monthly ARPU ($/user)", 10],
          ["Subscription Revenue ($M)", 1140],
        ],
      },
    ]);
    expect(runEdtechEduAudit({ xlsxModel: await parseXlsxBytes(shortScaleBytes, "duolm.xlsx") }).overallStatus).toBe("PASS");

    const ambigScaleBytes = buildCleanXlsxBytes([
      {
        name: "DuolAmbig",
        rows: [
          ["Duolingo KPIs ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Paid Subscribers", 9.5],
          ["Monthly ARPU ($/user)", 10],
          ["Subscription Revenue ($M)", 1140],
        ],
      },
    ]);
    const ambigRep = runEdtechEduAudit({ xlsxModel: await parseXlsxBytes(ambigScaleBytes, "ambig.xlsx") });
    expect(ambigRep.checks.some((c) => c.accountKey === "EDU_USER_SCALE_AMBIGUITY" && c.status === "WARNING")).toBe(true);

    // RT75-12: Whole-percent sheet with single 0.8% freemium conversion does NOT flip to decimal!
    const wholePctBytes = buildCleanXlsxBytes([
      {
        name: "WholePctEd",
        rows: [
          ["Duolingo EdTech ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Daily Active Users (actuals)", 250000],
          ["Monthly Active Users (actuals)", 1000000],
          ["DAU/MAU Stickiness (%)", 25],
          ["Paid Subscribers (actuals)", 8000],
          ["Paid Subscriber Conversion (%)", 0.8],
          ["Total Revenue ($M)", 100],
          ["Cost of Revenue ($M)", 28],
          ["Gross Profit ($M)", 72],
          ["Gross Margin (%)", 72],
        ],
      },
    ]);
    const wpRep = runEdtechEduAudit({ xlsxModel: await parseXlsxBytes(wholePctBytes, "wp.xlsx") });
    expect(wpRep.overallStatus).toBe("PASS");

    // RT75-14: MAU=0 does not emit bogus EDU_WATCH_LOW_STICKINESS; single 2025-03-31 Q-end date ties 3m monthly ARPU!
    const mauZeroBytes = buildCleanXlsxBytes([
      {
        name: "ZeroMau",
        rows: [
          ["Coursera EdTech"],
          ["Metric", "2025-03-31"],
          ["Monthly Active Users (actuals)", 0],
          ["DAU/MAU Stickiness (%)", 0],
          ["Paid Subscribers (actuals)", 100000],
          ["Monthly ARPU ($/user)", 10],
          ["Subscription Revenue ($M)", 3], // 100k * $10 * 3m = $3M
        ],
      },
    ]);
    const mzRep = runEdtechEduAudit({ xlsxModel: await parseXlsxBytes(mauZeroBytes, "mz.xlsx") });
    expect(mzRep.checks.some((c) => c.accountKey === "EDU_WATCH_LOW_STICKINESS")).toBe(false);
    expect(mzRep.checks.some((c) => c.accountKey === "EDU_SUB_REV_PROOF" && c.status === "PASS")).toBe(true);
  });

  test("RT75-11 & RT75-17: ARRAYFORMULA(LEGACY.CONCATENATE(...)) broadcasts all rows, range arg flattens cleanly & TEXT single-section paren negative parity", () => {
    const ctx = {
      currentSheet: "S",
      getCellValue: (_s: string, col: number, row: number) => ({
        status: "OK" as const,
        value: col === 1 && row === 1 ? "Ed" : col === 1 && row === 2 ? "Tech" : null,
      }),
    };
    const arrRes = evaluateFormula('=INDEX(ARRAYFORMULA(LEGACY.CONCATENATE(VSTACK("A","B"),"-","1")),2,1)', ctx);
    expect(arrRes).toEqual({ status: "OK", value: "B-1" });
    expect(evaluateFormula('=INDEX(ARRAYFORMULA(CONCATENATE(VSTACK("X","Y"),"2")),2,1)', ctx)).toEqual({ status: "OK", value: "Y2" });
    expect(evaluateFormula("=LEGACY.CONCATENATE(A1:A2)", ctx)).toEqual({ status: "OK", value: "EdTech" });
    expect(evaluateFormula('=LEGACY.TEXT(-1234.5,"($#,##0.00)")', ctx)).toEqual({ status: "OK", value: "(-$1,234.50)" });
  });

  test("RT75-13: Deal-Room Pillar 56 cascades Q1 avg-enrollment Rev/Student & SubRev-propagated Total Revenue without over-penalizing", async () => {
    // SubRev propagated into Total Revenue -> GP/GM/TitleIV are cascading (HIGH -8) rather than independent CRITICAL (-25)!
    const propBytes = buildCleanXlsxBytes([
      {
        name: "EduProp",
        rows: [
          ["Coursera EdTech ($ in millions)"],
          ["Metric", "Q1 2025"],
          ["Paid Subscribers (actuals)", 1000000],
          ["Monthly ARPU ($/user)", 20], // Exp Q1 = 60M
          ["Subscription Revenue ($M)", 50], // FAIL (-10M)
          ["Total Revenue ($M)", 50],
          ["Title IV Federal Aid Revenue ($M)", 30],
          ["Title IV Share (%)", 0.50], // 30/60 = 50% (cascaded from SubRev!)
          ["Cost of Revenue ($M)", 15],
          ["Gross Profit ($M)", 45], // 60 - 15 = 45 (cascaded from SubRev!)
          ["Gross Margin (%)", 0.75], // 45 / 60 = 75% (cascaded from SubRev!)
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(propBytes, "prop.xlsx") });
    const eduPillar = dr.pillars.find((p) => p.id === "EDTECH_HIGHER_ED");
    expect(eduPillar?.status).toBe("FAIL");
    // 1 independent fail (-25) + 3 derived fails (-24) = 51!
    expect(eduPillar?.score).toBe(51);
  });
});
