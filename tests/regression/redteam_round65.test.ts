import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "fs";
import { tmpdir } from "os";
import { join } from "path";
import { spawnSync } from "child_process";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportMediaAdtechAuditXlsx,
  parseCsvWorkbook,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import {
  runExecutiveDiligenceSuite,
  runMediaAdtechAudit,
} from "../../packages/core/src/index.ts";

describe("Crossfoot Round 65 Red-Team Regression Suite (RT65-01 .. RT65-20)", () => {
  test("RT65-01, RT65-02, RT65-03 & RT65-04: Exact Kahan IMACOSH near ±1, overflow-proof IMASINH/IMACOSH at 1.5e308, -0 branch cut preservation & IMLOG boolean arg2 rejection", () => {
    const emptyCtx = { currentSheet: "S", getCellValue: () => ({ status: "OK" as const, value: null }) };

    // RT65-01: IMACOSH near branch points ±1 matches Python cmath.acosh to <1e-9 (zero 671x error!)
    const ac1Re = Number(evaluateFormula('=IMREAL(LEGACY.IMACOSH("0.9999999999999999+1e-10i"))', emptyCtx).value);
    const ac1Im = Number(evaluateFormula('=IMAGINARY(LEGACY.IMACOSH("0.9999999999999999+1e-10i"))', emptyCtx).value);
    expect(ac1Re).toBeCloseTo(9.999994448969754e-6, 9);
    expect(ac1Im).toBeCloseTo(1.000000555103333e-5, 9);

    const ac2Re = Number(evaluateFormula('=IMREAL(LEGACY.IMACOSH("-0.9999999999999999+1e-10i"))', emptyCtx).value);
    const ac2Im = Number(evaluateFormula('=IMAGINARY(LEGACY.IMACOSH("-0.9999999999999999+1e-10i"))', emptyCtx).value);
    expect(ac2Re).toBeCloseTo(9.999994448969754e-6, 9);
    expect(ac2Im).toBeCloseTo(3.1415826535842424, 9);

    // RT65-02: Overflow-proof IMASINH / IMACOSH at 1.5e308+1.5e308i
    const asBig = Number(evaluateFormula('=IMREAL(LEGACY.IMASINH("1.5e308+1.5e308i"))', emptyCtx).value);
    const acBig = Number(evaluateFormula('=IMREAL(LEGACY.IMACOSH("1.5e308+1.5e308i"))', emptyCtx).value);
    const expectedBigRe = Math.log(2) + Math.log(1.5e308) + Math.log(Math.SQRT2);
    expect(asBig).toBeCloseTo(expectedBigRe, 8);
    expect(acBig).toBeCloseTo(expectedBigRe, 8);

    // RT65-03: Negative zero imaginary branch cut preserved on IMACOSH
    expect(Number(evaluateFormula('=IMAGINARY(LEGACY.IMACOSH("-2-0i"))', emptyCtx).value)).toBeCloseTo(-Math.PI, 10);
    expect(Number(evaluateFormula('=IMAGINARY(LEGACY.IMACOSH("-0.5-0i"))', emptyCtx).value)).toBeCloseTo(-Math.acos(-0.5), 10);
    expect(Number(evaluateFormula('=IMAGINARY(LEGACY.IMACOSH("-1-0i"))', emptyCtx).value)).toBeCloseTo(-Math.PI, 10);

    // RT65-04: IMLOG / LEGACY.IMLOG reject boolean base with #VALUE!
    expect(evaluateFormula('=LEGACY.IMLOG("100",TRUE)', emptyCtx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=IMLOG("100",FALSE)', emptyCtx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });

  test("RT65-05, RT65-06, RT65-07 & RT65-08: Unmasked CPC proof, strict non-media rejection, exact Netflix 10-K labels & row-collision guards", async () => {
    // RT65-05: Broken CPC=$99.99 MUST FAIL MEDIA_CPC_REV_PROOF even when Impressions × eCPM passes!
    const csvCpc = [
      "Meta Ads ($ in Millions; Ad Impressions in Billions; Ad Clicks in Millions),FY2025",
      "Ad Impressions,1000",
      "eCPM,$10.00",
      "Ad Clicks,5000",
      "CPC,$99.99",
      "Advertising Revenue,10000",
    ].join("\n");
    const rCpc = runMediaAdtechAudit({ xlsxModel: await parseCsvWorkbook(csvCpc, "cpc.csv") });
    expect(rCpc.overallStatus).toBe("FAIL");
    expect(rCpc.checks.some((c) => c.accountKey === "MEDIA_CPC_REV_PROOF" && c.status === "FAIL")).toBe(true);

    // RT65-06: Telecom, B2B SaaS, Bank & Retail sheets with Subscription Rev / Gross Bookings / Ad Rev MUST return INCOMPLETE
    for (const badCsv of [
      "Enterprise B2B SaaS ARR Waterfall ($ in Millions),FY2025\nSubscription Revenue,500\nGross Bookings,600\nChange in Deferred Revenue,100\nGross Profit,400\nGross Margin,80%",
      "Wireless Postpaid Telecom Carrier ($ in Millions),FY2025\nBeginning Subscribers,90\nEnding Subscribers,92\nSubscription Revenue,5000\nGross Profit,3000\nGross Margin,60%",
      "Commercial Bank Basel III ($ in Millions),FY2025\nSubscription Revenue,200\nGross Profit,180\nGross Margin,90%",
      "Retail E-Commerce ($ in Millions),FY2025\nAdvertising Revenue,300\nGross Profit,210\nGross Margin,70%",
    ]) {
      const rBad = runMediaAdtechAudit({ xlsxModel: await parseCsvWorkbook(badCsv, "non_media.csv") });
      expect(rBad.overallStatus).toBe("INCOMPLETE");
    }

    // RT65-07 & RT65-08: Exact Netflix 10-K labels (Paid memberships at beginning/end of period, Average monthly revenue per paying membership) + Average Paid Subscribers excluded from END_SUBS!
    const csvNflx = [
      "Netflix Streaming Model (Paid Memberships in Millions; $ in Millions),Q1 2025,Q2 2025",
      "Paid memberships at beginning of period,290,300",
      "Paid net additions,10,8",
      "Paid memberships at end of period,300,308",
      "Average paying memberships,295,304",
      "Average monthly revenue per paying membership,$11.50,$11.60",
      "Streaming revenues,10177.5,10579.2",
    ].join("\n");
    const rNflx = runMediaAdtechAudit({ xlsxModel: await parseCsvWorkbook(csvNflx, "nflx.csv") });
    expect(rNflx.overallStatus).toBe("PASS");
    expect(rNflx.failCount).toBe(0);
    expect(rNflx.passCount).toBe(5); // 2 Net Adds + 2 ARM Rev + 1 Carryforward = 5!
    expect(rNflx.metrics.latestEndSubs).toBe(308e6);

    // RT65-08: Cost of Gaming Revenue MUST NOT match GAMING_GAAP_REV; Content Amortization / Revenue MUST NOT match dollar CONTENT_AMORT!
    const csvCol = [
      "Gaming Studio ($ in Millions),FY2025",
      "Cost of Gaming Revenue,300",
      "Change in Deferred Revenue,100",
      "Gross Bookings,400",
      "Cash Content Spend,1200",
      "Content Amortization / Revenue,0.65",
    ].join("\n");
    const rCol = runMediaAdtechAudit({ xlsxModel: await parseCsvWorkbook(csvCol, "col.csv") });
    expect(rCol.checks.some((c) => c.accountKey === "MEDIA_BOOKINGS_BRIDGE_PROOF")).toBe(false);
    expect(rCol.checks.some((c) => c.accountKey === "MEDIA_WATCH_CONTENT_BURN")).toBe(false);
  });

  test("RT65-09, RT65-10, RT65-11, RT65-12, RT65-13, RT65-14, RT65-15 & RT65-16: Scale isolation, consensus EUR currency & CPC$ CAD guard, >100% Content Amort %, domain guards, Q1 churn annualization, Q4|FY|Q1 carryforward & unit strings", async () => {
    // RT65-09: "Billions of Hours Viewed" MUST NOT set moneyScale=1e9; "Paid Subscribers (000s)" MUST set subScale=1e3; "(in $M)" MUST set rowScale=1e6!
    const csvScale = [
      "Netflix Engagement — Billions of Hours Viewed ($ in thousands; Paid Subscribers (000s)),FY2025",
      "Beginning Paid Subscribers,100000",
      "Ending Paid Subscribers,100000",
      "Monthly Streaming ARM,$10.00/member",
      "Subscription Revenue (in $M),12000",
    ].join("\n");
    const rSc = runMediaAdtechAudit({ xlsxModel: await parseCsvWorkbook(csvScale, "scale.csv") });
    expect(rSc.overallStatus).toBe("PASS");
    expect(rSc.passCount).toBe(1);

    // RT65-10: Pure EUR sheet with € only in row labels MUST infer EUR cleanly; "CPC$" MUST NOT trigger CAD!
    const csvEur = [
      "Spotify Model (Subscribers in Millions; in Millions),FY2025",
      "Beginning Paid Subscribers,200",
      "Ending Paid Subscribers,200",
      "Monthly Streaming ARM (€/mo),5.00",
      "Streaming Revenue (€M),12000",
    ].join("\n");
    const rEur = runMediaAdtechAudit({ xlsxModel: await parseCsvWorkbook(csvEur, "spot_eur.csv") });
    expect(rEur.currency).toBe("EUR");
    expect(rEur.overallStatus).toBe("PASS");

    const csvCpcDollar = [
      "Performance Ads ($ in Millions; Ad Clicks in Millions),FY2025",
      "Ad Clicks,1000",
      "CPC$,0.50",
      "Advertising Revenue,500",
    ].join("\n");
    const rCpcD = runMediaAdtechAudit({ xlsxModel: await parseCsvWorkbook(csvCpcDollar, "cpcd.csv") });
    expect(rCpcD.currency).toBe("USD");
    expect(rCpcD.overallStatus).toBe("PASS");

    // RT65-11: Content Amort % = 1.25 (125%) on a decimal sheet MUST NOT flip Gross Margin 0.45 to 0.0045!
    const bAmort = buildCleanXlsxBytes([
      {
        name: "Early_Streamer",
        rows: [
          ["Early Streamer ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Streaming Revenue", 1000],
          ["Content Amortization", 1250],
          ["Content Amortization % of Revenue", 1.25],
          ["Media Gross Profit", 450],
          ["Media Gross Margin (%)", 0.45],
        ],
      },
    ]);
    const rAmort = runMediaAdtechAudit({ xlsxModel: await parseXlsxBytes(bAmort, "amort.xlsx") });
    expect(rAmort.overallStatus).toBe("PASS");
    expect(rAmort.failCount).toBe(0);
    expect(rAmort.warningCount).toBe(0);

    // RT65-12: Negative CPC & Negative Content Cash-to-Amort emit explicit FAIL domain guards
    const csvNeg = [
      "Neg Test ($ in Millions; Ad Clicks in Millions),FY2025",
      "Ad Clicks,100",
      "CPC,-0.50",
      "Advertising Revenue,50",
      "Content Cash-to-Amort Ratio (x),-1.5",
    ].join("\n");
    const rNeg = runMediaAdtechAudit({ xlsxModel: await parseCsvWorkbook(csvNeg, "neg.csv") });
    expect(rNeg.checks.some((c) => c.accountKey === "MEDIA_CPC_DOMAIN_ERR" && c.status === "FAIL")).toBe(true);
    expect(rNeg.checks.some((c) => c.accountKey === "MEDIA_CASH_TO_AMORT_DOMAIN_ERR" && c.status === "FAIL")).toBe(true);

    // RT65-13 & RT65-14 & RT65-16: Q1 20% churn annualizes >40% (Watch 1 fires!) AND Q4 2024 | FY 2024 | Q1 2025 still verifies Q4 -> Q1 carryforward!
    const csvQ = [
      "Streamer Earnings (Subscribers in Millions),Q4 2024,FY 2024,Q1 2025",
      "Beginning Paid Subscribers,280,250,999",
      "Churned Paid Subscribers,10,40,200",
      "Ending Paid Subscribers,300,300,800",
    ].join("\n");
    const rQ = runMediaAdtechAudit({ xlsxModel: await parseCsvWorkbook(csvQ, "q4_fy_q1.csv") });
    expect(rQ.checks.some((c) => c.accountKey === "MEDIA_SUB_CARRYFORWARD_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rQ.checks.some((c) => c.accountKey === "MEDIA_WATCH_HIGH_CHURN" && c.status === "WARNING" && c.period === "Q1 2025")).toBe(true);
  });

  test("RT65-17, RT65-18 & RT65-19: Deal-Room Annualized Churn & CPM->GM cascade dedup, Exporter currency formula-injection neutralization & CLI ANSI-safe --currency error", async () => {
    // RT65-17a: Q1 Annualized Churn cascades from Sub Rollforward typo -> ONLY 1 CRITICAL!
    const csvAnnCas = [
      "Streamer Q1 (Subscribers in Millions),Q1 2025",
      "Beginning Paid Subscribers,100",
      "Gross Paid Subscriber Additions,10",
      "Churned Paid Subscribers,5",
      "Ending Paid Subscribers,120", // Typo: true = 105!
      "Annualized Subscriber Churn Rate,19.51%", // 5 / avg(100,105)=102.5 * 4 = 19.512%!
    ].join("\n");
    const drAnn = runExecutiveDiligenceSuite({ xlsxModel: await parseCsvWorkbook(csvAnnCas, "ann_cas.csv") });
    const critAnn = drAnn.redFlags.filter((f) => f.pillar === "MEDIA_ADTECH" && f.priority === "CRITICAL");
    expect(critAnn.length).toBe(1);

    // RT65-17b: CPM Ad Revenue typo cascades to Media Gross Margin when Ad Revenue is denominator -> ONLY 1 CRITICAL!
    const csvCpmGm = [
      "Pure AdTech ($ in Millions; Ad Impressions in Billions),FY2025",
      "Ad Impressions,1000",
      "eCPM,$10.00",
      "Advertising Revenue,12000", // Typo: true = 10000!
      "Media Gross Profit,6000",
      "Media Gross Margin,60.0%", // 6000 / 10000 = 60.0%!
    ].join("\n");
    const drCpm = runExecutiveDiligenceSuite({ xlsxModel: await parseCsvWorkbook(csvCpmGm, "cpm_gm.csv") });
    const critCpm = drCpm.redFlags.filter((f) => f.pillar === "MEDIA_ADTECH" && f.priority === "CRITICAL");
    expect(critCpm.length).toBe(1);

    // RT65-18: Exporter neutralizes malicious currency "=1+1" in BOTH tabs!
    const rRep = runMediaAdtechAudit({ xlsxModel: await parseCsvWorkbook(csvCpmGm, "cpm_gm.csv") });
    rRep.currency = "=1+1";
    if (rRep.schedule[0]) rRep.schedule[0].currency = "=1+1";
    const expBytes = exportMediaAdtechAuditXlsx(rRep);
    const parsedExp = await parseXlsxBytes(expBytes, "safe_media.xlsx");
    expect(String(parsedExp.sheets[0]!.cells.get("B5")?.cachedValue ?? "").startsWith("'")).toBe(true);
    expect(String(parsedExp.sheets[1]!.cells.get("C5")?.cachedValue ?? "").startsWith("'")).toBe(true);

    // RT65-19: CLI strips ANSI escape codes from invalid --currency error & rejects underflowing --materiality!
    const dir = mkdtempSync(join(tmpdir(), "cf-rt65-"));
    try {
      const dummy = join(dir, "d.csv");
      writeFileSync(dummy, "M,FY2025\nDAU,10\n");
      const resAnsi = spawnSync("bun", ["run", "packages/cli/src/index.ts", "media", dummy, "--currency", "\x1b[31mXYZ"], {
        encoding: "utf-8",
      });
      expect(resAnsi.status).toBe(1);
      expect(resAnsi.stderr).not.toContain("\x1b");
      const resMat = spawnSync("bun", ["run", "packages/cli/src/index.ts", "media", dummy, "--materiality", "0.0000001"], {
        encoding: "utf-8",
      });
      expect(resMat.status).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
