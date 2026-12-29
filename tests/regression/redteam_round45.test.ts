import { describe, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import {
  buildSoftwareCapAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runSoftwareCapAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportSoftwareCapAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot Round 45 Red-Team Regression Suite (RT45-01 .. RT45-15)", () => {
  test("RT45-01 & RT45-03: Software impairment in Gross (ASC 350-40 direct write-down) OR Accum Amort (IAS 38) never double-subtracts, and partially amortized retirements reconcile cleanly", async () => {
    // 1. Direct Gross Write-Down (ASC 350-40 / ASC 360-10-35-20): BegGross=100 + Add=20 - Imp=10 = EndGross=110; EndAccum=45; EndNBV=65 (=110-45!)
    const grossImpBytes = buildCleanXlsxBytes([
      {
        name: "ASC350_DirectGrossImp",
        rows: [
          ["ASC 350-40 Internal-Use Software (USD in millions)", "FY 2025"],
          ["Beginning Gross Capitalized Software", 100],
          ["Capitalized Software Additions", 20],
          ["Software Impairment", 10],
          ["Ending Gross Capitalized Software", 110],
          ["Beginning Accumulated Amortization - Software", 30],
          ["Software Amortization Expense", 15],
          ["Ending Accumulated Amortization - Software", 45],
          ["Beginning Net Capitalized Software", 70],
          ["Ending Net Capitalized Software", 65],
        ],
      },
    ]);
    const grossImpRep = runSoftwareCapAudit({ xlsxModel: await parseXlsxBytes(grossImpBytes, "gross_imp.xlsx") });
    expect(grossImpRep.overallStatus).toBe("PASS");
    expect(grossImpRep.failCount).toBe(0);

    // 2. Impairment in Accumulated Amortization & Impairment (IAS 38): EndGross=120; BegAccum=30+Amort=20+Imp=10=EndAccum=60; EndNBV=60 (=120-60!)
    const accumImpBytes = buildCleanXlsxBytes([
      {
        name: "IAS38_AccumImp",
        rows: [
          ["IAS 38 Capitalized Software Development Costs (EUR in millions)", "FY 2025"],
          ["Beginning Gross Capitalized Software", 100],
          ["Capitalized Software Additions", 20],
          ["Ending Gross Capitalized Software", 120],
          ["Beginning Accumulated Amortization - Software", 30],
          ["Software Amortization Expense", 20],
          ["Software Impairment", 10],
          ["Ending Accumulated Amortization - Software", 60],
          ["Beginning Net Capitalized Software", 70],
          ["Ending Net Capitalized Software", 60],
        ],
      },
    ]);
    const accumImpRep = runSoftwareCapAudit({ xlsxModel: await parseXlsxBytes(accumImpBytes, "accum_imp.xlsx") });
    expect(accumImpRep.overallStatus).toBe("PASS");
    expect(accumImpRep.failCount).toBe(0);

    // 3. Partially Amortized Software Retirement (RT45-03): Gross retired = 25, Accum on retired = 10 -> Disposed NBV = 15!
    const partRetBytes = buildCleanXlsxBytes([
      {
        name: "ASC350_PartialRetire",
        rows: [
          ["ASC 350-40 Internal-Use Software (USD in millions)", "FY 2025"],
          ["Beginning Gross Capitalized Software", 100],
          ["Capitalized Software Additions", 20],
          ["Software Retirements", 25],
          ["Ending Gross Capitalized Software", 95],
          ["Beginning Accumulated Amortization - Software", 40],
          ["Software Amortization Expense", 15],
          ["Accumulated Amortization on Retired Software", 10],
          ["Ending Accumulated Amortization - Software", 45],
          ["Beginning Net Capitalized Software", 60],
          ["Ending Net Capitalized Software", 50],
        ],
      },
    ]);
    const partRetRep = runSoftwareCapAudit({ xlsxModel: await parseXlsxBytes(partRetBytes, "part_ret.xlsx") });
    expect(partRetRep.overallStatus).toBe("PASS");
    expect(partRetRep.failCount).toBe(0);
  });

  test("RT45-02 & RT45-04: Real-world SEC 10-K / S-1 / ASU 2018-15 labels match cleanly & reject headcount, cash-paid, acquired intangibles & PP&E/ROU lines", async () => {
    const secBytes = buildCleanXlsxBytes([
      {
        name: "Note_8_Software_ASU2018_15",
        rows: [
          ["Note 8 — Internal-Use Software & Cloud Computing Implementation Costs (ASU 2018-15) (USD in millions)", "FY 2025"],
          ["Research and development, gross", 200],
          ["Total R&D headcount", 950], // MUST NOT overwrite Gross R&D!
          ["Additions to internal-use software", 40],
          ["Cash paid for capitalized software", 38], // MUST NOT overwrite accrual additions!
          ["Research and development expenses, net", 160],
          ["Beginning software development costs, gross", 100],
          ["Ending software development costs, gross", 140],
          ["Beginning Accumulated Amortization - Software", 30],
          ["Accumulated amortization of acquired intangibles", 999], // MUST NOT hijack SW accum amort!
          ["Software Amortization Expense", 25],
          ["Ending Accumulated Amortization - Software", 55],
          ["Capitalized software, net of accumulated amortization", 85], // 140 - 55 = 85!
          ["Write-down of right-of-use asset", 12], // MUST NOT hijack SW impairment!
          ["Retirements of fixed assets", 18], // MUST NOT hijack SW retirements!
          ["Software Useful Life (Months)", 48], // 48 months -> 4.0 years!
          ["Beginning Deferred Contract Acquisition Costs", 50],
          ["Sales commission capitalization", 20],
          ["Amortization of Deferred Commissions", 15],
          ["Deferred contract acquisition costs", 55], // 50 + 20 - 15 = 55!
        ],
      },
    ]);
    const secRep = runSoftwareCapAudit({ xlsxModel: await parseXlsxBytes(secBytes, "sec10k_swcap.xlsx") });
    expect(secRep.overallStatus).toBe("PASS");
    expect(secRep.failCount).toBe(0);
    expect(secRep.schedule[0]!.swUsefulLifeYears).toBeCloseTo(4, 6);
    expect(secRep.metrics.latestEndSwNbv).toBeCloseTo(85_000_000, 0);
    expect(secRep.metrics.latestEndDefComm).toBeCloseTo(55_000_000, 0);
  });

  test("RT45-05, RT45-06, RT45-07, RT45-11, RT45-12, RT45-13, RT45-15: Domain guards, quarterly life annualization, native currency floor, unambiguous rate 1.5, memo cells/reviewer & export", async () => {
    // 1. Domain guards: Gross R&D=0 & CapSW=50, |EndAccum|>EndGross, CommCap>GrossComm, Rate=1.5 (150%!), EUR negative floor
    const domBytes = buildCleanXlsxBytes([
      {
        name: "SwCap_Domain_EUR",
        rows: [
          ["ASC 350-40 & ASC 340-40 Domain Test (EUR in millions)", "FY 2025"],
          ["Gross R&D Spend", 0],
          ["Capitalized Software Additions", 50],
          ["P&L R&D Expense", -50],
          ["Software Capitalization Rate", 1.5], // 150% out of range (NOT turned into 1.50%!)
          ["Ending Gross Capitalized Software", 150],
          ["Ending Accumulated Amortization - Software", 170], // > 150 over-amortized!
          ["Ending Net Capitalized Software", -20], // negative EUR balance -> expected >= €0.00!
          ["Gross Sales Commissions Incurred", 20],
          ["Capitalized Sales Commissions", 30], // > 20!
          ["Commission Amortization Expense", 5],
          ["Net Sales Commission Expense", -5],
        ],
      },
    ]);
    const domRep = runSoftwareCapAudit({ xlsxModel: await parseXlsxBytes(domBytes, "dom_eur.xlsx") });
    expect(domRep.checks.some((c) => c.accountKey === "SW_CAP_EXCEEDS_RD" && c.status === "FAIL")).toBe(true);
    expect(domRep.checks.some((c) => c.accountKey === "SW_ACCUM_EXCEEDS_GROSS" && c.status === "FAIL")).toBe(true);
    expect(domRep.checks.some((c) => c.accountKey === "COMM_CAP_EXCEEDS_GROSS" && c.status === "FAIL")).toBe(true);
    expect(domRep.checks.some((c) => c.accountKey === "REPORTED_CAP_RATE_DOMAIN" && c.status === "FAIL")).toBe(true);
    const negNbv = domRep.checks.find((c) => c.accountKey === "END_SW_NBV_DOMAIN");
    expect(negNbv).toBeDefined();
    expect(negNbv!.formattedExpected).toBe(">= €0.00");

    // 2. Quarterly Implied Life Annualization (RT45-06): Q4 2025 Beg=100, End=150 (Avg=125), Qtr Amort=10 -> Annualized = 125 / 40 = 3.125 yrs (NOT 12.5 yrs!)
    const qtrBytes = buildCleanXlsxBytes([
      {
        name: "ASC350_Quarterly",
        rows: [
          ["ASC 350-40 Quarterly Software Cap (USD in millions)", "Q4 2025"],
          ["Beginning Gross Capitalized Software", 100],
          ["Capitalized Software Additions", 50],
          ["Ending Gross Capitalized Software", 150],
          ["Beginning Accumulated Amortization - Software", 20],
          ["Software Amortization Expense", 10],
          ["Ending Accumulated Amortization - Software", 30],
          ["Ending Net Capitalized Software", 120],
        ],
      },
    ]);
    const qtrRep = runSoftwareCapAudit({ xlsxModel: await parseXlsxBytes(qtrBytes, "q4.xlsx") });
    expect(qtrRep.metrics.latestImpliedSwLifeYears).toBeCloseTo(3.125, 6);

    // 3. RT45-13: Memo includes Reviewer + Cells + Detail, and XLSX export includes Prepared By / Reviewer + computed Implied columns!
    const memo = buildSoftwareCapAuditMemoMarkdown(qtrRep, {
      clientName: "Meridian Cloud",
      preparedBy: "KB",
      reviewer: "VP Audit",
    });
    expect(memo).toContain("**Reviewer:** VP Audit");
    expect(memo).toContain("| ID | Period | Check | Expected | Actual | Cells | Status | Detail |");
    const expModel = await parseXlsxBytes(
      exportSoftwareCapAuditXlsx(qtrRep, { clientName: "Meridian Cloud", preparedBy: "KB", reviewer: "VP Audit" }),
      "exp_rt45.xlsx",
    );
    expect(expModel.sheets[0]!.cells.get("I1")!.cachedValue).toBe("VP Audit");
    expect(expModel.sheets[1]!.cells.get("H3")!.cachedValue).toBe("Implied R&D Cap Rate");
    expect(expModel.sheets[1]!.cells.get("U3")!.cachedValue).toBe("Implied SW Life (Yrs)");
  });

  test("RT45-08: Deal-Room signed cascading demotion (Gross -> NBV Rollforward, RD Bridge -> Cap Rate) without falsely demoting opposite-sign independent breaks", async () => {
    // End Gross overstated by +20M (120 -> 140), flowing into End NBV (+20M: 75 -> 95) so SW_NBV_GROSS_NET passes while SW_NBV_ROLLFORWARD breaks by +20M (cascaded -> HIGH!),
    // AND wrong Additions breaks both RD_CAP_BRIDGE (CRITICAL) and SW_CAP_RATE_PROOF (cascaded -> HIGH!)
    const cascBytes = buildCleanXlsxBytes([
      {
        name: "SwCap_Cascade",
        rows: [
          ["ASC 350-40 Software Cap Cascade Test (USD in millions)", "FY 2025"],
          ["Gross R&D Spend", 100],
          ["Capitalized Software Additions", 20],
          ["P&L R&D Expense", 70], // RD_CAP_BRIDGE FAIL (exp 80 vs 70)
          ["Software Capitalization Rate", 0.30], // SW_CAP_RATE_PROOF FAIL (cascaded from RD_CAP_BRIDGE -> HIGH!)
          ["Beginning Gross Capitalized Software", 100],
          ["Ending Gross Capitalized Software", 140], // SW_GROSS_ROLLFORWARD FAIL (+20M overstated: exp 120 vs 140)
          ["Beginning Accumulated Amortization - Software", 30],
          ["Software Amortization Expense", 15],
          ["Ending Accumulated Amortization - Software", 45],
          ["Beginning Net Capitalized Software", 70],
          ["Ending Net Capitalized Software", 95], // SW_NBV_GROSS_NET PASS (140-45=95), SW_NBV_ROLLFORWARD FAIL (+20M cascaded -> HIGH!)
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(cascBytes, "dr_swcap.xlsx") });
    const grossFlag = dr.redFlags.find((f) => f.pillar === "SOFTWARE_CAP_ASC350" && f.title.includes("Gross Capitalized Software Rollforward Break"));
    const nbvRfFlag = dr.redFlags.find((f) => f.pillar === "SOFTWARE_CAP_ASC350" && f.title.includes("Net Capitalized Software Rollforward Break"));
    const rateFlag = dr.redFlags.find((f) => f.pillar === "SOFTWARE_CAP_ASC350" && f.title.includes("Software Capitalization Rate Break"));
    expect(grossFlag?.priority).toBe("CRITICAL");
    expect(nbvRfFlag?.priority).toBe("HIGH");
    expect(rateFlag?.priority).toBe("HIGH");
  });

  test("RT45-09 & RT45-14: ODF OpenFormula LEGACY.* optional cumulative args, LEGACY.BETAINV [0,1] endpoints, uniform boolean rejection & Web Studio reset/a11y", () => {
    const evalF = (f: string) =>
      evaluateFormula(f, {
        currentSheet: "RT45",
        getCellValue: () => ({ status: "OK" as const, value: null }),
      });

    // ODF OpenFormula optional Cumulative defaults
    expect(Number(evalF("=LEGACY.GAMMADIST(4,2,3)").value)).toBeCloseTo(1 - (1 + 4 / 3) * Math.exp(-4 / 3), 8);
    expect(Number(evalF("=LEGACY.POISSON(3,4)").value)).toBeCloseTo((1 + 4 + 8 + 32 / 3) * Math.exp(-4), 8);
    expect(Number(evalF("=LEGACY.BETADIST(0.4,2,5,0,1,FALSE)").value)).toBeCloseTo(
      Number(evalF("=BETA.DIST(0.4,2,5,FALSE,0,1)").value),
      8,
    );
    expect(Number(evalF("=LEGACY.BETADIST(0.4,2,5, , , FALSE)").value)).toBeCloseTo(
      Number(evalF("=BETA.DIST(0.4,2,5,FALSE,0,1)").value),
      8,
    );
    expect(Number(evalF("=LEGACY.HYPGEOMDIST(2,5,4,10,TRUE)").value)).toBeCloseTo(
      Number(evalF("=HYPGEOM.DIST(2,5,4,10,TRUE)").value),
      8,
    );

    // ODF OpenFormula LEGACY.BETAINV closed interval [0, 1] -> [A, B], while Excel BETA.INV keeps #NUM!
    expect(Number(evalF("=LEGACY.BETAINV(0,2,5,10,20)").value)).toBe(10);
    expect(Number(evalF("=LEGACY.BETAINV(1,2,5,10,20)").value)).toBe(20);
    expect(evalF("=BETA.INV(0,2,5,10,20)").errorCode).toBe("#NUM!");

    // Uniform boolean rejection on numeric args across all 10 LEGACY.* statistical functions
    expect(evalF("=LEGACY.GAMMADIST(TRUE,2,3,TRUE)").errorCode).toBe("#VALUE!");
    expect(evalF("=LEGACY.BINOMDIST(TRUE,10,0.4,TRUE)").errorCode).toBe("#VALUE!");
    expect(evalF("=LEGACY.POISSON(TRUE,4,TRUE)").errorCode).toBe("#VALUE!");
    expect(evalF("=LEGACY.EXPONDIST(TRUE,0.5,TRUE)").errorCode).toBe("#VALUE!");
    expect(evalF("=LEGACY.WEIBULL(TRUE,2,4,TRUE)").errorCode).toBe("#VALUE!");
    expect(evalF("=LEGACY.BETADIST(TRUE,2,5)").errorCode).toBe("#VALUE!");
    expect(evalF("=LEGACY.HYPGEOMDIST(TRUE,5,4,10)").errorCode).toBe("#VALUE!");
    expect(evalF("=LEGACY.NEGBINOMDIST(TRUE,3,0.5)").errorCode).toBe("#VALUE!");

    // RT45-14: Web Studio accessibility & workspace reset
    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(html).toContain('id="swcap-panel" class="panel swcap-panel hidden" role="region" aria-label="Software Capitalization Audit"');
    expect(mainTs).toContain('document.getElementById("swcap-panel")?.classList.add("hidden")');
  });
});
