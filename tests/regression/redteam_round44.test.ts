import { describe, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import {
  buildCapitalizedInterestAuditMemoMarkdown,
  runCapitalizedInterestAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot Round 44 Red-Team Regression Suite (RT44-01 .. RT44-16)", () => {
  test("RT44-01 & RT44-02: US GAAP ASC 835-20 does NOT deduct temp investment income & caps specific base at WAAE; IFRS IAS 23.12 uses full specific principal & deducts temp income floored at 0", async () => {
    // 1. US GAAP (ASC 835-20-30-10): temp inv income = $3M MUST NOT be deducted from specific avoidable interest;
    //    and Specific Base = min(WAAE=100, SpecificPrincipal=200) = 100 => 100 * 6% = 6 (NOT 200 * 6% - 3 = 9!).
    const gaapBytes = buildCleanXlsxBytes([
      {
        name: "ASC835_US_GAAP",
        rows: [
          ["ASC 835-20 Capitalized Interest Schedule (USD in millions)", "FY 2025"],
          ["Total WAAE", 100],
          ["Specific Borrowing Principal", 200],
          ["Specific Borrowing Rate", 0.06],
          ["Temporary Investment Income", 3],
          ["Specific Borrowing Avoidable Interest", 6],
          ["Total Avoidable Interest", 6],
          ["Total Actual Interest Incurred", 25],
          ["Capitalized Interest", 6],
          ["Net Interest Expense", 19],
        ],
      },
    ]);
    const gaapModel = await parseXlsxBytes(gaapBytes, "gaap_rt44.xlsx");
    const gaapRep = runCapitalizedInterestAudit({ xlsxModel: gaapModel });
    expect(gaapRep.metrics.standardLabel).toBe("ASC 835-20");
    expect(gaapRep.overallStatus).toBe("PASS");
    expect(gaapRep.failCount).toBe(0);

    // 2. IFRS (IAS 23.12): WAAE = 100 < Specific Principal = 200 => Specific Borrowing Cost is on FULL 200 * 6% = 12,
    //    MINUS Temporary Investment Income = 15 => floored at 0 (never negative -3!).
    const ifrsBytes = buildCleanXlsxBytes([
      {
        name: "IAS23_IFRS",
        rows: [
          ["IAS 23 Borrowing Costs Schedule (EUR in millions)", "FY 2025"],
          ["Total WAAE", 100],
          ["Specific Borrowing Principal", 200],
          ["Specific Borrowing Rate", 0.06],
          ["Temporary Investment Income", 15],
          ["Specific Borrowing Avoidable Interest", 0],
          ["Total Avoidable Interest", 0],
          ["Total Actual Interest Incurred", 20],
          ["Capitalized Interest", 0],
          ["Net Interest Expense", 20],
        ],
      },
    ]);
    const ifrsModel = await parseXlsxBytes(ifrsBytes, "ifrs_rt44.xlsx");
    const ifrsRep = runCapitalizedInterestAudit({ xlsxModel: ifrsModel });
    expect(ifrsRep.metrics.standardLabel).toBe("IAS 23");
    expect(ifrsRep.overallStatus).toBe("PASS");
    expect(ifrsRep.failCount).toBe(0);

    // And IAS 23.12 when WAAE < Specific Principal and Temp Inv Income = 2 => 200 * 6% - 2 = 10 (NOT 100 * 6% - 2 = 4!)
    const ifrsExcessPrincBytes = buildCleanXlsxBytes([
      {
        name: "IAS23_FullPrincipal",
        rows: [
          ["IAS 23 Borrowing Costs Schedule (EUR in millions)", "FY 2025"],
          ["Total WAAE", 100],
          ["Specific Borrowing Principal", 200],
          ["Specific Borrowing Rate", 0.06],
          ["Temporary Investment Income", 2],
          ["Specific Borrowing Avoidable Interest", 10],
          ["Total Avoidable Interest", 10],
          ["Total Actual Interest Incurred", 35],
          ["Capitalized Interest", 10],
          ["Net Interest Expense", 25],
        ],
      },
    ]);
    const ifrsEpRep = runCapitalizedInterestAudit({
      xlsxModel: await parseXlsxBytes(ifrsExcessPrincBytes, "ifrs_ep.xlsx"),
    });
    expect(ifrsEpRep.overallStatus).toBe("PASS");
    expect(ifrsEpRep.failCount).toBe(0);
  });

  test("RT44-03, RT44-05, RT44-06, RT44-07, RT44-08, RT44-09: Signed Net Interest Expense sign-flip, negative CapInt, Actual Interest Floor, domain bounds, branch-scoped errors & negative CIP additions", async () => {
    // Sign-flipped Net Interest Expense (-60 when Actual=80, CapInt=20) MUST FAIL (RT44-03)
    const signFlipBytes = buildCleanXlsxBytes([
      {
        name: "CapInt_SignFlip",
        rows: [
          ["ASC 835-20 Capitalized Interest (USD in millions)", "FY 2025"],
          ["Total WAAE", 200],
          ["Specific Borrowing Principal", 200],
          ["Specific Borrowing Rate", 0.10],
          ["Total Avoidable Interest", 20],
          ["Total Actual Interest Incurred", 80],
          ["Capitalized Interest", 20],
          ["Net Interest Expense", -60], // Sign-flipped! Expected +60!
        ],
      },
    ]);
    const signFlipRep = runCapitalizedInterestAudit({
      xlsxModel: await parseXlsxBytes(signFlipBytes, "signflip.xlsx"),
    });
    expect(signFlipRep.checks.some((c) => c.accountKey === "INT_EXP_BRIDGE" && c.status === "FAIL")).toBe(true);

    // Negative Capitalized Interest (-15) MUST FAIL (RT44-03)
    const negCapIntBytes = buildCleanXlsxBytes([
      {
        name: "CapInt_Negative",
        rows: [
          ["ASC 835-20 Capitalized Interest (USD in millions)", "FY 2025"],
          ["Total WAAE", 200],
          ["Total Avoidable Interest", 15],
          ["Total Actual Interest Incurred", 80],
          ["Capitalized Interest", -15],
          ["Net Interest Expense", 65],
        ],
      },
    ]);
    const negCapRep = runCapitalizedInterestAudit({
      xlsxModel: await parseXlsxBytes(negCapIntBytes, "negcap.xlsx"),
    });
    expect(negCapRep.checks.some((c) => c.accountKey === "CAPINT_SIGN_ERROR" && c.status === "FAIL")).toBe(true);

    // RT44-06: Total Actual Interest < Specific Interest + General Interest MUST FAIL ACTUAL_INT_FLOOR
    const floorBreakBytes = buildCleanXlsxBytes([
      {
        name: "CapInt_FloorBreak",
        rows: [
          ["ASC 835-20 Capitalized Interest (USD in millions)", "FY 2025"],
          ["Total WAAE", 300],
          ["Specific Borrowing Principal", 200],
          ["Specific Borrowing Rate", 0.06], // 12
          ["General Borrowing Principal", 1000],
          ["General Borrowing Interest", 80],
          ["General Borrowing Capitalization Rate", 0.08],
          ["Total Avoidable Interest", 20],
          ["Total Actual Interest Incurred", 80], // < 12 + 80 = 92!
          ["Capitalized Interest", 20],
          ["Net Interest Expense", 60],
        ],
      },
    ]);
    const floorRep = runCapitalizedInterestAudit({
      xlsxModel: await parseXlsxBytes(floorBreakBytes, "floor.xlsx"),
    });
    expect(floorRep.checks.some((c) => c.accountKey === "ACTUAL_INT_FLOOR" && c.status === "FAIL")).toBe(true);

    // RT44-07 & RT44-09: Negative WAAE domain breach + negative CIP Additions warning
    const domainBytes = buildCleanXlsxBytes([
      {
        name: "CapInt_Domain",
        rows: [
          ["ASC 835-20 Capitalized Interest (USD in millions)", "FY 2025"],
          ["Total WAAE", -50],
          ["Total Actual Interest Incurred", 50],
          ["Capitalized Interest", 5],
          ["Beginning CIP", 100],
          ["CIP Additions", -10],
          ["Transfers to PP&E", 20],
          ["Ending CIP", 75],
        ],
      },
    ]);
    const domainRep = runCapitalizedInterestAudit({
      xlsxModel: await parseXlsxBytes(domainBytes, "domain.xlsx"),
    });
    expect(domainRep.checks.some((c) => c.accountKey === "WAAE_TOTAL_DOMAIN" && c.status === "FAIL")).toBe(true);
    expect(domainRep.warnings.some((w) => w.includes("negative CIP Additions"))).toBe(true);

    // RT44-08: Error in CIP branch must NOT suppress P&L Interest Bridge checks!
    const branchErrBytes = buildCleanXlsxBytes([
      {
        name: "CapInt_BranchIsolation",
        rows: [
          ["ASC 835-20 Capitalized Interest (USD in millions)", "FY 2025"],
          ["Total WAAE", 200],
          ["Total Avoidable Interest", 10],
          ["Total Actual Interest Incurred", 50],
          ["Capitalized Interest", 10],
          ["Net Interest Expense", 30], // Break (50 - 10 = 40 != 30) — MUST STILL BE CAUGHT!
          ["Beginning CIP", { formula: "1/0" }], // #DIV/0! only in CIP branch
          ["CIP Additions", 40],
          ["Ending CIP", 150],
        ],
      },
    ]);
    const branchRep = runCapitalizedInterestAudit({
      xlsxModel: await parseXlsxBytes(branchErrBytes, "branch.xlsx"),
    });
    expect(branchRep.checks.some((c) => c.kind === "CAPINT_EVAL_ERROR")).toBe(true);
    expect(branchRep.checks.some((c) => c.accountKey === "INT_EXP_BRIDGE" && c.status === "FAIL")).toBe(true);
  });

  test("RT44-04 & RT44-14: SEC 10-K/IAS 23 real-world labels, CapEx-including-CapInt no double count, reject amortization/cash-paid from stealing CAP_INTEREST & intensity in memo", async () => {
    const secBytes = buildCleanXlsxBytes([
      {
        name: "Note_11_Borrowing_Costs",
        rows: [
          ["Note 11 — Capitalized Interest & CIP Rollforward (USD in millions)", "FY 2025"],
          ["Total Interest Incurred", 100],
          ["Interest Capitalized", 20],
          ["Amortization of Capitalized Interest", 4], // MUST NOT overwrite Interest Capitalized!
          ["Cash Paid for Interest", 85], // MUST NOT overwrite Total Interest Incurred or Capitalized Interest!
          ["Interest Expense, Net", 80],
          ["Beginning Construction in Progress", 200],
          ["Capital Expenditures (including capitalized interest)", 150], // ALREADY includes 20 CapInt -> no double count!
          ["Transfers to Property, Plant and Equipment", 100],
          ["Ending Construction in Progress", 250], // 200 + 150 - 100 = 250!
        ],
      },
    ]);
    const secRep = runCapitalizedInterestAudit({
      xlsxModel: await parseXlsxBytes(secBytes, "sec10k_capint.xlsx"),
    });
    expect(secRep.overallStatus).toBe("PASS");
    expect(secRep.failCount).toBe(0);
    expect(secRep.metrics.latestCapitalizedInterest).toBeCloseTo(20_000_000, 0);
    expect(secRep.metrics.latestCapIntIntensityPct).toBeCloseTo(0.2, 6);
    const memo = buildCapitalizedInterestAuditMemoMarkdown(secRep);
    expect(memo).toContain("Capitalized Interest Intensity:");
    expect(memo).toContain("20.00%");
  });

  test("RT44-10 & RT44-13: Deal-Room cascades CIP_ROLLFORWARD->CIP_CARRYFORWARD & GEN_CAP_RATE->AVOID_GENERAL without falsely demoting independent P&L/CIP breaks", async () => {
    const drBytes = buildCleanXlsxBytes([
      {
        name: "CapInt_Cascade",
        rows: [
          ["ASC 835-20 Capitalized Interest & CIP (USD in millions)", "FY 2024", "FY 2025"],
          ["Total WAAE", 300, 400],
          ["Specific Borrowing Principal", 200, 200],
          ["Specific Borrowing Rate", 0.05, 0.05],
          ["General Borrowing Principal", 1000, 1000],
          ["General Borrowing Interest", 80, 80],
          ["General Borrowing Capitalization Rate", 0.10, 0.08], // FY24 wrong rate (10% vs 8%) -> causes AVOID_GENERAL break!
          ["Specific Borrowing Avoidable Interest", 10, 10],
          ["General Borrowing Avoidable Interest", 10, 16], // 100 * 10% = 10 vs 100 * 8% = 8
          ["Total Avoidable Interest", 20, 26],
          ["Total Actual Interest Incurred", 100, 100],
          ["Capitalized Interest", 20, 26],
          ["Net Interest Expense", 80, 74],
          ["Beginning CIP", 100, 270],
          ["CIP Additions", 200, 200],
          ["Transfers to PP&E", 50, 100],
          ["Ending CIP", 300, 396], // FY24 rollforward FAIL (100+200+20-50=270 != 300), FY25 Beg CIP=270 == FY24 expected End CIP (true cascade!)
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(drBytes, "dr_capint.xlsx") });
    const ciPillar = dr.pillars.find((p) => p.id === "CAP_INTEREST_ASC835")!;
    expect(ciPillar).toBeDefined();
    expect(ciPillar.status).toBe("FAIL");
    // Cascaded FY25 CIP carryforward should be demoted from CRITICAL to HIGH because FY24 CIP_ROLLFORWARD failed!
    const rfFlag = dr.redFlags.find((f) => f.pillar === "CAP_INTEREST_ASC835" && f.title.includes("Rollforward Break"));
    const carryFlag = dr.redFlags.find((f) => f.pillar === "CAP_INTEREST_ASC835" && f.title.includes("Carryforward"));
    expect(rfFlag).toBeDefined();
    expect(rfFlag!.priority).toBe("CRITICAL");
    expect(carryFlag).toBeDefined();
    expect(carryFlag!.priority).toBe("HIGH");

    // Verify stale Pillar 23 comment is cleaned up (RT44-13)
    const dealRoomSrc = readFileSync(join(process.cwd(), "packages/core/src/dealRoom.ts"), "utf8");
    expect(dealRoomSrc).not.toContain("Pillar 23: SaaS ARR");
    expect(dealRoomSrc).toMatch(/Pillar (?:27|[3-9]\d): SaaS ARR/);
  });

  test("RT44-11 & RT44-12: Complex inverse trig/hyperbolic branch cuts, small-|z| stability, exact poles, LEGACY.LOGINV empty args & LEGACY.NORMSINV boolean rejection", () => {
    const evalF = (f: string) =>
      evaluateFormula(f, {
        currentSheet: "RT44",
        getCellValue: () => ({ status: "OK" as const, value: null }),
      });

    // C99 branch cut on IMASIN("-2+0i"): real = -pi/2, imag > 0 (acosh(2) ≈ +1.3169578969)
    expect(Number(evalF('=IMREAL(IMASIN_ADD("-2+0i"))').value)).toBeCloseTo(-Math.PI / 2, 10);
    expect(Number(evalF('=IMAGINARY(IMASIN_ADD("-2+0i"))').value)).toBeCloseTo(Math.acosh(2), 10);

    // Small-|z| cancellation stability (1e-20 + 1e-20i -> preserves ~1e-20 instead of collapsing to 0!)
    expect(Number(evalF('=IMREAL(IMASIN_ADD("1e-20+1e-20i"))').value)).toBeCloseTo(1e-20, 28);
    expect(Number(evalF('=IMAGINARY(IMASIN_ADD("1e-20+1e-20i"))').value)).toBeCloseTo(1e-20, 28);
    expect(Number(evalF('=IMAGINARY(IMATAN_ADD("0+1e-20i"))').value)).toBeCloseTo(1e-20, 28);

    // Exact pole guard on IMATAN("0+i") and IMATANH("1+0i"), while near-pole 0+1.0000000000000002i evaluates cleanly!
    expect(evalF('=IMATAN_ADD("0+i")').status).toBe("ERROR");
    expect(evalF('=IMATANH_ADD("1+0i")').status).toBe("ERROR");
    expect(evalF('=IMATAN_ADD("0+1.0000000000000002i")').status).toBe("OK");

    // IMACOSH small-b stability: 0.5 + 1e-20i -> real ≈ 0, imag ≈ acos(0.5) = pi/3
    expect(Number(evalF('=IMREAL(IMACOSH_ADD("0.5+1e-20i"))').value)).toBeCloseTo(0, 12);
    expect(Number(evalF('=IMAGINARY(IMACOSH_ADD("0.5+1e-20i"))').value)).toBeCloseTo(Math.PI / 3, 10);

    // RT44-12: LEGACY.LOGINV empty optional args default to mean=0, sd=1 (so p=0.5 -> exp(0)=1)
    expect(Number(evalF("=LEGACY.LOGINV(0.5, , )").value)).toBeCloseTo(1, 10);
    expect(Number(evalF("=LEGACY.LOGINV(0.5, 0, )").value)).toBeCloseTo(1, 10);
    expect(evalF("=LEGACY.LOGINV(0.5, 0, 0)").status).toBe("ERROR");

    // RT44-12: LEGACY.NORMSINV / NORMSINV reject boolean TRUE/FALSE with #VALUE!
    const boolNorm = evalF("=LEGACY.NORMSINV(TRUE)");
    expect(boolNorm.status).toBe("ERROR");
    expect(boolNorm.errorCode).toBe("#VALUE!");
  });
});
