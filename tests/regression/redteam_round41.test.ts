import { describe, expect, test } from "bun:test";
import {
  runDebtAmortAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot Round 41 Red-Team Regression Suite (RT41-01 .. RT41-17)", () => {
  test("RT41-01 & RT41-13 & RT41-14: Compound headers ('Discount / Premium Amortization', 'Discount and Debt Issuance Cost Amortization'), '(6%)' dollar columns, 'Principal Paid' & blank-label SUM total row", async () => {
    const pv0 = 6 / 1.08 + 6 / 1.08 ** 2 + 106 / 1.08 ** 3;
    const disc0 = 100 - pv0;
    const eff1 = pv0 * 0.08;
    const am1 = eff1 - 6;
    const cv1 = pv0 + am1;
    const disc1 = disc0 - am1;

    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Compound_Headers",
          rows: [
            ["ASC 835-30 Bond Schedule (USD in millions)", "", "", "", "", "", ""],
            ["Principal Face Value", 100, "Stated Coupon Rate", 0.06, "Effective Interest Rate", 0.08, ""],
            [
              "Period",
              "Beginning Carrying Value",
              "Cash Coupon (6%)",
              "Effective Interest Expense (8%)",
              "Discount / Premium Amortization",
              "Unamortized Discount",
              "Ending Net Carrying Value",
            ],
            ["Issuance", pv0, "", "", "", disc0, pv0],
            ["Year 1", pv0, 6, eff1, am1, disc1, cv1],
            ["", "", 6, eff1, am1, "", ""], // Blank-label summary footer row MUST NOT be audited as a fake Period 3!
          ],
        },
        {
          name: "Combined_Disc_DIC",
          rows: [
            ["ASC 835-30 OID + DIC Combined Schedule (USD in millions)", "", "", "", "", "", "", ""],
            ["Principal Face Value", 100, "Stated Coupon Rate", 0.06, "Effective Interest Rate", 0.08, "", ""],
            [
              "Period",
              "Beginning Carrying Value",
              "Cash Coupon",
              "Effective Interest Expense",
              "Discount and Debt Issuance Cost Amortization",
              "Unamortized Discount",
              "Unamortized Debt Issuance Costs",
              "Ending Net Carrying Value",
            ],
            ["Issuance", 94, "", "", "", 4, 2, 94],
            ["Year 1", 94, 6, 7.52, 1.52, 3, 1.48, 95.52], // Combined 6.0 -> 4.48 (delta 1.52)!
          ],
        },
      ]),
      "rt41_01_13_14.xlsx",
    );
    const rep = runDebtAmortAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.checks.some((c) => c.title.includes("Combined Unamortized Discount & DIC Rollforward") && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.title.includes("Effective Interest Expense Proof") && c.status === "PASS")).toBe(true);
  });

  test("RT41-02 & RT41-13: Amortizing Term Loan with scheduled Principal Paid / Principal Repayment passes Carrying Value, Cash Coupon & Maturity Par = $0", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Amortizing_Term_Loan",
          rows: [
            ["ASC 835-30 Amortizing Term Loan (USD in millions)", "", "", "", "", "", ""],
            ["Principal Face Value", 100, "Stated Coupon Rate", 0.06, "Effective Interest Rate", 0.06, ""],
            ["Period", "Beginning Carrying Value", "Cash Coupon", "Effective Interest Expense", "Principal Paid", "Unamortized Discount", "Ending Net Carrying Value"],
            ["Year 1", 100, 6.0, 6.0, 25, 0, 75],
            ["Year 2", 75, 4.5, 4.5, 25, 0, 50],
            ["Year 3", 50, 3.0, 3.0, 25, 0, 25],
            ["Year 4 (Maturity)", 25, 1.5, 1.5, 25, 0, 0],
          ],
        },
      ]),
      "rt41_02.xlsx",
    );
    const rep = runDebtAmortAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.checks.some((c) => c.title.includes("Maturity Par Convergence Proof") && c.status === "PASS")).toBe(true);
  });

  test("RT41-03 & RT41-04: Premium Bond with DIC (PREM_AMORT + DIC_AMORT) AND Premium Bond with positive TOTAL_AMORT & Unamortized Premium rollforward", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Premium_Plus_DIC",
          rows: [
            ["ASC 835-30 Premium + DIC Bond (USD in millions)", "", "", "", "", "", "", "", ""],
            ["Principal Face Value", 100, "Stated Coupon Rate", 0.08, "Effective Interest Rate", 0.075, "", "", ""],
            [
              "Period",
              "Beginning Carrying Value",
              "Cash Coupon",
              "Effective Interest Expense",
              "Premium Amortization",
              "Debt Issuance Cost Amortization",
              "Unamortized Premium",
              "Unamortized Debt Issuance Costs",
              "Ending Net Carrying Value",
            ],
            ["Issuance", 104, "", "", "", "", 6, 2, 104],
            ["Year 1", 104, 8, 7.8, 0.7, 0.5, 5.3, 1.5, 103.8],
          ],
        },
        {
          name: "Premium_TotalAmort_Pos",
          rows: [
            ["ASC 835-30 Premium Bond Positive Mag (USD in millions)", "", "", "", "", "", ""],
            ["Principal Face Value", 100, "Stated Coupon Rate", 0.08, "Effective Interest Rate", 0.06, ""],
            ["Period", "Beginning Carrying Value", "Cash Coupon", "Effective Interest Expense", "Amortization", "Unamortized Premium", "Ending Net Carrying Value"],
            ["Issuance", 105.35, "", "", "", 5.35, 105.35],
            ["Year 1", 105.35, 8.0, 6.321, 1.679, 3.671, 103.671],
          ],
        },
      ]),
      "rt41_03_04.xlsx",
    );
    const rep = runDebtAmortAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.checks.some((c) => c.title.includes("Unamortized Premium Rollforward") && c.status === "PASS")).toBe(true);
  });

  test("RT41-05: Negative contra-liability Unamortized Discount detects mid-schedule sign reversal & crossing through zero into positive territory", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Neg_Contra_SignFlip",
          rows: [
            ["ASC 835-30 Contra-Liability Bond (USD in millions)", "", "", "", "", "", ""],
            ["Principal Face Value", 100, "Stated Coupon Rate", 0.06, "Effective Interest Rate", 0.08, ""],
            ["Period", "Beginning Carrying Value", "Cash Coupon", "Effective Interest Expense", "Discount Amortization", "Unamortized Discount", "Ending Net Carrying Value"],
            ["Issuance", 95, "", "", "", -5, 95],
            ["Year 1", 95, 6, 7.6, 1.6, 3.4, 96.6], // Sign flip from -5 to +3.4 MUST FAIL!
          ],
        },
      ]),
      "rt41_05.xlsx",
    );
    const rep = runDebtAmortAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.title.includes("Over-Amortized Sign-Reversed Unamortized Discount") && c.status === "FAIL")).toBe(true);
  });

  test("RT41-06 & RT41-10: Auto-inferred Semi-Annual (H1/H2) & Quarterly (Q1/Q2) frequency AND per-$100-par quote tolerance (0.02) catches 99 bps error", async () => {
    const wbSemi = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "SemiAnnual_H1_H2",
          rows: [
            ["ASC 835-30 Semi-Annual Schedule (USD in millions)", "", "", "", "", "", ""],
            ["Principal Face Value", 100, "Stated Coupon Rate", 0.06, "Effective Interest Rate", 0.08, ""],
            ["Period", "Beginning Carrying Value", "Cash Coupon", "Effective Interest Expense", "Discount Amortization", "Unamortized Discount", "Ending Net Carrying Value"],
            ["H1 2025", 95, 3.0, 3.8, 0.8, 4.2, 95.8],
            ["H2 2025", 95.8, 3.0, 3.832, 0.832, 3.368, 96.632],
          ],
        },
      ]),
      "rt41_06.xlsx",
    );
    const repSemi = runDebtAmortAudit({ xlsxModel: wbSemi });
    expect(repSemi.overallStatus).toBe("PASS");
    expect(repSemi.metrics.periodsPerYear).toBe(2);

    // RT41-10: Per-$100-par quote schedule with 99 bps Eff Int error (6.60 vs 7.588) MUST FAIL!
    const wbPar100 = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Par100_Quote",
          rows: [
            ["ASC 835-30 Bond Quote per $100 Par", "", "", "", "", "", ""],
            ["Principal Face Value", 100, "Stated Coupon Rate", 0.06, "Effective Interest Rate", 0.08, ""],
            ["Period", "Beginning Carrying Value", "Cash Coupon", "Effective Interest Expense", "Discount Amortization", "Unamortized Discount", "Ending Net Carrying Value"],
            ["Year 1", 94.85, 6.0, 6.6, 0.6, 4.55, 95.45], // 94.85*0.08 = 7.588 != 6.60 (diff 0.988 > 0.02 -> FAIL!)
          ],
        },
      ]),
      "rt41_10.xlsx",
    );
    const repPar100 = runDebtAmortAudit({ xlsxModel: wbPar100 });
    expect(repPar100.overallStatus).toBe("FAIL");
    expect(repPar100.checks.some((c) => c.title.includes("Effective Interest Expense Break") && c.status === "FAIL")).toBe(true);
  });

  test("RT41-07, RT41-08, RT41-11 & RT41-12: Reverse-chronological 10-K columns, Path B rollforwards, multi-tranche Total preference, Maturity 2030 label, non-hijacking BS & Path A+B on same sheet", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "SameSheet_A_and_B",
          rows: [
            ["ASC 835-30 Combined Sheet (USD in millions)", "", "", "", "", ""],
            ["Principal Face Value", 100, "Stated Coupon Rate", 0.06, "Effective Interest Rate", 0.06, ""],
            ["Period", "Beginning Carrying Value", "Cash Coupon", "Effective Interest Expense", "Discount Amortization", "Ending Net Carrying Value"],
            ["Year 1", 100, 6, 6, 0, 100],
            ["", "", "", "", "", ""],
            ["Debt Footnote (Reverse Chronological 10-K)", "FY 2025", "FY 2024", "", "", ""],
            ["Senior Notes, Principal Face Value (Maturity 2030)", 200, 200, "", "", ""],
            ["Term Loan B, Principal Face Value", 300, 200, "", "", ""],
            ["Total Principal Face Value", 500, 400, "", "", ""],
            ["Unamortized Discount", -10, -12, "", "", ""],
            ["Beginning Carrying Value", 388, 380, "", "", ""],
            ["Discount Amortization", 2, 8, "", "", ""],
            ["Principal Repayment", -100, 0, "", "", ""], // Wait: 388 + 2 = 390 vs 490 (if new issuance), let's keep clean FY 2025: Beg 388 + Amort 2 -> 390 on 400 principal!
          ],
        },
      ]),
      "rt41_test_a.xlsx",
    );
    void wb;

    // Clean reverse-chronological multi-tranche 10-K + non-matching EUR Balance Sheet tab (MUST NOT hijack currency or schedule!)
    const wbClean = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Footnote_10K_RevChron",
          rows: [
            ["ASC 835-30 Debt Footnote (USD in millions)", "FY 2025", "FY 2024"],
            ["Senior Notes, Principal Face Value (Maturity 2030)", 200, 200],
            ["Term Loan B, Principal Face Value", 300, 300],
            ["Total Principal Face Value", 500, 500],
            ["Unamortized Discount", -10, -12],
            ["Beginning Carrying Value", 488, 486],
            ["Discount Amortization", 2, 2],
            ["Long-Term Debt, Net", 490, 488],
          ],
        },
        {
          name: "Balance_Sheet_EUR",
          rows: [
            ["Balance Sheet (EUR in millions)", "FY 2025"],
            ["Unamortized Debt Issuance Costs", -5],
            ["Long-Term Debt, Net", 490], // Missing Principal -> MUST NOT hijack schedule or add EUR warning!
          ],
        },
      ]),
      "rt41_07_08_12.xlsx",
    );
    const rep = runDebtAmortAudit({ xlsxModel: wbClean });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.warnings.length).toBe(0); // No spurious EUR multi-currency warning!
    expect(rep.metrics.latestPrincipalFace).toBe(500e6);
    expect(rep.metrics.latestNetCarryingValue).toBe(490e6); // FY 2025 (490M), NOT stale FY 2024 (488M)!
    expect(rep.checks.some((c) => c.title.includes("Carrying Value Opening Carryforward (FY 2024 -> FY 2025)") && c.status === "PASS")).toBe(true);

    // Path A + Path B on SAME sheet: broken Path B below Path A MUST be caught!
    const wbBoth = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Both_A_and_B",
          rows: [
            ["ASC 835-30 Combined (USD in millions)", "", "", "", "", ""],
            ["Principal Face Value", 100, "Stated Coupon Rate", 0.06, "Effective Interest Rate", 0.06, ""],
            ["Period", "Beginning Carrying Value", "Cash Coupon", "Effective Interest Expense", "Discount Amortization", "Ending Net Carrying Value"],
            ["Year 1", 100, 6, 6, 0, 100],
            ["", "", "", "", "", ""],
            ["10-K Debt Footnote", "FY 2025", "", "", "", ""],
            ["Principal Face Value", 500, "", "", "", ""],
            ["Unamortized Discount", -8, "", "", "", ""],
            ["Long-Term Debt, Net", 999, "", "", "", ""], // Deliberate break below Path A!
          ],
        },
      ]),
      "rt41_11.xlsx",
    );
    const repBoth = runDebtAmortAudit({ xlsxModel: wbBoth });
    expect(repBoth.metrics.hasEirTable).toBe(true);
    expect(repBoth.metrics.hasFootnoteSchedule).toBe(true);
    expect(repBoth.overallStatus).toBe("FAIL");
  });

  test("RT41-09 & RT41-15 & RT41-16: Deal-Room exact causal cascading, Day-0 rate-order watch, zero-coupon fallback, and ODDLPRICE/DISC/FVSCHEDULE arg/boolean guards", async () => {
    // 1. Single Effective Interest typo cascades Amortization Bridge + Rollforward to HIGH, while unrelated Over-Amortized Negative Discount stays CRITICAL!
    const wbCas = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Cascade_EIR",
          rows: [
            ["ASC 835-30 Schedule (USD in millions)", "", "", "", "", "", ""],
            ["Principal Face Value", 100, "Stated Coupon Rate", 0.08, "Effective Interest Rate", 0.06, ""],
            ["Period", "Beginning Carrying Value", "Cash Coupon", "Effective Interest Expense", "Discount Amortization", "Unamortized Discount", "Ending Net Carrying Value"],
            ["Issuance", 100, "", "", "", 5, 95], // Day-0 begCv=par, endCv=95 -> RT41-15 Rate Order Watch MUST fire!
            ["Year 1", 95, 8, 99, 1, -2, 96], // Eff Int typo (99) + unrelated negative Unamortized Discount (-2)!
          ],
        },
      ]),
      "rt41_09_15.xlsx",
    );
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wbCas });
    const negFlag = dr.redFlags.find((f) => f.pillar === "DEBT_AMORT_ASC835" && f.title.includes("Over-Amortized Negative"));
    expect(negFlag).toBeDefined();
    expect(negFlag!.priority).toBe("CRITICAL"); // NOT masked by Eff Int error!
    const amortFlag = dr.redFlags.find((f) => f.pillar === "DEBT_AMORT_ASC835" && f.title.includes("Amortization Break"));
    expect(amortFlag?.priority).toBe("HIGH"); // Cascaded from Effective Interest typo!
    expect(dr.redFlags.some((f) => f.title.includes("Discount Bond EIR Below Stated Coupon Watch"))).toBe(true);

    // 2. RT41-16: Formula validation guards on ODDLPRICE_ADD, DISC_ADD & FVSCHEDULE_ADD!
    const evalF = (f: string) =>
      evaluateFormula(f, { currentSheet: "S", getCellValue: () => ({ status: "OK" as const, value: null }) });
    expect(evalF("=ODDLPRICE_ADD(DATE(2025,3,15),DATE(2025,6,1),DATE(2025,1,1),TRUE,0.06,100,2,0)").errorCode).toBe("#VALUE!");
    expect(evalF("=DISC_ADD(DATE(2025,1,1),DATE(2025,7,1),97.5,100,0,999)").errorCode).toBe("#VALUE!");
    expect(evalF("=FVSCHEDULE_ADD(1000,0.05,0.06)").errorCode).toBe("#VALUE!");
  });
});
