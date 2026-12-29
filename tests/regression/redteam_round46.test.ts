import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  buildSecuritizationAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runSecuritizationAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot Round 46 Red-Team Regression Suite (RT46-01 .. RT46-14)", () => {
  test("RT46-01: CLI --currency flag parses cleanly on crossfoot securitize and crossfoot swcap", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-rt46-cli-"));
    try {
      const secPath = join(dir, "sec.xlsx");
      writeFileSync(
        secPath,
        buildCleanXlsxBytes([
          {
            name: "SupplierFinance",
            rows: [
              ["ASU 2022-04 Supplier Finance Obligations (in millions)", "FY 2025"],
              ["Confirmed obligations outstanding at beginning of period", 50],
              ["Invoices confirmed during the period", 220],
              ["Confirmed invoices paid during the period", 210],
              ["Confirmed obligations outstanding at end of period", 60],
            ],
          },
        ]),
      );
      const outMemo = join(dir, "sec_eur.md");
      const code = await runCli(["securitize", secPath, "--currency", "EUR", "--out-memo", outMemo, "--fail-on-red"]);
      expect(code).toBe(0);
      const md = readFileSync(outMemo, "utf8");
      expect(md).toContain("**Currency:** EUR");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("RT46-02, RT46-03 & RT46-11: Textbook ASU 2022-04 'Confirmed invoices paid', Gain/(Loss) on Sale, cross-period sign-flip detection & dynamic IFRS 9 titles", async () => {
    // 1. Textbook ASU 2022-04 wording + Gain/(Loss) on Sale with Servicing Asset producing a +$3M GAIN!
    const gainBytes = buildCleanXlsxBytes([
      {
        name: "IFRS9_Gain_And_SF",
        rows: [
          ["IFRS 9 Receivables Factoring & IAS 7 Supplier Finance ($m)", "FY 2025"],
          ["Receivables Sold (90 days max)", 100],
          ["Cash Proceeds (90% advance)", 98],
          ["Servicing Asset", 5],
          ["Gain/(Loss) on Sale of Receivables", 3], // 100 - 98 - 5 = -3 loss -> +3 GAIN!
          ["Confirmed obligations outstanding at beginning of period", 50],
          ["Invoices confirmed during the period", 220],
          ["Confirmed invoices paid during the period", 210],
          ["Supplier finance fees paid", 4], // MUST NOT hijack SUPP_FIN_PAID!
          ["Confirmed obligations outstanding at end of period", 60],
        ],
      },
    ]);
    const gainRep = runSecuritizationAudit({ xlsxModel: await parseXlsxBytes(gainBytes, "gain_sf.xlsx") });
    expect(gainRep.overallStatus).toBe("PASS");
    expect(gainRep.failCount).toBe(0);
    // RT46-11: Dynamic IFRS 9 check title (NOT hardcoded ASC 860!) & RT46-12: `$m` scale inferred ($100M!)
    const gainChk = gainRep.checks.find((c) => c.accountKey === "SEC_LOSS_ON_SALE");
    expect(gainChk).toBeDefined();
    expect(gainChk!.title).toContain("IFRS 9 Gain-on-Sale");
    expect(gainChk!.actualValue).toBeCloseTo(3_000_000, 0);

    // 2. RT46-03: Multi-period sign flip (-10 in FY24 vs +10 in FY25) MUST NOT both pass!
    const flipBytes = buildCleanXlsxBytes([
      {
        name: "SignFlip_Factoring",
        rows: [
          ["ASC 860 Factoring (USD in millions)", "FY 2024", "FY 2025"],
          ["Receivables Sold", 100, 100],
          ["Cash Proceeds Received", 90, 90],
          ["Factoring Fee", -10, 10],
          ["Loss on Sale of Receivables", -10, 10],
        ],
      },
    ]);
    const flipRep = runSecuritizationAudit({ xlsxModel: await parseXlsxBytes(flipBytes, "flip.xlsx") });
    expect(flipRep.overallStatus).toBe("FAIL");
    expect(flipRep.checks.some((c) => c.accountKey === "SEC_LOSS_ON_SALE" && c.status === "FAIL")).toBe(true);
    expect(flipRep.checks.some((c) => c.accountKey === "SEC_FACTORING_FEE" && c.status === "FAIL")).toBe(true);
  });

  test("RT46-04, RT46-05, RT46-06 & RT46-10: Non-AP Supplier Finance AMBER review, full domain bounds, Borrowing Base pool proof & FX/Dilution rollforwards", async () => {
    // 1. RT46-04: Supplier Finance > Trade AP emits AMBER WARNING (not hard FAIL) when SF is NOT stated to be inside AP, plus FX translation in rollforward!
    const sfFxBytes = buildCleanXlsxBytes([
      {
        name: "SuppFin_Accrued_FX",
        rows: [
          ["ASU 2022-04 Supplier Finance Program (USD in millions)", "FY 2025"],
          ["Beginning Supplier Finance Obligations", 60],
          ["Supplier Finance Invoices Confirmed", 100],
          ["Supplier Finance Invoices Paid", 90],
          ["Supplier Finance FX Translation", -4],
          ["Ending Supplier Finance Obligations", 66], // 60 + 100 - 90 - 4 = 66 PASS!
          ["Beginning Accounts Payable", 40], // MUST NOT hijack TOTAL_AP!
          ["Total Accounts Payable", 50], // SF (66) > Trade AP (50) -> AMBER classification review (not RED FAIL!)
        ],
      },
    ]);
    const sfFxRep = runSecuritizationAudit({ xlsxModel: await parseXlsxBytes(sfFxBytes, "sf_fx.xlsx") });
    expect(sfFxRep.failCount).toBe(0);
    expect(sfFxRep.overallStatus).toBe("WARNING");
    expect(sfFxRep.checks.some((c) => c.accountKey === "SUPP_FIN_ROLLFORWARD" && c.status === "PASS")).toBe(true);
    expect(sfFxRep.checks.some((c) => c.accountKey === "SUPP_FIN_EXCEEDS_AP" && c.status === "WARNING")).toBe(true);

    // 2. RT46-05 & RT46-10: Domain bounds (negative Recourse/Servicing/On-BS AR/AP/Avail, Proceeds+DPP > Sold) + Borrowing Base Eligible Pool Break!
    const domPoolBytes = buildCleanXlsxBytes([
      {
        name: "Sec_Domain_And_Pool",
        rows: [
          ["ASC 860 Securitization Pool & Domain Audit (USD in millions)", "FY 2025"],
          ["Receivables Sold", 100],
          ["Cash Proceeds Received", 120], // > 100 FAIL!
          ["Deferred Purchase Price (DPP)", 10],
          ["Proceeds from collections of deferred purchase price", 99], // MUST NOT overwrite DPP!
          ["Factoring Fee", -30], // Proceeds + DPP = 130 > 100 -> SEC_FACTORING_FEE_DOMAIN FAIL!
          ["Recourse Liability", -25], // Negative balance FAIL!
          ["Servicing Asset", -5], // Negative balance FAIL!
          ["Amortization of servicing asset", 2], // MUST NOT overwrite Servicing Asset!
          ["On-Balance-Sheet Accounts Receivable", -100], // Negative FAIL!
          ["Gross Receivables Pool", 300],
          ["Ineligible Receivables", 50],
          ["Borrowing Base Reserves", 10],
          ["Eligible Receivables Pool", 200], // Break: 300 - 50 - 10 = 240 != 200!
          ["Securitization Advance Rate", 0.80],
          ["Drawn Securitization Balance", 120],
          ["Borrowing Base Availability", -20], // Negative FAIL!
          ["Total Accounts Payable", -200], // Negative FAIL!
        ],
      },
    ]);
    const domRep = runSecuritizationAudit({ xlsxModel: await parseXlsxBytes(domPoolBytes, "dom_pool.xlsx") });
    expect(domRep.checks.some((c) => c.accountKey === "SEC_PROCEEDS_EXCEEDS_SOLD" && c.status === "FAIL")).toBe(true);
    expect(domRep.checks.some((c) => c.accountKey === "SEC_FACTORING_FEE_DOMAIN" && c.status === "FAIL")).toBe(true);
    expect(domRep.checks.some((c) => c.accountKey === "RECOURSE_LIAB_DOMAIN" && c.status === "FAIL")).toBe(true);
    expect(domRep.checks.some((c) => c.accountKey === "SERVICING_ASSET_DOMAIN" && c.status === "FAIL")).toBe(true);
    expect(domRep.checks.some((c) => c.accountKey === "ON_BS_ENDING_AR_DOMAIN" && c.status === "FAIL")).toBe(true);
    expect(domRep.checks.some((c) => c.accountKey === "BORROWING_AVAILABILITY_DOMAIN" && c.status === "FAIL")).toBe(true);
    expect(domRep.checks.some((c) => c.accountKey === "TOTAL_AP_DOMAIN" && c.status === "FAIL")).toBe(true);
    expect(domRep.checks.some((c) => c.accountKey === "SEC_ELIGIBLE_POOL_PROOF" && c.status === "FAIL")).toBe(true);

    // RT46-13: Control chars stripped inside mdCell() for direct SDK callers
    const memo = buildSecuritizationAuditMemoMarkdown(sfFxRep, { clientName: "Acme\x07\x1b[31mTreasury" });
    expect(memo).not.toMatch(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]/);
  });

  test("RT46-07: Deal-Room cascades Loss->Fee on matching variance, does NOT blindly demote hardcoded Availability=999 plug", async () => {
    const drBytes = buildCleanXlsxBytes([
      {
        name: "Sec_Cascade_DR",
        rows: [
          ["ASC 860 Securitization Cascade Test (USD in millions)", "FY 2025"],
          ["Receivables Sold", 400],
          ["Cash Proceeds Received", 350], // $10M typo (should be 360) -> breaks BOTH Loss on Sale & Factoring Fee by $10M!
          ["Deferred Purchase Price (DPP)", 34],
          ["Recourse Liability", 2],
          ["Factoring Fee", 6], // Cascaded from Loss on Sale -> HIGH!
          ["Loss on Sale of Receivables", 8], // Root -> CRITICAL!
          ["Securitization Facility Commitment Limit", 200],
          ["Eligible Receivables Pool", 150],
          ["Securitization Advance Rate", 0.80], // BB = 120
          ["Drawn Securitization Balance", 140], // Over-advance -> CRITICAL!
          ["Borrowing Base Availability", 999], // Unrelated hardcoded plug -> MUST STAY CRITICAL (NOT blindly demoted)!
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(drBytes, "dr_sec.xlsx") });
    const lossFlag = dr.redFlags.find((f) => f.pillar === "SECURITIZATION_ASC860" && f.title.includes("Loss-on-Sale"));
    const feeFlag = dr.redFlags.find((f) => f.pillar === "SECURITIZATION_ASC860" && f.title.includes("Discount Fee Break"));
    const availFlag = dr.redFlags.find((f) => f.pillar === "SECURITIZATION_ASC860" && f.title.includes("Availability Break"));
    expect(lossFlag?.priority).toBe("CRITICAL");
    expect(feeFlag?.priority).toBe("HIGH");
    expect(availFlag?.priority).toBe("CRITICAL");
  });

  test("RT46-08 & RT46-09: VSTACK matrix unwrapping, MODE(ref), uniform LEGACY.* boolean/arity/empty-arg guards, ARRAYFORMULA broadcast & LEGACY.CRITBINOM [0,1]", () => {
    const evalF = (f: string) =>
      evaluateFormula(f, {
        currentSheet: "RT46",
        getCellValue: (_sheet, col, row) => {
          const vals: Record<string, number | string> = {
            "1,1": 10,
            "1,2": 10,
            "1,3": "abc",
            "2,1": 0.05,
            "2,2": 0.10,
          };
          return { status: "OK" as const, value: vals[`${col},${row}`] ?? null };
        },
      });

    // RT46-08: VSTACK matrix unwrapping across STDEV, VAR, PERCENTILE, QUARTILE, PERCENTRANK, MODE
    expect(Number(evalF("=LEGACY.PERCENTILE(VSTACK(10,20,30), 0.5)").value)).toBeCloseTo(20, 8);
    expect(Number(evalF("=LEGACY.QUARTILE(VSTACK(10,20,30), 2)").value)).toBeCloseTo(20, 8);
    expect(Number(evalF("=LEGACY.PERCENTRANK(VSTACK(10,20,30), 20)").value)).toBeCloseTo(0.5, 8);
    expect(Number(evalF("=LEGACY.MODE(VSTACK(10,10,20))").value)).toBe(10);
    expect(Number(evalF("=LEGACY.STDEV(VSTACK(10,20,30))").value)).toBeCloseTo(10, 8);
    expect(Number(evalF("=LEGACY.VAR(VSTACK(10,20,30))").value)).toBeCloseTo(100, 8);
    // Single-cell ref containing text in MODE skipped just like ranges!
    expect(Number(evalF("=LEGACY.MODE(A1:A2, A3)").value)).toBe(10);

    // RT46-09: Uniform boolean rejection, arity bounds, empty required args, ARRAYFORMULA broadcast & CRITBINOM [0,1]
    expect(evalF("=LEGACY.STDEV(TRUE,2,3)").errorCode).toBe("#VALUE!");
    expect(evalF("=LEGACY.VAR(TRUE,2,3)").errorCode).toBe("#VALUE!");
    expect(evalF("=LEGACY.MODE(TRUE,TRUE,5)").errorCode).toBe("#VALUE!");
    expect(evalF("=LEGACY.PERCENTILE(A1:A2, TRUE)").errorCode).toBe("#VALUE!");
    expect(evalF("=LEGACY.QUARTILE(A1:A2, TRUE)").errorCode).toBe("#VALUE!");
    expect(evalF("=LEGACY.RANK(TRUE, A1:A2)").errorCode).toBe("#VALUE!");
    expect(evalF("=LEGACY.PERCENTRANK(A1:A2, 10, TRUE)").errorCode).toBe("#VALUE!");
    expect(evalF("=LEGACY.RANK(10, A1:A2, 0, 1)").errorCode).toBe("#VALUE!");
    expect(evalF("=LEGACY.PERCENTILE(A1:A2, )").errorCode).toBe("#VALUE!");
    expect(evalF("=LEGACY.QUARTILE(A1:A2, )").errorCode).toBe("#VALUE!");
    expect(evalF("=LEGACY.STDEV()").errorCode).toBe("#VALUE!");
    expect(Number(evalF("=LEGACY.CRITBINOM(10, 0.5, 0)").value)).toBe(0);
    expect(Number(evalF("=LEGACY.CRITBINOM(10, 0.5, 1)").value)).toBe(10);
    expect(evalF("=BINOM.INV(10, 0.5, 0)").errorCode).toBe("#NUM!");

    // ARRAYFORMULA broadcast on LEGACY.CONFIDENCE
    const arrRes = evalF("=ARRAYFORMULA(LEGACY.CONFIDENCE(B1:B2, 4, 64))");
    expect(arrRes.status).toBe("OK");
    expect(arrRes.matrix?.length).toBe(2);
    expect(Number(arrRes.matrix![0]![0])).toBeCloseTo((1.959963984540054 * 4) / 8, 6);
    expect(Number(arrRes.matrix![1]![0])).toBeCloseTo((1.6448536269514722 * 4) / 8, 6);
  });
});
