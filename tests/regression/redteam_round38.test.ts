import { describe, expect, test } from "bun:test";
import {
  runCashFlowAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot Round 38 Red-Team Regression Suite (RT38-01 .. RT38-16)", () => {
  test("RT38-01 & RT38-08: Bottom-of-sheet FCF Reconciliation CapEx & Total Capital Expenditures never double-count CFI or break FCF; 'Operating cash flow before working capital changes' never collides with TOTAL_CFO", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "CF_FCF_Recon",
        rows: [
          ["ASC 230 Statement of Cash Flows (USD in millions)", "FY 2025"],
          ["Operating Activities", ""],
          ["Net Income", 100],
          ["Depreciation and Amortization", 30],
          ["Operating cash flow before working capital changes", 130], // Intermediate subtotal MUST NOT collide with TOTAL_CFO!
          ["Changes in Accounts Receivable", -10],
          ["Net Cash Provided by Operating Activities", 120],
          ["Investing Activities", ""],
          ["Maintenance CapEx", -15],
          ["Growth CapEx", -25],
          ["Total Capital Expenditures", -40], // Subtotal MUST NOT double-count CapEx!
          ["Net Cash Used in Investing Activities", -40],
          ["Financing Activities", ""],
          ["Dividends Paid", -10],
          ["Net Cash Used in Financing Activities", -10],
          ["Net Change in Cash", 70],
          ["Beginning Cash", 100],
          ["Ending Cash", 170],
          ["Free Cash Flow Reconciliation", ""],
          ["Operating Cash Flow", 120],
          ["Capital Expenditures", 40], // Positive magnitude in SUMMARY table MUST NOT double-count or cancel CFI CapEx!
          ["Non-GAAP Free Cash Flow", 80], // 120 - 40 = 80 -> PASS!
        ],
      },
    ]);
    const rep = runCashFlowAudit({ xlsxModel: await parseXlsxBytes(bytes, "cf_fcf_recon.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.checks.some((c) => c.title.includes("Free Cash Flow Proof") && c.status === "PASS")).toBe(true);
  });

  test("RT38-02 & RT38-03: IAS 7 Indirect Interest/Income Taxes Paid & SEC 10-K non-cash/WC lines (Restructuring, Provision for Credit Losses, Operating Lease Assets & Liabilities, Other Current Assets/Liabilities, Taxes Payable) tie cleanly", async () => {
    const ias7Bytes = buildCleanXlsxBytes([
      {
        name: "IAS7_Indirect",
        rows: [
          ["IAS 7 Statement of Cash Flows (EUR in millions)", "FY 2025"],
          ["Operating Activities", ""],
          ["Net Income", 100],
          ["Depreciation and Amortization", 30],
          ["Restructuring charges", 12],
          ["Provision for credit losses", 8],
          ["Operating lease assets and liabilities", -5],
          ["Changes in other current assets", -4],
          ["Changes in other liabilities", 6],
          ["Taxes payable", 3],
          ["Interest paid", -10],
          ["Income taxes paid", -20],
          ["Net cash provided by (used in) operating activities", 120], // 100+30+12+8-5-4+6+3-10-20 = 120!
          ["Investing Activities", ""],
          ["Capital Expenditures", -30],
          ["Net cash provided by (used in) investing activities", -30],
          ["Financing Activities", ""],
          ["Repayments of Debt", -20],
          ["Net cash provided by (used in) financing activities", -20],
          ["Net Change in Cash", 70],
          ["Beginning Cash", 50],
          ["Ending Cash", 120],
        ],
      },
    ]);
    const rep = runCashFlowAudit({ xlsxModel: await parseXlsxBytes(ias7Bytes, "ias7_indirect.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.checks.some((c) => c.title.includes("IAS 7 Indirect Operating Cash Flow Reconciliation") && c.status === "PASS")).toBe(true);
  });

  test("RT38-04 & RT38-05: Cross-currency BS skipped with warning, 'Accounts receivable, net of allowance' matched, and compound 'Accounts payable and accrued liabilities' never falsely fails standalone BS AP", async () => {
    // 1. Cross-currency BS (EUR) vs CF (USD) -> skips BS WC cross-check cleanly with warning (NO false FAIL!)
    const crossCcyBytes = buildCleanXlsxBytes([
      {
        name: "Balance_Sheet_EUR",
        rows: [
          ["Balance Sheet (EUR in millions)", "FY 2024", "FY 2025"],
          ["Accounts Receivable, net of allowance of €5M", 100, 120],
        ],
      },
      {
        name: "Cash_Flow_USD",
        rows: [
          ["ASC 230 Statement of Cash Flows (USD in millions)", "FY 2025"],
          ["Operating Activities", ""],
          ["Net Income", 100],
          ["Changes in Accounts Receivable", -22], // -20 EUR * 1.10 FX
          ["Net Cash Provided by Operating Activities", 78],
          ["Beginning Cash", 50],
          ["Net Change in Cash", 78],
          ["Ending Cash", 128],
        ],
      },
    ]);
    const ccRep = runCashFlowAudit({ xlsxModel: await parseXlsxBytes(crossCcyBytes, "cross_ccy.xlsx") });
    expect(ccRep.failCount).toBe(0);
    expect(ccRep.warnings.some((w) => w.includes("Skipped Balance Sheet working capital sign-flip cross-check"))).toBe(true);

    // 2. RT38-05: Compound "Accounts payable and accrued liabilities" routes to WC_OTHER (no false FAIL vs standalone BS AP) + "Accounts receivable, net of allowance of $5M" matches BS AR!
    const compoundBytes = buildCleanXlsxBytes([
      {
        name: "Balance_Sheet",
        rows: [
          ["Balance Sheet (USD in millions)", "FY 2024", "FY 2025"],
          ["Accounts receivable, net of allowance of $5M", 100, 115],
          ["Accounts Payable", 50, 60],
        ],
      },
      {
        name: "Cash_Flow",
        rows: [
          ["ASC 230 Statement of Cash Flows (USD in millions)", "FY 2025"],
          ["Operating Activities", ""],
          ["Net Income", 100],
          ["Changes in Accounts Receivable", -15], // ties to BS AR net of allowance (115-100 = 15 -> -15)!
          ["Accounts payable and accrued liabilities", 25], // compound +10 AP + +15 Accrued -> MUST NOT fail standalone BS AP!
          ["Net Cash Provided by Operating Activities", 110],
          ["Beginning Cash", 40],
          ["Net Change in Cash", 110],
          ["Ending Cash", 150],
        ],
      },
    ]);
    const compRep = runCashFlowAudit({ xlsxModel: await parseXlsxBytes(compoundBytes, "compound_wc.xlsx") });
    expect(compRep.overallStatus).toBe("PASS");
    expect(compRep.checks.some((c) => c.title.includes("Working Capital Cash Bridge: ΔAccounts Receivable") && c.status === "PASS")).toBe(true);
  });

  test("RT38-06, RT38-07 & RT38-09: 10-K Beginning/Ending Unrestricted + Restricted Cash split, Oxford comma, 'at beginning/end of year', Unlevered FCF & FCF % exclusion", async () => {
    const tenKBytes = buildCleanXlsxBytes([
      {
        name: "CF_10K_Wording",
        rows: [
          ["ASC 230 Statement of Cash Flows (USD in millions)", "FY 2025"],
          ["Operating Activities", ""],
          ["Net Income", 100],
          ["Depreciation and Amortization", 20],
          ["Net cash provided by (used in) operating activities", 120],
          ["Investing Activities", ""],
          ["Capital Expenditures", -30],
          ["Net cash provided by (used in) investing activities", -30],
          ["Financing Activities", ""],
          ["Dividends Paid", -10],
          ["Net cash provided by (used in) financing activities", -10],
          ["Net Change in Cash", 80],
          ["Cash and cash equivalents at beginning of year", 180],
          ["Beginning Restricted Cash", 20],
          ["Cash, cash equivalents, and restricted cash at beginning of year", 200],
          ["Cash and cash equivalents at end of year", 255],
          ["Ending Restricted Cash", 25],
          ["Cash, cash equivalents, and restricted cash at end of year", 280],
          ["FCF %", 0.75], // % ratio MUST NOT leak into FINANCING_ITEM!
          ["Unlevered Free Cash Flow", 105], // UFCF MUST NOT fail against levered CFO - |CapEx|!
          ["Adjusted Free Cash Flow", 90], // 120 - 30 = 90 -> PASS!
        ],
      },
    ]);
    const rep = runCashFlowAudit({ xlsxModel: await parseXlsxBytes(tenKBytes, "cf_10k.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.checks.some((c) => c.title.includes("ASU 2016-18 Beginning Cash & Restricted Cash Reconciliation") && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.title.includes("ASU 2016-18 Cash & Restricted Cash Reconciliation") && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.title.includes("Free Cash Flow Proof") && c.status === "PASS")).toBe(true);
  });

  test("RT38-10 & RT38-15: Deal-Room Pillar 19 cascades CFO -> FCF/NetChange, NetChange -> EndCash, and EndCash -> RestrictedCash without double-CRITICAL penalties", async () => {
    // Single root typo on CFO (120 instead of 130) while Net Change (80) and FCF (90) were built from true CFO (130)
    const cfoTypoBytes = buildCleanXlsxBytes([
      {
        name: "CF_Cascade_CFO",
        rows: [
          ["ASC 230 Statement of Cash Flows (USD in millions)", "FY 2025"],
          ["Operating Activities", ""],
          ["Net Income", 100],
          ["Depreciation and Amortization", 30],
          ["Net Cash Provided by Operating Activities", 120], // True expected = 130 (root break!)
          ["Investing Activities", ""],
          ["Capital Expenditures", -40],
          ["Net Cash Used in Investing Activities", -40],
          ["Financing Activities", ""],
          ["Dividends Paid", -10],
          ["Net Cash Used in Financing Activities", -10],
          ["Net Change in Cash", 80], // 130 - 40 - 10 = 80 (cascaded from CFO!)
          ["Beginning Cash", 100],
          ["Ending Cash", 180],
          ["Free Cash Flow", 90], // 130 - 40 = 90 (cascaded from CFO!)
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(cfoTypoBytes, "cf_cfo_typo.xlsx") });
    const cfPillar = dr.pillars.find((p) => p.id === "CASHFLOW_ASC230")!;
    const cfoFlag = dr.redFlags.find((f) => f.title.includes("Operating Cash Flow Reconciliation Break"));
    const netChgFlag = dr.redFlags.find((f) => f.title.includes("Net Change in Cash Reconciliation Break"));
    const fcfFlag = dr.redFlags.find((f) => f.title.includes("Free Cash Flow Reconciliation Break"));
    expect(cfoFlag!.priority).toBe("CRITICAL");
    expect(netChgFlag!.priority).toBe("HIGH");
    expect(fcfFlag!.priority).toBe("HIGH");
    // Only 1 distinct root failure penalizes pillar score (100 - 24 = 76), NOT 3x (28)!
    expect(cfPillar.score).toBe(76);
  });

  test("RT38-12, RT38-13 & RT38-14: IMLOG10_ADD / IMLOG2_ADD + ARRAYFORMULA, Check 3B #DIV/0! guard & EUR-aware negative cash label", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([{ name: "LogAdd", rows: [["100", "8"], ["1000", "16"]] }]),
      "log_add.xlsx",
    );
    const sh = wb.sheets[0]!;
    const evalF = (f: string) =>
      evaluateFormula(f, {
        currentSheet: "LogAdd",
        getCellValue: (_sh, col, row) => {
          const c = sh.cells.get(`${String.fromCharCode(64 + col)}${row}`);
          const v = c?.evaluatedValue ?? c?.cachedValue ?? null;
          return { status: "OK" as const, value: typeof v === "string" || typeof v === "number" ? v : null };
        },
      });
    expect(evalF('=IMLOG10_ADD("100")').value).toBe("2");
    expect(evalF('=IMLOG2_ADD("8")').value).toBe("3");
    const log10Arr = evalF("=ARRAYFORMULA(IMLOG10_ADD(A1:A2))");
    expect(log10Arr.status).toBe("OK");
    expect(log10Arr.matrix).toEqual([["2"], ["3"]]);

    // RT38-13 & RT38-14: Formula error on CFI without Net Change row does NOT emit spurious Cash Rollforward Break, and negative EUR Ending Cash formats >= €0.00!
    const errEurBytes = buildCleanXlsxBytes([
      {
        name: "CF_Err_EUR",
        rows: [
          ["IAS 7 Statement of Cash Flows (EUR in millions)", "FY 2025"],
          ["Net Cash Provided by Operating Activities", 120],
          ["Net Cash Used in Investing Activities", { formula: "=1/0" }],
          ["Net Cash Used in Financing Activities", -10],
          ["Beginning Cash", 100],
          ["Ending Cash", -40],
        ],
      },
    ]);
    const errRep = runCashFlowAudit({ xlsxModel: await parseXlsxBytes(errEurBytes, "cf_err_eur.xlsx") });
    expect(errRep.checks.some((c) => c.kind === "CF_EVAL_ERROR" && c.status === "FAIL")).toBe(true);
    expect(errRep.checks.some((c) => c.title.includes("Cash & Equivalents Rollforward Break"))).toBe(false);
    const negCashCheck = errRep.checks.find((c) => c.title.includes("Negative Ending Cash Balance"));
    expect(negCashCheck).toBeDefined();
    expect(negCashCheck!.formattedExpected).toBe(">= €0.00");
  });
});
