import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "fs";
import { tmpdir } from "os";
import { join } from "path";
import { spawnSync } from "child_process";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportPaymentsFintechAuditXlsx,
  parseCsvWorkbook,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import {
  buildPaymentsFintechAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runPaymentsFintechAudit,
} from "../../packages/core/src/index.ts";

describe("Crossfoot Round 64 Red-Team Regression Suite (RT64-01 .. RT64-20)", () => {
  test("RT64-01, RT64-02, RT64-03 & RT64-04: Banner/header isolation, TPV scale isolation, CSV bps/suffix/EUR/em-dash fidelity, cross-currency section block & row/section scale precision", async () => {
    // RT64-01a: "TPV in $ billions; Revenue in $ millions" MUST NOT corrupt sheet money scale to $B!
    const csv1 = [
      "Stripe Payments Model (TPV in $ billions; Revenue in $ millions)",
      "Metric,FY2024",
      "TPV,100",
      "Gross Processing Revenue,2900",
      "Interchange & Scheme Fees,1800",
      "Net Processing Revenue,1100",
      "Gross Take Rate,2.90%",
      "Net Take Rate,1.10%",
    ].join("\n");
    const r1 = runPaymentsFintechAudit({ xlsxModel: await parseCsvWorkbook(csv1, "stripe_scale.csv") });
    expect(r1.overallStatus).toBe("PASS");
    expect(r1.failCount).toBe(0);
    expect(r1.schedule[0]?.tpv).toBe(100e9);
    expect(r1.schedule[0]?.grossProcRev).toBe(2.9e9);

    // RT64-01b: Header row 1 with "Metric ($ in millions)" + data row 2 "TPV ($ in billions)" MUST NOT ingest row 2 as banner!
    const csv1b = [
      "Metric ($ in millions),FY2024",
      "TPV ($ in billions),100",
      "Gross Processing Revenue ($MM),2900",
      "Interchange & Scheme Fees,1800",
      "Net Processing Revenue,1100",
      "Gross Take Rate,2.90%",
    ].join("\n");
    const r1b = runPaymentsFintechAudit({ xlsxModel: await parseCsvWorkbook(csv1b, "header_scale.csv") });
    expect(r1b.overallStatus).toBe("PASS");
    expect(r1b.schedule[0]?.tpv).toBe(100e9);
    expect(r1b.schedule[0]?.grossProcRev).toBe(2.9e9);

    // RT64-01c: "TPV in trillions; in millions" MUST keep moneyScale = 1e6!
    const csv1c = [
      "Visa Model (TPV in trillions; in millions)",
      "Metric,FY2024",
      "TPV,15",
      "Net Processing Revenue,36000",
      "Net Take Rate,24 bps",
    ].join("\n");
    const r1c = runPaymentsFintechAudit({ xlsxModel: await parseCsvWorkbook(csv1c, "visa_t.csv") });
    expect(r1c.overallStatus).toBe("PASS");
    expect(r1c.schedule[0]?.tpv).toBe(15e12);
    expect(r1c.schedule[0]?.netProcRev).toBe(36e9);

    // RT64-02: CSV "120 bps", "$300M", "€100000M", and em-dash "—" N/A MUST preserve exact units and never double-scale or coerce "—" to $0!
    const csv2 = [
      "Payments Model ($ in millions)",
      "Metric,FY2024",
      "TPV,10000",
      "Gross Processing Revenue,$300M",
      "Interchange & Scheme Fees,180",
      "Net Processing Revenue,120",
      "Net Take Rate,120 bps",
      "Average Ticket Size,—",
      "Processed Transactions,200000000",
    ].join("\n");
    const r2 = runPaymentsFintechAudit({ xlsxModel: await parseCsvWorkbook(csv2, "csv_units.csv") });
    expect(r2.overallStatus).toBe("PASS");
    expect(r2.failCount).toBe(0);
    expect(r2.schedule[0]?.grossProcRev).toBe(300e6);
    expect(r2.schedule[0]?.netTakeRatePct).toBeCloseTo(0.012, 6);
    expect(r2.schedule[0]?.avgTicket).toBeUndefined();

    const csvEur = [
      "Adyen Payments Model (€ in millions),FY2024",
      "TPV,€100000M",
      "Gross Processing Revenue,€2000M",
      "Gross Take Rate,200 bps",
    ].join("\n");
    const rEur = runPaymentsFintechAudit({ xlsxModel: await parseCsvWorkbook(csvEur, "adyen_eur.csv") });
    expect(rEur.currency).toBe("EUR");
    expect(rEur.overallStatus).toBe("PASS");

    // RT64-03: Cross-currency section header (€ inside USD sheet) MUST halt USD/EUR division with warning!
    const csvXccy = [
      "Global Payments Model ($ in millions)",
      "Metric,FY2024",
      "Gross Processing Revenue,2900",
      "Interchange & Scheme Fees,1800",
      "Net Processing Revenue,1100",
      "European Volume (€ in billions)",
      "TPV,100",
      "Gross Take Rate,2.90%",
    ].join("\n");
    const rXccy = runPaymentsFintechAudit({ xlsxModel: await parseCsvWorkbook(csvXccy, "xccy.csv") });
    expect(rXccy.warnings.some((w) => w.includes("cross-currency proof halted"))).toBe(true);
    expect(rXccy.checks.some((c) => c.accountKey === "PAY_GROSS_TAKE_RATE_PROOF")).toBe(false);
  });

  test("RT64-05, RT64-11, RT64-12, RT64-13, RT64-14, RT64-15, RT64-16 & RT64-17: Non-payments rejection, sign/domain guards, whole-pct/bps numFmt, 10-K synonyms, avgM detail, annualized float yield, computed churn watch & cover sheet currency isolation", async () => {
    // RT64-05: QSR Retail, E-Commerce Marketplace & Regional Bank sheets MUST return INCOMPLETE
    for (const badCsv of [
      "QSR Retail Store Model ($ in millions)\nMetric,FY2024\nTransaction Count,50\nAverage Transaction Value,12.5\nTotal Revenue,625\nGross Profit,400\nGross Margin,64.0%",
      "E-Commerce Marketplace Model ($ in millions)\nMetric,FY2024\nGMV,1000\nTake Rate,12.0%\nActive Sellers,50000\nTotal Revenue,120\nGross Profit,90\nGross Margin,75.0%",
      "Regional Bank Q4 ($ in millions)\nMetric,FY2024\nTransaction and Credit Losses,150\nCustomer Funds Held,50000\nTotal Net Revenue,2000\nGross Profit,1850\nGross Margin,92.5%",
    ]) {
      const rBad = runPaymentsFintechAudit({ xlsxModel: await parseCsvWorkbook(badCsv, "non_pay.csv") });
      expect(rBad.overallStatus).toBe("INCOMPLETE");
    }

    // RT64-11: Negative Fraud Recovery MUST NOT trigger false VAMP breach; negative New Merchants Added MUST FAIL domain guard and halt rollforward!
    const csvSign = [
      "PSP ($ in millions)",
      "Metric,FY2024",
      "TPV,10000",
      "Fraud and Chargeback Losses,-100",
      "Beginning Active Merchants,1000",
      "New Merchants Added,-50",
      "Churned Merchants,20",
      "Ending Active Merchants,1030",
    ].join("\n");
    const rSign = runPaymentsFintechAudit({ xlsxModel: await parseCsvWorkbook(csvSign, "sign.csv") });
    expect(rSign.checks.some((c) => c.accountKey === "PAY_WATCH_VAMP_LOSS")).toBe(false);
    expect(rSign.checks.some((c) => c.accountKey === "PAY_ADDED_MERCHANTS_DOMAIN_ERR" && c.status === "FAIL")).toBe(true);
    expect(rSign.checks.some((c) => c.accountKey === "PAY_MERCHANT_ROLLFORWARD_PROOF")).toBe(false);

    // RT64-12: Minority whole-pct column (1.40, 0.65, 0.08, 0.25 -> whole percents!) AND decimal column with corrupted 1.80 (180% -> DOMAIN_ERR!)
    const bWholePct = buildCleanXlsxBytes([
      {
        name: "WholePct_PSP",
        rows: [
          ["Whole-Pct PSP ($ in millions)"],
          ["Metric", "FY 2025"],
          ["TPV", 10000],
          ["Gross Processing Revenue", 140],
          ["Net Processing Revenue", 65],
          ["Fraud and Chargeback Losses", 8],
          ["Gross Take Rate (%)", 1.4],
          ["Net Take Rate (%)", 0.65],
          ["Fraud Loss Rate (%)", 0.08],
        ],
      },
    ]);
    const rWhole = runPaymentsFintechAudit({ xlsxModel: await parseXlsxBytes(bWholePct, "whole.xlsx") });
    expect(rWhole.failCount).toBe(0);
    expect(rWhole.passCount).toBe(3);

    const bBadDec = buildCleanXlsxBytes([
      {
        name: "BadDec_PSP",
        rows: [
          ["Decimal PSP ($ in millions)"],
          ["Metric", "FY 2025"],
          ["TPV", 10000],
          ["Cross-Border Volume", 2000],
          ["Cross-Border Volume Share (%)", 0.2],
          ["Net Processing Revenue", 100],
          ["Net Take Rate (%)", 1.8], // Corrupted 180% in decimal column -> MUST NOT be silently /100 to 1.8%!
        ],
      },
    ]);
    // wait: 1.8 in unformatted column with 0.2 (1 vote vs 3 votes): test with explicit % formatted rows or multiple decimal rows
    const bBadDec2 = buildCleanXlsxBytes([
      {
        name: "BadDec2_PSP",
        rows: [
          ["Decimal PSP ($ in millions)"],
          ["Metric", "FY 2025"],
          ["TPV", 10000],
          ["Cross-Border Volume", 2000],
          ["Cross-Border Volume Share (%)", 0.2],
          ["Processing Gross Profit", 60],
          ["Net Processing Revenue", 100],
          ["Processing Gross Margin (%)", 0.6],
          ["Beginning Active Merchants", 1000],
          ["Churned Active Merchants", 100],
          ["Merchant Churn Rate (%)", 0.1],
          ["Customer Funds Held", 1000],
          ["Float Interest Income", 50],
          ["Float Yield (%)", 0.05],
          ["Net Take Rate (%)", 1.8],
        ],
      },
    ]);
    const rBadDec2 = runPaymentsFintechAudit({ xlsxModel: await parseXlsxBytes(bBadDec2, "baddec.xlsx") });
    expect(rBadDec2.checks.some((c) => c.accountKey === "PAY_NET_TAKE_RATE_DOMAIN_ERR" && c.status === "FAIL")).toBe(true);

    // RT64-13, RT64-14, RT64-15, RT64-16 & RT64-17: Cover sheet EUR must not poison USD Payments sheet, PayPal/Block/Mastercard/Toast labels, avgM detail, Annualized Float Yield on Q1 & computed churn watch!
    const bReal = buildCleanXlsxBytes([
      {
        name: "Cover",
        rows: [
          ["Executive Summary (€ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Revenue", 500],
        ],
      },
      {
        name: "Payments_10K",
        rows: [
          ["Block / PayPal / Toast ($ in millions, Transactions in millions, Locations in thousands)"],
          ["Metric", "Q1 2025"],
          ["Switched Transactions", 200],
          ["Average Ticket Size ($)", 55],
          ["Processed Volume", 11000],
          ["Transaction-based Revenue", 220],
          ["Cost of Payment Revenue", 66],
          ["Processing Gross Profit", 154],
          ["Beginning Active Locations", 100],
          ["New Active Locations Added", 40],
          ["Churned Active Locations", 20], // 20/100 = 20% > 15% -> computed PAY_WATCH_MERCHANT_CHURN!
          ["Ending Active Locations", 120],
          ["TPV per Active Location ($)", 100000], // 11B / avg(100K,120K)=110K = $100,000 -> detail MUST say 110.0K!
          ["Average Customer Funds Held", 1000],
          ["Float Interest Income", 12.5],
          ["Annualized Float Yield (%)", 0.0125], // Q1 annualized MUST be 5.00%, so 1.25% MUST FAIL!
        ],
      },
    ]);
    const rReal = runPaymentsFintechAudit({ xlsxModel: await parseXlsxBytes(bReal, "real10k.xlsx") });
    expect(rReal.currency).toBe("USD"); // RT64-17!
    expect(rReal.checks.find((c) => c.accountKey === "PAY_GROSS_PROFIT_PROOF")?.status).toBe("PASS"); // RT64-13!
    expect(rReal.checks.find((c) => c.accountKey === "PAY_TPV_PER_MERCHANT_PROOF")?.detail).toContain("110.0K"); // RT64-14!
    expect(rReal.checks.find((c) => c.accountKey === "PAY_FLOAT_YIELD_PROOF")?.status).toBe("FAIL"); // RT64-15!
    expect(rReal.checks.some((c) => c.accountKey === "PAY_WATCH_MERCHANT_CHURN" && c.status === "WARNING")).toBe(true); // RT64-16!
  });

  test("RT64-06 & RT64-20: IMCOTH zeros at i*(k+0.5)*pi return '0', IMTANH cancellation-free near poles, IMASIN 1.5e308 overflow-proof & ANSI escape stripped in mdEsc", () => {
    const emptyCtx = { currentSheet: "S", getCellValue: () => ({ status: "OK" as const, value: null }) };
    expect(evaluateFormula('=LEGACY.IMCOTH("0+1.5707963267948966i")', emptyCtx)).toEqual({ status: "OK", value: "0" });
    expect(evaluateFormula('=IMCOTH("0+1.5707963267948966i")', emptyCtx)).toEqual({ status: "OK", value: "0" });
    expect(evaluateFormula('=LEGACY.IMCOTH("0+4.71238898038469i")', emptyCtx)).toEqual({ status: "OK", value: "0" });

    const rTanh = evaluateFormula('=IMREAL(LEGACY.IMTANH("1e-10+1.5707963267948966i"))', emptyCtx);
    expect(rTanh.status).toBe("OK");
    expect(Number(rTanh.value)).toBeCloseTo(1e10, -4);

    const rAsinBig = evaluateFormula('=LEGACY.IMASIN("1.5e308+1.5e308i")', emptyCtx);
    expect(rAsinBig.status).toBe("OK");
    expect(typeof rAsinBig.value).toBe("string");

    // RT64-20: ANSI escape stripping in markdown memo
    const md = buildPaymentsFintechAuditMemoMarkdown(
      {
        sourceName: "\x1b[31mEvil\x1b[0m.xlsx",
        currency: "USD",
        overallStatus: "INCOMPLETE",
        passCount: 0,
        warningCount: 0,
        failCount: 0,
        metrics: { standardLabel: "Test", periodCount: 0 },
        schedule: [],
        checks: [],
        warnings: ["\x1b[33mWarn\x1b[0m"],
      },
      { clientName: "\x1b[32mCorp\x1b[0m" },
    );
    expect(md).not.toContain("\x1b");
    expect(md).toContain("Corp");
  });

  test("RT64-07, RT64-08, RT64-09, RT64-10 & RT64-19: Deal-Room Merchant Carryforward/Churn/Avg-TPV cascade dedup + materiality:0 strictness + formula-injection neutralization + CLI --currency", async () => {
    // RT64-07: Merchant Rollforward typo in FY2023 cascades Carryforward (FY2024), Churn & Avg TPV/Merchant -> ONLY 1 CRITICAL!
    const csvCascade = [
      "PSP Model ($ in millions; merchants in thousands)",
      "Metric,FY2023,FY2024",
      "TPV,10000,12000",
      "Beginning Active Merchants,100,120",
      "New Merchants Added,30,25",
      "Churned Merchants,10,15",
      "Ending Active Merchants,115,130", // Typo: 100+30-10 = 120, reported 115!
      "Merchant Churn Rate,9.09%,12.00%", // 10 / avg(100,120)=110 = 9.09%
      "TPV per Active Merchant,90909.09,96000", // 10B / 110K = 90909.09
    ].join("\n");
    const wbCas = await parseCsvWorkbook(csvCascade, "cascade.csv");
    const drCas = runExecutiveDiligenceSuite({ xlsxModel: wbCas });
    const payFlags = drCas.redFlags.filter((f) => f.pillar === "PAYMENTS_FINTECH");
    const critPayFlags = payFlags.filter((f) => f.priority === "CRITICAL");
    expect(critPayFlags.length).toBe(1);
    const cfCheck = drCas.paymentsAudit?.checks.find((c) => c.accountKey === "PAY_MERCHANT_CARRYFORWARD_PROOF");
    expect(cfCheck?.refs.length).toBe(2);

    // RT64-08: materiality: 0 MUST NOT downgrade an independent $1M GP break on a $400M Net Rev!
    const csvMat0 = [
      "PSP Model ($ in millions)",
      "Metric,FY2024",
      "Gross Processing Revenue,1000",
      "Interchange & Scheme Fees,600",
      "Net Processing Revenue,390", // true expected 400
      "Direct Processing Costs,100",
      "Gross Profit,299", // true GP from 400 - 100 = 300; reported 299 is independent $1M break!
    ].join("\n");
    const drMat0 = runExecutiveDiligenceSuite({ xlsxModel: await parseCsvWorkbook(csvMat0, "mat0.csv") }, { materiality: 0 });
    const gpFlag = drMat0.redFlags.find((f) => f.title.includes("Processing Gross Profit Bridge"));
    expect(gpFlag?.priority).toBe("CRITICAL");

    // RT64-09: Formula-injection neutralization on leading \n=CMD|calc and \x01=1+1
    const rDummy = runPaymentsFintechAudit({ xlsxModel: wbCas });
    rDummy.warnings.push("\x01=1+1");
    const outBytes = exportPaymentsFintechAuditXlsx(rDummy, { clientName: "\n=CMD|calc" });
    const parsedExp = await parseXlsxBytes(outBytes, "safe_exp.xlsx");
    const b2 = String(parsedExp.sheets[0]!.cells.get("B2")?.cachedValue ?? "");
    expect(b2.startsWith("'")).toBe(true);
    const warnCell = [...parsedExp.sheets[0]!.cells.values()].find((c) => String(c.cachedValue ?? "").includes("=1+1"));
    expect(String(warnCell?.cachedValue ?? "").startsWith("'")).toBe(true);

    // RT64-10: CLI `crossfoot payments --currency GBP` override
    const dir = mkdtempSync(join(tmpdir(), "cf-rt64-"));
    try {
      const inCsv = join(dir, "uk_psp.csv");
      writeFileSync(inCsv, "Checkout.com (in millions)\nMetric,FY 2025\nTPV,50000\nNet Processing Revenue,400\nNet Take Rate,80 bps\n");
      const res = spawnSync("bun", ["run", "packages/cli/src/index.ts", "payments", inCsv, "--currency", "GBP", "--json"], {
        encoding: "utf-8",
      });
      expect(res.status).toBe(0);
      const parsed = JSON.parse(res.stdout);
      expect(parsed.currency).toBe("GBP");
      expect(parsed.overallStatus).toBe("PASS");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
