import { describe, expect, test } from "bun:test";
import {
  runCybersecurityObservabilityAudit,
  runExecutiveDiligenceSuite,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportCybersecurityObservabilityAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
  type SimpleSheetInput,
} from "../../packages/xlsx/src/index.ts";

async function makeWb(sheets: SimpleSheetInput[], name = "rt108.xlsx") {
  return parseXlsxBytes(buildCleanXlsxBytes(sheets), name);
}

describe("Red-Team Round 108 Regressions (RT108-01 .. RT108-22) — Cybersecurity/Observability (#96), 96-Pillar Deal-Room & 1,310 Canonical Fns", () => {
  test("RT108-01 + RT108-02: Non-Current RPO classification & CYBER_RPO_SPLIT_PROOF live + exact headerRowNum=meta+8 live COUNTIF formulas in 60-col exporter", async () => {
    // RT108-01: Broken Total RPO caught even when Non-Current RPO precedes Current RPO!
    const wbRpo = await makeWb([
      {
        name: "Datadog_RPO",
        rows: [
          ["Datadog Inc. — Observability ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Non-Current RPO", 600],
          ["Current RPO (cRPO)", 1400],
          ["Total RPO", 2999], // Break (+999M!)
          ["Current RPO Share %", "70.0%"],
        ],
      },
    ]);
    const repRpo = runCybersecurityObservabilityAudit({ xlsxModel: wbRpo });
    expect(repRpo.overallStatus).toBe("FAIL");
    expect(repRpo.schedule[0]!.nonCurrentRpo).toBe(600e6);
    expect(repRpo.schedule[0]!.currentRpo).toBe(1400e6);
    expect(repRpo.checks.some((c) => c.kind === "CYBER_RPO_SPLIT_PROOF" && c.unit === "MONEY" && c.status === "FAIL")).toBe(true);

    // RT108-02: Exporter formulas cover EXACT data rows (no off-by-1!) and handle 0-check empty export cleanly
    const outXlsx = exportCybersecurityObservabilityAuditXlsx(repRpo, { clientName: "Datadog", preparedBy: "QA" });
    const parsedOut = await parseXlsxBytes(outXlsx, "cyber_rpo.xlsx");
    const auditSheet = parsedOut.sheets[0]!;
    const schedSheet = parsedOut.sheets[1]!;
    expect(Math.max(...[...schedSheet.cells.values()].map((c) => c.col))).toBe(60);
    // metaRows has 6 + 2 = 8 rows; kpiRows has 7 rows; header is row 16; data starts at row 17!
    const headerCell = [...auditSheet.cells.values()].find((c) => c.row === 16 && c.col === 1);
    expect(headerCell?.cachedValue).toBe("Check ID");
    const totalCell = [...auditSheet.cells.values()].find((c) => c.formula?.includes("COUNTA("));
    expect(totalCell?.formula).toBe(`=COUNTA(A17:A${16 + repRpo.checks.length})`);
    expect(totalCell?.evaluatedValue).toBe(repRpo.checks.length);
    const failCell = [...auditSheet.cells.values()].find((c) => c.formula?.includes('"FAIL"'));
    expect(failCell?.evaluatedValue).toBe(repRpo.failCount);

    // Empty report exports literal 0 (not COUNTA pointing at header row!)
    const emptyRep = runCybersecurityObservabilityAudit({});
    const emptyParsed = await parseXlsxBytes(exportCybersecurityObservabilityAuditXlsx(emptyRep), "empty.xlsx");
    const emptyTotal = [...emptyParsed.sheets[0]!.cells.values()].find((c) => c.row === 9 && c.col === 2);
    expect(emptyTotal?.formula).toBeUndefined();
    expect(emptyTotal?.cachedValue).toBe(0);
  });

  test("RT108-03 + RT108-20: Native LibreOffice Calc ERRORTYPE codes (532/519/524/525/503), #GETTING_DATA tokenizer, strict range rejection & FLOOR/CEILING.MATH_ADD overflow guard", () => {
    const ctx: EvalContext = {
      currentSheet: "S1",
      getCellValue: (_sh, c, r) => ({ status: "OK", value: c === 1 && r === 1 ? 10 : c === 1 && r === 2 ? 20 : null }),
    };
    // RT108-03: Calc native ERRORTYPE internal FormulaError codes
    expect(evaluateFormula("=ERRORTYPE(1/0)", ctx).value).toBe(532);
    expect(evaluateFormula("=ERRORTYPE(SQRT(-9))", ctx).value).toBe(503);
    expect(evaluateFormula("=ERRORTYPE(#VALUE!)", ctx).value).toBe(519);
    expect(evaluateFormula("=ERRORTYPE(#REF!)", ctx).value).toBe(524);
    expect(evaluateFormula("=ERRORTYPE(#NAME?)", ctx).value).toBe(525);
    expect(evaluateFormula("=ERRORTYPE(42)", ctx).errorCode).toBe("#N/A");

    // RT108-20: #GETTING_DATA tokenized cleanly, bare ranges rejected with #VALUE!, FLOOR/CEILING.MATH_ADD RT86-09 guard
    expect(evaluateFormula("=ERROR.TYPE(#GETTING_DATA)", ctx).value).toBe(8);
    expect(evaluateFormula("=ERRORTYPE(#GETTING_DATA)", ctx).value).toBe(504);
    expect(evaluateFormula("=RAWSUBTRACT_ADD(A1:A2,5)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=ROUNDSIG_ADD(A1:A2,2)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=UNICHAR_ADD(A1:A2)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=UNICODE_ADD(A1:A2)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=PHI_ADD(A1:A2)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=FLOOR.MATH_ADD(A1:A2,2)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=CEILING.MATH_ADD(A1:A2,2)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=ISO.CEILING_ADD(A1:A2,2)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=ERRORTYPE(A1:A2)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=FLOOR.MATH_ADD(1E308,1E-10)", ctx).value).toBe(1e308);
    expect(evaluateFormula("=CEILING.MATH_ADD(1E308,1E-10)", ctx).value).toBe(1e308);
  });

  test("RT108-06 + RT108-10 + RT108-11 + RT108-15 + RT108-17 + RT108-18: Non-cyber false positives rejected, ($ in mm), Q1 FY25, Elastic/Observability, #SPILL!/#CALC!, currency & footnotes", async () => {
    // RT108-06: Horizontal SaaS, Hyperscalers & partner mentions rejected as INCOMPLETE
    const nonCyber: SimpleSheetInput[] = [
      { name: "Oracle_ERP", rows: [["Oracle Corp ($ in millions)"], ["Metric", "FY 2025"], ["Current RPO (cRPO)", 20000], ["Non-Current RPO", 60000], ["Total RPO", 80000], ["Current RPO Share %", "25.0%"]] },
      { name: "MS_Azure", rows: [["Microsoft Azure ($ in millions)"], ["Metric", "FY 2025"], ["Current RPO (cRPO)", 100000], ["Non-Current RPO", 150000], ["Total RPO", 250000]] },
      { name: "AWS_Cloud", rows: [["Amazon Web Services (AWS) ($ in millions)"], ["Metric", "FY 2025"], ["Current RPO (cRPO)", 60000], ["Total RPO", 160000]] },
      { name: "Zoom_Comms", rows: [["Zoom Video Communications ($ in millions)"], ["Metric", "FY 2025"], ["Current RPO (cRPO)", 2200], ["Non-Current RPO", 1500], ["Total RPO", 3700]] },
      { name: "Palantir_AI", rows: [["Palantir Technologies ($ in millions)"], ["Metric", "FY 2025"], ["Current RPO (cRPO)", 1500], ["Non-Current RPO", 2500], ["Total RPO", 4000]] },
      { name: "DocuSign_Partner", rows: [["DocuSign Inc. — Agreement Cloud (using Zscaler Zero Trust) ($ in millions)"], ["Metric", "FY 2025"], ["Current RPO (cRPO)", 1800], ["Non-Current RPO", 1200], ["Total RPO", 3000]] },
      { name: "Twilio_CPaaS", rows: [["Twilio Inc. ($ in millions)"], ["Metric", "FY 2025"], ["Current RPO (cRPO)", 900], ["Non-Current RPO", 600], ["Total RPO", 1500]] },
    ];
    for (const sh of nonCyber) {
      expect(runCybersecurityObservabilityAudit({ xlsxModel: await makeWb([sh]) }).overallStatus).toBe("INCOMPLETE");
    }

    // RT108-10 + RT108-11 + RT108-15 + RT108-17 + RT108-18: ($ in mm), Q1 FY25, bare Elastic/Observability, #SPILL!/#CALC!, EUR peer note doesn't flip $, footnote doesn't reset section scale
    const wbCombo = await makeWb([
      {
        name: "Elastic_Obs",
        rows: [
          ["Elastic — Enterprise Observability ($ in mm; vs EUR peers)"],
          ["Metric", "Q1 FY25", "Q2 FY25"],
          ["Subscription Revenue", 350, 380],
          ["Professional Services Revenue", 30, 30],
          ["Total Revenue", 380, 410],
          ["Note: ARR and Billings reflect multi-year cloud observability contracts.", "", ""],
          ["Current RPO (cRPO)", 900, 960],
          ["Non-Current RPO", 400, 440],
          ["Total RPO", 1300, 1400],
        ],
      },
    ]);
    const repCombo = runCybersecurityObservabilityAudit({ xlsxModel: wbCombo });
    expect(repCombo.overallStatus).toBe("PASS");
    expect(repCombo.metrics.currency).toBe("USD");
    expect(repCombo.metrics.latestTotalRevenue).toBe(410e6);
    expect(repCombo.schedule.map((s) => s.period)).toEqual(["Q1 2025", "Q2 2025"]);

    const wbErr = await makeWb([
      {
        name: "CRWD_Errs",
        rows: [
          ["CrowdStrike Holdings ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Subscription Revenue", "#SPILL!"],
          ["Total Revenue", "#CALC!"],
          ["Current RPO (cRPO)", 3600],
          ["Total RPO", 6000],
        ],
      },
    ]);
    const repErr = runCybersecurityObservabilityAudit({ xlsxModel: wbErr });
    expect(repErr.checks.filter((c) => c.kind === "CYBER_EVAL_ERROR").length).toBe(2);

    // RT108-17: PDF mixed-currency additive merge detection
    const pdfMixed = {
      fileName: "okta_mixed.pdf",
      pageCount: 1,
      detectedLocale: "US",
      tables: [
        {
          id: "t1",
          page: 1,
          title: "Okta Inc. — Identity Security ($ in millions)",
          headers: ["Metric", "FY 2025"],
          rows: [
            { label: "Cost of Subscription Revenue", cells: [{ rawText: "$400" }] },
            { label: "Cost of Services Revenue", cells: [{ rawText: "€100" }] },
            { label: "Total Revenue", cells: [{ rawText: "$2,500" }] },
          ],
        },
      ],
    } as unknown as PdfExtractionResult;
    const repPdfMixed = runCybersecurityObservabilityAudit({ pdfDoc: pdfMixed });
    expect(repPdfMixed.checks.some((c) => c.kind === "CYBER_EVAL_ERROR" && c.detail.includes("MIXED_CCY"))).toBe(true);
  });

  test("RT108-07 + RT108-08 + RT108-09 + RT108-12 + RT108-13 + RT108-14 + RT108-16 + RT108-19: NRR omission/Q1, Rule of 40 basis, parent/component dedup, YTD Magic, mat:0 cust ARR, raw pct, neg SBC & $100K+ guard", async () => {
    // RT108-07 + RT108-19: Omitted Expansion ARR does NOT falsely FAIL NRR; Q1 un-annualized does NOT trigger false NRR watch; Net Expansion ARR ignored for gross Expansion!
    const wbNrr = await makeWb([
      {
        name: "Okta_NRR",
        rows: [
          ["Okta Inc. — Identity Security ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning ARR", 3000],
          ["Net Expansion ARR", 500], // Must NOT be misclassified as gross Expansion!
          ["Churn & Contraction ARR", 150],
          ["Net Revenue Retention (NRR) %", "115.0%"],
        ],
      },
    ]);
    const repNrr = runCybersecurityObservabilityAudit({ xlsxModel: wbNrr });
    expect(repNrr.failCount).toBe(0);

    const wbQ1Nrr = await makeWb([
      {
        name: "DDOG_Q1",
        rows: [
          ["Datadog Inc. ($ in millions)"],
          ["Metric", "Q1 2025"],
          ["Beginning ARR", 4000],
          ["Expansion ARR", 150],
          ["Churn & Contraction ARR", 30],
          ["Ending ARR", 4200],
        ],
      },
    ]);
    const repQ1 = runCybersecurityObservabilityAudit({ xlsxModel: wbQ1Nrr });
    expect(repQ1.checks.some((c) => c.kind === "CYBER_WATCH_NRR")).toBe(false);

    // RT108-08 + RT108-09 + RT108-12 + RT108-14 + RT108-16: Rule of 40 explicit ARR/Op Margin basis, no parent/component double-counting, YTD Magic Number, raw -1.5 pct not 100x, negative SBC expense allowed, $100K+ > Total Cust FAIL!
    const wbDedup = await makeWb([
      {
        name: "PANW_Dedup",
        rows: [
          ["Palo Alto Networks ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Subscription Revenue", 3750],
          ["Cloud Security Revenue", 600], // Memo sub-row must NOT double-count into Subscription Revenue!
          ["Professional Services Revenue", 200],
          ["Total Revenue", 3950],
          ["Cost of Subscription Revenue", 750],
          ["Cost of Services Revenue", 198],
          ["Cost of Revenue", 948], // Parent overrides component sum!
          ["Gross Profit", 3002],
          ["Total Revenue Growth %", "29.5%"],
          ["ARR Growth %", "34.0%"],
          ["Free Cash Flow Margin %", "31.0%"],
          ["Rule of 40 (ARR Growth + FCF Margin)", "65.0%"], // 34.0 + 31.0 = 65.0 PASS!
          ["GAAP Operating Income", 120],
          ["Stock-Based Compensation Expense", -711], // Negative expense convention allowed!
          ["Amortization of Acquired Intangibles", 117],
          ["Non-GAAP Adjustments", 117], // Parent overrides component!
          ["Non-GAAP Operating Income", 948],
          ["Operating Cash Flow", 1480],
          ["Purchases of Property and Equipment", 255.5],
          ["Capital Expenditures", 255.5], // Parent overrides component!
          ["Free Cash Flow", 1224.5],
          ["Convertible Notes", 750],
          ["Gross Debt", 750], // Parent overrides component!
          ["Cash and Cash Equivalents", 4350],
          ["Net Debt", -3600],
          ["FCF ex-SBC Margin %", -1.5], // Raw -1.5 must stay -1.5 (NOT -150!)
        ],
      },
    ]);
    const repDedup = runCybersecurityObservabilityAudit({ xlsxModel: wbDedup });
    expect(repDedup.checks.find((c) => c.kind === "CYBER_REV_MIX_PROOF")?.status).toBe("PASS");
    expect(repDedup.checks.find((c) => c.kind === "CYBER_GROSS_MARGIN_PROOF" && c.unit === "MONEY")?.status).toBe("PASS");
    expect(repDedup.checks.find((c) => c.kind === "CYBER_RULE_OF_40_PROOF")?.status).toBe("PASS");
    expect(repDedup.checks.find((c) => c.kind === "CYBER_NONGAAP_BRIDGE_PROOF" && c.unit === "MONEY")?.status).toBe("PASS");
    expect(repDedup.checks.find((c) => c.kind === "CYBER_FCF_MARGIN_PROOF" && c.unit === "MONEY")?.status).toBe("PASS");
    expect(repDedup.checks.find((c) => c.kind === "CYBER_NET_CASH_DEBT_PROOF" && c.unit === "MONEY")?.status).toBe("PASS");
    expect(repDedup.checks.some((c) => c.kind === "CYBER_DOMAIN_PROOF" && c.title.includes("Negative Stock-Based"))).toBe(false);

    // RT108-08: Explicit Op Margin label must NOT silently fall back to FCF Margin
    const wbR40Op = await makeWb([
      {
        name: "ZS_R40",
        rows: [
          ["Zscaler Inc. ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Revenue Growth %", "30.0%"],
          ["Non-GAAP Operating Margin %", "24.0%"],
          ["Free Cash Flow Margin %", "31.0%"],
          ["Rule of 40 (Non-GAAP Op Margin)", "61.0%"], // Wrong vs 30+24=54% -> MUST FAIL!
        ],
      },
    ]);
    expect(runCybersecurityObservabilityAudit({ xlsxModel: wbR40Op }).checks.find((c) => c.kind === "CYBER_RULE_OF_40_PROOF")?.status).toBe("FAIL");

    // RT108-12 + RT108-13 + RT108-16: YTD Magic Number runs, materiality:0 enforced on Customers×AvgARR, $100K+ > Enterprise Customers FAIL!
    const wbYtd = await makeWb([
      {
        name: "CRWD_YTD",
        rows: [
          ["CrowdStrike Holdings ($ in millions)"],
          ["Metric", "YTD 2025"],
          ["Net New ARR", 600],
          ["S&M Expense", 800],
          ["SaaS Magic Number", 0.75],
          ["Total Enterprise Customers", 32000],
          ["$100K+ ARR Customers", 40000], // Impossible > 32,000!
          ["Average ARR per Customer ($)", 140000],
          ["Ending ARR", 4499], // $19M off vs 4480 -> MUST FAIL at materiality: 0!
        ],
      },
    ]);
    const repYtd = runCybersecurityObservabilityAudit({ xlsxModel: wbYtd }, { materiality: 0 });
    expect(repYtd.checks.some((c) => c.kind === "CYBER_OPEX_RATIO_PROOF" && c.unit === "RATIO" && c.status === "PASS")).toBe(true);
    expect(repYtd.checks.some((c) => c.kind === "CYBER_LARGE_CUST_ARR_PROOF" && c.status === "FAIL")).toBe(true);
    expect(repYtd.checks.some((c) => c.kind === "CYBER_DOMAIN_PROOF" && c.title.includes("$100K+ Customers Exceeding Total"))).toBe(true);
  });

  test("RT108-04 + RT108-05 + RT108-21: Deal-Room Pillar 89 single-typo cascade dedup (Beg ARR, SBC, Churn, Expansion, S&M, cRPO, Sub Rev) & zero false masking", async () => {
    const baseRows: Array<Array<string | number>> = [
      ["CrowdStrike Holdings ($ in millions)"],
      ["Line Item", "FY 2024", "FY 2025"],
      ["Subscription Revenue", 2900, 3750],
      ["Professional Services Revenue", 150, 200],
      ["Total Revenue", 3050, 3950],
      ["Subscription Revenue Mix %", "95.1%", "94.9%"],
      ["Total Revenue Growth %", "36.0%", "29.5%"],
      ["Beginning ARR", 2560, 3440],
      ["New Logo ARR", 520, 620],
      ["Expansion ARR", 480, 560],
      ["Churn & Contraction ARR", 120, 140],
      ["Net New ARR", 880, 1040],
      ["Ending ARR", 3440, 4480],
      ["ARR Growth %", "34.4%", "30.2%"],
      ["Net Revenue Retention (NRR) %", "114.1%", "112.2%"],
      ["Gross Revenue Retention (GRR) %", "95.3%", "95.9%"],
      ["Current RPO (cRPO)", 2900, 3600],
      ["Non-Current RPO", 1700, 2400],
      ["Total RPO", 4600, 6000],
      ["Current RPO Share %", "63.0%", "60.0%"],
      ["R&D Expense", 732.0, 948.0],
      ["R&D % of Revenue", "24.0%", "24.0%"],
      ["S&M Expense", 1098.0, 1343.0],
      ["S&M % of Revenue", "36.0%", "34.0%"],
      ["SaaS Magic Number", 0.80, 0.77],
      ["Rule of 40 (FCF Margin)", "66.0%", "60.5%"],
      ["GAAP Operating Income", -2.0, 120.0],
      ["Stock-Based Compensation Expense", 549.0, 711.0],
      ["SBC % of Revenue", "18.0%", "18.0%"],
      ["Amortization of Acquired Intangibles", 113.0, 117.0],
      ["Non-GAAP Operating Income", 660.0, 948.0],
      ["Non-GAAP Operating Margin %", "21.6%", "24.0%"],
      ["Operating Cash Flow", 1165.0, 1480.0],
      ["Capital Expenditures", 250.0, 255.5],
      ["Free Cash Flow", 915.0, 1224.5],
      ["Free Cash Flow Margin %", "30.0%", "31.0%"],
      ["FCF ex-SBC Margin %", "12.0%", "13.0%"],
    ];
    const scoreWithMut = async (mutations: Array<[string, string | number]>) => {
      const cloned = baseRows.map((r) => [...r]);
      for (const [lbl, val] of mutations) {
        const row = cloned.find((r) => r[0] === lbl)!;
        row[2] = val;
      }
      const dr = runExecutiveDiligenceSuite({ xlsxModel: await makeWb([{ name: "CRWD_Mut", rows: cloned }]) });
      return dr.pillars.find((p) => p.id === "CYBERSECURITY_OBSERVABILITY")!.score;
    };

    // RT108-04: Every single-cell root typo scores exactly 75 (1 distinct root failure!)
    expect(await scoreWithMut([["Beginning ARR", 3340]])).toBe(75);
    expect(await scoreWithMut([["Stock-Based Compensation Expense", 811]])).toBe(75);
    expect(await scoreWithMut([["Churn & Contraction ARR", 240]])).toBe(75);
    expect(await scoreWithMut([["Expansion ARR", 460]])).toBe(75);
    expect(await scoreWithMut([["S&M Expense", 1543]])).toBe(75);
    expect(await scoreWithMut([["Current RPO (cRPO)", 3500]])).toBe(75);
    expect(await scoreWithMut([["Subscription Revenue", 3000]])).toBe(75);

    // RT108-05: Independent errors MUST NOT be falsely masked!
    // 1. Total Revenue typo + independent S&M % error (24.0% matching R&D %) -> 2 distinct roots (score 50)!
    expect(await scoreWithMut([["Total Revenue", 3850], ["S&M % of Revenue", "24.0%"]])).toBe(50);
    // 2. Non-GAAP Op Margin error + independent Rule of 40 (FCF Margin) error -> 2 distinct roots (score 50)!
    expect(await scoreWithMut([["Non-GAAP Operating Margin %", "20.0%"], ["Rule of 40 (FCF Margin)", "53.5%"]])).toBe(50);
  });
});
