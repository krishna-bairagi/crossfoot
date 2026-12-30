import { describe, expect, test } from "bun:test";
import {
  runExecutiveDiligenceSuite,
  runIndustrialGasesSpecialtyMaterialsAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportIndustrialGasesAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { evaluateFormula, type EvalContext } from "../../packages/xlsx/src/formula.ts";

describe("Red-Team Round 103 Regression Suite (RT103-01 .. RT103-19 — Industrial Gases/Specialty Materials, 91-Pillar Deal-Room, 1,260 Fns & Calc Parity)", () => {
  test("RT103-01 & RT103-02: Peer-customer banner ('Linde — ExxonMobil Hydrogen') accepted; non-target commodity/Cpg/generic rows never hijack; cross-segment subtotals & dollar-vs-count rows classified cleanly", async () => {
    // 1a. Linde deck mentioning ExxonMobil in title/body MUST NOT be silently dropped!
    const lindeCustomerBytes = buildCleanXlsxBytes([
      {
        name: "Linde_ExxonMobil",
        rows: [
          ["Linde plc — ExxonMobil Baytown Blue Hydrogen On-Site Schedule ($ in millions)"],
          ["Metric", "FY2025"],
          ["On-Site / Tonnage Revenue", 11400],
          ["Merchant Liquid Revenue", 12600],
          ["Packaged / Cylinder Revenue", 11000],
          ["Total On-Site & Merchant Revenue", 24000], // Cross-segment subtotal MUST NOT overwrite ONSITE_REV!
          ["Total Net Sales", 35000],
          ["On-Site Mix %", "32.6%"],
          ["Beginning Sale-of-Gas Backlog", 8000],
          ["New Sale-of-Gas Project Signings", 2200],
          ["On-Site Plant Start-Ups ($M)", 1700], // Monetary -> PROJECT_STARTUPS, NOT PLANTS_STARTED!
          ["Ending Sale-of-Gas Backlog", 8500],
          ["Beginning On-Site Gas Plants", 550],
          ["On-Site Gas Plants Started", 20],
          ["On-Site Gas Plants Retired", 4],
          ["Ending On-Site Gas Plants", 566],
          ["CapEx — Growth", 2800],
          ["CapEx — Maintenance", 1700],
          ["Total Capital Expenditures (Growth + Maintenance)", 4500],
        ],
      },
    ]);
    const wbLinde = await parseXlsxBytes(lindeCustomerBytes, "linde_exxon.xlsx");
    const repLinde = runIndustrialGasesSpecialtyMaterialsAudit({ xlsxModel: wbLinde });
    expect(repLinde.overallStatus).toBe("PASS");
    expect(repLinde.failCount).toBe(0);
    expect(repLinde.metrics.latestTotalRevenue).toBeCloseTo(35000e6, -4);
    expect(repLinde.metrics.latestEndBacklog).toBeCloseTo(8500e6, -4);
    expect(repLinde.metrics.latestEndPlants).toBe(566);

    // 1b. Generic SaaS/Industrial sheet with Volume Growth + Price/Mix + Project Backlog + R&D MUST NOT hijack!
    const genericBytes = buildCleanXlsxBytes([
      {
        name: "Generic_Widget_Co",
        rows: [
          ["Acme Generic Industrial Corp ($ in millions)"],
          ["Metric", "FY2025"],
          ["Volume Growth %", "2.0%"],
          ["Price / Mix Growth %", "3.0%"],
          ["Reported Revenue Growth %", "5.0%"],
          ["Beginning Project Backlog", 500],
          ["New Project Signings", 200],
          ["Ending Project Backlog", 600],
          ["R&D Expense", 150],
          ["Total Revenue", 3000],
        ],
      },
    ]);
    const wbGen = await parseXlsxBytes(genericBytes, "generic.xlsx");
    expect(runIndustrialGasesSpecialtyMaterialsAudit({ xlsxModel: wbGen }).overallStatus).toBe("INCOMPLETE");
  });

  test("RT103-03 & RT103-04 & RT103-05: Growth-bridge flat-year points vs decimal M&A spike, Backlog Cancellations positive sign negation, and Six Months Ended H1 vs H2 seqStep", async () => {
    // 3a. Flat-year unformatted points [0.2, 0.15, 0.05 -> 0.40]
    const flatBytes = buildCleanXlsxBytes([
      {
        name: "Linde_Flat",
        rows: [
          ["Linde plc — Flat Growth Year ($ in millions)"],
          ["Metric", "FY2025"],
          ["On-Site / Tonnage Revenue", 11000],
          ["Merchant Liquid Revenue", 12000],
          ["Packaged / Cylinder Revenue", 12000],
          ["Total Net Sales", 35000],
          ["Volume Growth (%)", 0.2],
          ["Price / Mix Growth (%)", 0.15],
          ["Energy Cost Pass-Through (%)", 0.05],
          ["Reported Revenue Growth (%)", 0.4],
          ["Beginning Sale-of-Gas Backlog", 8000],
          ["New Sale-of-Gas Project Signings", 1500],
          ["Project Start-Ups", 800],
          ["Backlog Cancellations", 200], // Positive reported cancellations -> MUST be negated (-200) -> 8000 + 1500 - 800 - 200 = 8500!
          ["Ending Sale-of-Gas Backlog", 8500],
        ],
      },
    ]);
    const wbFlat = await parseXlsxBytes(flatBytes, "flat.xlsx");
    const repFlat = runIndustrialGasesSpecialtyMaterialsAudit({ xlsxModel: wbFlat });
    expect(repFlat.overallStatus).toBe("PASS");
    expect(repFlat.schedule[0]!.reportedGrowthPct).toBeCloseTo(0.4, 2);
    expect(repFlat.schedule[0]!.backlogFxAdj).toBeCloseTo(-200e6, -4);

    // 3b. Unformatted decimal M&A spike [0.02, 0.03, 0.55 -> 0.60]
    const maBytes = buildCleanXlsxBytes([
      {
        name: "PPG_MA_Spike",
        rows: [
          ["PPG Industries — Acquisition Year ($ in millions)"],
          ["Metric", "FY2024", "FY2025"],
          ["Performance Coatings Revenue", 10000, 16000],
          ["Industrial Coatings Revenue", 10000, 16000],
          ["Total Net Sales", 20000, 32000],
          ["Volume Growth (%)", 0.01, 0.02],
          ["Price / Mix Growth (%)", 0.02, 0.03],
          ["FX & M&A Growth (%)", 0.0, 0.55],
          ["Reported Revenue Growth (%)", 0.03, 0.6],
        ],
      },
    ]);
    const wbMa = await parseXlsxBytes(maBytes, "ma.xlsx");
    const repMa = runIndustrialGasesSpecialtyMaterialsAudit({ xlsxModel: wbMa });
    expect(repMa.overallStatus).toBe("PASS");
    const fy25 = repMa.schedule.find((s) => s.period === "FY2025")!;
    expect(fy25.reportedGrowthPct).toBeCloseTo(60, 1);

    // 5. Six Months Ended June 30, 2025 vs December 31, 2025 distinct seqStep -> carryforward fires!
    const hBytes = buildCleanXlsxBytes([
      {
        name: "AirLiquide_Half",
        rows: [
          ["Air Liquide S.A. — Semi-Annual Backlog (€ in millions)"],
          ["Metric", "Six Months Ended June 30, 2025", "Six Months Ended December 31, 2025"],
          ["On-Site / Tonnage Revenue", 6000, 6200],
          ["Merchant Liquid Revenue", 7000, 7100],
          ["Total Revenue", 13000, 13300],
          ["Beginning Sale-of-Gas Backlog", 4000, 4400], // Break from 4200!
          ["New Sale-of-Gas Project Signings", 700, 600],
          ["Project Start-Ups", 500, 500],
          ["Ending Sale-of-Gas Backlog", 4200, 4500],
        ],
      },
    ]);
    const wbH = await parseXlsxBytes(hBytes, "al_half.xlsx");
    const repH = runIndustrialGasesSpecialtyMaterialsAudit({ xlsxModel: wbH });
    expect(repH.schedule[0]!.seqStep).toBe(2025 * 2);
    expect(repH.schedule[1]!.seqStep).toBe(2025 * 2 + 1);
    expect(repH.checks.some((c) => c.kind === "IGAS_BACKLOG_CARRYFORWARD_PROOF" && c.status === "FAIL")).toBe(true);
  });

  test("RT103-06, RT103-07, RT103-08, RT103-09 & RT103-10: Primary-sheet metric scoping, mixed-sign CapEx/EBIT rejection, domain guards, zero-div FAIL, section-scale reset, tight moneyTol ($30M plug FAILS), and PDF MIXED_CCY", async () => {
    // 6. Multi-sheet USD Linde (FY24) + EUR Air Liquide (FY25 without ROC): headline ROC MUST stay undefined (NOT grafted from Sheet 1!)
    const multiBytes = buildCleanXlsxBytes([
      {
        name: "Linde_USD",
        rows: [
          ["Linde plc ($ in millions)"],
          ["Metric", "FY2024"],
          ["On-Site / Tonnage Revenue", 11000],
          ["Merchant Liquid Revenue", 12000],
          ["Total Revenue", 23000],
          ["NOPAT", 6000],
          ["Invested Capital", 30000],
          ["Return on Capital (ROC %)", "20.0%"],
        ],
      },
      {
        name: "AirLiquide_EUR",
        rows: [
          ["Air Liquide S.A. (€ in millions)"],
          ["Metric", "FY2025"],
          ["On-Site / Tonnage Revenue", 10000],
          ["Merchant Liquid Revenue", 11000],
          ["Total Revenue", 21000],
        ],
      },
    ]);
    const wbMulti = await parseXlsxBytes(multiBytes, "multi.xlsx");
    const repMulti = runIndustrialGasesSpecialtyMaterialsAudit({ xlsxModel: wbMulti });
    expect(repMulti.metrics.currency).toBe("EUR");
    expect(repMulti.metrics.latestRocPct).toBeUndefined();

    // 7, 8 & 9. Mixed-sign CapEx/EBIT, out-of-range domain guards, zero-dividend FAIL, section-scale reset, and $30M plug on $35B FAIL!
    const guardsBytes = buildCleanXlsxBytes([
      {
        name: "Linde_Guards",
        rows: [
          ["Linde plc ($ in millions)"],
          ["Metric", "FY2025"],
          ["Project Backlog ($ in billions)"],
          ["Beginning Sale-of-Gas Backlog", 8.0],
          ["New Sale-of-Gas Project Signings", 2.0],
          ["Project Start-Ups", 1.5],
          ["Ending Sale-of-Gas Backlog", 8.5],
          ["Income Statement"], // MUST reset section scale back to sheetScale ($M), NOT $B!
          ["On-Site / Tonnage Revenue", 11400],
          ["Merchant Liquid Revenue", 12600],
          ["Packaged / Cylinder Revenue", 11000],
          ["Total Net Sales", 35030], // $30M plug on $35B MUST FAIL under tightened moneyTol!
          ["Energy & Raw Material Cost", -100], // Negative cost -> DOMAIN FAIL
          ["Energy & Raw Material Cost % of Revenue", "110.0%"], // >100% -> DOMAIN FAIL
          ["Gross Profit", 17000],
          ["R&D Expense", -500],
          ["SG&A Expense", 4000], // Mixed opposite sign vs R&D -> FAIL!
          ["Operating Income (EBIT)", 12500],
          ["Growth / Backlog CapEx", -3000],
          ["Maintenance CapEx", 1500], // Mixed opposite sign -> FAIL!
          ["Total Capital Expenditures", 4500],
          ["Operating Cash Flow (CFO)", 10000],
          ["Free Cash Flow (FCF)", 5500],
          ["Cash Dividends Paid", 0],
          ["Dividend Coverage Ratio", 2.5], // Zero dividends with finite ratio -> FAIL!
        ],
      },
    ]);
    const wbGuards = await parseXlsxBytes(guardsBytes, "guards.xlsx");
    const repGuards = runIndustrialGasesSpecialtyMaterialsAudit({ xlsxModel: wbGuards });
    expect(repGuards.schedule[0]!.totalRevenue).toBeCloseTo(35030e6, -4); // Section scale reset worked!
    expect(repGuards.checks.some((c) => c.kind === "IGAS_REV_MIX_PROOF" && c.unit === "MONEY" && c.status === "FAIL")).toBe(true);
    expect(repGuards.checks.some((c) => c.kind === "IGAS_DOMAIN_PROOF" && c.title.includes("Negative Energy & Raw Material Cost"))).toBe(true);
    expect(repGuards.checks.some((c) => c.kind === "IGAS_DOMAIN_PROOF" && c.title.includes("Out-of-Range Energy & Raw Material Cost %"))).toBe(true);
    expect(repGuards.checks.some((c) => c.kind === "IGAS_OP_PROFIT_PROOF" && c.title.includes("Conflicting Sign Convention"))).toBe(true);
    expect(repGuards.checks.some((c) => c.kind === "IGAS_CAPEX_SPLIT_PROOF" && c.title.includes("Conflicting Sign Convention"))).toBe(true);
    expect(repGuards.checks.some((c) => c.kind === "IGAS_DIVIDEND_COVERAGE_PROOF" && c.status === "FAIL" && c.title.includes("Zero Cash Dividends"))).toBe(true);

    // 10. PDF fallback MIXED_CCY on additive packaged revenue rows
    const mkPdfCell = (rawText: string) => ({ rawText } as unknown as PdfExtractionResult["tables"][number]["rows"][number]["cells"][number]);
    const pdfRep = runIndustrialGasesSpecialtyMaterialsAudit({
      pdfDoc: {
        fileName: "linde_mixed.pdf",
        pageCount: 1,
        detectedLocale: "US",
        tables: [
          {
            page: 1,
            title: "Linde plc — Industrial Gases Summary ($ in millions)",
            headers: ["Metric", "FY2025"],
            rows: [
              { label: "On-Site / Tonnage Revenue", cells: [mkPdfCell("$11,400")] },
              { label: "Packaged Gases Revenue", cells: [mkPdfCell("$6,000")] },
              { label: "Healthcare Gases Revenue", cells: [mkPdfCell("€5,000")] },
              { label: "Total Net Sales", cells: [mkPdfCell("$22,400")] },
            ],
          },
        ],
        warnings: [],
      } as unknown as PdfExtractionResult,
    });
    expect(pdfRep.checks.some((c) => c.kind === "IGAS_EVAL_ERROR" && c.detail.includes("MIXED_CCY(USD+EUR)"))).toBe(true);
  });

  test("RT103-11, RT103-12 & RT103-17: Deal-Room single-typo cascades (R&D -> R&D Intensity %; CapEx 2-hop -> FCF Conv % & Div Coverage) and Exporter numeric Period Seq + max-seq Period", async () => {
    // 11. Single R&D typo ($800 instead of $300 -> EBIT bridge fails AND R&D Intensity % fails -> only 1 CRITICAL!)
    const rdTypoBytes = buildCleanXlsxBytes([
      {
        name: "Linde_RdTypo",
        rows: [
          ["Linde plc ($ in millions)"],
          ["Metric", "FY2025"],
          ["On-Site / Tonnage Revenue", 11400],
          ["Merchant Liquid Revenue", 12600],
          ["Packaged / Cylinder Revenue", 11000],
          ["Total Net Sales", 35000],
          ["Cost of Sales", 18000],
          ["Gross Profit", 17000],
          ["R&D Expense", 800], // Single typo (true = 300)
          ["R&D Intensity %", "0.86%"], // Matches true 300/35000 = 0.857%!
          ["SG&A Expense", 6900],
          ["Operating Income (EBIT)", 9800], // 17000 - 300 - 6900 = 9800!
        ],
      },
    ]);
    const wbRd = await parseXlsxBytes(rdTypoBytes, "rd_typo.xlsx");
    const drRd = runExecutiveDiligenceSuite({ xlsxModel: wbRd });
    const rdCrit = drRd.redFlags.filter((f) => f.pillar === "SPECIALTY_CHEMICALS_GASES" && f.priority === "CRITICAL");
    expect(rdCrit.length).toBe(1);

    // 12. Single Total CapEx typo (5500 instead of 4500) -> 2-hop FCF Conv % & Div Cov cascaded to HIGH (1 CRITICAL!)
    const capexTypoBytes = buildCleanXlsxBytes([
      {
        name: "Linde_CapexTypo",
        rows: [
          ["Linde plc ($ in millions)"],
          ["Metric", "FY2025"],
          ["On-Site / Tonnage Revenue", 11400],
          ["Merchant Liquid Revenue", 12600],
          ["Packaged / Cylinder Revenue", 11000],
          ["Total Net Sales", 35000],
          ["Operating Income (EBIT)", 9800],
          ["Depreciation & Amortization", 3850],
          ["Adjusted EBITDA", 13650],
          ["Growth / Backlog CapEx", 2800],
          ["Maintenance CapEx", 1700],
          ["Total Capital Expenditures", 5500], // Single typo (true = 4500)
          ["CapEx Intensity %", "12.86%"], // True 4500/35000
          ["Operating Cash Flow (CFO)", 10300],
          ["Free Cash Flow (FCF)", 5800], // True 10300 - 4500 = 5800!
          ["FCF Conversion %", "42.5%"], // True 5800/13650 = 42.49%!
          ["Cash Dividends Paid", 2500],
          ["Dividend Coverage Ratio", 2.32], // True 5800/2500 = 2.32x!
        ],
      },
    ]);
    const wbCap = await parseXlsxBytes(capexTypoBytes, "capex_typo.xlsx");
    const drCap = runExecutiveDiligenceSuite({ xlsxModel: wbCap });
    const capCrit = drCap.redFlags.filter((f) => f.pillar === "SPECIALTY_CHEMICALS_GASES" && f.priority === "CRITICAL");
    expect(capCrit.length).toBe(1);

    // 17. Exporter numeric Period Seq (column 58 = BF) & max-seq Engagement Period even when Sheet 2 has older period
    const multiSeqBytes = buildCleanXlsxBytes([
      {
        name: "Sheet_FY25",
        rows: [
          ["Linde plc ($ in millions)"],
          ["Metric", "FY2025"],
          ["On-Site / Tonnage Revenue", 11400],
          ["Merchant Liquid Revenue", 12600],
          ["Total Revenue", 24000],
        ],
      },
      {
        name: "Sheet_FY24",
        rows: [
          ["Air Liquide S.A. (€ in millions)"],
          ["Metric", "FY2024"],
          ["On-Site / Tonnage Revenue", 10000],
          ["Merchant Liquid Revenue", 11000],
          ["Total Revenue", 21000],
        ],
      },
    ]);
    const wbSeq = await parseXlsxBytes(multiSeqBytes, "seq.xlsx");
    const repSeq = runIndustrialGasesSpecialtyMaterialsAudit({ xlsxModel: wbSeq });
    const expBytes = exportIndustrialGasesAuditXlsx(repSeq);
    const expWb = await parseXlsxBytes(expBytes, "exp.xlsx");
    const auditSh = expWb.sheets.find((s) => s.name === "_Crossfoot_IndGas_Audit")!;
    const schedSh = expWb.sheets.find((s) => s.name === "_Crossfoot_IndGas_Sched")!;
    expect(auditSh.cells.get("B4")?.cachedValue).toBe("FY2025");
    expect(typeof schedSh.cells.get("BF2")?.cachedValue).toBe("number");
    expect(schedSh.cells.get("BF2")?.cachedValue).toBeGreaterThan(200000);
  });

  test("RT103-14, RT103-15 & RT103-16: ARRAYFORMULA unary LEGACY.* broadcast, POW(0,-1)=#DIV/0!, strict boolean rejection on LEGACY.POW/UMINUS/UPLUS/UNARY_PERCENT, LEGACY.ARRAY_CONSTRAIN arg0 error propagation, COUNTUNIQUE LAMBDA rejection", async () => {
    const ctx: EvalContext = {
      currentSheet: "Calc",
      getCellValue: (_sh, c, r) => {
        if (c === 1 && r === 1) return { status: "OK", value: 10 };
        if (c === 1 && r === 2) return { status: "OK", value: 20 };
        if (c === 2 && r === 1) return { status: "OK", value: "2026-05-01" };
        if (c === 2 && r === 2) return { status: "OK", value: "not-a-date" };
        return { status: "OK", value: null };
      },
    };
    const evalOne = (formula: string) => evaluateFormula(formula, ctx);

    // RT103-14: ARRAYFORMULA broadcasts LEGACY.UMINUS, LEGACY.UPLUS, LEGACY.UNARY_PERCENT, ISDATE, LEGACY.ISDATE
    const rUmin = evalOne("=ARRAYFORMULA(LEGACY.UMINUS(A1:A2))");
    expect(rUmin.status).toBe("OK");
    expect(rUmin.matrix).toEqual([[-10], [-20]]);

    const rIsdt = evalOne("=ARRAYFORMULA(LEGACY.ISDATE(B1:B2))");
    expect(rIsdt.status).toBe("OK");
    expect(rIsdt.matrix).toEqual([[true], [false]]);

    // RT103-15: POW(0, -1) -> #DIV/0! and strict boolean rejection on LEGACY.*
    expect(evalOne("=POW(0,-1)").errorCode).toBe("#DIV/0!");
    expect(evalOne("=LEGACY.POW(0,-1)").errorCode).toBe("#DIV/0!");
    expect(evalOne("=LEGACY.POW(TRUE,2)").errorCode).toBe("#VALUE!");
    expect(evalOne("=LEGACY.UMINUS(TRUE)").errorCode).toBe("#VALUE!");
    expect(evalOne("=LEGACY.UPLUS(FALSE)").errorCode).toBe("#VALUE!");
    expect(evalOne("=LEGACY.UNARY_PERCENT(TRUE)").errorCode).toBe("#VALUE!");

    // RT103-16: LEGACY.ARRAY_CONSTRAIN propagates arg0 #DIV/0! BEFORE rejecting range arg1, and COUNTUNIQUE rejects LAMBDA!
    expect(evalOne("=LEGACY.ARRAY_CONSTRAIN(1/0, A1:A2, 1)").errorCode).toBe("#DIV/0!");
    expect(evalOne("=COUNTUNIQUE(LAMBDA(x,x))").errorCode).toBe("#VALUE!");
    expect(evalOne("=LEGACY.COUNTUNIQUE(LAMBDA(x,x))").errorCode).toBe("#VALUE!");
  });
});
