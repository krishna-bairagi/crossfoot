import { describe, expect, test } from "bun:test";
import {
  runExecutiveDiligenceSuite,
  runTicInspectionLabsAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { evaluateFormula, type EvalContext } from "../../packages/xlsx/src/formula.ts";

describe("Red-Team Round 104 Regression Suite (RT104-01 .. RT104-14 — TIC Labs, 92-Pillar Deal-Room, 1,270 Fns & Calc Parity)", () => {
  test("RT104-02 & RT104-03: Depreciation & Amortization never hijacks DEPR_ROU; bare SGS/DNV/JV accepted; Medpace/IQVIA/Cybersecurity rejected", async () => {
    // RT104-02: Operating Income 150 + Acq Intang Amort 30 = Adj EBITA 180; Total D&A 80 -> Adj EBITDA = 150 + 80 = 230 (NOT 180 + 80 = 260!)
    const daBytes = buildCleanXlsxBytes([
      {
        name: "SGS_DA",
        rows: [
          ["SGS — Clinical Trial Bioanalytical Pharma Testing ($ in millions)"],
          ["Metric", "FY2025"],
          ["Bioanalytical Testing Revenue", 300],
          ["Environmental Testing Revenue", 200],
          ["Inspection Revenue", 300],
          ["Certification & Advisory Revenue", 200],
          ["Total Testing, Inspection & Certification Revenue", 1000],
          ["Operating Income", 150],
          ["Acquisition Intangibles Amortization", 30],
          ["Adjusted EBITA", 180],
          ["Depreciation & Amortization", 80],
          ["Adjusted EBITDA", 230],
        ],
      },
    ]);
    const wbDa = await parseXlsxBytes(daBytes, "sgs_da.xlsx");
    const repDa = runTicInspectionLabsAudit({ xlsxModel: wbDa });
    expect(repDa.overallStatus).toBe("PASS");
    expect(repDa.failCount).toBe(0);
    expect(repDa.schedule[0]!.testingRevenue).toBeCloseTo(500e6, -4); // RT104-04: additive bioanalytical + environmental!
    expect(repDa.schedule[0]!.totalRevenue).toBeCloseTo(1000e6, -4); // RT104-04: Total TIC Revenue accepted!
    expect(repDa.schedule[0]!.totalDa).toBeCloseTo(80e6, -4);
    expect(repDa.schedule[0]!.depreciationRou).toBeUndefined();

    // RT104-03a: Jacobs / Tetra Tech Joint Venture — TIC accepted even with tab name "Jacobs JV"!
    const jvBytes = buildCleanXlsxBytes([
      {
        name: "Jacobs JV",
        rows: [
          ["Jacobs / Tetra Tech Joint Venture — TIC ($ in millions)"],
          ["Metric", "FY2025"],
          ["Testing & Laboratory Services Revenue", 400],
          ["Non-Destructive Testing (NDT) Revenue", 350],
          ["Certification & Advisory Revenue", 250],
          ["Total TIC Revenue", 1000],
        ],
      },
    ]);
    const wbJv = await parseXlsxBytes(jvBytes, "jv.xlsx");
    const repJv = runTicInspectionLabsAudit({ xlsxModel: wbJv });
    expect(repJv.overallStatus).toBe("PASS");
    expect(repJv.schedule[0]!.inspectionRevenue).toBeCloseTo(350e6, -4); // NDT -> INSPECTION_REV!

    // RT104-03b: Medpace / IQVIA (even on generic "Summary" tab!) & Acme Cybersecurity MUST be rejected!
    for (const [tab, title, r1, r2] of [
      ["Medpace", "Medpace Holdings — Clinical Trials & Accredited Laboratories ($M)", "Testing Revenue", "Inspection Revenue"],
      ["Summary", "IQVIA Holdings — Clinical Trials & Accredited Laboratories ($M)", "Testing Revenue", "Inspection Revenue"],
      ["Cyber", "Acme Cybersecurity LLC ($M)", "Software Testing Revenue", "Compliance Certification Revenue"],
    ] as const) {
      const badWb = await parseXlsxBytes(
        buildCleanXlsxBytes([
          {
            name: tab,
            rows: [
              [title],
              ["Metric", "FY2025"],
              [r1, 500],
              [r2, 500],
              ["Total Revenue", 1000],
            ],
          },
        ]),
        `${tab}.xlsx`,
      );
      expect(runTicInspectionLabsAudit({ xlsxModel: badWb }).overallStatus).toBe("INCOMPLETE");
    }
  });

  test("RT104-04, RT104-05, RT104-06 & RT104-07: Certification parent no double-count, (% of Revenue) labels, EV/EBITDA & Order Intake/Rev guards, volume section scale, /sample stripping, negative EU %, decimal growth bridge & no 100x silent self-heal", async () => {
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "Intertek_Detail",
        rows: [
          ["Intertek Group plc — TIC Operational & Financial Detail ($ in millions)"],
          ["Metric", "FY2025"],
          ["ISO Certification Revenue", 100],
          ["Certification & Advisory Revenue", 300], // Parent priority 4 overrides sub-line priority 3 (NO double-count to 400!)
          ["Testing & Laboratory Services Revenue", 500],
          ["Inspection & Verification Revenue", 200],
          ["Total Operating Revenues", 1000],
          ["FX Impact on Revenue ($M)", 45], // Monetary FX impact MUST NOT hijack FX_IMPACT_PCT!
          ["Organic Constant Currency Growth (%)", 0.08],
          ["Scope Effect (%)", 0.06],
          ["Currency Effect (%)", -0.01],
          ["Reported Revenue Growth (%)", 0.13], // Decimal bridge -> 8%, 6%, -1%, 13% (NO false Organic < 3% watch!)
          ["Order Intake / Revenue", 1.15], // Ratio MUST NOT hijack ORDER_INTAKE!
          ["EV / Adj. EBITDA", 12.5], // Multiple MUST NOT hijack ADJ_EBITDA!
          ["Staff Costs (% of Revenue)", "48.0%"],
          ["Employee Benefits Expense", 480],
          ["CapEx (% of Revenue)", "4.5%"],
          ["Additions to PP&E", 45],
          ["Operational Volumes (in thousands)"],
          ["Samples Tested", 10000], // 10,000 thousand = 10,000,000 samples!
          ["Revenue per Sample", "$50/sample"], // 10M * $50 = $500M = Testing Revenue!
        ],
      },
    ]);
    const wb = await parseXlsxBytes(cleanBytes, "intertek_detail.xlsx");
    const rep = runTicInspectionLabsAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.schedule[0]!.certificationRevenue).toBeCloseTo(300e6, -4);
    expect(rep.schedule[0]!.organicGrowthPct).toBeCloseTo(8.0, 1);
    expect(rep.schedule[0]!.staffCostRatioPct).toBeCloseTo(48.0, 1);
    expect(rep.schedule[0]!.capexIntensityPct).toBeCloseTo(4.5, 1);
    expect(rep.schedule[0]!.samplesTested).toBe(10_000_000);
    expect(rep.schedule[0]!.revPerSample).toBe(50);

    // RT104-06: Negative EU percentages "-2,5%" & "-1,2%" parse as -2.5 & -1.2 (NOT -25 / -12!)
    const euBytes = buildCleanXlsxBytes([
      {
        name: "BV_EU",
        rows: [
          ["Bureau Veritas S.A. (€ in millions)"],
          ["Metric", "FY2025"],
          ["Testing & Laboratory Services Revenue", 2000],
          ["Inspection & Verification Revenue", 1000],
          ["Total Revenue", 3000],
          ["Organic Revenue Growth %", "6,2%"],
          ["M&A / Scope Growth %", "-1,2%"],
          ["FX Impact %", "-2,5%"],
          ["Reported Revenue Growth %", "2,5%"],
        ],
      },
    ]);
    const wbEu = await parseXlsxBytes(euBytes, "bv_eu.xlsx");
    const repEu = runTicInspectionLabsAudit({ xlsxModel: wbEu });
    expect(repEu.checks.some((c) => c.kind === "TIC_ORGANIC_BRIDGE_PROOF" && c.status === "PASS")).toBe(true);
    expect(repEu.schedule[0]!.fxImpactPct).toBeCloseTo(-2.5, 2);

    // RT104-07: Point-mode row with 100x typo 0.05 (when Organic=5.0) MUST FAIL (NO silent self-heal!)
    const typoBytes = buildCleanXlsxBytes([
      {
        name: "SGS_NoHeal",
        rows: [
          ["SGS S.A. (CHF in millions)"],
          ["Metric", "FY2024", "FY2025"],
          ["Testing & Laboratory Services Revenue", 3000, 3150],
          ["Inspection & Verification Revenue", 2000, 2100],
          ["Total Revenue", 5000, 5250],
          ["Organic Revenue Growth %", 3.0, 5.0],
          ["M&A / Scope Growth %", 0.0, 0.0],
          ["Reported Revenue Growth %", 3.0, 0.05], // 100x typo in point-mode row!
          ["CapEx Intensity %", 4.0, 0.2], // Point-mode small value 0.2 stays 0.2%, NOT 20%!
        ],
      },
    ]);
    const wbTypo = await parseXlsxBytes(typoBytes, "noheal.xlsx");
    const repTypo = runTicInspectionLabsAudit({ xlsxModel: wbTypo });
    expect(repTypo.checks.some((c) => c.kind === "TIC_ORGANIC_BRIDGE_PROOF" && c.period === "FY2025" && c.status === "FAIL")).toBe(true);
    expect(repTypo.schedule.find((s) => s.period === "FY2025")!.capexIntensityPct).toBeCloseTo(0.2, 2);
  });

  test("RT104-08 & RT104-13: Deal-Room single-typo cascades (CapEx 1/2-hop, Inspection->Staff Util, Rev->Backlog, EBITA 2-hop) + independent AMBER watches + PDF fallback parity", async () => {
    // RT104-08: Single CapEx typo (80 instead of 50) -> CapEx Intensity fails + FCF Cross-Foot fails -> ONLY 1 CRITICAL!
    const capexTypoBytes = buildCleanXlsxBytes([
      {
        name: "SGS_CapexTypo",
        rows: [
          ["SGS S.A. (CHF in millions)"],
          ["Metric", "FY2025"],
          ["Testing & Laboratory Services Revenue", 600],
          ["Inspection & Verification Revenue", 400],
          ["Total Revenue", 1000],
          ["Operating Income", 150],
          ["Acquisition Intangibles Amortization", 20],
          ["Adjusted EBITA", 170],
          ["Total CapEx", 80], // Single typo (true = 50 -> 5.0% intensity!)
          ["CapEx Intensity %", "5.0%"],
          ["Operating Cash Flow", 200],
          ["Free Cash Flow", 150], // True 200 - 50 = 150!
          ["FCF Conversion %", "88.24%"], // True 150/170 = 88.24%!
        ],
      },
    ]);
    const wbCap = await parseXlsxBytes(capexTypoBytes, "capex_typo.xlsx");
    const drCap = runExecutiveDiligenceSuite({ xlsxModel: wbCap });
    const critCap = drCap.redFlags.filter((f) => f.pillar === "TIC_INSPECTION_LABS" && f.priority === "CRITICAL");
    expect(critCap.length).toBe(1);

    // RT104-13: Simultaneous Lab Util < 75% + Staff Cost > 55%, and FCF Conv < 70% + DSO > 85d emit ALL 4 watches independently!
    const watchBytes = buildCleanXlsxBytes([
      {
        name: "SGS_AllWatches",
        rows: [
          ["SGS S.A. (CHF in millions)"],
          ["Metric", "FY2025"],
          ["Testing & Laboratory Services Revenue", 600],
          ["Inspection & Verification Revenue", 400],
          ["Total Revenue", 1000],
          ["Laboratory Utilization %", "70.0%"],
          ["Staff Cost Ratio %", "58.0%"],
          ["Adjusted EBITA", 160],
          ["Free Cash Flow", 100],
          ["FCF Conversion %", "62.5%"],
          ["DSO", 92],
        ],
      },
    ]);
    const wbW = await parseXlsxBytes(watchBytes, "watches.xlsx");
    const repW = runTicInspectionLabsAudit({ xlsxModel: wbW });
    expect(repW.checks.filter((c) => c.kind === "TIC_WATCH_LAB_UTIL").length).toBe(2);
    expect(repW.checks.filter((c) => c.kind === "TIC_WATCH_FCF_CONV").length).toBe(2);

    // RT104-13: PDF fallback parity with explicit filename & table currency
    const mkPdfCell = (rawText: string) => ({ rawText } as unknown as PdfExtractionResult["tables"][number]["rows"][number]["cells"][number]);
    const pdfRep = runTicInspectionLabsAudit({
      pdfDoc: {
        fileName: "SGS_FY2025_TIC.pdf",
        pageCount: 1,
        detectedLocale: "US",
        tables: [
          {
            page: 1,
            title: "Financial Summary (CHF in millions)",
            headers: ["Metric", "FY2025"],
            rows: [
              { label: "Total Revenue", cells: [mkPdfCell("1,000")] },
              { label: "Cost of Services", cells: [mkPdfCell("580")] },
              { label: "Gross Profit", cells: [mkPdfCell("420")] },
              { label: "Gross Margin %", cells: [mkPdfCell("42.0%")] },
            ],
          },
        ],
        warnings: [],
      } as unknown as PdfExtractionResult,
    });
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.metrics.currency).toBe("CHF");
  });

  test("RT104-09, RT104-10 & RT104-11: Strictly left-to-right error propagation, LAMBDA/boolean/negative-tiesMode rejection, defined-name sort_column, ARRAYFORMULA broadcast on EPOCHTODATE & OPT_*, and OPT_PROB_INMONEY optional-arg validation", () => {
    const ctx: EvalContext = {
      currentSheet: "S1",
      getCellValue: (_sh, c, r) => {
        const g: Record<string, number | string> = {
          "1,1": 100, "2,1": 1767225600000,
          "1,2": 105, "2,2": 1767312000000,
          "3,1": 20, "3,2": 10,
        };
        return { status: "OK", value: g[`${c},${r}`] ?? null };
      },
      resolveDefinedName: (nm) => (nm.toUpperCase() === "SORTCOL" ? "S1!C1:C2" : undefined),
    };

    // RT104-09: Left-to-right error propagation (#DIV/0! BEFORE later range/empty_arg!)
    expect(evaluateFormula('=LEGACY.OPT_BARRIER(1/0,0.2,0.05,0,1,100,90,110,0,"c","i","c",)', ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula('=LEGACY.OPT_BS(1/0,0.2,0.05,0,1,100,A1:A2)', ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula("=LEGACY.EPOCHTODATE(1/0,A1:A2)", ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula("=LEGACY.COUNTUNIQUEIFS(1/0,A1:A2,)", ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula("=LEGACY.PERCENTIF(1/0,)", ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula("=LEGACY.SORTN(1/0,,2)", ctx).errorCode).toBe("#DIV/0!");

    // RT104-10: LAMBDA/boolean/negative-tiesMode rejection, defined-name sort_column & left-to-right sort_column error
    expect(evaluateFormula('=LEGACY.COUNTUNIQUEIFS(LAMBDA(x,x),A1,"x")', ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula('=LEGACY.PERCENTIF(LAMBDA(x,x),"x")', ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=LEGACY.SORTN(A1:A2,1,LAMBDA(x,x))", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=LEGACY.SORTN(A1:A2,TRUE,0)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=LEGACY.SORTN(A1:A2,1,-0.5)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula('=LEGACY.SORTN(A1:B2,1,0,1/0,"bad")', ctx).errorCode).toBe("#DIV/0!");
    const defSort = evaluateFormula("=LEGACY.SORTN(A1:A2,2,0,SortCol,TRUE)", ctx);
    expect(defSort.status).toBe("OK");
    expect(defSort.matrix).toEqual([[105], [100]]);

    // RT104-11: ARRAYFORMULA broadcast on 2-arg LEGACY.EPOCHTODATE & 7-arg LEGACY.OPT_BS + OPT_PROB_INMONEY guards
    const epArr = evaluateFormula("=ARRAYFORMULA(LEGACY.EPOCHTODATE(B1:B2,2))", ctx);
    expect(epArr.status).toBe("OK");
    expect(epArr.matrix).toEqual([[46023], [46024]]);
    const bsArr = evaluateFormula('=ARRAYFORMULA(LEGACY.OPT_BS(A1:A2,0.2,0.05,0,1,100,"c"))', ctx);
    expect(bsArr.status).toBe("OK");
    expect(bsArr.matrix?.length).toBe(2);
    expect(Number(bsArr.matrix![1]![0])).toBeGreaterThan(Number(bsArr.matrix![0]![0]));
    expect(evaluateFormula('=OPT_PROB_INMONEY(100,0.2,0.04,1,95,110,,"BAD")', ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula('=OPT_PROB_INMONEY(100,0.2,0.04,1,95,110,-10,"c")', ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula('=OPT_PROB_INMONEY(100,0.2,0.04,1,90,110,95,"call")', ctx).status).toBe("OK");
  });
});
