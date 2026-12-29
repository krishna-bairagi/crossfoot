import { describe, expect, test } from "bun:test";
import { runExecutiveDiligenceSuite, runSegmentAudit } from "../../packages/core/src/index.ts";
import { buildCleanXlsxBytes, evaluateFormula, parseXlsxBytes } from "../../packages/xlsx/src/index.ts";

describe("Crossfoot Round 35 Red-Team Regression Suite (RT35-01 .. RT35-15)", () => {
  test("RT35-01, RT35-02, RT35-03, RT35-04: 75% intersegment overstatement guard, embedded geo formula error, CHECK 1C consol intersegment != 0 & missing elim, ASU 2023-07 signed/positive Other Segment Items", async () => {
    // RT35-01: Gross Total Revenue + Eliminations WITHOUT External/Intersegment separation MUST NOT false-PASS 75% test!
    const rt01WarnBytes = buildCleanXlsxBytes([
      {
        name: "GrossOnly",
        rows: [
          ["ASC 280 Segment Reporting ($M)", "", "", "", "", ""],
          ["Line Item", "Cloud", "Data", "All Other", "Eliminations", "Consolidated"],
          ["Total Segment Revenue", 600, 200, 300, -300, 800],
        ],
      },
    ]);
    const rt01WarnRep = runSegmentAudit({ xlsxModel: await parseXlsxBytes(rt01WarnBytes, "rt01warn.xlsx") });
    expect(rt01WarnRep.checks.some((c) => c.kind === "SEG_75PCT_THRESHOLD_PROOF" && c.status === "WARNING")).toBe(true);
    expect(rt01WarnRep.checks.some((c) => c.kind === "SEG_75PCT_THRESHOLD_PROOF" && c.status === "PASS")).toBe(false);

    // RT35-01b: When Intersegment Revenue IS present (even without External Revenue row), derive External = Total - Intersegment (62.5% -> FAIL!)
    const rt01FailBytes = buildCleanXlsxBytes([
      {
        name: "DerivedExt",
        rows: [
          ["ASC 280 Segment Reporting ($M)", "", "", "", "", ""],
          ["Line Item", "Cloud", "Data", "All Other", "Eliminations", "Consolidated"],
          ["Intersegment Revenue", 200, 100, 0, -300, 0],
          ["Total Segment Revenue", 600, 200, 300, -300, 800],
        ],
      },
    ]);
    const rt01FailRep = runSegmentAudit({ xlsxModel: await parseXlsxBytes(rt01FailBytes, "rt01fail.xlsx") });
    expect(rt01FailRep.checks.some((c) => c.kind === "SEG_75PCT_THRESHOLD_PROOF" && c.status === "FAIL")).toBe(true);

    // RT35-02: Embedded Geographic Disaggregation emits SEG_EVAL_ERROR on #REF! instead of silently passing!
    const rt02Bytes = buildCleanXlsxBytes([
      {
        name: "GeoErr",
        rows: [
          ["ASC 280 Segment Reporting ($M)", "", "", ""],
          ["Line Item", "Cloud", "Enterprise", "Consolidated"],
          ["External Revenue", 600, 400, 1000],
          ["Geographic Revenue Disaggregation", "", "", ""],
          ["Americas", 600, "", ""],
          ["EMEA", { formula: "=#REF!" }, "", ""],
          ["Total Consolidated Geographic Revenue", 1000, "", ""],
        ],
      },
    ]);
    const rt02Rep = runSegmentAudit({ xlsxModel: await parseXlsxBytes(rt02Bytes, "rt02.xlsx") });
    expect(rt02Rep.overallStatus).toBe("FAIL");
    expect(rt02Rep.checks.some((c) => c.kind === "SEG_EVAL_ERROR" && c.status === "FAIL")).toBe(true);

    // RT35-03: Consolidated Intersegment != 0 AND missing Elimination column both FAIL!
    const rt03ConsolBytes = buildCleanXlsxBytes([
      {
        name: "InterConsol",
        rows: [
          ["ASC 280 Segment Reporting ($M)", "", "", "", ""],
          ["Line Item", "Cloud", "Data", "Eliminations", "Consolidated"],
          ["External Revenue", 600, 400, 0, 970],
          ["Intersegment Revenue", 40, 20, -60, 30], // GAAP impossibility!
          ["Total Segment Revenue", 640, 420, -60, 1000],
        ],
      },
    ]);
    const rt03ConsolRep = runSegmentAudit({ xlsxModel: await parseXlsxBytes(rt03ConsolBytes, "rt03c.xlsx") });
    expect(rt03ConsolRep.checks.some((c) => c.title.includes("Uneliminated Consolidated Intersegment Revenue") && c.status === "FAIL")).toBe(true);

    const rt03MissingElimBytes = buildCleanXlsxBytes([
      {
        name: "NoElim",
        rows: [
          ["ASC 280 Segment Reporting ($M)", "", "", ""],
          ["Line Item", "Cloud", "Data", "Consolidated"],
          ["Intersegment Revenue", 40, 20, 0],
          ["Total Segment Revenue", 640, 420, 1060],
        ],
      },
    ]);
    const rt03MissingRep = runSegmentAudit({ xlsxModel: await parseXlsxBytes(rt03MissingElimBytes, "rt03m.xlsx") });
    expect(rt03MissingRep.checks.some((c) => c.title.includes("Missing Intersegment Revenue Elimination") && c.status === "FAIL")).toBe(true);

    // RT35-04: ASU 2023-07 signed convention (+10 Other Segment Items = net gain) & positive-magnitude convention (-10 credit) BOTH PASS!
    const rt04SignedBytes = buildCleanXlsxBytes([
      {
        name: "SignedASU",
        rows: [
          ["ASC 280 / ASU 2023-07 ($M)", "", "", ""],
          ["Line Item", "Cloud", "Data", "Consolidated"],
          ["Total Segment Revenue", 640, 360, 1000],
          ["Significant Segment Expenses", -380, -200, -580],
          ["Other Segment Items", 10, -20, -10], // +10 net other income on Cloud!
          ["Segment Profit", 270, 140, 410],
        ],
      },
    ]);
    expect(runSegmentAudit({ xlsxModel: await parseXlsxBytes(rt04SignedBytes, "rt04s.xlsx") }).overallStatus).toBe("PASS");

    const rt04PosBytes = buildCleanXlsxBytes([
      {
        name: "PosASU",
        rows: [
          ["ASC 280 / ASU 2023-07 ($M)", "", "", ""],
          ["Line Item", "Cloud", "Data", "Consolidated"],
          ["Total Segment Revenue", 640, 360, 1000],
          ["Significant Segment Expenses", 380, 200, 580],
          ["Other Segment Items", -10, 20, 10], // -10 credit reduces expenses -> 640 - 380 - (-10) = 270!
          ["Segment Profit", 270, 140, 410],
        ],
      },
    ]);
    expect(runSegmentAudit({ xlsxModel: await parseXlsxBytes(rt04PosBytes, "rt04p.xlsx") }).overallStatus).toBe("PASS");
  });

  test("RT35-05, RT35-06, RT35-07, RT35-08, RT35-09, RT35-10, RT35-12: ISODD_ADD=1/0, SUBTOTAL/ELIM role precedence, multi-period Layout B headers, vertical Corporate recon, multi-col Geo sub-header/subtotal, multi-ccy isolation & Deal-Room cascade", async () => {
    // RT35-05 & RT35-13: ISODD_ADD/ISEVEN_ADD numeric 1/0, ERF_ADD ARRAYFORMULA broadcast, SQRTPI_ADD(-0)=+0 & MROUND_ADD strict 2-arg
    const emptyCtx = { currentSheet: "S", getCellValue: () => ({ status: "OK" as const, value: null }) };
    expect(evaluateFormula("=ISODD_ADD(7)", emptyCtx).value).toBe(1);
    expect(evaluateFormula("=ISEVEN_ADD(7)", emptyCtx).value).toBe(0);
    expect(evaluateFormula("=TYPE(ISODD_ADD(7))", emptyCtx).value).toBe(1);
    expect(evaluateFormula("=ISODD_ADD(7)=1", emptyCtx).value).toBe(true);
    expect(evaluateFormula("=MROUND_ADD(10, 3, 99)", emptyCtx).status).toBe("ERROR");
    expect(Object.is(evaluateFormula("=SQRTPI_ADD(-0)", emptyCtx).value, 0)).toBe(true);
    expect(evaluateFormula("=SQRTPI_ADD(-1)", emptyCtx).status).toBe("ERROR");

    const erfWb = await parseXlsxBytes(buildCleanXlsxBytes([{ name: "S", rows: [[0.5], [1.0]] }]), "erf.xlsx");
    const erfSh = erfWb.sheets[0]!;
    const erfArr = evaluateFormula("=ARRAYFORMULA(ERF_ADD(A1:A2))", {
      currentSheet: "S",
      getCellValue: (_sh, col, row) => {
        const c = erfSh.cells.get(`${String.fromCharCode(64 + col)}${row}`);
        return { status: "OK" as const, value: typeof c?.cachedValue === "number" ? c.cachedValue : null };
      },
    });
    expect(erfArr.status).toBe("OK");
    expect(erfArr.matrix?.length).toBe(2);

    // RT35-06: "Total Reportable Segments" subtotal is NOT double-counted, and "Consolidated Eliminations" is ELIMINATION!
    const rt06Bytes = buildCleanXlsxBytes([
      {
        name: "Subtotals",
        rows: [
          ["ASC 280 Segment Reporting ($M)", "", "", "", "", ""],
          ["Line Item", "Cloud", "Data", "Total Reportable Segments", "Consolidated Eliminations", "Consolidated"],
          ["External Revenue", 600, 400, 1000, 0, 1000],
          ["Intersegment Revenue", 30, 20, 50, -50, 0],
          ["Total Segment Revenue", 630, 420, 1050, -50, 1000],
        ],
      },
    ]);
    const rt06Rep = runSegmentAudit({ xlsxModel: await parseXlsxBytes(rt06Bytes, "rt06.xlsx") });
    expect(rt06Rep.overallStatus).toBe("PASS");
    expect(rt06Rep.metrics.reportableSegmentCount).toBe(2);

    // RT35-07 & RT35-14 & RT35-15: Stacked table with 9M/Restated/YoY %, unit subtitle ($ in M), "Total Revenue", and 10% Profit & Assets watches!
    const rt07Bytes = buildCleanXlsxBytes([
      {
        name: "StackedMulti",
        rows: [
          ["ASC 280 Segment Reporting ($ in M)", "FY 2024 (Restated)", "9M 2025", "YoY %"],
          ["Segment Revenue", "", "", ""],
          ["($ in millions)", "", "", ""],
          ["Cloud", 500, 450, 0.12],
          ["Enterprise", 400, 350, 0.08],
          ["All Other", 100, 80, 0.05],
          ["Total Revenue", 1000, 880, 0.10],
          ["Segment Profit", "", "", ""],
          ["Cloud", 120, 110, 0.10],
          ["Enterprise", 60, 50, 0.05],
          ["All Other", 25, 25, 0.02], // > 10% of profit!
          ["Total Profit", 205, 185, 0.08],
        ],
      },
    ]);
    const rt07Rep = runSegmentAudit({ xlsxModel: await parseXlsxBytes(rt07Bytes, "rt07.xlsx") });
    expect(rt07Rep.failCount).toBe(0);
    expect(rt07Rep.checks.some((c) => c.title.includes("Segment Revenue Roll-Up Proof (9M 2025)") && c.status === "PASS")).toBe(true);
    expect(rt07Rep.checks.some((c) => c.title.includes('10% Profit/Loss Threshold Watch: "All Other"') && c.status === "WARNING")).toBe(true);
    expect(rt07Rep.metrics.consolidatedRevenue).toBeCloseTo(880e6, 2);

    // RT35-08 & RT35-09: Vertical Corporate Expense recon + Multi-column embedded Geo with sub-header & regional subtotal!
    const rt08Bytes = buildCleanXlsxBytes([
      {
        name: "VertAndGeo",
        rows: [
          ["ASC 280 Segment Reporting ($M)", "", "", ""],
          ["Line Item", "Cloud", "Enterprise", "Consolidated"],
          ["External Revenue", 600, 400, 1000],
          ["Segment Profit", 200, 100, 300],
          ["Corporate Expense", "", "", 50], // positive magnitude expense -> subtracted!
          ["Interest Expense", "", "", 20],
          ["Income Before Income Taxes", "", "", 230],
          ["", "", "", ""],
          ["Geographic Revenue Disaggregation", "", "", ""],
          ["Region", "FY 2024", "FY 2025", ""],
          ["United States", 500, 550, ""],
          ["EMEA", 250, 280, ""],
          ["APAC", 150, 170, ""],
          ["Total International", 400, 450, ""], // regional subtotal (MUST NOT break grand total!)
          ["Total Consolidated Geographic Revenue", 900, 1000, ""],
        ],
      },
    ]);
    const rt08Rep = runSegmentAudit({ xlsxModel: await parseXlsxBytes(rt08Bytes, "rt08.xlsx") });
    expect(rt08Rep.overallStatus).toBe("PASS");
    expect(rt08Rep.checks.some((c) => c.title.includes("Pretax Income Reconciliation") && c.status === "PASS")).toBe(true);
    expect(rt08Rep.checks.some((c) => c.title.includes("Geographic Revenue Disaggregation Proof (FY 2024)") && c.status === "PASS")).toBe(true);
    expect(rt08Rep.checks.some((c) => c.title.includes("Geographic Revenue Disaggregation Proof (FY 2025)") && c.status === "PASS")).toBe(true);

    // RT35-10: Multi-currency workbook locks headline metrics to primaryCurrency (USD) without EUR overwrite!
    const rt10Bytes = buildCleanXlsxBytes([
      {
        name: "US_Seg",
        rows: [
          ["ASC 280 Segment Reporting (USD in millions)", "", "", ""],
          ["Line Item", "Cloud", "Enterprise", "Consolidated"],
          ["External Revenue", 600, 400, 1000],
        ],
      },
      {
        name: "EU_Seg",
        rows: [
          ["IFRS 8 Segment Reporting (EUR in millions)", "", "", ""],
          ["Line Item", "EMEA Cloud", "EMEA Data", "Consolidated"],
          ["External Revenue", 200, 150, 350],
        ],
      },
    ]);
    const rt10Rep = runSegmentAudit({ xlsxModel: await parseXlsxBytes(rt10Bytes, "rt10.xlsx") });
    expect(rt10Rep.currency).toBe("USD");
    expect(rt10Rep.metrics.consolidatedRevenue).toBeCloseTo(1000e6, 2);
    expect(rt10Rep.warnings.some((w) => w.includes("Multiple reporting currencies"))).toBe(true);

    // RT35-12: Single +30 plug on Cloud Total Segment Revenue MUST NOT emit 3 CRITICAL flags (cascading 1B & 2A downgraded to HIGH)!
    const rt12Bytes = buildCleanXlsxBytes([
      {
        name: "SinglePlug",
        rows: [
          ["ASC 280 / ASU 2023-07 ($M)", "", "", "", ""],
          ["Line Item", "Cloud", "Data", "Eliminations", "Consolidated"],
          ["External Revenue", 600, 400, 0, 1000],
          ["Intersegment Revenue", 40, 20, -60, 0],
          ["Total Segment Revenue", 670, 420, -60, 1000], // Single +30 plug on Cloud!
          ["Significant Segment Expenses", -440, -320, 0, -760],
          ["Segment Profit", 200, 100, 0, 300],
        ],
      },
    ]);
    const dr12 = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(rt12Bytes, "rt12.xlsx") });
    const segCritFlags = dr12.redFlags.filter((f) => f.pillar === "SEGMENT_ASC280" && f.priority === "CRITICAL");
    expect(segCritFlags.length).toBe(1);
    const segPillar = dr12.pillars.find((p) => p.id === "SEGMENT_ASC280")!;
    expect(segPillar.score).toBe(76); // 100 - 1*24 = 76 (NOT 28!)
  });
});
