import { describe, expect, test } from "bun:test";
import {
  parseFinancialNumber,
  renderBaselCapitalMarkdown,
  runBaselCapitalAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportBaselCapitalAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("Round 141 Permanent Red-Team Regression Suite (RT141-01 .. RT141-16)", () => {
  test("RT141-01: PDF extraction NEVER double-scales valueMicro when parsed.scaleMultiplier > 1n (tables + narrative)", () => {
    const mkScaledCell = (colIndex: number, rowLabel: string, colHeader: string, rawText: string, bannerScale: bigint) => {
      const parsed = parseFinancialNumber(rawText, { bannerScale })!;
      return {
        id: `c-${rowLabel}-${colIndex}`,
        page: 1,
        rowIndex: 0,
        colIndex,
        rowLabel,
        colHeader,
        rawText,
        parsed,
        bbox: { page: 1, x: 0, y: 0, w: 50, h: 10, pageWidth: 612, pageHeight: 792 },
        appliedScale: parsed.scaleMultiplier,
        scaleSource: "banner" as const,
        isSubtotal: false,
        isTotal: false,
        underlineKind: "none" as const,
        extractionConfidence: "EXACT" as const,
      };
    };
    const mkRow = (rowIndex: number, label: string, vals: Array<[number, string, string]>) => ({
      rowIndex,
      label,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      cells: vals.map(([ci, hdr, raw]) => ({ ...mkScaledCell(ci, label, hdr, raw, 1_000_000n), rowIndex })),
    });
    const pdf: PdfExtractionResult = {
      fileName: "gsib_pillar3.pdf",
      sha256Hex: "1".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      allNumericCells: [],
      warnings: [],
      tables: [
        {
          id: "T1",
          page: 1,
          title: "Capital Summary",
          bannerScale: 1_000_000n,
          bannerText: "($ in millions)",
          headers: ["FY2026"],
          rows: [
            mkRow(0, "CET1 Capital", [[0, "FY2026", "100,000"]]),
            mkRow(1, "Total RWA", [[0, "FY2026", "800,000"]]),
            mkRow(2, "CET1 Ratio", [[0, "FY2026", "12.50%"]]),
          ],
        },
      ],
      narrativeClaims: [
        {
          id: "N1",
          page: 1,
          label: "High-Quality Liquid Assets (HQLA)",
          contextSnippet: "HQLA stood at $250 billion",
          rawText: "$250 billion",
          parsed: parseFinancialNumber("$250B")!,
          bbox: { page: 1, x: 0, y: 0, w: 50, h: 10, pageWidth: 612, pageHeight: 792 },
        },
      ],
    };
    const rep = runBaselCapitalAudit({ pdfModel: pdf });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.cet1Capital).toBeCloseTo(100e9, -4); // $100B, NOT $100,000T!
    expect(rep.metrics.totalRwa).toBeCloseTo(800e9, -4); // $800B, NOT $800,000T!
    expect(rep.metrics.hqla).toBeCloseTo(250e9, -4); // $250B, NOT $250e18!
  });

  test("RT141-02: exportBaselCapitalAuditXlsx computes exact per-row Effective RWA & WA Risk Weight on mixed IRB + Standardized segments", async () => {
    const wbBytes = buildCleanXlsxBytes([
      {
        name: "Basel_Mixed_RWA",
        rows: [
          ["Basel III / IV Mixed IRB & Standardized Schedule ($ in millions)"],
          ["CET1 Capital", 100],
          ["Total RWA", 735],
          ["CET1 Ratio (%)", 13.61],
          ["Portfolio Segment", "Approach", "Exposure (EAD)", "Avg Risk Weight (%)", "Modeled RWA", "Standardized RWA", "Floor-Adjusted RWA"],
          ["Corporate IRB", "A-IRB", 1000, 40.0, 400, 600, 435],
          ["Sovereign Std", "Standardized", 500, 60.0, 300, 300, "—"],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(wbBytes, "mixed_rwa.xlsx");
    const rep = runBaselCapitalAudit({ xlsxModel: wb });
    expect(rep.segments.length).toBe(2);
    expect(rep.metrics.segmentTotalRwa).toBeCloseTo(735e6, -3);
    expect(rep.metrics.segmentWaRiskWeightPct).toBeCloseTo(49.0, 2);

    const expBytes = exportBaselCapitalAuditXlsx(rep);
    const parsedExp = await parseXlsxBytes(expBytes, "exp_mixed.xlsx");
    const sched = parsedExp.sheets[1]!;
    expect(sched.cells.get("H2")?.evaluatedValue).toBeCloseTo(435e6, -3);
    expect(sched.cells.get("H3")?.evaluatedValue).toBeCloseTo(300e6, -3);
    expect(sched.cells.get("H4")?.formula).toBe("=SUM(H2:H3)");
    expect(sched.cells.get("H4")?.evaluatedValue).toBeCloseTo(735e6, -3);
    expect(sched.cells.get("D4")?.formula).toBe("=IF(C4>0,H4/C4,0)");
    expect(Number(sched.cells.get("D4")?.evaluatedValue)).toBeCloseTo(0.49, 4);
  });

  test("RT141-03 + RT141-04 + RT141-05 + RT141-06: Dash skipping, suffixed text, year-like numbers, latest period column, positive Regulatory Adjustments, binding Output Floor roll-up & Tier1 ref attribution", async () => {
    const wbBytes = buildCleanXlsxBytes([
      {
        name: "Basel_MultiPeriod",
        rows: [
          ["Meridian Bank Multi-Period Capital ($ in millions)"],
          ["Metric", "FY2024", "FY2025", "FY2026"],
          ["Common Stockholders' Equity", 90000, 95000, 100000],
          ["Regulatory Adjustments", -1000, 1000, 2000], // Positive +$2B AOCI/CECL add-back -> CET1 = 102,000!
          ["CET1 Capital", 89000, 96000, 102000],
          ["Additional Tier 1 Capital", 8000, 9000, 10000],
          ["Tier 2 Capital", 1998, 2000, "2025"], // Year-like numeric text "2025" = $2,025M!
          ["Total Regulatory Capital", 98998, 107000, 114025], // Tier 1 derived from CET1+AT1 (refs must include cet1Capital & at1Capital!)
          ["Credit Risk RWA", 500000, 520000, 550000],
          ["Operational Risk RWA", 100000, 110000, 120000], // Sum = 670,000
          ["Standardized RWA", 900000, 950000, 1000000], // 72.5% Output Floor = 725,000 (BINDS over 670,000!)
          ["Total RWA", 652500, 688750, 725000], // Properly reports binding floor 725,000!
          ["CET1 Ratio (%)", 13.64, 13.94, 14.07],
          ["G-SIB Surcharge", "0.50%", "0.50%", "0.50%"], // Text "0.50%" must stay 0.50%, NOT 50%!
          ["Stress Capital Buffer (%)", 1.5, 1.5, 1.5], // With CCB 2.0%, must STILL apply 2.5% floor!
          ["Capital Conservation Buffer (%)", 2.0, 2.0, 2.0],
          ["CET1 MDA Headroom", "—", "—", "657 bps"], // Dash skipped, "657 bps" stays 657 bps!
        ],
      },
    ]);
    const wb = await parseXlsxBytes(wbBytes, "multiperiod.xlsx");
    const rep = runBaselCapitalAudit({ xlsxModel: wb });
    // Latest period FY2026 selected!
    expect(rep.metrics.cet1Capital).toBeCloseTo(102e9, -4);
    expect(rep.metrics.tier2Capital).toBeCloseTo(2025e6, -3);
    expect(rep.metrics.gsibSurchargePct).toBeCloseTo(0.5, 2);
    expect(rep.metrics.requiredCet1Pct).toBeCloseTo(7.5, 2); // 4.5% + max(1.5, 2.0, 2.5) + 0.5% = 7.5%!
    expect(rep.checks.find((c) => c.id === "BASEL-CET1-BRIDGE")?.status).toBe("PASS");
    const rwaRollup = rep.checks.find((c) => c.id === "BASEL-RWA-ROLLUP");
    expect(rwaRollup?.status).toBe("PASS");
    expect(rwaRollup?.expectedValue).toBeCloseTo(725e9, -4);
    expect(Math.abs(rwaRollup?.variance ?? 1)).toBeLessThan(1e-3);
    const totCapBridge = rep.checks.find((c) => c.id === "BASEL-TOTCAP-BRIDGE");
    expect(totCapBridge?.status).toBe("PASS");
    expect(totCapBridge?.refs.some((r) => r.address === "D5")).toBe(true); // cet1Capital ref included!
  });

  test("RT141-07 + RT141-08 + RT141-09 + RT141-13 + RT141-16: CRE/Corp false-positive rejection, [$CAD] currency, Total Return Swaps + 2 segment tables, MD escaping, dual-pane PDF fallback & NaN option guard", async () => {
    // 1. CRE model with ASF/RSF (square feet) + Total Capital must be REJECTED as INCOMPLETE!
    const creWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "CRE_Building",
          rows: [
            ["Commercial Office Tower Metrics"],
            ["RSF", 450000],
            ["ASF", 420000],
            ["Total Capital", 120000000],
            ["Total Capital Ratio", 65.0],
          ],
        },
      ]),
      "cre.xlsx",
    );
    expect(runBaselCapitalAudit({ xlsxModel: creWb }).overallStatus).toBe("INCOMPLETE");

    // 2. Dual-pane fallback: non-Basel XLSX + Basel PDF -> audits PDF cleanly!
    const baselPdf: PdfExtractionResult = {
      fileName: "cad_pillar3.pdf",
      sha256Hex: "2".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      allNumericCells: [],
      warnings: [],
      tables: [
        {
          id: "T1",
          page: 1,
          title: "NorthBank (CAD in millions)",
          bannerScale: 1_000_000n,
          bannerText: "(CAD in millions)",
          headers: ["Metric", "FY2026"],
          rows: [
            {
              rowIndex: 0,
              label: "CET1 Capital",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                {
                  id: "c1",
                  page: 1,
                  rowIndex: 0,
                  colIndex: 0,
                  rowLabel: "CET1 Capital",
                  colHeader: "FY2026",
                  rawText: "20,000",
                  parsed: parseFinancialNumber("20,000", { bannerScale: 1_000_000n })!,
                  bbox: { page: 1, x: 0, y: 0, w: 40, h: 10, pageWidth: 612, pageHeight: 792 },
                  appliedScale: 1_000_000n,
                  scaleSource: "banner",
                  isSubtotal: false,
                  isTotal: false,
                  underlineKind: "none",
                  extractionConfidence: "EXACT",
                },
              ],
            },
            {
              rowIndex: 1,
              label: "Total RWA",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                {
                  id: "c2",
                  page: 1,
                  rowIndex: 1,
                  colIndex: 0,
                  rowLabel: "Total RWA",
                  colHeader: "FY2026",
                  rawText: "150,000",
                  parsed: parseFinancialNumber("150,000", { bannerScale: 1_000_000n })!,
                  bbox: { page: 1, x: 0, y: 0, w: 40, h: 10, pageWidth: 612, pageHeight: 792 },
                  appliedScale: 1_000_000n,
                  scaleSource: "banner",
                  isSubtotal: false,
                  isTotal: false,
                  underlineKind: "none",
                  extractionConfidence: "EXACT",
                },
              ],
            },
          ],
        },
      ],
      narrativeClaims: [],
    };
    const fallbackRep = runBaselCapitalAudit({ xlsxModel: creWb, pdfModel: baselPdf }, { minCet1Pct: Number.NaN });
    expect(fallbackRep.sourceKind).toBe("pdf");
    expect(fallbackRep.metrics.currency).toBe("CAD");
    expect(fallbackRep.overallStatus).toBe("PASS");

    // 3. "Total Return Swaps" NOT truncated + 2 segment tables on same sheet + Markdown injection escaped!
    const multiSegWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Basel_Books",
          rows: [
            ["CET1 Capital", 400],
            ["Total RWA", 2000],
            ["Portfolio Segment", "Exposure (EAD)", "Avg Risk Weight (%)", "Modeled RWA"],
            ["Total Return Swaps", 1000, 50, 500],
            ["Total RWA", 1000, 50, 500],
            [],
            ["Book", "Exposure (EAD)", "Avg Risk Weight (%)", "Modeled RWA"],
            ["Pipe|Name`Inject", 3000, 50, 1500],
          ],
        },
      ]),
      "bad`file|name.xlsx",
    );
    const segRep = runBaselCapitalAudit({ xlsxModel: multiSegWb });
    expect(segRep.segments.map((s) => s.segmentName)).toEqual(["Total Return Swaps", "Pipe|Name`Inject"]);
    expect(segRep.overallStatus).toBe("PASS");
    const md = renderBaselCapitalMarkdown(segRep, { clientName: "Bank\nInject`Test" });
    expect(md).toContain("Pipe\\|Name'Inject");
    expect(md).not.toContain("Bank\nInject");
  });

  test("RT141-10 + RT141-11 + RT141-12 + RT141-14 + RT141-15: Strict formula guards on XLOOKUP_ADD, XMATCH_ADD, FORECAST.ETS_ADD, GAMMA.LN_ADD & SKEWP_ADD", () => {
    const grid = new Map<string, number | string | boolean | null>([
      ["A1", "Eng"],
      ["A2", "Sales"],
      ["B1", 100],
      ["B2", 200],
      ["C1", 1],
      ["C2", 2],
      ["C3", 3],
      ["C4", 4],
      ["D1", 10],
      ["D2", 20],
      ["D3", 30],
      ["D4", 40],
      ["E1", 5],
      ["F1", Number.POSITIVE_INFINITY],
    ]);
    const colLetter = (c: number) => String.fromCharCode(64 + c);
    const ctx: EvalContext = {
      currentSheet: "Sheet1",
      getCellValue: (_sheet, col, row) => ({ status: "OK", value: grid.get(`${colLetter(col)}${row}`) ?? null }),
      getSheetIndex: (s) => (s.toLowerCase() === "sheet1" ? 1 : undefined),
    };

    // RT141-10: XMATCH_ADD rejects boolean, fractional, lambda & multi-cell matrix modes
    expect(evaluateFormula('=XMATCH_ADD("Eng",A1:A2,TRUE)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=XMATCH_ADD("Eng",A1:A2,1.5)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=XMATCH_ADD("Eng",A1:A2,LAMBDA(x,x))', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=XMATCH_ADD("Eng",A1:A2,HSTACK(0,1))', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // RT141-11: XLOOKUP_ADD rejects lambda, multi-cell matrix & propagates matrixErrors on key/match/search
    expect(evaluateFormula("=XLOOKUP_ADD(LAMBDA(x,x),A1:A2,B1:B2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=XLOOKUP_ADD(HSTACK(1,1/0),A1:A2,B1:B2)", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula('=XLOOKUP_ADD("Eng",A1:A2,B1:B2,"Miss",LAMBDA(x,x))', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // RT141-12: FORECAST.ETS_ADD rejects lambda & propagates matrixErrors on scalar control args
    expect(evaluateFormula("=FORECAST.ETS_ADD(LAMBDA(x,x),D1:D4,C1:C4,0)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=FORECAST.ETS_ADD(5,D1:D4,C1:C4,LAMBDA(x,x))", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=FORECAST.ETS_ADD(HSTACK(5,1/0),D1:D4,C1:C4,0)", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });

    // RT141-14: GAMMA.LN_ADD accepts 1x1 range & propagates matrixErrors before rejecting matrix
    const gln1x1 = evaluateFormula("=GAMMA.LN_ADD(E1:E1)", ctx);
    expect(gln1x1.status).toBe("OK");
    expect(Math.abs(Number(gln1x1.value) - Math.log(24))).toBeLessThan(1e-9);
    expect(evaluateFormula("=GAMMA.LN_ADD(HSTACK(5,1/0))", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });

    // RT141-15: SKEWP_ADD propagates non-finite ±Infinity in range/ref args as #NUM!
    expect(evaluateFormula("=SKEWP_ADD(D1:D4,F1)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
  });
});
