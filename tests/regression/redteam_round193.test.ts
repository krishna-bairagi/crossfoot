import { describe, expect, test } from "bun:test";
import {
  auditDacCarbonRemoval,
  formatDacCarbonRemovalMarkdown,
  parseFinancialNumber,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportDacCarbonRemovalAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("Round 193 Red-Team Regression Lock (RT193-01..RT193-20)", () => {
  test("RT193-01..RT193-05 & RT193-12: LET shadowing, dynamic 3D ref, Circular INDIRECT, single-pass volatile IF/CHOOSE, __UNION__ & 1x1 range IF condition", () => {
    let randCalls = 0;
    const origRandom = Math.random;
    Math.random = () => {
      randCalls++;
      return 0.5;
    };
    try {
      const cells = new Map<string, number | string | boolean | null>([
        ["Data!A1", 10],
        ["Data!B1", 20],
        ["Data!A2", 30],
        ["Data!B2", 40],
        ["Data!Z99", null],
      ]);
      const defNames: Record<string, string> = {
        x: "Data!Z99",
        bad3d: "=S1:S2!A1",
        circInd: '=INDIRECT("circInd")',
        myUnion: "=(Data!A1:A2,Data!B1:B2)",
        volName: "=IF(RAND()>=0,42,Data!A1)",
      };
      const ctx: EvalContext = {
        currentSheet: "Data",
        currentCol: 1,
        currentRow: 1,
        getCellValue: (sh, col, row) => {
          const colL = String.fromCharCode(64 + col);
          const k = `${sh}!${colL}${row}`;
          return { status: "OK", value: cells.has(k) ? cells.get(k)! : null };
        },
        resolveDefinedName: (n) => defNames[n] ?? defNames[n.toLowerCase()],
      };

      // RT193-01: LET/LAMBDA local bindings MUST NOT be shadowed by workbook defined names or fail with #NAME?
      expect(evaluateFormula("=LET(p,TRUE,COM.MICROSOFT.ISLOGICAL(p))", ctx)).toEqual({ status: "OK", value: true });
      expect(evaluateFormula('=LET(p,"hi",COM.MICROSOFT.TYPE(p))', ctx)).toEqual({ status: "OK", value: 2 });
      expect(evaluateFormula("=LET(p,1/0,COM.MICROSOFT.ERROR.TYPE(p))", ctx)).toEqual({ status: "OK", value: 2 });
      expect(evaluateFormula('=LET(p,"hi",COM.MICROSOFT.ISNONTEXT(p))', ctx)).toEqual({ status: "OK", value: false });
      expect(evaluateFormula("=LET(p,Data!A1:B2,COM.MICROSOFT.COLUMNS(p))", ctx)).toEqual({ status: "OK", value: 2 });
      expect(evaluateFormula("=LET(p,Data!A1,COM.MICROSOFT.ROW(p))", ctx)).toEqual({ status: "OK", value: 1 });
      expect(evaluateFormula("=LET(p,Data!A1,COM.MICROSOFT.ISREF(p))", ctx)).toEqual({ status: "OK", value: true });
      expect(evaluateFormula('=LET(x,"hi",COM.MICROSOFT.TYPE(x))', ctx)).toEqual({ status: "OK", value: 2 });

      // RT193-02: Dynamic 3D ref via INDIRECT("bad3d") returns #VALUE! in ALL 5 COM.MICROSOFT.* info handlers!
      expect(evaluateFormula('=COM.MICROSOFT.ISREF(INDIRECT("bad3d"))', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
      expect(evaluateFormula('=COM.MICROSOFT.ISLOGICAL(INDIRECT("bad3d"))', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
      expect(evaluateFormula('=COM.MICROSOFT.ISNONTEXT(INDIRECT("bad3d"))', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
      expect(evaluateFormula('=COM.MICROSOFT.TYPE(INDIRECT("bad3d"))', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
      expect(evaluateFormula('=COM.MICROSOFT.ERROR.TYPE(INDIRECT("bad3d"))', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

      // RT193-03: Circular INDIRECT defined name preserves Circular error instead of being swallowed!
      for (const f of [
        '=COM.MICROSOFT.ISLOGICAL(INDIRECT("circInd"))',
        '=COM.MICROSOFT.ISREF(INDIRECT("circInd"))',
        '=COM.MICROSOFT.TYPE(INDIRECT("circInd"))',
        '=COM.MICROSOFT.ERROR.TYPE(INDIRECT("circInd"))',
      ]) {
        const r = evaluateFormula(f, ctx);
        expect(r.status).toBe("ERROR");
        expect(r.reason).toMatch(/^Circular/i);
      }

      // RT193-04: Volatile IF/CHOOSE/defined-name evaluates RAND() STRICTLY ONCE!
      for (const [f, exp] of [
        ["=COM.MICROSOFT.TYPE(IF(RAND()>=0,42,Data!A1))", 1],
        ["=COM.MICROSOFT.ISLOGICAL(IF(RAND()>=0,TRUE,Data!A1))", true],
        ["=COM.MICROSOFT.ERROR.TYPE(IF(RAND()>=0,1/0,Data!A1))", 2],
        ["=COM.MICROSOFT.TYPE(volName)", 1],
        ["=COM.MICROSOFT.TYPE(CHOOSE(INT(RAND())+1,42,Data!A1))", 1],
      ] as const) {
        randCalls = 0;
        const r = evaluateFormula(f, ctx);
        expect(r).toEqual({ status: "OK", value: exp });
        expect(randCalls).toBe(1);
      }

      // RT193-05: __UNION__ works inside defined names and IF/CHOOSE for AREAS & ISREF!
      expect(evaluateFormula("=COM.MICROSOFT.AREAS(myUnion)", ctx)).toEqual({ status: "OK", value: 2 });
      expect(evaluateFormula("=COM.MICROSOFT.ISREF(myUnion)", ctx)).toEqual({ status: "OK", value: true });
      expect(evaluateFormula("=COM.MICROSOFT.AREAS(IF(TRUE,(Data!A1:A2,Data!B1:B2),Data!A1))", ctx)).toEqual({ status: "OK", value: 2 });
      expect(evaluateFormula("=COM.MICROSOFT.ISREF(IF(TRUE,(Data!A1:A2,Data!B1:B2),Data!A1))", ctx)).toEqual({ status: "OK", value: true });

      // RT193-12: 1×1 range condition inside IF in resolveComRefNodeStrict works cleanly!
      expect(evaluateFormula("=COM.MICROSOFT.ISREF(IF(Data!A1:A1,Data!A1,Data!B1))", ctx)).toEqual({ status: "OK", value: true });
    } finally {
      Math.random = origRandom;
    }
  });

  test("RT193-06, RT193-07, RT193-08 & RT193-16: Label regexes, sub-1.5% string pct, negated §45Q & ($M) scale banner", async () => {
    // RT193-08: "Excludes §45Q" returns INCOMPLETE
    const negWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Summary",
          rows: [
            ["Project Scope: Excludes §45Q and carbon capture", "FY2026"],
            ["Total Project CapEx", 500_000_000],
          ],
        },
      ]),
      "negated_45q.xlsx",
    );
    expect(auditDacCarbonRemoval(negWb).overallStatus).toBe("INCOMPLETE");

    // RT193-06 + RT193-07 + RT193-16: ($M) banner, Parasitic Emissions (%) = "0.8%", Contracted (%) = "85%", CDR ($/t), §45Q ($/t), Sorbent Inventory ignored, Total DAC Plant CapEx
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "DAC_Model",
          rows: [
            ["Direct Air Capture (DAC) Hub", "Amounts ($M)"],
            ["Pathway", "EPA Class VI Geological Sequestration"],
            ["Nameplate DAC Capture Capacity (tCO2/yr)", 500_000],
            ["Gross CO2 Captured (tCO2/yr)", 450_000],
            ["Parasitic Emissions (%)", "0.8%"],
            ["Contracted (%)", "85%"],
            ["CDR ($/t)", 500],
            ["§45Q ($/t)", 180],
            ["§6418 Transfer Discount (%)", "0.8%"],
            ["Sorbent Inventory", 1_200_000],
            ["Total DAC Plant CapEx", 900],
          ],
        },
      ]),
      "rt193_labels.xlsx",
    );
    const rep = auditDacCarbonRemoval(wb);
    expect(rep.metrics.parasiticSharePct).toBeCloseTo(0.8, 4);
    expect(rep.metrics.contractedOfftakePct).toBeCloseTo(85, 4);
    expect(rep.metrics.blendedCdrPricePerTon).toBe(500);
    expect(rep.metrics.claimed45qCreditPerTon).toBe(180);
    expect(rep.metrics.transferDiscountPct).toBeCloseTo(0.8, 4);
    expect(rep.metrics.annualSorbentAndOmExpense).toBeUndefined();
    expect(rep.metrics.totalProjectCapex).toBe(900_000_000);
  });

  test("RT193-09, RT193-10, RT193-13, RT193-14, RT193-15, RT193-17 & RT193-20: Revenue tie without gross 45Q, #GETTING_DATA/DAC-NEG, deduped buyer tables, side-by-side KPIs, Class A guard, Unrated label, non-USD headers & UNKNOWN pathway", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "DAC_Summary",
          rows: [
            ["Direct Air Capture (DAC) Project", "FY2026 (USD)"],
            ["Nameplate DAC Capture Capacity (tCO2/yr)", 500_000, "Plant Utilization (%)", 0.9],
            ["Gross CO2 Captured (tCO2/yr)", 450_000],
            ["Claimed §45Q Credit Rate ($/tCO2)", 180], // UNKNOWN pathway -> WATCH (RT193-20)!
            ["Annual CDR Offtake Revenue ($)", 200_000_000],
            ["Net §45Q Proceeds ($)", 70_000_000],
            ["Total Annual Revenue ($)", 999_000_000], // Mismatch caught even without gross annual45qRevenue (RT193-09)!
            ["Annual Energy Expense ($)", -10_000_000], // Caught by DAC-NEG (RT193-10)!
            ["Sponsor Equity ($)", -50_000_000],
            ["§6418 Transfer Discount (%)", -10],
            ["Live Feed Cell", "#GETTING_DATA"], // Caught by DAC-ERR (RT193-10)!
          ],
        },
        {
          name: "Buyers_Overview",
          rows: [
            ["Corporate Buyer", "Rating", "Contracted tCO2/yr", "Share (%)"],
            ["Alpha Corp", "Class A", 100_000, 0.5], // Class A MUST NOT be treated as IG "A" (RT193-14)!
            ["Beta Corp", "Unrated", 100_000, 0.5],
          ],
        },
        {
          name: "Buyers_Detail",
          rows: [
            ["Corporate Buyer", "Rating", "Contracted tCO2/yr", "CDR Price ($/t)", "Share (%)"],
            ["Alpha Corp", "Class A", 100_000, 500, 0.5],
            ["Beta Corp", "Unrated", 100_000, 500, 0.5],
          ],
        },
      ]),
      "rt193_multi.xlsx",
    );
    const rep = auditDacCarbonRemoval(wb);
    expect(rep.metrics.utilizationPct).toBeCloseTo(90, 2); // Side-by-side KPI captured (RT193-13)!
    expect(rep.offtakers.length).toBe(2); // Not double-counted across sheets (RT193-13)!
    expect(rep.offtakers[0]!.creditRating).toBeUndefined(); // "Class A" rejected (RT193-14)!
    expect(rep.offtakers[0]!.isInvestmentGrade).toBeUndefined();
    const byId = new Map(rep.checks.map((c) => [c.id, c]));
    expect(byId.get("DAC-ERR")?.status).toBe("FAIL");
    expect(byId.get("DAC-NEG")?.status).toBe("FAIL");
    expect(byId.get("DAC-02A")?.status).toBe("WATCH"); // RT193-20!
    expect(byId.get("DAC-02B")?.status).toBe("FAIL"); // RT193-09!

    // RT193-15 & RT193-17: Unrated rendered as "Unrated" (never "No") & JPY headers/rounding
    const jpyRep = { ...rep, currency: "JPY" };
    const md = formatDacCarbonRemovalMarkdown(jpyRep);
    expect(md).toContain("| Unrated |");
    expect(md).toContain("CDR Price (JPY/t)");
    const xBytes = exportDacCarbonRemovalAuditXlsx(jpyRep);
    const parsedX = await parseXlsxBytes(xBytes, "jpy_dac.xlsx");
    expect(parsedX.sheets[1]!.cells.get("D2")?.cachedValue).toBe("Unrated");
    expect(String(parsedX.sheets[1]!.cells.get("F1")?.cachedValue)).toContain("JPY/t");
  });

  test("RT193-11: PDF buyer table aligns 0-based numeric cells correctly when headers[0] is Buyer column", () => {
    const mkCell = (colIndex: number, colHeader: string, rawText: string) => ({
      id: `c-${colIndex}-${rawText}`,
      page: 1,
      rowIndex: 0,
      colIndex,
      rowLabel: "Microsoft Corp",
      colHeader,
      rawText,
      parsed: parseFinancialNumber(rawText)!,
      bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
      appliedScale: 1n,
      scaleSource: "none" as const,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      extractionConfidence: "EXACT" as const,
    });
    const pdf: PdfExtractionResult = {
      fileName: "dac_deck.pdf",
      sha256Hex: "abc",
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [
        {
          id: "t1",
          page: 1,
          title: "Direct Air Capture (DAC) §45Q Corporate CDR Offtaker Schedule",
          bannerScale: 1n,
          headers: ["Corporate Buyer", "Contracted tCO2/yr", "CDR Price ($/t)", "Share (%)"],
          rows: [
            {
              rowIndex: 0,
              label: "Microsoft Corp",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mkCell(0, "Contracted tCO2/yr", "200,000"),
                mkCell(1, "CDR Price ($/t)", "$500"),
                mkCell(2, "Share (%)", "50%"),
              ],
            },
            {
              rowIndex: 1,
              label: "Alphabet Inc.",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mkCell(0, "Contracted tCO2/yr", "200,000"),
                mkCell(1, "CDR Price ($/t)", "$520"),
                mkCell(2, "Share (%)", "50%"),
              ],
            },
          ],
        },
      ],
      narrativeClaims: [],
      allNumericCells: [],
      warnings: [],
    };
    const rep = auditDacCarbonRemoval(pdf);
    expect(rep.offtakers.length).toBe(2);
    expect(rep.offtakers[0]!.contractedTpy).toBe(200_000);
    expect(rep.offtakers[0]!.pricePerTon).toBe(500);
    expect(rep.offtakers[0]!.sharePct).toBeCloseTo(50, 2);
  });
});
