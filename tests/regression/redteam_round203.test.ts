import { describe, expect, test } from "bun:test";
import {
  parseFinancialNumber,
  runMarinePortTerminalAuditFromPdf,
  runMarinePortTerminalAuditFromXlsx,
  type PdfExtractionResult,
  type PdfNumericCell,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("Red-Team Round 203 — Crossfoot v21.6.0 Marine-Port (#91) & 2,260-Fn COM.MICROSOFT.* Parity Regression Lock", () => {
  test("RT203-01, RT203-02, RT203-03 & RT203-12: Single-pass non-ref/IF/CHOOSE/INDEX/defined-name, 3D ref #VALUE!, union #VALUE! & MULT completion=0 #NUM!", () => {
    const mkCtx = () => {
      const reads: Record<string, number> = {};
      const defCounts: Record<string, number> = {};
      const vals: Record<string, number | string | boolean | null> = {
        "Sheet1!A1": 100, "Sheet1!A2": 120, "Sheet1!A3": 140, "Sheet1!A4": 160,
        "Sheet1!B1": 1, "Sheet1!B2": 2, "Sheet1!B3": 3, "Sheet1!B4": 4,
        "Sheet1!C1": 1,
        "Sheet1!M1": 200, "Sheet1!M2": 220, "Sheet1!M3": 240, "Sheet1!M4": 260,
      };
      const ctx: EvalContext = {
        currentSheet: "Sheet1",
        getSheetIndex: (sh) => (sh === "Sheet1" ? 1 : sh === "Sheet2" ? 2 : undefined),
        getCellValue: (sh, col, row) => {
          const key = `${sh}!${String.fromCharCode(64 + col)}${row}`;
          reads[key] = (reads[key] ?? 0) + 1;
          return { status: "OK", value: vals[key] ?? null };
        },
        resolveDefinedName: (name) => {
          const k = name.toUpperCase();
          defCounts[k] = (defCounts[k] ?? 0) + 1;
          if (k === "VMAT") return "VSTACK(10,20,30,40)";
          if (k === "BAD3D") return "SUM(Sheet1:Sheet2!A1)";
          return undefined;
        },
      };
      return { ctx, reads, defCounts };
    };

    // RT203-01: Single-pass IF / CHOOSE / INDEX(non_ref) / defined-name VMAT
    const c1 = mkCtx();
    expect(evaluateFormula('=COM.MICROSOFT.FORECAST.ETS(5,IF(INDIRECT("Sheet1!C1"),VSTACK(10,20,30,40),VSTACK(1,2,3,4)),Sheet1!B1:B4,0)', c1.ctx).status).toBe("OK");
    expect(c1.reads["Sheet1!C1"]).toBe(1);

    const c2 = mkCtx();
    expect(evaluateFormula("=COM.MICROSOFT.FORECAST.ETS(5,CHOOSE(Sheet1!C1,VSTACK(10,20,30,40),VSTACK(1,2,3,4)),Sheet1!B1:B4,0)", c2.ctx).status).toBe("OK");
    expect(c2.reads["Sheet1!C1"]).toBe(1);

    const c3 = mkCtx();
    expect(evaluateFormula("=COM.MICROSOFT.FORECAST.ETS(5,INDEX(VSTACK(Sheet1!A1,20,30,40),0,1),Sheet1!B1:B4,0)", c3.ctx).status).toBe("OK");
    expect(c3.reads["Sheet1!A1"]).toBe(1);

    const c4 = mkCtx();
    expect(evaluateFormula("=COM.MICROSOFT.FORECAST.ETS(5,VMAT,Sheet1!B1:B4,0)", c4.ctx).status).toBe("OK");
    expect(c4.defCounts["VMAT"]).toBe(1);

    // RT203-02: 3D refs return #VALUE! (NOT UNSUPPORTED!) across FORECAST.ETS*, RAWSUBTRACT, ROUNDSIG, REGEX
    const c5 = mkCtx();
    expect(evaluateFormula("=COM.MICROSOFT.FORECAST.ETS(SUM(Sheet1:Sheet2!A1),Sheet1!A1:A4,Sheet1!B1:B4,0)", c5.ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.FORECAST.ETS.ADD(BAD3D,Sheet1!A1:A4,Sheet1!B1:B4,0)", c5.ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.RAWSUBTRACT(Sheet1:Sheet2!A1,1)", c5.ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.ROUNDSIG(Sheet1:Sheet2!A1,2)", c5.ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=COM.MICROSOFT.REGEX(Sheet1:Sheet2!A1,"1")', c5.ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // RT203-03: Multi-area union returns #VALUE! (NOT UNSUPPORTED __UNION__!)
    expect(evaluateFormula("=COM.MICROSOFT.FORECAST.ETS.ADD(5,(Sheet1!A1:A4,Sheet1!M1:M4),Sheet1!B1:B4,0)", c5.ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // RT203-12: Multiplicative ETS with completion=0 zero-fill returns #NUM! even when seasonality=0
    expect(evaluateFormula('=COM.MICROSOFT.FORECAST.ETS.MULT(5,VSTACK(10,"",30,40),VSTACK(1,2,3,4),0,0)', c5.ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });

    // RT203-13: Seasonal non-zero PI/stat, MULT seasonal prediction & REGEX capture+replace+"g"
    const sVals = "VSTACK(100,200,110,220,120,240,130,260)";
    const sTime = "VSTACK(1,2,3,4,5,6,7,8)";
    const seasRes = evaluateFormula(`=COM.MICROSOFT.FORECAST.ETS.SEASONALITY(${sVals},${sTime})`, c5.ctx);
    expect(seasRes.status).toBe("OK");
    expect(Number(seasRes.value)).toBe(2);
    const multRes = evaluateFormula(`=COM.MICROSOFT.FORECAST.ETS.MULT(9,${sVals},${sTime},2)`, c5.ctx);
    expect(multRes.status).toBe("OK");
    expect(Number(multRes.value)).toBeGreaterThan(100);
    const piRes = evaluateFormula(`=COM.MICROSOFT.FORECAST.ETS.PI.ADD(9,VSTACK(100,205,112,218,125,244,131,265),${sTime},0.95,2)`, c5.ctx);
    expect(piRes.status).toBe("OK");
    expect(Number(piRes.value)).toBeGreaterThan(0);
    const statPer = evaluateFormula(`=COM.MICROSOFT.FORECAST.ETS.STAT.ADD(${sVals},${sTime},9,2)`, c5.ctx);
    expect(statPer).toEqual({ status: "OK", value: 2 });
    expect(evaluateFormula('=COM.MICROSOFT.REGEX("TEU-2026-PORT-2026","(20\\d\\d)","FY$1","g")', c5.ctx)).toEqual({ status: "OK", value: "TEU-FY2026-PORT-FY2026" });
  });

  test("RT203-04 & RT203-05: Liner subsidiary parent grouping merges Maersk/MSC/COSCO/ONE/Evergreen; 'Carrier A' never parsed as IG rating A", async () => {
    const wbMaersk = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Port_Concentration",
          rows: [
            ["Rotterdam Container Terminal Concession (USD)", "FY 2026"],
            ["Design Annual Container Capacity", 3000000],
            ["Annual Container Throughput", 2400000],
            ["Gross Quay Crane Productivity", 34],
            ["Total Terminal Revenue", 500000000],
            ["Total OpEx", 240000000],
            ["Project EBITDA", 260000000],
            ["Shipping Line", "Credit Rating", "Contracted TEU", "Annual Revenue", "Share (%)"],
            ["Maersk Line Europe", "BBB+", 816000, 170000000, 0.34],
            ["Maersk Gemini Alliance", "BBB+", 816000, 170000000, 0.34],
            ["Maersk Asia Pacific", "BBB+", 768000, 160000000, 0.32],
          ],
        },
      ]),
      "maersk_conc.xlsx",
    );
    const repM = runMarinePortTerminalAuditFromXlsx(wbMaersk);
    expect(repM.liners.every((l) => l.linerGroup === "maersk")).toBe(true);
    expect(repM.metrics.maxLinerSharePct).toBeCloseTo(100, 1);
    expect(repM.checks.find((c) => c.id === "PRT-07")?.status).toBe("FAIL");

    // Carrier A with blank rating cell must NOT become IG rating "A"
    const wbCarrierA = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Port_CarrierA",
          rows: [
            ["Container Port Concession (USD)", "FY 2026"],
            ["Design Annual Container Capacity", 2000000],
            ["Annual Container Throughput", 1600000],
            ["Total Terminal Revenue", 300000000],
            ["Total OpEx", 140000000],
            ["Project EBITDA", 160000000],
            ["Shipping Line", "Credit Rating", "Contracted TEU", "Annual Revenue", "Share (%)"],
            ["Carrier A", "", 800000, 150000000, 0.50],
            ["MSC Terminal Investment", "BB+", 800000, 150000000, 0.50],
          ],
        },
      ]),
      "carrier_a.xlsx",
    );
    const repA = runMarinePortTerminalAuditFromXlsx(wbCarrierA);
    expect(repA.liners[0]?.creditRating).toBeUndefined();
    expect(repA.liners[0]?.isInvestmentGrade).toBeUndefined();
    expect(repA.metrics.igLinerSharePct).toBeCloseTo(0, 1);
    expect(repA.checks.find((c) => c.id === "PRT-07")?.status).toBe("FAIL");
  });

  test("RT203-06: Inland intermodal rail, trucking yard & zero-crane freight depot workbooks return INCOMPLETE (never false-positive PASS)", async () => {
    const cases = [
      {
        name: "Inland_Rail",
        rows: [
          ["Inland Intermodal Terminal Model (USD)", "FY 2026"],
          ["Design Capacity", 500000],
          ["Annual Throughput", 400000],
          ["Terminal Utilization", 0.8],
          ["Total Revenue", 120000000],
          ["Total OpEx", 60000000],
          ["EBITDA", 60000000],
          ["Total CapEx", 400000000],
          ["Senior Debt", 200000000],
        ],
      },
      {
        name: "Trucking_Yard",
        rows: [
          ["Inland Trucking Yard (USD)", "FY 2026"],
          ["Lift Revenue", 40000000],
          ["Box Handling Revenue", 60000000],
          ["Total Revenue", 100000000],
          ["Terminal Labor Cost", 30000000],
          ["Equipment Cost", 15000000],
          ["Total OpEx", 45000000],
          ["EBITDA", 55000000],
        ],
      },
      {
        name: "Freight_Depot",
        rows: [
          ["Inland Freight Depot (USD)", "FY 2026"],
          ["Quay Crane Count", 0],
          ["Total Revenue", 80000000],
          ["Total OpEx", 35000000],
          ["EBITDA", 45000000],
        ],
      },
    ];
    for (const c of cases) {
      const wb = await parseXlsxBytes(buildCleanXlsxBytes([c]), `${c.name}.xlsx`);
      const rep = runMarinePortTerminalAuditFromXlsx(wb);
      expect(rep.overallStatus).toBe("INCOMPLETE");
      expect(rep.checks.length).toBe(0);
    }
  });

  test("RT203-07, RT203-09, RT203-10, RT203-11 & RT203-14: Scoped TEU×Rev/TEU tie, (kr 500)/-₹(500), unparenthesized ft, zero cranes/quay FAIL & decimal share column consistency", async () => {
    // RT203-07: "Total Revenue per TEU" mismatch vs Total Terminal Revenue MUST FAIL even if it matches Handling Revenue!
    const wbScope = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Port_Scope",
          rows: [
            ["Container Port Concession (USD)", "FY 2026"],
            ["Design Annual Container Capacity", 2500000],
            ["Annual Container Throughput", 2000000],
            ["Total Revenue per TEU", 150],
            ["Container Handling Revenue", 300000000],
            ["Total Terminal Revenue", 999000000],
            ["STS Quay Cranes Installed", 0],
            ["Quay Wall Length ft", 0],
            ["Berth Draft Depth ft", 52.5],
            ["Shipping Line", "Credit Rating", "Contracted TEU", "Annual Revenue", "Share (%)"],
            ["Maersk Line", "BBB+", 2000000, 300000000, 1.1],
            ["ZIM Shipping", "B", 0, 0, -0.1],
          ],
        },
      ]),
      "port_scope.xlsx",
    );
    const repS = runMarinePortTerminalAuditFromXlsx(wbScope);
    expect(repS.checks.find((c) => c.id === "PRT-02")?.status).toBe("FAIL");
    expect(repS.checks.find((c) => c.id === "PRT-01")?.status).toBe("FAIL");
    expect(repS.metrics.berthDraftMeters).toBeCloseTo(52.5 * 0.3048, 2);
    // RT203-14: Unformatted decimal liner shares 1.1 and -0.1 scale consistently to 110% and -10%
    expect(repS.liners[0]?.sharePct).toBeCloseTo(110, 1);
    expect(repS.liners[1]?.sharePct).toBeCloseTo(-10, 1);

    // RT203-09: "(kr 500)" & "-₹ (500)" parse instead of silently dropping to undefined
    const wbNegCcy = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Port_Ccy",
          rows: [
            ["Nordic Container Port Concession", "FY 2026"],
            ["Design Annual Container Capacity", 1000000],
            ["Annual Container Throughput", 800000],
            ["Project EBITDA", "(kr 500)"],
            ["CFADS", "-₹ (500)"],
          ],
        },
      ]),
      "port_ccy.xlsx",
    );
    const repC = runMarinePortTerminalAuditFromXlsx(wbNegCcy);
    expect(repC.metrics.ebitda).toBe(-500);
    expect(repC.metrics.cfads).toBe(-500);
  });

  test("RT203-08: PDF bannerScale=1n falls back to banner '(AED M)' and PDF liner revenue uses column header '($M)' scale", () => {
    const mk = (rowIndex: number, colIndex: number, rowLabel: string, colHeader: string, rawText: string): PdfNumericCell => ({
      id: `p-${rowIndex}-${colIndex}`,
      page: 1,
      rowIndex,
      colIndex,
      rowLabel,
      colHeader,
      rawText,
      parsed: parseFinancialNumber(rawText)!,
      bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
      appliedScale: 1n,
      scaleSource: "none",
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none",
      extractionConfidence: "EXACT",
    });

    const pdf: PdfExtractionResult = {
      fileName: "jebel_ali_port.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      narrativeClaims: [],
      allNumericCells: [],
      warnings: [],
      tables: [
        {
          id: "t1",
          page: 1,
          title: "DP World Jebel Ali Container Port Financial Summary (AED M)",
          bannerScale: 1n,
          headers: ["Metric", "FY 2026"],
          rows: [
            { rowIndex: 0, label: "Design Annual Container Capacity (M TEU)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(0, 1, "Design Annual Container Capacity (M TEU)", "FY 2026", "5.0")] },
            { rowIndex: 1, label: "Annual Container Throughput (M TEU)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(1, 1, "Annual Container Throughput (M TEU)", "FY 2026", "4.0")] },
            { rowIndex: 2, label: "Total Terminal Revenue", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(2, 1, "Total Terminal Revenue", "FY 2026", "500")] },
            { rowIndex: 3, label: "Total OpEx", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(3, 1, "Total OpEx", "FY 2026", "220")] },
            { rowIndex: 4, label: "Project EBITDA", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(4, 1, "Project EBITDA", "FY 2026", "280")] },
          ],
        },
        {
          id: "t2",
          page: 1,
          title: "Anchor Shipping-Line Schedule",
          bannerScale: 1n,
          headers: ["Shipping Line", "Annual Revenue ($M)", "Share (%)"],
          rows: [
            {
              rowIndex: 0,
              label: "MSC Mediterranean Shipping (BBB)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mk(0, 1, "MSC Mediterranean Shipping (BBB)", "Annual Revenue ($M)", "250"),
                mk(0, 2, "MSC Mediterranean Shipping (BBB)", "Share (%)", "50%"),
              ],
            },
            {
              rowIndex: 1,
              label: "Maersk Line (BBB+)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mk(1, 1, "Maersk Line (BBB+)", "Annual Revenue ($M)", "250"),
                mk(1, 2, "Maersk Line (BBB+)", "Share (%)", "50%"),
              ],
            },
          ],
        },
      ],
    };

    const rep = runMarinePortTerminalAuditFromPdf(pdf);
    expect(rep.currency).toBe("AED");
    expect(rep.metrics.totalRevenue).toBe(500_000_000);
    expect(rep.metrics.ebitda).toBe(280_000_000);
    expect(rep.liners[0]?.annualRevenue).toBe(250_000_000);
  });
});
