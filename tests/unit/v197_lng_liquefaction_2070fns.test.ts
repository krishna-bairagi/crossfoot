import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  detectRowScaleOverride,
  parseFinancialNumber,
  renderLngLiquefactionMarkdown,
  runLngLiquefactionAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportLngLiquefactionAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v19.7.0 — 72nd Enterprise Super-Engine (LNG-Liquefaction, FSRU & Energy-Export Terminal) + 2,070 Canonical Functions", () => {
  test("1. Clean Institutional Gulf Coast LNG Liquefaction Terminal (Sabine Pass / Port Arthur style) achieves 100/100 (A+) PASS & 2-tab live-formula .xlsx export", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);

    const bytes = buildCleanXlsxBytes([
      {
        name: "LNG_Terminal_Model",
        rows: [
          ["Gulf Coast Liquefaction Terminal Phase 1 ($M)", "FY2029"],
          ["Liquefaction Trains", 2],
          ["Nameplate Liquefaction Capacity (MTPA)", 13.5],
          ["Plant Availability (%)", 94.0],
          ["Annual LNG Export Volume (MTPA)", { formula: "=B3*B4/100", cachedValue: 12.69 }],
          ["EPC LSTK CapEx ($M)", 10_500.0],
          ["Pipeline & Marine Jetty CapEx ($M)", 2_100.0],
          ["Owner's Cost & IDC ($M)", 2_925.0],
          ["Total Project CapEx ($M)", { formula: "=SUM(B6:B8)", cachedValue: 15_525.0 }],
          ["Unit Liquefaction CapEx ($/tpa)", 1150], // $15,525M / 13.5M = $1,150/tpa exact!
          ["Senior Project Debt ($M)", 10_200.0],
          ["Sponsor Equity ($M)", 4_525.0],
          ["Pre-Completion Commissioning Cash ($M)", 800.0],
          ["Total Funding Sources ($M)", { formula: "=SUM(B11:B13)", cachedValue: 15_525.0 }],
          ["Contracted Long-Term SPA Volume (MTPA)", 11.5], // 85.19% of 13.5 MTPA!
          ["Fixed Liquefaction Fee ($/MMBtu)", 2.75],
          ["Annual Fixed Liquefaction Toll Revenue ($M)", 1_635.01], // 11.5 * 51.7 * 2.75 = $1,635.0125M!
          ["Annual O&M Expense ($M)", 315.01],
          ["Project CFADS ($M)", { formula: "=B17-B18", cachedValue: 1_320.0 }],
          ["Contracted SPA Coverage (%)", 85.19],
          ["SPA Contract WALT (Years)", 19.5],
          ["Investment-Grade Offtaker Share (%)", 87.0],
          ["Annual Debt Service ($M)", 800.0],
          ["Project DSCR (x)", { formula: "=B19/B23", cachedValue: 1.65 }],
          ["Project LLCR (x)", 1.95],
        ],
      },
      {
        name: "SPA_Buyers",
        rows: [
          ["SPA Buyer", "Buyer Group", "Credit Rating", "Contracted MTPA", "Annual Toll Revenue ($M)", "Allocation Share (%)", "SPA Term (Yrs)"],
          ["Shell NA LNG", "Shell", "AA-", 3.5, 497.61, 25.9, 20.0],
          ["TotalEnergies Gas & Power", "TotalEnergies", "AA-", 3.0, 426.53, 22.2, 20.0],
          ["JERA Global Markets", "JERA", "A-", 2.5, 355.44, 18.5, 19.0],
          ["ConocoPhillips", "ConocoPhillips", "A", 2.5, 355.44, 18.5, 19.0],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "gulf_coast_lng_2029.xlsx");
    const report = runLngLiquefactionAudit(wb);

    expect(report.overallStatus).toBe("PASS");
    expect(report.failCount).toBe(0);
    expect(report.warningCount).toBe(0);
    expect(report.metrics.lngScore).toBe(100);
    expect(report.metrics.lngGrade).toBe("A+");
    expect(report.metrics.nameplateCapacityMtpa).toBeCloseTo(13.5, 2);
    expect(report.metrics.unitCapexPerTpa).toBeCloseTo(1150, 0);
    expect(report.metrics.projectDscrX).toBeCloseTo(1.65, 2);
    expect(report.metrics.buyerCount).toBe(4);
    expect(report.metrics.maxBuyerSharePct).toBeCloseTo(25.9, 1);

    const md = renderLngLiquefactionMarkdown(report);
    expect(md).toContain("100/100 (A+)");
    expect(md).toContain("Shell NA LNG");

    const expBytes = exportLngLiquefactionAuditXlsx(report);
    const expWb = await parseXlsxBytes(expBytes, "lng_audit.xlsx");
    expect(expWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_LNG_Audit", "_Crossfoot_LNG_SPAs"]);
    const auditSheet = expWb.sheets[0]!;
    expect(auditSheet.cells.get("B10")!.evaluatedValue).toBe(report.checks.length);
    expect(auditSheet.cells.get("B14")!.evaluatedValue).toBe("PASS");
    const spaSheet = expWb.sheets[1]!;
    expect(spaSheet.cells.get("D6")!.formula).toBe("=SUM(D2:D5)");
    expect(spaSheet.cells.get("D6")!.evaluatedValue).toBeCloseTo(11.5, 2);
  });

  test("2. Distressed LNG Terminal catches Availability < 80%, CapEx > $1,850/tpa Overrun, Unfunded Shortfall, Fixed Toll Break, Merchant SPA < 65%, Short WALT, Sub-IG Buyers, DSCR < 1.15x, Buyer Concentration > 50% & #REF!", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Distressed_LNG",
        rows: [
          ["Overbudget LNG Export Terminal ($M)", "FY2029"],
          ["Nameplate Liquefaction Capacity (MTPA)", 10.0],
          ["Plant Availability (%)", 72.0], // < 80% FAIL!
          ["Annual LNG Export Volume (MTPA)", 9.5], // Break: 10*0.72=7.2 vs 9.5 FAIL!
          ["Total Project CapEx ($M)", 21_000.0], // $2,100/tpa > $1,850/tpa FAIL!
          ["Total Funding Sources ($M)", 18_000.0], // $3B unfunded FAIL!
          ["Contracted Long-Term SPA Volume (MTPA)", 5.5], // 55% < 65% FAIL!
          ["Fixed Liquefaction Fee ($/MMBtu)", 2.25],
          ["Annual Fixed Liquefaction Toll Revenue ($M)", 950.0], // Break: 5.5*51.7*2.25 = $639.79M vs $950M FAIL!
          ["Annual O&M Expense ($M)", 250.0],
          ["Project CFADS ($M)", 700.0],
          ["SPA Contract WALT (Years)", 7.5], // < 10.0 FAIL!
          ["Investment-Grade Offtaker Share (%)", 40.0], // < 55% FAIL!
          ["Annual Debt Service ($M)", 650.0],
          ["Project DSCR (x)", 1.08], // < 1.15x FAIL!
          ["Project LLCR (x)", 1.12], // < 1.20x FAIL!
          ["Broken Formula", { formula: "=A1+#REF!" }],
        ],
      },
      {
        name: "Buyers",
        rows: [
          ["SPA Buyer", "Contracted MTPA", "Allocation Share (%)"],
          ["Concentrated Trader", 12.0, 62.0], // Over-allocation > 10.8 MTPA AND > 50% concentration FAIL!
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "distressed_lng.xlsx");
    const rep = runLngLiquefactionAudit(wb);
    expect(rep.overallStatus).toBe("FAIL");
    const failIds = new Set(rep.checks.filter((c) => c.status === "FAIL").map((c) => c.id));
    expect(failIds.has("LNG-ERR")).toBe(true);
    expect(failIds.has("LNG-01A")).toBe(true);
    expect(failIds.has("LNG-01B")).toBe(true);
    expect(failIds.has("LNG-02B")).toBe(true);
    expect(failIds.has("LNG-02C")).toBe(true);
    expect(failIds.has("LNG-03A")).toBe(true);
    expect(failIds.has("LNG-04")).toBe(true);
    expect(failIds.has("LNG-04B")).toBe(true);
    expect(failIds.has("LNG-04C")).toBe(true);
    expect(failIds.has("LNG-05")).toBe(true);
    expect(failIds.has("LNG-05B")).toBe(true);
    expect(failIds.has("LNG-06A")).toBe(true);
    expect(failIds.has("LNG-06B")).toBe(true);
  });

  test("3. PDF FSRU Offering-Circular Extraction, detectRowScaleOverride exemptions & Non-LNG False-Positive Rejection", async () => {
    expect(detectRowScaleOverride("Nameplate Liquefaction Capacity (MTPA)")).toBe(1n);
    expect(detectRowScaleOverride("Plant Availability (%)")).toBe(1n);
    expect(detectRowScaleOverride("Unit Liquefaction CapEx ($/tpa)")).toBe(1n);
    expect(detectRowScaleOverride("Fixed Liquefaction Fee ($/MMBtu)")).toBe(1n);
    expect(detectRowScaleOverride("SPA Contract WALT (Years)")).toBe(1n);
    expect(detectRowScaleOverride("Total Project CapEx")).toBeUndefined();
    expect(detectRowScaleOverride("Annual Fixed Liquefaction Toll Revenue")).toBeUndefined();

    const bbox = { page: 1, x: 50, y: 100, w: 80, h: 12, pageWidth: 612, pageHeight: 792 };
    const mkRow = (idx: number, label: string, rawText: string, scale: bigint) => ({
      rowIndex: idx,
      label,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      cells: [
        {
          id: `c-${idx}`,
          page: 1,
          rowIndex: idx,
          colIndex: 1,
          rowLabel: label,
          colHeader: "FY2029",
          rawText,
          parsed: parseFinancialNumber(rawText, { bannerScale: scale, allowYearLikeNumber: true })!,
          bbox,
          appliedScale: scale,
          scaleSource: scale > 1n ? ("banner" as const) : ("none" as const),
          isSubtotal: false,
          isTotal: false,
          underlineKind: "none" as const,
          extractionConfidence: "EXACT" as const,
        },
      ],
    });

    const pdf: PdfExtractionResult = {
      fileName: "excelerate_fsru_terminal_2029.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 2,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [
        {
          id: "t1",
          page: 1,
          title: "North Sea FSRU Regasification & LNG Terminal ($ in millions) FY2029",
          bannerScale: 1_000_000n,
          bannerText: "($ in millions)",
          headers: ["Metric", "FY2029"],
          rows: [
            mkRow(1, "Nameplate Regasification Capacity (MTPA)", "5.0", 1n),
            mkRow(2, "FSRU Availability (%)", "96.0%", 1n),
            mkRow(3, "Contracted SPA Coverage (%)", "90.0%", 1n),
            mkRow(4, "SPA Contract WALT (Years)", "18.0", 1n),
            mkRow(5, "Investment-Grade Offtaker Share (%)", "95.0%", 1n),
            mkRow(6, "Project DSCR (x)", "1.72x", 1n),
            mkRow(7, "Project LLCR (x)", "2.05x", 1n),
          ],
        },
      ],
      narrativeClaims: [],
      allNumericCells: [],
      warnings: [],
    };

    const pdfRep = runLngLiquefactionAudit(pdf);
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.metrics.lngScore).toBe(100);

    // Non-LNG SaaS workbook must return INCOMPLETE!
    const saasWb = await parseXlsxBytes(
      buildCleanXlsxBytes([{ name: "SaaS", rows: [["Metric", "FY29"], ["ARR ($M)", 150], ["NDR (%)", 118]] }]),
      "saas.xlsx",
    );
    expect(runLngLiquefactionAudit(saasWb).overallStatus).toBe("INCOMPLETE");
  });

  test("4. CLI `crossfoot lng` end-to-end execution, `--out-xlsx`, `--out-memo`, `--fail-on-red` & strict flag validation", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v197-cli-"));
    try {
      const modelPath = join(dir, "lng.xlsx");
      const outXlsx = join(dir, "lng_audit.xlsx");
      const outMemo = join(dir, "lng_memo.md");
      writeFileSync(
        modelPath,
        buildCleanXlsxBytes([
          {
            name: "LNG_Model",
            rows: [
              ["Rio Grande LNG Liquefaction Phase 1 ($M)", "FY2029"],
              ["Nameplate Liquefaction Capacity (MTPA)", 10.0],
              ["Plant Availability (%)", 93.0],
              ["Annual LNG Export Volume (MTPA)", 9.3],
              ["Total Project CapEx ($M)", 12_000.0],
              ["Total Funding Sources ($M)", 12_000.0],
              ["Contracted SPA Coverage (%)", 88.0],
              ["SPA Contract WALT (Years)", 18.5],
              ["Investment-Grade Offtaker Share (%)", 85.0],
              ["Project CFADS ($M)", 1_100.0],
              ["Annual Debt Service ($M)", 650.0],
              ["Project DSCR (x)", 1.69],
              ["Project LLCR (x)", 1.98],
            ],
          },
        ]),
      );

      const code = await runCli([
        "lng",
        modelPath,
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(code).toBe(0);
      expect(readFileSync(outMemo, "utf-8")).toContain("100/100 (A+)");
      const parsedOut = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "out.xlsx");
      expect(parsedOut.sheets[0]!.name).toBe("_Crossfoot_LNG_Audit");

      expect(await runCli(["lng", modelPath, "--bogus", "1"])).toBe(1);
      expect(await runCli(["lng", modelPath, "--max-capex-tpa", "9999"])).toBe(1);
      expect(await runCli(["lng", modelPath, "--out-xlsx", modelPath])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. 2,070 Canonical Functions: ALL 10 new v19.7.0 COM.MICROSOFT.{LARGE,SMALL,RANK,PERCENTILE,QUARTILE,TRIMMEAN,FISHER,FISHERINV,STANDARDIZE,COUNTBLANK} handlers + ARRAYFORMULA broadcast & error semantics", async () => {
    const wbBytes = buildCleanXlsxBytes([
      {
        name: "M",
        rows: [
          [-1000, null],
          [400, ""],
          [500, 12],
          [600, null],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(wbBytes, "m.xlsx");
    const colToA1 = (col: number) => String.fromCharCode(64 + col);
    const ctx = {
      currentSheet: "M",
      getCellValue: (s: string, col: number, row: number) => {
        const sh = wb.sheets.find((x) => x.name.toLowerCase() === s.toLowerCase());
        const c = sh?.cells.get(`${colToA1(col)}${row}`);
        if (!c) return { status: "OK" as const, value: null };
        return { status: "OK" as const, value: c.evaluatedValue ?? c.cachedValue ?? null };
      },
    };

    expect(evaluateFormula("=COM.MICROSOFT.LARGE(M!A1:A4,2)", ctx)).toEqual({ status: "OK", value: 500 });
    expect(evaluateFormula("=COM.MICROSOFT.SMALL(M!A1:A4,2)", ctx)).toEqual({ status: "OK", value: 400 });
    expect(evaluateFormula("=COM.MICROSOFT.RANK(500,M!A1:A4,0)", ctx)).toEqual({ status: "OK", value: 2 });
    expect(evaluateFormula("=COM.MICROSOFT.PERCENTILE(M!A1:A4,0.6)", ctx)).toEqual({ status: "OK", value: 480 });
    expect(evaluateFormula("=COM.MICROSOFT.QUARTILE(M!A1:A4,3)", ctx)).toEqual({ status: "OK", value: 525 });
    expect(evaluateFormula("=COM.MICROSOFT.TRIMMEAN(M!A1:A4,0.5)", ctx)).toEqual({ status: "OK", value: 450 });
    expect(Number(evaluateFormula("=COM.MICROSOFT.FISHER(0.625)", ctx).value)).toBeCloseTo(Math.atanh(0.625), 10);
    expect(Number(evaluateFormula("=COM.MICROSOFT.FISHERINV(0.75)", ctx).value)).toBeCloseTo(Math.tanh(0.75), 10);
    expect(evaluateFormula("=COM.MICROSOFT.STANDARDIZE(74,50,8)", ctx)).toEqual({ status: "OK", value: 3 });
    expect(evaluateFormula("=COM.MICROSOFT.COUNTBLANK(M!B1:B4)", ctx)).toEqual({ status: "OK", value: 3 });

    // ARRAYFORMULA broadcast on STANDARDIZE (3 args!) & FISHER
    const bcStd = evaluateFormula("=INDEX(ARRAYFORMULA(COM.MICROSOFT.STANDARDIZE(M!A2:A4,500,100)),3,1)", ctx);
    expect(bcStd).toEqual({ status: "OK", value: 1 });
    // Clean error objects (no values/matrix/errorCode leak)
    const errRes = evaluateFormula("=COM.MICROSOFT.LARGE(M!A1:A4,9)", ctx);
    expect(errRes).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect("values" in errRes).toBe(false);
    expect("matrix" in errRes).toBe(false);
  });
});
