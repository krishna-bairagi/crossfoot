import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  detectRowScaleOverride,
  parseFinancialNumber,
  renderAviationEngineAbsMarkdown,
  runAviationEngineAbsAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportAviationEngineAbsAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v19.5.0 — LANDMARK 70th Enterprise Super-Engine (Aviation Engine & P2F ABS) + 2,050 Canonical Functions", () => {
  test("1. Clean Institutional Engine Lease-Pool ABS (WEST / FTAI / SES style) achieves 100/100 (A+) PASS & 2-tab live-formula .xlsx export", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);

    const bytes = buildCleanXlsxBytes([
      {
        name: "Engine_ABS_Model",
        rows: [
          ["Willis / Meridian Engine Trust 2027-1 ABS ($M)", "FY2027"],
          ["Engine Count (Units)", 42],
          ["Half-Life Base Value ($M)", 540.0],
          ["Maintenance Adjustment ($M)", 60.0],
          ["Maintenance-Adjusted Current Market Value (CMV) ($M)", { formula: "=B3+B4", cachedValue: 600.0 }],
          ["Weighted-Average Engine Age (Years)", 7.8],
          ["Basic Annual Lease Rent ($M)", 64.8],
          ["Maintenance Reserve Collections ($M)", 18.2],
          ["End-of-Lease Compensation ($M)", 5.0],
          ["Total Pool Revenue ($M)", { formula: "=SUM(B7:B9)", cachedValue: 88.0 }],
          ["Servicer & Technical Management Fees ($M)", 5.5],
          ["Shop-Visit & Overhaul CapEx ($M)", 10.5],
          ["Net Pool Cash Flow ($M)", { formula: "=B10-B11-B12", cachedValue: 72.0 }],
          ["Monthly Lease Rate Factor (LRF %)", 0.90],
          ["Physical Pool Utilization (%)", 95.2],
          ["Green-Time / LLP Life Remaining (%)", 62.5],
          ["Weighted-Average Remaining Lease Term (WALT) (Years)", 5.6],
          ["Total ABS Notes Balance ($M)", 360.0],
          ["ABS Loan-to-Value (LTV %)", 60.0],
          ["Annual ABS Debt Service ($M)", 40.0],
          ["ABS DSCR (x)", { formula: "=B13/B20", cachedValue: 1.80 }],
        ],
      },
      {
        name: "Airline_Lessees",
        rows: [
          ["Airline Lessee", "Carrier Group", "Rating", "Engines", "Appraised CMV ($M)", "Annual Rent ($M)", "Pool Share (%)", "Remaining Term (Yrs)"],
          ["Delta Air Lines", "Delta", "BBB-", 10, 144.0, 15.55, 24.0, 6.2],
          ["United Airlines", "United", "BB+", 9, 132.0, 14.26, 22.0, 5.8],
          ["Lufthansa Technik", "Lufthansa", "BBB-", 8, 114.0, 12.31, 19.0, 5.4],
          ["Southwest Airlines", "Southwest", "BBB", 8, 108.0, 11.66, 18.0, 5.5],
          ["Air France-KLM", "AF-KLM", "BB+", 7, 102.0, 11.02, 17.0, 5.1],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "willis_engine_abs_2027.xlsx");
    const report = runAviationEngineAbsAudit(wb);

    expect(report.overallStatus).toBe("PASS");
    expect(report.failCount).toBe(0);
    expect(report.warningCount).toBe(0);
    expect(report.metrics.engineAbsScore).toBe(100);
    expect(report.metrics.engineAbsGrade).toBe("A+");
    expect(report.metrics.maintenanceAdjustedCmv).toBeCloseTo(600_000_000, 0);
    expect(report.metrics.monthlyLrfPct).toBeCloseTo(0.90, 2);
    expect(report.metrics.absDscrX).toBeCloseTo(1.80, 2);
    expect(report.metrics.absLtvPct).toBeCloseTo(60.0, 2);
    expect(report.metrics.lesseeCount).toBe(5);
    expect(report.metrics.maxLesseeSharePct).toBeCloseTo(24.0, 2);

    const md = renderAviationEngineAbsMarkdown(report);
    expect(md).toContain("100/100 (A+)");
    expect(md).toContain("Delta Air Lines");

    const expBytes = exportAviationEngineAbsAuditXlsx(report);
    const expWb = await parseXlsxBytes(expBytes, "engine_abs_audit.xlsx");
    expect(expWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_EngineABS_Audit", "_Crossfoot_EngineABS_Lessees"]);
    const auditSheet = expWb.sheets[0]!;
    expect(auditSheet.cells.get("B10")!.evaluatedValue).toBe(report.checks.length);
    expect(auditSheet.cells.get("B14")!.evaluatedValue).toBe("PASS");
    const lesseeSheet = expWb.sheets[1]!;
    expect(lesseeSheet.cells.get("E7")!.formula).toBe("=SUM(E2:E6)");
    expect(lesseeSheet.cells.get("E7")!.evaluatedValue).toBeCloseTo(600_000_000, 0);
  });

  test("2. Distressed Engine ABS catches Appraisal Bridge break, Sunsetting Age > 16 yrs, Yield/LRF Distress, Green-Time Cliff, Rapid-Amort DSCR < 1.15x, LTV > 78%, Airline Concentration > 35% & #REF!", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Distressed_Engine_ABS",
        rows: [
          ["Sunset Aviation Engine Trust 2027-2 ($M)", "FY2027"],
          ["Half-Life Base Value ($M)", 400.0],
          ["Maintenance Adjustment ($M)", -50.0],
          ["Maintenance-Adjusted CMV ($M)", 410.0], // Break: 400 - 50 = 350 vs 410!
          ["Weighted-Average Engine Age (Years)", 18.4], // > 16.0 FAIL!
          ["Basic Annual Lease Rent ($M)", 24.0],
          ["Maintenance Reserve Collections ($M)", 6.0],
          ["End-of-Lease Compensation ($M)", 2.0],
          ["Total Pool Revenue ($M)", 38.0], // Break: 24+6+2 = 32 vs 38!
          ["Servicer Fees ($M)", 4.0],
          ["Shop-Visit CapEx ($M)", 12.0],
          ["Net Pool Cash Flow ($M)", 22.0],
          ["Monthly Lease Rate Factor (LRF %)", 0.48], // < 0.55% FAIL!
          ["Physical Pool Utilization (%)", 68.0], // < 75% FAIL!
          ["Green-Time / LLP Life Remaining (%)", 19.5], // < 25% FAIL!
          ["Weighted-Average Remaining Lease Term (WALT) (Years)", 1.6], // < 2.0 FAIL!
          ["Total ABS Notes Balance ($M)", 340.0],
          ["ABS LTV (%)", 82.93], // > 78% FAIL!
          ["Annual ABS Debt Service ($M)", 21.0],
          ["ABS DSCR (x)", 1.05], // < 1.15x FAIL!
          ["Broken Link", { formula: "=A1+#REF!" }],
        ],
      },
      {
        name: "Lessees",
        rows: [
          ["Airline Lessee", "Appraised CMV ($M)", "Pool Share (%)"],
          ["Spirit Airlines", 220.0, 53.7], // > 35% FAIL!
          ["Frontier Airlines", 110.0, 26.8],
          ["Sun Country", 80.0, 19.5],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "distressed_engine_abs.xlsx");
    const report = runAviationEngineAbsAudit(wb);

    expect(report.overallStatus).toBe("FAIL");
    const failIds = new Set(report.checks.filter((c) => c.status === "FAIL").map((c) => c.id));
    expect(failIds.has("ENG-01A")).toBe(true);
    expect(failIds.has("ENG-01B")).toBe(true);
    expect(failIds.has("ENG-02A")).toBe(true);
    expect(failIds.has("ENG-02")).toBe(true);
    expect(failIds.has("ENG-03")).toBe(true);
    expect(failIds.has("ENG-03B")).toBe(true);
    expect(failIds.has("ENG-04")).toBe(true);
    expect(failIds.has("ENG-05")).toBe(true);
    expect(failIds.has("ENG-06")).toBe(true);
    expect(failIds.has("ENG-07B")).toBe(true);
    expect(failIds.has("ENG-ERR")).toBe(true);
  });

  test("3. PDF Offering-Circular Extraction (P2F Freighter Trust), detectRowScaleOverride exemptions & Non-Aviation SaaS False-Positive Rejection", async () => {
    expect(detectRowScaleOverride("Monthly Lease Rate Factor (LRF %)")).toBe(1n);
    expect(detectRowScaleOverride("Weighted-Average Engine Age (Years)")).toBe(1n);
    expect(detectRowScaleOverride("Green-Time / LLP Life Remaining (%)")).toBe(1n);
    expect(detectRowScaleOverride("ABS DSCR (x)")).toBe(1n);
    expect(detectRowScaleOverride("Half-Life Base Value")).toBeUndefined();
    expect(detectRowScaleOverride("Maintenance-Adjusted CMV")).toBeUndefined();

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
          colHeader: "FY2027",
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
      fileName: "atlas_p2f_freighter_abs_2027.pdf",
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
          title: "P2F Cargo-Conversion Freighter ABS Pool Summary ($ in millions) FY2027",
          bannerScale: 1_000_000n,
          bannerText: "($ in millions)",
          headers: ["Metric", "FY2027"],
          rows: [
            mkRow(1, "Half-Life Base Value", "310.0", 1_000_000n),
            mkRow(2, "Maintenance Adjustment", "40.0", 1_000_000n),
            mkRow(3, "Maintenance-Adjusted CMV", "350.0", 1_000_000n),
            mkRow(4, "Weighted-Average Fleet Age (Years)", "9.5", 1n),
            mkRow(5, "Monthly Lease Rate Factor (LRF %)", "0.86%", 1n),
            mkRow(6, "Pool Utilization (%)", "96.0%", 1n),
            mkRow(7, "Green-Time / LLP Life Remaining (%)", "58.0%", 1n),
            mkRow(8, "Weighted-Average Remaining Lease Term (Years)", "6.4", 1n),
            mkRow(9, "Total ABS Notes Balance", "210.0", 1_000_000n),
            mkRow(10, "ABS LTV (%)", "60.0%", 1n),
            mkRow(11, "ABS DSCR (x)", "1.72x", 1n),
          ],
        },
      ],
      narrativeClaims: [],
      allNumericCells: [],
      warnings: [],
    };
    const pdfReport = runAviationEngineAbsAudit(pdf);
    expect(pdfReport.overallStatus).toBe("PASS");
    expect(pdfReport.failCount).toBe(0);
    expect(pdfReport.metrics.engineAbsScore).toBe(100);

    // Non-aviation SaaS workbook must return INCOMPLETE (zero false positives!)
    const saasBytes = buildCleanXlsxBytes([
      {
        name: "SaaS_KPIs",
        rows: [
          ["Metric", "FY2027"],
          ["Annual Recurring Revenue (ARR)", 125_000_000],
          ["Net Dollar Retention (%)", 118.5],
          ["Gross Margin (%)", 82.0],
        ],
      },
    ]);
    const saasWb = await parseXlsxBytes(saasBytes, "saas_only.xlsx");
    const saasRep = runAviationEngineAbsAudit(saasWb);
    expect(saasRep.overallStatus).toBe("INCOMPLETE");
    expect(saasRep.checks.length).toBe(0);
  });

  test("4. CLI `crossfoot engineabs` end-to-end execution, `--out-xlsx`, `--out-memo`, `--fail-on-red`, & strict flag validation", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v195-cli-"));
    try {
      const modelPath = join(dir, "engine_abs.xlsx");
      const outXlsx = join(dir, "engine_abs_audit.xlsx");
      const outMemo = join(dir, "engine_abs_memo.md");
      writeFileSync(
        modelPath,
        buildCleanXlsxBytes([
          {
            name: "Engine_ABS",
            rows: [
              ["CFM56 / LEAP Engine Trust 2027 ($M)", "FY2027"],
              ["Half-Life Base Value ($M)", 280.0],
              ["Maintenance Adjustment ($M)", 20.0],
              ["Maintenance-Adjusted CMV ($M)", 300.0],
              ["Weighted-Average Engine Age (Years)", 8.2],
              ["Basic Annual Lease Rent ($M)", 31.68],
              ["Maintenance Reserve Collections ($M)", 8.32],
              ["Total Pool Revenue ($M)", 40.0],
              ["Servicer Fees ($M)", 2.5],
              ["Shop-Visit CapEx ($M)", 4.5],
              ["Net Pool Cash Flow ($M)", 33.0],
              ["Monthly Lease Rate Factor (LRF %)", 0.88],
              ["Physical Pool Utilization (%)", 94.0],
              ["Green-Time / LLP Life Remaining (%)", 56.0],
              ["Weighted-Average Remaining Lease Term (Years)", 5.2],
              ["Total ABS Notes Balance ($M)", 180.0],
              ["ABS LTV (%)", 60.0],
              ["Annual ABS Debt Service ($M)", 20.0],
              ["ABS DSCR (x)", 1.65],
            ],
          },
        ]),
      );

      const code = await runCli([
        "engineabs",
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
      expect(parsedOut.sheets[0]!.name).toBe("_Crossfoot_EngineABS_Audit");

      // Unknown flag rejected
      expect(await runCli(["engineabs", modelPath, "--bogus-flag", "1"])).toBe(1);
      // Out-of-bounds option rejected
      expect(await runCli(["engineabs", modelPath, "--max-abs-ltv-pct", "99"])).toBe(1);
      // Overwrite input rejected
      expect(await runCli(["engineabs", modelPath, "--out-xlsx", modelPath])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. LANDMARK 2,050 Canonical Functions: ALL 10 new v19.5.0 COM.MICROSOFT.{SUM,AVERAGE,MIN,MAX,COUNT,COUNTA,MEDIAN,STDEV,VAR,MDETERM} handlers + single-pass range/error semantics", async () => {
    const wbBytes = buildCleanXlsxBytes([
      {
        name: "M",
        rows: [
          ["V1", "V2"],
          [4, 7],
          [2, 6],
          ["txt", true],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(wbBytes, "m.xlsx");
    const colToA1 = (col: number) => {
      let c = col;
      let out = "";
      while (c > 0) {
        const rem = (c - 1) % 26;
        out = String.fromCharCode(65 + rem) + out;
        c = Math.floor((c - 1) / 26);
      }
      return out;
    };
    const ctx = {
      currentSheet: "M",
      getCellValue: (s: string, col: number, row: number) => {
        const sh = wb.sheets.find((x) => x.name.toLowerCase() === s.toLowerCase());
        const c = sh?.cells.get(`${colToA1(col)}${row}`);
        if (!c) return { status: "OK" as const, value: null };
        return { status: "OK" as const, value: c.evaluatedValue ?? c.cachedValue ?? null };
      },
    };

    expect(evaluateFormula("=COM.MICROSOFT.SUM(117,238,345)", ctx)).toEqual({ status: "OK", value: 700 });
    expect(evaluateFormula("=COM.MICROSOFT.AVERAGE(412,518,624,730)", ctx)).toEqual({ status: "OK", value: 571 });
    expect(evaluateFormula("=COM.MICROSOFT.MIN(48.3,19.7,63.2,27.5)", ctx)).toEqual({ status: "OK", value: 19.7 });
    expect(evaluateFormula("=COM.MICROSOFT.MAX(48.3,19.7,63.2,27.5)", ctx)).toEqual({ status: "OK", value: 63.2 });
    expect(evaluateFormula('=COM.MICROSOFT.COUNT(11,22,"x",33,44)', ctx)).toEqual({ status: "OK", value: 4 });
    expect(evaluateFormula('=COM.MICROSOFT.COUNTA(11,"hi",TRUE,"CF",55)', ctx)).toEqual({ status: "OK", value: 5 });
    expect(evaluateFormula("=COM.MICROSOFT.MEDIAN(14,29,43,58,72)", ctx)).toEqual({ status: "OK", value: 43 });
    expect(Number(evaluateFormula("=COM.MICROSOFT.STDEV(18,24,31,37,45)", ctx).value)).toBeCloseTo(Math.sqrt(112.5), 10);
    expect(evaluateFormula("=COM.MICROSOFT.VAR(18,24,31,37,45)", ctx)).toEqual({ status: "OK", value: 112.5 });
    expect(evaluateFormula("=COM.MICROSOFT.MDETERM(M!A2:B3)", ctx)).toEqual({ status: "OK", value: 10 });

    // Range semantics: COUNT ignores text/bool in ranges while COUNTA counts them; SUM ignores range text/bool
    expect(evaluateFormula("=COM.MICROSOFT.COUNT(M!A2:B4)", ctx)).toEqual({ status: "OK", value: 4 });
    expect(evaluateFormula("=COM.MICROSOFT.COUNTA(M!A2:B4)", ctx)).toEqual({ status: "OK", value: 6 });
    expect(evaluateFormula("=COM.MICROSOFT.SUM(M!A2:B4)", ctx)).toEqual({ status: "OK", value: 19 });

    // Error propagation & clean error objects (no values/matrix leak!)
    const errRes = evaluateFormula("=COM.MICROSOFT.SUM(1/0,5)", ctx);
    expect(errRes.status).toBe("ERROR");
    if (errRes.status === "ERROR") expect(errRes.errorCode).toBe("#DIV/0!");
    expect("values" in errRes).toBe(false);
    expect("matrix" in errRes).toBe(false);

    // MDETERM non-square -> #VALUE!
    expect(evaluateFormula("=COM.MICROSOFT.MDETERM(M!A2:B4)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });
});
