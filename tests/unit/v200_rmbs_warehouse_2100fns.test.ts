import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync, readFileSync, existsSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  auditRmbsWarehouse,
  formatRmbsWarehouseAuditMarkdown,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  parseXlsxBytes,
  exportRmbsWarehouseAuditXlsx,
  evaluateFormula,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot LANDMARK v20.0.0 — 75th Enterprise Super-Engine (RMBS & Non-QM Mortgage Warehouse Credit-Facility) + 2,100 Canonical Functions", () => {
  test("1. Clean institutional $600M Non-QM / Jumbo Mortgage Warehouse Facility passes all 21 proofs (100/100 A+) + live 2-tab .xlsx export", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);

    const bytes = buildCleanXlsxBytes([
      {
        name: "RMBS_Warehouse_Tape",
        rows: [
          ["Onslow Bay Non-QM & Jumbo Mortgage Warehouse Repurchase Facility ($M)", "Q4 2026"],
          ["Total Whole-Loan Pool UPB ($M)", 500],
          ["Ineligible / Defective UPB ($M)", 20],
          ["Eligible Collateral UPB ($M)", { formula: "=B2-B3", value: 480 }],
          ["Wet-Funded Loans UPB ($M)", 72],
          ["Aged Loans >60d UPB ($M)", 24],
          ["Mark-to-Market Collateral Value ($M)", 484.8],
          ["Contractual Advance Rate (%)", 88.0],
          ["MTM Haircut (%)", 12.0],
          ["Computed Borrowing Base ($M)", { formula: "=MIN(B4,B7)*(B8/100)", value: 422.4 }],
          ["Total Warehouse Facility Commitment ($M)", 600],
          ["Drawn Warehouse Balance ($M)", 360],
          ["Available Warehouse Capacity ($M)", { formula: "=MIN(B11,B10)-B12", value: 62.4 }],
          ["WA FICO Score", 746],
          ["WA LTV (%)", 70.5],
          ["WA DTI (%)", 36.2],
          ["Investor WA DSCR (x)", 1.32],
          ["Non-QM Pool Mix (%)", 42.0],
          ["Wet-Funded Share (%)", { formula: "=(B5/B4)*100", value: 15.0 }],
          ["Aged Loans Share (%)", { formula: "=(B6/B4)*100", value: 5.0 }],
          ["Average Warehouse Dwell Days", 32],
          ["30+ Days Delinquency (%)", 0.85],
          ["Weighted-Average Coupon / WAC (%)", 7.65],
          ["Warehouse Repo Financing Rate (%)", 6.15],
          ["Net Interest Carry Spread (bps)", { formula: "=(B23-B24)*100", value: 150 }],
          ["Annualized Mortgage Interest Income ($M)", 36.72],
          ["Annualized Warehouse Funding Cost ($M)", 22.14],
          ["Annualized Net Interest Income ($M)", { formula: "=B26-B27", value: 14.58 }],
          ["Target RMBS Securitization Takeout Price (pts)", 102.35],
          ["Seller/Servicer Adjusted Tangible Net Worth ($M)", 185],
          ["Unrestricted Cash & Liquidity ($M)", 64],
          ["Total Debt / Adjusted TNW (x)", 6.4],
          [],
          ["Originator Name", "Approved", "Pool UPB ($M)", "Share (%)", "WA FICO", "WA LTV (%)"],
          ["Pacific Coast Non-QM Funding LLC", "Yes", 120, 25.0, 750, 69.5],
          ["Summit Prime Correspondent Lending", "Yes", 120, 25.0, 748, 70.0],
          ["Heartland Jumbo Home Loans Inc.", "Yes", 120, 25.0, 744, 71.0],
          ["Atlantic DSCR Mortgage Corp.", "Yes", 120, 25.0, 742, 71.5],
          ["Total", "", 480, 100.0, 746, 70.5],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "onslow_bay_warehouse.xlsx");
    const report = auditRmbsWarehouse(wb);

    expect(report.overallStatus).toBe("PASS");
    expect(report.failCount).toBe(0);
    expect(report.watchCount).toBe(0);
    expect(report.passCount).toBeGreaterThanOrEqual(20);
    expect(report.metrics.rmbsScore).toBe(100);
    expect(report.metrics.rmbsGrade).toBe("A+");
    expect(report.metrics.borrowingBase).toBeCloseTo(422_400_000, -1);
    expect(report.metrics.drawnBalance).toBeCloseTo(360_000_000, -1);
    expect(report.metrics.netCarrySpreadBps).toBeCloseTo(150, 4);
    expect(report.originators.length).toBe(4);

    // Export 2-tab live-formula `.xlsx` and verify live COUNTIF & SUM formulas
    const expBytes = exportRmbsWarehouseAuditXlsx(report, { clientName: "Onslow Bay Trust" });
    const expWb = await parseXlsxBytes(expBytes, "rmbs_export.xlsx");
    expect(expWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_RMBS_Warehouse", "_Crossfoot_RMBS_Origs"]);
    const s1 = expWb.sheets[0]!;
    expect(s1.cells.get("B10")?.evaluatedValue).toBe(report.checks.length);
    expect(s1.cells.get("B11")?.evaluatedValue).toBe(report.passCount);
    expect(s1.cells.get("B14")?.evaluatedValue).toBe("PASS");
    const s2 = expWb.sheets[1]!;
    expect(s2.cells.get("D6")?.evaluatedValue).toBeCloseTo(480_000_000, -1);
    expect(s2.cells.get("E6")?.evaluatedValue).toBeCloseTo(1.0, 5);
  });

  test("2. Margin Call Deficit, Negative Carry, Sub-FICO, Unapproved Originator & Covenant Breach trigger FAIL & cap score <= 40", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Distressed_Warehouse",
        rows: [
          ["Distressed Non-QM Mortgage Warehouse Credit Facility ($M)", "Q4 2026"],
          ["Total Pool UPB ($M)", 400],
          ["Ineligible UPB ($M)", 40],
          ["Eligible Collateral UPB ($M)", 360],
          ["Wet-Funded Loans UPB ($M)", 144], // 40% > 35% FAIL!
          ["Aged Loans >60d UPB ($M)", 90], // 25% > 20% FAIL!
          ["Mark-to-Market Value ($M)", 320], // < Eligible UPB -> Collateral Base = 320
          ["Contractual Advance Rate (%)", 85.0],
          ["Borrowing Base ($M)", 272.0], // 320 * 0.85 = 272
          ["Facility Commitment ($M)", 350],
          ["Drawn Warehouse Balance ($M)", 310], // $38M MARGIN CALL DEFICIT!
          ["Available Capacity ($M)", 0],
          ["WA FICO Score", 645], // < 660 FAIL
          ["WA LTV (%)", 88.0], // > 85% FAIL
          ["WA DTI (%)", 52.0], // > 50% FAIL
          ["Investor WA DSCR (x)", 0.94], // < 1.00 FAIL
          ["Average Warehouse Dwell Days", 98], // > 90 FAIL
          ["30+ Days Delinquency (%)", 6.4], // > 5.0% FAIL
          ["WA Coupon / WAC (%)", 6.4],
          ["Warehouse Repo Rate (%)", 6.9], // -50 bps NEGATIVE CARRY!
          ["Net Carry Spread (bps)", -50],
          ["Target RMBS Securitization Takeout Price (pts)", 82.0], // < 85% advance rate FAIL
          ["Adjusted Tangible Net Worth ($M)", 32], // < $50M FAIL
          ["Unrestricted Liquidity ($M)", 10], // < max($15M, 5% of $310M = $15.5M) FAIL
          ["Total Debt / TNW (x)", 16.5], // > 15x FAIL
          [],
          ["Originator Name", "Approved", "Pool UPB ($M)", "Share (%)"],
          ["Rogue Wholesale Mortgage LLC", "Unapproved", 216, 60.0],
          ["Metro Correspondent Funding", "Yes", 144, 40.0],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "distressed_wh.xlsx");
    const report = auditRmbsWarehouse(wb);
    expect(report.overallStatus).toBe("FAIL");
    expect(report.metrics.rmbsScore).toBeLessThanOrEqual(40);
    expect(report.metrics.rmbsGrade).toBe("F");
    expect(report.checks.find((c) => c.id === "RMBSW-02A")?.status).toBe("FAIL");
    expect(report.checks.find((c) => c.id === "RMBSW-04A")?.status).toBe("FAIL");
    expect(report.checks.find((c) => c.id === "RMBSW-05A")?.status).toBe("FAIL");
    expect(report.checks.find((c) => c.id === "RMBSW-05B")?.status).toBe("FAIL");
    expect(report.checks.find((c) => c.id === "RMBSW-06C")?.status).toBe("FAIL");
  });

  test("3. Fail-Closed Formula Error Gate, Negative Bounds Gate & Industrial Logistics Warehouse Rejection", async () => {
    // (a) Industrial logistics warehouse REIT (Prologis) MUST be rejected as INCOMPLETE!
    const logisticsBytes = buildCleanXlsxBytes([
      {
        name: "Prologis_Logistics_Warehouse",
        rows: [
          ["Prologis Industrial REIT — Logistics Warehouse Portfolio ($M)", "FY2026"],
          ["Total Warehouse Occupancy (%)", 96.4],
          ["Square Feet Leased (M sq. ft.)", 1240],
          ["Dock Doors Active", 48200],
          ["Cold Storage Warehouse Revenue ($M)", 820],
          ["Warehouse Lease NOI ($M)", 4150],
        ],
      },
    ]);
    const logWb = await parseXlsxBytes(logisticsBytes, "prologis.xlsx");
    const logRep = auditRmbsWarehouse(logWb);
    expect(logRep.overallStatus).toBe("INCOMPLETE");
    expect(logRep.checks.length).toBe(0);

    // (b) Formula error + out-of-range FICO fail closed
    const badBytes = buildCleanXlsxBytes([
      {
        name: "RMBS_Warehouse_Err",
        rows: [
          ["Non-QM Mortgage Warehouse Credit Facility ($M)", "Q4 2026"],
          ["Total Pool UPB ($M)", 300],
          ["Eligible Collateral UPB ($M)", { formula: "=1/0", value: "#DIV/0!" }],
          ["WA FICO Score", 920],
          ["Drawn Warehouse Balance ($M)", -15],
        ],
      },
    ]);
    const badWb = await parseXlsxBytes(badBytes, "bad_wh.xlsx");
    const badRep = auditRmbsWarehouse(badWb);
    expect(badRep.overallStatus).toBe("FAIL");
    expect(badRep.checks.find((c) => c.id === "RMBSW-ERR")?.status).toBe("FAIL");
    expect(badRep.checks.find((c) => c.id === "RMBSW-NEG")?.status).toBe("FAIL");
  });

  test("4. Native PDF Extraction Parity & End-to-End CLI `crossfoot rmbswarehouse` with Strict Flag Validation", async () => {
    const mkCell = (raw: string, val: number, isPct = false, scale = 1n, colIndex = 0) => ({
      id: `c_${raw}_${colIndex}`,
      page: 1,
      rowIndex: 1,
      colIndex,
      rowLabel: raw,
      colHeader: "Value",
      rawText: raw,
      parsed: {
        raw,
        valueMicro: BigInt(Math.round(val * 1e6)),
        displayedValueMicro: BigInt(Math.round(val * 1e6)),
        unitStepMicro: 10_000n,
        scaleMultiplier: scale,
        displayedDecimals: 2,
        isPercent: isPct,
        isBps: false,
        isZeroDash: false,
        isNegativeParen: val < 0,
        localeUsed: "US" as const,
        interval: { lo: BigInt(Math.round(val * 1e6)), hi: BigInt(Math.round(val * 1e6)), loInclusive: true, hiInclusive: true },
      },
      bbox: { page: 1, x: 0, y: 0, w: 50, h: 12, pageWidth: 612, pageHeight: 792 },
      appliedScale: scale,
      scaleSource: scale > 1n ? ("banner" as const) : ("none" as const),
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      extractionConfidence: "EXACT" as const,
    });

    const pdfStub: PdfExtractionResult = {
      fileName: "angel_oak_rmbs_warehouse.pdf",
      sha256Hex: "abc123",
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [
        {
          id: "t1",
          page: 1,
          title: "Angel Oak Non-QM Mortgage Warehouse Facility Summary ($ in millions)",
          bannerScale: 1_000_000n,
          bannerText: "USD in millions",
          headers: ["Metric", "Q4 2026"],
          rows: [
            { rowIndex: 1, label: "Total Pool UPB", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell("250", 250_000_000, false, 1_000_000n)] },
            { rowIndex: 2, label: "Ineligible UPB", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell("10", 10_000_000, false, 1_000_000n)] },
            { rowIndex: 3, label: "Eligible Collateral UPB", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell("240", 240_000_000, false, 1_000_000n)] },
            { rowIndex: 4, label: "Advance Rate (%)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell("87.5%", 87.5, true, 1n)] },
            { rowIndex: 5, label: "Borrowing Base", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell("210", 210_000_000, false, 1_000_000n)] },
            { rowIndex: 6, label: "Drawn Warehouse Balance", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell("180", 180_000_000, false, 1_000_000n)] },
            { rowIndex: 7, label: "WA FICO Score", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell("742", 742, false, 1n)] },
            { rowIndex: 8, label: "WA LTV (%)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell("71.0%", 71.0, true, 1n)] },
          ],
        },
      ],
      narrativeClaims: [],
      allNumericCells: [],
      warnings: [],
    };
    const pdfRep = auditRmbsWarehouse(pdfStub);
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.sourceKind).toBe("PDF");
    expect(pdfRep.metrics.borrowingBase).toBeCloseTo(210_000_000, -1);
    expect(formatRmbsWarehouseAuditMarkdown(pdfRep)).toContain("RMBS Warehouse Score **100/100 (A+)**");

    // End-to-end CLI execution
    const dir = mkdtempSync(join(tmpdir(), "cf-rmbsw-cli-"));
    try {
      const inPath = join(dir, "tape.xlsx");
      const outXlsx = join(dir, "audit.xlsx");
      const outMemo = join(dir, "audit.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "RMBS_Warehouse",
            rows: [
              ["Mortgage Warehouse Repurchase Facility ($M)", "Q4 2026"],
              ["Total Pool UPB ($M)", 200],
              ["Ineligible UPB ($M)", 0],
              ["Eligible Collateral UPB ($M)", 200],
              ["Advance Rate (%)", 90],
              ["Borrowing Base ($M)", 180],
              ["Drawn Warehouse Balance ($M)", 150],
              ["WA FICO Score", 752],
              ["WA LTV (%)", 68.5],
            ],
          },
        ]),
      );
      const rc = await runCli(["rmbswarehouse", inPath, "--out-xlsx", outXlsx, "--out-memo", outMemo, "--fail-on-red"]);
      expect(rc).toBe(0);
      expect(existsSync(outXlsx)).toBe(true);
      expect(existsSync(outMemo)).toBe(true);
      expect(readFileSync(outMemo, "utf-8")).toContain("RMBS Warehouse Score **100/100 (A+)**");

      // Strict flag validation
      expect(await runCli(["rmbswarehouse", inPath, "--bogus-flag", "1"])).toBe(1);
      expect(await runCli(["rmbswarehouse", inPath, "--min-wa-fico", "999"])).toBe(1);
      expect(await runCli(["rmbswarehouse", inPath, "--currency", "XYZ"])).toBe(1);
      expect(await runCli(["rmbswarehouse", inPath, "--out-xlsx", inPath])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. LANDMARK 2,100 Canonical Functions: All 10 new v20.0.0 COM.MICROSOFT.{SLN,SYD,DB,DDB,VDB,ISPMT,DATE,TIME,DATEDIF,WEEKDAY} + Single-Pass & Broadcast Guards", () => {
    let randCalls = 0;
    const baseCtx: EvalContext = {
      currentSheet: "Model",
      getCellValue: (sheet, col, row) => {
        if (sheet === "Model" && col === 1 && row === 1) return { status: "OK", value: 48000 };
        if (sheet === "Model" && col === 1 && row === 2) return { status: "OK", value: 34000 };
        if (sheet === "Model" && col === 1 && row === 3) return { status: "OK", value: 7 };
        return { status: "OK", value: null };
      },
      resolveDefinedName: (name) => (name.toUpperCase() === "MYCOST" ? "Model!A1" : undefined),
    };

    const cases: Array<[string, number]> = [
      ["=COM.MICROSOFT.SLN(48000,6000,7)", 6000],
      ["=COM.MICROSOFT.SYD(48000,6000,7,3)", 7500],
      ["=COM.MICROSOFT.DB(48000,6000,7,2,9)", 9958.236],
      ["=COM.MICROSOFT.DDB(48000,6000,7,2,2)", (48000 * 10) / 49],
      ["=COM.MICROSOFT.VDB(48000,6000,7,1,3,2,FALSE)", 48000 * (5 / 7) * (1 - (5 / 7) ** 2)],
      ["=COM.MICROSOFT.ISPMT(0.065,3,10,50000)", -2275],
      ["=COM.MICROSOFT.DATE(2027,8,19)", 46618],
      ["=COM.MICROSOFT.TIME(14,45,36)", 0.615],
      ['=COM.MICROSOFT.DATEDIF(DATE(2021,4,15),DATE(2027,8,19),"M")', 76],
      ["=COM.MICROSOFT.WEEKDAY(DATE(2027,8,19),2)", 4],
    ];
    for (const [f, exp] of cases) {
      const r = evaluateFormula(f, baseCtx);
      expect(r.status).toBe("OK");
      expect(Math.abs(Number(r.value) - exp)).toBeLessThan(1e-9);
    }

    // Strict boolean / empty_arg / clean error propagation checks
    expect(evaluateFormula("=COM.MICROSOFT.SLN(TRUE,6000,7)", baseCtx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.SYD(48000,,7,3)", baseCtx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.DB(48000,6000,7,2,)", baseCtx).status).toBe("OK"); // optional month defaults to 12
    expect(evaluateFormula("=COM.MICROSOFT.DDB(48000,6000,7,2,)", baseCtx).status).toBe("OK"); // optional factor defaults to 2
    expect(evaluateFormula("=COM.MICROSOFT.VDB(48000,6000,7,1,3,2,TRUE)", baseCtx).status).toBe("OK"); // no_switch boolean allowed!
    expect(evaluateFormula("=COM.MICROSOFT.VDB(TRUE,6000,7,1,3,2,FALSE)", baseCtx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.ISPMT(0.065,3,0,50000)", baseCtx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula("=COM.MICROSOFT.DATE(2027,TRUE,19)", baseCtx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.TIME(14,45,TRUE)", baseCtx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=COM.MICROSOFT.DATEDIF(DATE(2027,8,19),DATE(2021,4,15),"M")', baseCtx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=COM.MICROSOFT.WEEKDAY(DATE(2027,8,19),)", baseCtx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });

    // Clean error object (no leaked matrix/values fields)
    const errRes = evaluateFormula("=COM.MICROSOFT.SLN(1/0,6000,7)", baseCtx);
    expect(errRes).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect("values" in errRes).toBe(false);
    expect("matrix" in errRes).toBe(false);

    // Dynamic array broadcast works across COM.MICROSOFT.*
    const bcRes = evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.SLN(A1:A2,6000,7))", baseCtx);
    expect(bcRes.status).toBe("OK");
    expect(bcRes.matrix?.[0]?.[0]).toBeCloseTo(6000, 9);
    expect(bcRes.matrix?.[1]?.[0]).toBeCloseTo(4000, 9);

    // Single-pass volatile eval check (randCalls stays 1 via RAND wrapper)
    const origRand = Math.random;
    Math.random = () => {
      randCalls++;
      return 0.5;
    };
    try {
      const r1 = evaluateFormula("=COM.MICROSOFT.SLN(48000+RAND()*0,6000,7)", baseCtx);
      expect(r1.status).toBe("OK");
      expect(randCalls).toBe(1);
    } finally {
      Math.random = origRand;
    }
  });
});
