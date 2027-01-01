import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync, readFileSync, existsSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  auditFiberBroadbandAbs,
  formatFiberBroadbandAbsMarkdown,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  parseXlsxBytes,
  exportFiberBroadbandAbsAuditXlsx,
  evaluateFormula,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v20.1.0 — 76th Enterprise Super-Engine (FTTH Broadband & Fiber-Network ABS) + 2,110 Canonical Functions", () => {
  test("1. Clean institutional $1.2B Metronet / Frontier FTTH Fiber ABS Trust passes all 16 proofs (100/100 A+) + live 2-tab .xlsx export", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);

    const bytes = buildCleanXlsxBytes([
      {
        name: "FTTH_Fiber_ABS",
        rows: [
          ["Metronet Fiber-to-the-Home (FTTH) Broadband ABS Trust 2026-1 ($M)", "Q4 2026"],
          ["Beginning Fiber Passings (000s)", 920],
          ["New Homes Passed (000s)", 80],
          ["Ending Fiber Passings (000s)", { formula: "=B2+B3", value: 1000 }],
          ["Beginning Active Subscribers (000s)", 365],
          ["Gross Subscriber Additions (000s)", 55],
          ["Churn Disconnects (000s)", 20],
          ["Ending Active Subscribers (000s)", { formula: "=B5+B6-B7", value: 400 }],
          ["FTTH Subscriber Penetration (%)", { formula: "=(B8/B4)*100", value: 40.0 }],
          ["Monthly Subscriber Churn (%)", 0.95],
          ["Monthly ARPU ($)", 75.0],
          ["Enterprise & Wholesale Revenue ($M)", 40.0],
          ["Total Fiber Revenue ($M)", { formula: "=(B8*1000*B11*12)/1000000+B12", value: 400.0 }],
          ["Network OpEx ($M)", 100.0],
          ["SG&A & Billing Expense ($M)", 80.0],
          ["Fiber EBITDA ($M)", { formula: "=B13-B14-B15", value: 220.0 }],
          ["EBITDA Margin (%)", { formula: "=(B16/B13)*100", value: 55.0 }],
          ["Build Cost per Passing ($)", 980],
          ["Drop Cost per Install ($)", 680],
          ["Class A-2 Senior Notes ($M)", 900.0],
          ["Class B Mezz Notes ($M)", 200.0],
          ["Class C Sub Notes ($M)", 100.0],
          ["Total ABS Debt ($M)", { formula: "=B20+B21+B22", value: 1200.0 }],
          ["Unrestricted Cash ($M)", 60.0],
          ["Net ABS Debt ($M)", { formula: "=B23-B24", value: 1140.0 }],
          ["Securitized Net Cash Flow / SNCF ($M)", 205.0],
          ["Annual ABS Debt Service ($M)", 82.0],
          ["ABS DSCR (x)", { formula: "=B26/B27", value: 2.5 }],
          ["Interest Reserve Runway (mos)", 6.0],
          ["Remaining ARD Term (yrs)", 4.5],
          [],
          ["Market / MSA", "Passings (000s)", "Subscribers (000s)", "Share (%)", "Overbuilder Overlap (%)"],
          ["Indianapolis Metro", 250, 102, 25.0, 22.0],
          ["Lexington / Louisville", 250, 100, 25.0, 18.0],
          ["Twin Cities Suburbs", 250, 100, 25.0, 28.0],
          ["Des Moines / Quad Cities", 250, 98, 25.0, 16.0],
          ["Total Markets", 1000, 400, 100.0, 21.0],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "metronet_fiber_abs.xlsx");
    const report = auditFiberBroadbandAbs(wb);

    expect(report.overallStatus).toBe("PASS");
    expect(report.failCount).toBe(0);
    expect(report.watchCount).toBe(0);
    expect(report.passCount).toBeGreaterThanOrEqual(15);
    expect(report.metrics.fiberScore).toBe(100);
    expect(report.metrics.fiberGrade).toBe("A+");
    expect(report.metrics.endingPassings).toBe(1_000_000);
    expect(report.metrics.endingSubscribers).toBe(400_000);
    expect(report.metrics.totalAbsDebt).toBeCloseTo(1_200_000_000, -1);
    expect(report.metrics.absDscr).toBeCloseTo(2.5, 4);
    expect(report.markets.length).toBe(4);

    // Export 2-tab live-formula `.xlsx` and verify live COUNTIF & SUM formulas
    const expBytes = exportFiberBroadbandAbsAuditXlsx(report, { clientName: "Metronet 2026-1" });
    const expWb = await parseXlsxBytes(expBytes, "fiber_export.xlsx");
    expect(expWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Fiber_ABS", "_Crossfoot_FTTH_Markets"]);
    const s1 = expWb.sheets[0]!;
    expect(s1.cells.get("B10")?.evaluatedValue).toBe(report.checks.length);
    expect(s1.cells.get("B11")?.evaluatedValue).toBe(report.passCount);
    expect(s1.cells.get("B14")?.evaluatedValue).toBe("PASS");
    const s2 = expWb.sheets[1]!;
    expect(s2.cells.get("C6")?.evaluatedValue).toBe(1_000_000);
    expect(s2.cells.get("D6")?.evaluatedValue).toBe(400_000);
    expect(s2.cells.get("F6")?.evaluatedValue).toBeCloseTo(1.0, 5);
  });

  test("2. Rapid-Amortization DSCR Breach, Tranche Mismatch, High Churn, Low Penetration & Overbuilder Risk trigger FAIL & cap score <= 40", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Distressed_FTTH",
        rows: [
          ["Distressed FTTH Fiber Broadband ABS Trust ($M)", "Q4 2026"],
          ["Ending Fiber Passings (000s)", 500],
          ["Ending Active Subscribers (000s)", 65], // 13% < 15% FAIL
          ["FTTH Subscriber Penetration (%)", 13.0],
          ["Monthly Subscriber Churn (%)", 3.1], // > 2.5% FAIL
          ["Monthly ARPU ($)", 62.0],
          ["Total Fiber Revenue ($M)", 48.36],
          ["Fiber EBITDA ($M)", 12.0], // 24.8% < 30% FAIL
          ["Build Cost per Passing ($)", 1950], // > 1800 FAIL
          ["Class A-2 Senior Notes ($M)", 600],
          ["Class B Mezz Notes ($M)", 200],
          ["Total ABS Debt ($M)", 850], // $50M break vs 800 FAIL!
          ["Securitized Net Cash Flow ($M)", 60],
          ["Annual ABS Debt Service ($M)", 50], // 1.20x < 1.40x Rapid Amort FAIL!
          ["ABS DSCR (x)", 1.2],
          ["Interest Reserve Runway (mos)", 1.0], // < 1.5 FAIL
          ["Remaining ARD Term (yrs)", 0.5], // < 1.0 FAIL
          [],
          ["Market / MSA", "Passings (000s)", "Subscribers (000s)", "Share (%)", "Overbuilder Overlap (%)"],
          ["Single Metro Hub", 300, 39, 60.0, 75.0],
          ["Secondary Metro", 200, 26, 40.0, 70.0],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "distressed_ftth.xlsx");
    const report = auditFiberBroadbandAbs(wb);
    expect(report.overallStatus).toBe("FAIL");
    expect(report.metrics.fiberScore).toBeLessThanOrEqual(40);
    expect(report.metrics.fiberGrade).toBe("F");
    expect(report.checks.find((c) => c.id === "FTTH-01A")?.status).toBe("FAIL");
    expect(report.checks.find((c) => c.id === "FTTH-03A")?.status).toBe("FAIL");
    expect(report.checks.find((c) => c.id === "FTTH-03D")?.status).toBe("FAIL");
    expect(report.checks.find((c) => c.id === "FTTH-04C")?.status).toBe("FAIL");
  });

  test("3. Fail-Closed Formula Error Gate, Subs > Passings Bounds Gate & Telecom Tower / Dietary Fiber Rejection", async () => {
    // Reject telecom tower-only ABS cleanly
    const towerWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Tower_ABS",
          rows: [
            ["Crown Castle Telecom Tower ABS Trust ($M)", "FY2026"],
            ["Macro Tower Sites", 40000],
            ["Tenancy Ratio (x)", 2.3],
            ["Ground-Lease Control (%)", 85],
            ["ABS DSCR (x)", 2.8],
          ],
        },
      ]),
      "tower_only.xlsx",
    );
    expect(auditFiberBroadbandAbs(towerWb).overallStatus).toBe("INCOMPLETE");

    // Reject dietary/textile fiber cleanly
    const foodWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Dietary_Fiber",
          rows: [
            ["Soluble Dietary Fiber Nutrition Portfolio ($M)", "FY2026"],
            ["Total Revenue ($M)", 400],
            ["EBITDA ($M)", 120],
            ["Debt ($M)", 200],
          ],
        },
      ]),
      "dietary.xlsx",
    );
    expect(auditFiberBroadbandAbs(foodWb).overallStatus).toBe("INCOMPLETE");

    // Formula error + Subs > Passings fail closed
    const badWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "FTTH_Err",
          rows: [
            ["FTTH Fiber Broadband ABS Trust ($M)", "Q4 2026"],
            ["Ending Fiber Passings (000s)", 100],
            ["Ending Active Subscribers (000s)", 120], // Impossible: Subs > Passings!
            ["Total ABS Debt ($M)", { formula: "=1/0", value: "#DIV/0!" }],
          ],
        },
      ]),
      "ftth_err.xlsx",
    );
    const badRep = auditFiberBroadbandAbs(badWb);
    expect(badRep.overallStatus).toBe("FAIL");
    expect(badRep.checks.find((c) => c.id === "FTTH-ERR")?.status).toBe("FAIL");
    expect(badRep.checks.find((c) => c.id === "FTTH-NEG")?.status).toBe("FAIL");
  });

  test("4. Native PDF Extraction Parity & End-to-End CLI `crossfoot fiberabs` with Strict Flag Validation", async () => {
    const mkCell = (raw: string, val: number, isPct = false, colIndex = 0, scale = 1n) => ({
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
      fileName: "frontier_fiber_abs.pdf",
      sha256Hex: "cafe1234",
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [
        {
          id: "t1",
          page: 1,
          title: "Frontier Fiber-to-the-Home (FTTH) ABS Series 2026-1 ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Metric", "Q4 2026"],
          rows: [
            { rowIndex: 1, label: "Ending Fiber Passings (000s)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell("800", 800, false, 0, 1n)] },
            { rowIndex: 2, label: "Ending Active Subscribers (000s)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell("320", 320, false, 0, 1n)] },
            { rowIndex: 3, label: "FTTH Subscriber Penetration (%)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell("40.0%", 40.0, true, 0, 1n)] },
            { rowIndex: 4, label: "Total ABS Debt", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell("960", 960_000_000, false, 0, 1_000_000n)] },
            { rowIndex: 5, label: "ABS DSCR (x)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell("2.40", 2.4, false, 0, 1n)] },
          ],
        },
      ],
      narrativeClaims: [],
      allNumericCells: [],
      warnings: [],
    };
    const pdfRep = auditFiberBroadbandAbs(pdfStub);
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.sourceKind).toBe("PDF");
    expect(formatFiberBroadbandAbsMarkdown(pdfRep)).toContain("Fiber ABS Score **100/100 (A+)**");

    const dir = mkdtempSync(join(tmpdir(), "cf-fiber-cli-"));
    try {
      const inPath = join(dir, "ftth.xlsx");
      const outXlsx = join(dir, "audit.xlsx");
      const outMemo = join(dir, "audit.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "FTTH_ABS",
            rows: [
              ["Ziply FTTH Fiber Broadband ABS Trust ($M)", "Q4 2026"],
              ["Ending Fiber Passings (000s)", 600],
              ["Ending Active Subscribers (000s)", 240],
              ["FTTH Subscriber Penetration (%)", 40.0],
              ["Monthly Subscriber Churn (%)", 1.0],
              ["Total ABS Debt ($M)", 720],
              ["ABS DSCR (x)", 2.3],
            ],
          },
        ]),
      );
      const rc = await runCli(["fiberabs", inPath, "--out-xlsx", outXlsx, "--out-memo", outMemo, "--fail-on-red"]);
      expect(rc).toBe(0);
      expect(existsSync(outXlsx)).toBe(true);
      expect(existsSync(outMemo)).toBe(true);
      expect(readFileSync(outMemo, "utf-8")).toContain("Fiber ABS Score **100/100 (A+)**");

      expect(await runCli(["fiberabs", inPath, "--bogus-flag", "1"])).toBe(1);
      expect(await runCli(["fiberabs", inPath, "--min-penetration-pct", "99"])).toBe(1);
      expect(await runCli(["fiberabs", inPath, "--currency", "XYZ"])).toBe(1);
      expect(await runCli(["fiberabs", inPath, "--out-xlsx", inPath])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. 2,110 Canonical Functions: All 10 new v20.1.0 COM.MICROSOFT.{YEAR,MONTH,DAY,HOUR,MINUTE,SECOND,DATEVALUE,TIMEVALUE,LEN,TRIM} + Unary Broadcast & Single-Pass Guards", () => {
    const ctx: EvalContext = {
      currentSheet: "Model",
      getCellValue: (_s, col, row) => {
        if (col === 1 && row === 1) return { status: "OK", value: 47080 }; // 2028-11-23
        if (col === 1 && row === 2) return { status: "OK", value: 47081 }; // 2028-11-24
        if (col === 2 && row === 1) return { status: "OK", value: "  Alpha  " };
        if (col === 2 && row === 2) return { status: "OK", value: "  Beta   Gamma " };
        return { status: "OK", value: null };
      },
    };

    expect(evaluateFormula("=COM.MICROSOFT.YEAR(DATE(2028,11,23))", ctx)).toEqual({ status: "OK", value: 2028 });
    expect(evaluateFormula("=COM.MICROSOFT.MONTH(DATE(2028,11,23))", ctx)).toEqual({ status: "OK", value: 11 });
    expect(evaluateFormula("=COM.MICROSOFT.DAY(DATE(2028,11,23))", ctx)).toEqual({ status: "OK", value: 23 });
    expect(evaluateFormula("=COM.MICROSOFT.HOUR(TIME(17,38,42))", ctx)).toEqual({ status: "OK", value: 17 });
    expect(evaluateFormula("=COM.MICROSOFT.MINUTE(TIME(17,38,42))", ctx)).toEqual({ status: "OK", value: 38 });
    expect(evaluateFormula("=COM.MICROSOFT.SECOND(TIME(17,38,42))", ctx)).toEqual({ status: "OK", value: 42 });
    expect(evaluateFormula('=COM.MICROSOFT.DATEVALUE("2028-11-23")', ctx)).toEqual({ status: "OK", value: 47080 });
    const tv = evaluateFormula('=COM.MICROSOFT.TIMEVALUE("17:38:42")', ctx);
    expect(tv.status).toBe("OK");
    expect(Number(tv.value)).toBeCloseTo((17 * 3600 + 38 * 60 + 42) / 86400, 10);
    expect(evaluateFormula('=COM.MICROSOFT.LEN("Crossfoot Fiber ABS 2110")', ctx)).toEqual({ status: "OK", value: 24 });
    expect(evaluateFormula('=COM.MICROSOFT.TRIM("  Crossfoot   FTTH   ABS  ")', ctx)).toEqual({ status: "OK", value: "Crossfoot FTTH ABS" });

    // Boolean semantics: LEN/TRIM allow booleans ("TRUE" -> 4 / "TRUE"); Date/Time reject booleans
    expect(evaluateFormula("=COM.MICROSOFT.LEN(TRUE)", ctx)).toEqual({ status: "OK", value: 4 });
    expect(evaluateFormula("=COM.MICROSOFT.TRIM(TRUE)", ctx)).toEqual({ status: "OK", value: "TRUE" });
    expect(evaluateFormula("=COM.MICROSOFT.YEAR(TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.HOUR(TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.DATEVALUE(TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.TIMEVALUE(TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // Unary ARRAYFORMULA broadcast
    const dayArr = evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.DAY(A1:A2))", ctx);
    expect(dayArr.status).toBe("OK");
    expect(dayArr.matrix).toEqual([[23], [24]]);
    const trimArr = evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.TRIM(B1:B2))", ctx);
    expect(trimArr.status).toBe("OK");
    expect(trimArr.matrix).toEqual([["Alpha"], ["Beta Gamma"]]);

    // Single-pass volatile RAND check
    let randCalls = 0;
    const origRand = Math.random;
    Math.random = () => {
      randCalls++;
      return 0.5;
    };
    try {
      const r = evaluateFormula("=COM.MICROSOFT.YEAR(47080+RAND()*0)", ctx);
      expect(r).toEqual({ status: "OK", value: 2028 });
      expect(randCalls).toBe(1);
    } finally {
      Math.random = origRand;
    }
  });
});
