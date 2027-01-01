import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  auditFiberBroadbandAbs,
  detectRowScaleOverride,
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

describe("Round 188 Permanent Red-Team Regression Suite (Crossfoot v20.1.0 — FTTH Fiber ABS #76 & 2,110 Canonical Fns)", () => {
  test("RT188-01: decimal.ts FTTH count/ARPU/penetration/unit overrides + ($K)/($M) not suppressed", () => {
    expect(detectRowScaleOverride("Ending Fiber Passings")).toBe(1n);
    expect(detectRowScaleOverride("Ending Fiber Passings (000s)")).toBe(1_000n);
    expect(detectRowScaleOverride("Ending Active Subscribers (000s)")).toBe(1_000n);
    expect(detectRowScaleOverride("Monthly ARPU ($)")).toBe(1n);
    expect(detectRowScaleOverride("FTTH Subscriber Penetration")).toBe(1n);
    expect(detectRowScaleOverride("Drop Cost per Install ($)")).toBe(1n);
    expect(detectRowScaleOverride("Build Cost per Home Passed ($)")).toBe(1n);
    // Explicit ($K) / ($M) unit-cost rows MUST NOT be suppressed to 1n!
    expect(detectRowScaleOverride("Build Cost per Passing ($K)")).toBeUndefined();
    expect(detectRowScaleOverride("Debt per Passing ($K)")).toBeUndefined();
    expect(detectRowScaleOverride("Build Cost per Passing ($M)")).toBeUndefined();
  });

  test("RT188-02, RT188-03, RT188-04, RT188-06, RT188-08, RT188-10: Reported-vs-computed ties, row-hijacks, negative bounds, labelHasPct, $000s unit costs & year banner", async () => {
    // RT188-02: Materially broken reported metrics MUST FAIL instead of silent PASS
    const brokenWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Broken_Ties",
          rows: [
            ["Metronet FTTH Fiber Broadband ABS Trust ($M)", 2026], // RT188-10: numeric year cell in banner row!
            ["Ending Fiber Passings (000s)", 1000],
            ["Ending Active Subscribers (000s)", 400],
            ["Monthly ARPU ($)", 75],
            ["Residential Broadband Revenue ($M)", 999], // breaks 360M!
            ["Total Fiber Revenue ($M)", 400],
            ["Fiber EBITDA ($M)", 220],
            ["EBITDA Margin (%)", 98.0], // breaks 55%!
            ["Class A-2 Senior Notes ($M)", 1200],
            ["Total ABS Debt ($M)", 1200],
            ["Unrestricted Cash ($M)", 60],
            ["Net ABS Debt ($M)", 500], // breaks 1140M!
            ["Debt per Passing ($)", 100], // breaks $1,200!
            ["Debt per Subscriber ($)", 200], // breaks $3,000!
            ["ABS Net Leverage (x)", 1.5], // breaks 5.18x!
          ],
        },
      ]),
      "broken_ties.xlsx",
    );
    const brokenRep = auditFiberBroadbandAbs(brokenWb);
    expect(brokenRep.overallStatus).toBe("FAIL");
    expect(brokenRep.checks.find((c) => c.id === "FTTH-02A")?.status).toBe("FAIL");
    expect(brokenRep.checks.find((c) => c.id === "FTTH-02B")?.status).toBe("FAIL");
    expect(brokenRep.checks.find((c) => c.id === "FTTH-03A")?.status).toBe("FAIL");
    expect(brokenRep.checks.find((c) => c.id === "FTTH-03B")?.status).toBe("FAIL");
    expect(brokenRep.checks.find((c) => c.id === "FTTH-03C")?.status).toBe("FAIL");

    // RT188-03 + RT188-06 + RT188-08: Net Debt to Fiber EBITDA, Class A-2 Interest Expense, Annual ARPU, raw 1.0% EBITDA margin, $000s cost/passing
    const hijackWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Hijack_Test",
          rows: [
            ["FTTH Fiber Broadband ABS Trust ($M)", "Q4 2026"],
            ["Net Debt to Fiber EBITDA", 5.2], // MUST map to netLeverageX, NOT fiberEbitda!
            ["Class A-2 Interest Expense ($M)", 45], // MUST NOT hijack classA2SeniorNotes!
            ["Annual ARPU ($)", 900], // MUST NOT hijack monthlyArpu!
            ["Monthly ARPU ($)", 75],
            ["Fiber EBITDA ($M)", 220],
            ["EBITDA Margin (%)", 1.0], // RT188-06: stays 1.0%, NOT 100%!
            ["Class A-2 Senior Notes ($M)", 900],
            ["Total ABS Debt ($M)", 900],
            ["Build Cost per Passing ($000s)", 1.9], // RT188-08: $1,900 -> FAIL!
            ["Unlevered Payback (yrs)", -5.0], // RT188-04: negative -> FAIL!
          ],
        },
      ]),
      "hijack.xlsx",
    );
    const hRep = auditFiberBroadbandAbs(hijackWb);
    expect(hRep.metrics.netLeverageX).toBeCloseTo(5.2, 4);
    expect(hRep.metrics.fiberEbitda).toBeCloseTo(220_000_000, -1);
    expect(hRep.metrics.classA2SeniorNotes).toBeCloseTo(900_000_000, -1);
    expect(hRep.metrics.monthlyArpu).toBe(75);
    expect(hRep.metrics.costPerPassing).toBeCloseTo(1900, 4);
    expect(hRep.checks.find((c) => c.id === "FTTH-02C")?.status).toBe("FAIL");
    expect(hRep.checks.find((c) => c.id === "FTTH-02D")?.status).toBe("FAIL");
    expect(hRep.checks.find((c) => c.id === "FTTH-NEG")?.status).toBe("FAIL");
  });

  test("RT188-05, RT188-07, RT188-09, RT188-14: Cable HFC rejection, UK CityFibre support, PDF banner undo & isZeroDash skip, MSA ties & uniform weighting", async () => {
    // RT188-05: Cable HFC/DOCSIS-only MSO rejected as INCOMPLETE
    const cableWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Cable_MSO",
          rows: [
            ["Comcast Coax Cable DOCSIS 3.1 MSO ($M)", "Q4 2026"],
            ["Homes Passed (000s)", 60000],
            ["Broadband Subscribers (000s)", 32000],
            ["Monthly ARPU ($)", 72],
          ],
        },
      ]),
      "comcast.xlsx",
    );
    expect(auditFiberBroadbandAbs(cableWb).overallStatus).toBe("INCOMPLETE");

    // RT188-05: UK CityFibre `fibre` spelling supported!
    const ukWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "CityFibre_UK",
          rows: [
            ["CityFibre UK Fibre Broadband ABS (£M)", "Q4 2026"],
            ["Ending Fibre Passings (000s)", 1000],
            ["Ending Active Subscribers (000s)", 380],
            ["Fibre Penetration (%)", 38.0],
            ["Total Fibre Revenue (£M)", 350],
            ["Fibre EBITDA (£M)", 180],
            ["ABS DSCR (x)", 1.70], // RT188-14: < 1.75x triggers CASH TRAP TRIGGER!
          ],
        },
      ]),
      "cityfibre.xlsx",
    );
    const ukRep = auditFiberBroadbandAbs(ukWb);
    expect(ukRep.currency).toBe("GBP");
    expect(ukRep.overallStatus).toBe("WATCH");
    expect(ukRep.checks.find((c) => c.id === "FTTH-03D")?.detail).toContain("CASH TRAP TRIGGER");

    // RT188-09: MSA per-row share gaming caught, uniform weighting, and duplicate sheet MSA table ignored!
    const msaWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Summary",
          rows: [
            ["FTTH Fiber Broadband ABS Trust ($M)", "Q4 2026"],
            ["Ending Fiber Passings (000s)", 1000],
            ["Ending Active Subscribers (000s)", 400],
            ["FTTH Subscriber Penetration (%)", 40],
            [],
            ["Market / MSA", "Passings (000s)", "Subscribers (000s)", "Share (%)", "Overbuilder Overlap (%)"],
            ["Austin", 900, 360, 50.0, 10.0], // Reported share 50% games true 90% share!
            ["Dallas", 100, 40, 50.0, 90.0],
          ],
        },
        {
          name: "Detail",
          rows: [
            ["Market / MSA", "Passings (000s)", "Share (%)"],
            ["Austin", 900, 90.0],
            ["Dallas", 100, 10.0],
          ],
        },
      ]),
      "msa_test.xlsx",
    );
    const msaRep = auditFiberBroadbandAbs(msaWb, { materiality: 0 });
    expect(msaRep.markets.length).toBe(2); // Detail sheet ignored!
    expect(msaRep.checks.find((c) => c.id === "FTTH-04A")?.status).toBe("FAIL");
    expect(msaRep.checks.find((c) => c.id === "FTTH-04B")?.status).toBe("FAIL"); // True 90% share!

    // RT188-07: PDF banner-scaled count/ARPU undone + isZeroDash skipped
    const mkPdfCell = (raw: string, val: number, isPct: boolean, appliedScale: bigint, scaleSource: "banner" | "none", isZeroDash = false) => ({
      id: `c_${raw}`,
      page: 1,
      rowIndex: 1,
      colIndex: 0,
      rowLabel: raw,
      colHeader: "Value",
      rawText: raw,
      parsed: {
        raw,
        valueMicro: BigInt(Math.round(val * 1e6)),
        displayedValueMicro: BigInt(Math.round(val * 1e6)),
        unitStepMicro: 10_000n,
        scaleMultiplier: 1n,
        displayedDecimals: 2,
        isPercent: isPct,
        isBps: false,
        isZeroDash,
        isNegativeParen: false,
        localeUsed: "US" as const,
        interval: { lo: BigInt(Math.round(val * 1e6)), hi: BigInt(Math.round(val * 1e6)), loInclusive: true, hiInclusive: true },
      },
      bbox: { page: 1, x: 0, y: 0, w: 40, h: 10, pageWidth: 612, pageHeight: 792 },
      appliedScale,
      scaleSource,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      extractionConfidence: "EXACT" as const,
    });
    const pdfStub: PdfExtractionResult = {
      fileName: "pdf_rt188.pdf",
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
          title: "Metronet FTTH Fiber ABS Trust ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Metric", "Value"],
          rows: [
            { rowIndex: 1, label: "Ending Fiber Passings (000s)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkPdfCell("800", 800_000_000, false, 1_000_000n, "banner")] },
            { rowIndex: 2, label: "Ending Active Subscribers (000s)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkPdfCell("320", 320_000_000, false, 1_000_000n, "banner")] },
            { rowIndex: 3, label: "Monthly ARPU ($)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkPdfCell("—", 0, false, 1n, "none", true)] },
            { rowIndex: 4, label: "Total ABS Debt", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkPdfCell("960", 960_000_000, false, 1_000_000n, "banner")] },
          ],
        },
      ],
      narrativeClaims: [],
      allNumericCells: [],
      warnings: [],
    };
    const pRep = auditFiberBroadbandAbs(pdfStub);
    expect(pRep.metrics.endingPassings).toBe(800_000);
    expect(pRep.metrics.endingSubscribers).toBe(320_000);
    expect(pRep.metrics.monthlyArpu).toBeUndefined(); // zero-dash skipped!
    expect(pRep.metrics.debtPerPassing).toBeCloseTo(1200, 4);
  });

  test("RT188-11, RT188-12, RT188-13, RT188-15: Clean UNSUPPORTED broadcast, Infinity #NUM! parity, auto-detected JPY CLI threshold & safeText engineVersion", async () => {
    // RT188-11 & RT188-12: Clean UNSUPPORTED & Infinity parity on COM.MICROSOFT.LEN/TRIM
    const ctx: EvalContext = {
      currentSheet: "Model",
      getCellValue: (_s, col, row) => {
        if (col === 1 && row === 7) return { status: "UNSUPPORTED", reason: "mock", matrix: [[1]] } as unknown as { status: "UNSUPPORTED"; reason: string };
        if (col === 1 && row === 9) return { status: "OK", value: Number.POSITIVE_INFINITY };
        return { status: "OK", value: null };
      },
    };
    const unsup = evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.YEAR(A7))", ctx);
    expect(unsup).toEqual({ status: "UNSUPPORTED", reason: "mock" });
    expect("matrix" in unsup).toBe(false);
    expect("errorCode" in unsup).toBe(false);

    expect(evaluateFormula("=COM.MICROSOFT.LEN(A9)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=COM.MICROSOFT.TRIM(A9)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });

    // RT188-13: Auto-detected JPY model accepts --max-cost-passing 150000 without explicit --currency JPY!
    const dir = mkdtempSync(join(tmpdir(), "cf-rt188-jpy-"));
    try {
      const p = join(dir, "jpy_ftth.xlsx");
      writeFileSync(
        p,
        buildCleanXlsxBytes([
          {
            name: "Japan_FTTH",
            rows: [
              ["NTT FTTH Fiber Broadband ABS Trust (¥M)", "Q4 2026"],
              ["Ending Fiber Passings (000s)", 500],
              ["Ending Active Subscribers (000s)", 200],
              ["Build Cost per Passing (¥)", 120000],
              ["ABS DSCR (x)", 2.2],
            ],
          },
        ]),
      );
      const rc = await runCli(["fiberabs", p, "--max-cost-passing", "150000", "--json"]);
      expect(rc).toBe(0);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }

    // RT188-15: safeText on engineVersion prevents formula injection in exporter
    const expWb = await parseXlsxBytes(
      exportFiberBroadbandAbsAuditXlsx({
        engineVersion: "=1+1",
        sourceName: "t.xlsx",
        sourceKind: "XLSX",
        currency: "USD",
        periodLabel: "Q4",
        overallStatus: "PASS",
        passCount: 0,
        watchCount: 0,
        failCount: 0,
        metrics: { fiberScore: 100, fiberGrade: "A+" },
        markets: [],
        checks: [],
        warnings: [],
        summary: "PASS",
      }),
      "safe.xlsx",
    );
    expect(expWb.sheets[0]!.cells.get("B1")?.cachedValue).toBe("v=1+1");
  });
});
