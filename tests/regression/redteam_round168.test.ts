import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  detectRowScaleOverride,
  parseFinancialNumber,
  runMsrValuationAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportMsrValuationAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Round 168 Red-Team Regression Lock (RT168-01..RT168-25 — MSR Valuation #56 + 1,910 Canonical Functions)", () => {
  test("RT168-01 + RT168-02 + RT168-03 + RT168-04 + RT168-13: Reported vs computed TNW Ratio (MSR-10D) & Hedge Ratio (MSR-12C), strict Net Fee Revenue (MSR-04), Facility Limit match & FAIL grade < A+", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "MSR",
          rows: [
            ["Apex MSR Valuation", 2026], // RT168-11: title row year must NOT hijack msrFairValue!
            ["All monetary amounts in USD millions ($M)", "USD"],
            ["Total Servicing UPB ($M)", 25_000],
            ["MSR Fair Value ($M)", 362.5],
            ["Gross Servicing Fee (bps)", 30],
            ["Excess Servicing Strip (bps)", 5],
            ["Net Servicing Fee (bps)", 25],
            ["Annual Net Servicing Fee Revenue ($M)", 75.0], // RT168-03: overstated (matches gross 75, breaks net 62.5!)
            ["Servicing Advances ($M)", 120.0],
            ["Servicing Advance Facility Limit ($M)", 90.0], // RT168-04: must match advanceFacilityCapacity!
            ["Tangible Net Worth ($M)", 180.0],
            ["Total Assets ($M)", 1_200.0],
            ["Tangible Net Worth Ratio (%)", { value: 0.25, styleIdx: 4 }], // RT168-01: 25% reported vs 15% computed!
            ["MSR DV01 ($K)", 1_000],
            ["Swap Hedge DV01 ($K)", -900],
            ["Net Portfolio DV01 ($K)", 100],
            ["Hedge Ratio (%)", { value: 0.5, styleIdx: 4 }], // RT168-02: 50% reported vs 90% computed!
          ],
        },
      ]),
      "rt168_fraud.xlsx",
    );
    const rep = runMsrValuationAudit(wb);
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.metrics.msrFairValue).toBeCloseTo(362_500_000, 0);
    expect(rep.metrics.msrScore).toBeLessThanOrEqual(40);
    expect(rep.metrics.msrGrade).not.toBe("A+");
    expect(rep.checks.find((c) => c.id === "MSR-04")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "MSR-10D")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "MSR-12C")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "MSR-13B")?.status).toBe("FAIL");
  });

  test("RT168-05 + RT168-08: Multiple cohort schedules ('Agency / Cohort' + Vintage), no double-summing, per-cohort UPB×Price=FV (MSR-14C) & decimal-ratio cohort sheet", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Summary",
          rows: [
            ["Mortgage-Servicing Rights Valuation ($M)", "Q4 2026"],
            ["Total Servicing UPB ($M)", 25_000],
            ["MSR Fair Value ($M)", 362.5],
          ],
        },
        {
          name: "Cohorts_By_Agency",
          rows: [
            ["Agency / Cohort", "UPB ($M)", "Price (% UPB)", "MSR Fair Value ($M)"],
            ["FNMA", 15_000, 0.0145, 217.5],
            ["FHLMC", 10_000, 0.0145, 145.0],
          ],
        },
        {
          name: "Cohorts_By_Vintage",
          rows: [
            ["Vintage", "UPB ($M)", "Price (% UPB)", "MSR Fair Value ($M)"],
            ["2021 Vintage", 15_000, 0.015, 300.0], // Plugged (+75M)
            ["2022 Vintage", 10_000, 0.01375, 62.5], // Plugged (-75M) -> sum still 362.5M!
          ],
        },
      ]),
      "rt168_cohorts.xlsx",
    );
    const rep = runMsrValuationAudit(wb);
    // Both schedules recognized (4 cohort rows across 2 tables), NO double-summing on MSR-14A / MSR-14B!
    expect(rep.metrics.cohortCount).toBe(4);
    expect(rep.checks.find((c) => c.id === "MSR-14A")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.id === "MSR-14B")?.status).toBe("PASS");
    // Per-cohort valuation break on Vintage schedule caught by MSR-14C!
    expect(rep.checks.find((c) => c.id === "MSR-14C")?.status).toBe("FAIL");
    expect(rep.cohorts[0]!.pricePctUpb).toBeCloseTo(1.45, 2);
  });

  test("RT168-06 + RT168-10 + RT168-11 + RT168-12: Non-USD JPY omits $2.5M USD floor, MSR-NEG catches negative begFv/additions/ancillary, non-Western scale & single-row scale isolation", async () => {
    const jpyWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "MSR_JPY",
          rows: [
            ["Mortgage-Servicing Rights Valuation (JPY)", "Q4 2026"],
            ["Total Servicing UPB (JPY B)", 2_500],
            ["MSR Fair Value (JPY B)", 35],
            ["Tangible Net Worth (JPY B)", 10],
            ["MSR DV01 ($K)", 500], // Must NOT hijack sheet scale!
            ["Loan Count Reserve ($M)", 500], // Must NOT hijack loanCount!
          ],
        },
      ]),
      "rt168_jpy.xlsx",
    );
    const jpyRep = runMsrValuationAudit(jpyWb);
    expect(jpyRep.currency).toBe("JPY");
    expect(jpyRep.metrics.totalUpb).toBeCloseTo(2_500_000_000_000, 0);
    expect(jpyRep.metrics.loanCount).toBeUndefined();
    const msr10a = jpyRep.checks.find((c) => c.id === "MSR-10A");
    expect(msr10a?.status).toBe("PASS");
    // Exact 25 bps proportional floor (6.25B JPY) without US $2.5M fixed floor!
    expect(msr10a?.expectedValue).toBeCloseTo(6_250_000_000, 0);
    expect(jpyRep.warnings.some((w) => /Non-USD portfolio \(JPY\)/i.test(w))).toBe(true);

    // Negative Beginning MSR Fair Value & Ancillary Fee Revenue caught by MSR-NEG
    const negWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "MSR_Neg",
          rows: [
            ["Mortgage-Servicing Rights Valuation ($M)", "Q4 2026"],
            ["Total Servicing UPB ($M)", 10_000],
            ["Beginning MSR Fair Value ($M)", -100],
            ["MSR Additions ($M)", -50],
            ["Ancillary Fee Revenue ($M)", -10],
            ["MSR Fair Value ($M)", 140],
          ],
        },
      ]),
      "rt168_neg.xlsx",
    );
    const negRep = runMsrValuationAudit(negWb);
    expect(negRep.checks.find((c) => c.id === "MSR-NEG")?.status).toBe("FAIL");
    expect(negRep.metrics.msrScore).toBeLessThanOrEqual(40);
  });

  test("RT168-07 + RT168-08 + RT168-09: PDF costPerLoan ('$180.00'), mixed-scale 'MSR DV01 ($K)' under $M banner & PDF decimal-ratio normalization", () => {
    const mkNum = (raw: string, bannerScale: bigint) => parseFinancialNumber(raw, { bannerScale })!;
    const mkRow = (rowIndex: number, label: string, rawText: string, bannerScale: bigint) => ({
      rowIndex,
      label,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      cells: [
        {
          id: `c-${rowIndex}`,
          page: 1,
          tableId: "t1",
          rowIndex,
          colIndex: 1,
          rowLabel: label,
          colHeader: "Value",
          rawText,
          parsed: mkNum(rawText, bannerScale),
          bbox: { page: 1, x: 300, y: 20 + rowIndex * 14, w: 80, h: 12, pageWidth: 612, pageHeight: 792 },
          appliedScale: bannerScale,
          scaleSource: (bannerScale > 1n ? "banner" : "row_override") as "banner" | "row_override",
          isSubtotal: false,
          isTotal: false,
          underlineKind: "none" as const,
          extractionConfidence: "EXACT" as const,
        },
      ],
    });
    const rows = [
      mkRow(0, "Total Servicing UPB ($M)", "10,000.0", 1_000_000n),
      mkRow(1, "Serviced Loan Count", "50,000", 1n),
      mkRow(2, "MSR Fair Value ($M)", "145.0", 1_000_000n),
      mkRow(3, "MSR Market Price (% of UPB)", "0.0145", 1n), // Unformatted decimal ratio!
      mkRow(4, "Cost-to-Service per Loan ($)", "$180.00", 1n), // Currency-prefixed per-loan cost!
      mkRow(5, "Direct Servicing Cost ($M)", "9.0", 1_000_000n),
      mkRow(6, "MSR DV01 ($K)", "1,200", 1_000_000n), // Mixed scale under $M banner!
      mkRow(7, "Swap Hedge DV01 ($K)", "-1,080", 1_000_000n),
      mkRow(8, "Net Portfolio DV01 ($K)", "120", 1_000_000n),
    ];
    const pdf: PdfExtractionResult = {
      fileName: "msr_mixed.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      narrativeClaims: [],
      allNumericCells: rows.flatMap((r) => r.cells),
      warnings: [],
      tables: [
        {
          id: "t1",
          page: 1,
          title: "Mortgage-Servicing Rights Valuation ($ in millions)",
          bannerScale: 1_000_000n,
          bannerText: "Mortgage-Servicing Rights Valuation ($ in millions)",
          headers: ["Metric", "Value"],
          rows,
        },
      ],
    };
    const rep = runMsrValuationAudit(pdf);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.costPerLoan).toBeCloseTo(180, 2);
    expect(rep.metrics.msrPricePctUpb).toBeCloseTo(1.45, 2);
    expect(rep.metrics.msrDv01).toBeCloseTo(1_200_000, 0);
    expect(rep.checks.find((c) => c.id === "MSR-02A")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.id === "MSR-06")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.id === "MSR-12A")?.status).toBe("PASS");
  });

  test("RT168-14 + RT168-15: detectRowScaleOverride protects monetary MSR rows while exempting per-loan unit costs", () => {
    const mustKeepScale = [
      "Servicing Multiple Premium",
      "Servicing Multiple Collateral",
      "MSR Valuation Multiple Equity",
      "Loan Count Penalty",
      "Loan Count Reimbursement",
      "Total Cost-to-Service",
      "Deferred Cost-to-Service Amortization",
      "Cost-to-Service Reimbursement",
      "Cost-to-Service Subsidy",
      "Tangible Net Worth Ratio Surplus",
      "Hedge Ratio Collateral",
      "MSR Advance Rate Cushion",
      "Gross Servicing Fee (bps) Reimbursement",
    ];
    for (const lbl of mustKeepScale) {
      expect(detectRowScaleOverride(lbl)).toBeUndefined();
    }
    expect(detectRowScaleOverride("Cost-to-Service per Loan ($)")).toBe(1n);
    expect(detectRowScaleOverride("Direct Servicing Cost ($/loan)")).toBe(1n);
    expect(detectRowScaleOverride("MSR Valuation Multiple (x)")).toBe(1n);
    expect(detectRowScaleOverride("Serviced Loan Count")).toBe(1n);
    expect(detectRowScaleOverride("Net Servicing Fee (bps)")).toBe(1n);
  });

  test("RT168-16..RT168-22: COM.MICROSOFT.{SUMIFS,COUNTIFS,AVERAGEIFS,IFERROR,FORECAST.LINEAR,FORECAST.ETS} overflow, 1x1 criteria, lazy IFERROR, ARRAYFORMULA bool, single-read OFFSET & error criteria", () => {
    let e1Reads = 0;
    let errFallbackCalls = 0;
    const grid = new Map<string, number | string>([
      ["S1!1,1", "Eng"],
      ["S1!1,2", "Eng"],
      ["S1!1,3", "Ops"],
      ["S1!2,1", 100],
      ["S1!2,2", 200],
      ["S1!2,3", 300],
      ["S1!3,1", 1],
      ["S1!3,2", 2],
      ["S1!3,3", 3],
      ["S1!3,4", 4],
      ["S1!4,1", 10],
      ["S1!4,2", 20],
      ["S1!4,3", 30],
      ["S1!4,4", 40],
      ["S1!5,1", 0],
      ["S1!5,2", "Eng"],
      ["S1!6,1", 1e308],
      ["S1!6,2", 1e308],
      ["S1!6,3", -1e308],
      ["S1!7,1", Infinity],
    ]);
    const ctx: EvalContext = {
      currentSheet: "S1",
      getSheetIndex: (sh) => (sh === "S1" ? 0 : sh === "S2" ? 1 : undefined),
      getCellValue: (sh, c, r) => {
        if (sh === "S1" && c === 5 && r === 1) e1Reads++;
        if (sh === "S1" && c === 1 && r === 4) return { status: "ERROR", errorCode: "#DIV/0!" };
        if (sh === "S1" && c === 2 && r === 4) return { status: "OK", value: 99 };
        return { status: "OK", value: grid.get(`${sh}!${c},${r}`) ?? null };
      },
      resolveDefinedName: (name) => {
        const up = name.toUpperCase();
        if (up === "VOL_FALLBACK") {
          errFallbackCalls++;
          return "42";
        }
        if (up === "BAD3D") return "S1:S2!A1:A2";
        return undefined;
      },
    };

    // RT168-16: SUMIFS non-finite & balanced overflow
    expect(evaluateFormula('=COM.MICROSOFT.SUMIFS(G1:G1,A1:A1,"Eng")', ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula('=COM.MICROSOFT.SUMIFS(F1:F2,A1:A2,"Eng")', ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula('=COM.MICROSOFT.SUMIFS(F1:F3,C1:C3,">=1")', ctx)).toEqual({ status: "OK", value: 1e308 });

    // RT168-17: COUNTIFS non-finite
    expect(evaluateFormula('=COM.MICROSOFT.COUNTIFS(G1:G1,">0")', ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });

    // RT168-18: Bare 1x1 criteria range unwraps cleanly & multi-cell criteria rejects with #VALUE!
    expect(evaluateFormula("=COM.MICROSOFT.COUNTIFS(A1:A3,E2:E2)", ctx)).toEqual({ status: "OK", value: 2 });
    expect(evaluateFormula("=COM.MICROSOFT.SUMIFS(B1:B3,A1:A3,E2:E2)", ctx)).toEqual({ status: "OK", value: 300 });
    expect(evaluateFormula("=COM.MICROSOFT.AVERAGEIFS(B1:B3,A1:A3,E2:E2)", ctx)).toEqual({ status: "OK", value: 150 });
    expect(evaluateFormula("=COM.MICROSOFT.SUMIFS(B1:B3,A1:A3,A1:A2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // RT168-19: Lazy COM.MICROSOFT.IFERROR never probes untaken fallback branch!
    errFallbackCalls = 0;
    expect(evaluateFormula("=COM.MICROSOFT.IFERROR(10,VOL_FALLBACK)", ctx)).toEqual({ status: "OK", value: 10 });
    expect(errFallbackCalls).toBe(0);
    expect(evaluateFormula("=COM.MICROSOFT.IFERROR(10,BAD3D)", ctx)).toEqual({ status: "OK", value: 10 });
    expect(evaluateFormula("=COM.MICROSOFT.IFERROR(1/0,BAD3D)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // RT168-20: ARRAYFORMULA(COM.MICROSOFT.FORECAST.LINEAR(VSTACK(5,TRUE), ...)) flags TRUE as #VALUE!
    const arrFcl = evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.FORECAST.LINEAR(VSTACK(5,TRUE),D1:D4,C1:C4))", ctx);
    expect(arrFcl.status).toBe("OK");
    expect(arrFcl.matrix?.[0]?.[0]).toBe(50);
    expect(arrFcl.matrixErrors?.["1,0"]).toBe("#VALUE!");

    // RT168-21: Single-read OFFSET in SUMIFS & FORECAST.LINEAR + INDIRECT missing sheet -> #REF!
    e1Reads = 0;
    expect(evaluateFormula('=COM.MICROSOFT.SUMIFS(OFFSET(B1,E1,0,3,1),A1:A3,"Eng")', ctx)).toEqual({ status: "OK", value: 300 });
    expect(e1Reads).toBe(1);
    e1Reads = 0;
    expect(evaluateFormula("=COM.MICROSOFT.FORECAST.LINEAR(5,OFFSET(D1,E1,0,4,1),C1:C4)", ctx)).toEqual({ status: "OK", value: 50 });
    expect(e1Reads).toBe(1);
    expect(evaluateFormula('=COM.MICROSOFT.SUMIFS(INDIRECT("Missing!A1:A3"),A1:A3,"Eng")', ctx)).toEqual({ status: "ERROR", errorCode: "#REF!" });

    // RT168-22: Error-string criteria matches consistently across COUNTIFS, SUMIFS & AVERAGEIFS!
    expect(evaluateFormula('=COM.MICROSOFT.COUNTIFS(A1:A4,"#DIV/0!")', ctx)).toEqual({ status: "OK", value: 1 });
    expect(evaluateFormula('=COM.MICROSOFT.SUMIFS(B1:B4,A1:A4,"#DIV/0!")', ctx)).toEqual({ status: "OK", value: 99 });
    expect(evaluateFormula('=COM.MICROSOFT.AVERAGEIFS(B1:B4,A1:A4,"#DIV/0!")', ctx)).toEqual({ status: "OK", value: 99 });
  });

  test("RT168-24: CLI `crossfoot msr` enforces aligned bounds (max-dq60-pct <= 8.0, min-net-worth-ratio-pct >= 6.0) & decimal .5 materiality", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-rt168-cli-"));
    try {
      const p = join(dir, "msr.xlsx");
      writeFileSync(
        p,
        buildCleanXlsxBytes([
          {
            name: "MSR",
            rows: [
              ["Mortgage-Servicing Rights Valuation ($M)", "Q4 2026"],
              ["Total Servicing UPB ($M)", 10_000],
              ["MSR Fair Value ($M)", 140],
              ["MSR Market Price (% of UPB)", "1.40%"],
            ],
          },
        ]),
      );
      expect(await runCli(["msr", p, "--max-dq60-pct", "12"])).toBe(1);
      expect(await runCli(["msr", p, "--min-net-worth-ratio-pct", "3"])).toBe(1);
      expect(await runCli(["msr", p, "--materiality", ".5"])).toBe(0);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
