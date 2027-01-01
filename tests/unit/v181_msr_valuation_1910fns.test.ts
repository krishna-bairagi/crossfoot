import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  parseFinancialNumber,
  renderMsrValuationMarkdown,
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

function buildHealthyMsrWorkbookBytes(): Uint8Array {
  return buildCleanXlsxBytes([
    {
      name: "MSR_Valuation",
      rows: [
        ["Apex Mortgage Servicing Corp — Q4 2026 MSR Valuation & FHFA Eligibility", "Q4 2026"],
        ["All monetary amounts in USD millions ($M) unless otherwise noted", "USD"],
        ["Total Servicing UPB ($M)", { value: 25_000, styleIdx: 7 }],
        ["Agency UPB ($M)", { value: 22_000, styleIdx: 7 }],
        ["Non-Agency UPB ($M)", { value: 3_000, styleIdx: 7 }],
        ["Serviced Loan Count", { value: 100_000, styleIdx: 8 }],
        ["MSR Fair Value ($M)", { value: 362.5, styleIdx: 7 }],
        ["MSR Market Price (% of UPB)", { value: 0.0145, styleIdx: 4 }],
        ["Gross Servicing Fee (bps)", { value: 30.0, styleIdx: 5 }],
        ["Excess Servicing Strip (bps)", { value: 5.0, styleIdx: 5 }],
        ["Net Servicing Fee (bps)", { value: 25.0, styleIdx: 5 }],
        ["MSR Valuation Multiple (x)", { value: 5.8, styleIdx: 5 }],
        ["Annual Servicing Fee Revenue ($M)", { value: 62.5, styleIdx: 7 }],
        ["Ancillary Fee Revenue ($M)", { value: 6.5, styleIdx: 7 }],
        ["Average Escrow Balance ($M)", { value: 400, styleIdx: 7 }],
        ["Escrow Earnings Credit Rate (%)", { value: 0.045, styleIdx: 4 }],
        ["Escrow Float Income ($M)", { value: 18.0, styleIdx: 7 }],
        ["Total Servicing Revenue ($M)", { value: 87.0, styleIdx: 7 }],
        ["Cost-to-Service per Loan ($)", { value: 180, styleIdx: 7 }],
        ["Direct Servicing Cost ($M)", { value: 18.0, styleIdx: 7 }],
        ["Net Servicing NOI ($M)", { value: 69.0, styleIdx: 7 }],
        ["Beginning MSR Fair Value ($M)", { value: 340.0, styleIdx: 7 }],
        ["MSR Additions ($M)", { value: 45.0, styleIdx: 7 }],
        ["MSR Runoff Amortization ($M)", { value: 28.0, styleIdx: 7 }],
        ["MSR Valuation Adjustment ($M)", { value: 5.5, styleIdx: 7 }],
        ["Drawn MSR Debt ($M)", { value: 217.5, styleIdx: 7 }],
        ["MSR Financing Advance Rate (%)", { value: 0.6, styleIdx: 4 }],
        ["Servicing Advances ($M)", { value: 42.0, styleIdx: 7 }],
        ["Servicing Advance Facility Capacity ($M)", { value: 100.0, styleIdx: 7 }],
        ["Tangible Net Worth ($M)", { value: 180.0, styleIdx: 7 }],
        ["Unrestricted Liquidity ($M)", { value: 45.0, styleIdx: 7 }],
        ["Total Assets ($M)", { value: 1_200.0, styleIdx: 7 }],
        ["Tangible Net Worth Ratio (%)", { value: 0.15, styleIdx: 4 }],
        ["Portfolio WAC (%)", { value: 0.0425, styleIdx: 4 }],
        ["Primary Mortgage Rate PMMS (%)", { value: 0.065, styleIdx: 4 }],
        ["Constant Prepayment Rate CPR (%)", { value: 0.075, styleIdx: 4 }],
        ["60+ Day Delinquency (%)", { value: 0.016, styleIdx: 4 }],
        ["MSR DV01 ($K)", { value: 1_200, styleIdx: 7 }],
        ["Swap Hedge DV01 ($K)", { value: -1_080, styleIdx: 7 }],
        ["Net Portfolio DV01 ($K)", { value: 120, styleIdx: 7 }],
      ],
    },
    {
      name: "Agency_Cohorts",
      rows: [
        ["Agency", "UPB ($M)", "Loans", "WAC (%)", "Net Fee (bps)", "CPR (%)", "Price (% UPB)", "MSR Fair Value ($M)"],
        ["Fannie Mae (FNMA)", 12_000, 48_000, { value: 0.041, styleIdx: 4 }, 25.0, { value: 0.07, styleIdx: 4 }, { value: 0.0145, styleIdx: 4 }, 174.0],
        ["Freddie Mac (FHLMC)", 6_000, 24_000, { value: 0.042, styleIdx: 4 }, 25.0, { value: 0.072, styleIdx: 4 }, { value: 0.0145, styleIdx: 4 }, 87.0],
        ["Ginnie Mae (GNMA)", 4_000, 16_000, { value: 0.046, styleIdx: 4 }, 28.0, { value: 0.088, styleIdx: 4 }, { value: 0.0155, styleIdx: 4 }, 62.0],
        ["Non-Agency Jumbo", 3_000, 12_000, { value: 0.044, styleIdx: 4 }, 22.0, { value: 0.08, styleIdx: 4 }, { value: 0.013167, styleIdx: 4 }, 39.5],
      ],
    },
  ]);
}

function buildDistressedMsrWorkbookBytes(): Uint8Array {
  return buildCleanXlsxBytes([
    {
      name: "MSR_Valuation",
      rows: [
        ["Distressed MSR Servicer — Q4 2026 Valuation", "Q4 2026"],
        ["All monetary amounts in USD millions ($M)", "USD"],
        ["Total Servicing UPB ($M)", { value: 20_000, styleIdx: 7 }],
        ["Agency UPB ($M)", { value: 18_000, styleIdx: 7 }],
        ["Non-Agency UPB ($M)", { value: 1_000, styleIdx: 7 }],
        ["MSR Fair Value ($M)", { value: 250.0, styleIdx: 7 }],
        ["MSR Market Price (% of UPB)", { value: 0.014, styleIdx: 4 }],
        ["Gross Servicing Fee (bps)", { value: 30.0, styleIdx: 5 }],
        ["Excess Servicing Strip (bps)", { value: 5.0, styleIdx: 5 }],
        ["Net Servicing Fee (bps)", { value: 22.0, styleIdx: 5 }],
        ["Beginning MSR Fair Value ($M)", { value: 260.0, styleIdx: 7 }],
        ["MSR Additions ($M)", { value: 20.0, styleIdx: 7 }],
        ["MSR Runoff Amortization ($M)", { value: 15.0, styleIdx: 7 }],
        ["Drawn MSR Debt ($M)", { value: 225.0, styleIdx: 7 }],
        ["MSR Financing Advance Rate (%)", { value: 0.65, styleIdx: 4 }],
        ["Servicing Advances ($M)", { value: 120.0, styleIdx: 7 }],
        ["Servicing Advance Facility Capacity ($M)", { value: 90.0, styleIdx: 7 }],
        ["Tangible Net Worth ($M)", { value: 30.0, styleIdx: 7 }],
        ["Unrestricted Liquidity ($M)", { value: 4.0, styleIdx: 7 }],
        ["Total Assets ($M)", { value: 800.0, styleIdx: 7 }],
        ["60+ Day Delinquency (%)", { value: 0.095, styleIdx: 4 }],
        ["MSR DV01 ($K)", { value: 1_000, styleIdx: 7 }],
        ["Swap Hedge DV01 ($K)", { value: 400, styleIdx: 7 }],
        ["Net Portfolio DV01 ($K)", { value: 1_400, styleIdx: 7 }],
        ["Broken Audit Formula", { formula: "=1/0" }],
      ],
    },
  ]);
}

describe("Crossfoot v18.1.0 — Super-Engine #56 (Mortgage-Servicing Rights [MSR] Valuation & Agency Covenants) + 1,910 Canonical Functions!", () => {
  test("1. Healthy $25B MSR servicer scores 100/100 (A+) PASS & exports live-formula 2-tab .xlsx + memo", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const wb = await parseXlsxBytes(buildHealthyMsrWorkbookBytes(), "apex_msr_q4_2026.xlsx");
    const report = runMsrValuationAudit(wb);

    expect(report.overallStatus).toBe("PASS");
    expect(report.failCount).toBe(0);
    expect(report.warningCount).toBe(0);
    expect(report.metrics.msrScore).toBe(100);
    expect(report.metrics.msrGrade).toBe("A+");
    expect(report.metrics.totalUpb).toBeCloseTo(25_000_000_000, 0);
    expect(report.metrics.msrFairValue).toBeCloseTo(362_500_000, 0);
    expect(report.metrics.msrMultipleX).toBeCloseTo(5.8, 2);
    expect(report.metrics.escrowFloatIncome).toBeCloseTo(18_000_000, 0);
    expect(report.metrics.netServicingNoi).toBeCloseTo(69_000_000, 0);
    expect(report.metrics.advanceRatePct).toBeCloseTo(60.0, 2);
    expect(report.metrics.hedgeRatioPct).toBeCloseTo(90.0, 2);
    expect(report.metrics.cohortCount).toBe(4);
    expect(report.checks.length).toBeGreaterThanOrEqual(16);

    const md = renderMsrValuationMarkdown(report, {
      clientName: "Apex Mortgage Servicing Corp",
      engagementPeriod: "Q4 2026",
      preparedBy: "KB",
      reviewer: "SP",
    });
    expect(md).toContain("Apex Mortgage Servicing Corp");
    expect(md).toContain("100/100 (A+)");
    expect(md).toContain("Fannie Mae");

    const expBytes = exportMsrValuationAuditXlsx(report, { clientName: "Apex MSR", engagementPeriod: "Q4 2026" });
    const expWb = await parseXlsxBytes(expBytes, "msr_audit.xlsx");
    expect(expWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_MSR_Audit", "_Crossfoot_MSR_Cohorts"]);
    const auditSh = expWb.sheets[0]!;
    expect(auditSh.cells.get("B10")?.evaluatedValue).toBe(report.checks.length);
    expect(auditSh.cells.get("B11")?.evaluatedValue).toBe(report.passCount);
    expect(auditSh.cells.get("B13")?.evaluatedValue).toBe(0);
    expect(auditSh.cells.get("B14")?.evaluatedValue).toBe("PASS");
    const cohortSh = expWb.sheets[1]!;
    expect(cohortSh.cells.get("B6")?.staleCheckStatus).toBe("OK");
    expect(Number(cohortSh.cells.get("B6")?.evaluatedValue)).toBeCloseTo(25_000_000_000, 0);
    expect(Number(cohortSh.cells.get("H6")?.evaluatedValue)).toBeCloseTo(362_500_000, 0);
  });

  test("2. Distressed MSR servicer flags UPB/FV breaks, ASC 860-50 roll-forward, 90% margin-call advance rate, FHFA breaches, DQ 9.5%, amplifying DV01 & #DIV/0!", async () => {
    const wb = await parseXlsxBytes(buildDistressedMsrWorkbookBytes(), "distressed_msr.xlsx");
    const report = runMsrValuationAudit(wb);

    expect(report.overallStatus).toBe("FAIL");
    expect(report.metrics.msrScore).toBeLessThanOrEqual(40);
    const byId = new Map(report.checks.map((c) => [c.id, c]));
    expect(byId.get("MSR-01")?.status).toBe("FAIL");
    expect(byId.get("MSR-02A")?.status).toBe("FAIL");
    expect(byId.get("MSR-03")?.status).toBe("FAIL");
    expect(byId.get("MSR-08")?.status).toBe("FAIL");
    expect(byId.get("MSR-09A")?.status).toBe("FAIL");
    expect(byId.get("MSR-09")?.status).toBe("FAIL");
    expect(byId.get("MSR-10A")?.status).toBe("FAIL");
    expect(byId.get("MSR-10B")?.status).toBe("FAIL");
    expect(byId.get("MSR-10C")?.status).toBe("FAIL");
    expect(byId.get("MSR-12B")?.status).toBe("FAIL");
    expect(byId.get("MSR-13A")?.status).toBe("FAIL");
    expect(byId.get("MSR-13B")?.status).toBe("FAIL");
    expect(byId.get("MSR-ERR")?.status).toBe("FAIL");
  });

  test("3. PDF-native MSR valuation report under $M banner + strict non-MSR exclusion guard", async () => {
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
      mkRow(1, "MSR Fair Value ($M)", "140.0", 1_000_000n),
      mkRow(2, "MSR Market Price (% of UPB)", "1.40%", 1n),
      mkRow(3, "Net Servicing Fee (bps)", "25 bps", 1n),
      mkRow(4, "MSR Valuation Multiple", "5.60x", 1n),
      mkRow(5, "Drawn MSR Debt ($M)", "84.0", 1_000_000n),
      mkRow(6, "Tangible Net Worth ($M)", "85.0", 1_000_000n),
      mkRow(7, "Unrestricted Liquidity ($M)", "20.0", 1_000_000n),
      mkRow(8, "Total Assets ($M)", "700.0", 1_000_000n),
    ];
    const pdf: PdfExtractionResult = {
      fileName: "msr_investor_deck.pdf",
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
          title: "Mortgage-Servicing Rights (MSR) Valuation Summary ($ in millions)",
          bannerScale: 1_000_000n,
          bannerText: "Mortgage-Servicing Rights (MSR) Valuation Summary ($ in millions)",
          headers: ["Metric", "Value"],
          rows,
        },
      ],
    };
    const pdfRep = runMsrValuationAudit(pdf);
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.metrics.totalUpb).toBeCloseTo(10_000_000_000, 0);
    expect(pdfRep.metrics.msrFairValue).toBeCloseTo(140_000_000, 0);
    expect(pdfRep.metrics.advanceRatePct).toBeCloseTo(60.0, 2);

    // Non-MSR ELN workbook strictly excluded!
    const elnWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "ELN",
          rows: [
            ["Autocallable Equity-Linked Note", "Q4 2026"],
            ["Knock-In Barrier (%)", 65],
            ["Estimated Initial Value (%)", 96],
          ],
        },
      ]),
      "eln.xlsx",
    );
    expect(runMsrValuationAudit(elnWb).overallStatus).toBe("INCOMPLETE");
  });

  test("4. CLI `crossfoot msr` end-to-end: exports .xlsx + memo, enforces --fail-on-red & strict flag validation", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v181-msr-"));
    try {
      const okPath = join(dir, "healthy_msr.xlsx");
      const badPath = join(dir, "distressed_msr.xlsx");
      const outXlsx = join(dir, "out_msr.xlsx");
      const outMemo = join(dir, "out_msr.md");
      writeFileSync(okPath, buildHealthyMsrWorkbookBytes());
      writeFileSync(badPath, buildDistressedMsrWorkbookBytes());

      const rcOk = await runCli([
        "msr",
        okPath,
        "--max-advance-rate-pct",
        "70",
        "--max-dq60-pct",
        "4",
        "--max-cpr-pct",
        "25",
        "--min-net-worth-ratio-pct",
        "6",
        "--client",
        "Apex MSR Servicer",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(rcOk).toBe(0);
      expect(readFileSync(outMemo, "utf-8")).toContain("Apex MSR Servicer");
      const outWb = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "out_msr.xlsx");
      expect(outWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_MSR_Audit", "_Crossfoot_MSR_Cohorts"]);

      expect(await runCli(["msr", badPath, "--fail-on-red"])).toBe(2);
      expect(await runCli(["msr", okPath, "--bogus-flag", "1"])).toBe(1);
      expect(await runCli(["msr", okPath, "--out-xlsx", okPath])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. 1,910 Canonical Functions: COM.MICROSOFT.{AVERAGEIFS,SUMIFS,COUNTIFS,IFERROR,FORECAST.LINEAR,FORECAST.ETS,FORECAST.ETS.CONFINT,GAMMALN.PRECISE,MODE.MULT,MUNIT} parity, single-pass volatile & 3D guards", () => {
    let volCalls = 0;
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
      ["S1!5,1", 5],
    ]);
    const ctx: EvalContext = {
      currentSheet: "S1",
      getSheetIndex: (sh) => (sh === "S1" ? 0 : sh === "S2" ? 1 : undefined),
      getCellValue: (sh, c, r) => ({ status: "OK", value: grid.get(`${sh}!${c},${r}`) ?? null }),
      resolveDefinedName: (name) => {
        const up = name.toUpperCase();
        if (up === "VOL_N") {
          volCalls++;
          return volCalls === 1 ? "5" : "-9";
        }
        if (up === "BAD3D") return "S1:S2!A1:A2";
        return undefined;
      },
    };

    expect(evaluateFormula('=COM.MICROSOFT.AVERAGEIFS(B1:B3,A1:A3,"Eng")', ctx)).toEqual({ status: "OK", value: 150 });
    expect(evaluateFormula('=COM.MICROSOFT.SUMIFS(B1:B3,A1:A3,"Eng")', ctx)).toEqual({ status: "OK", value: 300 });
    expect(evaluateFormula('=COM.MICROSOFT.COUNTIFS(A1:A3,"Eng")', ctx)).toEqual({ status: "OK", value: 2 });
    expect(evaluateFormula("=COM.MICROSOFT.IFERROR(1/0,77)", ctx)).toEqual({ status: "OK", value: 77 });
    expect(evaluateFormula("=COM.MICROSOFT.FORECAST.LINEAR(E1:E1,D1:D4,C1:C4)", ctx)).toEqual({ status: "OK", value: 50 });
    expect(evaluateFormula("=COM.MICROSOFT.FORECAST.ETS(5,D1:D4,C1:C4,0)", ctx)).toEqual({ status: "OK", value: 50 });
    expect(evaluateFormula("=COM.MICROSOFT.FORECAST.ETS.CONFINT(5,D1:D4,C1:C4,0.95,0)", ctx)).toEqual({ status: "OK", value: 0 });
    expect(Number(evaluateFormula("=COM.MICROSOFT.GAMMALN.PRECISE(E1:E1)", ctx).value)).toBeCloseTo(Math.log(24), 10);
    expect(evaluateFormula("=INDEX(COM.MICROSOFT.MODE.MULT(10,20,20,30,30,40),2,1)", ctx)).toEqual({ status: "OK", value: 30 });
    expect(evaluateFormula("=SUM(COM.MICROSOFT.MUNIT(E1:E1))", ctx)).toEqual({ status: "OK", value: 5 });

    // Single-pass volatile & 3D guards
    volCalls = 0;
    expect(evaluateFormula("=SUM(COM.MICROSOFT.MUNIT(VOL_N))", ctx)).toEqual({ status: "OK", value: 5 });
    expect(volCalls).toBe(1);
    expect(evaluateFormula("=COM.MICROSOFT.MUNIT(BAD3D)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=COM.MICROSOFT.SUMIFS(Missing!B1:B3,A1:A3,"Eng")', ctx)).toEqual({ status: "ERROR", errorCode: "#REF!" });
    expect(evaluateFormula('=COM.MICROSOFT.AVERAGEIFS(B1:B3,BAD3D,"Eng")', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.MODE.MULT(BAD3D)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });
});
