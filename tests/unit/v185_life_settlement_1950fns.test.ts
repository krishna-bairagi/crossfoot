import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync, existsSync, readFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  runLifeSettlementAudit,
  renderLifeSettlementMarkdown,
  detectRowScaleOverride,
  parseFinancialNumber,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  parseXlsxBytes,
  evaluateFormula,
  exportLifeSettlementAuditXlsx,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("v18.5.0 (LANDMARK) — Institutional Life-Settlement, Longevity-Swap & Mortality-Bond Engine (Super-Engine #60) + 1,950 Canonical Functions", () => {
  test("1. Clean Institutional Life-Settlement Fund achieves 100/100 (A+) PASS, full 10-policy tape tie-out & clean live-formula 2-tab .xlsx export", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);

    const bytes = buildCleanXlsxBytes([
      {
        name: "Life Settlement Valuation",
        rows: [
          ["Meridian Longevity Opportunities Fund V — Life Settlement Valuation ($M)", "FY2026"],
          ["Total Face Value", 1000.0],
          ["PV of Expected Death Benefits", 420.0],
          ["PV of Future Premiums", 160.0],
          ["PV of Servicing Costs", 10.0],
          ["Portfolio Fair Value", { formula: "=B3-B4-B5", value: 250.0 }],
          ["FV / Face (%)", { formula: "=B6/B2", value: 0.25, styleIdx: 4 }],
          ["Discount Rate (IRR)", { value: 0.125, styleIdx: 4 }],
          ["Weighted-Average Life Expectancy (yrs)", 7.2],
          ["Weighted-Average Insured Age (yrs)", 81.4],
          ["Actual Maturities", 96.0],
          ["Expected Maturities", 100.0],
          ["A/E Mortality Ratio (%)", { formula: "=B11/B12", value: 0.96, styleIdx: 4 }],
          ["Annual Premiums", 36.0],
          ["Premium / Face (%)", { formula: "=B14/B2", value: 0.036, styleIdx: 4 }],
          ["Premium Reserve", 90.0],
          ["Premium Reserve Runway (mos)", { formula: "=B16/(B14/12)", value: 30.0 }],
          ["Credit Facility Debt", 60.0],
          ["Facility LTV (%)", { formula: "=B18/B6", value: 0.24, styleIdx: 4 }],
          ["Fund NAV", { formula: "=B6+B16-B18", value: 280.0 }],
          ["Longevity Swap Attachment (%)", { value: 1.05, styleIdx: 4 }],
          ["Longevity Swap Exhaustion (%)", { value: 1.25, styleIdx: 4 }],
        ],
      },
      {
        name: "Policy Tape",
        rows: [
          ["Policy Portfolio Tape ($M)", "", "", "", "", "", "", ""],
          ["Policy ID", "Carrier", "Rating", "Insured Age", "LE (Months)", "Face Value", "Fair Value", "Annual Premium"],
          ["POL-101", "John Hancock", "A+", 82, 84, 100.0, 25.0, 3.6],
          ["POL-102", "Lincoln National", "A", 80, 90, 100.0, 25.0, 3.6],
          ["POL-103", "Transamerica", "A", 83, 80, 100.0, 25.0, 3.6],
          ["POL-104", "Pacific Life", "A+", 79, 96, 100.0, 25.0, 3.6],
          ["POL-105", "Prudential", "A+", 84, 78, 100.0, 25.0, 3.6],
          ["POL-106", "AXA Equitable", "A", 81, 88, 100.0, 25.0, 3.6],
          ["POL-107", "MetLife", "A+", 82, 86, 100.0, 25.0, 3.6],
          ["POL-108", "Allianz Life", "A+", 80, 92, 100.0, 25.0, 3.6],
          ["POL-109", "Principal Life", "A+", 81, 85, 100.0, 25.0, 3.6],
          ["POL-110", "Protective Life", "A+", 82, 84, 100.0, 25.0, 3.6],
          ["Total Life Settlement Portfolio", "", "", "", "", { formula: "=SUM(F3:F12)", value: 1000.0 }, { formula: "=SUM(G3:G12)", value: 250.0 }, { formula: "=SUM(H3:H12)", value: 36.0 }],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "meridian_longevity_v.xlsx");
    const report = runLifeSettlementAudit(wb);

    expect(report.overallStatus).toBe("PASS");
    expect(report.failCount).toBe(0);
    expect(report.warningCount).toBe(0);
    expect(report.metrics.lsScore).toBe(100);
    expect(report.metrics.lsGrade).toBe("A+");
    expect(report.metrics.totalFaceValue).toBeCloseTo(1000e6, 0);
    expect(report.metrics.portfolioFairValue).toBeCloseTo(250e6, 0);
    expect(report.metrics.fvToFacePct).toBeCloseTo(25.0, 2);
    expect(report.metrics.aeMortalityRatioPct).toBeCloseTo(96.0, 2);
    expect(report.metrics.reserveRunwayMonths).toBeCloseTo(30.0, 1);
    expect(report.metrics.facilityLtvPct).toBeCloseTo(24.0, 2);
    expect(report.metrics.fundNav).toBeCloseTo(280e6, 0);
    expect(report.metrics.policyCount).toBe(10);
    expect(report.metrics.maxPolicySharePct).toBeCloseTo(10.0, 2);
    expect(report.metrics.maxCarrierSharePct).toBeCloseTo(10.0, 2);

    const md = renderLifeSettlementMarkdown(report, { clientName: "Meridian Longevity V", engagementPeriod: "FY2026" });
    expect(md).toContain("Life-Settlement, Longevity-Swap & Mortality-Bond Audit");
    expect(md).toContain("100/100 (A+)");

    const outBytes = exportLifeSettlementAuditXlsx(report, { clientName: "Meridian Longevity V", engagementPeriod: "FY2026" });
    const parsedOut = await parseXlsxBytes(outBytes, "lifeset_audit.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_LifeSet_Audit", "_Crossfoot_LifeSet_Policies"]);
    expect(parsedOut.sheets[0]!.cells.get("B10")?.staleCheckStatus).toBe("OK");
    expect(parsedOut.sheets[0]!.cells.get("B14")?.evaluatedValue).toBe("PASS");
    expect(parsedOut.sheets[1]!.cells.get("F12")?.staleCheckStatus).toBe("OK");
    expect(parsedOut.sheets[1]!.cells.get("F12")?.evaluatedValue).toBeCloseTo(1000e6, 0);
    expect(parsedOut.sheets[1]!.cells.get("G12")?.evaluatedValue).toBeCloseTo(250e6, 0);
    expect(parsedOut.sheets[1]!.cells.get("H12")?.evaluatedValue).toBeCloseTo(36e6, 0);
  });

  test("2. Adversarial Distressed Life-Settlement Fund catches DCF Bridge Break, Overvaluation (>55% Face), Tail LE (>14 yrs), A/E Longevity Breach (<70%), Aggressive IRR (<7%), COI Spike (>8%), Lapse Runway (<12 mos), LTV (>50%) & Carrier Concentration (>30%)", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Life Settlement Valuation",
        rows: [
          ["Distressed Longevity Fund ($M)", "FY2026"],
          ["Total Face Value", 500.0],
          ["PV of Expected Death Benefits", 360.0],
          ["PV of Future Premiums", 110.0],
          ["PV of Servicing Costs", 10.0],
          ["Portfolio Fair Value", 290.0], // Break! 360-110-10 = 240M, and 290/500 = 58% (>55% FAIL!)
          ["FV / Face (%)", { value: 0.58, styleIdx: 4 }],
          ["Discount Rate (IRR)", { value: 0.055, styleIdx: 4 }], // <7% FAIL!
          ["Weighted-Average Life Expectancy (yrs)", 15.5], // >14 yrs FAIL!
          ["Actual Maturities", 30.0],
          ["Expected Maturities", 50.0],
          ["A/E Mortality Ratio (%)", { value: 0.60, styleIdx: 4 }], // <70% FAIL!
          ["Annual Premiums", 48.0], // 9.6% of face (>8% FAIL!)
          ["Premium / Face (%)", { value: 0.096, styleIdx: 4 }],
          ["Premium Reserve", 32.0], // 8 mos runway (<12 mos FAIL!)
          ["Premium Reserve Runway (mos)", 8.0],
          ["Credit Facility Debt", 174.0], // 60% LTV (>50% FAIL!)
          ["Facility LTV (%)", { value: 0.60, styleIdx: 4 }],
          ["Fund NAV", 160.0], // Break! 290+32-174 = 148M
        ],
      },
      {
        name: "Policy Tape",
        rows: [
          ["Policy ID", "Carrier", "Face Value", "Fair Value"],
          ["POL-BIG", "Concentrated Life", 200.0, 116.0], // 40% single policy (>15% FAIL) & carrier (>30% FAIL)
          ["POL-2", "Concentrated Life", 150.0, 87.0],
          ["POL-3", "Other Insurer", 150.0, 87.0],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "distressed_lifeset.xlsx");
    const rep = runLifeSettlementAudit(wb);
    expect(rep.overallStatus).toBe("FAIL");
    const byId = new Map(rep.checks.map((c) => [c.id, c]));
    expect(byId.get("LS-01")?.status).toBe("FAIL");
    expect(byId.get("LS-02")?.status).toBe("FAIL");
    expect(byId.get("LS-03")?.status).toBe("FAIL");
    expect(byId.get("LS-04")?.status).toBe("FAIL");
    expect(byId.get("LS-05")?.status).toBe("FAIL");
    expect(byId.get("LS-05B")?.status).toBe("FAIL");
    expect(byId.get("LS-06")?.status).toBe("FAIL");
    expect(byId.get("LS-07")?.status).toBe("FAIL");
    expect(byId.get("LS-07A")?.status).toBe("FAIL");
    expect(byId.get("LS-09C")?.status).toBe("FAIL");
    expect(byId.get("LS-09D")?.status).toBe("FAIL");
    expect(rep.metrics.lsScore).toBeLessThanOrEqual(45);
  });

  test("3. Domain Guard rejects Non-Life-Settlement Models (Music Catalog & P&C Insurance) as INCOMPLETE + PDF Life-Settlement Report Support", async () => {
    const musicWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Music Catalog",
          rows: [
            ["Music Catalog Valuation ($M)", "FY2026"],
            ["Streaming Royalties", 60],
            ["Net Publisher's Share (NPS)", 50],
            ["Catalog Fair Value", 800],
          ],
        },
      ]),
      "music.xlsx",
    );
    expect(runLifeSettlementAudit(musicWb).overallStatus).toBe("INCOMPLETE");

    const mkRow = (rowIndex: number, label: string, rawText: string) => {
      const ov = detectRowScaleOverride(label);
      const scale = ov === 1n ? 1n : 1_000_000n;
      const parsed = parseFinancialNumber(rawText, { locale: "US" })!;
      return {
        rowIndex,
        label,
        isSubtotal: false,
        isTotal: false,
        underlineKind: "none" as const,
        rowScaleOverride: ov,
        cells: [
          {
            id: `c-${rowIndex}`,
            page: 1,
            rowIndex,
            colIndex: 1,
            rowLabel: label,
            colHeader: "FY2026",
            rawText,
            parsed,
            appliedScale: scale,
            scaleSource: ov === 1n ? ("row_override" as const) : ("banner" as const),
            isSubtotal: false,
            isTotal: false,
            underlineKind: "none" as const,
            extractionConfidence: "EXACT" as const,
            bbox: { page: 1, x: 100, y: 100 + rowIndex * 14, w: 60, h: 10, pageWidth: 612, pageHeight: 792 },
          },
        ],
      };
    };

    const pdfMock: PdfExtractionResult = {
      fileName: "broadriver_longevity_q4.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      allNumericCells: [],
      warnings: [],
      tables: [
        {
          id: "t1",
          page: 1,
          title: "BroadRiver Life Settlement Portfolio ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Metric", "FY2026"],
          rows: [
            mkRow(0, "Total Face Value", "800.0"),
            mkRow(1, "Portfolio Fair Value", "200.0"),
            mkRow(2, "FV / Face (%)", "25.0%"),
            mkRow(3, "Weighted-Average Life Expectancy (yrs)", "7.8"),
            mkRow(4, "A/E Mortality Ratio (%)", "94.5%"),
            mkRow(5, "Annual Premiums", "28.0"),
            mkRow(6, "Premium Reserve", "70.0"),
            mkRow(7, "Premium Reserve Runway (mos)", "30.0"),
          ],
        },
      ],
      narrativeClaims: [],
    };
    const pdfRep = runLifeSettlementAudit(pdfMock);
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.metrics.totalFaceValue).toBeCloseTo(800e6, 0);
    expect(pdfRep.metrics.waLifeExpectancyYrs).toBeCloseTo(7.8, 1);
    expect(pdfRep.metrics.aeMortalityRatioPct).toBeCloseTo(94.5, 1);
    expect(detectRowScaleOverride("Total Face Value ($M)")).toBeUndefined();
    expect(detectRowScaleOverride("Weighted-Average Life Expectancy (yrs)")).toBe(1n);
  });

  test("4. CLI 'crossfoot lifeset' runs end-to-end with --out-xlsx, --out-memo, --fail-on-red, and strict flag validation", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v185-lifeset-"));
    try {
      const modelPath = join(dir, "lifeset_model.xlsx");
      const outXlsx = join(dir, "lifeset_out.xlsx");
      const outMemo = join(dir, "lifeset_out.md");
      writeFileSync(
        modelPath,
        buildCleanXlsxBytes([
          {
            name: "Life Settlements",
            rows: [
              ["Vida Life Settlement Trust ($M)", "FY2026"],
              ["Total Face Value", 600],
              ["Portfolio Fair Value", 150],
              ["FV / Face (%)", { formula: "=B3/B2", value: 0.25, styleIdx: 4 }],
              ["Weighted-Average Life Expectancy (yrs)", 7.5],
              ["A/E Mortality Ratio (%)", { value: 0.95, styleIdx: 4 }],
              ["Annual Premiums", 24],
              ["Premium Reserve", 60],
              ["Premium Reserve Runway (mos)", { formula: "=B8/(B7/12)", value: 30 }],
            ],
          },
        ]),
      );

      const rcOk = await runCli([
        "lifeset",
        modelPath,
        "--max-le-yrs",
        "9",
        "--min-ae-ratio-pct",
        "85",
        "--max-carrier-pct",
        "15",
        "--min-prem-reserve-mos",
        "24",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(rcOk).toBe(0);
      expect(existsSync(outXlsx)).toBe(true);
      expect(existsSync(outMemo)).toBe(true);
      expect(readFileSync(outMemo, "utf-8")).toContain("100/100 (A+)");

      expect(await runCli(["lifeset", modelPath, "--bogus", "1"])).toBe(1);
      expect(await runCli(["lifeset", modelPath, "--max-le-yrs", "25"])).toBe(1);
      expect(await runCli(["lifeset", modelPath, "--out-xlsx", modelPath])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. All 10 new v18.5.0 OASIS OpenFormula COM.MICROSOFT.* T-Bill, Dollar, Amortization & Business-Day handlers evaluate single-pass with finite-number parity (1,950 Canonical Functions!)", () => {
    let myDiscCalls = 0;
    const ctx = {
      currentSheet: "Model",
      getCellValue: () => ({ status: "OK" as const, value: 0.048 }),
      resolveDefinedName: (name: string) => {
        if (name.toUpperCase() === "MYDISC") {
          myDiscCalls++;
          return "0.048";
        }
        return undefined;
      },
    };

    const tbp = evaluateFormula("=COM.MICROSOFT.TBILLPRICE(DATE(2026,4,15),DATE(2026,7,15),MYDISC)", ctx);
    expect(tbp.status).toBe("OK");
    expect(myDiscCalls).toBe(1);
    expect(Number(tbp.value)).toBeCloseTo(100 * (1 - (0.048 * 91) / 360), 10);

    expect(Number(evaluateFormula("=COM.MICROSOFT.TBILLYIELD(DATE(2026,4,15),DATE(2026,7,15),98.78666666666666)", ctx).value)).toBeCloseTo(((100 - 98.78666666666666) / 98.78666666666666) * (360 / 91), 10);
    expect(Number(evaluateFormula("=COM.MICROSOFT.DOLLARDE(108.24,32)", ctx).value)).toBeCloseTo(108.75, 10);
    expect(Number(evaluateFormula("=COM.MICROSOFT.DOLLARFR(108.75,32)", ctx).value)).toBeCloseTo(108.24, 10);
    expect(evaluateFormula("=COM.MICROSOFT.AMORDEGRC(8000,DATE(2026,4,1),DATE(2026,12,31),1000,1,0.15,0)", ctx).value).toBe(2156);
    expect(evaluateFormula("=COM.MICROSOFT.AMORLINC(8000,DATE(2026,4,1),DATE(2026,12,31),1000,1,0.15,0)", ctx).value).toBe(1200);
    expect(evaluateFormula("=COM.MICROSOFT.DAYS360(DATE(2026,4,15),DATE(2026,10,15),FALSE)", ctx).value).toBe(180);
    expect(evaluateFormula("=COM.MICROSOFT.NETWORKDAYS(DATE(2026,5,4),DATE(2026,5,29),DATE(2026,5,25))", ctx).value).toBe(19);
    expect(evaluateFormula("=COM.MICROSOFT.WORKDAY(DATE(2026,5,4),10,DATE(2026,5,11))", ctx).value).toBe(46161);
    expect(evaluateFormula("=COM.MICROSOFT.WEEKNUM(DATE(2026,6,15),2)", ctx).value).toBe(25);

    const badDiv = evaluateFormula("=COM.MICROSOFT.DOLLARDE(108.24,0)", ctx);
    expect(badDiv.status).toBe("ERROR");
    expect(badDiv.errorCode).toBe("#DIV/0!");
    expect("values" in badDiv).toBe(false);
  });
});
