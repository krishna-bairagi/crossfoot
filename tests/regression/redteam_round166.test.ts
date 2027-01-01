import { describe, expect, test } from "bun:test";
import { unzipSync } from "fflate";
import {
  detectRowScaleOverride,
  parseFinancialNumber,
  renderNaturalCapitalTimoMarkdown,
  runNaturalCapitalTimoAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportNaturalCapitalTimoAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Red-Team Round 166 Regression Suite (v17.6.0 Natural-Capital TIMO & 1,890 Fns — RT166-01..RT166-15)", () => {
  test("RT166-01 & RT166-02: Hardcoded Harvest/Growth, LTV, and DSCR lies never mask breaches or bypass score <= 40; 'Loan-to-Value (LTV %)' runs TIMO-05A", async () => {
    // 1. Over-liquidation (160%) with hardcoded lie (85%) -> BOTH TIMO-07A & TIMO-07 FAIL, score <= 40
    const liarHarv = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Liar_Harvest",
          rows: [
            ["Timberland Fund ($M)", "FY2026"],
            ["Beginning Standing Volume (Tons)", 10_000_000],
            ["Annual Biological Growth (Tons)", 1_000_000],
            ["Harvested Volume (Tons)", 1_600_000],
            ["Ending Standing Volume (Tons)", 9_400_000],
            ["Harvest-to-Growth Ratio (%)", 85.0], // hardcoded lie!
          ],
        },
      ]),
      "liar_harv.xlsx",
    );
    const r1 = runNaturalCapitalTimoAudit(liarHarv);
    expect(r1.checks.find((c) => c.id === "TIMO-07A")?.status).toBe("FAIL");
    expect(r1.checks.find((c) => c.id === "TIMO-07")?.status).toBe("FAIL");
    expect(r1.metrics.timoScore).toBeLessThanOrEqual(40);

    // 2. Zero biological growth with positive harvest -> TIMO-07 FAIL
    const zeroGrowth = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Zero_Growth",
          rows: [
            ["Timberland Fund ($M)", "FY2026"],
            ["Beginning Standing Volume (Tons)", 10_000_000],
            ["Annual Biological Growth (Tons)", 0],
            ["Harvested Volume (Tons)", 500_000],
            ["Ending Standing Volume (Tons)", 9_500_000],
          ],
        },
      ]),
      "zero_growth.xlsx",
    );
    expect(runNaturalCapitalTimoAudit(zeroGrowth).checks.find((c) => c.id === "TIMO-07")?.status).toBe("FAIL");

    // 3. LTV lie ("Loan-to-Value (LTV %)" = 30% when true LTV = 80%) & DSCR lie (2.0x when true = 0.67x)
    const liarDebt = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Liar_Debt",
          rows: [
            ["Timberland Fund ($M)", "FY2026"],
            ["Total Appraised Value", 1000],
            ["Standing Timber Value", 600],
            ["Bare Land Value", 400],
            ["Total Fund Debt", 800],
            ["Loan-to-Value (LTV %)", 30.0], // lie!
            ["Net Operating Income (NOI)", 8],
            ["Annual Debt Service", 12],
            ["Debt Service Coverage Ratio (DSCR)", 2.0], // lie!
          ],
        },
      ]),
      "liar_debt.xlsx",
    );
    const r3 = runNaturalCapitalTimoAudit(liarDebt);
    expect(r3.checks.find((c) => c.id === "TIMO-05A")?.status).toBe("FAIL");
    expect(r3.checks.find((c) => c.id === "TIMO-05")?.status).toBe("FAIL");
    expect(r3.checks.find((c) => c.id === "TIMO-14A")?.status).toBe("FAIL");
    expect(r3.checks.find((c) => c.id === "TIMO-14")?.status).toBe("FAIL");
    expect(r3.metrics.timoScore).toBeLessThanOrEqual(40);
  });

  test("RT166-03 & RT166-04: detectRowScaleOverride exempts TIMO quantities/unit rates/cap rate without stripping $M from swaps/distributions/hedges; PDF strips $M banner from Acres/Carbon", () => {
    // RT166-03 exemptions
    expect(detectRowScaleOverride("Total Managed Acres")).toBe(1n);
    expect(detectRowScaleOverride("Beginning Standing Volume (Tons)")).toBe(1n);
    expect(detectRowScaleOverride("Annual Net Carbon Sequestration (tCO2e)")).toBe(1n);
    expect(detectRowScaleOverride("Appraised Value (€/acre)")).toBe(1n);
    expect(detectRowScaleOverride("Stumpage ($/cord)")).toBe(1n);
    expect(detectRowScaleOverride("Cap Rate")).toBe(1n);

    // RT166-04 false-positive protection (monetary lines keep $M banner!)
    expect(detectRowScaleOverride("Total Return Swap")).toBeUndefined();
    expect(detectRowScaleOverride("Total Return Swap Notional")).toBeUndefined();
    expect(detectRowScaleOverride("Total Return Distribution")).toBeUndefined();
    expect(detectRowScaleOverride("Income Return Distribution")).toBeUndefined();
    expect(detectRowScaleOverride("Appreciation Return Gain")).toBeUndefined();
    expect(detectRowScaleOverride("Stumpage Price Hedge MTM")).toBeUndefined();
    expect(detectRowScaleOverride("Biological Growth Rate Gain")).toBeUndefined();

    // PDF $M banner must not scale Acres/Carbon by 1,000,000x
    const mkBannerNum = (raw: string) => parseFinancialNumber(raw, { bannerScale: 1_000_000n })!;
    const mkCell = (id: string, rowIdx: number, lbl: string, raw: string) => ({
      id,
      page: 1,
      rowIndex: rowIdx,
      colIndex: 1,
      colHeader: "FY2026",
      appliedScale: 1_000_000n,
      scaleSource: "banner" as const,
      rowLabel: lbl,
      rawText: raw,
      parsed: mkBannerNum(raw),
      bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      extractionConfidence: "EXACT" as const,
    });
    const pdf: PdfExtractionResult = {
      fileName: "timo.pdf",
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
          title: "Timberland Fund Appraisal ($ in Millions)",
          bannerScale: 1_000_000n,
          bannerText: "Timberland Fund Appraisal ($ in Millions)",
          headers: ["Metric", "FY2026"],
          rows: [
            { rowIndex: 0, label: "Total Managed Acres", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell("c0", 0, "Total Managed Acres", "500,000")] },
            { rowIndex: 1, label: "Total Appraised Value", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell("c1", 1, "Total Appraised Value", "1,200")] },
            { rowIndex: 2, label: "Annual Net Carbon Sequestration (tCO2e)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell("c2", 2, "Annual Net Carbon Sequestration (tCO2e)", "1,250,000")] },
            { rowIndex: 3, label: "Appraisal Value per Acre", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell("c3", 3, "Appraisal Value per Acre", "2,400")] },
          ],
        },
      ],
    };
    const rep = runNaturalCapitalTimoAudit(pdf);
    expect(rep.metrics.totalManagedAcres).toBe(500_000);
    expect(rep.metrics.annualNetCarbonSequestrationTco2).toBe(1_250_000);
    expect(rep.metrics.valuePerAcre).toBeCloseTo(2400, 1);
    expect(rep.checks.find((c) => c.id === "TIMO-03")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.id === "TIMO-16")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.id === "TIMO-16")?.unit).toBe("TCO2E_ACRE");
  });

  test("RT166-05 & RT166-08 & RT166-09 & RT166-10 & RT166-11 & RT166-12 & RT166-13 & RT166-14: Scale hygiene, field disambiguation, decimal 1.60 breach, negative casualty, reordered dedup, bps, ISO currency & 32k exporter cap", async () => {
    // 1. Bare (B) and "thousands of tons" prose must NOT trigger $B/$K sheet scale; field misclassifications blocked
    const wbEdge = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Portfolio_Option_(B)",
          rows: [
            ["Timberland Appraisal — volume measured in thousands of tons (EUR)", "FY2026"],
            ["Appraised Value (€/acre)", 2600],
            ["Total Appraised Value (€M)", 1300],
            ["Stumpage Sales (€M)", 43.2], // must NOT match stumpagePricePerTon!
            ["Cost of Debt (%)", 5.2], // must NOT match totalFundDebt!
            ["NOI Margin", 70.0], // must NOT match noi!
            ["Annual Biological Growth (€M)", 50], // must NOT match biologicalGrowthTons!
            ["Total Return Swap", 12.5], // must NOT match totalReturnPct!
            ["Cash Yield (%)", "350 bps"], // must be 3.50%, NOT 350%!
            ["Beginning Standing Volume (Tons)", 10_000_000],
            ["Annual Biological Growth (Tons)", 1_000_000],
            ["Harvested Volume (Tons)", 800_000],
            ["Casualty Loss (Tons)", -500_000], // negative casualty -> TIMO-NEG FAIL!
            ["Ending Standing Volume (Tons)", 10_700_000],
          ],
        },
      ]),
      "edge_timo.xlsx",
    );
    const repEdge = runNaturalCapitalTimoAudit(wbEdge);
    expect(repEdge.metrics.valuePerAcre).toBe(2600);
    expect(repEdge.metrics.totalAppraisedValue).toBe(1_300_000_000);
    expect(repEdge.metrics.stumpagePricePerTon).toBeUndefined();
    expect(repEdge.metrics.totalFundDebt).toBeUndefined();
    expect(repEdge.metrics.noi).toBeUndefined();
    expect(repEdge.metrics.totalReturnPct).toBeUndefined();
    expect(repEdge.metrics.cashYieldPct).toBeCloseTo(3.5, 2);
    expect(repEdge.checks.find((c) => c.id === "TIMO-NEG")?.status).toBe("FAIL");

    // 2. Decimal-ratio sheet with 1.60 Harvest-to-Growth (= 160% breach!) + reordered duplicate tract sheet + case-insensitive regions
    const wbDec = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "TIMO_Main",
          rows: [
            ["Nordic Timberland Fund ($M)", "FY2026"],
            ["Total Managed Acres", 500_000],
            ["Total Appraised Value", 1200],
            ["Total Fund Debt", 360],
            ["Loan-to-Value (LTV %)", 0.30],
            ["FSC / SFI Certified Forest Share (%)", 0.94],
            ["Harvest-to-Growth Ratio (%)", 1.60], // 160% breach!
            ["Tract", "Region", "Acres", "Appraised Value ($M)"],
            ["Pine Estate", "US South", 300_000, 700],
            ["Fir Estate", "us south", 200_000, 500],
          ],
        },
        {
          name: "TIMO_Backup",
          rows: [
            ["Tract", "Region", "Acres", "Appraised Value ($M)"],
            ["Fir Estate", "us south", 200_000, 500],
            ["Pine Estate", "US South", 300_000, 700],
          ],
        },
      ]),
      "dec_timo.xlsx",
    );
    const repDec = runNaturalCapitalTimoAudit(wbDec, { currency: "BRL" });
    expect(repDec.metrics.harvestToGrowthPct).toBeCloseTo(160, 1);
    expect(repDec.checks.find((c) => c.id === "TIMO-07")?.status).toBe("FAIL");
    expect(repDec.tracts.length).toBe(2); // Reordered duplicate skipped!
    expect(repDec.metrics.maxRegionSharePct).toBeCloseTo(100, 1); // Case-insensitive "US South" + "us south" merged!

    // RT166-13 & RT166-14: BRL uses "BRL " (not "$"), and long preparedBy+reviewer is capped <= 32,760 chars
    const mdBrl = renderNaturalCapitalTimoMarkdown(repDec);
    expect(mdBrl).toContain("BRL 1.20B");
    expect(mdBrl).not.toContain("$1.20B");
    const longBytes = exportNaturalCapitalTimoAuditXlsx(repDec, {
      preparedBy: "A".repeat(25_000),
      reviewer: "B".repeat(25_000),
    });
    const sh1 = new TextDecoder().decode(unzipSync(longBytes)["xl/worksheets/sheet1.xml"]!);
    expect(sh1.length).toBeLessThan(45_000);
  });

  test("RT166-06 & RT166-07 & RT166-15: Exact IEEE-754 ERF/ERFC, LET/LAMBDA shadowed names in has3dRef, and tight CEILING/FLOOR.PRECISE snap", () => {
    const ctx = {
      currentSheet: "Sheet1",
      resolveDefinedName: (name: string) => {
        if (name === "x" || name === "r") return "=Sheet1:Sheet2!A1:A2";
        return undefined;
      },
      getCellValue: () => ({ status: "OK" as const, value: null }),
    };

    // RT166-07: Locally shadowed LET/LAMBDA params must NOT falsely reject with #VALUE!
    const g = evaluateFormula("=COM.MICROSOFT.GAMMA(LET(x,4.5,x))", ctx);
    expect(g.status).toBe("OK");
    expect(Math.abs(Number(g.value) - 11.631728396567448)).toBeLessThan(1e-12);

    const v = evaluateFormula("=COM.MICROSOFT.VAR.S(LAMBDA(x,VSTACK(x,20))(10))", ctx);
    expect(v).toEqual({ status: "OK", value: 50 });

    const w = evaluateFormula("=COM.MICROSOFT.WORKDAY.INTL(DATE(2026,4,1),5,1,LET(r,DATE(2026,4,2),r))", ctx);
    expect(w.status).toBe("OK");
    expect(w.value).toBe(46121);

    // RT166-06: Exact IEEE-754 ERF.PRECISE(1.35) / ERFC.PRECISE(1.35) to 1e-14!
    expect(Math.abs(Number(evaluateFormula("=COM.MICROSOFT.ERF.PRECISE(1.35)", ctx).value) - 0.943762196122724)).toBeLessThan(1e-14);
    expect(Math.abs(Number(evaluateFormula("=COM.MICROSOFT.ERFC.PRECISE(1.35)", ctx).value) - 0.0562378038772759)).toBeLessThan(1e-14);

    // RT166-15: Tight CEILING.PRECISE / FLOOR.PRECISE snap (1+1e-14 -> 2, 1-1e-14 -> 0!)
    expect(evaluateFormula("=COM.MICROSOFT.CEILING.PRECISE(1.00000000000001,1)", ctx)).toEqual({ status: "OK", value: 2 });
    expect(evaluateFormula("=COM.MICROSOFT.FLOOR.PRECISE(0.99999999999999,1)", ctx)).toEqual({ status: "OK", value: 0 });
  });
});
