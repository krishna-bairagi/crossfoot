import { describe, expect, test } from "bun:test";
import {
  auditGeothermalEgs,
  formatGeothermalEgsMarkdown,
  CROSSFOOT_VERSION,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  parseXlsxBytes,
  evaluateFormula,
  exportGeothermalEgsAuditXlsx,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";
import { mkdtempSync, rmSync, writeFileSync, existsSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

describe("Crossfoot v20.4.0 — 79th Super-Engine (Geothermal & EGS Baseload Project-Finance) & 2,140 Canonical Functions", () => {
  test("1. Clean 200 MWe Enhanced-Geothermal (EGS) 24/7 CFE project-finance workbook PASSES all 14 checks + 2-tab live-formula export", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);

    const bytes = buildCleanXlsxBytes([
      {
        name: "Geothermal EGS Model",
        rows: [
          ["Cape Station 200 MWe Enhanced-Geothermal (EGS) Project Finance ($ in millions)", "FY2027"],
          ["Gross Electric Capacity (MWe)", 230],
          ["Net Electric Capacity (MWe)", 200],
          ["Parasitic Auxiliary Load (%)", 13.04],
          ["24/7 Baseload Capacity Factor (%)", 94.0],
          ["Annual Net Generation (GWh)", 1646.88],
          ["Reservoir Thermal Decline Rate (%/yr)", 1.6],
          ["Wellfield Drilling & Stimulation CapEx ($M)", 520.0],
          ["Surface ORC Power Plant CapEx ($M)", 580.0],
          ["Total Project CapEx ($M)", 1100.0],
          ["Unit Installed CapEx ($/kWe)", 5500],
          ["24/7 CFE PPA Strike Price ($/MWh)", 85.0],
          ["IRA §45Y Clean Electricity PTC ($/MWh)", 30.0],
          ["Annual PPA Revenue ($M)", 139.9848],
          ["Annual §45Y PTC Revenue ($M)", 49.4064],
          ["Total Annual Project Revenue ($M)", 189.3912],
          ["Annual Wellfield & Plant O&M ($M)", 28.0],
          ["Annual Make-Up Well Reserve ($M)", 11.5],
          ["Project CFADS ($M)", 149.8912],
          ["Senior Project Term Debt ($M)", 680.0],
          ["Tax Equity / §45Y Proceeds ($M)", 220.0],
          ["Sponsor Cash Equity ($M)", 200.0],
          ["Total Funding Sources ($M)", 1100.0],
          ["Leverage LTC (%)", 61.82],
          ["Annual Debt Service ($M)", 92.5],
          ["Project DSCR (x)", 1.62],
          ["Loan Life Coverage Ratio (LLCR)", 1.78],
          ["DSRA Balance ($M)", 62.0],
          ["DSRA Runway (months)", 8.04],
          ["PPA Remaining WALT (years)", 18.5],
          ["Senior Debt Tenor (years)", 15.0],
          ["P90 Proven Geothermal Resource (MWe)", 235],
          ["Wellfield Drilling Success Rate (%)", 88.0],
          ["Production Wells", 16],
          ["Injection Wells", 12],
          ["Injection-to-Production Ratio (x)", 0.75],
        ],
      },
      {
        name: "24x7 CFE Offtakers",
        rows: [
          ["Offtaker", "Rating", "Contracted MW", "PPA Strike ($/MWh)", "Share (%)"],
          ["Google LLC (24/7 CFE)", "AA+", 90, 86.0, 45.0],
          ["Southern California Edison", "A-", 60, 84.0, 30.0],
          ["NV Energy", "A", 50, 84.4, 25.0],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "cape_egs_200mwe.xlsx");
    const rep = auditGeothermalEgs(wb);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.watchCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(14);
    expect(rep.metrics.geothermalScore).toBeGreaterThanOrEqual(95);
    expect(rep.metrics.geothermalGrade).toBe("A+");
    expect(rep.offtakers.length).toBe(3);
    expect(rep.metrics.igOfftakerSharePct).toBeCloseTo(100, 1);

    const md = formatGeothermalEgsMarkdown(rep);
    expect(md).toContain("Geothermal & Enhanced-Geothermal (EGS)");
    expect(md).toContain("GEOT-01A");
    expect(md).toContain("GEOT-05B");

    const expBytes = exportGeothermalEgsAuditXlsx(rep, { clientName: "Cape Station EGS", preparedBy: "KB" });
    const expWb = await parseXlsxBytes(expBytes, "exported_geo.xlsx");
    const sumSheet = expWb.sheets.find((s) => s.name === "_Crossfoot_Geothermal_EGS");
    const offSheet = expWb.sheets.find((s) => s.name === "_Crossfoot_Geo_Offtakers");
    expect(sumSheet).toBeDefined();
    expect(offSheet).toBeDefined();
    expect(sumSheet!.cells.get("B10")?.evaluatedValue).toBe(rep.checks.length);
    expect(sumSheet!.cells.get("B11")?.evaluatedValue).toBe(rep.passCount);
    expect(sumSheet!.cells.get("B14")?.evaluatedValue).toBe("PASS");
    expect(offSheet!.cells.get("E5")?.formula).toBe("=SUM(E2:E4)");
    expect(offSheet!.cells.get("F5")?.formula).toBe("=SUMPRODUCT(E2:E4,F2:F4)/SUM(E2:E4)");
  });

  test("2. Distressed EGS project with high parasitic load, low CF, rapid thermal decline, capex/CFADS breaks, low DSCR, poor P90 & non-IG concentration FAILS deterministically", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Geothermal Summary",
        rows: [
          ["Basin EGS Distressed Case ($ in millions)", "FY2027"],
          ["Gross Electric Capacity (MWe)", 100],
          ["Net Electric Capacity (MWe)", 65],
          ["Parasitic Auxiliary Load (%)", 35.0],
          ["24/7 Baseload Capacity Factor (%)", 68.0],
          ["Annual Net Generation (GWh)", 520.0], // overstated vs 65*8.76*0.68 = 387.19 GWh!
          ["Reservoir Thermal Decline Rate (%/yr)", 6.2],
          ["Wellfield Drilling & Stimulation CapEx ($M)", 480.0],
          ["Surface ORC Power Plant CapEx ($M)", 300.0],
          ["Total Project CapEx ($M)", 780.0],
          ["Unit Installed CapEx ($/kWe)", 12000],
          ["24/7 CFE PPA Strike Price ($/MWh)", 70.0],
          ["IRA §45Y Clean Electricity PTC ($/MWh)", 30.0],
          ["Annual PPA Revenue ($M)", 36.4],
          ["Annual §45Y PTC Revenue ($M)", 15.6],
          ["Total Annual Project Revenue ($M)", 52.0],
          ["Annual Wellfield & Plant O&M ($M)", 15.0],
          ["Annual Make-Up Well Reserve ($M)", 8.0],
          ["Project CFADS ($M)", 36.0], // overstated vs 52 - 15 - 8 = 29M!
          ["Senior Project Term Debt ($M)", 680.0],
          ["Sponsor Cash Equity ($M)", 80.0],
          ["Total Funding Sources ($M)", 760.0], // $20M shortfall vs $780M CapEx + 87.2% LTC!
          ["Annual Debt Service ($M)", 35.0],
          ["Project DSCR (x)", 1.03],
          ["Loan Life Coverage Ratio (LLCR)", 1.12],
          ["DSRA Balance ($M)", 5.0],
          ["PPA Remaining WALT (years)", 6.0],
          ["Senior Debt Tenor (years)", 14.0],
          ["P90 Proven Geothermal Resource (MWe)", 50],
          ["Wellfield Drilling Success Rate (%)", 48.0],
          ["Production Wells", 12],
          ["Injection Wells", 2],
        ],
      },
      {
        name: "PPA Offtakers",
        rows: [
          ["Offtaker", "Rating", "Contracted MW", "PPA Strike ($/MWh)", "Share (%)"],
          ["Merchant Spec Co", "B+", 58, 70.0, 89.2],
          ["Local Co-op", "BBB", 7, 70.0, 10.8],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "distressed_egs.xlsx");
    const rep = auditGeothermalEgs(wb);
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.failCount).toBeGreaterThanOrEqual(10);
    const byId = new Map(rep.checks.map((c) => [c.id, c.status]));
    expect(byId.get("GEOT-01A")).toBe("FAIL");
    expect(byId.get("GEOT-01B")).toBe("FAIL");
    expect(byId.get("GEOT-01C")).toBe("FAIL");
    expect(byId.get("GEOT-01D")).toBe("FAIL");
    expect(byId.get("GEOT-02B")).toBe("FAIL");
    expect(byId.get("GEOT-02C")).toBe("FAIL");
    expect(byId.get("GEOT-03A")).toBe("FAIL");
    expect(byId.get("GEOT-03B")).toBe("FAIL");
    expect(byId.get("GEOT-03C")).toBe("FAIL");
    expect(byId.get("GEOT-04A")).toBe("FAIL");
    expect(byId.get("GEOT-04B")).toBe("FAIL");
    expect(byId.get("GEOT-05B")).toBe("FAIL");
  });

  test("3. PDF Geothermal / EGS offering memo ingestion + non-geothermal document returns INCOMPLETE", () => {
    const mkRow = (rowIndex: number, label: string, raw: string, val: number, isPercent = false, appliedScale = 1_000_000n) => ({
      rowIndex,
      label,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      cells: [
        {
          id: `c-${rowIndex}`,
          page: 1,
          rowIndex,
          colIndex: 1,
          rowLabel: label,
          colHeader: "FY2027",
          rawText: raw,
          bbox: { page: 1, x: 80, y: 100 + rowIndex * 16, w: 60, h: 12, pageWidth: 612, pageHeight: 792 },
          parsed: {
            raw,
            valueMicro: BigInt(Math.round(val * Number(appliedScale) * 1_000_000)),
            displayedValueMicro: BigInt(Math.round(val * 1_000_000)),
            unitStepMicro: 1_000_000n,
            scaleMultiplier: appliedScale,
            displayedDecimals: 2,
            isPercent,
            isBps: false,
            isZeroDash: false,
            isNegativeParen: val < 0,
            localeUsed: "US" as const,
            interval: { lo: 0n, hi: 0n, loInclusive: true, hiInclusive: true },
          },
          appliedScale,
          scaleSource: appliedScale > 1n ? ("banner" as const) : ("none" as const),
          isSubtotal: false,
          isTotal: false,
          underlineKind: "none" as const,
          extractionConfidence: "EXACT" as const,
        },
      ],
    });
    const pdfGeo: PdfExtractionResult = {
      fileName: "egs_offering_memo.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [
        {
          id: "t1",
          page: 1,
          title: "Enhanced Geothermal (EGS) Baseload Summary ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Metric", "FY2027"],
          rows: [
            mkRow(0, "Gross Electric Capacity (MWe)", "115", 115, false, 1n),
            mkRow(1, "Net Electric Capacity (MWe)", "100", 100, false, 1n),
            mkRow(2, "24/7 Baseload Capacity Factor (%)", "92.0%", 92.0, true, 1n),
            mkRow(3, "Annual Net Generation (GWh)", "805.92", 805.92, false, 1n),
            mkRow(4, "Project DSCR (x)", "1.55x", 1.55, false, 1n),
          ],
        },
      ],
      narrativeClaims: [],
      allNumericCells: [],
      warnings: [],
    };
    const rep = auditGeothermalEgs(pdfGeo);
    expect(rep.sourceKind).toBe("PDF");
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.netCapacityMwe).toBeCloseTo(100, 1);

    const nonGeo: PdfExtractionResult = {
      ...pdfGeo,
      fileName: "generic_saas.pdf",
      tables: [
        {
          id: "t1",
          page: 1,
          title: "SaaS ARR Summary ($M)",
          bannerScale: 1_000_000n,
          headers: ["Metric", "FY2027"],
          rows: [mkRow(0, "Ending ARR ($M)", "250", 250)],
        },
      ],
    };
    expect(auditGeothermalEgs(nonGeo).overallStatus).toBe("INCOMPLETE");
  });

  test("4. CLI `crossfoot geothermal` writes live-formula .xlsx + memo and returns exit 0 on PASS / exit 2 on --fail-on-red", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-geo-cli-"));
    try {
      const inPath = join(dir, "geo_model.xlsx");
      const outXlsx = join(dir, "geo_audit.xlsx");
      const outMemo = join(dir, "geo_audit.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Geothermal EGS",
            rows: [
              ["Desert Peak EGS Geothermal ($ in millions)", "FY2027"],
              ["Gross Electric Capacity (MWe)", 115],
              ["Net Electric Capacity (MWe)", 100],
              ["24/7 Baseload Capacity Factor (%)", 93.0],
              ["Annual Net Generation (GWh)", 814.68],
              ["Reservoir Thermal Decline Rate (%/yr)", 1.5],
              ["Project DSCR (x)", 1.58],
              ["Loan Life Coverage Ratio (LLCR)", 1.72],
            ],
          },
        ]),
      );

      const code = await runCli([
        "geothermal",
        inPath,
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(code).toBe(0);
      expect(existsSync(outXlsx)).toBe(true);
      expect(existsSync(outMemo)).toBe(true);

      const badCode = await runCli(["geothermal", inPath, "--min-dscr", "2.0", "--fail-on-red"]);
      expect(badCode).toBe(2);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. All 10 new v20.4.0 OASIS OpenFormula COM.MICROSOFT.* Logical & Information handlers (2,140 Canonical Functions)", () => {
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: (sheet: string, col: number, row: number) => {
        if (sheet === "Sheet1" && col === 1 && row === 1) return { status: "OK" as const, value: null };
        if (sheet === "Sheet1" && col === 1 && row === 2) return { status: "OK" as const, value: true };
        if (sheet === "Sheet1" && col === 1 && row === 3) return { status: "OK" as const, value: 0 };
        if (sheet === "Sheet1" && col === 1 && row === 4) return { status: "ERROR" as const, errorCode: "#DIV/0!" };
        if (sheet === "Sheet1" && col === 1 && row === 5) return { status: "ERROR" as const, errorCode: "#N/A" };
        return { status: "OK" as const, value: null };
      },
    };

    // 1. COM.MICROSOFT.IF (lazy untaken branch!)
    expect(evaluateFormula("=COM.MICROSOFT.IF(TRUE,185,1/0)", ctx)).toEqual({ status: "OK", value: 185 });
    expect(evaluateFormula("=COM.MICROSOFT.IF(FALSE,1/0,120)", ctx)).toEqual({ status: "OK", value: 120 });
    expect(evaluateFormula("=COM.MICROSOFT.IF(FALSE,185)", ctx)).toEqual({ status: "OK", value: false });
    expect(evaluateFormula('=COM.MICROSOFT.IF("bad",1,2)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // 2. COM.MICROSOFT.AND & 3. COM.MICROSOFT.OR
    expect(evaluateFormula("=COM.MICROSOFT.AND(TRUE,1,\"TRUE\")", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=COM.MICROSOFT.AND(TRUE,0)", ctx)).toEqual({ status: "OK", value: false });
    expect(evaluateFormula("=COM.MICROSOFT.OR(FALSE,0,\"TRUE\")", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=COM.MICROSOFT.OR(FALSE,0)", ctx)).toEqual({ status: "OK", value: false });
    expect(evaluateFormula('=COM.MICROSOFT.AND("1e309")', ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=COM.MICROSOFT.AND(Sheet1:Sheet2!A1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // 4. COM.MICROSOFT.NOT
    expect(evaluateFormula("=COM.MICROSOFT.NOT(FALSE)", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula('=COM.MICROSOFT.NOT("TRUE")', ctx)).toEqual({ status: "OK", value: false });
    expect(evaluateFormula('=COM.MICROSOFT.NOT("1e309")', ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });

    // 5..10. COM.MICROSOFT.{ISBLANK,ISNUMBER,ISTEXT,ISERROR,ISNA,ISERR}
    expect(evaluateFormula("=COM.MICROSOFT.ISBLANK(A1)", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=COM.MICROSOFT.ISBLANK(A2)", ctx)).toEqual({ status: "OK", value: false });
    expect(evaluateFormula("=COM.MICROSOFT.ISNUMBER(2140.79)", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula('=COM.MICROSOFT.ISNUMBER("2140")', ctx)).toEqual({ status: "OK", value: false });
    expect(evaluateFormula('=COM.MICROSOFT.ISTEXT("EGS-2140")', ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=COM.MICROSOFT.ISTEXT(2140)", ctx)).toEqual({ status: "OK", value: false });
    expect(evaluateFormula("=COM.MICROSOFT.ISERROR(1/0)", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=COM.MICROSOFT.ISERROR(NA())", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=COM.MICROSOFT.ISNA(NA())", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=COM.MICROSOFT.ISNA(1/0)", ctx)).toEqual({ status: "OK", value: false });
    expect(evaluateFormula("=COM.MICROSOFT.ISERR(1/0)", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=COM.MICROSOFT.ISERR(NA())", ctx)).toEqual({ status: "OK", value: false });
    // Never mask UNSUPPORTED functions inside ISERROR / ISNA / ISERR!
    expect(evaluateFormula("=COM.MICROSOFT.ISERROR(FOOBAR_UNKNOWN_FN(1))", ctx).status).toBe("UNSUPPORTED");
    expect(evaluateFormula("=COM.MICROSOFT.ISNA(FOOBAR_UNKNOWN_FN(1))", ctx).status).toBe("UNSUPPORTED");
    expect(evaluateFormula("=COM.MICROSOFT.ISERR(FOOBAR_UNKNOWN_FN(1))", ctx).status).toBe("UNSUPPORTED");
  });
});
