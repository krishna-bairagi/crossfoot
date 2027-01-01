import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  detectRowScaleOverride,
  parseFinancialNumber,
  renderOffshoreWindMarkdown,
  runOffshoreWindAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportOffshoreWindAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v19.8.0 — 73rd Enterprise Super-Engine (Offshore-Wind, HVDC Subsea & Regulated-Transmission) + 2,080 Canonical Functions", () => {
  test("1. Clean Institutional North Sea Offshore Wind Farm (Dogger Bank / Hornsea 1,200 MW, GBP) achieves 100/100 (A+) PASS & 2-tab live-formula .xlsx export", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);

    const bytes = buildCleanXlsxBytes([
      {
        name: "Offshore_Wind_Model",
        rows: [
          ["Dogger Bank North Sea Offshore Wind Farm Phase A (£M)", "FY2030"],
          ["Wind Turbine Count", 80],
          ["Unit Wind Turbine Rating (MW)", 15.0],
          ["Nameplate Capacity (MW)", { formula: "=B2*B3", cachedValue: 1200 }],
          ["P50 Net Capacity Factor (%)", 52.0],
          ["P90 Net Capacity Factor (%)", 46.5],
          ["Annual P50 Net Generation (GWh)", { formula: "=B4*8.76*B5/100", cachedValue: 5466.24 }],
          ["WTG & Foundations CapEx (£M)", 2850.0],
          ["BoP, OSS & Subsea HVDC Cables CapEx (£M)", 1350.0],
          ["Dev, Owner Costs & IDC (£M)", 720.0],
          ["Total Project CapEx (£M)", { formula: "=SUM(B8:B10)", cachedValue: 4920.0 }],
          ["Unit Offshore CapEx (£/kW)", 4100], // 4920M / 1.2M kW = £4,100/kW exact!
          ["Senior Project Debt (£M)", 3444.0],
          ["Sponsor Equity Commitment (£M)", 1276.0],
          ["Pre-COD Commissioning Cash (£M)", 200.0],
          ["Total Funding Sources (£M)", { formula: "=SUM(B13:B15)", cachedValue: 4920.0 }],
          ["CfD Strike Price (£/MWh)", 73.0],
          ["CfD Contracted Share (%)", 90.0],
          ["Annual Contracted CfD Revenue (£M)", 359.13], // 5466.24 * 1000 * 0.90 * 73 / 1e6 = £359.132M!
          ["Annual O&M Expense (£M)", 108.13],
          ["Project CFADS (£M)", { formula: "=B19-B20", cachedValue: 251.0 }],
          ["CfD Remaining Term (Years)", 15.0],
          ["Crown Estate Seabed Lease Remaining Term (Years)", 45.0],
          ["Annual Senior Debt Service (£M)", 155.0],
          ["P50 Project DSCR (x)", { formula: "=B21/B24", cachedValue: 1.62 }],
          ["P90 Project DSCR (x)", 1.38],
          ["Project LLCR (x)", 1.88],
        ],
      },
      {
        name: "CfD_Counterparties",
        rows: [
          ["CfD Entity / Offtaker", "Buyer Group", "Credit Rating", "Allocated MW", "Annual Revenue (£M)", "Share (%)", "Term (Yrs)"],
          ["Low Carbon Contracts Company (LCCC)", "UK LCCC", "AA", 1080, 359.13, 100.0, 15.0],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "dogger_bank_2030.xlsx");
    const report = runOffshoreWindAudit(wb);

    expect(report.overallStatus).toBe("PASS");
    expect(report.currency).toBe("GBP");
    expect(report.failCount).toBe(0);
    expect(report.warningCount).toBe(0);
    expect(report.metrics.offshoreScore).toBe(100);
    expect(report.metrics.offshoreGrade).toBe("A+");
    expect(report.metrics.nameplateCapacityMw).toBeCloseTo(1200, 1);
    expect(report.metrics.annualP50GenerationGwh).toBeCloseTo(5466.24, 2);
    expect(report.metrics.unitCapexPerKw).toBeCloseTo(4100, 1);
    expect(report.metrics.p50Dscr).toBeCloseTo(1.62, 2);
    expect(report.metrics.igOfftakerSharePct).toBeCloseTo(100, 1);
    expect(report.metrics.maxSingleBuyerSovereign).toBe(true);
    expect(report.checks.some((c) => c.id === "OW-01A" && c.status === "PASS")).toBe(true);
    expect(report.checks.some((c) => c.id === "OW-01B" && c.status === "PASS")).toBe(true);
    expect(report.checks.some((c) => c.id === "OW-02C" && c.status === "PASS")).toBe(true);
    expect(report.checks.some((c) => c.id === "OW-03A" && c.status === "PASS")).toBe(true);
    expect(report.checks.some((c) => c.id === "OW-06C" && c.status === "PASS")).toBe(true);

    const exported = exportOffshoreWindAuditXlsx(report, { clientName: "Dogger Bank Wind" });
    const parsedExport = await parseXlsxBytes(exported, "ow_audit.xlsx");
    expect(parsedExport.sheets.map((s) => s.name)).toEqual(["_Crossfoot_OffshoreWind_Audit", "_Crossfoot_OW_Offtakers"]);
    const auditSheet = parsedExport.sheets[0]!;
    expect(auditSheet.cells.get("B10")?.formula).toContain("COUNTA(A21:");
    expect(auditSheet.cells.get("B11")?.formula).toContain('COUNTIF(F21:');
    expect(auditSheet.cells.get("B14")?.formula).toContain("=IF(B10=0");
    const offSheet = parsedExport.sheets[1]!;
    expect(offSheet.cells.get("E3")?.formula).toBe("=SUM(E2:E2)");

    const md = renderOffshoreWindMarkdown(report);
    expect(md).toContain("100/100 (A+)");
    expect(md).toContain("GBP");
    expect(md).toContain("OW-01B");
  });

  test("2. Distressed Offshore Wind Project catches Nameplate Break, NCF < 34%, CapEx Overrun > $6,000/kW, Unfunded Gap, Merchant < 60%, Short Seabed Lease, DSCR Breach, Corporate Concentration > 55% & #REF!", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Offshore_Wind_Distress",
        rows: [
          ["Atlantic Offshore Wind Distress Case ($M)", "FY2030"],
          ["Wind Turbine Count", 50],
          ["Unit Wind Turbine Rating (MW)", 12.0],
          ["Nameplate Capacity (MW)", 700], // break vs 600 MW!
          ["P50 Net Capacity Factor (%)", 31.0], // < 34% FAIL
          ["P90 Net Capacity Factor (%)", 35.0], // > P50 FAIL!
          ["Annual P50 Net Generation (GWh)", 2500.0], // break vs 700*8.76*0.31=1900.92
          ["WTG & Foundations CapEx ($M)", 2800.0],
          ["BoP, OSS & Subsea HVDC Cables CapEx ($M)", 1800.0],
          ["Total Project CapEx ($M)", 4800.0], // break vs 4600 & $6,857/kW > $6,000/kW FAIL
          ["Total Funding Sources ($M)", 4200.0], // $600M shortfall FAIL
          ["CfD Strike Price ($/MWh)", 110.0],
          ["CfD Contracted Share (%)", 45.0], // < 60% merchant FAIL
          ["Annual Contracted CfD Revenue ($M)", 180.0], // break vs 2500*1000*0.45*110=123.75M
          ["Annual O&M Expense ($M)", 95.0],
          ["Project CFADS ($M)", 110.0], // break vs 85M
          ["CfD Remaining Term (Years)", 8.0], // < 10 yrs FAIL
          ["BOEM Seabed Lease Remaining Term (Years)", 7.0], // < CfD term FAIL!
          ["Annual Senior Debt Service ($M)", 105.0],
          ["P50 Project DSCR (x)", 1.05], // < 1.15x FAIL
          ["P90 Project DSCR (x)", 1.12], // > P50 DSCR FAIL!
          ["Project LLCR (x)", 1.08], // < 1.15x FAIL
          ["Broken Formula Cell", { formula: "=1/0" }],
        ],
      },
      {
        name: "Power_Buyers",
        rows: [
          ["Power Buyer", "Buyer Group", "Credit Rating", "Allocated MW", "Share (%)"],
          ["Weak Merchant Utility", "WeakUtil", "BB-", 260, 82.5],
          ["Regional Industrial Co", "RegInd", "B+", 55, 17.5],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "distress_ow.xlsx");
    const report = runOffshoreWindAudit(wb);

    expect(report.overallStatus).toBe("FAIL");
    expect(report.metrics.offshoreScore).toBeLessThanOrEqual(40);
    expect(report.metrics.offshoreGrade).toBe("F");
    const failIds = new Set(report.checks.filter((c) => c.status === "FAIL").map((c) => c.id));
    for (const id of ["OW-ERR", "OW-01A", "OW-01B", "OW-01C", "OW-01D", "OW-02A", "OW-02B", "OW-02C", "OW-03A", "OW-03B", "OW-04A", "OW-04B", "OW-04C", "OW-05B", "OW-05C", "OW-05D", "OW-06B", "OW-06C"]) {
      expect(failIds.has(id)).toBe(true);
    }
  });

  test("3. PDF Offshore Wind Offering-Circular Extraction, detectRowScaleOverride exemptions, JPY CapEx scope note & Non-Offshore False-Positive Rejection", async () => {
    const mkClaim = (id: string, label: string, rawText: string) => ({
      id,
      page: 1,
      label,
      contextSnippet: `North Sea Offshore Wind & HVDC Subsea Interconnector FY2031 (EUR millions): ${label} ${rawText}`,
      rawText,
      parsed: parseFinancialNumber(rawText.replace(/[^0-9.,+-]/g, "") || "0", { bannerScale: 1n })!,
      bbox: { page: 1, x: 40, y: 700, w: 120, h: 12, pageWidth: 612, pageHeight: 792 },
    });
    const pdf: PdfExtractionResult = {
      fileName: "north_sea_hvdc_oc.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [],
      narrativeClaims: [
        mkClaim("c1", "Nameplate Capacity (GW)", "1.50 GW"),
        mkClaim("c2", "P50 Net Capacity Factor (%)", "50.0%"),
        mkClaim("c3", "Annual P50 Net Generation (GWh)", "6,570 GWh"),
        mkClaim("c4", "Total Project CapEx (€M)", "€6,000"),
        mkClaim("c5", "Total Funding Sources (€M)", "€6,000"),
        mkClaim("c6", "CfD Contracted Share (%)", "85.0%"),
        mkClaim("c7", "CfD Remaining Term (Years)", "18.0"),
        mkClaim("c8", "Seabed Lease Remaining Term (Years)", "40.0"),
        mkClaim("c9", "Project CFADS (€M)", "€390"),
        mkClaim("c10", "Annual Senior Debt Service (€M)", "€240"),
        mkClaim("c11", "P50 Project DSCR (x)", "1.63x"),
        mkClaim("c12", "Project LLCR (x)", "1.92x"),
      ],
      allNumericCells: [],
      warnings: [],
    };
    const pdfReport = runOffshoreWindAudit(pdf);
    expect(pdfReport.overallStatus).toBe("PASS");
    expect(pdfReport.currency).toBe("EUR");
    expect(pdfReport.metrics.nameplateCapacityMw).toBeCloseTo(1500, 1);
    expect(pdfReport.metrics.unitCapexPerKw).toBeCloseTo(4000, 1);

    // detectRowScaleOverride exemptions
    expect(detectRowScaleOverride("Wind Turbine Count")).toBe(1n);
    expect(detectRowScaleOverride("Unit Offshore CapEx (£/kW)")).toBe(1n);
    expect(detectRowScaleOverride("CfD Strike Price (€/MWh)")).toBe(1n);
    expect(detectRowScaleOverride("P50 Net Capacity Factor (%)")).toBe(1n);
    expect(detectRowScaleOverride("Seabed Lease Remaining Term (Years)")).toBe(1n);

    // Non-USD/EUR/GBP JPY offshore wind skips USD $/kW benchmark with scope note
    const jpyBytes = buildCleanXlsxBytes([
      {
        name: "Akita_Offshore_Wind_JPY",
        rows: [
          ["Akita Offshore Wind Project (JPY Millions)", "FY2030"],
          ["Nameplate Capacity (MW)", 500],
          ["P50 Net Capacity Factor (%)", 44.0],
          ["Annual P50 Net Generation (GWh)", 1927.2],
          ["Total Project CapEx (JPY M)", 320_000], // ¥640,000/kW!
          ["Total Funding Sources (JPY M)", 320_000],
          ["Project CFADS (JPY M)", 24_000],
          ["Annual Senior Debt Service (JPY M)", 15_000],
          ["P50 Project DSCR (x)", 1.60],
        ],
      },
    ]);
    const jpyReport = runOffshoreWindAudit(await parseXlsxBytes(jpyBytes, "akita_jpy.xlsx"));
    expect(jpyReport.overallStatus).toBe("PASS");
    expect(jpyReport.currency).toBe("JPY");
    expect(jpyReport.checks.some((c) => c.id === "OW-02C")).toBe(false);
    expect(jpyReport.warnings.some((w) => w.includes("OW-02C") && w.includes("JPY"))).toBe(true);

    // Non-offshore false positive rejection (LNG & Solar PV)
    const lngBytes = buildCleanXlsxBytes([
      {
        name: "LNG_Model",
        rows: [
          ["Gulf Coast LNG Liquefaction Terminal ($M)", "FY2029"],
          ["Nameplate Capacity (MW)", 1000],
          ["Total Project CapEx ($M)", 12000],
        ],
      },
    ]);
    const nonOw = runOffshoreWindAudit(await parseXlsxBytes(lngBytes, "lng.xlsx"));
    expect(nonOw.overallStatus).toBe("INCOMPLETE");
  });

  test("4. CLI `crossfoot offshorewind` end-to-end execution, `--out-xlsx`, `--out-memo`, `--fail-on-red` & strict flag validation", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v198-cli-"));
    try {
      const inPath = join(dir, "ow.xlsx");
      const outXlsx = join(dir, "ow_audit.xlsx");
      const outMemo = join(dir, "ow_audit.md");
      const bytes = buildCleanXlsxBytes([
        {
          name: "Offshore_Wind",
          rows: [
            ["North Sea Offshore Wind Phase 2 ($M)", "FY2030"],
            ["Nameplate Capacity (MW)", 1000],
            ["P50 Net Capacity Factor (%)", 50.0],
            ["Annual P50 Net Generation (GWh)", 4380],
            ["Total Project CapEx ($M)", 4100],
            ["Total Funding Sources ($M)", 4100],
            ["CfD Contracted Share (%)", 85.0],
            ["CfD Remaining Term (Years)", 16.0],
            ["Seabed Lease Remaining Term (Years)", 40.0],
            ["Project CFADS ($M)", 280],
            ["Annual Senior Debt Service ($M)", 175],
            ["P50 Project DSCR (x)", 1.60],
            ["Project LLCR (x)", 1.85],
          ],
        },
      ]);
      writeFileSync(inPath, bytes);

      const rcOk = await runCli(["offshorewind", inPath, "--out-xlsx", outXlsx, "--out-memo", outMemo, "--fail-on-red"]);
      expect(rcOk).toBe(0);
      expect(readFileSync(outMemo, "utf-8")).toContain("100/100 (A+)");
      const exportedWb = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "ow_audit.xlsx");
      expect(exportedWb.sheets[0]!.name).toBe("_Crossfoot_OffshoreWind_Audit");

      // Strict unknown flag, out-of-bounds, and overwrite guards
      expect(await runCli(["offshorewind", inPath, "--bogus"])).toBe(1);
      expect(await runCli(["offshorewind", inPath, "--max-capex-kw", "99999"])).toBe(1);
      expect(await runCli(["offshorewind", inPath, "--out-xlsx", inPath])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. 2,080 Canonical Functions: ALL 10 new v19.8.0 COM.MICROSOFT.{SLOPE,INTERCEPT,RSQ,CORREL,PEARSON,COVAR,FORECAST,STEYX,TRANSPOSE,SUMPRODUCT} handlers + ARRAYFORMULA broadcast, single-pass volatile & clean error semantics", () => {
    const grid: Record<string, number | string | boolean | null> = {
      "S!A1": 1, "S!A2": 2, "S!A3": 3, "S!A4": 4,
      "S!B1": 5, "S!B2": 9, "S!B3": 11, "S!B4": 15,
      "S!C1": 10, "S!C2": 20, "S!C3": 30, "S!C4": 40,
    };
    const ctx = {
      currentSheet: "S",
      getCellValue: (sheet: string, col: number, row: number) => {
        const colL = String.fromCharCode(64 + col);
        const k = `${sheet}!${colL}${row}`;
        return { status: "OK" as const, value: k in grid ? grid[k]! : null };
      },
    };

    // Exact regression & matrix checks
    const slp = evaluateFormula("=COM.MICROSOFT.SLOPE(B1:B4,A1:A4)", ctx);
    expect(slp.status).toBe("OK");
    expect(slp.value).toBeCloseTo(3.2, 10);

    const icp = evaluateFormula("=COM.MICROSOFT.INTERCEPT(B1:B4,A1:A4)", ctx);
    expect(icp.status).toBe("OK");
    expect(icp.value).toBeCloseTo(2.0, 10);

    const rsq = evaluateFormula("=COM.MICROSOFT.RSQ(B1:B4,A1:A4)", ctx);
    expect(rsq.status).toBe("OK");
    expect(rsq.value).toBeCloseTo(0.9846153846153847, 10);

    const crl = evaluateFormula("=COM.MICROSOFT.CORREL(B1:B4,A1:A4)", ctx);
    const prs = evaluateFormula("=COM.MICROSOFT.PEARSON(B1:B4,A1:A4)", ctx);
    expect(crl.status).toBe("OK");
    expect(prs.status).toBe("OK");
    expect(crl.value).toBeCloseTo(Math.sqrt(0.9846153846153847), 10);
    expect(prs.value).toBeCloseTo(Number(crl.value), 12);

    const cvr = evaluateFormula("=COM.MICROSOFT.COVAR(B1:B4,A1:A4)", ctx);
    expect(cvr.status).toBe("OK");
    expect(cvr.value).toBeCloseTo(4.0, 10);

    const frc = evaluateFormula("=COM.MICROSOFT.FORECAST(5,B1:B4,A1:A4)", ctx);
    expect(frc.status).toBe("OK");
    expect(frc.value).toBeCloseTo(18.0, 10);

    // ARRAYFORMULA broadcast over targetX matrix on COM.MICROSOFT.FORECAST
    const frcArr = evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.FORECAST(A1:A2,B1:B4,A1:A4))", ctx);
    expect(frcArr.status).toBe("OK");
    expect(frcArr.matrix?.[0]?.[0]).toBeCloseTo(5.2, 10);
    expect(frcArr.matrix?.[1]?.[0]).toBeCloseTo(8.4, 10);

    const syx = evaluateFormula("=COM.MICROSOFT.STEYX(B1:B4,A1:A4)", ctx);
    expect(syx.status).toBe("OK");
    expect(syx.value).toBeCloseTo(Math.sqrt(0.8 / 2), 10);

    const trp = evaluateFormula("=INDEX(COM.MICROSOFT.TRANSPOSE(A1:B4),2,3)", ctx);
    expect(trp.status).toBe("OK");
    expect(trp.value).toBe(11);

    const smp = evaluateFormula("=COM.MICROSOFT.SUMPRODUCT(A1:A4,C1:C4)", ctx);
    expect(smp.status).toBe("OK");
    expect(smp.value).toBe(300);

    // 3D ref rejection & clean error objects (zero leaked matrix/values/errorCode:undefined)
    for (const badFormula of [
      "=COM.MICROSOFT.SLOPE(S1:S2!A1:A4,A1:A4)",
      "=COM.MICROSOFT.COVAR(S1:S2!A1:A4,A1:A4)",
      "=COM.MICROSOFT.RSQ(S1:S2!A1:A4,A1:A4)",
      "=COM.MICROSOFT.TRANSPOSE(S1:S2!A1:B2)",
      "=COM.MICROSOFT.SUMPRODUCT(S1:S2!A1:A4,C1:C4)",
    ]) {
      const r = evaluateFormula(badFormula, ctx);
      expect(r.status).toBe("ERROR");
      expect(r.errorCode).toBe("#VALUE!");
      expect("matrix" in r).toBe(false);
      expect("values" in r).toBe(false);
    }

    // Clean UNSUPPORTED propagation without errorCode: undefined
    for (const unsupFormula of [
      "=COM.MICROSOFT.SLOPE(UNKNOWN_FN(1),A1:A4)",
      "=COM.MICROSOFT.RSQ(UNKNOWN_FN(1),A1:A4)",
      "=COM.MICROSOFT.CORREL(UNKNOWN_FN(1),A1:A4)",
      "=COM.MICROSOFT.TRANSPOSE(UNKNOWN_FN(1))",
      "=COM.MICROSOFT.SUMPRODUCT(UNKNOWN_FN(1),C1:C4)",
    ]) {
      const r = evaluateFormula(unsupFormula, ctx);
      expect(r.status).toBe("UNSUPPORTED");
      expect("errorCode" in r).toBe(false);
      expect("matrix" in r).toBe(false);
    }
  });
});
