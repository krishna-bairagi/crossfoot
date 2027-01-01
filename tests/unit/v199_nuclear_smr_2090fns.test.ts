import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  detectRowScaleOverride,
  parseFinancialNumber,
  renderNuclearSmrMarkdown,
  runNuclearSmrAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportNuclearSmrAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v19.9.0 — 74th Enterprise Super-Engine (Nuclear-SMR, Uprate & Baseload Zero-Carbon Power-Plant) + 2,090 Canonical Functions", () => {
  test("1. Clean Institutional 4×300 MWe BWRX-300 Nuclear SMR Fleet (1,200 MWe, 24/7 CFE Hyperscaler PPAs + IRA §45U PTC) achieves 100/100 (A+) PASS & 2-tab live-formula .xlsx export", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);

    const bytes = buildCleanXlsxBytes([
      {
        name: "Nuclear_SMR_Model",
        rows: [
          ["Midwest BWRX-300 Nuclear SMR Fleet — FY2032 ($M)", "FY2032"],
          ["SMR Module Count", 4],
          ["Unit Electric Rating (MWe)", 300],
          ["Net Electric Capacity (MWe)", { formula: "=B2*B3", cachedValue: 1200 }],
          ["Thermal Capacity (MWth)", 3500],
          ["Thermal-to-Electric Efficiency (%)", 34.3], // 1200 / 3500 = 34.286%
          ["Baseload Capacity Factor (%)", 93.0],
          ["Annual Net Generation (TWh)", { formula: "=B4*8.76*B7/100/1000", cachedValue: 9.77616 }],
          ["Nuclear Island CapEx ($M)", 4200.0],
          ["Turbine Island & BoP CapEx ($M)", 2400.0],
          ["NRC Licensing, Owner Costs & IDC ($M)", 1800.0],
          ["Total Overnight CapEx ($M)", { formula: "=SUM(B9:B11)", cachedValue: 8400.0 }],
          ["Unit Overnight CapEx ($/kW)", 7000], // 8400M / 1.2M kW = $7,000/kW exact!
          ["DOE LPO Title 17 Senior Debt ($M)", 5460.0],
          ["Sponsor Equity Commitment ($M)", 2340.0],
          ["DOE ARDP Grant ($M)", 600.0],
          ["Total Funding Sources ($M)", { formula: "=SUM(B14:B16)", cachedValue: 8400.0 }],
          ["24/7 CFE PPA Strike Price ($/MWh)", 85.0],
          ["IRA §45U Nuclear PTC ($/MWh)", 15.0],
          ["Contracted CFE PPA Share (%)", 90.0],
          ["Annual Nuclear Power Revenue ($M)", 894.52], // 9.77616 * 1e6 * (85 * 0.90 + 15) / 1e6 = $894.51864M!
          ["Annual O&M & Fuel Expense ($M)", 314.52],
          ["Project CFADS ($M)", { formula: "=B21-B22", cachedValue: 580.0 }],
          ["24/7 CFE PPA Remaining Term (Years)", 20.0],
          ["NRC Operating License Remaining Term (Years)", 40.0],
          ["Nuclear Decommissioning Trust Fund Balance ($M)", 950.0],
          ["Decommissioning Liability ARO ($M)", 1000.0],
          ["NDTF Funded Ratio (%)", 95.0],
          ["Annual Senior Debt Service ($M)", 350.0],
          ["Project DSCR (x)", { formula: "=B23/B29", cachedValue: 1.66 }],
          ["Project LLCR (x)", 1.98],
        ],
      },
      {
        name: "CFE_Offtakers",
        rows: [
          ["24/7 CFE Offtaker", "Buyer Group", "Credit Rating", "Allocated MWe", "Annual Revenue ($M)", "Share (%)", "Term (Yrs)"],
          ["Microsoft Cloud Energy", "Microsoft", "AAA", 450, 372.72, 41.7, 20.0],
          ["Amazon Web Services Energy", "Amazon", "AA", 380, 314.74, 35.2, 20.0],
          ["Google Clean Energy", "Alphabet", "AA+", 250, 207.06, 23.1, 20.0],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "bwrx300_smr_2032.xlsx");
    const report = runNuclearSmrAudit(wb);

    expect(report.overallStatus).toBe("PASS");
    expect(report.currency).toBe("USD");
    expect(report.failCount).toBe(0);
    expect(report.warningCount).toBe(0);
    expect(report.metrics.nuclearScore).toBe(100);
    expect(report.metrics.nuclearGrade).toBe("A+");
    expect(report.metrics.electricCapacityMwe).toBeCloseTo(1200, 1);
    expect(report.metrics.annualGenerationTwh).toBeCloseTo(9.78, 2);
    expect(report.metrics.unitCapexPerKw).toBeCloseTo(7000, 1);
    expect(report.metrics.ndtfFundedRatioPct).toBeCloseTo(95, 1);
    expect(report.metrics.projectDscr).toBeCloseTo(1.66, 2);
    expect(report.metrics.igOfftakerSharePct).toBeCloseTo(100, 1);
    expect(report.checks.some((c) => c.id === "NUC-01A" && c.status === "PASS")).toBe(true);
    expect(report.checks.some((c) => c.id === "NUC-02E" && c.status === "PASS")).toBe(true);
    expect(report.checks.some((c) => c.id === "NUC-03C" && c.status === "PASS")).toBe(true);
    expect(report.checks.some((c) => c.id === "NUC-04C" && c.status === "PASS")).toBe(true);

    const exported = exportNuclearSmrAuditXlsx(report, { clientName: "Midwest SMR LLC" });
    const parsedExport = await parseXlsxBytes(exported, "nuc_audit.xlsx");
    expect(parsedExport.sheets.map((s) => s.name)).toEqual(["_Crossfoot_NuclearSMR_Audit", "_Crossfoot_NUC_Offtakers"]);
    expect(parsedExport.sheets[0]!.cells.get("B10")?.formula).toContain("COUNTA(A21:");
    expect(parsedExport.sheets[0]!.cells.get("B14")?.formula).toContain("=IF(B10=0");
    expect(parsedExport.sheets[1]!.cells.get("E5")?.formula).toBe("=SUM(E2:E4)");

    const md = renderNuclearSmrMarkdown(report);
    expect(md).toContain("100/100 (A+)");
    expect(md).toContain("NUC-01A");
    expect(md).toContain("NUC-04C");
  });

  test("2. Distressed FOAK Nuclear Plant catches Efficiency Violation, CF < 82%, CapEx > $10,500/kW, Funding Plug, §45U PTC > $35/MWh, NRC License < PPA Term, Underfunded NDTF, DSCR Breach, Sub-IG Buyers & #DIV/0!", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Nuclear_Distress",
        rows: [
          ["FOAK Small Modular Reactor Distress ($M)", "FY2032"],
          ["SMR Module Count", 2],
          ["Unit Electric Rating (MWe)", 300],
          ["Net Electric Capacity (MWe)", 750], // breaks 2*300=600
          ["Thermal Capacity (MWth)", 1000], // 75% efficiency > 55% Carnot violation!
          ["Baseload Capacity Factor (%)", 76.0], // < 82% FAIL
          ["Annual Net Generation (TWh)", 6.5], // breaks 750*8.76*0.76/1000=4.9932
          ["Nuclear Island CapEx ($M)", 5500.0],
          ["Turbine Island & BoP CapEx ($M)", 3500.0],
          ["Total Overnight CapEx ($M)", 9500.0], // breaks 9000 & $12,667/kW > $10,500/kW!
          ["DOE LPO Senior Debt ($M)", 4000.0],
          ["Sponsor Equity ($M)", 2000.0],
          ["Total Funding Sources ($M)", 8500.0], // funding plug AND $1B shortfall!
          ["24/7 CFE PPA Strike Price ($/MWh)", 90.0],
          ["IRA §45U Nuclear PTC ($/MWh)", 45.0], // > $35/MWh statutory breach!
          ["Contracted CFE PPA Share (%)", 50.0], // < 65% merchant breach!
          ["Annual Nuclear Power Revenue ($M)", 400.0], // breaks expected
          ["Annual O&M & Fuel Expense ($M)", 260.0],
          ["Project CFADS ($M)", 190.0], // breaks 400-260=140
          ["24/7 CFE PPA Remaining Term (Years)", 15.0],
          ["NRC Operating License Remaining Term (Years)", 12.0], // < PPA term FAIL!
          ["Nuclear Decommissioning Trust Fund Balance ($M)", 600.0],
          ["Decommissioning Liability ARO ($M)", 1000.0], // 60% < 75% FAIL!
          ["Annual Senior Debt Service ($M)", 180.0],
          ["Project DSCR (x)", 1.06], // < 1.15x FAIL!
          ["Project LLCR (x)", 1.10], // < 1.20x FAIL!
          ["Formula Error", { formula: "=1/0" }],
        ],
      },
      {
        name: "Power_Buyers",
        rows: [
          ["Power Buyer", "Buyer Group", "Credit Rating", "Allocated MWe", "Share (%)"],
          ["Junk Merchant Co", "JunkCo", "B+", 300, 80.0],
          ["Unrated Local Utility", "Unrated", "NR", 75, 20.0],
        ],
      },
    ]);

    const rep = runNuclearSmrAudit(await parseXlsxBytes(bytes, "nuc_distress.xlsx"));
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.metrics.nuclearScore).toBeLessThanOrEqual(40);
    expect(rep.metrics.nuclearGrade).toBe("F");
    const failIds = new Set(rep.checks.filter((c) => c.status === "FAIL").map((c) => c.id));
    for (const id of ["NUC-ERR", "NUC-01A", "NUC-01B", "NUC-01C", "NUC-01D", "NUC-02A", "NUC-02B", "NUC-02C", "NUC-02E", "NUC-03A", "NUC-03B", "NUC-03C", "NUC-04B", "NUC-04C", "NUC-04D", "NUC-05B", "NUC-05C", "NUC-06B", "NUC-06C"]) {
      expect(failIds.has(id)).toBe(true);
    }
  });

  test("3. PDF Sizewell C RAB Extraction, detectRowScaleOverride exemptions, JPY scope note & Non-Nuclear False-Positive Rejection", async () => {
    const mkClaim = (id: string, label: string, rawText: string) => ({
      id,
      page: 1,
      label,
      contextSnippet: `Sizewell C Nuclear Power Plant RAB Project FY2035 (GBP millions): ${label} ${rawText}`,
      rawText,
      parsed: parseFinancialNumber(rawText.replace(/[^0-9.,+-]/g, "") || "0", { bannerScale: 1n })!,
      bbox: { page: 1, x: 40, y: 700, w: 120, h: 12, pageWidth: 612, pageHeight: 792 },
    });
    const pdf: PdfExtractionResult = {
      fileName: "sizewell_c_rab.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [],
      narrativeClaims: [
        mkClaim("c1", "Net Electric Capacity (GWe)", "3.20 GWe"),
        mkClaim("c2", "Baseload Capacity Factor (%)", "92.0%"),
        mkClaim("c3", "Annual Net Generation (TWh)", "25.79 TWh"),
        mkClaim("c4", "Total Overnight CapEx (£M)", "£22,400"),
        mkClaim("c5", "Total Funding Sources (£M)", "£22,400"),
        mkClaim("c6", "NRC Operating License Remaining Term (Years)", "60.0"),
        mkClaim("c7", "NDTF Funded Ratio (%)", "96.0%"),
        mkClaim("c8", "Project CFADS (£M)", "£1,650"),
        mkClaim("c9", "Annual Senior Debt Service (£M)", "£1,050"),
        mkClaim("c10", "Project DSCR (x)", "1.57x"),
        mkClaim("c11", "Project LLCR (x)", "1.82x"),
      ],
      allNumericCells: [],
      warnings: [],
    };
    const pdfRep = runNuclearSmrAudit(pdf);
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.currency).toBe("GBP");
    expect(pdfRep.metrics.electricCapacityMwe).toBeCloseTo(3200, 1);
    expect(pdfRep.metrics.unitCapexPerKw).toBeCloseTo(7000, 1);

    // detectRowScaleOverride exemptions
    expect(detectRowScaleOverride("SMR Module Count")).toBe(1n);
    expect(detectRowScaleOverride("Thermal Capacity (MWth)")).toBe(1n);
    expect(detectRowScaleOverride("Thermal-to-Electric Efficiency (%)")).toBe(1n);
    expect(detectRowScaleOverride("Unit Overnight CapEx ($/kW)")).toBe(1n);
    expect(detectRowScaleOverride("IRA §45U Nuclear PTC ($/MWh)")).toBe(1n);
    expect(detectRowScaleOverride("NRC Operating License Remaining Term (Years)")).toBe(1n);

    // Non-nuclear rejection (Offshore Wind)
    const owBytes = buildCleanXlsxBytes([
      {
        name: "Offshore_Wind",
        rows: [
          ["Dogger Bank Offshore Wind Farm ($M)", "FY2030"],
          ["Nameplate Capacity (MW)", 1200],
          ["Total Project CapEx ($M)", 4800],
        ],
      },
    ]);
    expect(runNuclearSmrAudit(await parseXlsxBytes(owBytes, "ow.xlsx")).overallStatus).toBe("INCOMPLETE");
  });

  test("4. CLI `crossfoot nuclearsmr` end-to-end execution, `--out-xlsx`, `--out-memo`, `--fail-on-red` & strict flag/currency bounds validation", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v199-cli-"));
    try {
      const inPath = join(dir, "smr.xlsx");
      const outXlsx = join(dir, "smr_audit.xlsx");
      const outMemo = join(dir, "smr_audit.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Nuclear_SMR",
            rows: [
              ["Natrium Nuclear SMR Project ($M)", "FY2032"],
              ["Net Electric Capacity (MWe)", 600],
              ["Baseload Capacity Factor (%)", 93.0],
              ["Annual Net Generation (TWh)", 4.888],
              ["Total Overnight CapEx ($M)", 4200],
              ["Total Funding Sources ($M)", 4200],
              ["Contracted CFE PPA Share (%)", 90.0],
              ["24/7 CFE PPA Remaining Term (Years)", 20.0],
              ["NRC Operating License Remaining Term (Years)", 40.0],
              ["NDTF Funded Ratio (%)", 94.0],
              ["Project CFADS ($M)", 310],
              ["Annual Senior Debt Service ($M)", 200],
              ["Project DSCR (x)", 1.55],
              ["Project LLCR (x)", 1.85],
            ],
          },
        ]),
      );

      expect(await runCli(["nuclearsmr", inPath, "--out-xlsx", outXlsx, "--out-memo", outMemo, "--fail-on-red"])).toBe(0);
      expect(readFileSync(outMemo, "utf-8")).toContain("100/100 (A+)");
      const expWb = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "smr_audit.xlsx");
      expect(expWb.sheets[0]!.name).toBe("_Crossfoot_NuclearSMR_Audit");

      // Strict unknown flag, USD out-of-bounds, non-USD JPY allowed, overwrite guard
      expect(await runCli(["nuclearsmr", inPath, "--bogus"])).toBe(1);
      expect(await runCli(["nuclearsmr", inPath, "--max-capex-kw", "99999"])).toBe(1);
      expect(await runCli(["nuclearsmr", inPath, "--currency", "JPY", "--max-capex-kw", "1100000"])).toBe(0);
      expect(await runCli(["nuclearsmr", inPath, "--out-xlsx", inPath])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. 2,090 Canonical Functions: ALL 10 new v19.9.0 COM.MICROSOFT.{PV,FV,PMT,IPMT,PPMT,NPER,RATE,NPV,IRR,MIRR} handlers + ARRAYFORMULA broadcast, single-pass volatile & clean error semantics", () => {
    const grid: Record<string, number | string | boolean | null> = {
      "S!A1": 0.06, "S!A2": 0.08,
      "S!B1": -1000, "S!B2": 400, "S!B3": 500, "S!B4": 600,
    };
    const ctx = {
      currentSheet: "S",
      getCellValue: (sheet: string, col: number, row: number) => {
        const k = `${sheet}!${String.fromCharCode(64 + col)}${row}`;
        return { status: "OK" as const, value: k in grid ? grid[k]! : null };
      },
    };

    const pv = evaluateFormula("=COM.MICROSOFT.PV(0.07,8,-1500,0,0)", ctx);
    expect(pv.status).toBe("OK");
    expect(Number(pv.value)).toBeCloseTo(1500 * (1 - 1.07 ** -8) / 0.07, 9);

    const fv = evaluateFormula("=COM.MICROSOFT.FV(0.07,8,-1500,-2000,0)", ctx);
    expect(fv.status).toBe("OK");
    expect(Number(fv.value)).toBeCloseTo(2000 * 1.07 ** 8 + 1500 * (1.07 ** 8 - 1) / 0.07, 9);

    const pmt = evaluateFormula("=COM.MICROSOFT.PMT(0.07,8,10000,0,0)", ctx);
    expect(pmt.status).toBe("OK");
    const expectedPmt = -10000 * 0.07 / (1 - 1.07 ** -8);
    expect(Number(pmt.value)).toBeCloseTo(expectedPmt, 9);

    const ipmt = evaluateFormula("=COM.MICROSOFT.IPMT(0.07,2,8,10000,0,0)", ctx);
    const ppmt = evaluateFormula("=COM.MICROSOFT.PPMT(0.07,2,8,10000,0,0)", ctx);
    expect(ipmt.status).toBe("OK");
    expect(ppmt.status).toBe("OK");
    expect(Number(ipmt.value) + Number(ppmt.value)).toBeCloseTo(expectedPmt, 9);

    const nper = evaluateFormula(`=COM.MICROSOFT.NPER(0.07,${expectedPmt},10000,0,0)`, ctx);
    expect(nper.status).toBe("OK");
    expect(Number(nper.value)).toBeCloseTo(8, 8);

    const rate = evaluateFormula(`=COM.MICROSOFT.RATE(8,${expectedPmt},10000,0,0,0.1)`, ctx);
    expect(rate.status).toBe("OK");
    expect(Number(rate.value)).toBeCloseTo(0.07, 8);

    const npv = evaluateFormula("=COM.MICROSOFT.NPV(0.1,B2:B4)", ctx);
    expect(npv.status).toBe("OK");
    expect(Number(npv.value)).toBeCloseTo(400 / 1.1 + 500 / 1.21 + 600 / 1.331, 9);

    const irr = evaluateFormula("=COM.MICROSOFT.IRR(B1:B4,0.15)", ctx);
    expect(irr.status).toBe("OK");
    expect(Number(irr.value)).toBeCloseTo(0.21647785418429014, 10);

    const mirr = evaluateFormula("=COM.MICROSOFT.MIRR(B1:B4,0.07,0.09)", ctx);
    expect(mirr.status).toBe("OK");
    expect(Number(mirr.value)).toBeCloseTo(Math.pow((400 * 1.09 ** 2 + 500 * 1.09 + 600) / 1000, 1 / 3) - 1, 9);

    // ARRAYFORMULA broadcast on scalar TVM handlers
    const pmtArr = evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.PMT(A1:A2,10,10000))", ctx);
    expect(pmtArr.status).toBe("OK");
    expect(Number(pmtArr.matrix?.[0]?.[0])).toBeCloseTo(-10000 * 0.06 / (1 - 1.06 ** -10), 8);
    expect(Number(pmtArr.matrix?.[1]?.[0])).toBeCloseTo(-10000 * 0.08 / (1 - 1.08 ** -10), 8);

    // 3D ref rejection & clean UNSUPPORTED propagation (zero errorCode: undefined leaks!)
    for (const f of [
      "=COM.MICROSOFT.PV(S1:S2!A1,8,-1500)",
      "=COM.MICROSOFT.NPV(0.1,S1:S2!B2:B4)",
      "=COM.MICROSOFT.IRR(S1:S2!B1:B4)",
      "=COM.MICROSOFT.MIRR(S1:S2!B1:B4,0.07,0.09)",
    ]) {
      const r = evaluateFormula(f, ctx);
      expect(r.status).toBe("ERROR");
      expect(r.errorCode).toBe("#VALUE!");
    }
    for (const f of [
      "=COM.MICROSOFT.PMT(UNKNOWN_FN(1),8,10000)",
      "=COM.MICROSOFT.NPV(0.1,UNKNOWN_FN(1))",
      "=COM.MICROSOFT.IRR(UNKNOWN_FN(1))",
      "=COM.MICROSOFT.MIRR(UNKNOWN_FN(1),0.07,0.09)",
    ]) {
      const r = evaluateFormula(f, ctx);
      expect(r.status).toBe("UNSUPPORTED");
      expect("errorCode" in r).toBe(false);
    }
  });
});
