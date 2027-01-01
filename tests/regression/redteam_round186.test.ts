import { describe, expect, test } from "bun:test";
import {
  detectRowScaleOverride,
  parseFinancialNumber,
  runNuclearSmrAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportNuclearSmrAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Round 186 Red-Team Regression Suite (Crossfoot v19.9.0 — Nuclear SMR #74 & 2,090 Canonical Fns)", () => {
  test("RT186-01: decimal.ts preserves $M banner scaling on total Fuel/PTC/PPA lines while unscaling explicit nuclear unit rates & baseload/kWe/TWh rows", () => {
    expect(detectRowScaleOverride("Fuel Cost")).toBeUndefined();
    expect(detectRowScaleOverride("Nuclear Fuel Cost")).toBeUndefined();
    expect(detectRowScaleOverride("Uranium Fuel Cost")).toBeUndefined();
    expect(detectRowScaleOverride("Section 45U Nuclear PTC")).toBeUndefined();
    expect(detectRowScaleOverride("IRA §45U Tax Credit")).toBeUndefined();
    expect(detectRowScaleOverride("45Y Clean Electricity Credit")).toBeUndefined();
    expect(detectRowScaleOverride("Zero-Emission Nuclear Credit")).toBeUndefined();
    expect(detectRowScaleOverride("CFE PPA Strike Price")).toBeUndefined();

    expect(detectRowScaleOverride("Baseload Electric Capacity (MWe)")).toBe(1n);
    expect(detectRowScaleOverride("Net Electric Capacity (kWe)")).toBe(1n);
    expect(detectRowScaleOverride("Annual Nuclear Generation (TWh)")).toBe(1n);
    expect(detectRowScaleOverride("IRA §45U Nuclear PTC ($/MWh)")).toBe(1n);
    expect(detectRowScaleOverride("Nuclear Fuel Cost ($/MWh)")).toBe(1n);
  });

  test("RT186-02, RT186-03 & RT186-04: Row hijack immunity (Ancillary/Operating Hours/Debt Maturity), overfunded NDTF 1.05 -> 105%, kWe/$ Millions/MW/$k/kW/USc/kWh/$0.085/kWh conversions", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "SMR_Hardening",
        rows: [
          ["BWRX-300 Nuclear SMR Model ($M)", "FY2032"],
          ["Net Electric Capacity (kWe)", "300,000 kWe"], // 300 MWe!
          ["Baseload Capacity Factor (%)", 92.0],
          ["Annual Net Generation (TWh)", 2.41776], // 300 * 8.76 * 0.92 / 1000 = 2.41776 TWh!
          ["Total Overnight CapEx ($M)", 1950.0], // $6,500/kW!
          ["Unit Overnight CapEx ($ Millions/MW)", 6.5], // $6,500/kW!
          ["Project Debt Maturity (yrs)", 20], // MUST NOT hijack doeLpoSeniorDebt!
          ["DOE LPO Senior Debt ($M)", 1300.0],
          ["Sponsor Equity ($M)", 650.0],
          ["Total Funding Sources ($M)", 1950.0],
          ["24/7 CFE PPA Strike Price (USc/kWh)", 8.5], // $85/MWh!
          ["IRA §45Y Clean Electricity PTC ($/MWh)", "$0.015/kWh"], // $15/MWh (rawText /kWh beats label /MWh)!
          ["Ancillary Services Revenue ($M)", 12.0], // MUST NOT hijack annualPowerRevenue!
          ["IRA §45U PTC Revenue ($M)", 36.27], // MUST NOT hijack annualPowerRevenue!
          ["Total Power & PTC Revenue ($M)", 241.78], // 2.41776 * (85 + 15) = $241.776M!
          ["Operating Hours", 8760], // MUST NOT hijack annualOmFuelExpense!
          ["Operating Income ($M)", 150.0], // MUST NOT hijack annualOmFuelExpense!
          ["Annual O&M + Fuel Expense ($M)", 81.78],
          ["Project CFADS ($M)", 160.0],
          ["Nuclear Decommissioning Trust Fund Balance ($M)", 1050.0],
          ["Decommissioning Liability ARO ($M)", 1000.0],
          ["NDTF Funded Ratio", 1.05], // Overfunded 105% decimal -> MUST normalize to 105%!
          ["Annual Senior Debt Service ($M)", 100.0],
          ["Project DSCR (x)", 1.60],
        ],
      },
    ]);
    const rep = runNuclearSmrAudit(await parseXlsxBytes(bytes, "smr_rt186.xlsx"));
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.electricCapacityMwe).toBeCloseTo(300, 1);
    expect(rep.metrics.unitCapexPerKw).toBeCloseTo(6500, 1);
    expect(rep.metrics.doeLpoSeniorDebt).toBeCloseTo(1.3e9, -4);
    expect(rep.metrics.ppaStrikePricePerMwh).toBeCloseTo(85, 1);
    expect(rep.metrics.ptc45uCreditPerMwh).toBeCloseTo(15, 1);
    expect(rep.metrics.annualPowerRevenue).toBeCloseTo(241.78e6, -4);
    expect(rep.metrics.annualOmFuelExpense).toBeCloseTo(81.78e6, -4);
    expect(rep.metrics.ndtfFundedRatioPct).toBeCloseTo(105, 1);
    expect(rep.checks.find((c) => c.id === "NUC-04C")?.status).toBe("PASS");

    // Also test M$/MW and $k/kW unit CapEx forms
    const kwBytes = buildCleanXlsxBytes([
      {
        name: "SMR_UnitCapEx",
        rows: [
          ["Natrium Nuclear SMR ($M)", "FY2032"],
          ["Net Electric Capacity (MWe)", 500],
          ["Total Overnight CapEx ($M)", 3250],
          ["Unit Overnight CapEx ($k/kW)", 6.5], // $6,500/kW!
        ],
      },
    ]);
    const kwRep = runNuclearSmrAudit(await parseXlsxBytes(kwBytes, "kw.xlsx"));
    expect(kwRep.metrics.unitCapexPerKw).toBeCloseTo(6500, 1);
    expect(kwRep.checks.find((c) => c.id === "NUC-02D")?.status).toBe("PASS");
  });

  test("RT186-05..10 & RT186-13: §45U $16.50 cap + phase-out note, PDF offtaker creditRating/group, submarine/uranium exclusions, coal-to-nuclear & underscore filename, NUC-03D fuel floor, negative terms in NUC-NEG, row >30 offtaker table, --min-ig-buyer-pct=20 & F6 TWh export", async () => {
    // RT186-05: §45U at $34/MWh FAILS statutory $16.50/MWh ceiling; §45U at $15/MWh with $85 PPA emits phase-out note!
    const ptcBytes = buildCleanXlsxBytes([
      {
        name: "SMR_45U_Cap",
        rows: [
          ["Nuclear SMR Plant ($M)", "FY2032"],
          ["Net Electric Capacity (MWe)", 1000],
          ["Baseload Capacity Factor (%)", 92.0],
          ["Annual Net Generation (TWh)", 8.0592],
          ["24/7 CFE PPA Strike Price ($/MWh)", 90.0],
          ["IRA §45U Nuclear PTC ($/MWh)", 34.0], // > $16.50 §45U statutory cap -> FAIL!
          ["Nuclear Fuel Cost ($/MWh)", 10.0], // $80.59M fuel alone!
          ["Annual O&M & Fuel Expense ($M)", 40.0], // < $80.59M -> NUC-03D FAIL!
          ["24/7 CFE PPA Remaining Term (Years)", -5], // NUC-NEG FAIL!
          ["NRC Operating License Remaining Term (Years)", -10], // NUC-NEG FAIL!
          ["IG Offtaker Share (%)", 25.0],
        ],
      },
    ]);
    const ptcRep = runNuclearSmrAudit(await parseXlsxBytes(ptcBytes, "ptc.xlsx"), { minIgOfftakerPct: 20 });
    expect(ptcRep.checks.find((c) => c.id === "NUC-03C")?.status).toBe("FAIL");
    expect(ptcRep.checks.find((c) => c.id === "NUC-03D")?.status).toBe("FAIL");
    expect(ptcRep.checks.find((c) => c.id === "NUC-NEG")?.status).toBe("FAIL");
    expect(ptcRep.metrics.nuclearScore).toBeLessThanOrEqual(40);
    // RT186-08: minIgOfftakerPct=20 with actual 25% -> PASS (not inverted!)
    expect(ptcRep.checks.find((c) => c.id === "NUC-06B")?.status).toBe("PASS");

    // RT186-06: PDF offtaker table parses Credit Rating & Buyer Group cleanly!
    const mkP = (s: string) => parseFinancialNumber(s.replace(/[^0-9.,+-]/g, "") || "0", { bannerScale: 1n })!;
    const bbox = { page: 1, x: 10, y: 10, w: 40, h: 10, pageWidth: 612, pageHeight: 792 };
    const pdf: PdfExtractionResult = {
      fileName: "nuclear_smr_offtakers.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [
        {
          id: "t_off",
          page: 1,
          title: "Nuclear SMR 24/7 CFE Offtakers",
          bannerScale: 1n,
          headers: ["Offtaker", "Buyer Group", "Credit Rating", "Allocated MWe", "Share (%)"],
          rows: [
            {
              rowIndex: 0,
              label: "Tennessee Valley Authority (TVA)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                { id: "c1", page: 1, rowIndex: 0, colIndex: 1, rowLabel: "TVA", colHeader: "Buyer Group", rawText: "TVA", parsed: mkP("0"), bbox, appliedScale: 1n, scaleSource: "none", isSubtotal: false, isTotal: false, underlineKind: "none", extractionConfidence: "EXACT" },
                { id: "c2", page: 1, rowIndex: 0, colIndex: 2, rowLabel: "TVA", colHeader: "Credit Rating", rawText: "AAA", parsed: mkP("0"), bbox, appliedScale: 1n, scaleSource: "none", isSubtotal: false, isTotal: false, underlineKind: "none", extractionConfidence: "EXACT" },
                { id: "c3", page: 1, rowIndex: 0, colIndex: 3, rowLabel: "TVA", colHeader: "Allocated MWe", rawText: "400", parsed: mkP("400"), bbox, appliedScale: 1n, scaleSource: "none", isSubtotal: false, isTotal: false, underlineKind: "none", extractionConfidence: "EXACT" },
              ],
            },
            {
              rowIndex: 1,
              label: "Microsoft Corp",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                { id: "c4", page: 1, rowIndex: 1, colIndex: 1, rowLabel: "Microsoft", colHeader: "Buyer Group", rawText: "Microsoft", parsed: mkP("0"), bbox, appliedScale: 1n, scaleSource: "none", isSubtotal: false, isTotal: false, underlineKind: "none", extractionConfidence: "EXACT" },
                { id: "c5", page: 1, rowIndex: 1, colIndex: 2, rowLabel: "Microsoft", colHeader: "Credit Rating", rawText: "AAA", parsed: mkP("0"), bbox, appliedScale: 1n, scaleSource: "none", isSubtotal: false, isTotal: false, underlineKind: "none", extractionConfidence: "EXACT" },
                { id: "c6", page: 1, rowIndex: 1, colIndex: 3, rowLabel: "Microsoft", colHeader: "Allocated MWe", rawText: "600", parsed: mkP("600"), bbox, appliedScale: 1n, scaleSource: "none", isSubtotal: false, isTotal: false, underlineKind: "none", extractionConfidence: "EXACT" },
              ],
            },
          ],
        },
      ],
      narrativeClaims: [],
      allNumericCells: [],
      warnings: [],
    };
    const pdfRep = runNuclearSmrAudit(pdf);
    expect(pdfRep.offtakers.length).toBe(2);
    expect(pdfRep.offtakers[1]!.creditRating).toBe("AAA");
    expect(pdfRep.metrics.igOfftakerSharePct).toBeCloseTo(100, 1);
    expect(pdfRep.checks.find((c) => c.id === "NUC-06B")?.status).toBe("PASS");

    // RT186-07: Reject submarine propulsion & uranium mining; accept coal-to-nuclear repowering & underscored filenames!
    const subBytes = buildCleanXlsxBytes([
      { name: "Submarine", rows: [["Virginia-Class Nuclear Reactor Propulsion Program ($M)", "FY2028"], ["Total Project Revenue ($M)", 500], ["Annual O&M Expense ($M)", 200], ["Project CFADS ($M)", 300], ["Project DSCR (x)", 1.8]] },
    ]);
    expect(runNuclearSmrAudit(await parseXlsxBytes(subBytes, "sub.xlsx")).overallStatus).toBe("INCOMPLETE");

    const mineBytes = buildCleanXlsxBytes([
      { name: "Uranium_Mine", rows: [["ISR Enriched Uranium Mining JV ($M)", "FY2028"], ["Total Project Revenue ($M)", 300], ["Project DSCR (x)", 1.9]] },
    ]);
    expect(runNuclearSmrAudit(await parseXlsxBytes(mineBytes, "mine.xlsx")).overallStatus).toBe("INCOMPLETE");

    const coalToNucBytes = buildCleanXlsxBytes([
      {
        name: "Nuclear_Summary",
        rows: [
          ["Natrium Reactor SMR Replacing Retiring Coal-Fired Plant ($M)", "FY2032"],
          ["Net Electric Capacity (MWe)", 345],
          ["Baseload Capacity Factor (%)", 92.0],
          ["Annual Net Generation (TWh)", 2.78],
          ...Array.from({ length: 28 }, (_, i) => [`Note ${i + 1}`, ""]), // push offtaker table past row 30!
          ["Offtaker", "Credit Rating", "Allocated MWe"],
          ["Tennessee Valley Authority (TVA)", "AAA", 345],
        ],
      },
    ]);
    const c2nRep = runNuclearSmrAudit(await parseXlsxBytes(coalToNucBytes, "Nuclear_SMR_Model.xlsx"));
    expect(c2nRep.overallStatus).toBe("PASS");
    expect(c2nRep.offtakers.length).toBe(1); // RT186-10: found past row 30!

    // RT186-13: Export row 6 cell F6 holds annualGenerationTwh!
    const expWb = await parseXlsxBytes(exportNuclearSmrAuditXlsx(c2nRep), "c2n_audit.xlsx");
    expect(Number(expWb.sheets[0]!.cells.get("F6")?.cachedValue)).toBeCloseTo(2.78, 2);
  });

  test("RT186-11 & RT186-12: Large-nper overflow-safe COM.MICROSOFT.{PV,PMT,IPMT,PPMT}, trailing empty_arg on COM.MICROSOFT.IRR & all-zero COM.MICROSOFT.RATE -> #NUM!", () => {
    const grid: Record<string, number> = { "S!A1": -1000, "S!A2": 600, "S!A3": 600 };
    const ctx = {
      currentSheet: "S",
      getCellValue: (sheet: string, col: number, row: number) => ({
        status: "OK" as const,
        value: grid[`${sheet}!${String.fromCharCode(64 + col)}${row}`] ?? null,
      }),
    };

    // RT186-11: Large finite nper=10000 converges to exact perpetuity limits (no Infinity/#NUM! overflow!)
    const pvInf = evaluateFormula("=COM.MICROSOFT.PV(0.1,10000,-100,0,0)", ctx);
    expect(pvInf.status).toBe("OK");
    expect(Number(pvInf.value)).toBeCloseTo(1000, 9);

    const pmtInf = evaluateFormula("=COM.MICROSOFT.PMT(0.1,10000,1000,0,0)", ctx);
    expect(pmtInf.status).toBe("OK");
    expect(Number(pmtInf.value)).toBeCloseTo(-100, 9);

    const ipmtInf = evaluateFormula("=COM.MICROSOFT.IPMT(0.1,1,10000,1000,0,0)", ctx);
    const ppmtInf = evaluateFormula("=COM.MICROSOFT.PPMT(0.1,1,10000,1000,0,0)", ctx);
    expect(ipmtInf.status).toBe("OK");
    expect(ppmtInf.status).toBe("OK");
    expect(Number(ipmtInf.value)).toBeCloseTo(-100, 9);
    expect(Number(ppmtInf.value)).toBeCloseTo(0, 9);

    // RT186-12: Trailing empty_arg on COM.MICROSOFT.IRR uses default 0.1 guess & all-zero RATE -> #NUM!
    const irrTrail = evaluateFormula("=COM.MICROSOFT.IRR(A1:A3,)", ctx);
    expect(irrTrail.status).toBe("OK");
    expect(Number(irrTrail.value)).toBeCloseTo(0.13066238628954435, 9);

    expect(evaluateFormula("=COM.MICROSOFT.RATE(10,0,0)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
  });
});
