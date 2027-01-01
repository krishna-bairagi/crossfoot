import { describe, expect, test } from "bun:test";
import {
  runMuniRevenueBondAudit,
  runMuniRevenueBondAuditFromPdf,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportMuniRevenueBondAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("Red-Team Round 161 Regressions (Crossfoot v17.1.0 — Muni Revenue Bond Indenture & 1,840 Canonical Functions)", () => {
  test("RT161-01 & RT161-08: Zero double-scaling on Bond Series Schedule (XLSX suffix + PDF banner) and summary evaluatedValue strings", async () => {
    // XLSX inline "$620M" on a ($M) schedule + summary formula ="$640M"
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "Revenue_Bond_Indenture",
        rows: [
          ["Airport Authority Master Bond Resolution ($M)", "FY2026"],
          ["Gross Operating Revenues ($M)", { formula: '="$640M"' }],
          ["Operating & Maintenance Expenses excl. D&A ($M)", 360],
          ["Net Pledged Revenues ($M)", 280],
          ["Senior Lien Annual Debt Service ($M)", 112],
          ["Senior Lien DSCR (x)", 2.5],
          ["Total Revenue Bonds Par Outstanding ($M)", 620],
        ],
      },
      {
        name: "Bond_Series_Schedule",
        rows: [
          ["Bond Series", "Lien Tier", "Par Outstanding ($M)", "Coupon (%)", "Annual Debt Service ($M)"],
          ["Series 2022A Airport", "Senior Lien", "$620M", 5.0, "$112M"],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(xlsxBytes, "rt161_01_08.xlsx");
    const rep = runMuniRevenueBondAudit(wb);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.grossOperatingRevenues).toBe(640_000_000);
    expect(rep.metrics.scheduleTotalPar).toBe(620_000_000);
    expect(rep.metrics.scheduleTotalAnnualDs).toBe(112_000_000);

    // PDF bannerScale = 1_000_000n already applied to valueMicro (scaleSource = "banner") must NOT multiply by 1e6 again!
    const pdf: PdfExtractionResult = {
      fileName: "airport_indenture.pdf",
      sha256Hex: "abc",
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      allNumericCells: [],
      tables: [
        {
          page: 1,
          title: "Airport Authority Master Bond Resolution",
          bannerText: "($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Metric", "FY2026"],
          rows: [
            {
              label: "Net Pledged Revenues",
              cells: [
                {
                  colIndex: 0,
                  rawText: "280.0",
                  scaleSource: "banner",
                  parsed: { valueMicro: 280_000_000_000_000n, scaleMultiplier: 1_000_000n, isPercent: false, isBps: false } as never,
                } as never,
              ],
            } as never,
            {
              label: "Senior Lien Annual Debt Service",
              cells: [
                {
                  colIndex: 0,
                  rawText: "112.0",
                  scaleSource: "banner",
                  parsed: { valueMicro: 112_000_000_000_000n, scaleMultiplier: 1_000_000n, isPercent: false, isBps: false } as never,
                } as never,
              ],
            } as never,
            {
              label: "Total Revenue Bonds Par Outstanding",
              cells: [
                {
                  colIndex: 0,
                  rawText: "1,850.0",
                  scaleSource: "banner",
                  parsed: { valueMicro: 1_850_000_000_000_000n, scaleMultiplier: 1_000_000n, isPercent: false, isBps: false } as never,
                } as never,
              ],
            } as never,
          ],
        } as never,
        {
          page: 1,
          title: "Bond Series Schedule",
          bannerText: "($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Bond Series", "Lien Tier", "Par Outstanding", "Coupon", "Annual Debt Service"],
          rows: [
            {
              label: "Series 2024A Airport",
              cells: [
                { colIndex: 0, rawText: "Senior Lien" } as never,
                {
                  colIndex: 1,
                  rawText: "1,850.0",
                  scaleSource: "banner",
                  parsed: { valueMicro: 1_850_000_000_000_000n, scaleMultiplier: 1_000_000n, isPercent: false, isBps: false } as never,
                } as never,
                {
                  colIndex: 2,
                  rawText: "475 bps",
                  scaleSource: "none",
                  parsed: { valueMicro: 475_000_000n, scaleMultiplier: 1n, isPercent: false, isBps: true } as never,
                } as never,
                {
                  colIndex: 3,
                  rawText: "112.0",
                  scaleSource: "banner",
                  parsed: { valueMicro: 112_000_000_000_000n, scaleMultiplier: 1_000_000n, isPercent: false, isBps: false } as never,
                } as never,
              ],
            } as never,
          ],
        } as never,
      ],
      narrativeClaims: [],
      warnings: [],
    };
    const pdfRep = runMuniRevenueBondAuditFromPdf(pdf);
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.metrics.scheduleTotalPar).toBe(1_850_000_000);
    expect(pdfRep.metrics.scheduleTotalAnnualDs).toBe(112_000_000);
    // RT161-10: PDF 475 bps coupon converts cleanly to 4.75% (not 475%!)
    expect(pdfRep.series[0]?.couponPct).toBeCloseTo(4.75, 4);
  });

  test("RT161-02 & RT161-03: Negative O&M, Subordinate DS, DSRF, R&R Deposit & Bonds Par ALL FAIL deterministically", async () => {
    const negBytes = buildCleanXlsxBytes([
      {
        name: "Indenture_Neg",
        rows: [
          ["Airport Revenue Bond Indenture ($M)", "FY2026"],
          ["Gross Operating Revenues ($M)", 640],
          ["Operating & Maintenance Expenses excl. D&A ($M)", -360],
          ["Net Pledged Revenues ($M)", 280],
          ["Senior Lien Annual Debt Service ($M)", 112],
          ["Subordinate Lien Annual Debt Service ($M)", -50],
          ["DSRF Requirement ($M)", -50],
          ["DSRF Funded Balance ($M)", -40],
          ["Renewal & Replacement (R&R) Fund Deposit ($M)", -500],
          ["Residual Surplus Cash Flow ($M)", 718],
          ["Total Revenue Bonds Par Outstanding ($M)", -1850],
          ["Net Utility Plant in Service ($M)", 3100],
          ["Debt-to-Net-Plant Ratio (%)", -59.68],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(negBytes, "neg.xlsx");
    const rep = runMuniRevenueBondAudit(wb);
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.metrics.omExpenses).toBe(-360_000_000);
    const failed = new Set(rep.checks.filter((c) => c.status === "FAIL").map((c) => c.id));
    expect(failed.has("MUNI-NONNEGATIVE-BALANCE-PROOF")).toBe(true);
    expect(failed.has("MUNI-NET-REVENUE-PROOF")).toBe(true);
    expect(failed.has("MUNI-DSRF-FUNDING-PROOF")).toBe(true);
    expect(failed.has("MUNI-FLOW-OF-FUNDS-PROOF")).toBe(true);
    expect(failed.has("MUNI-DEBT-TO-PLANT-PROOF")).toBe(true);
    expect(failed.has("MUNI-DEBT-TO-PLANT-CAP")).toBe(true);
  });

  test("RT161-04: Zero false positives on Corporate IG Bond, Utility 10-K, Solar SPV, Hospital Balance Sheet, REIT & State GO Bond", async () => {
    const nonMuniWorkbooks: Array<[string, Parameters<typeof buildCleanXlsxBytes>[0]]> = [
      [
        "corp_ig_bond.xlsx",
        [
          {
            name: "Corp_IG_Bonds",
            rows: [
              ["Investment-Grade Corporate Senior Unsecured Notes ($M)", "FY2026"],
              ["Senior Lien Annual Debt Service ($M)", 250],
              ["Maximum Annual Debt Service (MADS) ($M)", 280],
              ["Days Cash on Hand (DCOH)", 190],
            ],
          },
        ],
      ],
      [
        "utility_10k.xlsx",
        [
          {
            name: "Regulated_Electric_10K",
            rows: [
              ["Investor-Owned Utility Regulated Electric 10-K ($M)", "FY2026"],
              ["Gross Operating Revenues ($M)", 4500],
              ["Operating & Maintenance Expenses excl. D&A ($M)", 2800],
              ["Debt Service Reserve Fund (DSRF) Funded ($M)", 120],
              ["Net Utility Plant in Service ($M)", 12000],
            ],
          },
        ],
      ],
      [
        "solar_spv.xlsx",
        [
          {
            name: "Solar_SPV",
            rows: [
              ["Project Finance Solar SPV Debt Model ($M)", "FY2026"],
              ["Power Purchase Agreement PPA Tariff Revenue ($M)", 90],
              ["DSRF Requirement ($M)", 15],
              ["DSRF Funded Balance ($M)", 15],
              ["Senior Lien Annual Debt Service ($M)", 45],
            ],
          },
        ],
      ],
      [
        "hospital_bs.xlsx",
        [
          {
            name: "Hospital_Health_System",
            rows: [
              ["Regional Hospital Health System Balance Sheet ($M)", "FY2026"],
              ["Patient Service Revenue ($M)", 900],
              ["Operating & Maintenance Expenses excl. D&A ($M)", 720],
              ["Unrestricted Cash & Investments ($M)", 420],
              ["Days Cash on Hand (DCOH)", 212.9],
              ["Maximum Annual Debt Service (MADS) ($M)", 65],
            ],
          },
        ],
      ],
      [
        "reit_debt.xlsx",
        [
          {
            name: "REIT_Debt",
            rows: [
              ["Industrial REIT Debt Schedule & FFO ($M)", "FY2026"],
              ["Funds From Operations (FFO) ($M)", 410],
              ["Senior Lien Annual Debt Service ($M)", 140],
              ["Days Cash on Hand (DCOH)", 150],
            ],
          },
        ],
      ],
      [
        "state_go.xlsx",
        [
          {
            name: "State_GO_Bond",
            rows: [
              ["State General Obligation GO Bond Full Faith and Credit ($M)", "FY2026"],
              ["Ad Valorem Tax Revenue ($M)", 8200],
              ["Senior Lien Annual Debt Service ($M)", 610],
              ["Unrestricted Cash & Investments ($M)", 2400],
            ],
          },
        ],
      ],
    ];

    for (const [name, sheets] of nonMuniWorkbooks) {
      const wb = await parseXlsxBytes(buildCleanXlsxBytes(sheets), name);
      const rep = runMuniRevenueBondAudit(wb);
      expect(rep.overallStatus).toBe("INCOMPLETE");
      expect(rep.checks.length).toBe(0);
    }
  });

  test("RT161-05, RT161-06, RT161-07, RT161-09, RT161-10 & RT161-11: Multi-table/Sub-lien/MADS tie-out, partial IRS 3-prong WARN, single-sheet no-Total summary parsing, duplicate/negative/VRDB/DSRF-col guards", async () => {
    // 1. Multi-table unreported series + MADS mismatch + Sub lien mismatch + overlapping "Senior-Subordinate" + duplicate/negative/invalid rows
    const fraudBytes = buildCleanXlsxBytes([
      {
        name: "Indenture_Summary",
        rows: [
          ["Water & Sewer Revenue Bond Indenture ($M)", "FY2026"],
          ["Gross Operating Revenues ($M)", 500],
          ["Operating & Maintenance Expenses excl. D&A ($M)", 220],
          ["Net Pledged Revenues ($M)", 280],
          ["Senior Lien Annual Debt Service ($M)", 100],
          ["Subordinate Lien Annual Debt Service ($M)", 40],
          ["Total All-In Annual Debt Service ($M)", 140],
          ["Pro-Forma Maximum Annual Debt Service (MADS) ($M)", 150],
          ["DSRF Requirement ($M)", 150], // Only 2/3 prongs (no Avg Annual DS!) -> must WARN on MUNI-DSRF-3PRONG-PROOF!
          ["Total Revenue Bonds Par Outstanding ($M)", 1800],
        ],
      },
      {
        name: "Bond_Schedule_A",
        rows: [
          ["Bond Series", "Lien Tier", "Par Outstanding ($M)", "Coupon (%)", "Debt Service Reserve Fund (DSRF) ($M)", "Annual Debt Service ($M)", "MADS ($M)", "Final Maturity"],
          ["Series 2020A", "Senior Lien", 1000, 5.0, 99, 100, 110, 2050],
          ["Series 2020A", "Senior-Subordinate", 800, 150.0, 51, 55, 190, 2099], // dup name, invalid coupon 150%, sub-lien DS 55 != 40, MADS 300 != 150!
        ],
      },
      {
        name: "Bond_Schedule_B",
        rows: [
          ["Bond Series", "Lien Tier", "Par Outstanding ($M)", "Coupon (%)", "Annual Debt Service ($M)"],
          ["Series 2025C Off-Sheet", "Subordinate Lien", 500, 4.5, 25], // Multi-table extra $500M par must NOT be ignored!
        ],
      },
    ]);
    const fraudWb = await parseXlsxBytes(fraudBytes, "fraud_muni.xlsx");
    const fraudRep = runMuniRevenueBondAudit(fraudWb);
    expect(fraudRep.overallStatus).toBe("FAIL");
    const byId = new Map(fraudRep.checks.map((c) => [c.id, c]));
    // RT161-06: Partial IRS 3-prong (2/3 prongs: 10% Par = 180, 100% MADS = 150, missing 125% Avg DS) MUST WARN, not PASS!
    expect(byId.get("MUNI-DSRF-3PRONG-PROOF")?.status).toBe("WARN");
    // RT161-05 & RT161-11: DSRF column did NOT hijack Annual DS; Schedule B added $500M Par; Senior-Subordinate went ONLY to sub lien!
    expect(fraudRep.metrics.scheduleTotalPar).toBe(2_300_000_000);
    expect(fraudRep.metrics.scheduleSeniorAnnualDs).toBe(100_000_000);
    expect(fraudRep.metrics.scheduleSubAnnualDs).toBe(80_000_000);
    expect(byId.get("MUNI-SCHEDULE-PAR-PROOF")?.status).toBe("FAIL");
    expect(byId.get("MUNI-SCHEDULE-SUB-LIEN-PROOF")?.status).toBe("FAIL");
    expect(byId.get("MUNI-SCHEDULE-MADS-PROOF")?.status).toBe("FAIL");
    // RT161-09: Duplicate series + 150% coupon caught!
    expect(byId.get("MUNI-SCHEDULE-SANITY-PROOF")?.status).toBe("FAIL");

    // 2. RT161-07: Single-sheet workbook with Bond Series table ABOVE summary (no Total row!) + RT161-10 VRDB 0.25% coupon!
    const singleSheetBytes = buildCleanXlsxBytes([
      {
        name: "Airport_Single_Sheet",
        rows: [
          ["Bond Series", "Lien Tier", "Par Outstanding ($M)", "Coupon (%)", "Annual Debt Service ($M)"],
          ["Series 2024A VRDB", "Senior Lien", 200, 0.25, 2],
          ["Series 2024B VRDB", "Senior Lien", 300, 0.2, 3],
          ["Gross Operating Revenues ($M)", 120],
          ["Operating & Maintenance Expenses excl. D&A ($M)", 114.75],
          ["Net Pledged Revenues ($M)", 5.25],
          ["Senior Lien Annual Debt Service ($M)", 5],
          ["Senior Lien DSCR (x)", 1.05], // < 1.25x breach!
        ],
      },
    ]);
    const singleWb = await parseXlsxBytes(singleSheetBytes, "single_sheet.xlsx");
    const singleRep = runMuniRevenueBondAudit(singleWb);
    expect(singleRep.overallStatus).toBe("FAIL");
    expect(singleRep.checks.some((c) => c.id === "MUNI-SENIOR-RATE-COVENANT" && c.status === "FAIL")).toBe(true);
    // RT161-10: VRDB 0.25% and 0.20% coupons must NOT be 100x inflated to 25% / 20%!
    expect(singleRep.series[0]?.couponPct).toBeCloseTo(0.25, 4);
    expect(singleRep.series[1]?.couponPct).toBeCloseTo(0.2, 4);
  });

  test("RT161-12, RT161-13 & RT161-14: COM.MICROSOFT.CHISQ.TEST LAMBDA -> #VALUE!, F.TEST single-eval & integer exporter formatting", async () => {
    const grid: Record<string, number> = {
      A1: 1, A2: 2, A3: 3,
      B1: 10, B2: 20, B3: 30,
      C1: 12, C2: 19, C3: 31,
    };
    let getCalls = 0;
    const ctx: EvalContext = {
      currentSheet: "Sheet1",
      getCellValue: (_sheet, col, row) => {
        getCalls++;
        const colL = String.fromCharCode(64 + col);
        return { status: "OK", value: grid[`${colL}${row}`] ?? null };
      },
      getSheetIndex: () => 1,
      getSheetCount: () => 1,
    };

    // RT161-12: LAMBDA args to COM.MICROSOFT.CHISQ.TEST must return #VALUE! (not #N/A)
    expect(evaluateFormula("=COM.MICROSOFT.CHISQ.TEST(LAMBDA(x,x),B1:B3)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.CHISQ.TEST(VSTACK(1,2,3),LAMBDA(x,x))", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.CHISQ.TEST(LAMBDA(x,x),LAMBDA(x,x))", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // RT161-13: Dynamic ref-returning IF(..., B1:B3, C1:C3) inside COM.MICROSOFT.F.TEST evaluates condition cell A1 ONCE (not twice!)
    getCalls = 0;
    const ftRes = evaluateFormula("=COM.MICROSOFT.F.TEST(IF(A1>0,B1:B3,C1:C3),C1:C3)", ctx);
    expect(ftRes.status).toBe("OK");
    // 1 read for A1 condition + 3 reads for B1:B3 + 3 reads for C1:C3 = 7 total (would be 8 if double-evaluated!)
    expect(getCalls).toBe(7);

    // RT161-14: Exporter uses integer formatting for Series Count / COUNT checks and unstyled plain integer for Final Maturity Year
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Airport_Indenture",
          rows: [
            ["Airport Revenue Bond Indenture ($M)", "FY2026"],
            ["Net Pledged Revenues ($M)", 280],
            ["Senior Lien Annual Debt Service ($M)", 112],
            ["Total Revenue Bonds Par Outstanding ($M)", 620],
          ],
        },
        {
          name: "Bond_Series_Schedule",
          rows: [
            ["Bond Series", "Lien Tier", "Par Outstanding ($M)", "Coupon (%)", "Annual Debt Service ($M)", "Final Maturity"],
            ["Series 2019A", "Senior Lien", 620, 5.0, 112, 2049],
          ],
        },
      ]),
      "exp_int.xlsx",
    );
    const rep = runMuniRevenueBondAudit(wb);
    const expBytes = exportMuniRevenueBondAuditXlsx(rep);
    const parsed = await parseXlsxBytes(expBytes, "exp_int_out.xlsx");
    const seriesSheet = parsed.sheets.find((s) => s.name === "_Crossfoot_MuniRev_Series")!;
    expect(seriesSheet.cells.get("G2")?.cachedValue).toBe(2049);
  });
});
