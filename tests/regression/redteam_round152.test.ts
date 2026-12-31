import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  parseFinancialNumber,
  runCarbonEtsTransitionAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import { buildCleanXlsxBytes, evaluateFormula, parseXlsxBytes } from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Red-Team Round 152 — Carbon Credits / EU ETS / CBAM Super-Engine #40 & Historic 1,750-Fn *_ADD Hardening (RT152-01..RT152-14)", () => {
  test("RT152-01: Facility Net Deficit footing (CARBON-SCHED-FOOT-DEF) & Headline Deficit/Free reconciliation catch discrepancies", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Carbon_ETS_Summary",
          rows: [
            ["Nordic Steel (EUR in millions)", "FY2026"],
            ["Verified EU ETS Emissions (tCO2e)", 1_000_000],
            ["Free EU ETS Allocation (tCO2e)", 500_000],
            ["Net Allowance Deficit (tCO2e)", 500_000],
            ["Compliance Carbon Price (€/t)", 80.0],
            ["ETS Cash Compliance Liability (€M)", 40.0],
          ],
        },
        {
          name: "Facility_ETS_Schedule",
          rows: [
            ["Facility", "Verified Emissions (tCO2e)", "Free Allocation (tCO2e)", "Net Deficit (tCO2e)", "Carbon Price (€/t)", "Compliance Cost (€M)"],
            ["Mill A", 600_000, 350_000, 250_000, 80.0, 20.0],
            ["Mill B", 400_000, 250_000, 150_000, 80.0, 12.0],
            ["Total Facilities", 1_000_000, 600_000, 999_999, "", 32.0], // Bad Net Deficit footing + mismatch vs Headline Free (500k) & Deficit (500k)!
          ],
        },
      ]),
      "rt152_01.xlsx",
    );
    const rep = runCarbonEtsTransitionAudit({ xlsxModel: wb });
    expect(rep.checks.find((c) => c.id === "CARBON-SCHED-FOOT-DEF")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "CARBON-SCHED-HEADLINE-FREE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "CARBON-SCHED-HEADLINE-DEF")?.status).toBe("FAIL");
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.metrics.carbonScore).toBeLessThanOrEqual(55);
  });

  test("RT152-02: Project_Budget with 'Scope 1 Site Prep' / 'Scope 2 Mechanical' returns INCOMPLETE & shadow carbon price is ignored", async () => {
    const budgetWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Project_Budget",
          rows: [
            ["Factory Expansion CapEx Budget ($M)", "FY2026"],
            ["Scope 1 Site Prep", 12.5],
            ["Scope 2 Mechanical", 18.0],
            ["Scope 3 Electrical", 9.5],
            ["Total Revenue", 400.0],
          ],
        },
      ]),
      "rt152_02_budget.xlsx",
    );
    expect(runCarbonEtsTransitionAudit({ xlsxModel: budgetWb }).overallStatus).toBe("INCOMPLETE");

    const shadowWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Carbon_ETS_Summary",
          rows: [
            ["Industrial Co (EUR in millions)", "FY2026"],
            ["Verified EU ETS Emissions (tCO2e)", 1_000_000],
            ["Free EU ETS Allocation (tCO2e)", 500_000],
            ["Net Allowance Deficit (tCO2e)", 500_000],
            ["Shadow Carbon Price (€/t)", 150.0], // Must NOT be picked as compliance price!
            ["Compliance Carbon Price (€/t)", 80.0],
            ["ETS Cash Compliance Liability (€M)", 40.0],
          ],
        },
      ]),
      "rt152_02_shadow.xlsx",
    );
    const rep = runCarbonEtsTransitionAudit({ xlsxModel: shadowWb });
    expect(rep.metrics.complianceCarbonPrice).toBe(80);
    expect(rep.checks.find((c) => c.id === "CARBON-ETS-LIABILITY-PROOF")?.status).toBe("PASS");
  });

  test("RT152-03: Inline MtCO2e / ktCO2e scaling, Unicode tCO₂e, and 'millions of tonnes' / 'tCO2e/€M' banner isolation", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Carbon_ETS_Summary",
          rows: [
            ["Nordic Industrial — GHG Inventory (in millions of tonnes; Carbon Intensity tCO2e/€M)", "FY2026"],
            ["Scope 1 Direct Emissions (tCO₂e)", "1.2 MtCO2e"],
            ["Scope 2 Market-Based Emissions (t CO2e)", "300 ktCO₂e"],
            ["Scope 1+2 Operational Emissions (metric tonnes)", 1_500_000],
            ["Verified EU ETS Emissions (tCO₂e)", "1.0 MtCO2e"],
            ["Free EU ETS Allocation (tCO₂e)", "500 ktCO2e"],
            ["Net Allowance Deficit (tCO₂e)", 500_000],
            ["Compliance Carbon Price (€/t)", 80.0],
            ["ETS Cash Compliance Liability (€)", 40_000_000], // Must stay €40M, NOT €40T from poisoned moneyBannerScale!
          ],
        },
      ]),
      "rt152_03.xlsx",
    );
    const rep = runCarbonEtsTransitionAudit({ xlsxModel: wb });
    expect(rep.metrics.scope1EmissionsTonnes).toBe(1_200_000);
    expect(rep.metrics.scope2EmissionsTonnes).toBe(300_000);
    expect(rep.metrics.verifiedEtsEmissionsTonnes).toBe(1_000_000);
    expect(rep.metrics.freeEtsAllocationTonnes).toBe(500_000);
    expect(rep.metrics.etsComplianceLiability).toBe(40_000_000);
    expect(rep.checks.find((c) => c.id === "CARBON-S12-BRIDGE")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.id === "CARBON-ETS-LIABILITY-PROOF")?.status).toBe("PASS");
  });

  test("RT152-04 & RT152-05: Negative/out-of-range inputs & facility schedule violations FAIL and cap carbonScore <= 55", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Carbon_ETS_Summary",
          rows: [
            ["Bad Inputs Co (EUR in millions)", "FY2026"],
            ["Scope 1 Direct Emissions (tCO2e)", -1_000_000],
            ["Banked Carryover Allowances (tCO2e)", -50_000],
            ["Hedged Allowances (tCO2e)", -20_000],
            ["Accrued Carbon Liability Provision (€M)", -5.0],
            ["CBAM Covered Import Emissions (tCO2e)", -10_000],
            ["CBAM Origin Carbon Price (€/t)", -10.0],
            ["Prior Year Emissions (tCO2e)", 0],
            ["Carbon Removal Share (%)", 140.0],
            ["VCM Registry Verification Rate (%)", 120.0],
            ["Verified EU ETS Emissions (tCO2e)", 1_000_000],
            ["Free EU ETS Allocation (tCO2e)", 500_000],
            ["Compliance Carbon Price (€/t)", 80.0],
            ["ETS Cash Compliance Liability (€M)", 40.0],
          ],
        },
        {
          name: "Facility_ETS_Schedule",
          rows: [
            ["Facility", "Verified Emissions (tCO2e)", "Free Allocation (tCO2e)", "Net Deficit (tCO2e)", "Carbon Price (€/t)", "Compliance Cost (€M)", "Hedged (%)"],
            ["Bad Mill", 500_000, -100_000, 600_000, -5.0, -3.0, 130.0],
          ],
        },
      ]),
      "rt152_04.xlsx",
    );
    const rep = runCarbonEtsTransitionAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.metrics.carbonScore).toBeLessThanOrEqual(55);
    for (const id of [
      "CARBON-S1-NEG",
      "CARBON-BANKED-NEG",
      "CARBON-HEDGED-NEG",
      "CARBON-PROVISION-NEG",
      "CARBON-CBAM-TONNES-NEG",
      "CARBON-CBAM-ORIGIN-PRICE-NEG",
      "CARBON-PRIOR-NONPOS",
      "CARBON-REMOVAL-RANGE",
      "CARBON-REGISTRY-RANGE",
      "CARBON-SCHED-NEG-FREE-2",
      "CARBON-SCHED-NEG-COST-2",
      "CARBON-SCHED-NONPOS-PRICE-2",
      "CARBON-SCHED-HEDGE-RANGE-2",
    ]) {
      expect(rep.checks.find((c) => c.id === id)?.status).toBe("FAIL");
    }
  });

  test("RT152-06: Net Allowance Surplus emits PASS on CARBON-HEDGE-COV-GATE, while >105% over-hedge emits WARNING", async () => {
    const surplusWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Carbon_ETS_Summary",
          rows: [
            ["Surplus Utility (EUR in millions)", "FY2026"],
            ["Verified EU ETS Emissions (tCO2e)", 400_000],
            ["Free EU ETS Allocation (tCO2e)", 500_000],
            ["Net Allowance Deficit (tCO2e)", -100_000],
            ["Compliance Carbon Price (€/t)", 80.0],
            ["ETS Cash Compliance Liability (€M)", 0.0],
            ["ETS Hedge Coverage (%)", 0.0],
          ],
        },
      ]),
      "rt152_06_surplus.xlsx",
    );
    const sRep = runCarbonEtsTransitionAudit({ xlsxModel: surplusWb });
    expect(sRep.checks.find((c) => c.id === "CARBON-HEDGE-COV-GATE")?.status).toBe("PASS");
    expect(sRep.overallStatus).toBe("PASS");

    const overWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Carbon_ETS_Summary",
          rows: [
            ["OverHedged Co (EUR in millions)", "FY2026"],
            ["Verified EU ETS Emissions (tCO2e)", 1_000_000],
            ["Free EU ETS Allocation (tCO2e)", 600_000],
            ["Net Allowance Deficit (tCO2e)", 400_000],
            ["Hedged Allowances (tCO2e)", 500_000], // 125% over-hedged -> WARNING!
            ["Compliance Carbon Price (€/t)", 80.0],
            ["ETS Cash Compliance Liability (€M)", 32.0],
          ],
        },
      ]),
      "rt152_06_over.xlsx",
    );
    const oRep = runCarbonEtsTransitionAudit({ xlsxModel: overWb });
    expect(oRep.checks.find((c) => c.id === "CARBON-HEDGE-COV-GATE")?.status).toBe("WARNING");
  });

  test("RT152-07 & RT152-08: Non-positive EBITDA with positive carbon cost fails CARBON-EBITDA-IMPACT-GATE & Prior Year Scope 1+2 compares apples-to-apples", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Carbon_ETS_Summary",
          rows: [
            ["Distressed Steel (EUR in millions)", "FY2026"],
            ["Scope 1 Direct Emissions (tCO2e)", 800_000],
            ["Scope 2 Market-Based Emissions (tCO2e)", 200_000],
            ["Scope 1+2 Operational Emissions (tCO2e)", 1_000_000],
            ["Scope 3 Value-Chain Emissions (tCO2e)", 5_000_000],
            ["Total GHG Footprint (tCO2e)", 6_000_000],
            ["Prior Year Scope 1+2 Emissions (tCO2e)", 1_100_000], // 9.09% reduction vs Scope 1+2 (1M), NOT -445% vs Total GHG (6M)!
            ["YoY Emissions Reduction (%)", 9.09],
            ["CBAM Covered Import Emissions (tCO2e)", 200_000],
            ["CBAM Origin Carbon Price (€/t)", 20.0],
            ["Compliance Carbon Price (€/t)", 80.0],
            ["Consolidated EBITDA (€M)", -50.0],
          ],
        },
      ]),
      "rt152_07_08.xlsx",
    );
    const rep = runCarbonEtsTransitionAudit({ xlsxModel: wb });
    expect(rep.checks.find((c) => c.id === "CARBON-YOY-RED-PROOF")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.id === "CARBON-SBTI-PACE-GATE")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.id === "CARBON-EBITDA-IMPACT-GATE")?.status).toBe("FAIL");
  });

  test("RT152-09 & RT152-10: PDF scale/currency/bps guards + institutional synonyms ('Free Allocation', 'UK ETS Price', 'IFRS S2 Carbon Provision', 'Total EU ETS')", async () => {
    const bbox = { page: 1, x: 0, y: 0, w: 50, h: 10, pageWidth: 612, pageHeight: 792 };
    let cid = 0;
    const mkCell = (rawText: string, colHeader = "FY2026", rowLabel = "", rowIndex = 0, colIndex = 1) => {
      const parsed = parseFinancialNumber(rawText.replace(/\s*(?:mtco2e?|ktco2e?|tco2e?|bps)\s*$/i, "").trim())!;
      return {
        id: `c${++cid}`,
        page: 1,
        rowIndex,
        colIndex,
        rowLabel,
        colHeader,
        rawText,
        parsed,
        bbox,
        appliedScale: 1n,
        scaleSource: "none" as const,
        isSubtotal: false,
        isTotal: false,
        underlineKind: "none" as const,
        extractionConfidence: "EXACT" as const,
      };
    };
    const mkRow = (rowIndex: number, label: string, cells: ReturnType<typeof mkCell>[], isTotal = false) => ({
      rowIndex,
      label,
      isSubtotal: false,
      isTotal,
      underlineKind: (isTotal ? "double" : "none") as "none" | "single" | "double",
      cells,
    });
    const pdfModel: PdfExtractionResult = {
      fileName: "uk_ets_ifrs_s2.pdf",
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
          id: "T1",
          page: 1,
          title: "UK ETS & IFRS S2 Compliance Summary (GBP in millions)",
          headers: ["Metric", "FY2026"],
          bannerScale: 1_000_000n,
          rows: [
            mkRow(0, "Verified GHG Emissions", [mkCell("1.0M")]),
            mkRow(1, "Free Allocation", [mkCell("500K")]),
            mkRow(2, "Net Allowance Deficit", [mkCell("500K")]),
            mkRow(3, "UK ETS Price", [mkCell("60.0")]),
            mkRow(4, "ETS Compliance Liability", [mkCell("30.0")]),
            mkRow(5, "IFRS S2 Carbon Provision", [mkCell("30.0")]),
            mkRow(6, "YoY Emissions Reduction", [mkCell("520 bps")]),
          ],
        },
        {
          id: "T2",
          page: 1,
          title: "Facility ETS Schedule",
          headers: ["Facility", "Verified Emissions", "Free Allocation", "Net Deficit", "Compliance Cost (£M)"],
          bannerScale: 1_000_000n,
          rows: [
            mkRow(0, "Teesside Works", [mkCell("600K", "Verified Emissions"), mkCell("300K", "Free Allocation"), mkCell("300K", "Net Deficit"), mkCell("18.0", "Compliance Cost (£M)")]),
            mkRow(1, "Port Talbot", [mkCell("400K", "Verified Emissions"), mkCell("200K", "Free Allocation"), mkCell("200K", "Net Deficit"), mkCell("12.0", "Compliance Cost (£M)")]),
            mkRow(2, "Total EU ETS", [mkCell("1.0M", "Verified Emissions"), mkCell("500K", "Free Allocation"), mkCell("500K", "Net Deficit"), mkCell("30.0", "Compliance Cost (£M)")], true),
          ],
        },
      ],
      narrativeClaims: [
        {
          id: "N1",
          page: 1,
          label: "Retired Carbon Offsets",
          contextSnippet: "Retired Carbon Offsets €50M",
          rawText: "€50M", // Currency-tagged claim on TONNES field must be REJECTED!
          parsed: parseFinancialNumber("€50M")!,
          bbox,
        },
      ],
    };
    const rep = runCarbonEtsTransitionAudit({ pdfModel });
    expect(rep.metrics.currency).toBe("GBP");
    expect(rep.metrics.verifiedEtsEmissionsTonnes).toBe(1_000_000);
    expect(rep.metrics.freeEtsAllocationTonnes).toBe(500_000);
    expect(rep.metrics.yoyReductionPct).toBeCloseTo(5.2, 2);
    expect(rep.metrics.retiredOffsetsTonnes).toBeUndefined();
    expect(rep.checks.find((c) => c.id === "CARBON-SCHED-FOOT-VER")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.id === "CARBON-SCHED-FOOT-DEF")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.id === "CARBON-IAS37-PROVISION-PROOF")?.status).toBe("PASS");
    expect(rep.overallStatus).toBe("PASS");
  });

  test("RT152-11, RT152-12, RT152-13: Formula *_ADD hardening (LET_ADD shadowed 3D name, TEXTBEFORE_ADD/TEXTAFTER_ADD notFound, PIVOTBY_ADD/GROUPBY_ADD strict checks)", () => {
    const ctx = {
      currentSheet: "Sheet1",
      resolveDefinedName: (name: string) => (name === "a" || name === "x" ? "Sheet1:Sheet2!A1" : undefined),
      getCellValue: (sh: string, col: number, row: number) => {
        if (sh.toLowerCase() === "sheet1" && col === 1 && row === 1) return { status: "OK" as const, value: "Eng" };
        if (sh.toLowerCase() === "sheet1" && col === 1 && row === 2) return { status: "OK" as const, value: "Sales" };
        if (sh.toLowerCase() === "sheet1" && col === 2 && row === 1) return { status: "OK" as const, value: "US" };
        if (sh.toLowerCase() === "sheet1" && col === 2 && row === 2) return { status: "OK" as const, value: "EU" };
        if (sh.toLowerCase() === "sheet1" && col === 3 && row === 1) return { status: "OK" as const, value: 100 };
        if (sh.toLowerCase() === "sheet1" && col === 3 && row === 2) return { status: "OK" as const, value: 200 };
        if (sh.toLowerCase() === "sheet1" && col === 4 && row === 1) return { status: "OK" as const, value: 10 };
        if (sh.toLowerCase() === "sheet1" && col === 4 && row === 2) return { status: "OK" as const, value: 20 };
        return { status: "OK" as const, value: null };
      },
    };
    // RT152-11: Local binding shadows 3D defined name!
    expect(evaluateFormula("=LET_ADD(a,10,a*2)", ctx)).toEqual({ status: "OK", value: 20 });
    expect(evaluateFormula("=LAMBDA(x,ISOMITTED_ADD(x))()", ctx)).toEqual({ status: "OK", value: true });
    // RT152-12: TEXTBEFORE_ADD / TEXTAFTER_ADD if_not_found rejects non-scalar/array/LAMBDA
    expect(evaluateFormula('=TEXTBEFORE_ADD("ABC","Z",1,0,0,A1:A2)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=TEXTAFTER_ADD("ABC","Z",1,0,0,LAMBDA(x,x))', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    // RT152-13: GROUPBY_ADD / PIVOTBY_ADD strict non-integer, 2D filter_array, out-of-bounds sortOrder, multi-col values
    expect(evaluateFormula("=GROUPBY_ADD(A1:A2,C1:C2,SUM,0.5)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=GROUPBY_ADD(A1:A2,C1:C2,SUM,0,0,,A1:B2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=PIVOTBY_ADD(A1:A2,B1:B2,C1:D2,SUM,0,0,0,0)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=PIVOTBY_ADD(A1:A2,B1:B2,C1:C2,SUM,0,0,99,0)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });

  test("RT152-14: CLI `crossfoot carbon` rejects out-of-range thresholds with exit code 1 and non-overridable floor/ceiling NOTE lines", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-rt152-14-"));
    const errs: string[] = [];
    const origErr = console.error;
    try {
      const inPath = join(dir, "carbon.xlsx");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Carbon_ETS_Summary",
            rows: [
              ["Nordic Steel (EUR in millions)", "FY2026"],
              ["Verified EU ETS Emissions (tCO2e)", 1_000_000],
              ["Free EU ETS Allocation (tCO2e)", 500_000],
              ["Net Allowance Deficit (tCO2e)", 500_000],
              ["Compliance Carbon Price (€/t)", 80.0],
              ["ETS Cash Compliance Liability (€M)", 40.0],
            ],
          },
        ]),
      );
      console.error = (...args: unknown[]) => errs.push(args.map(String).join(" "));
      const cases: Array<[string, string, string]> = [
        ["--min-sbti-reduction", "-2", "non-overridable SBTi transition pathway breach floor"],
        ["--min-hedge-coverage", "10", "non-overridable ETS allowance hedge coverage floor"],
        ["--max-offset-reliance", "80", "non-overridable SBTi greenwashing offset reliance ceiling"],
        ["--max-carbon-ebitda", "40", "non-overridable carbon compliance EBITDA solvency stress ceiling"],
      ];
      for (const [flag, badVal, expectedNote] of cases) {
        errs.length = 0;
        const rc = await runCli(["carbon", inPath, flag, badVal]);
        expect(rc).toBe(1);
        expect(errs.join("\n")).toContain(expectedNote);
      }
    } finally {
      console.error = origErr;
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
