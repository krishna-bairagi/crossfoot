import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  detectRowScaleOverride,
  parseFinancialNumber,
  runOffshoreWindAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Round 185 Red-Team Regression Suite (Crossfoot v19.8.0 — Offshore Wind #73 & 2,080 Canonical Fns)", () => {
  test("RT185-01..04: Banner scale ($M)/(£M)/(USD B) without bare (B), no-space & p/kWh/¢/kWh units, $4.2M/MW CapEx normalization, cap/kWh boundary & kWh generation", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Summary (£M)",
        rows: [
          ["Hornsea Three Offshore Wind Phase (B)", "FY2030"],
          ["Wind Turbine Count", "80WTGs"],
          ["Unit Wind Turbine Rating (MW)", "15MW"],
          ["Nameplate Capacity (MW)", "1,200MW"],
          ["P50 Net Capacity Factor (%)", 50.0],
          ["Annual P50 Generation (kWh)", 5_256_000_000], // 5,256 GWh exact!
          ["Total Project CapEx", 4800], // £4,800M via sheet banner (£M)!
          ["Unit Offshore CapEx (£/MW)", "£4.0M/MW"], // £4,000/kW exact (NOT £4B/kW!)
          ["Total Funding Sources", 4800],
          ["CfD Strike Price (p/kWh)", "7.3p/kWh"], // £73/MWh!
          ["CfD Contracted Share (%)", 100.0],
          ["Annual Contracted CfD Revenue", 383.69], // 5256 * 1000 * 73 / 1e6 = £383.688M
        ],
      },
    ]);
    const rep = runOffshoreWindAudit(await parseXlsxBytes(bytes, "hornsea.xlsx"));
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.turbineCount).toBe(80);
    expect(rep.metrics.turbineRatingMw).toBe(15);
    expect(rep.metrics.nameplateCapacityMw).toBe(1200);
    expect(rep.metrics.annualP50GenerationGwh).toBeCloseTo(5256, 1);
    expect(rep.metrics.totalProjectCapex).toBeCloseTo(4.8e9, -4);
    expect(rep.metrics.unitCapexPerKw).toBeCloseTo(4000, 1);
    expect(rep.metrics.cfdStrikePricePerMwh).toBeCloseTo(73, 1);

    // RT185-04: "EUR cap/kWh" = 0.08 -> €80/MWh (never 0.8 via false p/kWh!) and DKK/kWh = 0.55 -> 550/MWh
    const capKwhBytes = buildCleanXlsxBytes([
      {
        name: "NorthSea_EUR",
        rows: [
          ["North Sea Offshore Wind (€M)", "FY2030"],
          ["Nameplate Capacity (MW)", 1000],
          ["P50 Net Capacity Factor (%)", 50.0],
          ["Annual P50 Net Generation (GWh)", 4380],
          ["CfD Strike Price (EUR cap/kWh)", 0.08],
          ["CfD Contracted Share (%)", 100.0],
          ["Annual Contracted CfD Revenue (€M)", 350.4], // 4380 * 1000 * 80 / 1e6 = €350.4M
        ],
      },
    ]);
    const capRep = runOffshoreWindAudit(await parseXlsxBytes(capKwhBytes, "eur_cap.xlsx"));
    expect(capRep.metrics.cfdStrikePricePerMwh).toBeCloseTo(80, 1);
    expect(capRep.checks.find((c) => c.id === "OW-03A")?.status).toBe("PASS");

    // RT185-03: Numeric 4200 under ($/MW) = $4.20/kW (not $4,200/kW)
    const rawMwBytes = buildCleanXlsxBytes([
      {
        name: "OW_RawMW",
        rows: [
          ["Offshore Wind Model ($M)", "FY2030"],
          ["Nameplate Capacity (MW)", 1000],
          ["Total Project CapEx ($M)", 4200],
          ["Unit Offshore CapEx ($/MW)", 4200], // wrong unit: $4,200/MW = $4.20/kW vs $4,200/kW -> OW-02D FAIL!
        ],
      },
    ]);
    const rawMwRep = runOffshoreWindAudit(await parseXlsxBytes(rawMwBytes, "raw_mw.xlsx"));
    expect(rawMwRep.metrics.unitCapexPerKw).toBeCloseTo(4.2, 2);
    expect(rawMwRep.checks.find((c) => c.id === "OW-02D")?.status).toBe("FAIL");
  });

  test("RT185-05..07: Single-sheet offtaker + metrics, EVAL_ERROR on offtaker tab, Total break, OW-02E funding plug catch, unrated/SD/outlook ratings & tightened sovereign check", async () => {
    // RT185-05 + RT185-06: Single-sheet with embedded offtaker table + metrics below + funding plug!
    const singleBytes = buildCleanXlsxBytes([
      {
        name: "Offshore_Wind_Single",
        rows: [
          ["Offshore Wind Project Model ($M)", "FY2030"],
          ["Offtaker", "Credit Rating", "Allocated MW"],
          ["Low Carbon Contracts Company (LCCC)", "AA", 100],
          ["Sketchy Corp", "NR", 900],
          ["Total", "", 1000],
          ["Sensitivity Case -10%", "BB", 900], // MUST be ignored after Total!
          ["Nameplate Capacity (MW)", 1000],
          ["Total Project CapEx ($M)", 4500],
          ["Senior Project Debt ($M)", 2000],
          ["Sponsor Equity ($M)", 1000],
          ["Total Funding Sources ($M)", 4500], // $1,500M funding plug!
          ["P50 Project DSCR (x)", 0.5],
          ["Broken Formula", { formula: "=1/0" }],
        ],
      },
    ]);
    const singleRep = runOffshoreWindAudit(await parseXlsxBytes(singleBytes, "single.xlsx"));
    expect(singleRep.offtakers.length).toBe(2); // Sensitivity Case NOT ingested!
    expect(singleRep.metrics.totalProjectCapex).toBeCloseTo(4.5e9, -4);
    expect(singleRep.metrics.p50Dscr).toBeCloseTo(0.5, 2);
    expect(singleRep.metrics.igOfftakerSharePct).toBeCloseTo(10, 1); // 100 / 1000 = 10%, NOT 100%!
    expect(singleRep.checks.find((c) => c.id === "OW-ERR")?.status).toBe("FAIL");
    expect(singleRep.checks.find((c) => c.id === "OW-02E")?.status).toBe("FAIL");
    expect(singleRep.checks.find((c) => c.id === "OW-06B")?.status).toBe("FAIL");

    // RT185-07: "BBB- (Negative)" = IG, "SD" = sub-IG, "Sovereign Metals Ltd" != sovereign CfD entity
    const ratingBytes = buildCleanXlsxBytes([
      {
        name: "Offshore_Wind_Ratings",
        rows: [
          ["North Sea Offshore Wind ($M)", "FY2030"],
          ["Nameplate Capacity (MW)", 1000],
          ["Total Project CapEx ($M)", 4000],
          ["Total Funding Sources ($M)", 4000],
        ],
      },
      {
        name: "Offtakers",
        rows: [
          ["Power Buyer", "Credit Rating", "Allocated MW"],
          ["Utility Alpha", "BBB- (Negative)", 400],
          ["Distressed Buyer", "SD", 200],
          ["Sovereign Metals Ltd", "", 400],
        ],
      },
    ]);
    const ratRep = runOffshoreWindAudit(await parseXlsxBytes(ratingBytes, "ratings.xlsx"));
    expect(ratRep.offtakers[0]!.isInvestmentGrade).toBe(true);
    expect(ratRep.offtakers[1]!.isInvestmentGrade).toBe(false);
    expect(ratRep.offtakers[2]!.isSovereignOrRegulated).toBe(false);
    expect(ratRep.metrics.igOfftakerSharePct).toBeCloseTo(40, 1);
    expect(ratRep.checks.find((c) => c.id === "OW-06B")?.status).toBe("FAIL");
  });

  test("RT185-08..13: PDF explicit bannerScale=1n, OW-01E/OW-NEG/OW-03B/shares-only OW-06A, multi-currency CHF/HK$, exact materiality=0, onshore wind rejection, multi-col actual & decimal.ts regex", async () => {
    // RT185-08: Explicit bannerScale=1n + full-dollar narrative NOT inflated by 1e6!
    const mkParsed = (s: string) => parseFinancialNumber(s, { bannerScale: 1n })!;
    const bbox = { page: 1, x: 10, y: 10, w: 50, h: 10, pageWidth: 612, pageHeight: 792 };
    const pdf: PdfExtractionResult = {
      fileName: "dogger_bank_full_dollars.pdf",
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
          title: "Dogger Bank Offshore Wind (in millions)",
          bannerScale: 1n, // User override to 1x!
          headers: ["Metric", "FY2030"],
          rows: [
            {
              rowIndex: 0,
              label: "Nameplate Capacity (MW)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [{ id: "c1", page: 1, rowIndex: 0, colIndex: 1, rowLabel: "Nameplate Capacity (MW)", colHeader: "FY2030", rawText: "1,000", parsed: mkParsed("1,000"), bbox, appliedScale: 1n, scaleSource: "none", isSubtotal: false, isTotal: false, underlineKind: "none", extractionConfidence: "EXACT" }],
            },
            {
              rowIndex: 1,
              label: "Total Project CapEx",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [{ id: "c2", page: 1, rowIndex: 1, colIndex: 1, rowLabel: "Total Project CapEx", colHeader: "FY2030", rawText: "4,200,000,000", parsed: mkParsed("4,200,000,000"), bbox, appliedScale: 1n, scaleSource: "none", isSubtotal: false, isTotal: false, underlineKind: "none", extractionConfidence: "EXACT" }],
            },
          ],
        },
      ],
      narrativeClaims: [
        { id: "n1", page: 1, label: "Senior Project Debt", contextSnippet: "Senior Project Debt $2,400,000,000", rawText: "$2,400,000,000", parsed: mkParsed("$2,400,000,000"), bbox },
      ],
      allNumericCells: [],
      warnings: [],
    };
    const pdfRep = runOffshoreWindAudit(pdf);
    expect(pdfRep.metrics.totalProjectCapex).toBeCloseTo(4.2e9, -2);
    expect(pdfRep.metrics.seniorProjectDebt).toBeCloseTo(2.4e9, -2);

    // RT185-09 + RT185-11: Negative P90 GWh, negative O&M, CfD > 100%, OW-03B mismatch, shares-only OW-06A & exact materiality=0
    const edgeBytes = buildCleanXlsxBytes([
      {
        name: "OW_Edges",
        rows: [
          ["North Sea Offshore Wind ($M)", "Actual", "Min Benchmark"],
          ["Nameplate Capacity (MW)", 1200, 1000], // RT185-12: Actual=1200 MUST win over trailing Benchmark=1000!
          ["P50 Net Capacity Factor (%)", 50.0, 42.0],
          ["Annual P50 Net Generation (GWh)", 5256, 4000],
          ["Annual P90 Net Generation (GWh)", -5000, 0], // OW-NEG + OW-01E FAIL
          ["P90 Generation Revenue ($M)", 280, 0], // MUST NOT overwrite annualP90GenerationGwh!
          ["Floating Foundations CapEx ($M)", 2000, 0],
          ["BoP & Subsea HVDC CapEx ($M)", 1500, 0],
          ["Dev, Owner's & IDC CapEx ($M)", 500, 0],
          ["Total Project CapEx ($M)", 4008, 0], // $8M plug -> FAIL with materiality=0!
          ["Total Project Revenue ($M)", 500, 0],
          ["Annual Contracted CfD Revenue ($M)", 350, 0],
          ["O&M Expense ($M)", -50, 0], // OW-NEG FAIL!
          ["Project CFADS ($M)", 250, 0], // OW-03B FAIL (500 - (-50) = 550 != 250)!
          ["CfD Contracted Share (%)", 140, 0], // OW-04A FAIL (> 100%)!
        ],
      },
      {
        name: "Shares_Only",
        rows: [
          ["Offtaker", "Share (%)"],
          ["Corp A", 30],
          ["Corp B", 30],
        ],
      },
    ]);
    const edgeRep = runOffshoreWindAudit(await parseXlsxBytes(edgeBytes, "edges.xlsx"), { materiality: 0 });
    expect(edgeRep.metrics.nameplateCapacityMw).toBe(1200);
    expect(edgeRep.metrics.p50NetCapacityFactorPct).toBe(50);
    expect(edgeRep.metrics.annualP90GenerationGwh).toBe(-5000);
    expect(edgeRep.checks.find((c) => c.id === "OW-NEG")?.status).toBe("FAIL");
    expect(edgeRep.checks.find((c) => c.id === "OW-01E")?.status).toBe("FAIL");
    expect(edgeRep.checks.find((c) => c.id === "OW-02A")?.status).toBe("FAIL");
    expect(edgeRep.checks.find((c) => c.id === "OW-03B")?.status).toBe("FAIL");
    expect(edgeRep.checks.find((c) => c.id === "OW-04A")?.status).toBe("FAIL");
    expect(edgeRep.checks.find((c) => c.id === "OW-06A")?.status).toBe("FAIL");
    expect(edgeRep.metrics.maxSingleBuyerSharePct).toBeCloseTo(30, 1); // NOT renormalized to 50%!

    // RT185-10: HK$ detected as HKD (not USD) and skips USD $/kW benchmark
    const hkdBytes = buildCleanXlsxBytes([
      {
        name: "HK_Offshore_Wind",
        rows: [
          ["Hong Kong Offshore Wind (HK$M)", "FY2030"],
          ["Nameplate Capacity (MW)", 1000],
          ["Total Project CapEx (HK$M)", 32000],
          ["Total Funding Sources (HK$M)", 32000],
        ],
      },
    ]);
    const hkdRep = runOffshoreWindAudit(await parseXlsxBytes(hkdBytes, "hk.xlsx"));
    expect(hkdRep.currency).toBe("HKD");
    expect(hkdRep.checks.some((c) => c.id === "OW-02C")).toBe(false);

    // RT185-12: Texas onshore wind farm rejected as INCOMPLETE
    const onshoreBytes = buildCleanXlsxBytes([
      {
        name: "Texas_Onshore_Wind",
        rows: [
          ["West Texas Onshore Wind Farm ($M)", "FY2028"],
          ["Wind Turbine Generator Count", 100],
          ["WTG Unit Rating (MW)", 4.5],
          ["Nameplate Capacity (MW)", 450],
          ["Total Project CapEx ($M)", 675],
        ],
      },
    ]);
    expect(runOffshoreWindAudit(await parseXlsxBytes(onshoreBytes, "tx.xlsx")).overallStatus).toBe("INCOMPLETE");

    // RT185-13: decimal.ts does NOT unscale bare "Annual Production"/"Generation"/"Output"/"Production", DOES unscale offshore rates
    expect(detectRowScaleOverride("Annual Production")).toBeUndefined();
    expect(detectRowScaleOverride("Generation")).toBeUndefined();
    expect(detectRowScaleOverride("Output")).toBeUndefined();
    expect(detectRowScaleOverride("Production")).toBeUndefined();
    expect(detectRowScaleOverride("CfD Strike Price (p/kWh)")).toBe(1n);
    expect(detectRowScaleOverride("CfD Strike Price (¢/kWh)")).toBe(1n);
    expect(detectRowScaleOverride("Unit Offshore CapEx (A$/kW)")).toBe(1n);
    expect(detectRowScaleOverride("Unit Offshore CapEx ($M/MW)")).toBe(1n);
    expect(detectRowScaleOverride("Total Offshore Wind Capacity (MW)")).toBe(1n);
    expect(detectRowScaleOverride("Annual P50 Generation (kWh)")).toBe(1n);
  });

  test("RT185-14..18: Mixed-case defined-name single-pass on COVAR, true randCalls=1 across all 10 COM.MICROSOFT.* handlers, SUMPRODUCT 1×1 ref boolean parity, clean TRANSPOSE(1/0) & CLI JPY --max-capex-kw", async () => {
    const grid: Record<string, number | string | boolean | null> = {
      "S!A1": 1, "S!A2": 2, "S!A3": 3,
      "S!B1": 4, "S!B2": 5, "S!B3": 8,
      "S!C1": true,
    };
    const defCalls: string[] = [];
    const ctx = {
      currentSheet: "S",
      getCellValue: (sheet: string, col: number, row: number) => {
        const k = `${sheet}!${String.fromCharCode(64 + col)}${row}`;
        return { status: "OK" as const, value: k in grid ? grid[k]! : null };
      },
      resolveDefinedName: (name: string) => {
        defCalls.push(name);
        if (name.toUpperCase() === "MYRNG") return "A1:A3";
        return undefined;
      },
    };

    // RT185-14: Mixed-case defined name resolved ONCE on COM.MICROSOFT.COVAR
    defCalls.length = 0;
    const covMixed = evaluateFormula("=COM.MICROSOFT.COVAR(myRng,MYRNG)", ctx);
    expect(covMixed.status).toBe("OK");
    expect(defCalls.filter((n) => n.toUpperCase() === "MYRNG").length).toBe(1);

    // RT185-15: True single-pass randCalls === 1 on failing OFFSET and volatile IF(RAND()>=0, VSTACK(...)) across ALL 10 handlers!
    const origRandom = Math.random;
    let randCalls = 0;
    Math.random = () => {
      randCalls++;
      return 0.5;
    };
    try {
      for (const f of [
        "=COM.MICROSOFT.SLOPE(OFFSET(A1,-1-INT(RAND()),0,3,1),B1:B3)",
        "=COM.MICROSOFT.INTERCEPT(OFFSET(A1,-1-INT(RAND()),0,3,1),B1:B3)",
        "=COM.MICROSOFT.RSQ(OFFSET(A1,-1-INT(RAND()),0,3,1),B1:B3)",
        "=COM.MICROSOFT.STEYX(OFFSET(A1,-1-INT(RAND()),0,3,1),B1:B3)",
        "=COM.MICROSOFT.FORECAST(2,OFFSET(A1,-1-INT(RAND()),0,3,1),B1:B3)",
        "=COM.MICROSOFT.COVAR(OFFSET(A1,-1-INT(RAND()),0,3,1),B1:B3)",
        "=COM.MICROSOFT.CORREL(OFFSET(A1,-1-INT(RAND()),0,3,1),B1:B3)",
        "=COM.MICROSOFT.PEARSON(OFFSET(A1,-1-INT(RAND()),0,3,1),B1:B3)",
        "=COM.MICROSOFT.TRANSPOSE(OFFSET(A1,-1-INT(RAND()),0,3,1))",
        "=COM.MICROSOFT.SUMPRODUCT(OFFSET(A1,-1-INT(RAND()),0,3,1),B1:B3)",
        "=COM.MICROSOFT.RSQ(IF(RAND()>=0,VSTACK(1,2,3),VSTACK(4,5,6)),B1:B3)",
        "=COM.MICROSOFT.TRANSPOSE(IF(RAND()>=0,VSTACK(1,2),VSTACK(3,4)))",
      ]) {
        randCalls = 0;
        evaluateFormula(f, ctx);
        expect(randCalls).toBe(1);
      }
    } finally {
      Math.random = origRandom;
    }

    // RT185-16: COM.MICROSOFT.SUMPRODUCT 1×1 ref C1=TRUE & OFFSET(C1,0,0,1,1) match C1:C1 (0), while literal TRUE -> #VALUE!
    expect(evaluateFormula("=COM.MICROSOFT.SUMPRODUCT(C1)", ctx)).toEqual({ status: "OK", value: 0 });
    expect(evaluateFormula("=COM.MICROSOFT.SUMPRODUCT(OFFSET(C1,0,0,1,1))", ctx)).toEqual({ status: "OK", value: 0 });
    expect(evaluateFormula("=COM.MICROSOFT.SUMPRODUCT(C1:C1)", ctx)).toEqual({ status: "OK", value: 0 });
    expect(evaluateFormula("=COM.MICROSOFT.SUMPRODUCT(TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // RT185-17: COM.MICROSOFT.TRANSPOSE(1/0) returns clean scalar error with NO leaked matrix/matrixErrors!
    const trErr = evaluateFormula("=COM.MICROSOFT.TRANSPOSE(1/0)", ctx);
    expect(trErr).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect("matrix" in trErr).toBe(false);
    expect("matrixErrors" in trErr).toBe(false);

    // RT185-18: CLI allows --currency JPY --max-capex-kw 650000!
    const dir = mkdtempSync(join(tmpdir(), "cf-rt185-cli-"));
    try {
      const p = join(dir, "akita.xlsx");
      writeFileSync(
        p,
        buildCleanXlsxBytes([
          {
            name: "Akita_Offshore_Wind",
            rows: [
              ["Akita Offshore Wind (JPY M)", "FY2030"],
              ["Nameplate Capacity (MW)", 500],
              ["Total Project CapEx (JPY M)", 300_000], // ¥600,000/kW <= ¥650,000/kW!
              ["Total Funding Sources (JPY M)", 300_000],
            ],
          },
        ]),
      );
      const rc = await runCli(["offshorewind", p, "--currency", "JPY", "--max-capex-kw", "650000", "--fail-on-red"]);
      expect(rc).toBe(0);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
