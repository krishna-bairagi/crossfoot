import { describe, expect, test } from "bun:test";
import { auditRngBiogas, parseFinancialNumber } from "../../packages/core/src/index.ts";
import type { PdfExtractionResult } from "../../packages/core/src/types.ts";
import { buildCleanXlsxBytes, evaluateFormula, parseXlsxBytes } from "../../packages/xlsx/src/index.ts";

describe("Round 197 Red-Team Regression Lock (LANDMARK Crossfoot v21.0.0 — 85 Super-Engines & 2,200 Canonical Functions!!)", () => {
  test("RT197-06, RT197-14 & RT197-15: COM.MICROSOFT.HYPGEOMDIST exact N>=1e7 rare-event/small-n PMF, single-pass LET(OFFSET+RAND) & unified LET aliases", () => {
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: (_sh: string, _c: number, r: number) => ({ status: "OK" as const, value: r * 10 }),
    };
    // RT197-06: Exact hypergeometric PMF at N = 1e7!
    const h1 = evaluateFormula("=COM.MICROSOFT.HYPGEOMDIST(1,1,1,10000000)", ctx);
    expect(h1.status).toBe("OK");
    expect(Number(h1.value)).toBeCloseTo(1e-7, 13);

    const h0 = evaluateFormula("=COM.MICROSOFT.HYPGEOMDIST(0,1,1,10000000)", ctx);
    expect(h0.status).toBe("OK");
    expect(Number(h0.value)).toBeCloseTo(0.9999999, 12);

    const h10 = evaluateFormula("=COM.MICROSOFT.HYPGEOMDIST(0,10,5000000,10000000)", ctx);
    expect(h10.status).toBe("OK");
    expect(Number(h10.value)).toBeCloseTo(Math.pow(0.5, 10), 5);

    // RT197-14: Volatile RAND() inside LET(x, OFFSET(..., RAND()*0, ...), x) MUST evaluate strictly ONCE!
    const origRand = Math.random;
    let calls = 0;
    Math.random = () => {
      calls++;
      return 0.5;
    };
    try {
      const zRes = evaluateFormula("=COM.MICROSOFT.ZTEST(LET(x,OFFSET(Sheet1!A1,INT(RAND()*0),0,4,1),x),25,10)", ctx);
      expect(zRes.status).toBe("OK");
      expect(calls).toBe(1);
    } finally {
      Math.random = origRand;
    }

    // RT197-15: _XLFN.LET / COM.MICROSOFT.LET 3D ref rejected cleanly
    const r3d = evaluateFormula("=COM.MICROSOFT.ZTEST(_XLFN.LET(x,Sheet1:Sheet2!A1:A4,x),1,1)", ctx);
    expect(r3d.status).toBe("ERROR");
    expect(r3d.errorCode).toBe("#VALUE!");
  });

  test("RT197-01, RT197-04 & RT197-12: PDF unit conversions (kgCO2e/MMBtu, tenor months, thousands MMBtu), sparse 0-based colIndex alignment & per-column RNG-NEG refs", () => {
    const mkP = (raw: string) => parseFinancialNumber(raw) ?? parseFinancialNumber("0")!;
    const mkC = (colIndex: number, rowIndex: number, rowLabel: string, rawText: string) => ({
      id: `r${rowIndex}c${colIndex}`,
      page: 1,
      rowIndex,
      colIndex,
      rowLabel,
      colHeader: "",
      rawText,
      parsed: mkP(rawText),
      bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
      appliedScale: 1n,
      scaleSource: "none" as const,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      extractionConfidence: "EXACT" as const,
    });
    const pdf: PdfExtractionResult = {
      fileName: "rng_pdf.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      allNumericCells: [],
      narrativeClaims: [],
      warnings: [],
      tables: [
        {
          id: "t1",
          page: 1,
          title: "Opal Fuels RNG Project Summary",
          headers: ["Metric", "Value"],
          bannerScale: 1n,
          rows: [
            { rowIndex: 0, label: "Carbon Intensity (kgCO2e/MMBtu)", isTotal: false, isSubtotal: false, underlineKind: "none", cells: [mkC(0, 0, "CI", "40")] },
            { rowIndex: 1, label: "Section 45Z Clean Fuel Credit Revenue ($)", isTotal: false, isSubtotal: false, underlineKind: "none", cells: [mkC(0, 1, "45Z", "1000000")] },
            { rowIndex: 2, label: "Gas Rights Site Lease Tenor (months)", isTotal: false, isSubtotal: false, underlineKind: "none", cells: [mkC(0, 2, "Rights", "240")] },
            { rowIndex: 3, label: "Debt Tenor (months)", isTotal: false, isSubtotal: false, underlineKind: "none", cells: [mkC(0, 3, "Debt", "120")] },
            { rowIndex: 4, label: "Annual RNG Output (thousands MMBtu)", isTotal: false, isSubtotal: false, underlineKind: "none", cells: [mkC(0, 4, "Output", "400")] },
          ],
        },
        {
          id: "t2",
          page: 1,
          title: "RNG Offtakers",
          headers: ["Offtaker", "Rating", "Annual MMBtu", "Price ($/MMBtu)", "Share %"],
          bannerScale: 1n,
          rows: [
            {
              rowIndex: 0,
              label: "Shell Energy",
              isTotal: false,
              isSubtotal: false,
              underlineKind: "none",
              // Sparse 0-based colIndex (omits Rating col 0) — must NOT shift columns!
              cells: [
                mkC(1, 0, "Shell Energy", "250000"),
                mkC(2, 0, "Shell Energy", "-22"),
                mkC(3, 0, "Shell Energy", "50%"),
              ],
            },
          ],
        },
      ],
    };
    const rep = auditRngBiogas(pdf);
    expect(rep.metrics.carbonIntensityGco2Mj).toBeCloseTo(40 * (1000 / 1055.05585), 2);
    expect(rep.metrics.gasRightsTenorYrs).toBeCloseTo(20, 2);
    expect(rep.metrics.debtTenorYrs).toBeCloseTo(10, 2);
    expect(rep.metrics.annualRngMmbtu).toBe(400_000);
    expect(rep.offtakers[0]?.annualMmbtu).toBe(250_000);
    expect(rep.offtakers[0]?.contractPricePerMmbtu).toBe(-22);
    expect(rep.offtakers[0]?.sharePct).toBe(50);
    const neg = rep.checks.find((c) => c.id === "RNG-NEG");
    expect(neg?.status).toBe("FAIL");
    expect(neg?.refs[0]?.address).toBe("R1C3");
  });

  test("RT197-02, RT197-03, RT197-05, RT197-07..11, RT197-13 & RT197-16: Negations, unrelated sheet isolation, precedence, single-part > Total, MMcf/d, 000s MMBtu, exact §45Z 50 kg, WM district guard & CAD capex opt", async () => {
    // RT197-02: Negated dairy AD / LFG-to-RNG & unrelated sheet peer note -> INCOMPLETE
    for (const banner of [
      "This REIT owns no landfill gas to RNG or dairy anaerobic digestion assets.",
      "Excludes dairy anaerobic digestion and landfill gas to RNG facilities.",
    ]) {
      const wbNeg = await parseXlsxBytes(
        buildCleanXlsxBytes([{ name: "Summary", rows: [[banner, "FY2026"], ["Plant Uptime (%)", 94.0]] }]),
        "neg_rng.xlsx",
      );
      expect(auditRngBiogas(wbNeg).overallStatus).toBe("INCOMPLETE");
    }

    const wbUnrel = await parseXlsxBytes(
      buildCleanXlsxBytes([
        { name: "Cold_Storage", rows: [["Compared with landfill gas RNG peers", "FY2026"]] },
        { name: "Summary", rows: [["Plant Uptime (%)", 94.0]] },
      ]),
      "unrel_rng.xlsx",
    );
    expect(auditRngBiogas(wbUnrel).overallStatus).toBe("INCOMPLETE");

    // RT197-03, RT197-07, RT197-08, RT197-09, RT197-10: Precedence, MMcf/d, (000s MMBtu), exact 50 kg §45Z FAIL, County WM District vs WM Inc
    const wbCombo = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "RNG_Model",
          rows: [
            ["Archaea Landfill Gas RNG Project", "FY2026"],
            ["Raw Biogas Price ($/MMBtu)", 4.5], // must NOT pollute rawBiogasScfm!
            ["Raw Biogas Flow (MMcf/d)", 5.0], // 5 MMcf/d = 3,472.22 scfm!
            ["Methane Content (CH4 %)", 50.0],
            ["Plant Uptime (%)", 95.0], // default 95% recovery warning!
            ["Annual RNG Output Share (%)", 82.0], // must NOT pollute annualRngMmbtu!
            ["Annual RNG Output (000s MMBtu)", 834.0], // 834,000 MMBtu!
            ["Carbon Intensity Reduction (%)", 65.0], // must NOT pollute CI!
            ["Carbon Intensity (kgCO2e/MMBtu)", 50.0], // exact 50 kgCO2e/MMBtu fails statutory < 50!
            ["§45Z Credit ($/gal)", 1.0], // must NOT pollute sec45zCreditRevenue!
            ["Section 45Z Clean Fuel Credit Revenue ($)", 1_000_000],
            ["D3 RIN Share (%)", 45.0], // must NOT pollute annualD3Rins!
            ["Bad Debt Expense ($)", 250_000], // must NOT pollute seniorDebt!
            ["Total Upgrading OpEx ($)", 3_000_000],
            ["Total Plant OpEx ($)", 5_000_000],
            ["Offtaker", "Credit Rating", "Annual MMBtu", "Share (%)"],
            ["County Waste Management District", "AA", 250_000, 30.0],
            ["Waste Management Inc.", "A-", 250_000, 30.0], // Must NOT merge to 60%!
          ],
        },
      ]),
      "rt197_combo.xlsx",
    );
    const repC = auditRngBiogas(wbCombo);
    expect(repC.metrics.rawBiogasScfm).toBeCloseTo((5 * 1_000_000) / 1440, 2);
    expect(repC.metrics.annualRngMmbtu).toBe(834_000);
    expect(repC.metrics.seniorDebt).toBeUndefined();
    expect(repC.metrics.upgradingOpex).toBe(3_000_000);
    expect(repC.metrics.totalOpex).toBe(5_000_000);
    expect(repC.checks.find((c) => c.id === "RNG-01A")?.status).toBe("PASS");
    expect(repC.warnings.some((w) => w.includes("95.0% methane recovery"))).toBe(true);
    expect(repC.checks.find((c) => c.id === "RNG-01B")?.status).toBe("FAIL"); // exact 50 kgCO2e/MMBtu fails < 50!
    expect(repC.metrics.maxOfftakerSharePct).toBeCloseTo(30.0, 1);

    // RT197-05, RT197-11, RT197-13: Single component > Total, explicit CAD maxCapexPerMmbtu, high minDscr, standalone methaneRecoveryPct > 100
    const wbSingle = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "RNG_Single",
          rows: [
            ["RNG Biogas Project (CAD)", "FY2026"],
            ["Methane Recovery Efficiency (%)", 120.0], // RT197-13: must trigger RNG-01A FAIL!
            ["D3 RIN Revenue (CAD)", 15_000_000],
            ["Total RNG Project Revenue (CAD)", 10_000_000], // single part > total -> FAIL!
            ["Upgrading Skid CapEx (CAD)", 60_000_000],
            ["Total Project CapEx (CAD)", 40_000_000], // single part > total -> FAIL!
            ["CapEx per MMBtu-yr (CAD/MMBtu-yr)", 200],
            ["Project DSCR (x)", 1.5],
          ],
        },
      ]),
      "rt197_single.xlsx",
    );
    const repS = auditRngBiogas(wbSingle, { currency: "CAD", maxCapexPerMmbtu: 80, minDscr: 2.0 });
    expect(repS.checks.find((c) => c.id === "RNG-01A")?.status).toBe("FAIL");
    expect(repS.checks.find((c) => c.id === "RNG-01B")?.status).toBe("FAIL");
    expect(repS.checks.find((c) => c.id === "RNG-02B")?.status).toBe("FAIL");
    expect(repS.checks.find((c) => c.id === "RNG-02B")?.detail).toContain("breaches");
    expect(repS.checks.find((c) => c.id === "RNG-03A")?.status).toBe("FAIL"); // 1.5 < (2.0 - 0.25 = 1.75) -> FAIL!
  });
});
