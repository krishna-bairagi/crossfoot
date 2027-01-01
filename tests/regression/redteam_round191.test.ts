import { describe, expect, test } from "bun:test";
import {
  auditGeothermalEgs,
  detectRowScaleOverride,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  parseXlsxBytes,
  evaluateFormula,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

describe("Round 191 Red-Team Regressions (Geothermal & EGS #79 + 2,140 Canonical Functions)", () => {
  test("RT191-01/03/07/16: Circular error propagation, dynamic refNode in AND/OR, single-pass IF memo, and 1x1 range branch deref", () => {
    const circErr = { status: "ERROR" as const, errorCode: "#REF!", reason: "Circular reference detected" };
    let volCount = 0;
    let randCount = 0;
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: (_sheet: string, col: number, row: number) => {
        if (col === 1 && row === 1) return { status: "OK" as const, value: null };
        if (col === 1 && row === 2) return { status: "OK" as const, value: 42 };
        if (col === 1 && row === 3) return { status: "OK" as const, value: "hello" };
        if (col === 1 && row === 10) return circErr;
        if (col === 1 && row === 12) return { status: "OK" as const, value: "TRUE" };
        if (col === 2 && row === 1) return { status: "OK" as const, value: true };
        if (col === 2 && row === 2) return { status: "OK" as const, value: false };
        return { status: "OK" as const, value: null };
      },
      resolveDefinedName: (name: string) => {
        if (name.toUpperCase() === "VOL") {
          volCount++;
          return "Sheet1!A2";
        }
        if (name.toUpperCase() === "VRAND") {
          randCount++;
          return "RAND()";
        }
        return undefined;
      },
    };

    // RT191-01: Circular errors NEVER swallowed by outer COM.MICROSOFT.ISERROR / ISERR / ISNA!
    for (const f of [
      "=COM.MICROSOFT.ISERROR(COM.MICROSOFT.ISERROR(A10:A10))",
      "=COM.MICROSOFT.ISERROR(COM.MICROSOFT.ISERR(A10:A10))",
      "=COM.MICROSOFT.ISERROR(COM.MICROSOFT.ISNA(A10:A10))",
      "=COM.MICROSOFT.ISERROR(COM.MICROSOFT.IF(A10,1,2))",
      "=COM.MICROSOFT.ISERROR(COM.MICROSOFT.IF(TRUE,A10,2))",
      "=COM.MICROSOFT.ISERROR(COM.MICROSOFT.AND(A10))",
      "=COM.MICROSOFT.ISERROR(COM.MICROSOFT.AND(A10:A10))",
      "=COM.MICROSOFT.ISERROR(COM.MICROSOFT.NOT(A10))",
      "=COM.MICROSOFT.ISERROR(ARRAYFORMULA(COM.MICROSOFT.NOT(A10:A10)))",
      "=COM.MICROSOFT.ISERR(COM.MICROSOFT.IF(A10,1,2))",
    ]) {
      const r = evaluateFormula(f, ctx);
      expect(r.status).toBe("ERROR");
      expect(r.reason).toMatch(/^Circular\b/i);
    }

    // RT191-03: Dynamic single-cell refs (OFFSET/INDEX/INDIRECT/IF returning refNode) ignore blanks/text in AND/OR!
    expect(evaluateFormula("=COM.MICROSOFT.AND(TRUE, OFFSET(A1,0,0,1,1))", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=COM.MICROSOFT.AND(TRUE, INDEX(A1:A2,1,1))", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula('=COM.MICROSOFT.AND(TRUE, INDIRECT("A1"))', ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=COM.MICROSOFT.AND(TRUE, IF(TRUE, A1, A2))", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=COM.MICROSOFT.AND(OFFSET(A1,0,0,1,1))", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.AND(TRUE, OFFSET(A3,0,0,1,1))", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=COM.MICROSOFT.AND(OFFSET(A12,0,0,1,1))", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.OR(FALSE, OFFSET(A1,0,0,1,1))", ctx)).toEqual({ status: "OK", value: false });

    // RT191-07: Single-pass defNameMemo shared across COM.MICROSOFT.IF condition & taken branch!
    volCount = 0;
    expect(evaluateFormula("=COM.MICROSOFT.IF(VOL>0, VOL, 0)", ctx)).toEqual({ status: "OK", value: 42 });
    expect(volCount).toBe(1);
    randCount = 0;
    expect(evaluateFormula("=COM.MICROSOFT.IF(VRAND>=0, VRAND, 0)", ctx).status).toBe("OK");
    expect(randCount).toBe(1);
    randCount = 0;
    expect(evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.IF(B1:B2, VRAND, VRAND))", ctx).status).toBe("OK");
    expect(randCount).toBe(1);

    // RT191-16: 1x1 range branch deref outside _arrayContext!
    expect(evaluateFormula("=COM.MICROSOFT.IF(TRUE, A2:A2, 5)", ctx)).toEqual({ status: "OK", value: 42 });
    expect(evaluateFormula("=COM.MICROSOFT.IF(TRUE, A2:A2, 5)+1", ctx)).toEqual({ status: "OK", value: 43 });
  });

  test("RT191-02/05/06: Unit Installed CapEx ($/kWe) tie-check, decimal.ts & PDF §45Y PTC unscaled, and 10 label hijack guards", async () => {
    // RT191-02: decimal.ts overrides
    expect(detectRowScaleOverride("Unit Installed CapEx ($/kWe)")).toBe(1n);
    expect(detectRowScaleOverride("Installed Geothermal CapEx ($/kWe)")).toBe(1n);
    expect(detectRowScaleOverride("Project CapEx ($/kWe)")).toBe(1n);
    expect(detectRowScaleOverride("Loan Life Coverage Ratio (LLCR)")).toBe(1n);
    expect(detectRowScaleOverride("Unit CapEx Reserve ($M)")).toBeUndefined();

    // Fraudulent Unit Installed CapEx ($/kWe) = 3000 vs actual 12000 MUST trigger perKweTieBroken FAIL!
    const bytes = buildCleanXlsxBytes([
      {
        name: "Geothermal EGS",
        rows: [
          ["Geothermal EGS Project ($ in millions)", "FY2027"],
          ["Gross Electric Capacity (MWe)", 75],
          ["Net Electric Capacity (MWe)", 65],
          ["Wellfield Drilling & Stimulation CapEx ($M)", 480],
          ["Surface ORC Power Plant CapEx ($M)", 300],
          ["Total Project CapEx ($M)", 780],
          ["Unit Installed CapEx ($/kWe)", 3000],
          // RT191-05: 10 distractor rows must NOT hijack clean metrics!
          ["Parasitic Load Cost ($M)", 12.5],
          ["Thermal Decline Penalty ($M)", 4.0],
          ["Unit CapEx Reserve ($M)", 25.0],
          ["PPA Strike Escalator (%)", 2.5],
          ["IRA §45Y PTC Value ($M)", 49.4],
          ["Annual O&M Escalation (bps)", 250],
          ["Project DSCR Shortfall ($M)", 0.0],
          ["LLCR Cushion (x)", 0.33],
          ["DSRA Coverage Ratio", 1.0],
          ["Drilling Success Bonus ($M)", 5.0],
        ],
      },
    ]);
    const rep = auditGeothermalEgs(await parseXlsxBytes(bytes, "hijack.xlsx"));
    expect(rep.metrics.unitCapexPerKwe).toBe(3000);
    const dCheck = rep.checks.find((c) => c.id === "GEOT-01D")!;
    expect(dCheck.status).toBe("FAIL");
    expect(dCheck.detail).toContain("breaks against CapEx / Net kWe");
    expect(rep.metrics.thermalDeclinePct).toBeUndefined();
    expect(rep.metrics.ppaStrikePerMwh).toBeUndefined();
    expect(rep.metrics.ptcRatePerMwh).toBeUndefined();
    expect(rep.metrics.annualOmExpense).toBeUndefined();
    expect(rep.metrics.projectDscr).toBeUndefined();
    expect(rep.metrics.llcr).toBeUndefined();
    expect(rep.metrics.dsraMonths).toBeUndefined();
    expect(rep.metrics.drillingSuccessRatePct).toBeUndefined();

    // RT191-06: PDF IRA §45Y Clean Electricity PTC ($/MWh) under $M banner stays 30 (NOT 30,000,000!)
    const mkPdfRow = (rowIndex: number, label: string, raw: string, val: number, scale = 1_000_000n) => ({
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
            valueMicro: BigInt(Math.round(val * Number(scale) * 1_000_000)),
            displayedValueMicro: BigInt(Math.round(val * 1_000_000)),
            unitStepMicro: 1_000_000n,
            scaleMultiplier: scale,
            displayedDecimals: 2,
            isPercent: false,
            isBps: false,
            isZeroDash: false,
            isNegativeParen: false,
            localeUsed: "US" as const,
            interval: { lo: 0n, hi: 0n, loInclusive: true, hiInclusive: true },
          },
          appliedScale: scale,
          scaleSource: scale > 1n ? ("banner" as const) : ("none" as const),
          isSubtotal: false,
          isTotal: false,
          underlineKind: "none" as const,
          extractionConfidence: "EXACT" as const,
        },
      ],
    });
    const pdfMock: PdfExtractionResult = {
      fileName: "egs_ptc.pdf",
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
          title: "Enhanced Geothermal (EGS) Project Summary ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Metric", "FY2027"],
          rows: [
            mkPdfRow(0, "Net Electric Capacity (MWe)", "100", 100, 1_000_000n),
            mkPdfRow(1, "IRA §45Y Clean Electricity PTC ($/MWh)", "30", 30, 1_000_000n),
            mkPdfRow(2, "Unit Installed CapEx ($/kWe)", "5500", 5500, 1_000_000n),
          ],
        },
      ],
      narrativeClaims: [],
      allNumericCells: [],
      warnings: [],
    };
    const pdfRep = auditGeothermalEgs(pdfMock);
    expect(pdfRep.metrics.ptcRatePerMwh).toBeCloseTo(30, 2);
    expect(pdfRep.metrics.unitCapexPerKwe).toBeCloseTo(5500, 2);
  });

  test("RT191-04/08/09: 2-col KPI row doesn't swallow sheet, negated geothermal returns INCOMPLETE, MWth/¢/kWh/kW conversions", async () => {
    // RT191-04: ["Offtaker Credit Rating", "AA+"] must NOT start an offtaker table!
    const kpiBytes = buildCleanXlsxBytes([
      {
        name: "Geothermal EGS",
        rows: [
          ["Geothermal EGS Plant ($M)", "FY2027"],
          ["Gross Electric Capacity (MWe)", 230],
          ["Net Electric Capacity (MWe)", 200],
          ["Offtaker Credit Rating", "AA+"],
          ["24/7 Baseload Capacity Factor (%)", 94.0],
          ["Project DSCR (x)", 1.62],
          ["Total Project CapEx ($M)", 1100],
        ],
      },
    ]);
    const kpiRep = auditGeothermalEgs(await parseXlsxBytes(kpiBytes, "kpi.xlsx"));
    expect(kpiRep.metrics.capacityFactorPct).toBeCloseTo(94, 1);
    expect(kpiRep.metrics.projectDscr).toBeCloseTo(1.62, 2);
    expect(kpiRep.metrics.totalProjectCapex).toBeCloseTo(1.1e9, -4);

    // RT191-08: Negated geothermal comparison & Oil & Gas ("Geothermal: No") return INCOMPLETE!
    const negSolar = buildCleanXlsxBytes([
      {
        name: "Comparison",
        rows: [
          ["Utility-Scale Solar PV — Non-Geothermal Baseload Comparison ($M)", "FY2027"],
          ["Net Electric Capacity (MWe)", 200],
          ["Capacity Factor (%)", 28.0],
          ["Project DSCR (x)", 1.35],
        ],
      },
    ]);
    expect(auditGeothermalEgs(await parseXlsxBytes(negSolar, "solar.xlsx")).overallStatus).toBe("INCOMPLETE");

    const oilGas = buildCleanXlsxBytes([
      {
        name: "Wellfield",
        rows: [
          ["Permian Oil & Gas Wellfield (Geothermal: No) ($M)", "FY2027"],
          ["Production Wells", 12],
          ["Injection Wells", 8],
          ["Project DSCR (x)", 1.5],
        ],
      },
    ]);
    expect(auditGeothermalEgs(await parseXlsxBytes(oilGas, "permian.xlsx")).overallStatus).toBe("INCOMPLETE");

    // RT191-09: MWth ignored, ¢/kWh & $/kWh converted to $/MWh, offtaker kW/GW converted to MW!
    const unitBytes = buildCleanXlsxBytes([
      {
        name: "Geothermal EGS",
        rows: [
          ["Geothermal Binary ORC Project ($ in millions)", "FY2027"],
          ["Gross Geothermal Capacity (MWth)", 300],
          ["Net Geothermal Capacity (MWth)", 250],
          ["Gross Electric Capacity (MWe)", 58],
          ["Net Electric Capacity (MWe)", 50],
          ["24/7 Baseload Capacity Factor (%)", 90.0],
          ["Annual Net Generation (GWh)", 394.2],
          ["PPA Strike Price (¢/kWh)", "8.5 ¢/kWh"],
          ["IRA §45Y Clean Electricity PTC ($/kWh)", 0.03],
          ["Annual PPA Revenue ($M)", 33.507],
          ["Annual §45Y PTC Revenue ($M)", 11.826],
          ["Total Annual Revenue ($M)", 45.333],
        ],
      },
      {
        name: "Offtakers",
        rows: [
          ["Offtaker", "Rating", "Contracted kW", "PPA Strike (¢/kWh)", "Share (%)"],
          ["Hyperscaler One", "AA+", 30000, 8.5, 60.0],
          ["Utility Two", "A", "0.02 GW", 8.5, 40.0],
        ],
      },
    ]);
    const unitRep = auditGeothermalEgs(await parseXlsxBytes(unitBytes, "units.xlsx"));
    expect(unitRep.overallStatus).toBe("PASS");
    expect(unitRep.metrics.netCapacityMwe).toBeCloseTo(50, 1);
    expect(unitRep.metrics.ppaStrikePerMwh).toBeCloseTo(85, 1);
    expect(unitRep.metrics.ptcRatePerMwh).toBeCloseTo(30, 1);
    expect(unitRep.offtakers[0]!.contractedMw).toBeCloseTo(30, 2);
    expect(unitRep.offtakers[1]!.contractedMw).toBeCloseTo(20, 2);
  });

  test("RT191-10/11/12/13/14/15/17: Omitted PTC/TotalRev, JPY tolerances, Weighted Avg/A-1/mixed weights, Net>Gross, unrelated sheet error, CLI JPY capex, 0 prod wells", async () => {
    // RT191-10: GEOT-02A with omitted annualPtcRevenue & GEOT-02B with omitted totalAnnualRevenue
    const revBytes = buildCleanXlsxBytes([
      {
        name: "Geothermal EGS",
        rows: [
          ["Geothermal EGS Model ($ in millions)", "FY2027"],
          ["Net Electric Capacity (MWe)", 100],
          ["24/7 Baseload Capacity Factor (%)", 90.0],
          ["Annual Net Generation (GWh)", 788.4],
          ["24/7 CFE PPA Strike Price ($/MWh)", 85.0],
          ["IRA §45Y Clean Electricity PTC ($/MWh)", 30.0],
          ["Annual PPA Revenue ($M)", 67.014],
          ["Total Annual Revenue ($M)", 90.666],
        ],
      },
    ]);
    const revRep = auditGeothermalEgs(await parseXlsxBytes(revBytes, "rev.xlsx"));
    expect(revRep.checks.find((c) => c.id === "GEOT-02A")?.status).toBe("PASS");

    const cfadsBytes = buildCleanXlsxBytes([
      {
        name: "Geothermal EGS",
        rows: [
          ["Geothermal EGS Model ($ in millions)", "FY2027"],
          ["Annual PPA Revenue ($M)", 140],
          ["Annual §45Y PTC Revenue ($M)", 49],
          ["Annual Plant O&M ($M)", 28],
          ["Annual Make-Up Well Reserve ($M)", 11],
          ["Project CFADS ($M)", 150],
        ],
      },
    ]);
    expect(auditGeothermalEgs(await parseXlsxBytes(cfadsBytes, "cfads.xlsx")).checks.find((c) => c.id === "GEOT-02B")?.status).toBe("PASS");

    // RT191-11 + RT191-14 + RT191-15: JPY sub-dollar rounding PASS + unrelated sheet =1/0 doesn't fail + CLI --max-capex-kwe 900000 without --currency!
    const jpyBytes = buildCleanXlsxBytes([
      {
        name: "Geothermal EGS",
        rows: [
          ["Kyushu Geothermal EGS Project (¥ in millions)", "FY2027"],
          ["Net Electric Capacity (MWe)", 100],
          ["Total Project CapEx (¥M)", 82504],
          ["Unit Installed CapEx (¥/kWe)", 825000],
          ["24/7 CFE PPA Strike Price (¥/MWh)", 12750],
          ["Project DSCR (x)", 1.55],
        ],
      },
      {
        name: "Offtakers",
        rows: [
          ["Offtaker", "Rating", "Contracted MW", "PPA Strike (¥/MWh)", "Share (%)"],
          ["Kyushu Electric", "A", 60, 12752, 60],
          ["Tokyo Data Corp", "AA-", 40, 12752, 40],
          ["Weighted Avg", "", 100, 12752, 100],
        ],
      },
      {
        name: "Unrelated Scratch Notes",
        rows: [
          ["Scratch", { formula: "=1/0" }],
        ],
      },
    ]);
    const jpyRep = auditGeothermalEgs(await parseXlsxBytes(jpyBytes, "kyushu_jpy.xlsx"));
    expect(jpyRep.currency).toBe("JPY");
    expect(jpyRep.overallStatus).toBe("PASS");
    expect(jpyRep.offtakers.length).toBe(2); // "Weighted Avg" stopped cleanly!
    expect(jpyRep.warnings.some((w) => w.includes("unrelated non-geothermal sheet"))).toBe(true);

    const dir = mkdtempSync(join(tmpdir(), "cf-geo-jpy-"));
    try {
      const jpyPath = join(dir, "kyushu_jpy.xlsx");
      writeFileSync(jpyPath, jpyBytes);
      const code = await runCli(["geothermal", jpyPath, "--max-capex-kwe", "900000", "--fail-on-red"]);
      expect(code).toBe(0);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }

    // RT191-13 + RT191-17: Net > Gross fails GEOT-01A too, and 0 Production Wells + 5 Injection Wells fails GEOT-04B!
    const badPhys = buildCleanXlsxBytes([
      {
        name: "Geothermal EGS",
        rows: [
          ["Geothermal EGS Plant ($M)", "FY2027"],
          ["Gross Electric Capacity (MWe)", 100],
          ["Net Electric Capacity (MWe)", 120],
          ["Production Wells", 0],
          ["Injection Wells", 5],
        ],
      },
    ]);
    const physRep = auditGeothermalEgs(await parseXlsxBytes(badPhys, "phys.xlsx"));
    expect(physRep.checks.find((c) => c.id === "GEOT-01A")?.status).toBe("FAIL");
    expect(physRep.checks.find((c) => c.id === "GEOT-04B")?.status).toBe("FAIL");
  });
});
