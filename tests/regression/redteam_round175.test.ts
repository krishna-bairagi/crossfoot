/**
 * Round 175 Independent Staff Red-Team Regression Suite (Crossfoot v18.8.0)
 * Permanently locks ALL 14 findings (RT175-01 through RT175-14)!
 */

import { describe, expect, test } from "bun:test";
import {
  detectRowScaleOverride,
  parseFinancialNumber,
  renderPowerPpaAbsMarkdown,
  runPowerPpaAbsAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import { buildCleanXlsxBytes, evaluateFormula, parseXlsxBytes, type EvalContext } from "../../packages/xlsx/src/index.ts";

describe("Round 175 Red-Team Regression Suite (RT175-01..RT175-14)", () => {
  test("RT175-01 + RT175-09: Negative NOI with positive ABS debt (even with no debt-service row) FAILS PPPA-05; spoofed DSCR with $0 debt service FAILS PPPA-05A and zeroes metrics.absDscrX", async () => {
    const wbNegNoi = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "PowerPPA",
          rows: [
            ["Nuclear-Colocation Power-PPA ABS ($M)", "FY2026"],
            ["Contracted IT Capacity (MW)", 200],
            ["Power Usage Effectiveness (PUE)", 1.2],
            ["Total Campus Revenue", 100],
            ["Power Supply Cost", 90],
            ["Campus OpEx", 30],
            ["Campus NOI", -20],
            ["Total ABS Debt", 500],
          ],
        },
      ]),
      "rt175_01.xlsx",
    );
    const rep1 = runPowerPpaAbsAudit(wbNegNoi);
    expect(rep1.overallStatus).toBe("FAIL");
    expect(rep1.checks.find((c) => c.id === "PPPA-05")?.status).toBe("FAIL");
    expect(rep1.metrics.pppaScore).toBeLessThanOrEqual(55);

    // RT175-09: Spoofed DSCR = 2.5x with $0 debt service & $500M debt
    const wbZeroDs = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "PowerPPA",
          rows: [
            ["Nuclear-Colocation Power-PPA ABS ($M)", "FY2026"],
            ["Contracted IT Capacity (MW)", 200],
            ["Power Usage Effectiveness (PUE)", 1.2],
            ["Campus NOI", 100],
            ["Total ABS Debt", 500],
            ["Annual ABS Debt Service", 0],
            ["ABS DSCR (x)", 2.5],
          ],
        },
      ]),
      "rt175_09.xlsx",
    );
    const rep9 = runPowerPpaAbsAudit(wbZeroDs);
    expect(rep9.checks.find((c) => c.id === "PPPA-05")?.status).toBe("FAIL");
    expect(rep9.checks.find((c) => c.id === "PPPA-05A")?.status).toBe("FAIL");
    expect(rep9.metrics.absDscrX).toBe(0);
  });

  test("RT175-02 + RT175-10 + RT175-13: MW schedule tie-out (PPPA-08C), implied colocation revenue fallback, negative lease remainingYrs in PPPA-NEG, and scale-bleed warning", async () => {
    const wbMwBreak = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "PowerPPA",
          rows: [
            ["Nuclear-Colocation Power-PPA ABS ($M)", "FY2026"],
            ["Contracted IT Capacity (MW)", 500],
            ["Power Usage Effectiveness (PUE)", 1.2],
            ["Total Campus Revenue", 720],
            ["Power Pass-Through Revenue", 220], // implies $500M Colocation Lease Rev!
          ],
        },
        {
          name: "Leases",
          rows: [
            ["Hyperscale Tenant", "Contracted MW", "Remaining Term (Yrs)", "Annual Rent ($M)"],
            ["AlphaAI", 125, 12, 250],
            ["BetaCloud", 125, -5, 250], // sumMW = 250 vs 500 -> PPPA-08C FAIL; -5 yrs -> PPPA-NEG FAIL; sumRent = 500 ties implied 500 -> PPPA-08A PASS!
          ],
        },
      ]),
      "rt175_02.xlsx",
    );
    const rep = runPowerPpaAbsAudit(wbMwBreak);
    expect(rep.checks.find((c) => c.id === "PPPA-08A")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.id === "PPPA-08C")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "PPPA-08B")?.status).toBe("WARN"); // 250/500 = 50% (>40% WARN)
    expect(rep.checks.find((c) => c.id === "PPPA-NEG")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "PPPA-NEG")?.detail).toContain("Remaining Term");

    // RT175-13: Actual-dollar lease tab inheriting $M from sheet 1 emits scale-mismatch warning
    const wbScaleBleed = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Summary ($M)",
          rows: [
            ["Nuclear-Colocation Power-PPA ABS ($M)", "FY2026"],
            ["Contracted IT Capacity (MW)", 200],
            ["Power Usage Effectiveness (PUE)", 1.2],
            ["Colocation & Lease Revenue", 200],
          ],
        },
        {
          name: "Lease_Roll",
          rows: [
            ["Hyperscale Tenant", "Annual Rent"],
            ["AlphaAI", 100_000_000],
            ["BetaCloud", 100_000_000],
          ],
        },
      ]),
      "rt175_13.xlsx",
    );
    const repBleed = runPowerPpaAbsAudit(wbScaleBleed);
    expect(repBleed.warnings.some((w) => w.includes(">10,000x"))).toBe(true);
  });

  test("RT175-03 + RT175-05 + RT175-07 + RT175-08 + RT175-12: No field hijacking, Master Trust accepted, institutional aliases + C$/MWh parsed, escapeMd neutralizes links/HTML", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Digital_Infra",
          rows: [
            ["Digital Infrastructure Master Trust — Colocation & Power Pass-Through ($M)", "FY2026"],
            ["Contracted IT Capacity (MW)", 300],
            ["Power Usage Effectiveness (PUE)", 1.22],
            ["Base Rent", 300],
            ["Power Pass-Through Cost", 99], // MUST NOT hijack powerPassThroughRev!
            ["Power Pass-Through Adjustment", 88], // MUST NOT hijack!
            ["Metred Power Revenue", 120],
            ["Total Campus Revenue", 420],
            ["Power Supply Cost Adjustment", 77], // MUST NOT hijack!
            ["Nuclear PPA Cost ($M)", 115],
            ["Campus OpEx Adjustment", 66], // MUST NOT hijack!
            ["Colocation OpEx ($M)", 55],
            ["Campus NOI Adjustment", 55], // MUST NOT hijack!
            ["Net Operating Income", 250],
            ["PPA Strike Price ($M)", 99], // MUST NOT hijack $/MWh!
            ["PPA Strike Price (C$/MWh)", "C$1,058.50/MWh"],
            ["Wholesale Power LMP (C$/MWh)", "C$1,075.00/MWh"],
            ["Annual Debt Service Adjustment", 44], // MUST NOT hijack!
            ["ABS Debt Service ($M)", 125],
            ["ABS Notes DSCR (x)", 2.0],
            ["ABS Notes Amortization", 33], // MUST NOT hijack totalAbsDebt!
            ["Total ABS Debt Covenant", 22], // MUST NOT hijack!
            ["Total ABS Debt", 1200],
            ["Appraised Campus Value Adjustment", 11], // MUST NOT hijack!
            ["Appraised Value", 2400],
            ["LTV", { value: 0.50, styleIdx: 4 }],
          ],
        },
      ]),
      "rt175_03.xlsx",
    );
    const rep = runPowerPpaAbsAudit(wb);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.colocationLeaseRev).toBe(300_000_000);
    expect(rep.metrics.powerPassThroughRev).toBe(120_000_000);
    expect(rep.metrics.powerSupplyCost).toBe(115_000_000);
    expect(rep.metrics.campusOpex).toBe(55_000_000);
    expect(rep.metrics.campusNoi).toBe(250_000_000);
    expect(rep.metrics.ppaStrikePriceMwh).toBeCloseTo(1058.5, 2);
    expect(rep.metrics.wholesaleLmpMwh).toBeCloseTo(1075.0, 2);
    expect(rep.metrics.annualDebtService).toBe(125_000_000);
    expect(rep.metrics.totalAbsDebt).toBe(1_200_000_000);
    expect(rep.metrics.appraisedCampusVal).toBe(2_400_000_000);
    expect(rep.metrics.absLtvPct).toBeCloseTo(50.0, 2);
    expect(detectRowScaleOverride("LTV")).toBe(1n);

    // RT175-12: escapeMd neutralizes Markdown links & HTML tags
    const md = renderPowerPpaAbsMarkdown(rep, { clientName: "Acme|Corp\n# Spoof\u202E[link](https://evil.test)<script>" });
    expect(md).toContain("Acme\\|Corp # Spoof\\[link\\](https://evil.test)\\<script\\>");
  });

  test("RT175-04: PDF key-value & lease-schedule scaling guards stay 100% consistent on $M banners", () => {
    const mkCell = (rowIndex: number, colIndex: number, label: string, rawText: string) => ({
      id: `c-${rowIndex}-${colIndex}`,
      page: 1,
      rowIndex,
      colIndex,
      rowLabel: label,
      colHeader: "Col",
      rawText,
      parsed: parseFinancialNumber(rawText, { locale: "US" })!,
      appliedScale: 1_000_000n,
      scaleSource: "banner" as const,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      extractionConfidence: "EXACT" as const,
      bbox: { page: 1, x: 100, y: 100, w: 60, h: 10, pageWidth: 612, pageHeight: 792 },
    });
    const pdf: PdfExtractionResult = {
      fileName: "pdf_scale.pdf",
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
          id: "t1",
          page: 1,
          title: "Nuclear-Colocation Power-PPA ABS ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Metric", "FY2026"],
          rows: [
            { rowIndex: 0, label: "Contracted IT Capacity (MW)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [{ ...mkCell(0, 1, "Contracted IT Capacity (MW)", "300"), appliedScale: 1n, scaleSource: "row_override" }] },
            { rowIndex: 1, label: "Power Usage Effectiveness (PUE)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [{ ...mkCell(1, 1, "Power Usage Effectiveness (PUE)", "1.20"), appliedScale: 1n, scaleSource: "row_override" }] },
            { rowIndex: 2, label: "Colocation & Lease Revenue", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(2, 1, "Colocation & Lease Revenue", "300")] },
          ],
        },
        {
          id: "t2",
          page: 1,
          title: "Hyperscale Tenant Leases ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Hyperscale Tenant", "Annual Rent ($M)"],
          rows: [
            { rowIndex: 0, label: "CloudA", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(0, 1, "CloudA", "150")] },
            { rowIndex: 1, label: "CloudB", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(1, 1, "CloudB", "150")] },
          ],
        },
      ],
      narrativeClaims: [],
    };
    const rep = runPowerPpaAbsAudit(pdf);
    expect(rep.metrics.colocationLeaseRev).toBe(300_000_000);
    expect(rep.metrics.scheduleSumAnnualRent).toBe(300_000_000);
    expect(rep.checks.find((c) => c.id === "PPPA-08A")?.status).toBe("PASS");
  });

  test("RT175-06 + RT175-14: ARRAYFORMULA single-pass defined-name memoization (1x call!) & IMARGUMENT/IMLN -0 imaginary sign normalization (+π)", () => {
    let volArrCalls = 0;
    let volBadCalls = 0;
    const ctx: EvalContext = {
      currentSheet: "Sheet1",
      getCellValue: (_s, _col, row) => ({ status: "OK", value: row === 1 ? "3+4i" : "5+12i" }),
      resolveDefinedName: (name) => {
        if (name.toUpperCase() === "VOLARR") {
          volArrCalls++;
          return "A1:A2";
        }
        if (name.toUpperCase() === "VOLBAD") {
          volBadCalls++;
          return "OFFSET(A1,9999999,0)";
        }
        return undefined;
      },
    };

    const r1 = evaluateFormula("=SUM(ARRAYFORMULA(COM.MICROSOFT.IMABS(VOLARR)))", ctx);
    expect(r1).toMatchObject({ status: "OK", value: 18 });
    expect(volArrCalls).toBe(1);

    const r2 = evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.IMABS(VOLBAD))", ctx);
    expect(r2.status).toBe("ERROR");
    expect(volBadCalls).toBe(1);

    // RT175-14: IMARGUMENT("-1-0i") === +π and IMLN("-1-0i") === "+πi"
    expect(Number(evaluateFormula('=COM.MICROSOFT.IMARGUMENT("-1-0i")', ctx).value)).toBeCloseTo(Math.PI, 12);
    expect(String(evaluateFormula('=COM.MICROSOFT.IMLN("-1-0i")', ctx).value)).toMatch(/^3\.14159/);
  });
});
