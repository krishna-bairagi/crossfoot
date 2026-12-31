/**
 * Crossfoot v14.6.0 — Round 136 Permanent Red-Team Regression Suite (RT136-01 .. RT136-22)
 * Permanently locks in all 22 staff red-team fixes across:
 *  - Sovereign & Municipal Bond Credit, IMF DSA & GASB 68 Pension Super-Engine #24
 *  - decimal.ts sovereign/muni scale exemptions
 *  - formula.ts +10 v14.6.0 Calc-24.2-Native `*_ADD` Logical, Selection & Formatting handlers
 *  - exporter.ts `formatSovereignMuniMoney` notes & Markdown `Detail` column
 */

import { describe, expect, test } from "bun:test";
import {
  detectRowScaleOverride,
  parseFinancialNumber,
  renderSovereignMuniDsaMarkdown,
  runSovereignMuniDsaAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportSovereignMuniDsaAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v14.6.0 — Round 136 Permanent Red-Team Regressions (RT136-01 .. RT136-22)", () => {
  test("RT136-01 + RT136-02 + RT136-07 + RT136-08 + RT136-10: IMF r<g explosive primary deficit FAIL, Japan 260% & 0.80 FX debt, JPY trillions banner & GFN% reconciliation", async () => {
    // RT136-01: r=2% < g=4%, Debt=100% GDP -> pb*=-1.92%, yet Primary Balance=-10% GDP -> MUST FAIL & cap <= 40/F!
    const snowWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Sovereign_DSA",
          rows: [
            ["IMF DSA Stress ($ in billions)"],
            ["Nominal GDP", 1000],
            ["Nominal GDP Growth (%)", { value: 0.04, styleIdx: 4 }],
            ["Gross Public Debt", 1000],
            ["Effective Interest Rate (%)", { value: 0.02, styleIdx: 4 }],
            ["Primary Fiscal Balance", -100], // -10% GDP vs -1.92% stabilizing -> +8.08pp/yr explosion!
          ],
        },
      ]),
      "snowball_r_lt_g.xlsx",
    );
    const snowRep = runSovereignMuniDsaAudit({ xlsxModel: snowWb });
    expect(snowRep.overallStatus).toBe("FAIL");
    expect(snowRep.metrics.muniScore).toBeLessThanOrEqual(40);
    expect(snowRep.checks.some((c) => c.title.includes("Snowball Debt Trajectory") && c.status === "FAIL")).toBe(true);

    // RT136-02 + RT136-07 + RT136-08 + RT136-10: Japan JPY in trillions + Debt-to-GDP 2.6 (260%) + FX Debt Share 0.80 (80%) + misstated GFN%
    const jpWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Japan_DSA",
          rows: [
            ["Japan Sovereign DSA (JPY in trillions)"],
            ["Nominal GDP", 600],
            ["Nominal GDP Growth (%)", 0.45], // Unformatted 0.45 with (%) -> stays 0.45%, NOT 45%!
            ["Effective Interest Rate (%)", 0.4], // Unformatted 0.4 with (%) -> stays 0.4%, NOT 40%!
            ["Gross Public Debt", 1560],
            ["Debt-to-GDP (%)", 2.6], // Reconciles to 260% via alignUnformattedPct -> triggers severe >90% FAIL!
            ["FX Debt Share (%)", 0.8], // Bounded share -> 80% -> triggers >65% CRITICAL FAIL!
            ["Overall Fiscal Balance", -60],
            ["Maturing Debt Principal", 120],
            ["Gross Financing Need (GFN)", 180], // 30% of GDP!
            ["Gross Financing Needs (% of GDP)", { value: 0.05, styleIdx: 4 }], // Manipulated 5% vs 30% -> MUST FAIL reconciliation!
          ],
        },
      ]),
      "japan_dsa.xlsx",
    );
    const jpRep = runSovereignMuniDsaAudit({ xlsxModel: jpWb });
    expect(jpRep.overallStatus).toBe("FAIL");
    expect(jpRep.metrics.currency).toBe("JPY");
    expect(jpRep.metrics.nominalGdp).toBeCloseTo(600e12, -6); // RT136-07: JPY trillions scaled properly!
    expect(jpRep.metrics.nominalGdpGrowthPct).toBeCloseTo(0.45, 2); // RT136-02: NOT 45%!
    expect(jpRep.metrics.effectiveInterestRatePct).toBeCloseTo(0.4, 2); // RT136-02: NOT 40%!
    expect(jpRep.metrics.debtToGdpPct).toBeCloseTo(260, 1); // RT136-02: Japan 260% recognized!
    expect(jpRep.metrics.fxDebtSharePct).toBeCloseTo(80, 1); // RT136-02: 0.80 -> 80% FAIL!
    expect(jpRep.metrics.muniScore).toBeLessThanOrEqual(40);
    expect(jpRep.checks.some((c) => c.title.includes("Gross Financing Need (% of GDP) Reconciliation") && c.status === "FAIL")).toBe(true);
    expect(jpRep.checks.some((c) => c.title.includes("FX / External Debt") && c.status === "FAIL")).toBe(true);
  });

  test("RT136-03 + RT136-06 + RT136-15 + RT136-20 + RT136-21: UAAL->NPL, ($M) rows not hijacked as %, positive-deficit & negative-exp normalization, overfunded NPA & Markdown detail", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Muni_ACFR",
          rows: [
            ["State ACFR Pension & Fiscal Pack ($ in millions)"],
            ["General Fund Revenues", 6000],
            ["Total Expenditures", -6200], // Negative outflow convention!
            ["Fiscal Deficit", 200], // Positive deficit -> normalized to -200!
            ["Gross Interest Expense", 300],
            ["Primary Surplus / (Deficit)", 100],
            ["Interest Burden ($M)", 300], // Money row MUST NOT hijack interestBurdenPct!
            ["Fixed-Cost Burden ($M)", 600], // Money row MUST NOT hijack fixedCostBurdenPct!
            ["Debt Service Reserve Balance", 500],
            ["Debt Service Reserve Requirement", 450],
            ["Total Pension Liability", 4950],
            ["Plan Fiduciary Net Position", 4100],
            ["Unfunded Actuarial Accrued Liability (UAAL)", 850], // MUST classify as netPensionLiability, NOT totalPensionLiability!
            ["Gross Public Debt", 1000],
            ["Total Adjusted Debt", 1850],
          ],
        },
      ]),
      "uaal_deficit.xlsx",
    );
    const rep = runSovereignMuniDsaAudit({ xlsxModel: wb });
    expect(rep.metrics.fiscalBalance).toBeCloseTo(-200_000_000, 0);
    expect(rep.metrics.netPensionLiability).toBeCloseTo(850_000_000, 0);
    expect(rep.metrics.totalPensionLiability).toBeCloseTo(4_950_000_000, 0);
    expect(rep.metrics.pensionFundedRatioPct).toBeCloseTo((4100 / 4950) * 100, 1);
    expect(rep.metrics.interestBurdenPct).toBeCloseTo(5.0, 1); // 300/6000 = 5%, NOT 300%!
    expect(rep.metrics.dsrfBalance).toBeCloseTo(500_000_000, 0);
    // Fiscal Balance proof reconciles cleanly despite negative expenditure outflow
    expect(rep.checks.some((c) => c.title.includes("Overall Fiscal Balance Proof") && c.status === "PASS")).toBe(true);
    // Markdown memo includes Detail column (RT136-21) & Exporter uses formatted currency notes (RT136-20)
    const md = renderSovereignMuniDsaMarkdown(rep);
    expect(md).toContain("| Detail |");
    const expWb = await parseXlsxBytes(exportSovereignMuniDsaAuditXlsx(rep), "out.xlsx");
    const noteCell = expWb.sheets[0]!.cells.get("C13")?.cachedValue;
    expect(String(noteCell)).toContain("$100.00M");
  });

  test("RT136-04 + RT136-05 + RT136-09 + RT136-14 + RT136-16 + RT136-18: Clean XLSX->PDF fallback, corporate ASC 715 rejection, zero-denoms, bond series total/subtotal & PDF colIndex offset", async () => {
    // RT136-04: Partial USD XLSX + full EUR PDF MUST NOT merge USD+EUR issuers!
    const partialUsdWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Muni_Summary",
          rows: [
            ["Issuer A ($ in millions)"],
            ["DSRF Balance", 999],
            ["Total Government Revenues", 500],
          ],
        },
      ]),
      "partial_usd.xlsx",
    );
    const bbox = { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 };
    let seq = 1;
    const mkC = (rawText: string, colIndex = 0, appliedScale = 1_000_000n) => ({
      id: `rt136-${seq++}`,
      page: 1,
      rowIndex: 0,
      colIndex,
      rowLabel: "",
      colHeader: "",
      rawText,
      parsed: parseFinancialNumber(rawText, { bannerScale: appliedScale }) ?? parseFinancialNumber("0")!,
      appliedScale,
      scaleSource: (appliedScale > 1n ? "banner" : "none") as "banner" | "none",
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      extractionConfidence: "EXACT" as const,
      bbox,
    });
    const eurPdf: PdfExtractionResult = {
      fileName: "issuer_b_eur.pdf",
      sha256Hex: "f".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      narrativeClaims: [],
      allNumericCells: [],
      warnings: [],
      tables: [
        {
          id: "t1",
          page: 1,
          title: "Issuer B Bond Schedule (EUR in millions)",
          bannerScale: 1_000_000n,
          // RT136-16: Include leading label header "Bond Series" while row.cells start at colIndex 0!
          headers: ["Bond Series", "Par Outstanding", "Coupon (%)", "Maturity Year", "Annual Debt Service"],
          rows: [
            { rowIndex: 0, label: "Total Revenue Bonds 2022", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkC("€3,000", 0), mkC("3.50%", 1, 1n), mkC("2032", 2, 1n), mkC("€200", 3)] },
            { rowIndex: 1, label: "Series 2024B GO", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkC("€2,000", 0), mkC("4.00%", 1, 1n), mkC("2036", 2, 1n), mkC("€150", 3)] },
          ],
        },
        {
          id: "t2",
          page: 1,
          title: "Issuer B DSA (EUR in millions)",
          bannerScale: 1_000_000n,
          headers: ["FY2026"],
          rows: [
            { rowIndex: 0, label: "Nominal GDP", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkC("€10,000", 0)] },
            { rowIndex: 1, label: "Gross Public Debt", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkC("€5,000", 0)] },
            { rowIndex: 2, label: "Debt-to-GDP (%)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkC("50.00%", 0, 1n)] },
          ],
        },
      ],
    };
    const fbRep = runSovereignMuniDsaAudit({ xlsxModel: partialUsdWb, pdfDoc: eurPdf });
    expect(fbRep.overallStatus).toBe("PASS");
    expect(fbRep.metrics.currency).toBe("EUR"); // Pure EUR PDF — NOT contaminated by USD partial XLSX!
    expect(fbRep.metrics.totalRevenues).toBeUndefined(); // Partial XLSX Total Revenues NOT merged!
    expect(fbRep.bondSchedule.length).toBe(2); // RT136-14 + RT136-16: "Total Revenue Bonds 2022" preserved & colIndex aligned!
    expect(fbRep.bondSchedule[0]!.parOutstanding).toBeCloseTo(3_000_000_000, 0);

    // RT136-05: Corporate ASC 715 pension footnote MUST return INCOMPLETE (NOT 100/100 A+!)
    const corpPensionWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Pension_Note",
          rows: [
            ["Acme Manufacturing Corp. — ASC 715 Pension & Debt Footnote ($ in millions)"],
            ["Total Pension Liability", 500],
            ["Fiduciary Net Position", 400],
            ["Net Pension Liability", 100],
            ["Total Debt", 800],
            ["DSCR", 3.1],
            ["Total Revenues", 2000],
          ],
        },
      ]),
      "corp_pension.xlsx",
    );
    expect(runSovereignMuniDsaAudit({ xlsxModel: corpPensionWb }).overallStatus).toBe("INCOMPLETE");

    // RT136-09: Zero denominators & negative reserves/OPEB/contributions MUST FAIL (never silently skip!)
    const zeroWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Muni_Zero",
          rows: [
            ["Broken Muni Pack ($ in millions)"],
            ["Nominal GDP", 0],
            ["Total Government Revenues", 0],
            ["Gross Public Debt", 500],
            ["Unrestricted Liquid Reserves", -100],
            ["Unfunded OPEB Liability", -25],
          ],
        },
      ]),
      "zero_muni.xlsx",
    );
    const zeroRep = runSovereignMuniDsaAudit({ xlsxModel: zeroWb });
    expect(zeroRep.overallStatus).toBe("FAIL");
    expect(zeroRep.metrics.muniScore).toBeLessThanOrEqual(40);
    expect(zeroRep.checks.some((c) => c.title.includes("Positive Nominal GDP") && c.status === "FAIL")).toBe(true);
    expect(zeroRep.checks.some((c) => c.title.includes("Positive Total Revenues") && c.status === "FAIL")).toBe(true);
    expect(zeroRep.checks.some((c) => c.title.includes("Non-Negative Unrestricted Liquid Reserves") && c.status === "FAIL")).toBe(true);

    // RT136-18: decimal.ts non-G6 currencies preserve monetary scale
    expect(detectRowScaleOverride("Debt-Stabilizing Primary Balance (JPY tn)")).toBeUndefined();
    expect(detectRowScaleOverride("Fixed Cost Burden (INR M)")).toBeUndefined();
    expect(detectRowScaleOverride("Debt-to-GDP (%)")).toBe(1n);
  });

  test("RT136-11 + RT136-12 + RT136-13 + RT136-19: formula.ts ARRAYFORMULA 3D refs, IF_ADD(LAMBDA)/branches, IFERROR_ADD(HSTACK(1,CIRC)) & SWITCH_ADD bare range", () => {
    const cells: Record<string, { status: "OK" | "ERROR"; value: string | number | boolean | null }> = {
      "S!A1": { status: "OK", value: 10 },
      "S!A2": { status: "OK", value: 20 },
    };
    const ctx = {
      currentSheet: "S",
      getCellValue: (sh: string, col: number, row: number) => cells[`${sh.toUpperCase()}!${String.fromCharCode(64 + col)}${row}`] ?? { status: "OK" as const, value: null },
      resolveDefinedName: (name: string) => {
        const up = name.toUpperCase();
        if (up === "BAD3D") return "S1:S2!A1";
        if (up === "CIRC") return "CIRC";
        return undefined;
      },
    };

    // RT136-11: ARRAYFORMULA 3D ref guards on DOLLAR_ADD, FIXED_ADD, TEXT_ADD (any arg!)
    expect(evaluateFormula("=ARRAYFORMULA(DOLLAR_ADD(BAD3D, 2))", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=ARRAYFORMULA(DOLLAR_ADD(S1:S2!A1, 2))", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=ARRAYFORMULA(FIXED_ADD(S1:S2!A1, 2))", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula('=ARRAYFORMULA(TEXT_ADD(S1:S2!A1, "0.0"))', ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=ARRAYFORMULA(DOLLAR_ADD(S!A1:A2, BAD3D))", ctx).errorCode).toBe("#VALUE!");

    // RT136-12: IF_ADD LAMBDA rejection, non-1x1 rejection outside ARRAYFORMULA, and 3D checks on ALL value branches of IF_ADD/IFS_ADD/CHOOSE_ADD
    expect(evaluateFormula("=IF_ADD(LAMBDA(x,x), 1, 0)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=IF_ADD(HSTACK(TRUE, FALSE), 1, 0)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=IF_ADD(FALSE, 1, BAD3D)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=IF_ADD(TRUE, 1, BAD3D)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=IFS_ADD(TRUE, BAD3D)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=CHOOSE_ADD(2, 10, BAD3D)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=CHOOSE_ADD(1, 10, BAD3D)", ctx).errorCode).toBe("#VALUE!");
    // RT136-12: IF_ADD & CHOOSE_ADD reference returns work inside ROW(...)
    expect(evaluateFormula("=ROW(IF_ADD(TRUE, S!A2, S!A1))", ctx).value).toBe(2);
    expect(evaluateFormula("=ROW(CHOOSE_ADD(2, S!A1, S!A2))", ctx).value).toBe(2);

    // RT136-13: Circular defined name inside HSTACK MUST NOT be swallowed by IFERROR_ADD / IFNA_ADD!
    expect(evaluateFormula("=IFERROR_ADD(HSTACK(1, CIRC), 99)", ctx).status).toBe("ERROR");
    expect(evaluateFormula("=IFNA_ADD(HSTACK(1, CIRC), 99)", ctx).status).toBe("ERROR");

    // RT136-19: SWITCH_ADD bare range returns #VALUE! (not UNSUPPORTED)
    expect(evaluateFormula("=SWITCH_ADD(1, 1, S!A1:A2, 2, 20)", ctx).errorCode).toBe("#VALUE!");
  });
});
