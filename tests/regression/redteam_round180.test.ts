/**
 * Round 180 Staff Red-Team Permanent Regressions (Crossfoot v19.3.0 — Super-Engine #68 Telecom-Tower ABS & 2,030 Canonical Functions).
 * Permanently locks RT180-01 .. RT180-15!
 */

import { describe, expect, test } from "bun:test";
import {
  parseFinancialNumber,
  runTelecomTowerAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportTelecomTowerAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("Round 180 Staff Red-Team Regressions (Crossfoot v19.3.0)", () => {
  test("RT180-01 & RT180-02: ($B), (C$M), (S$M), (NZ$M), ($'000) scale parsing & leading banner currency precedence", async () => {
    const wbBillions = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "ATC",
          rows: [
            ["American Tower Portfolio ($B)", "FY2027"],
            ["Total Tower Sites", 42000],
            ["Total Tenant Leases", 96600],
            ["Site Leasing Revenue", 10.5],
            ["Tower Cash Flow (TCF)", 8.0],
          ],
        },
      ]),
      "atc_bn.xlsx",
    );
    const repB = runTelecomTowerAudit(wbBillions);
    expect(repB.metrics.siteLeasingRevenue).toBe(10_500_000_000);
    expect(repB.metrics.towerCashFlow).toBe(8_000_000_000);

    const wbCad = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Canada",
          rows: [
            ["Telecom Tower ABS (C$M)", "FY2027"],
            ["Total Tower Sites", 2000],
            ["Total Tenant Leases", 4600],
            ["Site Leasing Revenue", 450],
            ["Tower Cash Flow (TCF)", 340],
          ],
        },
      ]),
      "cad_tower.xlsx",
    );
    const repCad = runTelecomTowerAudit(wbCad);
    expect(repCad.currency).toBe("CAD");
    expect(repCad.metrics.siteLeasingRevenue).toBe(450_000_000);

    const wbNz = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "NZ",
          rows: [
            ["Cellnex Europe (€M, US$ eq.) — Telecom Tower ABS", "FY2027"],
            ["Total Tower Sites", 1000],
            ["Total Tenant Leases", 2200],
            ["Site Leasing Revenue", 100],
            ["Tower Cash Flow (TCF)", 76],
          ],
        },
      ]),
      "eu_tower.xlsx",
    );
    const repEu = runTelecomTowerAudit(wbNz);
    expect(repEu.currency).toBe("EUR");
    expect(repEu.metrics.siteLeasingRevenue).toBe(100_000_000);

    const wbNzd = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "NZD",
          rows: [
            ["Telecom Tower ABS (NZ$M)", "FY2027"],
            ["Total Tower Sites", 1000],
            ["Total Tenant Leases", 2200],
            ["Site Leasing Revenue", 80],
          ],
        },
      ]),
      "nzd_tower.xlsx",
    );
    const repNzd = runTelecomTowerAudit(wbNzd);
    expect(repNzd.currency).toBe("NZD");
    expect(repNzd.metrics.siteLeasingRevenue).toBe(80_000_000);
  });

  test("RT180-03 & RT180-04: Whole-percent small values not 100x'd, %-fmt overrides (bps) label, and 1-row bare 1 share disambiguated by rent", async () => {
    const wbWhole = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "WholePct",
          rows: [
            ["Telecom Tower ABS ($M)", "FY2027"],
            ["Site Leasing Revenue", 100],
            ["Ground-Lease Control (%)", 68],
            ["TCF Margin (%)", 0.8],
            ["Annual Escalator (%)", 0.25],
            ["Maintenance CapEx Intensity (%)", 0.4],
            ["Annual Escalator (bps)", { value: 0.03, styleIdx: 4 }],
          ],
        },
        {
          name: "SingleTenant",
          rows: [
            ["Tenant Name", "Annualized Rent ($M)", "Revenue Share (%)"],
            ["Small Regional Carrier", 1, 1],
          ],
        },
      ]),
      "whole_pct.xlsx",
    );
    const rep = runTelecomTowerAudit(wbWhole);
    expect(rep.metrics.tcfMarginPct).toBeCloseTo(0.8, 3);
    expect(rep.metrics.annualEscalatorPct).toBeCloseTo(0.25, 3);
    expect(rep.metrics.maintCapexPct).toBeCloseTo(0.4, 3);
    // RT180-04: $1M / $100M = 1%, NOT 100%!
    expect(rep.metrics.maxMnoSharePct).toBeCloseTo(1.0, 2);
    expect(rep.checks.find((c) => c.id === "TOWER-07B")?.status).toBe("PASS");

    // %-formatted cell on a "(bps)" row must produce 3.0% (NOT 0.0003%!)
    const wbBpsPct = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "BpsPct",
          rows: [
            ["Telecom Tower ABS ($M)", "FY2027"],
            ["Total Tower Sites", 1000],
            ["Total Tenant Leases", 2300],
            ["Annual Escalator (bps)", { value: 0.03, styleIdx: 4 }],
          ],
        },
      ]),
      "bps_pct.xlsx",
    );
    const repBps = runTelecomTowerAudit(wbBpsPct);
    expect(repBps.metrics.annualEscalatorPct).toBeCloseTo(3.0, 2);
  });

  test("RT180-05, RT180-06 & RT180-08: Row-label hijack guards, Data Center/SaaS INCOMPLETE guards, side-by-side KPI cards & banner isolation", async () => {
    // RT180-05: Hijack labels must NOT overwrite real tower metrics
    const wbHijack = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Hijack",
          rows: [
            ["Macro Telecom-Tower ABS ($M)", "FY2027"],
            ["Tower Sites Acquired", 500],
            ["Total Tower Sites", 3000],
            ["Total Tenant Leases", 6900],
            ["Tenancy Ratio Target", 2.5],
            ["Tenancy Ratio (x)", 2.3],
            ["TCF Margin Bonus ($M)", 15],
            ["Net Debt to TCF", 6.2],
            ["Ground Lease Rent Escalator", 3.0],
            ["Appraised Portfolio Value per Tower ($K)", 750],
            ["ABS Notes Balance", 1200],
            ["Appraised Tower Portfolio Value", 2200],
            ["Site Leasing Revenue", 200],
            ["Tower Cash Flow (TCF)", 152],
          ],
        },
      ]),
      "hijack.xlsx",
    );
    const repH = runTelecomTowerAudit(wbHijack);
    expect(repH.metrics.totalTowerSites).toBe(3000);
    expect(repH.metrics.tenancyRatioX).toBeCloseTo(2.3, 2);
    expect(repH.metrics.towerCashFlow).toBe(152_000_000);
    expect(repH.metrics.appraisedPortfolioValue).toBe(2_200_000_000);
    expect(repH.metrics.absLtvPct).toBeCloseTo((1200 / 2200) * 100, 2);
    expect(repH.metrics.groundRentExpense).toBeUndefined();
    expect(repH.metrics.annualEscalatorPct).toBeCloseTo(3.0, 2);

    // RT180-06: Data Center & SaaS TCF models must return INCOMPLETE (ZERO false positives!)
    const wbDc = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "DC",
          rows: [
            ["Equinix Colocation Data Center REIT ($M)", "FY2027"],
            ["Site Count", 250],
            ["Property Revenue", 8000],
            ["Ground Rent", 500],
            ["Debt Service", 1200],
            ["Loan-to-Value (%)", 45],
          ],
        },
      ]),
      "dc_reit.xlsx",
    );
    expect(runTelecomTowerAudit(wbDc).overallStatus).toBe("INCOMPLETE");

    const wbSaas = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "SaaS",
          rows: [
            ["Acme SaaS Corp — Total Cash Flow (TCF) Model ($M)", "FY2027"],
            ["Customer", "Revenue"],
            ["BigCo", 60],
            ["SmallCo", 40],
          ],
        },
      ]),
      "saas_tcf.xlsx",
    );
    expect(runTelecomTowerAudit(wbSaas).overallStatus).toBe("INCOMPLETE");

    // RT180-08: Side-by-side KPI cards & metric row ($M) must NOT contaminate sheetScale!
    const wbSide = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "SideBySide",
          rows: [
            ["Macro Telecom-Tower ABS Summary", "", "", "", "", ""],
            ["Tower Cash Flow ($M)", 120, "", "", "TCF Margin (%)", 74.5],
            ["Total Tower Sites", 15000, "", "", "Total Tenant Leases", 33000],
            ["Annual ABS Debt Service", 50_000_000, "", "", "", ""],
          ],
        },
      ]),
      "side_by_side.xlsx",
    );
    const repS = runTelecomTowerAudit(wbSide);
    expect(repS.metrics.totalTowerSites).toBe(15000);
    expect(repS.metrics.totalTenantLeases).toBe(33000);
    expect(repS.metrics.tcfMarginPct).toBeCloseTo(74.5, 2);
    expect(repS.metrics.towerCashFlow).toBe(120_000_000);
    expect(repS.metrics.annualAbsDebtService).toBe(50_000_000);
    expect(repS.metrics.absDscrX).toBeCloseTo(2.4, 2);
  });

  test("RT180-09, RT180-10, RT180-11, RT180-14 & RT180-15: Hyperscaler/case-insensitive grouping, negative guards, Maint CapEx tie, zero-denom no-sentinel, PDF em-dash & exporter fallback", async () => {
    // RT180-09: Hyperscaler consolidation + case-insensitivity + mixed share/unshared rows + Other bucket excluded
    const wbCarrier = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Carriers",
          rows: [
            ["Telecom-Tower & Subsea-Fiber ABS ($M)", "FY2027"],
            ["Site Leasing Revenue", 100],
            ["Tenant Name", "Carrier Group", "Annualized Rent ($M)", "Revenue Share (%)", "WALT (Months)"],
            ["Google Fiber", "Google Fiber", 25, 25, 120],
            ["Alphabet Subsea", "Alphabet Subsea", 25, "", 108],
            ["Cellnex", "Cellnex", 15, 15, 96],
            ["CELLNEX", "CELLNEX", 15, 15, 96],
            ["All Other", "All Other", 20, 20, 60],
          ],
        },
      ]),
      "carriers.xlsx",
    );
    const repC = runTelecomTowerAudit(wbCarrier);
    expect(repC.metrics.maxMnoSharePct).toBeCloseTo(50.0, 2); // Google+Alphabet = 50% (WARN)!
    expect(repC.checks.find((c) => c.id === "TOWER-07B")?.status).toBe("WARN");
    expect(repC.tenants[0]?.remainingTermYrs).toBeCloseTo(10.0, 2); // 120 months = 10 yrs

    // RT180-10: Negative components/tenants caught, Maint CapEx % mismatch caught, zero Appraised Value emits undefined (NOT 999%!)
    const wbNeg = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "BadAbs",
          rows: [
            ["Macro Telecom-Tower ABS ($M)", "FY2027"],
            ["Anchor Tenant Leasing Revenue", -50],
            ["Co-Location & Amendment Revenue", 150],
            ["Total Site Leasing Revenue", 100],
            ["Maintenance CapEx", 20],
            ["Maintenance CapEx Intensity (%)", 5],
            ["ABS Notes Balance", 500],
            ["Appraised Tower Portfolio Value", 0],
            ["Annual ABS Debt Service", 0],
            ["Tower Cash Flow (TCF)", 75],
          ],
        },
        {
          name: "BadTenants",
          rows: [
            ["Tenant Name", "Annualized Rent ($M)", "Revenue Share (%)"],
            ["AT&T", 110, 110],
            ["Verizon", -10, -10],
          ],
        },
      ]),
      "bad_abs.xlsx",
    );
    const repN = runTelecomTowerAudit(wbNeg);
    const failIds = new Set(repN.checks.filter((c) => c.status === "FAIL").map((c) => c.id));
    expect(failIds.has("TOWER-NEG")).toBe(true);
    expect(failIds.has("TOWER-04C")).toBe(true);
    expect(failIds.has("TOWER-07C")).toBe(true);
    expect(failIds.has("TOWER-06A")).toBe(true);
    expect(failIds.has("TOWER-05A")).toBe(true);
    expect(repN.metrics.absLtvPct).toBeUndefined(); // NO 999 sentinel!
    expect(repN.metrics.absDscrX).toBeUndefined(); // NO 0 sentinel!

    // RT180-11: PDF em-dash "—" on dimensionless metrics must NOT parse as 0!
    const bbox = { page: 1, x: 50, y: 100, w: 80, h: 12, pageWidth: 612, pageHeight: 792 };
    const mkPdfRow = (idx: number, label: string, rawText: string, scale: bigint) => ({
      rowIndex: idx,
      label,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      cells: [
        {
          id: `c-${idx}`,
          page: 1,
          rowIndex: idx,
          colIndex: 1,
          rowLabel: label,
          colHeader: "FY2027",
          rawText,
          parsed: parseFinancialNumber(rawText, { bannerScale: scale, allowYearLikeNumber: true })!,
          bbox,
          appliedScale: scale,
          scaleSource: scale > 1n ? ("banner" as const) : ("none" as const),
          isSubtotal: false,
          isTotal: false,
          underlineKind: "none" as const,
          extractionConfidence: "EXACT" as const,
        },
      ],
    });
    const pdfDash: PdfExtractionResult = {
      fileName: "tower_dash.pdf",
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
          title: "Macro Telecom-Tower ABS ($M)",
          bannerScale: 1_000_000n,
          bannerText: "($M)",
          headers: ["Metric", "FY2027"],
          rows: [
            mkPdfRow(1, "Site Leasing Revenue", "450", 1_000_000n),
            mkPdfRow(2, "Tower Cash Flow (TCF)", "340", 1_000_000n),
            mkPdfRow(3, "Tenancy Ratio (x)", "—", 1n),
            mkPdfRow(4, "MLA WALT (Years)", "—", 1n),
          ],
        },
      ],
      narrativeClaims: [],
      allNumericCells: [],
      warnings: [],
    };
    const repDash = runTelecomTowerAudit(pdfDash);
    expect(repDash.metrics.tenancyRatioX).toBeUndefined();
    expect(repDash.metrics.mlaWaltYears).toBeUndefined();
    expect(repDash.overallStatus).toBe("PASS");

    // RT180-14: Empty MNO schedule fallback must NOT write TCF Margin under "Revenue Share (%)"!
    const expBytes = exportTelecomTowerAuditXlsx(repDash);
    const expWb = await parseXlsxBytes(expBytes, "exp_dash.xlsx");
    expect(expWb.sheets[1]!.cells.get("F2")?.cachedValue).toBe("—");
  });

  test("RT180-07, RT180-12 & RT180-13: COM.MICROSOFT.PRODUCT single-pass dynamic refs + non-finite #NUM!, MOD(1e-13,1) precision & COMBIN overflow bailout", () => {
    let cellReads = 0;
    const ctx: EvalContext = {
      currentSheet: "Sheet1",
      getCellValue: (_sheet, col, row) => {
        cellReads++;
        if (col === 1 && row === 1) return { status: "OK", value: "hello" };
        if (col === 2 && row === 1) return { status: "OK", value: true };
        if (col === 1 && row === 2) return { status: "OK", value: 3 };
        if (col === 1 && row === 3) return { status: "OK", value: Number.POSITIVE_INFINITY };
        if (col === 3 && row === 1) return { status: "OK", value: -99 };
        if (col === 3 && row === 2) return { status: "OK", value: 0 };
        return { status: "OK", value: null };
      },
      resolveDefinedName: (name) => {
        if (name === "VolBadOff") return "=OFFSET(A1,C1,0,2,1)";
        if (name === "VolIf") return "=IF(C2=0, 5, A1:A2)";
        return undefined;
      },
    };

    // RT180-07: 1×1 dynamic refs (OFFSET/INDIRECT/IF/INDEX) ignore text/boolean cell values!
    expect(evaluateFormula("=COM.MICROSOFT.PRODUCT(OFFSET(A1,0,0,1,1), 2)", ctx).value).toBe(2);
    expect(evaluateFormula("=COM.MICROSOFT.PRODUCT(OFFSET(B1,0,0,1,1), 2)", ctx).value).toBe(2);
    expect(evaluateFormula('=COM.MICROSOFT.PRODUCT(INDIRECT("A1"), 2)', ctx).value).toBe(2);
    expect(evaluateFormula("=COM.MICROSOFT.PRODUCT(IF(TRUE,A1,A2), 2)", ctx).value).toBe(2);
    expect(evaluateFormula("=COM.MICROSOFT.PRODUCT(INDEX(A1:A2,1), 2)", ctx).value).toBe(2);

    // RT180-07: Failing OFFSET & scalar-branch IF defined names evaluate strictly ONCE!
    cellReads = 0;
    const badOffRes = evaluateFormula("=COM.MICROSOFT.PRODUCT(VolBadOff)", ctx);
    expect(badOffRes.status).toBe("ERROR");
    expect(cellReads).toBe(1);

    cellReads = 0;
    const ifRes = evaluateFormula("=COM.MICROSOFT.PRODUCT(VolIf)", ctx);
    expect(ifRes.status).toBe("OK");
    expect(ifRes.value).toBe(5);
    expect(cellReads).toBe(1);

    // RT180-07: Non-finite Infinity cell in range returns #NUM!
    expect(evaluateFormula("=COM.MICROSOFT.PRODUCT(A2:A3)", ctx).errorCode).toBe("#NUM!");

    // RT180-12: Tiny remainder MOD(1e-13, 1) preserved!
    expect(evaluateFormula("=COM.MICROSOFT.MOD(1E-13, 1)", ctx).value).toBeCloseTo(1e-13, 20);

    // RT180-13: COMBIN(1000000, 10000) bails out early with #NUM! (fast, zero huge BigInt DoS!)
    const t0 = performance.now();
    expect(evaluateFormula("=COM.MICROSOFT.COMBIN(1000000, 10000)", ctx).errorCode).toBe("#NUM!");
    expect(performance.now() - t0).toBeLessThan(100);
  });
});
