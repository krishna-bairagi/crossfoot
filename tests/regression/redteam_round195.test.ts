import { describe, expect, test } from "bun:test";
import { spawnSync } from "node:child_process";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { auditRailcarLeaseAbs, parseFinancialNumber } from "../../packages/core/src/index.ts";
import type { PdfExtractionResult } from "../../packages/core/src/types.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportRailcarLeaseAbsAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

function evalF(formula: string) {
  return evaluateFormula(formula, {
    currentSheet: "Sheet1",
    getCellValue: () => ({ status: "OK", value: null }),
  });
}

describe("Round 195 Red-Team Regression Lock (Crossfoot v20.8.0 — 83 Super-Engines & 2,180 Canonical Functions)", () => {
  test("RT195-01 & RT195-02 & RT195-13: COM.MICROSOFT.POISSON/GAMMADIST large-k/alpha Stirling/Taylor parity, 1/beta Infinity #NUM! & cum overflow string #NUM!", () => {
    // RT195-01: COM.MICROSOFT.POISSON large-k parity with native POISSON
    const p16 = evalF("=COM.MICROSOFT.POISSON(1e16,1e16,FALSE)");
    const p16Ref = evalF("=POISSON(1e16,1e16,FALSE)");
    expect(p16.status).toBe("OK");
    expect(Math.abs(Number(p16.value) - Number(p16Ref.value))).toBeLessThan(1e-18);
    expect(Number(p16.value)).toBeCloseTo(3.989422804014329e-9, 14);

    const p16Cum = evalF("=COM.MICROSOFT.POISSON(1e16,1e16,TRUE)");
    expect(p16Cum.status).toBe("OK");
    expect(Number(p16Cum.value)).toBeGreaterThan(0.5);

    // RT195-02: COM.MICROSOFT.GAMMADIST large-alpha parity + 1/beta overflow -> #NUM!
    const g16 = evalF("=COM.MICROSOFT.GAMMADIST(1e16,1e16,1,FALSE)");
    const g16Ref = evalF("=GAMMADIST(1e16,1e16,1,FALSE)");
    expect(g16.status).toBe("OK");
    expect(Math.abs(Number(g16.value) - Number(g16Ref.value))).toBeLessThan(1e-18);

    const g15 = evalF("=COM.MICROSOFT.GAMMADIST(1e15,1e15,1,FALSE)");
    const g15Ref = evalF("=GAMMADIST(1e15,1e15,1,FALSE)");
    expect(g15.status).toBe("OK");
    expect(Math.abs(Number(g15.value) - Number(g15Ref.value))).toBeLessThan(1e-18);

    const gInf = evalF("=COM.MICROSOFT.GAMMADIST(0,1,1e-320,FALSE)");
    expect(gInf.status).toBe("ERROR");
    expect(gInf.errorCode).toBe("#NUM!");
    const gInfNative = evalF("=GAMMADIST(0,1,1e-320,FALSE)");
    expect(gInfNative.status).toBe("ERROR");
    expect(gInfNative.errorCode).toBe("#NUM!");

    // RT195-13: Overflow numeric string for cumulative arg returns #NUM!
    for (const f of [
      '=COM.MICROSOFT.NORMDIST(1,0,1,"1e309")',
      '=COM.MICROSOFT.GAMMADIST(2,2,1,"1e309")',
      '=COM.MICROSOFT.BINOMDIST(2,5,0.5,"1e309")',
      '=COM.MICROSOFT.POISSON(2,3,"1e309")',
    ]) {
      const r = evalF(f);
      expect(r.status).toBe("ERROR");
      expect(r.errorCode).toBe("#NUM!");
    }
  });

  test("RT195-03 & RT195-07: RAILABS-02A never downgrades FAIL to WATCH, cross-checks Maint/Rev %, and RAILABS-03B flags grossly underfunded LRA", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Railcar_ABS",
          rows: [
            ["TRL 2026-1 Railcar Operating-Lease ABS", "FY2026"],
            ["Annual Railcar Lease Revenue ($)", 80_000_000],
            ["Ancillary Per Diem Revenue ($)", 2_000_000],
            ["Total Gross Fleet Revenue ($)", 90_000_000], // $8M mismatch -> FAIL!
            ["Full-Service Maintenance Expense ($)", 40_000_000],
            ["HM-201 Tank Qualification Reserve ($)", 2_000_000],
            ["Trustee Fee ($)", 1_000_000], // unmapped expense must NOT downgrade FAIL -> WATCH!
            ["Total Fleet Operating Expenses ($)", 43_000_000],
            ["Maintenance to Revenue Ratio (%)", 15.0], // hardcoded lie vs 42/90 = 46.7% -> FAIL!
            ["Net Cash Flow (NCF) ($)", 47_000_000],
            ["Annual Debt Service ($)", 48_000_000],
            ["Liquidity Reserve Account (LRA) Balance ($)", 1_000_000], // 0.25 mos P&I
            ["Liquidity Reserve Account (LRA) Months", 9.5], // hardcoded lie -> FAIL!
          ],
        },
      ]),
      "rt195_03_07.xlsx",
    );
    const report = auditRailcarLeaseAbs(wb);
    const c2a = report.checks.find((c) => c.id === "RAILABS-02A");
    expect(c2a?.status).toBe("FAIL");
    expect(c2a?.detail).toContain("Reported Maintenance/Rev");
    const c3b = report.checks.find((c) => c.id === "RAILABS-03B");
    expect(c3b?.status).toBe("FAIL");
    expect(c3b?.detail).toContain("grossly underfunds");
  });

  test("RT195-04 & RT195-05 & RT195-06: Tranche/LTV/OC/HM-201/Storage/ARD precedence, Class C stack tie, and >150% Excel percent formatting", async () => {
    const wbCleanABC = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Railcar_ABS",
          rows: [
            ["TRL 2026-2 Railcar ABS (Class A/B/C)", "FY2026"],
            ["Class A Note Coupon (%)", 5.5],
            ["Class A Notes LTV (%)", 62.5],
            ["Total ABS Notes LTV (%)", 78.0],
            ["Overcollateralization Amount ($)", 176_000_000],
            ["HM-201 Qualification Cycle (yrs)", 10],
            ["Storage Yard Count", 12],
            ["Daily Per Diem Lease Rate ($/day)", 25],
            ["Anticipated Repayment Date (ARD)", 2033],
            ["Appraised Fleet Value (AFV) ($)", 800_000_000],
            ["Class A Senior ABS Notes ($)", 500_000_000],
            ["Class B Subordinate Notes ($)", 70_000_000],
            ["Class C Mezzanine Notes ($)", 54_000_000],
            ["Total ABS Notes ($)", 624_000_000],
            ["Overcollateralization (%)", 22.0],
          ],
        },
      ]),
      "rt195_abc.xlsx",
    );
    const repClean = auditRailcarLeaseAbs(wbCleanABC);
    expect(repClean.overallStatus).toBe("PASS");
    expect(repClean.metrics.classANotes).toBe(500_000_000);
    expect(repClean.metrics.classBNotes).toBe(70_000_000);
    expect(repClean.metrics.classCNotes).toBe(54_000_000);
    expect(repClean.metrics.totalAbsNotes).toBe(624_000_000);
    expect(repClean.metrics.overcollateralizationPct).toBe(22);
    expect(repClean.metrics.tankQualReserveExpense).toBeUndefined();
    expect(repClean.metrics.storageAndInsuranceExpense).toBeUndefined();
    expect(repClean.metrics.avgMonthlyLeaseRate).toBeUndefined();
    expect(repClean.metrics.ardYrs).toBeUndefined();

    // RT195-06: Distressed 160% Excel percent-formatted LTV must become 160%, NOT 1.6%
    const wbDistressed = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Railcar_ABS",
          rows: [
            ["Distressed Railcar ABS", "FY2026"],
            ["Total ABS LTV (%)", { value: 1.6, styleIdx: 4 }], // Excel % format 0.0% -> 160.0%
          ],
        },
      ]),
      "rt195_pct160.xlsx",
    );
    const repDist = auditRailcarLeaseAbs(wbDistressed);
    expect(repDist.metrics.totalLtvPct).toBeCloseTo(160, 4);
    expect(repDist.overallStatus).toBe("FAIL");
  });

  test("RT195-08, RT195-09, RT195-10, RT195-11 & RT195-12: Global unit skip, banner-only sheetScale, AFV/negation guards, Car Type & negative lessee gate, AAR 50-52 WATCH & JPY rateStyleIdx", async () => {
    // RT195-08: BRL unit column + row-5 ($M) metric label must NOT poison row-4 full-dollar revenue
    const wbBrl = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Railcar_ABS",
          rows: [
            ["Railcar Operating-Lease ABS Portfolio", "FY2026"],
            ["Appraised Fleet Value", "BRL", 800_000_000],
            ["Total Fleet Railcars", "(cars)", 10_000],
            ["Annual Railcar Lease Revenue ($)", "BRL", 80_000_000],
            ["Ancillary Per Diem Revenue (BRL M)", 2],
            ["Total Gross Fleet Revenue", "BRL", 82_000_000],
            ["WA Fleet Age (yrs)", 20],
            ["WA Remaining Useful Life (yrs)", 31], // Age+RUL = 51 -> WATCH (50..52)
          ],
        },
      ]),
      "rt195_brl.xlsx",
    );
    const repBrl = auditRailcarLeaseAbs(wbBrl);
    expect(repBrl.currency).toBe("BRL");
    expect(repBrl.metrics.appraisedFleetValue).toBe(800_000_000);
    expect(repBrl.metrics.annualLeaseRevenue).toBe(80_000_000);
    expect(repBrl.metrics.ancillaryPerDiemRevenue).toBe(2_000_000);
    expect(repBrl.checks.find((c) => c.id === "RAILABS-01A")?.status).toBe("WATCH");

    // RT195-09: EV AFV model & negated tank-car ABS model must return INCOMPLETE (0 false positives!)
    const wbEv = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Fleet_Summary",
          rows: [
            ["Alternative Fuel Vehicle (AFV) Fleet Model", "FY2026"],
            ["Total Fleet Units", 100],
            ["AFV Value", 5_000_000],
          ],
        },
      ]),
      "ev_afv.xlsx",
    );
    expect(auditRailcarLeaseAbs(wbEv).overallStatus).toBe("INCOMPLETE");

    const wbNeg = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Portfolio",
          rows: [
            ["Not a railcar or tank car ABS portfolio", "FY2026"],
            ["Total Fleet Value", 500_000_000],
            ["Total LTV (%)", 70],
          ],
        },
      ]),
      "neg_tank.xlsx",
    );
    expect(auditRailcarLeaseAbs(wbNeg).overallStatus).toBe("INCOMPLETE");

    // RT195-10: Car Type must NOT steal Cars column, and negative lessee share triggers RAILABS-NEG
    const wbLes = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Railcar_ABS",
          rows: [
            ["TRL Railcar ABS", "FY2026"],
            ["Total Fleet Railcars", 10_000],
            ["Railcar Lessee", "Car Type", "Cars", "Credit Rating", "Share (%)"],
            ["Dow Jones Media", "Boxcar", 500, "BBB+", 5.0],
            ["Dow Chemical", "Tank Car", 600, "BBB", -5.0],
          ],
        },
      ]),
      "rt195_lessees.xlsx",
    );
    const repLes = auditRailcarLeaseAbs(wbLes);
    expect(repLes.lessees[0]?.carCount).toBe(500);
    expect(repLes.lessees[0]?.lesseeGroup).not.toBe("dow");
    expect(repLes.lessees[1]?.lesseeGroup).toBe("dow");
    expect(repLes.checks.some((c) => c.id === "RAILABS-NEG" && c.status === "FAIL")).toBe(true);

    // RT195-10 PDF dedupe & trailing KPI stop
    const mkP = (raw: string) => parseFinancialNumber(raw)!;
    const mkCell = (page: number, rowIndex: number, colIndex: number, rowLabel: string, colHeader: string, rawText: string) => ({
      id: `p${page}r${rowIndex}c${colIndex}`,
      page,
      rowIndex,
      colIndex,
      rowLabel,
      colHeader,
      rawText,
      parsed: mkP(rawText) ?? mkP("0"),
      bbox: { page, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
      appliedScale: 1n,
      scaleSource: "none" as const,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      extractionConfidence: "EXACT" as const,
    });
    const pdfDup: PdfExtractionResult = {
      fileName: "trl_dup.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 2,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      allNumericCells: [],
      tables: [
        {
          id: "t1",
          page: 1,
          title: "Railcar ABS Top Lessees",
          headers: ["Lessee", "Cars", "Credit Rating", "Share (%)"],
          rows: [
            {
              rowIndex: 0,
              label: "ExxonMobil",
              cells: [
                mkCell(1, 0, 0, "ExxonMobil", "Cars", "800"),
                mkCell(1, 0, 1, "ExxonMobil", "Credit Rating", "AA-"),
                mkCell(1, 0, 2, "ExxonMobil", "Share (%)", "8%"),
              ],
              isTotal: false,
              isSubtotal: false,
              underlineKind: "none",
            },
            {
              rowIndex: 1,
              label: "Total ABS LTV (%)",
              cells: [mkCell(1, 1, 0, "Total ABS LTV (%)", "Cars", "78%")],
              isTotal: false,
              isSubtotal: false,
              underlineKind: "none",
            },
          ],
          bannerScale: 1n,
        },
        {
          id: "t2",
          page: 2,
          title: "Railcar ABS Top Lessees",
          headers: ["Lessee", "Cars", "Credit Rating", "Share (%)"],
          rows: [
            {
              rowIndex: 0,
              label: "ExxonMobil",
              cells: [
                mkCell(2, 0, 0, "ExxonMobil", "Cars", "800"),
                mkCell(2, 0, 1, "ExxonMobil", "Credit Rating", "AA-"),
                mkCell(2, 0, 2, "ExxonMobil", "Share (%)", "8%"),
              ],
              isTotal: false,
              isSubtotal: false,
              underlineKind: "none",
            },
          ],
          bannerScale: 1n,
        },
      ],
      narrativeClaims: [],
      warnings: [],
    };
    const repPdf = auditRailcarLeaseAbs(pdfDup);
    expect(repPdf.lessees.length).toBe(1);

    // RT195-12: JPY zero-decimal rateCell formatting in exporter
    const wbJpy = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Railcar_ABS",
          rows: [
            ["JR Freight Railcar ABS", "FY2026"],
            ["Appraised Fleet Value (JPY)", 80_000_000_000],
            ["Avg Monthly Lease Rate (JPY/car/mo)", 125_000.4],
          ],
        },
      ]),
      "jpy_rail.xlsx",
    );
    const repJpy = auditRailcarLeaseAbs(wbJpy);
    expect(repJpy.currency).toBe("JPY");
    const parsedExp = await parseXlsxBytes(exportRailcarLeaseAbsAuditXlsx(repJpy), "jpy_out.xlsx");
    expect(parsedExp.sheets[0]!.cells.get("C7")?.cachedValue).toBe(125_000);
  });

  test("RT195-14: CLI `crossfoot railcarabs` rejects --max-senior-ltv-pct > --max-total-ltv-pct", () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-rt195-"));
    try {
      const p = join(dir, "in.xlsx");
      writeFileSync(p, buildCleanXlsxBytes([{ name: "Railcar_ABS", rows: [["Railcar ABS", "FY2026"], ["Total LTV (%)", 75]] }]));
      const res = spawnSync(
        "bun",
        ["run", "packages/cli/src/index.ts", "railcarabs", p, "--max-senior-ltv-pct", "85", "--max-total-ltv-pct", "70"],
        { encoding: "utf-8" },
      );
      expect(res.status).toBe(1);
      expect(res.stderr).toContain("cannot exceed");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
