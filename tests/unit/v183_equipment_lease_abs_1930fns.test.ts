import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  detectRowScaleOverride,
  parseFinancialNumber,
  runEquipmentLeaseAbsAudit,
  renderEquipmentLeaseAbsMarkdown,
  type PdfExtractionResult,
  type PdfTableRow,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportEquipmentLeaseAbsAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

function buildCleanElabsWorkbookBytes(): Uint8Array {
  return buildCleanXlsxBytes([
    {
      name: "Equipment Lease ABS",
      rows: [
        ["Institutional Equipment-Lease & Fleet-Finance ABS Trust 2026-A ($ in millions)", "2026-A"],
        ["Aggregate Securitization Value", 1_000],
        ["Discounted Lease Receivables", 720],
        ["Discounted Residual Value", 280],
        ["Residual Value Share (%)", 28.0],
        ["Total ABS Notes Balance", 900],
        ["Overcollateralization Amount", 100],
        ["Overcollateralization Ratio (%)", 10.0],
        ["Class A Subordination (%)", 8.5],
        ["Reserve Account Balance", 15],
        ["Reserve Account (%)", 1.5],
        ["Total Hard Credit Enhancement (%)", 20.0],
        ["Weighted-Average Lease Yield (%)", 8.75],
        ["Weighted-Average Note Coupon (%)", 5.45],
        ["Servicing Fee Rate (%)", 0.75],
        ["Net Excess Spread (%)", 2.55],
        ["Booked Residual Value", 120],
        ["Actual Residual Proceeds", 123.6],
        ["Residual Realization (%)", 103.0],
        ["Cumulative Net Loss (%)", 1.45],
        ["60+ Day Delinquency (%)", 1.15],
        ["Fleet Utilization (%)", 92.4],
      ],
    },
    {
      name: "ABS Tranches",
      rows: [
        ["Equipment-Lease ABS Capital Structure ($ in millions)"],
        ["Tranche", "Rating", "Note Balance", "Coupon (%)", "Subordination (%)"],
        ["Class A-1", "A-1+", 200, 5.10, 18.5],
        ["Class A-2", "AAA", 310, 5.30, 18.5],
        ["Class A-3", "AAA", 230, 5.45, 18.5],
        ["Class A-4", "AAA", 75, 5.60, 18.5],
        ["Class B", "AA", 45, 5.95, 14.0],
        ["Class C", "A", 40, 6.45, 10.0],
      ],
    },
    {
      name: "Top Obligors",
      rows: [
        ["Top Obligor & Equipment Segment Schedule ($ in millions)"],
        ["Obligor Name", "Equipment Type", "ASV", "Residual Value", "% of ASV"],
        ["Heartland Logistics Corp", "Class-8 Trucks", 24, 6.5, 2.4],
        ["Midwest Agri Partners", "Agriculture", 21, 5.2, 2.1],
        ["Summit Earthworks LLC", "Construction", 19, 4.8, 1.9],
        ["Pacific Intermodal Inc", "Class-8 Trucks", 18, 4.9, 1.8],
        ["Total Fleet Solutions", "Commercial Vans", 16, 4.0, 1.6],
      ],
    },
  ]);
}

describe("Crossfoot v18.3.0 — Super-Engine #58 (Equipment-Lease ABS) & 1,930 Canonical Functions", () => {
  test("1. Clean Equipment-Lease ABS Trust + 6 tranches + 5 top obligors scores 100/100 (A+) PASS & exports live-formula 2-tab .xlsx", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const wb = await parseXlsxBytes(buildCleanElabsWorkbookBytes(), "deere_fleet_abs_2026a.xlsx");
    const rep = runEquipmentLeaseAbsAudit(wb);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(16);
    expect(rep.metrics.elabsScore).toBe(100);
    expect(rep.metrics.elabsGrade).toBe("A+");
    expect(rep.metrics.trancheCount).toBe(6);
    expect(rep.metrics.obligorCount).toBe(5);
    expect(rep.metrics.residualSharePct).toBeCloseTo(28.0, 2);
    expect(rep.metrics.ocRatioPct).toBeCloseTo(10.0, 2);

    const md = renderEquipmentLeaseAbsMarkdown(rep, { clientName: "Apex Equipment ABS Trust 2026-A" });
    expect(md).toContain("Apex Equipment ABS Trust 2026-A");
    expect(md).toContain("100/100 (A+)");

    const outBytes = exportEquipmentLeaseAbsAuditXlsx(rep, { clientName: "Apex Equipment ABS Trust 2026-A" });
    const parsedOut = await parseXlsxBytes(outBytes, "elabs_audit.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_ELABS_Audit", "_Crossfoot_ELABS_Tranches"]);
    const auditSh = parsedOut.sheets[0]!;
    expect(auditSh.cells.get("B10")?.evaluatedValue).toBe(rep.checks.length);
    expect(auditSh.cells.get("B14")?.evaluatedValue).toBe("PASS");
    const trSh = parsedOut.sheets[1]!;
    expect(trSh.cells.get("C8")?.formula).toBe("=SUM(C2:C7)");
    expect(trSh.cells.get("C8")?.evaluatedValue).toBe(900_000_000);
  });

  test("2. Detects excessive residual risk (>55%), OC deficit (<4%), negative excess spread, residual impairment (<80%), CNL/DQ triggers & obligor breach", async () => {
    const brokenBytes = buildCleanXlsxBytes([
      {
        name: "Equipment Lease ABS",
        rows: [
          ["Equipment-Lease ABS Securitization Trust ($ in millions)", "2026-B"],
          ["Aggregate Securitization Value", 500],
          ["Discounted Lease Receivables", 200],
          ["Discounted Residual Value", 310], // Break: 200+310=510 != 500 AND 62% > 55% FAIL!
          ["Residual Value Share (%)", 62.0],
          ["Total ABS Notes Balance", 490],
          ["Overcollateralization Amount", 10], // 2% < 4% hard FAIL!
          ["Overcollateralization Ratio (%)", 2.0],
          ["Class A Subordination (%)", 5.0],
          ["Reserve Account Balance", 1.5], // 0.3% < 0.5% hard FAIL!
          ["Reserve Account (%)", 0.3],
          ["Total Hard Credit Enhancement (%)", 12.0], // Break: 5+2+0.3 = 7.3% != 12%
          ["Weighted-Average Lease Yield (%)", 5.0],
          ["Weighted-Average Note Coupon (%)", 5.5],
          ["Servicing Fee Rate (%)", 0.75],
          ["Net Excess Spread (%)", -1.25], // Negative spread hard FAIL!
          ["Booked Residual Value", 100],
          ["Actual Residual Proceeds", 72], // 72% < 80% hard FAIL!
          ["Residual Realization (%)", 72.0],
          ["Cumulative Net Loss (%)", 7.2], // > 6% hard FAIL!
          ["60+ Day Delinquency (%)", 6.1], // > 5% hard FAIL!
          ["Fleet Utilization (%)", 64.0], // < 70% hard FAIL!
        ],
      },
      {
        name: "Top Obligors",
        rows: [
          ["Top Obligor Schedule ($ in millions)"],
          ["Obligor Name", "Equipment Type", "ASV"],
          ["MegaHaul Inc", "Class-8 Trucks", 55], // 11% > 8% hard FAIL!
          ["Beta Carrier", "Class-8 Trucks", 30],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(brokenBytes, "distressed_elabs.xlsx");
    const rep = runEquipmentLeaseAbsAudit(wb);
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.metrics.elabsScore).toBeLessThanOrEqual(40);
    const failIds = new Set(rep.checks.filter((c) => c.status === "FAIL").map((c) => c.id));
    expect(failIds.has("ELABS-01")).toBe(true);
    expect(failIds.has("ELABS-02")).toBe(true);
    expect(failIds.has("ELABS-03")).toBe(true);
    expect(failIds.has("ELABS-04")).toBe(true);
    expect(failIds.has("ELABS-05")).toBe(true);
    expect(failIds.has("ELABS-06")).toBe(true);
    expect(failIds.has("ELABS-07")).toBe(true);
    expect(failIds.has("ELABS-08A")).toBe(true);
    expect(failIds.has("ELABS-08B")).toBe(true);
    expect(failIds.has("ELABS-08C")).toBe(true);
    expect(failIds.has("ELABS-10B")).toBe(true);
  });

  test("3. PDF extraction with $M banner preserves ratio scales + strict domain exclusion rejects Litigation Finance workbooks", async () => {
    const mkRow = (rowIndex: number, label: string, rawText: string): PdfTableRow => {
      const ov = detectRowScaleOverride(label);
      const scale = ov ?? 1_000_000n;
      const parsed = parseFinancialNumber(rawText, { bannerScale: scale })!;
      return {
        rowIndex,
        label,
        isSubtotal: false,
        isTotal: false,
        underlineKind: "none",
        rowScaleOverride: ov,
        cells: [
          {
            id: `c-${rowIndex}`,
            page: 1,
            rowIndex,
            colIndex: 1,
            rowLabel: label,
            colHeader: "2026-A",
            rawText,
            parsed,
            appliedScale: scale,
            scaleSource: ov === 1n ? "row_override" : "banner",
            isSubtotal: false,
            isTotal: false,
            underlineKind: "none",
            extractionConfidence: "EXACT",
            bbox: { page: 1, x: 100, y: 100 + rowIndex * 14, w: 60, h: 10, pageWidth: 612, pageHeight: 792 },
          },
        ],
      };
    };
    const pdf: PdfExtractionResult = {
      fileName: "equipment_abs_2026a_offering.pdf",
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
          title: "Equipment-Lease ABS Trust 2026-A ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Metric", "2026-A"],
          rows: [
            mkRow(0, "Aggregate Securitization Value", "1,000.0"),
            mkRow(1, "Discounted Lease Receivables", "720.0"),
            mkRow(2, "Discounted Residual Value", "280.0"),
            mkRow(3, "Residual Value Share (%)", "28.0%"),
            mkRow(4, "Total ABS Notes Balance", "900.0"),
            mkRow(5, "Overcollateralization Amount", "100.0"),
            mkRow(6, "Overcollateralization Ratio (%)", "10.0%"),
            mkRow(7, "Reserve Account Balance", "15.0"),
            mkRow(8, "Reserve Account (%)", "1.5%"),
            mkRow(9, "Fleet Utilization (%)", "92.4%"),
          ],
        },
      ],
      narrativeClaims: [],
    };
    const rep = runEquipmentLeaseAbsAudit(pdf);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.aggregateSecuritizationValue).toBe(1_000_000_000);
    expect(rep.metrics.residualSharePct).toBeCloseTo(28.0, 2);
    expect(rep.metrics.fleetUtilizationPct).toBeCloseTo(92.4, 2);
    expect(detectRowScaleOverride("Discounted Residual Value ($M)")).toBeUndefined();
    expect(detectRowScaleOverride("Reserve Account Balance")).toBeUndefined();

    const lfWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Litigation Finance",
          rows: [
            ["Litigation Finance Portfolio ($M)", "FY2025"],
            ["Damages Claimed", 500],
            ["Funder Priority Return", 120],
          ],
        },
      ]),
      "litfin.xlsx",
    );
    expect(runEquipmentLeaseAbsAudit(lfWb).overallStatus).toBe("INCOMPLETE");
  });

  test("4. CLI `crossfoot elabs` executes cleanly, exports .xlsx/.md, and rejects unknown flags & out-of-range bounds", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf_v183_elabs_"));
    try {
      const inPath = join(dir, "elabs.xlsx");
      const outXlsx = join(dir, "elabs_out.xlsx");
      const outMemo = join(dir, "elabs_out.md");
      writeFileSync(inPath, buildCleanElabsWorkbookBytes());
      const code = await runCli([
        "elabs",
        inPath,
        "--max-residual-share-pct",
        "32",
        "--min-equip-oc-pct",
        "9",
        "--max-obligor-pct",
        "3.5",
        "--min-fleet-util-pct",
        "88",
        "--client",
        "Deere Equipment ABS 2026-A",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--json",
        "--fail-on-red",
      ]);
      expect(code).toBe(0);
      expect(await runCli(["elabs", inPath, "--bad-flag", "1"])).toBe(1);
      expect(await runCli(["elabs", inPath, "--max-residual-share-pct", "75"])).toBe(1);
      expect(await runCli(["elabs", inPath, "--min-fleet-util-pct", "50"])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. All 10 new v18.3.0 OASIS OpenFormula COM.MICROSOFT.* Bond & Coupon handlers evaluate accurately & enforce strict single-pass guards", () => {
    let defNameCalls = 0;
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: () => ({ status: "OK" as const, value: 0.065 }),
      resolveDefinedName: (name: string) => {
        if (name.toUpperCase() === "MYCOUPON") {
          defNameCalls++;
          return "0.065";
        }
        return undefined;
      },
    };
    expect(Number(evaluateFormula("=COM.MICROSOFT.ACCRINT(DATE(2026,1,15),DATE(2026,7,15),DATE(2026,4,15),MYCOUPON,1000,2,0,TRUE)", ctx).value)).toBeCloseTo(16.25, 10);
    expect(defNameCalls).toBe(1);
    expect(Number(evaluateFormula("=COM.MICROSOFT.ACCRINTM(DATE(2026,1,15),DATE(2026,7,15),0.065,2000,0)", ctx).value)).toBeCloseTo(65, 10);
    expect(evaluateFormula("=COM.MICROSOFT.COUPDAYBS(DATE(2026,3,20),DATE(2030,1,15),2,1)", ctx).value).toBe(64);
    expect(evaluateFormula("=COM.MICROSOFT.COUPDAYS(DATE(2026,3,20),DATE(2030,1,15),2,1)", ctx).value).toBe(181);
    expect(evaluateFormula("=COM.MICROSOFT.COUPDAYSNC(DATE(2026,3,20),DATE(2030,1,15),2,1)", ctx).value).toBe(117);
    expect(evaluateFormula("=COM.MICROSOFT.COUPNCD(DATE(2026,3,20),DATE(2030,1,15),2,1)", ctx).value).toBe(46218);
    expect(evaluateFormula("=COM.MICROSOFT.COUPNUM(DATE(2026,3,20),DATE(2030,1,15),2,1)", ctx).value).toBe(8);
    expect(evaluateFormula("=COM.MICROSOFT.COUPPCD(DATE(2026,3,20),DATE(2030,1,15),2,1)", ctx).value).toBe(46037);
    const dur = Number(evaluateFormula("=COM.MICROSOFT.DURATION(DATE(2026,1,15),DATE(2030,1,15),0.065,0.055,2,0)", ctx).value);
    const mdur = Number(evaluateFormula("=COM.MICROSOFT.MDURATION(DATE(2026,1,15),DATE(2030,1,15),0.065,0.055,2,0)", ctx).value);
    expect(dur).toBeGreaterThan(3.5);
    expect(mdur).toBeCloseTo(dur / 1.0275, 10);
    // Strict guards: reject booleans on numeric args & 3D refs
    expect(evaluateFormula("=COM.MICROSOFT.DURATION(DATE(2026,1,15),DATE(2030,1,15),TRUE,0.055,2,0)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.ACCRINTM(Sheet1:Sheet2!A1,DATE(2026,7,15),0.065,2000,0)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });
});
