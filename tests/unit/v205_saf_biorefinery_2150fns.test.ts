import { describe, expect, test } from "bun:test";
import {
  auditSafBiorefinery,
  formatSafBiorefineryMarkdown,
  CROSSFOOT_VERSION,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  parseXlsxBytes,
  evaluateFormula,
  exportSafBiorefineryAuditXlsx,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";
import { mkdtempSync, rmSync, writeFileSync, existsSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

describe("Crossfoot LANDMARK v20.5.0 — 80th Super-Engine (Aviation SAF Biorefinery & IRA §45Z) & 2,150 Canonical Functions", () => {
  test("1. Clean 100 MMgy HEFA-SPK Aviation SAF Biorefinery with CI 20.0 & statutory §45Z PTC PASSES all 13 checks + 2-tab live-formula export", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    // Statutory §45Z max for CI 20.0: 1.75 * round0.1((50 - 20) / 50) = 1.75 * 0.6 = $1.05/gal!
    // Output = 100 * 92% = 92 MMgy
    // Blended SAF price = $2.50 Jet-A + $2.10 Green Premium + $1.05 §45Z + $1.35 LCFS/RINs = $7.00/gal
    // Annual Fuel Rev = 92 * (2.50 + 2.10) = $423.20M; §45Z Rev = 92 * 1.05 = $96.60M; Env Rev = 92 * 1.35 = $124.20M; Total = $644.00M
    // Feedstock = $380M, Conversion/H2 O&M = $95M => CFADS = $169.00M
    const bytes = buildCleanXlsxBytes([
      {
        name: "SAF Biorefinery Model",
        rows: [
          ["Freedom Pines 100 MMgy HEFA-SPK Sustainable Aviation Fuel (SAF) Biorefinery ($ in millions)", "FY2027"],
          ["Nameplate SAF Capacity (MMgy)", 100.0],
          ["Biorefinery Utilization (%)", 92.0],
          ["Annual SAF Output (MMgy)", 92.0],
          ["Lifecycle Carbon Intensity (kg CO2e/MMBtu)", 20.0],
          ["IRA §45Z Clean Fuel PTC ($/gal)", 1.05],
          ["Biorefinery EPC CapEx ($M)", 720.0],
          ["Feedstock Pre-Treatment & H2 CapEx ($M)", 280.0],
          ["Total Project CapEx ($M)", 1000.0],
          ["Unit Biorefinery CapEx ($/gal-yr)", 10.0],
          ["Base Jet-A Benchmark Price ($/gal)", 2.50],
          ["SAF Green Premium ($/gal)", 2.10],
          ["LCFS & RINs Environmental Credits ($/gal)", 1.35],
          ["Blended SAF Realized Price ($/gal)", 7.00],
          ["Annual SAF Revenue ($M)", 423.20],
          ["Annual §45Z PTC Revenue ($M)", 96.60],
          ["Annual LCFS & RINs Revenue ($M)", 124.20],
          ["Total Annual Project Revenue ($M)", 644.00],
          ["Annual Feedstock Expense ($M)", 380.00],
          ["Annual Conversion & Hydrogen O&M ($M)", 95.00],
          ["Project CFADS ($M)", 169.00],
          ["DOE LPO Title 17 Senior Debt ($M)", 600.0],
          ["DOE Grant & Tax Credit Proceeds ($M)", 100.0],
          ["Sponsor Cash Equity ($M)", 300.0],
          ["Total Funding Sources ($M)", 1000.0],
          ["Leverage LTC (%)", 60.0],
          ["Annual Debt Service ($M)", 98.0],
          ["Project DSCR (x)", 1.72],
          ["Loan Life Coverage Ratio (LLCR)", 1.92],
          ["DSRA Balance ($M)", 65.0],
          ["DSRA Runway (months)", 7.96],
          ["Airline Offtake WALT (years)", 12.0],
          ["Senior Debt Tenor (years)", 10.0],
          ["Contracted Feedstock Supply Coverage (%)", 88.0],
          ["Airline Take-or-Pay Offtake Coverage (%)", 85.0],
        ],
      },
      {
        name: "Airline Offtakers",
        rows: [
          ["Airline Offtaker", "Rating", "Contracted MMgy", "SAF Price ($/gal)", "Share (%)"],
          ["Delta Air Lines", "BBB-", 41.4, 7.00, 45.0],
          ["DHL Express Aviation", "A-", 27.6, 7.00, 30.0],
          ["Microsoft Aviation Book-and-Claim", "AAA", 23.0, 7.00, 25.0],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "freedom_saf_100mmgy.xlsx");
    const rep = auditSafBiorefinery(wb);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.watchCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(13);
    expect(rep.metrics.safScore).toBeGreaterThanOrEqual(95);
    expect(rep.metrics.safGrade).toBe("A+");
    expect(rep.metrics.statutory45zMaxPerGal).toBeCloseTo(1.05, 2);
    expect(rep.offtakers.length).toBe(3);
    expect(rep.metrics.igOfftakerSharePct).toBeCloseTo(100, 1);

    const md = formatSafBiorefineryMarkdown(rep);
    expect(md).toContain("Aviation SAF Biorefinery & IRA §45Z");
    expect(md).toContain("SAF-01B");
    expect(md).toContain("SAF-05B");

    const expBytes = exportSafBiorefineryAuditXlsx(rep, { clientName: "Freedom Pines SAF", preparedBy: "KB" });
    const expWb = await parseXlsxBytes(expBytes, "exported_saf.xlsx");
    const sumSheet = expWb.sheets.find((s) => s.name === "_Crossfoot_SAF_Biorefinery");
    const offSheet = expWb.sheets.find((s) => s.name === "_Crossfoot_SAF_Offtakers");
    expect(sumSheet).toBeDefined();
    expect(offSheet).toBeDefined();
    expect(sumSheet!.cells.get("B10")?.evaluatedValue).toBe(rep.checks.length);
    expect(sumSheet!.cells.get("B11")?.evaluatedValue).toBe(rep.passCount);
    expect(sumSheet!.cells.get("B14")?.evaluatedValue).toBe("PASS");
    expect(offSheet!.cells.get("E5")?.formula).toBe("=SUM(E2:E4)");
    expect(offSheet!.cells.get("F5")?.formula).toBe("=SUMPRODUCT(E2:E4,F2:F4)/SUM(E2:E4)");
  });

  test("2. Fraudulent §45Z overstatement ($1.75 claimed on CI 30 -> max $0.70/gal), low utilization, CapEx/CFADS breaks, merchant tail & junk airline concentration FAIL deterministically", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "SAF Distressed",
        rows: [
          ["Distressed ATJ SAF Biorefinery ($ in millions)", "FY2027"],
          ["Nameplate SAF Capacity (MMgy)", 50.0],
          ["Biorefinery Utilization (%)", 62.0],
          ["Annual SAF Output (MMgy)", 40.0], // overstated vs 50 * 62% = 31 MMgy!
          ["Lifecycle Carbon Intensity (kg CO2e/MMBtu)", 30.0], // statutory max = 1.75 * 20/50 = $0.70/gal!
          ["IRA §45Z Clean Fuel PTC ($/gal)", 1.75], // FRAUDULENT overstatement vs $0.70/gal cap!
          ["Biorefinery EPC CapEx ($M)", 800.0],
          ["Feedstock Pre-Treatment CapEx ($M)", 300.0],
          ["Total Project CapEx ($M)", 1100.0],
          ["Unit Biorefinery CapEx ($/gal-yr)", 22.0],
          ["Total Annual Project Revenue ($M)", 240.0],
          ["Annual Feedstock Expense ($M)", 160.0],
          ["Annual Conversion & Hydrogen O&M ($M)", 40.0],
          ["Project CFADS ($M)", 55.0], // overstated vs 240 - 160 - 40 = $40M!
          ["Senior Project Debt ($M)", 920.0],
          ["Sponsor Cash Equity ($M)", 150.0],
          ["Total Funding Sources ($M)", 1070.0], // $30M shortfall + 83.6% LTC!
          ["Annual Debt Service ($M)", 52.0],
          ["Project DSCR (x)", 1.06],
          ["Loan Life Coverage Ratio (LLCR)", 1.15],
          ["DSRA Balance ($M)", 8.0],
          ["Airline Offtake WALT (years)", 5.0],
          ["Senior Debt Tenor (years)", 12.0], // Merchant tail breach!
          ["Contracted Feedstock Supply Coverage (%)", 40.0],
          ["Airline Take-or-Pay Offtake Coverage (%)", 35.0],
        ],
      },
      {
        name: "Offtakers",
        rows: [
          ["Airline Offtaker", "Rating", "Contracted MMgy", "SAF Price ($/gal)", "Share (%)"],
          ["Regional Carrier B", "B+", 36.0, 6.00, 90.0],
          ["Cargo Charter Co", "BB-", 4.0, 6.00, 10.0],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "distressed_saf.xlsx");
    const rep = auditSafBiorefinery(wb);
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.failCount).toBeGreaterThanOrEqual(10);
    const byId = new Map(rep.checks.map((c) => [c.id, c.status]));
    expect(byId.get("SAF-01A")).toBe("FAIL");
    expect(byId.get("SAF-01B")).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "SAF-01B")!.detail).toContain("STATUTORY §45Z OVERSTATEMENT");
    expect(byId.get("SAF-01C")).toBe("FAIL");
    expect(byId.get("SAF-02B")).toBe("FAIL");
    expect(byId.get("SAF-02C")).toBe("FAIL");
    expect(byId.get("SAF-03A")).toBe("FAIL");
    expect(byId.get("SAF-03B")).toBe("FAIL");
    expect(byId.get("SAF-03C")).toBe("FAIL");
    expect(byId.get("SAF-04A")).toBe("FAIL");
    expect(byId.get("SAF-04B")).toBe("FAIL");
    expect(byId.get("SAF-05B")).toBe("FAIL");
  });

  test("3. PDF SAF Biorefinery offering memo ingestion + non-SAF / negated-SAF document returns INCOMPLETE", () => {
    const mkRow = (rowIndex: number, label: string, raw: string, val: number, isPercent = false, appliedScale = 1_000_000n) => ({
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
            valueMicro: BigInt(Math.round(val * Number(appliedScale) * 1_000_000)),
            displayedValueMicro: BigInt(Math.round(val * 1_000_000)),
            unitStepMicro: 1_000_000n,
            scaleMultiplier: appliedScale,
            displayedDecimals: 2,
            isPercent,
            isBps: false,
            isZeroDash: false,
            isNegativeParen: val < 0,
            localeUsed: "US" as const,
            interval: { lo: 0n, hi: 0n, loInclusive: true, hiInclusive: true },
          },
          appliedScale,
          scaleSource: appliedScale > 1n ? ("banner" as const) : ("none" as const),
          isSubtotal: false,
          isTotal: false,
          underlineKind: "none" as const,
          extractionConfidence: "EXACT" as const,
        },
      ],
    });
    const pdfSaf: PdfExtractionResult = {
      fileName: "saf_biorefinery_memo.pdf",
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
          title: "HEFA-SPK Sustainable Aviation Fuel (SAF) Biorefinery Summary ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Metric", "FY2027"],
          rows: [
            mkRow(0, "Nameplate SAF Capacity (MMgy)", "100", 100, false, 1_000_000n),
            mkRow(1, "Biorefinery Utilization (%)", "90.0%", 90.0, true, 1n),
            mkRow(2, "Annual SAF Output (MMgy)", "90", 90, false, 1_000_000n),
            mkRow(3, "Lifecycle Carbon Intensity (kg CO2e/MMBtu)", "20.0", 20.0, false, 1_000_000n),
            mkRow(4, "IRA §45Z Clean Fuel PTC ($/gal)", "1.05", 1.05, false, 1_000_000n),
            mkRow(5, "Project DSCR (x)", "1.65x", 1.65, false, 1_000_000n),
          ],
        },
      ],
      narrativeClaims: [],
      allNumericCells: [],
      warnings: [],
    };
    const rep = auditSafBiorefinery(pdfSaf);
    expect(rep.sourceKind).toBe("PDF");
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.claimed45zCreditPerGal).toBeCloseTo(1.05, 2);

    const nonSaf: PdfExtractionResult = {
      ...pdfSaf,
      fileName: "crude_refinery.pdf",
      tables: [
        {
          id: "t1",
          page: 1,
          title: "Conventional Crude Oil Refinery (Non-SAF) Summary ($M)",
          bannerScale: 1_000_000n,
          headers: ["Metric", "FY2027"],
          rows: [mkRow(0, "Project DSCR (x)", "1.50x", 1.5, false, 1n)],
        },
      ],
    };
    expect(auditSafBiorefinery(nonSaf).overallStatus).toBe("INCOMPLETE");
  });

  test("4. CLI `crossfoot saf` writes live-formula .xlsx + memo and returns exit 0 on PASS / exit 2 on --fail-on-red", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-saf-cli-"));
    try {
      const inPath = join(dir, "saf_model.xlsx");
      const outXlsx = join(dir, "saf_audit.xlsx");
      const outMemo = join(dir, "saf_audit.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "SAF Biorefinery",
            rows: [
              ["Montana Renewables HEFA SAF Biorefinery ($ in millions)", "FY2027"],
              ["Nameplate SAF Capacity (MMgy)", 80],
              ["Biorefinery Utilization (%)", 91.0],
              ["Annual SAF Output (MMgy)", 72.8],
              ["Lifecycle Carbon Intensity (kg CO2e/MMBtu)", 20.0],
              ["IRA §45Z Clean Fuel PTC ($/gal)", 1.05],
              ["Project DSCR (x)", 1.65],
              ["Loan Life Coverage Ratio (LLCR)", 1.85],
            ],
          },
        ]),
      );

      const code = await runCli([
        "saf",
        inPath,
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(code).toBe(0);
      expect(existsSync(outXlsx)).toBe(true);
      expect(existsSync(outMemo)).toBe(true);

      const badCode = await runCli(["saf", inPath, "--min-dscr", "2.1", "--fail-on-red"]);
      expect(badCode).toBe(2);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. All 10 new LANDMARK v20.5.0 OASIS OpenFormula COM.MICROSOFT.* Lookup & Conditional-Aggregation handlers (2,150 Canonical Functions)", () => {
    const grid: Record<string, number | string | boolean | null> = {
      "1,1": "Dept", "2,1": "Region", "3,1": "Amount", "4,1": "Weight",
      "1,2": "Eng", "2,2": "US", "3,2": 1200, "4,2": 2,
      "1,3": "Sales", "2,3": "US", "3,3": 850, "4,3": 3,
      "1,4": "Eng", "2,4": "EU", "3,4": 950, "4,4": 1,
      "1,5": "Ops", "2,5": "EU", "3,5": 400, "4,5": 4,
      "5,1": 100, "6,1": "Low",
      "5,2": 500, "6,2": "Mid",
      "5,3": 1000, "6,3": "High",
      "5,4": 2000, "6,4": "Top",
    };
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: (_sheet: string, col: number, row: number) => ({
        status: "OK" as const,
        value: grid[`${col},${row}`] ?? null,
      }),
    };

    expect(evaluateFormula('=COM.MICROSOFT.VLOOKUP("Sales",A2:D5,4,FALSE)', ctx)).toEqual({ status: "OK", value: 3 });
    expect(evaluateFormula('=COM.MICROSOFT.HLOOKUP("Weight",A1:D5,4,FALSE)', ctx)).toEqual({ status: "OK", value: 1 });
    expect(evaluateFormula("=COM.MICROSOFT.INDEX(C2:D5,3,1)", ctx)).toEqual({ status: "OK", value: 950 });
    expect(evaluateFormula('=COM.MICROSOFT.MATCH("Ops",A2:A5,0)', ctx)).toEqual({ status: "OK", value: 4 });
    expect(evaluateFormula("=COM.MICROSOFT.CHOOSE(3,175,215,450,1/0)", ctx)).toEqual({ status: "OK", value: 450 });
    expect(evaluateFormula("=COM.MICROSOFT.LOOKUP(1250,E1:E4,F1:F4)", ctx)).toEqual({ status: "OK", value: "High" });
    expect(evaluateFormula('=COM.MICROSOFT.SUMIF(B2:B5,"US",C2:C5)', ctx)).toEqual({ status: "OK", value: 2050 });
    expect(evaluateFormula('=COM.MICROSOFT.COUNTIF(B2:B5,"EU")', ctx)).toEqual({ status: "OK", value: 2 });
    expect(evaluateFormula('=COM.MICROSOFT.AVERAGEIF(B2:B5,"EU",C2:C5)', ctx)).toEqual({ status: "OK", value: 675 });
    expect(evaluateFormula("=COM.MICROSOFT.ROWS(A1:D5)", ctx)).toEqual({ status: "OK", value: 5 });
    // Strict guards: 3D refs -> #VALUE!, overflow strings -> #NUM!, empty_arg -> #VALUE!
    expect(evaluateFormula('=COM.MICROSOFT.SUMIF(Sheet1:Sheet2!B2:B5,"US",C2:C5)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=COM.MICROSOFT.CHOOSE("1e309",1,2)', ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula('=COM.MICROSOFT.VLOOKUP("Sales",A2:D5,"1e309",FALSE)', ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=COM.MICROSOFT.ROWS(Sheet1:Sheet2!A1:D5)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });
});
