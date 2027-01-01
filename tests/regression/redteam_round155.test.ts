import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  parseFinancialNumber,
  runPharmaRoyaltyRnpvAudit,
  type PdfExtractionResult,
  type PdfNumericCell,
} from "../../packages/core/src/index.ts";
import { buildCleanXlsxBytes, evaluateFormula, parseXlsxBytes } from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

const BBOX = { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 };
function mkPdfCell(
  colIndex: number,
  rowIndex: number,
  rowLabel: string,
  colHeader: string,
  rawText: string,
  appliedScale: bigint,
  scaleSource: PdfNumericCell["scaleSource"],
): PdfNumericCell {
  const baseParsed = parseFinancialNumber(rawText)!;
  const parsed =
    scaleSource === "banner" && appliedScale > 1n && baseParsed.scaleMultiplier === 1n
      ? { ...baseParsed, valueMicro: baseParsed.valueMicro * appliedScale }
      : baseParsed;
  return {
    id: `c-${rowIndex}-${colIndex}`,
    page: 1,
    rowIndex,
    colIndex,
    rowLabel,
    colHeader,
    rawText,
    parsed,
    bbox: BBOX,
    appliedScale,
    scaleSource,
    isSubtotal: false,
    isTotal: false,
    underlineKind: "none",
    extractionConfidence: "EXACT",
  };
}

describe("Red-Team Round 155 Regressions (Crossfoot v16.5.0 — Pharma Royalty/rNPV & 1,780 Canonical Functions)", () => {
  test("RT155-01: pipelineRnpv never shadows 'Risk-Adjusted NPV of R&D Costs' or 'Pipeline rNPV / Upfront (x)'", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Pharma_Royalty_Summary",
          rows: [
            ["Helix Oncology Royalty ($M)", "Q3 2026"],
            ["Upfront Purchase Price ($M)", 500.0],
            ["Unadjusted Commercial NPV ($M)", 2000.0],
            ["Cumulative PoS (%)", 50.0],
            ["Risk-Adjusted NPV of R&D Costs ($M)", 200.0],
            ["Pipeline rNPV ($M)", 800.0],
            ["Pipeline rNPV / Upfront (x)", 1.6],
          ],
        },
      ]),
      "rt155_01.xlsx",
    );
    const rep = runPharmaRoyaltyRnpvAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.riskAdjustedRdCost).toBeCloseTo(200_000_000, -3);
    expect(rep.metrics.pipelineRnpv).toBeCloseTo(800_000_000, -3);
    expect(rep.metrics.rnpvCoverageX).toBeCloseTo(1.6, 3);
  });

  test("RT155-02: Drug schedule header 'Royalty ($M)' is parsed in both XLSX and PDF tables (catches broken royalty math)", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Drug_Pipeline_Schedule",
          rows: [
            ["Drug Asset", "Unadjusted Peak Sales ($M)", "PoS (%)", "Risk-Adjusted Peak Sales ($M)", "Royalty Rate (%)", "Royalty ($M)", "Asset rNPV ($M)"],
            ["HLX-101", 500.0, 100.0, 500.0, 10.0, 999.0, 300.0],
          ],
        },
      ]),
      "rt155_02.xlsx",
    );
    const rep = runPharmaRoyaltyRnpvAudit({ xlsxModel: wb });
    expect(rep.drugs[0]?.annualRoyalty).toBeCloseTo(999_000_000, -3);
    expect(rep.checks.some((c) => c.id.startsWith("PHARMA-PIPE-ROY-") && c.status === "FAIL")).toBe(true);
    expect(rep.overallStatus).toBe("FAIL");

    const pdf: PdfExtractionResult = {
      fileName: "rt155_02.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [
        {
          id: "T1",
          page: 1,
          title: "Drug Pipeline Schedule",
          bannerScale: 1_000_000n,
          headers: ["Drug Asset", "Risk-Adjusted Peak Sales ($M)", "Royalty Rate (%)", "Royalty ($M)"],
          rows: [
            {
              rowIndex: 1,
              label: "HLX-101",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mkPdfCell(0, 1, "HLX-101", "Risk-Adjusted Peak Sales ($M)", "500", 1_000_000n, "banner"),
                mkPdfCell(1, 1, "HLX-101", "Royalty Rate (%)", "10%", 1n, "none"),
                mkPdfCell(2, 1, "HLX-101", "Royalty ($M)", "999", 1_000_000n, "banner"),
              ],
            },
          ],
        },
      ],
      narrativeClaims: [],
      allNumericCells: [],
      warnings: [],
    };
    const pdfRep = runPharmaRoyaltyRnpvAudit({ pdfModel: pdf });
    expect(pdfRep.drugs[0]?.annualRoyalty).toBeCloseTo(999_000_000, -3);
    expect(pdfRep.overallStatus).toBe("FAIL");
  });

  test("RT155-03 & RT155-12: Duration fields reject currency/scale values, convert yrs<->mos cleanly, and PDF accepts '(percent)'", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Pharma_Royalty_Summary",
          rows: [
            ["Helix Oncology ($M)", "Q3 2026"],
            ["Net Product Sales ($M)", 800.0],
            ["Royalty Rate (%)", 7.5],
            ["Annual Royalty Payment ($M)", 60.0],
            ["Remaining Patent Exclusivity (yrs)", "$10M"],
            ["Biotech Cash Runway (months)", "$24M"],
          ],
        },
      ]),
      "rt155_03_ccy.xlsx",
    );
    const repCcy = runPharmaRoyaltyRnpvAudit({ xlsxModel: wb });
    expect(repCcy.metrics.patentExclusivityYears).toBeUndefined();
    expect(repCcy.metrics.cashRunwayMonths).toBeUndefined();

    const wbUnits = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Pharma_Royalty_Summary",
          rows: [
            ["Helix Oncology ($M)", "Q3 2026"],
            ["Remaining Patent Exclusivity (yrs)", "84 months"],
            ["Biotech Cash Runway (yrs)", "2.5 yrs"],
          ],
        },
      ]),
      "rt155_03_units.xlsx",
    );
    const repUnits = runPharmaRoyaltyRnpvAudit({ xlsxModel: wbUnits });
    expect(repUnits.metrics.patentExclusivityYears).toBeCloseTo(7.0, 2);
    expect(repUnits.metrics.cashRunwayMonths).toBeCloseTo(30.0, 2);
    expect(repUnits.overallStatus).toBe("PASS");

    const pdfPct: PdfExtractionResult = {
      fileName: "rt155_12.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [
        {
          id: "T1",
          page: 1,
          title: "Pharma Royalty Summary",
          bannerScale: 1_000_000n,
          headers: ["Pharma Royalty Metric", "Value"],
          rows: [
            {
              rowIndex: 1,
              label: "Net Product Sales ($M)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [mkPdfCell(0, 1, "Net Product Sales ($M)", "Value", "1000", 1_000_000n, "banner")],
            },
            {
              rowIndex: 2,
              label: "Royalty Rate (percent)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [mkPdfCell(0, 2, "Royalty Rate (percent)", "Value", "0.75", 1n, "none")],
            },
            {
              rowIndex: 3,
              label: "Annual Royalty Payment ($M)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [mkPdfCell(0, 3, "Annual Royalty Payment ($M)", "Value", "7.5", 1_000_000n, "banner")],
            },
            {
              rowIndex: 4,
              label: "Remaining Patent Exclusivity (yrs)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [mkPdfCell(0, 4, "Remaining Patent Exclusivity (yrs)", "Value", "$10M", 1_000_000n, "suffix")],
            },
          ],
        },
      ],
      narrativeClaims: [
        {
          id: "C1",
          page: 1,
          label: "Biotech Cash Runway (months)",
          contextSnippet: "Biotech Cash Runway (months) $24M",
          rawText: "$24M",
          parsed: parseFinancialNumber("$24M")!,
          bbox: BBOX,
        },
      ],
      allNumericCells: [],
      warnings: [],
    };
    const repPdf = runPharmaRoyaltyRnpvAudit({ pdfModel: pdfPct });
    expect(repPdf.metrics.royaltyRatePct).toBeCloseTo(0.75, 4);
    expect(repPdf.metrics.patentExclusivityYears).toBeUndefined();
    expect(repPdf.metrics.cashRunwayMonths).toBeUndefined();
  });

  test("RT155-04: Hard-cap overpayment and negative remaining cap headroom FAIL immediately", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Pharma_Royalty_Summary",
          rows: [
            ["Overpaid Royalty Trust ($M)", "Q3 2026"],
            ["Upfront Purchase Price ($M)", 100.0],
            ["Royalty Cap Multiple (x)", 2.0],
            ["Cumulative Royalty Cap ($M)", 200.0],
            ["Cumulative Royalties Paid ($M)", 350.0],
            ["Remaining Cap Headroom ($M)", -150.0],
          ],
        },
      ]),
      "rt155_04.xlsx",
    );
    const rep = runPharmaRoyaltyRnpvAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "PHARMA-CAP-OVERPAID")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "PHARMA-REM-CAP-NEG")?.status).toBe("FAIL");
    expect(rep.metrics.royaltyScore).toBeLessThanOrEqual(55);
  });

  test("RT155-05, RT155-06, RT155-07, RT155-08 & RT155-11: Probability-adjusted column guard, negative schedule sales/royalty, row-1 numeric year banner, PoS anti-guard & non-pharma streaming exclusion", async () => {
    // RT155-05: Probability-Adjusted Peak Sales must NOT overwrite unadjusted peak sales
    const wb05 = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Drug_Pipeline_Schedule",
          rows: [
            ["Drug Asset", "Risk-Adjusted Peak Sales ($M)", "Probability-Adjusted Peak Sales ($M)", "PoS (%)", "Asset rNPV ($M)"],
            ["HLX-101", 500.0, 500.0, 50.0, 200.0],
          ],
        },
      ]),
      "rt155_05.xlsx",
    );
    const rep05 = runPharmaRoyaltyRnpvAudit({ xlsxModel: wb05 });
    expect(rep05.drugs[0]?.unadjustedPeakSales).toBeUndefined();
    expect(rep05.failCount).toBe(0);

    // RT155-06: Negative Risk-Adjusted Peak Sales and negative Annual Royalty FAIL
    const wb06 = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Drug_Pipeline_Schedule",
          rows: [
            ["Drug Asset", "Risk-Adjusted Peak Sales ($M)", "Annual Royalty ($M)", "Asset rNPV ($M)"],
            ["DRUG-A", -500.0, -25.0, 100.0],
          ],
        },
      ]),
      "rt155_06.xlsx",
    );
    const rep06 = runPharmaRoyaltyRnpvAudit({ xlsxModel: wb06 });
    expect(rep06.overallStatus).toBe("FAIL");
    expect(rep06.checks.some((c) => c.id.startsWith("PHARMA-PIPE-NEG-RADJ-") && c.status === "FAIL")).toBe(true);
    expect(rep06.checks.some((c) => c.id.startsWith("PHARMA-PIPE-NEG-ROY-") && c.status === "FAIL")).toBe(true);

    // RT155-07: Row 1 banner with numeric year 2026 in col 2 preserves ($M) scaling
    const wb07 = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Pharma_Royalty_Summary",
          rows: [
            ["Helix Oncology Royalty Summary ($M)", 2026],
            ["Net Product Sales", 800.0],
            ["Royalty Rate (%)", 7.5],
            ["Annual Royalty Payment", 60.0],
            ["Upfront Purchase Price", 375.0],
          ],
        },
      ]),
      "rt155_07.xlsx",
    );
    const rep07 = runPharmaRoyaltyRnpvAudit({ xlsxModel: wb07 });
    expect(rep07.metrics.netProductSales).toBeCloseTo(800_000_000, -3);
    expect(rep07.metrics.annualRoyaltyPayment).toBeCloseTo(60_000_000, -3);

    // RT155-08: 'Min Phase I PoS (%)' ignored via anti-guard
    const wb08 = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Pharma_Royalty_Summary",
          rows: [
            ["Helix Oncology ($M)", "Q3 2026"],
            ["Min Phase I PoS (%)", 20.0],
            ["Phase I PoS (%)", 60.0],
            ["Phase II PoS (%)", 50.0],
            ["Cumulative PoS (%)", 30.0],
          ],
        },
      ]),
      "rt155_08.xlsx",
    );
    const rep08 = runPharmaRoyaltyRnpvAudit({ xlsxModel: wb08 });
    expect(rep08.metrics.phase1PosPct).toBeCloseTo(60.0, 2);
    expect(rep08.overallStatus).toBe("PASS");

    // RT155-11: Gold Streaming royalty workbook rejected as INCOMPLETE
    const wb11 = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Royalty_Summary",
          rows: [
            ["Barrick Gold Streaming ($M)", "Q3 2026"],
            ["Net Product Sales ($M)", 500.0],
            ["Royalty Rate (%)", 5.0],
            ["Annual Royalty Payment ($M)", 25.0],
          ],
        },
      ]),
      "rt155_11.xlsx",
    );
    expect(runPharmaRoyaltyRnpvAudit({ xlsxModel: wb11 }).overallStatus).toBe("INCOMPLETE");
  });

  test("RT155-09, RT155-10 & RT155-13: TEXTSPLIT range pad_with, ISDATE(COM.MICROSOFT.LET(_xlpm.d, ..., d+30)), and SORTBY key-error sorting", () => {
    const ctx = {
      currentSheet: "S",
      getCellValue: (sh: string, col: number, row: number) => {
        if (sh.toUpperCase() !== "S") return { status: "OK" as const, value: null };
        if (col === 1 && row === 1) return { status: "OK" as const, value: "PAD" };
        if (col === 1 && row === 2) return { status: "OK" as const, value: "PAD2" };
        if (col === 3 && row === 1) return { status: "OK" as const, value: 100 };
        if (col === 3 && row === 2) return { status: "OK" as const, value: 200 };
        if (col === 3 && row === 3) return { status: "OK" as const, value: 300 };
        if (col === 5 && row === 1) return { status: "ERROR" as const, errorCode: "#DIV/0!" };
        if (col === 5 && row === 2) return { status: "OK" as const, value: 20 };
        if (col === 5 && row === 3) return { status: "OK" as const, value: 10 };
        return { status: "OK" as const, value: null };
      },
    };
    // RT155-09
    expect(evaluateFormula('=INDEX(COM.MICROSOFT.TEXTSPLIT("a,b;c",",",";",FALSE,0,S!A1:A1),2,2)', ctx)).toEqual({ status: "OK", value: "PAD" });
    expect(evaluateFormula('=COM.MICROSOFT.TEXTSPLIT("a,b;c",",",";",FALSE,0,S!A1:A2)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    // RT155-10
    expect(evaluateFormula("=ISDATE(COM.MICROSOFT.LET(_xlpm.d,DATE(2026,1,1),d))", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=ISDATE(COM.MICROSOFT.LET(d,DATE(2026,1,1),d+30))", ctx)).toEqual({ status: "OK", value: true });
    // RT155-13: key error sorts last -> row 3 (key 10 -> 300), row 2 (key 20 -> 200), row 1 (#DIV/0! -> 100)
    expect(evaluateFormula("=INDEX(COM.MICROSOFT.SORTBY(S!C1:C3,S!E1:E3,1),1,1)", ctx)).toEqual({ status: "OK", value: 300 });
    expect(evaluateFormula("=INDEX(COM.MICROSOFT.SORTBY(S!C1:C3,S!E1:E3,1),3,1)", ctx)).toEqual({ status: "OK", value: 100 });
  });

  test("RT155-14: CLI accepts shorthand '8y'/'24m', aligned upper bounds (<=10x), and suppresses floor NOTE on upper-bound errors", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-rt155-cli-"));
    try {
      const p = join(dir, "r.xlsx");
      writeFileSync(
        p,
        buildCleanXlsxBytes([
          {
            name: "Pharma_Royalty_Summary",
            rows: [
              ["Helix Oncology ($M)", "Q3 2026"],
              ["Net Product Sales ($M)", 800.0],
              ["Royalty Rate (%)", 7.5],
              ["Annual Royalty Payment ($M)", 60.0],
              ["Upfront Purchase Price ($M)", 375.0],
              ["Annual Royalty Debt Service ($M)", 6.0],
              ["Pipeline rNPV ($M)", 3750.0],
              ["Remaining Patent Exclusivity (yrs)", 10.0],
              ["Biotech Cash Runway (months)", 30.0],
            ],
          },
        ]),
      );
      const rcOk = await runCli(["royalty", p, "--min-rdscr", "8", "--min-rnpv-coverage", "8", "--min-loe-years", "8y", "--min-runway-months", "24m", "--json"]);
      expect(rcOk).toBe(0);

      const errLines: string[] = [];
      const origErr = console.error;
      console.error = (...a: unknown[]) => errLines.push(a.join(" "));
      try {
        const rcHigh = await runCli(["royalty", p, "--min-royalty-yield", "50"]);
        expect(rcHigh).toBe(1);
        expect(errLines.some((l) => l.includes("NOTE:"))).toBe(false);
        errLines.length = 0;
        const rcLow = await runCli(["royalty", p, "--min-royalty-yield", "4"]);
        expect(rcLow).toBe(1);
        expect(errLines.some((l) => l.includes("NOTE:"))).toBe(true);
      } finally {
        console.error = origErr;
      }
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
