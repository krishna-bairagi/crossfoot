import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  parseFinancialNumber,
  runTaxEquityFlipAudit,
  type PdfExtractionResult,
  type PdfNumericCell,
} from "../../packages/core/src/index.ts";
import { buildCleanXlsxBytes, evaluateFormula, parseCsvWorkbook, parseXlsxBytes } from "../../packages/xlsx/src/index.ts";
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

describe("Red-Team Round 156 Regressions (Crossfoot v16.6.0 — Tax-Equity Partnership Flip & 1,790 Canonical Functions)", () => {
  test("RT156-01, RT156-02 & RT156-13: HLBV §704(b) deficit exceeding DRO cap FAILs, DRO > 100% never bypassed, negative HLBV dist warned", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Tax_Equity_Flip",
          rows: [
            ["Deficit Solar Flip ($M)", "Q4 2026"],
            ["Tax-Equity Contribution ($M)", 200.0],
            ["HLBV TE Beginning Capital Account ($M)", 0.0],
            ["HLBV TE Tax Loss ($M)", -250.0],
            ["HLBV TE Cash Distributions ($M)", -10.0],
            ["HLBV TE Ending Capital Account ($M)", -60.0],
            ["DRO Cap Amount ($M)", 40.0],
          ],
        },
      ]),
      "rt156_01.xlsx",
    );
    const rep = runTaxEquityFlipAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "TAXEQ-HLBV-DRO-BREACH")?.status).toBe("FAIL");
    expect(rep.warnings.some((w) => w.includes("negative outflow"))).toBe(true);

    // RT156-02: DRO = $250M on $200M TE (125%) MUST trigger TAXEQ-DRO-CAP-GATE FAIL
    const wbDro = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Tax_Equity_Flip",
          rows: [
            ["Excess DRO Flip ($M)", "Q4 2026"],
            ["Total Project CapEx ($M)", 500.0],
            ["Tax-Equity Contribution ($M)", 200.0],
            ["Sponsor Cash Equity ($M)", 150.0],
            ["Back-Leverage Term Debt ($M)", 150.0],
            ["DRO Cap Amount ($M)", 250.0],
          ],
        },
      ]),
      "rt156_02.xlsx",
    );
    const repDro = runTaxEquityFlipAudit({ xlsxModel: wbDro });
    expect(repDro.overallStatus).toBe("FAIL");
    expect(repDro.checks.find((c) => c.id === "TAXEQ-DRO-CAP-GATE")?.status).toBe("FAIL");
  });

  test("RT156-03, RT156-04, RT156-06, RT156-07 & RT156-08: Sponsor Equity Share proof, Eligible Basis > CapEx, Post-Flip from Sponsor-only, TE Pricing Gate & Currency-formatted $/Credit", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Tax_Equity_Flip",
          rows: [
            ["Audit Breach Flip ($M)", "Q4 2026"],
            ["Sponsor Post-Flip Tax Allocation (%)", 98.0], // implies 2% TE < 5% FAIL (RT156-06)
            ["Total Project CapEx ($M)", 500.0],
            ["Eligible ITC Basis ($M)", 650.0], // > CapEx FAIL (RT156-04)
            ["Effective ITC Rate (%)", 30.0],
            ["Total ITC Amount ($M)", 195.0],
            ["Tax-Equity Contribution ($M)", 500.0], // 2.56x > 2.25x FAIL (RT156-07)
            ["TE Contribution per $1 of ITC", { value: 9.99, styleIdx: 7 }], // currency formatted, caught by proof (RT156-08 + RT156-10)
            ["Sponsor Cash Equity ($M)", 50.0], // 10% actual vs 25% reported -> FAIL (RT156-03)
            ["Sponsor Equity Share (%)", 25.0],
          ],
        },
      ]),
      "rt156_03_08.xlsx",
    );
    const rep = runTaxEquityFlipAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "TAXEQ-POSTFLIP-SAFEHARBOR")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "TAXEQ-BASIS-EXCEEDS-CAPEX")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "TAXEQ-TE-CONTRIB-PROOF")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "TAXEQ-TE-PRICING-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "TAXEQ-SPONSOR-EQUITY-SHARE-PROOF")?.status).toBe("FAIL");
  });

  test("RT156-05, RT156-09, RT156-10 & RT156-18: CSV % & inline $M scaling, 250 MW title banner ($M), ITC Recapture exclusion & EUR PTC detail", async () => {
    const csv = [
      "SunMesa 250 MW Solar Tax-Equity Flip ($M),Q4 2026",
      "TE Pre-Flip Tax Allocation (%),99%",
      "Sponsor Pre-Flip Tax Allocation (%),1%",
      "Total Project CapEx,$500M",
      "Total Eligible Project Cost ($M),480",
      "ITC Recapture Reserve ($M),15",
      "Effective ITC Rate (%),40%",
      "Total ITC Amount,$192M",
      "MACRS Depreciable Basis,384",
      "Tax-Equity Contribution,$211.2M",
      "Sponsor Cash Equity,$138.8M",
      "Back-Leverage Term Debt,$150M",
    ].join("\n");
    const wbCsv = await parseCsvWorkbook(csv, "sunmesa_taxeq.csv");
    const repCsv = runTaxEquityFlipAudit({ xlsxModel: wbCsv });
    expect(repCsv.overallStatus).toBe("PASS");
    expect(repCsv.metrics.tePreFlipTaxPct).toBeCloseTo(99.0, 2);
    expect(repCsv.metrics.totalProjectCapex).toBeCloseTo(500_000_000, -3);
    expect(repCsv.metrics.eligibleItcBasis).toBeCloseTo(480_000_000, -3);
    expect(repCsv.metrics.totalItcAmount).toBeCloseTo(192_000_000, -3);

    // RT156-18: EUR currency in PTC detail (no hardcoded '$')
    const wbEur = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Tax_Equity_Flip",
          rows: [
            ["Iberia Wind Tax-Equity Flip (EUR in millions)", "Q4 2026"],
            ["TE Pre-Flip Tax Allocation (%)", 99.0],
            ["Sponsor Pre-Flip Tax Allocation (%)", 1.0],
            ["Annual Net Generation (MWh)", 500_000],
            ["PTC Credit Rate (EUR/MWh)", 25.0],
            ["Annual PTC Amount (€M)", 12.5],
          ],
        },
      ]),
      "rt156_18.xlsx",
    );
    const repEur = runTaxEquityFlipAudit({ xlsxModel: wbEur });
    const ptcCheck = repEur.checks.find((c) => c.id === "TAXEQ-PTC-PROOF");
    expect(ptcCheck?.status).toBe("PASS");
    expect(ptcCheck?.detail).toContain("€25.00/MWh");
    expect(ptcCheck?.detail).not.toContain("$25.00/MWh");
  });

  test("RT156-11, RT156-12 & RT156-14: Portfolio Total stop row, Capacity Factor exclusion, ITC/Sponsor headline proofs, PDF bps/% guards & Clean Energy non-flip rejection", async () => {
    const wb11 = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Tax_Equity_Flip",
          rows: [
            ["SunMesa Flip ($M)", "Q4 2026"],
            ["Total Project CapEx ($M)", 500.0],
            ["Total ITC Amount ($M)", 192.0],
            ["Tax-Equity Contribution ($M)", 211.2],
            ["Sponsor Cash Equity ($M)", 138.8],
            ["Back-Leverage Term Debt ($M)", 150.0],
          ],
        },
        {
          name: "Projects",
          rows: [
            ["Project Name", "Capacity Factor (%)", "Capacity (MW)", "Project CapEx ($M)", "ITC Amount ($M)", "TE Contribution ($M)", "Sponsor Equity ($M)", "Flip IRR (%)", "Flip Year"],
            ["Site A", 28.0, 250.0, 300.0, 115.2, 126.72, 83.28, 8.5, 6.5],
            ["Site B", 30.0, 160.0, 200.0, 76.8, 84.48, 55.52, 8.4, 6.6],
            ["Portfolio Total", "", 410.0, 500.0, 192.0, 211.2, 138.8, "", ""],
          ],
        },
      ]),
      "rt156_11.xlsx",
    );
    const rep11 = runTaxEquityFlipAudit({ xlsxModel: wb11 });
    expect(rep11.overallStatus).toBe("PASS");
    expect(rep11.projects.length).toBe(2);
    expect(rep11.projects[0]?.capacityMw).toBe(250);
    expect(rep11.checks.find((c) => c.id === "TAXEQ-SCHED-HEADLINE-ITC")?.status).toBe("PASS");
    expect(rep11.checks.find((c) => c.id === "TAXEQ-SCHED-HEADLINE-SPON")?.status).toBe("PASS");

    // RT156-12: PDF project table ignores % in money col and divides bps by 100 in Flip IRR
    const pdf12: PdfExtractionResult = {
      fileName: "rt156_12.pdf",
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
          title: "Tax-Equity Flip Portfolio",
          bannerScale: 1_000_000n,
          headers: ["Project Name", "Project CapEx ($M)", "ITC Amount ($M)", "Flip IRR (%)"],
          rows: [
            {
              rowIndex: 1,
              label: "Site A",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mkPdfCell(0, 1, "Site A", "Project CapEx ($M)", "300", 1_000_000n, "banner"),
                mkPdfCell(1, 1, "Site A", "ITC Amount ($M)", "40%", 1n, "none"),
                mkPdfCell(2, 1, "Site A", "Flip IRR (%)", "850 bps", 1n, "none"),
              ],
            },
          ],
        },
      ],
      narrativeClaims: [],
      allNumericCells: [],
      warnings: [],
    };
    const repPdf12 = runTaxEquityFlipAudit({ pdfModel: pdf12 });
    expect(repPdf12.projects[0]?.itcAmount).toBeUndefined();
    expect(repPdf12.projects[0]?.flipIrrPct).toBeCloseTo(8.5, 2);

    // RT156-14: Plain Clean Energy PPA workbook without tax-equity flip anchors -> INCOMPLETE
    const wbClean = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Solar_PPA_Model",
          rows: [
            ["Plain Solar PPA ($M)", "FY2026"],
            ["Total Project CapEx ($M)", 400.0],
            ["Annual Net Generation (MWh)", 500_000],
            ["PTC Credit Rate ($/MWh)", 27.5],
            ["Annual PTC Amount ($M)", 13.75],
          ],
        },
      ]),
      "rt156_14.xlsx",
    );
    expect(runTaxEquityFlipAudit({ xlsxModel: wbClean }).overallStatus).toBe("INCOMPLETE");
  });

  test("RT156-15, RT156-16, RT156-17 & RT156-19: SCAN non-scalar acc reset, GROUPBY(COM.MICROSOFT.PERCENTOF), COM.MICROSOFT.LAMBDA & CLI negative floor NOTE", async () => {
    const data: Record<string, string | number> = {
      "1,2": "Eng", "3,2": 1200, "4,2": 2,
      "1,3": "Sales", "3,3": 850, "4,3": 3,
      "1,4": "Eng", "3,4": 950, "4,4": 1,
      "1,5": "Ops", "3,5": 400, "4,5": 4,
    };
    const ctx = {
      currentSheet: "Data",
      getCellValue: (s: string, col: number, row: number) => {
        if (s.toLowerCase() === "data") {
          const v = data[`${col},${row}`];
          if (v !== undefined) return { status: "OK" as const, value: v };
        }
        return { status: "OK" as const, value: null };
      },
    };
    // RT156-15: SCAN resets acc to #CALC! after non-scalar result so next iteration catches ISERROR(a) -> 999
    const scanRes = evaluateFormula("=INDEX(COM.MICROSOFT.SCAN(0,Data!D2:D3,LAMBDA(a,v,IF(ISERROR(a),999,VSTACK(1,2)))),2,1)", ctx);
    expect(scanRes).toEqual({ status: "OK", value: 999 });
    // RT156-16: GROUPBY accepts COM.MICROSOFT.PERCENTOF eta-lambda
    const gbRes = evaluateFormula("=INDEX(COM.MICROSOFT.GROUPBY(Data!A2:A5,Data!C2:C5,COM.MICROSOFT.PERCENTOF,0,0),1,2)", ctx);
    expect(gbRes.status).toBe("OK");
    expect(Number(gbRes.value)).toBeCloseTo(2150 / 3400, 6);
    // RT156-17: COM.MICROSOFT.LAMBDA works with COM.MICROSOFT.ISOMITTED
    expect(evaluateFormula("=COM.MICROSOFT.LAMBDA(x,COM.MICROSOFT.ISOMITTED(x))()", ctx)).toEqual({ status: "OK", value: true });

    // RT156-19: CLI negative --min-flip-irr emits floor NOTE and warnings are not truncated at 200 chars
    const dir = mkdtempSync(join(tmpdir(), "cf-rt156-cli-"));
    try {
      const p = join(dir, "saas.csv");
      writeFileSync(p, "Acme SaaS,FY2026\nARR,200\n");
      const errLines: string[] = [];
      const origErr = console.error;
      console.error = (...a: unknown[]) => errLines.push(a.join(" "));
      try {
        expect(await runCli(["taxeq", p, "--min-flip-irr", "-5"])).toBe(1);
        expect(errLines.some((l) => l.includes("NOTE:") && l.includes("5.0%"))).toBe(true);
        errLines.length = 0;
        await runCli(["taxeq", p]);
        expect(errLines.some((l) => l.includes("Back-Leverage DSCR metrics)."))).toBe(true);
      } finally {
        console.error = origErr;
      }
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
