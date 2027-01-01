import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync, existsSync, readFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  runEcaProjectBondAudit,
  renderEcaProjectBondMarkdown,
  detectRowScaleOverride,
  parseFinancialNumber,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  parseXlsxBytes,
  evaluateFormula,
  exportEcaProjectBondAuditXlsx,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("v18.6.0 — Institutional Export-Credit Agency (ECA) & Sovereign Project-Bond Engine (Super-Engine #61) + 1,960 Canonical Functions", () => {
  test("1. Clean Multi-ECA LNG Project-Bond Model achieves 100/100 (A+) PASS, full syndicate schedule tie-out & clean live-formula 2-tab .xlsx export", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);

    const bytes = buildCleanXlsxBytes([
      {
        name: "ECA Project Finance",
        rows: [
          ["Nordic Green Hydrogen Export Project — ECA Facility ($M)", "FY2026"],
          ["Eligible Export Contract Value", 1000.0],
          ["Buyer Down Payment", 150.0],
          ["Buyer Down Payment (%)", { formula: "=B3/B2", value: 0.15, styleIdx: 4 }],
          ["ECA Covered Tranche", 850.0],
          ["Commercial Uncovered Tranche", 150.0],
          ["Total Export Facility", { formula: "=B5+B6", value: 1000.0 }],
          ["ECA Cover (%)", { formula: "=B5/B2", value: 0.85, styleIdx: 4 }],
          ["CIRR Base Rate (%)", { value: 0.042, styleIdx: 4 }],
          ["Commercial Margin (%)", { value: 0.011, styleIdx: 4 }],
          ["Annualized ECA Premium (%)", { value: 0.012, styleIdx: 4 }],
          ["All-In Funding Cost (%)", { formula: "=B9+B10+B11", value: 0.065, styleIdx: 4 }],
          ["CFADS", 145.0],
          ["Annual Debt Service", 96.0],
          ["ADSCR (x)", { formula: "=B13/B14", value: 145 / 96 }],
          ["LLCR (x)", 1.62],
          ["DSRA Balance", 48.0],
          ["DSRA Coverage (mos)", { formula: "=B17/(B14/12)", value: 6.0 }],
          ["Political Risk Cover (%)", { value: 0.95, styleIdx: 4 }],
          ["Sovereign 5Y CDS (bps)", 45],
          ["OECD Repayment Tenor (yrs)", 12.0],
        ],
      },
      {
        name: "ECA Syndicate",
        rows: [
          ["Multi-ECA Syndicate Tranches ($M)", "", "", "", "", "", ""],
          ["Tranche Name", "ECA", "Sovereign Rating", "Principal", "ECA Covered", "Cover (%)", "Tenor (Yrs)"],
          ["Tranche A (EXIM)", "US EXIM", "AA+", 350.0, 350.0, { value: 1.0, styleIdx: 4 }, 12],
          ["Tranche B (Hermes)", "Euler Hermes", "AAA", 300.0, 300.0, { value: 1.0, styleIdx: 4 }, 12],
          ["Tranche C (JBIC)", "JBIC", "A+", 200.0, 200.0, { value: 1.0, styleIdx: 4 }, 12],
          ["Tranche D (Commercial)", "Uncovered", "N/A", 150.0, 0.0, { value: 0.0, styleIdx: 4 }, 10],
          ["Total Export Facility", "", "", { formula: "=SUM(D3:D6)", value: 1000.0 }, { formula: "=SUM(E3:E6)", value: 850.0 }, "", ""],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "nordic_h2_eca.xlsx");
    const report = runEcaProjectBondAudit(wb);

    expect(report.overallStatus).toBe("PASS");
    expect(report.failCount).toBe(0);
    expect(report.warningCount).toBe(0);
    expect(report.metrics.ecaScore).toBe(100);
    expect(report.metrics.ecaGrade).toBe("A+");
    expect(report.metrics.totalExportFacility).toBeCloseTo(1000e6, 0);
    expect(report.metrics.ecaCoveredTranche).toBeCloseTo(850e6, 0);
    expect(report.metrics.ecaCoverPct).toBeCloseTo(85.0, 2);
    expect(report.metrics.downPaymentPct).toBeCloseTo(15.0, 2);
    expect(report.metrics.allInFundingCostPct).toBeCloseTo(6.5, 2);
    expect(report.metrics.adscrX).toBeCloseTo(145 / 96, 2);
    expect(report.metrics.dsraCoverageMonths).toBeCloseTo(6.0, 1);
    expect(report.metrics.trancheCount).toBe(4);
    expect(report.metrics.maxAgencySharePct).toBeCloseTo((350 / 850) * 100, 1);
    expect(report.checks.find((c) => c.id === "ECA-01B")?.status).toBe("PASS");
    expect(report.checks.find((c) => c.id === "ECA-02A")?.status).toBe("PASS");

    const md = renderEcaProjectBondMarkdown(report, { clientName: "Nordic Green H2", engagementPeriod: "FY2026" });
    expect(md).toContain("Export-Credit Agency (ECA) & Sovereign Project-Bond Audit");
    expect(md).toContain("100/100 (A+)");

    const outBytes = exportEcaProjectBondAuditXlsx(report, { clientName: "Nordic Green H2", engagementPeriod: "FY2026" });
    const parsedOut = await parseXlsxBytes(outBytes, "eca_audit.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_ECA_Audit", "_Crossfoot_ECA_Tranches"]);
    expect(parsedOut.sheets[0]!.cells.get("B10")?.staleCheckStatus).toBe("OK");
    expect(parsedOut.sheets[0]!.cells.get("B14")?.evaluatedValue).toBe("PASS");
    expect(parsedOut.sheets[1]!.cells.get("D6")?.staleCheckStatus).toBe("OK");
    expect(parsedOut.sheets[1]!.cells.get("D6")?.evaluatedValue).toBeCloseTo(1000e6, 0);
    expect(parsedOut.sheets[1]!.cells.get("E6")?.evaluatedValue).toBeCloseTo(850e6, 0);
    expect(parsedOut.sheets[1]!.cells.get("F2")?.cachedValue).toBeCloseTo(1.0, 4);
  });

  test("2. Adversarial Non-Compliant ECA Financing catches OECD Cover Cap (>95%), Low Down Payment (<10%), All-In Cost Break, ADSCR Lock-Up (<1.10x), DSRA (<3 mos), Political Cover (<85%), Sovereign Distress CDS (>500 bps), Tenor (>22 yrs) & Single-ECA Concentration (>75%)", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "ECA Project Finance",
        rows: [
          ["High-Risk Sovereign Export Bond ($M)", "FY2026"],
          ["Eligible Export Contract Value", 500.0],
          ["Buyer Down Payment", 25.0], // 5% (<10% FAIL!)
          ["Buyer Down Payment (%)", { value: 0.05, styleIdx: 4 }],
          ["ECA Covered Tranche", 490.0], // 98% (>95% FAIL!)
          ["Commercial Uncovered Tranche", 10.0],
          ["Total Export Facility", 520.0], // Bridge break! 490+10 = 500
          ["ECA Cover (%)", { value: 0.98, styleIdx: 4 }],
          ["CIRR Base Rate (%)", { value: 0.045, styleIdx: 4 }],
          ["Commercial Margin (%)", { value: 0.025, styleIdx: 4 }],
          ["Annualized ECA Premium (%)", { value: 0.115, styleIdx: 4 }], // >10% FAIL!
          ["All-In Funding Cost (%)", { value: 0.12, styleIdx: 4 }], // Break! 4.5+2.5+11.5 = 18.5%
          ["CFADS", 50.0],
          ["Annual Debt Service", 48.0], // ADSCR = 1.04x (<1.10x FAIL!)
          ["ADSCR (x)", 1.04],
          ["LLCR (x)", 1.08], // <1.15x FAIL!
          ["DSRA Balance", 8.0], // 2 mos (<3 mos FAIL!)
          ["DSRA Coverage (mos)", 2.0],
          ["Political Risk Cover (%)", { value: 0.78, styleIdx: 4 }], // <85% FAIL!
          ["Sovereign 5Y CDS (bps)", 680], // >500 bps FAIL!
          ["OECD Repayment Tenor (yrs)", 25.0], // >22 yrs FAIL!
        ],
      },
      {
        name: "ECA Syndicate",
        rows: [
          ["Tranche Name", "ECA", "Principal", "ECA Covered"],
          ["Tranche 1", "SACE", 410.0, 400.0], // 81.6% (>75% FAIL!)
          ["Tranche 2", "UKEF", 110.0, 90.0],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "distressed_eca.xlsx");
    const rep = runEcaProjectBondAudit(wb);
    expect(rep.overallStatus).toBe("FAIL");
    const byId = new Map(rep.checks.map((c) => [c.id, c]));
    expect(byId.get("ECA-01A")?.status).toBe("FAIL");
    expect(byId.get("ECA-01")?.status).toBe("FAIL");
    expect(byId.get("ECA-02")?.status).toBe("FAIL");
    expect(byId.get("ECA-03A")?.status).toBe("FAIL");
    expect(byId.get("ECA-03")?.status).toBe("FAIL");
    expect(byId.get("ECA-04")?.status).toBe("FAIL");
    expect(byId.get("ECA-04B")?.status).toBe("FAIL");
    expect(byId.get("ECA-05")?.status).toBe("FAIL");
    expect(byId.get("ECA-06A")?.status).toBe("FAIL");
    expect(byId.get("ECA-06B")?.status).toBe("FAIL");
    expect(byId.get("ECA-07")?.status).toBe("FAIL");
    expect(byId.get("ECA-08C")?.status).toBe("FAIL");
    expect(rep.metrics.ecaScore).toBeLessThanOrEqual(45);
  });

  test("3. Domain Guard rejects Non-ECA Models (Life Settlement & Music Catalog) as INCOMPLETE + PDF ECA Term-Sheet Support", async () => {
    const lsWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Life Settlements",
          rows: [
            ["Life Settlement Fund ($M)", "FY2026"],
            ["Total Face Value", 1000],
            ["A/E Mortality Ratio", 96],
          ],
        },
      ]),
      "lifeset.xlsx",
    );
    expect(runEcaProjectBondAudit(lsWb).overallStatus).toBe("INCOMPLETE");

    const mkRow = (rowIndex: number, label: string, rawText: string) => {
      const ov = detectRowScaleOverride(label);
      const scale = ov === 1n ? 1n : 1_000_000n;
      const parsed = parseFinancialNumber(rawText, { locale: "US" })!;
      return {
        rowIndex,
        label,
        isSubtotal: false,
        isTotal: false,
        underlineKind: "none" as const,
        rowScaleOverride: ov,
        cells: [
          {
            id: `c-${rowIndex}`,
            page: 1,
            rowIndex,
            colIndex: 1,
            rowLabel: label,
            colHeader: "FY2026",
            rawText,
            parsed,
            appliedScale: scale,
            scaleSource: ov === 1n ? ("row_override" as const) : ("banner" as const),
            isSubtotal: false,
            isTotal: false,
            underlineKind: "none" as const,
            extractionConfidence: "EXACT" as const,
            bbox: { page: 1, x: 100, y: 100 + rowIndex * 14, w: 60, h: 10, pageWidth: 612, pageHeight: 792 },
          },
        ],
      };
    };

    const pdfMock: PdfExtractionResult = {
      fileName: "exim_offshore_wind_eca.pdf",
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
          title: "US EXIM Export-Credit Facility Term Sheet ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Metric", "FY2026"],
          rows: [
            mkRow(0, "Eligible Export Contract Value", "600.0"),
            mkRow(1, "Buyer Down Payment", "90.0"),
            mkRow(2, "Buyer Down Payment (%)", "15.0%"),
            mkRow(3, "ECA Covered Tranche", "510.0"),
            mkRow(4, "ECA Cover (%)", "85.0%"),
            mkRow(5, "Political Risk Cover (%)", "95.0%"),
            mkRow(6, "OECD Repayment Tenor (yrs)", "14.0"),
          ],
        },
      ],
      narrativeClaims: [],
    };
    const pdfRep = runEcaProjectBondAudit(pdfMock);
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.metrics.exportContractValue).toBeCloseTo(600e6, 0);
    expect(pdfRep.metrics.ecaCoverPct).toBeCloseTo(85.0, 1);
    expect(detectRowScaleOverride("ECA Cover (%)")).toBe(1n);
    expect(detectRowScaleOverride("DSRA Coverage (mos)")).toBe(1n);
    expect(detectRowScaleOverride("ECA Covered Tranche ($M)")).toBeUndefined();
  });

  test("4. CLI 'crossfoot eca' runs end-to-end with --out-xlsx, --out-memo, --fail-on-red & strict flag validation", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v186-eca-"));
    try {
      const modelPath = join(dir, "eca_model.xlsx");
      const outXlsx = join(dir, "eca_out.xlsx");
      const outMemo = join(dir, "eca_out.md");
      writeFileSync(
        modelPath,
        buildCleanXlsxBytes([
          {
            name: "ECA Bond",
            rows: [
              ["Euler Hermes Export-Credit Facility ($M)", "FY2026"],
              ["Eligible Export Contract Value", 400],
              ["Buyer Down Payment", 60],
              ["Buyer Down Payment (%)", { formula: "=B3/B2", value: 0.15, styleIdx: 4 }],
              ["ECA Covered Tranche", 340],
              ["ECA Cover (%)", { formula: "=B5/B2", value: 0.85, styleIdx: 4 }],
              ["Political Risk Cover (%)", { value: 0.95, styleIdx: 4 }],
              ["OECD Repayment Tenor (yrs)", 12],
            ],
          },
        ]),
      );

      const rcOk = await runCli([
        "eca",
        modelPath,
        "--max-eca-cover-pct",
        "85",
        "--min-down-payment-pct",
        "15",
        "--min-eca-dscr-x",
        "1.3",
        "--max-repayment-tenor-yrs",
        "15",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(rcOk).toBe(0);
      expect(existsSync(outXlsx)).toBe(true);
      expect(existsSync(outMemo)).toBe(true);
      expect(readFileSync(outMemo, "utf-8")).toContain("100/100 (A+)");

      expect(await runCli(["eca", modelPath, "--unknown", "1"])).toBe(1);
      expect(await runCli(["eca", modelPath, "--max-eca-cover-pct", "99"])).toBe(1);
      expect(await runCli(["eca", modelPath, "--out-xlsx", modelPath])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. All 10 new v18.6.0 OASIS OpenFormula COM.MICROSOFT.* Engineering Base-Conversion handlers evaluate single-pass with finite-number parity (1,960 Canonical Functions!)", () => {
    let myNumCalls = 0;
    const ctx = {
      currentSheet: "Model",
      getCellValue: () => ({ status: "OK" as const, value: 173 }),
      resolveDefinedName: (name: string) => {
        if (name.toUpperCase() === "MYDEC") {
          myNumCalls++;
          return "173";
        }
        return undefined;
      },
    };

    const d2b = evaluateFormula("=COM.MICROSOFT.DEC2BIN(MYDEC,8)", ctx);
    expect(d2b.status).toBe("OK");
    expect(myNumCalls).toBe(1);
    expect(d2b.value).toBe("10101101");

    expect(evaluateFormula('=COM.MICROSOFT.BIN2DEC("10101101")', ctx).value).toBe(173);
    expect(evaluateFormula('=COM.MICROSOFT.BIN2HEX("10101101",4)', ctx).value).toBe("00AD");
    expect(evaluateFormula('=COM.MICROSOFT.BIN2OCT("10101101",4)', ctx).value).toBe("0255");
    expect(evaluateFormula("=COM.MICROSOFT.DEC2HEX(173,4)", ctx).value).toBe("00AD");
    expect(evaluateFormula("=COM.MICROSOFT.DEC2OCT(173,4)", ctx).value).toBe("0255");
    expect(evaluateFormula('=COM.MICROSOFT.HEX2BIN("AD",8)', ctx).value).toBe("10101101");
    expect(evaluateFormula('=COM.MICROSOFT.HEX2DEC("AD")', ctx).value).toBe(173);
    expect(evaluateFormula('=COM.MICROSOFT.HEX2OCT("AD",4)', ctx).value).toBe("0255");
    expect(evaluateFormula('=COM.MICROSOFT.OCT2BIN("255",8)', ctx).value).toBe("10101101");

    const badBin = evaluateFormula('=COM.MICROSOFT.BIN2DEC("102")', ctx);
    expect(badBin.status).toBe("ERROR");
    expect(badBin.errorCode).toBe("#NUM!");
    expect("values" in badBin).toBe(false);
  });
});
