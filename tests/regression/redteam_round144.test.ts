import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  parseFinancialNumber,
  renderInsuranceAlmMarkdown,
  runInsuranceAlmAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportInsuranceAlmAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("Round 144 Permanent Red-Team Regression Suite (RT144-01 .. RT144-12) — Insurance ALM Super-Engine #32 & 1,670 Canonical Functions", () => {
  test("RT144-01 + RT144-03: Non-positive assets/liabilities/RBC/SCR/CFT denominators FAIL explicitly; post-shock solvency runs even when starting surplus <= 0", async () => {
    const wbBadDenom = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "ALM_BadDenom",
          rows: [
            ["Insurer ALM ($ in millions)"],
            ["Invested Assets", 10000],
            ["Policyholder Liabilities", 0],
            ["Statutory Surplus", 10000],
            ["Asset-to-Liability Ratio (%)", 120],
            ["Asset Modified Duration", -3],
            ["Liability Modified Duration", -2],
            ["Authorized Control Level RBC", 0],
            ["NAIC RBC Ratio (%)", 450],
            ["Solvency Capital Requirement", -50],
            ["Solvency II SCR Ratio (%)", 300],
            ["12M Net Cash Outflows", 0],
            ["CFT Liquidity Coverage Ratio (%)", 200],
          ],
        },
      ]),
      "bad_denom.xlsx",
    );
    const rep = runInsuranceAlmAudit({ xlsxModel: wbBadDenom });
    expect(rep.overallStatus).toBe("FAIL");
    const fails = new Set(rep.checks.filter((c) => c.status === "FAIL").map((c) => c.id));
    expect(fails.has("ALM-LIAB-NONPOS")).toBe(true);
    expect(fails.has("ALM-ASSET-DUR-NEG")).toBe(true);
    expect(fails.has("ALM-LIAB-DUR-NEG")).toBe(true);
    expect(fails.has("ALM-RBC-DENOM-NONPOS")).toBe(true);
    expect(fails.has("ALM-SCR-DENOM-NONPOS")).toBe(true);
    expect(fails.has("ALM-CFT-DENOM-NONPOS")).toBe(true);

    // RT144-03: Already-insolvent insurer (surplus = -500) MUST still emit FAIL post-shock solvency checks!
    const wbInsolv = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "ALM_Insolv",
          rows: [
            ["Insolvent Insurer ($ in millions)"],
            ["Invested Assets", 9500],
            ["Policyholder Liabilities", 10000],
            ["Statutory Surplus", -500],
            ["Asset Modified Duration", 8.0],
            ["Liability Modified Duration", 9.0],
            ["Surplus Impact (+100 bps)", -350],
            ["Surplus Impact (-100 bps)", 350],
          ],
        },
      ]),
      "insolv.xlsx",
    );
    const repInsolv = runInsuranceAlmAudit({ xlsxModel: wbInsolv });
    expect(repInsolv.checks.some((c) => c.id === "ALM-SHOCK-UP100-SOLVENCY" && c.status === "FAIL")).toBe(true);
    expect(repInsolv.checks.some((c) => c.id === "ALM-SHOCK-DN100-SOLVENCY" && c.status === "FAIL")).toBe(true);
  });

  test("RT144-02 + RT144-05 + RT144-11: Per-row KRD DV01 & Total KRD Gap/DV01 footings checked; multi-table KRD has zero false dupes/dur-recon; KRD refs populated & backslash MD escaped", async () => {
    // RT144-02: Tampered KRD Net DV01 & Total KRD Gap MUST FAIL!
    const wbKrdTamper = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "KRD_Tamper",
          rows: [
            ["Key Rate Duration Profile ($ in millions)"],
            ["Tenor Bucket", "Asset KRD", "Liability KRD", "KRD Gap", "Asset DV01", "Liability DV01", "Net DV01"],
            ["2Y", 3.4, 3.5, -0.1, 3.91, 4.0, 999.0], // Broken row Net DV01!
            ["10Y", 5.0, 5.7, -0.7, 5.75, 5.2, 0.55],
            ["Total", 8.4, 9.2, 99.0, 9.66, 9.2, -777.0], // Broken Total Gap & Total Net DV01!
          ],
        },
      ]),
      "krd_tamper.xlsx",
    );
    const repT = runInsuranceAlmAudit({ xlsxModel: wbKrdTamper });
    expect(repT.overallStatus).toBe("FAIL");
    const fails = new Set(repT.checks.filter((c) => c.status === "FAIL").map((c) => c.id));
    expect(fails.has("ALM-KRD-ROW-DV01-1")).toBe(true);
    expect(fails.has("ALM-KRD-FOOT-GAP")).toBe(true);
    expect(fails.has("ALM-KRD-FOOT-NET-DV01")).toBe(true);
    // RT144-11: ALM-KRD-BUCKET-GATE must carry clickable cell refs!
    expect((repT.checks.find((c) => c.id === "ALM-KRD-BUCKET-GATE")?.refs.length ?? 0)).toBeGreaterThan(0);

    // RT144-05: Two valid KRD tables on the SAME sheet + mixed Total rows -> zero false ALM-KRD-DUPES & zero false ALM-KRD-TO-ASSET-DUR!
    const wbTwoKrd = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "KRD_Profile",
          rows: [
            ["Asset Modified Duration", 8.4],
            ["Liability Modified Duration", 9.2],
            [],
            ["Tenor Bucket", "Asset KRD", "Liability KRD", "KRD Gap"],
            ["2Y", 3.4, 3.5, -0.1],
            ["10Y", 5.0, 5.7, -0.7],
            ["Total", 8.4, 9.2, -0.8],
            [],
            [],
            ["Tenor Bucket", "Asset KRD", "Liability KRD", "KRD Gap"],
            ["2Y", 2.0, 2.1, -0.1],
            ["10Y", 3.0, 3.2, -0.2],
          ],
        },
      ]),
      "two_krd.xlsx",
    );
    const repTwo = runInsuranceAlmAudit({ xlsxModel: wbTwoKrd });
    expect(repTwo.checks.some((c) => c.id === "ALM-KRD-DUPES")).toBe(false);
    expect(repTwo.checks.some((c) => c.id === "ALM-KRD-TO-ASSET-DUR")).toBe(false);
    expect(repTwo.overallStatus).toBe("PASS");

    // RT144-11: Trailing backslash escaped before pipe in Markdown!
    const md = renderInsuranceAlmMarkdown(repTwo, { clientName: "Acme\\" });
    expect(md).not.toContain("\\\\|");
  });

  test("RT144-04 + RT144-06 + RT144-08 + RT144-09 + RT144-10 + RT144-12: PDF Maturity KRD & narrativeClaims, exporter KRD cache exactness & E/F DV01 totals, weighted gap enforcement, asymmetric convexity warning, ($) unscaled & 'yrs' text & CLI '1.5y'", async () => {
    // RT144-04: PDF with "Maturity" header + DV01 + Total row AND narrativeClaims-only PDF!
    const mkBox = (x: number, y: number, w: number, h: number) => ({ page: 1, x, y, w, h, pageWidth: 612, pageHeight: 792 });
    const mkCell = (r: number, c: number, raw: string, scale = 1_000_000n) => ({
      id: `c-${r}-${c}`,
      page: 1,
      rowIndex: r,
      colIndex: c,
      rowLabel: "",
      colHeader: "",
      rawText: raw,
      parsed: parseFinancialNumber(raw, { bannerScale: scale })!,
      bbox: mkBox(100 + c * 50, 100 + r * 14, 45, 12),
      appliedScale: scale,
      scaleSource: scale > 1n ? ("banner" as const) : ("none" as const),
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      extractionConfidence: "EXACT" as const,
    });
    const pdfKrd: PdfExtractionResult = {
      fileName: "pdf_krd.pdf",
      sha256Hex: "3".repeat(64),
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
          title: "KRD Schedule ($ in millions)",
          bannerScale: 1_000_000n,
          bannerText: "$ in millions",
          headers: ["Maturity", "Asset KRD", "Liability KRD", "KRD Gap", "Asset DV01", "Liability DV01", "Net DV01"],
          rows: [
            {
              rowIndex: 0,
              label: "5Y",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [mkCell(0, 0, "3.0"), mkCell(0, 1, "3.2"), mkCell(0, 2, "-0.2"), mkCell(0, 3, "3.0"), mkCell(0, 4, "3.2"), mkCell(0, 5, "999.0")],
            },
            {
              rowIndex: 1,
              label: "10Y",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [mkCell(1, 0, "5.0"), mkCell(1, 1, "5.5"), mkCell(1, 2, "-0.5"), mkCell(1, 3, "5.0"), mkCell(1, 4, "5.5"), mkCell(1, 5, "-0.5")],
            },
            {
              rowIndex: 2,
              label: "Total",
              isSubtotal: false,
              isTotal: true,
              underlineKind: "double",
              cells: [mkCell(2, 0, "99.0"), mkCell(2, 1, "8.7"), mkCell(2, 2, "-0.7"), mkCell(2, 3, "8.0"), mkCell(2, 4, "8.7"), mkCell(2, 5, "998.5")],
            },
          ],
        },
      ],
    };
    const repPdfKrd = runInsuranceAlmAudit({ pdfModel: pdfKrd });
    expect(repPdfKrd.krdBuckets[0]?.assetKrd).toBeCloseTo(3.0, 3);
    expect(repPdfKrd.krdBuckets[0]?.liabilityKrd).toBeCloseTo(3.2, 3);
    expect(repPdfKrd.checks.some((c) => c.id === "ALM-KRD-ROW-DV01-1" && c.status === "FAIL")).toBe(true);
    expect(repPdfKrd.checks.some((c) => c.id === "ALM-KRD-FOOT-ASSET" && c.status === "FAIL")).toBe(true);

    // Narrative-only PDF
    const pdfNarr: PdfExtractionResult = {
      fileName: "narr.pdf",
      sha256Hex: "4".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [],
      allNumericCells: [],
      warnings: [],
      narrativeClaims: [
        { id: "n1", page: 1, label: "Asset Modified Duration", contextSnippet: "", rawText: "8.40", parsed: parseFinancialNumber("8.40")!, bbox: mkBox(10, 10, 50, 12) },
        { id: "n2", page: 1, label: "Liability Modified Duration", contextSnippet: "", rawText: "9.20", parsed: parseFinancialNumber("9.20")!, bbox: mkBox(10, 24, 50, 12) },
        { id: "n3", page: 1, label: "NAIC RBC Ratio", contextSnippet: "", rawText: "412.5%", parsed: parseFinancialNumber("412.5%")!, bbox: mkBox(10, 38, 50, 12) },
      ],
    };
    const repNarr = runInsuranceAlmAudit({ pdfModel: pdfNarr });
    expect(repNarr.overallStatus).toBe("PASS");
    expect(repNarr.metrics.naicRbcRatioPct).toBeCloseTo(412.5, 1);

    // RT144-08 + RT144-09 + RT144-10: Weighted label requires L/A weighting; asymmetric convexity warns; ($) unscaled & "8.40 yrs" work; unlabeled 0.15 spread not inflated to 1500 bps!
    const wbStrict = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Insurance_ALM_Strict",
          rows: [
            ["Insurer ALM ($ in millions)"],
            ["Invested Assets", 15000],
            ["Policyholder Liabilities", 10000],
            ["Statutory Surplus", 5000],
            ["Asset Modified Duration", "8.00 yrs"],
            ["Liability Modified Duration", "9.00y"],
            ["Surplus-Weighted Duration Gap", -1.0], // Missing L/A weighting! True weighted = +2.00y -> FAIL!
            ["Asset DV01 ($)", 12000000], // Unscaled ($) = $12M (matches 15B * 8 / 10000 = $12M exact!)
            ["Asset Convexity", 120], // Asymmetric (no Liability Convexity!)
            ["Surplus Impact (+100 bps)", -300.0], // Matches linear -300M, but asymmetric convexity -> WARNING!
            ["Portfolio Book Yield (%)", 5.0],
            ["Credited Interest Rate (%)", 4.85],
            ["Net Investment Spread", 0.15], // Unlabeled 0.15 MUST NOT inflate to 1500 bps!
          ],
        },
      ]),
      "strict.xlsx",
    );
    const repS = runInsuranceAlmAudit({ xlsxModel: wbStrict });
    expect(repS.metrics.assetDurationYrs).toBeCloseTo(8.0, 3);
    expect(repS.metrics.liabilityDurationYrs).toBeCloseTo(9.0, 3);
    expect(repS.checks.find((c) => c.id === "ALM-DUR-GAP-PROOF")?.status).toBe("FAIL");
    expect(repS.checks.find((c) => c.id === "ALM-ASSET-DV01")?.status).toBe("PASS");
    expect(repS.checks.find((c) => c.id === "ALM-SHOCK-UP100")?.status).toBe("WARNING");
    expect(repS.metrics.netInvestmentSpreadBps).toBeCloseTo(0.15, 2);

    // RT144-06: Exporter KRD Total row cached values match live SUM exactly & populate E/F DV01 totals!
    const expBytes = exportInsuranceAlmAuditXlsx({
      ...repPdfKrd,
      krdBuckets: [
        { tenor: "2Y", row: 2, assetKrd: 1.1234, liabilityKrd: 1.0, assetDv01: 1.265e6, liabilityDv01: 1.0e6, netDv01: 0.265e6 },
        { tenor: "5Y", row: 3, assetKrd: 1.1234, liabilityKrd: undefined, assetDv01: 1.265e6, liabilityDv01: 1.0e6, netDv01: 0.265e6 },
        { tenor: "10Y", row: 4, assetKrd: 1.1234, liabilityKrd: 1.0, assetDv01: 1.265e6, liabilityDv01: 1.0e6, netDv01: 0.265e6 },
      ],
    });
    const expWb = await parseXlsxBytes(expBytes, "krd_exp.xlsx");
    const krdSh = expWb.sheets[1]!;
    expect(krdSh.cells.get("B5")?.cachedValue).toBeCloseTo(Number(krdSh.cells.get("B5")?.evaluatedValue), 6);
    expect(krdSh.cells.get("D5")?.cachedValue).toBeCloseTo(Number(krdSh.cells.get("D5")?.evaluatedValue), 6);
    expect(krdSh.cells.get("E5")?.evaluatedValue).toBeCloseTo(3.795e6, 0);
    expect(krdSh.cells.get("F5")?.evaluatedValue).toBeCloseTo(3.0e6, 0);

    // RT144-12: CLI accepts shorthand "1.5y" on --max-dur-gap-yrs!
    const dir = mkdtempSync(join(tmpdir(), "cf-rt144-"));
    try {
      const p = join(dir, "alm.xlsx");
      writeFileSync(p, buildCleanXlsxBytes([{ name: "ALM", rows: [["Asset Modified Duration", 8.0], ["Liability Modified Duration", 8.5]] }]));
      const cli = spawnSync("bun", ["run", "packages/cli/src/index.ts", "alm", p, "--max-dur-gap-yrs", "1.5y", "--max-krd-gap-yrs", "1.0y", "--json"], {
        cwd: process.cwd(),
        encoding: "utf-8",
      });
      expect(cli.status).toBe(0);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("RT144-07: has3dRef rejects binary-wrapped & call-wrapped 3D refs with #VALUE! across all 10 v15.4.0 *_ADD fns (direct & ARRAYFORMULA)", () => {
    const ctx: EvalContext = {
      currentSheet: "S1",
      getCellValue: () => ({ status: "OK", value: 1 }),
    };
    const cases = [
      "=BINOM.DIST.LT_ADD(S1:S2!A1+0,14,0.35)",
      "=ARRAYFORMULA(BINOM.DIST.LT_ADD(S1:S2!A1+0,14,0.35))",
      "=BINOM.DIST.LT_ADD((S1:S2!A1+1),14,0.35)",
      "=BINOM.DIST.LT_ADD(ABS(S1:S2!A1),14,0.35)",
      "=POISSON.DIST.LT_ADD(S1:S2!A1+0,3.8)",
      "=WEIBULL.DIST.LT_ADD(S1:S2!A1*1,2.4,5.5)",
      "=BETA.DIST.LT_ADD(S1:S2!A1/2,2.8,4.2)",
      "=T.DIST.LT_ADD(S1:S2!A1+0,14)",
      "=T.INV.LT_ADD(S1:S2!A1+0,14)",
      "=F.DIST.LT_ADD(S1:S2!A1+0,7,18)",
      "=HYPGEOM.DIST.LT_ADD(S1:S2!A1+0,8,14,32)",
      "=NEGBINOM.DIST.LT_ADD(S1:S2!A1+0,4,0.45)",
      "=CHISQ.INV.LT_ADD(0.92,S1:S2!A1+0)",
    ];
    for (const f of cases) {
      expect(evaluateFormula(f, ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    }
  });
});
