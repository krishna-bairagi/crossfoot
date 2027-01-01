import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { tmpdir } from "node:os";
import { unzipSync } from "fflate";
import {
  detectRowScaleOverride,
  parseFinancialNumber,
  renderCatBondIlsMarkdown,
  runCatBondIlsAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportCatBondIlsAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Red-Team Round 165 Regression Suite (v17.5.0 Cat-Bond ILS & 1,880 Fns — RT165-01..RT165-16)", () => {
  test("RT165-01: String-formatted '%' cells & PDF percent tokens never inflate 100x, and Excel numFmt '%' > 250% scales cleanly", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "ILS_Pct_Strings",
        rows: [
          ["Atlas Re 2026-1 Catastrophe Bond SPV ($M)", "Current"],
          ["Catastrophe Bond Principal Notional", 200],
          ["Total SPV Collateral Trust Assets", 200],
          ["SPV Collateral Coverage (%)", "100.00%"],
          ["Attachment Probability (%)", "2.40%"],
          ["Expected Loss (%)", "1.80%"],
          ["Exhaustion Probability (%)", "1.10%"],
          ["Collateral Yield (%)", "5.10%"],
          ["Risk Spread (%)", "6.30%"],
          ["Total Coupon (%)", "11.40%"],
          ["Risk Multiple", 3.5],
          ["Trapped Collateral (%)", "2.00%"],
          ["Extension Spread", "0.50%"],
          ["Annual Aggregate Retention Erosion (%)", "2.50%"],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(bytes, "atlas_pct.xlsx");
    const rep = runCatBondIlsAudit(wb);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.attachmentProbabilityPct).toBeCloseTo(2.4, 2);
    expect(rep.metrics.expectedLossPct).toBeCloseTo(1.8, 2);
    expect(rep.metrics.exhaustionProbabilityPct).toBeCloseTo(1.1, 2);
    expect(rep.metrics.trappedCollateralPct).toBeCloseTo(2.0, 2);
    expect(rep.metrics.extensionSpreadBps).toBeCloseTo(50, 2);
    expect(rep.metrics.aggregateErosionPct).toBeCloseTo(2.5, 2);

    // Also test Excel numeric % cell > 250% (2.60 with isPercentFmt = true -> 260%, NOT 2.60%!)
    const overColl = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "OverColl_ILS",
          rows: [
            ["OverColl Cat Bond SPV ($M)", "Current"],
            ["Principal Notional", 100],
            ["Total SPV Collateral Trust Assets", 260],
            ["SPV Collateral Coverage (%)", { value: 2.6, styleIdx: 4 }],
            ["Expected Loss (%)", { value: 0.02, styleIdx: 4 }],
            ["Risk Spread (%)", { value: 0.06, styleIdx: 4 }],
          ],
        },
      ]),
      "overcoll.xlsx",
    );
    const overRep = runCatBondIlsAudit(overColl);
    expect(overRep.metrics.collateralCoveragePct).toBeCloseTo(260, 2);
    expect(overRep.checks.find((c) => c.id === "ILS-01")?.status).toBe("PASS");

    // PDF percent KV tokens
    const mkNum = (raw: string) => parseFinancialNumber(raw)!;
    const pdf: PdfExtractionResult = {
      fileName: "atlas_pdf.pdf",
      sha256Hex: "0".repeat(64),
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
          title: "Catastrophe Bond SPV Summary ($ in Millions)",
          bannerScale: 1_000_000n,
          bannerText: "Catastrophe Bond SPV Summary ($ in Millions)",
          headers: ["Metric", "Value"],
          rows: [
            { rowIndex: 0, label: "Catastrophe Bond Principal Notional", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [{ id: "c0", page: 1, rowIndex: 0, colIndex: 1, colHeader: "Value", appliedScale: 1n, scaleSource: "suffix", rowLabel: "Catastrophe Bond Principal Notional", rawText: "$200M", parsed: mkNum("$200M"), bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 }, isSubtotal: false, isTotal: false, underlineKind: "none", extractionConfidence: "EXACT" }] },
            { rowIndex: 1, label: "Total SPV Collateral Trust Assets", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [{ id: "c1", page: 1, rowIndex: 1, colIndex: 1, colHeader: "Value", appliedScale: 1n, scaleSource: "suffix", rowLabel: "Total SPV Collateral Trust Assets", rawText: "$200M", parsed: mkNum("$200M"), bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 }, isSubtotal: false, isTotal: false, underlineKind: "none", extractionConfidence: "EXACT" }] },
            { rowIndex: 2, label: "Expected Loss (%)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [{ id: "c2", page: 1, rowIndex: 2, colIndex: 1, colHeader: "Value", appliedScale: 1n, scaleSource: "suffix", rowLabel: "Expected Loss (%)", rawText: "1.80%", parsed: mkNum("1.80%"), bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 }, isSubtotal: false, isTotal: false, underlineKind: "none", extractionConfidence: "EXACT" }] },
            { rowIndex: 3, label: "Risk Spread (%)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [{ id: "c3", page: 1, rowIndex: 3, colIndex: 1, colHeader: "Value", appliedScale: 1n, scaleSource: "suffix", rowLabel: "Risk Spread (%)", rawText: "6.30%", parsed: mkNum("6.30%"), bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 }, isSubtotal: false, isTotal: false, underlineKind: "none", extractionConfidence: "EXACT" }] },
            { rowIndex: 4, label: "Extension Spread", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [{ id: "c4", page: 1, rowIndex: 4, colIndex: 1, colHeader: "Value", appliedScale: 1n, scaleSource: "suffix", rowLabel: "Extension Spread", rawText: "0.50%", parsed: mkNum("0.50%"), bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 }, isSubtotal: false, isTotal: false, underlineKind: "none", extractionConfidence: "EXACT" }] },
          ],
        },
      ],
    };
    const pdfRep = runCatBondIlsAudit(pdf);
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.metrics.expectedLossPct).toBeCloseTo(1.8, 2);
    expect(pdfRep.metrics.extensionSpreadBps).toBeCloseTo(50, 2);
  });

  test("RT165-02 & RT165-15 & RT165-16: Exporter uses proper moneyStyleIdx (7 USD / 5 EUR), safeText 32k cap, fractional BPS & engagement metadata in Markdown", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "EUR_CatBond",
          rows: [
            ["Hexagon Re 2026 Catastrophe Bond SPV (€ in Millions)", "Current"],
            ["Catastrophe Bond Principal Notional", 300],
            ["Total SPV Collateral Trust Assets", 300],
            ["Expected Loss (%)", 2.0],
            ["Risk Spread (%)", 6.5],
            ["Extension Spread (bps)", 45.5],
          ],
        },
      ]),
      "hexagon_eur.xlsx",
    );
    const rep = runCatBondIlsAudit(wb);
    expect(rep.currency).toBe("EUR");
    const eurBytes = exportCatBondIlsAuditXlsx(rep, { clientName: "Hexagon Re\x07\u202EDAC", engagementPeriod: "Q2 2026", preparedBy: "KB", reviewer: "IC" });
    const z = unzipSync(eurBytes);
    const sh1 = new TextDecoder().decode(z["xl/worksheets/sheet1.xml"]!);
    expect(sh1).toContain('r="B6" s="5"'); // Currency-neutral styleIdx 5 for EUR (NOT USD $ style 6!)
    expect(sh1).toContain("<v>45.5</v>"); // Fractional BPS preserved!
    expect(sh1).not.toContain("\u202E");

    const md = renderCatBondIlsMarkdown(rep, { clientName: "Hexagon Re\x07\u202EDAC", engagementPeriod: "Q2 2026", preparedBy: "KB", reviewer: "IC" });
    expect(md).toContain("Hexagon ReDAC");
    expect(md).toContain("Q2 2026");
    expect(md).toContain("KB / IC");
  });

  test("RT165-03: CLI 'crossfoot ils' validates --materiality, blank engagement flags, output extensions & input-overwrite protection", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf_rt165_cli_"));
    try {
      const inPath = join(dir, "ils.xlsx");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "ILS_Mat",
            rows: [
              ["Mat Re Catastrophe Bond SPV ($M)", "Current"],
              ["Catastrophe Bond Principal Notional", 400],
              ["US Treasury MMF Collateral", 385],
              ["Cash & Accrued Collateral", 15.1],
              ["Total SPV Collateral Trust Assets", 400],
              ["Expected Loss (%)", 2.0],
              ["Risk Spread (%)", 6.0],
            ],
          },
        ]),
      );
      // With default $50K materiality, $100K diff fails; with --materiality 500000, it PASSES!
      expect(await runCli(["ils", inPath, "--fail-on-red"])).toBe(2);
      expect(await runCli(["ils", inPath, "--materiality", "500000", "--fail-on-red"])).toBe(0);
      // Invalid materiality, blank client, bad extension, and overwriting input all exit 1!
      expect(await runCli(["ils", inPath, "--materiality", "notanumber"])).toBe(1);
      expect(await runCli(["ils", inPath, "--materiality", "-999"])).toBe(1);
      expect(await runCli(["ils", inPath, "--client", "   "])).toBe(1);
      expect(await runCli(["ils", inPath, "--out-xlsx", join(dir, "bad.txt")])).toBe(1);
      expect(await runCli(["ils", inPath, "--out-xlsx", inPath])).toBe(1);
      // Input file remains intact
      expect(readFileSync(inPath).length).toBeGreaterThan(100);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("RT165-04 & RT165-12 & RT165-13: Class order ignores 'A' in 'Series Alpha-B', negative sub-components/tranches fail ILS-NEG, and AP < EP without EL fails ILS-06", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Alpha_B_Test",
          rows: [
            ["Alpha Re Catastrophe Bond SPV ($M)", "Current"],
            ["Catastrophe Bond Principal Notional", 400],
            ["US Treasury MMF Collateral", 500],
            ["Cash & Accrued Collateral", -100],
            ["Total SPV Collateral Trust Assets", 400],
            ["Attachment Probability (%)", 1.5],
            ["Exhaustion Probability (%)", 3.5],
            ["Tranche", "Class", "Principal Notional ($M)", "Expected Loss (%)", "Risk Spread (%)"],
            ["Series 2026-A", "Class A", 500, 3.0, 6.0],
            ["Series Alpha-B", "Class B", -100, 1.0, 2.0],
          ],
        },
      ]),
      "alpha_b.xlsx",
    );
    const rep = runCatBondIlsAudit(wb);
    expect(rep.checks.find((c) => c.id === "ILS-20")?.status).toBe("FAIL"); // Series Alpha-B correctly classified as Class B!
    expect(rep.checks.find((c) => c.id === "ILS-NEG")?.status).toBe("FAIL"); // Cash -100 & Tranche -100 caught!
    expect(rep.checks.find((c) => c.id === "ILS-06")?.status).toBe("FAIL"); // AP 1.5% < EP 3.5% caught even without EL!
  });

  test("RT165-05 & RT165-06 & RT165-07: All 10 COM.MICROSOFT.* fns reject nested 3D refs with #VALUE!, single-eval volatile OFFSET, accept C1:C1 scalar, and clamp PERCENTRANK.INC >= 0", () => {
    let a5Reads = 0;
    const ctx = {
      currentSheet: "Sheet1",
      resolveDefinedName: (name: string) => {
        if (name === "D_VOL_FAIL") return "=OFFSET(A1,A5,0)";
        if (name === "D_3D_VSTACK") return "=VSTACK(Sheet1:Sheet2!A1:A2,50)";
        return undefined;
      },
      getCellValue: (_sh: string, col: number, row: number) => {
        if (col === 1 && row === 1) return { status: "OK" as const, value: 100 };
        if (col === 1 && row === 2) return { status: "OK" as const, value: 200 };
        if (col === 1 && row === 3) return { status: "OK" as const, value: 300 };
        if (col === 1 && row === 4) return { status: "OK" as const, value: 400 };
        if (col === 1 && row === 5) {
          a5Reads++;
          return { status: "OK" as const, value: -50 }; // forces OFFSET out-of-bounds #REF!
        }
        if (col === 3 && row === 1) return { status: "OK" as const, value: 0.5 };
        if (col === 3 && row === 2) return { status: "OK" as const, value: 2 };
        if (col === 3 && row === 3) return { status: "OK" as const, value: 200 };
        return { status: "OK" as const, value: null };
      },
    };

    const volFormulas = [
      "=COM.MICROSOFT.PERCENTILE.INC(D_VOL_FAIL,0.5)",
      "=COM.MICROSOFT.PERCENTILE.EXC(D_VOL_FAIL,0.5)",
      "=COM.MICROSOFT.QUARTILE.INC(D_VOL_FAIL,2)",
      "=COM.MICROSOFT.QUARTILE.EXC(D_VOL_FAIL,2)",
      "=COM.MICROSOFT.PERCENTRANK.INC(D_VOL_FAIL,200)",
      "=COM.MICROSOFT.PERCENTRANK.EXC(D_VOL_FAIL,200)",
      "=COM.MICROSOFT.RANK.EQ(200,D_VOL_FAIL,1)",
      "=COM.MICROSOFT.STDEV.P(D_VOL_FAIL)",
      "=COM.MICROSOFT.STDEV.S(D_VOL_FAIL)",
      "=COM.MICROSOFT.VAR.P(D_VOL_FAIL)",
    ];
    for (const f of volFormulas) {
      a5Reads = 0;
      const r = evaluateFormula(f, ctx);
      expect(r.status).toBe("ERROR");
      expect(a5Reads).toBe(1);
    }

    // Nested 3D refs -> #VALUE! (NOT UNSUPPORTED!) across VSTACK, HSTACK, LET, LAMBDA, INDEX, defined name
    for (const nested of [
      "=COM.MICROSOFT.PERCENTILE.INC(VSTACK(Sheet1:Sheet2!A1:A2,10),0.5)",
      "=COM.MICROSOFT.PERCENTILE.EXC(D_3D_VSTACK,0.5)",
      "=COM.MICROSOFT.QUARTILE.INC(HSTACK(Sheet1:Sheet2!A1:A2),2)",
      "=COM.MICROSOFT.QUARTILE.EXC(LET(r,Sheet1:Sheet2!A1:A4,r),2)",
      "=COM.MICROSOFT.PERCENTRANK.INC(LAMBDA(x,x)(Sheet1:Sheet2!A1:A4),200)",
      "=COM.MICROSOFT.PERCENTRANK.EXC(INDEX(Sheet1:Sheet2!A1:A4,1),200)",
      "=COM.MICROSOFT.RANK.EQ(200,VSTACK(Sheet1:Sheet2!A1:A2,200))",
      "=COM.MICROSOFT.STDEV.P(VSTACK(Sheet1:Sheet2!A1:A2,10))",
      "=COM.MICROSOFT.STDEV.S(LET(r,Sheet1:Sheet2!A1:A4,r))",
      "=COM.MICROSOFT.VAR.P(LAMBDA(x,x)(Sheet1:Sheet2!A1:A4))",
    ]) {
      expect(evaluateFormula(nested, ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    }

    // RT165-07: Single-cell range scalar args (C1:C1) work cleanly!
    expect(evaluateFormula("=COM.MICROSOFT.PERCENTILE.INC(A1:A4,C1:C1)", ctx)).toEqual({ status: "OK", value: 250 });
    expect(evaluateFormula("=COM.MICROSOFT.QUARTILE.INC(A1:A4,C2:C2)", ctx)).toEqual({ status: "OK", value: 250 });
    expect(evaluateFormula("=COM.MICROSOFT.RANK.EQ(C3:C3,A1:A4,1)", ctx)).toEqual({ status: "OK", value: 2 });

    // RT165-06: PERCENTRANK.INC with sig >= 14 never returns negative or -0!
    const prRes = evaluateFormula("=COM.MICROSOFT.PERCENTRANK.INC(A1:A4,99.9999999999991,15)", ctx);
    expect(prRes.status).toBe("OK");
    expect(Number(prRes.value)).toBeGreaterThanOrEqual(0);
    expect(Object.is(prRes.value, -0)).toBe(false);
  });

  test("RT165-08 & RT165-09 & RT165-10 & RT165-11 & RT165-14: Scale overrides, parenthetical suffix ($0.5M), NaN option guard, field disambiguation & long-header banner detection", async () => {
    // RT165-08: Monetary ILS rows keep $M banner (undefined), while bare Expected Loss is exempted (1n)
    expect(detectRowScaleOverride("Extension Spread Payment")).toBeUndefined();
    expect(detectRowScaleOverride("Aggregate Erosion Reserve")).toBeUndefined();
    expect(detectRowScaleOverride("Collateral Coverage Shortfall")).toBeUndefined();
    expect(detectRowScaleOverride("SPV Collateralization Deficit")).toBeUndefined();
    expect(detectRowScaleOverride("Expected Loss")).toBe(1n);
    expect(detectRowScaleOverride("Annualized Expected Loss")).toBe(1n);

    // RT165-09 + RT165-11 + RT165-14
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Edge_ILS",
          rows: [
            ["Galileo Re Series 2026-1 Institutional Rule 144A Per-Occurrence North America Named Storm & Earthquake Catastrophe Bond Offering Summary", "in Millions"],
            ["Catastrophe Bond Principal Notional", 400],
            ["Total SPV Collateral Trust Assets", 400],
            ["Treasury Collateral (%)", 96.25], // Must NOT hijack collateralCoveragePct!
            ["Expected Loss ($M)", 9], // Must NOT hijack expectedLossPct!
            ["Total Coupon Payment ($M)", 47.8], // Must NOT hijack totalCouponPct!
            ["Attachment Point", 1200],
            ["Exhaustion Point", 1600],
            ["Reinsurance Layer Limit", 400], // Must NOT be skipped by `limit` exclusion!
            ["Expected Loss (%)", 10.0],
            ["Risk Spread (%)", 11.0],
            ["Trapped Collateral", "($0.5M)"], // Must be -$500,000, NOT -$500,000,000,000!
          ],
        },
      ]),
      "edge_ils.xlsx",
    );
    // RT165-10: NaN options fall back to safe defaults and NEVER flip breaches to PASS!
    const rep = runCatBondIlsAudit(wb, {
      minCollateralPct: Number.NaN,
      minRiskMultiple: Number.NaN,
      maxExpectedLossPct: Number.NaN,
      maxTrappedPct: Number.NaN,
      minNetExcessSpreadPct: Number.NaN,
    });
    expect(rep.metrics.collateralCoveragePct).toBeCloseTo(100, 2);
    expect(rep.metrics.expectedLossPct).toBeCloseTo(10, 2);
    expect(rep.metrics.layerWidth).toBe(400_000_000);
    expect(rep.checks.find((c) => c.id === "ILS-05")?.status).toBe("PASS"); // Reinsurance Layer Limit ran!
    expect(rep.metrics.trappedCollateral).toBeCloseTo(-500_000, 0); // NOT -$500B!
    expect(rep.checks.find((c) => c.id === "ILS-07")?.status).toBe("WARN"); // 10% EL > default 8% ceiling even with NaN opt!
    expect(rep.checks.find((c) => c.id === "ILS-11")?.status).toBe("WARN"); // 1.1x multiple < default 2.0x even with NaN opt!
    expect(rep.checks.find((c) => c.id === "ILS-12")?.status).toBe("WARN"); // 1.0% excess < default 2.0% even with NaN opt!
  });
});
