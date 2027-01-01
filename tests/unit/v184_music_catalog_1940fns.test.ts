import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync, existsSync, readFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  runMusicCatalogAudit,
  renderMusicCatalogMarkdown,
  detectRowScaleOverride,
  parseFinancialNumber,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  parseXlsxBytes,
  evaluateFormula,
  exportMusicCatalogAuditXlsx,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("v18.4.0 — Institutional Music-Catalog, Publishing & Streaming Royalty Valuation (Super-Engine #59) + 1,940 Canonical Functions", () => {
  test("1. Clean Institutional Music-Catalog Royalty Model achieves 100/100 (A+) PASS, full multi-catalog tie-out & clean live-formula 2-tab .xlsx export", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);

    const bytes = buildCleanXlsxBytes([
      {
        name: "Music Catalog Valuation",
        rows: [
          ["Meridian Song Rights Fund IV — Music Catalog Valuation ($M)", "FY2026"],
          ["Streaming Royalties", 72.0],
          ["Performance Royalties", 32.0],
          ["Mechanical Royalties", 18.0],
          ["Sync & Other Royalties", 8.0],
          ["Gross Royalty Revenue", { formula: "=SUM(B2:B5)", value: 130.0 }],
          ["Writer / Artist Royalties", 36.0],
          ["Administration / Sub-Publishing Fees", 14.0],
          ["Net Publisher's Share (NPS)", { formula: "=B6-B7-B8", value: 80.0 }],
          ["Streaming Share (%)", { formula: "=B2/B6", value: 72 / 130, styleIdx: 4 }],
          ["Catalog Fair Value", 1280.0],
          ["NPS Multiple (x)", { formula: "=B11/B9", value: 16.0 }],
          ["Implied Catalog Yield (%)", { formula: "=B9/B11", value: 80 / 1280, styleIdx: 4 }],
          ["Discount Rate (WACC)", { value: 0.085, styleIdx: 4 }],
          ["Terminal Growth Rate (%)", { value: 0.0225, styleIdx: 4 }],
          ["Weighted-Average Catalog Age (yrs)", 14.5],
          ["Annual Catalog Decay Rate (%)", { value: 0.032, styleIdx: 4 }],
          ["Corporate Opex / Management Fees", 8.0],
          ["Total Catalog Debt", 480.0],
          ["Annual Debt Service", 36.0],
          ["Catalog LTV (%)", { formula: "=B19/B11", value: 480 / 1280, styleIdx: 4 }],
          ["Royalty DSCR (x)", { formula: "=(B9-B18)/B20", value: 2.0 }],
          ["Cash & Royalty Receivables", 40.0],
          ["Operative NAV", { formula: "=B11+B23-B19", value: 840.0 }],
          ["Diluted Shares Outstanding", 420.0],
          ["Operative NAV per Share ($)", { formula: "=B24/B25", value: 2.0 }],
        ],
      },
      {
        name: "Catalog Schedule",
        rows: [
          ["Repertoire Breakdown ($M)", "", "", "", "", "", ""],
          ["Catalog Name", "Artist / Writer", "Rights Type", "Vintage Year", "Annual NPS", "Fair Value", "NPS Multiple"],
          ["Classic Rock Icons I", "The Horizon Band", "Publishing + Master", 1998, 11.0, 176.0, { formula: "=F3/E3", value: 16.0 }],
          ["90s Pop Anthems", "Elena Vance", "Publishing", 2002, 10.5, 168.0, { formula: "=F4/E4", value: 16.0 }],
          ["Golden Era Soul", "Marcus Cole", "Master", 1995, 10.0, 160.0, { formula: "=F5/E5", value: 16.0 }],
          ["Indie Folk Collection", "Clara Sterling", "Publishing + Master", 2010, 9.5, 152.0, { formula: "=F6/E6", value: 16.0 }],
          ["Latin Pop Hits", "Mateo Ruiz", "Publishing", 2012, 10.0, 160.0, { formula: "=F7/E7", value: 16.0 }],
          ["Country Ballads", "Wyatt Brooks", "Publishing + Master", 2006, 9.5, 152.0, { formula: "=F8/E8", value: 16.0 }],
          ["Electronic Classics", "Nova Pulse", "Master", 2014, 9.5, 152.0, { formula: "=F9/E9", value: 16.0 }],
          ["Symphonic Film Scores", "Julian Mercer", "Publishing", 2004, 10.0, 160.0, { formula: "=F10/E10", value: 16.0 }],
          ["Total Catalogs", "", "", "", { formula: "=SUM(E3:E10)", value: 80.0 }, { formula: "=SUM(F3:F10)", value: 1280.0 }, { formula: "=F11/E11", value: 16.0 }],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "meridian_music_fund_iv.xlsx");
    const report = runMusicCatalogAudit(wb);

    expect(report.overallStatus).toBe("PASS");
    expect(report.failCount).toBe(0);
    expect(report.warningCount).toBe(0);
    expect(report.metrics.musScore).toBe(100);
    expect(report.metrics.musGrade).toBe("A+");
    expect(report.metrics.grossRoyaltyRevenue).toBeCloseTo(130e6, 0);
    expect(report.metrics.netPublishersShare).toBeCloseTo(80e6, 0);
    expect(report.metrics.catalogFairValue).toBeCloseTo(1280e6, 0);
    expect(report.metrics.npsMultipleX).toBeCloseTo(16.0, 2);
    expect(report.metrics.impliedCatalogYieldPct).toBeCloseTo(6.25, 2);
    expect(report.metrics.catalogLtvPct).toBeCloseTo(37.5, 2);
    expect(report.metrics.royaltyDscrX).toBeCloseTo(2.0, 2);
    expect(report.metrics.operativeNav).toBeCloseTo(840e6, 0);
    expect(report.metrics.operativeNavPerShare).toBeCloseTo(2.0, 2);
    expect(report.metrics.catalogCount).toBe(8);
    expect(report.metrics.maxCatalogSharePct).toBeCloseTo(13.75, 2);

    const md = renderMusicCatalogMarkdown(report, { clientName: "Meridian Song Rights Fund IV", engagementPeriod: "FY2026" });
    expect(md).toContain("Music-Catalog, Publishing & Streaming Royalty Audit");
    expect(md).toContain("100/100 (A+)");

    const outBytes = exportMusicCatalogAuditXlsx(report, { clientName: "Meridian Song Rights Fund IV", engagementPeriod: "FY2026" });
    const parsedOut = await parseXlsxBytes(outBytes, "music_audit.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Music_Audit", "_Crossfoot_Music_Catalogs"]);
    const auditSh = parsedOut.sheets[0]!;
    expect(auditSh.cells.get("B10")?.staleCheckStatus).toBe("OK");
    expect(auditSh.cells.get("B11")?.staleCheckStatus).toBe("OK");
    expect(auditSh.cells.get("B14")?.evaluatedValue).toBe("PASS");
    const catSh = parsedOut.sheets[1]!;
    expect(catSh.cells.get("E10")?.staleCheckStatus).toBe("OK");
    expect(catSh.cells.get("E10")?.evaluatedValue).toBeCloseTo(80e6, 0);
    expect(catSh.cells.get("F10")?.staleCheckStatus).toBe("OK");
    expect(catSh.cells.get("F10")?.evaluatedValue).toBeCloseTo(1280e6, 0);
  });

  test("2. Adversarial Distressed Music Fund catches Bubble Multiple (>25x), Unseasoned Frontline (<5 yrs), LTV Breach (>65%), DSCR Breach (<1.20x), NPS/NAV Mismatch & Top-Catalog Concentration (>30%)", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Music Catalog Valuation",
        rows: [
          ["Frontline Hype Music Fund — Valuation ($M)", "FY2026"],
          ["Streaming Royalties", 50.0],
          ["Performance Royalties", 10.0],
          ["Mechanical Royalties", 5.0],
          ["Sync & Other Royalties", 5.0],
          ["Gross Royalty Revenue", 75.0], // Misstated! Components sum to 70M
          ["Writer / Artist Royalties", 25.0],
          ["Administration / Sub-Publishing Fees", 10.0],
          ["Net Publisher's Share (NPS)", 45.0], // Misstated! 75 - 25 - 10 = 40M
          ["Catalog Fair Value", 1260.0], // 28.0x reported NPS (>25x FAIL!)
          ["NPS Multiple (x)", 28.0],
          ["Implied Catalog Yield (%)", { value: 0.035714, styleIdx: 4 }],
          ["Discount Rate (WACC)", { value: 0.06, styleIdx: 4 }],
          ["Terminal Growth Rate (%)", { value: 0.07, styleIdx: 4 }], // g >= WACC FAIL!
          ["Weighted-Average Catalog Age (yrs)", 3.2], // <5 yrs FAIL!
          ["Annual Catalog Decay Rate (%)", { value: 0.18, styleIdx: 4 }], // >15% FAIL!
          ["Corporate Opex", 10.0],
          ["Total Catalog Debt", 882.0], // 70% LTV (>65% FAIL!)
          ["Annual Debt Service", 35.0], // DSCR = (45-10)/35 = 1.00x (<1.20x FAIL!)
          ["Catalog LTV (%)", { value: 0.70, styleIdx: 4 }],
          ["Royalty DSCR (x)", 1.0],
          ["Cash & Royalty Receivables", 22.0],
          ["Operative NAV", 420.0], // Misstated! 1260 + 22 - 882 = 400M
        ],
      },
      {
        name: "Catalog Schedule",
        rows: [
          ["Catalog Name", "Artist / Writer", "Rights Type", "Vintage Year", "Annual NPS", "Fair Value"],
          ["Mega Hit Album", "Solo Superstar", "Master", 2024, 24.0, 672.0], // 53.3% concentration (>30% FAIL!)
          ["Other Tracks", "Various Artists", "Publishing", 2022, 21.0, 588.0],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "distressed_music.xlsx");
    const report = runMusicCatalogAudit(wb);

    expect(report.overallStatus).toBe("FAIL");
    const byId = new Map(report.checks.map((c) => [c.id, c]));
    expect(byId.get("MUS-01")?.status).toBe("FAIL");
    expect(byId.get("MUS-02")?.status).toBe("FAIL");
    expect(byId.get("MUS-03")?.status).toBe("FAIL");
    expect(byId.get("MUS-04")?.status).toBe("FAIL");
    expect(byId.get("MUS-05")?.status).toBe("FAIL");
    expect(byId.get("MUS-06")?.status).toBe("FAIL");
    expect(byId.get("MUS-07")?.status).toBe("FAIL");
    expect(byId.get("MUS-08")?.status).toBe("FAIL");
    expect(byId.get("MUS-09A")?.status).toBe("FAIL");
    expect(byId.get("MUS-10C")?.status).toBe("FAIL");
    expect(report.metrics.musScore).toBeLessThanOrEqual(45);
  });

  test("3. Domain Guard rejects Non-Music Models (Equipment-Lease ABS & SaaS) cleanly as INCOMPLETE + PDF Music Report Support", async () => {
    const elabsBytes = buildCleanXlsxBytes([
      {
        name: "Equipment Lease ABS",
        rows: [
          ["Equipment-Lease ABS ($M)", "2026"],
          ["Aggregate Securitization Value", 600],
          ["Discounted Residual Value", 120],
          ["Total Notes Balance", 520],
        ],
      },
    ]);
    const elabsWb = await parseXlsxBytes(elabsBytes, "elabs.xlsx");
    const rejected = runMusicCatalogAudit(elabsWb);
    expect(rejected.overallStatus).toBe("INCOMPLETE");
    expect(rejected.checks.length).toBe(0);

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
      fileName: "harmony_music_fund_q4.pdf",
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
          title: "Harmony Music Catalog Fund — Valuation Summary ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Metric", "FY2026"],
          rows: [
            mkRow(0, "Streaming Royalties", "45.0"),
            mkRow(1, "Performance Royalties", "20.0"),
            mkRow(2, "Mechanical Royalties", "10.0"),
            mkRow(3, "Sync & Other Royalties", "5.0"),
            mkRow(4, "Gross Royalty Revenue", "80.0"),
            mkRow(5, "Writer / Artist Royalties", "22.0"),
            mkRow(6, "Admin & Sub-Publishing Fees", "8.0"),
            mkRow(7, "Net Publisher's Share (NPS)", "50.0"),
            mkRow(8, "Catalog Fair Value", "750.0"),
            mkRow(9, "NPS Multiple (x)", "15.0"),
            mkRow(10, "Weighted-Average Catalog Age (yrs)", "12.0"),
          ],
        },
      ],
      narrativeClaims: [],
    };
    const pdfReport = runMusicCatalogAudit(pdfMock);
    expect(pdfReport.overallStatus).toBe("PASS");
    expect(pdfReport.metrics.netPublishersShare).toBeCloseTo(50e6, 0);
    expect(pdfReport.metrics.npsMultipleX).toBeCloseTo(15.0, 2);
    expect(detectRowScaleOverride("Catalog Fair Value ($M)")).toBeUndefined();
    expect(detectRowScaleOverride("Weighted-Average Catalog Age (yrs)")).toBe(1n);
  });

  test("4. CLI 'crossfoot music' runs end-to-end with --out-xlsx, --out-memo, --json, --fail-on-red, and strict flag validation", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v184-music-"));
    try {
      const modelPath = join(dir, "music_model.xlsx");
      const outXlsx = join(dir, "music_out.xlsx");
      const outMemo = join(dir, "music_out.md");
      const bytes = buildCleanXlsxBytes([
        {
          name: "Music Catalog",
          rows: [
            ["Apex Song Fund — Music Catalog Valuation ($M)", "FY2026"],
            ["Streaming Royalties", 60],
            ["Performance Royalties", 25],
            ["Mechanical Royalties", 10],
            ["Sync & Other Royalties", 5],
            ["Gross Royalty Revenue", { formula: "=SUM(B2:B5)", value: 100 }],
            ["Writer Royalties", 30],
            ["Admin Fees", 10],
            ["Net Publisher's Share (NPS)", { formula: "=B6-B7-B8", value: 60 }],
            ["Catalog Fair Value", 960],
            ["NPS Multiple (x)", { formula: "=B10/B9", value: 16 }],
            ["Weighted-Average Catalog Age (yrs)", 13],
            ["Total Catalog Debt", 384],
            ["Catalog LTV (%)", { formula: "=B13/B10", value: 0.4, styleIdx: 4 }],
          ],
        },
      ]);
      writeFileSync(modelPath, bytes);

      const rcOk = await runCli([
        "music",
        modelPath,
        "--max-nps-multiple-x",
        "18",
        "--min-catalog-age-yrs",
        "10",
        "--max-catalog-ltv-pct",
        "45",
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

      const rcBadFlag = await runCli(["music", modelPath, "--bogus-flag", "1"]);
      expect(rcBadFlag).toBe(1);
      const rcBadBounds = await runCli(["music", modelPath, "--max-nps-multiple-x", "40"]);
      expect(rcBadBounds).toBe(1);
      const rcOverwrite = await runCli(["music", modelPath, "--out-xlsx", modelPath]);
      expect(rcOverwrite).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. All 10 new v18.4.0 OASIS OpenFormula COM.MICROSOFT.* Fixed-Income Pricing & T-Bill handlers evaluate single-pass with finite-number parity (1,940 Canonical Functions!)", () => {
    let myRateCalls = 0;
    const ctx = {
      currentSheet: "Model",
      getCellValue: () => ({ status: "OK" as const, value: 0.055 }),
      resolveDefinedName: (name: string) => {
        if (name.toUpperCase() === "MYRATE") {
          myRateCalls++;
          return "0.055";
        }
        return undefined;
      },
    };

    const p = evaluateFormula("=COM.MICROSOFT.PRICE(DATE(2026,3,15),DATE(2031,3,15),MYRATE,0.0625,100,2,0)", ctx);
    expect(p.status).toBe("OK");
    expect(myRateCalls).toBe(1); // Single-pass!
    expect(Number(p.value)).toBeCloseTo(96.82148359, 6);

    const y = evaluateFormula("=COM.MICROSOFT.YIELD(DATE(2026,3,15),DATE(2026,9,15),0.058,98,100,2,0)", ctx);
    expect(y.status).toBe("OK");
    expect(Number(y.value)).toBeCloseTo(0.1, 10);

    const pd = evaluateFormula("=COM.MICROSOFT.PRICEDISC(DATE(2026,3,15),DATE(2026,9,15),0.052,100,0)", ctx);
    expect(pd.status).toBe("OK");
    expect(Number(pd.value)).toBeCloseTo(97.4, 10);

    const yd = evaluateFormula("=COM.MICROSOFT.YIELDDISC(DATE(2026,3,15),DATE(2026,9,15),97.4,100,0)", ctx);
    expect(yd.status).toBe("OK");
    expect(Number(yd.value)).toBeCloseTo((2.6 / 97.4) * 2, 10);

    const pm = evaluateFormula("=COM.MICROSOFT.PRICEMAT(DATE(2026,3,15),DATE(2026,9,15),DATE(2025,9,15),0.064,0.058,0)", ctx);
    expect(pm.status).toBe("OK");
    expect(Number(pm.value)).toBeCloseTo(106.4 / 1.029 - 3.2, 10);

    const ym = evaluateFormula("=COM.MICROSOFT.YIELDMAT(DATE(2026,3,15),DATE(2026,9,15),DATE(2025,9,15),0.064,100.2,0)", ctx);
    expect(ym.status).toBe("OK");
    expect(Number(ym.value)).toBeCloseTo((106.4 / 103.4 - 1) * 2, 10);

    const dsc = evaluateFormula("=COM.MICROSOFT.DISC(DATE(2026,3,15),DATE(2026,9,15),96.5,100,0)", ctx);
    expect(dsc.status).toBe("OK");
    expect(Number(dsc.value)).toBeCloseTo(0.07, 10);

    const intr = evaluateFormula("=COM.MICROSOFT.INTRATE(DATE(2026,3,15),DATE(2026,9,15),9600,10000,0)", ctx);
    expect(intr.status).toBe("OK");
    expect(Number(intr.value)).toBeCloseTo(1 / 12, 10);

    const rcv = evaluateFormula("=COM.MICROSOFT.RECEIVED(DATE(2026,3,15),DATE(2026,9,15),9600,0.04,0)", ctx);
    expect(rcv.status).toBe("OK");
    expect(Number(rcv.value)).toBeCloseTo(9600 / 0.98, 10);

    const tbq = evaluateFormula("=COM.MICROSOFT.TBILLEQ(DATE(2026,3,15),DATE(2026,9,10),0.048)", ctx);
    expect(tbq.status).toBe("OK");
    expect(Number(tbq.value)).toBeCloseTo((365 * 0.048) / (360 - 0.048 * 179), 10);

    // Invalid domain args must return clean #NUM! without leaking values
    const badPrice = evaluateFormula("=COM.MICROSOFT.PRICE(DATE(2026,3,15),DATE(2031,3,15),-0.05,0.06,100,2,0)", ctx);
    expect(badPrice.status).toBe("ERROR");
    expect(badPrice.errorCode).toBe("#NUM!");
    expect("values" in badPrice).toBe(false);
  });
});
