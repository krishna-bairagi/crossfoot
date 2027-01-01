import { describe, expect, test } from "bun:test";
import {
  runMusicCatalogAudit,
  parseFinancialNumber,
  detectRowScaleOverride,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  parseXlsxBytes,
  exportMusicCatalogAuditXlsx,
} from "../../packages/xlsx/src/index.ts";

describe("Round 171 Red-Team Regression Suite (Crossfoot v18.4.0 — Music-Catalog #59 & 1,940 Fns)", () => {
  test("RT171-01 & RT171-02: 'Total Debt Service' maps to annualDebtService (not totalCatalogDebt) AND signed negative outflows tie cleanly", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Music Catalog Valuation",
          rows: [
            ["Signed Outflow Music Fund ($M)", "FY2026"],
            ["Streaming Royalties", 70],
            ["Performance Royalties", 30],
            ["Gross Royalty Revenue", 100],
            ["Writer / Artist Royalties", -28],
            ["Admin / Sub-Publishing Fees", -12],
            ["Net Publisher's Share (NPS)", 60],
            ["Catalog Fair Value", 900],
            ["Corporate OpEx", -6],
            ["Total Catalog Debt", -360],
            ["Total Debt Service", -27],
            ["Royalty DSCR (x)", 2.0],
            ["Catalog LTV (%)", { value: 0.4, styleIdx: 4 }],
            ["Cash & Royalty Receivables", 30],
            ["Operative NAV", 570],
          ],
        },
      ]),
      "signed_outflows.xlsx",
    );
    const rep = runMusicCatalogAudit(wb);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.metrics.totalCatalogDebt).toBeCloseTo(360e6, 0);
    expect(rep.metrics.annualDebtService).toBeCloseTo(27e6, 0);
    expect(rep.metrics.royaltyDscrX).toBeCloseTo(2.0, 2);
  });

  test("RT171-03 & RT171-04: 'Total Music Portfolio' summary row is skipped on re-ingestion AND placeholder artists ('—', 'Various Artists') are excluded from MUS-10D", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Music Catalog",
          rows: [
            ["Music Catalog Fund ($M)", "FY2026"],
            ["Net Publisher's Share (NPS)", 80],
            ["Catalog Fair Value", 1280],
          ],
        },
        {
          name: "Catalog Schedule",
          rows: [
            ["Catalog Name", "Artist", "Annual NPS", "Fair Value"],
            ["Catalog A", "Various Artists", 20, 320],
            ["Catalog B", "—", 20, 320],
            ["Catalog C", "N/A", 20, 320],
            ["Catalog D", "Elena Vance", 20, 320],
            ["Total Music Portfolio", "—", 80, 1280],
          ],
        },
      ]),
      "reingest.xlsx",
    );
    const rep = runMusicCatalogAudit(wb);
    expect(rep.metrics.catalogCount).toBe(4);
    expect(rep.metrics.scheduleSumNps).toBeCloseTo(80e6, 0);
    expect(rep.metrics.scheduleSumFairValue).toBeCloseTo(1280e6, 0);
    expect(rep.checks.find((c) => c.id === "MUS-10A")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.id === "MUS-10B")?.status).toBe("PASS");
    const artChk = rep.checks.find((c) => c.id === "MUS-10D");
    expect(artChk?.detail).toContain("Elena Vance");
    expect(artChk?.detail).not.toContain("Various Artists");
    expect(artChk?.detail).not.toContain("—");

    // Verify exporting and re-parsing does not have STALE_CACHE
    const expBytes = exportMusicCatalogAuditXlsx(rep);
    const expWb = await parseXlsxBytes(expBytes, "exp.xlsx");
    expect(expWb.sheets[1]!.cells.get("E6")?.evaluatedValue).toBeCloseTo(80e6, 0);
    expect(expWb.sheets[1]!.cells.get("F6")?.evaluatedValue).toBeCloseTo(1280e6, 0);
  });

  test("RT171-05: 'FV / NPS' header binds to multCol instead of hijacking fvCol", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Music Catalog",
          rows: [
            ["Music Catalog Valuation ($M)", "FY2026"],
            ["Net Publisher's Share (NPS)", 80],
            ["Catalog Fair Value", 1280],
          ],
        },
        {
          name: "Schedule",
          rows: [
            ["Catalog Name", "Annual NPS", "FV / NPS", "Fair Value"],
            ["Rock Anthology", 40, 16.0, 640],
            ["Pop Anthology", 40, 16.0, 640],
          ],
        },
      ]),
      "fv_nps_col.xlsx",
    );
    const rep = runMusicCatalogAudit(wb);
    expect(rep.metrics.scheduleSumFairValue).toBeCloseTo(1280e6, 0);
    expect(rep.catalogs[0]?.multipleX).toBeCloseTo(16.0, 2);
    expect(rep.checks.find((c) => c.id === "MUS-10A")?.status).toBe("PASS");
  });

  test("RT171-06: PDF mismatched bannerScale vs column header ($K) and dilutedShares (in millions) scale accurately", () => {
    const mkCell = (
      rowIndex: number,
      colIndex: number,
      rowLabel: string,
      colHeader: string,
      rawText: string,
      bannerScale: bigint,
    ) => {
      const ov = detectRowScaleOverride(rowLabel);
      const parsed = parseFinancialNumber(rawText, { locale: "US" })!;
      const valMicro = ov === 1n ? parsed.displayedValueMicro : parsed.displayedValueMicro * bannerScale;
      return {
        id: `c-${rowIndex}-${colIndex}`,
        page: 1,
        rowIndex,
        colIndex,
        rowLabel,
        colHeader,
        rawText,
        parsed: { ...parsed, valueMicro: valMicro, scaleMultiplier: ov === 1n ? 1n : bannerScale },
        appliedScale: ov === 1n ? 1n : bannerScale,
        scaleSource: ov === 1n ? ("row_override" as const) : ("banner" as const),
        isSubtotal: false,
        isTotal: false,
        underlineKind: "none" as const,
        extractionConfidence: "EXACT" as const,
        bbox: { page: 1, x: 100, y: 100 + rowIndex * 14, w: 60, h: 10, pageWidth: 612, pageHeight: 792 },
      };
    };

    const pdf: PdfExtractionResult = {
      fileName: "mismatched_scale_music.pdf",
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
          title: "Music Catalog Valuation ($ in billions)",
          bannerScale: 1_000_000_000n,
          headers: ["Metric", "FY2026"],
          rows: [
            { rowIndex: 0, label: "Net Publisher's Share (NPS)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(0, 1, "Net Publisher's Share (NPS)", "FY2026", "0.08", 1_000_000_000n)] },
            { rowIndex: 1, label: "Catalog Fair Value", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(1, 1, "Catalog Fair Value", "FY2026", "1.28", 1_000_000_000n)] },
            { rowIndex: 2, label: "Total Catalog Debt", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(2, 1, "Total Catalog Debt", "FY2026", "0.48", 1_000_000_000n)] },
            { rowIndex: 3, label: "Operative NAV", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(3, 1, "Operative NAV", "FY2026", "0.80", 1_000_000_000n)] },
            { rowIndex: 4, label: "Diluted Shares (in millions)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(4, 1, "Diluted Shares (in millions)", "FY2026", "400.0", 1_000_000_000n)] },
            { rowIndex: 5, label: "Operative NAV per Share ($)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(5, 1, "Operative NAV per Share ($)", "FY2026", "2.00", 1_000_000_000n)] },
          ],
        },
        {
          id: "t2",
          page: 1,
          title: "Catalog Schedule ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Catalog", "Annual NPS ($K)", "Fair Value ($K)"],
          rows: [
            {
              rowIndex: 0,
              label: "Rock Classics",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mkCell(0, 1, "Rock Classics", "Annual NPS ($K)", "40,000", 1_000_000n),
                mkCell(0, 2, "Rock Classics", "Fair Value ($K)", "640,000", 1_000_000n),
              ],
            },
            {
              rowIndex: 1,
              label: "Pop Classics",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mkCell(1, 1, "Pop Classics", "Annual NPS ($K)", "40,000", 1_000_000n),
                mkCell(1, 2, "Pop Classics", "Fair Value ($K)", "640,000", 1_000_000n),
              ],
            },
          ],
        },
      ],
      narrativeClaims: [],
    };
    const rep = runMusicCatalogAudit(pdf);
    expect(rep.metrics.dilutedShares).toBeCloseTo(400_000_000, 0);
    expect(rep.checks.find((c) => c.id === "MUS-09B")?.status).toBe("PASS");
    expect(rep.metrics.scheduleSumNps).toBeCloseTo(80_000_000, 0);
    expect(rep.metrics.scheduleSumFairValue).toBeCloseTo(1_280_000_000, 0);
    expect(rep.checks.find((c) => c.id === "MUS-10A")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.id === "MUS-10B")?.status).toBe("PASS");
  });

  test("RT171-07, RT171-08, RT171-09 & RT171-11: Mining Royalty rejected, Song-Rights w/ SaaS footnote accepted, Negative decay message clean, Headerless row-1 $2000M retained, Unformatted decimals > 0.35 & 1-catalog concentration flagged", async () => {
    // Mining Royalty Streaming rejected as INCOMPLETE
    const miningWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Gold Mining Royalty",
          rows: [
            ["Gold Mining Royalty & Streaming Portfolio ($M)", "FY2026"],
            ["Net Smelter Return (NSR) Royalty", 90],
            ["Streaming Royalties", 50],
            ["Operative NAV", 1200],
            ["Catalog Fair Value", 1500],
            ["Total Debt", 300],
          ],
        },
      ]),
      "gold_royalty.xlsx",
    );
    expect(runMusicCatalogAudit(miningWb).overallStatus).toBe("INCOMPLETE");

    // Valid Song-Rights model with "SaaS" footnote + headerless row-1 $2000M + unformatted decimals > 0.35 + negative decay + 1-catalog 100% concentration
    const songWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Song Rights Publishing",
          rows: [
            ["Catalog Fair Value", 2000, "($M)"],
            ["Streaming Royalties", 55],
            ["Performance Royalties", 45],
            ["Gross Royalty Revenue", 100],
            ["Net Publisher's Share (NPS)", 100],
            ["Streaming Share", 0.55],
            ["Total Catalog Debt", 800],
            ["Catalog LTV", 0.40],
            ["Annual Catalog Decay Rate (%)", -2.5],
            ["Footnote", "Benchmarked against SaaS ARR multiples in note 9."],
          ],
        },
        {
          name: "Repertoire",
          rows: [
            ["Catalog Name", "Annual NPS", "Fair Value"],
            ["Sole Mega Catalog", 100, 2000],
          ],
        },
      ]),
      "song_rights.xlsx",
    );
    const rep = runMusicCatalogAudit(songWb);
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.metrics.catalogFairValue).toBeCloseTo(2_000_000_000, 0);
    expect(rep.metrics.streamingSharePct).toBeCloseTo(55.0, 2);
    expect(rep.metrics.catalogLtvPct).toBeCloseTo(40.0, 2);
    const mus06 = rep.checks.find((c) => c.id === "MUS-06");
    expect(mus06?.status).toBe("FAIL");
    expect(mus06?.detail).toContain("INVALID NEGATIVE DECAY RATE");
    expect(mus06?.detail).not.toContain("exceeds 15.0%");
    const mus10c = rep.checks.find((c) => c.id === "MUS-10C");
    expect(mus10c?.status).toBe("FAIL");
    expect(mus10c?.actualValue).toBeCloseTo(100.0, 1);
  });
});
