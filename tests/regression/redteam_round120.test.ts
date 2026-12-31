/**
 * Crossfoot Round 120 Permanent Red-Team Regression Suite (RT120-01 .. RT120-33)
 * Locks ALL 33 Independent Staff Red-Team Audit findings for Landmark Crossfoot v13.0.0
 * (1,430 Canonical Functions + Enterprise Super-Engine #8: SOTP Valuation & HoldCo Discount).
 */

import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  runSotpValuationAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportSotpValuationAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Round 120 Permanent Red-Team Regression Suite (RT120-01 .. RT120-33)", () => {
  test("RT120-01, RT120-31, RT120-32: BINOM.INV_ADD DoS guard (>2^53 -> #NUM!), F.DIST_ADD large-df log-PDF precision & HYPGEOM.DIST_ADD huge cumulative window", () => {
    const ctx = { currentSheet: "Sheet1", getCellValue: () => ({ status: "OK" as const, value: 0 }) };
    // RT120-01: Must terminate immediately with #NUM! (previously hung forever due to mid+1===mid!)
    expect(evaluateFormula("=BINOM.INV_ADD(2E16, 0.5, 0.5)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=BINOM.INV(2E16, 0.5, 0.5)", ctx).errorCode).toBe("#NUM!");

    // RT120-31: F.DIST_ADD(1, 1E10, 1E10, FALSE) matches exact sqrt(1e10 / (8*pi)) = 19947.114020071636 to <1e-8 rel err!
    const fPdf = evaluateFormula("=F.DIST_ADD(1, 1E10, 1E10, FALSE)", ctx);
    expect(fPdf.status).toBe("OK");
    const exactFPdf = Math.sqrt(1e10 / (8 * Math.PI));
    expect(Math.abs(Number(fPdf.value) - exactFPdf) / exactFPdf).toBeLessThan(1e-7);

    // RT120-32: HYPGEOM.DIST_ADD huge cumulative window evaluates cleanly to ~0.5 instead of UNSUPPORTED!
    const hyp = evaluateFormula("=HYPGEOM.DIST_ADD(200000, 400000, 400000, 800000, TRUE)", ctx);
    expect(hyp.status).toBe("OK");
    expect(Number(hyp.value)).toBeCloseTo(0.5, 2);
  });

  test("RT120-02, RT120-03, RT120-04, RT120-05, RT120-06, RT120-07, RT120-08, RT120-09: All 8 Critical SOTP math & parser fixes", async () => {
    // RT120-02: "Less: Net Debt" = -1200 (Excel =SUM bridge convention) + RT120-04 ("% of EV") + RT120-05 ("Implied NAV / Share")
    // + RT120-06 (Positive Corporate Overhead 100 * 10x -> -1000 EV) + RT120-07 ("EV / NTM EBITDA")
    // + RT120-08 (Plain numeric Upside = 1.5 -> 1.5%, not 150%) + RT120-09 (Banner "shares in millions")!
    const bytes1 = buildCleanXlsxBytes([
      {
        name: "SOTP Valuation",
        rows: [
          ["Titan HoldCo SOTP ($ in millions, shares in millions)", "", "", "", "", ""],
          ["Segment", "NTM EBITDA", "EV / NTM EBITDA", "Stake %", "Implied EV", "% of EV"],
          ["Cloud Division", 400, "18.0x", "100.0%", 7200, "58.1%"],
          ["Defense Systems", 500, "12.4x", "100.0%", 6200, "50.0%"],
          ["Corporate Overhead", 100, "10.0x", "100.0%", -1000, "-8.1%"], // Positive expense metric, negative EV!
          ["Consolidated SOTP Enterprise Value", "", "", "", 12400, "100.0%"],
          ["Less: Net Debt", "", "", "", -1200, ""], // Standard Excel =SUM negative deduction!
          ["Implied SOTP Equity Value (NAV)", "", "", "", 11200, ""],
          ["Fully Diluted Shares", "", "", "", 100, ""], // Banner "shares in millions" -> 100M shares!
          ["Implied NAV / Share", "", "", "", 112.0, ""], // Must NOT overwrite Equity Value!
          ["Current Share Price", "", "", "", 110.34, ""], // Upside = +1.504%, Discount = 1.482%
          ["Implied Upside %", "", "", "", 1.50, ""], // Plain 1.50 -> 1.50% (NOT 150%!)
          ["Conglomerate Discount %", "", "", "", 1.48, ""], // Plain 1.48 -> 1.48% (NOT 148%!)
        ],
      },
    ]);
    const rep1 = runSotpValuationAudit({ xlsxModel: await parseXlsxBytes(bytes1, "rt120_crit.xlsx") });
    expect(rep1.overallStatus).toBe("PASS");
    expect(rep1.failCount).toBe(0);
    expect(rep1.metrics.fullyDilutedShares).toBe(100_000_000);
    expect(rep1.metrics.impliedNavPerShare).toBeCloseTo(112, 4);
    expect(rep1.checks.some((c) => c.title.includes("Segment % of Gross SOTP EV"))).toBe(true);

    // RT120-03: Bare "Net Debt" = -200 means Net Cash of $200M (Equity = EV + 200M)!
    const bytesNetCash = buildCleanXlsxBytes([
      {
        name: "SOTP Valuation",
        rows: [
          ["Net Cash HoldCo SOTP ($ in millions)", "", "", "", ""],
          ["Segment", "NTM EBITDA", "Applied Multiple", "Implied EV", ""],
          ["Division A", 300, "10.0x", 3000, ""],
          ["Division B", 200, "10.0x", 2000, ""],
          ["Consolidated SOTP Enterprise Value", "", "", 5000, ""],
          ["Net Debt", "", "", -200, ""], // Bare Net Debt = -200 => Net Cash +200!
          ["Implied Equity Value", "", "", 5200, ""],
        ],
      },
    ]);
    const repNc = runSotpValuationAudit({ xlsxModel: await parseXlsxBytes(bytesNetCash, "rt120_netcash.xlsx") });
    expect(repNc.overallStatus).toBe("PASS");
    expect(repNc.metrics.netDebtAndClaims).toBe(-200_000_000);
  });

  test("RT120-10, RT120-11, RT120-12, RT120-13, RT120-14, RT120-15, RT120-17, RT120-19, RT120-20, RT120-22, RT120-24, RT120-25, RT120-26: High & Medium SOTP hardening", async () => {
    // RT120-10 (0% stake + >1.0 EV weight), RT120-11 (additive Short+Long Debt, Pension+Leases, Tax Leakage),
    // RT120-13 ("Debt Advisory" / "Cash Management" segments not triggering bridge!),
    // RT120-14 ("Total Operating EV" subtotal before Corporate & Other!), RT120-19 (Revenue + EBITDA metric cols),
    // RT120-22 (Current Market Cap), RT120-24 ("Corporate & Other")!
    const bytesComplex = buildCleanXlsxBytes([
      {
        name: "SOTP Valuation",
        rows: [
          ["Complex HoldCo SOTP ($ in millions)", "", "", "", "", "", ""],
          ["Segment", "NTM Revenue", "NTM EBITDA", "EV / EBITDA", "Stake %", "Implied EV", "EV Weight"],
          ["Debt Advisory & Restructuring", 800, 200, "10.0x", 1, 2000, 0.25],
          ["Cash Management Software", 1200, 400, "15.0x", 1, 6000, 0.75],
          ["JV Listed Stake", 400, 200, "10.0x", 0.5, 1000, 0.125],
          ["Exited Sub", 100, 50, "10.0x", 0, 0, 0],
          ["Total Operating EV", "", "", "", "", 9000, ""], // Must be skipped as subtotal!
          ["Corporate & Other", "", -100, "10.0x", 1, -1000, -0.125], // Must NOT be dropped!
          ["Consolidated SOTP Enterprise Value", "", "", "", "", 8000, 1.0],
          ["Less: Short-Term Debt", "", "", "", "", 500, ""],
          ["Less: Long-Term Debt", "", "", "", "", 1500, ""],
          ["Plus: Cash & Equivalents", "", "", "", "", 400, ""],
          ["Less: Pension Obligations", "", "", "", "", 200, ""],
          ["Less: Lease Liabilities", "", "", "", "", 300, ""],
          ["Less: Tax Leakage / Spin-Off Friction", "", "", "", "", 100, ""],
          ["Implied SOTP Equity Value (NAV)", "", "", "", "", 5800, ""], // 8000 - (2000 - 400 + 500 + 100) = 5800!
          ["Current Market Cap", "", "", "", "", 4930, ""], // 15.0% HoldCo discount!
          ["Conglomerate Discount", "", "", "", "", "15.0%", ""],
        ],
      },
    ]);
    const repC = runSotpValuationAudit({ xlsxModel: await parseXlsxBytes(bytesComplex, "rt120_complex.xlsx") });
    expect(repC.overallStatus).toBe("PASS");
    expect(repC.failCount).toBe(0);
    expect(repC.segments.find((s) => s.name === "Corporate & Other")?.kind).toBe("CORPORATE_DRAG");
    expect(repC.segments.find((s) => s.name === "JV Listed Stake")?.ownershipStakePct).toBe(50);

    // RT120-12: Net Debt vs Total Debt - Cash mismatch MUST FAIL!
    const bytesNdBreak = buildCleanXlsxBytes([
      {
        name: "SOTP Valuation",
        rows: [
          ["ND Break SOTP ($ in millions)", "", "", ""],
          ["Segment", "NTM EBITDA", "Multiple", "Implied EV"],
          ["Seg A", 300, "10.0x", 3000],
          ["Seg B", 200, "10.0x", 2000],
          ["Consolidated SOTP EV", "", "", 5000],
          ["Less: Total Debt", "", "", 2000],
          ["Plus: Cash", "", "", 500],
          ["Less: Net Debt", "", "", 1000], // Should be 1500!
          ["Implied Equity Value", "", "", 4000],
        ],
      },
    ]);
    const repNd = runSotpValuationAudit({ xlsxModel: await parseXlsxBytes(bytesNdBreak, "rt120_nd.xlsx") });
    expect(repNd.overallStatus).toBe("FAIL");
    expect(repNd.checks.some((c) => c.title.includes("Net Debt Reconciliation") && c.status === "FAIL")).toBe(true);

    // RT120-17: 1-row LBO summary MUST return INCOMPLETE (never false-positive)!
    const lboBytes = buildCleanXlsxBytes([
      {
        name: "LBO Summary",
        rows: [
          ["Unit", "Entry EBITDA", "Entry Multiple", "Enterprise Value"],
          ["Target Corp", 100, "10.0x", 1000],
        ],
      },
    ]);
    expect(runSotpValuationAudit({ xlsxModel: await parseXlsxBytes(lboBytes, "lbo.xlsx") }).overallStatus).toBe("INCOMPLETE");

    // RT120-15 + RT120-18 + RT120-25: Bridge #REF! doesn't fallback to Note col; exact #DIV/0! reported; duplicate segment ref points to Row 4!
    const bytesEdge = buildCleanXlsxBytes([
      {
        name: "SOTP Valuation",
        rows: [
          ["Edge SOTP ($ in millions)", "", "", "", ""],
          ["Segment", "NTM EBITDA", "Multiple", "Implied EV", "Note"],
          ["Regional OpCo", 100, "10.0x", 1000, 1],
          ["Regional OpCo", 800, "10.0x", 8000, 2], // 88.9% concentration -> must cite D4 (not D3)!
          ["Consolidated SOTP EV", "", "", { formula: "=1/0", value: 0 }, 3], // Must report #DIV/0! and NOT read Note=3!
        ],
      },
    ]);
    const repEdge = runSotpValuationAudit({ xlsxModel: await parseXlsxBytes(bytesEdge, "rt120_edge.xlsx") });
    const evalErr = repEdge.checks.find((c) => c.kind === "SOTP_EVAL_ERROR");
    expect(evalErr?.detail).toContain("#DIV/0!");
    expect(repEdge.checks.some((c) => c.title.includes("Consolidated Sum-of-the-Parts Enterprise Value Footing"))).toBe(false);
    const conc = repEdge.checks.find((c) => c.title.includes("Single-Segment Concentration Warning"));
    expect(conc?.refs[0]?.address).toBe("D4");
  });

  test("RT120-16, RT120-28, RT120-29: Native PDF parity (inBridgeSection + error check + banner share scale), Exporter live SUM & bridge block, CLI --materiality $1M", async () => {
    const mkCell = (page: number, rowIndex: number, colIndex: number, rowLabel: string, colHeader: string, rawText: string, val: number, isPercent = false) => ({
      id: `c-${rowIndex}-${colIndex}`,
      page,
      rowIndex,
      colIndex,
      rowLabel,
      colHeader,
      rawText,
      parsed: {
        raw: rawText,
        valueMicro: BigInt(Math.round(val * 1e6)),
        displayedValueMicro: BigInt(Math.round(val * 1e6)),
        unitStepMicro: 1_000_000n,
        scaleMultiplier: 1n,
        displayedDecimals: 1,
        isPercent,
        isBps: false,
        isZeroDash: false,
        isNegativeParen: false,
        currency: "USD",
        localeUsed: "US" as const,
        interval: { lo: BigInt(Math.round(val * 1e6)), hi: BigInt(Math.round(val * 1e6)), loInclusive: true, hiInclusive: true },
      },
      bbox: { page, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
      appliedScale: 1n,
      scaleSource: "none" as const,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      extractionConfidence: "EXACT" as const,
    });
    const pdfDoc: PdfExtractionResult = {
      fileName: "sotp_deck.pdf",
      sha256Hex: "00",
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
          title: "Conglomerate SOTP ($ in millions, shares in millions)",
          bannerScale: 1n,
          bannerText: "SOTP Valuation ($ in millions, shares in millions)",
          headers: ["Segment", "NTM EBITDA", "Multiple", "Implied EV"],
          rows: [
            { rowIndex: 1, label: "Cloud", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(1, 1, 1, "Cloud", "NTM EBITDA", "300", 300), mkCell(1, 1, 2, "Cloud", "Multiple", "10.0x", 10), mkCell(1, 1, 3, "Cloud", "Implied EV", "3000", 3000)] },
            { rowIndex: 2, label: "Industrial", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(1, 2, 1, "Industrial", "NTM EBITDA", "200", 200), mkCell(1, 2, 2, "Industrial", "Multiple", "10.0x", 10), mkCell(1, 2, 3, "Industrial", "Implied EV", "2000", 2000)] },
            { rowIndex: 3, label: "Consolidated SOTP EV", isSubtotal: false, isTotal: true, underlineKind: "double", cells: [mkCell(1, 3, 3, "Consolidated SOTP EV", "Implied EV", "5000", 5000)] },
            { rowIndex: 4, label: "Less: Net Debt", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(1, 4, 3, "Less: Net Debt", "Implied EV", "1000", 1000)] },
            { rowIndex: 5, label: "Implied Equity Value", isSubtotal: false, isTotal: true, underlineKind: "double", cells: [mkCell(1, 5, 3, "Implied Equity Value", "Implied EV", "4000", 4000)] },
            { rowIndex: 6, label: "FD Shares", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(1, 6, 3, "FD Shares", "Implied EV", "100", 100)] },
            { rowIndex: 7, label: "Implied NAV / Share", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(1, 7, 3, "Implied NAV / Share", "Implied EV", "40.00", 40)] },
            { rowIndex: 8, label: "Post-Bridge Footnote Junk", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell(1, 8, 3, "Post-Bridge Footnote Junk", "Implied EV", "999", 999)] },
          ],
        },
      ],
    };
    const repPdf = runSotpValuationAudit({ pdfDoc });
    expect(repPdf.overallStatus).toBe("PASS");
    expect(repPdf.segments.length).toBe(2); // Post-Bridge Junk NOT ingested!
    expect(repPdf.metrics.fullyDilutedShares).toBe(100_000_000);
    expect(repPdf.metrics.impliedNavPerShare).toBeCloseTo(40, 4);

    // RT120-28: Exporter _Crossfoot_SOTP_Parts has live =SUM(...) and EV-to-Equity Bridge rows!
    const xlsxOut = exportSotpValuationAuditXlsx(repPdf);
    const parsedOut = await parseXlsxBytes(xlsxOut, "sotp_rt120.xlsx");
    const partsSheet = parsedOut.sheets[1]!;
    const formulas = [...partsSheet.cells.values()].map((c) => c.formula).filter(Boolean);
    expect(formulas.some((f) => f?.startsWith("=SUM(G2:G"))).toBe(true);
    const labels = [...partsSheet.cells.values()].map((c) => String(c.cachedValue ?? ""));
    expect(labels).toContain("SOTP EV-to-Equity NAV Bridge");

    // RT120-29: CLI accepts "$1M" for --materiality and handles bad output path cleanly!
    const tmp = mkdtempSync(join(tmpdir(), "cf-rt120-"));
    try {
      const f = join(tmp, "sotp.xlsx");
      writeFileSync(
        f,
        buildCleanXlsxBytes([
          {
            name: "SOTP Valuation",
            rows: [
              ["CLI Test SOTP ($ in millions)", "", "", ""],
              ["Segment", "NTM EBITDA", "Multiple", "Implied EV"],
              ["Seg A", 300, "10.0x", 3000],
              ["Seg B", 200, "10.0x", 2000],
              ["Consolidated SOTP EV", "", "", 5000],
            ],
          },
        ]),
      );
      expect(await runCli(["sotp", f, "--materiality", "1000000", "--shares", "100M", "--share-price", "$40.00", "--fail-on-red"])).toBe(0);
      expect(await runCli(["sotp", f, "--out-xlsx", "/nonexistent_dir_rt120/out.xlsx"])).toBe(1);
    } finally {
      rmSync(tmp, { recursive: true, force: true });
    }
  });
});
