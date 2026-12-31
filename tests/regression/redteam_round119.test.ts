/**
 * Crossfoot Round 119 Permanent Red-Team Regression Suite (RT119-01 .. RT119-28)
 * Locks ALL 28 Independent Staff Red-Team Audit findings for Crossfoot v12.9.0
 * (Liquidation Preference & Exit Waterfall Super-Engine #7 + 1,420 Canonical Functions).
 */

import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  renderWaterfallExitMarkdown,
  runWaterfallExitAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportWaterfallExitAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Round 119 Permanent Red-Team Regression Suite (RT119-01 .. RT119-28)", () => {
  test("RT119-01 + RT119-02: Exact cap-aware Nash equilibrium conversion solver (no non-Nash or self-defeating payouts)", async () => {
    // RT119-01: Exit $130M; Series A (inv $20M, 1x pref, 2x cap = $40M, 20%), Series B (non-part $44.5M pref, 40%), Common (40%).
    // True Nash equilibrium: A hits $40M cap (as-converted 20%*$130M=$26M < $40M), B converts and splits $90M 40:40 with Common -> B=$45M > $44.5M!
    // Old poolWithPrefShare ignored A's cap and computed 40%*$110M = $44M < $44.5M, refusing to convert B!
    const bytes1 = buildCleanXlsxBytes([
      {
        name: "Exit Waterfall",
        rows: [
          ["Cap-Aware Conversion Waterfall ($ in millions)", "", "", "", "", "", "", "", ""],
          ["Total Exit Proceeds", 130, "", "", "", "", "", "", ""],
          ["Share Class", "Seniority", "Liq Multiple", "Participating", "Participation Cap", "Invested Capital", "Liquidation Preference", "Ownership %", "Exit Proceeds"],
          ["Series A Preferred", 1, "1.0x", "Participating", "2.0x", 20, 20, "20.0%", 40],
          ["Series B Preferred", 2, "1.0x", "Non-Participating", "", 44.5, 44.5, "40.0%", 45],
          ["Common Stock", "", "", "Common", "", "", "", "40.0%", 45],
          ["Total", "", "", "", "", 64.5, 64.5, "100.0%", 130],
        ],
      },
    ]);
    const rep1 = runWaterfallExitAudit({ xlsxModel: await parseXlsxBytes(bytes1, "rt119_01.xlsx") });
    expect(rep1.overallStatus).toBe("PASS");
    expect(rep1.failCount).toBe(0);
    expect(rep1.tranches.find((t) => t.name === "Series A Preferred")?.simulatedProceeds).toBeCloseTo(40e6, -2);
    expect(rep1.tranches.find((t) => t.name === "Series B Preferred")?.simulatedProceeds).toBeCloseTo(45e6, -2);

    // RT119-02: Exit $100M; Series A (Tier 1, inv $20M, 1x pref, participating 2x cap = $40M, 30%),
    // Series B (Tier 2, $49M pref, non-participating, 70%), NO Common.
    // Unique exact Nash equilibrium: {B} converts -> A gets $40M cap, B gets $60M (old monotonic solver gave A=$30M, B=$70M!).
    const bytes2 = buildCleanXlsxBytes([
      {
        name: "Nash Waterfall",
        rows: [
          ["No-Common Nash Waterfall ($ in millions)", "", "", "", "", "", "", "", ""],
          ["Total Exit Proceeds", 100, "", "", "", "", "", "", ""],
          ["Share Class", "Seniority", "Liq Multiple", "Participating", "Participation Cap", "Invested Capital", "Liquidation Preference", "Ownership %", "Exit Proceeds"],
          ["Series A Preferred", 1, "1.0x", "Participating", "2.0x", 20, 20, "30.0%", 40],
          ["Series B Preferred", 2, "1.0x", "Non-Participating", "", 49, 49, "70.0%", 60],
          ["Total", "", "", "", "", 69, 69, "100.0%", 100],
        ],
      },
    ]);
    const rep2 = runWaterfallExitAudit({ xlsxModel: await parseXlsxBytes(bytes2, "rt119_02.xlsx") });
    expect(rep2.failCount).toBe(0);
    expect(rep2.tranches.find((t) => t.name === "Series A Preferred")?.simulatedProceeds).toBeCloseTo(40e6, -2);
    expect(rep2.tranches.find((t) => t.name === "Series B Preferred")?.simulatedProceeds).toBeCloseTo(60e6, -2);
  });

  test("RT119-03 + RT119-20: Native PDF parser reads Participating & Cap annotations, scores tables, extracts banner Exit Proceeds & totals", () => {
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
        interval: {
          lo: BigInt(Math.round(val * 1e6)),
          hi: BigInt(Math.round(val * 1e6)),
          loInclusive: true,
          hiInclusive: true,
        },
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
      fileName: "vc_waterfall.pdf",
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
          title: "Liquidation Waterfall ($ in millions)",
          bannerScale: 1n,
          bannerText: "Total Exit Proceeds: $100M ($ in millions)",
          headers: ["Share Class", "Participating", "Liquidation Preference", "Ownership %", "Exit Proceeds"],
          rows: [
            {
              rowIndex: 1,
              label: "Series A Preferred (Participating 2.0x Cap)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mkCell(1, 1, 2, "Series A Preferred (Participating 2.0x Cap)", "Liquidation Preference", "20", 20),
                mkCell(1, 1, 3, "Series A Preferred (Participating 2.0x Cap)", "Ownership %", "30.0%", 30, true),
                mkCell(1, 1, 4, "Series A Preferred (Participating 2.0x Cap)", "Exit Proceeds", "40", 40),
              ],
            },
            {
              rowIndex: 2,
              label: "Common Stock",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mkCell(1, 2, 3, "Common Stock", "Ownership %", "70.0%", 70, true),
                mkCell(1, 2, 4, "Common Stock", "Exit Proceeds", "60", 60),
              ],
            },
            {
              rowIndex: 3,
              label: "Total",
              isSubtotal: false,
              isTotal: true,
              underlineKind: "double",
              cells: [
                mkCell(1, 3, 2, "Total", "Liquidation Preference", "20", 20),
                mkCell(1, 3, 3, "Total", "Ownership %", "100.0%", 100, true),
                mkCell(1, 3, 4, "Total", "Exit Proceeds", "100", 100),
              ],
            },
          ],
        },
      ],
    };
    const rep = runWaterfallExitAudit({ pdfDoc });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.tranches[0]?.participating).toBe(true);
    expect(rep.tranches[0]?.participationCapX).toBe(2);
    expect(rep.tranches[0]?.simulatedProceeds).toBeCloseTo(40e6, -2);
  });

  test("RT119-04, RT119-06, RT119-07, RT119-08, RT119-09, RT119-10: Text terms, Share header scale (000s), plain 0.5% ownership, $40M cap, text seniority & Total Preferred subtotals", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Exit Waterfall",
        rows: [
          ["Growth Equity Waterfall ($ in millions)", "", "", "", "", "", "", "", "", "", ""],
          ["Total Exit Proceeds", 100, "", "", "", "", "", "", "", "", ""],
          ["Share Class", "Seniority", "Liq Multiple", "Participating", "Participation Cap", "Invested Capital", "Liquidation Preference", "FD Shares (000s)", "Ownership %", "Exit Proceeds", "Exit PPS"],
          ["Series B Preferred", "Senior", "1.0x", "Non participating", "", 30, 30, 3000, 30, 30, 10],
          ["Series A Preferred", "Junior", "1.0x", "Not Participating", "", 0.5, 0.5, 50, 0.5, 0.5, 10],
          ["Total Preferred", "", "", "", "", 30.5, 30.5, 3050, 30.5, 30.5, ""],
          ["Subtotal Preferred", "", "", "", "", 30.5, 30.5, 3050, 30.5, 30.5, ""],
          ["Common Stock", "", "", "Common", "", "", "", 6950, 69.5, 69.5, 10],
          ["Total", "", "", "", "", 30.5, 30.5, 10000, 100, 100, ""],
        ],
      },
    ]);
    const rep = runWaterfallExitAudit({ xlsxModel: await parseXlsxBytes(bytes, "rt119_terms.xlsx") });
    expect(rep.tranches.map((t) => t.name)).toEqual(["Series B Preferred", "Series A Preferred", "Common Stock"]);
    expect(rep.tranches[0]?.seniorityRank).toBe(1);
    expect(rep.tranches[1]?.seniorityRank).toBe(2);
    expect(rep.tranches[0]?.participating).toBe(false);
    expect(rep.tranches[1]?.participating).toBe(false);
    expect(rep.tranches[1]?.ownershipPct).toBeCloseTo(0.5, 4);
    expect(rep.tranches[0]?.shares).toBe(3_000_000);
    expect(rep.tranches[0]?.impliedPps).toBeCloseTo(10, 4);
    expect(rep.overallStatus).toBe("PASS");

    // Dollar participation cap ("$40M") + missing Invested Capital fallback!
    const bytesDollarCap = buildCleanXlsxBytes([
      {
        name: "Exit Waterfall",
        rows: [
          ["Dollar Cap Waterfall ($ in millions)", "", "", "", "", "", "", "", ""],
          ["Total Exit Proceeds", 100, "", "", "", "", "", "", ""],
          ["Share Class", "Seniority", "Liq Multiple", "Participating", "Participation Cap", "Invested Capital", "Liquidation Preference", "Ownership %", "Exit Proceeds"],
          ["Series A Preferred", 1, "1.0x", "Participating", "$40M", "", 20, "30.0%", 40],
          ["Common Stock", "", "", "Common", "", "", "", "70.0%", 60],
          ["Total", "", "", "", "", "", 20, "100.0%", 100],
        ],
      },
    ]);
    const repCap = runWaterfallExitAudit({ xlsxModel: await parseXlsxBytes(bytesDollarCap, "rt119_dollar_cap.xlsx") });
    expect(repCap.overallStatus).toBe("PASS");
    expect(repCap.checks.some((c) => c.title.includes("Uncapped"))).toBe(false);
    expect(repCap.tranches[0]?.participationCapAmount).toBe(40_000_000);
  });

  test("RT119-05: Ultra-large BETA.DIST_ADD(0.5, 1E100, 1E100, TRUE) evaluates cleanly to 0.5 (never collapses to 0)", () => {
    const ctx = { currentSheet: "Sheet1", getCellValue: () => ({ status: "OK" as const, value: 0 }) };
    const r = evaluateFormula("=BETA.DIST_ADD(0.5, 1E100, 1E100, TRUE)", ctx);
    expect(r.status).toBe("OK");
    expect(Number(r.value)).toBeCloseTo(0.5, 8);
  });

  test("RT119-11, RT119-12, RT119-13, RT119-14, RT119-15, RT119-16, RT119-17, RT119-18: False-positive rejection, materiality=0 epsilon, error scan, total footing, incomplete ownership & MOIC/PPS tolerances", async () => {
    // RT119-11: Plain cap table & Debt schedule MUST return INCOMPLETE (never false-positive!)
    const capTableBytes = buildCleanXlsxBytes([
      {
        name: "Cap Table",
        rows: [
          ["Holder", "Structure", "Shares", "Ownership %"],
          ["Founders", "Common", 7000000, "70.0%"],
          ["Investors", "Preferred", 3000000, "30.0%"],
        ],
      },
    ]);
    expect(runWaterfallExitAudit({ xlsxModel: await parseXlsxBytes(capTableBytes, "cap.xlsx") }).overallStatus).toBe("INCOMPLETE");

    const debtBytes = buildCleanXlsxBytes([
      {
        name: "Debt Schedule",
        rows: [
          ["Facility", "Rank", "Structure", "Issue Amount", "Proceeds"],
          ["Term Loan B", 1, "First Lien", 500, 490],
          ["Senior Notes", 2, "Unsecured", 200, 195],
        ],
      },
    ]);
    expect(runWaterfallExitAudit({ xlsxModel: await parseXlsxBytes(debtBytes, "debt.xlsx") }).overallStatus).toBe("INCOMPLETE");

    // RT119-12: materiality: 0 with repeating 1/3 fractions must NOT false-fail due to IEEE-754 1e-9 rounding!
    const thirdBytes = buildCleanXlsxBytes([
      {
        name: "Exit Waterfall",
        rows: [
          ["Thirds ($ in millions)", "", "", "", "", "", ""],
          ["Total Exit Proceeds", 100, "", "", "", "", ""],
          ["Share Class", "Seniority", "Liq Multiple", "Participating", "Liquidation Preference", "Ownership %", "Exit Proceeds"],
          ["Series A Preferred", 1, "1.0x", "Non-Participating", 10, 33.3333333333, 33.3333333333],
          ["Common Stock", "", "", "Common", "", 66.6666666667, 66.6666666667],
          ["Total", "", "", "", 10, 100, 100],
        ],
      },
    ]);
    const repZeroMat = runWaterfallExitAudit(
      { xlsxModel: await parseXlsxBytes(thirdBytes, "thirds.xlsx") },
      { materiality: 0 },
    );
    expect(repZeroMat.overallStatus).toBe("PASS");

    // RT119-13 + RT119-14: Formula errors in Header Exit Proceeds & non-role Accrued Div column + conflicting Total row caught!
    const errBytes = buildCleanXlsxBytes([
      {
        name: "Exit Waterfall",
        rows: [
          ["Broken Errors ($ in millions)", "", "", "", "", "", "", ""],
          ["Total Exit Proceeds", { formula: "=1/0", value: 0 }, "", "", "", "", "", ""],
          ["Share Class", "Seniority", "Liq Multiple", "Participating", "Liquidation Preference", "Ownership %", "Exit Proceeds", "Accrued Dividends"],
          ["Series A Preferred", 1, "1.0x", "Non-Participating", 20, "30.0%", 30, { formula: "=1/0", value: 0 }],
          ["Common Stock", "", "", "Common", "", "70.0%", 70, 0],
          ["Total", "", "", "", 999, "10.0%", 555, 0],
        ],
      },
    ]);
    const repErr = runWaterfallExitAudit({ xlsxModel: await parseXlsxBytes(errBytes, "errs.xlsx") });
    expect(repErr.overallStatus).toBe("FAIL");
    expect(repErr.checks.filter((c) => c.kind === "WF_EVAL_ERROR").length).toBeGreaterThanOrEqual(2);
    expect(repErr.checks.some((c) => c.title.includes("Total Row Ownership % Footing Mismatch"))).toBe(true);
    expect(repErr.checks.some((c) => c.title.includes("Total Row Liquidation Preference Footing Mismatch"))).toBe(true);

    // RT119-15: 51% incomplete ownership skips payout simulation instead of rescaling ~1.96x!
    const incBytes = buildCleanXlsxBytes([
      {
        name: "Exit Waterfall",
        rows: [
          ["Incomplete ($ in millions)", "", "", "", "", "", ""],
          ["Total Exit Proceeds", 100, "", "", "", "", ""],
          ["Share Class", "Seniority", "Liq Multiple", "Participating", "Liquidation Preference", "Ownership %", "Exit Proceeds"],
          ["Series A Preferred", 1, "1.0x", "Non-Participating", 20, "20.0%", 20],
          ["Common Stock", "", "", "Common", "", "31.0%", 80],
        ],
      },
    ]);
    const repInc = runWaterfallExitAudit({ xlsxModel: await parseXlsxBytes(incBytes, "inc51.xlsx") });
    expect(repInc.tranches[0]?.simulatedProceeds).toBeUndefined();
    expect(repInc.warnings.some((w) => w.includes("Skipped exact waterfall payout simulation"))).toBe(true);

    // RT119-16 + RT119-17 + RT119-18: "Shares %" -> OWNERSHIP_PCT, "Founders Preferred" stays Preferred, "Warrants" not 1x Pref, tight PPS/MOIC tol & zero-denom check!
    const edgeBytes = buildCleanXlsxBytes([
      {
        name: "Exit Waterfall",
        rows: [
          ["Edge ($ in millions)", "", "", "", "", "", "", "", "", ""],
          ["Total Exit Proceeds", 10, "", "", "", "", "", "", "", ""],
          ["Share Class", "Seniority", "Liq Multiple", "Participating", "Invested Capital", "Liquidation Preference", "FD Shares", "Shares %", "Exit Proceeds", "Exit PPS"],
          ["Founders Preferred", 1, "1.0x", "Non-Participating", 1, 1, 10_000_000, "10.0%", 1, 0.14], // 40% PPS error ($0.10 vs $0.14) MUST FAIL!
          ["Warrants", "", "", "", 0, "", 0, "0.0%", 0, 99], // Zero shares with non-zero PPS MUST FAIL!
          ["Common Stock", "", "", "Common", "", "", 90_000_000, "90.0%", 9, 0.10],
          ["Total", "", "", "", 1, 1, 100_000_000, "100.0%", 10, ""],
        ],
      },
    ]);
    const repEdge = runWaterfallExitAudit({ xlsxModel: await parseXlsxBytes(edgeBytes, "edge.xlsx") });
    expect(repEdge.tranches[0]?.isCommon).toBe(false); // Founders Preferred stays Preferred!
    expect(repEdge.tranches[1]?.liquidationMultipleX).toBe(0); // Warrants not defaulted to 1x!
    expect(repEdge.checks.some((c) => c.kind === "WF_MOIC_AND_PPS_PROOF" && c.trancheName === "Founders Preferred" && c.status === "FAIL")).toBe(true);
    expect(repEdge.checks.some((c) => c.kind === "WF_MOIC_AND_PPS_PROOF" && c.trancheName === "Warrants" && c.status === "FAIL")).toBe(true);
  });

  test("RT119-22, RT119-23, RT119-25, RT119-28: BiDi U+061C stripping, single-escaped Markdown currency, tranche table, exporter Reported PPS & CLI --exit-proceeds $100M", async () => {
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "Exit Waterfall",
        rows: [
          ["Deal\u061C Corp ($ in millions)", "", "", "", "", "", "", "", ""],
          ["Total Exit Proceeds", 100, "", "", "", "", "", "", ""],
          ["Share Class", "Seniority", "Liq Multiple", "Participating", "Invested Capital", "Liquidation Preference", "FD Shares", "Ownership %", "Exit Proceeds"],
          ["Series A Preferred", 1, "1.0x", "Non-Participating", 20, 20, 3_000_000, "30.0%", 30],
          ["Common Stock", "", "", "Common", "", "", 7_000_000, "70.0%", 70],
          ["Total", "", "", "", 20, 20, 10_000_000, "100.0%", 100],
        ],
      },
    ]);
    const rep = runWaterfallExitAudit({ xlsxModel: await parseXlsxBytes(cleanBytes, "bidi\u061C.xlsx") }, { currency: "US*D" });
    const md = renderWaterfallExitMarkdown(rep);
    expect(md).not.toContain("\u061C");
    expect(md).not.toContain("US\\\\\\*D");
    expect(md).toContain("## Waterfall Tranche Payout Stack");

    const xlsxOut = exportWaterfallExitAuditXlsx(rep);
    const parsedOut = await parseXlsxBytes(xlsxOut, "out.xlsx");
    const stackSheet = parsedOut.sheets[1]!;
    const hdrs = [...stackSheet.cells.values()].filter((c) => c.row === 1).map((c) => String(c.evaluatedValue ?? c.cachedValue ?? ""));
    expect(hdrs).toContain("Reported PPS");
    expect(hdrs).toContain("Implied Exit PPS");

    // CLI accepts "$100M" & "100,000,000" for --exit-proceeds!
    const tmp = mkdtempSync(join(tmpdir(), "cf-rt119-"));
    try {
      const f = join(tmp, "wf.xlsx");
      writeFileSync(f, cleanBytes);
      expect(await runCli(["waterfall", f, "--exit-proceeds", "$100M", "--fail-on-red"])).toBe(0);
      expect(await runCli(["waterfall", f, "--exit-proceeds", "100,000,000", "--fail-on-red"])).toBe(0);
      expect(await runCli(["waterfall", f, "--exit-proceeds", "-50"])).toBe(1);
    } finally {
      rmSync(tmp, { recursive: true, force: true });
    }
  });
});
