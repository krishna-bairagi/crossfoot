/**
 * HISTORIC Crossfoot v19.0.0 — 65th Enterprise Super-Engine (Institutional Central-Counterparty [CCP] Clearinghouse Initial-Margin, Default-Fund & PFMI Cover-2 Stress Engine)
 * + HISTORIC 2,000 CANONICAL FORMULA FUNCTIONS (COM.MICROSOFT.{MROUND,MULTINOMIAL,QUOTIENT,SERIESSUM,SQRTPI,ISEVEN,ISODD,ERF,ERFC,ENCODEURL})!
 */

import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  detectRowScaleOverride,
  parseFinancialNumber,
  renderCcpClearingMarkdown,
  runCcpClearingAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportCcpClearingAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("HISTORIC v19.0.0 — CCP Clearinghouse Cover-2 Stress Engine (#65) & 2,000 Canonical Functions", () => {
  test("1. Clean Tier-1 QCCP SwapClear / Derivatives Clearinghouse disclosure passes all PFMI/EMIR proofs & exports live-formula 2-tab .xlsx", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const bytes = buildCleanXlsxBytes([
      {
        name: "CCP_Cover2_Waterfall",
        rows: [
          ["GlobalClear SwapClear CCP — PFMI / EMIR Quarterly Risk Disclosure ($ in millions)", "Q4 2026"],
          ["Total Initial Margin", 48000],
          ["Skin-in-the-Game (SITG)", 200],
          ["Mutualized Default Fund", 4800],
          ["Total Prefunded Resources", { formula: "=SUM(B2:B4)", value: 53000 }],
          ["Cover-2 Stress Loss", 4000],
          ["Cover-2 Stress Coverage (%)", { formula: "=(B3+B4)/B6", value: 1.25, styleIdx: 4 }],
          ["Minimum Regulatory Capital", 500],
          ["SITG to Capital (%)", { formula: "=B3/B8", value: 0.40, styleIdx: 4 }],
          ["IM Backtest Coverage (%)", { value: 0.997, styleIdx: 4 }],
          ["APC Margin Buffer (%)", { value: 0.28, styleIdx: 4 }],
          ["Qualifying Liquid Resources", 15000],
          ["Cover-2 Peak Liquidity Need", 12000],
          ["QLR Cover-2 Coverage (%)", { formula: "=B12/B13", value: 1.25, styleIdx: 4 }],
        ],
      },
      {
        name: "Clearing_Members",
        rows: [
          ["Clearing Member", "Credit Rating", "Initial Margin ($M)", "Default Fund ($M)", "Stress Exposure ($M)"],
          ["Apex Bank Clearing", "AA-", 9600, 900, 2100],
          ["Meridian Securities GCM", "A+", 8400, 850, 1900],
          ["Horizon Derivatives Bank", "A+", 8000, 800, 1700],
          ["Continental Clearing Corp", "AA", 7600, 780, 1600],
          ["Pacific Prime Clearing", "A", 7400, 750, 1500],
          ["Nordic Clearing Bank", "AA-", 7000, 720, 1400],
          ["Total Clearing Members", "—", { formula: "=SUM(C2:C7)", value: 48000 }, { formula: "=SUM(D2:D7)", value: 4800 }, "—"],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "globalclear_ccp_q4.xlsx");
    const rep = runCcpClearingAudit(wb);

    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.metrics.ccpScore).toBe(100);
    expect(rep.metrics.ccpGrade).toBe("A+");
    expect(rep.metrics.totalPrefundedResources).toBe(53_000_000_000);
    expect(rep.metrics.cover2CoveragePct).toBeCloseTo(125.0, 2);
    expect(rep.metrics.sitgToCapitalPct).toBeCloseTo(40.0, 2);
    expect(rep.metrics.imBacktestCoveragePct).toBeCloseTo(99.7, 2);
    expect(rep.metrics.qlrCover2Pct).toBeCloseTo(125.0, 2);
    expect(rep.metrics.memberCount).toBe(6);

    const ids = new Set(rep.checks.map((c) => c.id));
    for (const id of ["CCP-01A", "CCP-02A", "CCP-02", "CCP-03A", "CCP-03", "CCP-04", "CCP-04B", "CCP-05A", "CCP-05", "CCP-06A", "CCP-06B", "CCP-06C"]) {
      expect(ids.has(id)).toBe(true);
    }

    const md = renderCcpClearingMarkdown(rep, { clientName: "GlobalClear SwapClear", engagementPeriod: "Q4 2026" });
    expect(md).toContain("CCP Clearinghouse Initial-Margin");
    expect(md).toContain("GlobalClear SwapClear");

    const outBytes = exportCcpClearingAuditXlsx(rep, { clientName: "GlobalClear SwapClear" });
    const parsedOut = await parseXlsxBytes(outBytes, "ccp_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_CCP_Audit", "_Crossfoot_CCP_Members"]);
    const auditSh = parsedOut.sheets[0]!;
    expect(auditSh.cells.get("B10")?.evaluatedValue).toBe(rep.checks.length);
    expect(auditSh.cells.get("B11")?.evaluatedValue).toBe(rep.passCount);
    expect(auditSh.cells.get("B14")?.evaluatedValue).toBe("PASS");
    const memSh = parsedOut.sheets[1]!;
    expect(memSh.cells.get("C8")?.evaluatedValue).toBe(48_000_000_000);
    expect(memSh.cells.get("D8")?.evaluatedValue).toBe(4_800_000_000);
  });

  test("2. Under-capitalized CCP catches waterfall break, Cover-2 < 100% breach, SITG < 25% EMIR breach, IM backtest < 99%, APC < 15%, QLR < 100%, systemic member concentration & formula error", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Stressed_CCP",
          rows: [
            ["Regional Derivatives Clearinghouse — PFMI Disclosure ($M)", "Q4 2026"],
            ["Total Initial Margin", 10000],
            ["Skin-in-the-Game (SITG)", 50], // 10% of 500M capital < 25% EMIR FAIL
            ["Mutualized Default Fund", 1000],
            ["Total Prefunded Resources", 12000], // break vs 11050
            ["Cover-2 Stress Loss", 1200], // (1050/1200) = 87.5% < 100% PFMI FAIL
            ["Minimum Regulatory Capital", 500],
            ["IM Backtest Coverage (%)", { value: 0.982, styleIdx: 4 }], // < 99% FAIL
            ["APC Margin Buffer (%)", { value: 0.10, styleIdx: 4 }], // < 15% FAIL
            ["Qualifying Liquid Resources", 1800],
            ["Cover-2 Peak Liquidity Need", 2000], // 90% < 100% PFMI P7 FAIL
            ["Broken Formula", { formula: "=1/0" }],
          ],
        },
        {
          name: "Members",
          rows: [
            ["Clearing Member", "Initial Margin ($M)", "Default Fund ($M)"],
            ["GiantBank GCM", 6000, 600], // 60% concentration > 30% FAIL; sum DF 900 vs 1000 FAIL; sum IM 9000 vs 10000 FAIL
            ["SmallBank GCM", 3000, 300],
          ],
        },
      ]),
      "stressed_ccp.xlsx",
    );
    const rep = runCcpClearingAudit(wb);
    expect(rep.overallStatus).toBe("FAIL");
    const byId = new Map(rep.checks.map((c) => [c.id, c]));
    for (const id of ["CCP-ERR", "CCP-01A", "CCP-02", "CCP-03", "CCP-04", "CCP-04B", "CCP-05", "CCP-06A", "CCP-06B", "CCP-06C"]) {
      expect(byId.get(id)?.status).toBe("FAIL");
    }
    expect(rep.metrics.ccpScore).toBeLessThanOrEqual(40);
  });

  test("3. PDF CCP Clearinghouse extraction, detectRowScaleOverride exemptions & non-CCP INCOMPLETE guard", () => {
    const mkRow = (rowIndex: number, label: string, rawText: string, bannerScale: bigint = 1_000_000n) => {
      const ov = detectRowScaleOverride(label);
      const scale = ov === 1n ? 1n : bannerScale;
      const parsed = parseFinancialNumber(rawText, { locale: "US", bannerScale: scale, allowYearLikeNumber: true })!;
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
            colHeader: "Q4 2026",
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

    const pdf: PdfExtractionResult = {
      fileName: "qccp_pfmi_disclosure.pdf",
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
          title: "EuroClear Derivatives CCP — PFMI Quantitative Disclosure ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Metric", "Q4 2026"],
          rows: [
            mkRow(0, "Total Initial Margin", "20000"),
            mkRow(1, "Skin-in-the-Game (SITG)", "150"),
            mkRow(2, "Mutualized Default Fund", "2350"),
            mkRow(3, "Total Prefunded Resources", "22500"),
            mkRow(4, "Cover-2 Stress Loss", "2000"),
            mkRow(5, "Minimum Regulatory Capital", "400"),
            mkRow(6, "IM Backtest Coverage (%)", "99.6%"),
            mkRow(7, "Qualifying Liquid Resources", "6000"),
            mkRow(8, "Cover-2 Peak Liquidity Need", "5000"),
          ],
        },
      ],
      narrativeClaims: [],
    };
    const rep = runCcpClearingAudit(pdf);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.cover2CoveragePct).toBeCloseTo(125.0, 2);
    expect(rep.metrics.sitgToCapitalPct).toBeCloseTo(37.5, 2);
    expect(detectRowScaleOverride("Cover-2 Stress Coverage (%)")).toBe(1n);
    expect(detectRowScaleOverride("IM Backtest Coverage (%)")).toBe(1n);
    expect(detectRowScaleOverride("APC Margin Buffer (%)")).toBe(1n);
    expect(detectRowScaleOverride("Mutualized Default Fund ($M)")).toBeUndefined();

    const other: PdfExtractionResult = {
      fileName: "grocery.pdf",
      sha256Hex: "1".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      allNumericCells: [],
      warnings: [],
      tables: [{ id: "t0", page: 1, title: "Produce", bannerScale: 1n, headers: ["Item", "Qty"], rows: [mkRow(0, "Apples", "20", 1n)] }],
      narrativeClaims: [],
    };
    expect(runCcpClearingAudit(other).overallStatus).toBe("INCOMPLETE");
  });

  test("4. CLI 'crossfoot ccp' writes live-formula .xlsx + memo, honors --json & --fail-on-red, rejects bad flags", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v190-cli-"));
    try {
      const inPath = join(dir, "ccp_model.xlsx");
      const outXlsx = join(dir, "ccp_audit.xlsx");
      const outMemo = join(dir, "ccp_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "CCP",
            rows: [
              ["QCCP PFMI Cover-2 Risk Model ($M)", "Q4 2026"],
              ["Total Initial Margin", 15000],
              ["Skin-in-the-Game (SITG)", 120],
              ["Mutualized Default Fund", 2380],
              ["Total Prefunded Resources", 17500],
              ["Cover-2 Stress Loss", 2000],
              ["Minimum Regulatory Capital", 300],
              ["IM Backtest Coverage (%)", { value: 0.996, styleIdx: 4 }],
              ["APC Margin Buffer (%)", { value: 0.25, styleIdx: 4 }],
              ["Qualifying Liquid Resources", 5500],
              ["Cover-2 Peak Liquidity Need", 4500],
            ],
          },
        ]),
      );

      const rc = await runCli([
        "ccp",
        inPath,
        "--min-cover2-pct",
        "115",
        "--min-sitg-pct",
        "25",
        "--min-im-conf-pct",
        "99.5",
        "--max-member-share-pct",
        "20",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--json",
        "--fail-on-red",
      ]);
      expect(rc).toBe(0);
      expect(readFileSync(outMemo, "utf-8")).toContain("CCP Clearinghouse Initial-Margin");
      const parsedOut = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "ccp_audit.xlsx");
      expect(parsedOut.sheets[0]?.cells.get("B14")?.evaluatedValue).toBe("PASS");

      expect(await runCli(["ccp", inPath, "--bad-flag", "1"])).toBe(1);
      expect(await runCli(["ccp", inPath, "--min-cover2-pct", "50"])).toBe(1);
      expect(await runCli(["ccp", inPath, "--out-xlsx", inPath])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. HISTORIC 2,000th CANONICAL FUNCTION: All 10 new v19.0.0 COM.MICROSOFT.* handlers + single-pass memoization + ARRAYFORMULA broadcast + error guards", () => {
    let volCalls = 0;
    const ctx: EvalContext = {
      currentSheet: "Sheet1",
      getCellValue: (_s, col, row) => {
        if (col === 1 && row === 1) return { status: "OK", value: 2 };
        if (col === 1 && row === 2) return { status: "OK", value: 3 };
        if (col === 1 && row === 3) return { status: "OK", value: 1 };
        if (col === 1 && row === 4) return { status: "OK", value: 4 };
        if (col === 2 && row === 1) return { status: "OK", value: 42 };
        if (col === 2 && row === 2) return { status: "OK", value: 43 };
        return { status: "OK", value: 0 };
      },
      resolveDefinedName: (name) => {
        if (name.toUpperCase() === "VOL_COEFFS") {
          volCalls++;
          return "A1:A4";
        }
        return undefined;
      },
    };

    expect(evaluateFormula("=COM.MICROSOFT.MROUND(47,5)", ctx)).toMatchObject({ status: "OK", value: 45 });
    expect(evaluateFormula("=COM.MICROSOFT.MULTINOMIAL(3,4,2)", ctx)).toMatchObject({ status: "OK", value: 1260 });
    expect(evaluateFormula("=COM.MICROSOFT.QUOTIENT(89,7)", ctx)).toMatchObject({ status: "OK", value: 12 });
    expect(evaluateFormula("=COM.MICROSOFT.SERIESSUM(3,0,1,VOL_COEFFS)", ctx)).toMatchObject({ status: "OK", value: 128 });
    expect(volCalls).toBe(1);
    expect(Number(evaluateFormula("=COM.MICROSOFT.SQRTPI(16)", ctx).value)).toBeCloseTo(Math.sqrt(16 * Math.PI), 12);
    expect(evaluateFormula("=COM.MICROSOFT.ISEVEN(42)", ctx)).toMatchObject({ status: "OK", value: true });
    expect(evaluateFormula("=COM.MICROSOFT.ISODD(43)", ctx)).toMatchObject({ status: "OK", value: true });
    expect(Number(evaluateFormula("=COM.MICROSOFT.ERF(0.75)", ctx).value)).toBeCloseTo(0.7111556336535152, 12);
    expect(Number(evaluateFormula("=COM.MICROSOFT.ERFC(0.75)", ctx).value)).toBeCloseTo(0.28884436634648486, 12);
    expect(evaluateFormula('=COM.MICROSOFT.ENCODEURL("Crossfoot v19 & 2000/2027")', ctx)).toMatchObject({ status: "OK", value: "Crossfoot%20v19%20%26%202000%2F2027" });

    // Defined-name range on MULTINOMIAL
    expect(evaluateFormula("=COM.MICROSOFT.MULTINOMIAL(VOL_COEFFS)", ctx)).toMatchObject({ status: "OK", value: 12600 });

    // ARRAYFORMULA broadcast & 3D ref error guards
    expect(evaluateFormula("=SUM(ARRAYFORMULA(COM.MICROSOFT.QUOTIENT(B1:B2,5)))", ctx)).toMatchObject({ status: "OK", value: 16 }); // 8 + 8
    expect(evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.ISEVEN(B1:B2))", ctx).matrix).toEqual([[true], [false]]);
    expect(evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.MROUND(Sheet1:Sheet2!B1:B2,5))", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.MROUND(10,-5)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=COM.MICROSOFT.QUOTIENT(10,0)", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula("=COM.MICROSOFT.SQRTPI(-1)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
  });
});
