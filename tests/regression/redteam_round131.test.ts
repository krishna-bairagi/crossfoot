import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  detectRowScaleOverride,
  parseFinancialNumber,
  renderAblBorrowingBaseMarkdown,
  runAblBorrowingBaseAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportAblBorrowingBaseAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Round 131 Permanent Red-Team Regression Suite (RT131-01 .. RT131-20) — ABL BBC Super-Engine #19 & 1,540 Canonical Fns", () => {
  test("RT131-01 + RT131-20(CLI): crossfoot abl accepts --min-avail-pct, --dominion-pct, --max-dilution-pct and rejects non-ISO RMB", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf_rt131_cli_"));
    try {
      const bytes = buildCleanXlsxBytes([
        {
          name: "ABL",
          rows: [
            ["Line Item ($M)", "Current"],
            ["Gross Accounts Receivable", 100],
            ["Total Ineligible AR", 10],
            ["Eligible AR", 90],
            ["AR Advance Rate (%)", { value: 0.85, styleIdx: 4 }],
            ["AR Borrowing Base Availability", 76.5],
            ["Net Borrowing Base", 76.5],
            ["Total Commitment", 100],
            ["Effective Line Cap", 76.5],
            ["Total Utilization", 50],
            ["Excess Availability", 26.5],
          ],
        },
      ]);
      const inPath = join(dir, "bbc.xlsx");
      writeFileSync(inPath, bytes);
      const rcOk = await runCli([
        "abl",
        inPath,
        "--min-avail-pct",
        "20",
        "--dominion-pct",
        "12.5",
        "--max-dilution-pct",
        "4",
        "--currency",
        "CNY",
        "--fail-on-red",
      ]);
      expect(rcOk).toBe(0);
      const rcRmb = await runCli(["abl", inPath, "--currency", "RMB"]);
      expect(rcRmb).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("RT131-02 + RT131-06 + RT131-14: bps (n/10000), plain decimal strings with % numFmt, and unformatted small percentages (1.2 -> 1.2%)", async () => {
    // 50 bps = 0.50% (NOT 50%!)
    const bytes = buildCleanXlsxBytes([
      {
        name: "ABL_BPS",
        rows: [
          ["Line Item", "Amount"],
          ["Gross Accounts Receivable", 10_000_000],
          ["Total Ineligible AR", 1_000_000],
          ["Eligible AR", 9_000_000],
          ["AR Advance Rate (%)", { value: 0.85, styleIdx: 4 }],
          ["AR Borrowing Base Availability", 7_650_000],
          ["Gross Billings", 10_000_000],
          ["Credit Memos & Returns", 50_000],
          ["AR Dilution Rate (%)", "50 bps"],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(bytes, "bps.xlsx");
    // Also verify RT131-06: string "0.85" with % numFmt stays 85%, NOT 0.85%!
    const sh = wb.sheets[0]!;
    const rateCell = sh.cells.get("B5")!;
    rateCell.cachedValue = "0.85";
    rateCell.evaluatedValue = "0.85";
    rateCell.numFmt = "0.00%";
    const rep = runAblBorrowingBaseAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.dilutionRatePct).toBeCloseTo(0.5, 4);
    expect(rep.metrics.arAdvanceRatePct).toBeCloseTo(85, 4);

    // RT131-14: Unformatted numeric 1.2 on AR Dilution Rate stays 1.2%, NOT 120%!
    const bytes2 = buildCleanXlsxBytes([
      {
        name: "ABL_DIL",
        rows: [
          ["Line Item", "Amount"],
          ["Gross Accounts Receivable", 10_000_000],
          ["Total Ineligible AR", 1_000_000],
          ["Eligible AR", 9_000_000],
          ["Gross Billings", 10_000_000],
          ["Credit Memos & Returns", 120_000],
          ["AR Dilution Rate (%)", 1.2],
        ],
      },
    ]);
    const wb2 = await parseXlsxBytes(bytes2, "dil.xlsx");
    const rep2 = runAblBorrowingBaseAudit({ xlsxModel: wb2 });
    expect(rep2.overallStatus).toBe("PASS");
    expect(rep2.metrics.dilutionRatePct).toBeCloseTo(1.2, 4);
  });

  test("RT131-03: PDF multi-table scale isolation, per-table periodMap & no appliedScale double-scaling", () => {
    const mkRow = (idx: number, label: string, rawText: string, appliedScale = 1n, bannerScale = 1n) => {
      const parsed = parseFinancialNumber(rawText, { bannerScale })!;
      return {
        rowIndex: idx,
        label,
        isSubtotal: false,
        isTotal: false,
        underlineKind: "none" as const,
        cells: [
          {
            id: `p-${idx}`,
            page: 1,
            rowIndex: idx,
            colIndex: 1,
            rowLabel: label,
            colHeader: "Current",
            rawText,
            parsed,
            bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
            appliedScale,
            scaleSource: (appliedScale > 1n ? "banner" : "none") as "banner" | "none",
            isSubtotal: false,
            isTotal: false,
            underlineKind: "none" as const,
            extractionConfidence: "EXACT" as const,
          },
        ],
      };
    };
    const pdfDoc: PdfExtractionResult = {
      fileName: "multi_table_bbc.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 2,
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
          title: "AR Borrowing Base ($ in Millions)",
          bannerScale: 1_000_000n,
          headers: ["Line Item", "Amount"],
          rows: [
            mkRow(1, "Gross Accounts Receivable", "10.00", 1_000_000n, 1_000_000n),
            mkRow(2, "Total Ineligible AR", "2.00", 1_000_000n, 1_000_000n),
            mkRow(3, "Eligible AR", "8.00", 1_000_000n, 1_000_000n),
          ],
        },
        {
          id: "t2",
          page: 2,
          title: "Unscaled Availability Summary",
          bannerScale: 1n,
          headers: ["Line Item", "Amount"],
          rows: [
            // Inline $M suffix on cell while scaleNum=1 AND label has ($M) -> must NOT double-scale to $10T!
            mkRow(1, "Total Commitment ($M)", "$10M", 1_000_000n, 1n),
            mkRow(2, "Net Borrowing Base", "6,800,000", 1n, 1n),
            mkRow(3, "Effective Line Cap", "6,800,000", 1n, 1n),
            mkRow(4, "Total Utilization", "4,000,000", 1n, 1n),
            mkRow(5, "Excess Availability", "2,800,000", 1n, 1n),
          ],
        },
      ],
    };
    const rep = runAblBorrowingBaseAudit({ pdfDoc });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.totalCommitment).toBeCloseTo(10_000_000, 0);
    expect(rep.metrics.netBorrowingBase).toBeCloseTo(6_800_000, 0);
    expect(rep.metrics.excessAvailability).toBeCloseTo(2_800_000, 0);
  });

  test("RT131-04 + RT131-05 + RT131-16: 3D range rejection, ARRAYFORMULA broadcast on all 8 scalar *_ADD & FTEST_ADD boolean/Infinity/volatile parity", () => {
    const map = new Map<string, number | boolean | null>([
      ["S!A1", 0.45],
      ["S!A2", 0.55],
      ["S!B1", 8.4],
      ["S!B2", 10],
      ["S!B3", 20],
      ["S!C1", 12],
      ["S!C2", 18],
      ["S!C3", 30],
      ["S!K1", Infinity],
      ["S!K2", 10],
      ["S!K3", 20],
    ]);
    const ctx = {
      currentSheet: "S",
      getCellValue: (sheet: string, col: number, row: number) => {
        const colL = String.fromCharCode(64 + col);
        const v = map.get(`${sheet}!${colL}${row}`);
        return { status: "OK" as const, value: v ?? null };
      },
    };

    // RT131-04: 3D ranges must NEVER silently ignore S2!
    for (const f of [
      "=BETADIST_ADD(S:S2!A1:A1,2.5,3.5)",
      "=BETAINV_ADD(S:S2!A1:A1,2.5,3.5)",
      "=CHIDIST_ADD(S:S2!B1:B1,5)",
      "=CHIINV_ADD(S:S2!A1:A1,5)",
      "=FDIST_ADD(S:S2!B1:B1,4,9)",
      "=FINV_ADD(S:S2!A1:A1,4,9)",
      "=TDIST_ADD(S:S2!B1:B1,14,2)",
      "=TINV_ADD(S:S2!A1:A1,14)",
    ]) {
      expect(evaluateFormula(f, ctx).errorCode).toBe("#VALUE!");
    }
    expect(evaluateFormula("=FTEST_ADD(S:S2!B1:B3,S!C1:C3)", ctx).status).toBe("UNSUPPORTED");

    // RT131-05: ARRAYFORMULA broadcasting works on all 8 scalar *_ADD functions!
    for (const f of [
      "=ARRAYFORMULA(BETADIST_ADD(S!A1:A2,2.5,3.5))",
      "=ARRAYFORMULA(BETAINV_ADD(S!A1:A2,2.5,3.5))",
      "=ARRAYFORMULA(CHIDIST_ADD(S!B1:B2,5))",
      "=ARRAYFORMULA(CHIINV_ADD(S!A1:A2,5))",
      "=ARRAYFORMULA(FDIST_ADD(S!B1:B2,4,9))",
      "=ARRAYFORMULA(FINV_ADD(S!A1:A2,4,9))",
      "=ARRAYFORMULA(TDIST_ADD(S!B1:B2,14,2))",
      "=ARRAYFORMULA(TINV_ADD(S!A1:A2,14))",
    ]) {
      const r = evaluateFormula(f, ctx);
      expect(r.status).toBe("OK");
      expect(r.matrix?.length).toBe(2);
    }

    // RT131-16: FTEST_ADD matrix with boolean element ignores boolean (matches cell range), Infinity returns #NUM!, scalar boolean returns #VALUE!
    expect(evaluateFormula("=FTEST_ADD(VSTACK(TRUE,10,20),S!C1:C3)", ctx).status).toBe("OK");
    expect(evaluateFormula("=FTEST_ADD(TRUE,S!C1:C3)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=FTEST_ADD(S!K1:K3,S!C1:C3)", ctx).errorCode).toBe("#NUM!");
  });

  test("RT131-07 + RT131-18 + RT131-19: Unlabeled primary skips EUR secondary, HK$ numFmt not USD, and warnings surfaced in Markdown & .xlsx", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "AR_BBC",
        rows: [
          ["Collateral", "Current"],
          ["Gross Accounts Receivable", 10_000_000],
          ["Total Ineligible AR", 2_000_000],
          ["Eligible AR", 8_000_000],
          ["AR Advance Rate (%)", { value: 0.85, styleIdx: 4 }],
          ["AR Borrowing Base Availability", 6_800_000],
        ],
      },
      {
        name: "Inv_EUR",
        rows: [
          ["Inventory (€)", "Current"],
          ["Gross Inventory", 5_000_000],
          ["Total Ineligible Inventory", 1_000_000],
          ["Eligible Inventory", 4_000_000],
          ["Inventory Cost Advance Rate (%)", { value: 0.65, styleIdx: 4 }],
          ["Inventory Borrowing Base Availability", 2_600_000],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(bytes, "mixed_ccy.xlsx");
    const rep = runAblBorrowingBaseAudit({ xlsxModel: wb });
    expect(rep.warnings.length).toBeGreaterThanOrEqual(1);
    expect(rep.metrics.inventoryAvailability).toBeUndefined();
    const md = renderAblBorrowingBaseMarkdown(rep);
    expect(md).toContain("## Warnings / Scope Notes");
    expect(md).toContain("Skipped secondary sheet");
    const xlsxBytes = exportAblBorrowingBaseAuditXlsx(rep);
    const outWb = await parseXlsxBytes(xlsxBytes, "out.xlsx");
    const auditSh = outWb.sheets[0]!;
    // Live COUNTA must still equal exact check count (not counting appended warning rows!)
    expect(auditSh.cells.get("B8")?.evaluatedValue).toBe(rep.checks.length);
    const allTexts = Array.from(auditSh.cells.values()).map((c) => String(c.cachedValue ?? ""));
    expect(allTexts.some((t) => t.includes("Skipped secondary sheet"))).toBe(true);

    // RT131-18: HK$ custom numFmt should detect HKD, not USD!
    const hkBytes = buildCleanXlsxBytes([
      {
        name: "HK_BBC",
        rows: [
          ["Line Item", "Amount"],
          ["Gross Accounts Receivable", 10_000_000],
          ["Total Ineligible AR", 2_000_000],
          ["Eligible AR", 8_000_000],
        ],
      },
    ]);
    const hkWb = await parseXlsxBytes(hkBytes, "hk.xlsx");
    hkWb.sheets[0]!.cells.get("B2")!.numFmt = "[$HK$-C04]#,##0";
    const hkRep = runAblBorrowingBaseAudit({ xlsxModel: hkWb });
    expect(hkRep.metrics.currency).toBe("HKD");
  });

  test("RT131-08 + RT131-09 + RT131-10 + RT131-11: Hyphenated Ineligible AR subtypes, Appraised NOLV Value exclusion, decimal.ts guard & Col-A index labels", async () => {
    // RT131-10: decimal.ts must NOT strip monetary scale from dollar NOLV lines!
    expect(detectRowScaleOverride("Inventory Appraised NOLV")).toBeUndefined();
    expect(detectRowScaleOverride("Total Appraised NOLV")).toBeUndefined();
    expect(detectRowScaleOverride("Appraised NOLV (%)")).toBe(1n);

    // RT131-08 + RT131-09 + RT131-11 combined in one workbook
    const bytes = buildCleanXlsxBytes([
      {
        name: "Indexed_BBC",
        rows: [
          ["Ref", "Collateral Schedule", "Current"],
          ["(a)", "Gross Accounts Receivable", 10_000_000],
          ["(b)", "Past Due >90 Days", 500_000],
          ["(c)", "Ineligible AR - Government", 300_000],
          ["(d)", "Ineligible AR - Retention", 200_000],
          ["(e)", "Total Ineligible AR", 1_000_000],
          ["(f)", "Eligible AR", 9_000_000],
          ["(g)", "Gross Inventory", 8_000_000],
          ["(h)", "Appraised NOLV Value", 5_600_000],
          ["(i)", "Appraised NOLV (%)", { value: 0.7, styleIdx: 4 }],
          ["(j)", "NOLV Advance Factor (%)", { value: 0.85, styleIdx: 4 }],
          ["(k)", "Inventory Cost Advance Rate (%)", { value: 0.65, styleIdx: 4 }],
          ["(l)", "Total Ineligible Inventory", 1_000_000],
          ["(m)", "Eligible Inventory", 7_000_000],
          ["(n)", "Inventory Borrowing Base Availability", 4_165_000],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(bytes, "indexed.xlsx");
    const rep = runAblBorrowingBaseAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.totalIneligibleAr).toBeCloseTo(1_000_000, 0);
    expect(rep.metrics.invNolvPct).toBeCloseTo(70, 2);
    expect(rep.metrics.inventoryAvailability).toBeCloseTo(4_165_000, 0);
  });

  test("RT131-12 + RT131-13 + RT131-15 + RT131-20: Overadvance checks ExcessAvail% & caps grade to F, missing Dominion% does not false-FAIL 12.5%, negative sublimit/rate>100% FAIL, non-ABL BS returns INCOMPLETE", async () => {
    // RT131-12 + RT131-20: Overadvance verifies falsified +25% Excess Avail % AND caps score <= 40 (F)!
    const oaBytes = buildCleanXlsxBytes([
      {
        name: "OA",
        rows: [
          ["Line Item", "Current"],
          ["Net Borrowing Base", 10_000_000],
          ["Total Commitment", 15_000_000],
          ["Effective Line Cap", 10_000_000],
          ["Total Utilization", 11_200_000],
          ["Excess Availability", -1_200_000],
          ["Excess Availability (%)", { value: 0.25, styleIdx: 4 }],
        ],
      },
    ]);
    const oaRep = runAblBorrowingBaseAudit({ xlsxModel: await parseXlsxBytes(oaBytes, "oa.xlsx") });
    expect(oaRep.checks.some((c) => c.title.includes("Excess Availability (%)") && c.status === "FAIL")).toBe(true);
    expect(oaRep.metrics.ablScore).toBeLessThanOrEqual(40);
    expect(oaRep.metrics.ablGrade).toBe("F");

    // RT131-13: Missing Dominion % with 12.5% trigger + floor should NOT false-FAIL against assumed 10%!
    const domBytes = buildCleanXlsxBytes([
      {
        name: "DOM125",
        rows: [
          ["Line Item", "Current"],
          ["Net Borrowing Base", 76_500_000],
          ["Total Commitment", 100_000_000],
          ["Effective Line Cap", 76_500_000],
          ["Total Utilization", 40_000_000],
          ["Excess Availability", 36_500_000],
          ["Cash Dominion Trigger Floor", 5_000_000],
          ["Springing Cash Dominion Trigger", 9_562_500],
        ],
      },
    ]);
    const domRep = runAblBorrowingBaseAudit({ xlsxModel: await parseXlsxBytes(domBytes, "dom.xlsx") });
    expect(domRep.overallStatus).toBe("PASS");

    // RT131-15: Negative sublimits & >100% Inventory Cost Advance Rate must FAIL domain guards!
    const badDomBytes = buildCleanXlsxBytes([
      {
        name: "BAD",
        rows: [
          ["Line Item", "Current"],
          ["Gross Accounts Receivable", 10_000_000],
          ["Total Ineligible AR", 1_000_000],
          ["Eligible AR", 9_000_000],
          ["AR Sublimit", -5_000_000],
          ["Inventory Cost Advance Rate (%)", 150],
          ["Inventory Sublimit", -3_000_000],
        ],
      },
    ]);
    const badDomRep = runAblBorrowingBaseAudit({ xlsxModel: await parseXlsxBytes(badDomBytes, "bad.xlsx") });
    expect(badDomRep.overallStatus).toBe("FAIL");
    expect(badDomRep.checks.some((c) => c.title.includes("AR Sublimit Domain Guard") && c.status === "FAIL")).toBe(true);
    expect(badDomRep.checks.some((c) => c.title.includes("Inventory Cost Advance Rate Domain Guard") && c.status === "FAIL")).toBe(true);
    expect(badDomRep.checks.some((c) => c.title.includes("Inventory Sublimit Domain Guard") && c.status === "FAIL")).toBe(true);

    // RT131-20: Generic corporate balance sheet with Total Reserves + Revolver + FCCR must return INCOMPLETE (not false-positive PASS)!
    const bsBytes = buildCleanXlsxBytes([
      {
        name: "BalanceSheet",
        rows: [
          ["Account", "FY25"],
          ["Total Accounts Receivable", 50_000_000],
          ["Total Reserves", 2_000_000],
          ["Revolver Loans Balance", 15_000_000],
          ["Total Commitments", 40_000_000],
          ["Fixed Charge Coverage Ratio", 2.4],
        ],
      },
    ]);
    const bsRep = runAblBorrowingBaseAudit({ xlsxModel: await parseXlsxBytes(bsBytes, "bs.xlsx") });
    expect(bsRep.overallStatus).toBe("INCOMPLETE");
  });
});
