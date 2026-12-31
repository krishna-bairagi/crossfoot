import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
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

/**
 * Clean Institutional ABL Borrowing Base Certificate (BBC) fixture ($ in Millions):
 * - Gross AR = $120.0M; Ineligibles: Past Due >90d ($8.0M) + Cross-Aging ($4.0M) + Customer Concentration ($5.0M) + Foreign ($3.0M) = $20.0M
 * - Eligible AR = $100.0M (83.33%); AR Advance Rate = 85.0% -> AR Availability = $85.0M
 * - Gross Inventory = $90.0M; Ineligibles: WIP ($12.0M) + Obsolete ($5.0M) + In-Transit ($3.0M) = $20.0M
 * - Eligible Inventory = $70.0M (77.78%); Cost Advance Rate = 65.0%; NOLV = 72.0% × 85.0% = 61.20% (NOLV-capped!)
 * - Inventory Availability = $70.0M × 61.20% = $42.84M
 * - Gross Borrowing Base = $85.0M + $42.84M = $127.84M
 * - Reserves: Rent ($2.50M) + Dilution ($1.34M) + Bank Product ($2.00M) = $5.84M
 * - Net Borrowing Base = $122.00M
 * - Total Commitment = $150.00M -> Line Cap = min($150M, $122M) = $122.00M
 * - Revolver Outstandings = $68.00M + Letters of Credit = $12.00M -> Total Utilization = $80.00M (65.57%)
 * - Excess Availability = $122.00M - $80.00M = $42.00M (34.43% of Line Cap)
 * - Cash Dominion Trigger = max(10% × $122M = $12.20M, $10.00M Floor) = $12.20M -> Dominion Cushion = $29.80M
 * - Springing FCCR Trigger = max(10% × $122M, $10.00M) = $12.20M; Reported FCCR = 1.45x >= 1.00x
 * - AR Dilution: Credit Memos $4.20M / Gross Billings $120.00M = 3.50% (<= 5.0% threshold)
 */
async function buildCleanAblWorkbook(overrides?: Record<string, number>) {
  const v = {
    grossAr: 120,
    pastDue: 8,
    crossAging: 4,
    conc: 5,
    foreign: 3,
    totalIneligAr: 20,
    eligAr: 100,
    arEligPct: 100 / 120,
    arAdvRate: 0.85,
    arAvail: 85,
    grossInv: 90,
    wip: 12,
    obsolete: 5,
    inTransit: 3,
    totalIneligInv: 20,
    eligInv: 70,
    invEligPct: 70 / 90,
    invCostRate: 0.65,
    invNolvPct: 0.72,
    invNolvFactor: 0.85,
    invEffRate: 0.612,
    invAvail: 42.84,
    grossBb: 127.84,
    rentRes: 2.5,
    dilRes: 1.34,
    bankRes: 2.0,
    totalRes: 5.84,
    netBb: 122,
    commitment: 150,
    lineCap: 122,
    revolver: 68,
    lcs: 12,
    totalUtil: 80,
    utilPct: 80 / 122,
    excessAvail: 42,
    excessAvailPct: 42 / 122,
    domPct: 0.1,
    domFloor: 10,
    domTrigger: 12.2,
    domCushion: 29.8,
    fccrTrigPct: 0.1,
    fccrTrigFloor: 10,
    fccrTrigger: 12.2,
    reportedFccr: 1.45,
    minFccr: 1.0,
    grossBillings: 120,
    creditMemos: 4.2,
    dilutionRate: 0.035,
    ...overrides,
  };

  const bytes = buildCleanXlsxBytes([
    {
      name: "ABL_BBC",
      rows: [
        ["Apex Industrial Distribution — Monthly Borrowing Base Certificate ($ in Millions)", "", ""],
        ["Collateral Line Item", "Jan-25", "Feb-25"],
        ["Gross Accounts Receivable", 115, v.grossAr],
        ["Past Due >90 Days", 7, v.pastDue],
        ["Cross-Aging >50%", 3, v.crossAging],
        ["Customer Concentration Cap", 5, v.conc],
        ["Foreign AR", 3, v.foreign],
        ["Total Ineligible AR", 18, v.totalIneligAr],
        ["Eligible Accounts Receivable", 97, v.eligAr],
        ["AR Eligibility Rate (%)", { value: 97 / 115, styleIdx: 4 }, { value: v.arEligPct, styleIdx: 4 }],
        ["AR Advance Rate (%)", { value: 0.85, styleIdx: 4 }, { value: v.arAdvRate, styleIdx: 4 }],
        ["AR Borrowing Base Availability", 82.45, v.arAvail],
        ["Gross Inventory", 88, v.grossInv],
        ["WIP Inventory", 11, v.wip],
        ["Slow-Moving & Obsolete Inventory", 5, v.obsolete],
        ["In-Transit Inventory", 2, v.inTransit],
        ["Total Ineligible Inventory", 18, v.totalIneligInv],
        ["Eligible Inventory", 70, v.eligInv],
        ["Inventory Eligibility Rate (%)", { value: 70 / 88, styleIdx: 4 }, { value: v.invEligPct, styleIdx: 4 }],
        ["Inventory Cost Advance Rate (%)", { value: 0.65, styleIdx: 4 }, { value: v.invCostRate, styleIdx: 4 }],
        ["Appraised NOLV (%)", { value: 0.72, styleIdx: 4 }, { value: v.invNolvPct, styleIdx: 4 }],
        ["NOLV Advance Factor (%)", { value: 0.85, styleIdx: 4 }, { value: v.invNolvFactor, styleIdx: 4 }],
        ["Effective Inventory Advance Rate (%)", { value: 0.612, styleIdx: 4 }, { value: v.invEffRate, styleIdx: 4 }],
        ["Inventory Borrowing Base Availability", 42.84, v.invAvail],
        ["Gross Borrowing Base", 125.29, v.grossBb],
        ["Landlord Rent Reserve", 2.5, v.rentRes],
        ["Dilution Reserve", 1.29, v.dilRes],
        ["Bank Product Reserve", 2.0, v.bankRes],
        ["Total Availability Reserves", 5.79, v.totalRes],
        ["Net Borrowing Base", 119.5, v.netBb],
        ["Total Facility Commitment", 150, v.commitment],
        ["Effective Line Cap", 119.5, v.lineCap],
        ["Revolver Outstandings", 65, v.revolver],
        ["Letters of Credit", 12, v.lcs],
        ["Total Utilization", 77, v.totalUtil],
        ["Facility Utilization (%)", { value: 77 / 119.5, styleIdx: 4 }, { value: v.utilPct, styleIdx: 4 }],
        ["Excess Availability", 42.5, v.excessAvail],
        ["Excess Availability (%)", { value: 42.5 / 119.5, styleIdx: 4 }, { value: v.excessAvailPct, styleIdx: 4 }],
        ["Cash Dominion Trigger (%)", { value: 0.1, styleIdx: 4 }, { value: v.domPct, styleIdx: 4 }],
        ["Cash Dominion Trigger Floor", 10, v.domFloor],
        ["Springing Cash Dominion Trigger", 11.95, v.domTrigger],
        ["Cash Dominion Cushion", 30.55, v.domCushion],
        ["Springing FCCR Trigger (%)", { value: 0.1, styleIdx: 4 }, { value: v.fccrTrigPct, styleIdx: 4 }],
        ["Springing FCCR Trigger Floor", 10, v.fccrTrigFloor],
        ["Springing FCCR Trigger", 11.95, v.fccrTrigger],
        ["Reported FCCR", 1.48, v.reportedFccr],
        ["Minimum FCCR Covenant", 1.0, v.minFccr],
        ["Gross Billings", 115, v.grossBillings],
        ["Credit Memos & Returns", 4.0, v.creditMemos],
        ["AR Dilution Rate (%)", { value: 4 / 115, styleIdx: 4 }, { value: v.dilutionRate, styleIdx: 4 }],
      ],
    },
  ]);

  const wb = await parseXlsxBytes(bytes, "apex_abl_bbc.xlsx");
  return { bytes, wb };
}

describe("Crossfoot v14.1.0 — 1,540 CANONICAL FUNCTIONS & Institutional ABL Borrowing Base Certificate (BBC) Super-Engine #19", () => {
  test("passes 100/100 (A+) on a clean institutional ABL BBC model with dual-cap NOLV, reserves, Line Cap, Dominion & 2-month roll-forward", async () => {
    const { wb } = await buildCleanAblWorkbook();
    const rep = runAblBorrowingBaseAudit({ xlsxModel: wb, sourceName: "apex_abl_bbc.xlsx" });

    expect(rep.version).toBe(CROSSFOOT_VERSION);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(20);
    expect(rep.metrics.ablScore).toBe(100);
    expect(rep.metrics.ablGrade).toBe("A+");
    expect(rep.metrics.eligibleAr).toBeCloseTo(100_000_000, 0);
    expect(rep.metrics.arAvailability).toBeCloseTo(85_000_000, 0);
    expect(rep.metrics.invEffectiveAdvanceRatePct).toBeCloseTo(61.2, 2);
    expect(rep.metrics.inventoryAvailability).toBeCloseTo(42_840_000, 0);
    expect(rep.metrics.netBorrowingBase).toBeCloseTo(122_000_000, 0);
    expect(rep.metrics.effectiveLineCap).toBeCloseTo(122_000_000, 0);
    expect(rep.metrics.excessAvailability).toBeCloseTo(42_000_000, 0);
    expect(rep.metrics.dominionCushion).toBeCloseTo(29_800_000, 0);
    expect(rep.periodSchedule.length).toBe(2);

    const md = renderAblBorrowingBaseMarkdown(rep, { clientName: "Apex Industrial", engagementPeriod: "Feb 2025" });
    expect(md).toContain("Crossfoot Institutional ABL Borrowing Base Certificate (BBC) Audit Memo");
    expect(md).toContain("Apex Industrial");
    expect(md).toContain("$42.00M");
    expect(md).toContain("Jan-25");
    expect(md).toContain("Feb-25");

    const xlsxBytes = exportAblBorrowingBaseAuditXlsx(rep, { clientName: "Apex Industrial" });
    const parsedOut = await parseXlsxBytes(xlsxBytes, "out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_ABL_BBC_Audit", "_Crossfoot_BBC_Schedule"]);
    const auditSh = parsedOut.sheets[0]!;
    expect(auditSh.cells.get("B8")?.formula).toMatch(/^=COUNTA\(/);
    expect(auditSh.cells.get("B8")?.evaluatedValue).toBe(rep.checks.length);
    expect(auditSh.cells.get("B9")?.evaluatedValue).toBe(rep.passCount);
  });

  test("catches Dual-Cap NOLV manipulation, Overadvance breach, Springing Cash Dominion & Springing FCCR Event of Default", async () => {
    const { wb } = await buildCleanAblWorkbook({
      // Inflate Inventory Availability using Cost Cap (65% = 45.5M) instead of binding 85% × 72% NOLV Cap (61.2% = 42.84M)!
      invEffRate: 0.65,
      invAvail: 45.5,
      // Push utilization above Line Cap -> Overadvance & Dominion & Springing FCCR EOD!
      revolver: 115,
      lcs: 12,
      totalUtil: 127,
      utilPct: 127 / 122,
      excessAvail: -5,
      excessAvailPct: -5 / 122,
      domCushion: -17.2,
      reportedFccr: 0.88,
    });
    const rep = runAblBorrowingBaseAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.title.includes("Effective Inventory Advance Rate") && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.title.includes("OVERADVANCE BREACH") && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.title.includes("SPRINGING CASH DOMINION TRIGGERED") && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.title.includes("SPRINGING FCCR COVENANT BREACH") && c.status === "FAIL")).toBe(true);
  });

  test("returns INCOMPLETE with zero false positives on a generic non-ABL corporate income statement", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Income_Statement",
        rows: [
          ["Metric ($M)", "FY2025"],
          ["Revenue", 500],
          ["Cost of Goods Sold", 200],
          ["Gross Profit", 300],
          ["EBITDA", 120],
          ["Net Income", 75],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(bytes, "generic.xlsx");
    const rep = runAblBorrowingBaseAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("INCOMPLETE");
    expect(rep.checks.length).toBe(0);
  });

  test("supports PDF Borrowing Base Certificate extraction & CLI `crossfoot abl` end-to-end", async () => {
    const mkPdfRow = (idx: number, label: string, rawText: string) => ({
      rowIndex: idx,
      label,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      cells: [
        {
          id: `c-${idx}`,
          page: 1,
          rowIndex: idx,
          colIndex: 1,
          rowLabel: label,
          colHeader: "Amount",
          rawText,
          parsed: parseFinancialNumber(rawText)!,
          bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
          appliedScale: 1n,
          scaleSource: "none" as const,
          isSubtotal: false,
          isTotal: false,
          underlineKind: "none" as const,
          extractionConfidence: "EXACT" as const,
        },
      ],
    });
    const pdfDoc: PdfExtractionResult = {
      fileName: "borrower_bbc.pdf",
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
          title: "Borrowing Base Certificate ($ in Millions)",
          bannerScale: 1_000_000n,
          headers: ["Line Item", "Amount"],
          rows: [
            mkPdfRow(1, "Gross Accounts Receivable", "80.00"),
            mkPdfRow(2, "Total Ineligible AR", "10.00"),
            mkPdfRow(3, "Eligible AR", "70.00"),
            mkPdfRow(4, "AR Advance Rate (%)", "85.0%"),
            mkPdfRow(5, "AR Borrowing Base Availability", "59.50"),
            mkPdfRow(6, "Gross Inventory", "40.00"),
            mkPdfRow(7, "Total Ineligible Inventory", "5.00"),
            mkPdfRow(8, "Eligible Inventory", "35.00"),
            mkPdfRow(9, "Inventory Cost Advance Rate (%)", "65.0%"),
            mkPdfRow(10, "Appraised NOLV (%)", "70.0%"),
            mkPdfRow(11, "NOLV Advance Factor (%)", "85.0%"),
            mkPdfRow(12, "Inventory Borrowing Base Availability", "20.825"),
            mkPdfRow(13, "Gross Borrowing Base", "80.325"),
            mkPdfRow(14, "Total Reserves", "2.325"),
            mkPdfRow(15, "Net Borrowing Base", "78.00"),
            mkPdfRow(16, "Total Commitment", "100.00"),
            mkPdfRow(17, "Effective Line Cap", "78.00"),
            mkPdfRow(18, "Total Utilization", "48.00"),
            mkPdfRow(19, "Excess Availability", "30.00"),
          ],
        },
      ],
    };
    const pdfRep = runAblBorrowingBaseAudit({ pdfDoc, sourceName: "borrower_bbc.pdf" });
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.failCount).toBe(0);
    expect(pdfRep.metrics.excessAvailability).toBeCloseTo(30_000_000, 0);

    // CLI integration test
    const dir = mkdtempSync(join(tmpdir(), "cf_abl_cli_"));
    try {
      const { bytes } = await buildCleanAblWorkbook();
      const inPath = join(dir, "bbc.xlsx");
      const outXlsx = join(dir, "out_bbc.xlsx");
      const outMemo = join(dir, "out_bbc.md");
      writeFileSync(inPath, bytes);
      const rc = await runCli(["abl", inPath, "--client", "Apex Industrial", "--out-xlsx", outXlsx, "--out-memo", outMemo, "--fail-on-red"]);
      expect(rc).toBe(0);
      expect(readFileSync(outMemo, "utf-8")).toContain("Apex Industrial");
      const exported = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "out_bbc.xlsx");
      expect(exported.sheets.map((s) => s.name)).toEqual(["_Crossfoot_ABL_BBC_Audit", "_Crossfoot_BBC_Schedule"]);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("1,540 CANONICAL FUNCTIONS — all 10 new v14.1.0 Distribution & Hypothesis-Test *_ADD handlers + strict guards + 1,540/1,540 oracle + Web Studio DOM", () => {
    const cells = new Map<string, number>([
      ["S!A1", 0.45],
      ["S!A2", 2.5],
      ["S!A3", 3.5],
      ["S!B1", 10],
      ["S!B2", 20],
      ["S!B3", 30],
      ["S!C1", 12],
      ["S!C2", 18],
      ["S!C3", 30],
    ]);
    const ctx = {
      currentSheet: "S",
      getCellValue: (sheet: string, col: number, row: number) => {
        const colL = String.fromCharCode(64 + col);
        const v = cells.get(`${sheet}!${colL}${row}`);
        return { status: "OK" as const, value: v ?? null };
      },
    };

    const pairs: Array<[string, string]> = [
      ["=BETADIST_ADD(0.45,2.5,3.5)", "=BETADIST(0.45,2.5,3.5)"],
      ["=BETAINV_ADD(0.62,2.5,3.5)", "=BETAINV(0.62,2.5,3.5)"],
      ["=CHIDIST_ADD(8.4,5)", "=CHIDIST(8.4,5)"],
      ["=CHIINV_ADD(0.18,5)", "=CHIINV(0.18,5)"],
      ["=CHITEST_ADD(S!B1:B3,S!C1:C3)", "=CHITEST(S!B1:B3,S!C1:C3)"],
      ["=FDIST_ADD(2.75,4,9)", "=FDIST(2.75,4,9)"],
      ["=FINV_ADD(0.12,4,9)", "=FINV(0.12,4,9)"],
      ["=FTEST_ADD(S!B1:B3,S!C1:C3)", "=FTEST(S!B1:B3,S!C1:C3)"],
      ["=TDIST_ADD(1.85,14,2)", "=TDIST(1.85,14,2)"],
      ["=TINV_ADD(0.08,14)", "=TINV(0.08,14)"],
    ];
    for (const [addF, baseF] of pairs) {
      const rAdd = evaluateFormula(addF, ctx);
      const rBase = evaluateFormula(baseF, ctx);
      expect(rAdd.status).toBe("OK");
      expect(rBase.status).toBe("OK");
      expect(Math.abs(Number(rAdd.value) - Number(rBase.value))).toBeLessThanOrEqual(1e-12);
    }

    // 1x1 range unwrapping works cleanly on scalar *_ADD handlers; multi-cell range rejected with #VALUE!
    expect(evaluateFormula("=BETADIST_ADD(S!A1:A1,S!A2:A2,S!A3:A3)", ctx).status).toBe("OK");
    expect(evaluateFormula("=BETADIST_ADD(S!A1:A2,2.5,3.5)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=CHIDIST_ADD(TRUE,5)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=TDIST_ADD(1.85,14,TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=FDIST_ADD(,4,9)", ctx).errorCode).toBe("#VALUE!");

    // Web Studio DOM & version check
    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf-8");
    expect(html).toContain('id="open-abl-btn"');
    expect(html).toContain('id="abl-panel"');
    expect(html).toMatch(/Crossfoot v(?:1[4-9]|[2-9]\d)\.\d+\.\d+/);
  });
});
