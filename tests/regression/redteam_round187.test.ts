import { describe, expect, test } from "bun:test";
import {
  auditRmbsWarehouse,
  formatRmbsWarehouseAuditMarkdown,
  detectRowScaleOverride,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  parseXlsxBytes,
  exportRmbsWarehouseAuditXlsx,
  evaluateFormula,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";
import { readFileSync } from "node:fs";

describe("Round 187 Permanent Red-Team Regression Suite (Crossfoot LANDMARK v20.0.0 — RMBS Warehouse #75 & 2,100 Canonical Fns)", () => {
  test("RT187-01, RT187-04, RT187-05, RT187-06, RT187-09: String %, bare (B) non-scale, KV orig hijack, covenant hijacks & decimal 1.0235 takeout price", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "RMBS_Class_B",
        rows: [
          ["Non-QM Mortgage Warehouse Credit Facility — Class (B) Memo", "Q4 2026"],
          ["Total Pool UPB ($)", 500_000_000],
          ["Ineligible UPB ($)", 20_000_000],
          ["Eligible Collateral UPB ($)", 480_000_000],
          ["Advance Rate (%)", "88.0%"],
          ["Wet-Funded Advance Rate (%)", "80.0%"],
          ["Borrowing Base Availability ($)", 62_400_000],
          ["Borrowing Base ($)", 422_400_000],
          ["Drawn Warehouse Balance ($)", 360_000_000],
          ["Minimum FICO Covenant", 680],
          ["WA FICO Score", 748],
          ["Max WA LTV Covenant (%)", "80.0%"],
          ["WA LTV (%)", "70.0%"],
          ["30+ Days Delinquency (%)", "0.85%"],
          ["Originator Concentration Limit (%)", 30],
          ["Net Carry Spread (%)", "0.75%"],
          ["Target RMBS Securitization Takeout Price", 1.0235],
          ["Seller/Servicer Adjusted Tangible Net Worth ($)", 120_000_000],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "rt187_1.xlsx");
    const rep = auditRmbsWarehouse(wb);

    // RT187-04: Bare `(B)` in title MUST NOT scale $500M to $500Q!
    expect(rep.metrics.totalPoolUpb).toBeCloseTo(500_000_000, -1);
    // RT187-01: "0.85%" string -> 0.85 (NOT 85!), "0.75%" carry -> 75 bps (NOT 7,500 bps!)
    expect(rep.metrics.dq30PlusPct).toBeCloseTo(0.85, 4);
    expect(rep.metrics.netCarrySpreadBps).toBeCloseTo(75, 4);
    // RT187-06: Covenant/sub-advance/availability rows NEVER hijack actuals
    expect(rep.metrics.advanceRatePct).toBeCloseTo(88, 4);
    expect(rep.metrics.borrowingBase).toBeCloseTo(422_400_000, -1);
    expect(rep.metrics.waFico).toBe(748);
    expect(rep.metrics.waLtvPct).toBeCloseTo(70, 4);
    // RT187-05: KV row "Originator Concentration Limit (%)" MUST NOT swallow subsequent rows
    expect(rep.metrics.tangibleNetWorth).toBeCloseTo(120_000_000, -1);
    // RT187-09: Unformatted decimal 1.0235 -> 102.35 pts (PASS)
    expect(rep.metrics.secExecutionPrice).toBeCloseTo(102.35, 4);
    expect(rep.overallStatus).toBe("PASS");
  });

  test("RT187-02 & RT187-03: PDF originator column alignment (colIndex), approved/DQ parsing & explicit bannerScale=1n honored", () => {
    const mkCell = (raw: string, val: number, isPct: boolean, colIndex: number, scale = 1n) => ({
      id: `c_${colIndex}_${raw}`,
      page: 1,
      rowIndex: 1,
      colIndex,
      rowLabel: raw,
      colHeader: "",
      rawText: raw,
      parsed: {
        raw,
        valueMicro: BigInt(Math.round(val * 1e6)),
        displayedValueMicro: BigInt(Math.round(val * 1e6)),
        unitStepMicro: 10_000n,
        scaleMultiplier: scale,
        displayedDecimals: 2,
        isPercent: isPct,
        isBps: false,
        isZeroDash: false,
        isNegativeParen: val < 0,
        localeUsed: "US" as const,
        interval: { lo: BigInt(Math.round(val * 1e6)), hi: BigInt(Math.round(val * 1e6)), loInclusive: true, hiInclusive: true },
      },
      bbox: { page: 1, x: 0, y: 0, w: 40, h: 10, pageWidth: 612, pageHeight: 792 },
      appliedScale: scale,
      scaleSource: "none" as const,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      extractionConfidence: "EXACT" as const,
    });

    const pdfStub: PdfExtractionResult = {
      fileName: "pdf_rt187.pdf",
      sha256Hex: "deadbeef",
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [
        {
          id: "summary",
          page: 1,
          // Title mentions ($M) but explicit bannerScale is 1n (exact dollars!) -> RT187-03 MUST NOT inflate 1,000,000x!
          title: "Non-QM Mortgage Warehouse Summary ($M)",
          bannerScale: 1n,
          headers: ["Metric", "Value"],
          rows: [
            { rowIndex: 1, label: "Total Pool UPB", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell("250,000,000", 250_000_000, false, 0)] },
            { rowIndex: 2, label: "Eligible Collateral UPB", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell("250,000,000", 250_000_000, false, 0)] },
            { rowIndex: 3, label: "30+ Days Delinquency (%)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell("0.85%", 0.85, true, 0)] },
            { rowIndex: 4, label: "WA FICO Score", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell("745", 745, false, 0)] },
          ],
        },
        {
          id: "origs",
          page: 1,
          title: "Originator Concentration Schedule",
          bannerScale: 1_000_000n,
          headers: ["Originator", "UPB ($M)", "Share (%)", "WA FICO", "30+ DQ (%)"],
          rows: [
            {
              rowIndex: 1,
              label: "Alpha Mortgage LLC",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mkCell("125", 125, false, 0),
                mkCell("50%", 50, true, 1),
                mkCell("748", 748, false, 2),
                mkCell("0.60%", 0.6, true, 3),
              ],
            },
            {
              rowIndex: 2,
              label: "Beta Home Loans Inc.",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mkCell("125", 125, false, 0),
                mkCell("50%", 50, true, 1),
                mkCell("742", 742, false, 2),
                mkCell("0.90%", 0.9, true, 3),
              ],
            },
          ],
        },
      ],
      narrativeClaims: [],
      allNumericCells: [],
      warnings: [],
    };

    const rep = auditRmbsWarehouse(pdfStub);
    expect(rep.metrics.totalPoolUpb).toBeCloseTo(250_000_000, -1);
    expect(rep.metrics.dq30PlusPct).toBeCloseTo(0.85, 4);
    expect(rep.originators.length).toBe(2);
    expect(rep.originators[0]!.upb).toBeCloseTo(125_000_000, -1);
    expect(rep.originators[0]!.sharePct).toBeCloseTo(50, 4);
    expect(rep.originators[0]!.waFico).toBe(748);
    expect(rep.originators[0]!.dq30PlusPct).toBeCloseTo(0.6, 4);
  });

  test("RT187-07, RT187-08, RT187-10, RT187-11, RT187-12, RT187-13, RT187-14, RT187-15: Exact $0 mat, negative funding cost, CLO/MSR rejection, Approved UPB/All Originators/pending, CNY/C$, user override & XSS escaping", async () => {
    // RT187-07: Exact $0 materiality catches $40K break on $422.40M Borrowing Base!
    const exactWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "RMBS_Warehouse",
          rows: [
            ["Non-QM Mortgage Warehouse Credit Facility ($M)", "Q4 2026"],
            ["Eligible Collateral UPB ($M)", 480],
            ["Advance Rate (%)", 88],
            ["Borrowing Base ($M)", 422.44], // $40K break!
            ["Drawn Warehouse Balance ($M)", 360],
            ["Annualized Mortgage Interest Income ($M)", 36.72],
            ["Annualized Warehouse Funding Cost ($M)", -22.14], // RT187-08 negative outflow sign
            ["Annualized Net Interest Income ($M)", 14.58],
            ["Margin Deficit ($M)", 5], // RT187-08 mismatch vs 0
          ],
        },
      ]),
      "exact.xlsx",
    );
    const exactRep = auditRmbsWarehouse(exactWb, { materiality: 0 });
    expect(exactRep.checks.find((c) => c.id === "RMBSW-01B")?.status).toBe("FAIL");
    expect(exactRep.checks.find((c) => c.id === "RMBSW-04B")?.status).toBe("PASS");
    expect(exactRep.checks.find((c) => c.id === "RMBSW-02A")?.status).toBe("FAIL");

    // RT187-10: CLO warehouse & MSR-only repo facilities rejected as INCOMPLETE
    const cloWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "CLO_Warehouse",
          rows: [
            ["Leveraged Loan CLO Warehouse Repo Facility ($M)", "Q4 2026"],
            ["Borrowing Base ($M)", 200],
            ["Advance Rate (%)", 80],
            ["Drawn Balance ($M)", 150],
            ["Servicer Fee ($M)", 1.5],
            ["Tangible Net Worth ($M)", 100],
          ],
        },
      ]),
      "clo_wh.xlsx",
    );
    expect(auditRmbsWarehouse(cloWb).overallStatus).toBe("INCOMPLETE");

    const msrWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "MSR_Repo",
          rows: [
            ["Mortgage Servicing Rights (MSR) Repo Facility ($M)", "Q4 2026"],
            ["MSR Borrowing Base ($M)", 200],
            ["Advance Rate (%)", 65],
            ["Collateral WA FICO", 740],
            ["Tangible Net Worth ($M)", 150],
          ],
        },
      ]),
      "msr_repo.xlsx",
    );
    expect(auditRmbsWarehouse(msrWb).overallStatus).toBe("INCOMPLETE");

    // RT187-11, RT187-14, RT187-15: "Approved UPB", "All Originators", "Pending", zero-UPB unapproved ref hygiene, broken share detail & Markdown XSS
    const origWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Orig_Test",
          rows: [
            ["Non-QM Mortgage Warehouse Credit Facility (C$ 500M)", "Q4 2026"],
            ["Eligible Collateral UPB ($M)", 100],
            ["WA FICO Score", 740],
            ["WA Coupon / WAC (%)", 6.4],
            ["Warehouse Repo Rate (%)", 6.9],
            ["Net Carry Spread (bps)", -50],
            [],
            ["Originator", "Status", "Approved UPB ($M)", "Share (%)"],
            ["<img src=x onerror=alert(1)>", "Yes", 60, 70],
            ["Pending Lender LLC", "Pending", 0, 0],
            ["Clean Correspondent", "Yes", 40, 50],
            ["All Originators", "", 100, 120],
          ],
        },
      ]),
      "orig.xlsx",
    );
    const origRep = auditRmbsWarehouse(origWb, { minCarrySpreadBps: -100 });
    // RT187-12: C$ 500M -> CAD (not USD!)
    expect(origRep.currency).toBe("CAD");
    // RT187-13: minCarrySpreadBps=-100 with -50 bps carry -> PASS (no contradiction!)
    expect(origRep.checks.find((c) => c.id === "RMBSW-04A")?.status).toBe("PASS");
    // RT187-11: "All Originators" not ingested; "Approved UPB" mapped to UPB; Pending with 0 UPB -> PASS with 0 refs
    expect(origRep.originators.length).toBe(3);
    const c6c = origRep.checks.find((c) => c.id === "RMBSW-06C")!;
    expect(c6c.status).toBe("PASS");
    expect(c6c.refs.length).toBe(0);
    // RT187-14: RMBSW-06A FAIL detail explicitly calls out share sum 120%
    const c6a = origRep.checks.find((c) => c.id === "RMBSW-06A")!;
    expect(c6a.status).toBe("FAIL");
    expect(c6a.detail).toContain("120.0%");
    // RT187-15: Raw HTML tag escaped in Markdown memo
    const md = formatRmbsWarehouseAuditMarkdown(origRep);
    expect(md).not.toContain("<img");
    expect(md).toContain("&lt;img");

    // RT187-12: CN¥ -> CNY (NOT JPY!)
    const cnyWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "China_RMBS",
          rows: [
            ["China RMBS Mortgage Warehouse Facility (CN¥M)", "Q4 2026"],
            ["Eligible Collateral UPB (CN¥M)", 200],
            ["Advance Rate (%)", 85],
            ["Borrowing Base (CN¥M)", 170],
            ["Adjusted Tangible Net Worth (CN¥M)", 100],
          ],
        },
      ]),
      "cny.xlsx",
    );
    const cnyRep = auditRmbsWarehouse(cnyWb);
    expect(cnyRep.currency).toBe("CNY");
    expect(cnyRep.checks.some((c) => c.id === "RMBSW-05A")).toBe(true);
  });

  test("RT187-16, RT187-17, RT187-18, RT187-19, RT187-20: decimal.ts bare labels, COM.MICROSOFT.WEEKDAY 1-arg broadcast, exporter blank orig & single CLI handler", async () => {
    // RT187-16: Bare RMBS rate/share labels suppress banner scaling (return 1n)
    for (const lbl of ["WA LTV", "WA DTI", "WA Coupon", "Wet-Funded Share", "Aged Loans Share", "Non-QM Pool Mix", "30+ Day Delinquency", "MTM Haircut"]) {
      expect(detectRowScaleOverride(lbl)).toBe(1n);
    }

    // RT187-17: 1-arg ARRAYFORMULA(COM.MICROSOFT.WEEKDAY(A5:A6)) broadcasts cleanly!
    const ctx: EvalContext = {
      currentSheet: "Model",
      getCellValue: (_s, col, row) => {
        if (col === 1 && row === 5) return { status: "OK", value: 46618 }; // 2027-08-19 Thu -> Sun=1 => 5
        if (col === 1 && row === 6) return { status: "OK", value: 46619 }; // 2027-08-20 Fri -> Sun=1 => 6
        return { status: "OK", value: null };
      },
    };
    const wdArr = evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.WEEKDAY(A5:A6))", ctx);
    expect(wdArr.status).toBe("OK");
    expect(wdArr.matrix).toEqual([[5], [6]]);

    // RT187-19: Blank originator/group emits "—" in exporter
    const repBlank = {
      engineVersion: "20.0.0",
      sourceName: "b.xlsx",
      sourceKind: "XLSX" as const,
      currency: "USD",
      periodLabel: "Q4 2026",
      overallStatus: "PASS" as const,
      passCount: 0,
      watchCount: 0,
      failCount: 0,
      metrics: { unapprovedOriginatorCount: 0, rmbsScore: 100, rmbsGrade: "A+" as const },
      originators: [{ originator: "", originatorGroup: "", approved: true, upb: 100, sharePct: 100, refs: [] }],
      checks: [],
      warnings: [],
      summary: "PASS",
    };
    const expWb = await parseXlsxBytes(exportRmbsWarehouseAuditXlsx(repBlank), "exp_blank.xlsx");
    expect(expWb.sheets[1]!.cells.get("A2")?.cachedValue).toBe("—");
    expect(expWb.sheets[1]!.cells.get("B2")?.cachedValue).toBe("—");

    // RT187-20: Strictly ONE `if (cmd === "rmbswarehouse")` block in CLI!
    const cliSrc = readFileSync("packages/cli/src/index.ts", "utf-8");
    const matches = cliSrc.match(/if\s*\(\s*cmd\s*===\s*"rmbswarehouse"\s*\)/g) ?? [];
    expect(matches.length).toBe(1);
  });
});
