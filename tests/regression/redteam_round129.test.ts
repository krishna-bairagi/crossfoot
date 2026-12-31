import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  detectRowScaleOverride,
  parseFinancialNumber,
  renderDirectLendingMarkdown,
  runDirectLendingUnitrancheAudit,
  type PdfExtractionResult,
  type PdfNumericCell,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportDirectLendingAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Round 129 Permanent Red-Team Regression Suite (RT129-01 .. RT129-23)", () => {
  test("RT129-01 + RT129-10 + RT129-13: US$ currency priority, no EBITDA$/ARR$ hijack, prose banner guard, ($M) shorthand & implicit-USD cross-currency isolation", async () => {
    // RT129-01: US$ must detect USD (never SGD), EBITDA$/ARR$ must not trigger AUD/BRL
    const usWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "US_Deal",
          rows: [
            ["Unitranche Deal (US$ in Millions) — EBITDA$ / ARR$ Summary"],
            ["First-Out Principal", 200],
            ["Last-Out Principal", 300],
            ["Total Unitranche Principal", 500],
          ],
        },
      ]),
      "us_deal.xlsx",
    );
    const usRep = runDirectLendingUnitrancheAudit({ xlsxModel: usWb });
    expect(usRep.metrics.currency).toBe("USD");
    expect(usRep.metrics.totalUnitranchePrincipal).toBe(500_000_000);

    // RT129-10: Prose "in millions of households" must NOT scale 1e6x; shorthand "($M)" MUST scale 1e6x
    const proseWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Prose",
          rows: [
            ["Target operates in millions of households across North America"],
            ["First-Out Principal", 60_000_000],
            ["Last-Out Principal", 140_000_000],
            ["Total Unitranche Principal", 200_000_000],
          ],
        },
      ]),
      "prose.xlsx",
    );
    expect(runDirectLendingUnitrancheAudit({ xlsxModel: proseWb }).metrics.totalUnitranchePrincipal).toBe(200_000_000);

    const shortWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "ShortM",
          rows: [
            ["Unitranche Summary ($M)"],
            ["First-Out Principal", 60],
            ["Last-Out Principal", 140],
            ["Total Unitranche Principal", 200],
          ],
        },
      ]),
      "shortm.xlsx",
    );
    expect(runDirectLendingUnitrancheAudit({ xlsxModel: shortWb }).metrics.totalUnitranchePrincipal).toBe(200_000_000);

    // RT129-13: Implicit-USD primary sheet must NOT merge explicit-EUR secondary sheet!
    const mixWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Summary",
          rows: [
            ["Unitranche Principal Split"],
            ["First-Out Principal", 60_000_000],
            ["Last-Out Principal", 140_000_000],
            ["Total Unitranche Principal", 200_000_000],
          ],
        },
        {
          name: "EBITDA_EUR",
          rows: [
            ["Borrower Financials (EUR)"],
            ["Adjusted EBITDA", 40_000_000],
          ],
        },
      ]),
      "mix_ccy.xlsx",
    );
    const mixRep = runDirectLendingUnitrancheAudit({ xlsxModel: mixWb });
    expect(mixRep.metrics.adjustedEbitda).toBeUndefined();
    expect(mixRep.warnings.some((w) => w.includes("EBITDA_EUR") && w.includes("EUR"))).toBe(true);
  });

  test("RT129-02 + RT129-03 + RT129-04: Unformatted rate-convention voting (0.50 -> 0.50%), text '5.25%' / '50 bps' cells & PDF bps parity", async () => {
    // RT129-02: Unformatted percentage-point sheet (5.25, 0.50, 5.75) keeps 0.50 as 0.50% (not 50%!)
    const unfmtWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "PctPoints",
          rows: [
            ["Unitranche Pricing ($ in millions)"],
            ["Term SOFR Rate", 5.25],
            ["SOFR Floor", 0.5],
            ["Effective Base Rate", 5.25],
            ["Unitranche Spread", 5.75],
            ["First-Out Spread", 5.25],
            ["AAL Fee Skim", 0.5],
            ["DDTL Undrawn", 40],
            ["DDTL Ticking Fee Rate", 0.5],
            ["DDTL Annual Ticking Fee", 0.2],
          ],
        },
      ]),
      "pct_points.xlsx",
    );
    const unfmtRep = runDirectLendingUnitrancheAudit({ xlsxModel: unfmtWb });
    expect(unfmtRep.overallStatus).toBe("PASS");
    expect(unfmtRep.metrics.sofrFloorPct).toBeCloseTo(0.5, 4);
    expect(unfmtRep.metrics.aalSkimPct).toBeCloseTo(0.5, 4);
    expect(unfmtRep.metrics.ddtlTickingFeePct).toBeCloseTo(0.5, 4);

    // RT129-03: Text-stored "5.25%" and "50 bps" cells in XLSX are never 100x-inflated!
    const txtWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "TextPct",
          rows: [
            ["Unitranche Text Rates"],
            ["Term SOFR Rate", "5.25%"],
            ["SOFR Floor", "1.00%"],
            ["Effective Base Rate", "5.25%"],
            ["Unitranche Spread", "5.75%"],
            ["First-Out Spread", "5.25%"],
            ["AAL Fee Skim", "50 bps"],
          ],
        },
      ]),
      "text_pct.xlsx",
    );
    const txtRep = runDirectLendingUnitrancheAudit({ xlsxModel: txtWb });
    expect(txtRep.overallStatus).toBe("PASS");
    expect(txtRep.metrics.sofrRatePct).toBeCloseTo(5.25, 4);
    expect(txtRep.metrics.aalSkimPct).toBeCloseTo(0.5, 4);

    // RT129-04: PDF "50 bps" cell parsed with isBps=true becomes 0.50%
    const mk = (r: number, lbl: string, txt: string): PdfNumericCell => ({
      id: `p1-${r}`,
      page: 1,
      rowIndex: r,
      colIndex: 0,
      rowLabel: lbl,
      colHeader: "Rate",
      rawText: txt,
      parsed: parseFinancialNumber(txt, { bannerScale: 1n })!,
      bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
      appliedScale: 1n,
      scaleSource: "banner",
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none",
      extractionConfidence: "EXACT",
    });
    const pdfRows = [
      { rowIndex: 0, label: "Unitranche Spread", cells: [mk(0, "Unitranche Spread", "5.75%")], isSubtotal: false, isTotal: false, underlineKind: "none" as const },
      { rowIndex: 1, label: "First-Out Spread", cells: [mk(1, "First-Out Spread", "5.25%")], isSubtotal: false, isTotal: false, underlineKind: "none" as const },
      { rowIndex: 2, label: "AAL Fee Skim", cells: [mk(2, "AAL Fee Skim", "50 bps")], isSubtotal: false, isTotal: false, underlineKind: "none" as const },
    ];
    const pdfDoc: PdfExtractionResult = {
      fileName: "bps_memo.pdf",
      sha256Hex: "d".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [{ id: "t1", page: 1, title: "Unitranche (US$ in Millions)", bannerScale: 1_000_000n, headers: ["Item", "Rate"], rows: pdfRows }],
      narrativeClaims: [],
      allNumericCells: pdfRows.flatMap((r) => r.cells),
      warnings: [],
    };
    const pdfRep = runDirectLendingUnitrancheAudit({ pdfDoc });
    expect(pdfRep.metrics.currency).toBe("USD");
    expect(pdfRep.metrics.aalSkimPct).toBeCloseTo(0.5, 4);
    expect(pdfRep.overallStatus).toBe("PASS");
  });

  test("RT129-05 + RT129-06 + RT129-07 + RT129-08 + RT129-14 + RT129-15: Infinity overflow, negative outflows, negative EBITDA/debt, materiality:0, silent gaps & unrelated error sheets", async () => {
    // RT129-05: 1e308 + 1e308 === 1e308 MUST FAIL (never Infinity <= Infinity PASS!)
    const infWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "InfSplit",
          rows: [
            ["First-Out Principal", 1e308],
            ["Last-Out Principal", 1e308],
            ["Total Unitranche Principal", 1e308],
          ],
        },
      ]),
      "inf.xlsx",
    );
    expect(runDirectLendingUnitrancheAudit({ xlsxModel: infWb }).overallStatus).toBe("FAIL");

    // RT129-06: Negative CapEx/Taxes/Amort outflows normalize in FCCR; negative OID/Fees fail inflated Net Funded Proceeds!
    const signWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "SignCheck",
          rows: [
            ["Unitranche ($ in millions)"],
            ["Adjusted EBITDA", 40],
            ["Maintenance CapEx", -5],
            ["Cash Taxes", -6],
            ["Total Annual Cash Interest", 20],
            ["Scheduled Amortization", -5],
            ["Fixed Charge Coverage Ratio (FCCR)", 2.6], // true = (40-5-6)/(20+5) = 1.16x -> FAIL tie-out!
            ["Total Unitranche Principal", 200],
            ["OID Dollar Amount", -6],
            ["Upfront Fees", -2],
            ["Net Funded Proceeds", 208], // exceeds par 200 -> FAIL!
          ],
        },
      ]),
      "sign.xlsx",
    );
    const signRep = runDirectLendingUnitrancheAudit({ xlsxModel: signWb });
    expect(signRep.overallStatus).toBe("FAIL");
    expect(signRep.checks.some((c) => c.title.includes("FCCR") && c.status === "FAIL")).toBe(true);
    expect(signRep.checks.some((c) => c.title.includes("Net Funded") && c.status === "FAIL")).toBe(true);

    // RT129-07: Negative EBITDA & negative FO principal fail guardrails/covenants/enforcement!
    const negWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "NegDistress",
          rows: [
            ["Adjusted EBITDA", -10_000_000],
            ["First-Out Principal", -50_000_000],
            ["Last-Out Principal", 150_000_000],
            ["Total Unitranche Principal", 100_000_000],
            ["First-Out Leverage", -6.0],
            ["Total Unitranche Leverage", -20.0],
            ["Max Total Leverage Covenant", 6.0],
            ["Leverage Covenant Cushion", 433.33],
            ["Enforcement Recovery Pool", 100_000_000],
            ["First-Out Recovery", -50_000_000],
            ["Last-Out Recovery", 150_000_000],
            ["Total Unitranche Recovery", 100_000_000],
          ],
        },
      ]),
      "neg.xlsx",
    );
    const negRep = runDirectLendingUnitrancheAudit({ xlsxModel: negWb });
    expect(negRep.overallStatus).toBe("FAIL");
    expect(negRep.checks.filter((c) => c.status === "FAIL").length).toBeGreaterThanOrEqual(7);

    // RT129-08: materiality:0 catches $99,999 break on a $1B deal!
    const matWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "BigDeal",
          rows: [
            ["First-Out Principal", 400_000_000],
            ["Last-Out Principal", 600_000_000],
            ["Total Unitranche Principal", 1_000_099_999],
          ],
        },
      ]),
      "big.xlsx",
    );
    expect(runDirectLendingUnitrancheAudit({ xlsxModel: matWb }, { materiality: 0 }).overallStatus).toBe("FAIL");

    // RT129-14: Inverted skim without skim row, standalone LO share break, pool-less recovery footing, takeoutYears=0, callPrice=2.0, negative OID%
    const gapWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Gaps",
          rows: [
            ["First-Out Principal", 40_000_000],
            ["Last-Out Principal", 60_000_000],
            ["Total Unitranche Principal", 100_000_000],
            ["Last-Out Share (%)", 99],
            ["Unitranche Spread", { value: 0.055, styleIdx: 4 }],
            ["First-Out Spread", { value: 0.065, styleIdx: 4 }],
            ["Assumed Takeout Years", 0],
            ["Original Issue Discount (%)", -2.0],
            ["Call Protection Price", 2.0],
            ["Prepayment Penalty", 2_000_000],
            ["First-Out Recovery", 60_000_000],
            ["Last-Out Recovery", 40_000_000],
            ["Total Unitranche Recovery", 999_999_999],
          ],
        },
      ]),
      "gaps.xlsx",
    );
    const gapRep = runDirectLendingUnitrancheAudit({ xlsxModel: gapWb });
    expect(gapRep.overallStatus).toBe("FAIL");
    expect(gapRep.failCount).toBeGreaterThanOrEqual(6);

    // RT129-15: Unrelated workbook with =1/0 stays INCOMPLETE (not FAIL grade D!)
    const unrelWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Marketing",
          rows: [["Email", { formula: "1/0", value: "#DIV/0!" }]],
        },
      ]),
      "marketing.xlsx",
    );
    const unrelRep = runDirectLendingUnitrancheAudit({ xlsxModel: unrelWb });
    expect(unrelRep.overallStatus).toBe("INCOMPLETE");
    expect(unrelRep.metrics.unitrancheGrade).toBe("N/A");
  });

  test("RT129-09 + RT129-11 + RT129-12 + RT129-16: Debt Service w/ Amort, non-schedule 2024/2025 cols, label collisions & Markdown BiDi/table escaping", async () => {
    // RT129-09: Total Debt Service = Interest + Ticking + Scheduled Amort passes cleanly
    const dsWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "DDTL",
          rows: [
            ["DDTL Schedule ($ in millions)"],
            ["Line Item", "Year 1", "Year 2"],
            ["Opening Drawn Debt", 100, 105],
            ["New DDTL Draws", 10, 0],
            ["Scheduled Amortization", 5, 5],
            ["Ending Drawn Debt", 105, 100],
            ["Cash Interest", 10, 10],
            ["DDTL Ticking Fee", 0.15, 0.1],
            ["Total Debt Service", 15.15, 15.1],
          ],
        },
      ]),
      "ds.xlsx",
    );
    expect(runDirectLendingUnitrancheAudit({ xlsxModel: dsWb }).overallStatus).toBe("PASS");

    // RT129-11: Comparison columns 2024 / 2025 without roll-forward rows do NOT swallow scalar Scheduled Amortization / FCCR
    const yrWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Summary",
          rows: [
            ["Deal Summary ($)", "2024", "2025"],
            ["Adjusted EBITDA", 40_000_000, 45_000_000],
            ["Total Annual Cash Interest", 20_000_000, 20_000_000],
            ["Scheduled Amortization", 5_000_000, 5_000_000],
            ["Fixed Charge Coverage Ratio (FCCR)", 1.6, 1.8],
          ],
        },
      ]),
      "yr.xlsx",
    );
    const yrRep = runDirectLendingUnitrancheAudit({ xlsxModel: yrWb });
    expect(yrRep.metrics.scheduledAmortization).toBe(5_000_000);
    expect(yrRep.checks.some((c) => c.title.includes("FCCR") && c.title.includes("Tie-Out") && c.status === "PASS")).toBe(true);

    // RT129-12: FO Admin Fee / LO Monitoring Fee / FO Interest Coverage / Growth CapEx do NOT hijack real rows; Annual Ticking Fee (USD) & Unitranche Total Leverage match!
    const colWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Labels",
          rows: [
            ["Unitranche ($ in millions)"],
            ["Adjusted EBITDA", 100],
            ["FO Admin Fee", 0.1],
            ["LO Monitoring Fee", 0.05],
            ["First-Out Interest Coverage", 4.5],
            ["Growth Capital Expenditures", 8],
            ["Maintenance CapEx", 2],
            ["First-Out Principal", 200],
            ["Last-Out Principal", 300],
            ["Total Unitranche Principal", 500],
            ["Unitranche Total Leverage", 5.0],
            ["DDTL Undrawn", 50],
            ["DDTL Ticking Fee Rate", { value: 0.01, styleIdx: 4 }],
            ["Annual Ticking Fee (USD)", 0.5],
          ],
        },
      ]),
      "labels.xlsx",
    );
    const colRep = runDirectLendingUnitrancheAudit({ xlsxModel: colWb });
    expect(colRep.overallStatus).toBe("PASS");
    expect(colRep.metrics.firstOutPrincipal).toBe(200_000_000);
    expect(colRep.metrics.lastOutPrincipal).toBe(300_000_000);
    expect(colRep.metrics.maintenanceCapex).toBe(2_000_000);
    expect(colRep.metrics.totalLeverageX).toBe(5.0);
    expect(colRep.metrics.ddtlAnnualTickingFee).toBe(500_000);

    // RT129-16: Markdown escapes pipes, newlines, and BiDi overrides
    const md = renderDirectLendingMarkdown(
      { ...colRep, sourceName: "Deal | **PASS** |\n# Forged\u202E.xlsx" },
      { clientName: "Evil\n- **Status:** **FORGED**\u2066|X|" },
    );
    expect(md).not.toContain("\n# Forged");
    expect(md).not.toContain("\n- **Status:** **FORGED**");
    expect(md).not.toMatch(/[\u202A-\u202E\u2066-\u2069]/);
    expect(md).toContain("\\|");
  });

  test("RT129-17 + RT129-18 + RT129-19 + RT129-20: decimal.ts monetary guards, STDEV_ADD underflow, POISSON_ADD >=2^53 median, PERCENTRANK clamp, 1x1 range & toExcelBoolFlag", () => {
    // RT129-17: Monetary dollar/currency/income/fee lines stay undefined (keep banner scale!)
    for (const lbl of [
      "First-Out Leverage ($M)",
      "First-Out Spread ($M)",
      "Total Unitranche Leverage (USD mm)",
      "First-Out Leverage (USD)",
      "Total Leverage (EUR)",
      "Net Leverage (GBP)",
      "Unitranche Spread (USD)",
      "AAL Fee Skim (USD)",
      "Unitranche Spread Income",
      "First-Out Coupon Income",
      "LO Spread Payment",
      "SOFR Floor Payment",
      "SOFR Rate Cap",
      "FO Leverage Fee",
    ]) {
      expect(detectRowScaleOverride(lbl)).toBeUndefined();
    }

    const ctx = {
      currentSheet: "S",
      getCellValue: (_sh: string, col: number, row: number) => ({
        status: "OK" as const,
        value: col === 1 && row === 1 ? 0.75 : col === 1 && row === 2 ? 1.25 : null,
      }),
    };

    // RT129-18: Underflow-safe STDEV_ADD
    const sdSmall = evaluateFormula("=STDEV_ADD(1e-200,3e-200)", ctx);
    expect(sdSmall.status).toBe("OK");
    expect(Number(sdSmall.value)).toBeCloseTo(Math.SQRT2 * 1e-200, 205);

    // RT129-19: POISSON_ADD(1e16, 1e16, TRUE) > 0.5 (preserves Poisson median theorem!)
    const poisBig = evaluateFormula("=POISSON_ADD(1e16,1e16,TRUE)", ctx);
    expect(poisBig.status).toBe("OK");
    expect(Number(poisBig.value)).toBeGreaterThan(0.5);

    // RT129-20: PERCENTRANK_ADD clamp, 1x1 range parity, and general numeric string bool flag
    const pr = evaluateFormula("=PERCENTRANK_ADD(HSTACK(0,1),1-1e-16,15)", ctx);
    expect(pr.status).toBe("OK");
    expect(Number(pr.value)).toBeLessThan(1);
    expect(evaluateFormula("=NORMSDIST_ADD(A1:A1)", ctx).status).toBe("OK");
    expect(evaluateFormula("=NORMSDIST_ADD(A1:A2)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula('=NORMDIST_ADD(115,100,15,"0.5")', ctx).status).toBe("OK");
    expect(evaluateFormula('=POISSON_ADD(4,2.5,"2")', ctx).status).toBe("OK");
  });

  test("RT129-21 + RT129-22 + RT129-23: CLI default-threshold inversion & materiality bound, exporter empty engagement/NaN/partial schedule & web CSS/copyGen", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-rt129-"));
    try {
      const p = join(dir, "d.xlsx");
      writeFileSync(p, buildCleanXlsxBytes([{ name: "S", rows: [["First-Out Principal", 100], ["Last-Out Principal", 100], ["Total Unitranche Principal", 200]] }]));
      // RT129-21: Single-flag inversion against default 6.0x / 2.5x and huge materiality rejected!
      expect(await runCli(["unitranche", p, "--max-fo-leverage", "8"])).toBe(1);
      expect(await runCli(["unitranche", p, "--max-total-leverage", "1.5"])).toBe(1);
      expect(await runCli(["unitranche", p, "--materiality", "9".repeat(45)])).toBe(1);

      // RT129-22: Empty engagement strings coalesce to "—", NaN/Infinity become "—", partial schedule labels matching period
      const wb = await parseXlsxBytes(
        buildCleanXlsxBytes([
          {
            name: "Part",
            rows: [
              ["Unitranche ($ in millions)"],
              ["Line Item", "Year 1", "Year 2", "Year 3"],
              ["Opening Drawn Debt", 100, 110, ""],
              ["New DDTL Draws", 10, 10, 20],
              ["Scheduled Amortization", 0, 0, 5],
              ["Ending Drawn Debt", 110, 120, ""],
            ],
          },
        ]),
        "part.xlsx",
      );
      const rep = runDirectLendingUnitrancheAudit({ xlsxModel: wb });
      rep.metrics.totalLeverageX = Number.POSITIVE_INFINITY;
      const expWb = await parseXlsxBytes(
        exportDirectLendingAuditXlsx(rep, { clientName: "", engagementPeriod: "  ", preparedBy: "" }),
        "exp.xlsx",
      );
      const auditSh = expWb.sheets.find((s) => s.name === "_Crossfoot_Unitranche_Audit")!;
      expect(auditSh.cells.get("B2")?.cachedValue).toBe("—");
      expect(auditSh.cells.get("B13")?.cachedValue).toBe("—");
      expect(auditSh.cells.get("A13")?.cachedValue).toBe("Total Unitranche Leverage");
      const schedSh = expWb.sheets.find((s) => s.name === "_Crossfoot_DDTL_Schedule")!;
      expect(String(schedSh.cells.get("A5")?.cachedValue)).toContain("Year 2");

      // RT129-23: CSS .table-wrap & unitrancheCopyGen in INCOMPLETE branch
      const css = readFileSync(join(import.meta.dir, "../../apps/web/public/styles.css"), "utf8");
      expect(css).toContain(".table-wrap");
      const mainSrc = readFileSync(join(import.meta.dir, "../../apps/web/src/main.ts"), "utf8");
      expect(mainSrc).toContain('"sourceKind" in r && r.sourceKind === "pdf" ? r.sheet');
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
