import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  detectRowScaleOverride,
  parseFinancialNumber,
  renderTreasuryIrsMarkdown,
  runTreasuryIrsDurationAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportTreasuryIrsAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Red-Team Round 138 Regressions — Crossfoot v14.8.0 (RT138-01..RT138-25)", () => {
  test("RT138-01: decimal.ts ratio pre-exemption allows Debt Duration / Trapped Cash Share / Post-Swap Fixed Debt Share while excluding monetary nouns", () => {
    expect(detectRowScaleOverride("Debt Duration (yrs)")).toBe(1n);
    expect(detectRowScaleOverride("Modified Duration (yrs)")).toBe(1n);
    expect(detectRowScaleOverride("Trapped Cash Share (%)")).toBe(1n);
    expect(detectRowScaleOverride("Post-Swap Fixed Debt Share (%)")).toBe(1n);
    expect(detectRowScaleOverride("Short-Term Liquidity Coverage (x)")).toBe(1n);
    // Monetary rows must NOT be pre-exempted as ratios!
    expect(detectRowScaleOverride("Post-Swap Fixed Debt")).toBeUndefined();
    expect(detectRowScaleOverride("Post-Swap Fixed Interest Expense")).toBeUndefined();
    expect(detectRowScaleOverride("Trapped Cash Balance")).toBeUndefined();
    expect(detectRowScaleOverride("Total Gross Debt")).toBeUndefined();
  });

  test("RT138-02 & RT138-03: creditSpreadBps percentage strings ('1.75%' / 0.0175%) convert to 175 bps & 'Total Cash and Restricted Cash' classifies as grossCash", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Treasury_IRS",
        rows: [
          ["Corporate Treasury Pack ($ in millions)"],
          ["Unrestricted Cash", 300],
          ["Restricted Cash", 50],
          ["Total Cash and Restricted Cash", 350],
          ["SOFR Benchmark Rate (%)", 5.0],
          ["Credit Spread", "1.75%"],
          ["All-In Floating Rate (%)", 6.75],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(bytes, "rt138_02_03.xlsx");
    const rep = runTreasuryIrsDurationAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.grossCash).toBeCloseTo(350_000_000, 0);
    expect(rep.metrics.restrictedCash).toBeCloseTo(50_000_000, 0);
    expect(rep.metrics.creditSpreadBps).toBeCloseTo(175, 2);
    expect(rep.checks.some((c) => /All-In Floating Rate/i.test(c.title) && c.status === "PASS")).toBe(true);
  });

  test("RT138-04 & RT138-05: Signed +100 bps Interest Sensitivity catches over-hedged sign errors & Annual Swap Carry uses Net Pay-Fixed IRS Notional", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Treasury_IRS",
        rows: [
          ["Treasury Hedge Pack ($ in millions)"],
          ["Fixed-Rate Debt", 600],
          ["Floating-Rate Debt", 400],
          ["Total Gross Debt", 1000],
          ["Pay-Fixed IRS Notional", 200],
          ["Receive-Fixed IRS Notional", 350], // Net Pay-Fixed = -150M (Net Receive-Fixed!)
          ["Net Pay-Fixed IRS Notional", -150],
          ["Post-Swap Fixed Debt", 450],
          ["Post-Swap Floating Debt", 550],
          ["SOFR Benchmark Rate (%)", 5.0],
          ["Swap Fixed Rate (%)", 4.0],
          ["Annualized Net Swap Carry", -1.5], // -150 * (5% - 4%) = -1.5M!
          ["+100 bps Annual Interest Sensitivity", 5.5], // 550 * 1% = +5.5M
        ],
      },
    ]);
    const wb = await parseXlsxBytes(bytes, "rt138_05.xlsx");
    const rep = runTreasuryIrsDurationAudit({ xlsxModel: wb });
    expect(rep.checks.some((c) => /Net Receive-Fixed IRS Carry/i.test(c.title) && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => /Signed Post-Swap Floating/i.test(c.title) && c.status === "PASS")).toBe(true);

    // Over-hedged negative Post-Swap Floating Debt (-200M) with wrong positive +2.0M interest sensitivity MUST FAIL!
    const badSensWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Treasury_IRS",
          rows: [
            ["Over-Hedged Sensitivity Sign Bug ($ in millions)"],
            ["Fixed-Rate Debt", 500],
            ["Floating-Rate Debt", 500],
            ["Total Gross Debt", 1000],
            ["Pay-Fixed IRS Notional", 700],
            ["Post-Swap Floating Debt", -200],
            ["+100 bps Annual Interest Sensitivity", 2.0], // Expected -2.0M, not +2.0M!
          ],
        },
      ]),
      "rt138_04_bad.xlsx",
    );
    const badRep = runTreasuryIrsDurationAudit({ xlsxModel: badSensWb });
    expect(badRep.checks.some((c) => /Signed Post-Swap Floating/i.test(c.title) && c.status === "FAIL")).toBe(true);
  });

  test("RT138-06, RT138-07, RT138-18 & RT138-19: SUBTOTAL_ADD / AGGREGATE_ADD nested-subtotal detection & strict formula.ts guards", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Data",
        rows: [
          ["Line", "Amt"],
          ["A", 100],
          ["B", 200],
          ["Sub", { formula: "=SUBTOTAL_ADD(9, B2:B3)" }], // 300
          ["C", 50],
          ["Grand", { formula: "=SUBTOTAL_ADD(9, B2:B5)" }], // ignores B4 -> 350!
        ],
      },
      {
        name: "Sheet2",
        rows: [["X", 10]],
      },
      {
        name: "Guards",
        rows: [
          ["AGG_K_BOOL", { formula: "=AGGREGATE_ADD(14, 6, Data!B2:B3, TRUE)" }], // #VALUE!
          ["AGG_K_LAMBDA", { formula: "=AGGREGATE_ADD(14, 6, Data!B2:B3, LAMBDA(x, x))" }], // #VALUE!
          ["CONCAT_LAMBDA", { formula: "=CONCAT_ADD(LAMBDA(x, x))" }], // #VALUE!
          ["AREAS_DIV0", { formula: "=AREAS_ADD(1/0)" }], // #DIV/0!
          ["SHEETS_DIV0", { formula: "=SHEETS_ADD(1/0)" }], // #DIV/0!
          ["ISREF_INDEX_ADD", { formula: "=ISREF_ADD(INDEX_ADD(Data!B2:B3, 1))" }], // true
          ["ISFORMULA_DIV0", { formula: "=ISFORMULA_ADD(1/0)" }], // #DIV/0!
        ],
      },
    ]);
    const wb = await parseXlsxBytes(bytes, "rt138_formula_guards.xlsx");
    const data = wb.sheets.find((s) => s.name === "Data")!;
    expect(data.cells.get("B4")?.evaluatedValue).toBe(300);
    expect(data.cells.get("B6")?.evaluatedValue).toBe(350);

    const g = wb.sheets.find((s) => s.name === "Guards")!;
    const err = (addr: string) => {
      const c = g.cells.get(addr);
      if (c?.staleCheckStatus !== "EVAL_ERROR") return undefined;
      return wb.structuralFindings.find((f) => f.kind === "FORMULA_ERROR" && f.sheet === "Guards" && f.address === addr)?.detail?.match(/#[A-Z0-9/!?]+/)?.[0];
    };
    expect(err("B1")).toBe("#VALUE!");
    expect(err("B2")).toBe("#VALUE!");
    expect(err("B3")).toBe("#VALUE!");
    expect(err("B4")).toBe("#DIV/0!");
    expect(err("B5")).toBe("#DIV/0!");
    expect(g.cells.get("B6")?.evaluatedValue).toBe(true);
    expect(err("B7")).toBe("#DIV/0!");
  });

  test("RT138-08 & RT138-22: Exporter separates Debt Principal subtotal from IRS Notional Memo subtotal (never mixes them!)", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Treasury_IRS",
          rows: [
            ["Treasury Pack ($ in millions)"],
            ["Fixed-Rate Debt", 1000],
            ["Floating-Rate Debt", 500],
            ["Total Gross Debt", 1500],
            ["Pay-Fixed IRS Notional", 300],
            ["Post-Swap Fixed Debt", 1300],
            [],
            ["Instrument", "Type", "Notional ($M)", "Rate (%)", "Mod Duration", "DV01 ($)", "MtM ($M)"],
            ["2030 Notes", "Fixed Debt", 1000, 5.0, 4.0, 400000, 1000],
            ["Term Loan", "Floating Debt", 500, 6.5, 0.25, 12500, 500],
            ["5Y SOFR Swap", "Pay-Fixed IRS", 300, 3.8, 4.5, 135000, 12],
          ],
        },
      ]),
      "rt138_08_exp.xlsx",
    );
    const rep = runTreasuryIrsDurationAudit({ xlsxModel: wb });
    const outBytes = exportTreasuryIrsAuditXlsx(rep);
    const expWb = await parseXlsxBytes(outBytes, "exp.xlsx");
    const book = expWb.sheets.find((s) => s.name === "_Crossfoot_Swap_Debt_Book")!;
    const labels = Array.from(book.cells.values())
      .map((c) => String(c.evaluatedValue ?? c.cachedValue ?? ""))
      .join(" | ");
    expect(labels).toContain("Total Gross Debt (Par/Principal");
    expect(labels).toContain("Total IRS / Derivative Notional (Memo — Not Added to Debt)");
  });

  test("RT138-09, RT138-14 & RT138-15: PDF inline DV01 ($K) override, PDF Type column extraction & narrativeClaims ingestion", () => {
    const bbox = { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 };
    let seq = 1;
    const mkCell = (rawText: string, colIndex: number, appliedScale = 1_000_000n) => ({
      id: `rt-${seq++}`,
      page: 1,
      rowIndex: 0,
      colIndex,
      rowLabel: "",
      colHeader: "",
      rawText,
      parsed: parseFinancialNumber(rawText, { bannerScale: appliedScale }) ?? parseFinancialNumber("0")!,
      appliedScale,
      scaleSource: (appliedScale > 1n ? "banner" : "none") as "banner" | "none",
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      extractionConfidence: "EXACT" as const,
      bbox,
    });
    const pdfDoc: PdfExtractionResult = {
      fileName: "rt138_pdf.pdf",
      sha256Hex: "d".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      narrativeClaims: [
        {
          id: "n1",
          page: 1,
          label: "Modified Duration (yrs)",
          rawText: "4.00",
          contextSnippet: "Portfolio Modified Duration (yrs) was 4.00.",
          parsed: parseFinancialNumber("4.00")!,
          bbox,
        },
      ],
      allNumericCells: [],
      warnings: [],
      tables: [
        {
          id: "t1",
          page: 1,
          title: "Treasury Summary ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Q4 2026"],
          rows: [
            { rowIndex: 0, label: "Total Gross Debt", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell("1,000", 0)] },
            { rowIndex: 1, label: "Portfolio DV01 ($K)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkCell("400", 0)] }, // banner $M overridden by ($K) -> $400,000!
          ],
        },
        {
          id: "t2",
          page: 1,
          title: "Debt & Swap Book ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Instrument", "Type", "Notional ($M)", "Mod Duration", "DV01 ($K)"],
          rows: [
            {
              rowIndex: 0,
              label: "Tranche A",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [mkCell("Fixed Debt", 0, 1n), mkCell("700", 1), mkCell("5.00", 2, 1n), mkCell("350", 3)],
            },
            {
              rowIndex: 1,
              label: "Tranche B",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [mkCell("Floating Debt", 0, 1n), mkCell("300", 1), mkCell("1.67", 2, 1n), mkCell("50", 3)],
            },
          ],
        },
      ],
    };
    const rep = runTreasuryIrsDurationAudit({ pdfModel: pdfDoc });
    expect(rep.metrics.dv01).toBeCloseTo(400_000, 0);
    expect(rep.metrics.modifiedDurationYrs).toBeCloseTo(4.0, 2);
    expect(rep.instrumentBook[0]?.instrumentType).toBe("FIXED_DEBT");
    expect(rep.instrumentBook[0]?.dv01).toBeCloseTo(350_000, 0);
    expect(rep.instrumentBook[1]?.instrumentType).toBe("FLOATING_DEBT");
    expect(rep.instrumentBook[1]?.dv01).toBeCloseTo(50_000, 0);
    expect(rep.overallStatus).toBe("PASS");
  });

  test("RT138-10, RT138-11 & RT138-12: Two-sided CSA (Asset Held vs Liability Posted), Negative/Zero-Denom Guards, Continuous Compounding & Yield Pole", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Treasury_IRS",
          rows: [
            ["Two-Sided CSA & Continuous Duration ($ in millions)"],
            ["Swap Asset Fair Value", 30],
            ["Swap Liability Fair Value", 25],
            ["Net Swap MtM", 5],
            ["CSA Threshold", 10],
            ["CSA Collateral Held", 22], // >= 20M PASS
            ["CSA Collateral Posted", 5], // < 15M LIABILITY POSTING DEFICIT FAIL!
            ["Portfolio Yield (%)", 5.0],
            ["Compounding Frequency", "Continuous"], // 0 -> ModDur == MacDur!
            ["Macaulay Duration (yrs)", 4.25],
            ["Modified Duration (yrs)", 4.25],
          ],
        },
      ]),
      "rt138_10_12.xlsx",
    );
    const rep = runTreasuryIrsDurationAudit({ xlsxModel: wb });
    expect(rep.checks.some((c) => /Asset-Side Collateral Held/i.test(c.title) && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => /Liability-Side Collateral Posting/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => /Continuous Compounding/i.test(c.title) && c.status === "PASS")).toBe(true);

    // Negative duration + non-integer compounding + zero-denom ST debt MUST FAIL!
    const badDomWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Treasury_IRS",
          rows: [
            ["Domain Breaches ($ in millions)"],
            ["Total Available Liquidity", 200],
            ["Short-Term Debt Maturities", 0],
            ["Short-Term Liquidity Coverage", 2.0],
            ["Modified Duration (yrs)", -1.5],
            ["Compounding Frequency", 2.5],
          ],
        },
      ]),
      "rt138_11_bad.xlsx",
    );
    const badDomRep = runTreasuryIrsDurationAudit({ xlsxModel: badDomWb });
    expect(badDomRep.checks.some((c) => /Short-Term Debt Coverage Denominator/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(badDomRep.checks.some((c) => /Non-Negative Domain Guard \(Modified Duration\)/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(badDomRep.checks.some((c) => /Compounding Frequency Domain Guard/i.test(c.title) && c.status === "FAIL")).toBe(true);
  });

  test("RT138-13, RT138-14, RT138-17, RT138-21, RT138-23 & RT138-25: Book Non-Positive Notional, Receive-Fixed Footing, CLI Band Validation, Zero-Dash Non-Skip & Full Memo", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Treasury_IRS",
          rows: [
            ["Treasury Pack (in $ billions)", "FY2026", "FY2025"],
            ["Fixed-Rate Debt", 1.0, 0.9],
            ["Floating-Rate Debt", 1.0, 1.1],
            ["Total Gross Debt", 2.0, 2.0],
            ["Pre-Swap Floating Debt Share (%)", 50.0, 55.0],
            ["Pay-Fixed IRS Notional", "—", 0.5], // RT138-21: MUST NOT skip "—" and grab 0.5 from FY2025!
            ["Receive-Fixed IRS Notional", 0.2, 0.1],
            [],
            ["Instrument", "Type", "Notional ($B)", "Mod Duration", "DV01 ($)"],
            ["2032 Bond", "Fixed Debt", 1.0, 4.0, 400000],
            ["Neg Tranche", "Floating Debt", -0.1, 0.5, 5000], // RT138-13: non-positive notional FAIL!
            ["5Y Recv Swap", "Receive-Fixed IRS", 0.2, 4.0, 80000],
          ],
        },
      ]),
      "rt138_21_25.xlsx",
    );
    const rep = runTreasuryIrsDurationAudit({ xlsxModel: wb }, { minFixedPct: 90, maxHedgePct: 60 });
    expect(rep.metrics.payFixedSwapNotional).toBeUndefined(); // Did NOT grab FY2025!
    expect(rep.metrics.grossDebt).toBeCloseTo(2_000_000_000, 0); // ($B) scale honored!
    expect(rep.warnings.some((w) => /Inverted policy band/i.test(w))).toBe(true);
    expect(rep.checks.some((c) => /Pre-Swap Floating Debt Share/i.test(c.title) && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => /Positive Notional & Maturity/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => /Receive-Fixed IRS Schedule Foots/i.test(c.title) && c.status === "PASS")).toBe(true);
    const md = renderTreasuryIrsMarkdown(rep);
    expect(md).toContain("Pre-Swap Floating");
    expect(md).toContain("Book Aggregates");

    // CLI rejects min-fixed-pct > max-hedge-pct
    const tmp = mkdtempSync(join(tmpdir(), "cf-rt138-cli-"));
    try {
      const p = join(tmp, "t.xlsx");
      writeFileSync(p, buildCleanXlsxBytes([{ name: "Treasury_IRS", rows: [["Total Gross Debt ($M)", 100], ["Modified Duration (yrs)", 3]] }]));
      expect(await runCli(["treasury", p, "--min-fixed-pct", "95", "--max-hedge-pct", "80"])).toBe(1);
    } finally {
      rmSync(tmp, { recursive: true, force: true });
    }
  });

  test("RT138-20 & RT138-24: Web Studio resetTreasuryCopyState & Finite formatting guards present", () => {
    const mainSrc = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf-8");
    expect(mainSrc).toContain("resetTreasuryCopyState();");
    expect(mainSrc).toContain("Number.isFinite(m.modifiedDurationYrs)");
    const oracleSrc = readFileSync(join(process.cwd(), "tests/oracle/libreoffice_xlsx_oracle.test.ts"), "utf-8");
    expect(oracleSrc).toContain("=FORMULATEXT(B1604)");
  });
});
