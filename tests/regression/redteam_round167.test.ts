import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  detectRowScaleOverride,
  parseFinancialNumber,
  renderStructuredNotesElnMarkdown,
  runStructuredNotesElnAudit,
  type PdfExtractionResult,
  type StructuredNotesElnReport,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportStructuredNotesElnAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Round 167 Red-Team Regression Lock (RT167-01..RT167-17 — Structured Notes / ELN #55 + Historic 1,900 Canonical Functions)", () => {
  test("RT167-01: Duration strings ('6m', '12M', '3Y') on Tenor / Non-Call never scale as millions", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "ELN",
          rows: [
            ["Autocallable Equity-Linked Note Term Sheet", "Q4 2026"],
            ["Principal Notional ($M)", 25],
            ["Issue Price (%)", "100%"],
            ["ZCB Bond Floor (%)", "88%"],
            ["Embedded Option Value (%)", "9.5%"],
            ["Upfront Fee (%)", "2.5%"],
            ["Autocall Barrier (%)", "100%"],
            ["Coupon Barrier (%)", "75%"],
            ["Knock-In Barrier (%)", "65%"],
            ["Tenor (Months)", "3Y"],
            ["Non-Call Period (Months)", "6m"],
          ],
        },
      ]),
      "rt167_01.xlsx",
    );
    const rep = runStructuredNotesElnAudit(wb);
    expect(rep.metrics.tenorMonths).toBe(36);
    expect(rep.metrics.nonCallMonths).toBe(6);
    expect(rep.checks.find((c) => c.id === "ELN-12")?.status).toBe("PASS");
  });

  test("RT167-02 + RT167-05 + RT167-06 + RT167-15 + RT167-16: Single-pass volatile memoization, missing-sheet #REF!, LET range ISFORMULA, LAMBDA guard & 3D currentSheet", () => {
    let volCalls = 0;
    const grid = new Map<string, number>([
      ["S1!1,1", 10],
      ["S1!1,2", 20],
      ["S1!1,3", 30],
      ["S1!1,4", 40],
    ]);
    const mkCtx = (mode: "bad" | "oob" | "div" | "off"): EvalContext => ({
      currentSheet: "S1",
      getSheetIndex: (sh) => (sh === "S1" ? 0 : sh === "S2" ? 1 : undefined),
      isCellFormula: (sh, c, r) => sh === "S1" && c === 1 && r === 1,
      getCellValue: (sh, c, r) => ({ status: "OK", value: grid.get(`${sh}!${c},${r}`) ?? null }),
      resolveDefinedName: (name) => {
        const up = name.toUpperCase();
        if (up === "VOL_BAD" && mode === "bad") {
          volCalls++;
          return volCalls === 1 ? "#REF!" : "S1!A1";
        }
        if (up === "VOL_OOB" && mode === "oob") {
          volCalls++;
          return volCalls === 1 ? "999" : "1";
        }
        if (up === "VOL_DIV" && mode === "div") {
          volCalls++;
          return volCalls === 1 ? "1/0" : "99";
        }
        if (up === "VOL_OFF" && mode === "off") {
          volCalls++;
          return volCalls === 1 ? "0" : "-5";
        }
        return undefined;
      },
    });

    // RT167-02: ALL 6 volatile defined-name cases evaluate AT MOST ONCE & return exact first-call results!
    volCalls = 0;
    expect(evaluateFormula("=COM.MICROSOFT.ISFORMULA(IF(TRUE,VOL_BAD,A1))", mkCtx("bad"))).toEqual({ status: "ERROR", errorCode: "#REF!" });
    expect(volCalls).toBe(1);

    volCalls = 0;
    expect(evaluateFormula("=COM.MICROSOFT.ISFORMULA(INDEX(A1:A2,VOL_OOB))", mkCtx("oob"))).toEqual({ status: "ERROR", errorCode: "#REF!" });
    expect(volCalls).toBe(1);

    volCalls = 0;
    expect(evaluateFormula("=COM.MICROSOFT.AGGREGATE(9,6,IF(TRUE,VOL_DIV,A1))", mkCtx("div"))).toEqual({ status: "OK", value: 0 });
    expect(volCalls).toBe(1);

    volCalls = 0;
    expect(evaluateFormula("=COM.MICROSOFT.AGGREGATE(9,4,IF(TRUE,VOL_BAD,A1))", mkCtx("bad"))).toEqual({ status: "ERROR", errorCode: "#REF!" });
    expect(volCalls).toBe(1);

    volCalls = 0;
    expect(evaluateFormula("=COM.MICROSOFT.AGGREGATE(9,4,INDEX(A1:A4,VOL_OOB))", mkCtx("oob"))).toEqual({ status: "ERROR", errorCode: "#REF!" });
    expect(volCalls).toBe(1);

    volCalls = 0;
    expect(evaluateFormula("=COM.MICROSOFT.AGGREGATE(14,6,LET(x,OFFSET(A1,VOL_OFF,0,4,1),x),2)", mkCtx("off"))).toEqual({ status: "OK", value: 30 });
    expect(volCalls).toBe(1);

    // RT167-16: Case-insensitive volatile memoization (vol_off vs VOL_OFF)
    volCalls = 0;
    expect(evaluateFormula("=COM.MICROSOFT.AGGREGATE(9,6,OFFSET(A1,vol_off,0,4,1))", mkCtx("off"))).toEqual({ status: "OK", value: 100 });
    expect(volCalls).toBe(1);

    // RT167-05: Missing sheet returns #REF! (not 0)
    expect(evaluateFormula("=COM.MICROSOFT.AGGREGATE(9,6,Missing!A1:A4)", mkCtx("off"))).toEqual({ status: "ERROR", errorCode: "#REF!" });
    expect(evaluateFormula("=COM.MICROSOFT.AGGREGATE(9,6,Missing!A1)", mkCtx("off"))).toEqual({ status: "ERROR", errorCode: "#REF!" });

    // RT167-06: LET range refNode in COM.MICROSOFT.ISFORMULA + non-ref 1/0 -> #VALUE!
    const letRng = evaluateFormula("=COM.MICROSOFT.ISFORMULA(LET(r,A1:A2,r))", mkCtx("off"));
    expect(letRng.status).toBe("OK");
    expect(letRng.matrix).toEqual([[true], [false]]);
    expect(evaluateFormula("=COM.MICROSOFT.ISFORMULA(1/0)", mkCtx("off"))).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // RT167-15: LAMBDA directly or via LET returns #VALUE! (never masked to #NUM! under ignoreErrors=6)
    expect(evaluateFormula("=COM.MICROSOFT.AGGREGATE(14,6,LAMBDA(x,x),1)", mkCtx("off"))).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.AGGREGATE(14,6,LET(f,LAMBDA(x,x),f),1)", mkCtx("off"))).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });

  test("RT167-03 + RT167-13: Negative hedgingCostPct / CDS & KI=0% / ELN-15 fraud trigger FAIL & cap score <= 40", async () => {
    // Negative hedgingCostPct must FAIL ELN-NEG & cap score <= 40
    const negHedgeWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "ELN",
          rows: [
            ["Autocallable Equity-Linked Note", "Q4 2026"],
            ["Principal Notional ($M)", 50],
            ["Issue Price (%)", 100],
            ["ZCB Bond Floor (%)", 95],
            ["Embedded Option Value (%)", 10],
            ["Upfront Fee (%)", 3],
            ["Hedging Cost (%)", -8],
            ["Estimated Initial Value (%)", 105],
          ],
        },
      ]),
      "neg_hedge.xlsx",
    );
    const negRep = runStructuredNotesElnAudit(negHedgeWb);
    expect(negRep.overallStatus).toBe("FAIL");
    expect(negRep.checks.find((c) => c.id === "ELN-NEG")?.status).toBe("FAIL");
    expect(negRep.metrics.elnScore).toBeLessThanOrEqual(40);

    // KI = 0% alone must FAIL ELN-06 & cap score <= 40
    const kiZeroWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "ELN",
          rows: [
            ["Autocallable Equity-Linked Note", "Q4 2026"],
            ["Principal Notional ($M)", 50],
            ["Issue Price (%)", 100],
            ["Knock-In Barrier (%)", 0],
            ["Issuer 5Y CDS Spread (bps)", 60],
          ],
        },
      ]),
      "ki_zero.xlsx",
    );
    const kiZeroRep = runStructuredNotesElnAudit(kiZeroWb);
    expect(kiZeroRep.overallStatus).toBe("FAIL");
    expect(kiZeroRep.checks.find((c) => c.id === "ELN-06")?.status).toBe("FAIL");
    expect(kiZeroRep.metrics.elnScore).toBeLessThanOrEqual(40);

    // Fraudulent Worst-Of masking basket laggard (ELN-15 FAIL) must cap score <= 40!
    const wofLieWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "ELN",
          rows: [
            ["Autocallable Equity-Linked Note", "Q4 2026"],
            ["Principal Notional ($M)", 50],
            ["Issue Price (%)", 100],
            ["ZCB Bond Floor (%)", 88],
            ["Embedded Option Value (%)", 9.5],
            ["Upfront Fee (%)", 2.5],
            ["Estimated Initial Value (%)", 97.5],
            ["Autocall Barrier (%)", 100],
            ["Coupon Barrier (%)", 75],
            ["Knock-In Barrier (%)", 65],
            ["Worst-Of Performance (%)", 85],
          ],
        },
        {
          name: "Basket",
          rows: [
            ["Ticker", "Initial Fixing", "Current Spot", "Performance (%)"],
            ["AAPL", 200, 100, 50],
            ["MSFT", 400, 340, 85],
          ],
        },
      ]),
      "wof_lie.xlsx",
    );
    const wofRep = runStructuredNotesElnAudit(wofLieWb);
    expect(wofRep.checks.find((c) => c.id === "ELN-15")?.status).toBe("FAIL");
    expect(wofRep.metrics.elnScore).toBeLessThanOrEqual(40);
  });

  test("RT167-04 + RT167-17: Exported basket =MIN references populated column (zero STALE_CACHE), JPY zero-dec & fractional months preserved", async () => {
    const rep: StructuredNotesElnReport = {
      version: "18.0.0",
      sourceName: "nikkei_eln.xlsx",
      periodLabel: "Q4 2026",
      currency: "JPY",
      overallStatus: "PASS",
      passCount: 1,
      warningCount: 0,
      failCount: 0,
      metrics: {
        principalNotional: 5_000_000_000,
        issuerCdsBps: 42.5,
        tenorMonths: 18.5,
        nonCallMonths: 6,
        underlyingCount: 2,
        kiBreachedCount: 0,
        elnScore: 100,
        elnGrade: "A+",
      },
      underlyings: [
        { ticker: "ASML", reportedPerfPct: 75 },
        { ticker: "LVMH", reportedPerfPct: 90 },
      ],
      checks: [
        {
          id: "ELN-12",
          kind: "ELN_ISSUER_CREDIT",
          category: "Issuer Credit Risk & Tenor Bounds",
          title: "Tenor",
          status: "PASS",
          expectedValue: 18.5,
          actualValue: 6,
          unit: "MONTHS",
          detail: "OK",
          refs: [],
        },
      ],
      warnings: [],
    };
    const bytes = exportStructuredNotesElnAuditXlsx(rep);
    const wb = await parseXlsxBytes(bytes, "rt167_04.xlsx");
    const basket = wb.sheets.find((s) => s.name === "_Crossfoot_ELN_Basket")!;
    // Reported Perf col E has live =MIN(E2:E3) = 0.75 with status OK, while blank Computed Perf col F is "—" (NO stale =MIN(F2:F3)!)
    expect(basket.cells.get("E4")?.staleCheckStatus).toBe("OK");
    expect(Number(basket.cells.get("E4")?.evaluatedValue)).toBeCloseTo(0.75, 6);
    expect(basket.cells.get("F4")?.formula).toBeUndefined();
    expect(basket.cells.get("F4")?.cachedValue).toBe("—");
    const auditSh = wb.sheets.find((s) => s.name === "_Crossfoot_ELN_Audit")!;
    expect(auditSh.cells.get("D17")?.cachedValue).toBe(18.5);
    expect(auditSh.cells.get("D21")?.cachedValue).toBe(18.5);
    const md = renderStructuredNotesElnMarkdown(rep);
    expect(md).toContain("42.5 bps");
    expect(md).toContain("18.5m / 6m");
  });

  test("RT167-07 + RT167-09 + RT167-11 + RT167-12: Hidden sheets skipped, international currency & money hints respected, unformatted CDS warns", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "ELN_SGD",
          rows: [
            ["Autocallable Equity-Linked Note (SGD)", "Q4 2026"],
            ["Principal Notional (S$M)", 20],
            ["Issue Price (%)", 100],
            ["ZCB Bond Floor (%)", 88],
            ["Embedded Option Value (%)", 9.5],
            ["Upfront Fee (%)", 2.5],
            ["Upfront Fee (S$M)", 0.5],
            ["Upfront Fee ($)", 500000],
            ["Annualized Coupon (USD)", 2_200_000],
            ["Estimated Initial Value (%)", 97.5],
            ["Issuer 5Y CDS Spread", 0.68],
          ],
        },
        {
          name: "Hidden_Scratch",
          rows: [
            ["Estimated Initial Value (%)", 50],
            ["Bad Formula", { formula: "=1/0" }],
          ],
        },
      ]),
      "rt167_hidden.xlsx",
    );
    wb.sheets[1]!.hidden = true;

    const rep = runStructuredNotesElnAudit(wb);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.currency).toBe("SGD");
    expect(rep.metrics.upfrontFeePct).toBeCloseTo(2.5, 2);
    expect(rep.metrics.annualizedCouponPct).toBeUndefined();
    expect(rep.metrics.estimatedInitialValuePct).toBeCloseTo(97.5, 2);
    expect(rep.metrics.issuerCdsBps).toBeCloseTo(68, 1);
    expect(rep.warnings.some((w) => /hidden workbook sheet/i.test(w))).toBe(true);
    expect(rep.warnings.some((w) => /inferred percentage spread/i.test(w))).toBe(true);
  });

  test("RT167-08: detectRowScaleOverride NEVER strips $M banners from monetary ELN rows", () => {
    const mustKeepScale = [
      "Implied Redemption Value",
      "Annualized Coupon Value",
      "Principal Protection Value",
      "Knock-In Barrier Value",
      "Issue Price Value",
      "Principal Protection Trust",
      "Principal Protection Notes",
      "Principal Protection Fund",
      "Call Level Discount",
      "Clean Price Accrued Interest",
      "Annualized Coupon Paid",
      "Issue Price of New Equity",
      "Worst-Of Performance Payout",
      "Upfront Fee ($M)",
      "Hedging Cost ($M)",
    ];
    for (const lbl of mustKeepScale) {
      expect(detectRowScaleOverride(lbl)).toBeUndefined();
    }
    expect(detectRowScaleOverride("Knock-In Barrier (%)")).toBe(1n);
    expect(detectRowScaleOverride("Estimated Initial Value (%)")).toBe(1n);
    expect(detectRowScaleOverride("Issuer 5Y CDS Spread (bps)")).toBe(1n);
    expect(detectRowScaleOverride("Tenor (Months)")).toBe(1n);
  });

  test("RT167-10: PDF extraction reads t.title, narrativeClaims, '% of Initial' header & decimal-ratio basket normalization", () => {
    const mkNum = (raw: string, bannerScale = 1n) => parseFinancialNumber(raw, { bannerScale })!;
    const box = { page: 1, x: 100, y: 20, w: 60, h: 12, pageWidth: 612, pageHeight: 792 };
    const mkCell = (colIndex: number, rowIndex: number, rowLabel: string, colHeader: string, rawText: string) => ({
      id: `c-${rowIndex}-${colIndex}`,
      page: 1,
      tableId: "t1",
      rowIndex,
      colIndex,
      rowLabel,
      colHeader,
      rawText,
      parsed: mkNum(rawText, 1n),
      bbox: box,
      appliedScale: 1n,
      scaleSource: "none" as const,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      extractionConfidence: "EXACT" as const,
    });

    const pdf: PdfExtractionResult = {
      fileName: "supplement.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      warnings: [],
      allNumericCells: [],
      narrativeClaims: [
        {
          id: "nc-1",
          page: 1,
          label: "Estimated Initial Value (%)",
          contextSnippet: "Autocallable Equity-Linked Note Estimated Initial Value is 96.50%",
          rawText: "96.50%",
          parsed: mkNum("96.50%"),
          bbox: box,
        },
        {
          id: "nc-2",
          page: 1,
          label: "Knock-In Barrier (%)",
          contextSnippet: "Knock-In Barrier is set at 65.00%",
          rawText: "65.00%",
          parsed: mkNum("65.00%"),
          bbox: box,
        },
        {
          id: "nc-3",
          page: 1,
          label: "Issuer 5Y CDS Spread (bps)",
          contextSnippet: "Issuer 5Y CDS Spread is 70 bps",
          rawText: "70 bps",
          parsed: mkNum("70 bps"),
          bbox: box,
        },
      ],
      tables: [
        {
          id: "t1",
          page: 1,
          title: "Worst-Of Autocallable Equity-Linked Note Basket",
          bannerScale: 1n,
          headers: ["Ticker", "Initial Fixing", "Current Spot", "% of Initial"],
          rows: [
            {
              rowIndex: 0,
              label: "NVDA",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mkCell(1, 0, "NVDA", "Initial Fixing", "100"),
                mkCell(2, 0, "NVDA", "Current Spot", "92"),
                mkCell(3, 0, "NVDA", "% of Initial", "0.92"),
              ],
            },
            {
              rowIndex: 1,
              label: "AAPL",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mkCell(1, 1, "AAPL", "Initial Fixing", "200"),
                mkCell(2, 1, "AAPL", "Current Spot", "176"),
                mkCell(3, 1, "AAPL", "% of Initial", "0.88"),
              ],
            },
          ],
        },
      ],
    };

    const rep = runStructuredNotesElnAudit(pdf);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.estimatedInitialValuePct).toBeCloseTo(96.5, 2);
    expect(rep.metrics.knockInBarrierPct).toBeCloseTo(65, 2);
    expect(rep.underlyings.length).toBe(2);
    expect(rep.underlyings[1]!.reportedPerfPct).toBeCloseTo(88, 2);
    expect(rep.checks.find((c) => c.id === "ELN-14")?.status).toBe("PASS");
  });

  test("RT167-14: CLI `--max-upfront-fee-pct 0` is strictly respected (not clamped to 0.10%)", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-rt167-14-"));
    try {
      const p = join(dir, "fee005.xlsx");
      writeFileSync(
        p,
        buildCleanXlsxBytes([
          {
            name: "ELN",
            rows: [
              ["Autocallable Equity-Linked Note", "Q4 2026"],
              ["Principal Notional ($M)", 50],
              ["Issue Price (%)", 100],
              ["ZCB Bond Floor (%)", 90],
              ["Embedded Option Value (%)", 9.95],
              ["Upfront Fee (%)", 0.05],
              ["Estimated Initial Value (%)", 99.95],
            ],
          },
        ]),
      );
      const wb = await parseXlsxBytes(buildCleanXlsxBytes([
        {
          name: "ELN",
          rows: [
            ["Autocallable Equity-Linked Note", "Q4 2026"],
            ["Principal Notional ($M)", 50],
            ["Issue Price (%)", 100],
            ["ZCB Bond Floor (%)", 90],
            ["Embedded Option Value (%)", 9.95],
            ["Upfront Fee (%)", 0.05],
            ["Estimated Initial Value (%)", 99.95],
          ],
        },
      ]), "fee005.xlsx");
      const rep = runStructuredNotesElnAudit(wb, { maxUpfrontFeePct: 0 });
      const eln02 = rep.checks.find((c) => c.id === "ELN-02");
      expect(eln02?.status).toBe("WARN");
      expect(eln02?.expectedValue).toBe(0);
      expect(await runCli(["eln", p, "--max-upfront-fee-pct", "0"])).toBe(0);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
