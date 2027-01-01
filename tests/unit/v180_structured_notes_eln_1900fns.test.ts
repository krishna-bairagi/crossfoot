import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  parseFinancialNumber,
  renderStructuredNotesElnMarkdown,
  runStructuredNotesElnAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportStructuredNotesElnAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

async function buildHealthyElnWorkbookBytes(): Promise<Uint8Array> {
  return buildCleanXlsxBytes([
    {
      name: "ELN_TermSheet",
      rows: [
        ["Apex Structured Products — 3Y Worst-Of Phoenix Autocallable Equity-Linked Note (ELN)", "Q4 2026"],
        ["All monetary amounts in USD millions ($M) unless otherwise noted", "USD"],
        ["Principal Notional ($M)", { value: 50, styleIdx: 7 }],
        ["Issue Price (% of Par)", { value: 1.0, styleIdx: 4 }],
        ["ZCB Bond Floor (%)", { value: 0.875, styleIdx: 4 }],
        ["Embedded Option Value (%)", { value: 0.0875, styleIdx: 4 }],
        ["Upfront Structuring Fee (%)", { value: 0.025, styleIdx: 4 }],
        ["Hedging Cost (%)", { value: 0.0125, styleIdx: 4 }],
        ["Estimated Initial Value (%)", { value: 0.9625, styleIdx: 4 }],
        ["Current Dirty Price (%)", { value: 0.992, styleIdx: 4 }],
        ["Current MtM Value ($M)", { value: 49.6, styleIdx: 7 }],
        ["Autocall Barrier (%)", { value: 1.0, styleIdx: 4 }],
        ["Coupon Barrier (%)", { value: 0.75, styleIdx: 4 }],
        ["Knock-In Barrier (%)", { value: 0.65, styleIdx: 4 }],
        ["Downside Buffer (%)", { value: 0.35, styleIdx: 4 }],
        ["Periodic Coupon Rate (%)", { value: 0.0275, styleIdx: 4 }],
        ["Observation Frequency (per year)", { value: 4, styleIdx: 8 }],
        ["Annualized Coupon Rate (%)", { value: 0.11, styleIdx: 4 }],
        ["Risk-Free Rate (%)", { value: 0.0425, styleIdx: 4 }],
        ["Issuer 5Y CDS Spread (bps)", { value: 68, styleIdx: 5 }],
        ["Tenor (Months)", { value: 36, styleIdx: 8 }],
        ["Non-Call Period (Months)", { value: 6, styleIdx: 8 }],
        ["Implied Volatility (%)", { value: 0.285, styleIdx: 4 }],
        ["Note Delta", { value: 0.42, styleIdx: 5 }],
        ["Worst-Of Performance (%)", { value: 0.88, styleIdx: 4 }],
        ["Implied Redemption (%)", { value: 1.0, styleIdx: 4 }],
      ],
    },
    {
      name: "Underlying_Basket",
      rows: [
        ["Ticker", "Asset Name", "Initial Fixing", "Current Spot", "Performance (%)", "KI Level"],
        ["NVDA", "NVIDIA Corp.", 120.0, 129.6, { value: 1.08, styleIdx: 4 }, 78.0],
        ["MSFT", "Microsoft Corp.", 420.0, 403.2, { value: 0.96, styleIdx: 4 }, 273.0],
        ["AAPL", "Apple Inc.", 200.0, 176.0, { value: 0.88, styleIdx: 4 }, 130.0],
      ],
    },
  ]);
}

async function buildDistressedElnWorkbookBytes(): Promise<Uint8Array> {
  return buildCleanXlsxBytes([
    {
      name: "ELN_TermSheet",
      rows: [
        ["Distressed Worst-Of Autocallable Equity-Linked Note (ELN)", "Q4 2026"],
        ["All monetary amounts in USD millions ($M)", "USD"],
        ["Principal Notional ($M)", { value: 25, styleIdx: 7 }],
        ["Issue Price (% of Par)", { value: 1.0, styleIdx: 4 }],
        ["ZCB Bond Floor (%)", { value: 0.82, styleIdx: 4 }],
        ["Embedded Option Value (%)", { value: 0.05, styleIdx: 4 }],
        ["Upfront Structuring Fee (%)", { value: 0.0725, styleIdx: 4 }],
        ["Hedging Cost (%)", { value: 0.02, styleIdx: 4 }],
        ["Estimated Initial Value (%)", { value: 0.78, styleIdx: 4 }],
        ["Current Dirty Price (%)", { value: 0.62, styleIdx: 4 }],
        ["Current MtM Value ($M)", { value: 20.0, styleIdx: 7 }],
        ["Autocall Barrier (%)", { value: 0.95, styleIdx: 4 }],
        ["Coupon Barrier (%)", { value: 0.7, styleIdx: 4 }],
        ["Knock-In Barrier (%)", { value: 0.75, styleIdx: 4 }],
        ["Downside Buffer (%)", { value: 0.35, styleIdx: 4 }],
        ["Periodic Coupon Rate (%)", { value: 0.03, styleIdx: 4 }],
        ["Observation Frequency (per year)", { value: 4, styleIdx: 8 }],
        ["Annualized Coupon Rate (%)", { value: 0.14, styleIdx: 4 }],
        ["Risk-Free Rate (%)", { value: 0.05, styleIdx: 4 }],
        ["Issuer 5Y CDS Spread (bps)", { value: 385, styleIdx: 5 }],
        ["Tenor (Months)", { value: 24, styleIdx: 8 }],
        ["Non-Call Period (Months)", { value: 30, styleIdx: 8 }],
        ["Worst-Of Performance (%)", { value: 0.58, styleIdx: 4 }],
        ["Implied Redemption (%)", { value: 1.0, styleIdx: 4 }],
        ["Broken Audit Formula", { formula: "=1/0" }],
      ],
    },
    {
      name: "Underlying_Basket",
      rows: [
        ["Ticker", "Asset Name", "Initial Fixing", "Current Spot", "Performance (%)"],
        ["META", "Meta Platforms", 500.0, 290.0, { value: 0.58, styleIdx: 4 }],
        ["AMZN", "Amazon.com Inc.", 180.0, 144.0, { value: 0.8, styleIdx: 4 }],
      ],
    },
  ]);
}

describe("HISTORIC Crossfoot v18.0.0 — Super-Engine #55 (Structured Products, Autocallable ELN & BRC) + 1,900 Canonical Functions!", () => {
  test("1. Healthy 3Y Worst-Of Phoenix Autocallable ELN scores 100/100 (A+) PASS & exports live-formula 2-tab .xlsx + memo", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const bytes = await buildHealthyElnWorkbookBytes();
    const wb = await parseXlsxBytes(bytes, "apex_3y_phoenix_eln.xlsx");
    const report = runStructuredNotesElnAudit(wb);

    expect(report.overallStatus).toBe("PASS");
    expect(report.failCount).toBe(0);
    expect(report.warningCount).toBe(0);
    expect(report.metrics.elnScore).toBe(100);
    expect(report.metrics.elnGrade).toBe("A+");
    expect(report.metrics.principalNotional).toBeCloseTo(50_000_000, 0);
    expect(report.metrics.currentMtmValue).toBeCloseTo(49_600_000, 0);
    expect(report.metrics.estimatedInitialValuePct).toBeCloseTo(96.25, 2);
    expect(report.metrics.worstOfPerfPct).toBeCloseTo(88.0, 2);
    expect(report.metrics.worstOfTicker).toBe("AAPL");
    expect(report.metrics.underlyingCount).toBe(3);
    expect(report.metrics.kiBreachedCount).toBe(0);
    expect(report.checks.length).toBeGreaterThanOrEqual(12);

    const md = renderStructuredNotesElnMarkdown(report, {
      clientName: "Apex 3Y Phoenix ELN",
      engagementPeriod: "Q4 2026",
      preparedBy: "KB",
      reviewer: "SP",
    });
    expect(md).toContain("Apex 3Y Phoenix ELN");
    expect(md).toContain("100/100 (A+)");
    expect(md).toContain("AAPL");

    const expBytes = exportStructuredNotesElnAuditXlsx(report, {
      clientName: "Apex 3Y Phoenix ELN",
      engagementPeriod: "Q4 2026",
    });
    const expWb = await parseXlsxBytes(expBytes, "eln_audit.xlsx");
    expect(expWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_ELN_Audit", "_Crossfoot_ELN_Basket"]);
    const auditSh = expWb.sheets[0]!;
    expect(auditSh.cells.get("B10")?.evaluatedValue).toBe(report.checks.length);
    expect(auditSh.cells.get("B11")?.evaluatedValue).toBe(report.passCount);
    expect(auditSh.cells.get("B13")?.evaluatedValue).toBe(0);
    expect(auditSh.cells.get("B14")?.evaluatedValue).toBe("PASS");
    const basketSh = expWb.sheets[1]!;
    expect(Number(basketSh.cells.get("F5")?.evaluatedValue)).toBeCloseTo(0.88, 6);
  });

  test("2. Distressed / Fraudulent ELN flags excessive fee, SEC/PRIIPs EIV collapse, barrier inversion, KI breach payoff lie, CDS distress & #DIV/0!", async () => {
    const bytes = await buildDistressedElnWorkbookBytes();
    const wb = await parseXlsxBytes(bytes, "distressed_eln.xlsx");
    const report = runStructuredNotesElnAudit(wb);

    expect(report.overallStatus).toBe("FAIL");
    expect(report.metrics.elnScore).toBeLessThanOrEqual(40);
    const byId = new Map(report.checks.map((c) => [c.id, c]));
    expect(byId.get("ELN-01")?.status).toBe("FAIL");
    expect(byId.get("ELN-02")?.status).toBe("FAIL");
    expect(byId.get("ELN-03A")?.status).toBe("FAIL");
    expect(byId.get("ELN-03")?.status).toBe("FAIL");
    expect(byId.get("ELN-04")?.status).toBe("FAIL");
    expect(byId.get("ELN-05")?.status).toBe("FAIL");
    expect(byId.get("ELN-06A")?.status).toBe("FAIL");
    expect(byId.get("ELN-09A")?.status).toBe("FAIL");
    expect(byId.get("ELN-10A")?.status).toBe("FAIL");
    expect(byId.get("ELN-11")?.status).toBe("FAIL");
    expect(byId.get("ELN-12")?.status).toBe("FAIL");
    expect(byId.get("ELN-ERR")?.status).toBe("FAIL");
    expect(report.metrics.kiBreachedCount).toBe(1);
  });

  test("3. PDF-native Autocallable ELN pricing supplement under $M banner + strict non-ELN exclusion guard", async () => {
    const mkNum = (raw: string, bannerScale: bigint) => parseFinancialNumber(raw, { bannerScale })!;
    const mkRow = (rowIndex: number, label: string, rawText: string, bannerScale: bigint) => {
      const bbox = { page: 1, x: 300, y: 20 + rowIndex * 16, w: 80, h: 12, pageWidth: 612, pageHeight: 792 };
      const parsed = mkNum(rawText, bannerScale);
      return {
        rowIndex,
        label,
        isSubtotal: false,
        isTotal: false,
        underlineKind: "none" as const,
        cells: [
          {
            id: `c-${rowIndex}`,
            page: 1,
            tableId: "tbl-1",
            rowIndex,
            colIndex: 1,
            rowLabel: label,
            colHeader: "Value",
            rawText,
            parsed,
            bbox,
            appliedScale: bannerScale,
            scaleSource: (bannerScale > 1n ? "banner" : "row_override") as "banner" | "row_override",
            isSubtotal: false,
            isTotal: false,
            underlineKind: "none" as const,
            extractionConfidence: "EXACT" as const,
          },
        ],
      };
    };
    const pdfRows = [
      mkRow(0, "Principal Notional ($M)", "40.0", 1_000_000n),
      mkRow(1, "Issue Price (%)", "100.00%", 1n),
      mkRow(2, "ZCB Bond Floor (%)", "89.00%", 1n),
      mkRow(3, "Embedded Option Value (%)", "8.50%", 1n),
      mkRow(4, "Upfront Fee (%)", "2.50%", 1n),
      mkRow(5, "Estimated Initial Value (%)", "97.50%", 1n),
      mkRow(6, "Current Dirty Price (%)", "101.25%", 1n),
      mkRow(7, "Current MtM Value ($M)", "40.5", 1_000_000n),
      mkRow(8, "Autocall Barrier (%)", "100.00%", 1n),
      mkRow(9, "Coupon Barrier (%)", "70.00%", 1n),
      mkRow(10, "Knock-In Barrier (%)", "60.00%", 1n),
      mkRow(11, "Issuer 5Y CDS Spread (bps)", "72", 1n),
    ];
    const pdf: PdfExtractionResult = {
      fileName: "brc_pricing_supplement.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      narrativeClaims: [],
      allNumericCells: pdfRows.flatMap((r) => r.cells),
      warnings: [],
      tables: [
        {
          id: "tbl-1",
          page: 1,
          title: "Autocallable Equity-Linked Note Term Sheet (€ in millions)",
          bannerScale: 1_000_000n,
          bannerText: "Autocallable Equity-Linked Note Term Sheet (€ in millions)",
          headers: ["Metric", "Value"],
          rows: pdfRows,
        },
      ],
    };

    const pdfRep = runStructuredNotesElnAudit(pdf);
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.currency).toBe("EUR");
    expect(pdfRep.metrics.principalNotional).toBeCloseTo(40_000_000, 0);
    expect(pdfRep.metrics.currentMtmValue).toBeCloseTo(40_500_000, 0);
    expect(pdfRep.metrics.issuerCdsBps).toBeCloseTo(72, 1);

    // Non-ELN TIMO workbook must be strictly excluded!
    const timoBytes = buildCleanXlsxBytes([
      {
        name: "TIMO_Appraisal",
        rows: [
          ["Pacific Timberland TIMO Fund Appraisal", "Q4 2026"],
          ["Total Managed Acres", 125_000],
          ["Standing Timber Value ($M)", 240],
          ["Bare Land Value ($M)", 135],
          ["Stumpage Price ($/ton)", 38.5],
        ],
      },
    ]);
    const timoWb = await parseXlsxBytes(timoBytes, "timo.xlsx");
    const nonEln = runStructuredNotesElnAudit(timoWb);
    expect(nonEln.overallStatus).toBe("INCOMPLETE");
    expect(nonEln.checks.length).toBe(0);
  });

  test("4. CLI `crossfoot eln` end-to-end: exports .xlsx + memo, enforces --fail-on-red & strict flag validation", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v180-eln-"));
    try {
      const okPath = join(dir, "healthy_eln.xlsx");
      const badPath = join(dir, "distressed_eln.xlsx");
      const outXlsx = join(dir, "out_eln.xlsx");
      const outMemo = join(dir, "out_eln.md");
      writeFileSync(okPath, await buildHealthyElnWorkbookBytes());
      writeFileSync(badPath, await buildDistressedElnWorkbookBytes());

      const rcOk = await runCli([
        "eln",
        okPath,
        "--max-upfront-fee-pct",
        "3.5",
        "--min-est-initial-val-pct",
        "92",
        "--max-issuer-cds-bps",
        "150",
        "--max-ki-barrier-pct",
        "85",
        "--client",
        "Apex Structured Note",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(rcOk).toBe(0);
      expect(readFileSync(outMemo, "utf-8")).toContain("Apex Structured Note");
      const outWb = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "out_eln.xlsx");
      expect(outWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_ELN_Audit", "_Crossfoot_ELN_Basket"]);

      const rcBad = await runCli(["eln", badPath, "--fail-on-red"]);
      expect(rcBad).toBe(2);

      // Unknown flag & input overwrite guards
      expect(await runCli(["eln", okPath, "--bogus-flag", "1"])).toBe(1);
      expect(await runCli(["eln", okPath, "--out-xlsx", okPath])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. HISTORIC 1,900 Canonical Functions: COM.MICROSOFT.{IMTAN,IMSINH,IMCOSH,IMCSC,IMSEC,IMCOT,IMCSCH,IMSECH,ISFORMULA,AGGREGATE} parity, single-pass volatile & 3D guards", () => {
    let volCalls = 0;
    const grid = new Map<string, number | string>([
      ["S1!1,1", 10],
      ["S1!1,2", 20],
      ["S1!1,3", 30],
      ["S1!1,4", 40],
      ["S1!2,1", "0.75+0.5i"],
      ["S1!3,1", 2],
    ]);
    const ctx: EvalContext = {
      currentSheet: "S1",
      getSheetIndex: (sh) => (sh === "S1" ? 0 : sh === "S2" ? 1 : undefined),
      isCellFormula: (sh, c, r) => sh === "S1" && c === 1 && r === 1,
      getCellValue: (sh, c, r) => {
        if (sh === "S1" && c === 1 && r === 5) return { status: "ERROR", errorCode: "#DIV/0!" };
        const v = grid.get(`${sh}!${c},${r}`);
        return { status: "OK", value: v ?? null };
      },
      resolveDefinedName: (name) => {
        if (name.toUpperCase() === "VOL_Z") {
          volCalls++;
          return volCalls === 1 ? '"0.75+0.5i"' : '"#REF!"';
        }
        if (name.toUpperCase() === "VOL_OFF") {
          volCalls++;
          return volCalls === 1 ? "0" : "-5";
        }
        if (name.toUpperCase() === "BAD3D") return "S1:S2!A1:A2";
        return undefined;
      },
    };

    const complexFns = ["IMTAN", "IMSINH", "IMCOSH", "IMCSC", "IMSEC", "IMCOT", "IMCSCH", "IMSECH"] as const;
    for (const fn of complexFns) {
      const base = evaluateFormula(`=IMREAL(${fn}("0.75+0.5i"))`, ctx);
      const com = evaluateFormula(`=IMREAL(COM.MICROSOFT.${fn}("0.75+0.5i"))`, ctx);
      expect(base.status).toBe("OK");
      expect(com.status).toBe("OK");
      expect(Math.abs(Number(com.value) - Number(base.value))).toBeLessThanOrEqual(1e-12);

      // Single-cell range scalar arg (B1:B1) works!
      const rng = evaluateFormula(`=IMREAL(COM.MICROSOFT.${fn}(B1:B1))`, ctx);
      expect(rng.status).toBe("OK");
      expect(Math.abs(Number(rng.value) - Number(base.value))).toBeLessThanOrEqual(1e-12);

      // 3D defined name rejects with #VALUE!
      const err3d = evaluateFormula(`=COM.MICROSOFT.${fn}(BAD3D)`, ctx);
      expect(err3d.status).toBe("ERROR");
      expect(err3d.errorCode).toBe("#VALUE!");
    }

    // Single-pass volatile check on COM.MICROSOFT.IMTAN + LET local shadowing of 3D defined name!
    volCalls = 0;
    const volIm = evaluateFormula("=IMREAL(COM.MICROSOFT.IMTAN(VOL_Z))", ctx);
    expect(volIm.status).toBe("OK");
    expect(volCalls).toBe(1);

    const letShadow = evaluateFormula('=LET(BAD3D,"0.75+0.5i",IMREAL(COM.MICROSOFT.IMTAN(BAD3D)))', ctx);
    expect(letShadow.status).toBe("OK");

    // COM.MICROSOFT.ISFORMULA: formula cell TRUE, value cell FALSE, range 2D matrix, single-pass OFFSET, 3D -> #VALUE!
    expect(evaluateFormula("=COM.MICROSOFT.ISFORMULA(A1)", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=COM.MICROSOFT.ISFORMULA(A2)", ctx)).toEqual({ status: "OK", value: false });
    const isfMat = evaluateFormula("=COM.MICROSOFT.ISFORMULA(A1:A2)", ctx);
    expect(isfMat.status).toBe("OK");
    expect(isfMat.matrix).toEqual([[true], [false]]);
    volCalls = 0;
    expect(evaluateFormula("=COM.MICROSOFT.ISFORMULA(OFFSET(A1,VOL_OFF,0,1,1))", ctx)).toEqual({ status: "OK", value: true });
    expect(volCalls).toBe(1);
    expect(evaluateFormula("=COM.MICROSOFT.ISFORMULA(S1:S2!A1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // COM.MICROSOFT.AGGREGATE: ignore errors (opt=6), LARGE (fn=14) with single-cell range k (C1:C1 = 2), 3D -> #VALUE!
    expect(evaluateFormula("=COM.MICROSOFT.AGGREGATE(9,6,A1:A5)", ctx)).toEqual({ status: "OK", value: 100 });
    expect(evaluateFormula("=COM.MICROSOFT.AGGREGATE(14,6,A1:A5,C1:C1)", ctx)).toEqual({ status: "OK", value: 30 });
    expect(evaluateFormula("=COM.MICROSOFT.AGGREGATE(9,4,A1:A5)", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula("=COM.MICROSOFT.AGGREGATE(9,6,S1:S2!A1:A2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    volCalls = 0;
    expect(evaluateFormula("=COM.MICROSOFT.AGGREGATE(9,6,OFFSET(A1,VOL_OFF,0,4,1))", ctx)).toEqual({ status: "OK", value: 100 });
    expect(volCalls).toBe(1);
  });
});
