import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  parseFinancialNumber,
  renderPppInfraMarkdown,
  runPppInfraAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportPppInfraAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot HISTORIC Round 150 Red-Team Permanent Regressions (RT150-01 .. RT150-27)", () => {
  test("RT150-01 & RT150-07: Lambda array helpers preserve 1x1 matrixErrors & CHOOSEROWS_ADD/CHOOSECOLS_ADD resolve defined-name index refs + matrixErrors", () => {
    const ctx = {
      currentSheet: "Sheet1",
      resolveDefinedName: (name: string) => (name.toUpperCase() === "IDX_ROW" ? "Sheet1!B1:B2" : undefined),
      getCellValue: (sh: string, col: number, row: number) => {
        if (sh.toLowerCase() === "sheet1" && col === 1 && row === 1) return { status: "OK" as const, value: 100 };
        if (sh.toLowerCase() === "sheet1" && col === 1 && row === 2) return { status: "OK" as const, value: 200 };
        if (sh.toLowerCase() === "sheet1" && col === 1 && row === 3) return { status: "OK" as const, value: 300 };
        if (sh.toLowerCase() === "sheet1" && col === 2 && row === 1) return { status: "OK" as const, value: 1 };
        if (sh.toLowerCase() === "sheet1" && col === 2 && row === 2) return { status: "OK" as const, value: 3 };
        return { status: "OK" as const, value: null };
      },
    };

    // RT150-01: 1x1 matrixErrors inside LAMBDA array body must propagate (never collapse to 0/null!)
    expect(evaluateFormula("=SUM(MAP_ADD(A1:A2,LAMBDA(x,VSTACK(1/0))))", ctx)).toEqual({
      status: "ERROR",
      errorCode: "#DIV/0!",
    });
    expect(evaluateFormula("=SUM(SCAN_ADD(0,A1:A2,LAMBDA(a,v,VSTACK(1/0))))", ctx)).toEqual({
      status: "ERROR",
      errorCode: "#DIV/0!",
    });
    expect(evaluateFormula("=SUM(BYROW_ADD(A1:A2,LAMBDA(r,VSTACK(1/0))))", ctx)).toEqual({
      status: "ERROR",
      errorCode: "#DIV/0!",
    });
    expect(evaluateFormula("=SUM(BYCOL_ADD(A1:A2,LAMBDA(c,VSTACK(1/0))))", ctx)).toEqual({
      status: "ERROR",
      errorCode: "#DIV/0!",
    });
    expect(evaluateFormula("=SUM(MAKEARRAY_ADD(1,2,LAMBDA(r,c,VSTACK(1/0))))", ctx)).toEqual({
      status: "ERROR",
      errorCode: "#DIV/0!",
    });

    // RT150-07: CHOOSEROWS_ADD / CHOOSECOLS_ADD defined-name range index arg + matrixErrors propagation
    expect(evaluateFormula("=SUM(CHOOSEROWS_ADD(A1:A3,IDX_ROW))", ctx)).toEqual({ status: "OK", value: 400 });
    expect(evaluateFormula("=SUM(CHOOSEROWS_ADD(VSTACK(1,1/0),2))", ctx)).toEqual({
      status: "ERROR",
      errorCode: "#DIV/0!",
    });
    expect(evaluateFormula("=SUM(CHOOSECOLS_ADD(HSTACK(1,NA()),2))", ctx)).toEqual({
      status: "ERROR",
      errorCode: "#N/A",
    });
  });

  test("RT150-02, RT150-03, RT150-04, RT150-15, RT150-16, RT150-18: Waterfall availability footing, per-period CFADS bridge, negative-value guards, subtotal/duplicate checks & zero-dash ADSCR", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "PPP_Waterfall_RedTeam",
          rows: [
            ["Highway P3 Concession ($ in millions)", "FY2026"],
            ["Gross Annual Availability Payment", 100],
            ["Net Annual Availability Payment", 98],
            ["Annual Debt Service Coverage Ratio (ADSCR)", 1.3],
            ["Operating Year", "Availability Payment ($M)", "Deductions ($M)", "O&M / Lifecycle ($M)", "CFADS ($M)", "Debt Service ($M)", "ADSCR (x)", "Senior Debt Balance ($M)"],
            ["FY2026", 100, 2, 30, 50, 50, 1.0, 800], // CFADS bridge FAIL: 100 - 2 - 30 = 68 != 50
            ["FY2026", 100, 2, 30, 68, 50, 1.36, 780], // Duplicate period FAIL
            ["FY2027", -10, 0, 10, -20, 50, "—", -5], // Negatives + zero-dash ADSCR (must not emit 0.00x false fail!)
            ["Subtotal - Operating Years 1-5", 190, 4, 70, 98, 150, "", ""],
            ["Total Operating Period", 999, 4, 70, 98, 150, "", ""], // Availability footing FAIL: 999 != 190
          ],
        },
      ]),
      "ppp_wf_rt150.xlsx",
    );
    const rep = runPppInfraAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "PPP-SCHED-FOOT-AVAIL")?.status).toBe("FAIL");
    expect(rep.checks.some((c) => c.id.startsWith("PPP-SCHED-CFADS-") && c.status === "FAIL")).toBe(true);
    expect(rep.checks.find((c) => c.id === "PPP-SCHED-DUP")?.status).toBe("FAIL");
    expect(rep.checks.some((c) => c.id.startsWith("PPP-SCHED-NEG-AVAIL-") && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.id.startsWith("PPP-SCHED-NEG-CFADS-") && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.id.startsWith("PPP-SCHED-NEG-DEBT-") && c.status === "FAIL")).toBe(true);
    // Zero-dash row must NOT parse ADSCR as 0.00x
    const fy27 = rep.periods.find((p) => p.periodLabel === "FY2027");
    expect(fy27).toBeDefined();
    expect(fy27?.adscrX).toBeUndefined();
    // Subtotal row skipped cleanly
    expect(rep.periods.some((p) => /subtotal/i.test(p.periodLabel))).toBe(false);
  });

  test("RT150-05, RT150-13, RT150-14, RT150-23, RT150-24: Non-positive denominators/NPV/life/CapEx checks, single-cost CFADS proof, NPV PLCR<LLCR inversion, NaN option sanitization & MMRA release credit", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "PPP_Bad_Denoms",
          rows: [
            ["Tunnel P3 ($ in millions)", "FY2026"],
            ["Gross Annual Availability Payment", 100],
            ["Availability Deductions", 2],
            ["Net Annual Availability Payment", 98],
            ["Annual O&M Costs", 20],
            ["Cash Flow Available for Debt Service (CFADS)", 60], // Single-cost CFADS proof FAIL: 98 - 20 = 78 != 60
            ["Total Senior Debt Service", 50],
            ["Senior Debt Service Coverage Ratio", 1.2],
            ["Senior Project Debt Outstanding", 500],
            ["NPV of CFADS (Loan Life)", -10],
            ["NPV of CFADS (Project Life)", -20],
            ["Remaining Concession Life (Years)", 0],
            ["Remaining Senior Debt Tenor (Years)", -3],
            ["Total Project CapEx", 0],
            ["Actual Project CapEx", -5],
          ],
        },
      ]),
      "ppp_bad_denoms.xlsx",
    );
    const rep = runPppInfraAudit({
      xlsxModel: wb,
      options: {
        minAdscrX: Number.NaN,
        minLlcrX: Number.POSITIVE_INFINITY,
        minTailYears: Number.NaN,
        maxDeductionPct: Number.NaN,
        minDsraPct: Number.NEGATIVE_INFINITY,
      },
    });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "PPP-CFADS-PROOF")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "PPP-NPV-LOAN-NONPOS")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "PPP-NPV-PROJ-NONPOS")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "PPP-CONC-LIFE-NONPOS")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "PPP-DEBT-TENOR-NEG")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "PPP-CAPEX-NONPOS")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "PPP-ACTUAL-CAPEX-NONPOS")?.status).toBe("FAIL");

    // RT150-14: Computed NPV PLCR < Computed LLCR must FAIL even if headline PLCR >= LLCR
    const invWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "PPP_NPV_Inversion",
          rows: [
            ["Bridge P3 ($ in millions)", "FY2026"],
            ["Net Annual Availability Payment", 115],
            ["Annual O&M Costs", 20],
            ["Lifecycle Major Maintenance", -5], // RT150-24: negative MMRA release credit with positive O&M => 115 - 20 - (-5) = 100
            ["Cash Flow Available for Debt Service (CFADS)", 100],
            ["Total Annual Debt Service", 50],
            ["Senior Project Debt Outstanding", 500],
            ["NPV of CFADS (Loan Life)", 750], // computed LLCR = 1.50x
            ["NPV of CFADS (Project Life)", 650], // computed PLCR = 1.30x < 1.50x!
            ["Loan Life Coverage Ratio (LLCR)", 1.5],
            ["Project Life Coverage Ratio (PLCR)", 1.6], // headline lies!
          ],
        },
      ]),
      "ppp_npv_inv.xlsx",
    );
    const invRep = runPppInfraAudit({ xlsxModel: invWb });
    expect(invRep.checks.find((c) => c.id === "PPP-CFADS-PROOF")?.status).toBe("PASS");
    expect(invRep.checks.find((c) => c.id === "PPP-PLCR-GE-LLCR")?.status).toBe("FAIL");
  });

  test("RT150-08: Punctuation-safe NON_PPP_EXCLUSION_RE blocks merchant wind/solar/power plants without availability payments & parenthesized SaaS / PDF-only Aviation EETC", async () => {
    const windWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Project_Finance_Summary",
          rows: [
            ["North Sea Merchant Wind Power Plant ($ in millions)", "FY2026"],
            ["Cash Flow Available for Debt Service (CFADS)", 65],
            ["Total Annual Debt Service", 50],
            ["Annual Debt Service Coverage Ratio (ADSCR)", 1.3],
            ["DSRA Balance", 25],
            ["DSRA Target", 25],
          ],
        },
      ]),
      "merchant_wind.xlsx",
    );
    expect(runPppInfraAudit({ xlsxModel: windWb }).overallStatus).toBe("INCOMPLETE");

    const parenSaasWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Debt_Summary",
          rows: [
            ["Acme (SaaS) Debt Schedule ($ in millions)", "FY2026"],
            ["Cash Flow Available for Debt Service (CFADS)", 65],
            ["Total Annual Debt Service", 50],
            ["DSRA Balance", 25],
            ["DSRA Target", 25],
          ],
        },
      ]),
      "acme_saas.xlsx",
    );
    expect(runPppInfraAudit({ xlsxModel: parenSaasWb }).overallStatus).toBe("INCOMPLETE");
  });

  test("RT150-09 & RT150-10: Trailing-paren percent labels & General-format decimal fractions (0.992 -> 99.2%, 0.85 -> 85%, 1.0 -> 100%) parse cleanly", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "PPP_Pct_Normalization",
          rows: [
            ["Metro P3 ($ in millions)", "FY2026"],
            ["Gross Annual Availability Payment", 100],
            ["Performance Deductions", 1],
            ["Net Annual Availability Payment", 99],
            ["Performance Deduction (%)", 1.0],
            ["Asset Availability (%)", 99.2], // RT150-09: trailing paren matches!
            ["Senior Debt Gearing", 0.85], // RT150-10: plain decimal without % in label => 85%
            ["Senior Project Debt Outstanding", 850],
            ["Total Project CapEx", 1000],
            ["DSRA Balance", 25],
            ["DSRA Target", 25],
            ["DSRA (%)", 100.0], // RT150-09: trailing paren matches!
            ["MMRA Balance", 15],
            ["MMRA Target", 15],
            ["MMRA Funding Ratio", 1.0], // RT150-10: plain decimal without % in label => 100%
          ],
        },
      ]),
      "ppp_pct.xlsx",
    );
    const rep = runPppInfraAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.deductionRatePct).toBeCloseTo(1.0, 2);
    expect(rep.metrics.availabilityPct).toBeCloseTo(99.2, 2);
    expect(rep.metrics.debtGearingPct).toBeCloseTo(85.0, 2);
    expect(rep.metrics.dsraFundingRatioPct).toBeCloseTo(100.0, 2);
    expect(rep.metrics.mmraFundingRatioPct).toBeCloseTo(100.0, 2);

    // Also verify Asset Availability Uptime plain decimal without % (0.992 -> 99.2%)
    const wb2 = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "PPP_Uptime_Dec",
          rows: [
            ["Metro P3 ($ in millions)", "FY2026"],
            ["Gross Annual Availability Payment", 100],
            ["Asset Availability Uptime", 0.992],
          ],
        },
      ]),
      "ppp_uptime_dec.xlsx",
    );
    const rep2 = runPppInfraAudit({ xlsxModel: wb2 });
    expect(rep2.metrics.availabilityPct).toBeCloseTo(99.2, 2);
  });

  test("RT150-11, RT150-12, RT150-20: PDF Actual-over-Projected column selection, PDF waterfall + narrativeClaims ingestion, cross-type unit rejection & currency priority", () => {
    const mkCell = (colIndex: number, colHeader: string, rawText: string, rowIndex: number, rowLabel: string) => {
      const cleaned = rawText.replace(/\s*(?:x|yrs?|years?|days?)\s*$/i, "").trim();
      const parsed = parseFinancialNumber(cleaned)!;
      return {
        id: `c-${rowIndex}-${colIndex}`,
        page: 1,
        rowIndex,
        rowLabel,
        colIndex,
        colHeader,
        rawText,
        parsed,
        bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
        rowBbox: { page: 1, x: 0, y: 0, w: 100, h: 10, pageWidth: 612, pageHeight: 792 },
        appliedScale: 1n,
        scaleSource: "none" as const,
        isBold: false,
        isUnderlined: false,
        isSubtotal: false,
        isTotal: false,
        underlineKind: "none" as const,
        extractionConfidence: "EXACT" as const,
      };
    };
    const mkRow = (rowIndex: number, label: string, cells: ReturnType<typeof mkCell>[]) => ({
      rowIndex,
      label,
      cells,
      isSubtotal: false,
      isTotal: /^total/i.test(label),
      underlineKind: "none" as const,
    });
    const pdf: PdfExtractionResult = {
      fileName: "euro_ppp_trustee.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [
        {
          id: "t1",
          page: 1,
          title: "EuroTunnel P3 Availability Concession Summary",
          bannerScale: 1_000_000n,
          headers: ["Metric", "Projected", "Actual"],
          rows: [
            mkRow(0, "Gross Annual Availability Payment", [
              mkCell(0, "Projected", "€120", 0, "Gross"),
              mkCell(1, "Actual", "€100", 0, "Gross"),
            ]),
            mkRow(1, "Performance Deductions", [
              mkCell(0, "Projected", "€0", 1, "Ded"),
              mkCell(1, "Actual", "€1", 1, "Ded"),
            ]),
            mkRow(2, "Net Annual Availability Payment", [
              mkCell(0, "Projected", "€120", 2, "Net"),
              mkCell(1, "Actual", "€99", 2, "Net"),
            ]),
            mkRow(3, "Annual Debt Service Coverage Ratio (ADSCR)", [
              mkCell(0, "Projected", "25 yrs", 3, "ADSCR"), // RT150-12: wrong unit
              mkCell(1, "Actual", "25 yrs", 3, "ADSCR"), // RT150-12: must be rejected!
            ]),
            mkRow(4, "Concession Tail", [
              mkCell(0, "Projected", "365 days", 4, "Tail"),
              mkCell(1, "Actual", "365 days", 4, "Tail"), // RT150-12: days rejected for YEARS field
            ]),
          ],
        },
        {
          id: "t2",
          page: 1,
          title: "Concession Cash Flow Waterfall",
          bannerScale: 1_000_000n,
          headers: ["Operating Year", "Availability Payment", "Deductions", "O&M Costs", "CFADS", "Debt Service", "ADSCR"],
          rows: [
            mkRow(0, "FY2026", [
              mkCell(0, "Availability Payment", "100", 0, "FY2026"),
              mkCell(1, "Deductions", "1", 0, "FY2026"),
              mkCell(2, "O&M Costs", "34", 0, "FY2026"),
              mkCell(3, "CFADS", "65", 0, "FY2026"),
              mkCell(4, "Debt Service", "50", 0, "FY2026"),
              mkCell(5, "ADSCR", "1.30x", 0, "FY2026"),
            ]),
          ],
        },
      ],
      narrativeClaims: [
        {
          id: "nc1",
          page: 1,
          label: "Loan Life Coverage Ratio (LLCR)",
          contextSnippet: "LLCR of 1.35x",
          rawText: "1.35x",
          parsed: parseFinancialNumber("1.35")!,
          bbox: { page: 1, x: 0, y: 0, w: 40, h: 10, pageWidth: 612, pageHeight: 792 },
        },
      ],
      allNumericCells: [],
      warnings: [],
    };
    const rep = runPppInfraAudit({ pdfModel: pdf });
    expect(rep.metrics.currency).toBe("EUR");
    expect(rep.metrics.grossAvailabilityPayment).toBeCloseTo(100_000_000, -3); // Actual (€100M) selected over Projected (€120M)!
    expect(rep.metrics.adscrX).toBeUndefined(); // "25 yrs" rejected!
    expect(rep.metrics.concessionTailYears).toBeUndefined(); // "365 days" rejected!
    expect(rep.metrics.llcrX).toBeCloseTo(1.35, 2); // narrativeClaim ingested!
    expect(rep.periods.length).toBe(1); // PDF waterfall parsed!
  });

  test("RT150-17, RT150-19, RT150-22, RT150-25: No bannerScale poisoning from row 2 metric, exact ($) unit scale, horizontal side-by-side layout, Variance/Prior sheet filtering", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Prior_Year_Archive",
          rows: [
            ["Prior Summary ($ in millions)", "FY2025"],
            ["Cash Flow Available for Debt Service (CFADS)", 999],
          ],
        },
        {
          name: "PPP_SideBySide",
          rows: [
            ["Metro P3 ($)", "FY2026", "Variance", "", "Operating Year", "Availability Payment ($)", "CFADS ($)", "Debt Service ($)", "ADSCR (x)"],
            ["Gross Annual Availability Payment ($M)", 100, 5, "", "FY2026", 100_000_000, 65_000_000, 50_000_000, 1.3],
            ["Performance Deductions ($)", 1_000_000, 0, "", "FY2027", 102_000_000, 66_300_000, 51_000_000, 1.3],
            ["Net Annual Availability Payment ($)", 99_000_000, 5_000_000, "", "", "", "", "", ""],
            ["MMRA Reserve Contribution ($)", 5_000_000, 0, "", "", "", "", "", ""], // RT150-22: must NOT match lifecycleMajorMaint!
            ["Cash Flow Available for Debt Service (CFADS) ($)", 65_000_000, 0, "", "", "", "", "", ""],
            ["Total Annual Debt Service ($)", 50_000_000, 0, "", "", "", "", "", ""],
          ],
        },
      ]),
      "ppp_side_by_side.xlsx",
    );
    const rep = runPppInfraAudit({ xlsxModel: wb });
    // Row 2 ($M) must NOT poison row 3-7 ($) to millions!
    expect(rep.metrics.grossAvailabilityPayment).toBe(100_000_000);
    expect(rep.metrics.performanceDeductions).toBe(1_000_000);
    expect(rep.metrics.netAvailabilityPayment).toBe(99_000_000);
    expect(rep.metrics.lifecycleMajorMaint).toBeUndefined();
    expect(rep.metrics.cfads).toBe(65_000_000);
    expect(rep.periods.length).toBe(2);
    expect(rep.overallStatus).toBe("PASS");
  });

  test("RT150-06, RT150-21, RT150-26: ANSI ESC stripping in Markdown/CLI safeMd, exporter =SUM() for Deductions & O&M, and 32,760-char safeText cap", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "PPP_Export_Check",
          rows: [
            ["Canal P3 ($ in millions)", "FY2026"],
            ["Gross Annual Availability Payment", 100],
            ["Performance Deductions", 1],
            ["Net Annual Availability Payment", 99],
            ["Cash Flow Available for Debt Service (CFADS)", 65],
            ["Total Annual Debt Service", 50],
            ["Operating Year", "Availability Payment ($M)", "Deductions ($M)", "O&M / Lifecycle ($M)", "CFADS ($M)", "Debt Service ($M)", "ADSCR (x)"],
            ["FY2026", 100, 1, 34, 65, 50, 1.3],
            ["FY2027", 102, 1.5, 34.5, 66, 50, 1.32],
          ],
        },
      ]),
      "canal\x1b[31m_p3.xlsx",
    );
    const rep = runPppInfraAudit({ xlsxModel: wb });
    const md = renderPppInfraMarkdown(rep, { clientName: "Canal \x1b[31mP3\x1b[0m", engagementPeriod: "FY2026\x1b[2J" });
    expect(md).not.toContain("\x1b");
    expect(md).toContain("Canal [31mP3[0m".replace("[31m", "\\[31m").replace("[0m", "\\[0m"));

    const outBytes = exportPppInfraAuditXlsx(rep, { clientName: "A".repeat(40_000), engagementPeriod: "FY2026" });
    const outWb = await parseXlsxBytes(outBytes, "ppp_out.xlsx");
    const s1 = outWb.sheets[0]!;
    expect(String(s1.cells.get("B3")?.evaluatedValue ?? "").length).toBeLessThanOrEqual(32760);
    const s2 = outWb.sheets[1]!;
    expect(s2.cells.get("C4")?.formula).toBe("=SUM(C2:C3)");
    expect(s2.cells.get("D4")?.formula).toBe("=SUM(D2:D3)");
    expect(Number(s2.cells.get("C4")?.evaluatedValue)).toBeCloseTo(2_500_000, -3);
    expect(Number(s2.cells.get("D4")?.evaluatedValue)).toBeCloseTo(68_500_000, -3);

    // RT150-06: CLI safeMd strips ANSI ESC (\x1b) cleanly in JSON / memo output
    const dir = mkdtempSync(join(tmpdir(), "cf-rt150-cli-"));
    try {
      const inPath = join(dir, "ppp.xlsx");
      const outMemo = join(dir, "memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "PPP_CLI",
            rows: [
              ["Canal P3 ($ in millions)", "FY2026"],
              ["Gross Annual Availability Payment", 100],
              ["Performance Deductions", 1],
              ["Net Annual Availability Payment", 99],
            ],
          },
        ]),
      );
      const rc = await runCli(["ppp", inPath, "--client", "Ansi\x1b[31mClient", "--out-memo", outMemo]);
      expect(rc).toBe(0);
      expect(readFileSync(outMemo, "utf-8")).not.toContain("\x1b");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
