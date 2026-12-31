import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  CROSSFOOT_VERSION,
  parseFinancialNumber,
  renderVentureDebtMarkdown,
  runVentureDebtAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportVentureDebtAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v15.6.0 — 34th Enterprise Super-Engine (Institutional Private Credit & Venture Debt, Warrant Coverage Dilution, EOT Exit Fee, Cash Runway & Tranche Milestones) + 1,690 Canonical Functions", () => {
  test("1. Clean Institutional Venture Debt Facility & Tranche Schedule passes 100/100 (A+) & exports live 2-tab .xlsx", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    // Stratos AI Cloud Inc. — $50M Venture Term Loan ($ in millions):
    // Commitment = 50, Drawn = 30, Undrawn = 20 (Utilization = 60%)
    // Post-Money EV = 250 -> LTV = 30/250 = 12.0%; ARR = 40 -> Debt/ARR = 0.75x; Last Equity Round = 100 -> 30%
    // Base Rate (Prime) = 7.50%, Floor = 7.00%, Cash Margin = 3.25% -> Cash Coupon = 10.75%
    // Origination Fee = 1.00%, EOT Fee = 5.00% -> EOT Amount = 1.50M
    // Term = 48m (4.0y), IO = 18m, Amort = 30m -> WAL = (18 + 15)/12 = 2.75y
    // Implied All-In Yield band: full-term 10.75 + 6/4 = 12.25% .. WAL 10.75 + 6/2.75 = 12.93% -> Reported = 12.60%
    // Monthly IO Interest = 30 * 10.75% / 12 = 0.26875M; Monthly Amort Principal = 30 / 30 = 1.00M
    // Warrant Coverage = 6.0% of $50M = $3.00M; Strike Price = $10.00 -> 300,000 shares; FD Shares = 25,000,000 -> Dilution = 1.20%
    // Unrestricted Cash = 45M, Monthly Net Burn = 2.0M -> Runway = 22.5 mos; Min Cash Cov = 15M; Min ARR Cov = 30M; Cash/Debt = 1.50x
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "Venture_Debt_Facility",
        rows: [
          ["Stratos AI Cloud Inc. — Institutional Venture Debt Term Loan & Covenants ($ in millions)", "", ""],
          ["Metric", "FY2026", "Notes"],
          ["Total Facility Commitment", { formula: "=B4+B5", value: 50 }, "SVB / Hercules Senior Secured"],
          ["Drawn Principal", 30, "Tranche A Funded at Close"],
          ["Undrawn Availability", 20, "Tranches B & C Milestone"],
          ["Facility Utilization (%)", { formula: "=B4/B3*100", value: 60.0 }, "Drawn / Commitment"],
          ["Post-Money Enterprise Value", 250, "Series C Post-Money EV"],
          ["Loan-to-Enterprise-Value (LTV %)", { formula: "=B4/B7*100", value: 12.0 }, "Drawn / Post-Money EV"],
          ["Annual Recurring Revenue (ARR)", 40, "Contracted SaaS ARR"],
          ["Debt-to-ARR Multiple (x)", { formula: "=B4/B9", value: 0.75 }, "Drawn / ARR"],
          ["Last Equity Round Size", 100, "Series C Proceeds"],
          ["Debt-to-Last-Equity-Round (%)", { formula: "=B4/B11*100", value: 30.0 }, "<= 35% Discipline"],
          ["Base Rate (Prime)", 7.5, "WSJ Prime"],
          ["Base Rate Floor (%)", 7.0, "Contractual Floor"],
          ["Cash Margin (%)", 3.25, "Credit Spread"],
          ["Cash Coupon Rate (%)", { formula: "=MAX(B13,B14)+B15", value: 10.75 }, "Floating Cash Coupon"],
          ["Origination Fee (%)", 1.0, "Upfront OID"],
          ["End-of-Term (EOT) Fee (%)", 5.0, "Final Payment Fee"],
          ["End-of-Term (EOT) Fee Amount", { formula: "=B4*B18/100", value: 1.5 }, "Drawn * EOT %"],
          ["Total Facility Term (months)", 48, "4-Year Maturity"],
          ["Interest-Only Period (months)", 18, "18m IO Window"],
          ["Amortization Period (months)", { formula: "=B20-B21", value: 30 }, "30m Straight-Line"],
          ["Effective All-In Yield (%)", 12.6, "Cash + Amortized Fees"],
          ["Monthly IO Interest Payment", { formula: "=B4*B16/100/12", value: 0.26875 }, "Drawn * Coupon / 12"],
          ["Monthly Amortizing Principal", { formula: "=B4/B22", value: 1.0 }, "Drawn / Amort Months"],
          ["Warrant Coverage (%)", 6.0, "% of Facility Commitment"],
          ["Warrant Dollar Value", { formula: "=B3*B26/100", value: 3.0 }, "$3.0M Notional"],
          ["Warrant Strike Price ($)", 10.0, "Series C Preferred Price"],
          ["Warrant Shares", 300000, "Value / Strike"],
          ["Fully Diluted Shares", 25000000, "Cap Table FD Shares"],
          ["Warrant Dilution (%)", { formula: "=B29/B30*100", value: 1.2 }, "FD Equity Dilution"],
          ["Unrestricted Cash", 45, "Operating Bank Balance"],
          ["Monthly Net Burn", 2.0, "Net Cash Burn / Month"],
          ["Cash Runway (months)", { formula: "=B32/B33", value: 22.5 }, "Cash / Burn"],
          ["Minimum Cash Covenant", 15, "Liquidity Covenant Floor"],
          ["Minimum ARR Covenant", 30, "Minimum ARR Floor"],
          ["Cash-to-Debt Coverage (x)", { formula: "=B32/B4", value: 1.5 }, "Cash / Drawn Principal"],
        ],
      },
      {
        name: "Tranche_Milestones",
        rows: [
          ["Facility Tranche Draw Milestone Schedule ($ in millions)"],
          ["Tranche", "Milestone / Condition", "Commitment", "Drawn", "Undrawn", "Status"],
          ["Tranche A", "Initial Closing", 30, 30, { formula: "=C3-D3", value: 0 }, "Funded"],
          ["Tranche B", "ARR >= $45M", 10, 0, { formula: "=C4-D4", value: 10 }, "Available"],
          ["Tranche C", "ARR >= $55M", 10, 0, { formula: "=C5-D5", value: 10 }, "Milestone"],
          ["Total", "", { formula: "=SUM(C3:C5)", value: 50 }, { formula: "=SUM(D3:D5)", value: 30 }, { formula: "=SUM(E3:E5)", value: 20 }, ""],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(xlsxBytes, "stratos_venture_debt.xlsx");
    const rep = runVentureDebtAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(22);
    expect(rep.metrics.vdebtScore).toBe(100);
    expect(rep.metrics.vdebtGrade).toBe("A+");
    expect(rep.metrics.ltvPct).toBeCloseTo(12.0, 2);
    expect(rep.metrics.debtToArrX).toBeCloseTo(0.75, 2);
    expect(rep.metrics.monthlyNetBurn).toBeCloseTo(2e6, 0);
    expect(rep.metrics.cashRunwayMonths).toBeCloseTo(22.5, 1);
    expect(rep.metrics.warrantDilutionPct).toBeCloseTo(1.2, 2);
    expect(rep.checks.some((c) => c.id === "VDEBT-RUNWAY-PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.id === "VDEBT-LAST-ROUND-PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.tranches.length).toBe(3);

    const md = renderVentureDebtMarkdown(rep, { clientName: "Stratos AI Cloud Inc.", engagementPeriod: "FY2026" });
    expect(md).toContain("Enterprise Super-Engine #34");
    expect(md).toContain("Stratos AI Cloud Inc.");

    const expBytes = exportVentureDebtAuditXlsx(rep, { clientName: "Stratos AI Cloud Inc." });
    const expWb = await parseXlsxBytes(expBytes, "vdebt_audit.xlsx");
    expect(expWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Venture_Debt_Audit", "_Crossfoot_VDebt_Tranches"]);
    const auditSh = expWb.sheets[0]!;
    expect(auditSh.cells.get("B10")?.evaluatedValue).toBe(rep.checks.length);
    expect(auditSh.cells.get("B11")?.evaluatedValue).toBe(rep.passCount);
    expect(auditSh.cells.get("B13")?.evaluatedValue).toBe(0);
    // Re-auditing exported workbook MUST be idempotent (INCOMPLETE!)
    expect(runVentureDebtAudit({ xlsxModel: expWb }).overallStatus).toBe("INCOMPLETE");
  });

  test("2. Detects LTV Breach (>40%), Debt/ARR Breach (>2x), Broken EOT Fee, Excessive Warrant Dilution (>5%), Runway Distress (<6m), Cash & ARR Covenant Breaches, Duplicate Tranches & Formula Errors", async () => {
    const brokenXlsx = buildCleanXlsxBytes([
      {
        name: "Venture_Debt_Distress",
        rows: [
          ["Distressed Venture Borrower ($ in millions)"],
          ["Total Facility Commitment", 60],
          ["Drawn Principal", 50],
          ["Undrawn Availability", 5], // Broken bridge! 50+5 != 60
          ["Post-Money Enterprise Value", 100],
          ["Loan-to-Enterprise-Value (LTV %)", 50.0], // > 40% LTV FAIL!
          ["Annual Recurring Revenue (ARR)", 20],
          ["Debt-to-ARR Multiple (x)", 2.5], // > 2.0x FAIL!
          ["End-of-Term (EOT) Fee (%)", 6.0],
          ["End-of-Term (EOT) Fee Amount", 1.0], // Broken! Actual = 3.0
          ["Total Facility Term (months)", 36],
          ["Interest-Only Period (months)", 42], // IO > Term FAIL!
          ["Warrant Coverage (%)", 10.0],
          ["Warrant Dollar Value", 6.0],
          ["Warrant Strike Price ($)", 2.0],
          ["Warrant Shares", 3000000],
          ["Fully Diluted Shares", 50000000],
          ["Warrant Dilution (%)", 6.0], // > 5.0% FAIL!
          ["Unrestricted Cash", 8],
          ["Monthly Net Burn", 2.0],
          ["Cash Runway (months)", 4.0], // < 6m DISTRESS FAIL!
          ["Minimum Cash Covenant", 12], // Cash 8 < 12 BREACH FAIL!
          ["Minimum ARR Covenant", 25], // ARR 20 < 25 BREACH FAIL!
          ["Broken Cell", { formula: "=1/0", value: "#DIV/0!" }],
        ],
      },
      {
        name: "Tranche_Schedule",
        rows: [
          ["Tranche", "Milestone", "Commitment", "Drawn", "Undrawn"],
          ["Tranche A", "Close", 30, 35, -5], // Negative undrawn FAIL!
          ["Tranche A", "Dupe", 20, 15, 5], // Duplicate tranche FAIL!
          ["Total", "", 60, 50, 0], // Commitment sum 50 != 60 FAIL!
        ],
      },
    ]);

    const wb = await parseXlsxBytes(brokenXlsx, "distressed_vdebt.xlsx");
    const rep = runVentureDebtAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.metrics.vdebtScore).toBeLessThanOrEqual(55);
    const fails = new Set(rep.checks.filter((c) => c.status === "FAIL").map((c) => c.id));
    expect(fails.has("VDEBT-ERR-1")).toBe(true);
    expect(fails.has("VDEBT-COMMIT-BRIDGE")).toBe(true);
    expect(fails.has("VDEBT-LTV-GATE")).toBe(true);
    expect(fails.has("VDEBT-DEBT-ARR-GATE")).toBe(true);
    expect(fails.has("VDEBT-EOT-FEE-PROOF")).toBe(true);
    expect(fails.has("VDEBT-IO-LE-TERM")).toBe(true);
    expect(fails.has("VDEBT-WARRANT-DILUTION-GATE")).toBe(true);
    expect(fails.has("VDEBT-RUNWAY-GATE")).toBe(true);
    expect(fails.has("VDEBT-MIN-CASH-COV")).toBe(true);
    expect(fails.has("VDEBT-MIN-ARR-COV")).toBe(true);
    expect(fails.has("VDEBT-TRANCHE-DUPES")).toBe(true);
    expect(fails.has("VDEBT-TRANCHE-FOOT-COMMIT")).toBe(true);
  });

  test("3. Real-Banner PDF Venture Debt Extraction + Non-Venture-Debt Rejection Gate", async () => {
    const mkBox = (x: number, y: number, w: number, h: number) => ({ page: 1, x, y, w, h, pageWidth: 612, pageHeight: 792 });
    const mkBannerRow = (rowIndex: number, label: string, raw: string) => ({
      rowIndex,
      label,
      labelBBox: mkBox(10, 100 + rowIndex * 14, 90, 12),
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      cells: [
        {
          id: `c-${rowIndex}`,
          page: 1,
          rowIndex,
          colIndex: 1,
          rowLabel: label,
          colHeader: "FY2026",
          rawText: raw,
          parsed: parseFinancialNumber(raw, { bannerScale: 1_000_000n })!,
          bbox: mkBox(150, 100 + rowIndex * 14, 80, 12),
          appliedScale: 1_000_000n,
          scaleSource: "banner" as const,
          isSubtotal: false,
          isTotal: false,
          underlineKind: "none" as const,
          extractionConfidence: "EXACT" as const,
        },
      ],
    });
    const pdf: PdfExtractionResult = {
      fileName: "venture_debt_term_sheet.pdf",
      sha256Hex: "4".repeat(64),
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
          title: "Venture Debt Facility Term Sheet ($ in millions)",
          bannerScale: 1_000_000n,
          bannerText: "$ in millions",
          headers: ["Metric", "FY2026"],
          rows: [
            mkBannerRow(0, "Total Facility Commitment", "50"),
            mkBannerRow(1, "Drawn Principal", "30"),
            mkBannerRow(2, "Undrawn Availability", "20"),
            mkBannerRow(3, "Post-Money Enterprise Value", "250"),
            mkBannerRow(4, "Loan-to-Enterprise-Value (LTV %)", "12.00%"),
            mkBannerRow(5, "Unrestricted Cash", "45"),
            mkBannerRow(6, "Monthly Net Burn", "2.0"),
            mkBannerRow(7, "Cash Runway (months)", "22.5"),
          ],
        },
      ],
    };

    const pdfRep = runVentureDebtAudit({ pdfModel: pdf });
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.metrics.totalCommitment).toBeCloseTo(50e6, 0);
    expect(pdfRep.metrics.ltvPct).toBeCloseTo(12.0, 2);
    expect(pdfRep.metrics.cashRunwayMonths).toBeCloseTo(22.5, 1);

    // Non-Venture-Debt P&L (even with formula error) must return INCOMPLETE!
    const saasWb = await parseXlsxBytes(
      buildCleanXlsxBytes([{ name: "P_and_L", rows: [["Revenue", 500], ["EBITDA", 120], ["Err", { formula: "=1/0", value: "#DIV/0!" }]] }]),
      "saas.xlsx",
    );
    expect(runVentureDebtAudit({ xlsxModel: saasWb }).overallStatus).toBe("INCOMPLETE");
  });

  test("4. ALL +10 v15.6.0 Calc-24.2-native *_ADD handlers (1,690 CANONICAL FNS!) + ARRAYFORMULA + strict guards", () => {
    const dataS = [1, 2, 3, 4];
    const dataT = [100, 120, 140, 160];
    const ctx: EvalContext = {
      currentSheet: "S1",
      getCellValue: (sheet, col, row) => {
        if (sheet === "Data" && col === 19 && row >= 1 && row <= 4) return { status: "OK", value: dataS[row - 1]! };
        if (sheet === "Data" && col === 20 && row >= 1 && row <= 4) return { status: "OK", value: dataT[row - 1]! };
        if (col === 1 && row === 1) return { status: "OK", value: 10 };
        if (col === 2 && row === 1) return { status: "OK", value: 20 };
        return { status: "OK", value: null };
      },
    };

    const checkEq = (f1: string, f2: string) => {
      const r1 = evaluateFormula(f1, ctx);
      const r2 = evaluateFormula(f2, ctx);
      expect(r1.status).toBe("OK");
      expect(r2.status).toBe("OK");
      if (typeof r2.value === "boolean") expect(r1.value).toBe(r2.value);
      else expect(Math.abs(Number(r1.value) - Number(r2.value))).toBeLessThanOrEqual(1e-10);
    };

    checkEq("=FORECAST.ETS.PI.MULT_ADD(23,Data!T1:T4,Data!S1:S4,0.85,0)", "=FORECAST.ETS.PI.MULT(23,Data!T1:T4,Data!S1:S4,0.85,0)");
    checkEq("=FORECAST.ETS.STAT.MULT_ADD(Data!T1:T4,Data!S1:S4,8,0)", "=FORECAST.ETS.STAT.MULT(Data!T1:T4,Data!S1:S4,8,0)");
    checkEq("=ADD_ADD(156.25,843.75)", "=156.25+843.75");
    checkEq("=MINUS_ADD(2500.5,940.5)", "=2500.5-940.5");
    checkEq("=MULTIPLY_ADD(32.5,48)", "=32.5*48");
    checkEq("=DIVIDE_ADD(15600,12.5)", "=15600/12.5");
    checkEq("=POW_ADD(1.08,5)", "=1.08^5");
    checkEq("=EQ_ADD(1560,1560)", "=(1560=1560)");
    checkEq("=NE_ADD(1560,1550)", "=(1560<>1550)");
    checkEq("=GT_ADD(1560,1550)", "=(1560>1550)");

    // 1x1 range, 1x1 matrix & ARRAYFORMULA broadcast
    expect(evaluateFormula("=ADD_ADD(A1:A1,5)", ctx)).toEqual({ status: "OK", value: 15 });
    expect(evaluateFormula("=POW_ADD(TRANSPOSE(2),5)", ctx)).toEqual({ status: "OK", value: 32 });
    expect(evaluateFormula("=ARRAYFORMULA(ADD_ADD(A1:B1,5))", ctx).matrix?.[0]).toEqual([15, 25]);
    expect(evaluateFormula("=ARRAYFORMULA(GT_ADD(A1:B1,15))", ctx).matrix?.[0]).toEqual([false, true]);

    // Strict guards: multi-cell range -> #VALUE!, boolean -> #VALUE!, empty_arg -> #VALUE!, 3D ref -> #VALUE!, matrixErrors -> #DIV/0!
    expect(evaluateFormula("=ADD_ADD(A1:B1,5)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=MINUS_ADD(TRUE,5)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=MULTIPLY_ADD(5,)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=DIVIDE_ADD(10,0)", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula("=POW_ADD(HSTACK(1/0,2),3)", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula("=EQ_ADD(SUM(S1:S2!A1),1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=NE_ADD(A1:B1,10)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=GT_ADD(10,)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=FORECAST.ETS.PI.MULT_ADD(SUM(S1:S2!A1),Data!T1:T4,Data!S1:S4,0.85,0)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=FORECAST.ETS.STAT.MULT_ADD(Data!T1:T4,Data!S1:S4,TRUE,0)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // RT146-20: Differentiate multiplicative ETS from additive ETS on noisy/seasonal positive series & verify #NUM! on non-positive values!
    const sTimes = [1, 2, 3, 4, 5, 6, 7, 8];
    const sVals = [100, 180, 130, 90, 125, 230, 160, 110];
    const negVals = [100, -10, 130, 90];
    const multCtx: EvalContext = {
      currentSheet: "S1",
      getCellValue: (_sh, col, row) => {
        if (col === 1 && row >= 1 && row <= 8) return { status: "OK", value: sTimes[row - 1]! };
        if (col === 2 && row >= 1 && row <= 8) return { status: "OK", value: sVals[row - 1]! };
        if (col === 3 && row >= 1 && row <= 4) return { status: "OK", value: negVals[row - 1]! };
        return { status: "OK", value: null };
      },
    };
    const piMult = evaluateFormula("=FORECAST.ETS.PI.MULT_ADD(9,B1:B8,A1:A8,0.95,4)", multCtx);
    const piAdd = evaluateFormula("=FORECAST.ETS.PI.ADD_ADD(9,B1:B8,A1:A8,0.95,4)", multCtx);
    expect(piMult.status).toBe("OK");
    expect(piAdd.status).toBe("OK");
    expect(Number(piMult.value)).toBeGreaterThan(0);
    expect(Math.abs(Number(piMult.value) - Number(piAdd.value))).toBeGreaterThan(1e-4);
    expect(evaluateFormula("=FORECAST.ETS.PI.MULT_ADD(5,C1:C4,A1:A4,0.95,0)", multCtx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
  });

  test("5. CLI `crossfoot vdebt` end-to-end JSON, --out-xlsx, --out-memo & --fail-on-red exit codes", () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v156-cli-"));
    try {
      const inPath = join(dir, "venture_debt.xlsx");
      const outXlsx = join(dir, "vdebt_audit.xlsx");
      const outMemo = join(dir, "vdebt_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Venture_Debt",
            rows: [
              ["Stratos Venture Debt ($ in millions)"],
              ["Total Facility Commitment", 50],
              ["Drawn Principal", 30],
              ["Undrawn Availability", 20],
              ["Post-Money Enterprise Value", 250],
              ["Loan-to-Enterprise-Value (LTV %)", 12.0],
              ["Annual Recurring Revenue (ARR)", 40],
              ["Debt-to-ARR Multiple (x)", 0.75],
              ["Unrestricted Cash", 45],
              ["Monthly Net Burn", 2.0],
              ["Cash Runway (months)", 22.5],
            ],
          },
        ]),
      );

      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "vdebt",
          inPath,
          "--max-ltv-pct",
          "25%",
          "--max-debt-to-arr-x",
          "1.25x",
          "--min-runway-months",
          "12m",
          "--max-warrant-dilution-pct",
          "2.5%",
          "--out-xlsx",
          outXlsx,
          "--out-memo",
          outMemo,
          "--json",
          "--fail-on-red",
        ],
        { cwd: process.cwd(), encoding: "utf-8" },
      );
      expect(res.status).toBe(0);
      const parsed = JSON.parse(res.stdout) as { overallStatus: string; metrics: { vdebtScore: number } };
      expect(parsed.overallStatus).toBe("PASS");
      expect(parsed.metrics.vdebtScore).toBe(100);
      expect(readFileSync(outMemo, "utf-8")).toContain("Enterprise Super-Engine #34");
      expect(readFileSync(outXlsx).byteLength).toBeGreaterThan(2000);

      const badFlag = spawnSync("bun", ["run", "packages/cli/src/index.ts", "vdebt", inPath, "--bad-flag", "1"], {
        cwd: process.cwd(),
        encoding: "utf-8",
      });
      expect(badFlag.status).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
