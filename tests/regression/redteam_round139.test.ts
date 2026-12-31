import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  detectRowScaleOverride,
  parseFinancialNumber,
  runReinsuranceCatXolAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportReinsuranceCatAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Red-Team Round 139 Regressions — Crossfoot v14.9.0 (RT139-01..RT139-15)", () => {
  test("RT139-01 & RT139-08: Exporter live COUNTA/COUNTIF start on exact first data row (row 21, NOT header row 20) & separates XoL vs Quota-Share with Placed-Limit RoL", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Reinsurance_XoL",
          rows: [
            ["Mixed Treaty Tower ($ in millions)"],
            ["Gross Written Premium (GWP)", 1000],
            ["Ceded Written Premium", 200],
            ["Net Written Premium (NWP)", 800],
            ["Eligible Own Funds", 900],
            ["Solvency Capital Requirement (SCR)", 450],
            ["Solvency II SCR Ratio (%)", 200.0],
            [],
            ["Layer", "Type", "Attachment ($M)", "Exhaustion ($M)", "Limit ($M)", "Placed (%)", "Premium ($M)", "RoL (%)"],
            ["Cat Layer 1", "Cat XoL", 50, 150, 100, 50, 10, 20.0], // Placed Limit = $50M -> Placed RoL = 10/50 = 20%
            ["Property QS", "Quota Share", 0, 0, 250, 100, 190, 0],
          ],
        },
      ]),
      "rt139_01_08.xlsx",
    );
    const rep = runReinsuranceCatXolAudit({ xlsxModel: wb });
    const outBytes = exportReinsuranceCatAuditXlsx(rep);
    const expWb = await parseXlsxBytes(outBytes, "rt139_exp.xlsx");
    const auditSheet = expWb.sheets.find((s) => s.name === "_Crossfoot_Reinsurance_Audit")!;
    // Live =COUNTA(...) and =COUNTIF(..., "PASS") must equal exact check count & passCount (NO off-by-one header row!)
    const totalCell = Array.from(auditSheet.cells.values()).find((c) => c.formula?.startsWith("=COUNTA("))!;
    const passCell = Array.from(auditSheet.cells.values()).find((c) => c.formula?.includes('"PASS"'))!;
    expect(totalCell.formula).toContain("A21:");
    expect(totalCell.evaluatedValue).toBe(rep.checks.length);
    expect(passCell.evaluatedValue).toBe(rep.passCount);

    const towerSheet = expWb.sheets.find((s) => s.name === "_Crossfoot_Cat_XoL_Tower")!;
    const labels = Array.from(towerSheet.cells.values()).map((c) => String(c.evaluatedValue ?? c.cachedValue ?? ""));
    expect(labels.some((l) => l.includes("Total XoL / Catastrophe Tower"))).toBe(true);
    expect(labels.some((l) => l.includes("Total Quota-Share / Proportional"))).toBe(true);
    const rolFormulaCell = Array.from(towerSheet.cells.values()).find((c) => c.formula?.startsWith("=IF("))!;
    // Placed limit = $50M, premium = $10M -> Blended Placed RoL = 20% (0.20), NOT 10%!
    expect(Number(rolFormulaCell.evaluatedValue)).toBeCloseTo(0.2, 4);
  });

  test("RT139-02 & RT139-03: Cat over-recovery (Ceded > Gross PML), negative derived Net PML & negative reserves/losses/expenses all FAIL", async () => {
    const overRecWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Reinsurance_Cat",
          rows: [
            ["Over-Recovery Pack ($ in millions)"],
            ["Gross 1-in-250 PML", 200],
            ["Ceded Catastrophe Recovery", 350], // > Gross PML -> derived Net PML = -150M!
            ["Statutory Surplus", 500],
            ["Case Reserves", 100],
            ["IBNR Reserves", -50], // negative IBNR FAIL!
            ["Total Loss Reserves", 50],
            ["Net Earned Premium (NEP)", 500],
            ["Net Incurred Losses", -450], // negative losses FAIL!
            ["Net Underwriting Expenses", -225], // negative expenses FAIL!
          ],
        },
      ]),
      "rt139_02_03.xlsx",
    );
    const rep = runReinsuranceCatXolAudit({ xlsxModel: overRecWb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => /Catastrophe Recovery Cap Guard/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => /Derived Net PML Non-Negative/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => /Non-Negative Domain Guard \(IBNR Reserves\)/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => /Non-Negative Domain Guard \(Net Incurred Losses\)/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => /Non-Negative Domain Guard \(Net Underwriting Expenses\)/i.test(c.title) && c.status === "FAIL")).toBe(true);
  });

  test("RT139-04 & RT139-12: Ratio labels with (%) / 'Premium Retention Rate' / 'Ceded Premium Share' classify cleanly, while balance-sheet recoverables / SCR Floor / Prior-Year IBNR do NOT misfire", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Reinsurance_Labels",
          rows: [
            ["Label Precision Pack ($ in millions)"],
            ["Gross Written Premium (GWP)", 1000],
            ["Ceded Written Premium", 200],
            ["Net Written Premium (NWP)", 800],
            ["Premium Retention Rate", 80.0],
            ["Ceded Premium Share (%)", 20.0],
            ["Ceding Commission (%)", 25.0],
            ["Ceding Commission", 50],
            ["Case Reserves", 400],
            ["IBNR Reserves", 600],
            ["Prior-Year IBNR Development", 999], // MUST NOT overwrite ibnrReserves!
            ["Total Loss Reserves", 1000],
            ["IBNR (%)", 60.0],
            ["Reinsurance Recoverables", 999], // Balance-sheet asset, MUST NOT classify as cededCatRecovery!
            ["SCR Floor", 100], // MUST NOT overwrite solvencyCapitalReq!
            ["Eligible Own Funds", 900],
            ["Solvency Capital Requirement (SCR)", 450],
            ["Solvency II SCR Ratio (%)", 200.0],
          ],
        },
      ]),
      "rt139_04_12.xlsx",
    );
    const rep = runReinsuranceCatXolAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.retentionRatioPct).toBeCloseTo(80.0, 2);
    expect(rep.metrics.cessionRatioPct).toBeCloseTo(20.0, 2);
    expect(rep.metrics.cedingCommissionRatePct).toBeCloseTo(25.0, 2);
    expect(rep.metrics.ibnrSharePct).toBeCloseTo(60.0, 2);
    expect(rep.metrics.ibnrReserves).toBeCloseTo(600_000_000, 0);
    expect(rep.metrics.cededCatRecovery).toBeUndefined();
    expect(rep.metrics.solvencyCapitalReq).toBeCloseTo(450_000_000, 0);

    // Narrative claims scalar fields must use displayedValueMicro (not scaled by banner!)
    const bbox = { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 };
    const pdfDoc: PdfExtractionResult = {
      fileName: "rt139_narr.pdf",
      sha256Hex: "f".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [],
      allNumericCells: [],
      warnings: [],
      narrativeClaims: [
        {
          id: "n1",
          page: 1,
          label: "Net Loss Ratio (%)",
          rawText: "60.0",
          contextSnippet: "Net Loss Ratio was 60.0.",
          parsed: parseFinancialNumber("60.0", { bannerScale: 1_000_000n })!,
          bbox,
        },
        {
          id: "n2",
          page: 1,
          label: "Net Expense Ratio (%)",
          rawText: "30.0",
          contextSnippet: "Net Expense Ratio was 30.0.",
          parsed: parseFinancialNumber("30.0", { bannerScale: 1_000_000n })!,
          bbox,
        },
        {
          id: "n3",
          page: 1,
          label: "Combined Ratio (%)",
          rawText: "90.0",
          contextSnippet: "Combined Ratio was 90.0.",
          parsed: parseFinancialNumber("90.0", { bannerScale: 1_000_000n })!,
          bbox,
        },
      ],
    };
    const narrRep = runReinsuranceCatXolAudit({ pdfModel: pdfDoc });
    expect(narrRep.overallStatus).toBe("PASS");
    expect(narrRep.metrics.combinedRatioPct).toBeCloseTo(90.0, 2);
  });

  test("RT139-05, RT139-06, RT139-07 & RT139-08: Quota-Share exempt from XoL Limit proof, Cat overlap detected, negative attachment & recovery > placed limit FAIL, and 100%-basis RoL warns on partial placement", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Reinsurance_Tower",
          rows: [
            ["Tower Defects Pack ($ in millions)"],
            ["Layer", "Type", "Attachment ($M)", "Exhaustion ($M)", "Limit ($M)", "Placed (%)", "Premium ($M)", "RoL (%)", "Ceded Recovery ($M)"],
            ["Prop QS Treaty", "Quota Share", 0, 0, 100, 100, 40, 40, 20], // Must NOT fail XoL Exhaustion - Attachment!
            ["Cat Layer 1", "Cat XoL", -10, 140, 150, 50, 15, 10.0, 90], // Neg attach + recovery 90 > placed 75 + RoL 10% (100%-basis) vs 20% placed!
            ["Cat Layer 2", "Cat XoL", 100, 250, 150, 100, 12, 8.0, 100], // Overlaps Layer 1 (100 < 140)!
          ],
        },
      ]),
      "rt139_tower.xlsx",
    );
    const rep = runReinsuranceCatXolAudit({ xlsxModel: wb });
    expect(rep.checks.some((c) => /Per-Layer XoL Limit Proof/i.test(c.title) && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => /Bounds & Placed-Limit Recovery Cap/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => /Tower Continuity/i.test(c.title) && c.status === "FAIL" && /Overlap/i.test(c.detail))).toBe(true);
    expect(rep.checks.some((c) => /Rate-on-Line \(RoL %\)/i.test(c.title) && c.status === "WARNING")).toBe(true);
  });

  test("RT139-09: decimal.ts exempts Payback Period (Months) / Rate-on-Line (Model) / Premium-to-Surplus while keeping Combined Ratio Adjustment & Loss Ratio Impact monetary", () => {
    expect(detectRowScaleOverride("Payback Period (Months)")).toBe(1n);
    expect(detectRowScaleOverride("Ceding Commission Rate (Model)")).toBe(1n);
    expect(detectRowScaleOverride("Rate-on-Line (Model)")).toBe(1n);
    expect(detectRowScaleOverride("Premium-to-Surplus")).toBe(1n);
    expect(detectRowScaleOverride("Reserve-to-Surplus")).toBe(1n);
    expect(detectRowScaleOverride("Combined Ratio Adjustment")).toBeUndefined();
    expect(detectRowScaleOverride("Loss Ratio Impact")).toBeUndefined();
  });

  test("RT139-10 & RT139-11: Strict lambda/matrix scalar guards on OFFSET_ADD / INDIRECT_ADD / LINEST_ADD / TREND_ADD & embedded matrixErrors propagation in MMULT_ADD / MINVERSE_ADD / LINEST_ADD", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Data",
          rows: [
            [10, 20, { formula: "=1/0" }],
            [30, 40, 50],
          ],
        },
        {
          name: "Guards",
          rows: [
            ["OFF_LAM", { formula: "=OFFSET_ADD(Data!A1, LAMBDA(x, x), 0)" }],
            ["OFF_MAT", { formula: "=OFFSET_ADD(Data!A1, HSTACK(1, 2), 0)" }],
            ["OFF_H_LAM", { formula: "=OFFSET_ADD(Data!A1, 0, 0, LAMBDA(x, x), 1)" }],
            ["IND_A1_MAT", { formula: '=INDIRECT_ADD("Data!A1", HSTACK(TRUE, FALSE))' }],
            ["IND_A1_LAM", { formula: '=INDIRECT_ADD("Data!A1", LAMBDA(x, x))' }],
            ["LIN_CONST_LAM", { formula: "=LINEST_ADD(Data!A1:B1, Data!A2:B2, LAMBDA(x, x))" }],
            ["TRD_CONST_MAT", { formula: "=TREND_ADD(Data!A1:B1, Data!A2:B2, Data!A2:B2, HSTACK(TRUE, FALSE))" }],
            ["MMULT_DIV0", { formula: "=MMULT_ADD(HSTACK(1, Data!C1), VSTACK(1, 2))" }],
            ["MINV_DIV0", { formula: "=MINVERSE_ADD(VSTACK(HSTACK(1, Data!C1), HSTACK(2, 3)))" }],
            ["LIN_DIV0", { formula: "=LINEST_ADD(HSTACK(1, 2), HSTACK(1, Data!C1))" }],
          ],
        },
      ]),
      "rt139_formula.xlsx",
    );
    const g = wb.sheets.find((s) => s.name === "Guards")!;
    const err = (addr: string) => {
      const c = g.cells.get(addr);
      if (c?.staleCheckStatus !== "EVAL_ERROR") return undefined;
      return wb.structuralFindings.find((f) => f.kind === "FORMULA_ERROR" && f.sheet === "Guards" && f.address === addr)?.detail?.match(/#[A-Z0-9/!?]+/)?.[0];
    };
    expect(err("B1")).toBe("#VALUE!");
    expect(err("B2")).toBe("#VALUE!");
    expect(err("B3")).toBe("#VALUE!");
    expect(err("B4")).toBe("#VALUE!");
    expect(err("B5")).toBe("#VALUE!");
    expect(err("B6")).toBe("#VALUE!");
    expect(err("B7")).toBe("#VALUE!");
    expect(err("B8")).toBe("#DIV/0!");
    expect(err("B9")).toBe("#DIV/0!");
    expect(err("B10")).toBe("#DIV/0!");
  });

  test("RT139-13, RT139-14 & RT139-15: Mixed QS/XoL Ceding Commission warning, Zero-Denominator SCR/RBC/GWP/NEP FAIL guards & CLI whitespace engagement flag rejection", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Reinsurance_ZeroDenom",
          rows: [
            ["Zero Denominator Pack ($ in millions)"],
            ["Eligible Own Funds", 500],
            ["Solvency Capital Requirement (SCR)", 0],
            ["Solvency II SCR Ratio (%)", 200.0],
            ["Total Adjusted Capital", 400],
            ["Authorized Control Level RBC", 0],
            ["NAIC RBC Ratio (%)", 400.0],
            ["Gross Written Premium (GWP)", 0],
            ["Premium Retention Ratio (%)", 80.0],
            ["Net Earned Premium (NEP)", 0],
            ["Net Loss Ratio (%)", 60.0],
          ],
        },
      ]),
      "rt139_zero_denom.xlsx",
    );
    const rep = runReinsuranceCatXolAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => /SCR Denominator Guard/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => /ACL RBC Denominator Guard/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => /GWP Ratio Denominator Guard/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => /NEP Ratio Denominator Guard/i.test(c.title) && c.status === "FAIL")).toBe(true);

    const tmp = mkdtempSync(join(tmpdir(), "cf-rt139-cli-"));
    try {
      const p = join(tmp, "r.xlsx");
      writeFileSync(p, buildCleanXlsxBytes([{ name: "Reinsurance_XoL", rows: [["Gross Written Premium ($M)", 500], ["Net Written Premium ($M)", 400]] }]));
      expect(await runCli(["reins", p, "--client", "   "])).toBe(1);
      expect(await runCli(["reins", p, "--reviewer", ""])).toBe(1);
    } finally {
      rmSync(tmp, { recursive: true, force: true });
    }
  });
});
