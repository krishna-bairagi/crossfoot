import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  parseFinancialNumber,
  renderReinsuranceMarkdown,
  runReinsuranceCatXolAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportReinsuranceCatAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v14.9.0 — 1,620 Canonical Functions & 27th Enterprise Super-Engine (Institutional Reinsurance Treaty, Catastrophe XoL Layering, PML, Combined Ratio & Solvency II SCR / NAIC RBC)", () => {
  test("1. Clean $2.0B Bermuda / Lloyd's Reinsurance Pack, 3-Layer Cat XoL Tower, PML, Combined Ratio & SCR/RBC -> 100/100 (A+) + live-formula 2-tab .xlsx", async () => {
    // Exact actuarial math ($ in millions):
    // Underwriting & Cession:
    //   GWP = $2,000M, Ceded WP = $400M -> NWP = $1,600M (Retention 80%, Cession 20%)
    //   GEP = $1,900M, Ceded EP = $380M -> NEP = $1,520M
    //   Ceding Commission Rate = 25% -> Ceding Commission = $100M
    // Profitability & Reserves:
    //   Net Incurred Losses = $912M -> Loss Ratio = 60.0% (Attritional 48% + Cat 14% + PYD -2% = 60%)
    //   Net UW Expenses = $456M -> Expense Ratio = 30.0%
    //   Combined Ratio = 90.0% (<= 98%), UW Income = $152M
    //   Case Reserves = $1,100M, IBNR Reserves = $1,400M -> Total Loss Reserves = $2,500M (IBNR Share 56%)
    // Cat XoL Tower & 1-in-250 PML:
    //   3-layer contiguous Cat XoL tower:
    //     Layer 1: $100M xs $100M (Exhaust $200M, 100% placed, Prem $18M, RoL 18%, Recovery on $420M PML = $100M)
    //     Layer 2: $150M xs $200M (Exhaust $350M, 100% placed, Prem $16.5M, RoL 11%, Recovery = $150M)
    //     Layer 3: $200M xs $350M (Exhaust $550M, 80% placed, Prem $11.2M, RoL 7% on $160M placed, Recovery = 70 * 0.8 = $56M)
    //   Cat Tower Limit = $450M, Cat Tower Premium = $45.7M -> Blended RoL = 10.1556%, Payback = 9.847 yrs
    //   Gross 1-in-250 PML = $420M, Ceded Cat Recovery = $306M -> Net PML = $114M
    // Statutory Capital:
    //   Statutory Surplus = $1,000M -> Net PML / Surplus = 11.40% (<= 20%), Prem/Surplus = 1.60x (<= 2.5x), Res/Surplus = 2.50x
    //   Solvency II Own Funds = $1,200M, SCR = $600M -> SCR Ratio = 200.0% (>= 150%)
    //   NAIC Total Adjusted Capital = $1,050M, ACL RBC = $250M -> NAIC RBC Ratio = 420.0% (>= 300%)
    const bytes = buildCleanXlsxBytes([
      {
        name: "Reinsurance_Cat_XoL",
        rows: [
          ["Meridian Re — 2026 Treaty Renewal, Cat XoL & Solvency Pack ($ in millions)", "FY2026"],
          ["Gross Written Premium (GWP)", 2000],
          ["Ceded Written Premium", 400],
          ["Net Written Premium (NWP)", { formula: "=B2-B3", value: 1600 }],
          ["Premium Retention Ratio (%)", { formula: "=B4/B2*100", value: 80.0 }],
          ["Reinsurance Cession Ratio (%)", { formula: "=B3/B2*100", value: 20.0 }],
          ["Gross Earned Premium (GEP)", 1900],
          ["Ceded Earned Premium", 380],
          ["Net Earned Premium (NEP)", { formula: "=B7-B8", value: 1520 }],
          ["Ceding Commission Rate (%)", 25.0],
          ["Ceding Commission", { formula: "=B3*B10/100", value: 100 }],
          ["Net Incurred Losses", 912],
          ["Net Underwriting Expenses", 456],
          ["Underwriting Income", { formula: "=B9-B12-B13", value: 152 }],
          ["Net Loss Ratio (%)", { formula: "=B12/B9*100", value: 60.0 }],
          ["Attritional Loss Ratio (%)", 48.0],
          ["Catastrophe Loss Ratio (%)", 14.0],
          ["Prior-Year Development Loss Ratio (%)", -2.0],
          ["Net Expense Ratio (%)", { formula: "=B13/B9*100", value: 30.0 }],
          ["Combined Ratio (%)", { formula: "=B15+B19", value: 90.0 }],
          ["Case Reserves", 1100],
          ["IBNR Reserves", 1400],
          ["Total Loss Reserves", { formula: "=B21+B22", value: 2500 }],
          ["IBNR Reserve Share (%)", { formula: "=B22/B23*100", value: 56.0 }],
          ["Gross 1-in-250 PML", 420],
          ["Ceded Catastrophe Recovery", 306],
          ["Net 1-in-250 PML", { formula: "=B25-B26", value: 114 }],
          ["Statutory Surplus", 1000],
          ["Net PML % of Surplus", { formula: "=B27/B28*100", value: 11.4 }],
          ["Cat XoL Tower Limit", 450],
          ["Cat XoL Tower Premium", 45.7],
          ["Blended Rate-on-Line (%)", { formula: "=B31/B30*100", value: 10.1556 }],
          ["Cat Tower Payback Period (yrs)", { formula: "=100/B32", value: 9.8468 }],
          ["Eligible Own Funds", 1200],
          ["Solvency Capital Requirement (SCR)", 600],
          ["Solvency II SCR Ratio (%)", { formula: "=B34/B35*100", value: 200.0 }],
          ["Total Adjusted Capital", 1050],
          ["Authorized Control Level RBC", 250],
          ["NAIC RBC Ratio (%)", { formula: "=B37/B38*100", value: 420.0 }],
          ["Premium-to-Surplus Leverage (x)", { formula: "=B4/B28", value: 1.6 }],
          ["Reserve-to-Surplus Leverage (x)", { formula: "=B23/B28", value: 2.5 }],
          [],
          ["Layer", "Type", "Attachment ($M)", "Exhaustion ($M)", "Limit ($M)", "Placed (%)", "Premium ($M)", "RoL (%)", "Ceded Recovery ($M)"],
          ["Cat XoL Layer 1", "Cat XoL", 100, 200, 100, 100, 18.0, 18.0, 100],
          ["Cat XoL Layer 2", "Cat XoL", 200, 350, 150, 100, 16.5, 11.0, 150],
          ["Cat XoL Layer 3", "Cat XoL", 350, 550, 200, 80, 11.2, 7.0, 56],
          ["Total Tower", "Summary", 100, 550, 450, 91.1, 45.7, 10.16, 306],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "meridian_re_xol.xlsx");
    const rep = runReinsuranceCatXolAudit({ xlsxModel: wb });

    expect(rep.version).toBe(CROSSFOOT_VERSION);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.metrics.reinsScore).toBe(100);
    expect(rep.metrics.reinsGrade).toBe("A+");
    expect(rep.metrics.combinedRatioPct).toBeCloseTo(90.0, 2);
    expect(rep.metrics.netPml).toBeCloseTo(114_000_000, 0);
    expect(rep.metrics.scrRatioPct).toBeCloseTo(200.0, 2);
    expect(rep.metrics.rbcRatioPct).toBeCloseTo(420.0, 2);
    expect(rep.metrics.layerCount).toBe(3);
    expect(rep.checks.length).toBeGreaterThanOrEqual(26);

    const exported = exportReinsuranceCatAuditXlsx(rep, { clientName: "Meridian Re", engagementPeriod: "2026 Treaty Year" });
    const expWb = await parseXlsxBytes(exported, "reins_out.xlsx");
    expect(expWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Reinsurance_Audit", "_Crossfoot_Cat_XoL_Tower"]);
    expect(Array.from(expWb.sheets[0]!.cells.values()).some((c) => c.formula?.startsWith("=COUNTA("))).toBe(true);
    expect(Array.from(expWb.sheets[0]!.cells.values()).some((c) => c.formula?.startsWith("=COUNTIF("))).toBe(true);
    expect(Array.from(expWb.sheets[1]!.cells.values()).some((c) => c.formula?.startsWith("=SUM("))).toBe(true);
    expect(Array.from(expWb.sheets[1]!.cells.values()).some((c) => c.formula?.startsWith("=IF("))).toBe(true);

    const md = renderReinsuranceMarkdown(rep, { clientName: "Meridian Re" });
    expect(md).toContain("100/100 (A+)");
    expect(md).toContain("Cat XoL Layer 1");
    expect(md).toContain("Solvency II SCR Ratio");
  });

  test("2. Adverse Solvency II SCR < 100%, NAIC RBC < 200%, Combined Ratio > 105%, Net PML > 35% Surplus & Cat Tower Gap -> FAIL <= 40 (F)", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Reinsurance_Stress",
        rows: [
          ["Stressed Syndicate Pack ($ in millions)"],
          ["Gross Written Premium (GWP)", 1000],
          ["Ceded Written Premium", 100],
          ["Net Written Premium (NWP)", 900],
          ["Net Earned Premium (NEP)", 900],
          ["Net Loss Ratio (%)", 76.0],
          ["Net Expense Ratio (%)", 34.0],
          ["Combined Ratio (%)", 110.0], // > 105% FAIL!
          ["Gross 1-in-250 PML", 300],
          ["Ceded Catastrophe Recovery", 100],
          ["Net 1-in-250 PML", 200],
          ["Statutory Surplus", 240], // PML/Surplus = 83.3% > 35% CRITICAL FAIL! Prem/Surplus = 3.75x > 3.5x FAIL!
          ["Eligible Own Funds", 270],
          ["Solvency Capital Requirement (SCR)", 300], // 90% < 100% CRITICAL FAIL!
          ["Total Adjusted Capital", 240],
          ["Authorized Control Level RBC", 150], // 160% < 200% CRITICAL FAIL!
          [],
          ["Layer", "Type", "Attachment ($M)", "Exhaustion ($M)", "Limit ($M)", "Placed (%)", "Premium ($M)", "RoL (%)", "Ceded Recovery ($M)"],
          ["Cat Layer 1", "Cat XoL", 50, 100, 50, 100, 10, 20, 50],
          ["Cat Layer 2", "Cat XoL", 150, 250, 100, 100, 8, 8, 50], // Gap between 100 and 150 + recovery at PML 300 should be 100 not 50!
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "stressed_re.xlsx");
    const rep = runReinsuranceCatXolAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.failCount).toBeGreaterThanOrEqual(6);
    expect(rep.metrics.reinsScore).toBeLessThanOrEqual(40);
    expect(rep.metrics.reinsGrade).toBe("F");
    expect(rep.checks.some((c) => /Combined Ratio Profitability Cap/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => /Net PML Risk Appetite Cap/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => /Solvency II SCR Regulatory Floor/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => /NAIC RBC Capital Adequacy Floor/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => /Tower Continuity/i.test(c.title) && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => /Gross PML Catastrophe Recovery Proof/i.test(c.title) && c.status === "FAIL")).toBe(true);
  });

  test("3. Fail-Closed Formula Integrity Gate & Non-Reinsurance Corporate P&L Rejection (INCOMPLETE)", async () => {
    const errWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Reinsurance_XoL",
          rows: [
            ["Gross Written Premium ($M)", 500],
            ["Net Earned Premium ($M)", 450],
            ["Combined Ratio (%)", { formula: "=1/0" }],
          ],
        },
      ]),
      "err_reins.xlsx",
    );
    const errRep = runReinsuranceCatXolAudit({ xlsxModel: errWb });
    expect(errRep.overallStatus).toBe("FAIL");
    expect(errRep.checks.some((c) => c.kind === "REINS_EVAL_ERROR" && c.status === "FAIL")).toBe(true);
    expect(errRep.metrics.reinsScore).toBeLessThanOrEqual(40);

    const corpWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Income_Statement",
          rows: [
            ["Acme SaaS Corp ($M)", "FY2026"],
            ["Revenue", 420],
            ["Gross Profit", 340],
            ["EBITDA", 110],
            ["Net Income", 65],
          ],
        },
      ]),
      "corp_saas.xlsx",
    );
    const corpRep = runReinsuranceCatXolAudit({ xlsxModel: corpWb });
    expect(corpRep.overallStatus).toBe("INCOMPLETE");
    expect(corpRep.checks.length).toBe(0);
    expect(corpRep.metrics.reinsScore).toBe(0);
  });

  test("4. Multi-Layer PDF Reinsurance Parity (EUR) & CLI `crossfoot reins` E2E", async () => {
    const bbox = { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 };
    let seq = 1;
    const mkCell = (rawText: string, colIndex = 0, appliedScale = 1_000_000n) => ({
      id: `re-${seq++}`,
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
    const mkRow = (rowIndex: number, label: string, cells: ReturnType<typeof mkCell>[]) => ({
      rowIndex,
      label,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      cells,
    });
    const pdfDoc: PdfExtractionResult = {
      fileName: "munich_re_tower.pdf",
      sha256Hex: "e".repeat(64),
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
          title: "Euro Cat XoL Tower (EUR millions)",
          bannerScale: 1_000_000n,
          headers: ["Layer", "Type", "Attachment (EUR M)", "Exhaustion (EUR M)", "Limit (EUR M)", "Premium (EUR M)", "RoL (%)"],
          rows: [
            mkRow(0, "Wind Layer 1", [mkCell("Cat XoL", 0, 1n), mkCell("€100", 1), mkCell("€200", 2), mkCell("€100", 3), mkCell("€15", 4), mkCell("15.0%", 5, 1n)]),
            mkRow(1, "Wind Layer 2", [mkCell("Cat XoL", 0, 1n), mkCell("€200", 1), mkCell("€400", 2), mkCell("€200", 3), mkCell("€16", 4), mkCell("8.0%", 5, 1n)]),
          ],
        },
        {
          id: "t2",
          page: 1,
          title: "Solvency II Summary (EUR millions)",
          bannerScale: 1_000_000n,
          headers: ["FY2026"],
          rows: [
            mkRow(0, "Eligible Own Funds", [mkCell("€2,200", 0)]),
            mkRow(1, "Solvency Capital Requirement (SCR)", [mkCell("€1,000", 0)]),
            mkRow(2, "Solvency II SCR Ratio (%)", [mkCell("220.0%", 0, 1n)]),
            mkRow(3, "Cat XoL Tower Limit", [mkCell("€300", 0)]),
            mkRow(4, "Cat XoL Tower Premium", [mkCell("€31", 0)]),
          ],
        },
      ],
    };

    const pdfRep = runReinsuranceCatXolAudit({ pdfModel: pdfDoc });
    expect(pdfRep.sourceKind).toBe("pdf");
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.metrics.currency).toBe("EUR");
    expect(pdfRep.metrics.layerCount).toBe(2);

    const tmp = mkdtempSync(join(tmpdir(), "cf-reins-cli-"));
    try {
      const inPath = join(tmp, "re_cli.xlsx");
      const outXlsx = join(tmp, "re_out.xlsx");
      const outMemo = join(tmp, "re_out.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Reinsurance_XoL",
            rows: [
              ["Reinsurance Summary ($ in millions)"],
              ["Gross Written Premium (GWP)", 1000],
              ["Ceded Written Premium", 200],
              ["Net Written Premium (NWP)", 800],
              ["Net Earned Premium (NEP)", 800],
              ["Net Loss Ratio (%)", 58.0],
              ["Net Expense Ratio (%)", 31.0],
              ["Combined Ratio (%)", 89.0],
              ["Eligible Own Funds", 900],
              ["Solvency Capital Requirement (SCR)", 450],
              ["Solvency II SCR Ratio (%)", 200.0],
            ],
          },
        ]),
      );
      const code = await runCli([
        "reins",
        inPath,
        "--min-scr-pct",
        "160",
        "--min-rbc-pct",
        "320",
        "--max-combined-pct",
        "95",
        "--max-pml-surplus-pct",
        "18",
        "--max-prem-surplus-x",
        "2.2",
        "--currency",
        "USD",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(code).toBe(0);
      expect(readFileSync(outMemo, "utf-8")).toContain("100/100 (A+)");
      const expWb = await parseXlsxBytes(readFileSync(outXlsx), "re_out.xlsx");
      expect(expWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Reinsurance_Audit", "_Crossfoot_Cat_XoL_Tower"]);

      // Reject unknown flag
      expect(await runCli(["reins", inPath, "--max-duration-yrs", "5"])).toBe(1);
    } finally {
      rmSync(tmp, { recursive: true, force: true });
    }
  });

  test("5. All +10 v14.9.0 Calc-24.2-native *_ADD Reference, Matrix & Regression handlers (1,620 Canonical Functions!) + strict guards", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Data",
        rows: [
          ["Dept", "Amt", "X", "Y", "M1", "M2", "Bin"],
          ["Cat", 1200, 1, 100, 4, 7, 100],
          ["Prop", 850, 2, 120, 2, 6, 500],
          ["Cas", 950, 3, 140, null, null, 1000],
          ["Mar", 400, 4, 160, null, null, null],
        ],
      },
      {
        name: "Sheet2",
        rows: [["Other", 10]],
      },
      {
        name: "Tests",
        rows: [
          ["OFFSET_ADD", { formula: "=OFFSET_ADD(Data!A1, 3, 1)" }], // 950
          ["INDIRECT_ADD", { formula: '=INDIRECT_ADD("Data!B5")' }], // 400
          ["MMULT_ADD", { formula: "=INDEX(MMULT_ADD(Data!E2:F3, Data!E2:F3), 2, 2)" }], // 50
          ["MINVERSE_ADD", { formula: "=INDEX(MINVERSE_ADD(Data!E2:F3), 2, 2)" }], // 0.4
          ["TRANSPOSE_ADD", { formula: "=INDEX(TRANSPOSE_ADD(Data!E2:F3), 1, 2)" }], // 2
          ["LINEST_ADD", { formula: "=INDEX(LINEST_ADD(Data!D2:D5, Data!C2:C5), 1, 1)" }], // 20
          ["LOGEST_ADD", { formula: "=INDEX(LOGEST_ADD(Data!D2:D5, Data!C2:C5), 1, 1)" }], // ~1.1695
          ["TREND_ADD", { formula: "=TREND_ADD(Data!D2:D5, Data!C2:C5, 6)" }], // 200
          ["GROWTH_ADD", { formula: "=GROWTH_ADD(Data!D2:D5, Data!C2:C5, 5)" }], // ~187.48
          ["FREQUENCY_ADD", { formula: "=INDEX(FREQUENCY_ADD(Data!B2:B5, Data!G2:G4), 2, 1)" }], // 1
          ["ERR_BOOL_OFF", { formula: "=OFFSET_ADD(Data!A1, TRUE, 1)" }], // #VALUE!
          ["ERR_BOOL_IND", { formula: "=INDIRECT_ADD(TRUE)" }], // #VALUE!
          ["ERR_3D_MMULT", { formula: "=MMULT_ADD(Data:Sheet2!E2:F3, Data!E2:F3)" }], // #VALUE!
          ["ERR_EMPTY_FRQ", { formula: "=FREQUENCY_ADD(, Data!G2:G4)" }], // #VALUE!
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "v149_reins_add.xlsx");
    const sheet = wb.sheets.find((s) => s.name === "Tests")!;
    const val = (addr: string) => {
      const c = sheet.cells.get(addr);
      return c?.evaluatedValue !== undefined ? c.evaluatedValue : c?.cachedValue;
    };
    const err = (addr: string) => {
      const c = sheet.cells.get(addr);
      if (c?.staleCheckStatus !== "EVAL_ERROR") return undefined;
      const sf = wb.structuralFindings.find((f) => f.kind === "FORMULA_ERROR" && f.sheet === "Tests" && f.address === addr);
      return sf?.detail?.match(/#[A-Z0-9/!?]+/)?.[0] ?? "EVAL_ERROR";
    };

    expect(val("B1")).toBe(950);
    expect(val("B2")).toBe(400);
    expect(val("B3")).toBe(50);
    expect(Number(val("B4"))).toBeCloseTo(0.4, 8);
    expect(val("B5")).toBe(2);
    expect(Number(val("B6"))).toBeCloseTo(20, 8);
    expect(Number(val("B7"))).toBeCloseTo(1.169313, 4);
    expect(Number(val("B8"))).toBeCloseTo(200, 8);
    expect(Number(val("B9"))).toBeGreaterThan(180);
    expect(val("B10")).toBe(1);
    expect(err("B11")).toBe("#VALUE!");
    expect(err("B12")).toBe("#VALUE!");
    expect(err("B13")).toBe("#VALUE!");
    expect(err("B14")).toBe("#VALUE!");
  });
});
