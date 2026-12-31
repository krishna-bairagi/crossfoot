import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  parseFinancialNumber,
  renderSpinoffCarveoutMarkdown,
  runSpinoffCarveoutAudit,
  type PdfExtractionResult,
  type PdfNumericCell,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportSpinoffCarveoutAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

function buildCleanSpinoffXlsx(): Uint8Array {
  return buildCleanXlsxBytes([
    {
      name: "Spinoff_Carveout_Model",
      rows: [
        ["Titan Industrials Tax-Free §355 Spin-Off & Carve-Out Model ($ in millions)"],
        ["Line Item", "Amount", "Notes"],
        ["Parent Consolidated Revenue", 5000, "FY2025 consolidated"],
        ["RemainCo Revenue", 3400, "Aerospace core"],
        ["SpinCo Revenue", 1700, "Grid & Power"],
        ["Intercompany Eliminations", -100, "Eliminations"],
        ["Parent Consolidated EBITDA", 1000, null],
        ["Stranded Corporate Costs", 25, "RemainCo corporate"],
        ["Incremental Public-Co Costs", 15, "SpinCo standalone"],
        ["Total Annual Dis-Synergies", { formula: "B8+B9", value: 40 }, "4.0% drag"],
        ["RemainCo Standalone EBITDA", 680, null],
        ["SpinCo Standalone EBITDA", 280, null],
        ["Parent Pre-Spin Debt", 2000, null],
        ["SpinCo Debt Raised", 900, null],
        ["Cash Dividend Upstreamed to RemainCo", 750, "§361 boot purge"],
        ["SpinCo Retained Cash", 120, null],
        ["SpinCo Separation Fees", 30, null],
        ["RemainCo Pro Forma Debt", { formula: "B13-B15", value: 1250 }, null],
        ["RemainCo Pro Forma Leverage", { formula: "B18/B11", value: 1250 / 680 }, null],
        ["SpinCo Pro Forma Leverage", { formula: "B14/B12", value: 900 / 280 }, null],
        ["Parent Tax Basis in SpinCo", 850, "Tax-free cap"],
        ["Distributed SpinCo Ownership", { value: 0.801, styleIdx: 4 }, "§355 control"],
        ["Retained SpinCo Ownership", { value: 0.199, styleIdx: 4 }, "Retained stake"],
        ["Parent Pre-Spin Enterprise Value", 10000, "10.0x consolidated"],
        ["RemainCo Target Multiple", 12.0, null],
        ["SpinCo Target Multiple", 11.5, null],
        ["RemainCo Implied EV", { formula: "B11*B25", value: 8160 }, null],
        ["SpinCo Implied EV", { formula: "B12*B26", value: 3220 }, null],
        ["One-Time Separation Costs", 180, null],
        ["Combined Post-Spin EV", { formula: "B27+B28-B29", value: 11200 }, null],
        ["Implied Spin-Off Uplift", { formula: "B30-B24", value: 1200 }, "+12.0%"],
        ["Parent Diluted Shares", 400, "Shares (in millions)"],
        ["Distribution Ratio", 0.25, "0.25 SpinCo/Parent"],
        ["SpinCo Shares Distributed", { formula: "B32*B33", value: 100 }, "100M shares"],
      ],
    },
    {
      name: "TSA_Stranded_RunOff",
      rows: [
        ["TSA & Stranded Cost Mitigation Schedule ($ in millions)"],
        ["Line Item", "Year 1", "Year 2", "Year 3"],
        ["Opening Stranded Costs", 25, { formula: "B5", value: 15 }, { formula: "C5", value: 5 }],
        ["Stranded Cost Mitigation Savings", 10, 10, 5],
        ["Ending Stranded Costs", { formula: "B3-B4", value: 15 }, { formula: "C3-C4", value: 5 }, { formula: "D3-D4", value: 0 }],
        ["TSA Fees", 18, 9, 0],
      ],
    },
  ]);
}

function buildBrokenSpinoffXlsx(): Uint8Array {
  return buildCleanXlsxBytes([
    {
      name: "Broken_Spinoff",
      rows: [
        ["Flawed Tax-Free §355 Spin-Off ($ in millions)"],
        ["Line Item", "Amount"],
        ["Parent Consolidated Revenue", 5000],
        ["RemainCo Revenue", 3400],
        ["SpinCo Revenue", 1500], // $100M missing revenue!
        ["Parent Consolidated EBITDA", 1000],
        ["Stranded Corporate Costs", 50],
        ["Incremental Public-Co Costs", 30], // 8.0% drag -> WATCH!
        ["Total Annual Dis-Synergies", 80],
        ["RemainCo Standalone EBITDA", 680],
        ["SpinCo Standalone EBITDA", 240],
        ["SpinCo Debt Raised", 1200], // 5.0x SpinCo Leverage -> WATCH!
        ["Cash Dividend Upstreamed to RemainCo", 1100],
        ["SpinCo Retained Cash", 50], // $50M unallocated SpinCo debt -> FAIL!
        ["Parent Tax Basis in SpinCo", 800], // $1,100M > $800M -> §361(b) Taxable Boot Breach FAIL!
        ["Distributed SpinCo Ownership", { value: 0.75, styleIdx: 4 }], // <80% -> §355 Control FAIL!
        ["Retained SpinCo Ownership", { value: 0.25, styleIdx: 4 }],
        ["Parent Pre-Spin Enterprise Value", 10000],
        ["RemainCo Implied EV", 6500],
        ["SpinCo Implied EV", 3000], // Combined $9,500M < $10,000M -> Value-Destructive WATCH!
        ["Broken Cell", { formula: "1/0", value: "#DIV/0!" }],
      ],
    },
  ]);
}

describe("Crossfoot v13.8.0 — 1,510 CANONICAL FUNCTIONS & Institutional Corporate Spin-Off, Tax-Free §355 Carve-Out & TSA Engine", () => {
  test("clean Spin-Off & TSA model achieves PASS (100/100 A+), ties Revenue/EBITDA/Dis-Synergies/§355/§361/SOTP/Ratio & exports 2-tab live .xlsx", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^(?:1[3-9]|[2-9]\d)\./);
    const wb = await parseXlsxBytes(buildCleanSpinoffXlsx(), "titan_spinoff.xlsx");
    const rep = runSpinoffCarveoutAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.spinoffScore).toBe(100);
    expect(rep.metrics.spinoffGrade).toBe("A+");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(18);
    expect(rep.metrics.totalDisSynergies).toBe(40_000_000);
    expect(rep.metrics.disSynergyDragPct).toBeCloseTo(4.0, 4);
    expect(rep.metrics.distributedOwnershipPct).toBeCloseTo(80.1, 4);
    expect(rep.metrics.excessBootAmount).toBe(0);
    expect(rep.metrics.sotpUpliftValue).toBe(1_200_000_000);
    expect(rep.metrics.spincoSharesDistributed).toBe(100_000_000);
    expect(rep.tsaSchedule.length).toBe(3);

    const md = renderSpinoffCarveoutMarkdown(rep, { clientName: "Titan Industrials", engagementPeriod: "2026 Spin-Off" });
    expect(md).toContain("100/100 (Grade A+)");
    expect(md).toContain("Multi-Period Stranded Cost Mitigation & TSA Run-Off Schedule");

    const xlsxBytes = exportSpinoffCarveoutAuditXlsx(rep, { clientName: "Titan Industrials" });
    const parsedOut = await parseXlsxBytes(xlsxBytes, "spinoff_audit.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Spinoff_Audit", "_Crossfoot_TSA_RunOff"]);
    expect(parsedOut.sheets[0]!.cells.get("B12")?.formula).toContain("COUNTA(");
    expect(parsedOut.sheets[0]!.cells.get("B13")?.formula).toContain("COUNTIF(");
    expect(parsedOut.sheets[1]!.cells.get("C5")?.formula).toContain("SUM(");
    expect(parsedOut.sheets[1]!.cells.get("D5")?.formula).toBe("=D4");
  });

  test("broken Spin-Off catches Revenue split break, SpinCo debt imbalance, §361(b) boot breach, §355 <80% control breach, 8% dis-synergy drag, value-destructive SOTP & formula error", async () => {
    const wb = await parseXlsxBytes(buildBrokenSpinoffXlsx(), "broken_spinoff.xlsx");
    const rep = runSpinoffCarveoutAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.kind === "SO_EVAL_ERROR" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.category === "Carve-Out Revenue Split" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.category === "SpinCo Financing" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.title.includes("§361(b)") && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.title.includes("§355(a)(1)(D)") && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.category === "Dis-Synergies" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.title.includes("Value-Destructive") && c.status === "WARNING")).toBe(true);
  });

  test("PDF parity works cleanly and generic Balance Sheet returns INCOMPLETE (zero false positives)", async () => {
    const bs = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Balance_Sheet",
          rows: [
            ["Consolidated Balance Sheet ($ in millions)"],
            ["Line Item", "FY2025"],
            ["Cash and Equivalents", 120],
            ["Total Assets", 950],
            ["Total Liabilities", 450],
            ["Total Equity", 500],
          ],
        },
      ]),
      "generic_bs.xlsx",
    );
    expect(runSpinoffCarveoutAudit({ xlsxModel: bs }).overallStatus).toBe("INCOMPLETE");

    const mk = (r: number, lbl: string, txt: string, scale: bigint): PdfNumericCell => ({
      id: `p1-r${r}`,
      page: 1,
      rowIndex: r,
      colIndex: 0,
      rowLabel: lbl,
      colHeader: "Amount",
      rawText: txt,
      parsed: parseFinancialNumber(txt, { bannerScale: scale })!,
      bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
      appliedScale: scale,
      scaleSource: "banner",
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none",
      extractionConfidence: "EXACT",
    });
    const rows = [
      { rowIndex: 0, label: "Cash Dividend Upstreamed to RemainCo", cells: [mk(0, "Cash Dividend Upstreamed to RemainCo", "750", 1_000_000n)], isSubtotal: false, isTotal: false, underlineKind: "none" as const },
      { rowIndex: 1, label: "Parent Tax Basis in SpinCo", cells: [mk(1, "Parent Tax Basis in SpinCo", "850", 1_000_000n)], isSubtotal: false, isTotal: false, underlineKind: "none" as const },
      { rowIndex: 2, label: "Distributed SpinCo Ownership", cells: [mk(2, "Distributed SpinCo Ownership", "80.1%", 1n)], isSubtotal: false, isTotal: false, underlineKind: "none" as const },
      { rowIndex: 3, label: "Retained SpinCo Ownership", cells: [mk(3, "Retained SpinCo Ownership", "19.9%", 1n)], isSubtotal: false, isTotal: false, underlineKind: "none" as const },
    ];
    const pdfDoc: PdfExtractionResult = {
      fileName: "form10_spinoff.pdf",
      sha256Hex: "b".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [{ id: "t1", page: 1, title: "Form 10 Tax-Free §355 Spin-Off Summary ($ in millions)", bannerScale: 1_000_000n, headers: ["Line Item", "Amount"], rows }],
      narrativeClaims: [],
      allNumericCells: rows.flatMap((r) => r.cells),
      warnings: [],
    };
    const pdfRep = runSpinoffCarveoutAudit({ pdfDoc });
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.checks.every((c) => c.refs.every((r) => r.sourceKind === "pdf"))).toBe(true);
  });

  test("1,510 CANONICAL FUNCTIONS — all 10 new v13.8.0 Conditional & Quantile *_ADD handlers + strict guards + 1,510/1,510 strictly unique oracle rows!", () => {
    const grid: Record<string, number | string | null> = {
      "1,2": "Eng", "2,2": "US", "5,2": -1000,
      "1,3": "Sales", "2,3": "US", "5,3": 400,
      "1,4": "Eng", "2,4": "EU", "5,4": 500,
      "1,5": "Ops", "2,5": "EU", "5,5": 600,
      "1,6": "Inf", "2,6": "EU", "5,6": Number.POSITIVE_INFINITY,
    };
    const ctx = {
      currentSheet: "Data",
      getCellValue: (_sh: string, col: number, row: number) => ({
        status: "OK" as const,
        value: grid[`${col},${row}`] ?? null,
      }),
    };

    expect(Number(evaluateFormula('=SUMIF_ADD(A2:A5,"Eng",E2:E5)', ctx).value)).toBe(-500);
    expect(Number(evaluateFormula('=SUMIFS_ADD(E2:E5,A2:A5,"Eng",B2:B5,"EU")', ctx).value)).toBe(500);
    expect(Number(evaluateFormula('=COUNTIF_ADD(B2:B5,"EU")', ctx).value)).toBe(2);
    expect(Number(evaluateFormula('=COUNTIFS_ADD(A2:A5,"Eng",B2:B5,"EU")', ctx).value)).toBe(1);
    expect(Number(evaluateFormula('=AVERAGEIF_ADD(A2:A5,"Eng",E2:E5)', ctx).value)).toBe(-250);
    expect(Number(evaluateFormula('=AVERAGEIFS_ADD(E2:E5,A2:A5,"Eng",B2:B5,"EU")', ctx).value)).toBe(500);
    expect(Number(evaluateFormula('=MAXIFS_ADD(E2:E5,A2:A5,"Eng")', ctx).value)).toBe(500);
    expect(Number(evaluateFormula('=MINIFS_ADD(E2:E5,A2:A5,"Eng")', ctx).value)).toBe(-1000);
    expect(Number(evaluateFormula("=PERCENTILE_ADD(E2:E5,0.25)", ctx).value)).toBe(50);
    expect(Number(evaluateFormula("=QUARTILE_ADD(E2:E5,3)", ctx).value)).toBe(525);

    // Strict empty_arg, LAMBDA, 3D range, matrixErrors & Infinity guards
    expect(evaluateFormula('=SUMIF_ADD(A2:A5,,E2:E5)', ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula('=COUNTIF_ADD(B2:B5,LAMBDA(x,x))', ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula('=SUMIF_ADD(Sheet1:Sheet3!A2:A5,"Eng",E2:E5)', ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula('=COUNTIF_ADD(B2:B5,HSTACK(1/0,2))', ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula('=SUMIF_ADD(A2:A6,"Inf",E2:E6)', ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=PERCENTILE_ADD(E2:E6,0.5)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=QUARTILE_ADD(E2:E6,2)", ctx).errorCode).toBe("#NUM!");

    // Verify 1,510/1,510 strictly unique oracle rows!
    const oracleSrc = readFileSync(join(import.meta.dir, "../oracle/libreoffice_xlsx_oracle.test.ts"), "utf8");
    const formulas = [...oracleSrc.matchAll(/\{\s*formula:\s*(?:"([^"]+)"|'([^']+)')\s*\}/g)].map((m) => (m[1] ?? m[2])!);
    expect(formulas.length).toBeGreaterThanOrEqual(1510);
    expect(new Set(formulas).size).toBe(formulas.length);
  });

  test("CLI `crossfoot spinoff` end-to-end + Web Studio v13.8.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v138-so-"));
    try {
      const cleanPath = join(dir, "titan_spinoff.xlsx");
      const brokenPath = join(dir, "broken_spinoff.xlsx");
      const outXlsx = join(dir, "so_out.xlsx");
      const outMemo = join(dir, "so_out.md");
      writeFileSync(cleanPath, buildCleanSpinoffXlsx());
      writeFileSync(brokenPath, buildBrokenSpinoffXlsx());

      expect(await runCli(["spinoff", cleanPath, "--out-xlsx", outXlsx, "--out-memo", outMemo, "--fail-on-red"])).toBe(0);
      expect(readFileSync(outMemo, "utf8")).toContain("Crossfoot Institutional Corporate Spin-Off");
      const outWb = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "so_out.xlsx");
      expect(outWb.sheets.length).toBe(2);

      expect(await runCli(["spinoff", brokenPath, "--fail-on-red"])).toBe(2);
      expect(await runCli(["spinoff", cleanPath, "--bogus-flag"])).toBe(1);
      expect(await runCli(["spinoff", cleanPath, "--max-spinco-leverage", "0"])).toBe(1);
      expect(await runCli(["spinoff", cleanPath, "--out-xlsx", join(dir, ".xlsx")])).toBe(1);

      const html = readFileSync(join(import.meta.dir, "../../apps/web/public/index.html"), "utf8");
      expect(html).toContain('id="open-spinoff-btn"');
      expect(html).toContain('id="spinoff-panel"');
      expect(html).toMatch(/Crossfoot v(?:1[3-9]|[2-9]\d)\.\d+\.\d+/);
      expect(html).not.toMatch(/\sstyle="/);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
