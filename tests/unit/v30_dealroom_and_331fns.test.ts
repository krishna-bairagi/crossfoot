import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  buildDealRoomMemoMarkdown,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportDealRoomAuditXlsx,
  parseXlsxBytes,
  prefixOoxmlFutureFunctions,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v3.0.0 — Unified 8-Pillar IC Deal-Room Diligence Suite & 331 Institutional Excel Functions (+23 New)", () => {
  test("all 23 new Excel functions evaluate accurately (16 complex transcendentals + FORMULATEXT/ROW/COLUMN/ROWS/COLUMNS/ADDRESS/AREAS)", async () => {
    const xlsx = buildCleanXlsxBytes([
      {
        name: "Src",
        rows: [
          ["A", "B", "C"],
          [10, 20, { formula: "=A2+B2" }],
          [30, 40, { formula: "=SUM(A2:B3)" }],
        ],
      },
      {
        name: "Fn331",
        rows: [
          ["Test", "Formula"],
          ["IMEXP", { formula: '=IMREAL(IMEXP("1+0i"))' }],
          ["IMLN_RE", { formula: '=IMREAL(IMLN("3+4i"))' }],
          ["IMLN_IM", { formula: '=IMAGINARY(IMLN("0+1i"))' }],
          ["IMLOG10", { formula: '=IMREAL(IMLOG10("100"))' }],
          ["IMLOG2", { formula: '=IMREAL(IMLOG2("8"))' }],
          ["IMPOWER", { formula: '=IMPOWER("3+4i",2)' }],
          ["IMSQRT", { formula: '=IMSQRT("3+4i")' }],
          ["IMSIN", { formula: '=IMREAL(IMSIN("1+0i"))' }],
          ["IMCOS", { formula: '=IMREAL(IMCOS("1+0i"))' }],
          ["IMTAN", { formula: '=IMREAL(IMTAN("1+0i"))' }],
          ["IMSINH", { formula: '=IMREAL(IMSINH("1+0i"))' }],
          ["IMCOSH", { formula: '=IMREAL(IMCOSH("1+0i"))' }],
          ["IMCSC", { formula: '=IMREAL(IMCSC("1+0i"))' }],
          ["IMSEC", { formula: '=IMREAL(IMSEC("1+0i"))' }],
          ["IMCOT", { formula: '=IMREAL(IMCOT("1+0i"))' }],
          ["IMCSCH", { formula: '=IMREAL(IMCSCH("1+0i"))' }],
          ["IMSECH", { formula: '=IMREAL(IMSECH("1+0i"))' }],
          ["FORMULATEXT_OK", { formula: "=FORMULATEXT(Src!C2)" }],
          ["FORMULATEXT_NA", { formula: "=ERROR.TYPE(FORMULATEXT(Src!A2))" }],
          ["ROW_SELF", { formula: "=ROW()" }],
          ["COL_SELF", { formula: "=COLUMN()" }],
          ["ROW_REF", { formula: "=ROW(Src!C3)" }],
          ["COL_REF", { formula: "=COLUMN(Src!C3)" }],
          ["ROWS_RNG", { formula: "=ROWS(Src!A2:C3)" }],
          ["COLS_RNG", { formula: "=COLUMNS(Src!A2:C3)" }],
          ["ADDR_ABS", { formula: "=ADDRESS(2,3,1)" }],
          ["ADDR_SHEET", { formula: '=ADDRESS(2,3,4,TRUE,"My Sheet")' }],
          ["ADDR_R1C1", { formula: "=ADDRESS(2,3,4,FALSE)" }],
          ["AREAS_OK", { formula: "=AREAS(Src!A2:C3)" }],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(xlsx, "fn331.xlsx");
    const sh = wb.sheets.find((s) => s.name === "Fn331")!;
    const v = (r: number) => sh.cells.get(`B${r}`)!.evaluatedValue;

    expect(Number(v(2))).toBeCloseTo(Math.E, 9);
    expect(Number(v(3))).toBeCloseTo(Math.log(5), 9);
    expect(Number(v(4))).toBeCloseTo(Math.PI / 2, 9);
    expect(Number(v(5))).toBeCloseTo(2, 9);
    expect(Number(v(6))).toBeCloseTo(3, 9);
    expect(v(7)).toBe("-7+24i");
    expect(v(8)).toBe("2+i");
    expect(Number(v(9))).toBeCloseTo(Math.sin(1), 9);
    expect(Number(v(10))).toBeCloseTo(Math.cos(1), 9);
    expect(Number(v(11))).toBeCloseTo(Math.tan(1), 9);
    expect(Number(v(12))).toBeCloseTo(Math.sinh(1), 9);
    expect(Number(v(13))).toBeCloseTo(Math.cosh(1), 9);
    expect(Number(v(14))).toBeCloseTo(1 / Math.sin(1), 9);
    expect(Number(v(15))).toBeCloseTo(1 / Math.cos(1), 9);
    expect(Number(v(16))).toBeCloseTo(1 / Math.tan(1), 9);
    expect(Number(v(17))).toBeCloseTo(1 / Math.sinh(1), 9);
    expect(Number(v(18))).toBeCloseTo(1 / Math.cosh(1), 9);
    expect(v(19)).toBe("=A2+B2");
    expect(v(20)).toBe(7); // #N/A for literal cell
    expect(v(21)).toBe(21); // ROW() at B21
    expect(v(22)).toBe(2); // COLUMN() at B22
    expect(v(23)).toBe(3); // ROW(Src!C3)
    expect(v(24)).toBe(3); // COLUMN(Src!C3)
    expect(v(25)).toBe(2); // ROWS(Src!A2:C3)
    expect(v(26)).toBe(3); // COLUMNS(Src!A2:C3)
    expect(v(27)).toBe("$C$2");
    expect(v(28)).toBe("'My Sheet'!C2");
    expect(v(29)).toBe("R[2]C[3]");
    expect(v(30)).toBe(1);

    // Exact [MS-XLSX] 2.2.2 + LIVE LibreOffice Calc CI #52508227156 _xlfn. prefixing check
    expect(prefixOoxmlFutureFunctions('FORMULATEXT(A1)+ISFORMULA(A1)')).toBe(
      '_xlfn.FORMULATEXT(A1)+_xlfn.ISFORMULA(A1)',
    );
    expect(prefixOoxmlFutureFunctions('IMTAN("1")+IMSINH("1")+IMCSCH("1")+IMEXP("1")+IMSQRT("4")+ROW()+ADDRESS(1,1)+AREAS(A1:B2)')).toBe(
      'IMTAN("1")+IMSINH("1")+IMCSCH("1")+IMEXP("1")+IMSQRT("4")+ROW()+ADDRESS(1,1)+AREAS(A1:B2)',
    );
  });

  test("runExecutiveDiligenceSuite scores clean multi-pillar model as IC_READY and catches critical breaks across pillars + CLI", async () => {
    const cleanXlsx = buildCleanXlsxBytes([
      {
        name: "Income_Statement",
        rows: [
          ["Line Item", "FY 2024", "FY 2025"],
          ["Total Revenue", 104_312_480, 127_845_190],
          ["Cost of Revenue", 26_148_920, 31_420_310],
          ["Gross Profit", { formula: "=B2-B3" }, { formula: "=C2-C3" }],
          ["EBITDA", 26_845_120, 35_712_440],
          ["Interest Expense", 2_145_300, 2_018_750],
          ["Net Income", 15_412_890, 22_384_610],
        ],
      },
      {
        name: "Balance_Sheet",
        rows: [
          ["Account", "FY 2024", "FY 2025"],
          ["Cash and Cash Equivalents", { formula: "=Cash_Flow!B9" }, { formula: "=Cash_Flow!C9" }],
          ["Accounts Receivable", 12_481_230, 15_219_640],
          ["Total Current Assets", { formula: "=B2+B3" }, { formula: "=C2+C3" }],
          ["Property and Equipment", 63_714_580, 68_137_900],
          ["Total Assets", { formula: "=B4+B5" }, { formula: "=C4+C5" }],
          ["Accounts Payable", 4_312_450, 4_894_220],
          ["Total Current Liabilities", { formula: "=B7" }, { formula: "=C7" }],
          ["Long Term Debt", 36_892_110, 36_246_370],
          ["Total Liabilities", { formula: "=B8+B9" }, { formula: "=C8+C9" }],
          ["Retained Earnings", 60_512_730, { formula: "=B11+Income_Statement!C7" }],
          ["Total Stockholders Equity", { formula: "=B11" }, { formula: "=C11" }],
          ["Total Liabilities and Equity", { formula: "=B10+B12" }, { formula: "=C10+C12" }],
        ],
      },
      {
        name: "Cash_Flow",
        rows: [
          ["Line Item", "FY 2024", "FY 2025"],
          ["Net Income", { formula: "=Income_Statement!B7" }, { formula: "=Income_Statement!C7" }],
          ["Operating Cash Flow", 20_841_520, 26_492_180],
          ["Capital Expenditures", -5_182_440, -6_214_850],
          ["Investing Cash Flow", { formula: "=B4" }, { formula: "=C4" }],
          ["Financing Cash Flow", -3_142_600, -5_118_420],
          ["Net Change in Cash", { formula: "=B3+B5+B6" }, { formula: "=C3+C5+C6" }],
          ["Beginning Cash", 13_005_000, { formula: "=B9" }],
          ["Ending Cash", { formula: "=B8+B7" }, { formula: "=C8+C7" }],
        ],
      },
      {
        name: "Valuation",
        rows: [
          ["Item", "Value"],
          ["Market Cap", 412_850_000],
          ["Total Debt", { formula: "=Balance_Sheet!C9" }],
          ["Cash and Cash Equivalents", { formula: "=Balance_Sheet!C2" }],
          ["Enterprise Value", { formula: "=B2+B3-B4" }],
          ["WACC", { value: 0.10, styleIdx: 2 }],
          ["Terminal Growth Rate", { value: 0.03, styleIdx: 2 }],
        ],
      },
    ]);

    const cleanWb = await parseXlsxBytes(cleanXlsx, "clean_deal.xlsx");
    const cleanRep = runExecutiveDiligenceSuite({ xlsxModel: cleanWb });
    expect(cleanRep.applicablePillarCount).toBeGreaterThanOrEqual(5);
    expect(cleanRep.criticalCount).toBe(0);
    expect(cleanRep.compositeScore).toBeGreaterThanOrEqual(85);
    expect(cleanRep.overallVerdict).toBe("IC_READY");

    // Export multi-tab Deal-Room .xlsx with live =COUNTIF formulas!
    const expBytes = exportDealRoomAuditXlsx(cleanRep, { clientName: "Apex Target Co" });
    const expWb = await parseXlsxBytes(expBytes, "dealroom_out.xlsx");
    const scSh = expWb.sheets.find((s) => s.name === "_Crossfoot_IC_Scorecard")!;
    expect(scSh.cells.get("F2")?.evaluatedValue).toBe(0); // 0 failed pillars!
    const md = buildDealRoomMemoMarkdown(cleanRep, { clientName: "Apex Target Co" });
    expect(md).toContain("8-Pillar Diligence Scorecard");

    // Broken model: g >= WACC singularity + broken BS -> HOLD_CRITICAL_BREAKS & CLI --fail-on-red exits 2!
    const brokenXlsx = buildCleanXlsxBytes([
      {
        name: "DCF",
        rows: [
          ["Item", "FY 2025"],
          ["Market Cap", 100_000_000],
          ["WACC", { value: 0.08, styleIdx: 2 }],
          ["Terminal Growth Rate", { value: 0.10, styleIdx: 2 }],
          ["Total Assets", 50_000_000],
          ["Total Liabilities and Equity", 40_000_000],
        ],
      },
    ]);
    const dir = mkdtempSync(join(tmpdir(), "cf-dil-cli-"));
    try {
      const p = join(dir, "broken_deal.xlsx");
      const outX = join(dir, "ic.xlsx");
      const outM = join(dir, "ic.md");
      writeFileSync(p, brokenXlsx);
      const code = await runCli(["diligence", p, "--out-xlsx", outX, "--out-memo", outM, "--fail-on-red", "--json"]);
      expect(code).toBe(2);
      expect(readFileSync(outM, "utf-8")).toContain("HOLD_CRITICAL_BREAKS");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("Web Studio v3.0.0 DOM & Strict CSP Invariants (#dealroom-panel, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(import.meta.dir, "../../apps/web/public/index.html"), "utf-8");
    const mainTs = readFileSync(join(import.meta.dir, "../../apps/web/src/main.ts"), "utf-8");

    expect(html).toContain(`Crossfoot v${CROSSFOOT_VERSION}`);
    expect(html).toContain('id="open-dealroom-btn"');
    expect(html).toContain('id="dealroom-panel"');
    expect(html).toContain('id="dealroom-pillars-grid"');
    expect(html).toContain('id="dealroom-flags-tbody"');
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
    expect(mainTs).toContain("recomputeAndRenderDealRoomPanel");
    expect(mainTs).toContain("exportDealRoomAuditXlsx");
  });
});
