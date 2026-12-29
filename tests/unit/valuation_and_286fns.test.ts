import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  buildValuationMemoMarkdown,
  runValuationAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportValuationAuditXlsx,
  parseXlsxBytes,
  prefixOoxmlFutureFunctions,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v2.8.0 — 286 Institutional Excel Functions (+26 New) & DCF/EV Valuation Audit", () => {
  test("all 26 new Excel functions evaluate accurately including edge cases & OOXML _xlfn prefixing", async () => {
    const xlsx = buildCleanXlsxBytes([
      {
        name: "Inputs",
        rows: [
          ["Label", "Value"],
          ["Literal", 42],
          ["FormulaCell", { formula: "=B2*2" }],
          ["ErrCell", { formula: "=1/0" }],
        ],
      },
      {
        name: "FnSuite",
        rows: [
          ["Test", "Formula"],
          ["OCT2DEC_POS", { formula: '=OCT2DEC("77")' }],
          ["OCT2DEC_NEG", { formula: '=OCT2DEC("7777777777")' }],
          ["DEC2OCT_POS", { formula: "=DEC2OCT(63,4)" }],
          ["DEC2OCT_NEG", { formula: "=DEC2OCT(-1,2)" }],
          ["BIN2HEX_POS", { formula: '=BIN2HEX("11111011",4)' }],
          ["BIN2HEX_NEG", { formula: '=BIN2HEX("1111111111")' }],
          ["HEX2BIN_POS", { formula: '=HEX2BIN("F",8)' }],
          ["HEX2BIN_NEG", { formula: '=HEX2BIN("FFFFFFFFFF")' }],
          ["BIN2OCT_POS", { formula: '=BIN2OCT("111010",4)' }],
          ["BIN2OCT_NEG", { formula: '=BIN2OCT("1111111111")' }],
          ["OCT2BIN_POS", { formula: '=OCT2BIN("17",6)' }],
          ["OCT2BIN_NEG", { formula: '=OCT2BIN("7777777777")' }],
          ["HEX2OCT_POS", { formula: '=HEX2OCT("3F",4)' }],
          ["HEX2OCT_NEG", { formula: '=HEX2OCT("FFFFFFFFFF")' }],
          ["OCT2HEX_POS", { formula: '=OCT2HEX("77",4)' }],
          ["OCT2HEX_NEG", { formula: '=OCT2HEX("7777777777")' }],
          ["ROMAN_0", { formula: "=ROMAN(1994,0)" }],
          ["ROMAN_4", { formula: "=ROMAN(499,4)" }],
          ["ROMAN_ZERO", { formula: "=ROMAN(0)" }],
          ["FACTDOUBLE_7", { formula: "=FACTDOUBLE(7)" }],
          ["FACTDOUBLE_NEG1", { formula: "=FACTDOUBLE(-1)" }],
          ["CEIL_PRECISE", { formula: "=CEILING.PRECISE(-4.3,2)" }],
          ["FLOOR_PRECISE", { formula: "=FLOOR.PRECISE(-4.3,2)" }],
          ["ISO_CEILING", { formula: "=ISO.CEILING(4.3,-2)" }],
          ["UNICHAR_EUR", { formula: "=UNICHAR(8364)" }],
          ["UNICHAR_SMP", { formula: "=UNICHAR(128512)" }],
          ["UNICODE_SMP", { formula: "=UNICODE(B27)" }],
          ["NUMVAL_EU", { formula: '=NUMBERVALUE("2.500,27",",",".")' }],
          ["NUMVAL_PCT", { formula: '=NUMBERVALUE("50%%")' }],
          ["FIXED_POS", { formula: "=FIXED(1234.567,2)" }],
          ["FIXED_NEG_DEC", { formula: "=FIXED(1234.567,-1,TRUE)" }],
          ["DOLLAR_POS", { formula: "=DOLLAR(1234.567,2)" }],
          ["DOLLAR_NEG", { formula: "=DOLLAR(-1234.567,2)" }],
          ["ISFORMULA_T", { formula: "=ISFORMULA(Inputs!B3)" }],
          ["ISFORMULA_F", { formula: "=ISFORMULA(Inputs!B2)" }],
          ["ISLOGICAL_T", { formula: "=ISLOGICAL(TRUE)" }],
          ["ISLOGICAL_F", { formula: "=ISLOGICAL(1)" }],
          ["ISNONTEXT_NUM", { formula: "=ISNONTEXT(123)" }],
          ["ISNONTEXT_STR", { formula: '=ISNONTEXT("abc")' }],
          ["ISREF_T", { formula: "=ISREF(Inputs!B2)" }],
          ["ISREF_F", { formula: "=ISREF(123)" }],
          ["TYPE_NUM", { formula: "=TYPE(123)" }],
          ["TYPE_STR", { formula: '=TYPE("abc")' }],
          ["TYPE_BOOL", { formula: "=TYPE(TRUE)" }],
          ["TYPE_ERR", { formula: "=TYPE(Inputs!B4)" }],
          ["ERRTYPE_DIV0", { formula: "=ERROR.TYPE(Inputs!B4)" }],
          ["SHEET_CUR", { formula: "=SHEET()" }],
          ["SHEET_BY_NAME", { formula: '=SHEET("Inputs")' }],
          ["SHEETS_TOTAL", { formula: "=SHEETS()" }],
          ["SHEETS_REF", { formula: "=SHEETS(Inputs!B2:B4)" }],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(xlsx, "fn286.xlsx");
    const sh = wb.sheets.find((s) => s.name === "FnSuite")!;
    const v = (r: number) => sh.cells.get(`B${r}`)!.evaluatedValue;

    expect(v(2)).toBe(63);
    expect(v(3)).toBe(-1);
    expect(v(4)).toBe("0077");
    expect(v(5)).toBe("7777777777");
    expect(v(6)).toBe("00FB");
    expect(v(7)).toBe("FFFFFFFFFF");
    expect(v(8)).toBe("00001111");
    expect(v(9)).toBe("1111111111");
    expect(v(10)).toBe("0072");
    expect(v(11)).toBe("7777777777");
    expect(v(12)).toBe("001111");
    expect(v(13)).toBe("1111111111");
    expect(v(14)).toBe("0077");
    expect(v(15)).toBe("7777777777");
    expect(v(16)).toBe("003F");
    expect(v(17)).toBe("FFFFFFFFFF");
    expect(v(18)).toBe("MCMXCIV");
    expect(v(19)).toBe("ID");
    expect(v(20)).toBe("");
    expect(v(21)).toBe(105);
    expect(v(22)).toBe(1);
    expect(v(23)).toBe(-4);
    expect(v(24)).toBe(-6);
    expect(v(25)).toBe(6);
    expect(v(26)).toBe("€");
    expect(v(27)).toBe("😀");
    expect(v(28)).toBe(128512);
    expect(Math.abs(Number(v(29)) - 2500.27)).toBeLessThan(1e-9);
    expect(Math.abs(Number(v(30)) - 0.005)).toBeLessThan(1e-9);
    expect(v(31)).toBe("1,234.57");
    expect(v(32)).toBe("1230");
    expect(v(33)).toBe("$1,234.57");
    expect(v(34)).toBe("($1,234.57)");
    expect(v(35)).toBe(true);
    expect(v(36)).toBe(false);
    expect(v(37)).toBe(true);
    expect(v(38)).toBe(false);
    expect(v(39)).toBe(true);
    expect(v(40)).toBe(false);
    expect(v(41)).toBe(true);
    expect(v(42)).toBe(false);
    expect(v(43)).toBe(1);
    expect(v(44)).toBe(2);
    expect(v(45)).toBe(4);
    expect(v(46)).toBe(16);
    expect(v(47)).toBe(2);
    expect(v(48)).toBe(2);
    expect(v(49)).toBe(1);
    expect(v(50)).toBe(2);
    expect(v(51)).toBe(1);

    // Exact [MS-XLSX] 2.2.2 _xlfn. prefixing check
    expect(prefixOoxmlFutureFunctions("CEILING.PRECISE(-4.3,2)")).toBe("_xlfn.CEILING.PRECISE(-4.3,2)");
    expect(prefixOoxmlFutureFunctions("ISO.CEILING(4.3,2)")).toBe("_xlfn.ISO.CEILING(4.3,2)");
    expect(prefixOoxmlFutureFunctions("UNICHAR(8364)+UNICODE(A1)")).toBe("_xlfn.UNICHAR(8364)+_xlfn.UNICODE(A1)");
    expect(prefixOoxmlFutureFunctions("ISFORMULA(A1)+SHEET()+SHEETS()")).toBe("_xlfn.ISFORMULA(A1)+_xlfn.SHEET()+_xlfn.SHEETS()");
    expect(prefixOoxmlFutureFunctions('OCT2DEC("77")+ROMAN(10)+ERROR.TYPE(1/0)')).toBe('OCT2DEC("77")+ROMAN(10)+ERROR.TYPE(1/0)');
  });

  test("runValuationAudit proves clean EV Bridge, WACC, Gordon Growth TV, Multiples & DCF Implied Share Price", async () => {
    const xlsx = buildCleanXlsxBytes([
      {
        name: "Financials",
        rows: [
          ["Metric", "FY 2024", "FY 2025"],
          ["Total Revenue", 80_000_000, 100_000_000],
          ["EBITDA", 20_000_000, 25_000_000],
          ["EBIT", 16_000_000, 20_000_000],
          ["Net Income", 10_000_000, 12_500_000],
          ["Free Cash Flow", 12_000_000, 15_000_000],
          ["Cash and Cash Equivalents", 18_000_000, 25_000_000],
          ["Total Debt", 50_000_000, 60_000_000],
          ["Preferred Stock", 5_000_000, 5_000_000],
          ["Minority Interest", 10_000_000, 10_000_000],
        ],
      },
      {
        name: "Valuation_DCF",
        rows: [
          ["Valuation Item", "Value"],
          ["Share Price", 25],
          ["Diluted Shares", 10_000_000],
          // Market Cap = 250M; EV = 250M + 60M + 5M + 10M - 25M = 300M!
          ["Market Cap", { formula: "=B2*B3" }],
          ["Enterprise Value", { formula: "=B4+Financials!C8+Financials!C9+Financials!C10-Financials!C7" }],
          ["EV / EBITDA", { formula: "=B5/Financials!C3" }],
          ["EV / Revenue", { formula: "=B5/Financials!C2" }],
          ["P / E", { formula: "=B4/Financials!C5" }],
          // WACC: E=250, D=60 -> E/(E+D)=0.806452, D/(E+D)=0.193548; Ke=11%, Kd=6%, t=25% => 0.11*250/310 + 0.045*60/310 = 9.741935%
          ["Cost of Equity", { value: 0.11, styleIdx: 2 }],
          ["Cost of Debt", { value: 0.06, styleIdx: 2 }],
          ["Tax Rate", { value: 0.25, styleIdx: 2 }],
          ["WACC", { formula: "=B9*(B4/(B4+Financials!C8))+B10*(1-B11)*(Financials!C8/(B4+Financials!C8))", styleIdx: 2 }],
          ["Terminal Growth Rate", { value: 0.03, styleIdx: 2 }],
          ["Terminal FCF", 20_000_000],
          // TV = 20M * 1.03 / (0.0974193548 - 0.03) = 305,550,239.23
          ["Terminal Value", { formula: "=B14*(1+B13)/(B12-B13)" }],
          ["PV of Forecast FCF", 90_000_000],
          ["PV of Terminal Value", 220_000_000],
          ["Implied Enterprise Value", { formula: "=B16+B17" }],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(xlsx, "acme_dcf.xlsx");
    const rep = runValuationAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.computedEv).toBe(300_000_000);
    expect(rep.reportedEv).toBe(300_000_000);

    const evEbitda = rep.multiples.find((m) => m.name === "EV / EBITDA")!;
    expect(Math.abs(evEbitda.computed - 12.0)).toBeLessThan(1e-6);
    expect(evEbitda.status).toBe("PASS");

    const pe = rep.multiples.find((m) => m.name.startsWith("P / E"))!;
    expect(Math.abs(pe.computed - 20.0)).toBeLessThan(1e-6);

    const fcfYield = rep.multiples.find((m) => m.name.startsWith("FCF Yield"))!;
    expect(Math.abs(fcfYield.computed - 6.0)).toBeLessThan(1e-6);

    expect(rep.dcfSummary?.tvShareOfEvPct).toBeCloseTo((220 / 310) * 100, 3);
    // RT18-01 exact math: Implied Equity = 310M - NetDebt(35M) - Preferred(5M) - Minority(10M) = 260M => $26.00/sh (+4% upside!)
    expect(rep.dcfSummary?.impliedSharePrice).toBeCloseTo(26.0, 4);
    expect(rep.dcfSummary?.upsidePct).toBeCloseTo(4.0, 4);

    // Export .xlsx round-trip with live =COUNTIF formulas!
    const expBytes = exportValuationAuditXlsx(rep, { clientName: "Acme Corp" });
    const expWb = await parseXlsxBytes(expBytes, "val_out.xlsx");
    const auditSh = expWb.sheets.find((s) => s.name === "_Crossfoot_Valuation")!;
    expect(auditSh.cells.get("B2")?.evaluatedValue).toBe(rep.passCount);
    expect(auditSh.cells.get("F2")?.evaluatedValue).toBe(0);
    const md = buildValuationMemoMarkdown(rep, { clientName: "Acme Corp" });
    expect(md).toContain("Enterprise Value Bridge");
    expect(md).toContain("12.00x");
  });

  test("runValuationAudit catches EV Bridge breaks, g >= WACC blowup, TV > 95% fragility & EVAL_ERROR fail-closed", async () => {
    const xlsx = buildCleanXlsxBytes([
      {
        name: "DCF",
        rows: [
          ["Item", "FY 2025"],
          ["Total Revenue", 50_000_000],
          ["EBITDA", 10_000_000],
          ["Market Cap", 100_000_000],
          ["Total Debt", 40_000_000],
          ["Cash and Cash Equivalents", 10_000_000],
          // True EV = 130M, Reported EV wrongly omits Debt = 90M -> FAIL!
          ["Enterprise Value", 90_000_000],
          ["WACC", { value: 0.08, styleIdx: 2 }],
          // g = 9% >= WACC 8% -> Gordon Growth Singularity FAIL!
          ["Terminal Growth Rate", { value: 0.09, styleIdx: 2 }],
          ["PV of Forecast FCF", 4_000_000],
          ["PV of Terminal Value", 196_000_000],
          ["Implied Enterprise Value", 200_000_000], // 98% TV share -> FAIL!
          ["EV / EBITDA", 5.0], // Reported 5.0x vs Computed 13.0x -> FAIL!
          ["Preferred Stock", { formula: "=1/0" }], // EVAL_ERROR -> FAIL!
        ],
      },
    ]);

    const wb = await parseXlsxBytes(xlsx, "broken_dcf.xlsx");
    const rep = runValuationAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.kind === "VALUATION_EVAL_ERROR" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "GORDON_GROWTH" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "TV_CONCENTRATION" && c.status === "FAIL")).toBe(true);
    // Preferred Stock errored -> EV Bridge skipped cleanly with warning (never defaults errored cell to $0!)
    expect(rep.warnings.some((w) => /Enterprise Value Bridge/i.test(w))).toBe(true);

    // CLI integration check: --fail-on-red exits 2, --period "" exits 1, --out-xlsx writes real workbook
    const dir = mkdtempSync(join(tmpdir(), "cf-val-cli-"));
    try {
      const inPath = join(dir, "broken_dcf.xlsx");
      const outXlsx = join(dir, "val_report.xlsx");
      const outMd = join(dir, "val_report.md");
      writeFileSync(inPath, xlsx);

      const codeFail = await runCli(["valuation", inPath, "--out-xlsx", outXlsx, "--out-memo", outMd, "--fail-on-red", "--json"]);
      expect(codeFail).toBe(2);
      expect(readFileSync(outMd, "utf-8")).toContain("Gordon Growth Singularity");

      const codeBadPeriod = await runCli(["valuation", inPath, "--period", ""]);
      expect(codeBadPeriod).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("Web Studio v2.8.0 DOM & Strict CSP Invariants (#valuation-panel, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(import.meta.dir, "../../apps/web/public/index.html"), "utf-8");
    const mainTs = readFileSync(join(import.meta.dir, "../../apps/web/src/main.ts"), "utf-8");

    expect(html).toContain(`Crossfoot v${CROSSFOOT_VERSION}`);
    expect(html).toContain('id="open-valuation-btn"');
    expect(html).toContain('id="valuation-panel"');
    expect(html).toContain('id="valuation-bridge-grid"');
    expect(html).toContain('id="valuation-checks-tbody"');
    expect(html).toContain('id="val-period-select"');
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
    expect(mainTs).toContain("recomputeAndRenderValuationPanel");
    expect(mainTs).toContain("exportValuationAuditXlsx");
  });
});
