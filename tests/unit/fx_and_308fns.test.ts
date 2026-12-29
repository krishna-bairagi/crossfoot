import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  buildFxAuditMemoMarkdown,
  runFxTranslationAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportFxTranslationAuditXlsx,
  parseXlsxBytes,
  prefixOoxmlFutureFunctions,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v2.9.0 — LANDMARK 308 Institutional Excel Functions (+22 New) & Multi-Currency FX Translation Audit", () => {
  test("all 22 new Excel functions evaluate accurately (trig/hyperbolics, T.TEST/F.TEST, DELTA/GESTEP, 10 complex fns) & _xlfn prefixing", async () => {
    const xlsx = buildCleanXlsxBytes([
      {
        name: "Data",
        rows: [
          ["X", "Y", "Z"],
          [10, 12, "3+4i"],
          [20, 25, "1-2i"],
          [30, 33, "2+i"],
          [40, 44, ""],
        ],
      },
      {
        name: "Fn308",
        rows: [
          ["Name", "Formula"],
          ["CSC", { formula: "=CSC(PI()/6)" }],
          ["SEC", { formula: "=SEC(PI()/3)" }],
          ["COT", { formula: "=COT(PI()/4)" }],
          ["ACOT_POS", { formula: "=ACOT(1)" }],
          ["ACOT_NEG", { formula: "=ACOT(-1)" }],
          ["ACOT_ZERO", { formula: "=ACOT(0)" }],
          ["CSCH", { formula: "=CSCH(1)" }],
          ["SECH", { formula: "=SECH(0)" }],
          ["COTH", { formula: "=COTH(1)" }],
          ["ACOTH", { formula: "=ACOTH(2)" }],
          ["T_TEST_1", { formula: "=T.TEST(Data!A2:A5,Data!B2:B5,2,1)" }],
          ["T_TEST_2", { formula: "=T.TEST(Data!A2:A5,Data!B2:B5,1,2)" }],
          ["T_TEST_3", { formula: "=T.TEST(Data!A2:A5,Data!B2:B5,2,3)" }],
          ["F_TEST", { formula: "=F.TEST(Data!A2:A5,Data!B2:B5)" }],
          ["DELTA_0", { formula: "=DELTA(5,4)" }],
          ["DELTA_DEF", { formula: "=DELTA(0)" }],
          ["GESTEP_0", { formula: "=GESTEP(-1)" }],
          ["GESTEP_1", { formula: "=GESTEP(4,4)" }],
          ["COMPLEX_J", { formula: '=COMPLEX(0,-1,"j")' }],
          ["IMREAL", { formula: '=IMREAL("-3.5+2i")' }],
          ["IMAGINARY", { formula: '=IMAGINARY("-3.5-i")' }],
          ["IMABS", { formula: '=IMABS("3+4i")' }],
          ["IMARG", { formula: '=IMARGUMENT("1+1i")' }],
          ["IMCONJ", { formula: '=IMCONJUGATE("3-4j")' }],
          ["IMSUM_RNG", { formula: "=IMSUM(Data!C2:C5)" }],
          ["IMSUB", { formula: '=IMSUB("5+2i","2-3i")' }],
          ["IMPROD_RNG", { formula: "=IMPRODUCT(Data!C2:C4)" }],
          ["IMDIV", { formula: '=IMDIV("11-2i","1-2i")' }],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(xlsx, "fn308.xlsx");
    const sh = wb.sheets.find((s) => s.name === "Fn308")!;
    const v = (r: number) => sh.cells.get(`B${r}`)!.evaluatedValue;

    expect(Number(v(2))).toBeCloseTo(2, 9);
    expect(Number(v(3))).toBeCloseTo(2, 9);
    expect(Number(v(4))).toBeCloseTo(1, 9);
    expect(Number(v(5))).toBeCloseTo(Math.PI / 4, 9);
    expect(Number(v(6))).toBeCloseTo((3 * Math.PI) / 4, 9);
    expect(Number(v(7))).toBeCloseTo(Math.PI / 2, 9);
    expect(Number(v(8))).toBeCloseTo(1 / Math.sinh(1), 9);
    expect(Number(v(9))).toBeCloseTo(1, 9);
    expect(Number(v(10))).toBeCloseTo(1 / Math.tanh(1), 9);
    expect(Number(v(11))).toBeCloseTo(0.5 * Math.log(3), 9);
    expect(Number(v(12))).toBeGreaterThan(0);
    expect(Number(v(12))).toBeLessThan(0.05);
    expect(Number(v(13))).toBeGreaterThan(0.3);
    expect(Number(v(14))).toBeGreaterThan(0.6);
    expect(Number(v(15))).toBeGreaterThan(0.8);
    expect(v(16)).toBe(0);
    expect(v(17)).toBe(1);
    expect(v(18)).toBe(0);
    expect(v(19)).toBe(1);
    expect(v(20)).toBe("-j");
    expect(v(21)).toBe(-3.5);
    expect(v(22)).toBe(-1);
    expect(v(23)).toBe(5);
    expect(Number(v(24))).toBeCloseTo(Math.PI / 4, 9);
    expect(v(25)).toBe("3+4j");
    expect(v(26)).toBe("6+3i");
    expect(v(27)).toBe("3+5i");
    expect(v(28)).toBe("24+7i"); // (3+4i)*(1-2i) = 11-2i; (11-2i)*(2+i) = 24+7i!
    expect(v(29)).toBe("3+4i");

    // Exact [MS-XLSX] 2.2.2 _xlfn. prefix verification
    expect(prefixOoxmlFutureFunctions("CSC(1)+SEC(1)+ACOTH(2)+T.TEST(A1:A4,B1:B4,2,1)+F.TEST(A1:A4,B1:B4)")).toBe(
      "_xlfn.CSC(1)+_xlfn.SEC(1)+_xlfn.ACOTH(2)+_xlfn.T.TEST(A1:A4,B1:B4,2,1)+_xlfn.F.TEST(A1:A4,B1:B4)",
    );
    expect(prefixOoxmlFutureFunctions('DELTA(5,5)+GESTEP(4,3)+IMSUM("1+i","2+i")')).toBe(
      'DELTA(5,5)+GESTEP(4,3)+IMSUM("1+i","2+i")',
    );
  });

  test("runFxTranslationAudit proves exact Organic + FX = Reported identity, ASC 830 AVG vs SPOT basis & CC claims", async () => {
    const xlsx = buildCleanXlsxBytes([
      {
        name: "FX_Rates",
        rows: [
          ["FX Rate", "FY 2024", "FY 2025"],
          ["EUR/USD Average FX Rate", 1.10, 1.05], // EUR weakened -> USD Revenue headwind!
          ["EUR/USD Closing Spot Rate", 1.12, 1.04],
        ],
      },
      {
        name: "Europe_EUR",
        rows: [
          ["Line Item (EUR)", "FY 2024", "FY 2025"],
          ["Total Revenue", 100_000_000, 120_000_000],
          ["EBITDA", 20_000_000, 26_000_000],
          ["Cash and Cash Equivalents", 30_000_000, 40_000_000],
        ],
      },
      {
        name: "Consolidated_USD",
        rows: [
          ["Line Item (USD)", "FY 2024", "FY 2025"],
          // Correct P&L at AVG FX: 100M*1.10=110M -> 120M*1.05=126M (Reported +14.55%, CC +20.00%, FX -545 bps = -$6M!)
          ["Total Revenue", { formula: "=Europe_EUR!B2*FX_Rates!B2" }, { formula: "=Europe_EUR!C2*FX_Rates!C2" }],
          ["EBITDA", { formula: "=Europe_EUR!B3*FX_Rates!B2" }, { formula: "=Europe_EUR!C3*FX_Rates!C2" }],
          // Correct BS at SPOT FX: 30M*1.12=33.6M -> 40M*1.04=41.6M
          ["Cash and Cash Equivalents", { formula: "=Europe_EUR!B4*FX_Rates!B3" }, { formula: "=Europe_EUR!C4*FX_Rates!C3" }],
          ["Constant Currency Revenue Growth", { value: 0.20, styleIdx: 2 }, { value: 0.20, styleIdx: 2 }],
          ["Revenue FX Impact", 0, -6_000_000],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(xlsx, "emea_fx.xlsx");
    const rep = runFxTranslationAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.localCurrency).toBe("EUR");
    expect(rep.reportingCurrency).toBe("USD");
    expect(rep.attributions.length).toBe(3);

    const rev = rep.attributions.find((a) => a.label === "Total Revenue")!;
    expect(rev.rateBasis).toBe("AVG");
    expect(rev.priorReported).toBeCloseTo(110_000_000, 2);
    expect(rev.currentReported).toBeCloseTo(126_000_000, 2);
    expect(rev.organicDelta).toBeCloseTo(22_000_000, 2);
    expect(rev.fxImpactDelta).toBeCloseTo(-6_000_000, 2);
    expect(rev.organicDelta + rev.fxImpactDelta).toBeCloseTo(rev.reportedDelta, 6);
    expect(rev.ccGrowthPct).toBeCloseTo(20.0, 4);
    expect(rev.reportedGrowthPct).toBeCloseTo((16 / 110) * 100, 4);
    expect(rev.direction).toBe("HEADWIND");

    const cash = rep.attributions.find((a) => /Cash/i.test(a.label))!;
    expect(cash.rateBasis).toBe("SPOT");
    expect(cash.currentReported).toBeCloseTo(41_600_000, 2);

    // Export .xlsx round-trip with live =COUNTIF!
    const expBytes = exportFxTranslationAuditXlsx(rep, { clientName: "EMEA Co" });
    const expWb = await parseXlsxBytes(expBytes, "fx_out.xlsx");
    const auditSh = expWb.sheets.find((s) => s.name === "_Crossfoot_FX_Audit")!;
    expect(auditSh.cells.get("B2")?.evaluatedValue).toBe(rep.passCount);
    expect(auditSh.cells.get("F2")?.evaluatedValue).toBe(0);
    const md = buildFxAuditMemoMarkdown(rep, { clientName: "EMEA Co" });
    expect(md).toContain("Constant-Currency & FX Impact Attribution");
  });

  test("runFxTranslationAudit catches ASC 830 wrong rate basis (Spot on P&L), inflated CC growth & CLI `crossfoot fx`", async () => {
    const xlsx = buildCleanXlsxBytes([
      {
        name: "FX_Rates",
        rows: [
          ["FX Rate", "FY 2024", "FY 2025"],
          ["EUR/USD Average FX Rate", 1.10, 1.05],
          ["EUR/USD Closing Spot Rate", 1.12, 1.00],
        ],
      },
      {
        name: "Europe_EUR",
        rows: [
          ["Line Item (EUR)", "FY 2024", "FY 2025"],
          ["Total Revenue", 100_000_000, 120_000_000],
        ],
      },
      {
        name: "Consolidated_USD",
        rows: [
          ["Line Item (USD)", "FY 2024", "FY 2025"],
          // BUG: Revenue wrongly translated at Closing Spot rate 1.00 instead of Average 1.05!
          ["Total Revenue", 110_000_000, 120_000_000],
          // BUG: Claimed 25% CC growth vs true 20%!
          ["Constant Currency Revenue Growth", { value: 0.20, styleIdx: 2 }, { value: 0.25, styleIdx: 2 }],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(xlsx, "bad_fx.xlsx");
    const rep = runFxTranslationAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.kind === "ASC830_RATE_BASIS" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "CC_GROWTH_TIE" && c.status === "FAIL")).toBe(true);

    // CLI integration check
    const dir = mkdtempSync(join(tmpdir(), "cf-fx-cli-"));
    try {
      const inPath = join(dir, "bad_fx.xlsx");
      const outXlsx = join(dir, "fx_report.xlsx");
      const outMd = join(dir, "fx_report.md");
      writeFileSync(inPath, xlsx);
      const codeFail = await runCli(["fx", inPath, "--out-xlsx", outXlsx, "--out-memo", outMd, "--fail-on-red", "--json"]);
      expect(codeFail).toBe(2);
      expect(readFileSync(outMd, "utf-8")).toContain("ASC 830 / IAS 21 Wrong FX Rate Basis");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("Web Studio v2.9.0 DOM & Strict CSP Invariants (#fx-panel, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(import.meta.dir, "../../apps/web/public/index.html"), "utf-8");
    const mainTs = readFileSync(join(import.meta.dir, "../../apps/web/src/main.ts"), "utf-8");

    expect(html).toContain(`Crossfoot v${CROSSFOOT_VERSION}`);
    expect(html).toContain('id="open-fx-btn"');
    expect(html).toContain('id="fx-panel"');
    expect(html).toContain('id="fx-checks-grid"');
    expect(html).toContain('id="fx-attribution-tbody"');
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
    expect(mainTs).toContain("recomputeAndRenderFxPanel");
    expect(mainTs).toContain("exportFxTranslationAuditXlsx");
  });
});
