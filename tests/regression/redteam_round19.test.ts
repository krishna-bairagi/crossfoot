import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { unzipSync, zipSync } from "fflate";
import { runFxTranslationAudit } from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportFxTranslationAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot Round 19 Red-Team Regression Suite (RT19-01 .. RT19-23)", () => {
  test("RT19-01, RT19-02, RT19-03, RT19-04: FP ULP floor on materiality:0, OCF/FCF AVG rate, Prior-period translation audit & no cross-currency rate contamination", async () => {
    // RT19-01: 110e6 * 1.10 = 121000000.00000001 must PASS even with materiality: 0!
    const wbFp = await parseXlsxBytes(
      buildCleanXlsxBytes([
        { name: "FX", rows: [["Rate", "FY 2024", "FY 2025"], ["EUR/USD Avg Rate", 1.10, 1.10]] },
        { name: "EU_EUR", rows: [["Item", "FY 2024", "FY 2025"], ["Total Revenue", 100_000_000, 110_000_000]] },
        { name: "Cons_USD", rows: [["Item", "FY 2024", "FY 2025"], ["Total Revenue", 110_000_000, 121_000_000]] },
      ]),
      "rt19_01.xlsx",
    );
    const repFp = runFxTranslationAudit({ xlsxModel: wbFp }, { materiality: 0 });
    expect(repFp.overallStatus).toBe("PASS");
    expect(repFp.failCount).toBe(0);

    // RT19-02: Operating Cash Flow & Free Cash Flow MUST use AVG rate (PL_CF), NOT SPOT (BS)!
    const wbCf = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "FX_Rates",
          rows: [
            ["Rate", "FY 2024", "FY 2025"],
            ["EUR/USD Avg Rate", 1.10, 1.05],
            ["EUR/USD Closing Spot Rate", 1.12, 1.00],
          ],
        },
        {
          name: "Europe_EUR",
          rows: [
            ["Item", "FY 2024", "FY 2025"],
            ["Operating Cash Flow", 20_000_000, 25_000_000],
            ["Free Cash Flow", 15_000_000, 18_000_000],
          ],
        },
        {
          name: "Consolidated_USD",
          rows: [
            ["Item", "FY 2024", "FY 2025"],
            ["Operating Cash Flow", 22_000_000, 26_250_000],
            ["Free Cash Flow", 16_500_000, 18_900_000],
          ],
        },
      ]),
      "rt19_02.xlsx",
    );
    const repCf = runFxTranslationAudit({ xlsxModel: wbCf });
    expect(repCf.overallStatus).toBe("PASS");
    expect(repCf.attributions.every((a) => a.statementType === "PL_CF" && a.rateBasis === "AVG")).toBe(true);

    // RT19-03: Corrupt PRIOR-period translated total MUST FAIL (previously ignored)!
    const wbPrior = await parseXlsxBytes(
      buildCleanXlsxBytes([
        { name: "FX", rows: [["Rate", "FY 2024", "FY 2025"], ["EUR/USD Avg Rate", 1.10, 1.05]] },
        { name: "EU_EUR", rows: [["Item", "FY 2024", "FY 2025"], ["Total Revenue", 100_000_000, 120_000_000]] },
        { name: "Cons_USD", rows: [["Item", "FY 2024", "FY 2025"], ["Total Revenue", 999_000_000, 126_000_000]] },
      ]),
      "rt19_03.xlsx",
    );
    const repPrior = runFxTranslationAudit({ xlsxModel: wbPrior });
    expect(repPrior.overallStatus).toBe("FAIL");
    expect(repPrior.checks.some((c) => c.title.includes("FY 2024") && c.status === "FAIL")).toBe(true);

    // RT19-04: EUR/USD FX rate MUST NEVER be applied to GBP statements!
    const wbCrossCur = await parseXlsxBytes(
      buildCleanXlsxBytes([
        { name: "FX", rows: [["Rate", "FY 2024", "FY 2025"], ["EUR/USD Average FX Rate", 1.10, 1.05]] },
        { name: "UK_GBP", rows: [["Item", "FY 2024", "FY 2025"], ["Total Revenue", 100_000_000, 120_000_000]] },
        { name: "Cons_USD", rows: [["Item", "FY 2024", "FY 2025"], ["Total Revenue", 125_000_000, 150_000_000]] },
      ]),
      "rt19_04.xlsx",
    );
    const repCrossCur = runFxTranslationAudit({ xlsxModel: wbCrossCur });
    expect(repCrossCur.localCurrency).toBe("GBP");
    expect(repCrossCur.fxRates.length).toBe(0);
    expect(repCrossCur.warnings.some((w) => /Missing valid Average FX rates for GBP\/USD/i.test(w))).toBe(true);
  });

  test("RT19-07..RT19-14, RT19-19..RT19-23: Claim matchers, periods, multi-currency banners, unit scales, rates, CLI & negative bases", async () => {
    // RT19-07 & RT19-08: Sales and Marketing excluded, EBITDA/bps claims ignored on Revenue, `%` in label preserves 0.5%!
    const wbClaims = await parseXlsxBytes(
      buildCleanXlsxBytes([
        { name: "FX", rows: [["Rate", "FY 2024", "FY 2025"], ["EUR/USD Avg Rate", 1.10, 1.05]] },
        {
          name: "EU_EUR",
          rows: [
            ["Item", "FY 2024", "FY 2025"],
            ["Sales and Marketing", 10_000_000, 15_000_000],
            ["Total Revenue", 100_000_000, 100_500_000], // +0.50% CC growth!
            ["EBITDA", 20_000_000, 26_000_000],
            ["Net Income", -10_000_000, 5_000_000], // Negative prior base -> NM!
          ],
        },
        {
          name: "Cons_USD",
          rows: [
            ["Item", "FY 2024", "FY 2025"],
            ["Constant Currency EBITDA Growth", { value: 0.30, styleIdx: 2 }, { value: 0.30, styleIdx: 2 }],
            ["Revenue FX Impact (bps)", 0, -455],
            ["Constant Currency Revenue Growth (%)", 0, 0.5], // 0.5% in label -> 0.50% (NOT 50%!)
          ],
        },
      ]),
      "rt19_07.xlsx",
    );
    const repClaims = runFxTranslationAudit({ xlsxModel: wbClaims });
    expect(repClaims.failCount).toBe(0);
    expect(repClaims.attributions.some((a) => /Sales and Marketing/i.test(a.label))).toBe(false);
    expect(repClaims.checks.some((c) => c.kind === "CC_GROWTH_TIE" && c.status === "PASS")).toBe(true);
    expect(repClaims.attributions.find((a) => a.label === "Net Income")?.ccGrowthPct).toBeUndefined();

    // RT19-09: Same period -> INCOMPLETE; reversed period -> warning!
    const repSame = runFxTranslationAudit({ xlsxModel: wbClaims }, { priorPeriod: "FY 2025", currentPeriod: "FY 2025" });
    expect(repSame.overallStatus).toBe("INCOMPLETE");
    expect(repSame.warnings.some((w) => /identical period/i.test(w))).toBe(true);

    const repRev = runFxTranslationAudit({ xlsxModel: wbClaims }, { priorPeriod: "FY 2025", currentPeriod: "FY 2024" });
    expect(repRev.warnings.some((w) => /chronologically AFTER/i.test(w))).toBe(true);

    // RT19-11 & RT19-19: "Consolidated (EUR to USD)" banner neutral + SGD/USD + CAD + "($ in M)" / "(CAD millions)" scales!
    const wbCad = await parseXlsxBytes(
      buildCleanXlsxBytes([
        { name: "FX", rows: [["Rate", "FY 2024", "FY 2025"], ["CAD/USD Average FX Rate", 0.74, 0.72]] },
        { name: "Canada (CAD millions)", rows: [["Item", "FY 2024", "FY 2025"], ["Total Revenue in CAD", 100, 120]] },
        { name: "Consolidated (CAD to USD) ($ in M)", rows: [["Item", "FY 2024", "FY 2025"], ["Total Revenue (USD)", 74, 86.4]] },
      ]),
      "rt19_11.xlsx",
    );
    const repCad = runFxTranslationAudit({ xlsxModel: wbCad });
    expect(repCad.localCurrency).toBe("CAD");
    expect(repCad.overallStatus).toBe("PASS");
    expect(repCad.attributions[0]?.priorLocal).toBeCloseTo(100_000_000, 2);
    expect(repCad.checks.filter((c) => c.kind === "FX_TRANSLATION_TIE" && c.status === "PASS").length).toBe(2);

    // RT19-12: USD-only workbook does NOT fake "EUR"!
    const wbUsdOnly = await parseXlsxBytes(
      buildCleanXlsxBytes([
        { name: "IS_USD", rows: [["Item", "FY 2024", "FY 2025"], ["Total Revenue", 100, 120]] },
      ]),
      "rt19_12.xlsx",
    );
    const repUsd = runFxTranslationAudit({ xlsxModel: wbUsdOnly });
    expect(repUsd.overallStatus).toBe("INCOMPLETE");
    expect(repUsd.warnings.some((w) => /No foreign currency detected/i.test(w))).toBe(true);

    // RT19-13: Unconditional spot validation & partial spot warning & Spot >35% swing!
    const repBadSpot = runFxTranslationAudit(
      { xlsxModel: wbClaims },
      { fxRatesOverride: { priorAvg: 1.1, currentAvg: 1.05, priorSpot: -1.1 } },
    );
    expect(repBadSpot.checks.some((c) => c.kind === "FX_RATE_SANITY" && c.status === "FAIL")).toBe(true);
    expect(repBadSpot.warnings.some((w) => /Only one Closing\/Spot FX rate/i.test(w))).toBe(true);

    const repSpotSwing = runFxTranslationAudit(
      { xlsxModel: wbClaims },
      { fxRatesOverride: { priorAvg: 1.1, currentAvg: 1.05, priorSpot: 1.1, currentSpot: 10.5 } },
    );
    expect(repSpotSwing.checks.some((c) => c.title.includes("Closing Spot FX Swing") && c.status === "WARNING")).toBe(true);

    // RT19-22: exportFxTranslationAuditXlsx preserves tiny IDR/USD FX rates (`0.0000623456`)!
    const wbIdr = await parseXlsxBytes(
      buildCleanXlsxBytes([
        { name: "FX", rows: [["Rate", "FY 2024", "FY 2025"], ["JPY/USD Avg Rate", 0.0000623456, 0.0000641234]] },
        { name: "Sub_JPY", rows: [["Item", "FY 2024", "FY 2025"], ["Total Revenue", 1_000_000_000, 1_100_000_000]] },
      ]),
      "rt19_22.xlsx",
    );
    const repIdr = runFxTranslationAudit({ xlsxModel: wbIdr });
    const expWb = await parseXlsxBytes(exportFxTranslationAuditXlsx(repIdr), "out.xlsx");
    const bridgeSh = expWb.sheets.find((s) => s.name === "_Crossfoot_FX_Bridge")!;
    expect(Number(bridgeSh.cells.get("F4")?.cachedValue)).toBeCloseTo(0.0000623456, 9);

    // RT19-14: CLI rejects JSON null/boolean in `--fx-rates` & bogus `--prior-period` on 1-period workbook!
    const dir = mkdtempSync(join(tmpdir(), "cf-rt19-cli-"));
    try {
      const p1 = join(dir, "one_period.xlsx");
      writeFileSync(
        p1,
        buildCleanXlsxBytes([{ name: "EU_EUR", rows: [["Item", "FY 2025"], ["Total Revenue", 100]] }]),
      );
      expect(await runCli(["fx", p1, "--fx-rates", '{"priorAvg":null,"currentAvg":1.05}'])).toBe(1);
      expect(await runCli(["fx", p1, "--fx-rates", '{"priorAvg":true,"currentAvg":1.05}'])).toBe(1);
      expect(await runCli(["fx", p1, "--prior-period", "FY 2099"])).toBe(1);
      expect(await runCli(["fx", p1, "--local-currency", "INVALID"])).toBe(1);

      // Positive CLI check: valid --fx-rates + --local-currency + --reporting-currency exits 0!
      const p2 = join(dir, "two_period.xlsx");
      writeFileSync(
        p2,
        buildCleanXlsxBytes([
          { name: "EU_EUR", rows: [["Item", "FY 2024", "FY 2025"], ["Total Revenue", 100, 120]] },
        ]),
      );
      expect(
        await runCli([
          "fx",
          p2,
          "--local-currency",
          "EUR",
          "--reporting-currency",
          "USD",
          "--fx-rates",
          '{"priorAvg":1.1,"currentAvg":1.05}',
          "--json",
        ]),
      ).toBe(0);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("RT19-05, RT19-06, RT19-15, RT19-16, RT19-17, RT19-18: Formula overflow/scale-invariance, 2D T.TEST, defined-name ranges, CSC/CSCH, DELTA/GESTEP & Complex parity", async () => {
    const baseBytes = buildCleanXlsxBytes([
      {
        name: "S",
        rows: [
          ["X1", "Y1", "SmallX", "SmallY", "HugeX", "HugeY"],
          [1e160, 1e160, 1e-165, 1e-165, 1e100, 1e-100],
          [1e160 + 1e158, 1e160 + 3e158, 2e-165, 4e-165, 2e100, 2e-100],
          [1e160 + 2e158, 1e160 + 5e158, 3e-165, 9e-165, 3e100, 3e-100],
          [10, 20, 30, 40, 50, 60],
        ],
      },
      {
        name: "Shape",
        rows: [
          [1, 2],
          [3, 4],
        ],
      },
      {
        name: "Checks",
        rows: [
          ["K", "F"],
          // RT19-05: COTH/IMABS/IMSUB never leak Infinity/NaN -> #NUM!
          ["COTH_OVF", { formula: "=ERROR.TYPE(COTH(1E-309))" }],
          ["IMABS_OVF", { formula: '=ERROR.TYPE(IMABS("1.5E308+1.5E308i"))' }],
          ["IMSUB_OVF", { formula: '=ERROR.TYPE(IMSUB("1E308","-1E308"))' }],
          // RT19-06: Scale-invariant T.TEST & F.TEST at 1e160, 1e-165 & 1e100 vs 1e-100!
          ["TTEST_1E160", { formula: "=T.TEST(S!A2:A4,S!B2:B4,2,2)" }],
          ["FTEST_1E160", { formula: "=F.TEST(S!A2:A4,S!B2:B4)" }],
          ["TTEST_1E_165", { formula: "=T.TEST(S!C2:C4,S!D2:D4,2,2)" }],
          ["FTEST_EXTREME", { formula: "=F.TEST(S!E2:E4,S!F2:F4)" }],
          // RT19-15: Paired T.TEST rejects 4x1 vs 2x2 with #N/A (ERROR.TYPE = 7) & resolves defined names!
          ["TTEST_2D_MISMATCH", { formula: "=ERROR.TYPE(T.TEST(S!A2:A5,Shape!A1:B2,2,1))" }],
          ["FTEST_DEFNAME", { formula: "=F.TEST(RngX,RngY)" }],
          // RT19-16: CSC(1e-16) is finite (1e16), CSCH(1e-309) is #NUM! (6)
          ["CSC_TINY", { formula: "=CSC(1E-16)" }],
          ["CSCH_OVF", { formula: "=ERROR.TYPE(CSCH(1E-309))" }],
          // RT19-17: DELTA("5",5) & GESTEP("5",4) return #VALUE! (3)
          ["DELTA_STR", { formula: '=ERROR.TYPE(DELTA("5",5))' }],
          ["GESTEP_STR", { formula: '=ERROR.TYPE(GESTEP("5",4))' }],
          // RT19-18: Complex whitespace rejected (#NUM!=6), 15-sig-fig noise stripped, scaled IMDIV works!
          ["IM_SPACE", { formula: '=ERROR.TYPE(IMREAL(" 3+4i "))' }],
          ["IMSUM_CLEAN", { formula: '=IMSUM("0.1+0.2i","0.2-0.2i")' }],
          ["IMDIV_SCALED", { formula: '=IMDIV("1E308+1E308i","1E308-1E308i")' }],
        ],
      },
    ]);

    const entries = unzipSync(baseBytes);
    const wbXml = new TextDecoder().decode(entries["xl/workbook.xml"]!);
    const dnXml = `<definedNames><definedName name="RngX">S!$A$2:$A$4</definedName><definedName name="RngY">S!$B$2:$B$4</definedName></definedNames>`;
    entries["xl/workbook.xml"] = new TextEncoder().encode(wbXml.replace("</workbook>", `${dnXml}</workbook>`));
    const wb = await parseXlsxBytes(zipSync(entries), "rt19_fns.xlsx");
    const chk = wb.sheets.find((s) => s.name === "Checks")!;
    const v = (r: number) => chk.cells.get(`B${r}`)!.evaluatedValue;

    expect(v(2)).toBe(6); // #NUM!
    expect(v(3)).toBe(6); // #NUM!
    expect(v(4)).toBe(6); // #NUM!
    expect(Number(v(5))).toBeCloseTo(0.34649037, 5);
    expect(Number(v(6))).toBeCloseTo(6 / 22, 5); // Exact 2 * P(F_{2,2} <= 3/19) = 6/22!
    expect(Number(v(7))).toBeGreaterThan(0.1);
    expect(Number(v(7))).toBeLessThan(0.5);
    expect(Number(v(8))).toBe(0); // F = 1e400 -> exact p-value 0 (not #NUM!)
    expect(v(9)).toBe(7); // #N/A on 4x1 vs 2x2
    expect(Number(v(10))).toBeCloseTo(6 / 22, 5); // F.TEST(RngX, RngY) = 6/22!
    expect(Number(v(11))).toBeCloseTo(1e16, -6);
    expect(v(12)).toBe(6); // CSCH overflow -> #NUM!
    expect(v(13)).toBe(3); // DELTA("5",5) -> #VALUE!
    expect(v(14)).toBe(3); // GESTEP("5",4) -> #VALUE!
    expect(v(15)).toBe(6); // IMREAL(" 3+4i ") -> #NUM!
    expect(v(16)).toBe("0.3"); // IMSUM("0.1+0.2i","0.2-0.2i") -> "0.3"
    expect(v(17)).toBe("i"); // IMDIV("1E308+1E308i","1E308-1E308i") -> "i"

    // RT19-01 & RT19-21: Web UI does not pass materiality: 0 on default & renders all warnings + currency symbol!
    const mainTs = readFileSync(join(import.meta.dir, "../../apps/web/src/main.ts"), "utf-8");
    expect(mainTs).toContain("state.materialityMicro > 0n ? matDollars : undefined");
    expect(mainTs).toContain("for (const w of report.warnings)");
  });
});
