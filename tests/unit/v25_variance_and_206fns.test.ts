/**
 * Crossfoot v2.5.0 Unit Test Suite — Multi-Period Financial Variance Bridge, CLI `crossfoot variance`,
 * 206 Institutional Excel Functions (GAMMALN*, GAMMA.DIST, CHISQ.DIST*, BINOM.DIST, POISSON.DIST,
 * EXPON.DIST, WEIBULL.DIST, CONFIDENCE.NORM, Z.TEST, PEARSON, PI, DEGREES, RADIANS, SIN/COS/TAN,
 * ASIN/ACOS/ATAN/ATAN2, SQRTPI, MULTINOMIAL, SERIESSUM, WEEKNUM, ISOWEEKNUM, WORKDAY.INTL,
 * NETWORKDAYS.INTL, ISODD/ISEVEN) & Web Studio v2.5.0 SVG/CSP Invariants.
 */

import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  buildVarianceBridgeMarkdown,
  computePeriodVarianceBridge,
  DECIMAL_SCALE,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportVarianceBridgeXlsx,
  parseXlsxBytes,
  prefixOoxmlFutureFunctions,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

function makeCtx(cells: Record<string, string | number | boolean | null> = {}): EvalContext {
  return {
    currentSheet: "Sheet1",
    getCellValue: (_s, c, r) => {
      const col = String.fromCharCode(64 + c);
      const v = cells[`${col}${r}`];
      return { status: "OK", value: v === undefined ? null : v };
    },
  };
}

describe("Crossfoot v2.5.0 — Multi-Period Variance Bridge, CLI `variance` & 206 Institutional Excel Functions", () => {
  test("Multi-Period Financial Variance Bridge: exact BigInt deltas, cost polarity, % bps, Excel export & CLI `variance`", async () => {
    const wbBytes = buildCleanXlsxBytes([
      {
        name: "PnL",
        rows: [
          ["Line Item", "Q3 2025", "Q4 2025"],
          ["Total Revenue", 40_000_000, 48_000_000],
          ["Cost of Revenue", 10_000_000, 12_500_000],
          ["Operating Expenses", 22_000_000, 20_000_000],
          ["Net Income", 8_000_000, 15_500_000],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(wbBytes, "Meridian_MultiPeriod.xlsx");
    const bridge = computePeriodVarianceBridge({ xlsxModel: wb });

    expect(bridge.availablePeriods).toEqual(["Q3 2025", "Q4 2025"]);
    expect(bridge.priorPeriod).toBe("Q3 2025");
    expect(bridge.currentPeriod).toBe("Q4 2025");
    expect(bridge.items.length).toBe(4);

    const rev = bridge.items.find((i) => i.label === "Total Revenue")!;
    expect(rev.deltaMicro).toBe(8_000_000n * DECIMAL_SCALE);
    expect(rev.direction).toBe("FAVORABLE");
    expect(rev.deltaPct).toBeCloseTo(0.2, 6);

    // Cost increase is UNFAVORABLE; OpEx decrease is FAVORABLE!
    const cogs = bridge.items.find((i) => i.label === "Cost of Revenue")!;
    expect(cogs.isCostOrLiability).toBe(true);
    expect(cogs.direction).toBe("UNFAVORABLE");

    const opex = bridge.items.find((i) => i.label === "Operating Expenses")!;
    expect(opex.isCostOrLiability).toBe(true);
    expect(opex.direction).toBe("FAVORABLE");
    expect(opex.deltaMicro).toBe(-2_000_000n * DECIMAL_SCALE);

    // Export Variance .xlsx (with live =COUNTIF formulas!) & Markdown memo
    const outXlsxBytes = exportVarianceBridgeXlsx(bridge, { clientName: "Meridian Cloud" });
    const parsedOut = await parseXlsxBytes(outXlsxBytes, "variance.xlsx");
    expect(parsedOut.sheets[0]!.name).toBe("_Crossfoot_Variance");
    expect(parsedOut.sheets[0]!.cells.get("B2")!.evaluatedValue).toBe(3); // 3 favorable
    expect(parsedOut.sheets[0]!.cells.get("D2")!.evaluatedValue).toBe(1); // 1 unfavorable

    const md = buildVarianceBridgeMarkdown(bridge, { clientName: "Meridian Cloud" });
    expect(md).toContain("Q3 2025 → Q4 2025");
    expect(md).toContain("UNFAVORABLE");

    // CLI `crossfoot variance` end-to-end
    const dir = mkdtempSync(join(tmpdir(), "cf-var-cli-"));
    try {
      const inPath = join(dir, "multi.xlsx");
      const outXlsx = join(dir, "var_out.xlsx");
      const outMemo = join(dir, "var_out.md");
      writeFileSync(inPath, wbBytes);
      const code = await runCli([
        "variance",
        inPath,
        "--prior-period",
        "Q3 2025",
        "--current-period",
        "Q4 2025",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
      ]);
      expect(code).toBe(0);
      expect(readFileSync(outMemo, "utf-8")).toContain("Total Revenue");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("30 new v2.5.0 Excel functions: distributions, trig, series, international workdays & _xlfn. prefixes", () => {
    const ctx = makeCtx({ A1: 1, A2: 2, A3: 3, A4: 4, B1: 2, B2: 4, B3: 6, B4: 8 });

    // Future function _xlfn. prefixes (RT15-12: WORKDAY.INTL is native unprefixed per [MS-XLSX] 2.2.2!)
    expect(
      prefixOoxmlFutureFunctions("BINOM.DIST(3,10,0.5,TRUE)+ISOWEEKNUM(DATE(2025,1,1))+WORKDAY.INTL(DATE(2025,1,1),5,7)"),
    ).toBe("_xlfn.BINOM.DIST(3,10,0.5,TRUE)+_xlfn.ISOWEEKNUM(DATE(2025,1,1))+WORKDAY.INTL(DATE(2025,1,1),5,7)");

    // Distributions & statistical hypothesis tests
    const gln = evaluateFormula("=GAMMALN(5)", ctx);
    expect(gln.status === "OK" && Math.abs(Number(gln.value) - Math.log(24))).toBeLessThan(1e-10);
    expect(evaluateFormula("=GAMMALN(0)", ctx)).toMatchObject({ status: "ERROR", errorCode: "#NUM!" });

    const gdist = evaluateFormula("=GAMMA.DIST(4,2,2,TRUE)", ctx);
    expect(gdist.status === "OK" && Math.abs(Number(gdist.value) - (1 - 3 * Math.exp(-2)))).toBeLessThan(1e-10);

    const chiL = evaluateFormula("=CHISQ.DIST(4,2,TRUE)", ctx);
    const chiR = evaluateFormula("=CHISQ.DIST.RT(4,2)", ctx);
    expect(chiL.status === "OK" && chiR.status === "OK").toBe(true);
    expect(Math.abs(Number(chiL.value) + Number(chiR.value) - 1)).toBeLessThan(1e-12);

    const binom = evaluateFormula("=BINOM.DIST(3,10,0.5,FALSE)", ctx);
    expect(binom.status === "OK" && Math.abs(Number(binom.value) - 120 / 1024)).toBeLessThan(1e-12);
    const binomCdf = evaluateFormula("=BINOM.DIST(10,10,0.5,TRUE)", ctx);
    expect(binomCdf.status === "OK" && Math.abs(Number(binomCdf.value) - 1)).toBeLessThan(1e-12);

    const pois = evaluateFormula("=POISSON.DIST(2,5,FALSE)", ctx);
    expect(pois.status === "OK" && Math.abs(Number(pois.value) - (Math.exp(-5) * 25) / 2)).toBeLessThan(1e-12);

    const expD = evaluateFormula("=EXPON.DIST(2,0.5,TRUE)", ctx);
    expect(expD.status === "OK" && Math.abs(Number(expD.value) - (1 - Math.exp(-1)))).toBeLessThan(1e-12);

    const weib = evaluateFormula("=WEIBULL.DIST(2,2,2,TRUE)", ctx);
    expect(weib.status === "OK" && Math.abs(Number(weib.value) - (1 - Math.exp(-1)))).toBeLessThan(1e-12);

    const conf = evaluateFormula("=CONFIDENCE.NORM(0.05,2.5,100)", ctx);
    expect(conf.status === "OK" && Math.abs(Number(conf.value) - (1.959963984540054 * 2.5) / 10)).toBeLessThan(1e-10);

    const zt = evaluateFormula("=Z.TEST(A1:A4,2.5,1)", ctx);
    expect(zt.status === "OK" && Math.abs(Number(zt.value) - 0.5)).toBeLessThan(1e-12);

    const pear = evaluateFormula("=PEARSON(A1:A4,B1:B4)", ctx);
    expect(pear.status === "OK" && Math.abs(Number(pear.value) - 1)).toBeLessThan(1e-12);

    // Trig, series, multinomial, parity
    expect(evaluateFormula("=ATAN2(0,0)", ctx)).toMatchObject({ status: "ERROR", errorCode: "#DIV/0!" });
    const a2 = evaluateFormula("=ATAN2(0,1)", ctx);
    expect(a2.status === "OK" && Math.abs(Number(a2.value) - Math.PI / 2)).toBeLessThan(1e-12);
    expect(evaluateFormula("=MULTINOMIAL(2,3,4)", ctx)).toMatchObject({ status: "OK", value: 1260 });
    expect(evaluateFormula("=SERIESSUM(2,0,1,A1:A3)", ctx)).toMatchObject({ status: "OK", value: 1 + 4 + 12 }); // 1*1 + 2*2 + 3*4 = 17
    expect(evaluateFormula("=ISODD(7)", ctx)).toMatchObject({ status: "OK", value: true });
    expect(evaluateFormula("=ISEVEN(7)", ctx)).toMatchObject({ status: "OK", value: false });

    // International workdays & ISO week numbers
    expect(evaluateFormula("=ISOWEEKNUM(DATE(2026,1,1))", ctx)).toMatchObject({ status: "OK", value: 1 });
    expect(evaluateFormula('=WORKDAY.INTL(DATE(2025,1,1),5,"0000110")', ctx)).toMatchObject({
      status: "OK",
      value: 45665,
    });
    expect(evaluateFormula('=WORKDAY.INTL(DATE(2025,1,1),5,"1111111")', ctx)).toMatchObject({
      status: "ERROR",
      errorCode: "#VALUE!",
    });
    expect(evaluateFormula("=NETWORKDAYS.INTL(DATE(2025,1,1),DATE(2025,1,14),7)", ctx)).toMatchObject({
      status: "OK",
      value: 10,
    });
  });

  test("Web Studio v2.5.0 DOM & Strict CSP Invariants (#variance-panel, #variance-svg, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(import.meta.dir, "../../apps/web/public/index.html"), "utf-8");
    const mainTs = readFileSync(join(import.meta.dir, "../../apps/web/src/main.ts"), "utf-8");

    expect(html).toContain("Crossfoot v");
    expect(html).toContain('id="open-variance-btn"');
    expect(html).toContain('id="variance-panel"');
    expect(html).toContain('id="variance-svg"');
    expect(html).toContain('id="variance-tbody"');
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
  });
});
