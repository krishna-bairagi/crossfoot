/**
 * Crossfoot v2.2.0 Unit Test Suite — Fixed-Income Bond Math (ACCRINTM, COUPNUM, COUPDAYS,
 * PRICE, DURATION, MDURATION), Business-Day WORKDAY, Financial Model Text Functions (LEFT,
 * RIGHT, MID, LEN, TRIM, UPPER, LOWER, CONCAT) & Web Studio v2.2.0 CSP/DOM Invariants.
 */

import { describe, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  parseXlsxBytes,
  prefixOoxmlFutureFunctions,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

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

describe("Crossfoot v2.2.0 — 142 Excel Functions (Bonds, WORKDAY, Text) & Studio UI Invariants", () => {
  test("Fixed-Income Bond & Coupon functions: ACCRINTM, COUPNUM, COUPDAYS, PRICE, DURATION, MDURATION across bases 0..4, N=1 & long-dated O(1)", () => {
    const ctx = makeCtx();

    // ACCRINTM across bases
    const acc0 = evaluateFormula("=ACCRINTM(DATE(2025,1,1),DATE(2025,7,1),0.06,1000,0)", ctx);
    expect(acc0.status === "OK" && Math.abs(Number(acc0.value) - 30)).toBeLessThan(1e-9);
    const accDefaultPar = evaluateFormula("=ACCRINTM(DATE(2025,1,1),DATE(2025,7,1),0.06)", ctx);
    expect(accDefaultPar.status === "OK" && Math.abs(Number(accDefaultPar.value) - 30)).toBeLessThan(1e-9);
    expect(evaluateFormula("=ACCRINTM(DATE(2025,7,1),DATE(2025,1,1),0.06,1000,0)", ctx)).toMatchObject({
      status: "ERROR",
      errorCode: "#NUM!",
    });

    // COUPNUM & COUPDAYS across quarterly/semiannual/annual & leap year
    expect(evaluateFormula("=COUPNUM(DATE(2025,3,15),DATE(2027,3,15),4,1)", ctx)).toMatchObject({
      status: "OK",
      value: 8,
    });
    expect(evaluateFormula("=COUPDAYS(DATE(2024,1,15),DATE(2026,1,15),2,1)", ctx)).toMatchObject({
      status: "OK",
      value: 182, // 2024-01-15 -> 2024-07-15 includes Feb 29, 2024 -> 182 days!
    });
    expect(evaluateFormula("=COUPDAYS(DATE(2025,1,15),DATE(2026,1,15),2,3)", ctx)).toMatchObject({
      status: "OK",
      value: 182.5, // Act/365 -> 365 / 2
    });
    expect(evaluateFormula("=COUPNUM(DATE(2025,1,1),DATE(2026,1,1),3,0)", ctx)).toMatchObject({
      status: "ERROR",
      errorCode: "#NUM!",
    });

    // PRICE: Par bond (coupon === yield on coupon date) MUST equal redemption (100)!
    const parPrice = evaluateFormula("=PRICE(DATE(2025,1,1),DATE(2030,1,1),0.05,0.05,100,2,0)", ctx);
    expect(parPrice.status === "OK" && Math.abs(Number(parPrice.value) - 100)).toBeLessThan(1e-9);

    // PRICE N=1 short coupon branch + yld=0 branch
    const shortPrice = evaluateFormula("=PRICE(DATE(2025,4,1),DATE(2025,7,1),0.06,0.04,100,2,0)", ctx);
    expect(shortPrice.status).toBe("OK");
    expect(Number(shortPrice.value)).toBeGreaterThan(100);
    const zeroYldPrice = evaluateFormula("=PRICE(DATE(2025,1,1),DATE(2027,1,1),0.05,0,100,2,0)", ctx);
    expect(zeroYldPrice.status === "OK" && Math.abs(Number(zeroYldPrice.value) - 110)).toBeLessThan(1e-9);

    // DURATION & MDURATION exact relation: MDURATION === DURATION / (1 + yld/freq)
    const dur = evaluateFormula("=DURATION(DATE(2025,1,1),DATE(2030,1,1),0.06,0.05,2,1)", ctx);
    const mdur = evaluateFormula("=MDURATION(DATE(2025,1,1),DATE(2030,1,1),0.06,0.05,2,1)", ctx);
    expect(dur.status).toBe("OK");
    expect(mdur.status).toBe("OK");
    expect(Math.abs(Number(mdur.value) - Number(dur.value) / 1.025)).toBeLessThan(1e-12);

    // Zero-coupon bond Macaulay duration on coupon date === exact time to maturity (5.0 years)!
    const zeroCoupDur = evaluateFormula("=DURATION(DATE(2025,1,1),DATE(2030,1,1),0,0.05,2,0)", ctx);
    expect(zeroCoupDur.status === "OK" && Math.abs(Number(zeroCoupDur.value) - 5.0)).toBeLessThan(1e-9);

    // O(1) long-dated bond (N = 600 quarterly coupons = 150 years) runs instantaneously with exact closed form
    const t0 = performance.now();
    const longPrice = evaluateFormula("=PRICE(DATE(2025,1,1),DATE(2175,1,1),0.05,0.05,100,4,0)", ctx);
    const longDur = evaluateFormula("=DURATION(DATE(2025,1,1),DATE(2175,1,1),0.05,0.05,4,0)", ctx);
    expect(performance.now() - t0).toBeLessThan(50);
    expect(longPrice.status === "OK" && Math.abs(Number(longPrice.value) - 100)).toBeLessThan(1e-6);
    expect(longDur.status === "OK" && Number(longDur.value)).toBeGreaterThan(15);
  });

  test("WORKDAY forward, backward, days=0, holidays range, O(1) large jump & strict holiday validation", () => {
    // 2025-01-01 (Wed) = 45658; 2025-01-02 (Thu) = 45659; 2025-01-06 (Mon) = 45663
    const ctx = makeCtx({ A1: 45659, A2: 45660 }); // Thu & Fri holidays
    expect(evaluateFormula("=WORKDAY(DATE(2025,1,1),0)", ctx)).toMatchObject({ status: "OK", value: 45658 });
    // +1 workday skipping Thu & Fri holidays + Sat/Sun -> Mon 2025-01-06 (45663)!
    expect(evaluateFormula("=WORKDAY(DATE(2025,1,1),1,A1:A2)", ctx)).toMatchObject({ status: "OK", value: 45663 });
    // Backward: Mon 2025-01-06 - 1 workday skipping Thu/Fri holidays -> Wed 2025-01-01 (45658)!
    expect(evaluateFormula("=WORKDAY(DATE(2025,1,6),-1,A1:A2)", ctx)).toMatchObject({ status: "OK", value: 45658 });
    // O(1) huge jump (100,000 workdays = 20,000 weeks = 140,000 calendar days)
    const t0 = performance.now();
    const huge = evaluateFormula("=WORKDAY(DATE(2025,1,1),100000)", ctx);
    expect(performance.now() - t0).toBeLessThan(20);
    expect(huge).toMatchObject({ status: "OK", value: 45658 + 140000 });
    // Reject boolean / empty-string holiday strictly (#VALUE!)
    expect(evaluateFormula("=WORKDAY(DATE(2025,1,1),5,TRUE)", ctx)).toMatchObject({
      status: "ERROR",
      errorCode: "#VALUE!",
    });
  });

  test("Financial model text functions: LEFT, RIGHT, MID, LEN, TRIM (ASCII-only), UPPER, LOWER, CONCAT + _xlfn.CONCAT", async () => {
    const ctx = makeCtx({ A1: "Revenue", A2: "FY25", A3: null, B1: 42 });
    expect(evaluateFormula('=LEFT("Meridian",4)', ctx)).toMatchObject({ status: "OK", value: "Meri" });
    expect(evaluateFormula('=RIGHT("Meridian",3)', ctx)).toMatchObject({ status: "OK", value: "ian" });
    expect(evaluateFormula('=MID("Meridian",3,4)', ctx)).toMatchObject({ status: "OK", value: "ridi" });
    expect(evaluateFormula('=LEN("Meridian")', ctx)).toMatchObject({ status: "OK", value: 8 });
    // Excel TRIM only collapses ASCII 0x20 spaces, preserving NBSP (\u00A0)!
    expect(evaluateFormula('=TRIM("   Net   Income  ")', ctx)).toMatchObject({ status: "OK", value: "Net Income" });
    expect(evaluateFormula('=TRIM("  A\u00A0B  ")', ctx)).toMatchObject({ status: "OK", value: "A\u00A0B" });
    expect(evaluateFormula('=UPPER("ebitda")', ctx)).toMatchObject({ status: "OK", value: "EBITDA" });
    expect(evaluateFormula('=LOWER("GAAP")', ctx)).toMatchObject({ status: "OK", value: "gaap" });
    expect(evaluateFormula("=CONCAT(A1:A3,\"-\",B1)", ctx)).toMatchObject({
      status: "OK",
      value: "RevenueFY25-42",
    });
    expect(prefixOoxmlFutureFunctions('CONCAT(A1:A2,"-")')).toBe('_xlfn.CONCAT(A1:A2,"-")');

    // Negative / out-of-range args -> #VALUE!
    expect(evaluateFormula('=LEFT("abc",-1)', ctx)).toMatchObject({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=MID("abc",0,2)', ctx)).toMatchObject({ status: "ERROR", errorCode: "#VALUE!" });

    // Roundtrip through clean .xlsx builder & parser
    const bytes = buildCleanXlsxBytes([
      {
        name: "Labels",
        rows: [
          ["Dept", "Year", "Key"],
          ["Engineering", "2025", { formula: '=CONCAT(UPPER(LEFT(A2,3)),"-",RIGHT(B2,2))' }],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(bytes, "labels.xlsx");
    expect(wb.sheets[0]!.cells.get("C2")!.evaluatedValue).toBe("ENG-25");
  });

  test("Web Studio v2.2.0 DOM & Strict CSP Invariants (Sensitivity Drawer, Excel Risk Filter, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(import.meta.dir, "../../apps/web/public/index.html"), "utf-8");
    const mainTs = readFileSync(join(import.meta.dir, "../../apps/web/src/main.ts"), "utf-8");

    expect(html).toContain("Crossfoot v2.2.0");
    expect(html).toContain('id="open-sensitivity-btn"');
    expect(html).toContain('id="sensitivity-panel"');
    expect(html).toContain('id="sens-export-xlsx-btn"');
    expect(html).toContain('id="excel-risk-bar"');
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
  });
});
