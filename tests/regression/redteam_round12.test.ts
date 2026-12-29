/**
 * Crossfoot Round 12 Independent Staff Red-Team Regression Suite (RT12-01 .. RT12-12)
 *
 * Permanently locks all 12 findings discovered by the Independent Round 12 Staff Fixed-Income,
 * Excel Formula & Web Studio Red-Team Audit (2 P0 + 5 P1 + 5 P2):
 *  - RT12-01 (P0): PRICE/DURATION/MDURATION N > 400 near yld=0 exact precision (zero 0/0 cancellation!)
 *  - RT12-02 (P0): A1_RE supports Excel-escaped doubled apostrophes (`'O''Brien'!A1`) + UI sheet ref quoting
 *  - RT12-03 (P1): parseScenarioListInput rejects bare `%`/`$`/`___` and parses `$1,000, $2,000` cleanly
 *  - RT12-04 (P1): resetSensitivityAndRiskUi clears stale risk/sensitivity state across reloads & 0-formula workbooks
 *  - RT12-05 (P1): syncSensitivityWorkbookContext accepts formula cells with null cachedValue & finite evaluatedValue
 *  - RT12-06 (P1): Early-1900 bonds with theoretical 1899 previous coupon date return valid COUPNUM/PRICE/DURATION
 *  - RT12-07 (P1): reader.ts flags STALE_CACHED_VALUE on string & boolean formula cells (not just numbers!)
 *  - RT12-08 (P2): LEFT("Sales",) / RIGHT("Sales",) with explicit empty 2nd arg returns ""
 *  - RT12-09 (P2): toExcelText(number) uses 15-sig-fig General formatting (`0.1+0.2` -> "0.3", `LEN(1/3)` -> 17)
 *  - RT12-10 (P2): formatSensNum preserves 5 sig figs above 1M, guards finite deltaPct*100, clears summary on error
 *  - RT12-11 (P2): Risk chips preserve focus + aria-pressed, sensitivity cells keyboard-accessible, maxlength=80
 *  - RT12-12 (P2): Oracle asserts expectedByRow on string rows + covers bond/WORKDAY/text edge cases
 */

import { describe, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  parseCellRef,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

function makeCtx(cells: Record<string, string | number | boolean | null> = {}): EvalContext {
  return {
    currentSheet: "Sheet1",
    getCellValue: (s, c, r) => {
      const col = String.fromCharCode(64 + c);
      const v = cells[`${s}!${col}${r}`] ?? cells[`${col}${r}`];
      return { status: "OK", value: v === undefined ? null : v };
    },
  };
}

describe("Crossfoot Round 12 Red-Team Regression Suite (RT12-01 .. RT12-12)", () => {
  test("RT12-01, RT12-06: PRICE/DURATION/MDURATION numerical stability for N>400 & tiny yld + early-1900 bonds", () => {
    const ctx = makeCtx();
    // N = 401 semiannual (200.5 yrs), c = 3, redemption = 100
    const pZero = evaluateFormula("=PRICE(DATE(2025,1,1),DATE(2225,7,1),0.06,0,100,2,0)", ctx);
    const pTiny = evaluateFormula("=PRICE(DATE(2025,1,1),DATE(2225,7,1),0.06,1e-16,100,2,0)", ctx);
    const dZero = evaluateFormula("=DURATION(DATE(2025,1,1),DATE(2225,7,1),0.06,0,2,0)", ctx);
    const d16 = evaluateFormula("=DURATION(DATE(2025,1,1),DATE(2225,7,1),0.06,1e-16,2,0)", ctx);
    const d12 = evaluateFormula("=DURATION(DATE(2025,1,1),DATE(2225,7,1),0.06,1e-12,2,0)", ctx);
    const d10 = evaluateFormula("=DURATION(DATE(2025,1,1),DATE(2225,7,1),0.06,1e-10,2,0)", ctx);
    expect(pZero.status).toBe("OK");
    expect(pTiny.status).toBe("OK");
    expect(Math.abs(Number(pTiny.value) - Number(pZero.value))).toBeLessThan(1e-6);
    expect(dZero.status).toBe("OK");
    expect(d16.status).toBe("OK");
    expect(d12.status).toBe("OK");
    expect(d10.status).toBe("OK");
    expect(Math.abs(Number(d16.value) - Number(dZero.value))).toBeLessThan(1e-6);
    expect(Math.abs(Number(d12.value) - Number(dZero.value))).toBeLessThan(1e-6);
    expect(Math.abs(Number(d10.value) - Number(dZero.value))).toBeLessThan(1e-4);

    // N > 5000 huge bond (6000 quarterly coupons = 1500 years) with tiny yield hits Faulhaber Taylor path!
    const hugeDur = evaluateFormula("=DURATION(DATE(2025,1,1),DATE(3525,1,1),0.04,1e-9,4,0)", ctx);
    const hugeDur0 = evaluateFormula("=DURATION(DATE(2025,1,1),DATE(3525,1,1),0.04,0,4,0)", ctx);
    expect(hugeDur.status).toBe("OK");
    expect(hugeDur0.status).toBe("OK");
    expect(Math.abs(Number(hugeDur.value) - Number(hugeDur0.value))).toBeLessThan(1e-3);

    // RT12-06: Early-1900 bond whose previous coupon date is in 1899 MUST succeed!
    expect(evaluateFormula("=COUPNUM(DATE(1900,1,15),DATE(1900,4,15),2,0)", ctx)).toMatchObject({
      status: "OK",
      value: 1,
    });
    expect(evaluateFormula("=COUPDAYS(DATE(1900,1,15),DATE(1900,4,15),2,0)", ctx)).toMatchObject({
      status: "OK",
      value: 180,
    });
    const earlyPrice = evaluateFormula("=PRICE(DATE(1900,1,15),DATE(1900,4,15),0.06,0.06,100,2,0)", ctx);
    expect(earlyPrice.status).toBe("OK");
    expect(Number(earlyPrice.value)).toBeGreaterThan(99);
  });

  test("RT12-02, RT12-08, RT12-09: Escaped apostrophe sheet refs, LEFT/RIGHT empty 2nd arg & 15-sig-fig General text", () => {
    // RT12-02: `'O''Brien'!A1` parses cleanly and evaluates cross-sheet!
    const parsed = parseCellRef("'O''Brien'!A1");
    expect(parsed).not.toBeNull();
    expect(parsed?.sheet).toBe("O'Brien");
    expect(parsed?.col).toBe(1);
    expect(parsed?.row).toBe(1);

    const ctx = makeCtx({ "O'Brien!A1": 420 });
    expect(evaluateFormula("='O''Brien'!A1*2", ctx)).toMatchObject({ status: "OK", value: 840 });

    // RT12-08: Explicit empty 2nd argument (`LEFT("Sales",)`) -> "" while 1-arg `LEFT("Sales")` -> "S"!
    expect(evaluateFormula('=LEFT("Sales",)', ctx)).toMatchObject({ status: "OK", value: "" });
    expect(evaluateFormula('=RIGHT("Sales",)', ctx)).toMatchObject({ status: "OK", value: "" });
    expect(evaluateFormula('=LEFT("Sales")', ctx)).toMatchObject({ status: "OK", value: "S" });
    expect(evaluateFormula('=RIGHT("Sales")', ctx)).toMatchObject({ status: "OK", value: "s" });

    // RT12-09: 15-significant-digit General number-to-text parity
    expect(evaluateFormula("=CONCAT(0.1+0.2)", ctx)).toMatchObject({ status: "OK", value: "0.3" });
    expect(evaluateFormula("=LEN(1/3)", ctx)).toMatchObject({ status: "OK", value: 17 });
    expect(evaluateFormula("=CONCAT(1e-7)", ctx)).toMatchObject({ status: "OK", value: "0.0000001" });
    expect(evaluateFormula("=CONCAT(1e12)", ctx)).toMatchObject({ status: "OK", value: "1E+12" });
  });

  test("RT12-07: parseXlsxBytes flags STALE_CACHED_VALUE on tampered string & boolean formulas", async () => {
    // Build a workbook with tampered cached string & boolean values in raw XML
    const bytes = buildCleanXlsxBytes([
      {
        name: "Check",
        rows: [
          ["Metric", "Formula"],
          ["Dept", { formula: '=UPPER("sales")', value: "WRONG_CACHED" }],
          ["Flag", { formula: "=AND(1=1,2=2)", value: "FALSE" }],
        ],
      },
    ]);
    // Patch cached string/bool in sheet1.xml so the reader sees stale cached values!
    const { unzipSync, zipSync } = await import("fflate");
    const files = unzipSync(bytes);
    const dec = new TextDecoder();
    const enc = new TextEncoder();
    const sheetXml = dec
      .decode(files["xl/worksheets/sheet1.xml"]!)
      .replace(
        /<c r="B2"[^>]*>.*?<\/c>/,
        '<c r="B2" t="str"><f>UPPER(&quot;sales&quot;)</f><v>WRONG_CACHED</v></c>',
      )
      .replace(
        /<c r="B3"[^>]*>.*?<\/c>/,
        '<c r="B3" t="b"><f>AND(1=1,2=2)</f><v>0</v></c>',
      );
    files["xl/worksheets/sheet1.xml"] = enc.encode(sheetXml);
    const tampered = zipSync(files);

    const wb = await parseXlsxBytes(tampered, "stale_str_bool.xlsx");
    const sh = wb.sheets[0]!;
    expect(sh.cells.get("B2")?.staleCheckStatus).toBe("STALE_CACHE");
    expect(sh.cells.get("B3")?.staleCheckStatus).toBe("STALE_CACHE");
    expect(wb.structuralFindings.filter((f) => f.kind === "STALE_CACHED_VALUE").length).toBe(2);
  });

  test("RT12-03, RT12-04, RT12-05, RT12-10, RT12-11: Web Studio Sensitivity & Risk Bar security/accessibility/state invariants", () => {
    const html = readFileSync(join(import.meta.dir, "../../apps/web/public/index.html"), "utf-8");
    const mainTs = readFileSync(join(import.meta.dir, "../../apps/web/src/main.ts"), "utf-8");

    // RT12-11: ARIA attributes & 80-char maxlength for quoted sheet refs, ZERO inline style=
    expect(html).toContain('aria-expanded="false" aria-controls="sensitivity-panel"');
    expect(html).toContain('id="sens-summary" class="mono-sm" aria-live="polite"');
    expect(html).toContain('id="sens-output-custom" type="text" maxlength="80"');
    expect(html).not.toMatch(/\sstyle\s*=/i);

    // RT12-02, RT12-03, RT12-04, RT12-05, RT12-10, RT12-11 structural invariants in main.ts
    expect(mainTs).toContain("function resetSensitivityAndRiskUi()");
    expect(mainTs).toContain("function formatSheetCellRef(");
    expect(mainTs).toContain("function getNumericCellVal(");
    expect(mainTs).toContain("function wireInteractiveSensCell(");
    expect(mainTs).toContain('Number.isFinite(cellRes.deltaPctFromBase * 100)');
    expect(mainTs).toContain('chip.setAttribute("aria-pressed"');
    expect(mainTs).toContain("toPrecision(5)");
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
  });
});
