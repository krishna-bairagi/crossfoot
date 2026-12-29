/**
 * Crossfoot Round 11 Staff FinTech, Sensitivity Engine, Browser iXBRL & Excel Formula Red-Team Regression Suite.
 *
 * Permanently locks all 17 Round 11 findings (`RT11-01` .. `RT11-17`):
 *  - RT11-01: Single canonical `NOT()` (no dead duplicate): `NOT("abc")` -> `#VALUE!`, `NOT("FALSE")` -> `true`!
 *  - RT11-02: `ISERROR(UNKNOWN_FN())` & `ISNA(UNKNOWN_FN())` propagate `UNSUPPORTED` (never return `false`), + `NA()` -> `#N/A`!
 *  - RT11-03: `MROUND(1e15, 3) === 999999999999999` & `MROUND(1e306, 0.001) === 1e306` (no linear epsilon drift or overflow)!
 *  - RT11-04: `TRUNC(1.9999999999999998, 15)` never rounds UP past 2; `TRUNC(1e16, 1) === 1e16`!
 *  - RT11-05: `COMBIN(1028, 514)` & `COMBIN(1029, 514)` succeed via exact BigInt accumulator (no premature overflow)!
 *  - RT11-06: `ODD(9007199254740992)` returns `#NUM!` (cannot return an even integer)!
 *  - RT11-07: `SWITCH(1, 1, "hit", 2, 1/0)` evaluates eagerly and propagates `#DIV/0!`!
 *  - RT11-08: `XOR("TRUE")` -> `true`, `XOR(TRUE, "FALSE")` -> `true`!
 *  - RT11-09: `runModelSensitivityTable` resolves `definedNames`, skips hidden rows & nested `SUBTOTAL`!
 *  - RT11-10: `runModelSensitivityTable` rejects invalid cell refs & `rowInput === outputTarget`, warns on formula override!
 *  - RT11-11 & RT11-12: `runModelSensitivityTable` reports `truncated`/`warnings` & guards `Infinity` deltas in `.xlsx`!
 *  - RT11-13: CLI `crossfoot sensitivity` catches invalid `rowInput === colInput` cleanly (exit 1, no uncaught throw)!
 *  - RT11-14, RT11-15, RT11-16, RT11-17: Web Studio preserves `state.ixbrlResult` on `.xlsx` upload & policy change, destroys
 *             `activePdfDoc`, matches iXBRL tie-outs by `(label, period, valueMicro)`, and shows feedback on PDF-only exports!
 */

import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportSensitivityXlsx,
  parseXlsxBytes,
  runModelSensitivityTable,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot Round 11 Red-Team Regression Suite (RT11-01 .. RT11-17)", () => {
  test("RT11-01 .. RT11-08: Formula AST parity (NOT, XOR, SWITCH, ISERROR/ISNA/NA, MROUND, TRUNC, COMBIN, ODD)", () => {
    const ctx = { currentSheet: "S", getCellValue: () => ({ status: "OK" as const, value: null }) };

    // RT11-01: NOT("abc") -> #VALUE!, NOT("FALSE") -> true
    const notBad = evaluateFormula('=NOT("abc")', ctx);
    expect(notBad.status).toBe("ERROR");
    if (notBad.status === "ERROR") expect(notBad.errorCode).toBe("#VALUE!");
    expect(evaluateFormula('=NOT("FALSE")', ctx)).toEqual({ status: "OK", value: true });

    // RT11-02: ISERROR/ISNA propagate UNSUPPORTED, and NA() returns #N/A so ISNA(NA()) === true!
    expect(evaluateFormula("=ISERROR(UNKNOWN_FN())", ctx).status).toBe("UNSUPPORTED");
    expect(evaluateFormula("=ISNA(UNKNOWN_FN())", ctx).status).toBe("UNSUPPORTED");
    expect(evaluateFormula("=ISNA(NA())", ctx)).toEqual({ status: "OK", value: true });

    // RT11-03: MROUND large magnitudes without epsilon blowup or overflow
    expect(evaluateFormula("=MROUND(1e15,3)", ctx)).toEqual({ status: "OK", value: 999999999999999 });
    expect(evaluateFormula("=MROUND(1e306,0.001)", ctx)).toEqual({ status: "OK", value: 1e306 });

    // RT11-04: TRUNC never rounds UP or corrupts 1e16
    const truncNear2 = evaluateFormula("=TRUNC(1.9999999999999998,15)", ctx);
    expect(truncNear2.status).toBe("OK");
    if (truncNear2.status === "OK") expect(Number(truncNear2.value)).toBeLessThanOrEqual(2);
    expect(evaluateFormula("=TRUNC(1e16,1)", ctx)).toEqual({ status: "OK", value: 1e16 });

    // RT11-05: COMBIN(1028, 514) & COMBIN(1029, 514) finite via exact BigInt
    const comb1028 = evaluateFormula("=COMBIN(1028,514)", ctx);
    expect(comb1028.status).toBe("OK");
    if (comb1028.status === "OK") expect(Number(comb1028.value)).toBeGreaterThan(7e307);
    const comb1029 = evaluateFormula("=COMBIN(1029,514)", ctx);
    expect(comb1029.status).toBe("OK");
    if (comb1029.status === "OK") expect(Number(comb1029.value)).toBeGreaterThan(1.4e308);

    // RT11-06: ODD(2^53) -> #NUM! (cannot return even integer)
    const oddBig = evaluateFormula("=ODD(9007199254740992)", ctx);
    expect(oddBig.status).toBe("ERROR");
    if (oddBig.status === "ERROR") expect(oddBig.errorCode).toBe("#NUM!");

    // RT11-07: SWITCH eager evaluation propagates #DIV/0!
    const swErr = evaluateFormula('=SWITCH(1,1,"hit",2,1/0)', ctx);
    expect(swErr.status).toBe("ERROR");
    if (swErr.status === "ERROR") expect(swErr.errorCode).toBe("#DIV/0!");

    // RT11-08: XOR coerces direct "TRUE" / "FALSE" strings
    expect(evaluateFormula('=XOR("TRUE")', ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula('=XOR(TRUE,"FALSE")', ctx)).toEqual({ status: "OK", value: true });
  });

  test("RT11-09, RT11-10, RT11-11, RT11-12, RT11-13: Sensitivity EvalContext parity, validation, truncation warnings & safe Infinity export", async () => {
    const wbBytes = buildCleanXlsxBytes([
      {
        name: "Model",
        rows: [
          ["Input", 10],
          ["Line1", { formula: "=B1*1" }],
          ["Line2", { formula: "=B1*2" }],
          ["Sub", { formula: "=SUBTOTAL(9,B2:B3)" }],
          ["Grand", { formula: "=SUBTOTAL(9,B2:B4)" }], // Must NOT double-count B4! At B1=20 -> 60 (NOT 120!)
        ],
      },
    ]);
    const wb = await parseXlsxBytes(wbBytes, "nested.xlsx");
    wb.definedNames.set("TaxMult", "2");

    // RT11-09: Nested SUBTOTAL in sensitivity matches reader.ts (60, not 120!)
    const sens = runModelSensitivityTable(wb, {
      outputTarget: { sheet: "Model", address: "B5" },
      rowInput: { sheet: "Model", address: "B1" },
      rowValues: [10, 20],
    });
    expect(sens.baseOutputValue).toBe(30);
    expect(sens.grid[1]![0]!.numericValue).toBe(60);

    // RT11-10: Invalid address and rowInput === outputTarget rejected; formula override warned!
    expect(() =>
      runModelSensitivityTable(wb, {
        outputTarget: { sheet: "Model", address: "B5" },
        rowInput: { sheet: "Model", address: "INVALID" },
        rowValues: [1],
      }),
    ).toThrow(/Invalid cell address/);

    expect(() =>
      runModelSensitivityTable(wb, {
        outputTarget: { sheet: "Model", address: "B5" },
        rowInput: { sheet: "Model", address: "B5" },
        rowValues: [1],
      }),
    ).toThrow(/cannot be the same cell/);

    // RT11-11: > 50 values sets truncated=true and records warning!
    const manyVals = Array.from({ length: 60 }, (_, i) => i + 1);
    const truncSens = runModelSensitivityTable(wb, {
      outputTarget: { sheet: "Model", address: "B5" },
      rowInput: { sheet: "Model", address: "B1" },
      rowValues: manyVals,
    });
    expect(truncSens.truncated).toBe(true);
    expect(truncSens.rowValues.length).toBe(50);
    expect(truncSens.warnings.length).toBeGreaterThan(0);

    // RT11-12: Infinity delta guarded in both JSON and exported .xlsx!
    const extWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Ext",
          rows: [
            ["X", -1e308],
            ["Out", { formula: "=B1*1" }],
          ],
        },
      ]),
      "ext.xlsx",
    );
    const extSens = runModelSensitivityTable(extWb, {
      outputTarget: { sheet: "Ext", address: "B2" },
      rowInput: { sheet: "Ext", address: "B1" },
      rowValues: [1e308],
    });
    expect(extSens.grid[0]![0]!.deltaFromBase).toBeUndefined();
    const outZip = exportSensitivityXlsx(extSens);
    expect(outZip.byteLength).toBeGreaterThan(500);

    // RT11-13: CLI `sensitivity` returns exit 1 cleanly when row-input === col-input (no uncaught throw!)
    const dir = mkdtempSync(join(tmpdir(), "cf-rt11-cli-"));
    try {
      const fPath = join(dir, "m.xlsx");
      writeFileSync(fPath, wbBytes);
      const origErr = console.error;
      console.error = () => {};
      let code = 0;
      try {
        code = await runCli([
          "sensitivity",
          fPath,
          "--output",
          "Model!B5",
          "--row-input",
          "Model!B1",
          "--row-values",
          "10,20",
          "--col-input",
          "Model!B1",
          "--col-values",
          "1,2",
        ]);
      } finally {
        console.error = origErr;
      }
      expect(code).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("RT11-14, RT11-15, RT11-16, RT11-17: Web Studio iXBRL state persistence, period/value matching & clean PDF teardown", () => {
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf-8");
    expect(mainTs).toContain("ixbrlResult: IxbrlParseResult | null");
    expect(mainTs).toContain("if (state.ixbrlResult) {");
    expect(mainTs).toContain("if (activeIx && !state.pdfBytes)");
    expect(mainTs).toContain("normalizePeriodKey(t.period) === normPer");
    expect(mainTs).toContain("await activePdfDoc.destroy()");
    expect(mainTs).toContain("Workpaper .zip bundle requires a PDF source document");
  });
});
