/**
 * Crossfoot v2.1.0 Test Suite — 1-Way & 2-Way Excel Model What-If Sensitivity Stress-Test Engine,
 * CLI `crossfoot sensitivity`, Browser iXBRL Viewer & 126 Institutional Excel Functions.
 */

import { describe, expect, test } from "bun:test";
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  buildCleanXlsxBytes,
  exportSensitivityXlsx,
  parseSensitivityTargetRef,
  parseXlsxBytes,
  prefixOoxmlFutureFunctions,
  runModelSensitivityTable,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v2.1.0 — What-If Sensitivity Engine, CLI `sensitivity` & 126 Excel Functions", () => {
  test("runModelSensitivityTable computes 1-way & 2-way DCF Enterprise Value grids, catches #DIV/0! breakpoints & exports .xlsx", async () => {
    const dcfBytes = buildCleanXlsxBytes([
      {
        name: "DCF",
        rows: [
          ["Assumption", "Value"],
          ["FCF_Terminal", 100],
          ["WACC", 0.1],
          ["Growth", 0.02],
          ["EnterpriseValue", { formula: "=B2*(1+B4)/(B3-B4)" }], // 100 * 1.02 / 0.08 = 1275
        ],
      },
    ]);
    const wb = await parseXlsxBytes(dcfBytes, "dcf.xlsx");

    // 2-way sensitivity: WACC (0.08, 0.10, 0.12) x Growth (0.02, 0.08) -> (0.08, 0.08) triggers #DIV/0!
    const res = runModelSensitivityTable(wb, {
      outputTarget: parseSensitivityTargetRef("DCF!B5", wb)!,
      rowInput: parseSensitivityTargetRef("DCF!B3", wb)!,
      rowValues: [0.08, 0.1, 0.12],
      colInput: parseSensitivityTargetRef("DCF!B4", wb)!,
      colValues: [0.02, 0.08],
    });

    expect(res.baseOutputValue).toBeCloseTo(1275, 6);
    expect(res.errorCount).toBe(1);
    // WACC=0.08, g=0.02 -> 102 / 0.06 = 1700
    expect(res.grid[0]![0]!.numericValue).toBeCloseTo(1700, 6);
    // WACC=0.08, g=0.08 -> #DIV/0!
    expect(res.grid[0]![1]!.status).toBe("ERROR");
    expect(res.grid[0]![1]!.errorCode).toBe("#DIV/0!");
    // WACC=0.10, g=0.02 -> 1275 (delta = 0)
    expect(res.grid[1]![0]!.numericValue).toBeCloseTo(1275, 6);
    expect(res.grid[1]![0]!.deltaFromBase).toBeCloseTo(0, 6);
    // Source workbook MUST remain unmutated
    expect(wb.sheets[0]!.cells.get("B3")!.cachedValue).toBe(0.1);

    // Exported Sensitivity .xlsx reloads cleanly!
    const outXlsx = exportSensitivityXlsx(res);
    const reloaded = await parseXlsxBytes(outXlsx, "sens.xlsx");
    expect(reloaded.sheets[0]!.name).toBe("_Crossfoot_Sensitivity");
  });

  test("CLI `crossfoot sensitivity` executes 2-way grid, writes --out-xlsx & exits 2 under --fail-on-red on #DIV/0!", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v21-sens-"));
    try {
      const dcfPath = join(dir, "dcf.xlsx");
      const outPath = join(dir, "sens_out.xlsx");
      writeFileSync(
        dcfPath,
        buildCleanXlsxBytes([
          {
            name: "DCF",
            rows: [
              ["Assumption", "Value"],
              ["FCF", 100],
              ["WACC", 0.1],
              ["Growth", 0.02],
              ["EV", { formula: "=B2*(1+B4)/(B3-B4)" }],
            ],
          },
        ]),
      );

      const origLog = console.log;
      const outBuf: string[] = [];
      console.log = (...a: unknown[]) => outBuf.push(a.map(String).join(" "));
      let code = -1;
      try {
        code = await runCli([
          "sensitivity",
          dcfPath,
          "--output",
          "DCF!B5",
          "--row-input",
          "DCF!B3",
          "--row-values",
          "0.08,0.10",
          "--col-input",
          "DCF!B4",
          "--col-values",
          "0.02,0.08",
          "--out-xlsx",
          outPath,
          "--json",
          "--fail-on-red",
        ]);
      } finally {
        console.log = origLog;
      }
      expect(code).toBe(2);
      expect(existsSync(outPath)).toBe(true);
      const parsed = JSON.parse(outBuf.join("\n"));
      expect(parsed.errorCount).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("126-function edge cases: MROUND sign error, EVEN/ODD negatives, FACT/COMBIN bounds, SWITCH case-insensitivity & _xlfn.XOR", async () => {
    expect(prefixOoxmlFutureFunctions("XOR(A1,B1)")).toBe("_xlfn.XOR(A1,B1)");
    const wbBytes = buildCleanXlsxBytes([
      {
        name: "F126",
        rows: [
          ["Case", "Formula"],
          ["MRoundSignErr", { formula: "=MROUND(10,-3)" }], // #NUM!
          ["MRoundNeg", { formula: "=MROUND(-10,-3)" }], // -9
          ["EvenNeg", { formula: "=EVEN(-3.2)" }], // -4
          ["OddNeg", { formula: "=ODD(-4.1)" }], // -5
          ["OddZero", { formula: "=ODD(0)" }], // 1
          ["FactOverflow", { formula: "=FACT(171)" }], // #NUM!
          ["CombinBadK", { formula: "=COMBIN(5,6)" }], // #NUM!
          ["SwitchCase", { formula: '=SWITCH("eng","ENG",42,0)' }], // 42
          ["SwitchNoMatch", { formula: '=SWITCH("x","a",1)' }], // #N/A
        ],
      },
    ]);
    const wb = await parseXlsxBytes(wbBytes, "f126.xlsx");
    const s = wb.sheets[0]!;
    expect(s.cells.get("B2")?.staleCheckStatus).toBe("EVAL_ERROR");
    expect(s.cells.get("B3")?.evaluatedValue).toBe(-9);
    expect(s.cells.get("B4")?.evaluatedValue).toBe(-4);
    expect(s.cells.get("B5")?.evaluatedValue).toBe(-5);
    expect(s.cells.get("B6")?.evaluatedValue).toBe(1);
    expect(s.cells.get("B7")?.staleCheckStatus).toBe("EVAL_ERROR");
    expect(s.cells.get("B8")?.staleCheckStatus).toBe("EVAL_ERROR");
    expect(s.cells.get("B9")?.evaluatedValue).toBe(42);
    expect(s.cells.get("B10")?.staleCheckStatus).toBe("EVAL_ERROR");
  });
});
