/**
 * Crossfoot v2.1.0 — Excel Model 1-Way & 2-Way What-If Sensitivity Stress-Test Engine!
 *
 * Perturbs 1 or 2 assumption cells in any `.xlsx` financial model across arbitrary grids
 * (e.g. WACC × Terminal Growth, Revenue Growth × Gross Margin) using our 125-function MIT-safe
 * AST evaluator WITHOUT mutating the source workbook, detects `#DIV/0!`/`#NUM!`/`#REF!`
 * stress breakpoints, and exports a clean Sensitivity Matrix `.xlsx`!
 */

import type { XlsxWorkbookModel } from "@crossfoot/core";
import { evaluateFormula, formatCellAddress, parseCellRef, type EvalContext, type EvalResult } from "./formula.ts";
import { buildCleanXlsxBytes, type SimpleCellInput } from "./exporter.ts";

export interface CellTarget {
  sheet: string;
  address: string;
}

export interface SensitivityCellOutcome {
  rowInputValue: number;
  colInputValue?: number;
  status: "OK" | "ERROR" | "UNSUPPORTED";
  numericValue?: number;
  errorCode?: string;
  deltaFromBase?: number;
  deltaPctFromBase?: number;
}

export interface ModelSensitivityResult {
  fileName: string;
  outputTarget: CellTarget;
  rowInput: CellTarget;
  colInput?: CellTarget;
  baseOutputValue?: number;
  rowValues: number[];
  colValues?: number[];
  /** 2D matrix: `grid[rowIdx][colIdx]` (for 1-way sensitivity, each row has length 1) */
  grid: SensitivityCellOutcome[][];
  minValue?: number;
  maxValue?: number;
  errorCount: number;
  truncated?: boolean;
  warnings: string[];
  elapsedMs: number;
}

const MAX_SENSITIVITY_DIM = 50; // max 50x50 = 2,500 scenarios safety cap

function parseSheetAndAddress(refStr: string, defaultSheet: string): CellTarget | null {
  const trimmed = refStr.trim();
  const bang = trimmed.lastIndexOf("!");
  let sheet = defaultSheet;
  let addr = trimmed;
  if (bang !== -1) {
    sheet = trimmed.slice(0, bang).trim().replace(/^'(.*)'$/, "$1").replace(/''/g, "'");
    addr = trimmed.slice(bang + 1).trim();
  }
  const coord = parseCellRef(addr);
  if (!coord) return null;
  return { sheet, address: formatCellAddress(coord.col, coord.row) };
}

export function parseSensitivityTargetRef(refStr: string, workbook: XlsxWorkbookModel): CellTarget | null {
  const firstSheet = workbook.sheets[0]?.name ?? "Sheet1";
  const parsed = parseSheetAndAddress(refStr, firstSheet);
  if (!parsed) return null;
  const matchedSheet = workbook.sheets.find((s) => s.name.toLowerCase() === parsed.sheet.toLowerCase());
  if (!matchedSheet) return null;
  return { sheet: matchedSheet.name, address: parsed.address };
}

function evaluateOutputWithOverrides(
  workbook: XlsxWorkbookModel,
  outputTarget: CellTarget,
  overrides: Map<string, number>,
): EvalResult {
  const sheetByLower = new Map<string, (typeof workbook.sheets)[number]>();
  for (const s of workbook.sheets) sheetByLower.set(s.name.toLowerCase(), s);

  const memo = new Map<string, EvalResult>();
  const visiting = new Set<string>();

  const evalCell = (sheetName: string, col: number, row: number): EvalResult => {
    const sh = sheetByLower.get(sheetName.toLowerCase());
    if (!sh) return { status: "ERROR", errorCode: "#REF!" };
    const addr = formatCellAddress(col, row);
    const key = `${sh.name.toLowerCase()}!${addr}`;

    if (overrides.has(key)) {
      return { status: "OK", value: overrides.get(key)! };
    }
    const cached = memo.get(key);
    if (cached) return cached;
    if (visiting.has(key)) {
      return { status: "ERROR", errorCode: "#REF!", reason: `Circular reference detected at ${sh.name}!${addr}` };
    }

    const cell = sh.cells.get(addr);
    if (!cell) {
      const emptyRes: EvalResult = { status: "OK", value: null };
      memo.set(key, emptyRes);
      return emptyRes;
    }

    if (cell.formula) {
      visiting.add(key);
      // RT11-09: Full EvalContext parity with reader.ts (`resolveDefinedName`, `isRowHidden`, `isCellFormulaSubtotal`)!
      const ctx: EvalContext = {
        currentSheet: sh.name,
        currentRow: row,
        currentCol: col,
        getCellValue: (s, c, r) => evalCell(s, c, r),
        isRowHidden: (s, r) => sheetByLower.get(s.toLowerCase())?.hiddenRows?.has(r) ?? false,
        isCellFormulaSubtotal: (s, c, r) => {
          const targetSh = sheetByLower.get(s.toLowerCase());
          const targetCell = targetSh?.cells.get(formatCellAddress(c, r));
          if (!targetCell?.formula) return false;
          const stripped = targetCell.formula.replace(/"(?:""|[^"])*"/g, '""');
          return /\b(?:LEGACY\.)?(?:SUBTOTAL|AGGREGATE)(?:_ADD)?\s*\(/i.test(stripped);
        },
        isCellFormula: (s, c, r) => {
          const targetSh = sheetByLower.get(s.toLowerCase());
          const targetCell = targetSh?.cells.get(formatCellAddress(c, r));
          return Boolean(targetCell?.formula);
        },
        getCellFormula: (s, c, r) => {
          const targetSh = sheetByLower.get(s.toLowerCase());
          const targetCell = targetSh?.cells.get(formatCellAddress(c, r));
          return targetCell?.formula;
        },
        resolveDefinedName: (name) => {
          const direct = workbook.definedNames.get(name);
          if (direct !== undefined) return direct;
          const lower = name.toLowerCase();
          for (const [k, v] of workbook.definedNames.entries()) {
            if (k.toLowerCase() === lower) return v;
          }
          return undefined;
        },
        getSheetIndex: (s) => {
          const lower = s.toLowerCase();
          const idx = workbook.sheets.findIndex((item) => item.name.toLowerCase() === lower);
          return idx >= 0 ? idx + 1 : undefined;
        },
        getSheetCount: () => workbook.sheets.length,
      };
      const res = evaluateFormula(cell.formula, ctx);
      visiting.delete(key);
      memo.set(key, res);
      return res;
    }

    if (cell.rawType === "error") {
      const errRes: EvalResult = {
        status: "ERROR",
        errorCode: typeof cell.cachedValue === "string" ? cell.cachedValue : "#VALUE!",
      };
      memo.set(key, errRes);
      return errRes;
    }
    const litRes: EvalResult = { status: "OK", value: cell.cachedValue ?? null };
    memo.set(key, litRes);
    return litRes;
  };

  const coord = parseCellRef(outputTarget.address);
  if (!coord) return { status: "ERROR", errorCode: "#REF!" };
  return evalCell(outputTarget.sheet, coord.col, coord.row);
}

/**
 * Run a 1-way or 2-way What-If Sensitivity Table against an in-memory `XlsxWorkbookModel`.
 * Strictly non-mutating: evaluates every scenario on an isolated memo table!
 */
export function runModelSensitivityTable(
  workbook: XlsxWorkbookModel,
  opts: {
    outputTarget: CellTarget;
    rowInput: CellTarget;
    rowValues: number[];
    colInput?: CellTarget;
    colValues?: number[];
  },
): ModelSensitivityResult {
  const t0 = performance.now();
  const { outputTarget, rowInput, colInput } = opts;

  const warnings: string[] = [];
  let truncated = false;
  const rawFiniteRows = opts.rowValues.filter((v) => Number.isFinite(v));
  if (rawFiniteRows.length !== opts.rowValues.length) {
    warnings.push("Non-finite values were dropped from rowValues.");
  }
  if (rawFiniteRows.length > MAX_SENSITIVITY_DIM) {
    truncated = true;
    warnings.push(`rowValues truncated to ${MAX_SENSITIVITY_DIM} scenarios (safety cap).`);
  }
  const rowValues = rawFiniteRows.slice(0, MAX_SENSITIVITY_DIM);
  if (rowValues.length === 0) {
    throw new Error("Sensitivity analysis requires at least one finite numeric row input value.");
  }
  let colValues: number[] | undefined;
  if (colInput && opts.colValues) {
    const rawFiniteCols = opts.colValues.filter((v) => Number.isFinite(v));
    if (rawFiniteCols.length !== opts.colValues.length) {
      warnings.push("Non-finite values were dropped from colValues.");
    }
    if (rawFiniteCols.length > MAX_SENSITIVITY_DIM) {
      truncated = true;
      warnings.push(`colValues truncated to ${MAX_SENSITIVITY_DIM} scenarios (safety cap).`);
    }
    colValues = rawFiniteCols.slice(0, MAX_SENSITIVITY_DIM);
  }
  if (colInput && (!colValues || colValues.length === 0)) {
    throw new Error("2-way sensitivity analysis requires at least one finite numeric column input value.");
  }

  // RT11-10: Strictly validate & canonicalize EVERY target address via parseCellRef + formatCellAddress!
  const canonicalizeTarget = (t: CellTarget, label: string): CellTarget => {
    const sh = workbook.sheets.find((s) => s.name.toLowerCase() === t.sheet.toLowerCase());
    if (!sh) throw new Error(`Sheet '${t.sheet}' not found in workbook '${workbook.fileName}' (${label}).`);
    const coord = parseCellRef(t.address.trim());
    if (!coord) throw new Error(`Invalid cell address '${t.address}' for ${label}.`);
    return { sheet: sh.name, address: formatCellAddress(coord.col, coord.row) };
  };
  const canonOut = canonicalizeTarget(outputTarget, "outputTarget");
  const canonRow = canonicalizeTarget(rowInput, "rowInput");
  const canonCol = colInput ? canonicalizeTarget(colInput, "colInput") : undefined;

  if (canonRow.sheet.toLowerCase() === canonOut.sheet.toLowerCase() && canonRow.address === canonOut.address) {
    throw new Error("Sensitivity rowInput cannot be the same cell as outputTarget.");
  }
  if (canonCol && canonCol.sheet.toLowerCase() === canonOut.sheet.toLowerCase() && canonCol.address === canonOut.address) {
    throw new Error("Sensitivity colInput cannot be the same cell as outputTarget.");
  }
  if (canonCol && canonCol.sheet.toLowerCase() === canonRow.sheet.toLowerCase() && canonCol.address === canonRow.address) {
    throw new Error("2-way sensitivity rowInput and colInput must reference distinct cells.");
  }

  // Warn explicitly if an input override replaces a formula cell
  const checkFormulaOverride = (t: CellTarget, label: string) => {
    const sh = workbook.sheets.find((s) => s.name === t.sheet);
    const cell = sh?.cells.get(t.address);
    if (cell?.formula) {
      warnings.push(`${label} (${t.sheet}!${t.address}) is a formula cell (${cell.formula}) and was temporarily overridden as an input.`);
    }
  };
  checkFormulaOverride(canonRow, "rowInput");
  if (canonCol) checkFormulaOverride(canonCol, "colInput");

  const baseEval = evaluateOutputWithOverrides(workbook, canonOut, new Map());
  const baseOutputValue =
    baseEval.status === "OK" && typeof baseEval.value === "number" && Number.isFinite(baseEval.value)
      ? baseEval.value
      : undefined;

  const rowKey = `${canonRow.sheet.toLowerCase()}!${canonRow.address}`;
  const colKey = canonCol ? `${canonCol.sheet.toLowerCase()}!${canonCol.address}` : undefined;

  const grid: SensitivityCellOutcome[][] = [];
  let minValue: number | undefined;
  let maxValue: number | undefined;
  let errorCount = 0;

  for (const rv of rowValues) {
    const rowArr: SensitivityCellOutcome[] = [];
    const colsToRun: Array<number | undefined> = colValues ?? [undefined];
    for (const cv of colsToRun) {
      const ov = new Map<string, number>();
      ov.set(rowKey, rv);
      if (colKey !== undefined && cv !== undefined) ov.set(colKey, cv);
      const res = evaluateOutputWithOverrides(workbook, canonOut, ov);
      if (res.status === "OK" && typeof res.value === "number" && Number.isFinite(res.value)) {
        const val = res.value;
        if (minValue === undefined || val < minValue) minValue = val;
        if (maxValue === undefined || val > maxValue) maxValue = val;
        // RT11-12: Guard Infinity/NaN deltas so JSON & .xlsx never emit null/dropped cells!
        const rawDelta = baseOutputValue !== undefined ? val - baseOutputValue : undefined;
        const deltaFromBase = rawDelta !== undefined && Number.isFinite(rawDelta) ? rawDelta : undefined;
        const rawDeltaPct =
          baseOutputValue !== undefined && baseOutputValue !== 0 && deltaFromBase !== undefined
            ? deltaFromBase / Math.abs(baseOutputValue)
            : undefined;
        const deltaPctFromBase = rawDeltaPct !== undefined && Number.isFinite(rawDeltaPct) ? rawDeltaPct : undefined;
        rowArr.push({
          rowInputValue: rv,
          colInputValue: cv,
          status: "OK",
          numericValue: val,
          deltaFromBase,
          deltaPctFromBase,
        });
      } else if (res.status === "ERROR") {
        errorCount++;
        rowArr.push({
          rowInputValue: rv,
          colInputValue: cv,
          status: "ERROR",
          errorCode: res.errorCode,
        });
      } else {
        errorCount++;
        rowArr.push({
          rowInputValue: rv,
          colInputValue: cv,
          status: "UNSUPPORTED",
          errorCode: res.status === "UNSUPPORTED" ? res.reason : "NON_NUMERIC",
        });
      }
    }
    grid.push(rowArr);
  }

  return {
    fileName: workbook.fileName,
    outputTarget: canonOut,
    rowInput: canonRow,
    colInput: canonCol,
    baseOutputValue,
    rowValues,
    colValues,
    grid,
    minValue,
    maxValue,
    errorCount,
    truncated: truncated || undefined,
    warnings,
    elapsedMs: Math.round((performance.now() - t0) * 100) / 100,
  };
}

/** Export a clean Sensitivity Stress-Test Matrix `.xlsx` workbook! */
export function exportSensitivityXlsx(result: ModelSensitivityResult): Uint8Array {
  const rows: Array<Array<SimpleCellInput | string | number | null>> = [];
  rows.push(["Crossfoot What-If Sensitivity Matrix", result.fileName]);
  rows.push(["Output Cell", `${result.outputTarget.sheet}!${result.outputTarget.address}`]);
  rows.push(["Base Output Value", result.baseOutputValue ?? "N/A"]);
  rows.push(["Row Input Cell", `${result.rowInput.sheet}!${result.rowInput.address}`]);
  if (result.colInput) {
    rows.push(["Column Input Cell", `${result.colInput.sheet}!${result.colInput.address}`]);
  }
  rows.push(["Min Output", result.minValue ?? "N/A", "Max Output", result.maxValue ?? "N/A", "Error Scenarios", result.errorCount]);
  rows.push([]);

  if (result.colValues) {
    rows.push([
      `${result.rowInput.sheet}!${result.rowInput.address} \\ ${result.colInput!.sheet}!${result.colInput!.address}`,
      ...result.colValues,
    ]);
    for (let r = 0; r < result.rowValues.length; r++) {
      const cells: Array<string | number> = [result.rowValues[r]!];
      for (const outcome of result.grid[r]!) {
        cells.push(outcome.status === "OK" && outcome.numericValue !== undefined ? outcome.numericValue : (outcome.errorCode ?? "#ERR"));
      }
      rows.push(cells);
    }
  } else {
    rows.push([
      `${result.rowInput.sheet}!${result.rowInput.address}`,
      `${result.outputTarget.sheet}!${result.outputTarget.address}`,
      "Delta vs Base",
      "Delta %",
    ]);
    for (let r = 0; r < result.rowValues.length; r++) {
      const outcome = result.grid[r]![0]!;
      const pctVal =
        outcome.deltaPctFromBase !== undefined && Number.isFinite(outcome.deltaPctFromBase * 100)
          ? Number((outcome.deltaPctFromBase * 100).toFixed(2))
          : outcome.status === "OK" && result.baseOutputValue !== undefined && result.baseOutputValue !== 0
            ? "Overflow"
            : "";
      const deltaCell =
        outcome.deltaFromBase !== undefined
          ? outcome.deltaFromBase
          : outcome.status === "OK" && result.baseOutputValue !== undefined
            ? "Overflow"
            : "";
      rows.push([
        result.rowValues[r]!,
        outcome.status === "OK" && outcome.numericValue !== undefined ? outcome.numericValue : (outcome.errorCode ?? "#ERR"),
        deltaCell,
        pctVal,
      ]);
    }
  }

  return buildCleanXlsxBytes([{ name: "_Crossfoot_Sensitivity", rows }]);
}
