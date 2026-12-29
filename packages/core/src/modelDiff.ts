/**
 * Crossfoot v1.5.0 — Excel-to-Excel Model Diff & Version Compare Engine.
 *
 * Hardened against RT5-03, RT5-04, RT5-05, RT5-09, RT5-10, RT5-11, RT5-12, RT5-16:
 *  - RT5-03: Strict Excel error token allowlist (never flags `#1`, `#Q4`, `#FY25` as `ERROR_INTRODUCED`!)
 *  - RT5-04: Quote-aware formula normalizer preserving `"..."` strings & `'...'` sheet names verbatim!
 *  - RT5-05: Accurate truncation reporting matching `MAX_MODEL_DIFF_ITEMS = 5000`!
 *  - RT5-09: Case-insensitive Excel sheet matching!
 *  - RT5-10: Detects zero/text/formula adds/removes, text↔number `rawType` flips, cleared formulas vs hardcoded plugs, and error-to-error changes!
 *  - RT5-11: Cell-aware `%` / currency delta formatting & excludes `%` ratios from dollar `totalAbsDeltaMicro`!
 *  - RT5-12: Surfaces newly introduced `STALE_CACHE` corruptions in v2!
 *  - RT5-16: Uses shared half-away-from-zero `safeDeltaBps` from `decimal.ts`!
 */

import { absBigInt, formatMicroMoney, safeDeltaBps } from "./decimal.ts";
import {
  CROSSFOOT_VERSION,
  type AuditSeverity,
  type ModelDiffItem,
  type ModelDiffReport,
  type XlsxCellModel,
  type XlsxWorkbookModel,
} from "./types.ts";

export const MAX_MODEL_DIFF_ITEMS = 5000;

// RT5-03: Exact Excel error token allowlist only!
const EXCEL_ERROR_RE =
  /^#(?:DIV\/0!|N\/A|NAME\?|NULL!|NUM!|REF!|VALUE!|SPILL!|CALC!|FIELD!|CONNECT!|BLOCKED!|UNKNOWN!|GETTING_DATA)$/i;

function stableHash8(input: string): string {
  let h = 0x811c9dc5;
  for (let i = 0; i < input.length; i++) {
    h ^= input.charCodeAt(i);
    h = Math.imul(h, 0x01000193);
  }
  return (h >>> 0).toString(16).padStart(8, "0");
}

function escMdCell(raw: string): string {
  return raw
    .replace(/[\r\n]+/g, " ")
    .replace(/\\/g, "\\\\")
    .replace(/\|/g, "\\|")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/`/g, "'")
    .trim();
}

function escMdInline(raw: string): string {
  return raw
    .replace(/[\r\n]+/g, " ")
    .replace(/\\/g, "\\\\")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/`/g, "'")
    .trim();
}

/** RT5-04: Quote-aware formula normalization preserving `"..."` string literals & `'...'` sheet names verbatim! */
function normalizeFormulaForDiff(f?: string): string {
  if (!f) return "";
  let out = "";
  let i = 0;
  const s = f.trim();
  while (i < s.length) {
    const ch = s[i]!;
    if (ch === '"' || ch === "'") {
      const q = ch;
      out += q;
      i++;
      while (i < s.length) {
        out += s[i]!;
        if (s[i] === q) {
          if (s[i + 1] === q) {
            out += q;
            i += 2;
            continue;
          }
          i++;
          break;
        }
        i++;
      }
      continue;
    }
    if (/\s/.test(ch)) {
      i++;
      continue;
    }
    out += ch.toUpperCase();
    i++;
  }
  return out;
}

function isErrorCell(cell?: XlsxCellModel): boolean {
  if (!cell) return false;
  if (cell.rawType === "error" || cell.staleCheckStatus === "EVAL_ERROR") return true;
  if (typeof cell.cachedValue === "string" && EXCEL_ERROR_RE.test(cell.cachedValue.trim())) return true;
  return false;
}

function getErrorSignature(cell?: XlsxCellModel): string {
  if (!cell) return "";
  if (typeof cell.cachedValue === "string" && EXCEL_ERROR_RE.test(cell.cachedValue.trim())) {
    return cell.cachedValue.trim().toUpperCase();
  }
  return cell.staleCheckStatus === "EVAL_ERROR" ? "EVAL_ERROR" : cell.rawType;
}

function currencySymbolForCell(cell?: XlsxCellModel): string {
  const fmt = cell?.numFmt ?? "";
  if (fmt.includes("€")) return "€";
  if (fmt.includes("£")) return "£";
  if (fmt.includes("¥")) return "¥";
  if (fmt.includes("$")) return "$";
  return "";
}

function formatDeltaForCell(deltaMicro: bigint, cCell?: XlsxCellModel, pCell?: XlsxCellModel): string {
  const refCell = cCell ?? pCell;
  if (refCell?.isPercentFmt) {
    return formatMicroMoney(deltaMicro * 100n, { isPercent: true, decimals: 2 });
  }
  return formatMicroMoney(deltaMicro, { currencySymbol: currencySymbolForCell(refCell) });
}

function formatCellSummary(cell?: XlsxCellModel): string {
  if (!cell || (cell.rawType === "empty" && !cell.formula)) return "∅";
  if (isErrorCell(cell)) {
    const errTxt = typeof cell.cachedValue === "string" && EXCEL_ERROR_RE.test(cell.cachedValue.trim())
      ? cell.cachedValue.trim()
      : "EVAL_ERROR";
    return cell.formula ? `${errTxt} [${cell.formula}]` : errTxt;
  }
  if (cell.valueMicro !== undefined) {
    const numStr = cell.isPercentFmt
      ? formatMicroMoney(cell.valueMicro * 100n, { isPercent: true, decimals: 2 })
      : formatMicroMoney(cell.valueMicro, { currencySymbol: currencySymbolForCell(cell) });
    return cell.formula ? `${numStr} [${cell.formula}]` : numStr;
  }
  const v = cell.cachedValue !== null && cell.cachedValue !== undefined ? String(cell.cachedValue) : "";
  return cell.formula ? `${v} [${cell.formula}]` : v || "∅";
}

function hasMeaningfulContent(cell?: XlsxCellModel): boolean {
  if (!cell) return false;
  if (cell.formula) return true;
  if (cell.valueMicro !== undefined) return true;
  if (cell.rawType !== "empty" && cell.cachedValue !== null && cell.cachedValue !== undefined && String(cell.cachedValue).trim() !== "") {
    return true;
  }
  return false;
}

export interface ModelDiffOptions {
  materialityMicro?: bigint;
  materialityBps?: number;
}

/**
 * Diff two Excel/CSV workbooks (`priorWb` -> `currentWb`) cell-by-cell and formula-by-formula.
 */
export function diffExcelModels(
  priorWb: XlsxWorkbookModel,
  currentWb: XlsxWorkbookModel,
  opts: ModelDiffOptions = {},
): ModelDiffReport {
  const startMs = performance.now();
  const materialityMicro = opts.materialityMicro && opts.materialityMicro > 0n ? opts.materialityMicro : 0n;
  const materialityBps =
    typeof opts.materialityBps === "number" && Number.isFinite(opts.materialityBps) && opts.materialityBps > 0
      ? Math.min(10_000, Math.round(opts.materialityBps))
      : 0;

  const isMaterialDelta = (deltaMicro: bigint, baseMicro: bigint): boolean => {
    const absD = absBigInt(deltaMicro);
    if (absD === 0n) return false;
    if (materialityMicro > 0n && absD < materialityMicro) return false;
    if (materialityBps > 0) {
      const denom = absBigInt(baseMicro);
      if (denom > 0n) {
        const bps = Math.abs(safeDeltaBps(deltaMicro, denom));
        if (bps < materialityBps) return false;
      }
    }
    return true;
  };

  // RT5-09: Case-insensitive Excel sheet matching!
  const priorSheetsByKey = new Map(priorWb.sheets.map((s) => [s.name.toLowerCase(), s]));
  const curSheetsByKey = new Map(currentWb.sheets.map((s) => [s.name.toLowerCase(), s]));

  const allItems: ModelDiffItem[] = [];
  let formulaHardcodedCount = 0;
  let errorIntroducedCount = 0;
  let formulaChangedCount = 0;
  let valueChangedCount = 0;
  let sheetChangesCount = 0;

  // 1. Removed sheets
  for (const [key, pSheet] of priorSheetsByKey) {
    if (!curSheetsByKey.has(key)) {
      sheetChangesCount++;
      const numericCount = [...pSheet.cells.values()].filter((c) => c.valueMicro !== undefined).length;
      const sev: AuditSeverity = numericCount > 0 ? "RED" : "AMBER";
      allItems.push({
        id: `DIFF-${stableHash8(`REMOVED_SHEET|${pSheet.name}`)}`,
        severity: sev,
        kind: "REMOVED_SHEET",
        sheet: pSheet.name,
        address: "SHEET",
        rowLabel: pSheet.name,
        priorDisplay: `${pSheet.cells.size} cell(s) (${numericCount} numeric)`,
        currentDisplay: "(sheet removed)",
        summary: `Sheet '${pSheet.name}' (${numericCount} numeric cells) was removed in ${currentWb.fileName}.`,
      });
    }
  }

  // 2. Added sheets
  for (const [key, cSheet] of curSheetsByKey) {
    if (!priorSheetsByKey.has(key)) {
      sheetChangesCount++;
      const numericCount = [...cSheet.cells.values()].filter((c) => c.valueMicro !== undefined).length;
      allItems.push({
        id: `DIFF-${stableHash8(`ADDED_SHEET|${cSheet.name}`)}`,
        severity: "AMBER",
        kind: "ADDED_SHEET",
        sheet: cSheet.name,
        address: "SHEET",
        rowLabel: cSheet.name,
        priorDisplay: "(not in v1)",
        currentDisplay: `${cSheet.cells.size} cell(s) (${numericCount} numeric)`,
        summary: `New sheet '${cSheet.name}' (${numericCount} numeric cells) added in ${currentWb.fileName}.`,
      });
    }
  }

  // 3. Cell-by-cell & formula-by-formula diff across matched sheets
  for (const [sheetKey, cSheet] of curSheetsByKey) {
    const pSheet = priorSheetsByKey.get(sheetKey);
    if (!pSheet) continue;
    const sheetName = cSheet.name;

    const allAddresses = new Set<string>([...pSheet.cells.keys(), ...cSheet.cells.keys()]);
    for (const addr of allAddresses) {
      const pCell = pSheet.cells.get(addr);
      const cCell = cSheet.cells.get(addr);
      const pHas = hasMeaningfulContent(pCell);
      const cHas = hasMeaningfulContent(cCell);
      if (!pHas && !cHas) continue;

      const label = cCell?.rowLabel || pCell?.rowLabel || addr;
      const pErr = isErrorCell(pCell);
      const cErr = isErrorCell(cCell);

      // Added cell (RT5-10: includes zero-value formulas & non-empty text!)
      if (!pHas && cHas && cCell) {
        if (cErr) {
          errorIntroducedCount++;
          allItems.push({
            id: `DIFF-${stableHash8(`ERR|${sheetName}|${addr}|${cCell.formula ?? ""}`)}`,
            severity: "RED",
            kind: "ERROR_INTRODUCED",
            sheet: sheetName,
            address: addr,
            rowLabel: label,
            priorDisplay: "∅",
            currentDisplay: formatCellSummary(cCell),
            currentFormula: cCell.formula,
            summary: `New cell ${sheetName}!${addr} (${label}) contains formula error ${formatCellSummary(cCell)}.`,
          });
        } else {
          const isNumeric = cCell.valueMicro !== undefined;
          const isNonZero = isNumeric && absBigInt(cCell.valueMicro!) > 0n;
          const mat = isNonZero ? isMaterialDelta(cCell.valueMicro!, cCell.valueMicro!) : true;
          if (mat || materialityMicro === 0n || cCell.formula || !isNumeric) {
            allItems.push({
              id: `DIFF-${stableHash8(`ADD|${sheetName}|${addr}`)}`,
              severity: "GREEN",
              kind: "ADDED_CELL",
              sheet: sheetName,
              address: addr,
              rowLabel: label,
              priorDisplay: "∅",
              currentDisplay: formatCellSummary(cCell),
              currentFormula: cCell.formula,
              deltaMicro: isNumeric && !cCell.isPercentFmt ? cCell.valueMicro : undefined,
              summary: `Added cell ${sheetName}!${addr} (${label}) = ${formatCellSummary(cCell)}.`,
            });
          }
        }
        continue;
      }

      // Removed / cleared cell (RT5-10: cleared formula is REMOVED_CELL, not FORMULA_HARDCODED!)
      if (pHas && !cHas && pCell) {
        const isNumeric = pCell.valueMicro !== undefined;
        const isNonZero = isNumeric && absBigInt(pCell.valueMicro!) > 0n;
        const mat = isNonZero ? isMaterialDelta(-pCell.valueMicro!, pCell.valueMicro!) : Boolean(pCell.formula);
        allItems.push({
          id: `DIFF-${stableHash8(`REM|${sheetName}|${addr}`)}`,
          severity: pCell.formula || mat ? "AMBER" : "GREEN",
          kind: "REMOVED_CELL",
          sheet: sheetName,
          address: addr,
          rowLabel: label,
          priorDisplay: formatCellSummary(pCell),
          currentDisplay: "∅",
          priorFormula: pCell.formula,
          deltaMicro: isNumeric && !pCell.isPercentFmt ? -pCell.valueMicro! : undefined,
          summary: `Removed/cleared cell ${sheetName}!${addr} (${label}, previously ${formatCellSummary(pCell)}).`,
        });
        continue;
      }

      if (!pCell || !cCell) continue;

      const pNormF = normalizeFormulaForDiff(pCell.formula);
      const cNormF = normalizeFormulaForDiff(cCell.formula);
      const hasDelta = pCell.valueMicro !== undefined && cCell.valueMicro !== undefined;
      const rawDeltaMicro = hasDelta ? cCell.valueMicro! - pCell.valueMicro! : undefined;
      const isPctCell = Boolean(cCell.isPercentFmt || pCell.isPercentFmt);
      const storedDeltaMicro = isPctCell ? undefined : rawDeltaMicro;
      const deltaBps =
        hasDelta && rawDeltaMicro !== undefined
          ? safeDeltaBps(rawDeltaMicro, absBigInt(pCell.valueMicro! !== 0n ? pCell.valueMicro! : cCell.valueMicro!))
          : undefined;

      // Priority 1: Error newly introduced OR error code/formula changed (`#DIV/0!` -> `#REF!`) — RT5-10!
      if (cErr && (!pErr || getErrorSignature(pCell) !== getErrorSignature(cCell) || pNormF !== cNormF)) {
        errorIntroducedCount++;
        allItems.push({
          id: `DIFF-${stableHash8(`ERR|${sheetName}|${addr}|${getErrorSignature(cCell)}`)}`,
          severity: "RED",
          kind: "ERROR_INTRODUCED",
          sheet: sheetName,
          address: addr,
          rowLabel: label,
          priorDisplay: formatCellSummary(pCell),
          currentDisplay: formatCellSummary(cCell),
          priorFormula: pCell.formula,
          currentFormula: cCell.formula,
          summary: `Formula error at ${sheetName}!${addr} (${label}): was ${formatCellSummary(pCell)}, now ${formatCellSummary(cCell)}.`,
        });
        continue;
      }

      // Priority 2: Live formula silently replaced with a hardcoded literal constant (RED audit risk!)
      if (pNormF && !cNormF) {
        formulaHardcodedCount++;
        const deltaTxt =
          rawDeltaMicro && rawDeltaMicro !== 0n ? ` (Δ ${formatDeltaForCell(rawDeltaMicro, cCell, pCell)})` : "";
        allItems.push({
          id: `DIFF-${stableHash8(`HARDCODE|${sheetName}|${addr}|${pNormF}`)}`,
          severity: "RED",
          kind: "FORMULA_HARDCODED",
          sheet: sheetName,
          address: addr,
          rowLabel: label,
          priorDisplay: formatCellSummary(pCell),
          currentDisplay: formatCellSummary(cCell),
          priorFormula: pCell.formula,
          deltaMicro: storedDeltaMicro,
          deltaBps,
          summary: `FORMULA HARDCODED at ${sheetName}!${addr} (${label}): live formula ${pCell.formula} was overwritten with literal ${formatCellSummary(cCell)}${deltaTxt}.`,
        });
        continue;
      }

      // Priority 3: Formula logic changed
      if (pNormF !== cNormF) {
        formulaChangedCount++;
        const matChange = rawDeltaMicro !== undefined && isMaterialDelta(rawDeltaMicro, pCell.valueMicro ?? 0n);
        const deltaTxt =
          rawDeltaMicro && rawDeltaMicro !== 0n ? ` (Δ ${formatDeltaForCell(rawDeltaMicro, cCell, pCell)})` : "";
        allItems.push({
          id: `DIFF-${stableHash8(`FCHG|${sheetName}|${addr}|${pNormF}|${cNormF}`)}`,
          severity: matChange ? "RED" : "AMBER",
          kind: "FORMULA_CHANGED",
          sheet: sheetName,
          address: addr,
          rowLabel: label,
          priorDisplay: formatCellSummary(pCell),
          currentDisplay: formatCellSummary(cCell),
          priorFormula: pCell.formula,
          currentFormula: cCell.formula,
          deltaMicro: storedDeltaMicro,
          deltaBps,
          summary: `Formula changed at ${sheetName}!${addr} (${label}): ${pCell.formula ?? "(literal)"} → ${cCell.formula ?? "(literal)"}${deltaTxt}.`,
        });
        continue;
      }

      // Priority 3.5 (RT5-12): Newly introduced STALE_CACHE corruption in v2 (formula unchanged, saved <v> corrupted!)
      if (
        cCell.staleCheckStatus === "STALE_CACHE" &&
        (pCell.staleCheckStatus !== "STALE_CACHE" || pCell.cachedValue !== cCell.cachedValue)
      ) {
        valueChangedCount++;
        allItems.push({
          id: `DIFF-${stableHash8(`STALE|${sheetName}|${addr}|${String(cCell.cachedValue)}`)}`,
          severity: "RED",
          kind: "VALUE_CHANGED",
          sheet: sheetName,
          address: addr,
          rowLabel: label,
          priorDisplay: formatCellSummary(pCell),
          currentDisplay: `STALE <v>=${String(cCell.cachedValue)} (AST=${String(cCell.evaluatedValue)})`,
          priorFormula: pCell.formula,
          currentFormula: cCell.formula,
          summary: `STALE CACHED VALUE introduced at ${sheetName}!${addr} (${label}): saved Excel cache is ${String(cCell.cachedValue)} but formula ${cCell.formula} evaluates to ${String(cCell.evaluatedValue)}.`,
        });
        continue;
      }

      // Priority 4: Numeric value changed (same formula or both literals)
      if (rawDeltaMicro !== undefined && rawDeltaMicro !== 0n) {
        valueChangedCount++;
        const mat = isMaterialDelta(rawDeltaMicro, pCell.valueMicro ?? 0n);
        const deltaStr = formatDeltaForCell(rawDeltaMicro, cCell, pCell);
        if (!mat && (materialityMicro > 0n || materialityBps > 0)) {
          allItems.push({
            id: `DIFF-${stableHash8(`VCHG|${sheetName}|${addr}`)}`,
            severity: "AMBER",
            kind: "VALUE_CHANGED",
            sheet: sheetName,
            address: addr,
            rowLabel: label,
            priorDisplay: formatCellSummary(pCell),
            currentDisplay: formatCellSummary(cCell),
            priorFormula: pCell.formula,
            currentFormula: cCell.formula,
            deltaMicro: storedDeltaMicro,
            deltaBps,
            summary: `Immaterial value change at ${sheetName}!${addr} (${label}): Δ ${deltaStr}${deltaBps !== undefined ? ` (${(deltaBps / 100).toFixed(2)}%)` : ""} (below materiality).`,
          });
        } else {
          allItems.push({
            id: `DIFF-${stableHash8(`VCHG|${sheetName}|${addr}`)}`,
            severity: "RED",
            kind: "VALUE_CHANGED",
            sheet: sheetName,
            address: addr,
            rowLabel: label,
            priorDisplay: formatCellSummary(pCell),
            currentDisplay: formatCellSummary(cCell),
            priorFormula: pCell.formula,
            currentFormula: cCell.formula,
            deltaMicro: storedDeltaMicro,
            deltaBps,
            summary: `Material value change at ${sheetName}!${addr} (${label}): ${formatCellSummary(pCell)} → ${formatCellSummary(cCell)} (Δ ${deltaStr}${deltaBps !== undefined ? `, ${(deltaBps / 100).toFixed(2)}%` : ""}).`,
          });
        }
        continue;
      }

      // Priority 5 (RT5-10): Non-numeric text changed OR cell rawType flipped (e.g. number 100 <-> text "100" breaks SUM!)
      if (
        !hasDelta &&
        (String(pCell.cachedValue ?? "") !== String(cCell.cachedValue ?? "") || pCell.rawType !== cCell.rawType)
      ) {
        valueChangedCount++;
        const typeNote = pCell.rawType !== cCell.rawType ? ` [type ${pCell.rawType} → ${cCell.rawType}]` : "";
        allItems.push({
          id: `DIFF-${stableHash8(`TCHG|${sheetName}|${addr}`)}`,
          severity: "AMBER",
          kind: "VALUE_CHANGED",
          sheet: sheetName,
          address: addr,
          rowLabel: label,
          priorDisplay: formatCellSummary(pCell),
          currentDisplay: formatCellSummary(cCell),
          summary: `Cell changed at ${sheetName}!${addr}: "${String(pCell.cachedValue ?? "")}" → "${String(cCell.cachedValue ?? "")}"${typeNote}.`,
        });
      }
    }
  }

  // Sort by severity (RED -> AMBER -> GREEN), then largest |deltaMicro|
  const sevRank: Record<AuditSeverity, number> = { RED: 0, AMBER: 1, GREEN: 2 };
  allItems.sort((a, b) => {
    const sr = sevRank[a.severity] - sevRank[b.severity];
    if (sr !== 0) return sr;
    const da = absBigInt(a.deltaMicro ?? 0n);
    const db = absBigInt(b.deltaMicro ?? 0n);
    if (da !== db) return db > da ? 1 : -1;
    return `${a.sheet}!${a.address}`.localeCompare(`${b.sheet}!${b.address}`);
  });

  const truncated = allItems.length > MAX_MODEL_DIFF_ITEMS;
  const items = truncated ? allItems.slice(0, MAX_MODEL_DIFF_ITEMS) : allItems;

  let redCount = 0;
  let amberCount = 0;
  let greenCount = 0;
  let totalAbsDeltaMicro = 0n;
  for (const it of allItems) {
    if (it.severity === "RED") redCount++;
    else if (it.severity === "AMBER") amberCount++;
    else greenCount++;
    if (it.deltaMicro !== undefined) totalAbsDeltaMicro += absBigInt(it.deltaMicro);
  }

  const elapsedMs = Math.max(0.1, Number((performance.now() - startMs).toFixed(2)));

  return {
    toolVersion: CROSSFOOT_VERSION,
    generatedAtIso: new Date().toISOString(),
    priorFileName: priorWb.fileName,
    priorSha256Hex: priorWb.sha256Hex,
    currentFileName: currentWb.fileName,
    currentSha256Hex: currentWb.sha256Hex,
    materialityMicro,
    materialityBps,
    truncated,
    summary: {
      totalChanges: allItems.length,
      redCount,
      amberCount,
      greenCount,
      formulaHardcodedCount,
      errorIntroducedCount,
      formulaChangedCount,
      valueChangedCount,
      sheetChangesCount,
      totalAbsDeltaMicro,
    },
    items,
    elapsedMs,
  };
}

/** Generate an executive GFM Markdown Excel Model Diff Memo. */
export function buildModelDiffMarkdown(diff: ModelDiffReport): string {
  const lines: string[] = [];
  lines.push(`# Crossfoot Excel Model Diff & Version Audit`);
  lines.push("");
  lines.push(`- **Prior Model (v1):** \`${escMdInline(diff.priorFileName)}\` (SHA-256: \`${diff.priorSha256Hex.slice(0, 16)}...\`)`);
  lines.push(`- **Current Model (v2):** \`${escMdInline(diff.currentFileName)}\` (SHA-256: \`${diff.currentSha256Hex.slice(0, 16)}...\`)`);
  lines.push(
    `- **Policy:** Dollar Materiality = ${formatMicroMoney(diff.materialityMicro)} | Relative Materiality = ${diff.materialityBps} bps (${(diff.materialityBps / 100).toFixed(2)}%)`,
  );
  lines.push(
    `- **Summary:** **${diff.summary.totalChanges} total change(s)** — **${diff.summary.redCount} High-Risk (RED)** · **${diff.summary.formulaHardcodedCount} Formulas Hardcoded** · **${diff.summary.errorIntroducedCount} Errors Introduced** · **${diff.summary.formulaChangedCount} Formulas Altered** · **${diff.summary.valueChangedCount} Values Changed**`,
  );
  lines.push("");

  if (diff.items.length === 0) {
    lines.push("No cell or formula differences detected between v1 and v2.");
  } else {
    lines.push("| ID | Severity | Kind | Cell | Line Item | v1 (Prior) | v2 (Current) | Delta |");
    lines.push("| --- | --- | --- | --- | --- | --- | --- | --- |");
    for (const it of diff.items.slice(0, 200)) {
      const deltaStr =
        it.deltaMicro !== undefined
          ? `${formatMicroMoney(it.deltaMicro, { currencySymbol: "" })}${it.deltaBps !== undefined ? ` (${(it.deltaBps / 100).toFixed(2)}%)` : ""}`
          : it.deltaBps !== undefined
            ? `${(it.deltaBps / 100).toFixed(2)}%`
            : "—";
      lines.push(
        `| \`${escMdCell(it.id)}\` | ${it.severity} | ${escMdCell(it.kind)} | \`${escMdCell(`${it.sheet}!${it.address}`)}\` | ${escMdCell(it.rowLabel)} | ${escMdCell(it.priorDisplay)} | ${escMdCell(it.currentDisplay)} | ${escMdCell(deltaStr)} |`,
      );
    }
    if (diff.items.length > 200 || diff.truncated) {
      lines.push("");
      lines.push(
        diff.truncated
          ? `_Showing top 200 of ${diff.summary.totalChanges} total changes (exports capped at top ${MAX_MODEL_DIFF_ITEMS} highest-severity items)._`
          : `_Showing top 200 of ${diff.summary.totalChanges} total changes (export .xlsx or --json for all ${diff.items.length} items)._`,
      );
    }
  }
  lines.push("");
  lines.push(`_Generated locally by Crossfoot v${diff.toolVersion} Excel Model Diff (${diff.elapsedMs}ms, zero-upload)._`);
  return lines.join("\n");
}
