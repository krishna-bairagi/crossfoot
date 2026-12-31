/**
 * Pure-TS MIT-Safe OOXML `.xlsx` ZIP/XML Reader, Shared-Formula Expander,
 * Independent Formula AST Evaluator & Structural Formula Auditor!
 *
 * Hardened against RT-04, RT-06, RT-16:
 *  - RT-04: Matches optional XML namespace prefixes (`<x:workbook>`, `<x:sheet>`, `<x:c>`, `<x:f>`, `<x:v>`, `<x:si>`, `<x:t>`)
 *           and normalizes relative `../` relationship targets cleanly!
 *  - RT-06: Bounded `unzipBounded()` enforces max entry count (512) & cumulative uncompressed cap (50 MB) against zip bombs!
 *  - RT-16: Strips `<rPh>...</rPh>` ruby text from sharedStrings, rejects whitespace-only `<v>   </v>`, validates shared-formula
 *           slave coords against master `ref`, and uses `parseFinancialNumber()` in `parseCsvWorkbook()` for EU & paren negatives!
 */

import { unzipSync, type Unzipped } from "fflate";
import {
  DECIMAL_SCALE,
  formatMicroMoney,
  numberToMicro,
  parseFinancialNumber,
  sha256HexBytes,
  type XlsxCellModel,
  type XlsxSheetModel,
  type XlsxStructuralFinding,
  type XlsxWorkbookModel,
} from "@crossfoot/core";
import {
  evaluateFormula,
  extractFormulaPrecedents,
  extractSumRanges,
  findEmbeddedPlugConstants,
  findVolatileFunctionsInFormula,
  formatCellAddress,
  formulaToR1C1Signature,
  parseCellRef,
  shiftFormulaRelative,
  type EvalContext,
  type EvalResult,
} from "./formula.ts";

const TEXT_DECODER = new TextDecoder("utf-8");
const MAX_ZIP_ENTRIES = 512;
const MAX_ZIP_UNCOMPRESSED_BYTES = 50 * 1024 * 1024; // 50 MB safety cap

/** Bounded OOXML unzip rejecting zip bombs BEFORE full decompression (RT-06!). */
export function unzipOoxmlBounded(bytes: Uint8Array): Unzipped {
  let entryCount = 0;
  let totalUncompressed = 0;
  const files = unzipSync(bytes, {
    filter(file) {
      entryCount++;
      if (entryCount > MAX_ZIP_ENTRIES) {
        throw new Error(`OOXML archive exceeded maximum entry limit (${MAX_ZIP_ENTRIES}).`);
      }
      const origSize = file.originalSize || 0;
      totalUncompressed += origSize;
      if (origSize > MAX_ZIP_UNCOMPRESSED_BYTES || totalUncompressed > MAX_ZIP_UNCOMPRESSED_BYTES) {
        throw new Error(`OOXML archive exceeded maximum uncompressed size (${MAX_ZIP_UNCOMPRESSED_BYTES} bytes).`);
      }
      return true;
    },
  });
  // Post-check actual inflated sizes too (guards spoofed ZIP header `originalSize`!)
  let actualTotal = 0;
  for (const data of Object.values(files)) {
    actualTotal += data.byteLength;
    if (actualTotal > MAX_ZIP_UNCOMPRESSED_BYTES) {
      throw new Error(`OOXML archive actual inflated size exceeded ${MAX_ZIP_UNCOMPRESSED_BYTES} bytes.`);
    }
  }
  return files;
}

function decodeXmlEntities(s: string): string {
  return s
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#x([0-9a-fA-F]+);/g, (_, hex) => String.fromCodePoint(Number.parseInt(hex, 16)))
    .replace(/&#(\d+);/g, (_, dec) => String.fromCodePoint(Number.parseInt(dec, 10)))
    .replace(/&amp;/g, "&");
}

function getAttr(tagAttrs: string, name: string): string | undefined {
  const re = new RegExp(`(?:^|\\s)(?:[A-Za-z0-9_]+:)?${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`);
  const m = re.exec(tagAttrs);
  return m ? decodeXmlEntities(m[1] ?? m[2] ?? "") : undefined;
}

/** Resolve an OOXML relationship `Target` relative to `baseDir` (e.g. `xl/`) with POSIX `..` normalization (RT-04!). */
function resolveOoxmlTarget(target: string, baseDir = "xl"): string | null {
  let clean = target.replace(/\\/g, "/").trim();
  if (!clean) return null;
  const isAbs = clean.startsWith("/");
  const combined = isAbs ? clean.slice(1) : `${baseDir}/${clean}`;
  const parts: string[] = [];
  for (const seg of combined.split("/")) {
    if (!seg || seg === ".") continue;
    if (seg === "..") {
      if (parts.length === 0) return null; // Reject path escape!
      parts.pop();
    } else {
      parts.push(seg);
    }
  }
  return parts.join("/");
}

export function parseNumFmtScale(fmtCode: string | undefined): { scale: bigint; isPercent: boolean } {
  if (!fmtCode) return { scale: 1n, isPercent: false };
  const pos = fmtCode.split(";")[0] ?? fmtCode;
  const stripped = pos.replace(/"[^"]*"/g, "");
  const isPercent = stripped.includes("%");
  const trailingCommas = /[0#?][,]+(?![0#?])/.exec(stripped);
  if (trailingCommas) {
    const commas = trailingCommas[0].length - 1;
    if (commas === 1) return { scale: 1_000n, isPercent };
    if (commas === 2) return { scale: 1_000_000n, isPercent };
    if (commas >= 3) return { scale: 1_000_000_000n, isPercent };
  }
  return { scale: 1n, isPercent };
}

const BUILTIN_PERCENT_FMT_IDS = new Set([9, 10]);

// RT-04 & RT-16: Support optional XML namespace prefix `<x:si>` AND strip `<rPh>...</rPh>` phonetic runs!
function parseSharedStrings(xml: string): string[] {
  const out: string[] = [];
  const siRe = /<(?:[A-Za-z0-9_]+:)?si\b[^>]*>([\s\S]*?)<\/(?:[A-Za-z0-9_]+:)?si>/g;
  let m: RegExpExecArray | null;
  while ((m = siRe.exec(xml)) !== null) {
    const inner = m[1]!.replace(/<(?:[A-Za-z0-9_]+:)?rPh\b[^>]*>[\s\S]*?<\/(?:[A-Za-z0-9_]+:)?rPh>/g, "");
    let text = "";
    const tRe = /<(?:[A-Za-z0-9_]+:)?t\b[^>]*>([\s\S]*?)<\/(?:[A-Za-z0-9_]+:)?t>/g;
    let tm: RegExpExecArray | null;
    while ((tm = tRe.exec(inner)) !== null) {
      text += decodeXmlEntities(tm[1]!);
    }
    out.push(text);
  }
  return out;
}

// RT14-01: Built-in OOXML date/time format IDs (14..22, 45..47) + custom format code detector!
const BUILTIN_DATE_FMT_IDS = new Set([14, 15, 16, 17, 18, 19, 20, 21, 22, 45, 46, 47]);

function isDateFormatCode(code: string | undefined): boolean {
  if (!code) return false;
  // Strip quoted string literals, escaped chars, and bracketed locale/color tokens
  const stripped = code
    .replace(/"[^"]*"/g, "")
    .replace(/\\./g, "")
    .replace(/\[[^\]]*\]/g, "");
  return /(?:yyyy|yy|mm|dd|hh|ss|am\/pm)/i.test(stripped) && !/[#0]/.test(stripped);
}

function parseStyles(xml: string): { xfToFmt: Map<number, { fmt?: string; isPercent: boolean; isDate: boolean; scale: bigint }> } {
  const customFmts = new Map<number, string>();
  const nfRe = /<(?:[A-Za-z0-9_]+:)?numFmt\b([^>]*)\/?>/g;
  let m: RegExpExecArray | null;
  while ((m = nfRe.exec(xml)) !== null) {
    const id = Number.parseInt(getAttr(m[1]!, "numFmtId") ?? "", 10);
    const code = getAttr(m[1]!, "formatCode");
    if (Number.isFinite(id) && code) customFmts.set(id, code);
  }

  const xfToFmt = new Map<number, { fmt?: string; isPercent: boolean; isDate: boolean; scale: bigint }>();
  const cellXfsMatch = /<(?:[A-Za-z0-9_]+:)?cellXfs\b[^>]*>([\s\S]*?)<\/(?:[A-Za-z0-9_]+:)?cellXfs>/.exec(xml);
  if (cellXfsMatch) {
    const xfRe = /<(?:[A-Za-z0-9_]+:)?xf\b([^>]*)(?:\/>|>[\s\S]*?<\/(?:[A-Za-z0-9_]+:)?xf>)/g;
    let idx = 0;
    let xm: RegExpExecArray | null;
    while ((xm = xfRe.exec(cellXfsMatch[1]!)) !== null) {
      const fmtId = Number.parseInt(getAttr(xm[1]!, "numFmtId") ?? "0", 10);
      const code = customFmts.get(fmtId);
      const parsed = parseNumFmtScale(code);
      xfToFmt.set(idx++, {
        fmt: code,
        scale: parsed.scale,
        isPercent: parsed.isPercent || BUILTIN_PERCENT_FMT_IDS.has(fmtId),
        isDate: BUILTIN_DATE_FMT_IDS.has(fmtId) || isDateFormatCode(code),
      });
    }
  }
  return { xfToFmt };
}

function parseWorkbookMeta(workbookXml: string, relsXml: string): {
  sheets: Array<{ name: string; target: string; hidden: boolean }>;
  definedNames: Map<string, string>;
  localDefinedNames: Map<number, Map<string, string>>;
} {
  const relMap = new Map<string, string>();
  const relRe = /<(?:[A-Za-z0-9_]+:)?Relationship\b([^>]*)\/?>/g;
  let rm: RegExpExecArray | null;
  while ((rm = relRe.exec(relsXml)) !== null) {
    const id = getAttr(rm[1]!, "Id");
    const target = getAttr(rm[1]!, "Target");
    if (id && target) {
      const resolved = resolveOoxmlTarget(target, "xl");
      if (resolved) relMap.set(id, resolved);
    }
  }

  const sheets: Array<{ name: string; target: string; hidden: boolean }> = [];
  const shRe = /<(?:[A-Za-z0-9_]+:)?sheet\b([^>]*)\/?>/g;
  let sm: RegExpExecArray | null;
  while ((sm = shRe.exec(workbookXml)) !== null) {
    const name = getAttr(sm[1]!, "name") ?? `Sheet${sheets.length + 1}`;
    const rid = getAttr(sm[1]!, "id"); // matches r:id or id
    const state = getAttr(sm[1]!, "state");
    const target = (rid ? relMap.get(rid) : undefined) ?? `xl/worksheets/sheet${sheets.length + 1}.xml`;
    sheets.push({ name, target, hidden: state === "hidden" || state === "veryHidden" });
  }

  const definedNames = new Map<string, string>();
  const localDefinedNames = new Map<number, Map<string, string>>();
  const dnRe = /<(?:[A-Za-z0-9_]+:)?definedName\b([^>]*)>([\s\S]*?)<\/(?:[A-Za-z0-9_]+:)?definedName>/g;
  let dm: RegExpExecArray | null;
  while ((dm = dnRe.exec(workbookXml)) !== null) {
    const name = getAttr(dm[1]!, "name");
    const localSheetIdRaw = getAttr(dm[1]!, "localSheetId");
    const expr = decodeXmlEntities(dm[2]!.trim());
    if (name && expr && !name.startsWith("_xlnm.")) {
      // RT18-07: Separate sheet-scoped `localSheetId` defined names from workbook-global defined names!
      if (localSheetIdRaw !== undefined && /^\d+$/.test(localSheetIdRaw.trim())) {
        const sid = Number.parseInt(localSheetIdRaw.trim(), 10);
        const m = localDefinedNames.get(sid) ?? new Map<string, string>();
        m.set(name.toLowerCase(), expr);
        localDefinedNames.set(sid, m);
      } else {
        definedNames.set(name, expr);
      }
    }
  }

  return { sheets, definedNames, localDefinedNames };
}

function parseSharedRefBounds(ref: string | undefined): { c1: number; r1: number; c2: number; r2: number } | undefined {
  if (!ref) return undefined;
  const parts = ref.split(":");
  const a = parseCellRef(parts[0] ?? "");
  const b = parseCellRef(parts[1] ?? parts[0] ?? "");
  if (!a || !b) return undefined;
  return {
    c1: Math.min(a.col, b.col),
    r1: Math.min(a.row, b.row),
    c2: Math.max(a.col, b.col),
    r2: Math.max(a.row, b.row),
  };
}

function parseWorksheetXml(
  sheetName: string,
  hidden: boolean,
  xml: string,
  sharedStrings: string[],
  xfToFmt: Map<number, { fmt?: string; isPercent: boolean; isDate: boolean; scale: bigint }>,
): { sheet: XlsxSheetModel; hiddenRows: Set<number> } {
  const cells = new Map<string, XlsxCellModel>();
  const hiddenRows = new Set<number>();
  let maxRow = 0;
  let maxCol = 0;

  const sharedMasters = new Map<
    string,
    { formula: string; row: number; col: number; bounds?: { c1: number; r1: number; c2: number; r2: number } }
  >();

  const rowTagRe = /<(?:[A-Za-z0-9_]+:)?row\b([^>]*)>/g;
  let rowm: RegExpExecArray | null;
  while ((rowm = rowTagRe.exec(xml)) !== null) {
    const rNum = Number.parseInt(getAttr(rowm[1]!, "r") ?? "0", 10);
    if (getAttr(rowm[1]!, "hidden") === "1" && rNum > 0) {
      hiddenRows.add(rNum);
    }
  }

  const cellRe = /<(?:[A-Za-z0-9_]+:)?c\b([^>]*)(?:\/>|>([\s\S]*?)<\/(?:[A-Za-z0-9_]+:)?c>)/g;
  let cm: RegExpExecArray | null;
  while ((cm = cellRe.exec(xml)) !== null) {
    const attrs = cm[1]!;
    const body = cm[2] ?? "";
    const addr = getAttr(attrs, "r");
    if (!addr) continue;
    const coord = parseCellRef(addr);
    if (!coord) continue;

    if (coord.row > maxRow) maxRow = coord.row;
    if (coord.col > maxCol) maxCol = coord.col;

    const cellType = getAttr(attrs, "t");
    const styleIdx = Number.parseInt(getAttr(attrs, "s") ?? "-1", 10);
    const fmtInfo = xfToFmt.get(styleIdx);

    const fMatch = /<(?:[A-Za-z0-9_]+:)?f\b([^>]*)>([\s\S]*?)<\/(?:[A-Za-z0-9_]+:)?f>|<(?:[A-Za-z0-9_]+:)?f\b([^>]*)\/>/.exec(body);
    const vMatch = /<(?:[A-Za-z0-9_]+:)?v\b[^>]*>([\s\S]*?)<\/(?:[A-Za-z0-9_]+:)?v>/.exec(body);
    const isMatch = /<(?:[A-Za-z0-9_]+:)?is\b[^>]*>[\s\S]*?<(?:[A-Za-z0-9_]+:)?t\b[^>]*>([\s\S]*?)<\/(?:[A-Za-z0-9_]+:)?t>[\s\S]*?<\/(?:[A-Za-z0-9_]+:)?is>/.exec(body);

    let formula: string | undefined;
    if (fMatch) {
      const fAttrs = fMatch[1] ?? fMatch[3] ?? "";
      const fBody = fMatch[2] ? decodeXmlEntities(fMatch[2].trim()) : "";
      const fType = getAttr(fAttrs, "t");
      const si = getAttr(fAttrs, "si");
      if (fType === "shared" && si !== undefined) {
        if (fBody) {
          sharedMasters.set(si, {
            formula: fBody,
            row: coord.row,
            col: coord.col,
            bounds: parseSharedRefBounds(getAttr(fAttrs, "ref")),
          });
          formula = "=" + fBody;
        } else {
          const master = sharedMasters.get(si);
          // RT-16: Enforce shared-formula `ref` bounds when present!
          const inBounds =
            !master?.bounds ||
            (coord.col >= master.bounds.c1 &&
              coord.col <= master.bounds.c2 &&
              coord.row >= master.bounds.r1 &&
              coord.row <= master.bounds.r2);
          if (master && inBounds) {
            formula = "=" + shiftFormulaRelative(master.formula, coord.row - master.row, coord.col - master.col);
          }
        }
      } else if (fBody) {
        formula = fBody.startsWith("=") ? fBody : "=" + fBody;
      }
    }

    let rawType: XlsxCellModel["rawType"] = "empty";
    let cachedValue: number | string | boolean | null = null;
    let valueMicro: bigint | undefined;

    if (cellType === "s" && vMatch) {
      const sIdx = Number.parseInt(vMatch[1]!.trim(), 10);
      cachedValue = sharedStrings[sIdx] ?? "";
      rawType = formula ? "formula" : "string";
    } else if (cellType === "inlineStr" && isMatch) {
      cachedValue = decodeXmlEntities(isMatch[1]!);
      rawType = "string";
    } else if (cellType === "str" && vMatch) {
      cachedValue = decodeXmlEntities(vMatch[1]!);
      rawType = formula ? "formula" : "string";
    } else if (cellType === "b" && vMatch) {
      cachedValue = vMatch[1]!.trim() === "1";
      rawType = formula ? "formula" : "boolean";
    } else if (cellType === "e" && vMatch) {
      cachedValue = decodeXmlEntities(vMatch[1]!.trim());
      rawType = "error";
    } else if (vMatch) {
      // RT-16: Do NOT coerce whitespace-only `<v>   </v>` to `0`!
      const vTrim = vMatch[1]!.trim();
      if (vTrim.length > 0) {
        const num = Number(vTrim);
        if (Number.isFinite(num)) {
          cachedValue = num;
          valueMicro = numberToMicro(num);
          rawType = formula ? "formula" : "number";
        } else {
          cachedValue = decodeXmlEntities(vTrim);
          rawType = formula ? "formula" : "string";
        }
      } else if (formula) {
        rawType = "formula";
      }
    } else if (formula) {
      rawType = "formula";
    }

    cells.set(addr.toUpperCase(), {
      sheet: sheetName,
      address: addr.toUpperCase(),
      row: coord.row,
      col: coord.col,
      rawType,
      formula,
      cachedValue,
      valueMicro,
      numFmt: fmtInfo?.fmt,
      numFmtScale: fmtInfo?.scale ?? 1n,
      isPercentFmt: fmtInfo?.isPercent ?? false,
      isDateFmt: fmtInfo?.isDate ?? false,
      staleCheckStatus: rawType === "error" ? "EVAL_ERROR" : formula ? "OK" : "N/A",
    });
  }

  const labelsByRow = new Map<number, string>();
  const headersByCol = new Map<number, string>();

  for (let r = 1; r <= maxRow; r++) {
    for (let c = 1; c <= Math.min(3, maxCol); c++) {
      const cell = cells.get(formatCellAddress(c, r));
      if (cell && cell.rawType === "string" && typeof cell.cachedValue === "string" && cell.cachedValue.trim()) {
        labelsByRow.set(r, cell.cachedValue.trim());
        break;
      }
    }
  }

  for (let r = 1; r <= Math.min(6, maxRow); r++) {
    const rowHeaders: Array<[number, string]> = [];
    for (let c = 2; c <= maxCol; c++) {
      const cell = cells.get(formatCellAddress(c, r));
      if (cell && cell.rawType === "string" && typeof cell.cachedValue === "string" && cell.cachedValue.trim()) {
        rowHeaders.push([c, cell.cachedValue.trim()]);
      }
    }
    if (rowHeaders.length >= 1) {
      for (const [c, h] of rowHeaders) headersByCol.set(c, h);
      if (rowHeaders.length >= 2) break;
    }
  }

  for (const cell of cells.values()) {
    cell.rowLabel = labelsByRow.get(cell.row);
    cell.colHeader = headersByCol.get(cell.col);
  }

  return {
    sheet: { name: sheetName, hidden, rowCount: maxRow, colCount: maxCol, cells, headersByCol, labelsByRow, hiddenRows },
    hiddenRows,
  };
}

function runEvaluatorAndAudits(
  fileName: string,
  sha256Hex: string,
  sheets: XlsxSheetModel[],
  hiddenRowsBySheet: Map<string, Set<number>>,
  definedNames: Map<string, string>,
  localDefinedNames: Map<number, Map<string, string>> = new Map(),
): XlsxWorkbookModel {
  const sheetByName = new Map<string, XlsxSheetModel>();
  const sheetByLower = new Map<string, XlsxSheetModel>();
  const sheetIdxByLower = new Map<string, number>();
  for (let i = 0; i < sheets.length; i++) {
    const s = sheets[i]!;
    sheetByName.set(s.name, s);
    sheetByLower.set(s.name.toLowerCase(), s);
    sheetIdxByLower.set(s.name.toLowerCase(), i);
  }
  const definedNamesLower = new Map<string, string>();
  for (const [k, v] of definedNames.entries()) definedNamesLower.set(k.toLowerCase(), v);

  const memo = new Map<string, EvalResult>();
  const visiting = new Set<string>();

  // RT7-01 & RT7-02: Static Tarjan SCC cycle detection on workbook formula AST graph BEFORE evaluation!
  // Flags ONLY true cycle members (SCC size >= 2 or self-loop), including cycles hidden inside IFERROR / untaken IF branches,
  // while NEVER falsely flagging downstream non-cyclic dependent cells!
  const formulaNodeSet = new Set<string>();
  const depGraph = new Map<string, Set<string>>();
  for (const s of sheets) {
    for (const c of s.cells.values()) {
      if (c.formula) formulaNodeSet.add(`${s.name}!${c.address}`);
    }
  }
  for (const s of sheets) {
    for (const c of s.cells.values()) {
      if (!c.formula) continue;
      const u = `${s.name}!${c.address}`;
      const precs = extractFormulaPrecedents(c.formula, s.name, 512);
      const edges = new Set<string>();
      for (const p of precs) {
        const v = `${p.sheet}!${p.address}`;
        if (formulaNodeSet.has(v)) edges.add(v);
      }
      depGraph.set(u, edges);
    }
  }

  const cyclicCellPath = new Map<string, string>();
  {
    let nextIdx = 0;
    const indexMap = new Map<string, number>();
    const lowLink = new Map<string, number>();
    const onStack = new Set<string>();
    const stack: string[] = [];

    const strongConnect = (v: string): void => {
      indexMap.set(v, nextIdx);
      lowLink.set(v, nextIdx);
      nextIdx++;
      stack.push(v);
      onStack.add(v);

      for (const w of depGraph.get(v) ?? []) {
        if (!indexMap.has(w)) {
          strongConnect(w);
          lowLink.set(v, Math.min(lowLink.get(v)!, lowLink.get(w)!));
        } else if (onStack.has(w)) {
          lowLink.set(v, Math.min(lowLink.get(v)!, indexMap.get(w)!));
        }
      }

      if (lowLink.get(v) === indexMap.get(v)) {
        const scc: string[] = [];
        while (true) {
          const w = stack.pop()!;
          onStack.delete(w);
          scc.push(w);
          if (w === v) break;
        }
        const isSelfLoop = scc.length === 1 && (depGraph.get(scc[0]!)?.has(scc[0]!) ?? false);
        if (scc.length >= 2 || isSelfLoop) {
          const ordered = [...scc].sort();
          const chain = `${ordered.join(" -> ")} -> ${ordered[0]!}`;
          for (const node of ordered) cyclicCellPath.set(node, chain);
        }
      }
    };

    for (const node of formulaNodeSet) {
      if (!indexMap.has(node)) strongConnect(node);
    }
  }

  function getCellEval(sheetName: string, col: number, row: number): EvalResult {
    // RT18-07: Case-insensitive sheet lookup matching Excel semantics (`data!B2` -> `Data`)!
    const sheet = sheetByName.get(sheetName) ?? sheetByLower.get(sheetName.toLowerCase());
    if (!sheet) return { status: "ERROR", errorCode: "#REF!" };
    const canonSheet = sheet.name;
    const addr = formatCellAddress(col, row);
    const key = `${canonSheet}!${addr}`;
    if (cyclicCellPath.has(key)) {
      return { status: "ERROR", errorCode: "#REF!", reason: `Circular reference: ${cyclicCellPath.get(key)!}` };
    }
    const cached = memo.get(key);
    if (cached) return cached;
    if (visiting.has(key)) {
      const stackArr = [...visiting];
      const startIdx = stackArr.indexOf(key);
      const cycleChain = [...stackArr.slice(Math.max(0, startIdx)), key].join(" -> ");
      return { status: "ERROR", errorCode: "#REF!", reason: `Circular reference: ${cycleChain}` };
    }

    const cell = sheet.cells.get(addr);
    if (!cell || cell.rawType === "empty") {
      return { status: "OK", value: null };
    }
    if (cell.rawType === "error") {
      return { status: "ERROR", errorCode: String(cell.cachedValue ?? "#ERROR!") };
    }
    if (!cell.formula) {
      return { status: "OK", value: cell.cachedValue ?? null };
    }

    visiting.add(key);
    const curSheetIdx = sheetIdxByLower.get(canonSheet.toLowerCase());
    const ctx: EvalContext = {
      currentSheet: canonSheet,
      currentRow: row,
      currentCol: col,
      getCellValue: getCellEval,
      isRowHidden: (s, r) => {
        const sh = sheetByName.get(s) ?? sheetByLower.get(s.toLowerCase());
        return sh ? (hiddenRowsBySheet.get(sh.name)?.has(r) ?? false) : false;
      },
      isCellFormulaSubtotal: (s, c, r) => {
        const target = (sheetByName.get(s) ?? sheetByLower.get(s.toLowerCase()))?.cells.get(formatCellAddress(c, r));
        if (!target?.formula) return false;
        const stripped = target.formula.replace(/"(?:""|[^"])*"/g, '""');
        return /\b(?:LEGACY\.)?(?:SUBTOTAL|AGGREGATE)(?:_ADD)?\s*\(/i.test(stripped);
      },
      isCellFormula: (s, c, r) => {
        const target = (sheetByName.get(s) ?? sheetByLower.get(s.toLowerCase()))?.cells.get(formatCellAddress(c, r));
        return Boolean(target?.formula);
      },
      isDateCell: (s, c, r) => {
        const target = (sheetByName.get(s) ?? sheetByLower.get(s.toLowerCase()))?.cells.get(formatCellAddress(c, r));
        return Boolean(target?.isDateFmt);
      },
      getCellFormula: (s, c, r) => {
        const target = (sheetByName.get(s) ?? sheetByLower.get(s.toLowerCase()))?.cells.get(formatCellAddress(c, r));
        return target?.formula;
      },
      resolveDefinedName: (name) => {
        const lower = name.toLowerCase();
        if (curSheetIdx !== undefined) {
          const localVal = localDefinedNames.get(curSheetIdx)?.get(lower);
          if (localVal !== undefined) return localVal;
        }
        return definedNamesLower.get(lower);
      },
      getSheetIndex: (s) => {
        const idx = sheetIdxByLower.get(s.toLowerCase());
        return idx !== undefined ? idx + 1 : undefined;
      },
      getSheetCount: () => sheets.length,
    };
    const res = evaluateFormula(cell.formula, ctx);
    visiting.delete(key);
    // RT7-01: Downstream non-cyclic cell depending on a cycle gets a clean non-cycle error (never poisoned as Circular reference!)
    const finalRes: EvalResult =
      res.status === "ERROR" && res.reason?.startsWith("Circular reference") && !cyclicCellPath.has(key)
        ? { status: "ERROR", errorCode: "#REF!", reason: "Depends on circular reference" }
        : res;
    memo.set(key, finalRes);
    return finalRes;
  }

  const findings: XlsxStructuralFinding[] = [];
  let findingSeq = 1;
  let unsupportedFormulaCount = 0;

  for (const sheet of sheets) {
    for (const cell of sheet.cells.values()) {
      if (cell.rawType === "error") {
        cell.staleCheckStatus = "EVAL_ERROR";
        findings.push({
          id: `XLSX-${findingSeq++}`,
          kind: "FORMULA_ERROR",
          severity: "RED",
          sheet: sheet.name,
          address: cell.address,
          rowLabel: cell.rowLabel ?? cell.address,
          formula: cell.formula,
          title: `Excel error ${String(cell.cachedValue)} at ${sheet.name}!${cell.address}`,
          detail: `Cell evaluates to ${String(cell.cachedValue)} (broken reference or invalid calculation).`,
        });
        continue;
      }

      if (!cell.formula) continue;
      // v1.7.0 / RT25-17: Flag volatile functions & track non-deterministic random calls to avoid false STALE_CACHED_VALUE!
      const volatiles = findVolatileFunctionsInFormula(cell.formula);
      const isNonDeterministicRandom = volatiles.some((v) => v === "RAND" || v === "RANDBETWEEN" || v === "RANDARRAY");
      if (!sheet.hidden) {
        if (volatiles.length > 0) {
          findings.push({
            id: `XLSX-${findingSeq++}`,
            kind: "VOLATILE_FUNCTION",
            severity: "AMBER",
            sheet: sheet.name,
            address: cell.address,
            rowLabel: cell.rowLabel ?? cell.address,
            formula: cell.formula,
            title: `Volatile function (${volatiles.join(", ")}) at ${sheet.name}!${cell.address}`,
            detail: `Formula ${cell.formula} uses volatile function(s) ${volatiles.join(", ")} which recalculate silently on every workbook open.`,
          });
        }
        const plugs = findEmbeddedPlugConstants(cell.formula);
        if (plugs.length > 0) {
          findings.push({
            id: `XLSX-${findingSeq++}`,
            kind: "MAGIC_CONSTANT_IN_FORMULA",
            severity: "AMBER",
            sheet: sheet.name,
            address: cell.address,
            rowLabel: cell.rowLabel ?? cell.address,
            formula: cell.formula,
            title: `Embedded hardcoded plug (${plugs.join(", ")}) in formula at ${sheet.name}!${cell.address}`,
            detail: `Formula ${cell.formula} adds/subtracts hardcoded constant(s) ${plugs.join(", ")} directly inside a cell-referencing formula — verify this is not an undocumented manual plug.`,
          });
        }
      }

      const cellKey = `${sheet.name}!${cell.address}`;
      const evalRes = getCellEval(sheet.name, cell.col, cell.row);

      if (cyclicCellPath.has(cellKey)) {
        cell.staleCheckStatus = "EVAL_ERROR";
        findings.push({
          id: `XLSX-${findingSeq++}`,
          kind: "CIRCULAR_REFERENCE",
          severity: "RED",
          sheet: sheet.name,
          address: cell.address,
          rowLabel: cell.rowLabel ?? cell.address,
          formula: cell.formula,
          title: `Circular reference at ${sheet.name}!${cell.address}`,
          detail: `Circular reference: ${cyclicCellPath.get(cellKey)!} in formula ${cell.formula}.`,
        });
      } else if (evalRes.status === "UNSUPPORTED") {
        cell.staleCheckStatus = "STALE_CHECK_UNSUPPORTED";
        unsupportedFormulaCount++;
      } else if (evalRes.status === "ERROR") {
        cell.staleCheckStatus = "EVAL_ERROR";
        findings.push({
          id: `XLSX-${findingSeq++}`,
          kind: "FORMULA_ERROR",
          severity: "RED",
          sheet: sheet.name,
          address: cell.address,
          rowLabel: cell.rowLabel ?? cell.address,
          formula: cell.formula,
          title: `Formula error ${evalRes.errorCode ?? "#ERROR"} at ${sheet.name}!${cell.address}`,
          detail: evalRes.reason
            ? `${evalRes.reason} in formula ${cell.formula}.`
            : `Formula ${cell.formula} evaluated to ${evalRes.errorCode ?? "error"}.`,
        });
      } else {
        cell.evaluatedValue = evalRes.value ?? null;
        if (typeof evalRes.value === "number" && Number.isFinite(evalRes.value)) {
          const evalMicro = numberToMicro(evalRes.value);
          if (cell.cachedValue === null || cell.cachedValue === undefined) {
            cell.valueMicro = evalMicro;
            cell.staleCheckStatus = "OK";
          } else if (isNonDeterministicRandom) {
            // RT25-17: Preserve cachedValue & avoid false RED STALE_CACHED_VALUE on RAND/RANDBETWEEN/RANDARRAY (AMBER VOLATILE_FUNCTION already emitted!)
            cell.staleCheckStatus = "OK";
          } else if (typeof cell.cachedValue === "number") {
            const diff = Math.abs(cell.cachedValue - evalRes.value);
            const eps = Math.max(1e-6, Math.abs(evalRes.value) * 1e-9);
            if (diff > eps) {
              cell.staleCheckStatus = "STALE_CACHE";
              const cachedMicro = numberToMicro(cell.cachedValue);
              findings.push({
                id: `XLSX-${findingSeq++}`,
                kind: "STALE_CACHED_VALUE",
                severity: "RED",
                sheet: sheet.name,
                address: cell.address,
                rowLabel: cell.rowLabel ?? cell.address,
                formula: cell.formula,
                title: `Stale cached value at ${sheet.name}!${cell.address} (${cell.rowLabel ?? ""})`,
                detail: `Cached <v> is ${formatMicroMoney(cachedMicro)} but formula ${cell.formula} evaluates to ${formatMicroMoney(evalMicro)}.`,
                expectedValueMicro: evalMicro,
                actualValueMicro: cachedMicro,
                deltaMicro: cachedMicro - evalMicro,
              });
              cell.valueMicro = evalMicro;
            }
          }
        } else if (
          (typeof evalRes.value === "string" || typeof evalRes.value === "boolean") &&
          cell.cachedValue !== null &&
          cell.cachedValue !== undefined &&
          cell.cachedValue !== evalRes.value
        ) {
          // RT12-07: Flag stale/tampered cached results on string & boolean formulas (LEFT/CONCAT/IF/AND/XOR)!
          cell.staleCheckStatus = "STALE_CACHE";
          findings.push({
            id: `XLSX-${findingSeq++}`,
            kind: "STALE_CACHED_VALUE",
            severity: "RED",
            sheet: sheet.name,
            address: cell.address,
            rowLabel: cell.rowLabel ?? cell.address,
            formula: cell.formula,
            title: `Stale cached value at ${sheet.name}!${cell.address} (${cell.rowLabel ?? ""})`,
            detail: `Cached <v> is "${String(cell.cachedValue)}" but formula ${cell.formula} evaluates to "${String(evalRes.value)}".`,
          });
        }
      }
    }
  }

  for (const sheet of sheets) {
    if (sheet.hidden) continue;

    for (const cell of sheet.cells.values()) {
      if (!cell.formula) continue;
      const sumRanges = extractSumRanges(cell.formula, sheet.name);
      for (const rng of sumRanges) {
        if (rng.sheet !== sheet.name) continue;
        if (rng.startCol === rng.endCol && rng.startCol === cell.col && rng.endRow < cell.row - 1) {
          const skippedCells: XlsxCellModel[] = [];
          for (let r = rng.endRow + 1; r < cell.row; r++) {
            const candidate = sheet.cells.get(formatCellAddress(cell.col, r));
            if (candidate && candidate.valueMicro !== undefined && candidate.valueMicro !== 0n) {
              skippedCells.push(candidate);
            }
          }
          if (skippedCells.length > 0) {
            const skippedSum = skippedCells.reduce((acc, sc) => acc + (sc.valueMicro ?? 0n), 0n);
            const addrs = skippedCells.map((sc) => `${sc.address} (${sc.rowLabel ?? formatMicroMoney(sc.valueMicro!)})`).join(", ");
            findings.push({
              id: `XLSX-${findingSeq++}`,
              kind: "SKIPPED_TRAILING_ROW",
              severity: "RED",
              sheet: sheet.name,
              address: cell.address,
              rowLabel: cell.rowLabel ?? cell.address,
              formula: cell.formula,
              title: `SUM skips trailing row(s) at ${sheet.name}!${cell.address}`,
              detail: `Formula ${cell.formula} ends at row ${rng.endRow}, silently omitting ${addrs} (omitted total: ${formatMicroMoney(skippedSum)}).`,
              expectedValueMicro: (cell.valueMicro ?? 0n) + skippedSum,
              actualValueMicro: cell.valueMicro,
              deltaMicro: -skippedSum,
            });
          }
        }

        if (rng.fn === "SUM" && rng.startCol === rng.endCol) {
          for (let r = rng.startRow; r <= rng.endRow; r++) {
            const inner = sheet.cells.get(formatCellAddress(rng.startCol, r));
            if (!inner?.formula) continue;
            const innerSums = extractSumRanges(inner.formula, sheet.name);
            const overlaps = innerSums.some(
              (ir) =>
                ir.sheet === sheet.name &&
                ir.startCol === rng.startCol &&
                ir.startRow >= rng.startRow &&
                ir.endRow <= rng.endRow &&
                !(ir.startRow === r && ir.endRow === r),
            );
            if (overlaps) {
              findings.push({
                id: `XLSX-${findingSeq++}`,
                kind: "DOUBLE_COUNTED_SUBTOTAL",
                severity: "RED",
                sheet: sheet.name,
                address: cell.address,
                rowLabel: cell.rowLabel ?? cell.address,
                formula: cell.formula,
                title: `Double-counted subtotal inside ${sheet.name}!${cell.address}`,
                detail: `${cell.formula} includes subtotal cell ${inner.address} (${inner.formula}) AND its constituent rows — double-counting ${formatMicroMoney(inner.valueMicro ?? 0n)}.`,
                deltaMicro: inner.valueMicro,
              });
              break;
            }
          }
        }
      }
    }

    for (let r = 1; r <= sheet.rowCount; r++) {
      const rowNumericCells: XlsxCellModel[] = [];
      for (let c = 2; c <= sheet.colCount; c++) {
        const cell = sheet.cells.get(formatCellAddress(c, r));
        if (cell && (cell.rawType === "number" || cell.rawType === "formula") && cell.valueMicro !== undefined) {
          rowNumericCells.push(cell);
        }
      }
      if (rowNumericCells.length >= 3) {
        const formulaCells = rowNumericCells.filter((c) => c.formula);
        const hardcodedCells = rowNumericCells.filter((c) => !c.formula);

        if (formulaCells.length >= 2 && hardcodedCells.length >= 1 && hardcodedCells.length < formulaCells.length) {
          const sampleFormula = formulaCells[0]!.formula!;
          for (const hc of hardcodedCells) {
            findings.push({
              id: `XLSX-${findingSeq++}`,
              kind: "HARDCODED_OVERRIDE",
              severity: "RED",
              sheet: sheet.name,
              address: hc.address,
              rowLabel: hc.rowLabel ?? hc.address,
              title: `Hardcoded override in formula row at ${sheet.name}!${hc.address} (${hc.rowLabel ?? ""})`,
              detail: `Peer columns use formulas (e.g. ${sampleFormula}), but ${hc.address} contains a hardcoded literal ${formatMicroMoney(hc.valueMicro ?? 0n)}.`,
              actualValueMicro: hc.valueMicro,
            });
          }
        }

        if (formulaCells.length >= 3) {
          const sigCounts = new Map<string, XlsxCellModel[]>();
          for (const fc of formulaCells) {
            const sig = formulaToR1C1Signature(fc.formula!, fc.row, fc.col);
            if (!sigCounts.has(sig)) sigCounts.set(sig, []);
            sigCounts.get(sig)!.push(fc);
          }
          if (sigCounts.size > 1) {
            const sorted = [...sigCounts.entries()].sort((a, b) => b[1].length - a[1].length);
            const dominant = sorted[0]!;
            if (dominant[1].length >= 2) {
              for (const [, outliers] of sorted.slice(1)) {
                if (outliers.length === 1) {
                  const o = outliers[0]!;
                  // RT7-13: Do NOT let advisory AMBER VOLATILE_FUNCTION / MAGIC_CONSTANT findings suppress FORMULA_PATTERN_BREAK!
                  if (
                    findings.some(
                      (f) =>
                        f.sheet === sheet.name &&
                        f.address === o.address &&
                        f.kind !== "VOLATILE_FUNCTION" &&
                        f.kind !== "MAGIC_CONSTANT_IN_FORMULA",
                    )
                  ) {
                    continue;
                  }
                  findings.push({
                    id: `XLSX-${findingSeq++}`,
                    kind: "FORMULA_PATTERN_BREAK",
                    severity: "AMBER",
                    sheet: sheet.name,
                    address: o.address,
                    rowLabel: o.rowLabel ?? o.address,
                    formula: o.formula,
                    title: `Inconsistent formula pattern at ${sheet.name}!${o.address}`,
                    detail: `Formula ${o.formula} breaks the R1C1 pattern used by peer columns (${dominant[1][0]!.formula}).`,
                  });
                }
              }
            }
          }
        }
      }

      const label = sheet.labelsByRow.get(r) ?? "";
      if (/^(?:total|subtotal)\b/i.test(label) && rowNumericCells.length > 0) {
        const hasPeerFormula = rowNumericCells.some((c) => Boolean(c.formula));
        for (const hc of rowNumericCells) {
          if (hc.formula) continue;
          if (findings.some((f) => f.kind === "HARDCODED_OVERRIDE" && f.sheet === sheet.name && f.address === hc.address)) {
            continue;
          }
          let sumAbove = 0n;
          let countAbove = 0;
          for (let up = r - 1; up >= 1; up--) {
            const above = sheet.cells.get(formatCellAddress(hc.col, up));
            if (!above || above.valueMicro === undefined) break;
            if (/^total\b/i.test(sheet.labelsByRow.get(up) ?? "")) break;
            sumAbove += above.valueMicro;
            countAbove++;
          }
          if ((countAbove >= 2 && sumAbove !== hc.valueMicro) || hasPeerFormula) {
            findings.push({
              id: `XLSX-${findingSeq++}`,
              kind: "HARDCODED_OVERRIDE",
              severity: "RED",
              sheet: sheet.name,
              address: hc.address,
              rowLabel: label,
              title: `Hardcoded Total override at ${sheet.name}!${hc.address} (${label})`,
              detail:
                countAbove >= 2 && sumAbove !== hc.valueMicro
                  ? `"${label}" is hardcoded as ${formatMicroMoney(hc.valueMicro!)} instead of a formula, and disagrees with the ${countAbove} rows above (${formatMicroMoney(sumAbove)}, Δ ${formatMicroMoney(hc.valueMicro! - sumAbove)}).`
                  : `"${label}" is hardcoded as ${formatMicroMoney(hc.valueMicro!)} while peer column(s) use a formula.`,
              expectedValueMicro: countAbove >= 2 ? sumAbove : undefined,
              actualValueMicro: hc.valueMicro,
              deltaMicro: countAbove >= 2 ? hc.valueMicro! - sumAbove : undefined,
            });
          }
        }
      }
    }
  }

  return {
    fileName,
    sha256Hex,
    sheets,
    definedNames,
    structuralFindings: findings,
    unsupportedFormulaCount,
    warnings: unsupportedFormulaCount > 0
      ? [`${unsupportedFormulaCount} formula cell(s) use functions outside the MIT-safe subset and were honestly marked STALE_CHECK_UNSUPPORTED.`]
      : [],
  };
}

export async function parseXlsxBytes(bytes: Uint8Array, fileName = "model.xlsx"): Promise<XlsxWorkbookModel> {
  const sha256Hex = await sha256HexBytes(bytes);
  const files = unzipOoxmlBounded(bytes);

  const readEntry = (path: string): string => {
    const data = files[path];
    return data ? TEXT_DECODER.decode(data) : "";
  };

  const workbookXml = readEntry("xl/workbook.xml");
  const relsXml = readEntry("xl/_rels/workbook.xml.rels");
  if (!workbookXml) {
    throw new Error(`Invalid .xlsx archive '${fileName}': missing xl/workbook.xml.`);
  }

  const sharedStringsXml = readEntry("xl/sharedStrings.xml");
  const stylesXml = readEntry("xl/styles.xml");

  const sharedStrings = sharedStringsXml ? parseSharedStrings(sharedStringsXml) : [];
  const { xfToFmt } = stylesXml ? parseStyles(stylesXml) : { xfToFmt: new Map() };
  const { sheets: sheetMeta, definedNames, localDefinedNames } = parseWorkbookMeta(workbookXml, relsXml);

  const sheets: XlsxSheetModel[] = [];
  const hiddenRowsBySheet = new Map<string, Set<number>>();

  for (const sm of sheetMeta) {
    const sheetXml = readEntry(sm.target);
    if (!sheetXml) continue;
    const parsed = parseWorksheetXml(sm.name, sm.hidden, sheetXml, sharedStrings, xfToFmt);
    sheets.push(parsed.sheet);
    hiddenRowsBySheet.set(sm.name, parsed.hiddenRows);
  }

  return runEvaluatorAndAudits(fileName, sha256Hex, sheets, hiddenRowsBySheet, definedNames, localDefinedNames);
}

/** Parse CSV or TSV text cleanly (RT-16: uses `parseFinancialNumber()` so EU `"1.234,56"` & `"($1,200)"` work!). */
export async function parseCsvWorkbook(
  csvText: string,
  fileName = "data.csv",
  sheetName = "Sheet1",
): Promise<XlsxWorkbookModel> {
  const sha256Hex = await sha256HexBytes(new TextEncoder().encode(csvText));
  const lines = csvText.replace(/\r\n/g, "\n").replace(/\r/g, "\n").split("\n").filter((l) => l.trim().length > 0);
  // RT36-13: Honor `.tsv` extension & inspect first 10 non-empty lines so single-cell title banners never collapse TSV into column A!
  const delim = fileName.toLowerCase().endsWith(".tsv") || lines.slice(0, 10).some((l) => l.includes("\t")) ? "\t" : ",";

  const cells = new Map<string, XlsxCellModel>();
  const labelsByRow = new Map<number, string>();
  const headersByCol = new Map<number, string>();
  let maxCol = 0;

  for (let rIdx = 0; rIdx < lines.length; rIdx++) {
    const r = rIdx + 1;
    const cols = splitCsvLine(lines[rIdx]!, delim);
    if (cols.length > maxCol) maxCol = cols.length;
    for (let cIdx = 0; cIdx < cols.length; cIdx++) {
      const c = cIdx + 1;
      const raw = cols[cIdx]!.trim();
      if (!raw) continue;
      const addr = formatCellAddress(c, r);
      const isFormula = raw.startsWith("=");
      const parsedNum = !isFormula ? parseFinancialNumber(raw, { locale: "AUTO" }) : null;

      if (c === 1 && !parsedNum) labelsByRow.set(r, raw);
      if (r === 1 && c >= 2) headersByCol.set(c, raw);

      if (parsedNum) {
        const valMicro = parsedNum.isPercent ? parsedNum.valueMicro / 100n : parsedNum.valueMicro;
        const jsVal = Number(valMicro) / Number(DECIMAL_SCALE);
        // RT64-02: Preserve bps, currency, inline K/M/B/T suffix scaling, and zero-dash metadata from CSV tokens!
        const synthNumFmt = parsedNum.isBps
          ? '0.0" bps"'
          : parsedNum.currency
            ? `[$${parsedNum.currency}]${parsedNum.isPercent ? "0.0%" : "#,##0.00"}`
            : undefined;
        cells.set(addr, {
          sheet: sheetName,
          address: addr,
          row: r,
          col: c,
          rawType: "number",
          cachedValue: jsVal,
          valueMicro: valMicro,
          numFmt: synthNumFmt,
          numFmtScale: 1n,
          isPercentFmt: parsedNum.isPercent,
          isBpsFmt: parsedNum.isBps || undefined,
          inlineSuffixScaled: parsedNum.scaleMultiplier > 1n ? true : undefined,
          isZeroDash: parsedNum.isZeroDash || undefined,
          staleCheckStatus: "N/A",
        });
      } else {
        cells.set(addr, {
          sheet: sheetName,
          address: addr,
          row: r,
          col: c,
          rawType: isFormula ? "formula" : "string",
          formula: isFormula ? raw : undefined,
          cachedValue: isFormula ? null : raw,
          numFmtScale: 1n,
          isPercentFmt: false,
          staleCheckStatus: isFormula ? "OK" : "N/A",
        });
      }
    }
  }

  for (const cell of cells.values()) {
    cell.rowLabel = labelsByRow.get(cell.row);
    cell.colHeader = headersByCol.get(cell.col);
  }

  const sheet: XlsxSheetModel = {
    name: sheetName,
    hidden: false,
    rowCount: lines.length,
    colCount: maxCol,
    cells,
    headersByCol,
    labelsByRow,
  };
  return runEvaluatorAndAudits(fileName, sha256Hex, [sheet], new Map(), new Map());
}

function splitCsvLine(line: string, delim: string): string[] {
  const out: string[] = [];
  let cur = "";
  let inQ = false;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i]!;
    if (inQ) {
      if (ch === '"') {
        if (line[i + 1] === '"') {
          cur += '"';
          i++;
        } else {
          inQ = false;
        }
      } else {
        cur += ch;
      }
    } else if (ch === '"') {
      inQ = true;
    } else if (ch === delim) {
      out.push(cur);
      cur = "";
    } else {
      cur += ch;
    }
  }
  out.push(cur);
  return out;
}
