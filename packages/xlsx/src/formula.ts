/**
 * MIT-Safe Excel Formula Tokenizer, Recursive-Descent AST Parser,
 * 28-Function Financial Evaluator, Shared-Formula Relative-Offset Expander,
 * and R1C1 Structural Signature Normalizer (ZERO GPL dependencies!).
 *
 * Hardened against RT-11 & RT-16:
 *  - RT-11: Implements `COUNTIF` & `COUNTIFS`, Excel wildcard `*`/`?`/`~*`/`~?`/`~~` in `matchesCriteria`,
 *           mismatched-range `#VALUE!` guards in `SUMIFS`/`COUNTIFS`/`XLOOKUP`, and honest `UNSUPPORTED`
 *           when `XLOOKUP` passes non-zero `match_mode`/`search_mode`.
 *  - RT-16: `formulaToR1C1Signature` skips quoted sheet names (`'Q1'!B2`); strict Excel type semantics
 *           (`"10"=10` is `false`, `"abc">10` is `true`, `""+5` is `#VALUE!`); supports sheet names with `&`/`-` (`P&L!B2`).
 */

import type { XlsxStructuralFindingKind, XlsxWorkbookModel } from "@crossfoot/core";

export interface CellCoord {
  sheet?: string;
  /** RT83-13: Optional end sheet for 3D sheet-span references (`Sheet1:Sheet3!A1`). */
  sheetEnd?: string;
  col: number; // 1-indexed
  row: number; // 1-indexed
  colAbs: boolean;
  rowAbs: boolean;
}

export function colLetterToIndex(letters: string): number {
  let n = 0;
  const up = letters.toUpperCase();
  for (let i = 0; i < up.length; i++) {
    n = n * 26 + (up.charCodeAt(i) - 64);
  }
  return n;
}

export function indexToColLetter(col: number): string {
  let c = col;
  let out = "";
  while (c > 0) {
    const rem = (c - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    c = Math.floor((c - 1) / 26);
  }
  return out;
}

// RT12-02 + RT83-13: Allow Excel-escaped doubled apostrophes (`''`) inside quoted sheet names (`'O''Brien'!A1`) and 3D sheet spans (`Sheet1:Sheet3!A1`)!
const A1_RE = /^(?:(?:'((?:[^']|'')+)'|([A-Za-z0-9_.\u00A0&\- :]+))!)?(\$?)([A-Za-z]{1,3})(\$?)(\d+)$/;

export function parseCellRef(raw: string): CellCoord | null {
  const m = A1_RE.exec(raw.trim());
  if (!m) return null;
  const rawSheet = m[1] ? m[1].replace(/''/g, "'") : m[2];
  let sheet = rawSheet;
  let sheetEnd: string | undefined;
  if (rawSheet && rawSheet.includes(":")) {
    const colonIdx = rawSheet.indexOf(":");
    const left = rawSheet.slice(0, colonIdx).trim();
    const right = rawSheet.slice(colonIdx + 1).trim();
    if (!left || !right || right.includes(":")) return null;
    sheet = left;
    sheetEnd = right;
  }
  const col = colLetterToIndex(m[4]!);
  const row = Number.parseInt(m[6]!, 10);
  if (col < 1 || col > 16384 || row < 1 || row > 1048576) return null;
  return {
    sheet,
    ...(sheetEnd ? { sheetEnd } : {}),
    col,
    row,
    colAbs: m[3] === "$",
    rowAbs: m[5] === "$",
  };
}

export function formatCellAddress(col: number, row: number): string {
  return `${indexToColLetter(col)}${row}`;
}

export function shiftFormulaRelative(formula: string, dRow: number, dCol: number): string {
  if (dRow === 0 && dCol === 0) return formula;
  let out = "";
  let i = 0;
  while (i < formula.length) {
    const ch = formula[i]!;
    if (ch === '"') {
      out += ch;
      i++;
      while (i < formula.length) {
        out += formula[i]!;
        if (formula[i] === '"') {
          if (formula[i + 1] === '"') {
            out += '"';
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
    if (ch === "'") {
      out += ch;
      i++;
      while (i < formula.length) {
        out += formula[i]!;
        if (formula[i] === "'") {
          if (formula[i + 1] === "'") {
            out += "'";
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
    const prev = i > 0 ? formula[i - 1]! : "";
    if (!/[A-Za-z0-9_.]/.test(prev)) {
      const m = /^(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_(])/.exec(formula.slice(i));
      if (m) {
        const colAbs = m[1] === "$";
        const colIdx = colLetterToIndex(m[2]!);
        const rowAbs = m[3] === "$";
        const rowIdx = Number.parseInt(m[4]!, 10);
        if (colIdx >= 1 && colIdx <= 16384 && rowIdx >= 1 && rowIdx <= 1048576) {
          const newCol = colAbs ? colIdx : colIdx + dCol;
          const newRow = rowAbs ? rowIdx : rowIdx + dRow;
          if (newCol < 1 || newRow < 1) {
            out += "#REF!";
          } else {
            out += `${colAbs ? "$" : ""}${indexToColLetter(newCol)}${rowAbs ? "$" : ""}${newRow}`;
          }
          i += m[0].length;
          continue;
        }
      }
    }
    out += ch;
    i++;
  }
  return out;
}

/**
 * Convert formula at `(curRow, curCol)` into canonical R1C1 structural signature (RT-16: skips quoted sheet names!).
 */
export function formulaToR1C1Signature(formula: string, curRow: number, curCol: number): string {
  const clean = formula.trim().replace(/^=/, "");
  let out = "";
  let i = 0;
  while (i < clean.length) {
    const ch = clean[i]!;
    if (ch === '"') {
      out += '"STR"';
      i++;
      while (i < clean.length) {
        if (clean[i] === '"') {
          if (clean[i + 1] === '"') {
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
    // RT-16: Skip single-quoted sheet names (`'Q1'!B2`) verbatim so `'Q1'` is NOT mangled as cell ref `Q1`!
    if (ch === "'") {
      out += ch;
      i++;
      while (i < clean.length) {
        out += clean[i]!.toUpperCase();
        if (clean[i] === "'") {
          if (clean[i + 1] === "'") {
            out += "'";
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
    const prev = i > 0 ? clean[i - 1]! : "";
    if (!/[A-Za-z0-9_.]/.test(prev)) {
      const m = /^(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_(])/.exec(clean.slice(i));
      if (m) {
        const colAbs = m[1] === "$";
        const colIdx = colLetterToIndex(m[2]!);
        const rowAbs = m[3] === "$";
        const rowIdx = Number.parseInt(m[4]!, 10);
        if (colIdx >= 1 && colIdx <= 16384 && rowIdx >= 1 && rowIdx <= 1048576) {
          const rPart = rowAbs ? `R${rowIdx}` : `R[${rowIdx - curRow}]`;
          const cPart = colAbs ? `C${colIdx}` : `C[${colIdx - curCol}]`;
          out += `${rPart}${cPart}`;
          i += m[0].length;
          continue;
        }
      }
    }
    if (!/\s/.test(ch)) out += ch.toUpperCase();
    i++;
  }
  return out;
}

export type EvalScalar = number | string | boolean | null;

export interface ExcelLambdaClosure {
  params: string[];
  body: ExprNode;
  closureBindings?: Map<string, EvalResult>;
}

export interface EvalResult {
  status: "OK" | "UNSUPPORTED" | "ERROR";
  value?: EvalScalar;
  /** Optional 2D array value returned by matrix/regression/dynamic-array functions */
  matrix?: EvalScalar[][];
  /** Optional per-cell error codes inside a 2D array (keyed `"r,c"`, 0-indexed) (RT23-09) */
  matrixErrors?: Record<string, string>;
  /** Optional dynamic cell/range reference returned by OFFSET / INDIRECT */
  refNode?: { kind: "ref"; ref: CellCoord } | { kind: "range"; start: CellCoord; end: CellCoord };
  /** v3.5.0: First-class Excel 365 LAMBDA closure */
  lambda?: ExcelLambdaClosure;
  /** v3.5.0: Marks an omitted optional LAMBDA parameter for ISOMITTED() */
  isOmitted?: boolean;
  errorCode?: string;
  reason?: string;
}

export interface EvalContext {
  currentSheet: string;
  currentRow?: number;
  currentCol?: number;
  getCellValue: (sheet: string, col: number, row: number) => EvalResult;
  isCellFormulaSubtotal?: (sheet: string, col: number, row: number) => boolean;
  isCellFormula?: (sheet: string, col: number, row: number) => boolean;
  isDateCell?: (sheet: string, col: number, row: number) => boolean;
  getCellFormula?: (sheet: string, col: number, row: number) => string | undefined;
  isRowHidden?: (sheet: string, row: number) => boolean;
  resolveDefinedName?: (name: string) => string | undefined;
  getSheetIndex?: (sheetName: string) => number | undefined;
  getSheetCount?: () => number;
  /** Internal RT23-01 recursion & circular defined-name guard */
  _activeNames?: Set<string>;
  _refDepth?: number;
  /** RT25-02: Shared mutable evaluation step budget preventing branching LAMBDA / nested MAKEARRAY CPU DoS */
  _evalBudget?: { steps: number; limit: number };
  /** v3.4.0: Lexical variable bindings for Excel 365 `LET(...)` */
  _letBindings?: Map<string, EvalResult>;
  /** RT32-01: Google Sheets `ARRAYFORMULA(...)` elementwise array-broadcast context */
  _arrayContext?: boolean;
}

type TokKind = "NUM" | "STR" | "BOOL" | "ERR" | "IDENT" | "REF" | "OP" | "LPAREN" | "RPAREN" | "COMMA" | "COLON" | "EOF";
interface Token {
  kind: TokKind;
  value: string;
}

function tokenizeFormula(src: string): { tokens: Token[]; unsupportedReason?: string } {
  const s = src.trim().replace(/^=/, "");
  // RT78-02: Strip double-quoted string literals before checking for `[1]` external workbook refs so `INDIRECT("Data!R[1]C1",FALSE)` works!
  const unquoted = s.replace(/"(?:""|[^"])*"/g, '""');
  if (/\[\d+\]/.test(unquoted)) {
    return { tokens: [], unsupportedReason: "External workbook reference is not modeled." };
  }
  const tokens: Token[] = [];
  let i = 0;

  while (i < s.length) {
    const ch = s[i]!;
    if (/\s/.test(ch)) {
      i++;
      continue;
    }
    if (ch === '"') {
      i++;
      let str = "";
      while (i < s.length) {
        if (s[i] === '"') {
          if (s[i + 1] === '"') {
            str += '"';
            i += 2;
            continue;
          }
          i++;
          break;
        }
        str += s[i]!;
        i++;
      }
      tokens.push({ kind: "STR", value: str });
      continue;
    }
    if (ch === "'") {
      const start = i;
      i++;
      while (i < s.length) {
        if (s[i] === "'") {
          if (s[i + 1] === "'") {
            i += 2;
            continue;
          }
          i++;
          break;
        }
        i++;
      }
      if (s[i] === "!") {
        i++;
        const refMatch = /^\$?[A-Za-z]{1,3}\$?\d+/.exec(s.slice(i));
        if (refMatch) {
          i += refMatch[0].length;
          tokens.push({ kind: "REF", value: s.slice(start, i) });
          continue;
        }
      }
      return { tokens: [], unsupportedReason: "Unsupported quoted sheet syntax." };
    }
    if (ch === "#") {
      // RT25-26: Include Excel 365 #CALC!, #SPILL!, #FIELD!, #UNKNOWN! error literals
      const em = /^#(?:REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!|CALC!|SPILL!|FIELD!|UNKNOWN!)/i.exec(s.slice(i));
      if (em) {
        tokens.push({ kind: "ERR", value: em[0].toUpperCase() });
        i += em[0].length;
        continue;
      }
    }
    if (/[0-9]/.test(ch) || (ch === "." && /[0-9]/.test(s[i + 1] ?? ""))) {
      const nm = /^\d*(?:\.\d+)?(?:[eE][+-]?\d+)?/.exec(s.slice(i));
      if (nm && nm[0]) {
        tokens.push({ kind: "NUM", value: nm[0] });
        i += nm[0].length;
        continue;
      }
    }
    if (ch === "(") {
      tokens.push({ kind: "LPAREN", value: "(" });
      i++;
      continue;
    }
    if (ch === ")") {
      tokens.push({ kind: "RPAREN", value: ")" });
      i++;
      continue;
    }
    if (ch === ",") {
      tokens.push({ kind: "COMMA", value: "," });
      i++;
      continue;
    }
    if (ch === ":") {
      tokens.push({ kind: "COLON", value: ":" });
      i++;
      continue;
    }
    const two = s.slice(i, i + 2);
    if (two === "<>" || two === "<=" || two === ">=") {
      tokens.push({ kind: "OP", value: two });
      i += 2;
      continue;
    }
    if ("+-*/^&=<>%".includes(ch)) {
      tokens.push({ kind: "OP", value: ch });
      i++;
      continue;
    }
    // RT-16 + RT83-13: Support unquoted sheet names with `&`/`-` AND 3D sheet spans (`Data:S3!A1`)!
    const refSheetMatch = /^([A-Za-z0-9_.&-]+(?::[A-Za-z0-9_.&-]+)?!\$?[A-Za-z]{1,3}\$?\d+)/.exec(s.slice(i));
    if (refSheetMatch) {
      tokens.push({ kind: "REF", value: refSheetMatch[1]! });
      i += refSheetMatch[1]!.length;
      continue;
    }
    const bareRefMatch = /^(\$?[A-Za-z]{1,3}\$?\d+)(?![A-Za-z0-9_(])/.exec(s.slice(i));
    if (bareRefMatch && parseCellRef(bareRefMatch[1]!)) {
      tokens.push({ kind: "REF", value: bareRefMatch[1]! });
      i += bareRefMatch[1]!.length;
      continue;
    }
    const identMatch = /^([A-Za-z_][A-Za-z0-9_.]*)/.exec(s.slice(i));
    if (identMatch) {
      const word = identMatch[1]!;
      const up = word.toUpperCase();
      if (up === "TRUE" || up === "FALSE") {
        tokens.push({ kind: "BOOL", value: up });
      } else {
        tokens.push({ kind: "IDENT", value: word });
      }
      i += word.length;
      continue;
    }
    return { tokens: [], unsupportedReason: `Unsupported formula token '${ch}'.` };
  }

  tokens.push({ kind: "EOF", value: "" });
  return { tokens };
}

export type ExprNode =
  | { kind: "num"; value: number }
  | { kind: "str"; value: string }
  | { kind: "bool"; value: boolean }
  | { kind: "err"; code: string }
  | { kind: "ref"; ref: CellCoord }
  | { kind: "range"; start: CellCoord; end: CellCoord }
  | { kind: "name"; name: string }
  | { kind: "unary"; op: "+" | "-" | "%"; arg: ExprNode }
  | { kind: "binary"; op: string; left: ExprNode; right: ExprNode }
  | { kind: "call"; fn: string; args: ExprNode[] }
  | { kind: "invoke"; callee: ExprNode; args: ExprNode[] }
  | { kind: "empty_arg" }
  | { kind: "blank_cell" };

export function parseFormulaAst(formula: string): { ast?: ExprNode; unsupportedReason?: string } {
  const { tokens, unsupportedReason } = tokenizeFormula(formula);
  if (unsupportedReason) return { unsupportedReason };

  let pos = 0;
  const peek = () => tokens[pos]!;
  const next = () => tokens[pos++]!;

  function parseComparison(): ExprNode {
    let left = parseConcat();
    while (peek().kind === "OP" && ["=", "<>", "<", "<=", ">", ">="].includes(peek().value)) {
      const op = next().value;
      const right = parseConcat();
      left = { kind: "binary", op, left, right };
    }
    return left;
  }

  function parseConcat(): ExprNode {
    let left = parseAddSub();
    while (peek().kind === "OP" && peek().value === "&") {
      next();
      left = { kind: "binary", op: "&", left, right: parseAddSub() };
    }
    return left;
  }

  function parseAddSub(): ExprNode {
    let left = parseMulDiv();
    while (peek().kind === "OP" && (peek().value === "+" || peek().value === "-")) {
      const op = next().value;
      left = { kind: "binary", op, left, right: parseMulDiv() };
    }
    return left;
  }

  function parseMulDiv(): ExprNode {
    let left = parsePow();
    while (peek().kind === "OP" && (peek().value === "*" || peek().value === "/")) {
      const op = next().value;
      left = { kind: "binary", op, left, right: parsePow() };
    }
    return left;
  }

  function parsePow(): ExprNode {
    let left = parseUnary();
    while (peek().kind === "OP" && peek().value === "^") {
      next();
      left = { kind: "binary", op: "^", left, right: parseUnary() };
    }
    return left;
  }

  function parseUnary(): ExprNode {
    if (peek().kind === "OP" && (peek().value === "+" || peek().value === "-")) {
      const op = next().value as "+" | "-";
      return { kind: "unary", op, arg: parseUnary() };
    }
    let expr = parsePrimary();
    while (peek().kind === "OP" && peek().value === "%") {
      next();
      expr = { kind: "unary", op: "%", arg: expr };
    }
    return expr;
  }

  function parsePrimary(): ExprNode {
    const tok = peek();
    if (tok.kind === "NUM") {
      next();
      return { kind: "num", value: Number(tok.value) };
    }
    if (tok.kind === "STR") {
      next();
      return { kind: "str", value: tok.value };
    }
    if (tok.kind === "BOOL") {
      next();
      // Excel & LibreOffice Calc both allow zero-arg boolean functions TRUE() / FALSE()!
      if (peek().kind === "LPAREN") {
        next();
        if (peek().kind !== "RPAREN") throw new Error("Expected ')' after boolean function");
        next();
      }
      return { kind: "bool", value: tok.value === "TRUE" };
    }
    if (tok.kind === "ERR") {
      next();
      return { kind: "err", code: tok.value };
    }
    if (tok.kind === "REF") {
      next();
      const start = parseCellRef(tok.value);
      if (!start) throw new Error(`Invalid cell reference: ${tok.value}`);
      if (peek().kind === "COLON") {
        next();
        const endTok = next();
        if (endTok.kind !== "REF") throw new Error("Expected cell reference after ':'");
        const end = parseCellRef(endTok.value);
        if (!end) throw new Error(`Invalid range end reference: ${endTok.value}`);
        if (start.sheet && !end.sheet) end.sheet = start.sheet;
        return { kind: "range", start, end };
      }
      return { kind: "ref", ref: start };
    }
    function parseArgListAfterOpenParen(): ExprNode[] {
      const args: ExprNode[] = [];
      if (peek().kind !== "RPAREN") {
        while (true) {
          // RT4-05: Support omitted optional Excel arguments like `=FV(0.05, 10, -100, , 1)`!
          if (peek().kind === "COMMA" || peek().kind === "RPAREN") {
            args.push({ kind: "empty_arg" });
          } else {
            args.push(parseComparison());
          }
          if (peek().kind === "COMMA") {
            next();
          } else {
            break;
          }
        }
      }
      if (peek().kind !== "RPAREN") throw new Error("Missing closing ')'");
      next();
      return args;
    }

    if (tok.kind === "IDENT") {
      next();
      if (peek().kind === "LPAREN") {
        next();
        const args = parseArgListAfterOpenParen();
        const fnName = normalizePricingAddinName(
          tok.value
            .replace(/^(?:_xlfn\.(?:_xlws\.)?)?(?:org\.(?:libreoffice|openoffice)\.|com\.sun\.star\.sheet\.addin\.(?:pricingfunctions|datefunctions)\.)?/i, "")
            .toUpperCase(),
        );
        let node: ExprNode = { kind: "call", fn: fnName, args };
        // v3.5.0: Support chained immediate LAMBDA invocation `=LAMBDA(x, y, x+y)(3, 4)`!
        while (peek().kind === "LPAREN") {
          next();
          node = { kind: "invoke", callee: node, args: parseArgListAfterOpenParen() };
        }
        return node;
      }
      return { kind: "name", name: tok.value };
    }
    if (tok.kind === "LPAREN") {
      next();
      let inner = parseComparison();
      // RT82-20: Support parenthesized multi-area reference unions `(A1:B2, C1:D2)` for AREAS()!
      if (peek().kind === "COMMA") {
        const members: ExprNode[] = [inner];
        while (peek().kind === "COMMA") {
          next();
          members.push(parseComparison());
        }
        if (peek().kind !== "RPAREN") throw new Error("Missing closing ')'");
        next();
        return { kind: "call", fn: "__UNION__", args: members };
      }
      if (peek().kind !== "RPAREN") throw new Error("Missing closing ')'");
      next();
      while (peek().kind === "LPAREN") {
        next();
        inner = { kind: "invoke", callee: inner, args: parseArgListAfterOpenParen() };
      }
      return inner;
    }
    throw new Error(`Unexpected token ${tok.kind}:${tok.value}`);
  }

  try {
    const ast = parseComparison();
    if (peek().kind !== "EOF") {
      return { unsupportedReason: `Trailing token '${peek().value}' in formula.` };
    }
    return { ast };
  } catch (err) {
    return { unsupportedReason: err instanceof Error ? err.message : "Formula parse failed." };
  }
}

export function extractSumRanges(
  formula: string,
  defaultSheet: string,
): Array<{ fn: string; sheet: string; startCol: number; startRow: number; endCol: number; endRow: number }> {
  const { ast } = parseFormulaAst(formula);
  if (!ast) return [];
  const out: Array<{ fn: string; sheet: string; startCol: number; startRow: number; endCol: number; endRow: number }> = [];

  function walk(node: ExprNode): void {
    if (node.kind === "call") {
      if (node.fn === "SUM" || node.fn === "SUBTOTAL" || node.fn === "LEGACY.SUM" || node.fn === "LEGACY.SUBTOTAL") {
        for (const a of node.args) {
          if (a.kind === "range") {
            out.push({
              fn: node.fn,
              sheet: a.start.sheet ?? defaultSheet,
              startCol: Math.min(a.start.col, a.end.col),
              startRow: Math.min(a.start.row, a.end.row),
              endCol: Math.max(a.start.col, a.end.col),
              endRow: Math.max(a.start.row, a.end.row),
            });
          }
        }
      }
      for (const a of node.args) walk(a);
    } else if (node.kind === "binary") {
      walk(node.left);
      walk(node.right);
    } else if (node.kind === "unary") {
      walk(node.arg);
    } else if (node.kind === "invoke") {
      walk(node.callee);
      for (const a of node.args) walk(a);
    }
  }
  walk(ast);
  return out;
}

const MAX_RANGE_CELLS = 20_000;

/** Strict Excel numeric coercion for arithmetic ops (`""+5` -> NaN -> `#VALUE!`, null/empty cell -> `0` — RT-16!). */
function toArithNum(v: EvalScalar | undefined): number {
  if (typeof v === "number") return v;
  if (typeof v === "boolean") return v ? 1 : 0;
  if (v === null || v === undefined) return 0; // Empty cell coerces to 0
  if (v === "") return Number.NaN; // Explicit empty string `""` in arithmetic -> `#VALUE!` in Excel!
  const n = Number(v.trim());
  return Number.isFinite(n) ? n : Number.NaN;
}

/** Excel type rank for cross-type comparisons: Number (1) < Text (2) < Boolean (3) (RT-16!). */
function excelCompareScalars(a: EvalScalar, b: EvalScalar): number {
  const na = a === null ? 0 : a;
  const nb = b === null ? 0 : b;
  const rank = (x: EvalScalar) => (typeof x === "number" ? 1 : typeof x === "string" ? 2 : 3);
  const ra = rank(na);
  const rb = rank(nb);
  if (ra !== rb) return ra - rb;
  if (typeof na === "number" && typeof nb === "number") return na - nb;
  if (typeof na === "string" && typeof nb === "string") return na.toLowerCase().localeCompare(nb.toLowerCase());
  return (na ? 1 : 0) - (nb ? 1 : 0);
}

/** Excel wildcard pattern matcher supporting `*`, `?`, and `~*`/`~?`/`~~` escapes (RT-11!). */
function matchExcelWildcard(pattern: string, text: string): boolean {
  let reStr = "^";
  for (let i = 0; i < pattern.length; i++) {
    const ch = pattern[i]!;
    if (ch === "~" && i + 1 < pattern.length) {
      const next = pattern[++i]!;
      reStr += next.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    } else if (ch === "*") {
      reStr += ".*";
    } else if (ch === "?") {
      reStr += ".";
    } else {
      reStr += ch.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    }
  }
  reStr += "$";
  return new RegExp(reStr, "i").test(text);
}

function matchesCriteria(cellVal: EvalScalar, criteria: EvalScalar): boolean {
  if (criteria === null || criteria === undefined) return cellVal === null || cellVal === "";
  if (typeof criteria === "string") {
    const opMatch = /^(<=|>=|<>|=|<|>)(.*)$/.exec(criteria);
    if (opMatch) {
      const op = opMatch[1]!;
      const rhsRaw = opMatch[2]!;
      if (rhsRaw === "") {
        const isBlank = cellVal === null || cellVal === "";
        return op === "=" ? isBlank : op === "<>" ? !isBlank : false;
      }
      const rhsNum = Number(rhsRaw);
      const lhsNum = typeof cellVal === "number" ? cellVal : Number.NaN;
      if (Number.isFinite(rhsNum) && Number.isFinite(lhsNum)) {
        if (op === "=") return lhsNum === rhsNum;
        if (op === "<>") return lhsNum !== rhsNum;
        if (op === "<") return lhsNum < rhsNum;
        if (op === "<=") return lhsNum <= rhsNum;
        if (op === ">") return lhsNum > rhsNum;
        if (op === ">=") return lhsNum >= rhsNum;
      }
      const ls = String(cellVal ?? "");
      // RT84-13: Wildcard criteria ("=*", "<>*") only match string values (never coerce numbers/booleans/blanks)!
      const hasUnescapedWild = /(?<!~)(?:~~)*[*?]/.test(rhsRaw);
      if (hasUnescapedWild) {
        const matchedStr = typeof cellVal === "string" && matchExcelWildcard(rhsRaw, cellVal);
        if (op === "=") return matchedStr;
        if (op === "<>") return !matchedStr;
        return false;
      }
      if (op === "=") return matchExcelWildcard(rhsRaw, ls);
      if (op === "<>") return !matchExcelWildcard(rhsRaw, ls);
      return false;
    }
    if (criteria.includes("*") || criteria.includes("?") || criteria.includes("~")) {
      return typeof cellVal === "string" && matchExcelWildcard(criteria, cellVal);
    }
    if (typeof cellVal === "number") {
      const cn = Number(criteria);
      if (criteria.trim() !== "" && Number.isFinite(cn)) return cellVal === cn;
      return false;
    }
    return String(cellVal ?? "").toLowerCase() === criteria.toLowerCase();
  }
  if (typeof criteria === "number" && typeof cellVal === "number") {
    return cellVal === criteria;
  }
  return cellVal === criteria;
}

/** RT78-07: Exact lookup matcher for VLOOKUP/HLOOKUP/MATCH (wildcards * ? ~ and case-insensitive equality WITHOUT SUMIF relational operators > < =). */
function matchesLookupKey(cellVal: EvalScalar, key: EvalScalar): boolean {
  if (key === null || key === undefined) return cellVal === null || cellVal === 0 || cellVal === "";
  if (typeof key === "string") {
    if (typeof cellVal !== "string") return false;
    if (key.includes("*") || key.includes("?") || key.includes("~")) {
      return matchExcelWildcard(key, cellVal);
    }
    return cellVal.toLowerCase() === key.toLowerCase();
  }
  if (typeof key === "number" && typeof cellVal === "number") {
    return cellVal === key;
  }
  if (typeof key === "boolean" && typeof cellVal === "boolean") {
    return cellVal === key;
  }
  return false;
}

function collectRangeCells(
  node: ExprNode,
  ctx: EvalContext,
  opts?: { skipHiddenRows?: boolean; skipNestedSubtotals?: boolean },
): { status: "OK" | "UNSUPPORTED" | "ERROR"; values: EvalScalar[]; errorCode?: string; reason?: string } {
  const refNode = resolveAstToRefNode(node, ctx);
  if (refNode?.kind === "range") {
    if (refNode.start.sheetEnd || refNode.end.sheetEnd) {
      return { status: "UNSUPPORTED", values: [], reason: "3D sheet range reference is not modeled." };
    }
    const sheet = refNode.start.sheet ?? ctx.currentSheet;
    const c1 = Math.min(refNode.start.col, refNode.end.col);
    const c2 = Math.max(refNode.start.col, refNode.end.col);
    const r1 = Math.min(refNode.start.row, refNode.end.row);
    const r2 = Math.max(refNode.start.row, refNode.end.row);
    if ((c2 - c1 + 1) * (r2 - r1 + 1) > MAX_RANGE_CELLS) {
      return { status: "UNSUPPORTED", values: [], reason: "Range exceeded safety cell cap." };
    }
    const values: EvalScalar[] = [];
    for (let r = r1; r <= r2; r++) {
      if (opts?.skipHiddenRows && ctx.isRowHidden?.(sheet, r)) continue;
      for (let c = c1; c <= c2; c++) {
        if (opts?.skipNestedSubtotals && ctx.isCellFormulaSubtotal?.(sheet, c, r)) continue;
        const res = ctx.getCellValue(sheet, c, r);
        if (res.status !== "OK") return { status: res.status, values: [], errorCode: res.errorCode, reason: res.reason };
        values.push(res.value ?? null);
      }
    }
    return { status: "OK", values };
  }
  if (refNode?.kind === "ref") {
    if (refNode.ref.sheetEnd) {
      return { status: "UNSUPPORTED", values: [], reason: "3D sheet range reference is not modeled." };
    }
    const sheet = refNode.ref.sheet ?? ctx.currentSheet;
    if (opts?.skipHiddenRows && ctx.isRowHidden?.(sheet, refNode.ref.row)) return { status: "OK", values: [] };
    if (opts?.skipNestedSubtotals && ctx.isCellFormulaSubtotal?.(sheet, refNode.ref.col, refNode.ref.row)) {
      return { status: "OK", values: [] };
    }
    const res = ctx.getCellValue(sheet, refNode.ref.col, refNode.ref.row);
    if (res.status !== "OK") return { status: res.status, values: [], errorCode: res.errorCode, reason: res.reason };
    return { status: "OK", values: [res.value ?? null] };
  }
  const single = evaluateAst(node, ctx);
  if (single.status !== "OK") return { status: single.status, values: [], errorCode: single.errorCode, reason: single.reason };
  if (single.matrix) {
    // RT24-03: Propagate any embedded matrixErrors (e.g. #N/A pads from VSTACK/HSTACK/WRAPROWS/EXPAND/TEXTSPLIT)!
    if (single.matrixErrors) {
      const firstErr = Object.values(single.matrixErrors)[0];
      if (firstErr) return { status: "ERROR", values: [], errorCode: firstErr };
    }
    const flat: EvalScalar[] = [];
    for (const row of single.matrix) {
      for (const v of row) flat.push(v ?? null);
    }
    return { status: "OK", values: flat };
  }
  return { status: "OK", values: [single.value ?? null] };
}

function getRangeMatrix(
  node: ExprNode,
  ctx: EvalContext,
  opts?: { allowErrors?: boolean; allowTopLevelError?: boolean },
): {
  status: "OK" | "UNSUPPORTED" | "ERROR";
  matrix: EvalScalar[][];
  matrixErrors?: Record<string, string>;
  errorCode?: string;
  reason?: string;
} {
  const allowErrs = Boolean(opts?.allowErrors);
  const allowTopErr = opts?.allowTopLevelError ?? true;
  const refNode = resolveAstToRefNode(node, ctx);
  if (!refNode) {
    const s = evaluateAst(node, ctx);
    if (s.status !== "OK") {
      if (allowErrs && allowTopErr && s.status === "ERROR" && !s.reason?.startsWith("Circular reference")) {
        return { status: "OK", matrix: [[null]], matrixErrors: { "0,0": s.errorCode ?? "#VALUE!" } };
      }
      return { status: s.status, matrix: [], errorCode: s.errorCode, reason: s.reason };
    }
    if (s.matrix) return { status: "OK", matrix: s.matrix, matrixErrors: s.matrixErrors };
    return { status: "OK", matrix: [[s.value ?? null]] };
  }
  if ((refNode.kind === "ref" && refNode.ref.sheetEnd) || (refNode.kind === "range" && (refNode.start.sheetEnd || refNode.end.sheetEnd))) {
    return { status: "UNSUPPORTED", matrix: [], reason: "3D sheet range reference is not modeled." };
  }
  if (refNode.kind === "ref") {
    const res = ctx.getCellValue(refNode.ref.sheet ?? ctx.currentSheet, refNode.ref.col, refNode.ref.row);
    if (res.status !== "OK") {
      if (allowErrs && res.status === "ERROR" && !res.reason?.startsWith("Circular reference")) {
        return { status: "OK", matrix: [[null]], matrixErrors: { "0,0": res.errorCode ?? "#VALUE!" } };
      }
      return { status: res.status, matrix: [], errorCode: res.errorCode, reason: res.reason };
    }
    return { status: "OK", matrix: [[res.value ?? null]] };
  }
  const sheet = refNode.start.sheet ?? ctx.currentSheet;
  const c1 = Math.min(refNode.start.col, refNode.end.col);
  const c2 = Math.max(refNode.start.col, refNode.end.col);
  const r1 = Math.min(refNode.start.row, refNode.end.row);
  const r2 = Math.max(refNode.start.row, refNode.end.row);
  if ((c2 - c1 + 1) * (r2 - r1 + 1) > MAX_RANGE_CELLS) {
    return { status: "UNSUPPORTED", matrix: [], reason: "Matrix range exceeded cap." };
  }
  const matrix: EvalScalar[][] = [];
  const matrixErrors: Record<string, string> = {};
  for (let r = r1; r <= r2; r++) {
    const rowVals: EvalScalar[] = [];
    for (let c = c1; c <= c2; c++) {
      const res = ctx.getCellValue(sheet, c, r);
      if (res.status !== "OK") {
        if (allowErrs && res.status === "ERROR" && !res.reason?.startsWith("Circular reference")) {
          matrixErrors[`${r - r1},${c - c1}`] = res.errorCode ?? "#VALUE!";
          rowVals.push(null);
          continue;
        }
        return { status: res.status, matrix: [], errorCode: res.errorCode, reason: res.reason };
      }
      rowVals.push(res.value ?? null);
    }
    matrix.push(rowVals);
  }
  return {
    status: "OK",
    matrix,
    matrixErrors: Object.keys(matrixErrors).length > 0 ? matrixErrors : undefined,
  };
}

export function evaluateAst(node: ExprNode, ctx: EvalContext): EvalResult {
  // RT25-02: Shared evaluation step budget across all AST nodes & lambda invocations!
  if (ctx._evalBudget) {
    if (++ctx._evalBudget.steps > ctx._evalBudget.limit) {
      return { status: "ERROR", errorCode: "#NUM!", reason: "Formula evaluation step budget exceeded." };
    }
  }
  switch (node.kind) {
    case "num":
      return { status: "OK", value: node.value };
    case "str":
      return { status: "OK", value: node.value };
    case "bool":
      return { status: "OK", value: node.value };
    case "err":
      return { status: "ERROR", errorCode: node.code };
    case "empty_arg":
    case "blank_cell":
      return { status: "OK", value: null };
    case "ref":
      if (node.ref.sheetEnd) {
        return { status: "UNSUPPORTED", reason: "3D sheet range reference is not modeled." };
      }
      return ctx.getCellValue(node.ref.sheet ?? ctx.currentSheet, node.ref.col, node.ref.row);
    case "name": {
      const rawName = node.name.replace(/^_xlpm\./i, "");
      const nameKey = rawName.toLowerCase();
      const letBound = ctx._letBindings?.get(nameKey);
      if (letBound) return letBound;
      if ((ctx._refDepth ?? 0) >= 16 || ctx._activeNames?.has(nameKey)) {
        return { status: "ERROR", errorCode: "#REF!", reason: `Circular defined name '${node.name}'.` };
      }
      const resolved = ctx.resolveDefinedName?.(node.name);
      if (!resolved) return { status: "UNSUPPORTED", reason: `Unresolved defined name '${node.name}'.` };
      const parsed = parseFormulaAst(resolved);
      if (!parsed.ast) return { status: "UNSUPPORTED", reason: parsed.unsupportedReason };
      const nextNames = new Set(ctx._activeNames ?? []);
      nextNames.add(nameKey);
      return evaluateAst(parsed.ast, { ...ctx, _activeNames: nextNames, _refDepth: (ctx._refDepth ?? 0) + 1 });
    }
    case "range": {
      if (ctx._arrayContext) {
        const gm = getRangeMatrix(node, ctx, { allowErrors: true });
        if (gm.status !== "OK") return gm;
        if (gm.matrix.length === 1 && (gm.matrix[0]?.length ?? 0) === 1 && gm.matrixErrors?.["0,0"]) {
          return { status: "ERROR", errorCode: gm.matrixErrors["0,0"]! };
        }
        return {
          status: "OK",
          value: gm.matrix[0]?.[0] ?? null,
          matrix: gm.matrix,
          matrixErrors: gm.matrixErrors && Object.keys(gm.matrixErrors).length > 0 ? gm.matrixErrors : undefined,
        };
      }
      return { status: "UNSUPPORTED", reason: "Bare range expression outside function call." };
    }
    case "unary": {
      const a = evaluateAst(node.arg, ctx);
      if (a.status !== "OK") return a;
      const evalUnaryScalar = (av: EvalScalar): EvalResult => {
        if (node.op === "+" && typeof av === "string") return { status: "OK", value: av };
        const n = toArithNum(av);
        if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
        if (node.op === "-") return { status: "OK", value: n === 0 ? 0 : -n };
        if (node.op === "%") return { status: "OK", value: n / 100 };
        return { status: "OK", value: n };
      };
      if (!a.matrix) return evalUnaryScalar(a.value ?? null);
      const out: EvalScalar[][] = [];
      const matrixErrors: Record<string, string> = {};
      for (let r = 0; r < a.matrix.length; r++) {
        const row: EvalScalar[] = [];
        for (let c = 0; c < a.matrix[r]!.length; c++) {
          const e = a.matrixErrors?.[`${r},${c}`];
          if (e) {
            matrixErrors[`${r},${c}`] = e;
            row.push(null);
            continue;
          }
          const res = evalUnaryScalar(a.matrix[r]![c] ?? null);
          if (res.status === "ERROR") {
            matrixErrors[`${r},${c}`] = res.errorCode ?? "#VALUE!";
            row.push(null);
          } else row.push(res.value ?? null);
        }
        out.push(row);
      }
      if (out.length === 1 && (out[0]?.length ?? 0) === 1 && matrixErrors["0,0"]) {
        return { status: "ERROR", errorCode: matrixErrors["0,0"]! };
      }
      return { status: "OK", value: out[0]![0]!, matrix: out, matrixErrors: Object.keys(matrixErrors).length ? matrixErrors : undefined };
    }
    case "binary": {
      const l = evaluateAst(node.left, ctx);
      if (l.status !== "OK") return l;
      const r = evaluateAst(node.right, ctx);
      if (r.status !== "OK") return r;

      const evalBinaryScalar = (lvRaw: EvalScalar, rvRaw: EvalScalar): EvalResult => {
        if (node.op === "&") {
          return { status: "OK", value: `${lvRaw ?? ""}${rvRaw ?? ""}` };
        }
        if (["=", "<>", "<", "<=", ">", ">="].includes(node.op)) {
          // RT30-17: Match Excel/Sheets blank-cell coercion (`blank = ""`, `blank = FALSE`, `blank = 0`)!
          const lv = lvRaw ?? null;
          const rv = rvRaw ?? null;
          const lhs: EvalScalar = lv === null ? (typeof rv === "string" ? "" : typeof rv === "boolean" ? false : 0) : lv;
          const rhs: EvalScalar = rv === null ? (typeof lv === "string" ? "" : typeof lv === "boolean" ? false : 0) : rv;
          const cmp = excelCompareScalars(lhs, rhs);
          if (node.op === "=") return { status: "OK", value: cmp === 0 };
          if (node.op === "<>") return { status: "OK", value: cmp !== 0 };
          if (node.op === "<") return { status: "OK", value: cmp < 0 };
          if (node.op === "<=") return { status: "OK", value: cmp <= 0 };
          if (node.op === ">") return { status: "OK", value: cmp > 0 };
          return { status: "OK", value: cmp >= 0 };
        }

        const ln = toArithNum(lvRaw);
        const rn = toArithNum(rvRaw);
        if (Number.isNaN(ln) || Number.isNaN(rn)) return { status: "ERROR", errorCode: "#VALUE!" };
        if (node.op === "+") return { status: "OK", value: ln + rn };
        if (node.op === "-") return { status: "OK", value: ln - rn };
        if (node.op === "*") return { status: "OK", value: ln * rn };
        if (node.op === "/") {
          if (rn === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
          return { status: "OK", value: ln / rn };
        }
        if (node.op === "^") {
          // RT3-06 & RT3-07: Excel 0^0 -> #NUM! and overflow/NaN -> #NUM!
          if (ln === 0 && rn === 0) return { status: "ERROR", errorCode: "#NUM!" };
          const res = Math.pow(ln, rn);
          if (!Number.isFinite(res)) return { status: "ERROR", errorCode: "#NUM!" };
          return { status: "OK", value: res };
        }
        return { status: "UNSUPPORTED", reason: `Unsupported operator ${node.op}` };
      };

      if (!l.matrix && !r.matrix) return evalBinaryScalar(l.value ?? null, r.value ?? null);
      const mL = l.matrix ?? [[l.value ?? null]];
      const mR = r.matrix ?? [[r.value ?? null]];
      const rL = mL.length, cL = mL[0]?.length ?? 1;
      const rR = mR.length, cR = mR[0]?.length ?? 1;
      const nR = Math.max(rL, rR), nC = Math.max(cL, cR);
      if (nR * nC > MAX_RANGE_CELLS) return { status: "UNSUPPORTED", reason: "Array operator exceeds safety cell cap." };
      const out: EvalScalar[][] = [];
      const matrixErrors: Record<string, string> = {};
      for (let ri = 0; ri < nR; ri++) {
        const row: EvalScalar[] = [];
        for (let ci = 0; ci < nC; ci++) {
          const lr = rL === 1 ? 0 : ri, lc = cL === 1 ? 0 : ci;
          const rr = rR === 1 ? 0 : ri, rc = cR === 1 ? 0 : ci;
          if (lr >= rL || lc >= cL || rr >= rR || rc >= cR) {
            matrixErrors[`${ri},${ci}`] = "#N/A";
            row.push(null);
            continue;
          }
          const eL = l.matrixErrors?.[`${lr},${lc}`];
          const eR = r.matrixErrors?.[`${rr},${rc}`];
          if (eL || eR) {
            matrixErrors[`${ri},${ci}`] = eL ?? eR!;
            row.push(null);
            continue;
          }
          const res = evalBinaryScalar(mL[lr]![lc] ?? null, mR[rr]![rc] ?? null);
          if (res.status === "ERROR") {
            matrixErrors[`${ri},${ci}`] = res.errorCode ?? "#VALUE!";
            row.push(null);
          } else if (res.status === "UNSUPPORTED") {
            return res;
          } else {
            row.push(res.value ?? null);
          }
        }
        out.push(row);
      }
      if (nR === 1 && nC === 1 && matrixErrors["0,0"]) return { status: "ERROR", errorCode: matrixErrors["0,0"]! };
      return { status: "OK", value: out[0]![0]!, matrix: out, matrixErrors: Object.keys(matrixErrors).length ? matrixErrors : undefined };
    }
    case "call":
      return evaluateFunction(node.fn, node.args, ctx);
    case "invoke": {
      const calleeRes = evaluateAst(node.callee, ctx);
      if (calleeRes.status !== "OK") return calleeRes;
      if (!calleeRes.lambda) return { status: "ERROR", errorCode: "#VALUE!" };
      return invokeExcelLambdaFromAstArgs(calleeRes.lambda, node.args, ctx);
    }
  }
}

function evaluateFunction(fn: string, args: ExprNode[], ctx: EvalContext): EvalResult {
  // v3.5.0 / RT25-20: Check if `fn` is a LET-bound LAMBDA closure (only intercept when `.lambda` is bound so `LET(sum,10,sum+SUM(1,2))` works!)
  const fnBare = fn.replace(/^_xlpm\./i, "").toLowerCase();
  const boundFn = ctx._letBindings?.get(fnBare);
  if (boundFn && boundFn.lambda) {
    return invokeExcelLambdaFromAstArgs(boundFn.lambda, args, ctx);
  }
  // RT25-20: Also support Name Manager LAMBDA defined names (e.g. `=MY_TAX(100)`) with cycle guard!
  if (!boundFn && ctx.resolveDefinedName && !ctx._activeNames?.has(fnBare)) {
    const defExpr = ctx.resolveDefinedName(fn);
    if (defExpr && /lambda\s*\(/i.test(defExpr)) {
      const parsedDef = parseFormulaAst(defExpr);
      if (parsedDef.ast) {
        const nextActive = new Set(ctx._activeNames ?? []);
        nextActive.add(fnBare);
        const defRes = evaluateAst(parsedDef.ast, { ...ctx, _activeNames: nextActive });
        if (defRes.status === "OK" && defRes.lambda) {
          return invokeExcelLambdaFromAstArgs(defRes.lambda, args, { ...ctx, _activeNames: nextActive });
        }
      }
    }
  }
  // RT32-01 & RT34-11: Inside ARRAYFORMULA(), map unary elementwise functions over 2D matrices cleanly!
  const ELEMENTWISE_UNARY_FNS = new Set([
    "UPPER", "LOWER", "PROPER", "TRIM", "CLEAN", "LEN", "ABS", "SIGN", "SQRT", "EXP", "LN", "LOG10",
    "INT", "EVEN", "ODD", "SIN", "COS", "TAN", "ISEMAIL", "ISURL", "ISNUMBER", "ISTEXT", "ISBLANK",
    "ISERROR", "ISERR", "ISNA", "ISLOGICAL", "ISNONTEXT", "ISEVEN", "ISODD", "TO_TEXT", "TO_PERCENT",
    "TO_DOLLARS", "TO_PURE_NUMBER", "TO_DATE", "NORMSDIST", "NORMSINV", "LEGACY.NORMSDIST", "LEGACY.NORMSINV",
    "SQRTPI", "SQRTPI_ADD", "FACTDOUBLE", "FACTDOUBLE_ADD", "ERF", "ERF_ADD", "ERF.PRECISE", "ERFC", "ERFC_ADD", "ISODD_ADD", "ISEVEN_ADD",
    "BIN2DEC", "BIN2DEC_ADD", "HEX2DEC", "HEX2DEC_ADD", "OCT2DEC", "OCT2DEC_ADD",
    "DEC2BIN", "DEC2BIN_ADD", "DEC2HEX", "DEC2HEX_ADD", "DEC2OCT", "DEC2OCT_ADD",
    "HEX2BIN", "HEX2BIN_ADD", "HEX2OCT", "HEX2OCT_ADD", "BIN2HEX", "BIN2HEX_ADD",
    "BIN2OCT", "BIN2OCT_ADD", "OCT2BIN", "OCT2BIN_ADD", "OCT2HEX", "OCT2HEX_ADD",
    "IMREAL", "IMREAL_ADD", "IMABS", "IMABS_ADD", "IMAGINARY", "IMAGINARY_ADD", "IMARGUMENT", "IMARGUMENT_ADD",
    "IMCONJUGATE", "IMCONJUGATE_ADD", "DELTA", "DELTA_ADD", "GESTEP", "GESTEP_ADD",
    "IMSQRT", "IMSQRT_ADD", "IMEXP", "IMEXP_ADD", "IMLN", "IMLN_ADD", "IMLOG10", "IMLOG10_ADD", "IMLOG2", "IMLOG2_ADD", "IMLOG", "IMLOG_ADD", "IMSIN", "IMSIN_ADD", "IMCOS", "IMCOS_ADD",
    "IMTAN", "IMTAN_ADD", "IMSINH", "IMSINH_ADD", "IMCOSH", "IMCOSH_ADD",
    "IMCOT", "IMCOT_ADD", "IMCOTH", "IMCOTH_ADD", "IMCSC", "IMCSC_ADD", "IMCSCH", "IMCSCH_ADD", "IMSEC", "IMSEC_ADD", "IMSECH", "IMSECH_ADD", "IMTANH", "IMTANH_ADD",
    "IMASIN", "IMASIN_ADD", "IMACOS", "IMACOS_ADD", "IMATAN", "IMATAN_ADD", "IMASINH", "IMASINH_ADD", "IMACOSH", "IMACOSH_ADD", "IMATANH", "IMATANH_ADD",
    "LOGINV", "LEGACY.LOGINV", "GAMMA.LN", "ROUNDBANK",
    "ARABIC_ADD", "CSC_ADD", "CSCH_ADD", "SEC_ADD", "SECH_ADD", "COT_ADD",
    "COTH_ADD", "ACOT_ADD", "ACOTH_ADD", "ROMAN_ADD", "GAMMA_ADD",
    "NORM.S.DIST.LT", "GAMMALN_ADD", "FACT_ADD", "LEGACY.FISHER", "LEGACY.FISHERINV",
    "LEGACY.SQRTPI", "LEGACY.FACTDOUBLE",
    "LEGACY.LOG10", "LEGACY.LN", "LEGACY.LOG", "LOG",
    "LEGACY.EXP", "LEGACY.SQRT", "LEGACY.ABS", "LEGACY.SIGN", "LEGACY.INT", "LEGACY.TRUNC", "LEGACY.FACT",
    "LEGACY.SIN", "LEGACY.COS", "LEGACY.TAN", "LEGACY.ASIN", "LEGACY.ACOS", "LEGACY.ATAN", "LEGACY.SINH", "LEGACY.COSH", "LEGACY.TANH",
    "LEGACY.ASINH", "LEGACY.ACOSH", "LEGACY.ATANH", "LEGACY.DEGREES", "LEGACY.RADIANS", "LEGACY.EVEN", "LEGACY.ODD",
    "LEGACY.SEC", "LEGACY.CSC", "LEGACY.COT", "LEGACY.SECH", "LEGACY.CSCH", "LEGACY.COTH", "LEGACY.ACOT", "LEGACY.ACOTH", "LEGACY.ARABIC", "LEGACY.ROMAN",
    "LEGACY.ISODD", "LEGACY.ISEVEN", "LEGACY.DELTA",
    "LEGACY.GESTEP", "LEGACY.ERF", "LEGACY.ERFC", "LEGACY.BIN2DEC", "LEGACY.HEX2DEC", "LEGACY.OCT2DEC", "LEGACY.DEC2BIN", "LEGACY.DEC2HEX", "LEGACY.DEC2OCT",
    "LEGACY.IMREAL", "LEGACY.IMAGINARY", "LEGACY.IMABS", "LEGACY.IMARGUMENT", "LEGACY.IMCONJUGATE",
    "YEAR", "MONTH", "DAY", "HOUR", "MINUTE", "SECOND", "WEEKDAY", "WEEKNUM", "ISOWEEKNUM", "TIMEVALUE",
    "LEGACY.YEAR", "LEGACY.MONTH", "LEGACY.DAY", "LEGACY.HOUR", "LEGACY.MINUTE", "LEGACY.SECOND",
    "LEGACY.WEEKDAY", "LEGACY.WEEKNUM", "LEGACY.ISOWEEKNUM", "LEGACY.TIMEVALUE",
    "LEGACY.IMEXP", "LEGACY.IMLN", "LEGACY.IMLOG10", "LEGACY.IMLOG2", "LEGACY.IMSQRT", "LEGACY.IMSIN", "LEGACY.IMCOS", "LEGACY.IMTAN", "LEGACY.IMSINH", "LEGACY.IMCOSH",
    "LEGACY.IMCSC", "LEGACY.IMSEC", "LEGACY.IMCOT", "LEGACY.IMCSCH", "LEGACY.IMSECH", "LEGACY.IMTANH", "LEGACY.IMCOTH", "LEGACY.IMASIN", "LEGACY.IMACOS", "LEGACY.IMATAN",
    "LEGACY.IMASINH", "LEGACY.IMACOSH", "LEGACY.IMATANH", "LEGACY.IMLOG", "LEGACY.HEX2BIN",
    "LEGACY.BIN2HEX", "LEGACY.BIN2OCT", "LEGACY.OCT2BIN", "LEGACY.OCT2HEX", "LEGACY.HEX2OCT",
    "DATEVALUE", "LEGACY.DATEVALUE", "LEGACY.LEFT", "LEGACY.RIGHT", "LEGACY.LEN", "LEGACY.TRIM",
    "VALUE", "CODE", "LEGACY.UPPER", "LEGACY.LOWER", "LEGACY.PROPER", "LEGACY.VALUE", "LEGACY.CLEAN", "LEGACY.CODE",
    "CHAR", "T", "N", "TYPE", "ISBLANK", "ISERR", "ISERROR", "ISLOGICAL", "ISNA", "ISNONTEXT",
    "LEGACY.CHAR", "LEGACY.T", "LEGACY.N", "LEGACY.TYPE", "LEGACY.ISBLANK", "LEGACY.ISERR", "LEGACY.ISERROR", "LEGACY.ISLOGICAL", "LEGACY.ISNA", "LEGACY.ISNONTEXT",
    "ISNUMBER", "ISTEXT", "NOT", "LEGACY.ISNUMBER", "LEGACY.ISTEXT", "LEGACY.NOT",
    "UNICHAR", "LEGACY.UNICHAR", "ISFORMULA", "LEGACY.ISFORMULA",
    "UNICODE", "LEGACY.UNICODE",
    "ISO.WEEKNUM", "LEGACY.ISO.WEEKNUM", "ERF.PRECISE", "LEGACY.ERF.PRECISE",
    "ERFC.PRECISE", "LEGACY.ERFC.PRECISE", "GAMMA", "LEGACY.GAMMA",
    "GAMMALN.PRECISE", "LEGACY.GAMMALN.PRECISE", "GAUSS", "LEGACY.GAUSS", "PHI", "LEGACY.PHI",
  ]);
  // RT36-04 + RT37-15 + RT42-14 + v5.4.0: Full multi-arg elementwise broadcast inside ARRAYFORMULA!
  const ELEMENTWISE_MULTIARG_FNS = new Set([
    "DEC2BIN", "DEC2BIN_ADD", "DEC2HEX", "DEC2HEX_ADD", "DEC2OCT", "DEC2OCT_ADD",
    "HEX2BIN", "HEX2BIN_ADD", "HEX2OCT", "HEX2OCT_ADD", "BIN2HEX", "BIN2HEX_ADD",
    "BIN2OCT", "BIN2OCT_ADD", "OCT2BIN", "OCT2BIN_ADD", "OCT2HEX", "OCT2HEX_ADD",
    "DELTA", "DELTA_ADD", "GESTEP", "GESTEP_ADD", "EDATE", "EDATE_ADD", "EOMONTH", "EOMONTH_ADD",
    "COMPLEX", "COMPLEX_ADD", "YEARFRAC", "YEARFRAC_ADD",
    "IMSUB", "IMSUB_ADD", "IMDIV", "IMDIV_ADD", "IMPOWER", "IMPOWER_ADD", "IMLOG", "IMLOG_ADD",
    "BESSELI", "BESSELI_ADD", "BESSELJ", "BESSELJ_ADD", "BESSELK", "BESSELK_ADD", "BESSELY", "BESSELY_ADD",
    "CONVERT", "CONVERT_ADD",
    "NETWORKDAYS", "NETWORKDAYS_ADD", "WORKDAY", "WORKDAY_ADD",
    "DOLLARDE", "DOLLARDE_ADD", "DOLLARFR", "DOLLARFR_ADD",
    "TINV", "T.INV.2T", "LEGACY.TINV",
    "NORMDIST", "NORM.DIST", "LEGACY.NORMDIST", "NORMINV", "NORM.INV", "LEGACY.NORMINV",
    "LOGNORMDIST", "LOGNORM.DIST", "LEGACY.LOGNORMDIST", "LOGINV", "LOGNORMINV", "LOGNORM.INV", "LEGACY.LOGINV",
    "TBILLEQ", "TBILLEQ_ADD", "TBILLPRICE", "TBILLPRICE_ADD", "TBILLYIELD", "TBILLYIELD_ADD",
    "YIELD", "YIELD_ADD", "YIELDDISC", "YIELDDISC_ADD", "PRICEMAT", "PRICEMAT_ADD", "YIELDMAT", "YIELDMAT_ADD",
    "CONFIDENCE", "CONFIDENCE.NORM", "LEGACY.CONFIDENCE", "CRITBINOM", "BINOM.INV", "LEGACY.CRITBINOM",
    "ROUNDBANK", "EFFECTIVE", "EFFECTIVE_ADD", "DAYS_ADD", "EUROCONVERT_ADD", "CHISQ.DIST.LT",
    "DAYS360_ADD", "BASE_ADD", "DECIMAL_ADD",
    "T.INV.LT", "CHISQ.INV.LT", "F.INV.LT", "ROMAN_ADD", "COMBINA_ADD", "PERMUTATIONA_ADD",
    "NORM.DIST.LT", "LOGNORM.DIST.LT", "GAMMA.DIST.LT", "BINOM.DIST.LT", "POISSON.DIST.LT",
    "EXPON.DIST.LT", "WEIBULL.DIST.LT", "BETA.DIST.LT", "T.DIST.LT", "NEGBINOM.DIST.LT",
    "F.DIST.LT", "HYPGEOM.DIST.LT", "LEGACY.STANDARDIZE",
    "LEGACY.PERMUT",
    "LEGACY.MROUND", "LEGACY.COMBIN", "LEGACY.QUOTIENT",
    "LEGACY.MOD", "LEGACY.POWER", "LEGACY.LOG",
    "LEGACY.TRUNC", "LEGACY.ROUND", "LEGACY.ROUNDUP", "LEGACY.ROUNDDOWN",
    "ATAN2", "LEGACY.ATAN2",
    "CEILING", "LEGACY.CEILING", "FLOOR", "LEGACY.FLOOR",
    "CEILING.MATH", "LEGACY.CEILING.MATH", "FLOOR.MATH", "LEGACY.FLOOR.MATH",
    "CEILING.PRECISE", "LEGACY.CEILING.PRECISE", "ISO.CEILING", "LEGACY.ISO.CEILING",
    "FLOOR.PRECISE", "LEGACY.FLOOR.PRECISE",
    "NETWORKDAYS.INTL", "LEGACY.NETWORKDAYS.INTL", "WORKDAY.INTL", "LEGACY.WORKDAY.INTL",
    "COMBINA", "LEGACY.COMBINA", "PERMUTATIONA", "LEGACY.PERMUTATIONA", "BINOM.DIST.RANGE", "LEGACY.BINOM.DIST.RANGE",
    "LEGACY.CONFIDENCE.NORM", "CONFIDENCE.T", "LEGACY.CONFIDENCE.T",
    "BETA.DIST", "LEGACY.BETA.DIST", "BETA.INV", "LEGACY.BETA.INV", "BINOM.DIST", "LEGACY.BINOM.DIST", "LEGACY.BINOM.INV",
    "CHISQ.DIST", "LEGACY.CHISQ.DIST", "CHISQ.DIST.RT", "LEGACY.CHISQ.DIST.RT",
    "CHISQ.INV", "LEGACY.CHISQ.INV", "CHISQ.INV.RT", "LEGACY.CHISQ.INV.RT",
    "EXPON.DIST", "LEGACY.EXPON.DIST",
    "F.DIST", "LEGACY.F.DIST", "F.DIST.RT", "LEGACY.F.DIST.RT",
    "F.INV", "LEGACY.F.INV", "F.INV.RT", "LEGACY.F.INV.RT",
    "GAMMA.DIST", "LEGACY.GAMMA.DIST", "GAMMA.INV", "LEGACY.GAMMA.INV",
    "HYPGEOM.DIST", "LEGACY.HYPGEOM.DIST", "LOGNORM.DIST", "LEGACY.LOGNORM.DIST", "LOGNORM.INV", "LEGACY.LOGNORM.INV",
    "NEGBINOM.DIST", "LEGACY.NEGBINOM.DIST", "NORM.DIST", "LEGACY.NORM.DIST", "NORM.INV", "LEGACY.NORM.INV", "NORM.S.DIST", "LEGACY.NORM.S.DIST",
    "ROMAN", "LEGACY.ROMAN",
    "BITAND", "LEGACY.BITAND", "BITOR", "LEGACY.BITOR", "BITXOR", "LEGACY.BITXOR",
    "BITLSHIFT", "LEGACY.BITLSHIFT", "BITRSHIFT", "LEGACY.BITRSHIFT",
    "BASE", "LEGACY.BASE", "DECIMAL", "LEGACY.DECIMAL", "LEGACY.DELTA",
    "LEGACY.GESTEP", "LEGACY.ERF", "LEGACY.DEC2BIN", "LEGACY.DEC2HEX", "LEGACY.DEC2OCT", "LEGACY.COMPLEX",
    "LEGACY.IMSUB", "LEGACY.IMDIV", "LEGACY.IMPOWER",
    "LEGACY.IMLOG", "LEGACY.BESSELI", "LEGACY.BESSELJ", "LEGACY.BESSELK", "LEGACY.BESSELY", "LEGACY.CONVERT", "LEGACY.HEX2BIN",
    "LEGACY.BIN2HEX", "LEGACY.BIN2OCT", "LEGACY.OCT2BIN", "LEGACY.OCT2HEX", "LEGACY.HEX2OCT",
    "LEGACY.NETWORKDAYS", "LEGACY.WORKDAY", "LEGACY.EDATE", "LEGACY.EOMONTH", "LEGACY.YEARFRAC",
    "LEGACY.ACCRINT", "LEGACY.ACCRINTM", "LEGACY.EFFECT", "LEGACY.NOMINAL",
    "LEGACY.CUMIPMT", "LEGACY.CUMPRINC", "LEGACY.DOLLARDE", "LEGACY.DOLLARFR",
    "LEGACY.DISC", "LEGACY.INTRATE", "LEGACY.RECEIVED", "LEGACY.PRICEDISC",
    "LEGACY.COUPNUM", "LEGACY.COUPDAYS", "LEGACY.COUPDAYBS", "LEGACY.COUPDAYSNC", "LEGACY.COUPPCD", "LEGACY.COUPNCD",
    "LEGACY.PRICE", "LEGACY.YIELD", "LEGACY.YIELDDISC", "LEGACY.PRICEMAT", "LEGACY.YIELDMAT",
    "LEGACY.DURATION", "LEGACY.MDURATION", "LEGACY.TBILLPRICE", "LEGACY.TBILLYIELD", "LEGACY.TBILLEQ",
    "LEGACY.ODDFPRICE", "LEGACY.ODDFYIELD", "LEGACY.ODDLPRICE", "LEGACY.ODDLYIELD",
    "LEGACY.AMORLINC", "LEGACY.AMORDEGRC", "LEGACY.SLN", "LEGACY.SYD", "LEGACY.DDB",
    "LEGACY.PMT", "LEGACY.PPMT", "LEGACY.IPMT", "LEGACY.PV", "LEGACY.FV", "LEGACY.NPER", "LEGACY.RATE",
    "LEGACY.DB", "LEGACY.VDB", "LEGACY.ISPMT", "LEGACY.PDURATION", "LEGACY.RRI",
    "LEGACY.DATE", "LEGACY.TIME", "LEGACY.DAYS", "LEGACY.DAYS360", "LEGACY.DATEDIF",
    "LEGACY.YEAR", "LEGACY.MONTH", "LEGACY.DAY", "LEGACY.HOUR", "LEGACY.MINUTE", "LEGACY.SECOND",
    "LEGACY.WEEKDAY", "LEGACY.WEEKNUM", "LEGACY.ISOWEEKNUM", "LEGACY.TIMEVALUE",
    "LEGACY.LEFT", "LEGACY.RIGHT", "LEGACY.MID", "LEGACY.FIND", "LEGACY.SEARCH", "LEGACY.SUBSTITUTE", "LEGACY.REPLACE",
    "LEFT", "RIGHT", "MID", "FIND", "SEARCH", "SUBSTITUTE", "REPLACE",
    "LEGACY.REPT", "LEGACY.EXACT", "LEGACY.TEXT", "LEGACY.CONCATENATE", "REPT", "EXACT", "TEXT", "CONCATENATE",
    "PMT", "PPMT", "IPMT", "PV", "FV", "NPER", "RATE",
    "DB", "VDB", "ISPMT", "PDURATION", "RRI", "DATE", "TIME", "DAYS", "DAYS360", "DATEDIF",
    "YEAR", "MONTH", "DAY", "HOUR", "MINUTE", "SECOND", "WEEKDAY", "WEEKNUM", "ISOWEEKNUM", "TIMEVALUE",
    "ODDFPRICE", "ODDFPRICE_ADD", "ODDFYIELD", "ODDFYIELD_ADD", "ODDLPRICE", "ODDLPRICE_ADD", "ODDLYIELD", "ODDLYIELD_ADD",
    "AMORLINC", "AMORLINC_ADD", "AMORDEGRC", "AMORDEGRC_ADD", "SLN", "SYD", "DDB",
    "PRICE", "PRICE_ADD", "DURATION", "DURATION_ADD", "MDURATION", "MDURATION_ADD",
    "DISC", "DISC_ADD", "INTRATE", "INTRATE_ADD", "RECEIVED", "RECEIVED_ADD", "PRICEDISC", "PRICEDISC_ADD",
    "COUPNUM", "COUPNUM_ADD", "COUPDAYS", "COUPDAYS_ADD", "COUPDAYBS", "COUPDAYBS_ADD", "COUPDAYSNC", "COUPDAYSNC_ADD", "COUPPCD", "COUPPCD_ADD", "COUPNCD", "COUPNCD_ADD",
    "ACCRINT", "ACCRINT_ADD", "ACCRINTM", "ACCRINTM_ADD", "EFFECT", "EFFECT_ADD", "NOMINAL", "NOMINAL_ADD",
    "CUMIPMT", "CUMIPMT_ADD", "CUMPRINC", "CUMPRINC_ADD",
  ]);
  const isWorkdayIntlFn =
    fn === "NETWORKDAYS.INTL" || fn === "LEGACY.NETWORKDAYS.INTL" || fn === "WORKDAY.INTL" || fn === "LEGACY.WORKDAY.INTL";
  const isWorkdayHolidayFn =
    fn.startsWith("NETWORKDAYS") || fn.startsWith("WORKDAY") || fn === "LEGACY.NETWORKDAYS" || fn === "LEGACY.WORKDAY" || isWorkdayIntlFn;
  const maxBroadcastArgs =
    fn === "CONCATENATE" || fn === "LEGACY.CONCATENATE"
      ? 255
      : fn === "ODDFPRICE" || fn === "ODDFPRICE_ADD" || fn === "LEGACY.ODDFPRICE" || fn === "ODDFYIELD" || fn === "ODDFYIELD_ADD" || fn === "LEGACY.ODDFYIELD"
      ? 9
      : fn === "ACCRINT" ||
          fn === "ACCRINT_ADD" ||
          fn === "LEGACY.ACCRINT" ||
          fn === "ODDLPRICE" ||
          fn === "ODDLPRICE_ADD" ||
          fn === "LEGACY.ODDLPRICE" ||
          fn === "ODDLYIELD" ||
          fn === "ODDLYIELD_ADD" ||
          fn === "LEGACY.ODDLYIELD"
        ? 8
        : isWorkdayIntlFn
          ? 4
          : isWorkdayHolidayFn
            ? 3
            : 7;
  if (
    ctx._arrayContext &&
    ((ELEMENTWISE_UNARY_FNS.has(fn) && args.length === 1) ||
      (ELEMENTWISE_MULTIARG_FNS.has(fn) && args.length >= 2 && args.length <= maxBroadcastArgs))
  ) {
    // RT66-14 + RT86-11: For NETWORKDAYS/WORKDAY, keep holiday arg (idx 2, or idx 3 for *.INTL) un-broadcast as the shared holiday set!
    const broadcastLimit = isWorkdayIntlFn ? Math.min(args.length, 3) : isWorkdayHolidayFn ? Math.min(args.length, 2) : args.length;
    const evaluatedArgs = args.map((a, idx) =>
      idx >= broadcastLimit
        ? ({ status: "OK" as const, value: null } as EvalResult)
        : a.kind === "empty_arg"
          ? ({ status: "OK" as const, value: null } as EvalResult)
          : evaluateAst(a, ctx),
    );
    let hasMatrixArg = false;
    let rows = 1;
    let cols = 1;
    for (let ai = 0; ai < broadcastLimit; ai++) {
      const r = evaluatedArgs[ai]!;
      if (r.status === "UNSUPPORTED") return r;
      if (r.status === "OK" && r.matrix) {
        hasMatrixArg = true;
        rows = Math.max(rows, r.matrix.length);
        cols = Math.max(cols, r.matrix[0]?.length ?? 1);
      }
    }
    if (hasMatrixArg) {
      const scalarCtx: EvalContext = { ...ctx, _arrayContext: false };
      const scalarToExpr = (v: EvalScalar): ExprNode =>
        typeof v === "number"
          ? { kind: "num", value: v }
          : typeof v === "boolean"
            ? { kind: "bool", value: v }
            : typeof v === "string"
              ? { kind: "str", value: v }
              : { kind: "blank_cell" };
      const out: EvalScalar[][] = [];
      const matrixErrors: Record<string, string> = {};
      for (let r = 0; r < rows; r++) {
        const row: EvalScalar[] = [];
        for (let c = 0; c < cols; c++) {
          const callArgs: ExprNode[] = [];
          let oobErr = false;
          for (let ai = 0; ai < evaluatedArgs.length; ai++) {
            if (ai >= broadcastLimit) {
              callArgs.push(args[ai]!);
              continue;
            }
            const ar = evaluatedArgs[ai]!;
            if (args[ai]!.kind === "empty_arg") {
              callArgs.push({ kind: "empty_arg" });
            } else if (ar.status === "ERROR") {
              callArgs.push({ kind: "err", code: ar.errorCode ?? "#VALUE!" });
            } else if (ar.matrix) {
              const mr = ar.matrix.length;
              const mc = ar.matrix[0]?.length ?? 0;
              if ((mr !== 1 && r >= mr) || (mc !== 1 && c >= mc)) {
                oobErr = true;
                break;
              }
              const rr = mr === 1 ? 0 : r;
              const cc = mc === 1 ? 0 : c;
              const me = ar.matrixErrors?.[`${rr},${cc}`];
              callArgs.push(me ? { kind: "err", code: me } : scalarToExpr(ar.matrix[rr]?.[cc] ?? null));
            } else {
              callArgs.push(scalarToExpr(ar.value ?? null));
            }
          }
          if (oobErr) {
            matrixErrors[`${r},${c}`] = "#N/A";
            row.push(null);
            continue;
          }
          const res = evaluateFunction(fn, callArgs, scalarCtx);
          if (res.status === "ERROR") {
            matrixErrors[`${r},${c}`] = res.errorCode ?? "#VALUE!";
            row.push(null);
          } else if (res.status === "UNSUPPORTED") {
            return res;
          } else {
            row.push(res.value ?? null);
          }
        }
        out.push(row);
      }
      if (out.length === 1 && (out[0]?.length ?? 0) === 1 && matrixErrors["0,0"]) {
        return { status: "ERROR", errorCode: matrixErrors["0,0"]! };
      }
      return { status: "OK", value: out[0]![0]!, matrix: out, matrixErrors: Object.keys(matrixErrors).length ? matrixErrors : undefined };
    }
  }

  const collectNums = (
    argList: ExprNode[],
    opts?: { skipHiddenRows?: boolean; skipNestedSubtotals?: boolean; coerceDirectScalars?: boolean; ignoreDirectNonNumericText?: boolean },
  ): { status: "OK"; nums: number[] } | { status: "UNSUPPORTED" | "ERROR"; errorCode?: string; reason?: string } => {
    const nums: number[] = [];
    for (const a of argList) {
      if (a.kind === "empty_arg") continue;
      if (opts?.coerceDirectScalars && !resolveAstToRefNode(a, ctx)) {
        const ev = evaluateAst(a, ctx);
        if (ev.status !== "OK") return { status: ev.status, errorCode: ev.errorCode, reason: ev.reason };
        if (ev.matrix) {
          if (ev.matrixErrors) {
            const firstErr = Object.values(ev.matrixErrors)[0];
            if (firstErr) return { status: "ERROR", errorCode: firstErr };
          }
          for (const row of ev.matrix) {
            for (const v of row) {
              if (typeof v === "number" && Number.isFinite(v)) nums.push(v);
            }
          }
        } else if (typeof ev.value === "number") {
          if (Number.isFinite(ev.value)) nums.push(ev.value);
        } else if (typeof ev.value === "boolean") {
          nums.push(ev.value ? 1 : 0);
        } else if (typeof ev.value === "string") {
          const s = ev.value.trim();
          const n = s !== "" ? Number(s) : NaN;
          if (Number.isFinite(n)) nums.push(n);
          else if (!opts.ignoreDirectNonNumericText) return { status: "ERROR", errorCode: "#VALUE!" };
        }
        continue;
      }
      const r = collectRangeCells(a, ctx, opts);
      if (r.status !== "OK") return { status: r.status, errorCode: r.errorCode, reason: r.reason };
      for (const v of r.values) {
        if (typeof v === "number" && Number.isFinite(v)) nums.push(v);
      }
    }
    return { status: "OK", nums };
  };

  switch (fn) {
    case "SUM":
    case "LEGACY.SUM": {
      if (fn === "LEGACY.SUM" && (args.length < 1 || args.some((a) => a.kind === "empty_arg"))) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const r = collectNums(args, { coerceDirectScalars: true });
      if (r.status !== "OK") return r;
      return { status: "OK", value: r.nums.reduce((a, b) => a + b, 0) };
    }
    case "AVERAGE":
    case "LEGACY.AVERAGE": {
      if (fn === "LEGACY.AVERAGE" && (args.length < 1 || args.some((a) => a.kind === "empty_arg"))) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const r = collectNums(args, { coerceDirectScalars: true });
      if (r.status !== "OK") return r;
      if (r.nums.length === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
      return { status: "OK", value: r.nums.reduce((a, b) => a + b, 0) / r.nums.length };
    }
    case "COUNT":
    case "LEGACY.COUNT": {
      if (fn === "LEGACY.COUNT" && (args.length < 1 || args.some((a) => a.kind === "empty_arg"))) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const r = collectNums(args, { coerceDirectScalars: true, ignoreDirectNonNumericText: true });
      if (r.status !== "OK") return r;
      return { status: "OK", value: r.nums.length };
    }
    case "COUNTA":
    case "LEGACY.COUNTA": {
      if (fn === "LEGACY.COUNTA" && (args.length < 1 || args.some((a) => a.kind === "empty_arg"))) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      let count = 0;
      for (const a of args) {
        if (a.kind === "empty_arg") continue;
        if (!resolveAstToRefNode(a, ctx)) {
          const ev = evaluateAst(a, ctx);
          if (ev.status !== "OK") return { status: ev.status, errorCode: ev.errorCode, reason: ev.reason };
          if (ev.matrix) {
            if (ev.matrixErrors) {
              const firstErr = Object.values(ev.matrixErrors)[0];
              if (firstErr) return { status: "ERROR", errorCode: firstErr };
            }
            for (const row of ev.matrix) {
              for (const v of row) {
                if (v !== null && v !== "") count++;
              }
            }
          } else if (ev.value !== null && ev.value !== undefined) {
            // RT79-11: direct scalar arguments including "" count as 1 in Excel/Calc COUNTA("") === 1
            count++;
          }
          continue;
        }
        const r = collectRangeCells(a, ctx);
        if (r.status !== "OK") return { status: r.status, errorCode: r.errorCode, reason: r.reason };
        for (const v of r.values) if (v !== null && v !== "") count++;
      }
      return { status: "OK", value: count };
    }
    case "COUNTIF":
    case "LEGACY.COUNTIF": {
      // RT-11: Native COUNTIF support! (+ v9.0.0 LEGACY.COUNTIF + RT80-16 range-ref validation)
      if (fn === "LEGACY.COUNTIF" ? args.length !== 2 || args.some((a) => a.kind === "empty_arg") : args.length < 2) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (fn === "LEGACY.COUNTIF" && !resolveAstToRefNode(args[0]!, ctx)) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const range = collectRangeCells(args[0]!, ctx);
      if (range.status !== "OK") return { status: range.status, errorCode: range.errorCode, reason: range.reason };
      const crit = evaluateAst(args[1]!, ctx);
      if (crit.status !== "OK") return crit;
      let count = 0;
      for (const v of range.values) {
        if (matchesCriteria(v ?? null, crit.value ?? null)) count++;
      }
      return { status: "OK", value: count };
    }
    case "COUNTIFS":
    case "LEGACY.COUNTIFS": {
      if (args.length < 2 || args.length % 2 !== 0 || (fn === "LEGACY.COUNTIFS" && args.some((a) => a.kind === "empty_arg"))) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      // RT80-11 & RT80-16: Exact 2D shape validation via getRangeMatrix + range-ref check for LEGACY.COUNTIFS!
      const pairs: Array<{ mat: EvalScalar[][]; crit: EvalScalar }> = [];
      let rows = -1;
      let cols = -1;
      for (let i = 0; i + 1 < args.length; i += 2) {
        if (fn === "LEGACY.COUNTIFS" && !resolveAstToRefNode(args[i]!, ctx)) {
          return { status: "ERROR", errorCode: "#VALUE!" };
        }
        const cm = getRangeMatrix(args[i]!, ctx);
        if (cm.status !== "OK") return cm;
        const r = cm.matrix.length;
        const c = cm.matrix[0]?.length ?? 0;
        if (rows < 0) {
          rows = r;
          cols = c;
        } else if (r !== rows || c !== cols) {
          return { status: "ERROR", errorCode: "#VALUE!" };
        }
        const cv = evaluateAst(args[i + 1]!, ctx);
        if (cv.status !== "OK") return cv;
        pairs.push({ mat: cm.matrix, crit: cv.value ?? null });
      }
      let count = 0;
      for (let r = 0; r < rows; r++) {
        for (let c = 0; c < cols; c++) {
          if (pairs.every((p) => matchesCriteria(p.mat[r]?.[c] ?? null, p.crit))) count++;
        }
      }
      return { status: "OK", value: count };
    }
    case "MIN":
    case "LEGACY.MIN": {
      if (fn === "LEGACY.MIN" && (args.length < 1 || args.some((a) => a.kind === "empty_arg"))) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const r = collectNums(args, { coerceDirectScalars: true });
      if (r.status !== "OK") return r;
      return { status: "OK", value: r.nums.length ? Math.min(...r.nums) : 0 };
    }
    case "MAX":
    case "LEGACY.MAX": {
      if (fn === "LEGACY.MAX" && (args.length < 1 || args.some((a) => a.kind === "empty_arg"))) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const r = collectNums(args, { coerceDirectScalars: true });
      if (r.status !== "OK") return r;
      return { status: "OK", value: r.nums.length ? Math.max(...r.nums) : 0 };
    }
    case "ABS":
    case "LEGACY.ABS": {
      if (fn === "LEGACY.ABS" ? args.length !== 1 : args.length < 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.ABS" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const v = evaluateAst(args[0]!, ctx);
      if (v.status !== "OK") return v;
      if (fn === "LEGACY.ABS" && typeof v.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const n = toArithNum(v.value);
      if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(n)) return { status: "ERROR", errorCode: "#NUM!" };
      return { status: "OK", value: Math.abs(n) };
    }
    case "INT":
    case "LEGACY.INT": {
      if (fn === "LEGACY.INT" ? args.length !== 1 : args.length < 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.INT" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const v = evaluateAst(args[0]!, ctx);
      if (v.status !== "OK") return v;
      if (fn === "LEGACY.INT" && typeof v.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const n = toArithNum(v.value);
      if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(n)) return { status: "ERROR", errorCode: "#NUM!" };
      const res = Math.floor(n);
      return { status: "OK", value: res === 0 ? 0 : res };
    }
    case "ROUNDBANK":
    case "ROUND":
    case "LEGACY.ROUND":
    case "ROUNDUP":
    case "LEGACY.ROUNDUP":
    case "ROUNDDOWN":
    case "LEGACY.ROUNDDOWN": {
      // v5.7.0 / RT47-01 & v6.6.0 / RT56-03: Exact decimal-string / BigInt rounding for ALL 4 Excel/ODF rounding modes
      // (fixes IEEE-754 binary float bugs on ROUND(1.005,2)=1.01, ROUNDDOWN(19.99,2)=19.99, ROUNDUP(1e-12,0)=1, ROUNDUP(1.23,-308)=1e308)!
      const isBank = fn === "ROUNDBANK";
      const isLegacyRnd = fn.startsWith("LEGACY.");
      if (isBank) {
        if (args.length < 1 || args.length > 2) return { status: "ERROR", errorCode: "#VALUE!" };
        if (args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      } else {
        if (isLegacyRnd ? args.length !== 2 : args.length < 2) return { status: "ERROR", errorCode: "#VALUE!" };
        if (isLegacyRnd && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg")) {
          return { status: "ERROR", errorCode: "#VALUE!" };
        }
      }
      const v = evaluateAst(args[0]!, ctx);
      if (v.status !== "OK") return v;
      if ((isBank || isLegacyRnd) && typeof v.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const num = toArithNum(v.value);
      let digits = 0;
      if (!isBank || (args[1] && args[1]!.kind !== "empty_arg")) {
        const d = evaluateAst(args[1]!, ctx);
        if (d.status !== "OK") return d;
        if ((isBank || isLegacyRnd) && typeof d.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        const dNum = toArithNum(d.value);
        if (Number.isNaN(dNum)) return { status: "ERROR", errorCode: "#VALUE!" };
        if (!Number.isFinite(dNum)) return { status: "ERROR", errorCode: isBank ? "#VALUE!" : "#NUM!" };
        digits = Math.trunc(dNum);
      }
      if (Number.isNaN(num)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(num)) return { status: "ERROR", errorCode: isBank ? "#VALUE!" : "#NUM!" };
      if (num === 0) return { status: "OK", value: 0 };

      const mode: "HALF_EVEN" | "HALF_AWAY" | "UP" | "DOWN" = isBank
        ? "HALF_EVEN"
        : fn === "ROUND" || fn === "LEGACY.ROUND"
          ? "HALF_AWAY"
          : fn === "ROUNDUP" || fn === "LEGACY.ROUNDUP"
            ? "UP"
            : "DOWN";

      const sign = num < 0 ? -1 : 1;
      const absStr = Math.abs(num).toString();
      const [mantRaw, expRaw] = absStr.split(/[eE]/);
      const dotIdx = mantRaw!.indexOf(".");
      let digitsStr: string;
      let exp10 = expRaw ? Number(expRaw) : 0;
      if (dotIdx >= 0) {
        digitsStr = mantRaw!.slice(0, dotIdx) + mantRaw!.slice(dotIdx + 1);
        exp10 -= mantRaw!.length - dotIdx - 1;
      } else {
        digitsStr = mantRaw!;
      }
      digitsStr = digitsStr.replace(/^0+/, "");
      if (!digitsStr) return { status: "OK", value: 0 };
      const shift = exp10 + digits;
      // Already an exact integer at the requested decimal precision (also handles |num| >= 1e21 & large digits)!
      if (shift >= 0) return { status: "OK", value: num === 0 ? 0 : num };
      const cut = digitsStr.length + shift;
      let roundedInt: bigint;
      if (cut < 0) {
        roundedInt = mode === "UP" ? 1n : 0n;
      } else if (cut === 0) {
        const first = digitsStr[0]!;
        const rest = digitsStr.slice(1);
        if (mode === "UP") {
          roundedInt = 1n;
        } else if (mode === "DOWN") {
          roundedInt = 0n;
        } else if (mode === "HALF_AWAY") {
          roundedInt = first >= "5" ? 1n : 0n;
        } else {
          roundedInt = first > "5" || (first === "5" && /[1-9]/.test(rest)) ? 1n : 0n;
        }
      } else {
        const intPart = BigInt(digitsStr.slice(0, cut));
        const first = digitsStr[cut]!;
        const rest = digitsStr.slice(cut + 1);
        if (mode === "UP") {
          roundedInt = first !== "0" || /[1-9]/.test(rest) ? intPart + 1n : intPart;
        } else if (mode === "DOWN") {
          roundedInt = intPart;
        } else if (mode === "HALF_AWAY") {
          roundedInt = first >= "5" ? intPart + 1n : intPart;
        } else {
          if (first > "5" || (first === "5" && /[1-9]/.test(rest))) {
            roundedInt = intPart + 1n;
          } else if (first === "5") {
            roundedInt = intPart % 2n === 0n ? intPart : intPart + 1n;
          } else {
            roundedInt = intPart;
          }
        }
      }
      if (roundedInt === 0n) return { status: "OK", value: 0 };
      const out = sign * Number(`${roundedInt.toString()}e${-digits}`);
      return Number.isFinite(out) ? { status: "OK", value: out === 0 ? 0 : out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "IF":
    case "LEGACY.IF": {
      if (args.length < 2 || args.length > 3) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.IF" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      // RT77-06: Strict Excel boolean/numeric condition check (reject non-numeric text like "FALSE"/"hello" with #VALUE! instead of `NaN !== 0` truthy!)
      const parseIfCond = (cv: EvalScalar): boolean | null => {
        if (typeof cv === "boolean") return cv;
        if (cv === null || cv === undefined) return false;
        if (typeof cv === "number") return Number.isFinite(cv) ? cv !== 0 : null;
        return null;
      };
      // RT77-19: Excel empty_arg in IF value branches evaluates to 0 (`=IF(FALSE,1,) -> 0`, `=IF(TRUE,,5) -> 0`)!
      const evalIfBranch = (arg: ExprNode): EvalResult => (arg.kind === "empty_arg" ? { status: "OK", value: 0 } : evaluateAst(arg, ctx));
      const cond = evaluateAst(args[0]!, ctx);
      if (cond.status !== "OK") return cond;
      // RT32-01: Support array-broadcasting `IF(condMatrix, trueVal, falseVal)` inside ARRAYFORMULA / dynamic arrays!
      if (cond.matrix) {
        const tRes = evalIfBranch(args[1]!);
        if (tRes.status === "UNSUPPORTED") return tRes;
        const fRes: EvalResult = args[2] ? evalIfBranch(args[2]!) : { status: "OK", value: false };
        if (fRes.status === "UNSUPPORTED") return fRes;
        const mC = cond.matrix;
        const mT = tRes.status === "OK" ? (tRes.matrix ?? [[tRes.value ?? null]]) : [[null]];
        const mF = fRes.status === "OK" ? (fRes.matrix ?? [[fRes.value ?? null]]) : [[null]];
        const rC = mC.length, cC = mC[0]?.length ?? 1;
        const rT = mT.length, cT = mT[0]?.length ?? 1;
        const rF = mF.length, cF = mF[0]?.length ?? 1;
        const nR = Math.max(rC, rT, rF), nC = Math.max(cC, cT, cF);
        if (nR * nC > MAX_RANGE_CELLS) return { status: "UNSUPPORTED", reason: "IF array exceeds safety cell cap." };
        const out: EvalScalar[][] = [];
        const matrixErrors: Record<string, string> = {};
        for (let r = 0; r < nR; r++) {
          const row: EvalScalar[] = [];
          for (let c = 0; c < nC; c++) {
            const cr = rC === 1 ? 0 : r, cc = cC === 1 ? 0 : c;
            if (cr >= rC || cc >= cC) {
              matrixErrors[`${r},${c}`] = "#N/A";
              row.push(null);
              continue;
            }
            const cErr = cond.matrixErrors?.[`${cr},${cc}`];
            if (cErr) {
              matrixErrors[`${r},${c}`] = cErr;
              row.push(null);
              continue;
            }
            const cv = mC[cr]![cc] ?? null;
            const truthy = parseIfCond(cv);
            if (truthy === null) {
              matrixErrors[`${r},${c}`] = "#VALUE!";
              row.push(null);
              continue;
            }
            if (truthy) {
              if (tRes.status === "ERROR") {
                matrixErrors[`${r},${c}`] = tRes.errorCode ?? "#VALUE!";
                row.push(null);
              } else {
                const tr = rT === 1 ? 0 : r, tc = cT === 1 ? 0 : c;
                if (tr >= rT || tc >= cT) {
                  matrixErrors[`${r},${c}`] = "#N/A";
                  row.push(null);
                } else if (tRes.matrixErrors?.[`${tr},${tc}`]) {
                  matrixErrors[`${r},${c}`] = tRes.matrixErrors[`${tr},${tc}`]!;
                  row.push(null);
                } else row.push(mT[tr]![tc] ?? null);
              }
            } else {
              if (fRes.status === "ERROR") {
                matrixErrors[`${r},${c}`] = fRes.errorCode ?? "#VALUE!";
                row.push(null);
              } else {
                const fr = rF === 1 ? 0 : r, fc = cF === 1 ? 0 : c;
                if (fr >= rF || fc >= cF) {
                  matrixErrors[`${r},${c}`] = "#N/A";
                  row.push(null);
                } else if (fRes.matrixErrors?.[`${fr},${fc}`]) {
                  matrixErrors[`${r},${c}`] = fRes.matrixErrors[`${fr},${fc}`]!;
                  row.push(null);
                } else row.push(mF[fr]![fc] ?? null);
              }
            }
          }
          out.push(row);
        }
        if (nR === 1 && nC === 1 && matrixErrors["0,0"]) return { status: "ERROR", errorCode: matrixErrors["0,0"]! };
        return { status: "OK", value: out[0]![0]!, matrix: out, matrixErrors: Object.keys(matrixErrors).length ? matrixErrors : undefined };
      }
      const truthy = parseIfCond(cond.value ?? null);
      if (truthy === null) return { status: "ERROR", errorCode: "#VALUE!" };
      if (truthy) return evalIfBranch(args[1]!);
      return args[2] ? evalIfBranch(args[2]!) : { status: "OK", value: false };
    }
    case "IFERROR":
    case "LEGACY.IFERROR": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.IFERROR" && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const res = evaluateAst(args[0]!, ctx);
      // RT7-02: Never swallow circular reference errors inside IFERROR (Excel cannot catch circular refs!)
      if (res.status === "ERROR" && !res.reason?.startsWith("Circular reference")) {
        return args[1]!.kind === "empty_arg" ? { status: "OK", value: 0 } : evaluateAst(args[1]!, ctx);
      }
      // RT77-07: Elementwise matrix/array broadcast for IFERROR / LEGACY.IFERROR!
      if (res.status === "OK" && res.matrix && res.matrixErrors && Object.keys(res.matrixErrors).length > 0) {
        const fb = args[1]!.kind === "empty_arg" ? ({ status: "OK", value: 0 } as EvalResult) : evaluateAst(args[1]!, ctx);
        if (fb.status === "UNSUPPORTED") return fb;
        const mA = res.matrix;
        const mB = fb.status === "OK" ? (fb.matrix ?? [[fb.value ?? null]]) : [[null]];
        const rA = mA.length, cA = mA[0]?.length ?? 1;
        const rB = mB.length, cB = mB[0]?.length ?? 1;
        const nR = Math.max(rA, rB), nC = Math.max(cA, cB);
        if (nR * nC > MAX_RANGE_CELLS) return { status: "UNSUPPORTED", reason: "IFERROR array exceeds safety cell cap." };
        const out: EvalScalar[][] = [];
        const matrixErrors: Record<string, string> = {};
        for (let r = 0; r < nR; r++) {
          const row: EvalScalar[] = [];
          for (let c = 0; c < nC; c++) {
            const ar = rA === 1 ? 0 : r, ac = cA === 1 ? 0 : c;
            const errA = ar < rA && ac < cA ? res.matrixErrors[`${ar},${ac}`] : "#N/A";
            if (errA) {
              if (fb.status === "ERROR") {
                matrixErrors[`${r},${c}`] = fb.errorCode ?? "#VALUE!";
                row.push(null);
              } else {
                const br = rB === 1 ? 0 : r, bc = cB === 1 ? 0 : c;
                if (br >= rB || bc >= cB) {
                  matrixErrors[`${r},${c}`] = "#N/A";
                  row.push(null);
                } else if (fb.matrixErrors?.[`${br},${bc}`]) {
                  matrixErrors[`${r},${c}`] = fb.matrixErrors[`${br},${bc}`]!;
                  row.push(null);
                } else row.push(mB[br]![bc] ?? null);
              }
            } else {
              row.push(mA[ar]![ac] ?? null);
            }
          }
          out.push(row);
        }
        if (nR === 1 && nC === 1 && matrixErrors["0,0"]) return { status: "ERROR", errorCode: matrixErrors["0,0"]! };
        return { status: "OK", value: out[0]![0]!, matrix: out, matrixErrors: Object.keys(matrixErrors).length ? matrixErrors : undefined };
      }
      return res;
    }
    case "IFS":
    case "LEGACY.IFS": {
      if (args.length < 2 || args.length % 2 !== 0) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.IFS" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      for (let i = 0; i + 1 < args.length; i += 2) {
        const c = evaluateAst(args[i]!, ctx);
        if (c.status !== "OK") return c;
        if (typeof c.value === "boolean") {
          if (c.value) return evaluateAst(args[i + 1]!, ctx);
        } else if (typeof c.value === "string" && /^(?:true|false)$/i.test(c.value.trim())) {
          // RT84-14: Excel IFS coerces case-insensitive "TRUE"/"FALSE" text conditions
          if (c.value.trim().toLowerCase() === "true") return evaluateAst(args[i + 1]!, ctx);
        } else {
          const cn = toArithNum(c.value);
          if (Number.isNaN(cn)) return { status: "ERROR", errorCode: "#VALUE!" };
          if (cn !== 0) return evaluateAst(args[i + 1]!, ctx);
        }
      }
      return { status: "ERROR", errorCode: "#N/A" };
    }
    case "AND":
    case "LEGACY.AND":
    case "OR":
    case "LEGACY.OR": {
      if (args.length < 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if ((fn === "LEGACY.AND" || fn === "LEGACY.OR") && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const isLegacy = fn === "LEGACY.AND" || fn === "LEGACY.OR";
      const bools: boolean[] = [];
      for (const a of args) {
        if (isLegacy && a.kind !== "range" && a.kind !== "ref") {
          // RT77-15: Direct scalar string literals in LEGACY.AND/OR coerce "TRUE"/"FALSE" and reject arbitrary text/"" with #VALUE! (matching Excel/LEGACY.XOR)!
          const r = evaluateAst(a, ctx);
          if (r.status !== "OK") return r;
          if (typeof r.value === "boolean") bools.push(r.value);
          else if (r.value === null) bools.push(false);
          else if (typeof r.value === "string" && /^(?:true|false)$/i.test(r.value.trim())) {
            bools.push(r.value.trim().toLowerCase() === "true");
          } else {
            const n = toArithNum(r.value);
            if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
            bools.push(n !== 0);
          }
          continue;
        }
        const r = collectRangeCells(a, ctx);
        if (r.status !== "OK") return r;
        for (const v of r.values) {
          if (typeof v === "boolean") bools.push(v);
          else if (typeof v === "number") bools.push(v !== 0);
        }
      }
      if (bools.length === 0) return { status: "ERROR", errorCode: "#VALUE!" };
      return { status: "OK", value: fn === "AND" || fn === "LEGACY.AND" ? bools.every(Boolean) : bools.some(Boolean) };
    }
    case "SUBTOTAL":
    case "LEGACY.SUBTOTAL": {
      if (args.length < 2 || (fn === "LEGACY.SUBTOTAL" && args.some((a) => a.kind === "empty_arg"))) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const codeRes = evaluateAst(args[0]!, ctx);
      if (codeRes.status !== "OK") return codeRes;
      if (fn === "LEGACY.SUBTOTAL" && typeof codeRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const rawCode = toArithNum(codeRes.value);
      if (!Number.isFinite(rawCode)) return { status: "ERROR", errorCode: "#VALUE!" };
      const code = Math.trunc(rawCode);
      // RT80-12: Valid Excel/Calc SUBTOTAL codes are strictly 1..11 and 101..111 (anything else -> #VALUE!)
      if (!((code >= 1 && code <= 11) || (code >= 101 && code <= 111))) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const skipHiddenRows = code >= 101;
      const baseCode = code >= 101 ? code - 100 : code;
      if (baseCode === 3) {
        let cnt = 0;
        for (const a of args.slice(1)) {
          if (a.kind === "empty_arg") continue;
          const refN = resolveAstToRefNode(a, ctx);
          if (!refN) {
            const ev = evaluateAst(a, ctx);
            if (ev.status !== "OK") return { status: ev.status, errorCode: ev.errorCode, reason: ev.reason };
            if (ev.matrix) {
              for (const row of ev.matrix) for (const v of row) if (v !== null && v !== "") cnt++;
            } else if (ev.value !== null && ev.value !== undefined) {
              cnt++;
            }
            continue;
          }
          if (refN.kind === "ref") {
            const sh = refN.ref.sheet ?? ctx.currentSheet;
            if (skipHiddenRows && ctx.isRowHidden?.(sh, refN.ref.row)) continue;
            if (ctx.isCellFormulaSubtotal?.(sh, refN.ref.col, refN.ref.row)) continue;
            const cr = ctx.getCellValue(sh, refN.ref.col, refN.ref.row);
            if (cr.status === "UNSUPPORTED" || (cr.status === "ERROR" && cr.reason?.startsWith("Circular reference"))) return cr;
            if (cr.status === "ERROR" || (cr.value !== null && cr.value !== undefined && cr.value !== "")) cnt++;
          } else {
            const sh = refN.start.sheet ?? ctx.currentSheet;
            const c1 = Math.min(refN.start.col, refN.end.col);
            const c2 = Math.max(refN.start.col, refN.end.col);
            const r1 = Math.min(refN.start.row, refN.end.row);
            const r2 = Math.max(refN.start.row, refN.end.row);
            if ((c2 - c1 + 1) * (r2 - r1 + 1) > MAX_RANGE_CELLS) return { status: "UNSUPPORTED", reason: "Range exceeded safety cell cap." };
            for (let r = r1; r <= r2; r++) {
              if (skipHiddenRows && ctx.isRowHidden?.(sh, r)) continue;
              for (let c = c1; c <= c2; c++) {
                if (ctx.isCellFormulaSubtotal?.(sh, c, r)) continue;
                const cr = ctx.getCellValue(sh, c, r);
                if (cr.status === "UNSUPPORTED" || (cr.status === "ERROR" && cr.reason?.startsWith("Circular reference"))) return cr;
                if (cr.status === "ERROR" || (cr.value !== null && cr.value !== undefined && cr.value !== "")) cnt++;
              }
            }
          }
        }
        return { status: "OK", value: cnt };
      }
      const r = collectNums(args.slice(1), { skipHiddenRows, skipNestedSubtotals: true });
      if (r.status !== "OK") return r;
      if (baseCode === 9) return { status: "OK", value: r.nums.reduce((a, b) => a + b, 0) };
      if (baseCode === 1) return r.nums.length ? { status: "OK", value: r.nums.reduce((a, b) => a + b, 0) / r.nums.length } : { status: "ERROR", errorCode: "#DIV/0!" };
      if (baseCode === 2) return { status: "OK", value: r.nums.length };
      if (baseCode === 4) return { status: "OK", value: r.nums.length ? Math.max(...r.nums) : 0 };
      if (baseCode === 5) return { status: "OK", value: r.nums.length ? Math.min(...r.nums) : 0 };
      if (baseCode === 6) return { status: "OK", value: r.nums.length ? r.nums.reduce((a, b) => a * b, 1) : 0 };
      // RT80-12: Full support for codes 7 (STDEV), 8 (STDEVP), 10 (VAR), 11 (VARP) & 107/108/110/111!
      const isSample = baseCode === 7 || baseCode === 10;
      if (r.nums.length < (isSample ? 2 : 1)) return { status: "ERROR", errorCode: "#DIV/0!" };
      const mean = r.nums.reduce((a, b) => a + b, 0) / r.nums.length;
      const ss = r.nums.reduce((a, b) => a + (b - mean) * (b - mean), 0);
      const variance = ss / (isSample ? r.nums.length - 1 : r.nums.length);
      const out = baseCode === 7 || baseCode === 8 ? Math.sqrt(variance) : variance;
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "SUMIF":
    case "LEGACY.SUMIF": {
      if (args.length < 2 || args.length > 3 || (fn === "LEGACY.SUMIF" && args.some((a) => a.kind === "empty_arg"))) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (fn === "LEGACY.SUMIF") {
        if (!resolveAstToRefNode(args[0]!, ctx)) return { status: "ERROR", errorCode: "#VALUE!" };
        if (args[2] && !resolveAstToRefNode(args[2], ctx)) return { status: "ERROR", errorCode: "#VALUE!" };
      }
      // RT80-11: Exact 2D shape validation via getRangeMatrix!
      const critMat = getRangeMatrix(args[0]!, ctx);
      if (critMat.status !== "OK") return critMat;
      const crit = evaluateAst(args[1]!, ctx);
      if (crit.status !== "OK") return crit;
      const sumMat = args[2] && args[2].kind !== "empty_arg" ? getRangeMatrix(args[2], ctx) : critMat;
      if (sumMat.status !== "OK") return sumMat;
      if (
        sumMat.matrix.length !== critMat.matrix.length ||
        (sumMat.matrix[0]?.length ?? 0) !== (critMat.matrix[0]?.length ?? 0)
      ) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      let total = 0;
      for (let r = 0; r < critMat.matrix.length; r++) {
        const cRow = critMat.matrix[r]!;
        const sRow = sumMat.matrix[r]!;
        for (let c = 0; c < cRow.length; c++) {
          if (matchesCriteria(cRow[c] ?? null, crit.value ?? null)) {
            const sv = sRow[c];
            if (typeof sv === "number" && Number.isFinite(sv)) total += sv;
          }
        }
      }
      return { status: "OK", value: total };
    }
    case "SUMIFS":
    case "LEGACY.SUMIFS": {
      if (args.length < 3 || args.length % 2 === 0 || (fn === "LEGACY.SUMIFS" && args.some((a) => a.kind === "empty_arg"))) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (fn === "LEGACY.SUMIFS" && !resolveAstToRefNode(args[0]!, ctx)) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      // RT80-11: Exact 2D shape validation via getRangeMatrix!
      const sumMat = getRangeMatrix(args[0]!, ctx);
      if (sumMat.status !== "OK") return sumMat;
      const rows = sumMat.matrix.length;
      const cols = sumMat.matrix[0]?.length ?? 0;
      const pairs: Array<{ mat: EvalScalar[][]; crit: EvalScalar }> = [];
      for (let i = 1; i + 1 < args.length; i += 2) {
        if (fn === "LEGACY.SUMIFS" && !resolveAstToRefNode(args[i]!, ctx)) {
          return { status: "ERROR", errorCode: "#VALUE!" };
        }
        const cm = getRangeMatrix(args[i]!, ctx);
        if (cm.status !== "OK") return cm;
        if (cm.matrix.length !== rows || (cm.matrix[0]?.length ?? 0) !== cols) {
          return { status: "ERROR", errorCode: "#VALUE!" };
        }
        const cv = evaluateAst(args[i + 1]!, ctx);
        if (cv.status !== "OK") return cv;
        pairs.push({ mat: cm.matrix, crit: cv.value ?? null });
      }
      let total = 0;
      for (let r = 0; r < rows; r++) {
        for (let c = 0; c < cols; c++) {
          if (pairs.every((p) => matchesCriteria(p.mat[r]?.[c] ?? null, p.crit))) {
            const sv = sumMat.matrix[r]?.[c];
            if (typeof sv === "number" && Number.isFinite(sv)) total += sv;
          }
        }
      }
      return { status: "OK", value: total };
    }
    case "SUMPRODUCT":
    case "LEGACY.SUMPRODUCT": {
      if (args.length < 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const isLegacySp = fn === "LEGACY.SUMPRODUCT";
      const shapes: Array<{ rows: number; cols: number; values: EvalScalar[]; isScalar: boolean }> = [];
      for (const a of args) {
        if (isLegacySp && a.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
        const s = collectPairedArrayShape(a, ctx);
        if (s.status !== "OK") return s;
        if (isLegacySp && s.isScalar && typeof s.values[0] === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        shapes.push({ rows: s.rows, cols: s.cols, values: s.values, isScalar: s.isScalar });
      }
      const r0 = shapes[0]!.rows;
      const c0 = shapes[0]!.cols;
      const len = shapes[0]!.values.length;
      if (shapes.some((s) => s.rows !== r0 || s.cols !== c0 || s.values.length !== len)) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      // RT55-12: Excel treats booleans inside non-scalar range/array SUMPRODUCT args as 0 (not 1); direct scalar booleans coerce on Excel SUMPRODUCT!
      let sum = 0;
      for (let i = 0; i < len; i++) {
        let prod = 1;
        for (const s of shapes) {
          const v = s.values[i];
          prod *= typeof v === "number" ? v : s.isScalar && typeof v === "boolean" ? (v ? 1 : 0) : 0;
        }
        sum += prod;
      }
      return Number.isFinite(sum) ? { status: "OK", value: sum } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "PRODUCT":
    case "LEGACY.PRODUCT": {
      // RT3-06 & RT3-08: Excel requires >= 1 arg; direct scalar args coerce/error on bad text, ranges skip text/blanks!
      if (args.length < 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const isLegacyProd = fn === "LEGACY.PRODUCT";
      let prod = 1;
      let count = 0;
      for (const a of args) {
        if (a.kind === "empty_arg") {
          if (isLegacyProd) return { status: "ERROR", errorCode: "#VALUE!" };
          continue;
        }
        if (a.kind === "range") {
          const r = collectRangeCells(a, ctx);
          if (r.status !== "OK") return r;
          for (const v of r.values) {
            if (typeof v === "number" && Number.isFinite(v)) {
              prod *= v;
              count++;
            }
          }
        } else {
          const r = evaluateAst(a, ctx);
          if (r.status !== "OK") return r;
          if (r.matrix) {
            for (let rr = 0; rr < r.matrix.length; rr++) {
              const row = r.matrix[rr]!;
              for (let cc = 0; cc < row.length; cc++) {
                const ec = r.matrixErrors?.[`${rr},${cc}`];
                if (ec) return { status: "ERROR", errorCode: ec };
                const cellVal = row[cc];
                if (typeof cellVal === "number" && Number.isFinite(cellVal)) {
                  prod *= cellVal;
                  count++;
                }
              }
            }
          } else {
            if (isLegacyProd && typeof r.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
            const n = toArithNum(r.value);
            if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
            if (!Number.isFinite(n)) return { status: "ERROR", errorCode: "#NUM!" };
            prod *= n;
            count++;
          }
        }
      }
      if (!Number.isFinite(prod)) return { status: "ERROR", errorCode: "#NUM!" };
      return { status: "OK", value: count === 0 ? 0 : prod };
    }
    case "POWER":
    case "LEGACY.POWER": {
      if (args.length < 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.POWER" && (args.length !== 2 || args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const b = evaluateAst(args[0]!, ctx);
      if (b.status !== "OK") return b;
      const e = evaluateAst(args[1]!, ctx);
      if (e.status !== "OK") return e;
      if (fn === "LEGACY.POWER" && (typeof b.value === "boolean" || typeof e.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const bn = toArithNum(b.value);
      const en = toArithNum(e.value);
      if (Number.isNaN(bn) || Number.isNaN(en)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(bn) || !Number.isFinite(en)) return { status: "ERROR", errorCode: "#NUM!" };
      if (bn === 0 && en === 0) return { status: "ERROR", errorCode: "#NUM!" };
      // RT55-06: POWER(0, negative) is division by zero -> #DIV/0! in both Excel & LibreOffice Calc!
      if (bn === 0 && en < 0) return { status: "ERROR", errorCode: "#DIV/0!" };
      const res = Math.pow(bn, en);
      if (!Number.isFinite(res)) return { status: "ERROR", errorCode: "#NUM!" };
      return { status: "OK", value: res };
    }
    case "SQRT":
    case "LEGACY.SQRT": {
      if (fn === "LEGACY.SQRT" ? args.length !== 1 : args.length < 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.SQRT" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const a = evaluateAst(args[0]!, ctx);
      if (a.status !== "OK") return a;
      if (fn === "LEGACY.SQRT" && typeof a.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const n = toArithNum(a.value);
      if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(n) || n < 0) return { status: "ERROR", errorCode: "#NUM!" };
      const res = Math.sqrt(n);
      return { status: "OK", value: res === 0 ? 0 : res };
    }
    case "MOD":
    case "LEGACY.MOD": {
      if (args.length < 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.MOD" && (args.length !== 2 || args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const a = evaluateAst(args[0]!, ctx);
      if (a.status !== "OK") return a;
      const b = evaluateAst(args[1]!, ctx);
      if (b.status !== "OK") return b;
      if (fn === "LEGACY.MOD" && (typeof a.value === "boolean" || typeof b.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const n = toArithNum(a.value);
      const d = toArithNum(b.value);
      if (Number.isNaN(n) || Number.isNaN(d)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(n) || !Number.isFinite(d)) return { status: "ERROR", errorCode: "#NUM!" };
      if (d === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
      // Excel MOD matches divisor sign: n - d * floor(n / d); guard overflow (RT3-06!) & FP remainder drift (RT55-15!)
      const rawRes = n - d * Math.floor(n / d);
      if (!Number.isFinite(rawRes)) return { status: "ERROR", errorCode: "#NUM!" };
      const eps = 1e-12 * Math.max(Math.abs(d), Math.abs(n), 1);
      const res = Math.abs(rawRes) <= eps || Math.abs(rawRes - d) <= eps ? 0 : rawRes;
      return { status: "OK", value: res === 0 ? 0 : res };
    }
    case "SIGN":
    case "LEGACY.SIGN": {
      if (fn === "LEGACY.SIGN" ? args.length !== 1 : args.length < 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.SIGN" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const a = evaluateAst(args[0]!, ctx);
      if (a.status !== "OK") return a;
      if (fn === "LEGACY.SIGN" && typeof a.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const n = toArithNum(a.value);
      if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(n)) return { status: "ERROR", errorCode: "#NUM!" };
      return { status: "OK", value: n > 0 ? 1 : n < 0 ? -1 : 0 };
    }
    case "NPV":
    case "LEGACY.NPV": {
      if (args.length < 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.NPV" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const rRes = evaluateAst(args[0]!, ctx);
      if (rRes.status !== "OK") return rRes;
      if (rRes.matrix && (rRes.matrix.length > 1 || (rRes.matrix[0]?.length ?? 0) > 1)) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (fn === "LEGACY.NPV" && typeof rRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const rate = toArithNum(rRes.value);
      if (Number.isNaN(rate)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (rate === -1) return { status: "ERROR", errorCode: "#DIV/0!" };
      // RT3-08 + RT71-13: Direct scalar args coerce/error on non-numeric text; single-cell refs, ranges & dynamic matrices skip text/blanks like Excel!
      const cfNums: number[] = [];
      for (const a of args.slice(1)) {
        if (a.kind === "range") {
          const r = collectRangeCells(a, ctx);
          if (r.status !== "OK") return r;
          for (const v of r.values) {
            if (typeof v === "number" && Number.isFinite(v)) cfNums.push(v);
          }
        } else {
          const r = evaluateAst(a, ctx);
          if (r.status !== "OK") return r;
          if (r.matrix) {
            if (r.matrixErrors) {
              for (const ec of Object.values(r.matrixErrors)) {
                if (ec) return { status: "ERROR", errorCode: ec };
              }
            }
            for (const row of r.matrix) {
              for (const v of row) {
                if (typeof v === "number" && Number.isFinite(v)) cfNums.push(v);
              }
            }
          } else if (a.kind === "ref") {
            if (typeof r.value === "number" && Number.isFinite(r.value)) cfNums.push(r.value);
          } else {
            if (fn === "LEGACY.NPV" && typeof r.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
            const n = toArithNum(r.value);
            if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
            cfNums.push(n);
          }
        }
      }
      let npv = 0;
      for (let i = 0; i < cfNums.length; i++) {
        npv += cfNums[i]! / Math.pow(1 + rate, i + 1);
      }
      if (!Number.isFinite(npv)) return { status: "ERROR", errorCode: "#NUM!" };
      return { status: "OK", value: npv };
    }
    case "PMT":
    case "LEGACY.PMT": {
      if (args.length < 3 || args.length > 5) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.PMT" && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg" || args[2]!.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const rRes = evaluateAst(args[0]!, ctx);
      if (rRes.status !== "OK") return rRes;
      const nRes = evaluateAst(args[1]!, ctx);
      if (nRes.status !== "OK") return nRes;
      const pvRes = evaluateAst(args[2]!, ctx);
      if (pvRes.status !== "OK") return pvRes;
      if (fn === "LEGACY.PMT" && (typeof rRes.value === "boolean" || typeof nRes.value === "boolean" || typeof pvRes.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      let fv = 0;
      if (args[3] && args[3].kind !== "empty_arg") {
        const fvRes = evaluateAst(args[3], ctx);
        if (fvRes.status !== "OK") return fvRes;
        if (fn === "LEGACY.PMT" && typeof fvRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        fv = toArithNum(fvRes.value);
      }
      let pmtType = 0;
      if (args[4] && args[4].kind !== "empty_arg") {
        const tRes = evaluateAst(args[4], ctx);
        if (tRes.status !== "OK") return tRes;
        if (fn === "LEGACY.PMT" && typeof tRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        const tNum = toArithNum(tRes.value);
        if (Number.isNaN(tNum)) return { status: "ERROR", errorCode: "#VALUE!" };
        pmtType = tNum !== 0 ? 1 : 0;
      }
      const rate = toArithNum(rRes.value);
      const nper = toArithNum(nRes.value);
      const pv = toArithNum(pvRes.value);
      if (Number.isNaN(rate) || Number.isNaN(nper) || Number.isNaN(pv) || Number.isNaN(fv)) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (nper === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
      if (Math.abs(rate) < 1e-15) {
        const res = -(pv + fv) / nper;
        return Number.isFinite(res) ? { status: "OK", value: res } : { status: "ERROR", errorCode: "#NUM!" };
      }
      // RT3-06: Guard rate <= -1, tiny-rate underflow (pvif === 1), and non-finite overflow -> #NUM!
      if (rate <= -1) return { status: "ERROR", errorCode: "#NUM!" };
      const pvif = Math.pow(1 + rate, nper);
      if (!Number.isFinite(pvif) || pvif === 1) return { status: "ERROR", errorCode: "#NUM!" };
      const pmt = (rate / (pvif - 1)) * -(pv * pvif + fv);
      const finalPmt = pmtType === 1 ? pmt / (1 + rate) : pmt;
      if (!Number.isFinite(finalPmt)) return { status: "ERROR", errorCode: "#NUM!" };
      return { status: "OK", value: finalPmt };
    }
    case "FV":
    case "LEGACY.FV": {
      if (args.length < 3 || args.length > 5) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.FV" && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg" || args[2]!.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const rRes = evaluateAst(args[0]!, ctx);
      if (rRes.status !== "OK") return rRes;
      const nRes = evaluateAst(args[1]!, ctx);
      if (nRes.status !== "OK") return nRes;
      const pRes = evaluateAst(args[2]!, ctx);
      if (pRes.status !== "OK") return pRes;
      if (fn === "LEGACY.FV" && (typeof rRes.value === "boolean" || typeof nRes.value === "boolean" || typeof pRes.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      let pv = 0;
      if (args[3] && args[3].kind !== "empty_arg") {
        const pvRes = evaluateAst(args[3], ctx);
        if (pvRes.status !== "OK") return pvRes;
        if (fn === "LEGACY.FV" && typeof pvRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        pv = toArithNum(pvRes.value);
      }
      let pType = 0;
      if (args[4] && args[4].kind !== "empty_arg") {
        const tRes = evaluateAst(args[4], ctx);
        if (tRes.status !== "OK") return tRes;
        if (fn === "LEGACY.FV" && typeof tRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        const tn = toArithNum(tRes.value);
        if (Number.isNaN(tn)) return { status: "ERROR", errorCode: "#VALUE!" };
        pType = tn !== 0 ? 1 : 0;
      }
      const rate = toArithNum(rRes.value);
      const nper = toArithNum(nRes.value);
      const pmt = toArithNum(pRes.value);
      if (Number.isNaN(rate) || Number.isNaN(nper) || Number.isNaN(pmt) || Number.isNaN(pv)) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      // RT4-13: Cancellation-free evaluation near rate = 0 using expm1 / log1p
      if (Math.abs(rate) < 1e-15) {
        const out = -(pv + pmt * nper);
        return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
      }
      if (rate <= -1) return { status: "ERROR", errorCode: "#NUM!" };
      const nLog = nper * Math.log1p(rate);
      const term = Math.exp(nLog);
      const annuity = Math.expm1(nLog) / rate;
      const fv = -(pv * term + pmt * (1 + rate * pType) * annuity);
      return Number.isFinite(fv) ? { status: "OK", value: fv } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "PV":
    case "LEGACY.PV": {
      if (args.length < 3 || args.length > 5) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.PV" && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg" || args[2]!.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const rRes = evaluateAst(args[0]!, ctx);
      if (rRes.status !== "OK") return rRes;
      const nRes = evaluateAst(args[1]!, ctx);
      if (nRes.status !== "OK") return nRes;
      const pRes = evaluateAst(args[2]!, ctx);
      if (pRes.status !== "OK") return pRes;
      if (fn === "LEGACY.PV" && (typeof rRes.value === "boolean" || typeof nRes.value === "boolean" || typeof pRes.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      let fv = 0;
      if (args[3] && args[3].kind !== "empty_arg") {
        const fvRes = evaluateAst(args[3], ctx);
        if (fvRes.status !== "OK") return fvRes;
        if (fn === "LEGACY.PV" && typeof fvRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        fv = toArithNum(fvRes.value);
      }
      let pType = 0;
      if (args[4] && args[4].kind !== "empty_arg") {
        const tRes = evaluateAst(args[4], ctx);
        if (tRes.status !== "OK") return tRes;
        if (fn === "LEGACY.PV" && typeof tRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        const tn = toArithNum(tRes.value);
        if (Number.isNaN(tn)) return { status: "ERROR", errorCode: "#VALUE!" };
        pType = tn !== 0 ? 1 : 0;
      }
      const rate = toArithNum(rRes.value);
      const nper = toArithNum(nRes.value);
      const pmt = toArithNum(pRes.value);
      if (Number.isNaN(rate) || Number.isNaN(nper) || Number.isNaN(pmt) || Number.isNaN(fv)) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      // RT4-13: Cancellation-free evaluation near rate = 0 using expm1 / log1p
      if (Math.abs(rate) < 1e-15) {
        const out = -(fv + pmt * nper);
        return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
      }
      if (rate <= -1) return { status: "ERROR", errorCode: "#NUM!" };
      const nLog = nper * Math.log1p(rate);
      const term = Math.exp(nLog);
      if (!Number.isFinite(term) || term === 0) return { status: "ERROR", errorCode: "#NUM!" };
      const annuity = Math.expm1(nLog) / rate;
      const pv = -(fv + pmt * (1 + rate * pType) * annuity) / term;
      return Number.isFinite(pv) ? { status: "OK", value: pv } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "IRR":
    case "LEGACY.IRR": {
      if (args.length < 1 || args.length > 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.IRR" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const cfs = collectNums([args[0]!]);
      if (cfs.status !== "OK") return cfs;
      const hasPos = cfs.nums.some((v) => v > 0);
      const hasNeg = cfs.nums.some((v) => v < 0);
      if (!hasPos || !hasNeg) return { status: "ERROR", errorCode: "#NUM!" };
      let guess = 0.1;
      if (args[1] && args[1].kind !== "empty_arg") {
        const gRes = evaluateAst(args[1], ctx);
        if (gRes.status !== "OK") return gRes;
        if (fn === "LEGACY.IRR" && typeof gRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        guess = toArithNum(gRes.value);
        // RT4-04: Non-numeric guess -> #VALUE!, invalid domain guess <= -1 -> #NUM!
        if (Number.isNaN(guess)) return { status: "ERROR", errorCode: "#VALUE!" };
        if (guess <= -1) return { status: "ERROR", errorCode: "#NUM!" };
      }
      const scale = Math.max(1e-300, ...cfs.nums.map((v) => Math.abs(v)));
      const evalNpv = (x: number): { f: number; df: number } | null => {
        if (x <= -1) return null;
        let f = 0;
        let df = 0;
        const onePlusX = 1 + x;
        for (let t = 0; t < cfs.nums.length; t++) {
          const denom = Math.pow(onePlusX, t);
          if (!Number.isFinite(denom) || denom === 0) return null;
          const term = cfs.nums[t]! / denom;
          f += term;
          if (t > 0) df -= (t * term) / onePlusX;
        }
        return Number.isFinite(f) && Number.isFinite(df) ? { f, df } : null;
      };
      // RT4-04: Damped Newton-Raphson with scale-relative tolerance
      let r = guess;
      for (let iter = 0; iter < 100; iter++) {
        const ev = evalNpv(r);
        if (!ev) break;
        if (Math.abs(ev.f) <= 1e-10 * scale) {
          return { status: "OK", value: r };
        }
        if (Math.abs(ev.df) < 1e-300) break;
        const rawStep = ev.f / ev.df;
        let alpha = 1;
        let nextR = r - rawStep;
        while (alpha > 1e-6 && (!Number.isFinite(nextR) || nextR <= -1 || !evalNpv(nextR))) {
          alpha *= 0.5;
          nextR = r - alpha * rawStep;
        }
        if (!Number.isFinite(nextR) || nextR <= -1) break;
        if (Math.abs(nextR - r) < 1e-11) {
          const check = evalNpv(nextR);
          if (check && Math.abs(check.f) <= 1e-6 * scale) {
            return { status: "OK", value: nextR };
          }
          break;
        }
        r = nextR;
      }
      // RT4-04: Bracketed bisection fallback for steep negative/high IRR series where Newton diverges!
      const grid = [-0.9999, -0.99, -0.9, -0.75, -0.5, -0.25, -0.1, 0, 0.1, 0.25, 0.5, 1, 2, 5, 10, 50, 200];
      let prevX = grid[0]!;
      let prevF = evalNpv(prevX)?.f;
      for (let gi = 1; gi < grid.length; gi++) {
        const curX = grid[gi]!;
        const curF = evalNpv(curX)?.f;
        if (prevF !== undefined && curF !== undefined && prevF * curF <= 0) {
          let lo = prevX;
          let hi = curX;
          let fLo = prevF;
          for (let bi = 0; bi < 100; bi++) {
            const mid = (lo + hi) / 2;
            const fMid = evalNpv(mid)?.f;
            if (fMid === undefined) break;
            if (Math.abs(fMid) <= 1e-10 * scale || hi - lo < 1e-11) {
              return { status: "OK", value: mid };
            }
            if (fLo * fMid <= 0) {
              hi = mid;
            } else {
              lo = mid;
              fLo = fMid;
            }
          }
        }
        prevX = curX;
        prevF = curF;
      }
      return { status: "ERROR", errorCode: "#NUM!" };
    }
    case "RATE":
    case "LEGACY.RATE": {
      if (args.length < 3 || args.length > 6) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.RATE" && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg" || args[2]!.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const nRes = evaluateAst(args[0]!, ctx);
      if (nRes.status !== "OK") return nRes;
      const pRes = evaluateAst(args[1]!, ctx);
      if (pRes.status !== "OK") return pRes;
      const pvRes = evaluateAst(args[2]!, ctx);
      if (pvRes.status !== "OK") return pvRes;
      if (fn === "LEGACY.RATE" && (typeof nRes.value === "boolean" || typeof pRes.value === "boolean" || typeof pvRes.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      let fv = 0;
      if (args[3] && args[3].kind !== "empty_arg") {
        const fvRes = evaluateAst(args[3], ctx);
        if (fvRes.status !== "OK") return fvRes;
        if (fn === "LEGACY.RATE" && typeof fvRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        fv = toArithNum(fvRes.value);
      }
      let pType = 0;
      if (args[4] && args[4].kind !== "empty_arg") {
        const tRes = evaluateAst(args[4], ctx);
        if (tRes.status !== "OK") return tRes;
        if (fn === "LEGACY.RATE" && typeof tRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        const tn = toArithNum(tRes.value);
        if (Number.isNaN(tn)) return { status: "ERROR", errorCode: "#VALUE!" };
        pType = tn !== 0 ? 1 : 0;
      }
      let r = 0.1;
      if (args[5] && args[5].kind !== "empty_arg") {
        const gRes = evaluateAst(args[5], ctx);
        if (gRes.status !== "OK") return gRes;
        if (fn === "LEGACY.RATE" && typeof gRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        r = toArithNum(gRes.value);
      }
      const nper = toArithNum(nRes.value);
      const pmt = toArithNum(pRes.value);
      const pv = toArithNum(pvRes.value);
      // RT4-03: Separate #VALUE! (NaN coercion) from #NUM! (domain violation)
      if (Number.isNaN(nper) || Number.isNaN(pmt) || Number.isNaN(pv) || Number.isNaN(fv) || Number.isNaN(r)) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (nper <= 0 || r <= -1) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const scale = Math.max(1e-300, Math.abs(pv), Math.abs(fv), Math.abs(pmt * nper));
      // RT4-03: Exact 0% short-circuit avoids near-zero oscillation on RATE(1, 100, -100)!
      if (Math.abs(pv + pmt * nper + fv) <= 1e-12 * scale) {
        return { status: "OK", value: 0 };
      }
      // RT4-03: Exact analytical value & derivative using expm1/log1p (no central-diff r - eps <= -1 bug!)
      const evalRateFD = (x: number): { f: number; df: number } | null => {
        if (x <= -1) return null;
        if (Math.abs(x) < 1e-8) {
          const c2 = (nper * (nper - 1)) / 2;
          const c3 = (c2 * (nper - 2)) / 3;
          const f =
            pv * (1 + nper * x + c2 * x * x) +
            pmt * (1 + x * pType) * (nper + c2 * x + c3 * x * x) +
            fv;
          const df =
            pv * (nper + 2 * c2 * x) +
            pmt * (pType * (nper + c2 * x) + (1 + x * pType) * (c2 + 2 * c3 * x));
          return Number.isFinite(f) && Number.isFinite(df) ? { f, df } : null;
        }
        const log1pX = Math.log1p(x);
        const nLog = nper * log1pX;
        const term = Math.exp(nLog);
        const exm1 = Math.expm1(nLog);
        const termMinus1 = Math.exp((nper - 1) * log1pX);
        const ann = exm1 / x;
        const dAnn = (nper * termMinus1 * x - exm1) / (x * x);
        const f = pv * term + pmt * (1 + x * pType) * ann + fv;
        const df = pv * nper * termMinus1 + pmt * (pType * ann + (1 + x * pType) * dAnn);
        return Number.isFinite(f) && Number.isFinite(df) ? { f, df } : null;
      };
      for (let iter = 0; iter < 100; iter++) {
        const ev = evalRateFD(r);
        if (!ev) break;
        if (Math.abs(ev.f) <= 1e-10 * scale) return { status: "OK", value: r };
        if (Math.abs(ev.df) < 1e-300) break;
        const rawStep = ev.f / ev.df;
        let alpha = 1;
        let nextR = r - rawStep;
        while (alpha > 1e-6 && (!Number.isFinite(nextR) || nextR <= -1 || !evalRateFD(nextR))) {
          alpha *= 0.5;
          nextR = r - alpha * rawStep;
        }
        if (!Number.isFinite(nextR) || nextR <= -1) break;
        if (Math.abs(nextR - r) < 1e-11) {
          const check = evalRateFD(nextR);
          if (check && Math.abs(check.f) <= 1e-6 * scale) return { status: "OK", value: nextR };
          break;
        }
        r = nextR;
      }
      return { status: "ERROR", errorCode: "#NUM!" };
    }
    case "LN":
    case "LEGACY.LN": {
      if (args.length < 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.LN" && (args.length !== 1 || args[0]!.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const a = evaluateAst(args[0]!, ctx);
      if (a.status !== "OK") return a;
      if (fn === "LEGACY.LN" && typeof a.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const n = toArithNum(a.value);
      if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(n) || n <= 0) return { status: "ERROR", errorCode: "#NUM!" };
      return { status: "OK", value: Math.log(n) };
    }
    case "LOG":
    case "LEGACY.LOG": {
      if (args.length < 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.LOG" && (args.length > 2 || args[0]!.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const a = evaluateAst(args[0]!, ctx);
      if (a.status !== "OK") return a;
      if (fn === "LEGACY.LOG" && typeof a.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const n = toArithNum(a.value);
      let base = 10;
      if (args[1]) {
        if (args[1].kind === "empty_arg") {
          if (fn === "LEGACY.LOG") return { status: "ERROR", errorCode: "#VALUE!" };
        } else {
          const b = evaluateAst(args[1], ctx);
          if (b.status !== "OK") return b;
          if (fn === "LEGACY.LOG" && typeof b.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
          base = toArithNum(b.value);
        }
      }
      if (Number.isNaN(n) || Number.isNaN(base)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(n) || !Number.isFinite(base) || n <= 0 || base <= 0 || base === 1) return { status: "ERROR", errorCode: "#NUM!" };
      // RT55-15: Use exact Math.log10 when base === 10 (avoiding LOG(1000,10)=2.9999999999999996!) and Math.log2 when base === 2!
      const out = base === 10 ? Math.log10(n) : base === 2 ? Math.log2(n) : Math.log(n) / Math.log(base);
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "EXP":
    case "LEGACY.EXP": {
      if (fn === "LEGACY.EXP" ? args.length !== 1 : args.length < 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.EXP" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const a = evaluateAst(args[0]!, ctx);
      if (a.status !== "OK") return a;
      if (fn === "LEGACY.EXP" && typeof a.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const n = toArithNum(a.value);
      if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(n)) return { status: "ERROR", errorCode: "#NUM!" };
      const res = Math.exp(n);
      return Number.isFinite(res) ? { status: "OK", value: res } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "MEDIAN":
    case "LEGACY.MEDIAN":
    case "STDEV":
    case "LEGACY.STDEV":
    case "STDEV.S":
    case "LEGACY.STDEV.S":
    case "VAR":
    case "LEGACY.VAR":
    case "VAR.S":
    case "LEGACY.VAR.S": {
      if ((fn === "LEGACY.MEDIAN" || fn === "LEGACY.STDEV" || fn === "LEGACY.STDEV.S" || fn === "LEGACY.VAR" || fn === "LEGACY.VAR.S") && args.length < 1) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if ((fn === "LEGACY.STDEV.S" || fn === "LEGACY.VAR.S") && args.some((a) => a.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      // RT4-14 + RT46-08 + RT46-09 + RT53-17: Unwrap dynamic-array matrices (e.g. VSTACK), reject direct booleans & guard non-finite on LEGACY.*!
      const isLegacySv = fn === "LEGACY.MEDIAN" || fn === "LEGACY.STDEV" || fn === "LEGACY.STDEV.S" || fn === "LEGACY.VAR" || fn === "LEGACY.VAR.S";
      const nums: number[] = [];
      for (const a of args) {
        if (a.kind === "empty_arg") {
          if (fn === "LEGACY.MEDIAN") nums.push(0);
          continue;
        }
        if (a.kind === "range" || a.kind === "ref") {
          const r = collectRangeCells(a, ctx);
          if (r.status !== "OK") return r;
          for (const v of r.values) {
            if (typeof v === "number" && Number.isFinite(v)) nums.push(v);
          }
        } else {
          const r = evaluateAst(a, ctx);
          if (r.status !== "OK") return r;
          if (r.matrix) {
            if (r.matrixErrors) {
              const firstErr = Object.values(r.matrixErrors)[0];
              if (firstErr) return { status: "ERROR", errorCode: firstErr };
            }
            for (const row of r.matrix) {
              for (const v of row) {
                if (typeof v === "number" && Number.isFinite(v)) nums.push(v);
              }
            }
          } else {
            if (isLegacySv && typeof r.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
            const n = toArithNum(r.value);
            if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
            if (fn === "LEGACY.MEDIAN" && !Number.isFinite(n)) return { status: "ERROR", errorCode: "#NUM!" };
            nums.push(n);
          }
        }
      }
      if (fn === "MEDIAN" || fn === "LEGACY.MEDIAN") {
        if (nums.length === 0) return { status: "ERROR", errorCode: "#NUM!" };
        const sorted = [...nums].sort((a, b) => a - b);
        const mid = Math.floor(sorted.length / 2);
        const med =
          sorted.length % 2 === 1
            ? sorted[mid]!
            : sorted[mid - 1]! / 2 + sorted[mid]! / 2;
        return Number.isFinite(med) ? { status: "OK", value: med } : { status: "ERROR", errorCode: "#NUM!" };
      }
      if (nums.length < 2) return { status: "ERROR", errorCode: "#DIV/0!" };
      // Overflow-safe two-pass variance/stdev: keep exact unscaled precision below 1e150 (RT88-16)!
      let maxAbs = 0;
      for (const x of nums) maxAbs = Math.max(maxAbs, Math.abs(x));
      if (maxAbs === 0) return { status: "OK", value: 0 };
      const scale = maxAbs >= 1e150 ? maxAbs : 1;
      let sumScaled = 0;
      for (const x of nums) sumScaled += x / scale;
      const meanScaled = sumScaled / nums.length;
      let sumSqScaled = 0;
      for (const x of nums) {
        const d = x / scale - meanScaled;
        sumSqScaled += d * d;
      }
      const varScaled = sumSqScaled / (nums.length - 1);
      if (fn === "STDEV" || fn === "LEGACY.STDEV" || fn === "STDEV.S" || fn === "LEGACY.STDEV.S") {
        const sd = Math.sqrt(varScaled) * scale;
        return Number.isFinite(sd) ? { status: "OK", value: sd } : { status: "ERROR", errorCode: "#NUM!" };
      }
      const variance = varScaled * scale * scale;
      return Number.isFinite(variance) ? { status: "OK", value: variance } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "NPER":
    case "LEGACY.NPER": {
      if (args.length < 3 || args.length > 5) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.NPER" && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg" || args[2]!.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const rRes = evaluateAst(args[0]!, ctx);
      if (rRes.status !== "OK") return rRes;
      const pRes = evaluateAst(args[1]!, ctx);
      if (pRes.status !== "OK") return pRes;
      const pvRes = evaluateAst(args[2]!, ctx);
      if (pvRes.status !== "OK") return pvRes;
      if (fn === "LEGACY.NPER" && (typeof rRes.value === "boolean" || typeof pRes.value === "boolean" || typeof pvRes.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      let fv = 0;
      if (args[3] && args[3].kind !== "empty_arg") {
        const fvRes = evaluateAst(args[3], ctx);
        if (fvRes.status !== "OK") return fvRes;
        if (fn === "LEGACY.NPER" && typeof fvRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        fv = toArithNum(fvRes.value);
      }
      let pType = 0;
      if (args[4] && args[4].kind !== "empty_arg") {
        const tRes = evaluateAst(args[4], ctx);
        if (tRes.status !== "OK") return tRes;
        if (fn === "LEGACY.NPER" && typeof tRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        const tn = toArithNum(tRes.value);
        if (Number.isNaN(tn)) return { status: "ERROR", errorCode: "#VALUE!" };
        pType = tn !== 0 ? 1 : 0;
      }
      const rate = toArithNum(rRes.value);
      const pmt = toArithNum(pRes.value);
      const pv = toArithNum(pvRes.value);
      if (Number.isNaN(rate) || Number.isNaN(pmt) || Number.isNaN(pv) || Number.isNaN(fv)) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (Math.abs(rate) < 1e-15) {
        if (pmt === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
        const res = -(pv + fv) / pmt;
        return Number.isFinite(res) ? { status: "OK", value: res } : { status: "ERROR", errorCode: "#NUM!" };
      }
      if (rate <= -1) return { status: "ERROR", errorCode: "#NUM!" };
      const z = (pmt * (1 + rate * pType)) / rate;
      const num = z - fv;
      const den = pv + z;
      if (den === 0 || num / den <= 0) return { status: "ERROR", errorCode: "#NUM!" };
      // RT5-14: Cancellation-free log1p(-(pv + fv) / (pv + z)) when rate is tiny!
      const ratioMinus1 = -(pv + fv) / den;
      const res =
        Math.abs(ratioMinus1) < 0.5
          ? Math.log1p(ratioMinus1) / Math.log1p(rate)
          : Math.log(num / den) / Math.log1p(rate);
      return Number.isFinite(res) ? { status: "OK", value: res } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "IPMT":
    case "LEGACY.IPMT":
    case "PPMT":
    case "LEGACY.PPMT": {
      if (args.length < 4 || args.length > 6) return { status: "ERROR", errorCode: "#VALUE!" };
      const isLegIp = fn === "LEGACY.IPMT" || fn === "LEGACY.PPMT";
      if (isLegIp && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg" || args[2]!.kind === "empty_arg" || args[3]!.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const rRes = evaluateAst(args[0]!, ctx);
      if (rRes.status !== "OK") return rRes;
      const perRes = evaluateAst(args[1]!, ctx);
      if (perRes.status !== "OK") return perRes;
      const nRes = evaluateAst(args[2]!, ctx);
      if (nRes.status !== "OK") return nRes;
      const pvRes = evaluateAst(args[3]!, ctx);
      if (pvRes.status !== "OK") return pvRes;
      if (isLegIp && (typeof rRes.value === "boolean" || typeof perRes.value === "boolean" || typeof nRes.value === "boolean" || typeof pvRes.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      let fv = 0;
      if (args[4] && args[4].kind !== "empty_arg") {
        const fvRes = evaluateAst(args[4], ctx);
        if (fvRes.status !== "OK") return fvRes;
        if (isLegIp && typeof fvRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        fv = toArithNum(fvRes.value);
      }
      let pType = 0;
      if (args[5] && args[5].kind !== "empty_arg") {
        const tRes = evaluateAst(args[5], ctx);
        if (tRes.status !== "OK") return tRes;
        if (isLegIp && typeof tRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        const tn = toArithNum(tRes.value);
        if (Number.isNaN(tn)) return { status: "ERROR", errorCode: "#VALUE!" };
        pType = tn !== 0 ? 1 : 0;
      }
      const rate = toArithNum(rRes.value);
      const per = toArithNum(perRes.value);
      const nper = toArithNum(nRes.value);
      const pv = toArithNum(pvRes.value);
      if (Number.isNaN(rate) || Number.isNaN(per) || Number.isNaN(nper) || Number.isNaN(pv) || Number.isNaN(fv)) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (nper <= 0 || per < 1 || per > nper || rate <= -1) return { status: "ERROR", errorCode: "#NUM!" };
      let pmt: number;
      if (Math.abs(rate) < 1e-15) {
        pmt = -(pv + fv) / nper;
      } else {
        const nLog = nper * Math.log1p(rate);
        const term = Math.exp(nLog);
        const exm1 = Math.expm1(nLog);
        if (!Number.isFinite(term) || exm1 === 0) return { status: "ERROR", errorCode: "#NUM!" };
        pmt = ((rate / exm1) * -(pv * term + fv)) / (1 + rate * pType);
      }
      if (!Number.isFinite(pmt)) return { status: "ERROR", errorCode: "#NUM!" };
      let ipmt: number;
      if (Math.abs(rate) < 1e-15 || (pType === 1 && per === 1)) {
        ipmt = 0;
      } else {
        const k = per - 1;
        const kLog = k * Math.log1p(rate);
        const termK = Math.exp(kLog);
        const annK = Math.expm1(kLog) / rate;
        const fvBefore = -(pv * termK + pmt * (1 + rate * pType) * annK);
        ipmt = pType === 1 ? (fvBefore / (1 + rate)) * rate : fvBefore * rate;
      }
      const out = fn === "IPMT" || fn === "LEGACY.IPMT" ? ipmt : pmt - ipmt;
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "SLN":
    case "LEGACY.SLN": {
      if (args.length !== 3) return { status: "ERROR", errorCode: "#VALUE!" };
      if (args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const cRes = evaluateAst(args[0]!, ctx);
      if (cRes.status !== "OK") return cRes;
      const sRes = evaluateAst(args[1]!, ctx);
      if (sRes.status !== "OK") return sRes;
      const lRes = evaluateAst(args[2]!, ctx);
      if (lRes.status !== "OK") return lRes;
      if (fn === "LEGACY.SLN" && (typeof cRes.value === "boolean" || typeof sRes.value === "boolean" || typeof lRes.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const cost = toArithNum(cRes.value);
      const salvage = toArithNum(sRes.value);
      const life = toArithNum(lRes.value);
      if (Number.isNaN(cost) || Number.isNaN(salvage) || Number.isNaN(life)) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (life === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
      const res = (cost - salvage) / life;
      return Number.isFinite(res) ? { status: "OK", value: res } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "DDB":
    case "LEGACY.DDB": {
      if (args.length < 4 || args.length > 5) return { status: "ERROR", errorCode: "#VALUE!" };
      if (args.slice(0, 4).some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const cRes = evaluateAst(args[0]!, ctx);
      if (cRes.status !== "OK") return cRes;
      const sRes = evaluateAst(args[1]!, ctx);
      if (sRes.status !== "OK") return sRes;
      const lRes = evaluateAst(args[2]!, ctx);
      if (lRes.status !== "OK") return lRes;
      const pRes = evaluateAst(args[3]!, ctx);
      if (pRes.status !== "OK") return pRes;
      if (
        fn === "LEGACY.DDB" &&
        (typeof cRes.value === "boolean" ||
          typeof sRes.value === "boolean" ||
          typeof lRes.value === "boolean" ||
          typeof pRes.value === "boolean")
      ) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      let factor = 2;
      if (args[4] && args[4].kind !== "empty_arg") {
        const fRes = evaluateAst(args[4], ctx);
        if (fRes.status !== "OK") return fRes;
        if (fn === "LEGACY.DDB" && typeof fRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        factor = toArithNum(fRes.value);
      }
      const cost = toArithNum(cRes.value);
      const salvage = toArithNum(sRes.value);
      const life = toArithNum(lRes.value);
      const period = toArithNum(pRes.value);
      if (
        Number.isNaN(cost) ||
        Number.isNaN(salvage) ||
        Number.isNaN(life) ||
        Number.isNaN(period) ||
        Number.isNaN(factor)
      ) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      // RT5-01: Excel requires life >= 1 and period >= 1 (period < 1 yields negative exponent in totalBefore!)
      if (cost < 0 || salvage < 0 || life < 1 || period < 1 || period > life || factor <= 0) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      if (cost <= salvage) return { status: "OK", value: 0 };
      const rate = Math.min(1, factor / life);
      // Closed-form exact Excel DDB with salvage floor (works cleanly for both integer and fractional periods >= 1!)
      const totalBefore = Math.max(0, cost * (1 - Math.pow(1 - rate, period - 1)));
      const totalAt = Math.max(0, cost * (1 - Math.pow(1 - rate, period)));
      const maxDep = cost - salvage;
      const clampedBefore = Math.min(totalBefore, maxDep);
      const clampedAt = Math.min(totalAt, maxDep);
      const dep = Math.max(0, clampedAt - clampedBefore);
      return Number.isFinite(dep) ? { status: "OK", value: dep } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "SYD":
    case "LEGACY.SYD": {
      if (args.length !== 4) return { status: "ERROR", errorCode: "#VALUE!" };
      if (args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const cRes = evaluateAst(args[0]!, ctx);
      if (cRes.status !== "OK") return cRes;
      const sRes = evaluateAst(args[1]!, ctx);
      if (sRes.status !== "OK") return sRes;
      const lRes = evaluateAst(args[2]!, ctx);
      if (lRes.status !== "OK") return lRes;
      const pRes = evaluateAst(args[3]!, ctx);
      if (pRes.status !== "OK") return pRes;
      if (
        fn === "LEGACY.SYD" &&
        (typeof cRes.value === "boolean" ||
          typeof sRes.value === "boolean" ||
          typeof lRes.value === "boolean" ||
          typeof pRes.value === "boolean")
      ) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const cost = toArithNum(cRes.value);
      const salvage = toArithNum(sRes.value);
      const life = toArithNum(lRes.value);
      const per = toArithNum(pRes.value);
      if (Number.isNaN(cost) || Number.isNaN(salvage) || Number.isNaN(life) || Number.isNaN(per)) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (life <= 0 || per <= 0 || per > life) return { status: "ERROR", errorCode: "#NUM!" };
      const res = ((cost - salvage) * (life - per + 1) * 2) / (life * (life + 1));
      return Number.isFinite(res) ? { status: "OK", value: res } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "XNPV":
    case "XNPV_ADD":
    case "LEGACY.XNPV": {
      if (fn === "LEGACY.XNPV" ? args.length !== 3 : args.length < 3) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.XNPV" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const rRes = evaluateAst(args[0]!, ctx);
      if (rRes.status !== "OK") return rRes;
      if (fn === "LEGACY.XNPV" && typeof rRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const rate = toArithNum(rRes.value);
      if (Number.isNaN(rate)) return { status: "ERROR", errorCode: "#VALUE!" };
      // Note (RT5-13): Allows rate > -1 matching LibreOffice Calc (Microsoft Excel restricts XNPV to rate > 0).
      if (rate <= -1) return { status: "ERROR", errorCode: "#NUM!" };
      const valCells = collectRangeCells(args[1]!, ctx);
      if (valCells.status !== "OK") return valCells;
      const dateCells = collectRangeCells(args[2]!, ctx);
      if (dateCells.status !== "OK") return dateCells;
      if (valCells.values.length !== dateCells.values.length || valCells.values.length === 0) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      // RT67-22: Reject mismatched 2D shapes in LEGACY.XNPV (e.g. 1×2 vs 2×1)
      if (fn === "LEGACY.XNPV" && args[1]!.kind === "range" && args[2]!.kind === "range") {
        const s1 = args[1]!;
        const s2 = args[2]!;
        const r1 = Math.abs(s1.end.row - s1.start.row) + 1;
        const c1 = Math.abs(s1.end.col - s1.start.col) + 1;
        const r2 = Math.abs(s2.end.row - s2.start.row) + 1;
        const c2 = Math.abs(s2.end.col - s2.start.col) + 1;
        if (r1 !== r2 || c1 !== c2) return { status: "ERROR", errorCode: "#NUM!" };
      }
      const pairs: Array<{ v: number; d: number }> = [];
      for (let i = 0; i < valCells.values.length; i++) {
        const vv = valCells.values[i];
        const dv = dateCells.values[i];
        if (typeof vv !== "number" || typeof dv !== "number") return { status: "ERROR", errorCode: "#VALUE!" };
        const di = Math.trunc(dv);
        if (fn === "LEGACY.XNPV" && (di < 0 || di >= 2958466)) return { status: "ERROR", errorCode: "#NUM!" };
        pairs.push({ v: vv, d: di });
      }
      const d0 = pairs[0]!.d;
      let sum = 0;
      for (const p of pairs) {
        if (p.d < d0) return { status: "ERROR", errorCode: "#NUM!" };
        const exp = (p.d - d0) / 365;
        sum += p.v / Math.pow(1 + rate, exp);
      }
      return Number.isFinite(sum) ? { status: "OK", value: sum } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "XIRR":
    case "XIRR_ADD":
    case "LEGACY.XIRR": {
      if (fn === "LEGACY.XIRR" ? args.length < 2 || args.length > 3 : args.length < 2) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (fn === "LEGACY.XIRR" && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const valCells = collectRangeCells(args[0]!, ctx);
      if (valCells.status !== "OK") return valCells;
      const dateCells = collectRangeCells(args[1]!, ctx);
      if (dateCells.status !== "OK") return dateCells;
      if (valCells.values.length !== dateCells.values.length || valCells.values.length < 2) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      // RT67-22: Reject mismatched 2D shapes in LEGACY.XIRR (e.g. 1×2 vs 2×1)
      if (fn === "LEGACY.XIRR" && args[0]!.kind === "range" && args[1]!.kind === "range") {
        const s1 = args[0]!;
        const s2 = args[1]!;
        const r1 = Math.abs(s1.end.row - s1.start.row) + 1;
        const c1 = Math.abs(s1.end.col - s1.start.col) + 1;
        const r2 = Math.abs(s2.end.row - s2.start.row) + 1;
        const c2 = Math.abs(s2.end.col - s2.start.col) + 1;
        if (r1 !== r2 || c1 !== c2) return { status: "ERROR", errorCode: "#NUM!" };
      }
      let guess = 0.1;
      if (args[2] && args[2].kind !== "empty_arg") {
        const gRes = evaluateAst(args[2], ctx);
        if (gRes.status !== "OK") return gRes;
        if (fn === "LEGACY.XIRR" && typeof gRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        guess = toArithNum(gRes.value);
        if (Number.isNaN(guess)) return { status: "ERROR", errorCode: "#VALUE!" };
        if (guess <= -1) return { status: "ERROR", errorCode: "#NUM!" };
      }
      const pairs: Array<{ v: number; t: number }> = [];
      let d0 = 0;
      let hasPos = false;
      let hasNeg = false;
      let scale = 1e-300;
      for (let i = 0; i < valCells.values.length; i++) {
        const vv = valCells.values[i];
        const dv = dateCells.values[i];
        if (typeof vv !== "number" || typeof dv !== "number") return { status: "ERROR", errorCode: "#VALUE!" };
        const di = Math.trunc(dv);
        if (fn === "LEGACY.XIRR" && (di < 0 || di >= 2958466)) return { status: "ERROR", errorCode: "#NUM!" };
        if (i === 0) d0 = di;
        if (di < d0) return { status: "ERROR", errorCode: "#NUM!" };
        if (vv > 0) hasPos = true;
        if (vv < 0) hasNeg = true;
        scale = Math.max(scale, Math.abs(vv));
        pairs.push({ v: vv, t: (di - d0) / 365 });
      }
      // RT5-02: Require at least one non-zero time offset so same-date cash flows return #NUM! instead of arbitrary guess!
      if (!hasPos || !hasNeg || pairs.every((p) => p.t === 0)) return { status: "ERROR", errorCode: "#NUM!" };
      const evalXirr = (x: number): { f: number; df: number } | null => {
        if (x <= -1) return null;
        const onePlusX = 1 + x;
        let f = 0;
        let df = 0;
        for (const p of pairs) {
          const denom = Math.pow(onePlusX, p.t);
          if (!Number.isFinite(denom) || denom === 0) return null;
          const term = p.v / denom;
          f += term;
          if (p.t !== 0) df -= (p.t * term) / onePlusX;
        }
        return Number.isFinite(f) && Number.isFinite(df) ? { f, df } : null;
      };
      let r = guess;
      for (let iter = 0; iter < 100; iter++) {
        const ev = evalXirr(r);
        if (!ev) break;
        if (Math.abs(ev.f) <= 1e-10 * scale) return { status: "OK", value: r };
        if (Math.abs(ev.df) < 1e-300) break;
        const rawStep = ev.f / ev.df;
        let alpha = 1;
        let nextR = r - rawStep;
        while (alpha > 1e-6 && (!Number.isFinite(nextR) || nextR <= -1 || !evalXirr(nextR))) {
          alpha *= 0.5;
          nextR = r - alpha * rawStep;
        }
        if (!Number.isFinite(nextR) || nextR <= -1) break;
        if (Math.abs(nextR - r) < 1e-11) {
          const check = evalXirr(nextR);
          if (check && Math.abs(check.f) <= 1e-6 * scale) return { status: "OK", value: nextR };
          break;
        }
        r = nextR;
      }
      const grid = [-0.9999, -0.99, -0.9, -0.75, -0.5, -0.25, -0.1, 0, 0.1, 0.25, 0.5, 1, 2, 5, 10, 50, 200];
      let prevX = grid[0]!;
      let prevF = evalXirr(prevX)?.f;
      for (let gi = 1; gi < grid.length; gi++) {
        const curX = grid[gi]!;
        const curF = evalXirr(curX)?.f;
        if (prevF !== undefined && curF !== undefined && prevF * curF <= 0) {
          let lo = prevX;
          let hi = curX;
          let fLo = prevF;
          for (let bi = 0; bi < 100; bi++) {
            const mid = (lo + hi) / 2;
            const fMid = evalXirr(mid)?.f;
            if (fMid === undefined) break;
            if (Math.abs(fMid) <= 1e-10 * scale || hi - lo < 1e-11) return { status: "OK", value: mid };
            if (fLo * fMid <= 0) hi = mid;
            else {
              lo = mid;
              fLo = fMid;
            }
          }
        }
        prevX = curX;
        prevF = curF;
      }
      return { status: "ERROR", errorCode: "#NUM!" };
    }
    case "PERCENTILE":
    case "LEGACY.PERCENTILE":
    case "PERCENTILE.INC":
    case "LEGACY.PERCENTILE.INC": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg") {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const isLegacyPct = fn === "LEGACY.PERCENTILE" || fn === "LEGACY.PERCENTILE.INC";
      // RT5-15 + RT46-08 + RT46-09: Unwrap VSTACK/matrices & enforce boolean guard on LEGACY.PERCENTILE*!
      const nums: number[] = [];
      const a0 = args[0]!;
      if (a0.kind === "range" || a0.kind === "ref") {
        const r = collectRangeCells(a0, ctx);
        if (r.status !== "OK") return r;
        for (const v of r.values) {
          if (typeof v === "number" && Number.isFinite(v)) nums.push(v);
        }
      } else {
        const r = evaluateAst(a0, ctx);
        if (r.status !== "OK") return r;
        if (r.matrix) {
          if (r.matrixErrors) {
            const firstErr = Object.values(r.matrixErrors)[0];
            if (firstErr) return { status: "ERROR", errorCode: firstErr };
          }
          for (const row of r.matrix) {
            for (const v of row) {
              if (typeof v === "number" && Number.isFinite(v)) nums.push(v);
            }
          }
        } else {
          if (isLegacyPct && typeof r.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
          const n = toArithNum(r.value);
          if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
          nums.push(n);
        }
      }
      const kRes = evaluateAst(args[1]!, ctx);
      if (kRes.status !== "OK") return kRes;
      if (isLegacyPct && typeof kRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const k = toArithNum(kRes.value);
      if (Number.isNaN(k)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (nums.length === 0 || k < 0 || k > 1) return { status: "ERROR", errorCode: "#NUM!" };
      const sorted = [...nums].sort((a, b) => a - b);
      const pos = k * (sorted.length - 1);
      const lo = Math.floor(pos);
      const hi = Math.ceil(pos);
      const frac = pos - lo;
      const diff = sorted[hi]! - sorted[lo]!;
      const val = Number.isFinite(diff) ? sorted[lo]! + frac * diff : (1 - frac) * sorted[lo]! + frac * sorted[hi]!;
      return Number.isFinite(val) ? { status: "OK", value: val } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "RANK":
    case "LEGACY.RANK":
    case "RANK.EQ":
    case "LEGACY.RANK.EQ": {
      if (args.length < 2 || args.length > 3) return { status: "ERROR", errorCode: "#VALUE!" };
      if (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.RANK.EQ" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const isLegacyRk = fn === "LEGACY.RANK" || fn === "LEGACY.RANK.EQ";
      const numRes = evaluateAst(args[0]!, ctx);
      if (numRes.status !== "OK") return numRes;
      if (isLegacyRk && typeof numRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const num = toArithNum(numRes.value);
      if (Number.isNaN(num)) return { status: "ERROR", errorCode: "#VALUE!" };
      const rNums: number[] = [];
      const a1 = args[1]!;
      if (a1.kind === "range" || a1.kind === "ref") {
        const refCells = collectRangeCells(a1, ctx);
        if (refCells.status !== "OK") return refCells;
        for (const v of refCells.values) if (typeof v === "number" && Number.isFinite(v)) rNums.push(v);
      } else {
        const r1 = evaluateAst(a1, ctx);
        if (r1.status !== "OK") return r1;
        if (r1.matrix) {
          if (r1.matrixErrors) {
            const firstErr = Object.values(r1.matrixErrors)[0];
            if (firstErr) return { status: "ERROR", errorCode: firstErr };
          }
          for (const row of r1.matrix) {
            for (const v of row) if (typeof v === "number" && Number.isFinite(v)) rNums.push(v);
          }
        } else {
          if (isLegacyRk && typeof r1.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
          const n1 = toArithNum(r1.value);
          if (Number.isNaN(n1)) return { status: "ERROR", errorCode: "#VALUE!" };
          if (Number.isFinite(n1)) rNums.push(n1);
        }
      }
      let order = 0;
      if (args[2] && args[2].kind !== "empty_arg") {
        const oRes = evaluateAst(args[2], ctx);
        if (oRes.status !== "OK") return oRes;
        if (isLegacyRk && typeof oRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        order = toArithNum(oRes.value);
        if (Number.isNaN(order)) return { status: "ERROR", errorCode: "#VALUE!" };
      }
      // RT5-15: Excel 15-sig-digit float equality tolerance (handles 0.1 + 0.2 === 0.3!)
      const tol = 1e-14 * Math.max(1, Math.abs(num));
      if (!rNums.some((x) => Math.abs(x - num) <= tol)) return { status: "ERROR", errorCode: "#N/A" };
      let rank = 1;
      for (const x of rNums) {
        if (Math.abs(x - num) <= tol) continue;
        if (order === 0 ? x > num : x < num) rank++;
      }
      return { status: "OK", value: rank };
    }
    case "CUMIPMT":
    case "CUMIPMT_ADD":
    case "LEGACY.CUMIPMT":
    case "CUMPRINC":
    case "CUMPRINC_ADD":
    case "LEGACY.CUMPRINC": {
      if (fn.startsWith("LEGACY.") ? args.length !== 6 : args.length < 6) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn.startsWith("LEGACY.") && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const evals = args.slice(0, 6).map((a) => evaluateAst(a, ctx));
      for (const e of evals) {
        if (e.status !== "OK") return e;
        if (fn.startsWith("LEGACY.") && typeof e.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const [rate, nperRaw, pv, startRaw, endRaw, typeRaw] = evals.map((e) => toArithNum(e.value));
      if (
        Number.isNaN(rate!) ||
        Number.isNaN(nperRaw!) ||
        Number.isNaN(pv!) ||
        Number.isNaN(startRaw!) ||
        Number.isNaN(endRaw!) ||
        Number.isNaN(typeRaw!)
      ) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const nper = Math.trunc(nperRaw!);
      const start = Math.trunc(startRaw!);
      const end = Math.trunc(endRaw!);
      const pType = typeRaw!;
      if (
        rate! <= 0 ||
        nper < 1 ||
        pv! <= 0 ||
        start < 1 ||
        end < 1 ||
        start > end ||
        end > nper ||
        (pType !== 0 && pType !== 1)
      ) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      // RT6-01: O(1) exact cancellation-free closed form using negative exponents (ZERO O(N) DoS & ZERO exponential cancellation!)
      const L = Math.log1p(rate!);
      const negExm1N = -Math.expm1(-nper * L);
      if (!Number.isFinite(negExm1N) || negExm1N === 0) return { status: "ERROR", errorCode: "#NUM!" };
      const pmtSafe = (-pv! * rate!) / negExm1N / (1 + rate! * pType);
      if (!Number.isFinite(pmtSafe)) return { status: "ERROR", errorCode: "#NUM!" };

      const princType0 = (pvN: number, len: number, s: number, e: number): number => {
        const exm1Len = Math.expm1(-len * L);
        if (exm1Len === 0) return NaN;
        return (pvN * Math.exp((e - len) * L) * -Math.expm1(-(e - s + 1) * L)) / exm1Len;
      };

      const isCumIpmt = fn === "CUMIPMT" || fn === "CUMIPMT_ADD" || fn === "LEGACY.CUMIPMT";
      let cumPrinc: number;
      if (pType === 0) {
        cumPrinc = princType0(pv!, nper, start, end);
      } else if (end === 1) {
        return { status: "OK", value: isCumIpmt ? 0 : pmtSafe };
      } else {
        const p2 = princType0(pv! + pmtSafe, nper - 1, start === 1 ? 1 : start - 1, end - 1);
        cumPrinc = start === 1 ? pmtSafe + p2 : p2;
      }
      const total = isCumIpmt ? (end - start + 1) * pmtSafe - cumPrinc : cumPrinc;
      return Number.isFinite(total) ? { status: "OK", value: total } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "EFFECT":
    case "EFFECT_ADD":
    case "LEGACY.EFFECT":
    case "EFFECTIVE":
    case "EFFECTIVE_ADD": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.EFFECT" && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const nomRes = evaluateAst(args[0]!, ctx);
      if (nomRes.status !== "OK") return nomRes;
      const nRes = evaluateAst(args[1]!, ctx);
      if (nRes.status !== "OK") return nRes;
      if (
        (fn === "EFFECTIVE" || fn === "EFFECTIVE_ADD" || fn === "LEGACY.EFFECT") &&
        (typeof nomRes.value === "boolean" || typeof nRes.value === "boolean")
      ) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const nom = toArithNum(nomRes.value);
      const nRaw = toArithNum(nRes.value);
      if (Number.isNaN(nom) || Number.isNaN(nRaw)) return { status: "ERROR", errorCode: "#VALUE!" };
      const n = Math.trunc(nRaw);
      if (nom <= 0 || n < 1) return { status: "ERROR", errorCode: "#NUM!" };
      const res = Math.expm1(n * Math.log1p(nom / n));
      return Number.isFinite(res) ? { status: "OK", value: res } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "NOMINAL":
    case "NOMINAL_ADD":
    case "LEGACY.NOMINAL": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.NOMINAL" && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const effRes = evaluateAst(args[0]!, ctx);
      if (effRes.status !== "OK") return effRes;
      const nRes = evaluateAst(args[1]!, ctx);
      if (nRes.status !== "OK") return nRes;
      if (fn === "LEGACY.NOMINAL" && (typeof effRes.value === "boolean" || typeof nRes.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const eff = toArithNum(effRes.value);
      const nRaw = toArithNum(nRes.value);
      if (Number.isNaN(eff) || Number.isNaN(nRaw)) return { status: "ERROR", errorCode: "#VALUE!" };
      const n = Math.trunc(nRaw);
      if (eff <= 0 || n < 1) return { status: "ERROR", errorCode: "#NUM!" };
      const res = n * Math.expm1(Math.log1p(eff) / n);
      return Number.isFinite(res) ? { status: "OK", value: res } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "MIRR":
    case "LEGACY.MIRR": {
      if (args.length !== 3) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.MIRR" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const cfs = collectNums([args[0]!]);
      if (cfs.status !== "OK") return cfs;
      const finRes = evaluateAst(args[1]!, ctx);
      if (finRes.status !== "OK") return finRes;
      const reinvRes = evaluateAst(args[2]!, ctx);
      if (reinvRes.status !== "OK") return reinvRes;
      if (fn === "LEGACY.MIRR" && (typeof finRes.value === "boolean" || typeof reinvRes.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const finRate = toArithNum(finRes.value);
      const reinvRate = toArithNum(reinvRes.value);
      if (Number.isNaN(finRate) || Number.isNaN(reinvRate)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (finRate <= -1 || reinvRate <= -1 || cfs.nums.length < 2) return { status: "ERROR", errorCode: "#DIV/0!" };
      // RT6-11: Log-sum-exp overflow-free MIRR for arbitrarily long schedules!
      const n = cfs.nums.length;
      const logReinv = Math.log1p(reinvRate);
      const logFin = Math.log1p(finRate);
      const posLogs: number[] = [];
      const negLogs: number[] = [];
      for (let i = 0; i < n; i++) {
        const v = cfs.nums[i]!;
        if (v > 0) {
          posLogs.push(Math.log(v) + (n - 1 - i) * logReinv);
        } else if (v < 0) {
          negLogs.push(Math.log(-v) - i * logFin);
        }
      }
      if (posLogs.length === 0 || negLogs.length === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
      const logSumExp = (arr: number[]): number => {
        let m = -Infinity;
        for (const x of arr) if (x > m) m = x;
        let s = 0;
        for (const x of arr) s += Math.exp(x - m);
        return m + Math.log(s);
      };
      const logFvPos = logSumExp(posLogs);
      const logAbsPvNeg = logSumExp(negLogs);
      const res = Math.expm1((logFvPos - logAbsPvNeg) / (n - 1));
      return Number.isFinite(res) ? { status: "OK", value: res } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "PERCENTILE.EXC":
    case "LEGACY.PERCENTILE.EXC": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const isLegacyPe = fn === "LEGACY.PERCENTILE.EXC";
      const nums: number[] = [];
      const a0 = args[0]!;
      if (a0.kind === "range" || a0.kind === "ref") {
        const r = collectRangeCells(a0, ctx);
        if (r.status !== "OK") return r;
        for (const v of r.values) {
          if (typeof v === "number" && Number.isFinite(v)) nums.push(v);
        }
      } else {
        const r = evaluateAst(a0, ctx);
        if (r.status !== "OK") return r;
        if (r.matrix) {
          if (r.matrixErrors) {
            const firstErr = Object.values(r.matrixErrors)[0];
            if (firstErr) return { status: "ERROR", errorCode: firstErr };
          }
          for (const row of r.matrix) {
            for (const v of row) {
              if (typeof v === "number" && Number.isFinite(v)) nums.push(v);
            }
          }
        } else {
          if (isLegacyPe && typeof r.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
          const n = toArithNum(r.value);
          if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
          nums.push(n);
        }
      }
      const kRes = evaluateAst(args[1]!, ctx);
      if (kRes.status !== "OK") return kRes;
      if (isLegacyPe && typeof kRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const k = toArithNum(kRes.value);
      if (Number.isNaN(k)) return { status: "ERROR", errorCode: "#VALUE!" };
      // RT6-12: Strict domain bounds 1/(n+1) <= k <= n/(n+1) (only 2*EPSILON float noise tolerance!)
      const n = nums.length;
      const eps = Number.EPSILON * 2;
      if (n < 1 || k <= 0 || k >= 1 || k < 1 / (n + 1) - eps || k > n / (n + 1) + eps) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const sorted = [...nums].sort((a, b) => a - b);
      const pos = Math.max(0, Math.min(n - 1, k * (n + 1) - 1));
      const lo = Math.floor(pos);
      const hi = Math.ceil(pos);
      const frac = pos - lo;
      const diff = sorted[hi]! - sorted[lo]!;
      const val = Number.isFinite(diff) ? sorted[lo]! + frac * diff : (1 - frac) * sorted[lo]! + frac * sorted[hi]!;
      return Number.isFinite(val) ? { status: "OK", value: val } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "QUARTILE":
    case "LEGACY.QUARTILE":
    case "QUARTILE.INC":
    case "LEGACY.QUARTILE.INC": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg") {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const isLegacyQ = fn === "LEGACY.QUARTILE" || fn === "LEGACY.QUARTILE.INC";
      const nums: number[] = [];
      const a0 = args[0]!;
      if (a0.kind === "range" || a0.kind === "ref") {
        const r = collectRangeCells(a0, ctx);
        if (r.status !== "OK") return r;
        for (const v of r.values) {
          if (typeof v === "number" && Number.isFinite(v)) nums.push(v);
        }
      } else {
        const r = evaluateAst(a0, ctx);
        if (r.status !== "OK") return r;
        if (r.matrix) {
          if (r.matrixErrors) {
            const firstErr = Object.values(r.matrixErrors)[0];
            if (firstErr) return { status: "ERROR", errorCode: firstErr };
          }
          for (const row of r.matrix) {
            for (const v of row) {
              if (typeof v === "number" && Number.isFinite(v)) nums.push(v);
            }
          }
        } else {
          if (isLegacyQ && typeof r.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
          const n = toArithNum(r.value);
          if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
          nums.push(n);
        }
      }
      const qRes = evaluateAst(args[1]!, ctx);
      if (qRes.status !== "OK") return qRes;
      if (isLegacyQ && typeof qRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const qRaw = toArithNum(qRes.value);
      if (Number.isNaN(qRaw)) return { status: "ERROR", errorCode: "#VALUE!" };
      // RT6-06: Reject negative fractional quart (e.g. -0.5) BEFORE Math.trunc() turns -0.5 into -0!
      if (nums.length === 0 || qRaw < 0 || qRaw > 4) return { status: "ERROR", errorCode: "#NUM!" };
      const q = Math.trunc(qRaw);
      const sorted = [...nums].sort((a, b) => a - b);
      const pos = (q / 4) * (sorted.length - 1);
      const lo = Math.floor(pos);
      const hi = Math.ceil(pos);
      const frac = pos - lo;
      const diff = sorted[hi]! - sorted[lo]!;
      const val = Number.isFinite(diff) ? sorted[lo]! + frac * diff : (1 - frac) * sorted[lo]! + frac * sorted[hi]!;
      return Number.isFinite(val) ? { status: "OK", value: val } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "SUMSQ":
    case "LEGACY.SUMSQ": {
      // RT6-12: Require at least 1 argument matching Excel SUMSQ() -> #VALUE!
      if (args.length < 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const isLegacySumsq = fn === "LEGACY.SUMSQ";
      let sum = 0;
      for (const a of args) {
        if (a.kind === "empty_arg") {
          if (isLegacySumsq) return { status: "ERROR", errorCode: "#VALUE!" };
          continue;
        }
        if (a.kind === "range" || a.kind === "ref") {
          const r = collectRangeCells(a, ctx);
          if (r.status !== "OK") return r;
          for (const v of r.values) {
            if (typeof v === "number" && Number.isFinite(v)) sum += v * v;
          }
        } else {
          const r = evaluateAst(a, ctx);
          if (r.status !== "OK") return r;
          if (r.matrix) {
            for (let rr = 0; rr < r.matrix.length; rr++) {
              const row = r.matrix[rr]!;
              for (let cc = 0; cc < row.length; cc++) {
                const ec = r.matrixErrors?.[`${rr},${cc}`];
                if (ec) return { status: "ERROR", errorCode: ec };
                const cellVal = row[cc];
                if (typeof cellVal === "number" && Number.isFinite(cellVal)) sum += cellVal * cellVal;
              }
            }
          } else {
            if (isLegacySumsq && typeof r.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
            const n = toArithNum(r.value);
            if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
            if (!Number.isFinite(n)) return { status: "ERROR", errorCode: "#NUM!" };
            sum += n * n;
          }
        }
      }
      return Number.isFinite(sum) ? { status: "OK", value: sum } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "COVAR":
    case "LEGACY.COVAR":
    case "COVARIANCE.P":
    case "LEGACY.COVARIANCE.P":
    case "COVARIANCE.S":
    case "LEGACY.COVARIANCE.S":
    case "CORREL":
    case "LEGACY.CORREL":
    case "PEARSON":
    case "LEGACY.PEARSON": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      // RT89-06: Reject direct scalar boolean arguments on LEGACY.COVARIANCE.P / LEGACY.COVARIANCE.S with #VALUE! (matches LEGACY.VAR.S/P parity)!
      if (fn === "LEGACY.COVARIANCE.P" || fn === "LEGACY.COVARIANCE.S") {
        for (const a of args) {
          if (a.kind !== "range" && a.kind !== "ref") {
            const ev = evaluateAst(a, ctx);
            if (ev.status !== "OK") return ev;
            if (typeof ev.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
          }
        }
      }
      // RT6-07 + RT48-01: Validate exact 2D matrix dimensions & propagate VSTACK/dynamic-array matrixErrors!
      const m1 = getRangeMatrix(args[0]!, ctx);
      if (m1.status !== "OK") return m1;
      if (m1.matrixErrors) {
        const firstErr = Object.values(m1.matrixErrors)[0];
        if (firstErr) return { status: "ERROR", errorCode: firstErr };
      }
      const m2 = getRangeMatrix(args[1]!, ctx);
      if (m2.status !== "OK") return m2;
      if (m2.matrixErrors) {
        const firstErr = Object.values(m2.matrixErrors)[0];
        if (firstErr) return { status: "ERROR", errorCode: firstErr };
      }
      if (
        m1.matrix.length !== m2.matrix.length ||
        (m1.matrix[0]?.length ?? 0) !== (m2.matrix[0]?.length ?? 0)
      ) {
        return { status: "ERROR", errorCode: "#N/A" };
      }
      const xs: number[] = [];
      const ys: number[] = [];
      for (let r = 0; r < m1.matrix.length; r++) {
        const row1 = m1.matrix[r]!;
        const row2 = m2.matrix[r]!;
        for (let c = 0; c < row1.length; c++) {
          const vx = row1[c];
          const vy = row2[c];
          if (typeof vx === "number" && Number.isFinite(vx) && typeof vy === "number" && Number.isFinite(vy)) {
            xs.push(vx);
            ys.push(vy);
          }
        }
      }
      const n = xs.length;
      if (fn === "COVAR" || fn === "LEGACY.COVAR" || fn === "COVARIANCE.P" || fn === "LEGACY.COVARIANCE.P") {
        if (n < 1) return { status: "ERROR", errorCode: "#DIV/0!" };
      } else {
        if (n < 2) return { status: "ERROR", errorCode: "#DIV/0!" };
      }
      const maxX = Math.max(0, ...xs.map(Math.abs));
      const maxY = Math.max(0, ...ys.map(Math.abs));
      // RT89-06: Only scale-normalize when magnitude >= 1e150 to avoid float64 rounding loss on huge-mean / tiny-variance inputs (e.g. 1e9+[1,2,3])!
      const sxScale = maxX >= 1e150 ? maxX : 1;
      const syScale = maxY >= 1e150 ? maxY : 1;
      let sumX = 0;
      let sumY = 0;
      for (let i = 0; i < n; i++) {
        sumX += xs[i]! / sxScale;
        sumY += ys[i]! / syScale;
      }
      const mx = sumX / n;
      const my = sumY / n;
      let maxDx = 0;
      let maxDy = 0;
      const dxs: number[] = new Array(n);
      const dys: number[] = new Array(n);
      for (let i = 0; i < n; i++) {
        const dx = xs[i]! / sxScale - mx;
        const dy = ys[i]! / syScale - my;
        dxs[i] = dx;
        dys[i] = dy;
        if (Math.abs(dx) > maxDx) maxDx = Math.abs(dx);
        if (Math.abs(dy) > maxDy) maxDy = Math.abs(dy);
      }
      if (fn === "CORREL" || fn === "LEGACY.CORREL" || fn === "PEARSON" || fn === "LEGACY.PEARSON") {
        if (maxDx === 0 || maxDy === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
        let sxy = 0;
        let sxx = 0;
        let syy = 0;
        for (let i = 0; i < n; i++) {
          const u = dxs[i]! / maxDx;
          const v = dys[i]! / maxDy;
          sxy += u * v;
          sxx += u * u;
          syy += v * v;
        }
        if (sxx <= 0 || syy <= 0) return { status: "ERROR", errorCode: "#DIV/0!" };
        const corr = sxy / Math.sqrt(sxx * syy);
        if (!Number.isFinite(corr)) return { status: "ERROR", errorCode: "#NUM!" };
        return { status: "OK", value: Math.max(-1, Math.min(1, corr)) };
      }
      const denom = fn === "COVARIANCE.S" || fn === "LEGACY.COVARIANCE.S" ? n - 1 : n;
      if (maxDx === 0 || maxDy === 0) return { status: "OK", value: 0 };
      let sxy = 0;
      for (let i = 0; i < n; i++) {
        sxy += (dxs[i]! / maxDx) * (dys[i]! / maxDy);
      }
      // RT89-06: Overflow-safe product even when one side is ~1e308 and the other is ~1e-100!
      let cov = (sxy / denom) * (maxDx * sxScale) * (maxDy * syScale);
      if (!Number.isFinite(cov) && sxy !== 0) {
        const logMag =
          Math.log(Math.abs(sxy)) -
          Math.log(denom) +
          Math.log(maxDx) +
          Math.log(sxScale) +
          Math.log(maxDy) +
          Math.log(syScale);
        if (logMag < 709.782712893384) {
          cov = Math.sign(sxy) * Math.exp(logMag);
        }
      }
      return Number.isFinite(cov) ? { status: "OK", value: cov } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "AVERAGEIF":
    case "LEGACY.AVERAGEIF": {
      if (args.length < 2 || args.length > 3 || (fn === "LEGACY.AVERAGEIF" && args.some((a) => a.kind === "empty_arg"))) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (fn === "LEGACY.AVERAGEIF") {
        if (!resolveAstToRefNode(args[0]!, ctx)) return { status: "ERROR", errorCode: "#VALUE!" };
        if (args[2] && !resolveAstToRefNode(args[2], ctx)) return { status: "ERROR", errorCode: "#VALUE!" };
      }
      // RT7-06 & RT7-09: Exact 2D shape validation & overflow-safe scaled average!
      const critMat = getRangeMatrix(args[0]!, ctx);
      if (critMat.status !== "OK") return critMat;
      const crit = evaluateAst(args[1]!, ctx);
      if (crit.status !== "OK") return crit;
      const avgMat = args[2] && args[2].kind !== "empty_arg" ? getRangeMatrix(args[2], ctx) : critMat;
      if (avgMat.status !== "OK") return avgMat;
      if (
        avgMat.matrix.length !== critMat.matrix.length ||
        (avgMat.matrix[0]?.length ?? 0) !== (critMat.matrix[0]?.length ?? 0)
      ) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const matched: number[] = [];
      for (let r = 0; r < critMat.matrix.length; r++) {
        const cRow = critMat.matrix[r]!;
        const aRow = avgMat.matrix[r]!;
        for (let c = 0; c < cRow.length; c++) {
          if (matchesCriteria(cRow[c] ?? null, crit.value ?? null)) {
            const av = aRow[c];
            if (typeof av === "number" && Number.isFinite(av)) matched.push(av);
          }
        }
      }
      if (matched.length === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
      let maxAbs = 0;
      for (const v of matched) if (Math.abs(v) > maxAbs) maxAbs = Math.abs(v);
      if (maxAbs === 0) return { status: "OK", value: 0 };
      let scaledSum = 0;
      for (const v of matched) scaledSum += v / maxAbs;
      const avg = (scaledSum / matched.length) * maxAbs;
      return Number.isFinite(avg) ? { status: "OK", value: avg } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "AVERAGEIFS":
    case "LEGACY.AVERAGEIFS":
    case "MAXIFS":
    case "LEGACY.MAXIFS":
    case "MINIFS":
    case "LEGACY.MINIFS": {
      const isLegacyIfs = fn === "LEGACY.AVERAGEIFS" || fn === "LEGACY.MAXIFS" || fn === "LEGACY.MINIFS";
      if (args.length < 3 || (args.length - 1) % 2 !== 0 || (isLegacyIfs && args.some((a) => a.kind === "empty_arg"))) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (isLegacyIfs && !resolveAstToRefNode(args[0]!, ctx)) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      // RT7-06, RT7-09 & RT84-04: Exact 2D shape validation, allowErrors on non-matching rows, scaled overflow-safe average & stack-safe loop min/max!
      const targetMat = getRangeMatrix(args[0]!, ctx, { allowErrors: true, allowTopLevelError: false });
      if (targetMat.status !== "OK") return targetMat;
      const rows = targetMat.matrix.length;
      const cols = targetMat.matrix[0]?.length ?? 0;
      const pairs: Array<{ mat: EvalScalar[][]; errs?: Record<string, string>; crit: EvalScalar }> = [];
      for (let i = 1; i + 1 < args.length; i += 2) {
        if (isLegacyIfs && !resolveAstToRefNode(args[i]!, ctx)) {
          return { status: "ERROR", errorCode: "#VALUE!" };
        }
        const cm = getRangeMatrix(args[i]!, ctx, { allowErrors: true, allowTopLevelError: false });
        if (cm.status !== "OK") return cm;
        if (cm.matrix.length !== rows || (cm.matrix[0]?.length ?? 0) !== cols) {
          return { status: "ERROR", errorCode: "#VALUE!" };
        }
        const cv = evaluateAst(args[i + 1]!, ctx);
        if (cv.status !== "OK") return cv;
        pairs.push({ mat: cm.matrix, errs: cm.matrixErrors, crit: cv.value ?? null });
      }
      const matched: number[] = [];
      for (let r = 0; r < rows; r++) {
        for (let c = 0; c < cols; c++) {
          const cellKey = `${r},${c}`;
          if (pairs.every((p) => !p.errs?.[cellKey] && matchesCriteria(p.mat[r]?.[c] ?? null, p.crit))) {
            const targetErr = targetMat.matrixErrors?.[cellKey];
            if (targetErr) return { status: "ERROR", errorCode: targetErr };
            const v = targetMat.matrix[r]?.[c];
            if (typeof v === "number" && Number.isFinite(v)) matched.push(v);
          }
        }
      }
      if (fn === "AVERAGEIFS" || fn === "LEGACY.AVERAGEIFS") {
        if (matched.length === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
        let maxAbs = 0;
        for (const v of matched) if (Math.abs(v) > maxAbs) maxAbs = Math.abs(v);
        if (maxAbs === 0) return { status: "OK", value: 0 };
        let scaledSum = 0;
        for (const v of matched) scaledSum += v / maxAbs;
        const avg = (scaledSum / matched.length) * maxAbs;
        return Number.isFinite(avg) ? { status: "OK", value: avg } : { status: "ERROR", errorCode: "#NUM!" };
      }
      if (matched.length === 0) return { status: "OK", value: 0 };
      let best = matched[0]!;
      const isMaxIfs = fn === "MAXIFS" || fn === "LEGACY.MAXIFS";
      for (let i = 1; i < matched.length; i++) {
        const v = matched[i]!;
        if (isMaxIfs ? v > best : v < best) best = v;
      }
      return { status: "OK", value: best };
    }
    case "STDEV.P":
    case "LEGACY.STDEV.P":
    case "STDEVP":
    case "LEGACY.STDEVP":
    case "VAR.P":
    case "LEGACY.VAR.P":
    case "VARP":
    case "LEGACY.VARP": {
      const isLegacyP = fn === "LEGACY.STDEV.P" || fn === "LEGACY.STDEVP" || fn === "LEGACY.VAR.P" || fn === "LEGACY.VARP";
      if (isLegacyP && args.length < 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if ((fn === "LEGACY.STDEV.P" || fn === "LEGACY.VAR.P") && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const nums: number[] = [];
      for (const a of args) {
        if (a.kind === "empty_arg") continue;
        if (a.kind === "range" || a.kind === "ref") {
          const r = collectRangeCells(a, ctx);
          if (r.status !== "OK") return r;
          for (const v of r.values) {
            if (typeof v === "number" && Number.isFinite(v)) nums.push(v);
          }
        } else {
          const r = evaluateAst(a, ctx);
          if (r.status !== "OK") return r;
          if (r.matrix) {
            if (r.matrixErrors) {
              const firstErr = Object.values(r.matrixErrors)[0];
              if (firstErr) return { status: "ERROR", errorCode: firstErr };
            }
            for (const row of r.matrix) {
              for (const v of row) {
                if (typeof v === "number" && Number.isFinite(v)) nums.push(v);
              }
            }
          } else {
            if (isLegacyP && typeof r.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
            const n = toArithNum(r.value);
            if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
            nums.push(n);
          }
        }
      }
      if (nums.length < 1) return { status: "ERROR", errorCode: "#DIV/0!" };
      let maxAbs = 0;
      for (const x of nums) maxAbs = Math.max(maxAbs, Math.abs(x));
      if (maxAbs === 0) return { status: "OK", value: 0 };
      const scale = maxAbs >= 1e150 ? maxAbs : 1;
      let sumScaled = 0;
      for (const x of nums) sumScaled += x / scale;
      const meanScaled = sumScaled / nums.length;
      let sumSqScaled = 0;
      for (const x of nums) {
        const d = x / scale - meanScaled;
        sumSqScaled += d * d;
      }
      const varScaled = sumSqScaled / nums.length;
      if (fn === "STDEV.P" || fn === "LEGACY.STDEV.P" || fn === "STDEVP" || fn === "LEGACY.STDEVP") {
        const sd = Math.sqrt(varScaled) * scale;
        return Number.isFinite(sd) ? { status: "OK", value: sd } : { status: "ERROR", errorCode: "#NUM!" };
      }
      const variance = varScaled * scale * scale;
      return Number.isFinite(variance) ? { status: "OK", value: variance } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "GEOMEAN":
    case "LEGACY.GEOMEAN":
    case "HARMEAN":
    case "LEGACY.HARMEAN": {
      if (args.length < 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const isLegacyMean = fn === "LEGACY.GEOMEAN" || fn === "LEGACY.HARMEAN";
      const nums: number[] = [];
      for (const a of args) {
        if (a.kind === "empty_arg") {
          if (isLegacyMean) nums.push(0);
          continue;
        }
        if (a.kind === "range" || a.kind === "ref") {
          const r = collectRangeCells(a, ctx);
          if (r.status !== "OK") return r;
          for (const v of r.values) {
            if (typeof v === "number" && Number.isFinite(v)) nums.push(v);
          }
        } else {
          const r = evaluateAst(a, ctx);
          if (r.status !== "OK") return r;
          if (r.matrix) {
            for (let rr = 0; rr < r.matrix.length; rr++) {
              const row = r.matrix[rr]!;
              for (let cc = 0; cc < row.length; cc++) {
                const ec = r.matrixErrors?.[`${rr},${cc}`];
                if (ec) return { status: "ERROR", errorCode: ec };
                const cellVal = row[cc];
                if (typeof cellVal === "number" && Number.isFinite(cellVal)) nums.push(cellVal);
              }
            }
          } else {
            if (isLegacyMean && typeof r.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
            const n = toArithNum(r.value);
            if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
            if (!Number.isFinite(n)) return { status: "ERROR", errorCode: "#NUM!" };
            nums.push(n);
          }
        }
      }
      if (nums.length === 0 || nums.some((v) => v <= 0)) return { status: "ERROR", errorCode: "#NUM!" };
      if (fn === "GEOMEAN" || fn === "LEGACY.GEOMEAN") {
        // Log-sum overflow-free geometric mean
        let logSum = 0;
        for (const v of nums) logSum += Math.log(v);
        const gm = Math.exp(logSum / nums.length);
        return Number.isFinite(gm) ? { status: "OK", value: gm } : { status: "ERROR", errorCode: "#NUM!" };
      }
      // RT7-08: Scale reciprocals by minVal to prevent 1/v overflow on tiny positive values (<= 1e-308)!
      let minVal = nums[0]!;
      for (const v of nums) if (v < minVal) minVal = v;
      let scaledInvSum = 0;
      for (const v of nums) scaledInvSum += minVal / v;
      const hm = (nums.length / scaledInvSum) * minVal;
      return Number.isFinite(hm) ? { status: "OK", value: hm } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "LARGE":
    case "LEGACY.LARGE":
    case "SMALL":
    case "LEGACY.SMALL": {
      const isLegacyOrder = fn === "LEGACY.LARGE" || fn === "LEGACY.SMALL";
      if (isLegacyOrder ? args.length !== 2 : args.length < 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (isLegacyOrder && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const nums: number[] = [];
      const a0 = args[0]!;
      if (a0.kind === "range" || a0.kind === "ref") {
        const r = collectRangeCells(a0, ctx);
        if (r.status !== "OK") return r;
        for (const v of r.values) {
          if (typeof v === "number" && Number.isFinite(v)) nums.push(v);
        }
      } else {
        const r = evaluateAst(a0, ctx);
        if (r.status !== "OK") return r;
        if (r.matrix) {
          for (let rr = 0; rr < r.matrix.length; rr++) {
            const row = r.matrix[rr]!;
            for (let cc = 0; cc < row.length; cc++) {
              const ec = r.matrixErrors?.[`${rr},${cc}`];
              if (ec) return { status: "ERROR", errorCode: ec };
              const cellVal = row[cc];
              if (typeof cellVal === "number" && Number.isFinite(cellVal)) nums.push(cellVal);
            }
          }
        } else {
          if (isLegacyOrder && typeof r.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
          if (isLegacyOrder && r.value === null) return { status: "ERROR", errorCode: "#NUM!" };
          const n = toArithNum(r.value);
          if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
          if (isLegacyOrder && !Number.isFinite(n)) return { status: "ERROR", errorCode: "#NUM!" };
          nums.push(n);
        }
      }
      const kRes = evaluateAst(args[1]!, ctx);
      if (kRes.status !== "OK") return kRes;
      if (isLegacyOrder && (kRes.matrix || typeof kRes.value === "boolean")) return { status: "ERROR", errorCode: "#VALUE!" };
      const kRaw = toArithNum(kRes.value);
      if (Number.isNaN(kRaw)) return { status: "ERROR", errorCode: "#VALUE!" };
      // RT7-14: Microsoft Excel truncates fractional k >= 1 (Note: OpenFormula/Calc rounds up via ceil).
      if (!Number.isFinite(kRaw) || nums.length === 0 || kRaw < 1 || kRaw > nums.length) return { status: "ERROR", errorCode: "#NUM!" };
      const k = Math.trunc(kRaw);
      const sorted = [...nums].sort((a, b) => (fn === "LARGE" || fn === "LEGACY.LARGE" ? b - a : a - b));
      return { status: "OK", value: sorted[k - 1]! };
    }
    case "SLOPE":
    case "LEGACY.SLOPE":
    case "INTERCEPT":
    case "LEGACY.INTERCEPT": {
      const isLegacyLin = fn === "LEGACY.SLOPE" || fn === "LEGACY.INTERCEPT";
      if (isLegacyLin ? args.length !== 2 : args.length < 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (isLegacyLin && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const myMat = getRangeMatrix(args[0]!, ctx);
      if (myMat.status !== "OK") return myMat;
      if (myMat.matrixErrors) {
        const firstErr = Object.values(myMat.matrixErrors)[0];
        if (firstErr) return { status: "ERROR", errorCode: firstErr };
      }
      const mxMat = getRangeMatrix(args[1]!, ctx);
      if (mxMat.status !== "OK") return mxMat;
      if (mxMat.matrixErrors) {
        const firstErr = Object.values(mxMat.matrixErrors)[0];
        if (firstErr) return { status: "ERROR", errorCode: firstErr };
      }
      if (
        myMat.matrix.length !== mxMat.matrix.length ||
        (myMat.matrix[0]?.length ?? 0) !== (mxMat.matrix[0]?.length ?? 0)
      ) {
        return { status: "ERROR", errorCode: "#N/A" };
      }
      const ys: number[] = [];
      const xs: number[] = [];
      for (let r = 0; r < myMat.matrix.length; r++) {
        const rowY = myMat.matrix[r]!;
        const rowX = mxMat.matrix[r]!;
        for (let c = 0; c < rowY.length; c++) {
          const vy = rowY[c];
          const vx = rowX[c];
          if (typeof vy === "number" && Number.isFinite(vy) && typeof vx === "number" && Number.isFinite(vx)) {
            ys.push(vy);
            xs.push(vx);
          }
        }
      }
      const n = xs.length;
      if (n < 2) return { status: "ERROR", errorCode: "#DIV/0!" };
      // RT7-07: Do NOT clamp scale floor to 1 so tiny values (e.g. 1e-200) never underflow dx*dx to 0!
      const rawMaxX = Math.max(0, ...xs.map(Math.abs));
      if (rawMaxX === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
      const rawMaxY = Math.max(0, ...ys.map(Math.abs));
      const maxX = rawMaxX;
      const maxY = rawMaxY > 0 ? rawMaxY : 1;
      let sx = 0;
      let sy = 0;
      for (let i = 0; i < n; i++) {
        sx += xs[i]! / maxX;
        sy += ys[i]! / maxY;
      }
      const meanXs = sx / n;
      const meanYs = sy / n;
      let sxx = 0;
      let sxy = 0;
      for (let i = 0; i < n; i++) {
        const dx = xs[i]! / maxX - meanXs;
        const dy = ys[i]! / maxY - meanYs;
        sxx += dx * dx;
        sxy += dx * dy;
      }
      if (sxx <= 0) return { status: "ERROR", errorCode: "#DIV/0!" };
      const slope = (sxy / sxx) * (maxY / maxX);
      if (!Number.isFinite(slope)) return { status: "ERROR", errorCode: "#NUM!" };
      if (fn === "SLOPE" || fn === "LEGACY.SLOPE") return { status: "OK", value: slope };
      const intercept = meanYs * maxY - slope * (meanXs * maxX);
      return Number.isFinite(intercept) ? { status: "OK", value: intercept } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "CHOOSE":
    case "LEGACY.CHOOSE": {
      if (args.length < 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.CHOOSE" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const idxRes = evaluateAst(args[0]!, ctx);
      if (idxRes.status !== "OK") return idxRes;
      if (fn === "LEGACY.CHOOSE" && typeof idxRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const idx = Math.trunc(toArithNum(idxRes.value));
      if (Number.isNaN(idx) || idx < 1 || idx >= args.length) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.CHOOSE" && args[idx]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      return evaluateAst(args[idx]!, ctx);
    }
    case "INDEX":
    case "LEGACY.INDEX": {
      if (args.length < 2 || args.length > 3) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.INDEX" && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      // RT78-06 + RT82-09: Allow per-cell errors in ranges while propagating top-level non-ref errors (MINVERSE/MMULT/MDETERM #NUM!/#VALUE!) directly!
      const mat = getRangeMatrix(args[0]!, ctx, { allowErrors: true, allowTopLevelError: false });
      if (mat.status !== "OK") {
        return mat.status === "ERROR"
          ? { status: "ERROR", errorCode: mat.errorCode ?? "#VALUE!", ...(mat.reason ? { reason: mat.reason } : {}) }
          : { status: "UNSUPPORTED", reason: mat.reason ?? "Unsupported INDEX source." };
      }
      const rRes = evaluateAst(args[1]!, ctx);
      if (rRes.status !== "OK") return rRes;
      if (fn === "LEGACY.INDEX" && typeof rRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const rIdx = Math.trunc(toArithNum(rRes.value));
      if (Number.isNaN(rIdx) || rIdx < 0) return { status: "ERROR", errorCode: "#VALUE!" };
      const nRows = mat.matrix.length;
      const nCols = mat.matrix[0]?.length ?? 0;
      const hasColArg = Boolean(args[2] && args[2].kind !== "empty_arg");
      let cIdx = 1;
      if (hasColArg) {
        const cRes = evaluateAst(args[2]!, ctx);
        if (cRes.status !== "OK") return cRes;
        if (fn === "LEGACY.INDEX" && typeof cRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        cIdx = Math.trunc(toArithNum(cRes.value));
        if (Number.isNaN(cIdx) || cIdx < 0) return { status: "ERROR", errorCode: "#VALUE!" };
      } else if (nRows === 1 && nCols > 1) {
        if (rIdx === 0) {
          return { status: "OK", value: mat.matrix[0]![0] ?? null, matrix: mat.matrix, matrixErrors: mat.matrixErrors };
        }
        const err1 = mat.matrixErrors?.[`0,${rIdx - 1}`];
        if (err1) return { status: "ERROR", errorCode: err1 };
        const val = mat.matrix[0]![rIdx - 1];
        return val !== undefined ? { status: "OK", value: val } : { status: "ERROR", errorCode: "#REF!" };
      } else if (nRows > 1 && nCols > 1) {
        // RT78-08: 2-arg INDEX on a 2D range returns #REF! in Excel/Calc (unless rIdx === 0)!
        if (rIdx === 0) {
          return { status: "OK", value: mat.matrix[0]![0] ?? null, matrix: mat.matrix, matrixErrors: mat.matrixErrors };
        }
        return { status: "ERROR", errorCode: "#REF!" };
      }
      // RT78-08: Support full-column (`rIdx === 0`) and full-row (`cIdx === 0`) matrix slices!
      if (rIdx === 0 && cIdx === 0) {
        return { status: "OK", value: mat.matrix[0]?.[0] ?? null, matrix: mat.matrix, matrixErrors: mat.matrixErrors };
      }
      if (rIdx === 0) {
        if (cIdx < 1 || cIdx > nCols) return { status: "ERROR", errorCode: "#REF!" };
        const slice: EvalScalar[][] = [];
        const sliceErrs: Record<string, string> = {};
        for (let r = 0; r < nRows; r++) {
          const e = mat.matrixErrors?.[`${r},${cIdx - 1}`];
          if (e) sliceErrs[`${r},0`] = e;
          slice.push([mat.matrix[r]![cIdx - 1] ?? null]);
        }
        return { status: "OK", value: slice[0]?.[0] ?? null, matrix: slice, matrixErrors: Object.keys(sliceErrs).length ? sliceErrs : undefined };
      }
      if (cIdx === 0) {
        if (rIdx < 1 || rIdx > nRows) return { status: "ERROR", errorCode: "#REF!" };
        const sliceRow: EvalScalar[] = [];
        const sliceErrs: Record<string, string> = {};
        for (let c = 0; c < nCols; c++) {
          const e = mat.matrixErrors?.[`${rIdx - 1},${c}`];
          if (e) sliceErrs[`0,${c}`] = e;
          sliceRow.push(mat.matrix[rIdx - 1]![c] ?? null);
        }
        return { status: "OK", value: sliceRow[0] ?? null, matrix: [sliceRow], matrixErrors: Object.keys(sliceErrs).length ? sliceErrs : undefined };
      }
      const err2 = mat.matrixErrors?.[`${rIdx - 1},${cIdx - 1}`];
      if (err2) return { status: "ERROR", errorCode: err2 };
      const val = mat.matrix[rIdx - 1]?.[cIdx - 1];
      return val !== undefined ? { status: "OK", value: val } : { status: "ERROR", errorCode: "#REF!" };
    }
    case "MATCH":
    case "LEGACY.MATCH": {
      if (args.length < 2 || args.length > 3) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.MATCH" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const lookup = evaluateAst(args[0]!, ctx);
      if (lookup.status !== "OK") return lookup;
      // RT78-06 & RT78-07: Use getRangeMatrix with allowErrors:true, reject 2D ranges with #N/A, and use exact matchesLookupKey!
      const mat = getRangeMatrix(args[1]!, ctx, { allowErrors: true });
      if (mat.status !== "OK") return mat;
      const nR = mat.matrix.length;
      const nC = mat.matrix[0]?.length ?? 0;
      if (nR > 1 && nC > 1) return { status: "ERROR", errorCode: "#N/A" };
      let matchType = 1;
      if (args[2]) {
        const mtRes = evaluateAst(args[2]!, ctx);
        if (mtRes.status !== "OK") return mtRes; // RT2-18: propagate errors instead of coercing to 0!
        if (fn === "LEGACY.MATCH" && typeof mtRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        const mtNum = toArithNum(mtRes.value);
        if (Number.isNaN(mtNum)) return { status: "ERROR", errorCode: "#VALUE!" };
        matchType = Math.trunc(mtNum);
      }
      if (matchType === 0) {
        const len = nR === 1 ? nC : nR;
        for (let i = 0; i < len; i++) {
          const r = nR === 1 ? 0 : i;
          const c = nR === 1 ? i : 0;
          if (mat.matrixErrors?.[`${r},${c}`]) continue;
          if (matchesLookupKey(mat.matrix[r]![c] ?? null, lookup.value ?? null)) {
            return { status: "OK", value: i + 1 };
          }
        }
        return { status: "ERROR", errorCode: "#N/A" };
      }
      return { status: "UNSUPPORTED", reason: `MATCH mode ${matchType} not implemented.` };
    }
    case "VLOOKUP":
    case "LEGACY.VLOOKUP": {
      if (args.length < 3 || args.length > 4) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.VLOOKUP" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const key = evaluateAst(args[0]!, ctx);
      if (key.status !== "OK") return key;
      // RT78-06 & RT78-07: Pass allowErrors:true so unrelated error cells never break VLOOKUP, and use exact matchesLookupKey!
      const mat = getRangeMatrix(args[1]!, ctx, { allowErrors: true });
      if (mat.status !== "OK") return mat;
      const colRes = evaluateAst(args[2]!, ctx);
      if (colRes.status !== "OK") return colRes;
      if (fn === "LEGACY.VLOOKUP" && typeof colRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const colIdx = Math.trunc(toArithNum(colRes.value));
      if (Number.isNaN(colIdx) || colIdx < 1) return { status: "ERROR", errorCode: "#VALUE!" };
      let exactOnly = false;
      if (args[3]) {
        const modeRes = evaluateAst(args[3]!, ctx);
        if (modeRes.status !== "OK") return modeRes; // RT2-18: propagate errors!
        if (typeof modeRes.value === "boolean") {
          exactOnly = modeRes.value === false;
        } else {
          const modeNum = toArithNum(modeRes.value);
          if (Number.isNaN(modeNum)) return { status: "ERROR", errorCode: "#VALUE!" };
          exactOnly = modeNum === 0;
        }
      }
      if (!exactOnly) return { status: "UNSUPPORTED", reason: "Approximate VLOOKUP not modeled; use exact FALSE." };
      for (let r = 0; r < mat.matrix.length; r++) {
        if (mat.matrixErrors?.[`${r},0`]) continue;
        const row = mat.matrix[r]!;
        if (matchesLookupKey(row[0] ?? null, key.value ?? null)) {
          const err = mat.matrixErrors?.[`${r},${colIdx - 1}`];
          if (err) return { status: "ERROR", errorCode: err };
          const val = row[colIdx - 1];
          return val !== undefined ? { status: "OK", value: val } : { status: "ERROR", errorCode: "#REF!" };
        }
      }
      return { status: "ERROR", errorCode: "#N/A" };
    }
    case "HLOOKUP":
    case "LEGACY.HLOOKUP": {
      if (args.length < 3 || args.length > 4) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.HLOOKUP" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const key = evaluateAst(args[0]!, ctx);
      if (key.status !== "OK") return key;
      // RT78-06 & RT78-07: Pass allowErrors:true so unrelated error cells never break HLOOKUP, and use exact matchesLookupKey!
      const mat = getRangeMatrix(args[1]!, ctx, { allowErrors: true });
      if (mat.status !== "OK") return mat;
      const rowRes = evaluateAst(args[2]!, ctx);
      if (rowRes.status !== "OK") return rowRes;
      if (fn === "LEGACY.HLOOKUP" && typeof rowRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const rowIdx = Math.trunc(toArithNum(rowRes.value));
      if (Number.isNaN(rowIdx) || rowIdx < 1) return { status: "ERROR", errorCode: "#VALUE!" };
      let exactOnly = false;
      if (args[3]) {
        const modeRes = evaluateAst(args[3]!, ctx);
        if (modeRes.status !== "OK") return modeRes; // RT2-18: propagate errors!
        if (typeof modeRes.value === "boolean") {
          exactOnly = modeRes.value === false;
        } else {
          const modeNum = toArithNum(modeRes.value);
          if (Number.isNaN(modeNum)) return { status: "ERROR", errorCode: "#VALUE!" };
          exactOnly = modeNum === 0;
        }
      }
      if (!exactOnly) return { status: "UNSUPPORTED", reason: "Approximate HLOOKUP not modeled." };
      const headerRow = mat.matrix[0] ?? [];
      for (let c = 0; c < headerRow.length; c++) {
        if (mat.matrixErrors?.[`0,${c}`]) continue;
        if (matchesLookupKey(headerRow[c] ?? null, key.value ?? null)) {
          const err = mat.matrixErrors?.[`${rowIdx - 1},${c}`];
          if (err) return { status: "ERROR", errorCode: err };
          const val = mat.matrix[rowIdx - 1]?.[c];
          return val !== undefined ? { status: "OK", value: val } : { status: "ERROR", errorCode: "#REF!" };
        }
      }
      return { status: "ERROR", errorCode: "#N/A" };
    }
    case "XLOOKUP":
    case "LEGACY.XLOOKUP": {
      if (args.length < 3 || args.length > 6) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.XLOOKUP" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      // RT-11 + RT85-18: Validate enum domain first (#VALUE! on invalid/non-numeric/out-of-enum), UNSUPPORTED only for valid unmodeled modes!
      if (args[4] && args[4].kind !== "empty_arg") {
        const mm = evaluateAst(args[4]!, ctx);
        if (mm.status !== "OK") return mm;
        if (typeof mm.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        const mmNum = toArithNum(mm.value);
        if (!Number.isFinite(mmNum) || !Number.isInteger(mmNum) || ![0, -1, 1, 2].includes(mmNum)) {
          return { status: "ERROR", errorCode: "#VALUE!" };
        }
        if (mmNum !== 0) return { status: "UNSUPPORTED", reason: "XLOOKUP non-exact match_mode not modeled." };
      }
      if (args[5] && args[5].kind !== "empty_arg") {
        const sm = evaluateAst(args[5]!, ctx);
        if (sm.status !== "OK") return sm;
        if (typeof sm.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        const smNum = toArithNum(sm.value);
        if (!Number.isFinite(smNum) || !Number.isInteger(smNum) || ![1, -1, 2, -2].includes(smNum)) {
          return { status: "ERROR", errorCode: "#VALUE!" };
        }
        if (smNum !== 1) return { status: "UNSUPPORTED", reason: "XLOOKUP custom search_mode not modeled." };
      }
      const key = evaluateAst(args[0]!, ctx);
      if (key.status !== "OK") return key;
      // RT85-03 + RT85-04: Read lookup & return arrays with allowErrors:true and strict 1D/2D axis validation!
      const lMat = getRangeMatrix(args[1]!, ctx, { allowErrors: true, allowTopLevelError: false });
      if (lMat.status !== "OK") {
        return {
          status: lMat.status,
          ...(lMat.errorCode ? { errorCode: lMat.errorCode } : {}),
          ...(lMat.reason ? { reason: lMat.reason } : {}),
        };
      }
      const rMat = getRangeMatrix(args[2]!, ctx, { allowErrors: true, allowTopLevelError: false });
      if (rMat.status !== "OK") {
        return {
          status: rMat.status,
          ...(rMat.errorCode ? { errorCode: rMat.errorCode } : {}),
          ...(rMat.reason ? { reason: rMat.reason } : {}),
        };
      }
      const lRows = lMat.matrix.length;
      const lCols = lMat.matrix[0]?.length ?? 0;
      const rRows = rMat.matrix.length;
      const rCols = rMat.matrix[0]?.length ?? 0;
      const isColLookup = lCols === 1 && lRows >= 1;
      const isRowLookup = lRows === 1 && lCols >= 1;
      if (!isColLookup && !isRowLookup) return { status: "ERROR", errorCode: "#VALUE!" };
      const lookupByRow = isColLookup && !(lRows === 1 && rRows !== 1 && rCols === 1);
      if (lookupByRow && rRows !== lRows) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!lookupByRow && rCols !== lCols) return { status: "ERROR", errorCode: "#VALUE!" };

      // RT85-02: Strict exact match (NO wildcards "*", NO ">10" SUMIF operators, NO string-to-number coercion!)
      const matchesXlookupExact = (cellVal: EvalScalar, target: EvalScalar): boolean => {
        if (cellVal === null || cellVal === undefined) return target === null || target === undefined || target === "" || target === 0;
        if (target === null || target === undefined) return cellVal === "" || cellVal === 0;
        if (typeof cellVal === "string" && typeof target === "string") {
          return cellVal.toLowerCase() === target.toLowerCase();
        }
        if (typeof cellVal === "number" && typeof target === "number") return cellVal === target;
        if (typeof cellVal === "boolean" && typeof target === "boolean") return cellVal === target;
        return false;
      };

      const targetVal = key.value ?? null;
      const n = lookupByRow ? lRows : lCols;
      for (let i = 0; i < n; i++) {
        const lErrKey = lookupByRow ? `${i},0` : `0,${i}`;
        if (lMat.matrixErrors?.[lErrKey]) continue;
        const cand = lookupByRow ? (lMat.matrix[i]?.[0] ?? null) : (lMat.matrix[0]?.[i] ?? null);
        if (matchesXlookupExact(cand, targetVal)) {
          if (lookupByRow) {
            if (rCols === 1) {
              const rErr = rMat.matrixErrors?.[`${i},0`];
              if (rErr) return { status: "ERROR", errorCode: rErr };
              return { status: "OK", value: rMat.matrix[i]?.[0] ?? null };
            }
            const outRow: EvalScalar[] = [];
            const outErrs: Record<string, string> = {};
            for (let c = 0; c < rCols; c++) {
              const rErr = rMat.matrixErrors?.[`${i},${c}`];
              if (rErr) outErrs[`0,${c}`] = rErr;
              outRow.push(rMat.matrix[i]?.[c] ?? null);
            }
            return {
              status: "OK",
              value: outRow[0] ?? null,
              matrix: [outRow],
              ...(Object.keys(outErrs).length > 0 ? { matrixErrors: outErrs } : {}),
            };
          }
          if (rRows === 1) {
            const rErr = rMat.matrixErrors?.[`0,${i}`];
            if (rErr) return { status: "ERROR", errorCode: rErr };
            return { status: "OK", value: rMat.matrix[0]?.[i] ?? null };
          }
          const outMat: EvalScalar[][] = [];
          const outErrs: Record<string, string> = {};
          for (let r = 0; r < rRows; r++) {
            const rErr = rMat.matrixErrors?.[`${r},${i}`];
            if (rErr) outErrs[`${r},0`] = rErr;
            outMat.push([rMat.matrix[r]?.[i] ?? null]);
          }
          return {
            status: "OK",
            value: outMat[0]?.[0] ?? null,
            matrix: outMat,
            ...(Object.keys(outErrs).length > 0 ? { matrixErrors: outErrs } : {}),
          };
        }
      }
      if (args[3] && args[3].kind !== "empty_arg") return evaluateAst(args[3]!, ctx);
      return { status: "ERROR", errorCode: "#N/A" };
    }
    case "DB":
    case "LEGACY.DB": {
      // Fixed-declining balance depreciation (exact Excel 3-decimal rate rounding)
      if (args.length < 4 || args.length > 5) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.DB" && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg" || args[2]!.kind === "empty_arg" || args[3]!.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const cRes = evaluateAst(args[0]!, ctx);
      if (cRes.status !== "OK") return cRes;
      const sRes = evaluateAst(args[1]!, ctx);
      if (sRes.status !== "OK") return sRes;
      const lRes = evaluateAst(args[2]!, ctx);
      if (lRes.status !== "OK") return lRes;
      const pRes = evaluateAst(args[3]!, ctx);
      if (pRes.status !== "OK") return pRes;
      if (fn === "LEGACY.DB" && (typeof cRes.value === "boolean" || typeof sRes.value === "boolean" || typeof lRes.value === "boolean" || typeof pRes.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      let month = 12;
      if (args[4] && args[4].kind !== "empty_arg") {
        const mRes = evaluateAst(args[4], ctx);
        if (mRes.status !== "OK") return mRes;
        if (fn === "LEGACY.DB" && typeof mRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        month = toArithNum(mRes.value);
      }
      const cost = toArithNum(cRes.value);
      const salvage = toArithNum(sRes.value);
      const life = toArithNum(lRes.value);
      const period = toArithNum(pRes.value);
      if (
        Number.isNaN(cost) ||
        Number.isNaN(salvage) ||
        Number.isNaN(life) ||
        Number.isNaN(period) ||
        Number.isNaN(month)
      ) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const lifeInt = Math.trunc(life);
      const periodInt = Math.trunc(period);
      const monthInt = Math.trunc(month);
      if (
        cost < 0 ||
        salvage < 0 ||
        lifeInt <= 0 ||
        periodInt <= 0 ||
        monthInt < 1 ||
        monthInt > 12 ||
        (monthInt === 12 ? periodInt > lifeInt : periodInt > lifeInt + 1)
      ) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      if (cost === 0) return { status: "OK", value: 0 };
      const rawRate = 1 - Math.pow(salvage / cost, 1 / lifeInt);
      const rate = Math.round(rawRate * 1000) / 1000;
      if (!Number.isFinite(rate)) return { status: "ERROR", errorCode: "#NUM!" };
      // RT8-16: Avoid intermediate overflow by multiplying `cost * rate * (monthInt / 12)`!
      if (periodInt === 1) {
        const dep1 = cost * rate * (monthInt / 12);
        return Number.isFinite(dep1) ? { status: "OK", value: dep1 } : { status: "ERROR", errorCode: "#NUM!" };
      }
      let totalDep = cost * rate * (monthInt / 12);
      let dep = 0;
      const maxSteps = Math.min(periodInt, 100_000);
      if (periodInt > 100_000) {
        const remAfter1 = cost - totalDep;
        const base = 1 - rate;
        if (periodInt <= lifeInt) {
          dep = remAfter1 * Math.pow(base, periodInt - 2) * rate;
        } else {
          dep = remAfter1 * Math.pow(base, lifeInt - 1) * rate * ((12 - monthInt) / 12);
        }
      } else {
        for (let p = 2; p <= maxSteps; p++) {
          if (p <= lifeInt) {
            dep = (cost - totalDep) * rate;
            totalDep += dep;
          } else {
            dep = (cost - totalDep) * rate * ((12 - monthInt) / 12);
            totalDep += dep;
          }
        }
      }
      return Number.isFinite(dep) ? { status: "OK", value: dep } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "ISPMT":
    case "LEGACY.ISPMT": {
      if (args.length !== 4) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.ISPMT" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const rRes = evaluateAst(args[0]!, ctx);
      if (rRes.status !== "OK") return rRes;
      const pRes = evaluateAst(args[1]!, ctx);
      if (pRes.status !== "OK") return pRes;
      const nRes = evaluateAst(args[2]!, ctx);
      if (nRes.status !== "OK") return nRes;
      const pvRes = evaluateAst(args[3]!, ctx);
      if (pvRes.status !== "OK") return pvRes;
      if (fn === "LEGACY.ISPMT" && (typeof rRes.value === "boolean" || typeof pRes.value === "boolean" || typeof nRes.value === "boolean" || typeof pvRes.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const rate = toArithNum(rRes.value);
      const per = toArithNum(pRes.value);
      const nper = toArithNum(nRes.value);
      const pv = toArithNum(pvRes.value);
      if (Number.isNaN(rate) || Number.isNaN(per) || Number.isNaN(nper) || Number.isNaN(pv)) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (nper === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
      // RT8-16: Short-circuit `per === nper` -> 0 and avoid premature `pv * rate` overflow!
      if (per === nper) return { status: "OK", value: 0 };
      const out = pv * (per / nper - 1) * rate;
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "FVSCHEDULE":
    case "FVSCHEDULE_ADD":
    case "LEGACY.FVSCHEDULE": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const pRes = evaluateAst(args[0]!, ctx);
      if (pRes.status !== "OK") return pRes;
      if (typeof pRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const principal = toArithNum(pRes.value);
      if (Number.isNaN(principal)) return { status: "ERROR", errorCode: "#VALUE!" };
      // RT8-14 & RT70-05: Support range, ref, dynamic matrix (TRANSPOSE/HSTACK/VSTACK) & scalar schedule, rejecting booleans/strings with #VALUE!
      const rates: number[] = [];
      const sArg = args[1]!;
      if (sArg.kind === "range" || sArg.kind === "ref") {
        const sched = collectRangeCells(sArg, ctx);
        if (sched.status !== "OK") return sched;
        for (const cellVal of sched.values) {
          if (cellVal === null) continue; // Only true blank cells skipped
          if (typeof cellVal !== "number") return { status: "ERROR", errorCode: "#VALUE!" };
          rates.push(cellVal);
        }
      } else {
        const sRes = evaluateAst(sArg, ctx);
        if (sRes.status !== "OK") return sRes;
        if (sRes.matrix) {
          for (let ri = 0; ri < sRes.matrix.length; ri++) {
            const row = sRes.matrix[ri]!;
            for (let ci = 0; ci < row.length; ci++) {
              const mErr = sRes.matrixErrors?.[`${ri},${ci}`];
              if (mErr) return { status: "ERROR", errorCode: mErr };
              const cellVal = row[ci];
              if (cellVal === null || cellVal === undefined) continue;
              if (typeof cellVal !== "number") return { status: "ERROR", errorCode: "#VALUE!" };
              rates.push(cellVal);
            }
          }
        } else if (sRes.value === null) {
          // blank scalar -> 0
        } else {
          if (typeof sRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
          const rn = toArithNum(sRes.value);
          if (Number.isNaN(rn)) return { status: "ERROR", errorCode: "#VALUE!" };
          rates.push(rn);
        }
      }
      if (principal === 0) return { status: "OK", value: 0 };
      let val = principal;
      let overflowed = false;
      for (const r of rates) {
        val *= 1 + r;
        if (!Number.isFinite(val)) {
          overflowed = true;
          break;
        }
      }
      if (!overflowed) return { status: "OK", value: val };
      // RT8-14: Log-domain exact recovery when intermediate product overflows/underflows!
      let sign = Math.sign(principal);
      let logAbs = Math.log(Math.abs(principal));
      for (const r of rates) {
        const factor = 1 + r;
        if (factor === 0) return { status: "OK", value: 0 };
        if (factor < 0) sign = -sign;
        logAbs += Math.log(Math.abs(factor));
      }
      const recovered = sign * Math.exp(logAbs);
      return Number.isFinite(recovered) ? { status: "OK", value: recovered } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "PDURATION":
    case "G_DURATION":
    case "LEGACY.PDURATION": {
      if (args.length !== 3) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.PDURATION" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const rRes = evaluateAst(args[0]!, ctx);
      if (rRes.status !== "OK") return rRes;
      const pvRes = evaluateAst(args[1]!, ctx);
      if (pvRes.status !== "OK") return pvRes;
      const fvRes = evaluateAst(args[2]!, ctx);
      if (fvRes.status !== "OK") return fvRes;
      if (fn === "LEGACY.PDURATION" && (typeof rRes.value === "boolean" || typeof pvRes.value === "boolean" || typeof fvRes.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const rate = toArithNum(rRes.value);
      const pv = toArithNum(pvRes.value);
      const fv = toArithNum(fvRes.value);
      if (Number.isNaN(rate) || Number.isNaN(pv) || Number.isNaN(fv)) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (rate <= 0 || pv <= 0 || fv <= 0) return { status: "ERROR", errorCode: "#NUM!" };
      // RT8-15: Cancellation-free log1p((fv - pv) / pv) when fv ≈ pv!
      const diff = fv - pv;
      const ratioMinus1 = Number.isFinite(diff) ? diff / pv : Number.POSITIVE_INFINITY;
      const lnRatio =
        Number.isFinite(ratioMinus1) && Math.abs(ratioMinus1) < 0.5
          ? Math.log1p(ratioMinus1)
          : Math.log(fv) - Math.log(pv);
      const out = lnRatio / Math.log1p(rate);
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "RRI":
    case "LEGACY.RRI": {
      if (args.length !== 3) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.RRI" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const nRes = evaluateAst(args[0]!, ctx);
      if (nRes.status !== "OK") return nRes;
      const pvRes = evaluateAst(args[1]!, ctx);
      if (pvRes.status !== "OK") return pvRes;
      const fvRes = evaluateAst(args[2]!, ctx);
      if (fvRes.status !== "OK") return fvRes;
      if (fn === "LEGACY.RRI" && (typeof nRes.value === "boolean" || typeof pvRes.value === "boolean" || typeof fvRes.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const nper = toArithNum(nRes.value);
      const pv = toArithNum(pvRes.value);
      const fv = toArithNum(fvRes.value);
      if (Number.isNaN(nper) || Number.isNaN(pv) || Number.isNaN(fv)) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (nper <= 0 || pv <= 0 || fv < 0) return { status: "ERROR", errorCode: "#NUM!" };
      if (fv === 0) return { status: "OK", value: -1 };
      // RT8-15: Cancellation-free log1p((fv - pv) / pv) when fv ≈ pv!
      const diff = fv - pv;
      const ratioMinus1 = Number.isFinite(diff) ? diff / pv : Number.POSITIVE_INFINITY;
      const lnRatio =
        Number.isFinite(ratioMinus1) && Math.abs(ratioMinus1) < 0.5
          ? Math.log1p(ratioMinus1)
          : Math.log(fv) - Math.log(pv);
      const out = Math.expm1(lnRatio / nper);
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "DAYS":
    case "DAYS_ADD":
    case "LEGACY.DAYS": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.DAYS" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const endRes = evaluateAst(args[0]!, ctx);
      if (endRes.status !== "OK") return endRes;
      const startRes = evaluateAst(args[1]!, ctx);
      if (startRes.status !== "OK") return startRes;
      if ((fn === "DAYS_ADD" || fn === "LEGACY.DAYS") && (typeof endRes.value === "boolean" || typeof startRes.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      // RT8-18: Support strict ISO YYYY-MM-DD text dates + enforce Excel serial bounds [0, 2958465]!
      const parseDateSerial = (v: EvalScalar | undefined): number => {
        if (typeof v === "string") {
          const m = /^\s*(\d{4})-(\d{2})-(\d{2})\s*$/.exec(v);
          if (m) {
            const yy = Number(m[1]);
            const mm = Number(m[2]);
            const dd = Number(m[3]);
            const dt = new Date(Date.UTC(yy, mm - 1, dd));
            if (dt.getUTCFullYear() === yy && dt.getUTCMonth() + 1 === mm && dt.getUTCDate() === dd) {
              const rawDays = Math.round((dt.getTime() - Date.UTC(1899, 11, 30)) / 86_400_000);
              return rawDays < 61 ? rawDays - 1 : rawDays;
            }
          }
        }
        return toArithNum(v);
      };
      const endDate = parseDateSerial(endRes.value);
      const startDate = parseDateSerial(startRes.value);
      if (Number.isNaN(endDate) || Number.isNaN(startDate)) return { status: "ERROR", errorCode: "#VALUE!" };
      const eInt = Math.trunc(endDate);
      const sInt = Math.trunc(startDate);
      if (eInt < 0 || sInt < 0 || eInt > 2958465 || sInt > 2958465) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      return { status: "OK", value: eInt - sInt };
    }
    case "YEARFRAC":
    case "YEARFRAC_ADD":
    case "LEGACY.YEARFRAC": {
      if (args.length < 2 || args.length > 3) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.YEARFRAC" && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const sRes = evaluateAst(args[0]!, ctx);
      if (sRes.status !== "OK") return sRes;
      const eRes = evaluateAst(args[1]!, ctx);
      if (eRes.status !== "OK") return eRes;
      if (fn === "LEGACY.YEARFRAC" && (typeof sRes.value === "boolean" || typeof eRes.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      let basis = 0;
      if (args[2] && args[2].kind !== "empty_arg") {
        const bRes = evaluateAst(args[2], ctx);
        if (bRes.status !== "OK") return bRes;
        if (fn === "LEGACY.YEARFRAC" && typeof bRes.value === "boolean") {
          return { status: "ERROR", errorCode: "#VALUE!" };
        }
        basis = toArithNum(bRes.value);
      }
      const rawStart = parseExcelDateArg(sRes.value);
      const rawEnd = parseExcelDateArg(eRes.value);
      if (Number.isNaN(rawStart) || Number.isNaN(rawEnd) || Number.isNaN(basis)) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      // RT9-09 & RT9-10: Check raw bounds BEFORE truncating & delegate to single canonical `computeExcelYearFrac`!
      const yf = computeExcelYearFrac(rawStart, rawEnd, Math.trunc(basis));
      return yf === null ? { status: "ERROR", errorCode: "#NUM!" } : { status: "OK", value: yf };
    }
    case "AVEDEV":
    case "LEGACY.AVEDEV":
    case "DEVSQ":
    case "LEGACY.DEVSQ":
    case "SKEW":
    case "LEGACY.SKEW":
    case "KURT":
    case "LEGACY.KURT": {
      // RT8-18: Consistent `#VALUE!` on 0 arguments!
      if (args.length < 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const isLegacyDev = fn === "LEGACY.AVEDEV" || fn === "LEGACY.DEVSQ";
      const nums: number[] = [];
      for (const a of args) {
        if (a.kind === "empty_arg") {
          if (isLegacyDev) nums.push(0);
          continue;
        }
        if (a.kind === "range" || a.kind === "ref") {
          const r = collectRangeCells(a, ctx);
          if (r.status !== "OK") return r;
          for (const v of r.values) {
            if (typeof v === "number" && Number.isFinite(v)) nums.push(v);
          }
        } else {
          const r = evaluateAst(a, ctx);
          if (r.status !== "OK") return r;
          if (r.matrix) {
            for (let rr = 0; rr < r.matrix.length; rr++) {
              const row = r.matrix[rr]!;
              for (let cc = 0; cc < row.length; cc++) {
                const ec = r.matrixErrors?.[`${rr},${cc}`];
                if (ec) return { status: "ERROR", errorCode: ec };
                const cellVal = row[cc];
                if (typeof cellVal === "number" && Number.isFinite(cellVal)) nums.push(cellVal);
              }
            }
          } else {
            if (isLegacyDev && typeof r.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
            const n = toArithNum(r.value);
            if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
            if (!Number.isFinite(n)) return { status: "ERROR", errorCode: "#NUM!" };
            nums.push(n);
          }
        }
      }
      const n = nums.length;
      if (fn === "AVEDEV" || fn === "LEGACY.AVEDEV") {
        if (n === 0) return { status: "ERROR", errorCode: "#NUM!" };
        let maxAbs = 0;
        for (const x of nums) maxAbs = Math.max(maxAbs, Math.abs(x));
        if (maxAbs === 0) return { status: "OK", value: 0 };
        let sumS = 0;
        for (const x of nums) sumS += x / maxAbs;
        const meanS = sumS / n;
        let absDevS = 0;
        for (const x of nums) absDevS += Math.abs(x / maxAbs - meanS);
        const out = (absDevS / n) * maxAbs;
        return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
      }
      if (fn === "DEVSQ" || fn === "LEGACY.DEVSQ") {
        if (n === 0) return { status: "ERROR", errorCode: "#NUM!" };
        let maxAbs = 0;
        for (const x of nums) maxAbs = Math.max(maxAbs, Math.abs(x));
        if (maxAbs === 0) return { status: "OK", value: 0 };
        let sumS = 0;
        for (const x of nums) sumS += x / maxAbs;
        const meanS = sumS / n;
        let sqS = 0;
        for (const x of nums) {
          const d = x / maxAbs - meanS;
          sqS += d * d;
        }
        const out = sqS * maxAbs * maxAbs;
        return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
      }
      if (fn === "SKEW" || fn === "LEGACY.SKEW") {
        if (n < 3) return { status: "ERROR", errorCode: "#DIV/0!" };
        let maxAbs = 0;
        for (const x of nums) maxAbs = Math.max(maxAbs, Math.abs(x));
        if (maxAbs === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
        let sumS = 0;
        for (const x of nums) sumS += x / maxAbs;
        const meanS = sumS / n;
        let sumSqS = 0;
        for (const x of nums) {
          const d = x / maxAbs - meanS;
          sumSqS += d * d;
        }
        const sdS = Math.sqrt(sumSqS / (n - 1));
        if (sdS === 0 || !Number.isFinite(sdS)) return { status: "ERROR", errorCode: "#DIV/0!" };
        let sumCubeZ = 0;
        for (const x of nums) {
          const z = (x / maxAbs - meanS) / sdS;
          sumCubeZ += z * z * z;
        }
        const out = (n / ((n - 1) * (n - 2))) * sumCubeZ;
        return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
      }
      // KURT
      if (n < 4) return { status: "ERROR", errorCode: "#DIV/0!" };
      let maxAbs = 0;
      for (const x of nums) maxAbs = Math.max(maxAbs, Math.abs(x));
      if (maxAbs === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
      let sumS = 0;
      for (const x of nums) sumS += x / maxAbs;
      const meanS = sumS / n;
      let sumSqS = 0;
      for (const x of nums) {
        const d = x / maxAbs - meanS;
        sumSqS += d * d;
      }
      const sdS = Math.sqrt(sumSqS / (n - 1));
      if (sdS === 0 || !Number.isFinite(sdS)) return { status: "ERROR", errorCode: "#DIV/0!" };
      let sumQuadZ = 0;
      for (const x of nums) {
        const z = (x / maxAbs - meanS) / sdS;
        const z2 = z * z;
        sumQuadZ += z2 * z2;
      }
      const out =
        ((n * (n + 1)) / ((n - 1) * (n - 2) * (n - 3))) * sumQuadZ -
        (3 * (n - 1) * (n - 1)) / ((n - 2) * (n - 3));
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "PERCENTRANK":
    case "LEGACY.PERCENTRANK":
    case "PERCENTRANK.INC":
    case "LEGACY.PERCENTRANK.INC": {
      if (args.length < 2 || args.length > 3) return { status: "ERROR", errorCode: "#VALUE!" };
      if (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.PERCENTRANK.INC" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const isLegacyPr = fn === "LEGACY.PERCENTRANK" || fn === "LEGACY.PERCENTRANK.INC";
      // RT8-17 + RT46-08 + RT46-09: Unwrap VSTACK/matrices & enforce boolean guard on LEGACY.PERCENTRANK*!
      const a0 = args[0]!;
      const nums: number[] = [];
      if (a0.kind === "range" || a0.kind === "ref") {
        const arrRes = collectRangeCells(a0, ctx);
        if (arrRes.status !== "OK") return arrRes;
        for (const v of arrRes.values) {
          if (typeof v === "number" && Number.isFinite(v)) nums.push(v);
        }
      } else {
        const s0 = evaluateAst(a0, ctx);
        if (s0.status !== "OK") return s0;
        if (s0.matrix) {
          if (s0.matrixErrors) {
            const firstErr = Object.values(s0.matrixErrors)[0];
            if (firstErr) return { status: "ERROR", errorCode: firstErr };
          }
          for (const row of s0.matrix) {
            for (const v of row) {
              if (typeof v === "number" && Number.isFinite(v)) nums.push(v);
            }
          }
        } else {
          if (isLegacyPr && typeof s0.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
          const n0 = toArithNum(s0.value);
          if (Number.isNaN(n0)) return { status: "ERROR", errorCode: "#VALUE!" };
          nums.push(n0);
        }
      }
      const xRes = evaluateAst(args[1]!, ctx);
      if (xRes.status !== "OK") return xRes;
      if (isLegacyPr && typeof xRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const x = toArithNum(xRes.value);
      if (Number.isNaN(x)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(x)) return { status: "ERROR", errorCode: "#NUM!" };
      let sig = 3;
      if (args[2] && args[2].kind !== "empty_arg") {
        const sRes = evaluateAst(args[2], ctx);
        if (sRes.status !== "OK") return sRes;
        if (isLegacyPr && typeof sRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        const sn = toArithNum(sRes.value);
        if (Number.isNaN(sn)) return { status: "ERROR", errorCode: "#VALUE!" };
        sig = Math.trunc(sn);
        if (sig < 1) return { status: "ERROR", errorCode: "#NUM!" };
      }
      if (nums.length === 0) return { status: "ERROR", errorCode: "#NUM!" };
      nums.sort((a, b) => a - b);
      const n = nums.length;
      // RT10-10: Purely relative pair tolerance (handles 1e-15 small-magnitude datasets without false matches!)
      const pairTol = (a: number, b: number) => 1e-14 * Math.max(Math.abs(a), Math.abs(b));
      if (x < nums[0]! - pairTol(nums[0]!, x) || x > nums[n - 1]! + pairTol(nums[n - 1]!, x)) {
        return { status: "ERROR", errorCode: "#N/A" };
      }
      let rawRank: number;
      if (n === 1) {
        rawRank = 1;
      } else {
        let loIdx = -1;
        let exactIdx = -1;
        for (let i = 0; i < n; i++) {
          if (Math.abs(nums[i]! - x) <= pairTol(nums[i]!, x)) {
            exactIdx = i;
            break;
          }
          if (nums[i]! < x) loIdx = i;
        }
        if (exactIdx !== -1) {
          rawRank = exactIdx / (n - 1);
        } else {
          if (loIdx < 0) loIdx = 0;
          const hiIdx = Math.min(n - 1, loIdx + 1);
          const loVal = nums[loIdx]!;
          const hiVal = nums[hiIdx]!;
          // RT8-10: Scaled span fallback prevents `1e308 - (-1e308) -> Infinity -> frac = 0`!
          const span = hiVal - loVal;
          let frac: number;
          if (span === 0) {
            frac = 0;
          } else if (Number.isFinite(span)) {
            frac = (x - loVal) / span;
          } else {
            const s = Math.max(Math.abs(loVal), Math.abs(hiVal));
            frac = (x / s - loVal / s) / (hiVal / s - loVal / s);
          }
          rawRank = (loIdx + frac) / (n - 1);
        }
      }
      // RT8-11: Scaled IEEE-754 representation epsilon (4 * Number.EPSILON) instead of biased `+ 1e-12`!
      const factor = Math.pow(10, Math.min(sig, 15));
      const scaled = rawRank * factor;
      const trunc = Math.trunc(scaled + 4 * Number.EPSILON * Math.max(1, scaled)) / factor;
      return Number.isFinite(trunc) ? { status: "OK", value: trunc } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "IFNA":
    case "LEGACY.IFNA": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.IFNA" && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const v = evaluateAst(args[0]!, ctx);
      if (v.status === "ERROR" && v.errorCode === "#N/A" && !v.reason?.startsWith("Circular reference")) {
        return args[1]!.kind === "empty_arg" ? { status: "OK", value: 0 } : evaluateAst(args[1]!, ctx);
      }
      // RT77-07: Elementwise matrix/array broadcast for IFNA / LEGACY.IFNA!
      if (v.status === "OK" && v.matrix && v.matrixErrors && Object.values(v.matrixErrors).some((e) => e === "#N/A")) {
        const fb = args[1]!.kind === "empty_arg" ? ({ status: "OK", value: 0 } as EvalResult) : evaluateAst(args[1]!, ctx);
        if (fb.status === "UNSUPPORTED") return fb;
        const mA = v.matrix;
        const mB = fb.status === "OK" ? (fb.matrix ?? [[fb.value ?? null]]) : [[null]];
        const rA = mA.length, cA = mA[0]?.length ?? 1;
        const rB = mB.length, cB = mB[0]?.length ?? 1;
        const nR = Math.max(rA, rB), nC = Math.max(cA, cB);
        if (nR * nC > MAX_RANGE_CELLS) return { status: "UNSUPPORTED", reason: "IFNA array exceeds safety cell cap." };
        const out: EvalScalar[][] = [];
        const matrixErrors: Record<string, string> = {};
        for (let r = 0; r < nR; r++) {
          const row: EvalScalar[] = [];
          for (let c = 0; c < nC; c++) {
            const ar = rA === 1 ? 0 : r, ac = cA === 1 ? 0 : c;
            const errA = ar < rA && ac < cA ? v.matrixErrors[`${ar},${ac}`] : "#N/A";
            if (errA === "#N/A") {
              if (fb.status === "ERROR") {
                matrixErrors[`${r},${c}`] = fb.errorCode ?? "#VALUE!";
                row.push(null);
              } else {
                const br = rB === 1 ? 0 : r, bc = cB === 1 ? 0 : c;
                if (br >= rB || bc >= cB) {
                  matrixErrors[`${r},${c}`] = "#N/A";
                  row.push(null);
                } else if (fb.matrixErrors?.[`${br},${bc}`]) {
                  matrixErrors[`${r},${c}`] = fb.matrixErrors[`${br},${bc}`]!;
                  row.push(null);
                } else row.push(mB[br]![bc] ?? null);
              }
            } else if (errA) {
              matrixErrors[`${r},${c}`] = errA;
              row.push(null);
            } else {
              row.push(mA[ar]![ac] ?? null);
            }
          }
          out.push(row);
        }
        if (nR === 1 && nC === 1 && matrixErrors["0,0"]) return { status: "ERROR", errorCode: matrixErrors["0,0"]! };
        return { status: "OK", value: out[0]![0]!, matrix: out, matrixErrors: Object.keys(matrixErrors).length ? matrixErrors : undefined };
      }
      return v;
    }
    case "DATE":
    case "LEGACY.DATE": {
      if (args.length !== 3) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.DATE" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const yRes = evaluateAst(args[0]!, ctx);
      if (yRes.status !== "OK") return yRes;
      const mRes = evaluateAst(args[1]!, ctx);
      if (mRes.status !== "OK") return mRes;
      const dRes = evaluateAst(args[2]!, ctx);
      if (dRes.status !== "OK") return dRes;
      if (fn === "LEGACY.DATE" && (typeof yRes.value === "boolean" || typeof mRes.value === "boolean" || typeof dRes.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const y = toArithNum(yRes.value);
      const m = toArithNum(mRes.value);
      const d = toArithNum(dRes.value);
      if (Number.isNaN(y) || Number.isNaN(m) || Number.isNaN(d)) return { status: "ERROR", errorCode: "#VALUE!" };
      const serial = ymdToExcelSerial(y, m, d);
      return serial === null ? { status: "ERROR", errorCode: "#NUM!" } : { status: "OK", value: serial };
    }
    case "YEAR":
    case "LEGACY.YEAR":
    case "MONTH":
    case "LEGACY.MONTH":
    case "DAY":
    case "LEGACY.DAY": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const isLegYmd = fn.startsWith("LEGACY.");
      if (isLegYmd && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const dRes = evaluateAst(args[0]!, ctx);
      if (dRes.status !== "OK") return dRes;
      if (isLegYmd && typeof dRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const serial = parseExcelDateArg(dRes.value);
      if (Number.isNaN(serial)) return { status: "ERROR", errorCode: "#VALUE!" };
      const ymd = excelSerialToYmd(serial);
      if (!ymd) return { status: "ERROR", errorCode: "#NUM!" };
      if (fn === "YEAR" || fn === "LEGACY.YEAR") return { status: "OK", value: ymd.y };
      if (fn === "MONTH" || fn === "LEGACY.MONTH") return { status: "OK", value: ymd.m };
      return { status: "OK", value: ymd.d };
    }
    case "EOMONTH":
    case "EOMONTH_ADD":
    case "LEGACY.EOMONTH":
    case "EDATE":
    case "EDATE_ADD":
    case "LEGACY.EDATE": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn.startsWith("LEGACY.") && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const sRes = evaluateAst(args[0]!, ctx);
      if (sRes.status !== "OK") return sRes;
      const mRes = evaluateAst(args[1]!, ctx);
      if (mRes.status !== "OK") return mRes;
      if (fn.startsWith("LEGACY.") && (typeof sRes.value === "boolean" || typeof mRes.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const startSerial = parseExcelDateArg(sRes.value);
      const months = toArithNum(mRes.value);
      if (Number.isNaN(startSerial) || Number.isNaN(months)) return { status: "ERROR", errorCode: "#VALUE!" };
      const ymd = excelSerialToYmd(startSerial);
      if (!ymd) return { status: "ERROR", errorCode: "#NUM!" };
      const mInt = Math.trunc(months);
      const totalMonths = ymd.y * 12 + (ymd.m - 1) + mInt;
      const ty = Math.floor(totalMonths / 12);
      const tm = (((totalMonths % 12) + 12) % 12) + 1;
      if (ty < 1900 || ty > 9999) return { status: "ERROR", errorCode: "#NUM!" };
      const lastDay = ty === 1900 && tm === 2 ? 29 : new Date(Date.UTC(ty, tm, 0)).getUTCDate();
      const targetDay =
        fn === "EOMONTH" || fn === "EOMONTH_ADD" || fn === "LEGACY.EOMONTH"
          ? lastDay
          : Math.min(ymd.d === 0 ? 1 : ymd.d, lastDay);
      const out = ymdToExcelSerial(ty, tm, targetDay);
      return out === null ? { status: "ERROR", errorCode: "#NUM!" } : { status: "OK", value: out };
    }
    case "DAYS360":
    case "DAYS360_ADD":
    case "LEGACY.DAYS360": {
      if (args.length < 2 || args.length > 3) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (fn === "LEGACY.DAYS360" && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const sRes = evaluateAst(args[0]!, ctx);
      if (sRes.status !== "OK") return sRes;
      const eRes = evaluateAst(args[1]!, ctx);
      if (eRes.status !== "OK") return eRes;
      if ((fn === "DAYS360_ADD" || fn === "LEGACY.DAYS360") && (typeof sRes.value === "boolean" || typeof eRes.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      let euro = false;
      if (args[2] && args[2].kind !== "empty_arg") {
        const methRes = evaluateAst(args[2], ctx);
        if (methRes.status !== "OK") return methRes;
        const mb = toExcelBoolFlag(methRes.value);
        if (mb === null) return { status: "ERROR", errorCode: "#VALUE!" };
        euro = mb;
      }
      const sSerial = parseExcelDateArg(sRes.value);
      const eSerial = parseExcelDateArg(eRes.value);
      if (Number.isNaN(sSerial) || Number.isNaN(eSerial)) return { status: "ERROR", errorCode: "#VALUE!" };
      const d1 = excelSerialToYmd(sSerial);
      const d2 = excelSerialToYmd(eSerial);
      if (!d1 || !d2) return { status: "ERROR", errorCode: "#NUM!" };
      if (euro) {
        const day1 = Math.min(d1.d, 30);
        const day2 = Math.min(d2.d, 30);
        return { status: "OK", value: (d2.y - d1.y) * 360 + (d2.m - d1.m) * 30 + (day2 - day1) };
      }
      // US NASD 30/360 (signed; RT9-10 aligned with computeExcelYearFrac Basis 0!)
      const origDay1 = d1.d;
      let day1 = d1.d;
      let day2 = d2.d;
      const eomFeb1 = isEndOfFebExcel(d1.y, d1.m, day1);
      const eomFeb2 = isEndOfFebExcel(d2.y, d2.m, day2);
      if (eomFeb1 && eomFeb2) day2 = 30;
      if (day2 === 31 && origDay1 >= 30) day2 = 30;
      if (eomFeb1 || day1 === 31) day1 = 30;
      return { status: "OK", value: (d2.y - d1.y) * 360 + (d2.m - d1.m) * 30 + (day2 - day1) };
    }
    case "DISC":
    case "DISC_ADD":
    case "LEGACY.DISC":
    case "INTRATE":
    case "INTRATE_ADD":
    case "LEGACY.INTRATE":
    case "RECEIVED":
    case "RECEIVED_ADD":
    case "LEGACY.RECEIVED":
    case "PRICEDISC":
    case "PRICEDISC_ADD":
    case "LEGACY.PRICEDISC": {
      if (args.length < 4 || args.length > 5) return { status: "ERROR", errorCode: "#VALUE!" };
      if (args.slice(0, 4).some((a) => a.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const stRes = evaluateAst(args[0]!, ctx);
      if (stRes.status !== "OK") return stRes;
      const mtRes = evaluateAst(args[1]!, ctx);
      if (mtRes.status !== "OK") return mtRes;
      const a3Res = evaluateAst(args[2]!, ctx);
      if (a3Res.status !== "OK") return a3Res;
      const a4Res = evaluateAst(args[3]!, ctx);
      if (a4Res.status !== "OK") return a4Res;
      if (
        typeof stRes.value === "boolean" ||
        typeof mtRes.value === "boolean" ||
        typeof a3Res.value === "boolean" ||
        typeof a4Res.value === "boolean" ||
        stRes.value === "" ||
        mtRes.value === ""
      ) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      let basis = 0;
      if (args[4] && args[4].kind !== "empty_arg") {
        const bRes = evaluateAst(args[4], ctx);
        if (bRes.status !== "OK") return bRes;
        if (typeof bRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        basis = toArithNum(bRes.value);
      }
      const settle = parseExcelDateArg(stRes.value);
      const maturity = parseExcelDateArg(mtRes.value);
      const v3 = toArithNum(a3Res.value);
      const v4 = toArithNum(a4Res.value);
      if (
        Number.isNaN(settle) ||
        Number.isNaN(maturity) ||
        Number.isNaN(v3) ||
        Number.isNaN(v4) ||
        Number.isNaN(basis)
      ) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      // RT9-09: Reject negative fractional serials BEFORE truncating!
      if (settle < 0 || maturity < 0 || settle >= 2958466 || maturity >= 2958466) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const sInt = Math.trunc(settle);
      const mInt = Math.trunc(maturity);
      const basisInt = Math.trunc(basis);
      if (sInt >= mInt || v3 <= 0 || v4 <= 0 || basisInt < 0 || basisInt > 4) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const yf = computeExcelYearFrac(sInt, mInt, basisInt);
      if (yf === null || yf <= 0) return { status: "ERROR", errorCode: "#NUM!" };
      let out: number;
      if (fn === "DISC" || fn === "DISC_ADD" || fn === "LEGACY.DISC") {
        // DISC(settlement, maturity, pr, redemption, [basis])
        out = ((v4 - v3) / v4) / yf;
      } else if (fn === "INTRATE" || fn === "INTRATE_ADD" || fn === "LEGACY.INTRATE") {
        // INTRATE(settlement, maturity, investment, redemption, [basis])
        out = ((v4 - v3) / v3) / yf;
      } else if (fn === "RECEIVED" || fn === "RECEIVED_ADD" || fn === "LEGACY.RECEIVED") {
        // RECEIVED(settlement, maturity, investment, discount, [basis])
        const denom = 1 - v4 * yf;
        if (denom <= 0) return { status: "ERROR", errorCode: "#NUM!" };
        out = v3 / denom;
      } else {
        // PRICEDISC(settlement, maturity, discount, redemption, [basis])
        out = v4 - v3 * v4 * yf;
      }
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "RSQ":
    case "LEGACY.RSQ":
    case "STEYX":
    case "LEGACY.STEYX":
    case "FORECAST":
    case "LEGACY.FORECAST":
    case "FORECAST.LINEAR": {
      const isForecast = fn === "FORECAST" || fn === "LEGACY.FORECAST" || fn === "FORECAST.LINEAR";
      const isLegacyReg = fn === "LEGACY.RSQ" || fn === "LEGACY.STEYX" || fn === "LEGACY.FORECAST";
      if (isLegacyReg ? args.length !== (isForecast ? 3 : 2) : args.length < (isForecast ? 3 : 2)) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (isLegacyReg && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      let targetX = 0;
      let targetXMatrix: EvalScalar[][] | undefined;
      let targetXMatrixErrors: Record<string, string> | undefined;
      if (isForecast) {
        const txRes = evaluateAst(args[0]!, ctx);
        if (txRes.status !== "OK") return txRes;
        if (txRes.matrix && ctx._arrayContext) {
          // RT48-11: Broadcast FORECAST / LEGACY.FORECAST over targetX matrix inside ARRAYFORMULA!
          targetXMatrix = txRes.matrix;
          targetXMatrixErrors = txRes.matrixErrors;
        } else {
          // RT48-01: Propagate any error inside a VSTACK/matrix passed as scalar targetX!
          if (txRes.matrixErrors) {
            const firstErr = Object.values(txRes.matrixErrors)[0];
            if (firstErr) return { status: "ERROR", errorCode: firstErr };
          }
          if (fn === "LEGACY.FORECAST" && typeof txRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
          targetX = toArithNum(txRes.value);
          if (Number.isNaN(targetX)) return { status: "ERROR", errorCode: "#VALUE!" };
        }
      }
      const yArg = args[isForecast ? 1 : 0]!;
      const xArg = args[isForecast ? 2 : 1]!;
      // RT48-01 & RT48-02: Evaluate yArg & xArg ONCE via getRangeMatrix, propagate matrixErrors, and reject direct non-numeric scalar literals without penalizing text inside VSTACK!
      const yMat = getRangeMatrix(yArg, ctx);
      if (yMat.status !== "OK") return yMat;
      if (yMat.matrixErrors) {
        const firstErr = Object.values(yMat.matrixErrors)[0];
        if (firstErr) return { status: "ERROR", errorCode: firstErr };
      }
      if (
        yArg.kind !== "range" &&
        yArg.kind !== "ref" &&
        yMat.matrix.length === 1 &&
        (yMat.matrix[0]?.length ?? 0) === 1 &&
        Number.isNaN(toArithNum(yMat.matrix[0]![0]))
      ) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const xMat = getRangeMatrix(xArg, ctx);
      if (xMat.status !== "OK") return xMat;
      if (xMat.matrixErrors) {
        const firstErr = Object.values(xMat.matrixErrors)[0];
        if (firstErr) return { status: "ERROR", errorCode: firstErr };
      }
      if (
        xArg.kind !== "range" &&
        xArg.kind !== "ref" &&
        xMat.matrix.length === 1 &&
        (xMat.matrix[0]?.length ?? 0) === 1 &&
        Number.isNaN(toArithNum(xMat.matrix[0]![0]))
      ) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (
        yMat.matrix.length !== xMat.matrix.length ||
        (yMat.matrix[0]?.length ?? 0) !== (xMat.matrix[0]?.length ?? 0)
      ) {
        return { status: "ERROR", errorCode: "#N/A" };
      }
      const xs: number[] = [];
      const ys: number[] = [];
      for (let r = 0; r < yMat.matrix.length; r++) {
        const yRow = yMat.matrix[r]!;
        const xRow = xMat.matrix[r]!;
        for (let c = 0; c < yRow.length; c++) {
          const yv = yRow[c];
          const xv = xRow[c];
          if (typeof yv === "number" && Number.isFinite(yv) && typeof xv === "number" && Number.isFinite(xv)) {
            ys.push(yv);
            xs.push(xv);
          }
        }
      }
      const n = xs.length;
      if (fn === "STEYX" || fn === "LEGACY.STEYX") {
        if (n < 3) return { status: "ERROR", errorCode: "#DIV/0!" };
      } else if (n < 2) {
        return { status: "ERROR", errorCode: "#DIV/0!" };
      }
      let rawMaxX = 0;
      let rawMaxY = 0;
      for (let i = 0; i < n; i++) {
        rawMaxX = Math.max(rawMaxX, Math.abs(xs[i]!));
        rawMaxY = Math.max(rawMaxY, Math.abs(ys[i]!));
      }
      if (rawMaxX === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
      const scaleX = rawMaxX;
      const scaleY = rawMaxY === 0 ? 1 : rawMaxY;
      let sumX = 0;
      let sumY = 0;
      for (let i = 0; i < n; i++) {
        sumX += xs[i]! / scaleX;
        sumY += ys[i]! / scaleY;
      }
      const meanXS = sumX / n;
      const meanYS = sumY / n;
      let sxx = 0;
      let syy = 0;
      let sxy = 0;
      for (let i = 0; i < n; i++) {
        const dx = xs[i]! / scaleX - meanXS;
        const dy = ys[i]! / scaleY - meanYS;
        sxx += dx * dx;
        syy += dy * dy;
        sxy += dx * dy;
      }
      if (sxx === 0 || !Number.isFinite(sxx)) return { status: "ERROR", errorCode: "#DIV/0!" };
      if (fn === "RSQ" || fn === "LEGACY.RSQ") {
        if (syy === 0 || !Number.isFinite(syy)) return { status: "ERROR", errorCode: "#DIV/0!" };
        const r2 = Math.min(1, (sxy * sxy) / (sxx * syy));
        return Number.isFinite(r2) ? { status: "OK", value: r2 } : { status: "ERROR", errorCode: "#NUM!" };
      }
      if (fn === "STEYX" || fn === "LEGACY.STEYX") {
        if (rawMaxY === 0) return { status: "OK", value: 0 };
        const sseScaled = Math.max(0, syy - (sxy * sxy) / sxx);
        const out = Math.sqrt(sseScaled / (n - 2)) * scaleY;
        return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
      }
      // FORECAST / LEGACY.FORECAST / FORECAST.LINEAR: centered prediction avoids intercept cancellation!
      const slopeScaled = sxy / sxx;
      if (targetXMatrix) {
        const outMat: EvalScalar[][] = [];
        const outErrs: Record<string, string> = {};
        let hasErr = false;
        for (let r = 0; r < targetXMatrix.length; r++) {
          const outRow: EvalScalar[] = [];
          for (let c = 0; c < targetXMatrix[r]!.length; c++) {
            const k = `${r},${c}`;
            if (targetXMatrixErrors?.[k]) {
              outErrs[k] = targetXMatrixErrors[k]!;
              hasErr = true;
              outRow.push(null);
              continue;
            }
            const cellV = targetXMatrix[r]![c];
            if (fn === "LEGACY.FORECAST" && typeof cellV === "boolean") {
              outErrs[k] = "#VALUE!";
              hasErr = true;
              outRow.push(null);
              continue;
            }
            const xv = toArithNum(cellV);
            if (Number.isNaN(xv)) {
              outErrs[k] = "#VALUE!";
              hasErr = true;
              outRow.push(null);
              continue;
            }
            const pred = rawMaxY === 0 ? 0 : (meanYS + slopeScaled * (xv / scaleX - meanXS)) * scaleY;
            if (!Number.isFinite(pred)) {
              outErrs[k] = "#NUM!";
              hasErr = true;
              outRow.push(null);
            } else {
              outRow.push(pred);
            }
          }
          outMat.push(outRow);
        }
        return {
          status: "OK",
          value: outMat[0]?.[0] ?? null,
          matrix: outMat,
          ...(hasErr ? { matrixErrors: outErrs } : {}),
        };
      }
      if (rawMaxY === 0) return { status: "OK", value: 0 };
      const predScaled = meanYS + slopeScaled * (targetX / scaleX - meanXS);
      const out = predScaled * scaleY;
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "TRIMMEAN":
    case "LEGACY.TRIMMEAN": {
      const isLegacyTrim = fn === "LEGACY.TRIMMEAN";
      if (isLegacyTrim ? args.length !== 2 : args.length < 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (isLegacyTrim && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const a0 = args[0]!;
      const nums: number[] = [];
      if (a0.kind === "range" || a0.kind === "ref") {
        const arrRes = collectRangeCells(a0, ctx);
        if (arrRes.status !== "OK") return arrRes;
        for (const v of arrRes.values) {
          if (typeof v === "number" && Number.isFinite(v)) nums.push(v);
        }
      } else {
        const s0 = evaluateAst(a0, ctx);
        if (s0.status !== "OK") return s0;
        if (s0.matrix) {
          for (let rr = 0; rr < s0.matrix.length; rr++) {
            const row = s0.matrix[rr]!;
            for (let cc = 0; cc < row.length; cc++) {
              const ec = s0.matrixErrors?.[`${rr},${cc}`];
              if (ec) return { status: "ERROR", errorCode: ec };
              const cellVal = row[cc];
              if (typeof cellVal === "number" && Number.isFinite(cellVal)) nums.push(cellVal);
            }
          }
        } else {
          if (isLegacyTrim && typeof s0.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
          if (isLegacyTrim && s0.value === null) return { status: "ERROR", errorCode: "#NUM!" };
          const n0 = toArithNum(s0.value);
          if (Number.isNaN(n0)) return { status: "ERROR", errorCode: "#VALUE!" };
          if (isLegacyTrim && !Number.isFinite(n0)) return { status: "ERROR", errorCode: "#NUM!" };
          nums.push(n0);
        }
      }
      const pRes = evaluateAst(args[1]!, ctx);
      if (pRes.status !== "OK") return pRes;
      if (isLegacyTrim && (pRes.matrix || typeof pRes.value === "boolean")) return { status: "ERROR", errorCode: "#VALUE!" };
      const pct = toArithNum(pRes.value);
      if (Number.isNaN(pct)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(pct) || pct < 0 || pct >= 1 || nums.length === 0) return { status: "ERROR", errorCode: "#NUM!" };
      nums.sort((a, b) => a - b);
      // RT9-11: IEEE-754 floor epsilon prevents `(100 * 0.58) / 2 = 28.999999999999996 -> 28` bug!
      const rawTrim = (nums.length * pct) / 2;
      const trimEach = Math.floor(rawTrim + 16 * Number.EPSILON * Math.max(1, rawTrim));
      const lo = trimEach;
      const hi = nums.length - trimEach;
      const count = hi - lo;
      if (count <= 0) return { status: "ERROR", errorCode: "#NUM!" };
      let maxAbs = 0;
      for (let i = lo; i < hi; i++) maxAbs = Math.max(maxAbs, Math.abs(nums[i]!));
      if (maxAbs === 0) return { status: "OK", value: 0 };
      let sumS = 0;
      for (let i = lo; i < hi; i++) sumS += nums[i]! / maxAbs;
      const out = (sumS / count) * maxAbs;
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "DOLLARDE":
    case "DOLLARDE_ADD":
    case "LEGACY.DOLLARDE":
    case "DOLLARFR":
    case "DOLLARFR_ADD":
    case "LEGACY.DOLLARFR": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn.startsWith("LEGACY.") && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const dRes = evaluateAst(args[0]!, ctx);
      if (dRes.status !== "OK") return dRes;
      const fRes = evaluateAst(args[1]!, ctx);
      if (fRes.status !== "OK") return fRes;
      if (typeof dRes.value === "boolean" || typeof fRes.value === "boolean") {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const dollar = toArithNum(dRes.value);
      const rawFrac = toArithNum(fRes.value);
      if (Number.isNaN(dollar) || Number.isNaN(rawFrac)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(dollar) || !Number.isFinite(rawFrac) || rawFrac < 0) return { status: "ERROR", errorCode: "#NUM!" };
      const frac = Math.trunc(rawFrac);
      if (frac === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
      // RT10-05 & RT67-21: Exact integer digit power `10^(floor(log10(frac))+1)` & cancellation-free scaled remainder so DOLLARDE(102.16, 32) === 102.5 EXACT!
      let mult = 10;
      while (mult <= frac) mult *= 10;
      const sign = dollar < 0 ? -1 : 1;
      const absD = Math.abs(dollar);
      const intPart = Math.trunc(absD);
      const rawRemScaled = absD * mult - intPart * mult;
      const remScaled = Math.abs(rawRemScaled - Math.round(rawRemScaled)) <= 1e-9 ? Math.round(rawRemScaled) : rawRemScaled;
      const rem = absD - intPart;
      const out =
        fn === "DOLLARDE" || fn === "DOLLARDE_ADD" || fn === "LEGACY.DOLLARDE"
          ? sign * (intPart + remScaled / frac)
          : sign * (intPart + (rem * frac) / mult);
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "TBILLEQ":
    case "TBILLEQ_ADD":
    case "LEGACY.TBILLEQ":
    case "TBILLPRICE":
    case "TBILLPRICE_ADD":
    case "LEGACY.TBILLPRICE":
    case "TBILLYIELD":
    case "TBILLYIELD_ADD":
    case "LEGACY.TBILLYIELD": {
      if (args.length !== 3) return { status: "ERROR", errorCode: "#VALUE!" };
      if (args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const sRes = evaluateAst(args[0]!, ctx);
      if (sRes.status !== "OK") return sRes;
      const mRes = evaluateAst(args[1]!, ctx);
      if (mRes.status !== "OK") return mRes;
      const v3Res = evaluateAst(args[2]!, ctx);
      if (v3Res.status !== "OK") return v3Res;
      // RT42-13: Reject boolean arguments on T-Bill functions with #VALUE!
      if (
        typeof sRes.value === "boolean" ||
        typeof mRes.value === "boolean" ||
        typeof v3Res.value === "boolean" ||
        sRes.value === "" ||
        mRes.value === ""
      ) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const settle = parseExcelDateArg(sRes.value);
      const maturity = parseExcelDateArg(mRes.value);
      const v3 = toArithNum(v3Res.value);
      if (Number.isNaN(settle) || Number.isNaN(maturity) || Number.isNaN(v3)) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (settle < 0 || maturity < 0 || settle >= 2958466 || maturity >= 2958466 || v3 <= 0) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const sInt = Math.trunc(settle);
      const mInt = Math.trunc(maturity);
      const dsm = mInt - sInt;
      // RT10-07: Exact 1-calendar-year limit (`maturity <= same date next year`, never allowing dsm=366 in non-leap years!)
      const sYmd = excelSerialToYmd(sInt);
      if (!sYmd) return { status: "ERROR", errorCode: "#NUM!" };
      const nextYrLastDay =
        sYmd.y + 1 === 1900 && sYmd.m === 2
          ? 29
          : new Date(Date.UTC(sYmd.y + 1, sYmd.m, 0)).getUTCDate();
      const maxMat = ymdToExcelSerial(sYmd.y + 1, sYmd.m, Math.min(sYmd.d === 0 ? 1 : sYmd.d, nextYrLastDay));
      if (dsm <= 0 || maxMat === null || mInt > maxMat) return { status: "ERROR", errorCode: "#NUM!" };
      let out: number;
      if (fn === "TBILLPRICE" || fn === "TBILLPRICE_ADD" || fn === "LEGACY.TBILLPRICE") {
        out = 100 * (1 - (v3 * dsm) / 360);
        if (out <= 0) return { status: "ERROR", errorCode: "#NUM!" };
      } else if (fn === "TBILLYIELD" || fn === "TBILLYIELD_ADD" || fn === "LEGACY.TBILLYIELD") {
        out = ((100 - v3) / v3) * (360 / dsm);
      } else {
        // TBILLEQ(settlement, maturity, discount)
        if (dsm <= 182) {
          const denom = 360 - v3 * dsm;
          if (denom <= 0) return { status: "ERROR", errorCode: "#NUM!" };
          out = (365 * v3) / denom;
        } else {
          const pr = 100 * (1 - (v3 * dsm) / 360);
          if (pr <= 0) return { status: "ERROR", errorCode: "#NUM!" };
          const term = dsm / 365;
          const a = 2 * term - 1;
          const disc = term * term - a * (1 - 100 / pr);
          if (disc < 0) return { status: "ERROR", errorCode: "#NUM!" };
          out = (-2 * term + 2 * Math.sqrt(disc)) / a;
        }
      }
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "WEEKDAY":
    case "LEGACY.WEEKDAY": {
      if (args.length < 1 || args.length > 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.WEEKDAY" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const sRes = evaluateAst(args[0]!, ctx);
      if (sRes.status !== "OK") return sRes;
      if (fn === "LEGACY.WEEKDAY" && typeof sRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      let retType = 1;
      if (args[1]) {
        if (args[1].kind === "empty_arg") {
          if (fn === "LEGACY.WEEKDAY") return { status: "ERROR", errorCode: "#NUM!" };
        } else {
          const tRes = evaluateAst(args[1], ctx);
          if (tRes.status !== "OK") return tRes;
          if (fn === "LEGACY.WEEKDAY" && typeof tRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
          retType = toArithNum(tRes.value);
        }
      }
      const rawSerial = parseExcelDateArg(sRes.value);
      if (Number.isNaN(rawSerial) || Number.isNaN(retType)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (rawSerial < 0 || rawSerial >= 2958466) return { status: "ERROR", errorCode: "#NUM!" };
      const sInt = Math.trunc(rawSerial);
      const rt = Math.trunc(retType);
      // Excel serial 0 = Sat (dow=6), serial 1 = Sun (dow=0), serial 61 (1900-03-01) = Thu (dow=4)
      // For sInt >= 61, (sInt + 6) % 7 gives 0=Sun, 1=Mon, ..., 6=Sat!
      // For 0 <= sInt <= 60, serial 0=Sat(6), 1=Sun(0), 2=Mon(1)... so (sInt + 6) % 7 matches too!
      const sun0 = (sInt + 6) % 7; // 0=Sun..6=Sat
      if (rt === 1 || rt === 17) return { status: "OK", value: sun0 + 1 }; // Sun=1..Sat=7
      if (rt === 2 || rt === 11) return { status: "OK", value: ((sun0 + 6) % 7) + 1 }; // Mon=1..Sun=7
      if (rt === 3) return { status: "OK", value: (sun0 + 6) % 7 }; // Mon=0..Sun=6
      if (rt >= 12 && rt <= 16) {
        // 12: Tue=1..Mon=7, 13: Wed=1, 14: Thu=1, 15: Fri=1, 16: Sat=1
        const startDaySun0 = rt - 10; // 12->2(Tue), 13->3(Wed), 14->4(Thu), 15->5(Fri), 16->6(Sat)
        return { status: "OK", value: ((sun0 - startDaySun0 + 7) % 7) + 1 };
      }
      return { status: "ERROR", errorCode: "#NUM!" };
    }
    case "NETWORKDAYS":
    case "NETWORKDAYS_ADD":
    case "LEGACY.NETWORKDAYS": {
      if (fn === "LEGACY.NETWORKDAYS" ? args.length < 2 || args.length > 3 : args.length < 2) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (fn === "LEGACY.NETWORKDAYS" && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const sRes = evaluateAst(args[0]!, ctx);
      if (sRes.status !== "OK") return sRes;
      const eRes = evaluateAst(args[1]!, ctx);
      if (eRes.status !== "OK") return eRes;
      if (
        fn === "LEGACY.NETWORKDAYS" &&
        (typeof sRes.value === "boolean" || typeof eRes.value === "boolean" || sRes.value === "" || eRes.value === "")
      ) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const rawStart = parseExcelDateArg(sRes.value);
      const rawEnd = parseExcelDateArg(eRes.value);
      if (Number.isNaN(rawStart) || Number.isNaN(rawEnd)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (rawStart < 0 || rawEnd < 0 || rawStart >= 2958466 || rawEnd >= 2958466) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const holidays = new Set<number>();
      // RT10-08: Reject booleans & explicit `""` in holidays with `#VALUE!` (only true blank cells `null` skipped)!
      const parseHolidayVal = (hv: EvalScalar | undefined): number | "#VALUE!" | "#NUM!" | null => {
        if (hv === null || hv === undefined) return null;
        if (typeof hv === "boolean" || hv === "") return "#VALUE!";
        const hs = parseExcelDateArg(hv);
        if (Number.isNaN(hs)) return "#VALUE!";
        if (hs < 0 || hs >= 2958466) return "#NUM!";
        return Math.trunc(hs);
      };
      if (args[2] && args[2].kind !== "empty_arg") {
        const hArg = args[2];
        if (hArg.kind === "range" || hArg.kind === "ref") {
          const hCells = collectRangeCells(hArg, ctx);
          if (hCells.status !== "OK") return hCells;
          for (const hv of hCells.values) {
            const parsedH = parseHolidayVal(hv);
            if (parsedH === null) continue;
            if (typeof parsedH === "string") return { status: "ERROR", errorCode: parsedH };
            holidays.add(parsedH);
          }
        } else {
          const hvRes = evaluateAst(hArg, ctx);
          if (hvRes.status !== "OK") return hvRes;
          if (hvRes.matrix) {
            // RT39-12 & RT66-04: Handle dynamic holiday matrices from OFFSET/INDEX/FILTER/IF/VSTACK with exact string-key error propagation!
            for (let ri = 0; ri < hvRes.matrix.length; ri++) {
              const rowArr = hvRes.matrix[ri]!;
              for (let ci = 0; ci < rowArr.length; ci++) {
                const err = hvRes.matrixErrors?.[`${ri},${ci}`];
                if (err) return { status: "ERROR", errorCode: err };
                const parsedH = parseHolidayVal(rowArr[ci]);
                if (parsedH === null) continue;
                if (typeof parsedH === "string") return { status: "ERROR", errorCode: parsedH };
                holidays.add(parsedH);
              }
            }
          } else {
            const parsedH = parseHolidayVal(hvRes.value);
            if (typeof parsedH === "string") return { status: "ERROR", errorCode: parsedH };
            if (parsedH !== null) holidays.add(parsedH);
          }
        }
      }
      let sInt = Math.trunc(rawStart);
      let eInt = Math.trunc(rawEnd);
      const sign = sInt <= eInt ? 1 : -1;
      if (sInt > eInt) {
        const tmp = sInt;
        sInt = eInt;
        eInt = tmp;
      }
      // O(1) weekday count over [sInt, eInt] inclusive (no O(span) loop DoS!)
      const totalDays = eInt - sInt + 1;
      const fullWeeks = Math.floor(totalDays / 7);
      const rem = totalDays % 7;
      let workdays = fullWeeks * 5;
      const startDow = (sInt + 6) % 7; // 0=Sun..6=Sat
      for (let i = 0; i < rem; i++) {
        const d = (startDow + i) % 7;
        if (d !== 0 && d !== 6) workdays++;
      }
      for (const h of holidays) {
        if (h >= sInt && h <= eInt) {
          const d = (h + 6) % 7;
          if (d !== 0 && d !== 6) workdays--;
        }
      }
      return { status: "OK", value: sign * workdays };
    }
    case "QUARTILE.EXC":
    case "LEGACY.QUARTILE.EXC": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const isLegacyQe = fn === "LEGACY.QUARTILE.EXC";
      const a0 = args[0]!;
      const nums: number[] = [];
      if (a0.kind === "range" || a0.kind === "ref") {
        const r = collectRangeCells(a0, ctx);
        if (r.status !== "OK") return r;
        for (const v of r.values) {
          if (typeof v === "number" && Number.isFinite(v)) nums.push(v);
        }
      } else {
        const s0 = evaluateAst(a0, ctx);
        if (s0.status !== "OK") return s0;
        if (s0.matrix) {
          if (s0.matrixErrors) {
            const firstErr = Object.values(s0.matrixErrors)[0];
            if (firstErr) return { status: "ERROR", errorCode: firstErr };
          }
          for (const row of s0.matrix) {
            for (const v of row) {
              if (typeof v === "number" && Number.isFinite(v)) nums.push(v);
            }
          }
        } else {
          if (isLegacyQe && typeof s0.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
          const n0 = toArithNum(s0.value);
          if (Number.isNaN(n0)) return { status: "ERROR", errorCode: "#VALUE!" };
          nums.push(n0);
        }
      }
      const qRes = evaluateAst(args[1]!, ctx);
      if (qRes.status !== "OK") return qRes;
      if (isLegacyQe && typeof qRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const qRaw = toArithNum(qRes.value);
      if (Number.isNaN(qRaw)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (qRaw < 1 || qRaw >= 4) return { status: "ERROR", errorCode: "#NUM!" };
      const q = Math.trunc(qRaw);
      const p = q * 0.25;
      const n = nums.length;
      // RT10-09: Allow n=2 for q=2 (pos=1.5 in [1,2]) matching PERCENTILE.EXC & Excel; overflow-safe interpolation!
      if (n < 2) return { status: "ERROR", errorCode: "#NUM!" };
      const pos = p * (n + 1);
      if (pos < 1 || pos > n) return { status: "ERROR", errorCode: "#NUM!" };
      nums.sort((a, b) => a - b);
      const lo = Math.floor(pos) - 1;
      const hi = Math.ceil(pos) - 1;
      const frac = pos - Math.floor(pos);
      const diff = nums[hi]! - nums[lo]!;
      const out = Number.isFinite(diff)
        ? nums[lo]! + frac * diff
        : (1 - frac) * nums[lo]! + frac * nums[hi]!;
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "PERCENTRANK.EXC":
    case "LEGACY.PERCENTRANK.EXC": {
      if (args.length < 2 || args.length > 3) return { status: "ERROR", errorCode: "#VALUE!" };
      if (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.PERCENTRANK.EXC" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const isLegacyPre = fn === "LEGACY.PERCENTRANK.EXC";
      const a0 = args[0]!;
      const nums: number[] = [];
      if (a0.kind === "range" || a0.kind === "ref") {
        const r = collectRangeCells(a0, ctx);
        if (r.status !== "OK") return r;
        for (const v of r.values) {
          if (typeof v === "number" && Number.isFinite(v)) nums.push(v);
        }
      } else {
        const s0 = evaluateAst(a0, ctx);
        if (s0.status !== "OK") return s0;
        if (s0.matrix) {
          if (s0.matrixErrors) {
            const firstErr = Object.values(s0.matrixErrors)[0];
            if (firstErr) return { status: "ERROR", errorCode: firstErr };
          }
          for (const row of s0.matrix) {
            for (const v of row) {
              if (typeof v === "number" && Number.isFinite(v)) nums.push(v);
            }
          }
        } else {
          if (isLegacyPre && typeof s0.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
          const n0 = toArithNum(s0.value);
          if (Number.isNaN(n0)) return { status: "ERROR", errorCode: "#VALUE!" };
          nums.push(n0);
        }
      }
      const xRes = evaluateAst(args[1]!, ctx);
      if (xRes.status !== "OK") return xRes;
      if (isLegacyPre && typeof xRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const x = toArithNum(xRes.value);
      if (Number.isNaN(x)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(x)) return { status: "ERROR", errorCode: "#NUM!" };
      let sig = 3;
      if (args[2] && args[2].kind !== "empty_arg") {
        const sRes = evaluateAst(args[2], ctx);
        if (sRes.status !== "OK") return sRes;
        if (isLegacyPre && typeof sRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        const sn = toArithNum(sRes.value);
        if (Number.isNaN(sn)) return { status: "ERROR", errorCode: "#VALUE!" };
        sig = Math.trunc(sn);
        if (sig < 1) return { status: "ERROR", errorCode: "#NUM!" };
      }
      if (nums.length === 0) return { status: "ERROR", errorCode: "#NUM!" };
      nums.sort((a, b) => a - b);
      const n = nums.length;
      // RT10-10: Purely relative pair tolerance (handles 1e-15 small-magnitude datasets!)
      const pairTol = (a: number, b: number) => 1e-14 * Math.max(Math.abs(a), Math.abs(b));
      if (x < nums[0]! - pairTol(nums[0]!, x) || x > nums[n - 1]! + pairTol(nums[n - 1]!, x)) {
        return { status: "ERROR", errorCode: "#N/A" };
      }
      let rawRank: number;
      let loIdx = -1;
      let exactIdx = -1;
      for (let i = 0; i < n; i++) {
        if (Math.abs(nums[i]! - x) <= pairTol(nums[i]!, x)) {
          exactIdx = i;
          break;
        }
        if (nums[i]! < x) loIdx = i;
      }
      if (exactIdx !== -1) {
        rawRank = (exactIdx + 1) / (n + 1);
      } else {
        if (loIdx < 0) loIdx = 0;
        const hiIdx = Math.min(n - 1, loIdx + 1);
        const loVal = nums[loIdx]!;
        const hiVal = nums[hiIdx]!;
        const span = hiVal - loVal;
        const frac =
          span === 0
            ? 0
            : Number.isFinite(span)
              ? (x - loVal) / span
              : (() => {
                  const sc = Math.max(Math.abs(loVal), Math.abs(hiVal));
                  return (x / sc - loVal / sc) / (hiVal / sc - loVal / sc);
                })();
        rawRank = (loIdx + 1 + frac) / (n + 1);
      }
      const factor = Math.pow(10, Math.min(sig, 15));
      const scaled = rawRank * factor;
      const trunc = Math.trunc(scaled + 4 * Number.EPSILON * Math.max(1, scaled)) / factor;
      return Number.isFinite(trunc) ? { status: "OK", value: trunc } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "CEILING.MATH":
    case "LEGACY.CEILING.MATH":
    case "FLOOR.MATH":
    case "LEGACY.FLOOR.MATH": {
      if (args.length < 1 || args.length > 3) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn.startsWith("LEGACY.") && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const nRes = evaluateAst(args[0]!, ctx);
      if (nRes.status !== "OK") return nRes;
      if (fn.startsWith("LEGACY.") && typeof nRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const num = toArithNum(nRes.value);
      let sig = 1;
      if (args[1] && args[1].kind !== "empty_arg") {
        const sRes = evaluateAst(args[1], ctx);
        if (sRes.status !== "OK") return sRes;
        if (fn.startsWith("LEGACY.") && typeof sRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        sig = toArithNum(sRes.value);
      }
      let mode = 0;
      if (args[2] && args[2].kind !== "empty_arg") {
        const mRes = evaluateAst(args[2], ctx);
        if (mRes.status !== "OK") return mRes;
        if (fn.startsWith("LEGACY.") && typeof mRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        mode = toArithNum(mRes.value);
      }
      if (Number.isNaN(num) || Number.isNaN(sig) || Number.isNaN(mode)) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (num === 0 || sig === 0) return { status: "OK", value: 0 };
      const absSig = Math.abs(sig);
      const rawQ = num / absSig;
      // RT10-06: Snap IEEE-754 representation dust (e.g. `0.3 / 0.1 = 2.9999999999999996`) within 16*EPSILON!
      const nearestQ = Math.round(rawQ);
      const q = Math.abs(rawQ - nearestQ) <= 16 * Number.EPSILON * Math.max(1, Math.abs(rawQ)) ? nearestQ : rawQ;
      let out: number;
      if (fn === "CEILING.MATH" || fn === "LEGACY.CEILING.MATH") {
        if (num > 0) out = Math.ceil(q) * absSig;
        else out = (mode !== 0 ? Math.floor(q) : Math.ceil(q)) * absSig;
      } else {
        if (num > 0) out = Math.floor(q) * absSig;
        else out = (mode !== 0 ? Math.ceil(q) : Math.floor(q)) * absSig;
      }
      return Number.isFinite(out) ? { status: "OK", value: out === 0 ? 0 : out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "NA": {
      return { status: "ERROR", errorCode: "#N/A" };
    }
    case "NOT":
    case "LEGACY.NOT": {
      // RT11-01: Single canonical NOT() with Excel `"TRUE"`/`"FALSE"` text coercion & `#VALUE!` on arbitrary text!
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.NOT" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const r = evaluateAst(args[0]!, ctx);
      if (r.status !== "OK") return r;
      if (typeof r.value === "boolean") return { status: "OK", value: !r.value };
      if (r.value === null) return { status: "OK", value: true };
      if (typeof r.value === "string") {
        const low = r.value.trim().toLowerCase();
        if (low === "true") return { status: "OK", value: false };
        if (low === "false") return { status: "OK", value: true };
      }
      const n = toArithNum(r.value);
      if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
      return { status: "OK", value: n === 0 };
    }
    case "XOR":
    case "LEGACY.XOR": {
      if (args.length < 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.XOR" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      let trueCount = 0;
      let anyLogical = false;
      for (const a of args) {
        if (a.kind === "empty_arg") continue;
        if (a.kind === "range" || a.kind === "ref") {
          const r = collectRangeCells(a, ctx);
          if (r.status !== "OK") return r;
          for (const v of r.values) {
            if (typeof v === "boolean") {
              anyLogical = true;
              if (v) trueCount++;
            } else if (typeof v === "number" && Number.isFinite(v)) {
              anyLogical = true;
              if (v !== 0) trueCount++;
            }
          }
        } else {
          const r = evaluateAst(a, ctx);
          if (r.status !== "OK") return r;
          if (typeof r.value === "boolean") {
            anyLogical = true;
            if (r.value) trueCount++;
          } else if (r.value === null) {
            anyLogical = true;
          } else if (typeof r.value === "string" && /^(?:true|false)$/i.test(r.value.trim())) {
            // RT11-08: Excel coerces direct `"TRUE"`/`"FALSE"` logical text scalars!
            anyLogical = true;
            if (r.value.trim().toLowerCase() === "true") trueCount++;
          } else {
            const n = toArithNum(r.value);
            if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
            anyLogical = true;
            if (n !== 0) trueCount++;
          }
        }
      }
      if (!anyLogical) return { status: "ERROR", errorCode: "#VALUE!" };
      return { status: "OK", value: trueCount % 2 === 1 };
    }
    case "SWITCH":
    case "LEGACY.SWITCH": {
      if (args.length < 3) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.SWITCH" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const exprRes = evaluateAst(args[0]!, ctx);
      if (exprRes.status !== "OK") return exprRes;
      const target = exprRes.value ?? null;
      // RT11-07: Excel evaluates SWITCH arguments eagerly (propagating errors in non-matching branches)!
      const evaledArgs: EvalResult[] = [];
      for (let k = 1; k < args.length; k++) {
        const er = evaluateAst(args[k]!, ctx);
        if (er.status !== "OK") return er;
        evaledArgs.push(er);
      }
      let i = 0;
      while (i + 1 < evaledArgs.length) {
        const cand = evaledArgs[i]!.value ?? null;
        const isMatch =
          typeof target === "string" && typeof cand === "string"
            ? target.toLowerCase() === cand.toLowerCase()
            : target === cand ||
              (target === null && (cand === 0 || cand === "")) ||
              (cand === null && (target === 0 || target === ""));
        if (isMatch) return evaledArgs[i + 1]!;
        i += 2;
      }
      if (i < evaledArgs.length) return evaledArgs[i]!;
      return { status: "ERROR", errorCode: "#N/A" };
    }
    case "ISBLANK":
    case "LEGACY.ISBLANK":
    case "ISNUMBER":
    case "LEGACY.ISNUMBER":
    case "ISTEXT":
    case "LEGACY.ISTEXT":
    case "ISERROR":
    case "LEGACY.ISERROR":
    case "ISNA":
    case "LEGACY.ISNA": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn.startsWith("LEGACY.") && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      // RT77-19: Support 1×1 deref AND multi-cell dynamic spill for bare ranges outside ARRAYFORMULA (`=LEGACY.ISNUMBER(A1:A2)`, `=LEGACY.ISNUMBER(A1:A1)`)!
      if (args[0]!.kind === "range") {
        const mat = getRangeMatrix(args[0]!, ctx, { allowErrors: true });
        if (mat.status !== "OK") return { status: mat.status, errorCode: mat.errorCode, reason: mat.reason };
        const rows = mat.matrix;
        const nR = rows.length, nC = rows[0]?.length ?? 1;
        const evalCell = (v: EvalScalar, err?: string): boolean => {
          if (fn === "ISERROR" || fn === "LEGACY.ISERROR") return Boolean(err);
          if (fn === "ISNA" || fn === "LEGACY.ISNA") return err === "#N/A";
          if (err) return false;
          if (fn === "ISBLANK" || fn === "LEGACY.ISBLANK") return v === null || v === undefined;
          if (fn === "ISNUMBER" || fn === "LEGACY.ISNUMBER") return typeof v === "number" && Number.isFinite(v);
          return typeof v === "string";
        };
        if (nR === 1 && nC === 1) {
          return { status: "OK", value: evalCell(rows[0]![0] ?? null, mat.matrixErrors?.["0,0"]) };
        }
        const out: EvalScalar[][] = rows.map((row, ri) =>
          row.map((v, ci) => evalCell(v ?? null, mat.matrixErrors?.[`${ri},${ci}`])),
        );
        return { status: "OK", value: out[0]![0]!, matrix: out };
      }
      const r = evaluateAst(args[0]!, ctx);
      // RT11-02: Propagate UNSUPPORTED BEFORE ISERROR/ISNA so unknown functions are never masked as `false`!
      if (r.status === "UNSUPPORTED") return r;
      if (fn === "ISERROR" || fn === "LEGACY.ISERROR") {
        if (r.status === "ERROR" && r.reason?.startsWith("Circular reference")) return r;
        return { status: "OK", value: r.status === "ERROR" };
      }
      if (fn === "ISNA" || fn === "LEGACY.ISNA") {
        if (r.status === "ERROR" && r.reason?.startsWith("Circular reference")) return r;
        return { status: "OK", value: r.status === "ERROR" && r.errorCode === "#N/A" };
      }
      if (r.status === "ERROR" && r.reason?.startsWith("Circular reference")) return r;
      if (r.status === "ERROR") return { status: "OK", value: false };
      if (fn === "ISBLANK" || fn === "LEGACY.ISBLANK") return { status: "OK", value: r.value === null || r.value === undefined };
      if (fn === "ISNUMBER" || fn === "LEGACY.ISNUMBER") return { status: "OK", value: typeof r.value === "number" && Number.isFinite(r.value) };
      return { status: "OK", value: typeof r.value === "string" };
    }
    case "MROUND":
    case "MROUND_ADD":
    case "LEGACY.MROUND": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.MROUND" && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const nRes = evaluateAst(args[0]!, ctx);
      if (nRes.status !== "OK") return nRes;
      const mRes = evaluateAst(args[1]!, ctx);
      if (mRes.status !== "OK") return mRes;
      if (fn === "LEGACY.MROUND" && (typeof nRes.value === "boolean" || typeof mRes.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const num = toArithNum(nRes.value);
      const mult = toArithNum(mRes.value);
      if (Number.isNaN(num) || Number.isNaN(mult)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.MROUND" && (!Number.isFinite(num) || !Number.isFinite(mult))) return { status: "ERROR", errorCode: "#NUM!" };
      if (num === 0 || mult === 0) return { status: "OK", value: 0 };
      if ((num > 0 && mult < 0) || (num < 0 && mult > 0)) return { status: "ERROR", errorCode: "#NUM!" };
      const absM = Math.abs(mult);
      const absN = Math.abs(num);
      // RT11-03: Avoid overflow when `absN / absM` exceeds float range or ULP(absN) >= absM!
      if (absN >= 9007199254740992 * absM) return { status: "OK", value: num };
      const q = absN / absM;
      if (!Number.isFinite(q)) return { status: "OK", value: num };
      // Apply half-tie epsilon ONLY strictly on fractional distance (never growing linearly with `q`!)
      const qFloor = Math.floor(q);
      const frac = q - qFloor;
      const snapped = frac >= 0.5 - 16 * Number.EPSILON ? qFloor + 1 : qFloor;
      const out = (num < 0 ? -1 : 1) * snapped * absM;
      return Number.isFinite(out) ? { status: "OK", value: out === 0 ? 0 : out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "TRUNC":
    case "LEGACY.TRUNC": {
      const isLegacyTrunc = fn === "LEGACY.TRUNC";
      if (isLegacyTrunc ? (args.length < 1 || args.length > 2) : args.length < 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (isLegacyTrunc && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const nRes = evaluateAst(args[0]!, ctx);
      if (nRes.status !== "OK") return nRes;
      if (isLegacyTrunc && typeof nRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const num = toArithNum(nRes.value);
      let digits = 0;
      if (args[1]) {
        if (args[1].kind === "empty_arg") {
          if (isLegacyTrunc) return { status: "ERROR", errorCode: "#VALUE!" };
        } else {
          const dRes = evaluateAst(args[1], ctx);
          if (dRes.status !== "OK") return dRes;
          if (isLegacyTrunc && typeof dRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
          digits = toArithNum(dRes.value);
        }
      }
      if (Number.isNaN(num) || Number.isNaN(digits)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(num) || !Number.isFinite(digits)) return { status: "ERROR", errorCode: "#NUM!" };
      const dInt = Math.trunc(digits);
      if (dInt === 0) return { status: "OK", value: Math.trunc(num) === 0 ? 0 : Math.trunc(num) };
      if (dInt > 0) {
        // RT11-04: Never corrupt already-exact integers or round UP near 2 via unbounded scaled epsilon!
        if (Math.abs(num) >= 9007199254740992 || dInt >= 16) return { status: "OK", value: num };
        const f = Math.pow(10, dInt);
        const scaled = num * f;
        if (!Number.isFinite(scaled) || Math.abs(scaled) >= 9007199254740992) return { status: "OK", value: num };
        const rounded = Math.round(scaled);
        const snapped =
          Math.abs(scaled) < 1e14 && Math.abs(rounded - scaled) <= 4 * Number.EPSILON * Math.max(1, Math.abs(scaled))
            ? rounded
            : scaled;
        const out = Math.trunc(snapped) / f;
        return Number.isFinite(out) ? { status: "OK", value: out === 0 ? 0 : out } : { status: "OK", value: num };
      }
      const f = Math.pow(10, Math.min(-dInt, 308));
      const out = Math.trunc(num / f) * f;
      return Number.isFinite(out) ? { status: "OK", value: out === 0 ? 0 : out } : { status: "OK", value: 0 };
    }
    case "LOG10":
    case "LEGACY.LOG10": {
      if (args.length < 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.LOG10" && (args.length !== 1 || args[0]!.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const r = evaluateAst(args[0]!, ctx);
      if (r.status !== "OK") return r;
      if (fn === "LEGACY.LOG10" && typeof r.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const n = toArithNum(r.value);
      if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(n) || n <= 0) return { status: "ERROR", errorCode: "#NUM!" };
      return { status: "OK", value: Math.log10(n) };
    }
    case "EVEN":
    case "LEGACY.EVEN":
    case "ODD":
    case "LEGACY.ODD": {
      const isLegacyEo = fn.startsWith("LEGACY.");
      if (isLegacyEo ? args.length !== 1 : args.length < 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (isLegacyEo && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const r = evaluateAst(args[0]!, ctx);
      if (r.status !== "OK") return r;
      if (isLegacyEo && typeof r.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const n = toArithNum(r.value);
      if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(n)) return { status: "ERROR", errorCode: "#NUM!" };
      const baseEo = isLegacyEo ? fn.slice(7) : fn;
      if (n === 0) return { status: "OK", value: baseEo === "EVEN" ? 0 : 1 };
      // RT11-06: Float64 cannot represent odd integers >= 2^53!
      if (baseEo === "ODD" && Math.abs(n) >= 9007199254740992) return { status: "ERROR", errorCode: "#NUM!" };
      const sign = n < 0 ? -1 : 1;
      const absCeil = Math.ceil(Math.abs(n));
      let mag: number;
      if (baseEo === "EVEN") {
        mag = absCeil % 2 === 0 ? absCeil : absCeil + 1;
      } else {
        mag = absCeil % 2 === 1 ? absCeil : absCeil + 1;
      }
      const out = sign * mag;
      return Number.isFinite(out) ? { status: "OK", value: out === 0 ? 0 : out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "FACT":
    case "FACT_ADD":
    case "LEGACY.FACT": {
      const isStrictFact = fn === "FACT_ADD" || fn === "LEGACY.FACT";
      if (isStrictFact ? args.length !== 1 : args.length < 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (isStrictFact && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const r = evaluateAst(args[0]!, ctx);
      if (r.status !== "OK") return r;
      if (isStrictFact && typeof r.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const raw = toArithNum(r.value);
      if (Number.isNaN(raw)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(raw) || raw < 0 || raw >= 171) return { status: "ERROR", errorCode: "#NUM!" };
      const n = Math.trunc(raw);
      let acc = 1;
      for (let i = 2; i <= n; i++) acc *= i;
      return Number.isFinite(acc) ? { status: "OK", value: acc } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "COMBIN":
    case "LEGACY.COMBIN": {
      if (fn === "LEGACY.COMBIN" ? args.length !== 2 : args.length < 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.COMBIN" && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const nRes = evaluateAst(args[0]!, ctx);
      if (nRes.status !== "OK") return nRes;
      const kRes = evaluateAst(args[1]!, ctx);
      if (kRes.status !== "OK") return kRes;
      if (fn === "LEGACY.COMBIN" && (typeof nRes.value === "boolean" || typeof kRes.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const rawN = toArithNum(nRes.value);
      const rawK = toArithNum(kRes.value);
      if (Number.isNaN(rawN) || Number.isNaN(rawK)) return { status: "ERROR", errorCode: "#VALUE!" };
      // RT14-03: Guard !Number.isFinite BEFORE Math.trunc / BigInt so `PERMUT(Infinity, 1)` returns #NUM! instead of RangeError!
      if (!Number.isFinite(rawN) || !Number.isFinite(rawK) || rawN < 0 || rawK < 0) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const n = Math.trunc(rawN);
      const k = Math.trunc(rawK);
      if (k > n) return { status: "ERROR", errorCode: "#NUM!" };
      const r = Math.min(k, n - k);
      if (r === 0) return { status: "OK", value: 1 };
      if (r > 10_000) return { status: "ERROR", errorCode: "#NUM!" };
      // RT11-05: Exact BigInt binomial accumulator prevents BOTH premature overflow (COMBIN(1029,514)) AND float drift!
      let acc = 1n;
      for (let i = 1; i <= r; i++) {
        acc = (acc * BigInt(n - r + i)) / BigInt(i);
      }
      const asNum = Number(acc);
      return Number.isFinite(asNum) ? { status: "OK", value: asNum } : { status: "ERROR", errorCode: "#NUM!" };
    }
    // ── v2.2.0: Fixed-Income Bond / Coupon Math, Business-Day Calendar & Financial Model Text Functions (142 total!) ──
    case "ACCRINTM":
    case "ACCRINTM_ADD":
    case "LEGACY.ACCRINTM": {
      if (args.length < 3 || args.length > 5) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.ACCRINTM" && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg" || args[2]!.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const iRes = evaluateAst(args[0]!, ctx);
      if (iRes.status !== "OK") return iRes;
      const sRes = evaluateAst(args[1]!, ctx);
      if (sRes.status !== "OK") return sRes;
      const rRes = evaluateAst(args[2]!, ctx);
      if (rRes.status !== "OK") return rRes;
      const parRes = args[3] && args[3].kind !== "empty_arg" ? evaluateAst(args[3], ctx) : { status: "OK" as const, value: 1000 };
      if (parRes.status !== "OK") return parRes;
      const bRes = args[4] && args[4].kind !== "empty_arg" ? evaluateAst(args[4], ctx) : { status: "OK" as const, value: 0 };
      if (bRes.status !== "OK") return bRes;
      if (
        typeof iRes.value === "boolean" ||
        typeof sRes.value === "boolean" ||
        iRes.value === "" ||
        sRes.value === "" ||
        (fn === "LEGACY.ACCRINTM" &&
          (typeof rRes.value === "boolean" || typeof parRes.value === "boolean" || typeof bRes.value === "boolean"))
      ) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const rawIssue = parseExcelDateArg(iRes.value);
      const rawSet = parseExcelDateArg(sRes.value);
      const rate = toArithNum(rRes.value);
      const par = toArithNum(parRes.value);
      const rawBasis = toArithNum(bRes.value);
      if ([rawIssue, rawSet, rate, par, rawBasis].some((x) => Number.isNaN(x))) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (rawIssue < 0 || rawSet < 0 || rawIssue >= 2958466 || rawSet >= 2958466) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const issue = Math.trunc(rawIssue);
      const settlement = Math.trunc(rawSet);
      const basis = Math.trunc(rawBasis);
      if (issue >= settlement || rate <= 0 || par <= 0 || basis < 0 || basis > 4) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const yf = computeExcelYearFrac(issue, settlement, basis);
      if (yf === null || !Number.isFinite(yf)) return { status: "ERROR", errorCode: "#NUM!" };
      const out = par * rate * yf;
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "COUPNUM":
    case "COUPNUM_ADD":
    case "LEGACY.COUPNUM":
    case "COUPDAYS":
    case "COUPDAYS_ADD":
    case "LEGACY.COUPDAYS":
    case "COUPDAYBS":
    case "COUPDAYBS_ADD":
    case "LEGACY.COUPDAYBS":
    case "COUPDAYSNC":
    case "COUPDAYSNC_ADD":
    case "LEGACY.COUPDAYSNC":
    case "COUPPCD":
    case "COUPPCD_ADD":
    case "LEGACY.COUPPCD":
    case "COUPNCD":
    case "COUPNCD_ADD":
    case "LEGACY.COUPNCD": {
      if (args.length < 3 || args.length > 4) return { status: "ERROR", errorCode: "#VALUE!" };
      if (args.slice(0, 3).some((a) => a.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const sRes = evaluateAst(args[0]!, ctx);
      if (sRes.status !== "OK") return sRes;
      const mRes = evaluateAst(args[1]!, ctx);
      if (mRes.status !== "OK") return mRes;
      const fRes = evaluateAst(args[2]!, ctx);
      if (fRes.status !== "OK") return fRes;
      const bRes = args[3] && args[3].kind !== "empty_arg" ? evaluateAst(args[3], ctx) : { status: "OK" as const, value: 0 };
      if (bRes.status !== "OK") return bRes;
      if (
        typeof sRes.value === "boolean" ||
        typeof mRes.value === "boolean" ||
        typeof fRes.value === "boolean" ||
        typeof bRes.value === "boolean" ||
        sRes.value === "" ||
        mRes.value === ""
      ) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const rawSet = parseExcelDateArg(sRes.value);
      const rawMat = parseExcelDateArg(mRes.value);
      const rawFreq = toArithNum(fRes.value);
      const rawBasis = toArithNum(bRes.value);
      if ([rawSet, rawMat, rawFreq, rawBasis].some((x) => Number.isNaN(x))) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const sched = computeBondCouponSchedule(rawSet, rawMat, rawFreq, rawBasis);
      if (!sched) return { status: "ERROR", errorCode: "#NUM!" };
      if (fn === "COUPNUM" || fn === "COUPNUM_ADD" || fn === "LEGACY.COUPNUM") return { status: "OK", value: sched.coupNum };
      if (fn === "COUPDAYS" || fn === "COUPDAYS_ADD" || fn === "LEGACY.COUPDAYS") return { status: "OK", value: sched.coupDays };
      if (fn === "COUPDAYBS" || fn === "COUPDAYBS_ADD" || fn === "LEGACY.COUPDAYBS") return { status: "OK", value: sched.coupDayBs };
      if (fn === "COUPDAYSNC" || fn === "COUPDAYSNC_ADD" || fn === "LEGACY.COUPDAYSNC") return { status: "OK", value: sched.coupDaysNc };
      if (fn === "COUPPCD" || fn === "COUPPCD_ADD" || fn === "LEGACY.COUPPCD") {
        if (sched.pcd < 0) return { status: "ERROR", errorCode: "#NUM!" };
        return { status: "OK", value: sched.pcd };
      }
      return { status: "OK", value: sched.ncd };
    }
    case "YIELD":
    case "YIELD_ADD":
    case "LEGACY.YIELD": {
      if (args.length < 6 || args.length > 7) return { status: "ERROR", errorCode: "#VALUE!" };
      if (args.slice(0, 6).some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const evals = args.map((a) => (a.kind === "empty_arg" ? { status: "OK" as const, value: null } : evaluateAst(a, ctx)));
      for (const r of evals) if (r.status !== "OK") return r;
      const [sV, mV, rV, pV, redV, fV, bV] = evals.map((r) => (r.status === "OK" ? r.value : null));
      if (
        [sV, mV, rV, pV, redV, fV, bV].some((x) => typeof x === "boolean") ||
        sV === "" ||
        mV === ""
      ) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const rawSet = parseExcelDateArg(sV ?? undefined);
      const rawMat = parseExcelDateArg(mV ?? undefined);
      const rate = toArithNum(rV ?? undefined);
      const pr = toArithNum(pV ?? undefined);
      const redemption = toArithNum(redV ?? undefined);
      const rawFreq = toArithNum(fV ?? undefined);
      const rawBasis = bV === null || bV === undefined ? 0 : toArithNum(bV);
      if ([rawSet, rawMat, rate, pr, redemption, rawFreq, rawBasis].some((x) => Number.isNaN(x))) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (rate < 0 || pr <= 0 || redemption <= 0) return { status: "ERROR", errorCode: "#NUM!" };
      const sched = computeBondCouponSchedule(rawSet, rawMat, rawFreq, rawBasis);
      if (!sched) return { status: "ERROR", errorCode: "#NUM!" };
      const ySolved = solveBondYieldFromSchedule(sched, rate, pr, redemption);
      if (ySolved === null || !Number.isFinite(ySolved)) return { status: "ERROR", errorCode: "#NUM!" };
      return { status: "OK", value: ySolved };
    }
    case "YIELDDISC":
    case "YIELDDISC_ADD":
    case "LEGACY.YIELDDISC": {
      if (args.length < 4 || args.length > 5) return { status: "ERROR", errorCode: "#VALUE!" };
      if (args.slice(0, 4).some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const evals = args.map((a) => (a.kind === "empty_arg" ? { status: "OK" as const, value: null } : evaluateAst(a, ctx)));
      for (const r of evals) if (r.status !== "OK") return r;
      const [sV, mV, pV, redV, bV] = evals.map((r) => (r.status === "OK" ? r.value : null));
      if (
        [sV, mV, pV, redV, bV].some((x) => typeof x === "boolean") ||
        sV === "" ||
        mV === ""
      ) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const rawSet = parseExcelDateArg(sV ?? undefined);
      const rawMat = parseExcelDateArg(mV ?? undefined);
      const pr = toArithNum(pV ?? undefined);
      const redemption = toArithNum(redV ?? undefined);
      const rawBasis = bV === null || bV === undefined ? 0 : toArithNum(bV);
      if ([rawSet, rawMat, pr, redemption, rawBasis].some((x) => Number.isNaN(x))) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (rawSet < 0 || rawMat < 0 || rawSet >= 2958466 || rawMat >= 2958466) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const sInt = Math.trunc(rawSet);
      const mInt = Math.trunc(rawMat);
      const basis = Math.trunc(rawBasis);
      if (sInt >= mInt || pr <= 0 || redemption <= 0 || basis < 0 || basis > 4) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const yf = computeExcelYearFrac(sInt, mInt, basis);
      if (yf === null || yf <= 0) return { status: "ERROR", errorCode: "#NUM!" };
      const out = ((redemption - pr) / pr) / yf;
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "PRICE":
    case "PRICE_ADD":
    case "LEGACY.PRICE": {
      if (args.length < 6 || args.length > 7) return { status: "ERROR", errorCode: "#VALUE!" };
      if (args.slice(0, 6).some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const evals = args.map((a) => (a.kind === "empty_arg" ? { status: "OK" as const, value: null } : evaluateAst(a, ctx)));
      for (const r of evals) if (r.status !== "OK") return r;
      const [sV, mV, rV, yV, redV, fV, bV] = evals.map((r) => (r.status === "OK" ? r.value : null));
      if (
        [sV, mV, rV, yV, redV, fV, bV].some((x) => typeof x === "boolean") ||
        sV === "" ||
        mV === ""
      ) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const rawSet = parseExcelDateArg(sV ?? undefined);
      const rawMat = parseExcelDateArg(mV ?? undefined);
      const rate = toArithNum(rV ?? undefined);
      const yld = toArithNum(yV ?? undefined);
      const redemption = toArithNum(redV ?? undefined);
      const rawFreq = toArithNum(fV ?? undefined);
      const rawBasis = bV === null || bV === undefined ? 0 : toArithNum(bV);
      if ([rawSet, rawMat, rate, yld, redemption, rawFreq, rawBasis].some((x) => Number.isNaN(x))) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (rate < 0 || yld < 0 || redemption <= 0) return { status: "ERROR", errorCode: "#NUM!" };
      const sched = computeBondCouponSchedule(rawSet, rawMat, rawFreq, rawBasis);
      if (!sched) return { status: "ERROR", errorCode: "#NUM!" };
      const { coupNum: N, coupDays: E, coupDayBs: A, coupDaysNc: DSC, freq } = sched;
      const c = (100 * rate) / freq;
      const d = DSC / E;
      const x = yld / freq;
      let price: number;
      if (N === 1) {
        const denom = 1 + x * d;
        if (denom <= 0) return { status: "ERROR", errorCode: "#NUM!" };
        price = (redemption + c) / denom - c * (A / E);
      } else if (x === 0 || N * x < 1e-15) {
        // RT12-01: Exact zero/sub-epsilon yield limit prevents 0/0 catastrophic cancellation!
        price = redemption + N * c - c * (A / E);
      } else {
        const lnG = Math.log1p(x);
        let pvCoupons = 0;
        if (N <= 5000) {
          for (let k = 1; k <= N; k++) {
            pvCoupons += c * Math.exp(-(k - 1 + d) * lnG);
          }
        } else {
          // RT12-01: Stable log1p/expm1 closed form has full 15-digit precision for all tiny x > 0!
          pvCoupons = (c * Math.exp((1 - d) * lnG) * -Math.expm1(-N * lnG)) / x;
        }
        const pvRedemption = redemption * Math.exp(-(N - 1 + d) * lnG);
        price = pvRedemption + pvCoupons - c * (A / E);
      }
      return Number.isFinite(price) ? { status: "OK", value: price } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "DURATION":
    case "DURATION_ADD":
    case "LEGACY.DURATION":
    case "MDURATION":
    case "MDURATION_ADD":
    case "LEGACY.MDURATION": {
      if (args.length < 5 || args.length > 6) return { status: "ERROR", errorCode: "#VALUE!" };
      if (args.slice(0, 5).some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const evals = args.map((a) => (a.kind === "empty_arg" ? { status: "OK" as const, value: null } : evaluateAst(a, ctx)));
      for (const r of evals) if (r.status !== "OK") return r;
      const [sV, mV, cV, yV, fV, bV] = evals.map((r) => (r.status === "OK" ? r.value : null));
      if (
        [sV, mV, cV, yV, fV, bV].some((x) => typeof x === "boolean") ||
        sV === "" ||
        mV === ""
      ) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const rawSet = parseExcelDateArg(sV ?? undefined);
      const rawMat = parseExcelDateArg(mV ?? undefined);
      const coupon = toArithNum(cV ?? undefined);
      const yld = toArithNum(yV ?? undefined);
      const rawFreq = toArithNum(fV ?? undefined);
      const rawBasis = bV === null || bV === undefined ? 0 : toArithNum(bV);
      if ([rawSet, rawMat, coupon, yld, rawFreq, rawBasis].some((x) => Number.isNaN(x))) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (coupon < 0 || yld < 0) return { status: "ERROR", errorCode: "#NUM!" };
      const sched = computeBondCouponSchedule(rawSet, rawMat, rawFreq, rawBasis);
      if (!sched) return { status: "ERROR", errorCode: "#NUM!" };
      const { coupNum: N, coupDays: E, coupDaysNc: DSC, freq } = sched;
      const d = DSC / E;
      const c = (100 * coupon) / freq;
      const x = yld / freq;
      let weighted = 0;
      let pv = 0;
      if (x === 0 || N * x < 1e-14) {
        // RT12-01: Exact zero/sub-epsilon yield limit
        pv = N * c + 100;
        weighted = (c * (N * ((N - 1) / 2) + N * d) + 100 * (N - 1 + d)) / freq;
      } else if (N <= 5000) {
        const lnG = Math.log1p(x);
        for (let k = 1; k <= N; k++) {
          const t = k - 1 + d;
          const df = Math.exp(-t * lnG);
          const cf = k === N ? c + 100 : c;
          pv += cf * df;
          weighted += (t / freq) * cf * df;
        }
      } else {
        const u = Math.log1p(x);
        const rd = Math.exp(-d * u);
        const rRed = Math.exp(-(N - 1 + d) * u);
        let S0: number;
        let S1: number;
        if (N * u < 1e-2) {
          // RT12-01: 4-term Faulhaber Taylor expansion avoids (1-r)^2 cancellation for huge N & tiny yield!
          const p0 = N;
          const p1 = (N * (N - 1)) / 2;
          const p2 = (N * (N - 1) * (2 * N - 1)) / 6;
          const p3 = p1 * p1;
          const p4 = (N * (N - 1) * (2 * N - 1) * (3 * N * N - 3 * N - 1)) / 30;
          S0 = p0 - u * p1 + ((u * u) / 2) * p2 - ((u * u * u) / 6) * p3 + ((u * u * u * u) / 24) * p4;
          S1 = p1 - u * p2 + ((u * u) / 2) * p3 - ((u * u * u) / 6) * p4;
        } else {
          const q = -Math.expm1(-u);
          S0 = -Math.expm1(-N * u) / q;
          S1 = (Math.exp(-u) * -Math.expm1(-(N - 1) * u) - (N - 1) * Math.exp(-N * u) * q) / (q * q);
        }
        const pvC = c * rd * S0;
        const pvR = 100 * rRed;
        pv = pvC + pvR;
        weighted = (c * rd * (S1 + d * S0) + 100 * (N - 1 + d) * rRed) / freq;
      }
      if (pv <= 0 || !Number.isFinite(pv) || !Number.isFinite(weighted)) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const macDur = weighted / pv;
      const out = fn === "MDURATION" || fn === "MDURATION_ADD" || fn === "LEGACY.MDURATION" ? macDur / (1 + yld / freq) : macDur;
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "WORKDAY":
    case "WORKDAY_ADD":
    case "LEGACY.WORKDAY": {
      if (args.length < 2 || args.length > 3) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.WORKDAY" && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const sRes = evaluateAst(args[0]!, ctx);
      if (sRes.status !== "OK") return sRes;
      const dRes = evaluateAst(args[1]!, ctx);
      if (dRes.status !== "OK") return dRes;
      if (
        typeof sRes.value === "boolean" ||
        sRes.value === "" ||
        (fn === "LEGACY.WORKDAY" && typeof dRes.value === "boolean")
      ) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const rawStart = parseExcelDateArg(sRes.value);
      const rawDays = toArithNum(dRes.value);
      if (Number.isNaN(rawStart) || Number.isNaN(rawDays)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (rawStart < 0 || rawStart >= 2958466) return { status: "ERROR", errorCode: "#NUM!" };
      const startInt = Math.trunc(rawStart);
      const daysInt = Math.trunc(rawDays);
      if (Math.abs(daysInt) > 2_500_000) return { status: "ERROR", errorCode: "#NUM!" };

      const holidays = new Set<number>();
      const parseHolidayVal = (hv: EvalScalar | undefined): number | "#VALUE!" | "#NUM!" | null => {
        if (hv === null || hv === undefined) return null;
        if (typeof hv === "boolean" || hv === "") return "#VALUE!";
        const hs = parseExcelDateArg(hv);
        if (Number.isNaN(hs)) return "#VALUE!";
        if (hs < 0 || hs >= 2958466) return "#NUM!";
        return Math.trunc(hs);
      };
      if (args[2] && args[2].kind !== "empty_arg") {
        const hArg = args[2];
        if (hArg.kind === "range" || hArg.kind === "ref") {
          const hCells = collectRangeCells(hArg, ctx);
          if (hCells.status !== "OK") return hCells;
          for (const hv of hCells.values) {
            const p = parseHolidayVal(hv);
            if (p === null) continue;
            if (typeof p === "string") return { status: "ERROR", errorCode: p };
            holidays.add(p);
          }
        } else {
          const hvRes = evaluateAst(hArg, ctx);
          if (hvRes.status !== "OK") return hvRes;
          if (hvRes.matrix) {
            // RT39-12 & RT66-04: Handle dynamic holiday matrices from OFFSET/INDEX/FILTER/IF/VSTACK with exact string-key error propagation!
            for (let ri = 0; ri < hvRes.matrix.length; ri++) {
              const rowArr = hvRes.matrix[ri]!;
              for (let ci = 0; ci < rowArr.length; ci++) {
                const err = hvRes.matrixErrors?.[`${ri},${ci}`];
                if (err) return { status: "ERROR", errorCode: err };
                const p = parseHolidayVal(rowArr[ci]);
                if (p === null) continue;
                if (typeof p === "string") return { status: "ERROR", errorCode: p };
                holidays.add(p);
              }
            }
          } else {
            const p = parseHolidayVal(hvRes.value);
            if (typeof p === "string") return { status: "ERROR", errorCode: p };
            if (p !== null) holidays.add(p);
          }
        }
      }
      if (daysInt === 0) return { status: "OK", value: startInt };

      const step = daysInt > 0 ? 1 : -1;
      const isWeekend = (s: number) => {
        const dow = ((s + 6) % 7 + 7) % 7; // 0=Sun, 6=Sat
        return dow === 0 || dow === 6;
      };
      const advanceNoHolidays = (from: number, count: number): number => {
        let cur = from;
        let rem = count;
        // Align to Monday (if forward) or Friday (if backward) in at most 6 steps
        while (rem > 0) {
          const dow = ((cur + 6) % 7 + 7) % 7;
          if ((step > 0 && dow === 1) || (step < 0 && dow === 5)) break;
          cur += step;
          if (!isWeekend(cur)) rem--;
        }
        if (rem >= 5) {
          const weeks = Math.floor(rem / 5);
          cur += step * weeks * 7;
          rem -= weeks * 5;
        }
        while (rem > 0) {
          cur += step;
          if (!isWeekend(cur)) rem--;
        }
        return cur;
      };

      const activeHolidays = [...holidays]
        .filter((h) => !isWeekend(h) && (step > 0 ? h > startInt : h < startInt))
        .sort((a, b) => (step > 0 ? a - b : b - a));
      let cur = startInt;
      let rem = Math.abs(daysInt);
      let hIdx = 0;
      while (rem > 0) {
        const next = advanceNoHolidays(cur, rem);
        if (next < 0 || next >= 2958466) return { status: "ERROR", errorCode: "#NUM!" };
        let crossed = 0;
        while (hIdx < activeHolidays.length) {
          const h = activeHolidays[hIdx]!;
          if (step > 0 ? h <= next : h >= next) {
            crossed++;
            hIdx++;
          } else {
            break;
          }
        }
        cur = next;
        rem = crossed;
      }
      if (cur < 0 || cur >= 2958466) return { status: "ERROR", errorCode: "#NUM!" };
      return { status: "OK", value: cur };
    }
    case "LEFT":
    case "LEGACY.LEFT":
    case "RIGHT":
    case "LEGACY.RIGHT": {
      if (args.length < 1 || args.length > 2) return { status: "ERROR", errorCode: "#VALUE!" };
      const isLegLR = fn.startsWith("LEGACY.");
      if (isLegLR && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const tRes = evaluateAst(args[0]!, ctx);
      if (tRes.status !== "OK") return tRes;
      const str = toExcelText(tRes.value);
      let n = 1;
      // RT12-08: Explicit omitted 2nd argument (`LEFT("Sales",)`) evaluates as 0 -> "" in Excel!
      if (args[1]) {
        if (args[1].kind === "empty_arg") {
          // RT74-12: Uniform strict empty_arg -> #VALUE! across all v8.4.0 LEGACY.* text handlers!
          if (isLegLR) return { status: "ERROR", errorCode: "#VALUE!" };
          n = 0;
        } else {
          const nRes = evaluateAst(args[1], ctx);
          if (nRes.status !== "OK") return nRes;
          if (isLegLR && typeof nRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
          const rawN = toArithNum(nRes.value);
          if (Number.isNaN(rawN) || rawN < 0) return { status: "ERROR", errorCode: "#VALUE!" };
          n = Math.trunc(rawN);
        }
      }
      if (n === 0) return { status: "OK", value: "" };
      return { status: "OK", value: fn === "LEFT" || fn === "LEGACY.LEFT" ? str.slice(0, n) : str.slice(Math.max(0, str.length - n)) };
    }
    case "MID":
    case "LEGACY.MID": {
      if (args.length !== 3) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.MID" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const tRes = evaluateAst(args[0]!, ctx);
      if (tRes.status !== "OK") return tRes;
      const sRes = evaluateAst(args[1]!, ctx);
      if (sRes.status !== "OK") return sRes;
      const lRes = evaluateAst(args[2]!, ctx);
      if (lRes.status !== "OK") return lRes;
      if (fn === "LEGACY.MID" && (typeof sRes.value === "boolean" || typeof lRes.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const rawStart = toArithNum(sRes.value);
      const rawLen = toArithNum(lRes.value);
      if (Number.isNaN(rawStart) || Number.isNaN(rawLen)) return { status: "ERROR", errorCode: "#VALUE!" };
      const start = Math.trunc(rawStart);
      const len = Math.trunc(rawLen);
      if (start < 1 || len < 0) return { status: "ERROR", errorCode: "#VALUE!" };
      const str = toExcelText(tRes.value);
      return { status: "OK", value: str.slice(start - 1, start - 1 + len) };
    }
    case "LEN":
    case "LEGACY.LEN": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.LEN" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const tRes = evaluateAst(args[0]!, ctx);
      if (tRes.status !== "OK") return tRes;
      return { status: "OK", value: toExcelText(tRes.value).length };
    }
    case "TRIM":
    case "LEGACY.TRIM": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.TRIM" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const tRes = evaluateAst(args[0]!, ctx);
      if (tRes.status !== "OK") return tRes;
      // Excel TRIM strips leading/trailing ASCII space (0x20) & collapses internal ASCII space runs to 1 space
      const str = toExcelText(tRes.value).replace(/^ +| +$/g, "").replace(/ {2,}/g, " ");
      return { status: "OK", value: str };
    }
    case "UPPER":
    case "LEGACY.UPPER":
    case "LOWER":
    case "LEGACY.LOWER": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn.startsWith("LEGACY.") && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const tRes = evaluateAst(args[0]!, ctx);
      if (tRes.status !== "OK") return tRes;
      const str = toExcelText(tRes.value);
      return { status: "OK", value: fn === "UPPER" || fn === "LEGACY.UPPER" ? str.toUpperCase() : str.toLowerCase() };
    }
    case "CONCAT":
    case "LEGACY.CONCAT": {
      if (args.length < 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.CONCAT" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      let out = "";
      for (const arg of args) {
        if (arg.kind === "empty_arg") continue;
        // RT84-03: Flatten ranges, array literals & matrix-returning functions (HSTACK/VSTACK/FILTER/TEXTSPLIT) + propagate matrixErrors!
        const cells = collectRangeCells(arg, ctx);
        if (cells.status !== "OK") {
          return {
            status: cells.status,
            ...(cells.errorCode ? { errorCode: cells.errorCode } : {}),
            ...(cells.reason ? { reason: cells.reason } : {}),
          };
        }
        for (const v of cells.values) {
          out += toExcelText(v);
          if (out.length > 32767) return { status: "ERROR", errorCode: "#VALUE!" };
        }
      }
      return { status: "OK", value: out };
    }
    // ── v2.3.0: Financial Model Date Interval & Text Parsing Functions (158 total!) ──
    case "DATEDIF":
    case "LEGACY.DATEDIF": {
      if (args.length !== 3) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.DATEDIF" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const sRes = evaluateAst(args[0]!, ctx);
      if (sRes.status !== "OK") return sRes;
      const eRes = evaluateAst(args[1]!, ctx);
      if (eRes.status !== "OK") return eRes;
      const uRes = evaluateAst(args[2]!, ctx);
      if (uRes.status !== "OK") return uRes;
      if (typeof sRes.value === "boolean" || typeof eRes.value === "boolean" || (fn === "LEGACY.DATEDIF" && typeof uRes.value === "boolean") || sRes.value === "" || eRes.value === "") {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const rawStart = parseExcelDateArg(sRes.value);
      const rawEnd = parseExcelDateArg(eRes.value);
      if (Number.isNaN(rawStart) || Number.isNaN(rawEnd)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (rawStart < 0 || rawEnd < 0 || rawStart >= 2958466 || rawEnd >= 2958466) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const sInt = Math.trunc(rawStart);
      const eInt = Math.trunc(rawEnd);
      if (sInt > eInt) return { status: "ERROR", errorCode: "#NUM!" };
      // RT13-16: Excel/Calc reject padded unit strings like `" M "` with `#NUM!`!
      const unit = toExcelText(uRes.value).toUpperCase();
      if (unit === "D") return { status: "OK", value: eInt - sInt };
      const d1 = excelSerialToYmd(sInt);
      const d2 = excelSerialToYmd(eInt);
      if (!d1 || !d2) return { status: "ERROR", errorCode: "#NUM!" };
      if (unit === "Y") {
        const y = d2.y - d1.y - (d2.m < d1.m || (d2.m === d1.m && d2.d < d1.d) ? 1 : 0);
        return { status: "OK", value: y };
      }
      if (unit === "M") {
        const m = (d2.y - d1.y) * 12 + (d2.m - d1.m) - (d2.d < d1.d ? 1 : 0);
        return { status: "OK", value: m };
      }
      if (unit === "YM") {
        const ym = (((d2.m - d1.m - (d2.d < d1.d ? 1 : 0)) % 12) + 12) % 12;
        return { status: "OK", value: ym };
      }
      if (unit === "YD") {
        const afterAnniv = d2.m > d1.m || (d2.m === d1.m && d2.d >= d1.d);
        const annivY = afterAnniv ? d2.y : d2.y - 1;
        const annivD = Math.min(d1.d, daysInMonthExcel(annivY, d1.m));
        const annivSer = ymdToExcelSerial(annivY, d1.m, annivD);
        if (annivSer === null) return { status: "ERROR", errorCode: "#NUM!" };
        return { status: "OK", value: eInt - annivSer };
      }
      if (unit === "MD") {
        if (d2.d >= d1.d) return { status: "OK", value: d2.d - d1.d };
        const prevM = d2.m === 1 ? 12 : d2.m - 1;
        const prevY = d2.m === 1 ? d2.y - 1 : d2.y;
        const prevDim = daysInMonthExcel(prevY, prevM);
        const clampedStartD = Math.min(d1.d, prevDim);
        return { status: "OK", value: prevDim - clampedStartD + d2.d };
      }
      return { status: "ERROR", errorCode: "#NUM!" };
    }
    case "FIND":
    case "LEGACY.FIND":
    case "SEARCH":
    case "LEGACY.SEARCH": {
      if (args.length < 2 || args.length > 3) return { status: "ERROR", errorCode: "#VALUE!" };
      const isLegFS = fn.startsWith("LEGACY.");
      if (isLegFS && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const fRes = evaluateAst(args[0]!, ctx);
      if (fRes.status !== "OK") return fRes;
      const wRes = evaluateAst(args[1]!, ctx);
      if (wRes.status !== "OK") return wRes;
      let start = 1;
      if (args[2]) {
        if (args[2].kind === "empty_arg") {
          if (isLegFS) return { status: "ERROR", errorCode: "#VALUE!" };
        } else {
          const stRes = evaluateAst(args[2], ctx);
          if (stRes.status !== "OK") return stRes;
          if (isLegFS && typeof stRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
          const rawSt = toArithNum(stRes.value);
          if (Number.isNaN(rawSt)) return { status: "ERROR", errorCode: "#VALUE!" };
          start = Math.trunc(rawSt);
        }
      }
      const findStr = toExcelText(fRes.value);
      const withinStr = toExcelText(wRes.value);
      // RT13-12: Allow start === withinStr.length + 1 ONLY when findStr is empty (Excel/Calc spec!)
      if (start < 1 || (findStr.length === 0 ? start > withinStr.length + 1 : start > withinStr.length)) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (findStr.length === 0) return { status: "OK", value: start };
      if (fn === "FIND" || fn === "LEGACY.FIND") {
        const idx = withinStr.indexOf(findStr, start - 1);
        return idx === -1 ? { status: "ERROR", errorCode: "#VALUE!" } : { status: "OK", value: idx + 1 };
      }
      // SEARCH: case-insensitive with Excel wildcards `*`, `?`, `~*`, `~?`, `~~`
      const idx = excelWildcardSearch(findStr, withinStr, start - 1);
      return idx === -1 ? { status: "ERROR", errorCode: "#VALUE!" } : { status: "OK", value: idx + 1 };
    }
    case "SUBSTITUTE":
    case "LEGACY.SUBSTITUTE": {
      if (args.length < 3 || args.length > 4) return { status: "ERROR", errorCode: "#VALUE!" };
      const isLegSub = fn === "LEGACY.SUBSTITUTE";
      if (isLegSub && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg" || args[2]!.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const tRes = evaluateAst(args[0]!, ctx);
      if (tRes.status !== "OK") return tRes;
      const oRes = evaluateAst(args[1]!, ctx);
      if (oRes.status !== "OK") return oRes;
      const nRes = evaluateAst(args[2]!, ctx);
      if (nRes.status !== "OK") return nRes;
      const text = toExcelText(tRes.value);
      const oldTxt = toExcelText(oRes.value);
      const newTxt = toExcelText(nRes.value);
      if (oldTxt.length === 0) return { status: "OK", value: text };
      // RT13-15: Explicit empty 4th argument (`SUBSTITUTE("aa","a","b",)`) coerces to 0 -> `#VALUE!`!
      if (args[3]) {
        if (args[3].kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
        const iRes = evaluateAst(args[3], ctx);
        if (iRes.status !== "OK") return iRes;
        if (isLegSub && typeof iRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        const rawInst = toArithNum(iRes.value);
        if (Number.isNaN(rawInst) || rawInst < 1) return { status: "ERROR", errorCode: "#VALUE!" };
        const inst = Math.trunc(rawInst);
        let pos = 0;
        let found = 0;
        while (pos <= text.length) {
          const idx = text.indexOf(oldTxt, pos);
          if (idx === -1) return { status: "OK", value: text };
          found++;
          if (found === inst) {
            const out = text.slice(0, idx) + newTxt + text.slice(idx + oldTxt.length);
            return out.length > 32767 ? { status: "ERROR", errorCode: "#VALUE!" } : { status: "OK", value: out };
          }
          pos = idx + oldTxt.length;
        }
        return { status: "OK", value: text };
      }
      const parts = text.split(oldTxt);
      const totalLen = text.length + (parts.length - 1) * (newTxt.length - oldTxt.length);
      if (totalLen > 32767) return { status: "ERROR", errorCode: "#VALUE!" };
      return { status: "OK", value: parts.join(newTxt) };
    }
    case "REPLACE":
    case "LEGACY.REPLACE": {
      if (args.length !== 4) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.REPLACE" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const oRes = evaluateAst(args[0]!, ctx);
      if (oRes.status !== "OK") return oRes;
      const sRes = evaluateAst(args[1]!, ctx);
      if (sRes.status !== "OK") return sRes;
      const cRes = evaluateAst(args[2]!, ctx);
      if (cRes.status !== "OK") return cRes;
      const nRes = evaluateAst(args[3]!, ctx);
      if (nRes.status !== "OK") return nRes;
      if (fn === "LEGACY.REPLACE" && (typeof sRes.value === "boolean" || typeof cRes.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const rawStart = toArithNum(sRes.value);
      const rawCount = toArithNum(cRes.value);
      if (Number.isNaN(rawStart) || Number.isNaN(rawCount)) return { status: "ERROR", errorCode: "#VALUE!" };
      const start = Math.trunc(rawStart);
      const count = Math.trunc(rawCount);
      if (start < 1 || count < 0) return { status: "ERROR", errorCode: "#VALUE!" };
      const oldTxt = toExcelText(oRes.value);
      const newTxt = toExcelText(nRes.value);
      const out = oldTxt.slice(0, start - 1) + newTxt + oldTxt.slice(start - 1 + count);
      return out.length > 32767 ? { status: "ERROR", errorCode: "#VALUE!" } : { status: "OK", value: out };
    }
    case "TEXTJOIN":
    case "LEGACY.TEXTJOIN": {
      if (args.length < 3) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.TEXTJOIN" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const dRes = evaluateAst(args[0]!, ctx);
      if (dRes.status !== "OK") return dRes;
      const igRes = evaluateAst(args[1]!, ctx);
      if (igRes.status !== "OK") return igRes;
      const delim = toExcelText(dRes.value);
      let ignoreEmpty: boolean;
      if (typeof igRes.value === "boolean") {
        ignoreEmpty = igRes.value;
      } else if (typeof igRes.value === "number") {
        ignoreEmpty = igRes.value !== 0;
      } else if (igRes.value === null || igRes.value === undefined) {
        ignoreEmpty = false;
      } else {
        const up = String(igRes.value).trim().toUpperCase();
        if (up === "TRUE" || up === "1") ignoreEmpty = true;
        else if (up === "FALSE" || up === "0") ignoreEmpty = false;
        else return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const parts: string[] = [];
      let lenAcc = 0;
      for (let i = 2; i < args.length; i++) {
        const arg = args[i]!;
        if (arg.kind === "empty_arg") {
          if (!ignoreEmpty) {
            // RT13-13: Enforce 32,767-char Excel limit even across repeated empty arguments!
            lenAcc += parts.length > 0 ? delim.length : 0;
            if (lenAcc > 32767) return { status: "ERROR", errorCode: "#VALUE!" };
            parts.push("");
          }
          continue;
        }
        // RT84-03: Flatten ranges, array literals & matrix-returning functions + propagate matrixErrors!
        const cells = collectRangeCells(arg, ctx);
        if (cells.status !== "OK") {
          return {
            status: cells.status,
            ...(cells.errorCode ? { errorCode: cells.errorCode } : {}),
            ...(cells.reason ? { reason: cells.reason } : {}),
          };
        }
        for (const v of cells.values) {
          const s = toExcelText(v);
          if (ignoreEmpty && s.length === 0) continue;
          lenAcc += s.length + (parts.length > 0 ? delim.length : 0);
          if (lenAcc > 32767) return { status: "ERROR", errorCode: "#VALUE!" };
          parts.push(s);
        }
      }
      return { status: "OK", value: parts.join(delim) };
    }
    case "VALUE":
    case "LEGACY.VALUE": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.VALUE" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const r = evaluateAst(args[0]!, ctx);
      if (r.status !== "OK") return r;
      if (typeof r.value === "number") return { status: "OK", value: r.value };
      // RT13-11: Blank cell evaluates to 0 in Excel/Calc `VALUE(A1)`!
      if (r.value === null || r.value === undefined) return { status: "OK", value: 0 };
      if (typeof r.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      let s = String(r.value).trim();
      if (!s) return { status: "ERROR", errorCode: "#VALUE!" };
      // RT13-11: Support ISO date strings (e.g. `VALUE("2025-01-01")` -> 45658)
      if (/^\d{4}-\d{2}-\d{2}$/.test(s)) {
        const serial = parseExcelDateArg(s);
        if (Number.isFinite(serial)) return { status: "OK", value: serial };
      }
      let neg = false;
      if (s.startsWith("(") && s.endsWith(")")) {
        neg = true;
        s = s.slice(1, -1).trim();
        // RT13-11: Reject invalid double-signed `"(-100)"` or `"(-$100)"` with `#VALUE!`!
        if (/^[+-]/.test(s)) return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const isPct = s.endsWith("%");
      if (isPct) s = s.slice(0, -1).trim();
      if (/^[$€£]/.test(s)) {
        s = s.slice(1).trim();
        if (neg && /^[+-]/.test(s)) return { status: "ERROR", errorCode: "#VALUE!" };
      } else if (/^-[$€£]/.test(s)) {
        if (neg) return { status: "ERROR", errorCode: "#VALUE!" };
        neg = true;
        s = s.slice(2).trim();
      } else if (/^\+[$€£]/.test(s)) {
        if (neg) return { status: "ERROR", errorCode: "#VALUE!" };
        s = s.slice(2).trim();
      }
      if (neg && /^[+-]/.test(s)) return { status: "ERROR", errorCode: "#VALUE!" };
      // RT13-11: Allow optional exponent suffix after thousands-grouped comma numbers (`1,250.50e2`)!
      const cleaned = s.replace(/,(?=\d{3}(?:,\d{3})*(?:\.\d+)?(?:[eE][+-]?\d+)?$)/g, "");
      if (!/^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/.test(cleaned)) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      let num = Number(cleaned);
      if (!Number.isFinite(num)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (neg) num = -num;
      if (isPct) num = num / 100;
      return { status: "OK", value: num === 0 ? 0 : num };
    }
    case "REPT":
    case "LEGACY.REPT": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.REPT" && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const tRes = evaluateAst(args[0]!, ctx);
      if (tRes.status !== "OK") return tRes;
      const nRes = evaluateAst(args[1]!, ctx);
      if (nRes.status !== "OK") return nRes;
      if (fn === "LEGACY.REPT" && typeof nRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const rawN = toArithNum(nRes.value);
      // RT13-14: Reject non-finite Infinity so `REPT("", Infinity)` never throws RangeError!
      if (!Number.isFinite(rawN) || rawN < 0) return { status: "ERROR", errorCode: "#VALUE!" };
      const n = Math.trunc(rawN);
      const txt = toExcelText(tRes.value);
      if (txt.length * n > 32767) return { status: "ERROR", errorCode: "#VALUE!" };
      return { status: "OK", value: txt.repeat(n) };
    }
    case "EXACT":
    case "LEGACY.EXACT": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.EXACT" && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const aRes = evaluateAst(args[0]!, ctx);
      if (aRes.status !== "OK") return aRes;
      const bRes = evaluateAst(args[1]!, ctx);
      if (bRes.status !== "OK") return bRes;
      return { status: "OK", value: toExcelText(aRes.value) === toExcelText(bRes.value) };
    }
    case "PROPER":
    case "LEGACY.PROPER": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.PROPER" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const tRes = evaluateAst(args[0]!, ctx);
      if (tRes.status !== "OK") return tRes;
      // RT13-17: Use Unicode `\p{L}` letter classes so `"société générale"` -> `"Société Générale"`!
      const s = toExcelText(tRes.value)
        .toLowerCase()
        .replace(/(^|[^\p{L}])(\p{L})/gu, (_m, sep: string, ch: string) => `${sep}${ch.toUpperCase()}`);
      return { status: "OK", value: s };
    }
    // ── v2.4.0: Quant/Risk Distributions (NORM*, LOGNORM*, STANDARDIZE), VDB, PRICEMAT, YIELDMAT, Matrix Sums, Fisher, PERMUT, QUOTIENT, GCD, LCM (176 total!) ──
    case "NORMSDIST":
    case "LEGACY.NORMSDIST":
    case "NORM.S.DIST":
    case "LEGACY.NORM.S.DIST":
    case "NORM.S.DIST.LT": {
      if ((fn === "NORMSDIST" || fn === "LEGACY.NORMSDIST" || fn === "NORM.S.DIST.LT") && args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if ((fn === "NORM.S.DIST" || fn === "LEGACY.NORM.S.DIST") && args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if ((fn === "NORM.S.DIST.LT" || fn === "LEGACY.NORM.S.DIST") && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const zRes = evaluateAst(args[0]!, ctx);
      if (zRes.status !== "OK") return zRes;
      if ((fn === "NORM.S.DIST.LT" || fn === "LEGACY.NORM.S.DIST") && typeof zRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const z = toArithNum(zRes.value);
      if (Number.isNaN(z)) return { status: "ERROR", errorCode: "#VALUE!" };
      if ((fn === "NORM.S.DIST.LT" || fn === "LEGACY.NORM.S.DIST") && !Number.isFinite(z)) return { status: "ERROR", errorCode: "#NUM!" };
      let cumulative = true;
      if (fn === "NORM.S.DIST" || fn === "LEGACY.NORM.S.DIST") {
        const cRes = evaluateAst(args[1]!, ctx);
        if (cRes.status !== "OK") return cRes;
        const cb = toExcelBoolFlag(cRes.value);
        if (cb === null) return { status: "ERROR", errorCode: "#VALUE!" };
        cumulative = cb;
      }
      const out = cumulative ? normalCdf(z) : normalPdf(z);
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "NORMDIST":
    case "LEGACY.NORMDIST":
    case "NORM.DIST":
    case "LEGACY.NORM.DIST":
    case "NORM.DIST.LT": {
      const isLt = fn === "NORM.DIST.LT";
      if (args.length !== (isLt ? 3 : 4)) return { status: "ERROR", errorCode: "#VALUE!" };
      if ((isLt || fn === "LEGACY.NORM.DIST") && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const evals = args.map((a) => evaluateAst(a, ctx));
      for (const r of evals) if (r.status !== "OK") return r;
      if (typeof evals[0]!.value === "boolean" || typeof evals[1]!.value === "boolean" || typeof evals[2]!.value === "boolean") {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const x = toArithNum(evals[0]!.value);
      const mean = toArithNum(evals[1]!.value);
      const sd = toArithNum(evals[2]!.value);
      const cum = isLt ? true : toExcelBoolFlag(evals[3]!.value);
      if (Number.isNaN(x) || Number.isNaN(mean) || Number.isNaN(sd) || cum === null) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (!Number.isFinite(x) || !Number.isFinite(mean) || !Number.isFinite(sd) || sd <= 0) return { status: "ERROR", errorCode: "#NUM!" };
      const z = (x - mean) / sd;
      const out = cum ? normalCdf(z) : normalPdf(z) / sd;
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "NORMSINV":
    case "LEGACY.NORMSINV":
    case "NORM.S.INV": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const pRes = evaluateAst(args[0]!, ctx);
      if (pRes.status !== "OK") return pRes;
      if (typeof pRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const p = toArithNum(pRes.value);
      if (Number.isNaN(p)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (p <= 0 || p >= 1) return { status: "ERROR", errorCode: "#NUM!" };
      const out = normalInvCdf(p);
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "NORMINV":
    case "LEGACY.NORMINV":
    case "NORM.INV":
    case "LEGACY.NORM.INV": {
      if (args.length !== 3) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.NORM.INV" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const evals = args.map((a) => evaluateAst(a, ctx));
      for (const r of evals) if (r.status !== "OK") return r;
      if (evals.some((r) => typeof r.value === "boolean")) return { status: "ERROR", errorCode: "#VALUE!" };
      const p = toArithNum(evals[0]!.value);
      const mean = toArithNum(evals[1]!.value);
      const sd = toArithNum(evals[2]!.value);
      if (Number.isNaN(p) || Number.isNaN(mean) || Number.isNaN(sd)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(p) || !Number.isFinite(mean) || !Number.isFinite(sd) || p <= 0 || p >= 1 || sd <= 0) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const out = mean + sd * normalInvCdf(p);
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "LOGNORMDIST":
    case "LEGACY.LOGNORMDIST":
    case "LOGNORM.DIST":
    case "LEGACY.LOGNORM.DIST":
    case "LOGNORM.DIST.LT": {
      const isLegacyLogNorm = fn === "LOGNORMDIST" || fn === "LEGACY.LOGNORMDIST" || fn === "LOGNORM.DIST.LT";
      if (isLegacyLogNorm && args.length !== 3) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!isLegacyLogNorm && args.length !== 4) return { status: "ERROR", errorCode: "#VALUE!" };
      if ((fn === "LOGNORM.DIST.LT" || fn === "LEGACY.LOGNORM.DIST") && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const evals = args.map((a) => evaluateAst(a, ctx));
      for (const r of evals) if (r.status !== "OK") return r;
      if (typeof evals[0]!.value === "boolean" || typeof evals[1]!.value === "boolean" || typeof evals[2]!.value === "boolean") {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const x = toArithNum(evals[0]!.value);
      const mean = toArithNum(evals[1]!.value);
      const sd = toArithNum(evals[2]!.value);
      const cum = isLegacyLogNorm ? true : toExcelBoolFlag(evals[3]!.value);
      if (Number.isNaN(x) || Number.isNaN(mean) || Number.isNaN(sd) || cum === null) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (!Number.isFinite(x) || !Number.isFinite(mean) || !Number.isFinite(sd) || x <= 0 || sd <= 0) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const z = (Math.log(x) - mean) / sd;
      const out = cum ? normalCdf(z) : normalPdf(z) / (x * sd);
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "LOGINV":
    case "LEGACY.LOGINV":
    case "LOGNORMINV":
    case "LOGNORM.INV":
    case "LEGACY.LOGNORM.INV": {
      // RT34-17 + RT44-12: ODF 1.3 OpenFormula §6.18.43 allows optional/empty mean=0 & sd=1 on LOGINV/LEGACY.LOGINV/LOGNORMINV (1..3 args); LOGNORM.INV requires 3!
      if (fn === "LOGNORM.INV" || fn === "LEGACY.LOGNORM.INV" ? args.length !== 3 : args.length < 1 || args.length > 3) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (fn === "LEGACY.LOGNORM.INV" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const isLogInvOpt = fn !== "LOGNORM.INV" && fn !== "LEGACY.LOGNORM.INV";
      const evals = args.map((a) => (a.kind === "empty_arg" ? { status: "OK" as const, value: null } : evaluateAst(a, ctx)));
      for (const r of evals) if (r.status !== "OK") return r;
      if (evals.some((r) => typeof r.value === "boolean")) return { status: "ERROR", errorCode: "#VALUE!" };
      const p = toArithNum(evals[0]!.value);
      const mean =
        evals.length >= 2 && !(isLogInvOpt && args[1]!.kind === "empty_arg") ? toArithNum(evals[1]!.value) : 0;
      const sd =
        evals.length >= 3 && !(isLogInvOpt && args[2]!.kind === "empty_arg") ? toArithNum(evals[2]!.value) : 1;
      if (Number.isNaN(p) || Number.isNaN(mean) || Number.isNaN(sd)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(p) || !Number.isFinite(mean) || !Number.isFinite(sd) || p <= 0 || p >= 1 || sd <= 0) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const out = Math.exp(mean + sd * normalInvCdf(p));
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "STANDARDIZE":
    case "LEGACY.STANDARDIZE": {
      if (args.length !== 3) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.STANDARDIZE" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const evals = args.map((a) => evaluateAst(a, ctx));
      for (const r of evals) if (r.status !== "OK") return r;
      if (fn === "LEGACY.STANDARDIZE" && evals.some((r) => typeof r.value === "boolean")) return { status: "ERROR", errorCode: "#VALUE!" };
      const x = toArithNum(evals[0]!.value);
      const mean = toArithNum(evals[1]!.value);
      const sd = toArithNum(evals[2]!.value);
      if (Number.isNaN(x) || Number.isNaN(mean) || Number.isNaN(sd)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(x) || !Number.isFinite(mean) || !Number.isFinite(sd) || sd <= 0) return { status: "ERROR", errorCode: "#NUM!" };
      const out = (x - mean) / sd;
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "VDB":
    case "LEGACY.VDB": {
      if (args.length < 5 || args.length > 7) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.VDB" && args.slice(0, 5).some((a) => a.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const evals = args.map((a) => (a.kind === "empty_arg" ? { status: "OK" as const, value: null } : evaluateAst(a, ctx)));
      for (const r of evals) if (r.status !== "OK") return r;
      if (fn === "LEGACY.VDB" && evals.slice(0, 6).some((r) => typeof r.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const cost = toArithNum(evals[0]!.value ?? undefined);
      const salvage = toArithNum(evals[1]!.value ?? undefined);
      const life = toArithNum(evals[2]!.value ?? undefined);
      const startP = toArithNum(evals[3]!.value ?? undefined);
      const endP = toArithNum(evals[4]!.value ?? undefined);
      const factor = evals[5]?.value === null || evals[5]?.value === undefined ? 2 : toArithNum(evals[5]!.value);
      const noSwitchFlag =
        evals[6]?.value === null || evals[6]?.value === undefined ? false : toExcelBoolFlag(evals[6]!.value);
      if (
        [cost, salvage, life, startP, endP, factor].some((v) => Number.isNaN(v)) ||
        noSwitchFlag === null
      ) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (cost < 0 || salvage < 0 || life <= 0 || startP < 0 || endP < 0 || startP > endP || endP > life || factor <= 0) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      if (startP === endP || cost <= salvage) return { status: "OK", value: 0 };
      if (life > 10_000) return { status: "ERROR", errorCode: "#NUM!" };

      // RT14-07: Uncapped annualized depreciation + exact sub-segment proration for fractional life & partial periods!
      const totalPeriods = Math.ceil(endP);
      let book = cost;
      let switchedToSl = false;
      let slAnnual = 0;
      let accDep = 0;
      const rate = Math.min(1, factor / life);
      for (let k = 0; k < totalPeriods; k++) {
        const pLen = Math.min(1, life - k);
        if (pLen <= 0) break;
        const avail = Math.max(0, book - salvage);
        let annualDep: number;
        if (avail <= 0) {
          annualDep = 0;
        } else if (switchedToSl) {
          annualDep = slAnnual;
        } else {
          const ddbAnnual = book * rate;
          const remLife = life - k;
          const slCand = remLife > 0 ? avail / remLife : avail;
          if (!noSwitchFlag && slCand > ddbAnnual) {
            switchedToSl = true;
            slAnnual = slCand;
            annualDep = slAnnual;
          } else {
            annualDep = ddbAnnual;
          }
        }
        const segStart = Math.max(startP, k);
        const segEnd = Math.min(endP, k + pLen);
        if (segEnd > segStart && avail > 0) {
          const preDep = Math.min(annualDep * (segStart - k), avail);
          const toEndDep = Math.min(annualDep * (segEnd - k), avail);
          accDep += Math.max(0, toEndDep - preDep);
        }
        const fullPeriodDep = Math.min(annualDep * pLen, avail);
        book = Math.max(salvage, book - fullPeriodDep);
      }
      return Number.isFinite(accDep) ? { status: "OK", value: accDep } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "PRICEMAT":
    case "PRICEMAT_ADD":
    case "LEGACY.PRICEMAT":
    case "YIELDMAT":
    case "YIELDMAT_ADD":
    case "LEGACY.YIELDMAT": {
      if (args.length < 5 || args.length > 6) return { status: "ERROR", errorCode: "#VALUE!" };
      if (args.slice(0, 5).some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const evals = args.map((a) => (a.kind === "empty_arg" ? { status: "OK" as const, value: null } : evaluateAst(a, ctx)));
      for (const r of evals) if (r.status !== "OK") return r;
      const [sV, mV, iV, rV, fifthV, bV] = evals.map((r) => (r.status === "OK" ? r.value : null));
      if (
        [sV, mV, iV, rV, fifthV, bV].some((x) => typeof x === "boolean") ||
        sV === "" ||
        mV === "" ||
        iV === ""
      ) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const rawSet = parseExcelDateArg(sV ?? undefined);
      const rawMat = parseExcelDateArg(mV ?? undefined);
      const rawIss = parseExcelDateArg(iV ?? undefined);
      const rate = toArithNum(rV ?? undefined);
      const fifth = toArithNum(fifthV ?? undefined); // yld for PRICEMAT, pr for YIELDMAT
      const rawBasis = bV === null || bV === undefined ? 0 : toArithNum(bV);
      if ([rawSet, rawMat, rawIss, rate, fifth, rawBasis].some((v) => Number.isNaN(v))) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (rawSet < 0 || rawMat < 0 || rawIss < 0 || rawSet >= 2958466 || rawMat >= 2958466 || rawIss >= 2958466) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const sInt = Math.trunc(rawSet);
      const mInt = Math.trunc(rawMat);
      const iInt = Math.trunc(rawIss);
      const basis = Math.trunc(rawBasis);
      if (sInt >= mInt || iInt >= mInt || iInt > sInt || rate < 0 || basis < 0 || basis > 4) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      if ((fn === "PRICEMAT" || fn === "PRICEMAT_ADD" || fn === "LEGACY.PRICEMAT") && fifth < 0) return { status: "ERROR", errorCode: "#NUM!" };
      if ((fn === "YIELDMAT" || fn === "YIELDMAT_ADD" || fn === "LEGACY.YIELDMAT") && fifth <= 0) return { status: "ERROR", errorCode: "#NUM!" };

      // Verified against LIVE LibreOffice Calc CI (#52486630821): both Excel & Calc evaluate
      // PRICEMAT/YIELDMAT Basis 1 via 3 independent YEARFRAC() calls (`100.751865438416` on 2024 leap)!
      const dimFrac = computeExcelYearFrac(iInt, mInt, basis);
      const dsmFrac = computeExcelYearFrac(sInt, mInt, basis);
      const aFrac = computeExcelYearFrac(iInt, sInt, basis);
      if (dimFrac === null || dsmFrac === null || aFrac === null || dsmFrac <= 0) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      if (fn === "PRICEMAT" || fn === "PRICEMAT_ADD" || fn === "LEGACY.PRICEMAT") {
        const yld = fifth;
        const denom = 1 + yld * dsmFrac;
        if (denom <= 0) return { status: "ERROR", errorCode: "#NUM!" };
        const out = (100 + 100 * rate * dimFrac) / denom - 100 * rate * aFrac;
        return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
      }
      const pr = fifth;
      const denom = pr / 100 + rate * aFrac;
      if (denom <= 0) return { status: "ERROR", errorCode: "#NUM!" };
      const out = ((1 + rate * dimFrac) / denom - 1) / dsmFrac;
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "SUMX2MY2":
    case "LEGACY.SUMX2MY2":
    case "SUMX2PY2":
    case "LEGACY.SUMX2PY2":
    case "SUMXMY2":
    case "LEGACY.SUMXMY2": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      const isLegacySumx = fn.startsWith("LEGACY.");
      if (isLegacySumx && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      // RT14-09: Enforce exact 2D matrix shape parity (1x4 vs 2x2 -> #N/A!) and reject direct non-numeric scalars!
      const xs = collectPairedArrayShape(args[0]!, ctx);
      if (xs.status !== "OK") return xs;
      const ys = collectPairedArrayShape(args[1]!, ctx);
      if (ys.status !== "OK") return ys;
      if (xs.rows !== ys.rows || xs.cols !== ys.cols || xs.values.length !== ys.values.length) {
        return { status: "ERROR", errorCode: "#N/A" };
      }
      if (xs.isScalar && ys.isScalar) {
        if (isLegacySumx && (typeof xs.values[0] === "boolean" || typeof ys.values[0] === "boolean")) {
          return { status: "ERROR", errorCode: "#VALUE!" };
        }
        const xn = toArithNum(xs.values[0]);
        const yn = toArithNum(ys.values[0]);
        if (Number.isNaN(xn) || Number.isNaN(yn)) return { status: "ERROR", errorCode: "#VALUE!" };
        if (!Number.isFinite(xn) || !Number.isFinite(yn)) return { status: "ERROR", errorCode: "#NUM!" };
        const out = fn.endsWith("SUMX2MY2") ? xn * xn - yn * yn : fn.endsWith("SUMX2PY2") ? xn * xn + yn * yn : (xn - yn) * (xn - yn);
        return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
      }
      let acc = 0;
      for (let i = 0; i < xs.values.length; i++) {
        const xv = xs.values[i];
        const yv = ys.values[i];
        if (typeof xv !== "number" || typeof yv !== "number" || !Number.isFinite(xv) || !Number.isFinite(yv)) continue;
        if (fn.endsWith("SUMX2MY2")) acc += xv * xv - yv * yv;
        else if (fn.endsWith("SUMX2PY2")) acc += xv * xv + yv * yv;
        else acc += (xv - yv) * (xv - yv);
      }
      return Number.isFinite(acc) ? { status: "OK", value: acc } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "FISHER":
    case "LEGACY.FISHER": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.FISHER" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const r = evaluateAst(args[0]!, ctx);
      if (r.status !== "OK") return r;
      if (fn === "LEGACY.FISHER" && typeof r.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const x = toArithNum(r.value);
      if (Number.isNaN(x)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (x <= -1 || x >= 1) return { status: "ERROR", errorCode: "#NUM!" };
      return { status: "OK", value: 0.5 * Math.log((1 + x) / (1 - x)) };
    }
    case "FISHERINV":
    case "LEGACY.FISHERINV": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.FISHERINV" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const r = evaluateAst(args[0]!, ctx);
      if (r.status !== "OK") return r;
      if (fn === "LEGACY.FISHERINV" && typeof r.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const y = toArithNum(r.value);
      if (Number.isNaN(y)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.FISHERINV" && !Number.isFinite(y)) return { status: "ERROR", errorCode: "#NUM!" };
      return { status: "OK", value: Math.tanh(y) };
    }
    case "PERMUT":
    case "LEGACY.PERMUT": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.PERMUT" && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const nRes = evaluateAst(args[0]!, ctx);
      if (nRes.status !== "OK") return nRes;
      const kRes = evaluateAst(args[1]!, ctx);
      if (kRes.status !== "OK") return kRes;
      if (fn === "LEGACY.PERMUT" && (typeof nRes.value === "boolean" || typeof kRes.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const rawN = toArithNum(nRes.value);
      const rawK = toArithNum(kRes.value);
      if (Number.isNaN(rawN) || Number.isNaN(rawK)) return { status: "ERROR", errorCode: "#VALUE!" };
      // RT14-03: Guard !Number.isFinite BEFORE Math.trunc / BigInt so `PERMUT(Infinity, 1)` returns #NUM! instead of RangeError!
      if (!Number.isFinite(rawN) || !Number.isFinite(rawK) || rawN < 0 || rawK < 0) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const n = Math.trunc(rawN);
      const k = Math.trunc(rawK);
      if (k > n) return { status: "ERROR", errorCode: "#NUM!" };
      if (k === 0) return { status: "OK", value: 1 };
      if (k > 10_000) return { status: "ERROR", errorCode: "#NUM!" };
      let acc = 1n;
      for (let i = 0; i < k; i++) {
        acc *= BigInt(n - i);
        if (acc > 10n ** 309n) return { status: "ERROR", errorCode: "#NUM!" };
      }
      const asNum = Number(acc);
      return Number.isFinite(asNum) ? { status: "OK", value: asNum } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "QUOTIENT":
    case "QUOTIENT_ADD":
    case "LEGACY.QUOTIENT": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.QUOTIENT" && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const nRes = evaluateAst(args[0]!, ctx);
      if (nRes.status !== "OK") return nRes;
      const dRes = evaluateAst(args[1]!, ctx);
      if (dRes.status !== "OK") return dRes;
      if (fn === "LEGACY.QUOTIENT" && (typeof nRes.value === "boolean" || typeof dRes.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const num = toArithNum(nRes.value);
      const den = toArithNum(dRes.value);
      if (Number.isNaN(num) || Number.isNaN(den)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.QUOTIENT" && (!Number.isFinite(num) || !Number.isFinite(den))) return { status: "ERROR", errorCode: "#NUM!" };
      if (den === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
      const q = Math.trunc(num / den);
      return Number.isFinite(q) ? { status: "OK", value: q === 0 ? 0 : q } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "GCD":
    case "GCD_ADD":
    case "LEGACY.GCD":
    case "LCM":
    case "LCM_ADD":
    case "LEGACY.LCM": {
      if (args.length < 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const nums: bigint[] = [];
      for (const arg of args) {
        if (arg.kind === "empty_arg") {
          if (fn === "LEGACY.GCD" || fn === "LEGACY.LCM") return { status: "ERROR", errorCode: "#VALUE!" };
          nums.push(0n);
          continue;
        }
        if (arg.kind === "range") {
          const cells = collectRangeCells(arg, ctx);
          if (cells.status !== "OK") return cells;
          for (const v of cells.values) {
            if (v === null || v === undefined || typeof v === "boolean") continue;
            if (typeof v === "string") continue;
            if (!Number.isFinite(v) || v < 0 || v >= 9007199254740992) return { status: "ERROR", errorCode: "#NUM!" };
            nums.push(BigInt(Math.trunc(v)));
          }
        } else {
          const r = evaluateAst(arg, ctx);
          if (r.status !== "OK") return r;
          if (r.matrix) {
            for (let rr = 0; rr < r.matrix.length; rr++) {
              const row = r.matrix[rr]!;
              for (let cc = 0; cc < row.length; cc++) {
                const ec = r.matrixErrors?.[`${rr},${cc}`];
                if (ec) return { status: "ERROR", errorCode: ec };
                const cellVal = row[cc];
                if (cellVal === null || cellVal === undefined || typeof cellVal === "boolean" || typeof cellVal === "string") continue;
                if (!Number.isFinite(cellVal) || cellVal < 0 || cellVal >= 9007199254740992) return { status: "ERROR", errorCode: "#NUM!" };
                nums.push(BigInt(Math.trunc(cellVal)));
              }
            }
          } else {
            if (typeof r.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
            const n = toArithNum(r.value);
            if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
            if (!Number.isFinite(n) || n < 0 || n >= 9007199254740992) return { status: "ERROR", errorCode: "#NUM!" };
            nums.push(BigInt(Math.trunc(n)));
          }
        }
      }
      if (nums.length === 0) return { status: "OK", value: 0 };
      const bigGcd = (a: bigint, b: bigint): bigint => {
        let x = a < 0n ? -a : a;
        let y = b < 0n ? -b : b;
        while (y !== 0n) {
          const t = x % y;
          x = y;
          y = t;
        }
        return x;
      };
      if (fn === "GCD" || fn === "GCD_ADD" || fn === "LEGACY.GCD") {
        let acc = nums[0]!;
        for (let i = 1; i < nums.length; i++) acc = bigGcd(acc, nums[i]!);
        return { status: "OK", value: Number(acc) };
      }
      // RT14-13: Short-circuit LCM to 0 AFTER validating all arguments (prevents premature overflow on `LCM(2^53-1, 2, 0)`)!
      if (nums.some((x) => x === 0n)) return { status: "OK", value: 0 };
      let acc = nums[0]!;
      for (let i = 1; i < nums.length; i++) {
        const cur = nums[i]!;
        acc = (acc / bigGcd(acc, cur)) * cur;
        if (acc >= 9007199254740992n) return { status: "ERROR", errorCode: "#NUM!" };
      }
      return { status: "OK", value: Number(acc) };
    }
    // ── v2.5.0 LANDMARK: 206 Institutional Excel Functions (+30 Statistical, Quant, Trig, Calendar & Parity Fns!) ──
    case "GAMMALN":
    case "GAMMALN_ADD":
    case "GAMMA.LN":
    case "GAMMALN.PRECISE":
    case "LEGACY.GAMMALN.PRECISE": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if ((fn === "GAMMALN_ADD" || fn === "LEGACY.GAMMALN.PRECISE") && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const r = evaluateAst(args[0]!, ctx);
      if (r.status !== "OK") return r;
      if ((fn === "GAMMA.LN" || fn === "GAMMALN_ADD" || fn === "LEGACY.GAMMALN.PRECISE") && typeof r.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const x = toArithNum(r.value);
      if (Number.isNaN(x)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(x) || x <= 0) return { status: "ERROR", errorCode: "#NUM!" };
      const out = gammaLnLanczos(x);
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "GAMMADIST":
    case "LEGACY.GAMMADIST":
    case "GAMMA.DIST":
    case "LEGACY.GAMMA.DIST":
    case "GAMMA.DIST.LT": {
      // RT45-09: ODF OpenFormula LEGACY.GAMMADIST allows optional 4th arg defaulting to TRUE; GAMMA.DIST.LT takes 3 args (left-tail CDF)!
      const isLegacyGamma = fn === "LEGACY.GAMMADIST";
      const isGammaLt = fn === "GAMMA.DIST.LT";
      if (isGammaLt ? args.length !== 3 : isLegacyGamma ? args.length < 3 || args.length > 4 : args.length !== 4) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if ((isGammaLt || fn === "LEGACY.GAMMA.DIST") && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const evals = args.map((a) => (a.kind === "empty_arg" ? { status: "OK" as const, value: null } : evaluateAst(a, ctx)));
      for (const r of evals) if (r.status !== "OK") return r;
      if ((isLegacyGamma || isGammaLt || fn === "LEGACY.GAMMA.DIST") && (typeof evals[0]!.value === "boolean" || typeof evals[1]!.value === "boolean" || typeof evals[2]!.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const x = toArithNum(evals[0]!.value);
      const alpha = toArithNum(evals[1]!.value);
      const beta = toArithNum(evals[2]!.value);
      const cum = isGammaLt ? true : args[3] && args[3]!.kind !== "empty_arg" ? toExcelBoolFlag(evals[3]!.value) : true;
      if ([x, alpha, beta].some((v) => Number.isNaN(v)) || cum === null) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (!Number.isFinite(x) || !Number.isFinite(alpha) || !Number.isFinite(beta) || x < 0 || alpha <= 0 || beta <= 0) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      if (cum) {
        const out = x === 0 ? 0 : gammaP(alpha, x / beta);
        return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
      }
      if (x === 0) {
        if (alpha === 1) return { status: "OK", value: 1 / beta };
        if (alpha > 1) return { status: "OK", value: 0 };
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      // RT91-01: Cancellation-free Stirling/Taylor log-PDF for large alpha (prevents alpha*log(x) - x/beta - lgamma(alpha) catastrophic cancellation at alpha=1e100)
      let logPdf: number;
      if (alpha >= 1e6) {
        const delta = x / (alpha * beta) - 1;
        const core =
          Math.abs(delta) < 1e-3
            ? -alpha * delta * delta * (0.5 - delta * (1 / 3 - delta * (0.25 - delta * (0.2 - delta / 6))))
            : alpha * (Math.log1p(delta) - delta);
        logPdf = -0.5 * Math.log(2 * Math.PI * alpha) - Math.log(beta) - 1 / (12 * alpha) - Math.log1p(delta) + core;
      } else {
        logPdf = (alpha - 1) * Math.log(x) - x / beta - alpha * Math.log(beta) - gammaLnLanczos(alpha);
      }
      const out = Math.exp(logPdf);
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "CHISQ.DIST":
    case "LEGACY.CHISQ.DIST":
    case "CHISQ.DIST.LT":
    case "CHISQDIST":
    case "CHIDIST":
    case "CHISQ.DIST.RT":
    case "LEGACY.CHISQ.DIST.RT":
    case "LEGACY.CHIDIST": {
      if ((fn === "CHISQ.DIST" || fn === "LEGACY.CHISQ.DIST") && args.length !== 3) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "CHISQDIST" && (args.length < 2 || args.length > 3)) return { status: "ERROR", errorCode: "#VALUE!" };
      if ((fn === "CHISQ.DIST.RT" || fn === "LEGACY.CHISQ.DIST.RT" || fn === "CHISQ.DIST.LT" || fn === "CHIDIST" || fn === "LEGACY.CHIDIST") && args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if ((fn === "LEGACY.CHISQ.DIST" || fn === "LEGACY.CHISQ.DIST.RT") && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const evals = args.map((a) => evaluateAst(a, ctx));
      for (const r of evals) if (r.status !== "OK") return r;
      if ((fn === "CHISQ.DIST.LT" || fn === "LEGACY.CHISQ.DIST" || fn === "LEGACY.CHISQ.DIST.RT") && (typeof evals[0]!.value === "boolean" || typeof evals[1]!.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const x = toArithNum(evals[0]!.value);
      const rawDf = toArithNum(evals[1]!.value);
      const cum =
        fn === "CHISQ.DIST" || fn === "LEGACY.CHISQ.DIST"
          ? toExcelBoolFlag(evals[2]!.value)
          : fn === "CHISQDIST" && args.length === 3
            ? toExcelBoolFlag(evals[2]!.value)
            : true;
      if (Number.isNaN(x) || Number.isNaN(rawDf) || cum === null) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(x) || !Number.isFinite(rawDf) || x < 0 || rawDf < 1 || rawDf > 1e10) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const a = Math.trunc(rawDf) / 2;
      if (fn === "CHISQ.DIST.RT" || fn === "LEGACY.CHISQ.DIST.RT" || fn === "CHIDIST" || fn === "LEGACY.CHIDIST") {
        const out = x === 0 ? 1 : gammaQ(a, x / 2);
        return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
      }
      if (cum) {
        const out = x === 0 ? 0 : gammaP(a, x / 2);
        return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
      }
      if (x === 0) {
        if (a === 1) return { status: "OK", value: 0.5 };
        if (a > 1) return { status: "OK", value: 0 };
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const logPdf = (a - 1) * Math.log(x) - x / 2 - a * Math.log(2) - gammaLnLanczos(a);
      if (logPdf < -745) return { status: "OK", value: 0 };
      const out = Math.exp(logPdf);
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "BINOMDIST":
    case "LEGACY.BINOMDIST":
    case "BINOM.DIST":
    case "LEGACY.BINOM.DIST":
    case "BINOM.DIST.LT": {
      const isBinomLt = fn === "BINOM.DIST.LT";
      if (args.length !== (isBinomLt ? 3 : 4)) return { status: "ERROR", errorCode: "#VALUE!" };
      if ((isBinomLt || fn === "LEGACY.BINOM.DIST") && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const evals = args.map((a) => evaluateAst(a, ctx));
      for (const r of evals) if (r.status !== "OK") return r;
      if ((fn === "LEGACY.BINOMDIST" || fn === "LEGACY.BINOM.DIST" || isBinomLt) && (typeof evals[0]!.value === "boolean" || typeof evals[1]!.value === "boolean" || typeof evals[2]!.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const rawK = toArithNum(evals[0]!.value);
      const rawN = toArithNum(evals[1]!.value);
      const p = toArithNum(evals[2]!.value);
      const cum = isBinomLt ? true : toExcelBoolFlag(evals[3]!.value);
      if ([rawK, rawN, p].some((v) => Number.isNaN(v)) || cum === null) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (!Number.isFinite(rawK) || !Number.isFinite(rawN) || !Number.isFinite(p) || rawK < 0 || rawN < 0 || p < 0 || p > 1) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const k = Math.trunc(rawK);
      const n = Math.trunc(rawN);
      if (k > n) return { status: "ERROR", errorCode: "#NUM!" };
      // RT15-10: Return UNSUPPORTED (not false #NUM!) above safety cap; clamp PMF to [0,1]; use shorter tail for CDF!
      if (n > 100_000) return { status: "UNSUPPORTED", reason: `BINOM.DIST trials (${n}) exceeds 100,000 safety cap.` };
      const binomPmf = (j: number): number => {
        if (p === 0) return j === 0 ? 1 : 0;
        if (p === 1) return j === n ? 1 : 0;
        if (n === 0) return j === 0 ? 1 : 0;
        const logP =
          gammaLnLanczos(n + 1) -
          gammaLnLanczos(j + 1) -
          gammaLnLanczos(n - j + 1) +
          j * Math.log(p) +
          (n - j) * Math.log1p(-p);
        return Math.min(1, Math.max(0, Math.exp(logP)));
      };
      if (!cum) return { status: "OK", value: binomPmf(k) };
      if (k === n) return { status: "OK", value: 1 };
      if (k <= n - k - 1) {
        let acc = 0;
        for (let j = 0; j <= k; j++) acc += binomPmf(j);
        return { status: "OK", value: Math.min(1, Math.max(0, acc)) };
      }
      let tail = 0;
      for (let j = k + 1; j <= n; j++) tail += binomPmf(j);
      return { status: "OK", value: Math.min(1, Math.max(0, 1 - tail)) };
    }
    case "POISSON":
    case "LEGACY.POISSON":
    case "POISSON.DIST":
    case "POISSON.DIST.LT": {
      // RT45-09: ODF OpenFormula LEGACY.POISSON allows optional 3rd arg defaulting to TRUE; POISSON.DIST.LT takes 2 args (left-tail CDF)!
      const isLegacyPois = fn === "LEGACY.POISSON";
      const isPoisLt = fn === "POISSON.DIST.LT";
      if (isPoisLt ? args.length !== 2 : isLegacyPois ? args.length < 2 || args.length > 3 : args.length !== 3) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (isPoisLt && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const evals = args.map((a) => (a.kind === "empty_arg" ? { status: "OK" as const, value: null } : evaluateAst(a, ctx)));
      for (const r of evals) if (r.status !== "OK") return r;
      if ((isLegacyPois || isPoisLt) && (typeof evals[0]!.value === "boolean" || typeof evals[1]!.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const rawK = toArithNum(evals[0]!.value);
      const mean = toArithNum(evals[1]!.value);
      const cum = isPoisLt ? true : args[2] && args[2]!.kind !== "empty_arg" ? toExcelBoolFlag(evals[2]!.value) : true;
      if (Number.isNaN(rawK) || Number.isNaN(mean) || cum === null) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(rawK) || !Number.isFinite(mean) || rawK < 0 || mean < 0) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const k = Math.trunc(rawK);
      if (mean === 0) return { status: "OK", value: cum ? 1 : k === 0 ? 1 : 0 };
      if (cum) {
        const out = gammaQ(k + 1, mean);
        return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
      }
      const out = Math.exp(k * Math.log(mean) - mean - gammaLnLanczos(k + 1));
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "EXPONDIST":
    case "LEGACY.EXPONDIST":
    case "EXPON.DIST":
    case "LEGACY.EXPON.DIST":
    case "EXPON.DIST.LT": {
      const isExponLt = fn === "EXPON.DIST.LT";
      if (args.length !== (isExponLt ? 2 : 3)) return { status: "ERROR", errorCode: "#VALUE!" };
      if ((isExponLt || fn === "LEGACY.EXPON.DIST") && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const evals = args.map((a) => evaluateAst(a, ctx));
      for (const r of evals) if (r.status !== "OK") return r;
      if ((fn === "LEGACY.EXPONDIST" || fn === "LEGACY.EXPON.DIST" || isExponLt) && (typeof evals[0]!.value === "boolean" || typeof evals[1]!.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const x = toArithNum(evals[0]!.value);
      const lam = toArithNum(evals[1]!.value);
      const cum = isExponLt ? true : toExcelBoolFlag(evals[2]!.value);
      if (Number.isNaN(x) || Number.isNaN(lam) || cum === null) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(x) || !Number.isFinite(lam) || x < 0 || lam <= 0) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const out = cum ? -Math.expm1(-lam * x) : lam * Math.exp(-lam * x);
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "WEIBULL":
    case "LEGACY.WEIBULL":
    case "WEIBULL.DIST":
    case "WEIBULL.DIST.LT": {
      const isWeibullLt = fn === "WEIBULL.DIST.LT";
      if (args.length !== (isWeibullLt ? 3 : 4)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (isWeibullLt && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const evals = args.map((a) => evaluateAst(a, ctx));
      for (const r of evals) if (r.status !== "OK") return r;
      if ((fn === "LEGACY.WEIBULL" || isWeibullLt) && (typeof evals[0]!.value === "boolean" || typeof evals[1]!.value === "boolean" || typeof evals[2]!.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const x = toArithNum(evals[0]!.value);
      const alpha = toArithNum(evals[1]!.value);
      const beta = toArithNum(evals[2]!.value);
      const cum = isWeibullLt ? true : toExcelBoolFlag(evals[3]!.value);
      if ([x, alpha, beta].some((v) => Number.isNaN(v)) || cum === null) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (!Number.isFinite(x) || !Number.isFinite(alpha) || !Number.isFinite(beta) || x < 0 || alpha <= 0 || beta <= 0) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      if (x === 0) {
        if (cum) return { status: "OK", value: 0 };
        if (alpha === 1) return { status: "OK", value: 1 / beta };
        if (alpha > 1) return { status: "OK", value: 0 };
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const r = x / beta;
      const logR = Math.log(r);
      const logRa = alpha * logR;
      const ra = logRa > 709 ? Infinity : Math.exp(logRa);
      if (cum) {
        const out = ra === Infinity ? 1 : -Math.expm1(-ra);
        return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
      }
      // RT15-09: Evaluate Weibull PDF in log space so large alpha/r never produces Infinity * 0 = NaN!
      if (ra === Infinity) return { status: "OK", value: 0 };
      const logPdf = Math.log(alpha) - Math.log(beta) + (alpha - 1) * logR - ra;
      if (logPdf < -745) return { status: "OK", value: 0 };
      const out = Math.exp(logPdf);
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "CONFIDENCE":
    case "LEGACY.CONFIDENCE":
    case "CONFIDENCE.NORM":
    case "LEGACY.CONFIDENCE.NORM": {
      if (args.length !== 3) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.CONFIDENCE.NORM" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const evals = args.map((a) => evaluateAst(a, ctx));
      for (const r of evals) if (r.status !== "OK") return r;
      if ((fn === "LEGACY.CONFIDENCE" || fn === "LEGACY.CONFIDENCE.NORM") && evals.some((r) => typeof r.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const alpha = toArithNum(evals[0]!.value);
      const sd = toArithNum(evals[1]!.value);
      const rawSize = toArithNum(evals[2]!.value);
      if ([alpha, sd, rawSize].some((v) => Number.isNaN(v))) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(alpha) || !Number.isFinite(sd) || !Number.isFinite(rawSize) || alpha <= 0 || alpha >= 1 || sd <= 0 || rawSize < 1) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const size = Math.trunc(rawSize);
      // RT15-11: Use symmetry -normalInvCdf(alpha/2) so tiny alpha <= 1e-16 never rounds 1 - alpha/2 to 1.0!
      const out = (-normalInvCdf(alpha / 2) * sd) / Math.sqrt(size);
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "ZTEST":
    case "LEGACY.ZTEST":
    case "Z.TEST": {
      if (args.length < 2 || args.length > 3) return { status: "ERROR", errorCode: "#VALUE!" };
      // RT15-08: Reject direct non-numeric scalar arg 0 with #VALUE! (ranges ignore text/booleans).
      let nums: number[];
      if (args[0]!.kind === "range" || args[0]!.kind === "ref") {
        const arr = collectPairedArrayShape(args[0]!, ctx);
        if (arr.status !== "OK") return arr;
        nums = arr.values.filter((v): v is number => typeof v === "number" && Number.isFinite(v));
      } else {
        const sc = evaluateAst(args[0]!, ctx);
        if (sc.status !== "OK") return sc;
        const sv = toArithNum(sc.value);
        if (Number.isNaN(sv)) return { status: "ERROR", errorCode: "#VALUE!" };
        if (!Number.isFinite(sv)) return { status: "ERROR", errorCode: "#NUM!" };
        nums = [sv];
      }
      if (nums.length === 0) return { status: "ERROR", errorCode: "#N/A" };
      const xRes = evaluateAst(args[1]!, ctx);
      if (xRes.status !== "OK") return xRes;
      const x = toArithNum(xRes.value);
      if (Number.isNaN(x)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(x)) return { status: "ERROR", errorCode: "#NUM!" };

      // RT15-08: Scale-normalized two-pass mean & sample stddev (prevents 1e200 overflow & 1e-200 underflow!)
      let scale = 0;
      for (const v of nums) {
        const a = Math.abs(v);
        if (a > scale) scale = a;
      }
      const xAbs = Math.abs(x);
      const meanScale = Math.max(scale, xAbs);
      let meanScaled = 0;
      if (meanScale > 0) {
        for (const v of nums) meanScaled += v / meanScale;
        meanScaled /= nums.length;
      }
      let z: number;
      if (args[2] && args[2].kind !== "empty_arg") {
        const sRes = evaluateAst(args[2], ctx);
        if (sRes.status !== "OK") return sRes;
        const sigma = toArithNum(sRes.value);
        if (Number.isNaN(sigma)) return { status: "ERROR", errorCode: "#VALUE!" };
        if (!Number.isFinite(sigma) || sigma <= 0) return { status: "ERROR", errorCode: "#NUM!" };
        const diff = meanScale > 0 ? meanScaled - x / meanScale : 0;
        const denom = (sigma / (meanScale || 1)) / Math.sqrt(nums.length);
        z = diff / denom;
      } else {
        if (nums.length < 2) return { status: "ERROR", errorCode: "#DIV/0!" };
        if (scale === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
        let mS = 0;
        for (const v of nums) mS += v / scale;
        mS /= nums.length;
        let ss = 0;
        for (const v of nums) {
          const d = v / scale - mS;
          ss += d * d;
        }
        const sdScaled = Math.sqrt(ss / (nums.length - 1));
        if (sdScaled === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
        const diffScaled = mS - x / scale;
        z = (diffScaled * Math.sqrt(nums.length)) / sdScaled;
      }
      // RT15-08: Use normalCdf(-z) instead of 1 - normalCdf(z) to preserve full right-tail precision (z > 8)!
      return { status: "OK", value: normalCdf(-z) };
    }
    case "PI":
    case "LEGACY.PI": {
      if (args.length !== 0) return { status: "ERROR", errorCode: "#VALUE!" };
      return { status: "OK", value: Math.PI };
    }
    case "DEGREES":
    case "LEGACY.DEGREES":
    case "RADIANS":
    case "LEGACY.RADIANS":
    case "SIN":
    case "LEGACY.SIN":
    case "COS":
    case "LEGACY.COS":
    case "TAN":
    case "LEGACY.TAN":
    case "ASIN":
    case "LEGACY.ASIN":
    case "ACOS":
    case "LEGACY.ACOS":
    case "ATAN":
    case "LEGACY.ATAN":
    case "SQRTPI":
    case "SQRTPI_ADD":
    case "LEGACY.SQRTPI": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const isLegacyTrig = fn.startsWith("LEGACY.");
      if (isLegacyTrig && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const r = evaluateAst(args[0]!, ctx);
      if (r.status !== "OK") return r;
      if (isLegacyTrig && typeof r.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const x = toArithNum(r.value);
      if (Number.isNaN(x)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(x)) return { status: "ERROR", errorCode: "#NUM!" };
      const baseFn = isLegacyTrig ? fn.slice(7) : fn;
      if ((baseFn === "ASIN" || baseFn === "ACOS") && (x < -1 || x > 1)) return { status: "ERROR", errorCode: "#NUM!" };
      if ((baseFn === "SQRTPI" || fn === "SQRTPI_ADD") && x < 0) return { status: "ERROR", errorCode: "#NUM!" };
      let out: number;
      if (baseFn === "DEGREES") out = (x * 180) / Math.PI;
      else if (baseFn === "RADIANS") out = (x * Math.PI) / 180;
      else if (baseFn === "SIN") out = Math.sin(x);
      else if (baseFn === "COS") out = Math.cos(x);
      else if (baseFn === "TAN") out = Math.tan(x);
      else if (baseFn === "ASIN") out = Math.asin(x);
      else if (baseFn === "ACOS") out = Math.acos(x);
      else if (baseFn === "ATAN") out = Math.atan(x);
      else out = Math.sqrt(x * Math.PI);
      if (out === 0) out = 0; // Normalize -0 -> +0 (RT35-13)
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "ATAN2":
    case "LEGACY.ATAN2": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      const isLegacyAt2 = fn === "LEGACY.ATAN2";
      if (isLegacyAt2 && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const xRes = evaluateAst(args[0]!, ctx);
      if (xRes.status !== "OK") return xRes;
      const yRes = evaluateAst(args[1]!, ctx);
      if (yRes.status !== "OK") return yRes;
      if (isLegacyAt2 && (typeof xRes.value === "boolean" || typeof yRes.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const x = toArithNum(xRes.value);
      const y = toArithNum(yRes.value);
      if (Number.isNaN(x) || Number.isNaN(y)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(x) || !Number.isFinite(y)) return { status: "ERROR", errorCode: "#NUM!" };
      if (x === 0 && y === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
      // RT15-15: Normalize -0 to +0 so ATAN2(-1, -0) returns +PI (Excel parity), not -PI!
      // Excel ATAN2(x_num, y_num) reverses JS Math.atan2(y, x)!
      const out = Math.atan2(y === 0 ? 0 : y, x === 0 ? 0 : x);
      return { status: "OK", value: out === 0 ? 0 : out };
    }
    case "MULTINOMIAL":
    case "MULTINOMIAL_ADD":
    case "LEGACY.MULTINOMIAL": {
      if (args.length < 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const vals: number[] = [];
      for (const arg of args) {
        if (arg.kind === "empty_arg") {
          if (fn === "LEGACY.MULTINOMIAL") return { status: "ERROR", errorCode: "#VALUE!" };
          vals.push(0);
          continue;
        }
        if (arg.kind === "range") {
          const cells = collectRangeCells(arg, ctx);
          if (cells.status !== "OK") return cells;
          for (const v of cells.values) {
            if (v === null || v === undefined || typeof v === "boolean" || typeof v === "string") continue;
            if (!Number.isFinite(v) || v < 0) return { status: "ERROR", errorCode: "#NUM!" };
            vals.push(Math.trunc(v));
          }
        } else {
          const r = evaluateAst(arg, ctx);
          if (r.status !== "OK") return r;
          if (r.matrix) {
            for (let rr = 0; rr < r.matrix.length; rr++) {
              const row = r.matrix[rr]!;
              for (let cc = 0; cc < row.length; cc++) {
                const ec = r.matrixErrors?.[`${rr},${cc}`];
                if (ec) return { status: "ERROR", errorCode: ec };
                const cellVal = row[cc];
                if (cellVal === null || cellVal === undefined || typeof cellVal === "boolean" || typeof cellVal === "string") continue;
                if (!Number.isFinite(cellVal) || cellVal < 0) return { status: "ERROR", errorCode: "#NUM!" };
                vals.push(Math.trunc(cellVal));
              }
            }
          } else {
            if (fn === "LEGACY.MULTINOMIAL" && typeof r.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
            const n = toArithNum(r.value);
            if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
            if (!Number.isFinite(n) || n < 0) return { status: "ERROR", errorCode: "#NUM!" };
            vals.push(Math.trunc(n));
          }
        }
      }
      // RT15-15: Single non-zero element (e.g. MULTINOMIAL(10001) or MULTINOMIAL(0, 50000)) is always exactly 1!
      const nonZero = vals.filter((v) => v > 0);
      if (nonZero.length <= 1) return { status: "OK", value: 1 };
      let sum = 0;
      for (const v of nonZero) {
        sum += v;
        if (sum > 10_000) return { status: "ERROR", errorCode: "#NUM!" };
      }
      // Exact BigInt multinomial with inner-loop overflow short-circuit (RT15-15: prevents huge BigInt allocation!)
      const MAX_FLOAT_BIGINT = 10n ** 309n;
      let acc = 1n;
      let running = 0;
      for (const v of nonZero) {
        running += v;
        const r = Math.min(v, running - v);
        for (let j = 1; j <= r; j++) {
          acc = (acc * BigInt(running - r + j)) / BigInt(j);
          if (acc > MAX_FLOAT_BIGINT) return { status: "ERROR", errorCode: "#NUM!" };
        }
      }
      const asNum = Number(acc);
      return Number.isFinite(asNum) ? { status: "OK", value: asNum } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "SERIESSUM":
    case "SERIESSUM_ADD":
    case "LEGACY.SERIESSUM": {
      if (args.length !== 4) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.SERIESSUM" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const xRes = evaluateAst(args[0]!, ctx);
      if (xRes.status !== "OK") return xRes;
      const nRes = evaluateAst(args[1]!, ctx);
      if (nRes.status !== "OK") return nRes;
      const mRes = evaluateAst(args[2]!, ctx);
      if (mRes.status !== "OK") return mRes;
      if (fn === "LEGACY.SERIESSUM" && (typeof xRes.value === "boolean" || typeof nRes.value === "boolean" || typeof mRes.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const x = toArithNum(xRes.value);
      const n = toArithNum(nRes.value);
      const m = toArithNum(mRes.value);
      if ([x, n, m].some((v) => Number.isNaN(v))) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.SERIESSUM" && (!Number.isFinite(x) || !Number.isFinite(n) || !Number.isFinite(m))) return { status: "ERROR", errorCode: "#NUM!" };
      const coeffs = collectPairedArrayShape(args[3]!, ctx);
      if (coeffs.status !== "OK") return coeffs;
      let acc = 0;
      for (let i = 0; i < coeffs.values.length; i++) {
        const cv = coeffs.values[i];
        // RT15-15: Excel rejects booleans & text inside SERIESSUM coefficient range with #VALUE!
        if (typeof cv === "boolean" || typeof cv === "string") return { status: "ERROR", errorCode: "#VALUE!" };
        const c = typeof cv === "number" ? cv : 0;
        const p = Math.pow(x, n + i * m);
        if (!Number.isFinite(p)) return { status: "ERROR", errorCode: "#NUM!" };
        acc += c * p;
      }
      return Number.isFinite(acc) ? { status: "OK", value: acc } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "ISOWEEKNUM":
    case "ISO.WEEKNUM":
    case "LEGACY.ISOWEEKNUM":
    case "LEGACY.ISO.WEEKNUM": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if ((fn === "LEGACY.ISOWEEKNUM" || fn === "LEGACY.ISO.WEEKNUM") && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const r = evaluateAst(args[0]!, ctx);
      if (r.status !== "OK") return r;
      if (typeof r.value === "boolean" || r.value === "") return { status: "ERROR", errorCode: "#VALUE!" };
      const raw = parseExcelDateArg(r.value);
      if (Number.isNaN(raw)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(raw) || raw < 0 || raw >= 2958466) return { status: "ERROR", errorCode: "#NUM!" };
      const out = computeIsoWeekNum(Math.trunc(raw));
      return out !== null ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "WEEKNUM":
    case "WEEKNUM_ADD":
    case "LEGACY.WEEKNUM": {
      if (args.length < 1 || args.length > 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.WEEKNUM" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const dRes = evaluateAst(args[0]!, ctx);
      if (dRes.status !== "OK") return dRes;
      if (typeof dRes.value === "boolean" || dRes.value === "") return { status: "ERROR", errorCode: "#VALUE!" };
      const rawDate = parseExcelDateArg(dRes.value);
      if (Number.isNaN(rawDate)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(rawDate) || rawDate < 0 || rawDate >= 2958466) return { status: "ERROR", errorCode: "#NUM!" };
      let retType = 1;
      if (args[1]) {
        if (args[1].kind === "empty_arg") {
          if (fn === "LEGACY.WEEKNUM") return { status: "ERROR", errorCode: "#NUM!" };
        } else {
          const tRes = evaluateAst(args[1], ctx);
          if (tRes.status !== "OK") return tRes;
          if (fn === "LEGACY.WEEKNUM" && typeof tRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
          const rt = toArithNum(tRes.value);
          if (Number.isNaN(rt)) return { status: "ERROR", errorCode: "#VALUE!" };
          retType = Math.trunc(rt);
        }
      }
      const serial = Math.trunc(rawDate);
      // RT33-14: LibreOffice Calc legacy `WEEKNUM_ADD` (WEEKNUM_EXCEL2003) strictly permits only return_type 1 or 2!
      if (fn === "WEEKNUM_ADD" && retType !== 1 && retType !== 2) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      if (retType === 21) {
        const iso = computeIsoWeekNum(serial);
        return iso !== null ? { status: "OK", value: iso } : { status: "ERROR", errorCode: "#NUM!" };
      }
      // Map return_type -> week start day-of-week (0=Sun..6=Sat)
      const startDowMap: Record<number, number> = {
        1: 0,
        2: 1,
        11: 1,
        12: 2,
        13: 3,
        14: 4,
        15: 5,
        16: 6,
        17: 0,
      };
      const weekStart = startDowMap[retType];
      if (weekStart === undefined) return { status: "ERROR", errorCode: "#NUM!" };
      const ymd = excelSerialToYmd(serial);
      if (!ymd) return { status: "ERROR", errorCode: "#NUM!" };
      const jan1 = ymdToExcelSerial(ymd.y, 1, 1);
      if (jan1 === null) return { status: "ERROR", errorCode: "#NUM!" };
      const jan1Dow = ((jan1 + 6) % 7 + 7) % 7; // 0=Sun..6=Sat
      const offset = (jan1Dow - weekStart + 7) % 7;
      return { status: "OK", value: Math.floor((serial - jan1 + offset) / 7) + 1 };
    }
    // v4.3.0 (RT33-03 hardened): LibreOffice Calc / ODF `WEEKNUM_OOO(serial, mode)`
    // Both mode=1 (Sunday start) and mode!=1 (ISO-8601 Monday start) anchor Week 1 to the week containing January 4th!
    case "WEEKNUM_OOO": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      const dRes = evaluateAst(args[0]!, ctx);
      if (dRes.status !== "OK") return dRes;
      if (typeof dRes.value === "boolean" || dRes.value === "") return { status: "ERROR", errorCode: "#VALUE!" };
      const rawDate = parseExcelDateArg(dRes.value);
      if (Number.isNaN(rawDate)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(rawDate) || rawDate < 0 || rawDate >= 2958466) return { status: "ERROR", errorCode: "#NUM!" };
      const mRes = evaluateAst(args[1]!, ctx);
      if (mRes.status !== "OK") return mRes;
      const mode = Math.trunc(toArithNum(mRes.value));
      if (Number.isNaN(mode) || !Number.isFinite(mode)) return { status: "ERROR", errorCode: "#VALUE!" };
      const serial = Math.trunc(rawDate);
      if (mode === 1) {
        const ymd = excelSerialToYmd(serial);
        if (!ymd) return { status: "ERROR", errorCode: "#NUM!" };
        const sunWeek1Start = (yr: number): number | null => {
          const j4 = ymdToExcelSerial(yr, 1, 4);
          if (j4 === null) return null;
          const dow = ((j4 + 6) % 7 + 7) % 7; // 0=Sun..6=Sat
          return j4 - dow;
        };
        const w1Curr = sunWeek1Start(ymd.y);
        const w1Next = sunWeek1Start(ymd.y + 1);
        if (w1Curr === null) return { status: "ERROR", errorCode: "#NUM!" };
        if (w1Next !== null && serial >= w1Next) return { status: "OK", value: 1 };
        if (serial < w1Curr) {
          const w1Prev = sunWeek1Start(ymd.y - 1);
          if (w1Prev === null) return { status: "ERROR", errorCode: "#NUM!" };
          return { status: "OK", value: Math.floor((serial - w1Prev) / 7) + 1 };
        }
        return { status: "OK", value: Math.floor((serial - w1Curr) / 7) + 1 };
      }
      const iso = computeIsoWeekNum(serial);
      return iso !== null ? { status: "OK", value: iso } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "WORKDAY.INTL":
    case "LEGACY.WORKDAY.INTL":
    case "NETWORKDAYS.INTL":
    case "LEGACY.NETWORKDAYS.INTL": {
      const isNetIntl = fn === "NETWORKDAYS.INTL" || fn === "LEGACY.NETWORKDAYS.INTL";
      const isLegacyIntl = fn.startsWith("LEGACY.");
      if (args.length < 2 || args.length > 4) return { status: "ERROR", errorCode: "#VALUE!" };
      if (isLegacyIntl && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const a0 = evaluateAst(args[0]!, ctx);
      if (a0.status !== "OK") return a0;
      const a1 = evaluateAst(args[1]!, ctx);
      if (a1.status !== "OK") return a1;
      if (typeof a0.value === "boolean" || a0.value === "") return { status: "ERROR", errorCode: "#VALUE!" };
      if (isLegacyIntl && typeof a1.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const raw0 = parseExcelDateArg(a0.value);
      const raw1 = isNetIntl ? parseExcelDateArg(a1.value) : toArithNum(a1.value);
      if (Number.isNaN(raw0) || Number.isNaN(raw1)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (isNetIntl && (typeof a1.value === "boolean" || a1.value === "")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (raw0 < 0 || raw0 >= 2958466) return { status: "ERROR", errorCode: "#NUM!" };
      if (isNetIntl && (raw1 < 0 || raw1 >= 2958466)) return { status: "ERROR", errorCode: "#NUM!" };

      // Parse weekend parameter (Mon=0..Sun=6 mask of 7 booleans) — RT15-13: #NUM! for invalid numeric code, #VALUE! for invalid string!
      let weekendMask: boolean[] = [false, false, false, false, false, true, true]; // default 1 = Sat/Sun
      if (args[2] && args[2].kind !== "empty_arg") {
        const wRes = evaluateAst(args[2], ctx);
        if (wRes.status !== "OK") return wRes;
        if (isLegacyIntl && typeof wRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        const parsedMask = parseExcelWeekendMask(wRes.value);
        if (typeof parsedMask === "string") return { status: "ERROR", errorCode: parsedMask };
        weekendMask = parsedMask;
      }
      const workdaysPerWeek = weekendMask.filter((w) => !w).length;
      if (workdaysPerWeek === 0) return { status: "ERROR", errorCode: "#VALUE!" };

      const holidays = new Set<number>();
      if (args[3] && args[3].kind !== "empty_arg") {
        const hArg = args[3];
        const parseH = (hv: EvalScalar | undefined): number | "#VALUE!" | "#NUM!" | null => {
          if (hv === null || hv === undefined) return null;
          if (typeof hv === "boolean" || hv === "") return "#VALUE!";
          const hs = parseExcelDateArg(hv);
          if (Number.isNaN(hs)) return "#VALUE!";
          if (hs < 0 || hs >= 2958466) return "#NUM!";
          return Math.trunc(hs);
        };
        if (hArg.kind === "range" || hArg.kind === "ref") {
          const hCells = collectRangeCells(hArg, ctx);
          if (hCells.status !== "OK") return { status: hCells.status, errorCode: hCells.errorCode, reason: hCells.reason };
          for (const hv of hCells.values) {
            const p = parseH(hv);
            if (p === null) continue;
            if (typeof p === "string") return { status: "ERROR", errorCode: p };
            holidays.add(p);
          }
        } else {
          const hvRes = evaluateAst(hArg, { ...ctx, _arrayContext: true });
          if (hvRes.status !== "OK") return hvRes;
          if (hvRes.matrixErrors) {
            const firstErrKey = Object.keys(hvRes.matrixErrors)[0];
            if (firstErrKey) return { status: "ERROR", errorCode: hvRes.matrixErrors[firstErrKey]! };
          }
          if (hvRes.matrix) {
            for (const mRow of hvRes.matrix) {
              for (const mv of mRow) {
                const p = parseH(mv);
                if (p === null) continue;
                if (typeof p === "string") return { status: "ERROR", errorCode: p };
                holidays.add(p);
              }
            }
          } else {
            const p = parseH(hvRes.value);
            if (typeof p === "string") return { status: "ERROR", errorCode: p };
            if (p !== null) holidays.add(p);
          }
        }
      }
      // Convert Excel serial -> Mon=0..Sun=6 index: serial 1 (1900-01-01) is Sun (idx 6), serial 2 is Mon (idx 0)
      const isOff = (s: number) => weekendMask[((s - 2) % 7 + 7) % 7]!;

      if (isNetIntl) {
        let sInt = Math.trunc(raw0);
        let eInt = Math.trunc(raw1);
        const sign = sInt <= eInt ? 1 : -1;
        if (sInt > eInt) {
          const t = sInt;
          sInt = eInt;
          eInt = t;
        }
        const totalDays = eInt - sInt + 1;
        const fullWeeks = Math.floor(totalDays / 7);
        const rem = totalDays % 7;
        let wd = fullWeeks * workdaysPerWeek;
        for (let i = 0; i < rem; i++) {
          if (!isOff(sInt + i)) wd++;
        }
        for (const h of holidays) {
          if (h >= sInt && h <= eInt && !isOff(h)) wd--;
        }
        return { status: "OK", value: sign * wd };
      }

      // WORKDAY.INTL O(1) / O(holidays) exact jump!
      const startInt = Math.trunc(raw0);
      const daysInt = Math.trunc(raw1);
      if (!Number.isFinite(daysInt) || Math.abs(daysInt) > 2_958_465) return { status: "ERROR", errorCode: "#NUM!" };
      if (daysInt === 0) return { status: "OK", value: startInt };
      const step = daysInt > 0 ? 1 : -1;
      const advanceIntl = (from: number, count: number): number => {
        let cur = from;
        let rem = count;
        if (rem >= workdaysPerWeek) {
          const weeks = Math.floor(rem / workdaysPerWeek);
          cur += step * weeks * 7;
          rem -= weeks * workdaysPerWeek;
        }
        while (rem > 0) {
          cur += step;
          if (!isOff(cur)) rem--;
        }
        return cur;
      };
      const activeH = [...holidays]
        .filter((h) => !isOff(h) && (step > 0 ? h > startInt : h < startInt))
        .sort((a, b) => (step > 0 ? a - b : b - a));
      let cur = startInt;
      let rem = Math.abs(daysInt);
      let hIdx = 0;
      while (rem > 0) {
        const next = advanceIntl(cur, rem);
        if (next < 0 || next >= 2958466) return { status: "ERROR", errorCode: "#NUM!" };
        let crossed = 0;
        while (hIdx < activeH.length) {
          const h = activeH[hIdx]!;
          if (step > 0 ? h <= next : h >= next) {
            crossed++;
            hIdx++;
          } else break;
        }
        cur = next;
        rem = crossed;
      }
      if (cur < 0 || cur >= 2958466) return { status: "ERROR", errorCode: "#NUM!" };
      return { status: "OK", value: cur };
    }
    case "ISODD":
    case "ISODD_ADD":
    case "LEGACY.ISODD":
    case "ISEVEN":
    case "ISEVEN_ADD":
    case "LEGACY.ISEVEN": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn.startsWith("LEGACY.") && (args[0]!.kind === "empty_arg" || (args[1] && args[1].kind === "empty_arg"))) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const r = evaluateAst(args[0]!, ctx);
      if (r.status !== "OK") return r;
      if (typeof r.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn.startsWith("LEGACY.") && typeof r.value === "string") return { status: "ERROR", errorCode: "#VALUE!" };
      const n = toArithNum(r.value);
      if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(n)) return { status: "ERROR", errorCode: "#NUM!" };
      // RT15-15: Every IEEE-754 float with |n| >= 2^53 is an exact even integer (ISODD(2^53) === FALSE)!
      const isOdd = Math.abs(n) >= 9007199254740992 ? false : Math.abs(Math.trunc(n)) % 2 === 1;
      // RT35-05: LibreOffice Calc Analysis Add-In `ISODD_ADD`/`ISEVEN_ADD` return numeric 1/0 (TYPE=1), while ODF `ISODD`/`ISEVEN`/`LEGACY.*` return boolean (TYPE=4)!
      if (fn === "ISODD_ADD") return { status: "OK", value: isOdd ? 1 : 0 };
      if (fn === "ISEVEN_ADD") return { status: "OK", value: !isOdd ? 1 : 0 };
      return { status: "OK", value: fn === "ISODD" || fn === "LEGACY.ISODD" ? isOdd : !isOdd };
    }
    // ── v2.6.0: 25 NEW INSTITUTIONAL EXCEL FUNCTIONS (206 -> 231 Functions!) ──
    case "GAMMA":
    case "GAMMA_ADD":
    case "LEGACY.GAMMA": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.GAMMA" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const r = evaluateAst(args[0]!, ctx);
      if (r.status !== "OK") return r;
      if ((fn === "GAMMA_ADD" || fn === "LEGACY.GAMMA") && typeof r.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const x = toArithNum(r.value);
      if (Number.isNaN(x)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(x) || x === 0 || (x < 0 && Number.isInteger(x))) return { status: "ERROR", errorCode: "#NUM!" };
      let out: number;
      if (x > 0) {
        if (x > 171.624) return { status: "ERROR", errorCode: "#NUM!" };
        // RT50-16: Exact IEEE-754 integer factorial fast-path up to 18! (x <= 19, <= 2^53)
        if (Number.isInteger(x) && x <= 19) {
          let fact = 1;
          for (let k = 2; k < x; k++) fact *= k;
          out = fact;
        } else {
          out = Math.exp(gammaLnLanczos(x));
        }
      } else {
        // Euler reflection formula: Gamma(x) = pi / (sin(pi * x) * Gamma(1 - x))
        const sinPiX = Math.sin(Math.PI * x);
        if (sinPiX === 0) return { status: "ERROR", errorCode: "#NUM!" };
        const logAbs = Math.log(Math.PI) - Math.log(Math.abs(sinPiX)) - gammaLnLanczos(1 - x);
        if (logAbs > 709.78) return { status: "ERROR", errorCode: "#NUM!" };
        out = (sinPiX > 0 ? 1 : -1) * Math.exp(logAbs);
      }
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "PHI":
    case "LEGACY.PHI": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.PHI" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const r = evaluateAst(args[0]!, ctx);
      if (r.status !== "OK") return r;
      if (fn === "LEGACY.PHI" && typeof r.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const x = toArithNum(r.value);
      if (Number.isNaN(x)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(x)) return { status: "ERROR", errorCode: "#NUM!" };
      return { status: "OK", value: Math.exp(-0.5 * x * x) / Math.sqrt(2 * Math.PI) };
    }
    case "GAUSS":
    case "LEGACY.GAUSS": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.GAUSS" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const r = evaluateAst(args[0]!, ctx);
      if (r.status !== "OK") return r;
      if (fn === "LEGACY.GAUSS" && typeof r.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const z = toArithNum(r.value);
      if (Number.isNaN(z)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(z)) return { status: "ERROR", errorCode: "#NUM!" };
      if (Math.abs(z) < 1e-4) {
        const z2 = z * z;
        return { status: "OK", value: (z / Math.sqrt(2 * Math.PI)) * (1 - z2 / 6 + (z2 * z2) / 40) };
      }
      return { status: "OK", value: normalCdf(z) - 0.5 };
    }
    case "SINH":
    case "LEGACY.SINH":
    case "COSH":
    case "LEGACY.COSH":
    case "TANH":
    case "LEGACY.TANH":
    case "ASINH":
    case "LEGACY.ASINH":
    case "ACOSH":
    case "LEGACY.ACOSH":
    case "ATANH":
    case "LEGACY.ATANH": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const isLegacyHyp = fn.startsWith("LEGACY.");
      if (isLegacyHyp && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const r = evaluateAst(args[0]!, ctx);
      if (r.status !== "OK") return r;
      if (isLegacyHyp && typeof r.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const x = toArithNum(r.value);
      if (Number.isNaN(x)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(x)) return { status: "ERROR", errorCode: "#NUM!" };
      const baseFn = isLegacyHyp ? fn.slice(7) : fn;
      if (baseFn === "ACOSH" && x < 1) return { status: "ERROR", errorCode: "#NUM!" };
      if (baseFn === "ATANH" && (x <= -1 || x >= 1)) return { status: "ERROR", errorCode: "#NUM!" };
      const out =
        baseFn === "SINH"
          ? Math.sinh(x)
          : baseFn === "COSH"
            ? Math.cosh(x)
            : baseFn === "TANH"
              ? Math.tanh(x)
              : baseFn === "ASINH"
                ? Math.asinh(x)
                : baseFn === "ACOSH"
                  ? Math.acosh(x)
                  : Math.atanh(x);
      return Number.isFinite(out) ? { status: "OK", value: out === 0 ? 0 : out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "COMBINA":
    case "COMBINA_ADD":
    case "LEGACY.COMBINA": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.COMBINA" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      const r1 = evaluateAst(args[1]!, ctx);
      if (r1.status !== "OK") return r1;
      if ((fn === "COMBINA_ADD" || fn === "LEGACY.COMBINA") && (typeof r0.value === "boolean" || typeof r1.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const rn = toArithNum(r0.value);
      const rk = toArithNum(r1.value);
      if (Number.isNaN(rn) || Number.isNaN(rk)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(rn) || !Number.isFinite(rk) || rn < 0 || rk < 0) return { status: "ERROR", errorCode: "#NUM!" };
      const n = Math.trunc(rn);
      const k = Math.trunc(rk);
      if (n === 0 && k === 0) return { status: "OK", value: 1 };
      if (n === 0) return { status: "ERROR", errorCode: "#NUM!" };
      if (k === 0) return { status: "OK", value: 1 };
      const top = n + k - 1;
      const rChoose = Math.min(k, n - 1);
      if (rChoose > 10_000) return { status: "ERROR", errorCode: "#NUM!" };
      const MAX_FLOAT_BIGINT = 10n ** 309n;
      let acc = 1n;
      for (let j = 1; j <= rChoose; j++) {
        acc = (acc * BigInt(top - rChoose + j)) / BigInt(j);
        if (acc > MAX_FLOAT_BIGINT) return { status: "ERROR", errorCode: "#NUM!" };
      }
      const asNum = Number(acc);
      return Number.isFinite(asNum) ? { status: "OK", value: asNum } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "PERMUTATIONA":
    case "PERMUTATIONA_ADD":
    case "LEGACY.PERMUTATIONA": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.PERMUTATIONA" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      const r1 = evaluateAst(args[1]!, ctx);
      if (r1.status !== "OK") return r1;
      if ((fn === "PERMUTATIONA_ADD" || fn === "LEGACY.PERMUTATIONA") && (typeof r0.value === "boolean" || typeof r1.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const rn = toArithNum(r0.value);
      const rk = toArithNum(r1.value);
      if (Number.isNaN(rn) || Number.isNaN(rk)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(rn) || !Number.isFinite(rk) || rn < 0 || rk < 0) return { status: "ERROR", errorCode: "#NUM!" };
      const n = Math.trunc(rn);
      const k = Math.trunc(rk);
      if (k === 0) return { status: "OK", value: 1 };
      const out = Math.pow(n, k);
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "BITAND":
    case "LEGACY.BITAND":
    case "BITOR":
    case "LEGACY.BITOR":
    case "BITXOR":
    case "LEGACY.BITXOR": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn.startsWith("LEGACY.") && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      const r1 = evaluateAst(args[1]!, ctx);
      if (r1.status !== "OK") return r1;
      if (fn.startsWith("LEGACY.") && (typeof r0.value === "boolean" || typeof r1.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const n0 = toArithNum(r0.value);
      const n1 = toArithNum(r1.value);
      if (Number.isNaN(n0) || Number.isNaN(n1)) return { status: "ERROR", errorCode: "#VALUE!" };
      // Excel 48-bit unsigned integer domain [0, 2^48 - 1] with exact BigInt bitwise ops!
      const MAX_BIT48 = 281_474_976_710_655;
      if (
        !Number.isFinite(n0) ||
        !Number.isFinite(n1) ||
        n0 < 0 ||
        n1 < 0 ||
        n0 > MAX_BIT48 ||
        n1 > MAX_BIT48 ||
        Math.floor(n0) !== n0 ||
        Math.floor(n1) !== n1
      ) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const b0 = BigInt(n0);
      const b1 = BigInt(n1);
      const baseFn = fn.startsWith("LEGACY.") ? fn.slice(7) : fn;
      const res = baseFn === "BITAND" ? b0 & b1 : baseFn === "BITOR" ? b0 | b1 : b0 ^ b1;
      return { status: "OK", value: Number(res) };
    }
    case "BETA.DIST":
    case "LEGACY.BETA.DIST":
    case "BETA.DIST.LT":
    case "BETADIST":
    case "LEGACY.BETADIST": {
      const isNew = fn === "BETA.DIST" || fn === "LEGACY.BETA.DIST";
      const isLegacyBeta = fn === "LEGACY.BETADIST";
      const isBetaLt = fn === "BETA.DIST.LT";
      // RT45-09: ODF OpenFormula LEGACY.BETADIST accepts 3..6 args with optional 6th Cumulative = TRUE; BETA.DIST.LT accepts 3..5 args (left-tail CDF)!
      if (isNew ? args.length < 4 || args.length > 6 : isLegacyBeta ? args.length < 3 || args.length > 6 : args.length < 3 || args.length > 5) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if ((isBetaLt || fn === "LEGACY.BETA.DIST") && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg" || args[2]!.kind === "empty_arg" || (fn === "LEGACY.BETA.DIST" && args[3]!.kind === "empty_arg"))) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const evals = args.map((a) => (a.kind === "empty_arg" ? { status: "OK" as const, value: null } : evaluateAst(a, ctx)));
      for (const r of evals) if (r.status !== "OK") return r;
      if (
        (isLegacyBeta || isBetaLt) &&
        [0, 1, 2, 3, 4].some((idx) => args[idx] && args[idx]!.kind !== "empty_arg" && typeof evals[idx]!.value === "boolean")
      ) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (
        fn === "LEGACY.BETA.DIST" &&
        [0, 1, 2, 4, 5].some((idx) => args[idx] && args[idx]!.kind !== "empty_arg" && typeof evals[idx]!.value === "boolean")
      ) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const x = toArithNum(evals[0]!.value);
      const alpha = toArithNum(evals[1]!.value);
      const beta = toArithNum(evals[2]!.value);
      const cum = isNew
        ? toExcelBoolFlag(evals[3]!.value)
        : isLegacyBeta && args[5] && args[5]!.kind !== "empty_arg"
          ? toExcelBoolFlag(evals[5]!.value)
          : true;
      const aIdx = isNew ? 4 : 3;
      const bIdx = isNew ? 5 : 4;
      // RT16-13: Only omitted (empty_arg) [A],[B] default to 0,1 — blank cell refs coerce to 0!
      const A = args[aIdx] && args[aIdx]!.kind !== "empty_arg" ? toArithNum(evals[aIdx]!.value) : 0;
      const B = args[bIdx] && args[bIdx]!.kind !== "empty_arg" ? toArithNum(evals[bIdx]!.value) : 1;
      if ([x, alpha, beta, A, B].some((v) => Number.isNaN(v)) || cum === null) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (
        ![x, alpha, beta, A, B].every(Number.isFinite) ||
        alpha <= 0 ||
        beta <= 0 ||
        A >= B ||
        x < A ||
        x > B
      ) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      // RT89-06: Overflow-safe span scaling when B - A overflows float64 (e.g. A=-1e308, B=1e308)!
      const rawSpan = B - A;
      const halfSpan = B / 2 - A / 2;
      const u = Number.isFinite(rawSpan) ? (x - A) / rawSpan : (x / 2 - A / 2) / halfSpan;
      const logSpan = Number.isFinite(rawSpan) ? Math.log(rawSpan) : Math.log(halfSpan) + Math.LN2;
      if (cum) {
        return { status: "OK", value: betaInc(alpha, beta, u) };
      }
      if (u === 0) {
        if (alpha === 1) return { status: "OK", value: Number.isFinite(rawSpan) ? beta / rawSpan : (beta / 2) / halfSpan };
        if (alpha > 1) return { status: "OK", value: 0 };
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      if (u === 1) {
        if (beta === 1) return { status: "OK", value: Number.isFinite(rawSpan) ? alpha / rawSpan : (alpha / 2) / halfSpan };
        if (beta > 1) return { status: "OK", value: 0 };
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      // RT16-02: Cancellation-free large-(alpha, beta) log Beta PDF via exact Stirling/mode formula!
      const logPdf = logBetaPdf(alpha, beta, u) - logSpan;
      if (logPdf < -745) return { status: "OK", value: 0 };
      const out = Math.exp(logPdf);
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "T.DIST":
    case "T.DIST.LT":
    case "T.DIST.2T":
    case "T.DIST.RT":
    case "TDIST":
    case "LEGACY.TDIST": {
      if (fn === "T.DIST" || fn === "TDIST" || fn === "LEGACY.TDIST") {
        if (args.length !== 3) return { status: "ERROR", errorCode: "#VALUE!" };
      } else {
        if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (fn === "T.DIST.LT" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const evals = args.map((a) => evaluateAst(a, ctx));
      for (const r of evals) if (r.status !== "OK") return r;
      if (fn === "T.DIST.LT" && (typeof evals[0]!.value === "boolean" || typeof evals[1]!.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const x = toArithNum(evals[0]!.value);
      const rawDf = toArithNum(evals[1]!.value);
      if (Number.isNaN(x) || Number.isNaN(rawDf)) return { status: "ERROR", errorCode: "#VALUE!" };
      const tDfMaxFail = fn === "LEGACY.TDIST" ? rawDf >= 1e10 : rawDf > 1e10;
      if (!Number.isFinite(x) || !Number.isFinite(rawDf) || rawDf < 1 || tDfMaxFail) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const df = Math.trunc(rawDf);
      if (fn === "T.DIST" || fn === "T.DIST.LT") {
        const cum = fn === "T.DIST.LT" ? true : toExcelBoolFlag(evals[2]!.value);
        if (cum === null) return { status: "ERROR", errorCode: "#VALUE!" };
        if (!cum) return { status: "OK", value: studentTPdf(x, df) };
        const rt = studentTRt(Math.abs(x), df);
        return { status: "OK", value: x >= 0 ? 1 - rt : rt };
      }
      if (fn === "T.DIST.RT") {
        const rt = studentTRt(Math.abs(x), df);
        return { status: "OK", value: x >= 0 ? rt : 1 - rt };
      }
      if (fn === "T.DIST.2T") {
        if (x < 0) return { status: "ERROR", errorCode: "#NUM!" };
        return { status: "OK", value: Math.min(1, 2 * studentTRt(x, df)) };
      }
      // Legacy TDIST(x, df, tails)
      if (x < 0) return { status: "ERROR", errorCode: "#NUM!" };
      const rawTails = toArithNum(evals[2]!.value);
      if (Number.isNaN(rawTails)) return { status: "ERROR", errorCode: "#VALUE!" };
      const tails = Math.trunc(rawTails);
      if (tails !== 1 && tails !== 2) return { status: "ERROR", errorCode: "#NUM!" };
      const rt = studentTRt(x, df);
      return { status: "OK", value: tails === 1 ? rt : Math.min(1, 2 * rt) };
    }
    case "T.INV":
    case "T.INV.LT":
    case "T.INV.2T":
    case "TINV":
    case "LEGACY.TINV": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      const r1 = evaluateAst(args[1]!, ctx);
      if (r1.status !== "OK") return r1;
      // RT43-05: Reject boolean arguments on T.INV / T.INV.LT / T.INV.2T / TINV / LEGACY.TINV with #VALUE!
      if (typeof r0.value === "boolean" || typeof r1.value === "boolean") {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const p = toArithNum(r0.value);
      const rawDf = toArithNum(r1.value);
      if (Number.isNaN(p) || Number.isNaN(rawDf)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(p) || !Number.isFinite(rawDf) || rawDf < 1 || rawDf > 1e10) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const df = Math.trunc(rawDf);
      if (fn === "T.INV" || fn === "T.INV.LT") {
        if (p <= 0 || p >= 1) return { status: "ERROR", errorCode: "#NUM!" };
        if (p === 0.5) return { status: "OK", value: 0 };
        const q = p < 0.5 ? p : 1 - p;
        const t = studentTInvRt(q, df);
        if (!Number.isFinite(t)) return { status: "ERROR", errorCode: "#NUM!" };
        return { status: "OK", value: p < 0.5 ? -t : t };
      }
      // T.INV.2T / TINV
      if (p <= 0 || p > 1) return { status: "ERROR", errorCode: "#NUM!" };
      if (p === 1) return { status: "OK", value: 0 };
      const t = studentTInvRt(p / 2, df);
      return Number.isFinite(t) ? { status: "OK", value: t } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "CONFIDENCE.T":
    case "LEGACY.CONFIDENCE.T": {
      if (args.length !== 3) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.CONFIDENCE.T" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const evals = args.map((a) => evaluateAst(a, ctx));
      for (const r of evals) if (r.status !== "OK") return r;
      if (fn === "LEGACY.CONFIDENCE.T" && evals.some((r) => typeof r.value === "boolean")) return { status: "ERROR", errorCode: "#VALUE!" };
      const alpha = toArithNum(evals[0]!.value);
      const sd = toArithNum(evals[1]!.value);
      const rawSize = toArithNum(evals[2]!.value);
      if ([alpha, sd, rawSize].some((v) => Number.isNaN(v))) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(alpha) || !Number.isFinite(sd) || !Number.isFinite(rawSize) || alpha <= 0 || alpha >= 1 || sd <= 0 || rawSize < 1) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const size = Math.trunc(rawSize);
      if (size === 1) return { status: "ERROR", errorCode: "#DIV/0!" };
      const tCrit = studentTInvRt(alpha / 2, size - 1);
      const out = (tCrit * sd) / Math.sqrt(size);
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "F.DIST":
    case "LEGACY.F.DIST":
    case "F.DIST.LT":
    case "F.DIST.RT":
    case "LEGACY.F.DIST.RT":
    case "FDIST":
    case "LEGACY.FDIST": {
      const hasCum = fn === "F.DIST" || fn === "LEGACY.F.DIST";
      if (args.length !== (hasCum ? 4 : 3)) return { status: "ERROR", errorCode: "#VALUE!" };
      if ((fn === "F.DIST.LT" || fn === "LEGACY.F.DIST" || fn === "LEGACY.F.DIST.RT") && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const evals = args.map((a) => evaluateAst(a, ctx));
      for (const r of evals) if (r.status !== "OK") return r;
      if ((fn === "F.DIST.LT" || fn === "LEGACY.F.DIST" || fn === "LEGACY.F.DIST.RT") && [0, 1, 2].some((idx) => typeof evals[idx]!.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const x = toArithNum(evals[0]!.value);
      const rawD1 = toArithNum(evals[1]!.value);
      const rawD2 = toArithNum(evals[2]!.value);
      const cum = hasCum ? toExcelBoolFlag(evals[3]!.value) : true;
      if ([x, rawD1, rawD2].some((v) => Number.isNaN(v)) || cum === null) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const fDfMaxFail = fn === "LEGACY.FDIST" ? rawD1 >= 1e10 || rawD2 >= 1e10 : rawD1 > 1e10 || rawD2 > 1e10;
      if (!Number.isFinite(x) || !Number.isFinite(rawD1) || !Number.isFinite(rawD2) || x < 0 || rawD1 < 1 || rawD2 < 1 || fDfMaxFail) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const d1 = Math.trunc(rawD1);
      const d2 = Math.trunc(rawD2);
      if (fn === "F.DIST.RT" || fn === "LEGACY.F.DIST.RT" || fn === "FDIST" || fn === "LEGACY.FDIST") {
        if (x === 0) return { status: "OK", value: 1 };
        const z = d2 / (d2 + d1 * x);
        return { status: "OK", value: betaInc(d2 / 2, d1 / 2, z) };
      }
      if (cum) {
        if (x === 0) return { status: "OK", value: 0 };
        const d1x = d1 * x;
        const u = Number.isFinite(d1x) ? d1x / (d1x + d2) : 1;
        return { status: "OK", value: betaInc(d1 / 2, d2 / 2, u) };
      }
      // F.DIST PDF
      if (x === 0) {
        if (d1 === 2) return { status: "OK", value: 1 };
        if (d1 > 2) return { status: "OK", value: 0 };
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const h1 = d1 / 2;
      const h2 = d2 / 2;
      const logB = gammaLnLanczos(h1) + gammaLnLanczos(h2) - gammaLnLanczos(h1 + h2);
      const logDenom = d1 * x > 1e150 ? Math.log(d1) + Math.log(x) : Math.log(d1 * x + d2);
      const logPdf = h1 * Math.log(d1) + h2 * Math.log(d2) + (h1 - 1) * Math.log(x) - (h1 + h2) * logDenom - logB;
      if (logPdf < -745) return { status: "OK", value: 0 };
      const out = Math.exp(logPdf);
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "HYPGEOM.DIST":
    case "LEGACY.HYPGEOM.DIST":
    case "HYPGEOM.DIST.LT":
    case "HYPGEOMDIST":
    case "LEGACY.HYPGEOMDIST": {
      const isNew = fn === "HYPGEOM.DIST" || fn === "LEGACY.HYPGEOM.DIST";
      const isHypLt = fn === "HYPGEOM.DIST.LT";
      const isLegacyHyp = fn === "LEGACY.HYPGEOMDIST";
      // RT45-09: ODF OpenFormula LEGACY.HYPGEOMDIST allows optional 5th Cumulative arg defaulting to FALSE; HYPGEOM.DIST.LT takes 4 args (left-tail CDF)!
      if (isNew ? args.length !== 5 : isLegacyHyp ? args.length < 4 || args.length > 5 : args.length !== 4) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if ((isHypLt || fn === "LEGACY.HYPGEOM.DIST") && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const evals = args.map((a) => (a.kind === "empty_arg" ? { status: "OK" as const, value: null } : evaluateAst(a, ctx)));
      for (const r of evals) if (r.status !== "OK") return r;
      if ((isLegacyHyp || isHypLt || fn === "LEGACY.HYPGEOM.DIST") && [0, 1, 2, 3].some((idx) => typeof evals[idx]!.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const rk = toArithNum(evals[0]!.value);
      const rn = toArithNum(evals[1]!.value);
      const rM = toArithNum(evals[2]!.value);
      const rN = toArithNum(evals[3]!.value);
      const cum = isHypLt
        ? true
        : isNew
          ? toExcelBoolFlag(evals[4]!.value)
          : isLegacyHyp && args[4] && args[4]!.kind !== "empty_arg"
            ? toExcelBoolFlag(evals[4]!.value)
            : false;
      if ([rk, rn, rM, rN].some((v) => Number.isNaN(v)) || cum === null) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (![rk, rn, rM, rN].every(Number.isFinite)) return { status: "ERROR", errorCode: "#NUM!" };
      // RT91-13: Reject negative rk (e.g. -0.5) and <1 sample/pop sizes BEFORE Math.trunc!
      if (rk < 0 || rn < 1 || rM < 1 || rN < 1) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const k = Math.trunc(rk);
      const n = Math.trunc(rn);
      const M = Math.trunc(rM);
      const N = Math.trunc(rN);
      const kMin = Math.max(0, n + M - N);
      const kMax = Math.min(n, M);
      if (N <= 0 || n <= 0 || n > N || M <= 0 || M > N || k < 0 || k > kMax || k < kMin) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const logC = (a: number, b: number) =>
        b === 0 || b === a ? 0 : gammaLnLanczos(a + 1) - gammaLnLanczos(b + 1) - gammaLnLanczos(a - b + 1);
      const pmf = (j: number) => Math.min(1, Math.max(0, Math.exp(logC(M, j) + logC(N - M, n - j) - logC(N, n))));
      if (!cum) return { status: "OK", value: pmf(k) };
      if (k === kMax) return { status: "OK", value: 1 };
      if (k - kMin > 100_000 && kMax - k > 100_000) {
        return { status: "UNSUPPORTED", reason: "HYPGEOM.DIST cumulative range exceeds 100,000 safety cap." };
      }
      if (k - kMin <= kMax - k) {
        let acc = 0;
        for (let j = kMin; j <= k; j++) acc += pmf(j);
        return { status: "OK", value: Math.min(1, Math.max(0, acc)) };
      }
      let tail = 0;
      for (let j = k + 1; j <= kMax; j++) tail += pmf(j);
      return { status: "OK", value: Math.min(1, Math.max(0, 1 - tail)) };
    }
    case "NEGBINOM.DIST":
    case "LEGACY.NEGBINOM.DIST":
    case "NEGBINOM.DIST.LT":
    case "NEGBINOMDIST":
    case "LEGACY.NEGBINOMDIST": {
      const isNew = fn === "NEGBINOM.DIST" || fn === "LEGACY.NEGBINOM.DIST";
      const isNbLt = fn === "NEGBINOM.DIST.LT";
      if (args.length !== (isNew ? 4 : 3)) return { status: "ERROR", errorCode: "#VALUE!" };
      if ((isNbLt || fn === "LEGACY.NEGBINOM.DIST") && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const evals = args.map((a) => evaluateAst(a, ctx));
      for (const r of evals) if (r.status !== "OK") return r;
      if ((fn === "LEGACY.NEGBINOMDIST" || fn === "LEGACY.NEGBINOM.DIST" || isNbLt) && [0, 1, 2].some((idx) => typeof evals[idx]!.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const rf = toArithNum(evals[0]!.value);
      const rs = toArithNum(evals[1]!.value);
      const p = toArithNum(evals[2]!.value);
      const cum = isNbLt ? true : isNew ? toExcelBoolFlag(evals[3]!.value) : false;
      if ([rf, rs, p].some((v) => Number.isNaN(v)) || cum === null) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(rf) || !Number.isFinite(rs) || !Number.isFinite(p) || rf < 0 || rs < 1 || p <= 0 || p > 1) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const f = Math.trunc(rf);
      const s = Math.trunc(rs);
      if (p === 1) return { status: "OK", value: cum ? 1 : f === 0 ? 1 : 0 };
      // Exact O(1) Negative Binomial CDF via regularized incomplete beta I_p(s, f + 1)!
      if (cum) return { status: "OK", value: betaInc(s, f + 1, p) };
      const logP =
        gammaLnLanczos(f + s) -
        gammaLnLanczos(s) -
        gammaLnLanczos(f + 1) +
        s * Math.log(p) +
        f * Math.log1p(-p);
      if (logP < -745) return { status: "OK", value: 0 };
      return { status: "OK", value: Math.min(1, Math.max(0, Math.exp(logP))) };
    }
    // ── v2.7.0: 29 NEW INSTITUTIONAL EXCEL FUNCTIONS (231 -> 260 FUNCTIONS — PAST 250!!) ──
    case "CHISQ.INV":
    case "LEGACY.CHISQ.INV":
    case "CHISQ.INV.LT":
    case "CHISQINV":
    case "CHISQ.INV.RT":
    case "LEGACY.CHISQ.INV.RT":
    case "LEGACY.CHIINV":
    case "CHIINV": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if ((fn === "LEGACY.CHISQ.INV" || fn === "LEGACY.CHISQ.INV.RT") && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      const r1 = evaluateAst(args[1]!, ctx);
      if (r1.status !== "OK") return r1;
      // RT43-05: Reject boolean arguments on T.INV / T.INV.2T / TINV / LEGACY.TINV with #VALUE!
      if (typeof r0.value === "boolean" || typeof r1.value === "boolean") {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const p = toArithNum(r0.value);
      const rawDf = toArithNum(r1.value);
      if (Number.isNaN(p) || Number.isNaN(rawDf)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(p) || !Number.isFinite(rawDf) || rawDf < 1 || rawDf > 1e10) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const df = Math.trunc(rawDf);
      const isRt = fn === "CHISQ.INV.RT" || fn === "LEGACY.CHISQ.INV.RT" || fn === "CHIINV" || fn === "LEGACY.CHIINV";
      if (isRt) {
        if (p <= 0 || p > 1) return { status: "ERROR", errorCode: "#NUM!" };
        if (p === 1) return { status: "OK", value: 0 };
        const x = 2 * gammaInvTail(p, df / 2, true);
        return Number.isFinite(x) ? { status: "OK", value: x } : { status: "ERROR", errorCode: "#NUM!" };
      }
      if (p < 0 || p >= 1) return { status: "ERROR", errorCode: "#NUM!" };
      if (p === 0) return { status: "OK", value: 0 };
      const x = 2 * gammaInvTail(p, df / 2, false);
      return Number.isFinite(x) ? { status: "OK", value: x } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "GAMMA.INV":
    case "LEGACY.GAMMA.INV":
    case "GAMMAINV":
    case "LEGACY.GAMMAINV": {
      if (args.length !== 3) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.GAMMA.INV" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const evals = args.map((a) => evaluateAst(a, ctx));
      for (const r of evals) if (r.status !== "OK") return r;
      if (evals.some((r) => typeof r.value === "boolean")) return { status: "ERROR", errorCode: "#VALUE!" };
      const p = toArithNum(evals[0]!.value);
      const alpha = toArithNum(evals[1]!.value);
      const beta = toArithNum(evals[2]!.value);
      if ([p, alpha, beta].some((v) => Number.isNaN(v))) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(p) || !Number.isFinite(alpha) || !Number.isFinite(beta) || p < 0 || p >= 1 || alpha <= 0 || beta <= 0) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      if (p === 0) return { status: "OK", value: 0 };
      const out = beta * gammaInvTail(p, alpha, false);
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "BETA.INV":
    case "LEGACY.BETA.INV":
    case "BETAINV":
    case "LEGACY.BETAINV": {
      if (args.length < 3 || args.length > 5) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.BETA.INV" && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg" || args[2]!.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const evals = args.map((a) => (a.kind === "empty_arg" ? { status: "OK" as const, value: null } : evaluateAst(a, ctx)));
      for (const r of evals) if (r.status !== "OK") return r;
      if (evals.some((r) => typeof r.value === "boolean")) return { status: "ERROR", errorCode: "#VALUE!" };
      const p = toArithNum(evals[0]!.value);
      const alpha = toArithNum(evals[1]!.value);
      const beta = toArithNum(evals[2]!.value);
      const A = args[3] && args[3]!.kind !== "empty_arg" ? toArithNum(evals[3]!.value) : 0;
      const B = args[4] && args[4]!.kind !== "empty_arg" ? toArithNum(evals[4]!.value) : 1;
      if ([p, alpha, beta, A, B].some((v) => Number.isNaN(v))) return { status: "ERROR", errorCode: "#VALUE!" };
      if (![p, alpha, beta, A, B].every(Number.isFinite) || alpha <= 0 || beta <= 0 || A >= B) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      // RT45-09: ODF OpenFormula LEGACY.BETAINV defines closed interval [0, 1] (0->A, 1->B), whereas Excel BETA.INV/BETAINV rejects 0/1 with #NUM!!
      if (fn === "LEGACY.BETAINV") {
        if (p < 0 || p > 1) return { status: "ERROR", errorCode: "#NUM!" };
        if (p === 0) return { status: "OK", value: A };
        if (p === 1) return { status: "OK", value: B };
      } else if (p <= 0 || p >= 1) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const u = betaInv(p, alpha, beta);
      // RT89-06: Overflow-safe interpolation A*(1-u) + B*u when B - A overflows float64 (e.g. A=-1e308, B=1e308)!
      const span = B - A;
      const out = Number.isFinite(span) ? A + u * span : A * (1 - u) + B * u;
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "F.INV":
    case "LEGACY.F.INV":
    case "F.INV.LT":
    case "F.INV.RT":
    case "LEGACY.F.INV.RT":
    case "FINV":
    case "LEGACY.FINV": {
      if (args.length !== 3) return { status: "ERROR", errorCode: "#VALUE!" };
      if ((fn === "LEGACY.F.INV" || fn === "LEGACY.F.INV.RT") && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const evals = args.map((a) => evaluateAst(a, ctx));
      for (const r of evals) if (r.status !== "OK") return r;
      // RT50-16: Consistent strict boolean rejection across all F.INV* / FINV variants (matches T.INV & CHISQ.INV)
      if (evals.some((r) => typeof r.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const p = toArithNum(evals[0]!.value);
      const rawD1 = toArithNum(evals[1]!.value);
      const rawD2 = toArithNum(evals[2]!.value);
      if ([p, rawD1, rawD2].some((v) => Number.isNaN(v))) return { status: "ERROR", errorCode: "#VALUE!" };
      // RT34-12: ODF 1.3 OpenFormula §6.18.25 defines LEGACY.FINV(1; d1; d2) = 0 (domain 0 < p <= 1), while Excel FINV/F.INV.RT require 0 < p < 1!
      const pUpperInvalid = fn === "LEGACY.FINV" ? p > 1 : p >= 1;
      const finvDfMaxFail = fn === "LEGACY.FINV" ? rawD1 >= 1e10 || rawD2 >= 1e10 : rawD1 > 1e10 || rawD2 > 1e10;
      if (!Number.isFinite(p) || !Number.isFinite(rawD1) || !Number.isFinite(rawD2) || p <= 0 || pUpperInvalid || rawD1 < 1 || rawD2 < 1 || finvDfMaxFail) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      if (fn === "LEGACY.FINV" && p === 1) return { status: "OK", value: 0 };
      const d1 = Math.trunc(rawD1);
      const d2 = Math.trunc(rawD2);
      // RT17-03: Flip F.INV(p > 0.5) -> F.INV.RT(1 - p) to eliminate 1 - u cancellation!
      const isRt = fn === "F.INV.RT" || fn === "LEGACY.F.INV.RT" || fn === "FINV" || fn === "LEGACY.FINV";
      const solveRt = isRt ? p <= 0.5 : p > 0.5;
      const tailP = isRt ? (p <= 0.5 ? p : 1 - p) : p > 0.5 ? 1 - p : p;
      let out: number;
      if (solveRt) {
        // Right-tail P(F >= x) = I_z(d2/2, d1/2) where z = d2 / (d2 + d1*x) -> x = (d2/d1) * (1 - z)/z!
        const z = betaInv(tailP, d2 / 2, d1 / 2);
        if (z <= 0) return { status: "ERROR", errorCode: "#NUM!" };
        out = (d2 / d1) * ((1 - z) / z);
      } else {
        const u = betaInv(tailP, d1 / 2, d2 / 2);
        if (u >= 1) return { status: "ERROR", errorCode: "#NUM!" };
        out = (d2 / d1) * (u / (1 - u));
      }
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "BINOM.INV":
    case "LEGACY.BINOM.INV":
    case "CRITBINOM":
    case "LEGACY.CRITBINOM": {
      if (args.length !== 3) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.BINOM.INV" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const evals = args.map((a) => evaluateAst(a, ctx));
      for (const r of evals) if (r.status !== "OK") return r;
      if ((fn === "LEGACY.CRITBINOM" || fn === "LEGACY.BINOM.INV") && evals.some((r) => typeof r.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const rawN = toArithNum(evals[0]!.value);
      const p = toArithNum(evals[1]!.value);
      const alpha = toArithNum(evals[2]!.value);
      if ([rawN, p, alpha].some((v) => Number.isNaN(v))) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(rawN) || !Number.isFinite(p) || !Number.isFinite(alpha) || rawN < 0 || p < 0 || p > 1) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const n = Math.trunc(rawN);
      // RT46-09: ODF 1.3 OpenFormula LEGACY.CRITBINOM allows closed [0, 1] alpha (0 -> 0, 1 -> n), while Excel BINOM.INV/CRITBINOM requires (0, 1)!
      if (fn === "LEGACY.CRITBINOM") {
        if (alpha < 0 || alpha > 1) return { status: "ERROR", errorCode: "#NUM!" };
        if (alpha === 0) return { status: "OK", value: 0 };
        if (alpha === 1) return { status: "OK", value: n };
      } else if (alpha <= 0 || alpha >= 1) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      if (n === 0 || p === 0) return { status: "OK", value: 0 };
      if (p === 1) return { status: "OK", value: n };
      // RT17-04: Exact discrete binomial recurrence for n <= 2000 (ZERO Lanczos ULP drift on dyadic boundaries like 56/1024!)
      if (n <= 2000) {
        const q = 1 - p;
        let pmf = Math.pow(q, n);
        if (pmf > 0) {
          let cdf = pmf;
          if (cdf >= alpha) return { status: "OK", value: 0 };
          const ratio = p / q;
          for (let k = 0; k < n; k++) {
            pmf = (pmf * (n - k) * ratio) / (k + 1);
            cdf += pmf;
            if (cdf >= alpha) return { status: "OK", value: k + 1 };
          }
          return { status: "OK", value: n };
        }
      }
      // O(log n) exact binary search using P(X <= k) = I_{1-p}(n - k, k + 1) for huge n!
      let lo = 0;
      let hi = n;
      while (lo < hi) {
        const mid = Math.floor((lo + hi) / 2);
        const cdf = betaInc(n - mid, mid + 1, 1 - p);
        if (cdf >= alpha) hi = mid;
        else lo = mid + 1;
      }
      return { status: "OK", value: lo };
    }
    case "CHISQ.TEST":
    case "LEGACY.CHISQ.TEST":
    case "CHITEST":
    case "LEGACY.CHITEST": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.CHISQ.TEST" && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const aShape = collectPairedArrayShape(args[0]!, ctx);
      if (aShape.status !== "OK") return aShape;
      const eShape = collectPairedArrayShape(args[1]!, ctx);
      if (eShape.status !== "OK") return eShape;
      if (aShape.rows !== eShape.rows || aShape.cols !== eShape.cols) return { status: "ERROR", errorCode: "#N/A" };
      const df = aShape.rows > 1 && aShape.cols > 1 ? (aShape.rows - 1) * (aShape.cols - 1) : aShape.rows * aShape.cols - 1;
      if (df < 1) return { status: "ERROR", errorCode: "#N/A" };
      let chi2 = 0;
      for (let i = 0; i < aShape.values.length; i++) {
        const av = aShape.values[i];
        const ev = eShape.values[i];
        // RT17-15: Reject blank/text/boolean cells inside paired CHISQ.TEST ranges instead of silently shrinking pairs with stale df!
        if (typeof av !== "number" || typeof ev !== "number") return { status: "ERROR", errorCode: "#VALUE!" };
        if (ev === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
        if (ev < 0) return { status: "ERROR", errorCode: "#NUM!" };
        const d = av - ev;
        chi2 += (d * d) / ev;
      }
      if (!Number.isFinite(chi2)) return { status: "OK", value: 0 };
      return { status: "OK", value: gammaQ(df / 2, chi2 / 2) };
    }
    case "ACCRINT":
    case "ACCRINT_ADD":
    case "LEGACY.ACCRINT": {
      // ACCRINT(issue, first_interest, settlement, rate, par, frequency, [basis], [calc_method])
      if (args.length < 6 || args.length > 8) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.ACCRINT" && args.slice(0, 6).some((a) => a.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const evals = args.map((a) => (a.kind === "empty_arg" ? { status: "OK" as const, value: null } : evaluateAst(a, ctx)));
      for (const r of evals) if (r.status !== "OK") return r;
      if (fn === "LEGACY.ACCRINT" && evals.slice(0, 7).some((e) => typeof e.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const issueRaw = parseExcelDateArg(evals[0]!.value);
      const firstIntRaw = parseExcelDateArg(evals[1]!.value);
      const settleRaw = parseExcelDateArg(evals[2]!.value);
      const rate = toArithNum(evals[3]!.value);
      const par = toArithNum(evals[4]!.value);
      const rawFreq = toArithNum(evals[5]!.value);
      const rawBasis = args[6] && args[6]!.kind !== "empty_arg" ? toArithNum(evals[6]!.value) : 0;
      const calcMethod = args[7] && args[7]!.kind !== "empty_arg" ? toExcelBoolFlag(evals[7]!.value) : true;
      if (
        [issueRaw, firstIntRaw, settleRaw, rate, par, rawFreq, rawBasis].some((v) => Number.isNaN(v)) ||
        calcMethod === null
      ) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const issue = Math.trunc(issueRaw);
      const firstInt = Math.trunc(firstIntRaw);
      const settle = Math.trunc(settleRaw);
      const freq = Math.trunc(rawFreq);
      const basis = Math.trunc(rawBasis);
      if (
        issue < 0 ||
        firstInt < 0 ||
        settle < 0 ||
        issue >= settle ||
        firstInt < issue ||
        rate <= 0 ||
        par <= 0 ||
        (freq !== 1 && freq !== 2 && freq !== 4) ||
        basis < 0 ||
        basis > 4
      ) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      // Verified against LIVE LibreOffice Calc & Microsoft Excel (`B278 = 14.794520547945204`):
      // Both Excel and Calc compute ACCRINT across all bases 0..4 via `par * rate * YEARFRAC(startDate, settle, basis)`!
      const startDate = !calcMethod && settle > firstInt ? firstInt : issue;
      const yf = computeExcelYearFrac(startDate, settle, basis);
      if (yf === null || !Number.isFinite(yf)) return { status: "ERROR", errorCode: "#NUM!" };
      return { status: "OK", value: par * rate * yf };
    }
    case "MODE":
    case "LEGACY.MODE":
    case "MODE.SNGL":
    case "LEGACY.MODE.SNGL": {
      if (args.length < 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.MODE.SNGL" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const nums: number[] = [];
      for (const arg of args) {
        if (arg.kind === "empty_arg") continue;
        // RT46-08 + RT46-09: Handle single-cell `ref` & unwrap VSTACK/matrices, reject direct boolean on LEGACY.MODE*!
        if (arg.kind === "range" || arg.kind === "ref") {
          const cells = collectRangeCells(arg, ctx);
          if (cells.status !== "OK") return { status: cells.status, errorCode: cells.errorCode, reason: cells.reason };
          for (const v of cells.values) if (typeof v === "number" && Number.isFinite(v)) nums.push(v);
        } else {
          const r = evaluateAst(arg, ctx);
          if (r.status !== "OK") return r;
          if (r.matrix) {
            if (r.matrixErrors) {
              const firstErr = Object.values(r.matrixErrors)[0];
              if (firstErr) return { status: "ERROR", errorCode: firstErr };
            }
            for (const row of r.matrix) {
              for (const v of row) if (typeof v === "number" && Number.isFinite(v)) nums.push(v);
            }
          } else {
            if ((fn === "LEGACY.MODE" || fn === "LEGACY.MODE.SNGL") && typeof r.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
            const n = toArithNum(r.value);
            if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
            if (Number.isFinite(n)) nums.push(n);
          }
        }
      }
      // RT17-13: Two-pass over insertion-ordered Map so ties return the FIRST value encountered in input order!
      const counts = new Map<number, number>();
      let maxCount = 0;
      for (const n of nums) {
        const key = n === 0 ? 0 : n;
        const c = (counts.get(key) ?? 0) + 1;
        counts.set(key, c);
        if (c > maxCount) maxCount = c;
      }
      if (maxCount < 2) return { status: "ERROR", errorCode: "#N/A" };
      for (const [val, c] of counts.entries()) {
        if (c === maxCount) return { status: "OK", value: val };
      }
      return { status: "ERROR", errorCode: "#N/A" };
    }
    case "RANK.AVG":
    case "LEGACY.RANK.AVG": {
      if (args.length < 2 || args.length > 3) return { status: "ERROR", errorCode: "#VALUE!" };
      if (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.RANK.AVG" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const isLegacyRa = fn === "LEGACY.RANK.AVG";
      const targetRes = evaluateAst(args[0]!, ctx);
      if (targetRes.status !== "OK") return targetRes;
      if (isLegacyRa && typeof targetRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const target = toArithNum(targetRes.value);
      if (Number.isNaN(target)) return { status: "ERROR", errorCode: "#VALUE!" };
      const nums: number[] = [];
      const a1 = args[1]!;
      if (a1.kind === "range" || a1.kind === "ref") {
        const refCells = collectRangeCells(a1, ctx);
        if (refCells.status !== "OK") return refCells;
        for (const v of refCells.values) if (typeof v === "number" && Number.isFinite(v)) nums.push(v);
      } else {
        const r1 = evaluateAst(a1, ctx);
        if (r1.status !== "OK") return r1;
        if (r1.matrix) {
          if (r1.matrixErrors) {
            const firstErr = Object.values(r1.matrixErrors)[0];
            if (firstErr) return { status: "ERROR", errorCode: firstErr };
          }
          for (const row of r1.matrix) {
            for (const v of row) if (typeof v === "number" && Number.isFinite(v)) nums.push(v);
          }
        } else {
          if (isLegacyRa && typeof r1.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
          const n1 = toArithNum(r1.value);
          if (Number.isNaN(n1)) return { status: "ERROR", errorCode: "#VALUE!" };
          if (Number.isFinite(n1)) nums.push(n1);
        }
      }
      let asc = false;
      if (args[2] && args[2].kind !== "empty_arg") {
        const oRes = evaluateAst(args[2], ctx);
        if (oRes.status !== "OK") return oRes;
        if (isLegacyRa && typeof oRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        const oNum = toArithNum(oRes.value);
        if (Number.isNaN(oNum)) return { status: "ERROR", errorCode: "#VALUE!" };
        asc = oNum !== 0;
      }
      const tol = 1e-14 * Math.max(1, Math.abs(target));
      let ahead = 0;
      let tied = 0;
      for (const n of nums) {
        if (Math.abs(n - target) <= tol) tied++;
        else if (asc ? n < target : n > target) ahead++;
      }
      if (tied === 0) return { status: "ERROR", errorCode: "#N/A" };
      return { status: "OK", value: ahead + (tied + 1) / 2 };
    }
    case "PROB":
    case "LEGACY.PROB": {
      if (args.length < 3 || args.length > 4) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.PROB" && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg" || args[2]!.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const xShape = collectPairedArrayShape(args[0]!, ctx);
      if (xShape.status !== "OK") return xShape;
      const pShape = collectPairedArrayShape(args[1]!, ctx);
      if (pShape.status !== "OK") return pShape;
      // RT17-14: Require exact 2D shape parity (not flattened length)!
      if (xShape.rows !== pShape.rows || xShape.cols !== pShape.cols) return { status: "ERROR", errorCode: "#N/A" };
      if (
        fn === "LEGACY.PROB" &&
        ((xShape.isScalar && typeof xShape.values[0] === "boolean") || (pShape.isScalar && typeof pShape.values[0] === "boolean"))
      ) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const loRes = evaluateAst(args[2]!, ctx);
      if (loRes.status !== "OK") return loRes;
      if (fn === "LEGACY.PROB" && typeof loRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const lo = toArithNum(loRes.value);
      const hiRes = args[3] && args[3].kind !== "empty_arg" ? evaluateAst(args[3], ctx) : loRes;
      if (hiRes.status !== "OK") return hiRes;
      if (fn === "LEGACY.PROB" && typeof hiRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const hi = toArithNum(hiRes.value);
      if (Number.isNaN(lo) || Number.isNaN(hi)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.PROB" && (!Number.isFinite(lo) || !Number.isFinite(hi))) return { status: "ERROR", errorCode: "#NUM!" };
      let pSum = 0;
      let matchSum = 0;
      for (let i = 0; i < xShape.values.length; i++) {
        const xv = xShape.values[i];
        const pv = pShape.values[i];
        if (typeof pv === "number" && (pv < 0 || pv > 1 || !Number.isFinite(pv))) return { status: "ERROR", errorCode: "#NUM!" };
        if (typeof xv !== "number" || typeof pv !== "number") continue;
        pSum += pv;
        if (xv >= lo && xv <= hi) matchSum += pv;
      }
      if (Math.abs(pSum - 1) > 1e-6) return { status: "ERROR", errorCode: "#NUM!" };
      return { status: "OK", value: matchSum };
    }
    case "SKEW.P":
    case "LEGACY.SKEW.P":
    case "SKEWP": {
      if (args.length < 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.SKEW.P" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const nums: number[] = [];
      for (const arg of args) {
        if (arg.kind === "empty_arg") continue;
        if (arg.kind === "range" || arg.kind === "ref") {
          const cells = collectRangeCells(arg, ctx);
          if (cells.status !== "OK") return { status: cells.status, errorCode: cells.errorCode, reason: cells.reason };
          for (const v of cells.values) if (typeof v === "number" && Number.isFinite(v)) nums.push(v);
        } else {
          const r = evaluateAst(arg, ctx);
          if (r.status !== "OK") return r;
          if (r.matrix) {
            if (r.matrixErrors) {
              const firstErr = Object.values(r.matrixErrors)[0];
              if (firstErr) return { status: "ERROR", errorCode: firstErr };
            }
            for (const row of r.matrix) {
              for (const v of row) if (typeof v === "number" && Number.isFinite(v)) nums.push(v);
            }
          } else {
            if (fn === "LEGACY.SKEW.P" && typeof r.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
            const n = toArithNum(r.value);
            if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
            if (Number.isFinite(n)) nums.push(n);
          }
        }
      }
      if (nums.length < 3) return { status: "ERROR", errorCode: "#DIV/0!" };
      let scale = 0;
      for (const v of nums) scale = Math.max(scale, Math.abs(v));
      if (scale === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
      let mean = 0;
      for (const v of nums) mean += v / scale;
      mean /= nums.length;
      let m2 = 0;
      let m3 = 0;
      for (const v of nums) {
        const d = v / scale - mean;
        m2 += d * d;
        m3 += d * d * d;
      }
      const sdP = Math.sqrt(m2 / nums.length);
      if (sdP === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
      return { status: "OK", value: m3 / (nums.length * sdP * sdP * sdP) };
    }
    case "ERF":
    case "ERF_ADD":
    case "LEGACY.ERF":
    case "ERF.PRECISE":
    case "LEGACY.ERF.PRECISE": {
      if ((fn === "ERF.PRECISE" || fn === "LEGACY.ERF.PRECISE") ? args.length !== 1 : args.length < 1 || args.length > 2) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if ((fn === "LEGACY.ERF" || fn === "LEGACY.ERF.PRECISE") && (args[0]!.kind === "empty_arg" || (args[1] && args[1].kind === "empty_arg"))) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      if (typeof r0.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const x0 = toArithNum(r0.value);
      if (Number.isNaN(x0)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(x0)) return { status: "ERROR", errorCode: "#NUM!" };
      const erfOne = (x: number): number => {
        if (Math.abs(x) < 1e-4) {
          const x2 = x * x;
          return (2 / Math.sqrt(Math.PI)) * x * (1 - x2 / 3 + (x2 * x2) / 10 - (x2 * x2 * x2) / 42);
        }
        return x >= 0 ? 1 - erfcCody(x) : -(1 - erfcCody(-x));
      };
      if (args.length === 1 || args[1]!.kind === "empty_arg") {
        return { status: "OK", value: erfOne(x0) };
      }
      const r1 = evaluateAst(args[1]!, ctx);
      if (r1.status !== "OK") return r1;
      if (typeof r1.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const x1 = toArithNum(r1.value);
      if (Number.isNaN(x1)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(x1)) return { status: "ERROR", errorCode: "#NUM!" };
      return { status: "OK", value: erfOne(x1) - erfOne(x0) };
    }
    case "ERFC":
    case "ERFC_ADD":
    case "LEGACY.ERFC":
    case "ERFC.PRECISE":
    case "LEGACY.ERFC.PRECISE": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if ((fn === "LEGACY.ERFC" || fn === "LEGACY.ERFC.PRECISE") && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      if (typeof r0.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const x = toArithNum(r0.value);
      if (Number.isNaN(x)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(x)) return { status: "ERROR", errorCode: "#NUM!" };
      return { status: "OK", value: x >= 0 ? erfcCody(x) : 2 - erfcCody(-x) };
    }
    case "BITLSHIFT":
    case "LEGACY.BITLSHIFT":
    case "BITRSHIFT":
    case "LEGACY.BITRSHIFT": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn.startsWith("LEGACY.") && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      const r1 = evaluateAst(args[1]!, ctx);
      if (r1.status !== "OK") return r1;
      if (fn.startsWith("LEGACY.") && (typeof r0.value === "boolean" || typeof r1.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const n = toArithNum(r0.value);
      const sh = toArithNum(r1.value);
      if (Number.isNaN(n) || Number.isNaN(sh)) return { status: "ERROR", errorCode: "#VALUE!" };
      const MAX_BIT48 = 281_474_976_710_655;
      if (
        !Number.isFinite(n) ||
        !Number.isFinite(sh) ||
        n < 0 ||
        n > MAX_BIT48 ||
        Math.floor(n) !== n ||
        Math.floor(sh) !== sh ||
        Math.abs(sh) > 53
      ) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const baseFn = fn.startsWith("LEGACY.") ? fn.slice(7) : fn;
      const effLeft = baseFn === "BITLSHIFT" ? sh : -sh;
      if (effLeft >= 0) {
        const res = BigInt(n) << BigInt(effLeft);
        if (res > BigInt(MAX_BIT48)) return { status: "ERROR", errorCode: "#NUM!" };
        return { status: "OK", value: Number(res) };
      }
      return { status: "OK", value: Number(BigInt(n) >> BigInt(-effLeft)) };
    }
    case "BASE":
    case "BASE_ADD":
    case "LEGACY.BASE": {
      if (args.length < 2 || args.length > 3) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.BASE" && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg" || (args[2] && args[2].kind === "empty_arg"))) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      const r1 = evaluateAst(args[1]!, ctx);
      if (r1.status !== "OK") return r1;
      if ((fn === "BASE_ADD" || fn === "LEGACY.BASE") && (typeof r0.value === "boolean" || typeof r1.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const rawN = toArithNum(r0.value);
      const rawRadix = toArithNum(r1.value);
      const rawMinLen =
        args[2] && args[2].kind !== "empty_arg"
          ? (() => {
              const r2 = evaluateAst(args[2]!, ctx);
              if (r2.status !== "OK") return r2;
              if ((fn === "BASE_ADD" || fn === "LEGACY.BASE") && typeof r2.value === "boolean") {
                return { status: "ERROR" as const, errorCode: "#VALUE!" };
              }
              return toArithNum(r2.value);
            })()
          : 0;
      if (typeof rawMinLen === "object") return rawMinLen;
      if (Number.isNaN(rawN) || Number.isNaN(rawRadix) || Number.isNaN(rawMinLen)) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const n = Math.trunc(rawN);
      const radix = Math.trunc(rawRadix);
      const minLen = Math.trunc(rawMinLen);
      // RT60-14: Check rawN < 0 and rawMinLen < 0 BEFORE Math.trunc so -0.5 never truncates to -0!
      if (
        !Number.isFinite(rawN) ||
        rawN < 0 ||
        rawMinLen < 0 ||
        n < 0 ||
        n >= 9007199254740992 ||
        radix < 2 ||
        radix > 36 ||
        minLen < 0 ||
        minLen > 255
      ) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const out = n.toString(radix).toUpperCase();
      return { status: "OK", value: minLen > out.length ? out.padStart(minLen, "0") : out };
    }
    case "DECIMAL":
    case "DECIMAL_ADD":
    case "LEGACY.DECIMAL": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.DECIMAL" && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      const r1 = evaluateAst(args[1]!, ctx);
      if (r1.status !== "OK") return r1;
      if ((fn === "DECIMAL_ADD" || fn === "LEGACY.DECIMAL") && (typeof r0.value === "boolean" || typeof r1.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const rawRadix = toArithNum(r1.value);
      if (Number.isNaN(rawRadix)) return { status: "ERROR", errorCode: "#VALUE!" };
      const radix = Math.trunc(rawRadix);
      if (!Number.isFinite(rawRadix) || radix < 2 || radix > 36) return { status: "ERROR", errorCode: "#NUM!" };
      const rawText = toExcelText(r0.value);
      // RT49-10: Check raw string length <= 255 BEFORE trimming, and enforce Excel < 2^53 precision ceiling on DECIMAL_ADD & LEGACY.DECIMAL!
      if (rawText.length > 255) return { status: "ERROR", errorCode: "#VALUE!" };
      const s = rawText.trim().toUpperCase();
      if (s.length === 0) return { status: "OK", value: 0 };
      const alphabet = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ".slice(0, radix);
      let acc = 0n;
      const rBig = BigInt(radix);
      for (let i = 0; i < s.length; i++) {
        const d = alphabet.indexOf(s[i]!);
        if (d < 0) return { status: "ERROR", errorCode: "#NUM!" };
        acc = acc * rBig + BigInt(d);
        if ((fn === "DECIMAL_ADD" || fn === "LEGACY.DECIMAL") && acc >= 9007199254740992n) {
          return { status: "ERROR", errorCode: "#NUM!" };
        }
      }
      const asNum = Number(acc);
      return Number.isFinite(asNum) ? { status: "OK", value: asNum } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "BIN2DEC":
    case "BIN2DEC_ADD":
    case "LEGACY.BIN2DEC":
    case "HEX2DEC":
    case "HEX2DEC_ADD":
    case "LEGACY.HEX2DEC": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn.startsWith("LEGACY.") && (args[0]!.kind === "empty_arg" || (args[1] && args[1].kind === "empty_arg"))) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      if (typeof r0.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      // RT18-09: Blank cell ref (`null`) coerces to "0" in Excel/Calc (literal `""` stays `#NUM!`)!
      const s = r0.value === null ? "0" : toExcelText(r0.value).trim().toUpperCase();
      if (fn === "BIN2DEC" || fn === "BIN2DEC_ADD" || fn === "LEGACY.BIN2DEC") {
        if (!/^[01]{1,10}$/.test(s)) return { status: "ERROR", errorCode: "#NUM!" };
        const val = parseInt(s, 2);
        return { status: "OK", value: s.length === 10 && s[0] === "1" ? val - 1024 : val };
      }
      if (!/^[0-9A-F]{1,10}$/.test(s)) return { status: "ERROR", errorCode: "#NUM!" };
      const bVal = BigInt(`0x${s}`);
      const signed = s.length === 10 && parseInt(s[0]!, 16) >= 8 ? bVal - (1n << 40n) : bVal;
      return { status: "OK", value: Number(signed) };
    }
    case "DEC2BIN":
    case "DEC2BIN_ADD":
    case "LEGACY.DEC2BIN":
    case "DEC2HEX":
    case "DEC2HEX_ADD":
    case "LEGACY.DEC2HEX": {
      if (args.length < 1 || args.length > 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn.startsWith("LEGACY.") && (args[0]!.kind === "empty_arg" || (args[1] && args[1].kind === "empty_arg"))) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      if (typeof r0.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const rawN = toArithNum(r0.value);
      if (Number.isNaN(rawN)) return { status: "ERROR", errorCode: "#VALUE!" };
      const n = Math.trunc(rawN);
      let places: number | null = null;
      if (args[1] && args[1].kind !== "empty_arg") {
        const r1 = evaluateAst(args[1], ctx);
        if (r1.status !== "OK") return r1;
        if (typeof r1.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        const pNum = toArithNum(r1.value);
        if (Number.isNaN(pNum)) return { status: "ERROR", errorCode: "#VALUE!" };
        // RT17-18: Excel ignores `places` when `number < 0`!
        if (n >= 0) {
          places = Math.trunc(pNum);
          if (places <= 0 || places > 10) return { status: "ERROR", errorCode: "#NUM!" };
        }
      }
      if (fn === "DEC2BIN" || fn === "DEC2BIN_ADD" || fn === "LEGACY.DEC2BIN") {
        if (!Number.isFinite(rawN) || n < -512 || n > 511) return { status: "ERROR", errorCode: "#NUM!" };
        if (n < 0) return { status: "OK", value: (1024 + n).toString(2) };
        const s = n.toString(2);
        if (places !== null && places < s.length) return { status: "ERROR", errorCode: "#NUM!" };
        return { status: "OK", value: places !== null ? s.padStart(places, "0") : s };
      }
      if (!Number.isFinite(rawN) || n < -549_755_813_888 || n > 549_755_813_887) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      if (n < 0) {
        return { status: "OK", value: ((1n << 40n) + BigInt(n)).toString(16).toUpperCase().padStart(10, "0") };
      }
      const s = BigInt(n).toString(16).toUpperCase();
      if (places !== null && places < s.length) return { status: "ERROR", errorCode: "#NUM!" };
      return { status: "OK", value: places !== null ? s.padStart(places, "0") : s };
    }
    case "CHAR":
    case "LEGACY.CHAR": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.CHAR" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      if (fn === "LEGACY.CHAR" && typeof r0.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const n = toArithNum(r0.value);
      if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
      const code = Math.trunc(n);
      if (!Number.isFinite(n) || code < 1 || code > 255) return { status: "ERROR", errorCode: "#VALUE!" };
      // RT17-17: Exact Windows-1252 (CP1252) mapping for 128..159 (`CHAR(128) === "€"`, `CHAR(146) === "’"`)!
      if (code >= 128 && code <= 159) {
        return { status: "OK", value: CP1252_128_159[code - 128] ?? String.fromCharCode(code) };
      }
      return { status: "OK", value: String.fromCharCode(code) };
    }
    case "CODE":
    case "LEGACY.CODE": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.CODE" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      const s = toExcelText(r0.value);
      if (s.length === 0) return { status: "ERROR", errorCode: "#VALUE!" };
      // RT17-17: Reverse CP1252 map (`CODE("€") === 128`)!
      const cpIdx = CP1252_128_159.indexOf(s[0]!);
      if (cpIdx >= 0) return { status: "OK", value: 128 + cpIdx };
      return { status: "OK", value: s.charCodeAt(0) };
    }
    case "CLEAN":
    case "LEGACY.CLEAN": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.CLEAN" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      return { status: "OK", value: toExcelText(r0.value).replace(/[\x00-\x1f]/g, "") };
    }
    case "T":
    case "LEGACY.T": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.T" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      return { status: "OK", value: typeof r0.value === "string" ? r0.value : "" };
    }
    case "N":
    case "LEGACY.N": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.N" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      if (typeof r0.value === "number") return { status: "OK", value: r0.value };
      if (typeof r0.value === "boolean") return { status: "OK", value: r0.value ? 1 : 0 };
      return { status: "OK", value: 0 };
    }
    case "ARABIC":
    case "ARABIC_ADD":
    case "LEGACY.ARABIC": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.ARABIC" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      if ((fn === "ARABIC_ADD" || fn === "LEGACY.ARABIC") && typeof r0.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      if (typeof r0.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const rawStr = toExcelText(r0.value);
      if (rawStr.length > 255) return { status: "ERROR", errorCode: "#VALUE!" };
      // RT17-16: Strip embedded whitespace (`"M C" -> 1100`, `"- V" -> -5`) and support chained leading `-` (`"--V" -> 5`)!
      let s = rawStr.replace(/\s+/g, "").toUpperCase();
      if (s.length === 0) return { status: "OK", value: 0 };
      let sign = 1;
      while (s.startsWith("-")) {
        sign = -sign;
        s = s.slice(1);
      }
      if (s.length === 0) return { status: "ERROR", errorCode: "#VALUE!" };
      const rMap: Record<string, number> = { I: 1, V: 5, X: 10, L: 50, C: 100, D: 500, M: 1000 };
      let total = 0;
      let prev = 0;
      for (let i = s.length - 1; i >= 0; i--) {
        const val = rMap[s[i]!];
        if (val === undefined) return { status: "ERROR", errorCode: "#VALUE!" };
        if (val < prev) total -= val;
        else {
          total += val;
          prev = val;
        }
      }
      return { status: "OK", value: sign * total };
    }
    // --- v2.8.0: +26 Institutional Excel Functions (260 -> 286!) ---
    case "OCT2DEC":
    case "OCT2DEC_ADD":
    case "LEGACY.OCT2DEC": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.OCT2DEC" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      if (typeof r0.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      // RT18-09: Blank cell ref (`null`) coerces to "0" (literal `""` stays `#NUM!`)!
      const s = r0.value === null ? "0" : toExcelText(r0.value).trim();
      if (!/^[0-7]{1,10}$/.test(s)) return { status: "ERROR", errorCode: "#NUM!" };
      const val = parseInt(s, 8);
      return { status: "OK", value: s.length === 10 && s[0]! >= "4" ? val - 1_073_741_824 : val };
    }
    case "DEC2OCT":
    case "DEC2OCT_ADD":
    case "LEGACY.DEC2OCT": {
      if (args.length < 1 || args.length > 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.DEC2OCT" && (args[0]!.kind === "empty_arg" || (args[1] && args[1].kind === "empty_arg"))) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      if (typeof r0.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const rawN = toArithNum(r0.value);
      if (Number.isNaN(rawN)) return { status: "ERROR", errorCode: "#VALUE!" };
      const n = Math.trunc(rawN);
      let places: number | null = null;
      if (args[1] && args[1].kind !== "empty_arg") {
        const r1 = evaluateAst(args[1], ctx);
        if (r1.status !== "OK") return r1;
        if (typeof r1.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        const pNum = toArithNum(r1.value);
        if (Number.isNaN(pNum)) return { status: "ERROR", errorCode: "#VALUE!" };
        if (n >= 0) {
          places = Math.trunc(pNum);
          if (places <= 0 || places > 10) return { status: "ERROR", errorCode: "#NUM!" };
        }
      }
      if (!Number.isFinite(rawN) || n < -536_870_912 || n > 536_870_911) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      if (n < 0) return { status: "OK", value: (1_073_741_824 + n).toString(8).padStart(10, "0") };
      const s = n.toString(8);
      if (places !== null && places < s.length) return { status: "ERROR", errorCode: "#NUM!" };
      return { status: "OK", value: places !== null ? s.padStart(places, "0") : s };
    }
    case "BIN2HEX":
    case "BIN2HEX_ADD":
    case "LEGACY.BIN2HEX":
    case "BIN2OCT":
    case "BIN2OCT_ADD":
    case "LEGACY.BIN2OCT":
    case "OCT2BIN":
    case "OCT2BIN_ADD":
    case "LEGACY.OCT2BIN":
    case "OCT2HEX":
    case "OCT2HEX_ADD":
    case "LEGACY.OCT2HEX":
    case "HEX2BIN":
    case "HEX2BIN_ADD":
    case "LEGACY.HEX2BIN":
    case "HEX2OCT":
    case "HEX2OCT_ADD":
    case "LEGACY.HEX2OCT": {
      const baseFn = fn.replace(/^LEGACY\./, "").replace(/_ADD$/, "");
      if (args.length < 1 || args.length > 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn.startsWith("LEGACY.") && (args[0]!.kind === "empty_arg" || (args[1] && args[1].kind === "empty_arg"))) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      if (typeof r0.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      // RT18-09: Blank cell ref (`null`) coerces to "0" in all base converters!
      const s = r0.value === null ? "0" : toExcelText(r0.value).trim().toUpperCase();
      let nBig: bigint;
      if (baseFn.startsWith("BIN")) {
        if (!/^[01]{1,10}$/.test(s)) return { status: "ERROR", errorCode: "#NUM!" };
        const v = BigInt(parseInt(s, 2));
        nBig = s.length === 10 && s[0] === "1" ? v - 1024n : v;
      } else if (baseFn.startsWith("OCT")) {
        if (!/^[0-7]{1,10}$/.test(s)) return { status: "ERROR", errorCode: "#NUM!" };
        const v = BigInt(parseInt(s, 8));
        nBig = s.length === 10 && s[0]! >= "4" ? v - 1_073_741_824n : v;
      } else {
        if (!/^[0-9A-F]{1,10}$/.test(s)) return { status: "ERROR", errorCode: "#NUM!" };
        const v = BigInt(`0x${s}`);
        nBig = s.length === 10 && parseInt(s[0]!, 16) >= 8 ? v - (1n << 40n) : v;
      }
      let places: number | null = null;
      if (args[1] && args[1].kind !== "empty_arg") {
        const r1 = evaluateAst(args[1], ctx);
        if (r1.status !== "OK") return r1;
        if (typeof r1.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        const pNum = toArithNum(r1.value);
        if (Number.isNaN(pNum)) return { status: "ERROR", errorCode: "#VALUE!" };
        if (nBig >= 0n) {
          places = Math.trunc(pNum);
          if (places <= 0 || places > 10) return { status: "ERROR", errorCode: "#NUM!" };
        }
      }
      if (baseFn.endsWith("BIN")) {
        if (nBig < -512n || nBig > 511n) return { status: "ERROR", errorCode: "#NUM!" };
        if (nBig < 0n) return { status: "OK", value: (1024n + nBig).toString(2).padStart(10, "0") };
        const out = nBig.toString(2);
        if (places !== null && places < out.length) return { status: "ERROR", errorCode: "#NUM!" };
        return { status: "OK", value: places !== null ? out.padStart(places, "0") : out };
      }
      if (baseFn.endsWith("OCT")) {
        if (nBig < -536_870_912n || nBig > 536_870_911n) return { status: "ERROR", errorCode: "#NUM!" };
        if (nBig < 0n) return { status: "OK", value: (1_073_741_824n + nBig).toString(8).padStart(10, "0") };
        const out = nBig.toString(8);
        if (places !== null && places < out.length) return { status: "ERROR", errorCode: "#NUM!" };
        return { status: "OK", value: places !== null ? out.padStart(places, "0") : out };
      }
      // endsWith("HEX")
      if (nBig < -549_755_813_888n || nBig > 549_755_813_887n) return { status: "ERROR", errorCode: "#NUM!" };
      if (nBig < 0n) {
        return { status: "OK", value: ((1n << 40n) + nBig).toString(16).toUpperCase().padStart(10, "0") };
      }
      const out = nBig.toString(16).toUpperCase();
      if (places !== null && places < out.length) return { status: "ERROR", errorCode: "#NUM!" };
      return { status: "OK", value: places !== null ? out.padStart(places, "0") : out };
    }
    case "ROMAN":
    case "ROMAN_ADD":
    case "LEGACY.ROMAN": {
      if (args.length < 1 || args.length > 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.ROMAN" && (args[0]!.kind === "empty_arg" || (args[1] && args[1].kind === "empty_arg"))) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      if ((fn === "ROMAN_ADD" || fn === "LEGACY.ROMAN") && typeof r0.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const rawN = toArithNum(r0.value);
      if (Number.isNaN(rawN)) return { status: "ERROR", errorCode: "#VALUE!" };
      const n = Math.trunc(rawN);
      if (!Number.isFinite(rawN) || n < 0 || n > 3999) return { status: "ERROR", errorCode: "#VALUE!" };
      let form = 0;
      if (args[1] && args[1].kind !== "empty_arg") {
        const r1 = evaluateAst(args[1], ctx);
        if (r1.status !== "OK") return r1;
        if (typeof r1.value === "boolean") {
          form = r1.value ? 0 : 4;
        } else {
          const fNum = toArithNum(r1.value);
          if (Number.isNaN(fNum)) return { status: "ERROR", errorCode: "#VALUE!" };
          form = Math.trunc(fNum);
          if (form < 0 || form > 4) return { status: "ERROR", errorCode: "#VALUE!" };
        }
      }
      if (n === 0) return { status: "OK", value: "" };
      return { status: "OK", value: formatExcelRoman(n, form) };
    }
    case "FACTDOUBLE":
    case "FACTDOUBLE_ADD":
    case "LEGACY.FACTDOUBLE": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.FACTDOUBLE" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      if (typeof r0.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const rawN = toArithNum(r0.value);
      if (Number.isNaN(rawN)) return { status: "ERROR", errorCode: "#VALUE!" };
      const n = Math.trunc(rawN);
      if (!Number.isFinite(rawN) || n < -1) return { status: "ERROR", errorCode: "#NUM!" };
      if (n <= 1) return { status: "OK", value: 1 };
      let prod = 1;
      for (let k = n; k >= 2; k -= 2) {
        prod *= k;
        if (!Number.isFinite(prod)) return { status: "ERROR", errorCode: "#NUM!" };
      }
      return { status: "OK", value: prod };
    }
    case "CEILING.PRECISE":
    case "LEGACY.CEILING.PRECISE":
    case "ECMA.CEILING":
    case "ISO.CEILING":
    case "LEGACY.ISO.CEILING":
    case "FLOOR.PRECISE":
    case "LEGACY.FLOOR.PRECISE": {
      if (args.length < 1 || args.length > 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn.startsWith("LEGACY.") && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      if (fn.startsWith("LEGACY.") && typeof r0.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const num = toArithNum(r0.value);
      if (Number.isNaN(num)) return { status: "ERROR", errorCode: "#VALUE!" };
      let sig = 1;
      if (args.length === 2) {
        // RT18-13: Explicit empty 2nd arg `CEILING.PRECISE(4.3,)` coerces to 0 -> returns 0 in Excel!
        if (args[1]!.kind === "empty_arg") {
          sig = 0;
        } else {
          const r1 = evaluateAst(args[1]!, ctx);
          if (r1.status !== "OK") return r1;
          if (fn.startsWith("LEGACY.") && typeof r1.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
          sig = toArithNum(r1.value);
          if (Number.isNaN(sig)) return { status: "ERROR", errorCode: "#VALUE!" };
        }
      }
      if (!Number.isFinite(num) || !Number.isFinite(sig)) return { status: "ERROR", errorCode: "#NUM!" };
      if (num === 0 || sig === 0) return { status: "OK", value: 0 };
      const step = Math.abs(sig);
      const q = num / step;
      // RT86-09: Guard huge/tiny-step ratio where num is already an exact multiple of step at IEEE-754 precision, and reject ±Infinity overflow with #NUM!
      if (!Number.isFinite(q) || Math.abs(q) >= Number.MAX_SAFE_INTEGER) {
        return Number.isFinite(num) ? { status: "OK", value: num === 0 ? 0 : num } : { status: "ERROR", errorCode: "#NUM!" };
      }
      const roundedQ = Math.round(q);
      // RT18-13: Tight 1e-14 snap tolerance (handles 0.3/0.1 without swallowing 1.0000000000005!)
      const exactInt = Math.abs(q - roundedQ) <= 1e-14 * Math.max(1, Math.abs(q));
      const isFloorP = fn === "FLOOR.PRECISE" || fn === "LEGACY.FLOOR.PRECISE";
      const k = exactInt ? roundedQ : isFloorP ? Math.floor(q) : Math.ceil(q);
      const res = k * step;
      return Number.isFinite(res) ? { status: "OK", value: res === 0 ? 0 : res } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "UNICHAR":
    case "LEGACY.UNICHAR": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.UNICHAR" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      if (fn === "LEGACY.UNICHAR" && typeof r0.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const rawN = toArithNum(r0.value);
      if (Number.isNaN(rawN)) return { status: "ERROR", errorCode: "#VALUE!" };
      const cp = Math.trunc(rawN);
      if (cp >= 0xd800 && cp <= 0xdfff) return { status: "ERROR", errorCode: "#N/A" };
      if (!Number.isFinite(rawN) || cp < 1 || cp > 0x10ffff) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      return { status: "OK", value: String.fromCodePoint(cp) };
    }
    case "UNICODE":
    case "LEGACY.UNICODE": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.UNICODE" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      const s = toExcelText(r0.value);
      if (s.length === 0) return { status: "ERROR", errorCode: "#VALUE!" };
      const cp = s.codePointAt(0);
      return cp !== undefined ? { status: "OK", value: cp } : { status: "ERROR", errorCode: "#VALUE!" };
    }
    case "NUMBERVALUE":
    case "LEGACY.NUMBERVALUE": {
      if (args.length < 1 || args.length > 3) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.NUMBERVALUE" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      if (typeof r0.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      let decSep = ".";
      if (args[1] && args[1].kind !== "empty_arg") {
        const r1 = evaluateAst(args[1], ctx);
        if (r1.status !== "OK") return r1;
        const dStr = toExcelText(r1.value);
        if (dStr.length === 0) return { status: "ERROR", errorCode: "#VALUE!" };
        decSep = dStr[0]!;
      }
      // RT18-14: When 3rd arg `group_separator` is omitted and `decSep === ","`, disable group separator cleanly!
      let grpSep = decSep === "," ? "" : ",";
      if (args[2] && args[2].kind !== "empty_arg") {
        const r2 = evaluateAst(args[2], ctx);
        if (r2.status !== "OK") return r2;
        const gStr = toExcelText(r2.value);
        if (gStr.length === 0) return { status: "ERROR", errorCode: "#VALUE!" };
        grpSep = gStr[0]!;
      }
      if (grpSep && decSep === grpSep) return { status: "ERROR", errorCode: "#VALUE!" };
      // RT18-14: Strip whitespace characters ONLY when not used as `decSep` or `grpSep`!
      let txt = toExcelText(r0.value);
      let cleaned = "";
      for (let i = 0; i < txt.length; i++) {
        const ch = txt[i]!;
        if (/\s/.test(ch) && ch !== decSep && ch !== grpSep) continue;
        cleaned += ch;
      }
      txt = cleaned;
      if (txt.length === 0) return { status: "OK", value: 0 };
      let pctCount = 0;
      while (txt.endsWith("%")) {
        pctCount++;
        txt = txt.slice(0, -1);
      }
      if (txt.length === 0) return { status: "ERROR", errorCode: "#VALUE!" };
      const firstDec = txt.indexOf(decSep);
      if (firstDec !== -1 && txt.indexOf(decSep, firstDec + 1) !== -1) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const intPartRaw = firstDec === -1 ? txt : txt.slice(0, firstDec);
      const fracPartRaw = firstDec === -1 ? "" : txt.slice(firstDec + 1);
      if (grpSep && fracPartRaw.includes(grpSep)) return { status: "ERROR", errorCode: "#VALUE!" };
      // RT83-13: Reject invalid repeated, leading, or trailing group separators (e.g. "1,,000", ",100", "100,")!
      if (grpSep && intPartRaw.includes(grpSep)) {
        const unsignedInt = intPartRaw.replace(/^[+-]/, "");
        if (
          unsignedInt.startsWith(grpSep) ||
          unsignedInt.endsWith(grpSep) ||
          unsignedInt.includes(grpSep + grpSep)
        ) {
          return { status: "ERROR", errorCode: "#VALUE!" };
        }
      }
      const cleanInt = grpSep ? intPartRaw.split(grpSep).join("") : intPartRaw;
      const canonical = firstDec === -1 ? cleanInt : `${cleanInt}.${fracPartRaw}`;
      if (!/^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/.test(canonical)) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      let parsed = Number(canonical);
      if (!Number.isFinite(parsed)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (pctCount > 0) parsed /= Math.pow(100, pctCount);
      return Number.isFinite(parsed) ? { status: "OK", value: parsed } : { status: "ERROR", errorCode: "#VALUE!" };
    }
    case "FIXED":
    case "LEGACY.FIXED":
    case "DOLLAR":
    case "LEGACY.DOLLAR":
    case "USDOLLAR": {
      const isFixedFn = fn === "FIXED" || fn === "LEGACY.FIXED";
      const maxArgs = isFixedFn ? 3 : 2;
      if (args.length < 1 || args.length > maxArgs) return { status: "ERROR", errorCode: "#VALUE!" };
      if ((fn === "LEGACY.FIXED" || fn === "LEGACY.DOLLAR") && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      const num = toArithNum(r0.value);
      if (Number.isNaN(num)) return { status: "ERROR", errorCode: "#VALUE!" };
      let decimals = 2;
      if (args[1] && args[1].kind !== "empty_arg") {
        const r1 = evaluateAst(args[1], ctx);
        if (r1.status !== "OK") return r1;
        const dNum = toArithNum(r1.value);
        if (Number.isNaN(dNum)) return { status: "ERROR", errorCode: "#VALUE!" };
        decimals = Math.trunc(dNum);
      }
      if (!Number.isFinite(num) || decimals > 127) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      let noCommas = false;
      if (isFixedFn && args[2] && args[2].kind !== "empty_arg") {
        const r2 = evaluateAst(args[2], ctx);
        if (r2.status !== "OK") return r2;
        if (typeof r2.value === "boolean") noCommas = r2.value;
        else {
          const nc = toArithNum(r2.value);
          if (Number.isNaN(nc)) return { status: "ERROR", errorCode: "#VALUE!" };
          noCommas = nc !== 0;
        }
      }
      // RT18-08: Exact decimal expansion without `1e+22` exponential output & full negative decimals support!
      const rounded = roundHalfAwayExcel(num, decimals);
      const isNeg = rounded < 0;
      const absRounded = Math.abs(rounded);
      const fracDigits = Math.max(0, decimals);
      const [intPart, fracPart] = formatDecimalFixedNoSci(absRounded, fracDigits);
      const intFmt = noCommas ? intPart : intPart.replace(/\B(?=(\d{3})+(?!\d))/g, ",");
      const body = fracDigits > 0 ? `${intFmt}.${fracPart}` : intFmt;
      if (isFixedFn) {
        return { status: "OK", value: isNeg && absRounded !== 0 ? `-${body}` : body };
      }
      return { status: "OK", value: isNeg && absRounded !== 0 ? `($${body})` : `$${body}` };
    }
    case "ISFORMULA":
    case "LEGACY.ISFORMULA": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.ISFORMULA" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      // RT18-07 + RT82-23: Resolve defined names & return full 2D boolean matrix for ranges + propagate OFFSET/INDIRECT #REF!
      const targetRef = resolveAstToRefNode(args[0]!, ctx);
      if (targetRef) {
        if (targetRef.kind === "ref") {
          const sh = targetRef.ref.sheet ?? ctx.currentSheet;
          return { status: "OK", value: ctx.isCellFormula?.(sh, targetRef.ref.col, targetRef.ref.row) ?? false };
        }
        const sh = targetRef.start.sheet ?? ctx.currentSheet;
        const c1 = Math.min(targetRef.start.col, targetRef.end.col);
        const c2 = Math.max(targetRef.start.col, targetRef.end.col);
        const r1 = Math.min(targetRef.start.row, targetRef.end.row);
        const r2 = Math.max(targetRef.start.row, targetRef.end.row);
        if ((r2 - r1 + 1) * (c2 - c1 + 1) > 10_000) {
          return { status: "OK", value: ctx.isCellFormula?.(sh, c1, r1) ?? false };
        }
        const mat: EvalScalar[][] = [];
        for (let r = r1; r <= r2; r++) {
          const row: EvalScalar[] = [];
          for (let c = c1; c <= c2; c++) {
            row.push(ctx.isCellFormula?.(sh, c, r) ?? false);
          }
          mat.push(row);
        }
        return { status: "OK", value: mat[0]?.[0] ?? false, matrix: mat.length > 1 || (mat[0]?.length ?? 0) > 1 ? mat : undefined };
      }
      if (args[0]!.kind === "call" && /^(?:LEGACY\.)?(?:OFFSET|INDIRECT|INDEX)$/i.test(args[0]!.fn)) {
        const ev = evaluateAst(args[0]!, ctx);
        if (ev.status !== "OK") return ev;
      }
      return { status: "ERROR", errorCode: "#VALUE!" };
    }
    case "ISLOGICAL":
    case "LEGACY.ISLOGICAL": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.ISLOGICAL" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status === "UNSUPPORTED") return r0;
      if (r0.status === "ERROR" && r0.reason?.startsWith("Circular reference")) return r0;
      if (r0.status === "ERROR") return { status: "OK", value: false };
      return { status: "OK", value: typeof r0.value === "boolean" };
    }
    case "ISNONTEXT":
    case "LEGACY.ISNONTEXT": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.ISNONTEXT" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status === "UNSUPPORTED") return r0;
      if (r0.status === "ERROR" && r0.reason?.startsWith("Circular reference")) return r0;
      if (r0.status === "ERROR") return { status: "OK", value: true };
      return { status: "OK", value: typeof r0.value !== "string" };
    }
    case "ISREF":
    case "LEGACY.ISREF": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.ISREF" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      // RT18-07: Support direct ref/range, defined names, AND reference-returning `INDEX(...)` / `IF(cond, refA, refB)`!
      return { status: "OK", value: isAstReferenceExpr(args[0]!, ctx) };
    }
    case "TYPE":
    case "LEGACY.TYPE": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.TYPE" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      // RT18-17 + RT76-07: Multi-cell range OR computed matrix (VSTACK/SEQUENCE) returns `64` (array); 1×1 range evaluates its cell!
      if (args[0]!.kind === "range") {
        if (args[0]!.start.col !== args[0]!.end.col || args[0]!.start.row !== args[0]!.end.row) {
          return { status: "OK", value: 64 };
        }
        const single = ctx.getCellValue(args[0]!.start.sheet ?? ctx.currentSheet, args[0]!.start.col, args[0]!.start.row);
        if (single.status === "UNSUPPORTED") return single;
        if (single.status === "ERROR" && single.reason?.startsWith("Circular reference")) return single;
        if (single.status === "ERROR") return { status: "OK", value: 16 };
        if (typeof single.value === "string") return { status: "OK", value: 2 };
        if (typeof single.value === "boolean") return { status: "OK", value: 4 };
        return { status: "OK", value: 1 };
      }
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status === "UNSUPPORTED") return r0;
      if (r0.status === "ERROR" && r0.reason?.startsWith("Circular reference")) return r0;
      if (r0.status === "ERROR") return { status: "OK", value: 16 };
      if (r0.matrix && (r0.matrix.length > 1 || (r0.matrix[0]?.length ?? 0) > 1)) return { status: "OK", value: 64 };
      if (typeof r0.value === "string") return { status: "OK", value: 2 };
      if (typeof r0.value === "boolean") return { status: "OK", value: 4 };
      return { status: "OK", value: 1 };
    }
    case "ERROR.TYPE":
    case "LEGACY.ERROR.TYPE": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.ERROR.TYPE" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status === "UNSUPPORTED") return r0;
      if (r0.status === "ERROR" && r0.reason?.startsWith("Circular reference")) return r0;
      if (r0.status !== "ERROR") return { status: "ERROR", errorCode: "#N/A" };
      const errMap: Record<string, number> = {
        "#NULL!": 1,
        "#DIV/0!": 2,
        "#VALUE!": 3,
        "#REF!": 4,
        "#NAME?": 5,
        "#NUM!": 6,
        "#N/A": 7,
        "#GETTING_DATA": 8,
        "#SPILL!": 9,
        "#CALC!": 14,
      };
      const code = errMap[(r0.errorCode ?? "").toUpperCase()];
      return code !== undefined ? { status: "OK", value: code } : { status: "ERROR", errorCode: "#N/A" };
    }
    case "SHEET":
    case "LEGACY.SHEET": {
      if (args.length > 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.SHEET" && args.length === 1 && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      if (args.length === 0 || args[0]!.kind === "empty_arg") {
        const idx = ctx.getSheetIndex?.(ctx.currentSheet);
        return { status: "OK", value: idx ?? 1 };
      }
      // RT18-07 + RT83-13: Resolve defined names & 3D sheet spans cleanly in `SHEET`!
      const refNode = resolveAstToRefNode(args[0]!, ctx);
      if (refNode) {
        const sh = (refNode.kind === "ref" ? refNode.ref.sheet : refNode.start.sheet) ?? ctx.currentSheet;
        const shEnd = refNode.kind === "ref" ? refNode.ref.sheetEnd : (refNode.start.sheetEnd ?? refNode.end.sheetEnd);
        const idx = ctx.getSheetIndex?.(sh);
        if (idx === undefined) return { status: "ERROR", errorCode: "#REF!" };
        if (shEnd) {
          const idxEnd = ctx.getSheetIndex?.(shEnd);
          if (idxEnd === undefined) return { status: "ERROR", errorCode: "#REF!" };
          return { status: "OK", value: Math.min(idx, idxEnd) };
        }
        return { status: "OK", value: idx };
      }
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      const shName = toExcelText(r0.value).trim();
      if (!shName) return { status: "ERROR", errorCode: "#N/A" };
      const idx = ctx.getSheetIndex?.(shName);
      return idx !== undefined ? { status: "OK", value: idx } : { status: "ERROR", errorCode: "#N/A" };
    }
    case "SHEETS":
    case "LEGACY.SHEETS": {
      if (args.length > 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.SHEETS" && args.length === 1 && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      if (args.length === 0 || args[0]!.kind === "empty_arg") {
        return { status: "OK", value: ctx.getSheetCount?.() ?? 1 };
      }
      // RT18-07 + RT83-13: Resolve defined names & 3D sheet spans cleanly in `SHEETS`!
      const refNode = resolveAstToRefNode(args[0]!, ctx);
      if (refNode) {
        const sh = (refNode.kind === "ref" ? refNode.ref.sheet : refNode.start.sheet) ?? ctx.currentSheet;
        const shEnd = refNode.kind === "ref" ? refNode.ref.sheetEnd : (refNode.start.sheetEnd ?? refNode.end.sheetEnd);
        const idx = ctx.getSheetIndex?.(sh);
        if (ctx.getSheetIndex && idx === undefined) {
          return { status: "ERROR", errorCode: "#REF!" };
        }
        if (shEnd) {
          const idxEnd = ctx.getSheetIndex?.(shEnd);
          if (idx === undefined || idxEnd === undefined) return { status: "ERROR", errorCode: "#REF!" };
          return { status: "OK", value: Math.abs(idxEnd - idx) + 1 };
        }
        return { status: "OK", value: 1 };
      }
      return { status: "ERROR", errorCode: "#VALUE!" };
    }
    // --- v2.9.0: LANDMARK +22 Institutional Excel Functions (286 -> 308 — SMASHED 300+!!), hardened through RT19 ---
    case "CSC":
    case "CSC_ADD":
    case "LEGACY.CSC":
    case "SEC":
    case "SEC_ADD":
    case "LEGACY.SEC":
    case "COT":
    case "COT_ADD":
    case "LEGACY.COT":
    case "ACOT":
    case "ACOT_ADD":
    case "LEGACY.ACOT":
    case "CSCH":
    case "CSCH_ADD":
    case "LEGACY.CSCH":
    case "SECH":
    case "SECH_ADD":
    case "LEGACY.SECH":
    case "COTH":
    case "COTH_ADD":
    case "LEGACY.COTH":
    case "ACOTH":
    case "ACOTH_ADD":
    case "LEGACY.ACOTH": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn.startsWith("LEGACY.") && (args[0]!.kind === "empty_arg" || (args[1] && args[1].kind === "empty_arg"))) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      if ((fn.endsWith("_ADD") || fn.startsWith("LEGACY.")) && typeof r0.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const x = toArithNum(r0.value);
      if (Number.isNaN(x)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(x)) return { status: "ERROR", errorCode: "#NUM!" };
      const baseFn = fn.endsWith("_ADD") ? fn.slice(0, -4) : fn.startsWith("LEGACY.") ? fn.slice(7) : fn;
      if (baseFn === "CSC" || baseFn === "SEC" || baseFn === "COT") {
        if (Math.abs(x) >= 134_217_728) return { status: "ERROR", errorCode: "#NUM!" }; // 2^27 Excel limit
        // RT19-16: Only exact zero denominator (`x===0` / `s===0` / `c===0`) is `#DIV/0!`, preserving `CSC(1e-16) = 1e16`!
        if (baseFn === "CSC") {
          const s = Math.sin(x);
          if (x === 0 || s === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
          const inv = 1 / s;
          return Number.isFinite(inv) ? { status: "OK", value: inv } : { status: "ERROR", errorCode: "#NUM!" };
        }
        if (baseFn === "SEC") {
          const c = Math.cos(x);
          if (c === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
          const inv = 1 / c;
          return Number.isFinite(inv) ? { status: "OK", value: inv } : { status: "ERROR", errorCode: "#NUM!" };
        }
        const s = Math.sin(x);
        if (x === 0 || s === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
        const res = Math.cos(x) / s;
        return Number.isFinite(res) ? { status: "OK", value: res } : { status: "ERROR", errorCode: "#NUM!" };
      }
      if (baseFn === "ACOT") {
        if (x === 0) return { status: "OK", value: Math.PI / 2 };
        const a = Math.atan(1 / x);
        return { status: "OK", value: x > 0 ? a : Math.PI + a };
      }
      if (baseFn === "CSCH") {
        if (x === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
        if (Math.abs(x) > 710) return { status: "OK", value: 0 };
        const sh = Math.sinh(x);
        if (sh === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
        const inv = 1 / sh;
        // RT19-16: Overflow (`CSCH(1e-309)`) returns `#NUM!`, NOT `#DIV/0!`!
        return Number.isFinite(inv) ? { status: "OK", value: inv } : { status: "ERROR", errorCode: "#NUM!" };
      }
      if (baseFn === "SECH") {
        if (Math.abs(x) > 710) return { status: "OK", value: 0 };
        return { status: "OK", value: 1 / Math.cosh(x) };
      }
      if (baseFn === "COTH") {
        if (x === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
        const th = Math.tanh(x);
        if (th === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
        const inv = 1 / th;
        // RT19-05: Never leak `Infinity` (`COTH(1e-309)` -> `#NUM!`)!
        return Number.isFinite(inv) ? { status: "OK", value: inv } : { status: "ERROR", errorCode: "#NUM!" };
      }
      // ACOTH: domain |x| > 1; cancellation-free `0.5 * log1p(2/(x-1))`
      if (Math.abs(x) <= 1) return { status: "ERROR", errorCode: "#NUM!" };
      const rawVal = x > 0 ? 0.5 * Math.log1p(2 / (x - 1)) : -0.5 * Math.log1p(2 / (-x - 1));
      const val = rawVal === 0 ? 0 : rawVal;
      return Number.isFinite(val) ? { status: "OK", value: val } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "TTEST":
    case "LEGACY.TTEST":
    case "T.TEST": {
      if (args.length !== 4) return { status: "ERROR", errorCode: "#VALUE!" };
      const rTails = evaluateAst(args[2]!, ctx);
      if (rTails.status !== "OK") return rTails;
      const rType = evaluateAst(args[3]!, ctx);
      if (rType.status !== "OK") return rType;
      const rawTails = toArithNum(rTails.value);
      const rawType = toArithNum(rType.value);
      if (Number.isNaN(rawTails) || Number.isNaN(rawType)) return { status: "ERROR", errorCode: "#VALUE!" };
      const tails = Math.trunc(rawTails);
      const tType = Math.trunc(rawType);
      if ((tails !== 1 && tails !== 2) || (tType !== 1 && tType !== 2 && tType !== 3)) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const rawA1 = collectRawCellsForStats(args[0]!, ctx);
      if (rawA1.error) return rawA1.error;
      const rawA2 = collectRawCellsForStats(args[1]!, ctx);
      if (rawA2.error) return rawA2.error;

      let tAbs = 0;
      let df = 0;
      if (tType === 1) {
        // RT19-15: Paired T.TEST checks 2D range dimensions (`rows` & `cols`), not flattened length!
        if (rawA1.rows !== rawA2.rows || rawA1.cols !== rawA2.cols) return { status: "ERROR", errorCode: "#N/A" };
        const diffs: number[] = [];
        for (let i = 0; i < rawA1.values.length; i++) {
          const a = rawA1.values[i];
          const b = rawA2.values[i];
          if (typeof a === "number" && typeof b === "number") diffs.push(a - b);
        }
        const n = diffs.length;
        if (n < 2) return { status: "ERROR", errorCode: "#DIV/0!" };
        // RT19-06: Overflow/underflow-proof scaled mean & std dev!
        const st = scaledMeanAndSd(diffs);
        if (st.scale === 0 || st.sdNorm === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
        const meanOverScale = st.mean / st.scale;
        tAbs = (Math.abs(meanOverScale) * Math.sqrt(n)) / st.sdNorm;
        df = n - 1;
      } else {
        const xs = rawA1.values.filter((v): v is number => typeof v === "number");
        const ys = rawA2.values.filter((v): v is number => typeof v === "number");
        const n1 = xs.length;
        const n2 = ys.length;
        if (tType === 2) {
          if (n1 < 1 || n2 < 1 || n1 + n2 < 3) return { status: "ERROR", errorCode: "#DIV/0!" };
          const s1 = scaledMeanAndSd(xs);
          const s2 = scaledMeanAndSd(ys);
          df = n1 + n2 - 2;
          const maxSc = Math.max(s1.scale, s2.scale);
          if (maxSc === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
          const r1 = s1.scale / maxSc;
          const r2 = s2.scale / maxSc;
          const ssPoolNorm = s1.ssNorm * r1 * r1 + s2.ssNorm * r2 * r2;
          const spNorm = Math.sqrt(ssPoolNorm / df);
          if (spNorm === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
          const diffScaled = (s1.mean - s2.mean) / maxSc;
          tAbs = Math.abs(diffScaled) / (spNorm * Math.sqrt(1 / n1 + 1 / n2));
        } else {
          // RT19-06: Scale-invariant Welch's two-sample unequal variance t-test (handles 1e160 & 1e-165 & 1e100 vs 1e-100!)
          if (n1 < 2 || n2 < 2) return { status: "ERROR", errorCode: "#DIV/0!" };
          const s1 = scaledMeanAndSd(xs);
          const s2 = scaledMeanAndSd(ys);
          const maxSc = Math.max(s1.scale, s2.scale);
          if (maxSc === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
          const r1 = s1.scale / maxSc;
          const r2 = s2.scale / maxSc;
          const v1Scaled = (s1.varNorm * r1 * r1) / n1;
          const v2Scaled = (s2.varNorm * r2 * r2) / n2;
          const vSum = v1Scaled + v2Scaled;
          if (vSum === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
          const p1 = v1Scaled / vSum;
          const p2 = v2Scaled / vSum;
          const denomDf = (p1 * p1) / (n1 - 1) + (p2 * p2) / (n2 - 1);
          if (denomDf === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
          const diffScaled = (s1.mean - s2.mean) / maxSc;
          tAbs = Math.abs(diffScaled) / Math.sqrt(vSum);
          df = 1 / denomDf;
        }
      }
      if (!Number.isFinite(tAbs)) {
        return { status: "OK", value: 0 };
      }
      const rt = studentTRt(tAbs, df);
      const pVal = tails === 1 ? rt : Math.min(1, 2 * rt);
      return Number.isFinite(pVal) ? { status: "OK", value: pVal } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "FTEST":
    case "LEGACY.FTEST":
    case "F.TEST":
    case "LEGACY.F.TEST": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.F.TEST" && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.F.TEST") {
        for (const a of args) {
          // RT91-03: Check resolveAstToRefNode before evaluating so defined names & LET-bound ranges work cleanly
          if (a.kind !== "range" && a.kind !== "ref" && !resolveAstToRefNode(a, ctx)) {
            const ev = evaluateAst(a, ctx);
            if (ev.status !== "OK") return ev;
            if (typeof ev.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
          }
        }
      }
      const rawA1 = collectRawCellsForStats(args[0]!, ctx);
      if (rawA1.error) return rawA1.error;
      const rawA2 = collectRawCellsForStats(args[1]!, ctx);
      if (rawA2.error) return rawA2.error;
      const xs = rawA1.values.filter((v): v is number => typeof v === "number");
      const ys = rawA2.values.filter((v): v is number => typeof v === "number");
      if (xs.length < 2 || ys.length < 2) return { status: "ERROR", errorCode: "#DIV/0!" };
      // RT19-06 + RT91-14: Scale-invariant log-ratio F-test using logScale (handles [1e308, -1e308, 0], 1e160, 1e-165 without overflow/underflow!)
      const s1 = scaledMeanAndSd(xs);
      const s2 = scaledMeanAndSd(ys);
      if (!Number.isFinite(s1.logScale) || !Number.isFinite(s2.logScale) || s1.varNorm === 0 || s2.varNorm === 0) {
        return { status: "ERROR", errorCode: "#DIV/0!" };
      }
      const df1 = xs.length - 1;
      const df2 = ys.length - 1;
      const logF = Math.log(s1.varNorm) - Math.log(s2.varNorm) + 2 * (s1.logScale - s2.logScale);
      // u = (df1*F)/(df1*F + df2) = 1 / (1 + exp(log(df2/df1) - logF)); 1-u = 1 / (1 + exp(logF - log(df2/df1)))
      const logRatio = logF + Math.log(df1) - Math.log(df2);
      const u = logRatio > 700 ? 1 : logRatio < -700 ? 0 : 1 / (1 + Math.exp(-logRatio));
      const oneMinusU = logRatio > 700 ? 0 : logRatio < -700 ? 1 : 1 / (1 + Math.exp(logRatio));
      const cdf = betaInc(df1 / 2, df2 / 2, u);
      const sf = betaInc(df2 / 2, df1 / 2, oneMinusU);
      const pVal = Math.min(1, 2 * Math.min(cdf, sf));
      return Number.isFinite(pVal) ? { status: "OK", value: pVal } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "DELTA":
    case "DELTA_ADD":
    case "LEGACY.DELTA":
    case "GESTEP":
    case "GESTEP_ADD":
    case "LEGACY.GESTEP": {
      if (args.length < 1 || args.length > 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if ((fn === "LEGACY.DELTA" || fn === "LEGACY.GESTEP") && (args[0]!.kind === "empty_arg" || (args[1] && args[1].kind === "empty_arg"))) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      // RT19-17: Excel Analysis ToolPak `DELTA` & `GESTEP` reject text strings AND booleans (`#VALUE!`)!
      if (typeof r0.value === "boolean" || typeof r0.value === "string") {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const n1 = r0.value === null || r0.value === undefined ? 0 : r0.value;
      let n2 = 0;
      if (args[1] && args[1].kind !== "empty_arg") {
        const r1 = evaluateAst(args[1], ctx);
        if (r1.status !== "OK") return r1;
        if (typeof r1.value === "boolean" || typeof r1.value === "string") {
          return { status: "ERROR", errorCode: "#VALUE!" };
        }
        n2 = r1.value === null || r1.value === undefined ? 0 : r1.value;
      }
      return {
        status: "OK",
        value: fn === "DELTA" || fn === "DELTA_ADD" || fn === "LEGACY.DELTA" ? (n1 === n2 ? 1 : 0) : n1 >= n2 ? 1 : 0,
      };
    }
    case "COMPLEX":
    case "COMPLEX_ADD":
    case "LEGACY.COMPLEX": {
      if (args.length < 2 || args.length > 3) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.COMPLEX" && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg" || (args[2] && args[2].kind === "empty_arg"))) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      const r1 = evaluateAst(args[1]!, ctx);
      if (r1.status !== "OK") return r1;
      if (typeof r0.value === "boolean" || typeof r1.value === "boolean") {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const re = toArithNum(r0.value);
      const im = toArithNum(r1.value);
      if (Number.isNaN(re) || Number.isNaN(im)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(re) || !Number.isFinite(im)) return { status: "ERROR", errorCode: "#NUM!" };
      let suffix: "i" | "j" = "i";
      if (args[2] && args[2].kind !== "empty_arg") {
        const r2 = evaluateAst(args[2], ctx);
        if (r2.status !== "OK") return r2;
        const s = toExcelText(r2.value);
        if (s !== "i" && s !== "j") return { status: "ERROR", errorCode: "#VALUE!" };
        suffix = s;
      }
      return { status: "OK", value: formatExcelComplex(re, im, suffix) };
    }
    case "IMREAL":
    case "IMREAL_ADD":
    case "LEGACY.IMREAL":
    case "IMAGINARY":
    case "IMAGINARY_ADD":
    case "LEGACY.IMAGINARY":
    case "IMABS":
    case "IMABS_ADD":
    case "LEGACY.IMABS":
    case "IMARGUMENT":
    case "IMARGUMENT_ADD":
    case "LEGACY.IMARGUMENT":
    case "IMCONJUGATE":
    case "IMCONJUGATE_ADD":
    case "LEGACY.IMCONJUGATE": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn.startsWith("LEGACY.") && (args[0]!.kind === "empty_arg" || (args[1] && args[1].kind === "empty_arg"))) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      const z = parseExcelComplex(r0.value);
      if (!z.ok) return { status: "ERROR", errorCode: z.errorCode };
      if (fn === "IMREAL" || fn === "IMREAL_ADD" || fn === "LEGACY.IMREAL") return { status: "OK", value: z.re === 0 ? 0 : z.re };
      if (fn === "IMAGINARY" || fn === "IMAGINARY_ADD" || fn === "LEGACY.IMAGINARY") return { status: "OK", value: z.im === 0 ? 0 : z.im };
      if (fn === "IMABS" || fn === "IMABS_ADD" || fn === "LEGACY.IMABS") {
        const h = Math.hypot(z.re, z.im);
        // RT19-05: Never leak `Infinity` (`IMABS("1.5E308+1.5E308i")` -> `#NUM!`)!
        return Number.isFinite(h) ? { status: "OK", value: h } : { status: "ERROR", errorCode: "#NUM!" };
      }
      if (fn === "IMARGUMENT" || fn === "IMARGUMENT_ADD" || fn === "LEGACY.IMARGUMENT") {
        if (z.re === 0 && z.im === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
        return { status: "OK", value: Math.atan2(z.im, z.re) };
      }
      return { status: "OK", value: formatExcelComplex(z.re, -z.im, z.suffix ?? "i") };
    }
    case "IMSUB":
    case "IMSUB_ADD":
    case "LEGACY.IMSUB":
    case "IMDIV":
    case "IMDIV_ADD":
    case "LEGACY.IMDIV": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn.startsWith("LEGACY.") && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      const r1 = evaluateAst(args[1]!, ctx);
      if (r1.status !== "OK") return r1;
      const z1 = parseExcelComplex(r0.value);
      if (!z1.ok) return { status: "ERROR", errorCode: z1.errorCode };
      const z2 = parseExcelComplex(r1.value);
      if (!z2.ok) return { status: "ERROR", errorCode: z2.errorCode };
      if (z1.suffix && z2.suffix && z1.suffix !== z2.suffix) return { status: "ERROR", errorCode: "#VALUE!" };
      const suf = z1.suffix ?? z2.suffix ?? "i";
      if (fn === "IMSUB" || fn === "IMSUB_ADD" || fn === "LEGACY.IMSUB") {
        const re = z1.re - z2.re;
        const im = z1.im - z2.im;
        // RT19-05: Never leak `"Infinity"` (`IMSUB("1E308","-1E308")` -> `#NUM!`)!
        if (!Number.isFinite(re) || !Number.isFinite(im)) return { status: "ERROR", errorCode: "#NUM!" };
        return { status: "OK", value: formatExcelComplex(re, im, suf) };
      }
      // RT19-18: Pre-scaled Smith's complex division so `IMDIV("1E308+1E308i", "1E308-1E308i") === "i"`!
      if (z2.re === 0 && z2.im === 0) return { status: "ERROR", errorCode: "#NUM!" };
      let a = z1.re;
      let b = z1.im;
      let c = z2.re;
      let d = z2.im;
      const m2 = Math.max(Math.abs(c), Math.abs(d));
      if (m2 > 1e150 || m2 < 1e-150) {
        a /= m2;
        b /= m2;
        c /= m2;
        d /= m2;
      }
      let re: number;
      let im: number;
      if (Math.abs(c) >= Math.abs(d)) {
        const r = d / c;
        const denom = c + d * r;
        re = (a + b * r) / denom;
        im = (b - a * r) / denom;
      } else {
        const r = c / d;
        const denom = d + c * r;
        re = (a * r + b) / denom;
        im = (b * r - a) / denom;
      }
      if (!Number.isFinite(re) || !Number.isFinite(im)) return { status: "ERROR", errorCode: "#NUM!" };
      return { status: "OK", value: formatExcelComplex(re, im, suf) };
    }
    case "IMSUM":
    case "IMSUM_ADD":
    case "LEGACY.IMSUM":
    case "IMPRODUCT":
    case "IMPRODUCT_ADD":
    case "LEGACY.IMPRODUCT": {
      if (args.length < 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn.startsWith("LEGACY.") && args.some((a) => a.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const isSum = fn === "IMSUM" || fn === "IMSUM_ADD" || fn === "LEGACY.IMSUM";
      let accRe = isSum ? 0 : 1;
      let accIm = 0;
      let suf: "i" | "j" | undefined;
      for (const a of args) {
        if (a.kind === "empty_arg") continue;
        const vals: EvalScalar[] = [];
        const refNode = resolveAstToRefNode(a, ctx);
        if (refNode && refNode.kind === "range") {
          const collected = collectRawCellsForStats(refNode, ctx);
          if (collected.error) return collected.error;
          for (const cv of collected.values) {
            if (cv === null || cv === "") continue;
            vals.push(cv);
          }
        } else {
          const ev = evaluateAst(a, ctx);
          if (ev.status !== "OK") return ev;
          if (ev.matrix) {
            for (let ri = 0; ri < ev.matrix.length; ri++) {
              const row = ev.matrix[ri]!;
              for (let ci = 0; ci < row.length; ci++) {
                const cellErr = ev.matrixErrors?.[ri]?.[ci];
                if (cellErr) return { status: "ERROR", errorCode: cellErr };
                const cv = row[ci];
                if (cv === null || cv === undefined || cv === "") continue;
                vals.push(cv);
              }
            }
          } else {
            vals.push(ev.value ?? null);
          }
        }
        for (const v of vals) {
          const z = parseExcelComplex(v);
          if (!z.ok) return { status: "ERROR", errorCode: z.errorCode };
          if (z.suffix) {
            if (suf && suf !== z.suffix) return { status: "ERROR", errorCode: "#VALUE!" };
            suf = z.suffix;
          }
          if (isSum) {
            accRe += z.re;
            accIm += z.im;
          } else {
            const nextRe = accRe * z.re - accIm * z.im;
            const nextIm = accRe * z.im + accIm * z.re;
            accRe = nextRe;
            accIm = nextIm;
          }
          if (!Number.isFinite(accRe) || !Number.isFinite(accIm)) return { status: "ERROR", errorCode: "#NUM!" };
        }
      }
      return { status: "OK", value: formatExcelComplex(accRe, accIm, suf ?? "i") };
    }
    // --- v3.0.0: +23 Institutional Excel Functions (308 -> 331: Complete Complex Library + Audit Reference Fns!) ---
    case "IMEXP":
    case "IMEXP_ADD":
    case "LEGACY.IMEXP":
    case "IMLN":
    case "IMLN_ADD":
    case "LEGACY.IMLN":
    case "IMLOG10":
    case "IMLOG10_ADD":
    case "LEGACY.IMLOG10":
    case "IMLOG2":
    case "IMLOG2_ADD":
    case "LEGACY.IMLOG2":
    case "IMSQRT":
    case "IMSQRT_ADD":
    case "LEGACY.IMSQRT":
    case "IMSIN":
    case "IMSIN_ADD":
    case "LEGACY.IMSIN":
    case "IMCOS":
    case "IMCOS_ADD":
    case "LEGACY.IMCOS":
    case "IMTAN":
    case "IMTAN_ADD":
    case "LEGACY.IMTAN":
    case "IMSINH":
    case "IMSINH_ADD":
    case "LEGACY.IMSINH":
    case "IMCOSH":
    case "IMCOSH_ADD":
    case "LEGACY.IMCOSH":
    case "IMCSC":
    case "IMCSC_ADD":
    case "LEGACY.IMCSC":
    case "IMSEC":
    case "IMSEC_ADD":
    case "LEGACY.IMSEC":
    case "IMCOT":
    case "IMCOT_ADD":
    case "LEGACY.IMCOT":
    case "IMCSCH":
    case "IMCSCH_ADD":
    case "LEGACY.IMCSCH":
    case "IMSECH":
    case "IMSECH_ADD":
    case "LEGACY.IMSECH": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn.startsWith("LEGACY.") && (args[0]!.kind === "empty_arg" || (args[1] && args[1].kind === "empty_arg"))) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      const z = parseExcelComplex(r0.value);
      if (!z.ok) return { status: "ERROR", errorCode: z.errorCode };
      const a = z.re;
      const b = z.im;
      const suf = z.suffix ?? "i";
      let re = 0;
      let im = 0;

      if (fn === "IMEXP" || fn === "IMEXP_ADD" || fn === "LEGACY.IMEXP") {
        const ea = Math.exp(a);
        re = ea * Math.cos(b);
        im = ea * Math.sin(b);
      } else if (
        fn === "IMLN" ||
        fn === "IMLN_ADD" ||
        fn === "LEGACY.IMLN" ||
        fn === "IMLOG10" ||
        fn === "IMLOG10_ADD" ||
        fn === "LEGACY.IMLOG10" ||
        fn === "IMLOG2" ||
        fn === "IMLOG2_ADD" ||
        fn === "LEGACY.IMLOG2"
      ) {
        if (a === 0 && b === 0) return { status: "ERROR", errorCode: "#NUM!" };
        const m = Math.max(Math.abs(a), Math.abs(b));
        const lnR = Math.log(m) + Math.log(Math.hypot(a / m, b / m));
        const theta = Math.atan2(b, a);
        const div =
          fn === "IMLN" || fn === "IMLN_ADD" || fn === "LEGACY.IMLN"
            ? 1
            : fn === "IMLOG10" || fn === "IMLOG10_ADD" || fn === "LEGACY.IMLOG10"
              ? Math.LN10
              : Math.LN2;
        re = lnR / div;
        im = theta / div;
      } else if (fn === "IMSQRT" || fn === "IMSQRT_ADD" || fn === "LEGACY.IMSQRT") {
        // RT20-11: Pre-scale by sqrt(m) so IMSQRT("1.5e308+1.5e308i") never overflows r to Infinity!
        if (a === 0 && b === 0) return { status: "OK", value: "0" };
        const m = Math.max(Math.abs(a), Math.abs(b));
        const h = Math.hypot(a / m, b / m);
        const sm = Math.sqrt(m);
        if (a >= 0) {
          re = sm * Math.sqrt(0.5 * (h + a / m));
          im = re === 0 ? 0 : b / (2 * re);
        } else {
          const absIm = sm * Math.sqrt(0.5 * (h - a / m));
          im = b < 0 ? -absIm : absIm;
          re = absIm === 0 ? 0 : Math.abs(b) / (2 * absIm);
        }
      } else if (fn === "IMSIN" || fn === "IMSIN_ADD" || fn === "LEGACY.IMSIN") {
        re = Math.sin(a) * Math.cosh(b);
        im = Math.cos(a) * Math.sinh(b);
      } else if (fn === "IMCOS" || fn === "IMCOS_ADD" || fn === "LEGACY.IMCOS") {
        re = Math.cos(a) * Math.cosh(b);
        im = -Math.sin(a) * Math.sinh(b);
      } else if (fn === "IMSINH" || fn === "IMSINH_ADD" || fn === "LEGACY.IMSINH") {
        re = Math.sinh(a) * Math.cos(b);
        im = Math.cosh(a) * Math.sin(b);
      } else if (fn === "IMCOSH" || fn === "IMCOSH_ADD" || fn === "LEGACY.IMCOSH") {
        re = Math.cosh(a) * Math.cos(b);
        im = Math.sinh(a) * Math.sin(b);
      } else if (fn === "IMTAN" || fn === "IMTAN_ADD" || fn === "LEGACY.IMTAN") {
        // RT20-10: Asymptotic overflow-free limits for large |b| (tan(a+bi) -> ±i as b -> ±inf)
        if (Math.abs(b) > 20) {
          re = 0;
          im = b > 0 ? 1 : -1;
        } else {
          const sRe = Math.sin(a) * Math.cosh(b);
          const sIm = Math.cos(a) * Math.sinh(b);
          const cRe = Math.cos(a) * Math.cosh(b);
          const cIm = -Math.sin(a) * Math.sinh(b);
          const q = complexDivSafe(sRe, sIm, cRe, cIm);
          if (!q) return { status: "ERROR", errorCode: "#NUM!" };
          re = q[0];
          im = q[1];
        }
      } else if (fn === "IMCOT" || fn === "IMCOT_ADD" || fn === "LEGACY.IMCOT") {
        // RT20-10: Asymptotic overflow-free limits for large |b| (cot(a+bi) -> ∓i as b -> ±inf)
        if (Math.abs(b) > 20) {
          re = 0;
          im = b > 0 ? -1 : 1;
        } else {
          const sRe = Math.sin(a) * Math.cosh(b);
          const sIm = Math.cos(a) * Math.sinh(b);
          const cRe = Math.cos(a) * Math.cosh(b);
          const cIm = -Math.sin(a) * Math.sinh(b);
          const q = complexDivSafe(cRe, cIm, sRe, sIm);
          if (!q) return { status: "ERROR", errorCode: "#NUM!" };
          re = q[0];
          im = q[1];
        }
      } else if (fn === "IMCSC" || fn === "IMCSC_ADD" || fn === "LEGACY.IMCSC") {
        // RT20-10: Overflow-free asymptotic decay for large |b| (1/sin(a+bi) -> 0 as |b| -> inf)
        const absB = Math.abs(b);
        if (absB > 709) {
          re = 0;
          im = 0;
        } else if (absB > 350) {
          const scale = 2 * Math.exp(-absB);
          const sgn = b >= 0 ? 1 : -1;
          re = scale * Math.sin(a);
          im = -scale * sgn * Math.cos(a);
        } else {
          const sRe = Math.sin(a) * Math.cosh(b);
          const sIm = Math.cos(a) * Math.sinh(b);
          const q = complexDivSafe(1, 0, sRe, sIm);
          if (!q) return { status: "ERROR", errorCode: "#NUM!" };
          re = q[0];
          im = q[1];
        }
      } else if (fn === "IMSEC" || fn === "IMSEC_ADD" || fn === "LEGACY.IMSEC") {
        const absB = Math.abs(b);
        if (absB > 709) {
          re = 0;
          im = 0;
        } else if (absB > 350) {
          const scale = 2 * Math.exp(-absB);
          const sgn = b >= 0 ? 1 : -1;
          re = scale * Math.cos(a);
          im = scale * sgn * Math.sin(a);
        } else {
          const cRe = Math.cos(a) * Math.cosh(b);
          const cIm = -Math.sin(a) * Math.sinh(b);
          const q = complexDivSafe(1, 0, cRe, cIm);
          if (!q) return { status: "ERROR", errorCode: "#NUM!" };
          re = q[0];
          im = q[1];
        }
      } else if (fn === "IMCSCH" || fn === "IMCSCH_ADD" || fn === "LEGACY.IMCSCH") {
        const absA = Math.abs(a);
        if (absA > 709) {
          re = 0;
          im = 0;
        } else if (absA > 350) {
          const scale = 2 * Math.exp(-absA);
          const sgn = a >= 0 ? 1 : -1;
          re = scale * sgn * Math.cos(b);
          im = -scale * Math.sin(b);
        } else {
          const shRe = Math.sinh(a) * Math.cos(b);
          const shIm = Math.cosh(a) * Math.sin(b);
          const q = complexDivSafe(1, 0, shRe, shIm);
          if (!q) return { status: "ERROR", errorCode: "#NUM!" };
          re = q[0];
          im = q[1];
        }
      } else {
        // IMSECH
        const absA = Math.abs(a);
        if (absA > 709) {
          re = 0;
          im = 0;
        } else if (absA > 350) {
          const scale = 2 * Math.exp(-absA);
          const sgn = a >= 0 ? 1 : -1;
          re = scale * Math.cos(b);
          im = -scale * sgn * Math.sin(b);
        } else {
          const chRe = Math.cosh(a) * Math.cos(b);
          const chIm = Math.sinh(a) * Math.sin(b);
          const q = complexDivSafe(1, 0, chRe, chIm);
          if (!q) return { status: "ERROR", errorCode: "#NUM!" };
          re = q[0];
          im = q[1];
        }
      }

      if (!Number.isFinite(re) || !Number.isFinite(im)) return { status: "ERROR", errorCode: "#NUM!" };
      return { status: "OK", value: formatExcelComplex(re, im, suf) };
    }
    case "IMPOWER":
    case "IMPOWER_ADD":
    case "LEGACY.IMPOWER": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.IMPOWER" && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      const r1 = evaluateAst(args[1]!, ctx);
      if (r1.status !== "OK") return r1;
      if (typeof r1.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const z = parseExcelComplex(r0.value);
      if (!z.ok) return { status: "ERROR", errorCode: z.errorCode };
      if (typeof r1.value === "string") {
        const rawP = Number(r1.value.trim());
        if (r1.value.trim() !== "" && !Number.isNaN(rawP) && !Number.isFinite(rawP)) {
          return { status: "ERROR", errorCode: "#NUM!" };
        }
      }
      const p = toArithNum(r1.value);
      if (Number.isNaN(p)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(p)) return { status: "ERROR", errorCode: "#NUM!" };
      const suf = z.suffix ?? "i";
      if (z.re === 0 && z.im === 0) {
        if (p <= 0) return { status: "ERROR", errorCode: "#NUM!" };
        return { status: "OK", value: "0" };
      }
      if (p === 0) return { status: "OK", value: "1" };
      // RT20-14: Exact integer exponentiation by squaring (|p| <= 1024) eliminates polar trig drift (e.g. (1+i)^2 === "2i", i^2 === "-1")!
      if (Number.isInteger(p) && Math.abs(p) <= 1024) {
        let exp = Math.abs(p);
        let bRe = z.re;
        let bIm = z.im;
        let accRe = 1;
        let accIm = 0;
        let overflowed = false;
        while (exp > 0) {
          if ((exp & 1) === 1) {
            const nr = accRe * bRe - accIm * bIm;
            const ni = accRe * bIm + accIm * bRe;
            accRe = nr;
            accIm = ni;
            if (!Number.isFinite(accRe) || !Number.isFinite(accIm)) {
              overflowed = true;
              break;
            }
          }
          exp >>= 1;
          if (exp > 0) {
            const br = bRe * bRe - bIm * bIm;
            const bi = 2 * bRe * bIm;
            bRe = br;
            bIm = bi;
            if (!Number.isFinite(bRe) || !Number.isFinite(bIm)) {
              overflowed = true;
              break;
            }
          }
        }
        if (!overflowed) {
          if (p < 0) {
            const inv = complexDivSafe(1, 0, accRe, accIm);
            if (!inv) return { status: "ERROR", errorCode: "#NUM!" };
            return { status: "OK", value: formatExcelComplex(inv[0], inv[1], suf) };
          }
          return { status: "OK", value: formatExcelComplex(accRe, accIm, suf) };
        }
      }
      const m = Math.max(Math.abs(z.re), Math.abs(z.im));
      const lnR = Math.log(m) + Math.log(Math.hypot(z.re / m, z.im / m));
      const theta = Math.atan2(z.im, z.re);
      const rPow = Math.exp(p * lnR);
      const angle = p * theta;
      // RT20-14: Snap exact quarter-turn multiples of PI/2 so IMPOWER("-1", 0.5) === "i" cleanly!
      const qTurns = angle / (Math.PI / 2);
      const qRound = Math.round(qTurns);
      let cosA: number;
      let sinA: number;
      if (Math.abs(qTurns - qRound) < 1e-12) {
        const mod4 = ((qRound % 4) + 4) % 4;
        cosA = mod4 === 0 ? 1 : mod4 === 2 ? -1 : 0;
        sinA = mod4 === 1 ? 1 : mod4 === 3 ? -1 : 0;
      } else {
        cosA = Math.cos(angle);
        sinA = Math.sin(angle);
      }
      const re = rPow * cosA;
      const im = rPow * sinA;
      if (!Number.isFinite(re) || !Number.isFinite(im)) return { status: "ERROR", errorCode: "#NUM!" };
      return { status: "OK", value: formatExcelComplex(re, im, suf) };
    }
    case "FORMULATEXT":
    case "LEGACY.FORMULATEXT":
    case "FORMULA": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.FORMULATEXT" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const refNode = resolveAstToRefNode(args[0]!, ctx);
      if (!refNode) {
        // RT84-10: Propagate underlying errors (e.g. FORMULATEXT(1/0), FORMULATEXT(INDIRECT("BAD"))) before returning #N/A!
        const ev = evaluateAst(args[0]!, ctx);
        if (ev.status !== "OK") return ev;
        return { status: "ERROR", errorCode: "#N/A" };
      }
      if ((refNode.kind === "ref" && refNode.ref.sheetEnd) || (refNode.kind === "range" && (refNode.start.sheetEnd || refNode.end.sheetEnd))) {
        return { status: "UNSUPPORTED", reason: "3D sheet range reference is not modeled." };
      }
      const sh = (refNode.kind === "ref" ? refNode.ref.sheet : refNode.start.sheet) ?? ctx.currentSheet;
      const c = refNode.kind === "ref" ? refNode.ref.col : Math.min(refNode.start.col, refNode.end.col);
      const r = refNode.kind === "ref" ? refNode.ref.row : Math.min(refNode.start.row, refNode.end.row);
      const f = ctx.getCellFormula?.(sh, c, r);
      if (!f) return { status: "ERROR", errorCode: "#N/A" };
      // RT20-13: Strip OOXML `_xlfn._xlws.` / `_xlfn.` prefixes outside quoted strings & sheet names!
      const cleaned = stripXlfnPrefixesOutsideQuotes(f.startsWith("=") ? f : `=${f}`);
      return { status: "OK", value: cleaned };
    }
    case "ROW":
    case "LEGACY.ROW":
    case "COLUMN":
    case "LEGACY.COLUMN": {
      if (args.length > 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const isRow = fn === "ROW" || fn === "LEGACY.ROW";
      if ((fn === "LEGACY.ROW" || fn === "LEGACY.COLUMN") && args.length === 1 && args[0]!.kind === "empty_arg") {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (args.length === 0 || args[0]!.kind === "empty_arg") {
        return { status: "OK", value: isRow ? (ctx.currentRow ?? 1) : (ctx.currentCol ?? 1) };
      }
      const refNode = resolveAstToRefNode(args[0]!, ctx);
      if (!refNode) {
        // RT78-18: Propagate underlying error (#DIV/0!, #REF!) from error expressions instead of masking as #VALUE!
        const ev = evaluateAst(args[0]!, ctx);
        if (ev.status !== "OK") return ev;
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (refNode.kind === "ref") {
        return { status: "OK", value: isRow ? refNode.ref.row : refNode.ref.col };
      }
      return {
        status: "OK",
        value: isRow ? Math.min(refNode.start.row, refNode.end.row) : Math.min(refNode.start.col, refNode.end.col),
      };
    }
    case "ROWS":
    case "LEGACY.ROWS":
    case "COLUMNS":
    case "LEGACY.COLUMNS": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if ((fn === "LEGACY.ROWS" || fn === "LEGACY.COLUMNS") && args[0]!.kind === "empty_arg") {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const isRows = fn === "ROWS" || fn === "LEGACY.ROWS";
      const refNode = resolveAstToRefNode(args[0]!, ctx);
      if (refNode?.kind === "range") {
        return {
          status: "OK",
          value: isRows
            ? Math.abs(refNode.end.row - refNode.start.row) + 1
            : Math.abs(refNode.end.col - refNode.start.col) + 1,
        };
      }
      if (refNode?.kind === "ref") return { status: "OK", value: 1 };
      const ev = evaluateAst(args[0]!, ctx);
      if (ev.status !== "OK") return ev;
      if (ev.matrix) {
        return { status: "OK", value: isRows ? ev.matrix.length : (ev.matrix[0]?.length ?? 0) };
      }
      // RT20-15: Reject string literals in ROWS/COLUMNS with #VALUE! (matches Excel/Calc)
      if (typeof ev.value === "string") return { status: "ERROR", errorCode: "#VALUE!" };
      return { status: "OK", value: 1 };
    }
    case "ADDRESS":
    case "LEGACY.ADDRESS": {
      if (args.length < 2 || args.length > 5) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.ADDRESS" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      const r1 = evaluateAst(args[1]!, ctx);
      if (r1.status !== "OK") return r1;
      const rawRow = toArithNum(r0.value);
      const rawCol = toArithNum(r1.value);
      if (Number.isNaN(rawRow) || Number.isNaN(rawCol)) return { status: "ERROR", errorCode: "#VALUE!" };
      const rowNum = Math.trunc(rawRow);
      const colNum = Math.trunc(rawCol);
      if (!Number.isFinite(rawRow) || !Number.isFinite(rawCol) || rowNum < 1 || rowNum > 1_048_576 || colNum < 1 || colNum > 16_384) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      let absNum = 1;
      if (args[2] && args[2].kind !== "empty_arg") {
        const r2 = evaluateAst(args[2], ctx);
        if (r2.status !== "OK") return r2;
        if (fn === "LEGACY.ADDRESS" && typeof r2.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        const aVal = toArithNum(r2.value);
        if (Number.isNaN(aVal)) return { status: "ERROR", errorCode: "#VALUE!" };
        absNum = Math.trunc(aVal);
        if (absNum < 1 || absNum > 4) return { status: "ERROR", errorCode: "#VALUE!" };
      }
      let a1Style = true;
      if (args[3] && args[3].kind !== "empty_arg") {
        const r3 = evaluateAst(args[3], ctx);
        if (r3.status !== "OK") return r3;
        if (typeof r3.value === "boolean") a1Style = r3.value;
        else {
          const n3 = toArithNum(r3.value);
          if (Number.isNaN(n3)) return { status: "ERROR", errorCode: "#VALUE!" };
          a1Style = n3 !== 0;
        }
      }
      let sheetPrefix = "";
      if (args[4] && args[4].kind !== "empty_arg") {
        const r4 = evaluateAst(args[4], ctx);
        if (r4.status !== "OK") return r4;
        const sh = toExcelText(r4.value);
        if (sh.length > 0) {
          // RT20-12: Quote dots (`.`), R1C1-like names (`R1C1`, `R1`, `C1`, `R`, `C`), and booleans (`TRUE`/`FALSE`)!
          const needsQuote =
            !/^[A-Za-z_][A-Za-z0-9_]*$/.test(sh) ||
            /^[A-Za-z]{1,3}\d+$/.test(sh) ||
            /^(?:R\d*C\d*|R\d+|C\d+|R|C|TRUE|FALSE)$/i.test(sh);
          sheetPrefix = needsQuote ? `'${sh.replace(/'/g, "''")}'!` : `${sh}!`;
        }
      }
      if (a1Style) {
        const colLetters = indexToColLetter(colNum);
        const colPart = absNum === 1 || absNum === 3 ? `$${colLetters}` : colLetters;
        const rowPart = absNum === 1 || absNum === 2 ? `$${rowNum}` : String(rowNum);
        return { status: "OK", value: `${sheetPrefix}${colPart}${rowPart}` };
      }
      const rPart = absNum === 1 || absNum === 2 ? `R${rowNum}` : `R[${rowNum}]`;
      const cPart = absNum === 1 || absNum === 3 ? `C${colNum}` : `C[${colNum}]`;
      return { status: "OK", value: `${sheetPrefix}${rPart}${cPart}` };
    }
    case "AREAS":
    case "LEGACY.AREAS": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.AREAS" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      // RT20-16 + RT82-20: Support multi-area union `(A1:B2, C1:D2)` AND propagate #REF!/#DIV/0!/UNSUPPORTED!
      const countAreas = (nd: ExprNode): EvalResult => {
        if (nd.kind === "call" && nd.fn === "__UNION__") {
          let total = 0;
          for (const sub of nd.args) {
            const sr = countAreas(sub);
            if (sr.status !== "OK") return sr;
            total += Number(sr.value);
          }
          return { status: "OK", value: total };
        }
        if (isAstReferenceExpr(nd, ctx)) return { status: "OK", value: 1 };
        if (nd.kind === "name" || nd.kind === "call") {
          const ev = evaluateAst(nd, ctx);
          if (ev.status !== "OK") return ev;
        }
        return { status: "ERROR", errorCode: "#VALUE!" };
      };
      return countAreas(args[0]!);
    }
    // --- v3.1.0 + v9.0.0 + v9.1.0: All 12 Classic + LEGACY.* Database D* Functions! ---
    case "DSUM":
    case "LEGACY.DSUM":
    case "DAVERAGE":
    case "LEGACY.DAVERAGE":
    case "DCOUNT":
    case "LEGACY.DCOUNT":
    case "DCOUNTA":
    case "LEGACY.DCOUNTA":
    case "DMAX":
    case "LEGACY.DMAX":
    case "DMIN":
    case "LEGACY.DMIN":
    case "DGET":
    case "LEGACY.DGET":
    case "DPRODUCT":
    case "LEGACY.DPRODUCT":
    case "DSTDEV":
    case "LEGACY.DSTDEV":
    case "DSTDEVP":
    case "LEGACY.DSTDEVP":
    case "DVAR":
    case "LEGACY.DVAR":
    case "DVARP":
    case "LEGACY.DVARP": {
      const isLegacyDb = fn.startsWith("LEGACY.");
      const baseDbFn = isLegacyDb ? fn.slice(7) : fn;
      if (args.length !== 3 || (isLegacyDb && args.some((a) => a.kind === "empty_arg"))) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const dbNode = resolveAstToRefNode(args[0]!, ctx);
      const critNode = resolveAstToRefNode(args[2]!, ctx);
      if (!dbNode || dbNode.kind !== "range" || !critNode || critNode.kind !== "range") {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      // RT21-11: Use lazy matrix reading so errors in UNMATCHED rows or UNUSED columns never abort D*!
      const dbMat = readRangeMatrix2DLazy(dbNode, ctx);
      if (dbMat.status !== "OK") return dbMat;
      const critMat = readRangeMatrix2DLazy(critNode, ctx);
      if (critMat.status !== "OK") return critMat;
      if (dbMat.rows < 2 || critMat.rows < 2) return { status: "ERROR", errorCode: "#VALUE!" };

      const dbHeaders: string[] = [];
      for (const hCell of dbMat.grid[0]!) {
        if (hCell.status !== "OK") return hCell;
        dbHeaders.push(String(hCell.value ?? "").trim().toLowerCase());
      }

      let fieldColIdx: number | null = null;
      if (args[1]!.kind === "empty_arg") {
        if (baseDbFn !== "DCOUNT" && baseDbFn !== "DCOUNTA") return { status: "ERROR", errorCode: "#VALUE!" };
      } else {
        const fRes = evaluateAst(args[1]!, ctx);
        if (fRes.status !== "OK") return fRes;
        // RT80-14: Blank cell reference for `field` returns #VALUE! in Excel/Calc (omitted empty_arg handled above!)
        if (fRes.value === null || fRes.value === undefined) {
          return { status: "ERROR", errorCode: "#VALUE!" };
        } else if (typeof fRes.value === "number") {
          if (!Number.isFinite(fRes.value)) return { status: "ERROR", errorCode: "#VALUE!" };
          const idx = Math.trunc(fRes.value);
          if (idx < 1 || idx > dbMat.cols) return { status: "ERROR", errorCode: "#VALUE!" };
          fieldColIdx = idx - 1;
        } else if (typeof fRes.value === "string") {
          const key = fRes.value.trim().toLowerCase();
          // RT81-16: Reject empty string field names so "" never matches blank DB headers!
          if (!key) return { status: "ERROR", errorCode: "#VALUE!" };
          const idx = dbHeaders.indexOf(key);
          if (idx < 0) return { status: "ERROR", errorCode: "#VALUE!" };
          fieldColIdx = idx;
        } else {
          return { status: "ERROR", errorCode: "#VALUE!" };
        }
      }

      const critColMap: number[] = [];
      for (const chCell of critMat.grid[0]!) {
        if (chCell.status !== "OK") return chCell;
        const key = String(chCell.value ?? "").trim().toLowerCase();
        critColMap.push(key ? dbHeaders.indexOf(key) : -1);
      }

      const matchedCells: EvalScalar[] = [];
      let matchedRowCount = 0;

      for (let r = 1; r < dbMat.rows; r++) {
        const dbRow = dbMat.grid[r]!;
        let rowMatches = false;
        for (let cr = 1; cr < critMat.rows; cr++) {
          const critRow = critMat.grid[cr]!;
          let branchOk = true;
          for (let cc = 0; cc < critMat.cols; cc++) {
            const cCell = critRow[cc]!;
            if (cCell.status !== "OK") {
              // RT80-14: Propagate error cells in criteria range instead of silently returning 0!
              return cCell;
            }
            const cVal = cCell.value;
            // RT21-06: Only truly blank cells (null/undefined) mean "no filter"; explicit "" matches empty strings!
            if (cVal === null || cVal === undefined) continue;
            const targetCol = critColMap[cc]!;
            if (targetCol < 0) {
              if (typeof cVal === "boolean") {
                if (!cVal) {
                  branchOk = false;
                  break;
                }
              } else {
                branchOk = false;
                break;
              }
            } else {
              const targetCell = dbRow[targetCol]!;
              if (targetCell.status !== "OK") {
                branchOk = false;
                break;
              }
              if (!matchesDatabaseCriterion(targetCell.value, cVal)) {
                branchOk = false;
                break;
              }
            }
          }
          if (branchOk) {
            rowMatches = true;
            break;
          }
        }
        if (!rowMatches) continue;
        matchedRowCount++;
        if (fieldColIdx !== null) {
          const fc = dbRow[fieldColIdx]!;
          if (fc.status !== "OK") {
            // RT81-15: Never swallow UNSUPPORTED or Circular reference errors in DCOUNT/DCOUNTA!
            if (fc.status === "UNSUPPORTED" || (fc.status === "ERROR" && fc.errorCode === "#CYCLE!")) {
              return fc;
            }
            if (baseDbFn === "DCOUNT") continue;
            if (baseDbFn === "DCOUNTA") {
              matchedCells.push("__ERR__");
              continue;
            }
            return fc;
          }
          matchedCells.push(fc.value);
        }
      }

      if (baseDbFn === "DGET") {
        if (matchedRowCount === 0) return { status: "ERROR", errorCode: "#VALUE!" };
        if (matchedRowCount > 1) return { status: "ERROR", errorCode: "#NUM!" };
        const v = matchedCells[0];
        return { status: "OK", value: v === undefined || v === null ? 0 : v };
      }
      if (baseDbFn === "DCOUNT") {
        if (fieldColIdx === null) return { status: "OK", value: matchedRowCount };
        let cnt = 0;
        for (const v of matchedCells) if (typeof v === "number") cnt++;
        return { status: "OK", value: cnt };
      }
      if (baseDbFn === "DCOUNTA") {
        if (fieldColIdx === null) return { status: "OK", value: matchedRowCount };
        // RT21-11: In Excel/Calc, DCOUNTA counts any non-null cell (including explicit "" strings and error cells)!
        let cnt = 0;
        for (const v of matchedCells) if (v !== null && v !== undefined) cnt++;
        return { status: "OK", value: cnt };
      }

      const nums = matchedCells.filter((v): v is number => typeof v === "number");
      if (baseDbFn === "DSUM") {
        const s = nums.reduce((a, b) => a + b, 0);
        return Number.isFinite(s) ? { status: "OK", value: s } : { status: "ERROR", errorCode: "#NUM!" };
      }
      if (baseDbFn === "DMAX") {
        if (nums.length === 0) return { status: "OK", value: 0 };
        let mx = nums[0]!;
        for (let i = 1; i < nums.length; i++) if (nums[i]! > mx) mx = nums[i]!;
        return { status: "OK", value: mx };
      }
      if (baseDbFn === "DMIN") {
        if (nums.length === 0) return { status: "OK", value: 0 };
        let mn = nums[0]!;
        for (let i = 1; i < nums.length; i++) if (nums[i]! < mn) mn = nums[i]!;
        return { status: "OK", value: mn };
      }
      if (baseDbFn === "DPRODUCT") {
        if (nums.length === 0) return { status: "OK", value: 0 };
        // RT81-14: Short-circuit exact 0 factor when all values are finite so [1e200, 1e200, 0] -> 0 (NOT NaN/#NUM!)
        if (nums.every((x) => Number.isFinite(x)) && nums.some((x) => x === 0)) return { status: "OK", value: 0 };
        let p = 1;
        for (const x of nums) p *= x;
        return Number.isFinite(p) ? { status: "OK", value: p } : { status: "ERROR", errorCode: "#NUM!" };
      }
      if (baseDbFn === "DAVERAGE") {
        if (nums.length === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
        const directSum = nums.reduce((a, b) => a + b, 0);
        if (Number.isFinite(directSum)) return { status: "OK", value: directSum / nums.length };
        // RT81-14: Overflow-safe scaled average so [1e308, 1e308] -> 1e308 instead of Infinity!
        let maxAbs = 0;
        for (let i = 0; i < nums.length; i++) if (Math.abs(nums[i]!) > maxAbs) maxAbs = Math.abs(nums[i]!);
        if (maxAbs === 0) return { status: "OK", value: 0 };
        let sumScaled = 0;
        for (let i = 0; i < nums.length; i++) sumScaled += nums[i]! / maxAbs;
        const avg = (sumScaled / nums.length) * maxAbs;
        return Number.isFinite(avg) ? { status: "OK", value: avg } : { status: "ERROR", errorCode: "#NUM!" };
      }
      // RT81-12: Scale-invariant two-pass variance/stddev prevents 1e200 overflow & 1e-200 underflow while keeping exact unscaled precision for normal magnitudes!
      const isSample = baseDbFn === "DSTDEV" || baseDbFn === "DVAR";
      if (nums.length < (isSample ? 2 : 1)) return { status: "ERROR", errorCode: "#DIV/0!" };
      let maxAbs = 0;
      for (let i = 0; i < nums.length; i++) {
        const a = Math.abs(nums[i]!);
        if (a > maxAbs) maxAbs = a;
      }
      if (maxAbs === 0) return { status: "OK", value: 0 };
      const isStd = baseDbFn === "DSTDEV" || baseDbFn === "DSTDEVP";
      const denom = isSample ? nums.length - 1 : nums.length;
      if (maxAbs >= 1e-100 && maxAbs <= 1e100) {
        const mean = nums.reduce((a, b) => a + b, 0) / nums.length;
        const ss = nums.reduce((a, b) => a + (b - mean) ** 2, 0);
        const variance = ss / denom;
        return { status: "OK", value: isStd ? Math.sqrt(variance) : variance };
      }
      let sumScaled = 0;
      for (let i = 0; i < nums.length; i++) sumScaled += nums[i]! / maxAbs;
      const meanScaled = sumScaled / nums.length;
      let ssScaled = 0;
      for (let i = 0; i < nums.length; i++) {
        const d = nums[i]! / maxAbs - meanScaled;
        ssScaled += d * d;
      }
      const varScaled = ssScaled / denom;
      const out = isStd ? Math.sqrt(varScaled) * maxAbs : varScaled * maxAbs * maxAbs;
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "COUNTBLANK":
    case "LEGACY.COUNTBLANK": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.COUNTBLANK" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const refNode = resolveAstToRefNode(args[0]!, ctx);
      if (!refNode) {
        // RT78-18: Propagate underlying error (#DIV/0!, #REF!) from error expressions instead of masking as #VALUE!
        const ev = evaluateAst(args[0]!, ctx);
        if (ev.status !== "OK") return ev;
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (refNode.kind === "ref") {
        const sh = refNode.ref.sheet ?? ctx.currentSheet;
        const r = ctx.getCellValue(sh, refNode.ref.col, refNode.ref.row);
        if (r.status === "UNSUPPORTED" || (r.status === "ERROR" && r.reason?.startsWith("Circular reference"))) return r;
        if (r.status !== "OK") return { status: "OK", value: 0 };
        return { status: "OK", value: r.value === null || r.value === "" ? 1 : 0 };
      }
      // RT21-09: Iterate range cells directly — ERROR cells are non-blank (0 contribution), matching Excel/Calc!
      const sheet = refNode.start.sheet ?? ctx.currentSheet;
      const c1 = Math.min(refNode.start.col, refNode.end.col);
      const c2 = Math.max(refNode.start.col, refNode.end.col);
      const r1 = Math.min(refNode.start.row, refNode.end.row);
      const r2 = Math.max(refNode.start.row, refNode.end.row);
      if ((c2 - c1 + 1) * (r2 - r1 + 1) > MAX_RANGE_CELLS) {
        return { status: "UNSUPPORTED", reason: "Range exceeded safety cell cap." };
      }
      let blanks = 0;
      for (let r = r1; r <= r2; r++) {
        for (let c = c1; c <= c2; c++) {
          const ev = ctx.getCellValue(sheet, c, r);
          if (ev.status === "UNSUPPORTED" || (ev.status === "ERROR" && ev.reason?.startsWith("Circular reference"))) return ev;
          if (ev.status === "OK" && (ev.value === null || ev.value === undefined || ev.value === "")) blanks++;
        }
      }
      return { status: "OK", value: blanks };
    }
    case "AVERAGEA":
    case "LEGACY.AVERAGEA":
    case "MAXA":
    case "LEGACY.MAXA":
    case "MINA":
    case "LEGACY.MINA":
    case "STDEVA":
    case "LEGACY.STDEVA":
    case "STDEVPA":
    case "LEGACY.STDEVPA":
    case "VARA":
    case "LEGACY.VARA":
    case "VARPA":
    case "LEGACY.VARPA": {
      if (
        args.length < 1 ||
        ((fn === "LEGACY.AVERAGEA" || fn === "LEGACY.MAXA" || fn === "LEGACY.MINA") && args.some((a) => a.kind === "empty_arg"))
      ) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const vals: number[] = [];
      for (const arg of args) {
        if (arg.kind === "empty_arg") {
          vals.push(0);
          continue;
        }
        const refNode = resolveAstToRefNode(arg, ctx);
        if (refNode?.kind === "range") {
          const cells = collectRangeCells(refNode, ctx);
          if (cells.status !== "OK") return cells;
          for (const v of cells.values) {
            if (v === null || v === undefined) continue;
            if (typeof v === "number") vals.push(v);
            else if (typeof v === "boolean") vals.push(v ? 1 : 0);
            else if (typeof v === "string") vals.push(0);
          }
        } else if (refNode?.kind === "ref") {
          const sh = refNode.ref.sheet ?? ctx.currentSheet;
          const r = ctx.getCellValue(sh, refNode.ref.col, refNode.ref.row);
          if (r.status !== "OK") return r;
          if (r.value === null || r.value === undefined) continue;
          if (typeof r.value === "number") vals.push(r.value);
          else if (typeof r.value === "boolean") vals.push(r.value ? 1 : 0);
          else if (typeof r.value === "string") vals.push(0);
        } else {
          const r = evaluateAst(arg, ctx);
          if (r.status !== "OK") return r;
          if (r.matrix) {
            if (r.matrixErrors) {
              const firstErr = Object.values(r.matrixErrors)[0];
              if (firstErr) return { status: "ERROR", errorCode: firstErr };
            }
            for (const row of r.matrix) {
              for (const v of row) {
                if (v === null || v === undefined) continue;
                if (typeof v === "number") vals.push(v);
                else if (typeof v === "boolean") vals.push(v ? 1 : 0);
                else if (typeof v === "string") vals.push(0);
              }
            }
          } else if (typeof r.value === "number") vals.push(r.value);
          else if (typeof r.value === "boolean") vals.push(r.value ? 1 : 0);
          else if (r.value === null || r.value === undefined) vals.push(0);
          else {
            const n = toArithNum(r.value);
            if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
            vals.push(n);
          }
        }
      }
      // RT21-18: Explicit loops (NEVER Math.max(...vals) spread) to prevent RangeError on large ranges!
      if (fn === "MAXA" || fn === "LEGACY.MAXA") {
        if (vals.length === 0) return { status: "OK", value: 0 };
        let mx = vals[0]!;
        for (let i = 1; i < vals.length; i++) if (vals[i]! > mx) mx = vals[i]!;
        return { status: "OK", value: mx };
      }
      if (fn === "MINA" || fn === "LEGACY.MINA") {
        if (vals.length === 0) return { status: "OK", value: 0 };
        let mn = vals[0]!;
        for (let i = 1; i < vals.length; i++) if (vals[i]! < mn) mn = vals[i]!;
        return { status: "OK", value: mn };
      }
      if (fn === "AVERAGEA" || fn === "LEGACY.AVERAGEA") {
        if (vals.length === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
        const directSum = vals.reduce((a, b) => a + b, 0);
        if (Number.isFinite(directSum)) return { status: "OK", value: directSum / vals.length };
        // RT81-14: Overflow-safe scaled average so AVERAGEA(1e308, 1e308) -> 1e308 instead of Infinity!
        let maxAbs = 0;
        for (let i = 0; i < vals.length; i++) if (Math.abs(vals[i]!) > maxAbs) maxAbs = Math.abs(vals[i]!);
        if (maxAbs === 0) return { status: "OK", value: 0 };
        let sumScaled = 0;
        for (let i = 0; i < vals.length; i++) sumScaled += vals[i]! / maxAbs;
        const avg = (sumScaled / vals.length) * maxAbs;
        return Number.isFinite(avg) ? { status: "OK", value: avg } : { status: "ERROR", errorCode: "#NUM!" };
      }
      const isSample = fn === "STDEVA" || fn === "LEGACY.STDEVA" || fn === "VARA" || fn === "LEGACY.VARA";
      if (vals.length < (isSample ? 2 : 1)) return { status: "ERROR", errorCode: "#DIV/0!" };
      // RT48-10: Scale-invariant two-pass variance/stddev prevents 1e200 overflow & 1e-200 underflow!
      let maxAbs = 0;
      for (let i = 0; i < vals.length; i++) {
        const a = Math.abs(vals[i]!);
        if (a > maxAbs) maxAbs = a;
      }
      if (maxAbs === 0) return { status: "OK", value: 0 };
      let sumScaled = 0;
      for (let i = 0; i < vals.length; i++) sumScaled += vals[i]! / maxAbs;
      const meanScaled = sumScaled / vals.length;
      let ssScaled = 0;
      for (let i = 0; i < vals.length; i++) {
        const d = vals[i]! / maxAbs - meanScaled;
        ssScaled += d * d;
      }
      const varScaled = ssScaled / (isSample ? vals.length - 1 : vals.length);
      const isStd = fn === "STDEVA" || fn === "LEGACY.STDEVA" || fn === "STDEVPA" || fn === "LEGACY.STDEVPA";
      const out = isStd ? Math.sqrt(varScaled) * maxAbs : varScaled * maxAbs * maxAbs;
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "TIME":
    case "LEGACY.TIME": {
      if (args.length !== 3) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.TIME" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      const r1 = evaluateAst(args[1]!, ctx);
      if (r1.status !== "OK") return r1;
      const r2 = evaluateAst(args[2]!, ctx);
      if (r2.status !== "OK") return r2;
      if (fn === "LEGACY.TIME" && (typeof r0.value === "boolean" || typeof r1.value === "boolean" || typeof r2.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const hRaw = toArithNum(r0.value);
      const mRaw = toArithNum(r1.value);
      const sRaw = toArithNum(r2.value);
      if (Number.isNaN(hRaw) || Number.isNaN(mRaw) || Number.isNaN(sRaw)) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (!Number.isFinite(hRaw) || !Number.isFinite(mRaw) || !Number.isFinite(sRaw)) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const h = Math.trunc(hRaw);
      const m = Math.trunc(mRaw);
      const s = Math.trunc(sRaw);
      if (h > 32767 || m > 32767 || s > 32767 || h < -32768 || m < -32768 || s < -32768) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const totalSec = h * 3600 + m * 60 + s;
      if (totalSec < 0) return { status: "ERROR", errorCode: "#NUM!" };
      return { status: "OK", value: (totalSec % 86400) / 86400 };
    }
    case "HOUR":
    case "LEGACY.HOUR":
    case "MINUTE":
    case "LEGACY.MINUTE":
    case "SECOND":
    case "LEGACY.SECOND": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const isLegHms = fn.startsWith("LEGACY.");
      if (isLegHms && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      if (isLegHms && typeof r0.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      let serial: number;
      if (typeof r0.value === "string") {
        const t = parseExcelTimeString(r0.value);
        if (t !== null) {
          serial = t;
        } else {
          // RT21-13: Accept pure date strings like HOUR("2025-07-01") -> 0!
          const dv = parseExcelDateValueString(r0.value);
          if (dv !== null) {
            serial = dv;
          } else {
            const n = toArithNum(r0.value);
            if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
            serial = n;
          }
        }
      } else {
        serial = toArithNum(r0.value);
        if (Number.isNaN(serial)) return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (!Number.isFinite(serial) || serial < 0) return { status: "ERROR", errorCode: "#NUM!" };
      const frac = serial - Math.floor(serial);
      const totalSec = Math.round(frac * 86400) % 86400;
      if (fn === "HOUR" || fn === "LEGACY.HOUR") return { status: "OK", value: Math.floor(totalSec / 3600) };
      if (fn === "MINUTE" || fn === "LEGACY.MINUTE") return { status: "OK", value: Math.floor((totalSec % 3600) / 60) };
      return { status: "OK", value: totalSec % 60 };
    }
    case "TIMEVALUE":
    case "LEGACY.TIMEVALUE": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.TIMEVALUE" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      if (typeof r0.value !== "string") return { status: "ERROR", errorCode: "#VALUE!" };
      const tv = parseExcelTimeString(r0.value);
      return tv === null ? { status: "ERROR", errorCode: "#VALUE!" } : { status: "OK", value: tv };
    }
    case "DATEVALUE":
    case "LEGACY.DATEVALUE": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.DATEVALUE" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      if (typeof r0.value !== "string") return { status: "ERROR", errorCode: "#VALUE!" };
      const dv = parseExcelDateValueString(r0.value);
      return dv === null ? { status: "ERROR", errorCode: "#VALUE!" } : { status: "OK", value: dv };
    }
    case "LOOKUP":
    case "LEGACY.LOOKUP": {
      if (args.length < 2 || args.length > 3) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.LOOKUP" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const lvRes = evaluateAst(args[0]!, ctx);
      if (lvRes.status !== "OK") return lvRes;
      // RT21-10: Coerce blank cell ref lookup_value (null) to 0 (matches Excel/Calc!)
      const lv: EvalScalar = lvRes.value === null || lvRes.value === undefined ? 0 : lvRes.value;
      const readLookupGrid = (
        arg: ExprNode,
      ): { status: "OK"; rows: number; cols: number; grid: LazyCell[][] } | { status: "ERROR" | "UNSUPPORTED"; errorCode?: string; reason?: string } => {
        const refN = resolveAstToRefNode(arg, ctx);
        if (refN) return readRefOrRangeMatrix2DLazy(refN, ctx);
        // RT78-16: Support array literals & dynamic arrays (VSTACK/HSTACK/SEQUENCE) inside LOOKUP / LEGACY.LOOKUP!
        const mat = getRangeMatrix(arg, ctx, { allowErrors: true });
        if (mat.status !== "OK") return { status: mat.status, errorCode: mat.errorCode, reason: mat.reason };
        const grid: LazyCell[][] = mat.matrix.map((row, r) =>
          row.map((val, c) => {
            const err = mat.matrixErrors?.[`${r},${c}`];
            return err ? { status: "ERROR" as const, errorCode: err } : { status: "OK" as const, value: val ?? null };
          }),
        );
        return { status: "OK", rows: grid.length, cols: grid[0]?.length ?? 0, grid };
      };
      const vecMat = readLookupGrid(args[1]!);
      if (vecMat.status !== "OK") return vecMat;

      let lookupArr: LazyCell[];
      let resultArr: LazyCell[];

      if (args.length === 2 || args[2]!.kind === "empty_arg") {
        if (vecMat.cols > vecMat.rows) {
          lookupArr = vecMat.grid[0]!;
          resultArr = vecMat.grid[vecMat.rows - 1]!;
        } else {
          lookupArr = vecMat.grid.map((row) => row[0]!);
          resultArr = vecMat.grid.map((row) => row[vecMat.cols - 1]!);
        }
      } else {
        // RT21-10: Vector form requires 1D lookup_vector & 1D result_vector (reject 2D ranges with #N/A!)
        if (vecMat.rows > 1 && vecMat.cols > 1) return { status: "ERROR", errorCode: "#N/A" };
        lookupArr = vecMat.rows === 1 ? vecMat.grid[0]! : vecMat.grid.map((row) => row[0]!);
        const resMat = readLookupGrid(args[2]!);
        if (resMat.status !== "OK") return resMat;
        if (resMat.rows > 1 && resMat.cols > 1) return { status: "ERROR", errorCode: "#N/A" };
        resultArr = resMat.rows === 1 ? resMat.grid[0]! : resMat.grid.map((row) => row[0]!);
      }

      let matchIdx = -1;
      for (let i = 0; i < lookupArr.length; i++) {
        const cell = lookupArr[i]!;
        if (cell.status !== "OK") continue;
        const cur = cell.value;
        if (cur === null || cur === undefined) continue;
        if (typeof cur !== typeof lv) continue;
        if (typeof lv === "number" && typeof cur === "number") {
          if (cur <= lv) matchIdx = i;
          else break;
        } else if (typeof lv === "string" && typeof cur === "string") {
          if (cur.toLowerCase() <= lv.toLowerCase()) matchIdx = i;
          else break;
        } else if (typeof lv === "boolean" && typeof cur === "boolean") {
          if (Number(cur) <= Number(lv)) matchIdx = i;
          else break;
        }
      }
      if (matchIdx < 0 || matchIdx >= resultArr.length) return { status: "ERROR", errorCode: "#N/A" };
      const outCell = resultArr[matchIdx]!;
      if (outCell.status !== "OK") return outCell;
      return { status: "OK", value: outCell.value === undefined || outCell.value === null ? 0 : outCell.value };
    }
    case "MDETERM":
    case "LEGACY.MDETERM": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.MDETERM" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const gm = getRangeMatrix(args[0]!, ctx);
      if (gm.status !== "OK") return gm;
      const rows = gm.matrix.length;
      const cols = gm.matrix[0]?.length ?? 0;
      if (rows !== cols || rows < 1) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      // RT21-12: Matrices > 64x64 return honest UNSUPPORTED instead of false #VALUE!
      if (rows > 64) {
        return { status: "UNSUPPORTED", reason: `MDETERM matrix size ${rows}x${cols} exceeds 64x64 evaluator cap.` };
      }
      const n = rows;
      const a: number[][] = [];
      for (let i = 0; i < n; i++) {
        const row: number[] = [];
        for (let j = 0; j < n; j++) {
          const v = gm.matrix[i]![j];
          if (typeof v !== "number" || !Number.isFinite(v)) return { status: "ERROR", errorCode: "#VALUE!" };
          row.push(v);
        }
        a.push(row);
      }
      // RT21-12 + RT82-25: Track exact direct product for normal magnitudes (zero ULP drift on small integer matrices!) and fall back to sign + log(|pivot|) if |det| exceeds 1e150 or drops below 1e-150!
      let detDirect = 1;
      let useLogSpace = false;
      let detSign = 1;
      let logAbsDet = 0;
      for (let col = 0; col < n; col++) {
        let pivotRow = col;
        let maxAbs = Math.abs(a[col]![col]!);
        for (let r = col + 1; r < n; r++) {
          const v = Math.abs(a[r]![col]!);
          if (v > maxAbs) {
            maxAbs = v;
            pivotRow = r;
          }
        }
        if (maxAbs === 0) return { status: "OK", value: 0 };
        if (pivotRow !== col) {
          const tmp = a[col]!;
          a[col] = a[pivotRow]!;
          a[pivotRow] = tmp;
          detSign = -detSign;
          detDirect = -detDirect;
        }
        const pivot = a[col]![col]!;
        if (pivot < 0) detSign = -detSign;
        logAbsDet += Math.log(Math.abs(pivot));
        if (!useLogSpace) {
          const nextDirect = detDirect * pivot;
          if (!Number.isFinite(nextDirect) || Math.abs(nextDirect) > 1e150 || (Math.abs(nextDirect) > 0 && Math.abs(nextDirect) < 1e-150)) {
            useLogSpace = true;
          } else {
            detDirect = nextDirect;
          }
        }
        for (let r = col + 1; r < n; r++) {
          const factor = a[r]![col]! / pivot;
          if (factor === 0) continue;
          for (let c = col + 1; c < n; c++) {
            a[r]![c] = a[r]![c]! - factor * a[col]![c]!;
          }
        }
      }
      const det = useLogSpace ? detSign * Math.exp(logAbsDet) : detDirect;
      if (!Number.isFinite(det)) return { status: "ERROR", errorCode: "#NUM!" };
      return { status: "OK", value: Object.is(det, -0) ? 0 : det };
    }
    // --- v3.2.0: +24 Powerhouse Institutional Excel Functions (359 -> 383!) ---
    // (7 legacy aliases wired above + 17 new: AGGREGATE, TEXT, CONCATENATE, ISERR, CEILING, FLOOR, HYPERLINK,
    //  BINOM.DIST.RANGE, BESSELI/J/K/Y, AMORLINC/AMORDEGRC, ODDLPRICE/ODDLYIELD, CONVERT!)
    case "ISERR":
    case "LEGACY.ISERR": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.ISERR" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const r = evaluateAst(args[0]!, ctx);
      if (r.status === "UNSUPPORTED") return r;
      if (r.status === "ERROR" && r.reason?.startsWith("Circular reference")) return r;
      return { status: "OK", value: r.status === "ERROR" && r.errorCode !== "#N/A" };
    }
    case "CONCATENATE":
    case "LEGACY.CONCATENATE": {
      if (args.length < 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.CONCATENATE" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      let out = "";
      for (const a of args) {
        if (a.kind === "empty_arg") continue;
        if (a.kind === "range") {
          const vals = collectRangeCells(a, ctx);
          if (vals.status === "ERROR") return { status: "ERROR", errorCode: vals.errorCode ?? "#VALUE!" };
          if (vals.status !== "OK") return { status: "UNSUPPORTED", reason: vals.reason ?? "Unsupported range in CONCATENATE." };
          for (const rv of vals.values) {
            out += toExcelText(rv);
            if (out.length > 32767) return { status: "ERROR", errorCode: "#VALUE!" };
          }
          continue;
        }
        const r = evaluateAst(a, ctx);
        if (r.status !== "OK") return r;
        out += toExcelText(r.value);
        if (out.length > 32767) return { status: "ERROR", errorCode: "#VALUE!" };
      }
      return { status: "OK", value: out };
    }
    case "HYPERLINK":
    case "LEGACY.HYPERLINK": {
      if (args.length < 1 || args.length > 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.HYPERLINK" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const linkR = evaluateAst(args[0]!, ctx);
      if (linkR.status !== "OK") return linkR;
      if (args.length === 2) {
        // RT22-20: Explicit empty 2nd arg `HYPERLINK("https://...",)` evaluates to 0 in Excel!
        if (args[1]!.kind === "empty_arg") return { status: "OK", value: 0 };
        const fr = evaluateAst(args[1]!, ctx);
        if (fr.status !== "OK") return fr;
        return { status: "OK", value: fr.value ?? 0 };
      }
      return { status: "OK", value: toExcelText(linkR.value) };
    }
    case "CEILING":
    case "LEGACY.CEILING":
    case "FLOOR":
    case "LEGACY.FLOOR": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      const isLegacyCf = fn.startsWith("LEGACY.");
      if (isLegacyCf && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      const r1 = evaluateAst(args[1]!, ctx);
      if (r1.status !== "OK") return r1;
      if (isLegacyCf && (typeof r0.value === "boolean" || typeof r1.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const num = toArithNum(r0.value);
      const sig = toArithNum(r1.value);
      if (Number.isNaN(num) || Number.isNaN(sig)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(num) || !Number.isFinite(sig)) return { status: "ERROR", errorCode: "#NUM!" };
      const baseCf = isLegacyCf ? fn.slice(7) : fn;
      if (sig === 0) {
        if (baseCf === "CEILING") return { status: "OK", value: 0 };
        return num === 0 ? { status: "OK", value: 0 } : { status: "ERROR", errorCode: "#DIV/0!" };
      }
      if (num > 0 && sig < 0) return { status: "ERROR", errorCode: "#NUM!" };
      if (num === 0) return { status: "OK", value: 0 };
      const ratio = num / sig;
      if (!Number.isFinite(ratio)) return { status: "ERROR", errorCode: "#NUM!" };
      // RT22-12: Relative-to-ratio snap guard so tiny numbers like CEILING(1e-13, 1) -> 1 (NEVER 0)!
      const rounded = Math.round(ratio);
      const isExactInt = rounded !== 0 && Math.abs(ratio - rounded) <= Math.abs(ratio) * 1e-12;
      const mult = isExactInt ? rounded : baseCf === "CEILING" ? Math.ceil(ratio) : Math.floor(ratio);
      const out = mult * sig;
      return Number.isFinite(out) ? { status: "OK", value: Object.is(out, -0) ? 0 : out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "AGGREGATE":
    case "LEGACY.AGGREGATE": {
      if (args.length < 3) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.AGGREGATE" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const fRes = evaluateAst(args[0]!, ctx);
      if (fRes.status !== "OK") return fRes;
      const oRes = evaluateAst(args[1]!, ctx);
      if (oRes.status !== "OK") return oRes;
      const fnNum = Math.trunc(toArithNum(fRes.value));
      const optNum = Math.trunc(toArithNum(oRes.value));
      if (!Number.isFinite(fnNum) || !Number.isFinite(optNum) || fnNum < 1 || fnNum > 19 || optNum < 0 || optNum > 7) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const ignoreNested = optNum <= 3;
      const ignoreErrors = optNum === 2 || optNum === 3 || optNum === 6 || optNum === 7;
      const ignoreHidden = optNum === 1 || optNum === 3 || optNum === 5 || optNum === 7;
      const isArrayK = fnNum >= 14 && fnNum <= 19;
      if (isArrayK && args.length !== 4) return { status: "ERROR", errorCode: "#VALUE!" };

      const refArgs = isArrayK ? [args[2]!] : args.slice(2);
      const nums: number[] = [];
      let nonEmptyCount = 0;

      for (const a of refArgs) {
        if (a.kind === "empty_arg") continue;
        const rn = resolveAstToRefNode(a, ctx);
        if (rn?.kind === "range") {
          if (rn.start.sheetEnd || rn.end.sheetEnd) {
            return { status: "UNSUPPORTED", reason: "3D sheet range reference is not modeled." };
          }
          const sh = rn.start.sheet ?? ctx.currentSheet;
          const c1 = Math.min(rn.start.col, rn.end.col);
          const c2 = Math.max(rn.start.col, rn.end.col);
          const r1 = Math.min(rn.start.row, rn.end.row);
          const r2 = Math.max(rn.start.row, rn.end.row);
          if ((c2 - c1 + 1) * (r2 - r1 + 1) > MAX_RANGE_CELLS) {
            return { status: "UNSUPPORTED", reason: "Range exceeded safety cell cap." };
          }
          for (let r = r1; r <= r2; r++) {
            if (ignoreHidden && ctx.isRowHidden?.(sh, r)) continue;
            for (let c = c1; c <= c2; c++) {
              // RT22-11: Skip nested SUBTOTAL/AGGREGATE cells when options 0..3!
              if (ignoreNested && ctx.isCellFormulaSubtotal?.(sh, c, r)) continue;
              const ev = ctx.getCellValue(sh, c, r);
              if (ev.status === "UNSUPPORTED") return ev;
              if (ev.status === "ERROR") {
                if (ignoreErrors) continue;
                return ev;
              }
              // RT84-11: Excel COUNTA counts empty-string "" results (only null/undefined are blank)!
              if (ev.value !== null && ev.value !== undefined) nonEmptyCount++;
              if (typeof ev.value === "number") nums.push(ev.value);
            }
          }
        } else if (rn?.kind === "ref") {
          if (rn.ref.sheetEnd) {
            return { status: "UNSUPPORTED", reason: "3D sheet range reference is not modeled." };
          }
          const sh = rn.ref.sheet ?? ctx.currentSheet;
          if (ignoreHidden && ctx.isRowHidden?.(sh, rn.ref.row)) continue;
          if (ignoreNested && ctx.isCellFormulaSubtotal?.(sh, rn.ref.col, rn.ref.row)) continue;
          const ev = ctx.getCellValue(sh, rn.ref.col, rn.ref.row);
          if (ev.status === "UNSUPPORTED") return ev;
          if (ev.status === "ERROR") {
            if (ignoreErrors) continue;
            return ev;
          }
          if (ev.value !== null && ev.value !== undefined) nonEmptyCount++;
          if (typeof ev.value === "number") nums.push(ev.value);
        } else {
          // RT84-02: Evaluate non-ref array expressions (e.g. A1:A5/B1:B5, FILTER(...), {1,2,3}) in elementwise array context!
          const arrCtx = isArrayK ? { ...ctx, _arrayContext: true } : ctx;
          const gm = getRangeMatrix(a, arrCtx, { allowErrors: ignoreErrors });
          if (gm.status === "UNSUPPORTED") return gm;
          if (gm.status === "ERROR") {
            if (ignoreErrors) continue;
            return gm;
          }
          for (let r = 0; r < gm.matrix.length; r++) {
            const row = gm.matrix[r]!;
            for (let c = 0; c < row.length; c++) {
              const cellErr = gm.matrixErrors?.[`${r},${c}`];
              if (cellErr) {
                if (ignoreErrors) continue;
                return { status: "ERROR", errorCode: cellErr };
              }
              const v = row[c];
              if (v !== null && v !== undefined) nonEmptyCount++;
              if (typeof v === "number") nums.push(v);
            }
          }
        }
      }

      if (fnNum === 2) return { status: "OK", value: nums.length };
      if (fnNum === 3) return { status: "OK", value: nonEmptyCount };
      if (fnNum === 9) {
        let maxAbs = 0;
        for (const x of nums) if (Math.abs(x) > maxAbs) maxAbs = Math.abs(x);
        if (maxAbs > 1e100) {
          let scaled = 0;
          for (const x of nums) scaled += x / maxAbs;
          const res = scaled * maxAbs;
          return Number.isFinite(res) ? { status: "OK", value: res } : { status: "ERROR", errorCode: "#NUM!" };
        }
        return { status: "OK", value: nums.reduce((a, b) => a + b, 0) };
      }
      if (fnNum === 6) {
        if (nums.length === 0) return { status: "OK", value: 0 };
        // RT84-11: Exact zero short-circuit so 1e308 * 10 * 0 = 0 (not NaN/#NUM!)
        if (nums.some((x) => x === 0)) return { status: "OK", value: 0 };
        let p = 1;
        for (const x of nums) p *= x;
        return Number.isFinite(p) ? { status: "OK", value: p } : { status: "ERROR", errorCode: "#NUM!" };
      }
      if (fnNum === 1) {
        if (nums.length === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
        let maxAbs = 0;
        for (const x of nums) if (Math.abs(x) > maxAbs) maxAbs = Math.abs(x);
        if (maxAbs > 1e100) {
          let scaled = 0;
          for (const x of nums) scaled += x / maxAbs;
          const avg = (scaled / nums.length) * maxAbs;
          return Number.isFinite(avg) ? { status: "OK", value: avg } : { status: "ERROR", errorCode: "#NUM!" };
        }
        return { status: "OK", value: nums.reduce((a, b) => a + b, 0) / nums.length };
      }
      if (fnNum === 4) {
        if (nums.length === 0) return { status: "OK", value: 0 };
        let mx = nums[0]!;
        for (let i = 1; i < nums.length; i++) if (nums[i]! > mx) mx = nums[i]!;
        return { status: "OK", value: mx };
      }
      if (fnNum === 5) {
        if (nums.length === 0) return { status: "OK", value: 0 };
        let mn = nums[0]!;
        for (let i = 1; i < nums.length; i++) if (nums[i]! < mn) mn = nums[i]!;
        return { status: "OK", value: mn };
      }
      if (fnNum === 7 || fnNum === 8 || fnNum === 10 || fnNum === 11) {
        const isSample = fnNum === 7 || fnNum === 10;
        if (nums.length < (isSample ? 2 : 1)) return { status: "ERROR", errorCode: "#DIV/0!" };
        // RT84-11: Scale-invariant overflow-safe STDEV/VAR at 1e160 while keeping exact direct math for normal values!
        let maxAbs = 0;
        for (const x of nums) if (Math.abs(x) > maxAbs) maxAbs = Math.abs(x);
        const scale = maxAbs > 1e100 || (maxAbs > 0 && maxAbs < 1e-100) ? maxAbs : 1;
        const meanS = nums.reduce((a, b) => a + b / scale, 0) / nums.length;
        const ssS = nums.reduce((a, b) => {
          const d = b / scale - meanS;
          return a + d * d;
        }, 0);
        const denom = isSample ? nums.length - 1 : nums.length;
        if (fnNum === 7 || fnNum === 8) {
          const sd = Math.sqrt(ssS / denom) * scale;
          return Number.isFinite(sd) ? { status: "OK", value: sd } : { status: "ERROR", errorCode: "#NUM!" };
        }
        const variance = (ssS / denom) * scale * scale;
        return Number.isFinite(variance) ? { status: "OK", value: variance } : { status: "ERROR", errorCode: "#NUM!" };
      }
      const sorted = [...nums].sort((a, b) => a - b);
      if (fnNum === 12) {
        if (sorted.length === 0) return { status: "ERROR", errorCode: "#NUM!" };
        const mid = Math.floor(sorted.length / 2);
        return { status: "OK", value: sorted.length % 2 === 1 ? sorted[mid]! : (sorted[mid - 1]! + sorted[mid]!) / 2 };
      }
      if (fnNum === 13) {
        // RT22-11: MODE.SNGL tie-break returns FIRST element in array order reaching max frequency!
        const counts = new Map<number, number>();
        let bestCount = 1;
        for (const x of nums) {
          const c = (counts.get(x) ?? 0) + 1;
          counts.set(x, c);
          if (c > bestCount) bestCount = c;
        }
        if (bestCount < 2) return { status: "ERROR", errorCode: "#N/A" };
        for (const x of nums) {
          if (counts.get(x) === bestCount) return { status: "OK", value: x };
        }
        return { status: "ERROR", errorCode: "#N/A" };
      }
      // 14..19 require k argument
      const kRes = evaluateAst(args[3]!, ctx);
      if (kRes.status !== "OK") return kRes;
      const kVal = toArithNum(kRes.value);
      if (Number.isNaN(kVal) || !Number.isFinite(kVal)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (sorted.length === 0) return { status: "ERROR", errorCode: "#NUM!" };
      if (fnNum === 14 || fnNum === 15) {
        const ki = Math.trunc(kVal);
        if (ki < 1 || ki > sorted.length) return { status: "ERROR", errorCode: "#NUM!" };
        return { status: "OK", value: fnNum === 14 ? sorted[sorted.length - ki]! : sorted[ki - 1]! };
      }
      const isExc = fnNum === 18 || fnNum === 19;
      if ((fnNum === 17 || fnNum === 19) && kVal < 0) return { status: "ERROR", errorCode: "#NUM!" };
      const p = fnNum === 17 || fnNum === 19 ? Math.trunc(kVal) / 4 : kVal;
      if (isExc) {
        if (p <= 0 || p >= 1) return { status: "ERROR", errorCode: "#NUM!" };
        const pos = p * (sorted.length + 1);
        if (pos < 1 || pos > sorted.length) return { status: "ERROR", errorCode: "#NUM!" };
        const lo = Math.floor(pos) - 1;
        const hi = Math.ceil(pos) - 1;
        const frac = pos - Math.floor(pos);
        return { status: "OK", value: sorted[lo]! + frac * (sorted[hi]! - sorted[lo]!) };
      }
      if (p < 0 || p > 1) return { status: "ERROR", errorCode: "#NUM!" };
      const pos = p * (sorted.length - 1);
      const lo = Math.floor(pos);
      const hi = Math.ceil(pos);
      const frac = pos - lo;
      return { status: "OK", value: sorted[lo]! + frac * (sorted[hi]! - sorted[lo]!) };
    }
    case "TEXT":
    case "LEGACY.TEXT": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.TEXT" && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const vRes = evaluateAst(args[0]!, ctx);
      if (vRes.status !== "OK") return vRes;
      const fRes = evaluateAst(args[1]!, ctx);
      if (fRes.status !== "OK") return fRes;
      const fmt = toExcelText(fRes.value);
      return { status: "OK", value: formatExcelTextValue(vRes.value, fmt) };
    }
    case "BINOM.DIST.RANGE":
    case "LEGACY.BINOM.DIST.RANGE": {
      if (args.length < 3 || args.length > 4) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.BINOM.DIST.RANGE" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const evals = args.map((a) => (a.kind === "empty_arg" ? { status: "OK" as const, value: null } : evaluateAst(a, ctx)));
      for (const r of evals) if (r.status !== "OK") return r;
      if (fn === "LEGACY.BINOM.DIST.RANGE" && evals.some((r) => typeof r.value === "boolean")) return { status: "ERROR", errorCode: "#VALUE!" };
      const rawN = toArithNum(evals[0]!.value);
      const p = toArithNum(evals[1]!.value);
      const rawS1 = toArithNum(evals[2]!.value);
      const rawS2 = args[3] && args[3].kind !== "empty_arg" ? toArithNum(evals[3]!.value) : rawS1;
      if ([rawN, p, rawS1, rawS2].some((v) => Number.isNaN(v))) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(rawN) || !Number.isFinite(p) || !Number.isFinite(rawS1) || !Number.isFinite(rawS2)) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      // RT28-10: Reject negative fractional values in (-1, 0) BEFORE Math.trunc!
      if (rawN < 0 || rawS1 < 0 || rawS2 < 0) return { status: "ERROR", errorCode: "#NUM!" };
      const n = Math.trunc(rawN);
      const s1 = Math.trunc(rawS1);
      const s2 = Math.trunc(rawS2);
      if (n < 0 || p < 0 || p > 1 || s1 < 0 || s2 < 0 || s1 > n || s2 > n || s2 < s1) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      if (n > 100_000) return { status: "UNSUPPORTED", reason: "BINOM.DIST.RANGE trials > 100,000 cap." };
      let sum = 0;
      const logN = gammaLnLanczos(n + 1);
      for (let k = s1; k <= s2; k++) {
        if (p === 0) sum += k === 0 ? 1 : 0;
        else if (p === 1) sum += k === n ? 1 : 0;
        else {
          // RT22-19: Use Math.log1p(-p) for full precision in tiny-p tails!
          const lp = logN - gammaLnLanczos(k + 1) - gammaLnLanczos(n - k + 1) + k * Math.log(p) + (n - k) * Math.log1p(-p);
          sum += Math.exp(lp);
        }
      }
      return { status: "OK", value: Math.min(1, Math.max(0, sum)) };
    }
    case "BESSELI":
    case "BESSELI_ADD":
    case "LEGACY.BESSELI":
    case "BESSELJ":
    case "BESSELJ_ADD":
    case "LEGACY.BESSELJ":
    case "BESSELK":
    case "BESSELK_ADD":
    case "LEGACY.BESSELK":
    case "BESSELY":
    case "BESSELY_ADD":
    case "LEGACY.BESSELY": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn.startsWith("LEGACY.") && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const xRes = evaluateAst(args[0]!, ctx);
      if (xRes.status !== "OK") return xRes;
      const nRes = evaluateAst(args[1]!, ctx);
      if (nRes.status !== "OK") return nRes;
      if (typeof xRes.value === "boolean" || typeof nRes.value === "boolean") {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const x = toArithNum(xRes.value);
      const rawN = toArithNum(nRes.value);
      if (Number.isNaN(x) || Number.isNaN(rawN)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(x) || !Number.isFinite(rawN) || rawN < 0) return { status: "ERROR", errorCode: "#NUM!" };
      const n = Math.trunc(rawN);
      if (n > 200) return { status: "ERROR", errorCode: "#NUM!" };
      let out: number;
      if (fn === "BESSELI" || fn === "BESSELI_ADD" || fn === "LEGACY.BESSELI") out = besselI(x, n);
      else if (fn === "BESSELJ" || fn === "BESSELJ_ADD" || fn === "LEGACY.BESSELJ") out = besselJ(x, n);
      else if (fn === "BESSELK" || fn === "BESSELK_ADD" || fn === "LEGACY.BESSELK") {
        if (x <= 0) return { status: "ERROR", errorCode: "#NUM!" };
        out = besselK(x, n);
      } else {
        if (x <= 0) return { status: "ERROR", errorCode: "#NUM!" };
        out = besselY(x, n);
      }
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "AMORLINC":
    case "AMORLINC_ADD":
    case "LEGACY.AMORLINC":
    case "AMORDEGRC":
    case "AMORDEGRC_ADD":
    case "LEGACY.AMORDEGRC": {
      if (args.length < 6 || args.length > 7) return { status: "ERROR", errorCode: "#VALUE!" };
      if (args.slice(0, 6).some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const evals = args.map((a) => (a.kind === "empty_arg" ? { status: "OK" as const, value: null } : evaluateAst(a, ctx)));
      for (const r of evals) {
        if (r.status !== "OK") return r;
        if (typeof r.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const cost = toArithNum(evals[0]!.value);
      const purchased = parseExcelDateArg(evals[1]!.value);
      const firstEnd = parseExcelDateArg(evals[2]!.value);
      const salvage = toArithNum(evals[3]!.value);
      const period = toArithNum(evals[4]!.value);
      const rate = toArithNum(evals[5]!.value);
      const basis = evals[6]?.value === null || evals[6]?.value === undefined ? 0 : Math.trunc(toArithNum(evals[6]!.value));
      if ([cost, purchased, firstEnd, salvage, period, rate, basis].some((v) => Number.isNaN(v))) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (
        cost <= 0 ||
        salvage < 0 ||
        salvage >= cost ||
        rate <= 0 ||
        period < 0 ||
        purchased > firstEnd ||
        basis < 0 ||
        basis > 4 ||
        basis === 2
      ) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const pInt = Math.trunc(period);
      const yf = computeExcelYearFrac(Math.trunc(purchased), Math.trunc(firstEnd), basis);
      if (yf === null) return { status: "ERROR", errorCode: "#NUM!" };
      if (fn === "AMORLINC" || fn === "AMORLINC_ADD" || fn === "LEGACY.AMORLINC") {
        const dep0 = cost * rate * yf;
        const annual = cost * rate;
        if (pInt === 0) return { status: "OK", value: Math.min(dep0, cost - salvage) };
        const remAfter0 = cost - salvage - dep0;
        if (remAfter0 <= 0) return { status: "OK", value: 0 };
        const fullBefore = (pInt - 1) * annual;
        const remNow = remAfter0 - fullBefore;
        if (remNow <= 0) return { status: "OK", value: 0 };
        return { status: "OK", value: Math.min(annual, remNow) };
      }
      // AMORDEGRC (French GAAP degressive coefficient per Excel / ODF spec!)
      const life = 1 / rate;
      if (life < 3) return { status: "ERROR", errorCode: "#NUM!" };
      const coeff = life < 5 ? 1.5 : life <= 6 ? 2.0 : 2.5;
      const degRate = rate * coeff;
      let rem = cost;
      const dep0 = Math.round(cost * degRate * yf);
      if (pInt === 0) return { status: "OK", value: Math.min(dep0, cost - salvage) };
      rem -= dep0;
      const nPeriods = Math.ceil(life);
      // RT22-13 & RT70-11: O(1) guard preventing CPU DoS loop on huge period (even with tiny rate = 1e-8)!
      if (pInt >= nPeriods) return { status: "OK", value: 0 };
      if (pInt > 10_000) return { status: "ERROR", errorCode: "#NUM!" };
      for (let k = 1; k <= pInt; k++) {
        if (rem <= salvage) return { status: "OK", value: 0 };
        let dep: number;
        const remPeriods = nPeriods - k;
        if (remPeriods <= 0) {
          return { status: "OK", value: 0 };
        } else if (remPeriods === 1 || remPeriods === 2) {
          dep = Math.round(rem * 0.5);
        } else {
          dep = Math.round(rem * degRate);
        }
        if (k === pInt) return { status: "OK", value: Math.max(0, Math.min(dep, rem - salvage)) };
        rem -= dep;
      }
      return { status: "OK", value: 0 };
    }
    case "ODDLPRICE":
    case "ODDLPRICE_ADD":
    case "LEGACY.ODDLPRICE":
    case "ODDLYIELD":
    case "ODDLYIELD_ADD":
    case "LEGACY.ODDLYIELD": {
      if (args.length < 7 || args.length > 8) return { status: "ERROR", errorCode: "#VALUE!" };
      if (args.slice(0, 7).some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const evals = args.map((a) => (a.kind === "empty_arg" ? { status: "OK" as const, value: null } : evaluateAst(a, ctx)));
      for (const r of evals) {
        if (r.status !== "OK") return r;
        // RT41-16: Excel ODDLPRICE/ODDLYIELD reject booleans with #VALUE! (consistent with ODDFPRICE/ODDFYIELD!)
        if (typeof r.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const setD = parseExcelDateArg(evals[0]!.value);
      const matD = parseExcelDateArg(evals[1]!.value);
      const lastIntD = parseExcelDateArg(evals[2]!.value);
      const rate = toArithNum(evals[3]!.value);
      const fifth = toArithNum(evals[4]!.value); // yld for ODDLPRICE, pr for ODDLYIELD
      const redemption = toArithNum(evals[5]!.value);
      const freq = Math.trunc(toArithNum(evals[6]!.value));
      const basis = evals[7]?.value === null || evals[7]?.value === undefined ? 0 : Math.trunc(toArithNum(evals[7]!.value));
      if ([setD, matD, lastIntD, rate, fifth, redemption, freq, basis].some((v) => Number.isNaN(v))) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const sInt = Math.trunc(setD);
      const mInt = Math.trunc(matD);
      const lInt = Math.trunc(lastIntD);
      if (
        lInt >= sInt ||
        sInt >= mInt ||
        rate < 0 ||
        redemption <= 0 ||
        (freq !== 1 && freq !== 2 && freq !== 4) ||
        basis < 0 ||
        basis > 4 ||
        ((fn === "ODDLPRICE" || fn === "ODDLPRICE_ADD" || fn === "LEGACY.ODDLPRICE") && fifth < 0) ||
        ((fn === "ODDLYIELD" || fn === "ODDLYIELD_ADD" || fn === "LEGACY.ODDLYIELD") && fifth <= 0)
      ) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      // Exact Excel/ODF ODDLPRICE & ODDLYIELD single odd last coupon period formula via YEARFRAC!
      const dcFrac = computeExcelYearFrac(lInt, mInt, basis);
      const aFrac = computeExcelYearFrac(lInt, sInt, basis);
      const dscFrac = computeExcelYearFrac(sInt, mInt, basis);
      if (dcFrac === null || aFrac === null || dscFrac === null || dscFrac <= 0) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      if (fn === "ODDLPRICE" || fn === "ODDLPRICE_ADD" || fn === "LEGACY.ODDLPRICE") {
        const yld = fifth;
        const out = (redemption + 100 * rate * dcFrac) / (1 + yld * dscFrac) - 100 * rate * aFrac;
        return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
      }
      const pr = fifth;
      const denom = pr + 100 * rate * aFrac;
      if (denom <= 0) return { status: "ERROR", errorCode: "#NUM!" };
      const out = ((redemption + 100 * rate * dcFrac - denom) / denom) / dscFrac;
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "CONVERT":
    case "CONVERT_ADD":
    case "LEGACY.CONVERT": {
      if (args.length !== 3) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.CONVERT" && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg" || args[2]!.kind === "empty_arg")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const nRes = evaluateAst(args[0]!, ctx);
      if (nRes.status !== "OK") return nRes;
      const fRes = evaluateAst(args[1]!, ctx);
      if (fRes.status !== "OK") return fRes;
      const tRes = evaluateAst(args[2]!, ctx);
      if (tRes.status !== "OK") return tRes;
      if (typeof nRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const num = toArithNum(nRes.value);
      if (Number.isNaN(num)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(num)) return { status: "ERROR", errorCode: "#NUM!" };
      const out = excelConvertUnit(num, toExcelText(fRes.value), toExcelText(tRes.value));
      if (out === null) return { status: "ERROR", errorCode: "#N/A" };
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    // --- v3.3.0: +25 Landmark Institutional Excel Functions (383 -> 408 Functions — SMASHED 400+!) ---
    // OFFSET, INDIRECT, MMULT, MINVERSE, TRANSPOSE, MUNIT, TREND, GROWTH, LINEST, LOGEST, FREQUENCY,
    // ODDFPRICE, ODDFYIELD, XMATCH, FILTER, UNIQUE, SORT, CELL, LENB, LEFTB, RIGHTB, MIDB, FINDB, SEARCHB, REPLACEB!
    case "OFFSET":
    case "LEGACY.OFFSET": {
      if (fn === "LEGACY.OFFSET" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const refRes = resolveOffsetRefNode(args, ctx, fn === "LEGACY.OFFSET");
      if (refRes.status !== "OK") return refRes;
      const targetRef = refRes.refNode!;
      if (targetRef.kind === "ref") {
        const cellRes = ctx.getCellValue(targetRef.ref.sheet ?? ctx.currentSheet, targetRef.ref.col, targetRef.ref.row);
        if (cellRes.status !== "OK") return cellRes;
        return { status: "OK", value: cellRes.value ?? null, refNode: targetRef };
      }
      const targetSheet = targetRef.start.sheet ?? ctx.currentSheet;
      const r1 = Math.min(targetRef.start.row, targetRef.end.row);
      const r2 = Math.max(targetRef.start.row, targetRef.end.row);
      const c1 = Math.min(targetRef.start.col, targetRef.end.col);
      const c2 = Math.max(targetRef.start.col, targetRef.end.col);
      if ((r2 - r1 + 1) * (c2 - c1 + 1) > MAX_RANGE_CELLS) {
        return { status: "UNSUPPORTED", reason: "OFFSET range exceeded safety cell cap." };
      }
      const mat: EvalScalar[][] = [];
      for (let r = r1; r <= r2; r++) {
        const rowVals: EvalScalar[] = [];
        for (let c = c1; c <= c2; c++) {
          const cr = ctx.getCellValue(targetSheet, c, r);
          if (cr.status !== "OK") return cr;
          rowVals.push(cr.value ?? null);
        }
        mat.push(rowVals);
      }
      return { status: "OK", value: mat[0]?.[0] ?? null, matrix: mat, refNode: targetRef };
    }
    case "INDIRECT":
    case "LEGACY.INDIRECT": {
      if (fn === "LEGACY.INDIRECT" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const refRes = resolveIndirectRefNode(args, ctx);
      if (refRes.status !== "OK") return refRes;
      const parsedRef = refRes.refNode!;
      if (parsedRef.kind === "ref") {
        const sh = parsedRef.ref.sheet ?? ctx.currentSheet;
        const cellRes = ctx.getCellValue(sh, parsedRef.ref.col, parsedRef.ref.row);
        if (cellRes.status !== "OK") return cellRes;
        return { status: "OK", value: cellRes.value ?? null, refNode: parsedRef };
      }
      const sh = parsedRef.start.sheet ?? ctx.currentSheet;
      const r1 = Math.min(parsedRef.start.row, parsedRef.end.row);
      const r2 = Math.max(parsedRef.start.row, parsedRef.end.row);
      const c1 = Math.min(parsedRef.start.col, parsedRef.end.col);
      const c2 = Math.max(parsedRef.start.col, parsedRef.end.col);
      if ((r2 - r1 + 1) * (c2 - c1 + 1) > MAX_RANGE_CELLS) {
        return { status: "UNSUPPORTED", reason: "INDIRECT range exceeded safety cell cap." };
      }
      const mat: EvalScalar[][] = [];
      for (let r = r1; r <= r2; r++) {
        const rowVals: EvalScalar[] = [];
        for (let c = c1; c <= c2; c++) {
          const cr = ctx.getCellValue(sh, c, r);
          if (cr.status !== "OK") return cr;
          rowVals.push(cr.value ?? null);
        }
        mat.push(rowVals);
      }
      return { status: "OK", value: mat[0]?.[0] ?? null, matrix: mat, refNode: parsedRef };
    }
    case "MMULT":
    case "LEGACY.MMULT": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.MMULT" && (args[0]!.kind === "empty_arg" || args[1]!.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const m1 = getRangeMatrix(args[0]!, ctx);
      if (m1.status !== "OK") return m1;
      const m2 = getRangeMatrix(args[1]!, ctx);
      if (m2.status !== "OK") return m2;
      const r1 = m1.matrix.length;
      const c1 = m1.matrix[0]?.length ?? 0;
      const r2 = m2.matrix.length;
      const c2 = m2.matrix[0]?.length ?? 0;
      if (r1 < 1 || c1 < 1 || r2 < 1 || c2 < 1 || c1 !== r2) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (r1 > 64 || c1 > 64 || c2 > 64) {
        return { status: "UNSUPPORTED", reason: `MMULT dimensions ${r1}x${c1} * ${r2}x${c2} exceed 64x64 evaluator cap.` };
      }
      const a: number[][] = [];
      for (let i = 0; i < r1; i++) {
        const row: number[] = [];
        for (let j = 0; j < c1; j++) {
          const v = m1.matrix[i]![j];
          if (typeof v !== "number" || !Number.isFinite(v)) return { status: "ERROR", errorCode: "#VALUE!" };
          row.push(v);
        }
        a.push(row);
      }
      const b: number[][] = [];
      for (let i = 0; i < r2; i++) {
        const row: number[] = [];
        for (let j = 0; j < c2; j++) {
          const v = m2.matrix[i]![j];
          if (typeof v !== "number" || !Number.isFinite(v)) return { status: "ERROR", errorCode: "#VALUE!" };
          row.push(v);
        }
        b.push(row);
      }
      const out: EvalScalar[][] = [];
      for (let i = 0; i < r1; i++) {
        const row: EvalScalar[] = [];
        for (let j = 0; j < c2; j++) {
          let sum = 0;
          for (let k = 0; k < c1; k++) sum += a[i]![k]! * b[k]![j]!;
          if (!Number.isFinite(sum)) return { status: "ERROR", errorCode: "#NUM!" };
          row.push(Object.is(sum, -0) ? 0 : sum);
        }
        out.push(row);
      }
      return { status: "OK", value: out[0]![0]!, matrix: out };
    }
    case "MINVERSE":
    case "LEGACY.MINVERSE": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.MINVERSE" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const gm = getRangeMatrix(args[0]!, ctx);
      if (gm.status !== "OK") return gm;
      const n = gm.matrix.length;
      const cols = gm.matrix[0]?.length ?? 0;
      if (n < 1 || n !== cols) return { status: "ERROR", errorCode: "#VALUE!" };
      if (n > 64) {
        return { status: "UNSUPPORTED", reason: `MINVERSE matrix size ${n}x${n} exceeds 64x64 evaluator cap.` };
      }
      const aug: number[][] = [];
      for (let i = 0; i < n; i++) {
        const row = new Array<number>(2 * n).fill(0);
        let rowNorm = 0;
        for (let j = 0; j < n; j++) {
          const v = gm.matrix[i]![j];
          if (typeof v !== "number" || !Number.isFinite(v)) return { status: "ERROR", errorCode: "#VALUE!" };
          row[j] = v;
          if (Math.abs(v) > rowNorm) rowNorm = Math.abs(v);
        }
        if (rowNorm === 0) return { status: "ERROR", errorCode: "#NUM!" };
        // RT82-10: Equilibrate each row by rowNorm so invertible mixed-scale matrices like diag(1, 1e-14) invert cleanly!
        for (let j = 0; j < n; j++) row[j] = row[j]! / rowNorm;
        row[n + i] = 1 / rowNorm;
        aug.push(row);
      }
      // Gauss-Jordan elimination with partial pivoting + equilibrated singularity guard!
      const pivEps = 1e-13;
      for (let col = 0; col < n; col++) {
        let pivotRow = col;
        let maxAbs = Math.abs(aug[col]![col]!);
        for (let r = col + 1; r < n; r++) {
          const v = Math.abs(aug[r]![col]!);
          if (v > maxAbs) {
            maxAbs = v;
            pivotRow = r;
          }
        }
        if (maxAbs <= pivEps || !Number.isFinite(maxAbs)) return { status: "ERROR", errorCode: "#NUM!" };
        if (pivotRow !== col) {
          const tmp = aug[col]!;
          aug[col] = aug[pivotRow]!;
          aug[pivotRow] = tmp;
        }
        const piv = aug[col]![col]!;
        for (let j = 0; j < 2 * n; j++) aug[col]![j] = aug[col]![j]! / piv;
        for (let r = 0; r < n; r++) {
          if (r === col) continue;
          const factor = aug[r]![col]!;
          if (factor === 0) continue;
          for (let j = 0; j < 2 * n; j++) {
            aug[r]![j] = aug[r]![j]! - factor * aug[col]![j]!;
          }
        }
      }
      const inv: EvalScalar[][] = [];
      for (let i = 0; i < n; i++) {
        const row: EvalScalar[] = [];
        for (let j = 0; j < n; j++) {
          const v = aug[i]![n + j]!;
          if (!Number.isFinite(v)) return { status: "ERROR", errorCode: "#NUM!" };
          row.push(Object.is(v, -0) ? 0 : v);
        }
        inv.push(row);
      }
      return { status: "OK", value: inv[0]![0]!, matrix: inv };
    }
    case "TRANSPOSE":
    case "LEGACY.TRANSPOSE": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.TRANSPOSE" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const gm = getRangeMatrix(args[0]!, ctx, { allowErrors: true });
      if (gm.status !== "OK") return gm;
      const rows = gm.matrix.length;
      const cols = gm.matrix[0]?.length ?? 0;
      if (rows < 1 || cols < 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const out: EvalScalar[][] = [];
      const outErrs: Record<string, string> = {};
      for (let c = 0; c < cols; c++) {
        const row: EvalScalar[] = [];
        for (let r = 0; r < rows; r++) {
          const e = gm.matrixErrors?.[`${r},${c}`];
          if (e) outErrs[`${c},${r}`] = e;
          row.push(gm.matrix[r]![c] ?? null);
        }
        out.push(row);
      }
      return {
        status: "OK",
        value: out[0]![0]!,
        matrix: out,
        matrixErrors: Object.keys(outErrs).length ? outErrs : undefined,
      };
    }
    case "MUNIT":
    case "LEGACY.MUNIT": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.MUNIT" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const dRes = evaluateAst(args[0]!, ctx);
      if (dRes.status !== "OK") return dRes;
      if (typeof dRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const dRaw = toArithNum(dRes.value);
      if (Number.isNaN(dRaw) || !Number.isFinite(dRaw)) return { status: "ERROR", errorCode: "#VALUE!" };
      const n = Math.trunc(dRaw);
      if (n < 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (n > 64) return { status: "UNSUPPORTED", reason: `MUNIT(${n}) exceeds 64x64 evaluator cap.` };
      const out: EvalScalar[][] = [];
      for (let i = 0; i < n; i++) {
        const row: EvalScalar[] = new Array<EvalScalar>(n).fill(0);
        row[i] = 1;
        out.push(row);
      }
      return { status: "OK", value: 1, matrix: out };
    }
    case "LINEST":
    case "LEGACY.LINEST":
    case "LOGEST":
    case "LEGACY.LOGEST": {
      const isLogestFn = fn === "LOGEST" || fn === "LEGACY.LOGEST";
      if (args.length < 1 || args.length > 4) return { status: "ERROR", errorCode: "#VALUE!" };
      if ((fn === "LEGACY.LINEST" || fn === "LEGACY.LOGEST") && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const yMat = getRangeMatrix(args[0]!, ctx);
      if (yMat.status !== "OK") return yMat;
      const ys: number[] = [];
      for (const row of yMat.matrix) {
        for (const v of row) {
          if (typeof v !== "number" || !Number.isFinite(v)) return { status: "ERROR", errorCode: "#VALUE!" };
          if (isLogestFn && v <= 0) return { status: "ERROR", errorCode: "#NUM!" };
          ys.push(isLogestFn ? Math.log(v) : v);
        }
      }
      const yRows = yMat.matrix.length;
      const yCols = yMat.matrix[0]?.length ?? 0;
      if (ys.length < 1) return { status: "ERROR", errorCode: "#VALUE!" };
      let xs: number[];
      if (args[1] && args[1].kind !== "empty_arg") {
        const xMat = getRangeMatrix(args[1]!, ctx);
        if (xMat.status !== "OK") return xMat;
        const xRows = xMat.matrix.length;
        const xCols = xMat.matrix[0]?.length ?? 0;
        // RT23-08: Detect multiple regression (multi-column/multi-row known_x) honestly as UNSUPPORTED & reject mismatched 2D shapes with #REF!
        if (xRows !== yRows || xCols !== yCols) {
          if ((yCols === 1 && xRows === yRows && xCols > 1) || (yRows === 1 && xCols === yCols && xRows > 1)) {
            return { status: "UNSUPPORTED", reason: `${fn} multiple regression (${xRows}x${xCols} known_x) is not modeled.` };
          }
          return { status: "ERROR", errorCode: "#REF!" };
        }
        xs = [];
        for (const row of xMat.matrix) {
          for (const v of row) {
            if (typeof v !== "number" || !Number.isFinite(v)) return { status: "ERROR", errorCode: "#VALUE!" };
            xs.push(v);
          }
        }
      } else {
        xs = ys.map((_, idx) => idx + 1);
      }
      let useConst = true;
      if (args[2] && args[2].kind !== "empty_arg") {
        const cRes = evaluateAst(args[2]!, ctx);
        if (cRes.status !== "OK") return cRes;
        if (typeof cRes.value === "boolean") useConst = cRes.value;
        else {
          const cn = toArithNum(cRes.value);
          if (Number.isNaN(cn)) return { status: "ERROR", errorCode: "#VALUE!" };
          useConst = cn !== 0;
        }
      }
      let wantStats = false;
      if (args[3] && args[3].kind !== "empty_arg") {
        const sRes = evaluateAst(args[3]!, ctx);
        if (sRes.status !== "OK") return sRes;
        if (typeof sRes.value === "boolean") wantStats = sRes.value;
        else {
          const sn = toArithNum(sRes.value);
          if (Number.isNaN(sn)) return { status: "ERROR", errorCode: "#VALUE!" };
          wantStats = sn !== 0;
        }
      }
      const reg = computeSimpleOlsRegression(xs, ys, useConst);
      if (!reg) return { status: "ERROR", errorCode: "#DIV/0!" };
      const outSlope = isLogestFn ? Math.exp(reg.slope) : reg.slope;
      const outIntercept = isLogestFn ? (useConst ? Math.exp(reg.intercept) : 1) : reg.intercept;
      if (!Number.isFinite(outSlope) || !Number.isFinite(outIntercept)) return { status: "ERROR", errorCode: "#NUM!" };
      const row1: EvalScalar[] = [outSlope, outIntercept];
      if (!wantStats) {
        return { status: "OK", value: outSlope, matrix: [row1] };
      }
      // RT23-09: Structured error cells (matrixErrors) so INDEX/ISNA/IFERROR observe real #N/A and #NUM! errors!
      const matrixErrors: Record<string, string> = {};
      if (!useConst) matrixErrors["1,1"] = "#N/A";
      if (reg.df === 0) {
        matrixErrors["1,0"] = "#N/A";
        matrixErrors["1,1"] = "#N/A";
        matrixErrors["2,1"] = "#N/A";
        matrixErrors["3,0"] = "#NUM!";
      } else if (reg.ssResid === 0) {
        matrixErrors["3,0"] = "#NUM!";
      }
      const grid: EvalScalar[][] = [
        row1,
        [reg.seSlope, useConst ? reg.seIntercept : null],
        [reg.r2, reg.seY],
        [reg.fStat, reg.df],
        [reg.ssReg, reg.ssResid],
      ];
      return { status: "OK", value: outSlope, matrix: grid, matrixErrors };
    }
    case "TREND":
    case "LEGACY.TREND":
    case "GROWTH":
    case "LEGACY.GROWTH": {
      const isGrowthFn = fn === "GROWTH" || fn === "LEGACY.GROWTH";
      if (args.length < 1 || args.length > 4) return { status: "ERROR", errorCode: "#VALUE!" };
      if ((fn === "LEGACY.TREND" || fn === "LEGACY.GROWTH") && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const yMat = getRangeMatrix(args[0]!, ctx);
      if (yMat.status !== "OK") return yMat;
      const yRows = yMat.matrix.length;
      const yCols = yMat.matrix[0]?.length ?? 0;
      const ys: number[] = [];
      for (const row of yMat.matrix) {
        for (const v of row) {
          if (typeof v !== "number" || !Number.isFinite(v)) return { status: "ERROR", errorCode: "#VALUE!" };
          if (isGrowthFn && v <= 0) return { status: "ERROR", errorCode: "#NUM!" };
          ys.push(isGrowthFn ? Math.log(v) : v);
        }
      }
      if (ys.length < 1) return { status: "ERROR", errorCode: "#VALUE!" };
      let xMatRaw: number[][];
      const xs: number[] = [];
      if (args[1] && args[1].kind !== "empty_arg") {
        const xm = getRangeMatrix(args[1]!, ctx);
        if (xm.status !== "OK") return xm;
        const xRows = xm.matrix.length;
        const xCols = xm.matrix[0]?.length ?? 0;
        if (xRows !== yRows || xCols !== yCols) {
          if ((yCols === 1 && xRows === yRows && xCols > 1) || (yRows === 1 && xCols === yCols && xRows > 1)) {
            return { status: "UNSUPPORTED", reason: `${fn} multiple regression (${xRows}x${xCols} known_x) is not modeled.` };
          }
          return { status: "ERROR", errorCode: "#REF!" };
        }
        xMatRaw = [];
        for (const row of xm.matrix) {
          const rNum: number[] = [];
          for (const v of row) {
            if (typeof v !== "number" || !Number.isFinite(v)) return { status: "ERROR", errorCode: "#VALUE!" };
            rNum.push(v);
            xs.push(v);
          }
          xMatRaw.push(rNum);
        }
      } else {
        let idx = 1;
        xMatRaw = yMat.matrix.map((row) => row.map(() => idx++));
        for (const r of xMatRaw) for (const v of r) xs.push(v);
      }
      let newXMat: number[][];
      if (args[2] && args[2].kind !== "empty_arg") {
        const nxm = getRangeMatrix(args[2]!, ctx);
        if (nxm.status !== "OK") return nxm;
        newXMat = [];
        for (const row of nxm.matrix) {
          const rNum: number[] = [];
          for (const v of row) {
            if (typeof v !== "number" || !Number.isFinite(v)) return { status: "ERROR", errorCode: "#VALUE!" };
            rNum.push(v);
          }
          newXMat.push(rNum);
        }
      } else {
        newXMat = xMatRaw;
      }
      let useConst = true;
      if (args[3] && args[3].kind !== "empty_arg") {
        const cRes = evaluateAst(args[3]!, ctx);
        if (cRes.status !== "OK") return cRes;
        if (typeof cRes.value === "boolean") useConst = cRes.value;
        else {
          const cn = toArithNum(cRes.value);
          if (Number.isNaN(cn)) return { status: "ERROR", errorCode: "#VALUE!" };
          useConst = cn !== 0;
        }
      }
      const reg = computeSimpleOlsRegression(xs, ys, useConst);
      if (!reg) return { status: "ERROR", errorCode: "#DIV/0!" };
      const out: EvalScalar[][] = [];
      for (const row of newXMat) {
        const rOut: EvalScalar[] = [];
        for (const x of row) {
          const lin = reg.slope * x + reg.intercept;
          const pred = isGrowthFn ? Math.exp(lin) : lin;
          if (!Number.isFinite(pred)) return { status: "ERROR", errorCode: "#NUM!" };
          rOut.push(pred);
        }
        out.push(rOut);
      }
      return { status: "OK", value: out[0]![0]!, matrix: out };
    }
    case "FREQUENCY":
    case "LEGACY.FREQUENCY": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.FREQUENCY" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const dataCells = collectRangeCells(args[0]!, ctx);
      if (dataCells.status !== "OK") return dataCells;
      const binCells = collectRangeCells(args[1]!, ctx);
      if (binCells.status !== "OK") return binCells;
      const dataNums = dataCells.values.filter((v): v is number => typeof v === "number" && Number.isFinite(v));
      const bins = binCells.values.filter((v): v is number => typeof v === "number" && Number.isFinite(v));
      // Sort bin thresholds with their original indices so unsorted bins still match Excel's exact semantics!
      const indexedBins = bins.map((val, idx) => ({ val, idx })).sort((a, b) => a.val - b.val || a.idx - b.idx);
      const counts = new Array<number>(bins.length + 1).fill(0);
      for (const x of dataNums) {
        let placed = false;
        for (let b = 0; b < indexedBins.length; b++) {
          if (x <= indexedBins[b]!.val) {
            counts[indexedBins[b]!.idx]!++;
            placed = true;
            break;
          }
        }
        if (!placed) counts[bins.length]!++;
      }
      const mat: EvalScalar[][] = counts.map((c) => [c]);
      return { status: "OK", value: counts[0] ?? 0, matrix: mat };
    }
    case "ODDFPRICE":
    case "ODDFPRICE_ADD":
    case "LEGACY.ODDFPRICE":
    case "ODDFYIELD":
    case "ODDFYIELD_ADD":
    case "LEGACY.ODDFYIELD": {
      if (args.length < 8 || args.length > 9) return { status: "ERROR", errorCode: "#VALUE!" };
      if (args.slice(0, 8).some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const evals = args.map((a) => (a.kind === "empty_arg" ? { status: "OK" as const, value: null } : evaluateAst(a, ctx)));
      for (const r of evals) {
        if (r.status !== "OK") return r;
        // RT23-22: Excel ODDFPRICE/ODDFYIELD reject booleans with #VALUE!
        if (typeof r.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const setD = parseExcelDateArg(evals[0]!.value);
      const matD = parseExcelDateArg(evals[1]!.value);
      const issueD = parseExcelDateArg(evals[2]!.value);
      const firstCoupD = parseExcelDateArg(evals[3]!.value);
      const rate = toArithNum(evals[4]!.value);
      const sixth = toArithNum(evals[5]!.value); // yld for ODDFPRICE, pr for ODDFYIELD
      const redemption = toArithNum(evals[6]!.value);
      const freq = Math.trunc(toArithNum(evals[7]!.value));
      const basis = evals[8]?.value === null || evals[8]?.value === undefined ? 0 : Math.trunc(toArithNum(evals[8]!.value));
      if ([setD, matD, issueD, firstCoupD, rate, sixth, redemption, freq, basis].some((v) => Number.isNaN(v))) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const sInt = Math.trunc(setD);
      const mInt = Math.trunc(matD);
      const iInt = Math.trunc(issueD);
      const fcInt = Math.trunc(firstCoupD);
      if (
        iInt > sInt ||
        sInt >= fcInt ||
        fcInt >= mInt ||
        rate < 0 ||
        redemption <= 0 ||
        (freq !== 1 && freq !== 2 && freq !== 4) ||
        basis < 0 ||
        basis > 4 ||
        ((fn === "ODDFPRICE" || fn === "ODDFPRICE_ADD" || fn === "LEGACY.ODDFPRICE") && sixth < 0) ||
        ((fn === "ODDFYIELD" || fn === "ODDFYIELD_ADD" || fn === "LEGACY.ODDFYIELD") && sixth <= 0)
      ) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      if (fn === "ODDFPRICE" || fn === "ODDFPRICE_ADD" || fn === "LEGACY.ODDFPRICE") {
        const out = computeOddFirstBondPrice(sInt, mInt, iInt, fcInt, rate, sixth, redemption, freq, basis);
        return out !== null && Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
      }
      const outY = computeOddFirstBondYield(sInt, mInt, iInt, fcInt, rate, sixth, redemption, freq, basis);
      return outY !== null && Number.isFinite(outY) ? { status: "OK", value: outY } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "XMATCH":
    case "LEGACY.XMATCH": {
      if (args.length < 2 || args.length > 4) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.XMATCH" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const lookup = evaluateAst(args[0]!, ctx);
      if (lookup.status !== "OK") return lookup;
      const arrMat = getRangeMatrix(args[1]!, ctx, { allowErrors: true });
      if (arrMat.status !== "OK") return { status: arrMat.status, errorCode: arrMat.errorCode, reason: arrMat.reason };
      const aRows = arrMat.matrix.length;
      const aCols = arrMat.matrix[0]?.length ?? 0;
      if (aRows > 1 && aCols > 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const vec: EvalScalar[] = [];
      const errIdx = new Set<number>();
      if (aRows === 1) {
        for (let c = 0; c < aCols; c++) {
          if (arrMat.matrixErrors?.[`0,${c}`]) errIdx.add(c);
          vec.push(arrMat.matrix[0]![c] ?? null);
        }
      } else {
        for (let r = 0; r < aRows; r++) {
          if (arrMat.matrixErrors?.[`${r},0`]) errIdx.add(r);
          vec.push(arrMat.matrix[r]![0] ?? null);
        }
      }
      let matchMode = 0;
      if (args[2] && args[2].kind !== "empty_arg") {
        const mm = evaluateAst(args[2]!, ctx);
        if (mm.status !== "OK") return mm;
        if (fn === "LEGACY.XMATCH" && typeof mm.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        const mn = toArithNum(mm.value);
        if (Number.isNaN(mn)) return { status: "ERROR", errorCode: "#VALUE!" };
        matchMode = Math.trunc(mn);
      }
      let searchMode = 1;
      if (args[3] && args[3].kind !== "empty_arg") {
        const sm = evaluateAst(args[3]!, ctx);
        if (sm.status !== "OK") return sm;
        if (fn === "LEGACY.XMATCH" && typeof sm.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        const sn = toArithNum(sm.value);
        if (Number.isNaN(sn)) return { status: "ERROR", errorCode: "#VALUE!" };
        searchMode = Math.trunc(sn);
      }
      if (![0, -1, 1, 2].includes(matchMode) || ![1, -1, 2, -2].includes(searchMode)) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      // RT23-13: Wildcard matchMode=2 is invalid with binary searchMode=2/-2 in Excel!
      if (matchMode === 2 && (searchMode === 2 || searchMode === -2)) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      // Mask error cells with a unique unmatchable sentinel if lookup is not null, so non-matching error cells never match or abort
      const maskedVec: EvalScalar[] = errIdx.size === 0 ? vec : vec.map((v, i) => (errIdx.has(i) ? (null as EvalScalar) : v));
      // If lookup is null and errIdx contains a cell, skip error indices in linear scan respecting descending searchMode (-1 or -2)
      if (errIdx.size > 0 && (lookup.value ?? null) === null && (matchMode === 0 || matchMode === 2)) {
        const order = searchMode === -1 || searchMode === -2 ? [...Array(vec.length).keys()].reverse() : [...Array(vec.length).keys()];
        for (const i of order) {
          if (!errIdx.has(i) && (vec[i] ?? null) === null) return { status: "OK", value: i + 1 };
        }
        return { status: "ERROR", errorCode: "#N/A" };
      }
      const idx = executeXMatchSearch(lookup.value ?? null, maskedVec, matchMode, searchMode);
      return idx >= 0 && !errIdx.has(idx) ? { status: "OK", value: idx + 1 } : { status: "ERROR", errorCode: "#N/A" };
    }
    case "FILTER": {
      if (args.length < 2 || args.length > 3) return { status: "ERROR", errorCode: "#VALUE!" };
      const dataMat = getRangeMatrix(args[0]!, ctx);
      if (dataMat.status !== "OK") return dataMat;
      const incMat = evalElementwiseMatrix(args[1]!, ctx);
      if (incMat.status !== "OK") return incMat;
      const rows = dataMat.matrix.length;
      const cols = dataMat.matrix[0]?.length ?? 0;
      const incR = incMat.matrix.length;
      const incC = incMat.matrix[0]?.length ?? 0;
      const parseInc = (v: EvalScalar | undefined): boolean | null => {
        if (typeof v === "boolean") return v;
        if (typeof v === "number") return v !== 0;
        if (v === null || v === undefined) return false;
        return null; // RT23-11: Strings in FILTER include array -> #VALUE!
      };
      const out: EvalScalar[][] = [];
      if (incR === rows && incC === 1) {
        for (let r = 0; r < rows; r++) {
          const keep = parseInc(incMat.matrix[r]![0]);
          if (keep === null) return { status: "ERROR", errorCode: "#VALUE!" };
          if (keep) out.push([...dataMat.matrix[r]!]);
        }
      } else if (incR === 1 && incC === cols) {
        const keepCols: number[] = [];
        for (let c = 0; c < cols; c++) {
          const keep = parseInc(incMat.matrix[0]![c]);
          if (keep === null) return { status: "ERROR", errorCode: "#VALUE!" };
          if (keep) keepCols.push(c);
        }
        if (keepCols.length > 0) {
          for (let r = 0; r < rows; r++) out.push(keepCols.map((c) => dataMat.matrix[r]![c] ?? null));
        }
      } else {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (out.length === 0) {
        if (args[2] && args[2].kind !== "empty_arg") {
          const fallback = getRangeMatrix(args[2]!, ctx);
          if (fallback.status !== "OK") return fallback;
          return {
            status: "OK",
            value: fallback.matrix[0]?.[0] ?? null,
            matrix: fallback.matrix,
            matrixErrors: fallback.matrixErrors,
          };
        }
        return { status: "ERROR", errorCode: "#CALC!" };
      }
      return { status: "OK", value: out[0]![0]!, matrix: out };
    }
    case "UNIQUE": {
      if (args.length < 1 || args.length > 3) return { status: "ERROR", errorCode: "#VALUE!" };
      const gm = getRangeMatrix(args[0]!, ctx);
      if (gm.status !== "OK") return gm;
      let byCol = false;
      if (args[1] && args[1].kind !== "empty_arg") {
        const bc = evaluateAst(args[1]!, ctx);
        if (bc.status !== "OK") return bc;
        if (typeof bc.value === "boolean") byCol = bc.value;
        else {
          const bn = toArithNum(bc.value);
          if (Number.isNaN(bn)) return { status: "ERROR", errorCode: "#VALUE!" };
          byCol = bn !== 0;
        }
      }
      let exactlyOnce = false;
      if (args[2] && args[2].kind !== "empty_arg") {
        const eo = evaluateAst(args[2]!, ctx);
        if (eo.status !== "OK") return eo;
        if (typeof eo.value === "boolean") exactlyOnce = eo.value;
        else {
          const en = toArithNum(eo.value);
          if (Number.isNaN(en)) return { status: "ERROR", errorCode: "#VALUE!" };
          exactlyOnce = en !== 0;
        }
      }
      const keyOf = (vals: EvalScalar[]): string =>
        JSON.stringify(vals.map((v) => (typeof v === "string" ? `s:${v.toLowerCase()}` : v === null ? "n:" : `${typeof v}:${String(v)}`)));
      if (!byCol) {
        const counts = new Map<string, number>();
        const rows = gm.matrix;
        const keys = rows.map(keyOf);
        for (const k of keys) counts.set(k, (counts.get(k) ?? 0) + 1);
        const seen = new Set<string>();
        const out: EvalScalar[][] = [];
        for (let i = 0; i < rows.length; i++) {
          const k = keys[i]!;
          if (exactlyOnce) {
            if (counts.get(k) === 1) out.push([...rows[i]!]);
          } else if (!seen.has(k)) {
            seen.add(k);
            out.push([...rows[i]!]);
          }
        }
        if (out.length === 0) return { status: "ERROR", errorCode: "#CALC!" };
        return { status: "OK", value: out[0]![0]!, matrix: out };
      }
      const nRows = gm.matrix.length;
      const nCols = gm.matrix[0]?.length ?? 0;
      const cols: EvalScalar[][] = [];
      for (let c = 0; c < nCols; c++) {
        const col: EvalScalar[] = [];
        for (let r = 0; r < nRows; r++) col.push(gm.matrix[r]![c] ?? null);
        cols.push(col);
      }
      const counts = new Map<string, number>();
      const keys = cols.map(keyOf);
      for (const k of keys) counts.set(k, (counts.get(k) ?? 0) + 1);
      const seen = new Set<string>();
      const keptCols: EvalScalar[][] = [];
      for (let c = 0; c < cols.length; c++) {
        const k = keys[c]!;
        if (exactlyOnce) {
          if (counts.get(k) === 1) keptCols.push(cols[c]!);
        } else if (!seen.has(k)) {
          seen.add(k);
          keptCols.push(cols[c]!);
        }
      }
      if (keptCols.length === 0) return { status: "ERROR", errorCode: "#CALC!" };
      const out: EvalScalar[][] = [];
      for (let r = 0; r < nRows; r++) out.push(keptCols.map((col) => col[r] ?? null));
      return { status: "OK", value: out[0]![0]!, matrix: out };
    }
    case "SORT": {
      if (args.length < 1 || args.length > 4) return { status: "ERROR", errorCode: "#VALUE!" };
      const gm = getRangeMatrix(args[0]!, ctx);
      if (gm.status !== "OK") return gm;
      let sortIndex = 1;
      if (args[1] && args[1].kind !== "empty_arg") {
        const si = evaluateAst(args[1]!, ctx);
        if (si.status !== "OK") return si;
        const sn = toArithNum(si.value);
        if (Number.isNaN(sn)) return { status: "ERROR", errorCode: "#VALUE!" };
        sortIndex = Math.trunc(sn);
      }
      let sortOrder = 1;
      if (args[2] && args[2].kind !== "empty_arg") {
        const so = evaluateAst(args[2]!, ctx);
        if (so.status !== "OK") return so;
        const on = toArithNum(so.value);
        if (Number.isNaN(on)) return { status: "ERROR", errorCode: "#VALUE!" };
        sortOrder = Math.trunc(on);
      }
      let byCol = false;
      if (args[3] && args[3].kind !== "empty_arg") {
        const bc = evaluateAst(args[3]!, ctx);
        if (bc.status !== "OK") return bc;
        if (typeof bc.value === "boolean") byCol = bc.value;
        else {
          const bn = toArithNum(bc.value);
          if (Number.isNaN(bn)) return { status: "ERROR", errorCode: "#VALUE!" };
          byCol = bn !== 0;
        }
      }
      if (sortOrder !== 1 && sortOrder !== -1) return { status: "ERROR", errorCode: "#VALUE!" };
      const nRows = gm.matrix.length;
      const nCols = gm.matrix[0]?.length ?? 0;
      if (!byCol) {
        if (sortIndex < 1 || sortIndex > nCols) return { status: "ERROR", errorCode: "#VALUE!" };
        const out = gm.matrix.map((r) => [...r]).sort((a, b) => {
          const va = a[sortIndex - 1] ?? null;
          const vb = b[sortIndex - 1] ?? null;
          if (va === null && vb === null) return 0;
          if (va === null) return 1; // Blanks always sort last in Excel SORT!
          if (vb === null) return -1;
          return sortOrder * excelCompareScalars(va, vb);
        });
        return { status: "OK", value: out[0]![0]!, matrix: out };
      }
      if (sortIndex < 1 || sortIndex > nRows) return { status: "ERROR", errorCode: "#VALUE!" };
      const colIdxs = Array.from({ length: nCols }, (_, i) => i).sort((ca, cb) => {
        const va = gm.matrix[sortIndex - 1]![ca] ?? null;
        const vb = gm.matrix[sortIndex - 1]![cb] ?? null;
        if (va === null && vb === null) return 0;
        if (va === null) return 1;
        if (vb === null) return -1;
        return sortOrder * excelCompareScalars(va, vb);
      });
      const out: EvalScalar[][] = [];
      for (let r = 0; r < nRows; r++) out.push(colIdxs.map((c) => gm.matrix[r]![c] ?? null));
      return { status: "OK", value: out[0]![0]!, matrix: out };
    }
    case "CELL":
    case "LEGACY.CELL": {
      if (args.length < 1 || args.length > 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.CELL" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const tRes = evaluateAst(args[0]!, ctx);
      if (tRes.status !== "OK") return tRes;
      const infoType = toExcelText(tRes.value).trim().toLowerCase();
      let targetSheet = ctx.currentSheet;
      let targetCol = ctx.currentCol ?? 1;
      let targetRow = ctx.currentRow ?? 1;
      if (args[1] && args[1].kind !== "empty_arg") {
        const refNode = resolveAstToRefNode(args[1]!, ctx);
        if (!refNode) {
          // RT85-19: Propagate #REF! from invalid OFFSET/INDIRECT reference expressions instead of masking as #VALUE!
          const ev = evaluateAst(args[1]!, ctx);
          if (ev.status !== "OK") return ev;
          return { status: "ERROR", errorCode: "#VALUE!" };
        }
        if ((refNode.kind === "ref" && refNode.ref.sheetEnd) || (refNode.kind === "range" && (refNode.start.sheetEnd || refNode.end.sheetEnd))) {
          return { status: "UNSUPPORTED", reason: "3D sheet range reference is not modeled." };
        }
        targetSheet = (refNode.kind === "ref" ? refNode.ref.sheet : refNode.start.sheet) ?? ctx.currentSheet;
        targetCol = refNode.kind === "ref" ? refNode.ref.col : Math.min(refNode.start.col, refNode.end.col);
        targetRow = refNode.kind === "ref" ? refNode.ref.row : Math.min(refNode.start.row, refNode.end.row);
      }
      if (infoType === "col") return { status: "OK", value: targetCol };
      if (infoType === "row") return { status: "OK", value: targetRow };
      if (infoType === "address") {
        const addr = `$${indexToColLetter(targetCol)}$${targetRow}`;
        if (targetSheet !== ctx.currentSheet) {
          const needsQ = !/^[A-Za-z_][A-Za-z0-9_]*$/.test(targetSheet);
          const shPrefix = needsQ ? `'${targetSheet.replace(/'/g, "''")}'!` : `${targetSheet}!`;
          return { status: "OK", value: `${shPrefix}${addr}` };
        }
        return { status: "OK", value: addr };
      }
      if (infoType === "contents") {
        const cv = ctx.getCellValue(targetSheet, targetCol, targetRow);
        if (cv.status !== "OK") return cv;
        return { status: "OK", value: cv.value === null || cv.value === undefined ? 0 : cv.value };
      }
      if (infoType === "type") {
        const cv = ctx.getCellValue(targetSheet, targetCol, targetRow);
        if (cv.status === "UNSUPPORTED") return cv;
        // RT85-19: Excel & Calc CELL("type", errCell) returns "v" for error cells!
        if (cv.status === "ERROR") return { status: "OK", value: "v" };
        if (cv.value === null || cv.value === undefined) return { status: "OK", value: "b" };
        if (typeof cv.value === "string") return { status: "OK", value: "l" };
        return { status: "OK", value: "v" };
      }
      if (infoType === "sheet") {
        const idx = ctx.getSheetIndex?.(targetSheet);
        return idx !== undefined ? { status: "OK", value: idx } : { status: "ERROR", errorCode: "#N/A" };
      }
      // RT23-10: Valid Excel CELL info_types not modeled offline return honest UNSUPPORTED (never false RED #VALUE!)
      if (["filename", "format", "width", "color", "coord", "parentheses", "prefix", "protect"].includes(infoType)) {
        return { status: "UNSUPPORTED", reason: `CELL("${infoType}") is not modeled in zero-upload evaluator.` };
      }
      return { status: "ERROR", errorCode: "#VALUE!" };
    }
    case "LENB":
    case "LEGACY.LENB": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.LENB" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const r = evaluateAst(args[0]!, ctx);
      if (r.status !== "OK") return r;
      return { status: "OK", value: new TextEncoder().encode(toExcelText(r.value)).length };
    }
    case "LEFTB":
    case "LEGACY.LEFTB":
    case "RIGHTB":
    case "LEGACY.RIGHTB": {
      if (args.length < 1 || args.length > 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if ((fn === "LEGACY.LEFTB" || fn === "LEGACY.RIGHTB") && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const sRes = evaluateAst(args[0]!, ctx);
      if (sRes.status !== "OK") return sRes;
      let nBytes = 1;
      if (args[1]) {
        if (args[1].kind === "empty_arg") {
          nBytes = 0;
        } else {
          const nRes = evaluateAst(args[1]!, ctx);
          if (nRes.status !== "OK") return nRes;
          if ((fn === "LEGACY.LEFTB" || fn === "LEGACY.RIGHTB") && typeof nRes.value === "boolean") {
            return { status: "ERROR", errorCode: "#VALUE!" };
          }
          const nn = toArithNum(nRes.value);
          if (Number.isNaN(nn)) return { status: "ERROR", errorCode: "#VALUE!" };
          nBytes = Math.trunc(nn);
        }
      }
      if (nBytes < 0) return { status: "ERROR", errorCode: "#VALUE!" };
      const txt = toExcelText(sRes.value);
      const isLeftB = fn === "LEFTB" || fn === "LEGACY.LEFTB";
      return { status: "OK", value: isLeftB ? sliceUtf8BytesLeft(txt, nBytes) : sliceUtf8BytesRight(txt, nBytes) };
    }
    case "MIDB":
    case "LEGACY.MIDB": {
      if (args.length !== 3) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.MIDB" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const sRes = evaluateAst(args[0]!, ctx);
      if (sRes.status !== "OK") return sRes;
      const stRes = evaluateAst(args[1]!, ctx);
      if (stRes.status !== "OK") return stRes;
      const nbRes = evaluateAst(args[2]!, ctx);
      if (nbRes.status !== "OK") return nbRes;
      if (fn === "LEGACY.MIDB" && (typeof stRes.value === "boolean" || typeof nbRes.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const startB = Math.trunc(toArithNum(stRes.value));
      const countB = Math.trunc(toArithNum(nbRes.value));
      if (Number.isNaN(startB) || Number.isNaN(countB) || startB < 1 || countB < 0) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      return { status: "OK", value: sliceUtf8BytesMid(toExcelText(sRes.value), startB, countB) };
    }
    case "FINDB":
    case "LEGACY.FINDB":
    case "SEARCHB":
    case "LEGACY.SEARCHB": {
      if (args.length < 2 || args.length > 3) return { status: "ERROR", errorCode: "#VALUE!" };
      if ((fn === "LEGACY.FINDB" || fn === "LEGACY.SEARCHB") && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const fRes = evaluateAst(args[0]!, ctx);
      if (fRes.status !== "OK") return fRes;
      const wRes = evaluateAst(args[1]!, ctx);
      if (wRes.status !== "OK") return wRes;
      let startByte = 1;
      if (args[2] && args[2].kind !== "empty_arg") {
        const stRes = evaluateAst(args[2]!, ctx);
        if (stRes.status !== "OK") return stRes;
        if ((fn === "LEGACY.FINDB" || fn === "LEGACY.SEARCHB") && typeof stRes.value === "boolean") {
          return { status: "ERROR", errorCode: "#VALUE!" };
        }
        const sn = toArithNum(stRes.value);
        if (Number.isNaN(sn)) return { status: "ERROR", errorCode: "#VALUE!" };
        startByte = Math.trunc(sn);
      }
      const needle = toExcelText(fRes.value);
      const hay = toExcelText(wRes.value);
      const totalBytes = new TextEncoder().encode(hay).length;
      if (startByte < 1 || startByte > totalBytes + 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const pos = findUtf8BytePos(needle, hay, startByte, fn === "SEARCHB" || fn === "LEGACY.SEARCHB");
      return pos > 0 ? { status: "OK", value: pos } : { status: "ERROR", errorCode: "#VALUE!" };
    }
    case "REPLACEB":
    case "LEGACY.REPLACEB": {
      if (args.length !== 4) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.REPLACEB" && args.some((a) => a.kind === "empty_arg")) return { status: "ERROR", errorCode: "#VALUE!" };
      const oRes = evaluateAst(args[0]!, ctx);
      if (oRes.status !== "OK") return oRes;
      const stRes = evaluateAst(args[1]!, ctx);
      if (stRes.status !== "OK") return stRes;
      const nbRes = evaluateAst(args[2]!, ctx);
      if (nbRes.status !== "OK") return nbRes;
      const nRes = evaluateAst(args[3]!, ctx);
      if (nRes.status !== "OK") return nRes;
      if (fn === "LEGACY.REPLACEB" && (typeof stRes.value === "boolean" || typeof nbRes.value === "boolean")) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const startB = Math.trunc(toArithNum(stRes.value));
      const countB = Math.trunc(toArithNum(nbRes.value));
      if (Number.isNaN(startB) || Number.isNaN(countB) || startB < 1 || countB < 0) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const oldTxt = toExcelText(oRes.value);
      const newTxt = toExcelText(nRes.value);
      return { status: "OK", value: replaceUtf8Bytes(oldTxt, startB, countB, newTxt) };
    }
    // --- v3.4.0: +25 Excel 365 Dynamic-Array, LET, Text, Statistical & Info Functions (408 -> 433!) ---
    // LET, TEXTBEFORE, TEXTAFTER, TEXTSPLIT, VALUETOTEXT, ARRAYTOTEXT, SEQUENCE, VSTACK, HSTACK,
    // TAKE, DROP, TOCOL, TOROW, CHOOSEROWS, CHOOSECOLS, WRAPROWS, WRAPCOLS, EXPAND, SORTBY,
    // PERCENTOF, ENCODEURL, MODE.MULT, INFO, TODAY, NOW!
    case "LET": {
      if (args.length < 3 || args.length % 2 === 0) return { status: "ERROR", errorCode: "#VALUE!" };
      if ((ctx._refDepth ?? 0) >= 16) return { status: "ERROR", errorCode: "#REF!", reason: "LET nesting depth exceeded." };
      const bindings = new Map<string, EvalResult>(ctx._letBindings ?? []);
      const declaredInThisLet = new Set<string>();
      const letCtx: EvalContext = { ...ctx, _letBindings: bindings, _refDepth: (ctx._refDepth ?? 0) + 1 };
      for (let i = 0; i < args.length - 1; i += 2) {
        const nameNode = args[i]!;
        const valNode = args[i + 1]!;
        if (nameNode.kind !== "name") return { status: "ERROR", errorCode: "#NAME?" };
        if (valNode.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
        const cleanName = nameNode.name.replace(/^_xlpm\./i, "").toLowerCase();
        // RT24-14: Excel 365 disallows duplicate variable names in the same LET() call!
        if (declaredInThisLet.has(cleanName)) return { status: "ERROR", errorCode: "#VALUE!" };
        declaredInThisLet.add(cleanName);
        const refN = resolveAstToRefNode(valNode, letCtx, letCtx._refDepth);
        if (refN) {
          // RT24-14: Capture cell/range errors inside bindings instead of aborting early so IFERROR(x,99) & TOCOL(x,2) work!
          if (refN.kind === "ref") {
            const cellRes = ctx.getCellValue(refN.ref.sheet ?? ctx.currentSheet, refN.ref.col, refN.ref.row);
            if (cellRes.status === "UNSUPPORTED") return cellRes;
            bindings.set(cleanName, cellRes.status === "OK" ? { ...cellRes, refNode: refN } : cellRes);
          } else {
            const gm = getRangeMatrix(valNode, letCtx, { allowErrors: true });
            if (gm.status === "UNSUPPORTED") return gm;
            bindings.set(cleanName, {
              status: "OK",
              value: gm.matrix[0]?.[0] ?? null,
              matrix: gm.matrix,
              matrixErrors: gm.matrixErrors,
              refNode: refN,
            });
          }
        } else {
          const ev = evaluateAst(valNode, letCtx);
          if (ev.status === "UNSUPPORTED") return ev;
          bindings.set(cleanName, ev);
        }
      }
      return evaluateAst(args[args.length - 1]!, letCtx);
    }
    case "TEXTBEFORE":
    case "TEXTAFTER": {
      if (args.length < 2 || args.length > 6) return { status: "ERROR", errorCode: "#VALUE!" };
      const tRes = evaluateAst(args[0]!, ctx);
      if (tRes.status !== "OK") return tRes;
      const dRes = evaluateAst(args[1]!, ctx);
      if (dRes.status !== "OK") return dRes;
      const text = toExcelText(tRes.value);
      const delim = toExcelText(dRes.value);
      let inst = 1;
      if (args[2] && args[2].kind !== "empty_arg") {
        const ir = evaluateAst(args[2]!, ctx);
        if (ir.status !== "OK") return ir;
        const n = toArithNum(ir.value);
        if (Number.isNaN(n) || !Number.isFinite(n)) return { status: "ERROR", errorCode: "#VALUE!" };
        inst = Math.trunc(n);
      }
      if (inst === 0) return { status: "ERROR", errorCode: "#VALUE!" };
      let matchMode = 0; // 0 = case-sensitive, 1 = case-insensitive
      if (args[3] && args[3].kind !== "empty_arg") {
        const mr = evaluateAst(args[3]!, ctx);
        if (mr.status !== "OK") return mr;
        const n = toArithNum(mr.value);
        if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
        matchMode = Math.trunc(n);
      }
      if (matchMode !== 0 && matchMode !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      let matchEnd = 0;
      if (args[4] && args[4].kind !== "empty_arg") {
        const er = evaluateAst(args[4]!, ctx);
        if (er.status !== "OK") return er;
        const n = toArithNum(er.value);
        if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
        matchEnd = Math.trunc(n);
      }
      if (matchEnd !== 0 && matchEnd !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const notFound = (): EvalResult => {
        if (args[5] && args[5].kind !== "empty_arg") return evaluateAst(args[5]!, ctx);
        return { status: "ERROR", errorCode: "#N/A" };
      };
      if (delim === "") {
        return { status: "OK", value: fn === "TEXTBEFORE" ? (inst > 0 ? "" : text) : (inst > 0 ? text : "") };
      }
      const hay = matchMode === 1 ? text.toLowerCase() : text;
      const ndl = matchMode === 1 ? delim.toLowerCase() : delim;
      const positions: number[] = [];
      let pos = 0;
      while (pos <= hay.length) {
        const idx = hay.indexOf(ndl, pos);
        if (idx < 0) break;
        positions.push(idx);
        pos = idx + ndl.length;
      }
      const absInst = Math.abs(inst);
      if (absInst > positions.length) {
        if (matchEnd === 1 && absInst === positions.length + 1) {
          return { status: "OK", value: fn === "TEXTBEFORE" ? (inst > 0 ? text : "") : (inst > 0 ? "" : text) };
        }
        return notFound();
      }
      const hitIdx = inst > 0 ? positions[absInst - 1]! : positions[positions.length - absInst]!;
      return {
        status: "OK",
        value: fn === "TEXTBEFORE" ? text.slice(0, hitIdx) : text.slice(hitIdx + delim.length),
      };
    }
    case "TEXTSPLIT": {
      if (args.length < 2 || args.length > 6) return { status: "ERROR", errorCode: "#VALUE!" };
      const tRes = evaluateAst(args[0]!, ctx);
      if (tRes.status !== "OK") return tRes;
      const text = toExcelText(tRes.value);
      let colDelim: string | null = null;
      if (args[1] && args[1].kind !== "empty_arg") {
        const cd = evaluateAst(args[1]!, ctx);
        if (cd.status !== "OK") return cd;
        colDelim = toExcelText(cd.value);
      }
      let rowDelim: string | null = null;
      if (args[2] && args[2].kind !== "empty_arg") {
        const rd = evaluateAst(args[2]!, ctx);
        if (rd.status !== "OK") return rd;
        rowDelim = toExcelText(rd.value);
      }
      if (!colDelim && !rowDelim) return { status: "ERROR", errorCode: "#VALUE!" };
      let ignoreEmpty = false;
      if (args[3] && args[3].kind !== "empty_arg") {
        const ie = evaluateAst(args[3]!, ctx);
        if (ie.status !== "OK") return ie;
        if (typeof ie.value === "boolean") ignoreEmpty = ie.value;
        else {
          const n = toArithNum(ie.value);
          if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
          ignoreEmpty = n !== 0;
        }
      }
      let matchMode = 0;
      if (args[4] && args[4].kind !== "empty_arg") {
        const mm = evaluateAst(args[4]!, ctx);
        if (mm.status !== "OK") return mm;
        const n = toArithNum(mm.value);
        if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
        matchMode = Math.trunc(n);
      }
      if (matchMode !== 0 && matchMode !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const splitBy = (src: string, sep: string): string[] => {
        if (!sep) return [src];
        const parts: string[] = [];
        const hay = matchMode === 1 ? src.toLowerCase() : src;
        const ndl = matchMode === 1 ? sep.toLowerCase() : sep;
        let start = 0;
        while (true) {
          const idx = hay.indexOf(ndl, start);
          if (idx < 0) {
            parts.push(src.slice(start));
            break;
          }
          parts.push(src.slice(start, idx));
          start = idx + sep.length;
        }
        return ignoreEmpty ? parts.filter((p) => p !== "") : parts;
      };
      const rawRows = rowDelim ? splitBy(text, rowDelim) : [text];
      const splitRows = rawRows.map((r) => (colDelim ? splitBy(r, colDelim) : [r])).filter((r) => !ignoreEmpty || r.length > 0);
      // RT24-15: When ignore_empty=TRUE yields 0 elements (e.g. TEXTSPLIT(",,,", ",", , TRUE)), Excel returns #CALC!!
      const maxCols = splitRows.reduce((acc, r) => Math.max(acc, r.length), 0);
      if (splitRows.length === 0 || maxCols === 0) {
        return { status: "ERROR", errorCode: "#CALC!" };
      }
      // RT24-15: Evaluate pad_with lazily ONLY if ragged rows actually require padding!
      const needsPad = splitRows.some((r) => r.length < maxCols);
      let padWith: EvalScalar = null;
      let padErrCode: string | null = null;
      let hasCustomPad = false;
      if (needsPad && args[5] && args[5].kind !== "empty_arg") {
        const pw = evaluateAst(args[5]!, ctx);
        if (pw.status === "UNSUPPORTED") return pw;
        hasCustomPad = true;
        if (pw.status === "ERROR") padErrCode = pw.errorCode ?? "#VALUE!";
        else padWith = pw.value ?? null;
      }
      const matrixErrors: Record<string, string> = {};
      const out: EvalScalar[][] = splitRows.map((r, rIdx) => {
        const padded: EvalScalar[] = [...r];
        while (padded.length < maxCols) {
          if (hasCustomPad) {
            if (padErrCode) {
              matrixErrors[`${rIdx},${padded.length}`] = padErrCode;
              padded.push(null);
            } else {
              padded.push(padWith);
            }
          } else {
            matrixErrors[`${rIdx},${padded.length}`] = "#N/A";
            padded.push(null);
          }
        }
        return padded;
      });
      return {
        status: "OK",
        value: out[0]?.[0] ?? "",
        matrix: out,
        matrixErrors: Object.keys(matrixErrors).length > 0 ? matrixErrors : undefined,
      };
    }
    case "VALUETOTEXT": {
      if (args.length < 1 || args.length > 2) return { status: "ERROR", errorCode: "#VALUE!" };
      let fmt = 0;
      if (args[1] && args[1].kind !== "empty_arg") {
        const fRes = evaluateAst(args[1]!, ctx);
        if (fRes.status !== "OK") return fRes;
        const n = toArithNum(fRes.value);
        if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
        fmt = Math.trunc(n);
      }
      if (fmt !== 0 && fmt !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const vRes = evaluateAst(args[0]!, ctx);
      if (vRes.status === "UNSUPPORTED") return vRes;
      // RT24-19: Excel VALUETOTEXT(1/0) returns "#DIV/0!" text instead of propagating error!
      if (vRes.status === "ERROR") return { status: "OK", value: vRes.errorCode ?? "#VALUE!" };
      const v = vRes.value;
      if (fmt === 1 && typeof v === "string") return { status: "OK", value: `"${v.replace(/"/g, '""')}"` };
      return { status: "OK", value: toExcelText(v) };
    }
    case "ARRAYTOTEXT": {
      if (args.length < 1 || args.length > 2) return { status: "ERROR", errorCode: "#VALUE!" };
      let fmt = 0;
      if (args[1] && args[1].kind !== "empty_arg") {
        const fRes = evaluateAst(args[1]!, ctx);
        if (fRes.status !== "OK") return fRes;
        const n = toArithNum(fRes.value);
        if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
        fmt = Math.trunc(n);
      }
      if (fmt !== 0 && fmt !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      // RT24-13 & RT24-19: Preserve & render cell/matrix error codes as text inside ARRAYTOTEXT!
      const gm = getRangeMatrix(args[0]!, ctx, { allowErrors: true });
      if (gm.status !== "OK") return gm;
      const cellStr = (r: number, c: number, v: EvalScalar | undefined, strict: boolean): string => {
        const err = gm.matrixErrors?.[`${r},${c}`];
        if (err) return err;
        if (strict && typeof v === "string") return `"${v.replace(/"/g, '""')}"`;
        return toExcelText(v);
      };
      if (fmt === 0) {
        const flat: string[] = [];
        for (let r = 0; r < gm.matrix.length; r++) {
          for (let c = 0; c < gm.matrix[r]!.length; c++) flat.push(cellStr(r, c, gm.matrix[r]![c], false));
        }
        return { status: "OK", value: flat.join(", ") };
      }
      const rowStrs = gm.matrix.map((row, r) => row.map((v, c) => cellStr(r, c, v, true)).join(","));
      return { status: "OK", value: `{${rowStrs.join(";")}}` };
    }
    case "SEQUENCE": {
      if (args.length < 1 || args.length > 4) return { status: "ERROR", errorCode: "#VALUE!" };
      const rRes = evaluateAst(args[0]!, ctx);
      if (rRes.status !== "OK") return rRes;
      if (typeof rRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const rows = Math.trunc(toArithNum(rRes.value));
      let cols = 1;
      let start = 1;
      let step = 1;
      if (args[1] && args[1].kind !== "empty_arg") {
        const cRes = evaluateAst(args[1]!, ctx);
        if (cRes.status !== "OK") return cRes;
        if (typeof cRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        cols = Math.trunc(toArithNum(cRes.value));
      }
      if (args[2] && args[2].kind !== "empty_arg") {
        const sRes = evaluateAst(args[2]!, ctx);
        if (sRes.status !== "OK") return sRes;
        start = toArithNum(sRes.value);
      }
      if (args[3] && args[3].kind !== "empty_arg") {
        const stRes = evaluateAst(args[3]!, ctx);
        if (stRes.status !== "OK") return stRes;
        step = toArithNum(stRes.value);
      }
      if ([rows, cols, start, step].some((x) => Number.isNaN(x) || !Number.isFinite(x))) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      if (rows < 1 || cols < 1) return { status: "ERROR", errorCode: "#CALC!" };
      if (rows * cols > MAX_RANGE_CELLS) {
        return { status: "UNSUPPORTED", reason: `SEQUENCE(${rows}x${cols}) exceeds safety cell cap.` };
      }
      const out: EvalScalar[][] = [];
      let idx = 0;
      for (let r = 0; r < rows; r++) {
        const row: EvalScalar[] = [];
        for (let c = 0; c < cols; c++) {
          row.push(start + idx * step);
          idx++;
        }
        out.push(row);
      }
      return { status: "OK", value: out[0]![0]!, matrix: out };
    }
    case "VSTACK": {
      if (args.length < 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const mats: Array<{ matrix: EvalScalar[][]; matrixErrors?: Record<string, string> }> = [];
      let maxCols = 0;
      for (const a of args) {
        if (a.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
        const gm = getRangeMatrix(a, ctx, { allowErrors: true });
        if (gm.status !== "OK") return gm;
        mats.push({ matrix: gm.matrix, matrixErrors: gm.matrixErrors });
        maxCols = Math.max(maxCols, gm.matrix[0]?.length ?? 0);
      }
      const out: EvalScalar[][] = [];
      const matrixErrors: Record<string, string> = {};
      for (const m of mats) {
        for (let r = 0; r < m.matrix.length; r++) {
          const row = m.matrix[r]!;
          const rIdx = out.length;
          const rCopy: EvalScalar[] = [...row];
          // RT24-13: Preserve & remap input matrixErrors!
          if (m.matrixErrors) {
            for (let c = 0; c < row.length; c++) {
              const e = m.matrixErrors[`${r},${c}`];
              if (e) matrixErrors[`${rIdx},${c}`] = e;
            }
          }
          while (rCopy.length < maxCols) {
            matrixErrors[`${rIdx},${rCopy.length}`] = "#N/A";
            rCopy.push(null);
          }
          out.push(rCopy);
        }
      }
      return {
        status: "OK",
        value: out[0]?.[0] ?? null,
        matrix: out,
        matrixErrors: Object.keys(matrixErrors).length > 0 ? matrixErrors : undefined,
      };
    }
    case "HSTACK": {
      if (args.length < 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const mats: Array<{ matrix: EvalScalar[][]; matrixErrors?: Record<string, string> }> = [];
      let maxRows = 0;
      for (const a of args) {
        if (a.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
        const gm = getRangeMatrix(a, ctx, { allowErrors: true });
        if (gm.status !== "OK") return gm;
        mats.push({ matrix: gm.matrix, matrixErrors: gm.matrixErrors });
        maxRows = Math.max(maxRows, gm.matrix.length);
      }
      const out: EvalScalar[][] = [];
      const matrixErrors: Record<string, string> = {};
      for (let r = 0; r < maxRows; r++) {
        const row: EvalScalar[] = [];
        for (const m of mats) {
          const mCols = m.matrix[0]?.length ?? 0;
          if (r < m.matrix.length) {
            for (let c = 0; c < mCols; c++) {
              const e = m.matrixErrors?.[`${r},${c}`];
              if (e) matrixErrors[`${r},${row.length}`] = e;
              row.push(m.matrix[r]![c] ?? null);
            }
          } else {
            for (let c = 0; c < mCols; c++) {
              matrixErrors[`${r},${row.length}`] = "#N/A";
              row.push(null);
            }
          }
        }
        out.push(row);
      }
      return {
        status: "OK",
        value: out[0]?.[0] ?? null,
        matrix: out,
        matrixErrors: Object.keys(matrixErrors).length > 0 ? matrixErrors : undefined,
      };
    }
    case "TAKE":
    case "DROP": {
      if (args.length < 2 || args.length > 3) return { status: "ERROR", errorCode: "#VALUE!" };
      const gm = getRangeMatrix(args[0]!, ctx, { allowErrors: true });
      if (gm.status !== "OK") return gm;
      const nRows = gm.matrix.length;
      const nCols = gm.matrix[0]?.length ?? 0;
      let rArg: number | null = null;
      let cArg: number | null = null;
      if (args[1] && args[1].kind !== "empty_arg") {
        const rRes = evaluateAst(args[1]!, ctx);
        if (rRes.status !== "OK") return rRes;
        const n = toArithNum(rRes.value);
        if (Number.isNaN(n) || !Number.isFinite(n)) return { status: "ERROR", errorCode: "#VALUE!" };
        rArg = Math.trunc(n);
      }
      if (args[2] && args[2].kind !== "empty_arg") {
        const cRes = evaluateAst(args[2]!, ctx);
        if (cRes.status !== "OK") return cRes;
        const n = toArithNum(cRes.value);
        if (Number.isNaN(n) || !Number.isFinite(n)) return { status: "ERROR", errorCode: "#VALUE!" };
        cArg = Math.trunc(n);
      }
      if (rArg === null && cArg === null) return { status: "ERROR", errorCode: "#VALUE!" };
      let rStart = 0;
      let rEnd = nRows;
      let cStart = 0;
      let cEnd = nCols;
      if (fn === "TAKE") {
        if (rArg !== null) {
          if (rArg === 0) return { status: "ERROR", errorCode: "#CALC!" };
          if (rArg > 0) rEnd = Math.min(nRows, rArg);
          else rStart = Math.max(0, nRows + rArg);
        }
        if (cArg !== null) {
          if (cArg === 0) return { status: "ERROR", errorCode: "#CALC!" };
          if (cArg > 0) cEnd = Math.min(nCols, cArg);
          else cStart = Math.max(0, nCols + cArg);
        }
      } else {
        if (rArg !== null) {
          if (rArg > 0) rStart = Math.min(nRows, rArg);
          else if (rArg < 0) rEnd = Math.max(0, nRows + rArg);
        }
        if (cArg !== null) {
          if (cArg > 0) cStart = Math.min(nCols, cArg);
          else if (cArg < 0) cEnd = Math.max(0, nCols + cArg);
        }
      }
      if (rStart >= rEnd || cStart >= cEnd) return { status: "ERROR", errorCode: "#CALC!" };
      const out: EvalScalar[][] = [];
      const matrixErrors: Record<string, string> = {};
      for (let r = rStart; r < rEnd; r++) {
        out.push(gm.matrix[r]!.slice(cStart, cEnd));
        if (gm.matrixErrors) {
          for (let c = cStart; c < cEnd; c++) {
            const e = gm.matrixErrors[`${r},${c}`];
            if (e) matrixErrors[`${r - rStart},${c - cStart}`] = e;
          }
        }
      }
      return {
        status: "OK",
        value: out[0]![0]!,
        matrix: out,
        matrixErrors: Object.keys(matrixErrors).length > 0 ? matrixErrors : undefined,
      };
    }
    case "TOCOL":
    case "TOROW": {
      if (args.length < 1 || args.length > 3) return { status: "ERROR", errorCode: "#VALUE!" };
      let ignore = 0;
      if (args[1] && args[1].kind !== "empty_arg") {
        const ir = evaluateAst(args[1]!, ctx);
        if (ir.status !== "OK") return ir;
        const n = toArithNum(ir.value);
        if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
        ignore = Math.trunc(n);
      }
      if (ignore < 0 || ignore > 3) return { status: "ERROR", errorCode: "#VALUE!" };
      let byCol = false;
      if (args[2] && args[2].kind !== "empty_arg") {
        const bc = evaluateAst(args[2]!, ctx);
        if (bc.status !== "OK") return bc;
        if (typeof bc.value === "boolean") byCol = bc.value;
        else {
          const n = toArithNum(bc.value);
          if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
          byCol = n !== 0;
        }
      }
      // RT24-02: Capture cell errors lazily via allowErrors:true so ignore=2/3 skips them AND ignore=0/1 preserves them!
      const gm = getRangeMatrix(args[0]!, ctx, { allowErrors: true });
      if (gm.status !== "OK") return gm;
      const nRows = gm.matrix.length;
      const nCols = gm.matrix[0]?.length ?? 0;
      const items: EvalScalar[] = [];
      const itemErrors = new Map<number, string>();
      const pushCell = (r: number, c: number) => {
        const err = gm.matrixErrors?.[`${r},${c}`];
        if (err) {
          if (ignore === 2 || ignore === 3) return;
          itemErrors.set(items.length, err);
          items.push(null);
          return;
        }
        const v = gm.matrix[r]![c] ?? null;
        if ((ignore === 1 || ignore === 3) && v === null) return;
        items.push(v);
      };
      if (!byCol) {
        for (let r = 0; r < nRows; r++) for (let c = 0; c < nCols; c++) pushCell(r, c);
      } else {
        for (let c = 0; c < nCols; c++) for (let r = 0; r < nRows; r++) pushCell(r, c);
      }
      if (items.length === 0) return { status: "ERROR", errorCode: "#CALC!" };
      const out: EvalScalar[][] = fn === "TOCOL" ? items.map((x) => [x]) : [items];
      const matrixErrors: Record<string, string> = {};
      for (const [idx, code] of itemErrors) {
        matrixErrors[fn === "TOCOL" ? `${idx},0` : `0,${idx}`] = code;
      }
      return {
        status: "OK",
        value: items[0]!,
        matrix: out,
        matrixErrors: Object.keys(matrixErrors).length > 0 ? matrixErrors : undefined,
      };
    }
    case "CHOOSEROWS":
    case "CHOOSECOLS": {
      if (args.length < 2) return { status: "ERROR", errorCode: "#VALUE!" };
      const gm = getRangeMatrix(args[0]!, ctx, { allowErrors: true });
      if (gm.status !== "OK") return gm;
      const nRows = gm.matrix.length;
      const nCols = gm.matrix[0]?.length ?? 0;
      const idxs: number[] = [];
      for (let i = 1; i < args.length; i++) {
        const ir = evaluateAst(args[i]!, ctx);
        if (ir.status !== "OK") return ir;
        const n = toArithNum(ir.value);
        if (Number.isNaN(n) || !Number.isFinite(n)) return { status: "ERROR", errorCode: "#VALUE!" };
        const k = Math.trunc(n);
        const dim = fn === "CHOOSEROWS" ? nRows : nCols;
        const zeroIdx = k > 0 ? k - 1 : k < 0 ? dim + k : -1;
        if (zeroIdx < 0 || zeroIdx >= dim) return { status: "ERROR", errorCode: "#VALUE!" };
        idxs.push(zeroIdx);
      }
      const matrixErrors: Record<string, string> = {};
      if (fn === "CHOOSEROWS") {
        const out = idxs.map((srcR, outR) => {
          if (gm.matrixErrors) {
            for (let c = 0; c < nCols; c++) {
              const e = gm.matrixErrors[`${srcR},${c}`];
              if (e) matrixErrors[`${outR},${c}`] = e;
            }
          }
          return [...gm.matrix[srcR]!];
        });
        return {
          status: "OK",
          value: out[0]![0]!,
          matrix: out,
          matrixErrors: Object.keys(matrixErrors).length > 0 ? matrixErrors : undefined,
        };
      }
      const out: EvalScalar[][] = [];
      for (let r = 0; r < nRows; r++) {
        out.push(
          idxs.map((srcC, outC) => {
            const e = gm.matrixErrors?.[`${r},${srcC}`];
            if (e) matrixErrors[`${r},${outC}`] = e;
            return gm.matrix[r]![srcC] ?? null;
          }),
        );
      }
      return {
        status: "OK",
        value: out[0]![0]!,
        matrix: out,
        matrixErrors: Object.keys(matrixErrors).length > 0 ? matrixErrors : undefined,
      };
    }
    case "WRAPROWS":
    case "WRAPCOLS": {
      if (args.length < 2 || args.length > 3) return { status: "ERROR", errorCode: "#VALUE!" };
      const gm = getRangeMatrix(args[0]!, ctx, { allowErrors: true });
      if (gm.status !== "OK") return gm;
      const nRows = gm.matrix.length;
      const nCols = gm.matrix[0]?.length ?? 0;
      if (nRows > 1 && nCols > 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const vec: EvalScalar[] = [];
      const vecErrs = new Map<number, string>();
      for (let r = 0; r < nRows; r++) {
        for (let c = 0; c < nCols; c++) {
          const e = gm.matrixErrors?.[`${r},${c}`];
          if (e) vecErrs.set(vec.length, e);
          vec.push(gm.matrix[r]![c] ?? null);
        }
      }
      const wcRes = evaluateAst(args[1]!, ctx);
      if (wcRes.status !== "OK") return wcRes;
      const wc = Math.trunc(toArithNum(wcRes.value));
      if (Number.isNaN(wc) || wc < 1) return { status: "ERROR", errorCode: "#NUM!" };
      const groups = Math.ceil(vec.length / wc);
      const needsPad = groups * wc > vec.length;
      let hasCustomPad = false;
      let padVal: EvalScalar = null;
      let padErrCode: string | null = null;
      if (needsPad && args[2] && args[2].kind !== "empty_arg") {
        const pw = evaluateAst(args[2]!, ctx);
        if (pw.status === "UNSUPPORTED") return pw;
        hasCustomPad = true;
        if (pw.status === "ERROR") padErrCode = pw.errorCode ?? "#VALUE!";
        else padVal = pw.value ?? null;
      }
      const matrixErrors: Record<string, string> = {};
      if (fn === "WRAPROWS") {
        const out: EvalScalar[][] = [];
        for (let r = 0; r < groups; r++) {
          const row: EvalScalar[] = [];
          for (let c = 0; c < wc; c++) {
            const idx = r * wc + c;
            if (idx < vec.length) {
              const e = vecErrs.get(idx);
              if (e) matrixErrors[`${r},${c}`] = e;
              row.push(vec[idx]!);
            } else if (hasCustomPad) {
              if (padErrCode) {
                matrixErrors[`${r},${c}`] = padErrCode;
                row.push(null);
              } else row.push(padVal);
            } else {
              matrixErrors[`${r},${c}`] = "#N/A";
              row.push(null);
            }
          }
          out.push(row);
        }
        return { status: "OK", value: out[0]![0]!, matrix: out, matrixErrors: Object.keys(matrixErrors).length ? matrixErrors : undefined };
      }
      const out: EvalScalar[][] = Array.from({ length: wc }, () => new Array<EvalScalar>(groups).fill(null));
      for (let c = 0; c < groups; c++) {
        for (let r = 0; r < wc; r++) {
          const idx = c * wc + r;
          if (idx < vec.length) {
            const e = vecErrs.get(idx);
            if (e) matrixErrors[`${r},${c}`] = e;
            out[r]![c] = vec[idx]!;
          } else if (hasCustomPad) {
            if (padErrCode) matrixErrors[`${r},${c}`] = padErrCode;
            else out[r]![c] = padVal;
          } else matrixErrors[`${r},${c}`] = "#N/A";
        }
      }
      return { status: "OK", value: out[0]![0]!, matrix: out, matrixErrors: Object.keys(matrixErrors).length ? matrixErrors : undefined };
    }
    case "EXPAND": {
      if (args.length < 2 || args.length > 4) return { status: "ERROR", errorCode: "#VALUE!" };
      const gm = getRangeMatrix(args[0]!, ctx, { allowErrors: true });
      if (gm.status !== "OK") return gm;
      const srcR = gm.matrix.length;
      const srcC = gm.matrix[0]?.length ?? 0;
      let targetR = srcR;
      let targetC = srcC;
      if (args[1] && args[1].kind !== "empty_arg") {
        const rr = evaluateAst(args[1]!, ctx);
        if (rr.status !== "OK") return rr;
        const n = toArithNum(rr.value);
        if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
        targetR = Math.trunc(n);
      }
      if (args[2] && args[2].kind !== "empty_arg") {
        const cr = evaluateAst(args[2]!, ctx);
        if (cr.status !== "OK") return cr;
        const n = toArithNum(cr.value);
        if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
        targetC = Math.trunc(n);
      }
      if (targetR < srcR || targetC < srcC) return { status: "ERROR", errorCode: "#VALUE!" };
      if (targetR * targetC > MAX_RANGE_CELLS) return { status: "UNSUPPORTED", reason: "EXPAND exceeds safety cell cap." };
      const needsPad = targetR > srcR || targetC > srcC;
      let hasCustomPad = false;
      let padVal: EvalScalar = null;
      let padErrCode: string | null = null;
      if (needsPad && args[3] && args[3].kind !== "empty_arg") {
        const pw = evaluateAst(args[3]!, ctx);
        if (pw.status === "UNSUPPORTED") return pw;
        hasCustomPad = true;
        if (pw.status === "ERROR") padErrCode = pw.errorCode ?? "#VALUE!";
        else padVal = pw.value ?? null;
      }
      const out: EvalScalar[][] = [];
      const matrixErrors: Record<string, string> = {};
      for (let r = 0; r < targetR; r++) {
        const row: EvalScalar[] = [];
        for (let c = 0; c < targetC; c++) {
          if (r < srcR && c < srcC) {
            const e = gm.matrixErrors?.[`${r},${c}`];
            if (e) matrixErrors[`${r},${c}`] = e;
            row.push(gm.matrix[r]![c] ?? null);
          } else if (hasCustomPad) {
            if (padErrCode) {
              matrixErrors[`${r},${c}`] = padErrCode;
              row.push(null);
            } else row.push(padVal);
          } else {
            matrixErrors[`${r},${c}`] = "#N/A";
            row.push(null);
          }
        }
        out.push(row);
      }
      return { status: "OK", value: out[0]![0]!, matrix: out, matrixErrors: Object.keys(matrixErrors).length ? matrixErrors : undefined };
    }
    case "SORTBY": {
      if (args.length < 2) return { status: "ERROR", errorCode: "#VALUE!" };
      const gm = getRangeMatrix(args[0]!, ctx, { allowErrors: true });
      if (gm.status !== "OK") return gm;
      const nRows = gm.matrix.length;
      const nCols = gm.matrix[0]?.length ?? 0;
      const keys: Array<{ vals: EvalScalar[]; order: number }> = [];
      let byCol: boolean | null = null;
      for (let i = 1; i < args.length; i += 2) {
        const km = getRangeMatrix(args[i]!, ctx);
        if (km.status !== "OK") return km;
        if (km.matrixErrors) {
          const firstKeyErr = Object.values(km.matrixErrors)[0];
          if (firstKeyErr) return { status: "ERROR", errorCode: firstKeyErr };
        }
        const kr = km.matrix.length;
        const kc = km.matrix[0]?.length ?? 0;
        let vals: EvalScalar[];
        if (kr === nRows && kc === 1) {
          if (byCol === true) return { status: "ERROR", errorCode: "#VALUE!" };
          byCol = false;
          vals = km.matrix.map((r) => r[0] ?? null);
        } else if (kr === 1 && kc === nCols) {
          if (byCol === false) return { status: "ERROR", errorCode: "#VALUE!" };
          byCol = true;
          vals = [...km.matrix[0]!];
        } else {
          return { status: "ERROR", errorCode: "#VALUE!" };
        }
        let order = 1;
        if (args[i + 1] && args[i + 1]!.kind !== "empty_arg") {
          const orRes = evaluateAst(args[i + 1]!, ctx);
          if (orRes.status !== "OK") return orRes;
          const n = toArithNum(orRes.value);
          if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
          order = Math.trunc(n);
          if (order !== 1 && order !== -1) return { status: "ERROR", errorCode: "#VALUE!" };
        }
        keys.push({ vals, order });
      }
      const cmpIdx = (a: number, b: number): number => {
        for (const k of keys) {
          const va = k.vals[a] ?? null;
          const vb = k.vals[b] ?? null;
          if (va === null && vb === null) continue;
          if (va === null) return 1;
          if (vb === null) return -1;
          const c = k.order * excelCompareScalars(va, vb);
          if (c !== 0) return c;
        }
        return a - b;
      };
      const matrixErrors: Record<string, string> = {};
      if (!byCol) {
        const order = Array.from({ length: nRows }, (_, i) => i).sort(cmpIdx);
        const out = order.map((srcR, outR) => {
          if (gm.matrixErrors) {
            for (let c = 0; c < nCols; c++) {
              const e = gm.matrixErrors[`${srcR},${c}`];
              if (e) matrixErrors[`${outR},${c}`] = e;
            }
          }
          return [...gm.matrix[srcR]!];
        });
        return {
          status: "OK",
          value: out[0]![0]!,
          matrix: out,
          matrixErrors: Object.keys(matrixErrors).length > 0 ? matrixErrors : undefined,
        };
      }
      const order = Array.from({ length: nCols }, (_, i) => i).sort(cmpIdx);
      const out: EvalScalar[][] = [];
      for (let r = 0; r < nRows; r++) {
        out.push(
          order.map((srcC, outC) => {
            const e = gm.matrixErrors?.[`${r},${srcC}`];
            if (e) matrixErrors[`${r},${outC}`] = e;
            return gm.matrix[r]![srcC] ?? null;
          }),
        );
      }
      return {
        status: "OK",
        value: out[0]![0]!,
        matrix: out,
        matrixErrors: Object.keys(matrixErrors).length > 0 ? matrixErrors : undefined,
      };
    }
    case "PERCENTOF": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      const sub = collectNums([args[0]!]);
      if (sub.status !== "OK") return sub;
      const all = collectNums([args[1]!]);
      if (all.status !== "OK") return all;
      const den = all.nums.reduce((a, b) => a + b, 0);
      if (den === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
      const num = sub.nums.reduce((a, b) => a + b, 0);
      return { status: "OK", value: num / den };
    }
    case "ENCODEURL": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const r = evaluateAst(args[0]!, ctx);
      if (r.status !== "OK") return r;
      const s = toExcelText(r.value);
      // RT24-01: Guard encodeURIComponent against uncaught URIError on lone UTF-16 surrogates!
      try {
        const enc = encodeURIComponent(s).replace(/[!'()*]/g, (c) => `%${c.charCodeAt(0).toString(16).toUpperCase()}`);
        return { status: "OK", value: enc };
      } catch {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
    }
    case "MODE.MULT": {
      if (args.length < 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const r = collectNums(args);
      if (r.status !== "OK") return r;
      const counts = new Map<number, number>();
      const order: number[] = [];
      let maxCount = 0;
      for (const n of r.nums) {
        const next = (counts.get(n) ?? 0) + 1;
        if (!counts.has(n)) order.push(n);
        counts.set(n, next);
        if (next > maxCount) maxCount = next;
      }
      if (maxCount < 2) return { status: "ERROR", errorCode: "#N/A" };
      const modes = order.filter((n) => counts.get(n) === maxCount);
      const out: EvalScalar[][] = modes.map((m) => [m]);
      return { status: "OK", value: modes[0]!, matrix: out };
    }
    case "INFO": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const r = evaluateAst(args[0]!, ctx);
      if (r.status !== "OK") return r;
      const key = toExcelText(r.value).trim().toLowerCase();
      if (key === "recalc") return { status: "OK", value: "Automatic" };
      if (key === "numfile") return { status: "OK", value: ctx.getSheetCount?.() ?? 1 };
      if (key === "origin") return { status: "OK", value: "$A$1" };
      if (key === "system" || key === "osversion" || key === "release" || key === "directory") {
        return { status: "UNSUPPORTED", reason: `INFO("${key}") depends on host OS environment.` };
      }
      return { status: "ERROR", errorCode: "#VALUE!" };
    }
    // RT24-21: Deterministic UTC date/time serials for zero-upload cross-timezone reproducibility
    case "TODAY": {
      if (args.length !== 0) return { status: "ERROR", errorCode: "#VALUE!" };
      const now = new Date();
      const serial = ymdToExcelSerial(now.getUTCFullYear(), now.getUTCMonth() + 1, now.getUTCDate());
      return serial !== null ? { status: "OK", value: serial } : { status: "ERROR", errorCode: "#VALUE!" };
    }
    case "NOW": {
      if (args.length !== 0) return { status: "ERROR", errorCode: "#VALUE!" };
      const now = new Date();
      const daySerial = ymdToExcelSerial(now.getUTCFullYear(), now.getUTCMonth() + 1, now.getUTCDate());
      if (daySerial === null) return { status: "ERROR", errorCode: "#VALUE!" };
      const frac =
        (now.getUTCHours() * 3600 + now.getUTCMinutes() * 60 + now.getUTCSeconds() + now.getUTCMilliseconds() / 1000) /
        86_400;
      return { status: "OK", value: daySerial + frac };
    }
    // --- v3.5.0: +22 Powerhouse Excel 365 LAMBDA/Higher-Order, Regex, Time-Series FORECAST.ETS & Math Functions (433 -> 455 — SMASHED 450+!) ---
    // LAMBDA, ISOMITTED, MAP, REDUCE, SCAN, BYROW, BYCOL, MAKEARRAY, TRIMRANGE,
    // REGEXTEST, REGEXEXTRACT, REGEXREPLACE, SINGLE, ASC, JIS, RAND, RANDBETWEEN, RANDARRAY,
    // FORECAST.ETS, FORECAST.ETS.CONFINT, FORECAST.ETS.SEASONALITY, FORECAST.ETS.STAT!
    case "LAMBDA": {
      if (args.length < 1 || args.length > 254) return { status: "ERROR", errorCode: "#VALUE!" };
      const params: string[] = [];
      const seen = new Set<string>();
      for (let i = 0; i < args.length - 1; i++) {
        const pNode = args[i]!;
        if (pNode.kind !== "name") return { status: "ERROR", errorCode: "#VALUE!" };
        const cleanP = pNode.name.replace(/^_xlpm\./i, "").toLowerCase();
        // RT25-20: Reject invalid Excel LAMBDA parameter names (cell refs like A1, >255 chars, duplicates; note `r`/`c` ARE valid in Excel 365 LAMBDA/MAKEARRAY!)
        if (
          !cleanP ||
          cleanP.length > 255 ||
          /^[a-z]{1,3}\d+$/.test(cleanP) ||
          seen.has(cleanP)
        ) {
          return { status: "ERROR", errorCode: "#VALUE!" };
        }
        seen.add(cleanP);
        params.push(cleanP);
      }
      // RT25-20: Always snapshot a Map (even empty) for strict lexical scoping (never leak caller dynamic LET bindings!)
      const closureBindings = new Map<string, EvalResult>(ctx._letBindings ?? []);
      return {
        status: "OK",
        value: null,
        lambda: { params, body: args[args.length - 1]!, closureBindings },
      };
    }
    case "ISOMITTED": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const a = args[0]!;
      if (a.kind === "empty_arg") return { status: "OK", value: true };
      if (a.kind === "name") {
        const key = a.name.replace(/^_xlpm\./i, "").toLowerCase();
        const bound = ctx._letBindings?.get(key);
        if (bound) return { status: "OK", value: bound.isOmitted === true };
      }
      const ev = evaluateAst(a, ctx);
      if (ev.status === "UNSUPPORTED") return ev;
      return { status: "OK", value: ev.isOmitted === true };
    }
    case "MAP": {
      if (args.length < 2) return { status: "ERROR", errorCode: "#VALUE!" };
      const lamRes = evaluateAst(args[args.length - 1]!, ctx);
      if (lamRes.status !== "OK") return lamRes;
      if (!lamRes.lambda) return { status: "ERROR", errorCode: "#VALUE!" };
      const arrCount = args.length - 1;
      if (lamRes.lambda.params.length !== arrCount) return { status: "ERROR", errorCode: "#VALUE!" };
      const mats: Array<{ matrix: EvalScalar[][]; matrixErrors?: Record<string, string> }> = [];
      let nRows = 1;
      let nCols = 1;
      for (let i = 0; i < arrCount; i++) {
        const gm = getRangeMatrix(args[i]!, ctx, { allowErrors: true });
        if (gm.status !== "OK") return gm;
        mats.push({ matrix: gm.matrix, matrixErrors: gm.matrixErrors });
        nRows = Math.max(nRows, gm.matrix.length);
        nCols = Math.max(nCols, gm.matrix[0]?.length ?? 1);
      }
      if (nRows * nCols > MAX_RANGE_CELLS) return { status: "UNSUPPORTED", reason: "MAP exceeds safety cell cap." };
      const out: EvalScalar[][] = [];
      const matrixErrors: Record<string, string> = {};
      for (let r = 0; r < nRows; r++) {
        const row: EvalScalar[] = [];
        for (let c = 0; c < nCols; c++) {
          // RT25-21: Exact index (r, c) per Excel 365 MAP (mismatched positions yield #N/A, no implicit 1->N broadcast!)
          const vals: EvalResult[] = mats.map((m) => {
            if (r >= m.matrix.length || c >= (m.matrix[r]?.length ?? 0)) {
              return { status: "ERROR", errorCode: "#N/A" };
            }
            const err = m.matrixErrors?.[`${r},${c}`];
            if (err) return { status: "ERROR", errorCode: err };
            return { status: "OK", value: m.matrix[r]![c] ?? null };
          });
          const res = invokeExcelLambdaWithEvalArgs(lamRes.lambda, vals, ctx);
          if (res.status === "UNSUPPORTED") return res;
          if (res.status === "ERROR") {
            matrixErrors[`${r},${c}`] = res.errorCode ?? "#VALUE!";
            row.push(null);
          } else if (isNonScalarLambdaResult(res)) {
            // RT25-14: Nested multi-cell arrays or uninvoked lambdas inside MAP return #CALC!
            matrixErrors[`${r},${c}`] = "#CALC!";
            row.push(null);
          } else {
            row.push(res.value ?? null);
          }
        }
        out.push(row);
      }
      return {
        status: "OK",
        value: out[0]?.[0] ?? null,
        matrix: out,
        matrixErrors: Object.keys(matrixErrors).length > 0 ? matrixErrors : undefined,
      };
    }
    case "REDUCE": {
      if (args.length !== 3) return { status: "ERROR", errorCode: "#VALUE!" };
      const lamRes = evaluateAst(args[2]!, ctx);
      if (lamRes.status !== "OK") return lamRes;
      if (!lamRes.lambda || lamRes.lambda.params.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      const gm = getRangeMatrix(args[1]!, ctx, { allowErrors: true });
      if (gm.status !== "OK") return gm;
      const omittedInit = args[0]!.kind === "empty_arg";
      if (omittedInit && (gm.matrix.length === 0 || (gm.matrix[0]?.length ?? 0) === 0)) {
        return { status: "ERROR", errorCode: "#CALC!" };
      }
      // RT25-13: Omitted initial_value seeds accumulator from element (0,0) and iterates from the 2nd element!
      let acc: EvalResult = omittedInit
        ? gm.matrixErrors?.["0,0"]
          ? { status: "ERROR", errorCode: gm.matrixErrors["0,0"]! }
          : { status: "OK", value: gm.matrix[0]![0] ?? null }
        : evaluateAst(args[0]!, ctx);
      if (acc.status === "UNSUPPORTED") return acc;
      for (let r = 0; r < gm.matrix.length; r++) {
        for (let c = 0; c < gm.matrix[r]!.length; c++) {
          if (omittedInit && r === 0 && c === 0) continue;
          const err = gm.matrixErrors?.[`${r},${c}`];
          const item: EvalResult = err ? { status: "ERROR", errorCode: err } : { status: "OK", value: gm.matrix[r]![c] ?? null };
          acc = invokeExcelLambdaWithEvalArgs(lamRes.lambda, [acc, item], ctx);
          if (acc.status === "UNSUPPORTED") return acc;
        }
      }
      return acc;
    }
    case "SCAN": {
      if (args.length !== 3) return { status: "ERROR", errorCode: "#VALUE!" };
      const lamRes = evaluateAst(args[2]!, ctx);
      if (lamRes.status !== "OK") return lamRes;
      if (!lamRes.lambda || lamRes.lambda.params.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      const gm = getRangeMatrix(args[1]!, ctx, { allowErrors: true });
      if (gm.status !== "OK") return gm;
      const omittedInit = args[0]!.kind === "empty_arg";
      if (omittedInit && (gm.matrix.length === 0 || (gm.matrix[0]?.length ?? 0) === 0)) {
        return { status: "ERROR", errorCode: "#CALC!" };
      }
      // RT25-13: Omitted initial_value seeds acc & out[0][0] directly from element (0,0) without calling lambda on it!
      let acc: EvalResult = omittedInit
        ? gm.matrixErrors?.["0,0"]
          ? { status: "ERROR", errorCode: gm.matrixErrors["0,0"]! }
          : { status: "OK", value: gm.matrix[0]![0] ?? null }
        : evaluateAst(args[0]!, ctx);
      if (acc.status === "UNSUPPORTED") return acc;
      const out: EvalScalar[][] = [];
      const matrixErrors: Record<string, string> = {};
      for (let r = 0; r < gm.matrix.length; r++) {
        const row: EvalScalar[] = [];
        for (let c = 0; c < gm.matrix[r]!.length; c++) {
          if (omittedInit && r === 0 && c === 0) {
            if (acc.status === "ERROR") {
              matrixErrors["0,0"] = acc.errorCode ?? "#VALUE!";
              row.push(null);
            } else {
              row.push(acc.value ?? null);
            }
            continue;
          }
          const err = gm.matrixErrors?.[`${r},${c}`];
          const item: EvalResult = err ? { status: "ERROR", errorCode: err } : { status: "OK", value: gm.matrix[r]![c] ?? null };
          acc = invokeExcelLambdaWithEvalArgs(lamRes.lambda, [acc, item], ctx);
          if (acc.status === "UNSUPPORTED") return acc;
          if (acc.status === "ERROR") {
            matrixErrors[`${r},${c}`] = acc.errorCode ?? "#VALUE!";
            row.push(null);
          } else if (isNonScalarLambdaResult(acc)) {
            matrixErrors[`${r},${c}`] = "#CALC!";
            row.push(null);
          } else {
            row.push(acc.value ?? null);
          }
        }
        out.push(row);
      }
      return {
        status: "OK",
        value: out[0]?.[0] ?? null,
        matrix: out,
        matrixErrors: Object.keys(matrixErrors).length > 0 ? matrixErrors : undefined,
      };
    }
    case "BYROW":
    case "BYCOL": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      const lamRes = evaluateAst(args[1]!, ctx);
      if (lamRes.status !== "OK") return lamRes;
      if (!lamRes.lambda || lamRes.lambda.params.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const gm = getRangeMatrix(args[0]!, ctx, { allowErrors: true });
      if (gm.status !== "OK") return gm;
      const nRows = gm.matrix.length;
      const nCols = gm.matrix[0]?.length ?? 0;
      const matrixErrors: Record<string, string> = {};
      if (fn === "BYROW") {
        const out: EvalScalar[][] = [];
        for (let r = 0; r < nRows; r++) {
          const rowErrs: Record<string, string> = {};
          if (gm.matrixErrors) {
            for (let c = 0; c < nCols; c++) {
              const e = gm.matrixErrors[`${r},${c}`];
              if (e) rowErrs[`0,${c}`] = e;
            }
          }
          const sliceArg: EvalResult = {
            status: "OK",
            value: gm.matrix[r]![0] ?? null,
            matrix: [[...gm.matrix[r]!]],
            matrixErrors: Object.keys(rowErrs).length > 0 ? rowErrs : undefined,
          };
          const res = invokeExcelLambdaWithEvalArgs(lamRes.lambda, [sliceArg], ctx);
          if (res.status === "UNSUPPORTED") return res;
          if (res.status === "ERROR") {
            matrixErrors[`${r},0`] = res.errorCode ?? "#VALUE!";
            out.push([null]);
          } else if (isNonScalarLambdaResult(res)) {
            return { status: "ERROR", errorCode: "#CALC!" };
          } else {
            out.push([res.value ?? null]);
          }
        }
        return { status: "OK", value: out[0]?.[0] ?? null, matrix: out, matrixErrors: Object.keys(matrixErrors).length ? matrixErrors : undefined };
      }
      const outRow: EvalScalar[] = [];
      for (let c = 0; c < nCols; c++) {
        const colMat: EvalScalar[][] = [];
        const colErrs: Record<string, string> = {};
        for (let r = 0; r < nRows; r++) {
          const e = gm.matrixErrors?.[`${r},${c}`];
          if (e) colErrs[`${r},0`] = e;
          colMat.push([gm.matrix[r]![c] ?? null]);
        }
        const sliceArg: EvalResult = {
          status: "OK",
          value: colMat[0]?.[0] ?? null,
          matrix: colMat,
          matrixErrors: Object.keys(colErrs).length > 0 ? colErrs : undefined,
        };
        const res = invokeExcelLambdaWithEvalArgs(lamRes.lambda, [sliceArg], ctx);
        if (res.status === "UNSUPPORTED") return res;
        if (res.status === "ERROR") {
          matrixErrors[`0,${c}`] = res.errorCode ?? "#VALUE!";
          outRow.push(null);
        } else if (isNonScalarLambdaResult(res)) {
          return { status: "ERROR", errorCode: "#CALC!" };
        } else {
          outRow.push(res.value ?? null);
        }
      }
      return { status: "OK", value: outRow[0] ?? null, matrix: [outRow], matrixErrors: Object.keys(matrixErrors).length ? matrixErrors : undefined };
    }
    case "MAKEARRAY": {
      if (args.length !== 3) return { status: "ERROR", errorCode: "#VALUE!" };
      const rRes = evaluateAst(args[0]!, ctx);
      if (rRes.status !== "OK") return rRes;
      const cRes = evaluateAst(args[1]!, ctx);
      if (cRes.status !== "OK") return cRes;
      const lamRes = evaluateAst(args[2]!, ctx);
      if (lamRes.status !== "OK") return lamRes;
      if (!lamRes.lambda || lamRes.lambda.params.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      const rows = Math.trunc(toArithNum(rRes.value));
      const cols = Math.trunc(toArithNum(cRes.value));
      if (Number.isNaN(rows) || Number.isNaN(cols) || rows < 1 || cols < 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (rows * cols > MAX_RANGE_CELLS) return { status: "UNSUPPORTED", reason: `MAKEARRAY(${rows}x${cols}) exceeds cap.` };
      const out: EvalScalar[][] = [];
      const matrixErrors: Record<string, string> = {};
      for (let r = 1; r <= rows; r++) {
        const row: EvalScalar[] = [];
        for (let c = 1; c <= cols; c++) {
          const res = invokeExcelLambdaWithEvalArgs(
            lamRes.lambda,
            [
              { status: "OK", value: r },
              { status: "OK", value: c },
            ],
            ctx,
          );
          if (res.status === "UNSUPPORTED") return res;
          if (res.status === "ERROR") {
            matrixErrors[`${r - 1},${c - 1}`] = res.errorCode ?? "#VALUE!";
            row.push(null);
          } else if (isNonScalarLambdaResult(res)) {
            matrixErrors[`${r - 1},${c - 1}`] = "#CALC!";
            row.push(null);
          } else {
            row.push(res.value ?? null);
          }
        }
        out.push(row);
      }
      return { status: "OK", value: out[0]![0]!, matrix: out, matrixErrors: Object.keys(matrixErrors).length ? matrixErrors : undefined };
    }
    case "TRIMRANGE": {
      if (args.length < 1 || args.length > 3) return { status: "ERROR", errorCode: "#VALUE!" };
      const gm = getRangeMatrix(args[0]!, ctx, { allowErrors: true });
      if (gm.status !== "OK") return gm;
      let trimRows = 3; // 0=none, 1=leading, 2=trailing, 3=both
      let trimCols = 3;
      if (args[1] && args[1].kind !== "empty_arg") {
        const tr = evaluateAst(args[1]!, ctx);
        if (tr.status !== "OK") return tr;
        const n = Math.trunc(toArithNum(tr.value));
        if (Number.isNaN(n) || n < 0 || n > 3) return { status: "ERROR", errorCode: "#VALUE!" };
        trimRows = n;
      }
      if (args[2] && args[2].kind !== "empty_arg") {
        const tc = evaluateAst(args[2]!, ctx);
        if (tc.status !== "OK") return tc;
        const n = Math.trunc(toArithNum(tc.value));
        if (Number.isNaN(n) || n < 0 || n > 3) return { status: "ERROR", errorCode: "#VALUE!" };
        trimCols = n;
      }
      const nRows = gm.matrix.length;
      const nCols = gm.matrix[0]?.length ?? 0;
      const isCellBlank = (r: number, c: number) =>
        !gm.matrixErrors?.[`${r},${c}`] && (gm.matrix[r]![c] === null || gm.matrix[r]![c] === undefined || gm.matrix[r]![c] === "");
      let r1 = 0;
      let r2 = nRows - 1;
      let c1 = 0;
      let c2 = nCols - 1;
      if (trimRows === 1 || trimRows === 3) {
        while (r1 <= r2 && Array.from({ length: nCols }, (_, c) => c).every((c) => isCellBlank(r1, c))) r1++;
      }
      if (trimRows === 2 || trimRows === 3) {
        while (r2 >= r1 && Array.from({ length: nCols }, (_, c) => c).every((c) => isCellBlank(r2, c))) r2--;
      }
      if (trimCols === 1 || trimCols === 3) {
        while (c1 <= c2 && Array.from({ length: r2 - r1 + 1 }, (_, i) => r1 + i).every((r) => isCellBlank(r, c1))) c1++;
      }
      if (trimCols === 2 || trimCols === 3) {
        while (c2 >= c1 && Array.from({ length: r2 - r1 + 1 }, (_, i) => r1 + i).every((r) => isCellBlank(r, c2))) c2--;
      }
      if (r1 > r2 || c1 > c2) return { status: "ERROR", errorCode: "#CALC!" };
      const out: EvalScalar[][] = [];
      const matrixErrors: Record<string, string> = {};
      for (let r = r1; r <= r2; r++) {
        out.push(gm.matrix[r]!.slice(c1, c2 + 1));
        if (gm.matrixErrors) {
          for (let c = c1; c <= c2; c++) {
            const e = gm.matrixErrors[`${r},${c}`];
            if (e) matrixErrors[`${r - r1},${c - c1}`] = e;
          }
        }
      }
      return { status: "OK", value: out[0]![0]!, matrix: out, matrixErrors: Object.keys(matrixErrors).length ? matrixErrors : undefined };
    }
    case "REGEXTEST": {
      if (args.length < 2 || args.length > 3) return { status: "ERROR", errorCode: "#VALUE!" };
      const tRes = evaluateAst(args[0]!, ctx);
      if (tRes.status !== "OK") return tRes;
      const pRes = evaluateAst(args[1]!, ctx);
      if (pRes.status !== "OK") return pRes;
      let caseInsensitive = false;
      if (args[2] && args[2].kind !== "empty_arg") {
        const cr = evaluateAst(args[2]!, ctx);
        if (cr.status !== "OK") return cr;
        const n = Math.trunc(toArithNum(cr.value));
        if (Number.isNaN(n) || (n !== 0 && n !== 1)) return { status: "ERROR", errorCode: "#VALUE!" };
        caseInsensitive = n === 1;
      }
      const text = toExcelText(tRes.value);
      const pat = toExcelText(pRes.value);
      // RT25-01: Bounded text/pattern lengths + static ReDoS nested-quantifier guard!
      if (pat.length > 512 || text.length > 10_000 || isUnsafeRegexPattern(pat)) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      try {
        const re = new RegExp(pat, caseInsensitive ? "iu" : "u");
        return { status: "OK", value: re.test(text) };
      } catch {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
    }
    case "REGEXEXTRACT": {
      if (args.length < 2 || args.length > 4) return { status: "ERROR", errorCode: "#VALUE!" };
      const tRes = evaluateAst(args[0]!, ctx);
      if (tRes.status !== "OK") return tRes;
      const pRes = evaluateAst(args[1]!, ctx);
      if (pRes.status !== "OK") return pRes;
      let returnMode = 0; // 0=first match, 1=all matches, 2=capture groups of first match
      if (args[2] && args[2].kind !== "empty_arg") {
        const rm = evaluateAst(args[2]!, ctx);
        if (rm.status !== "OK") return rm;
        const n = Math.trunc(toArithNum(rm.value));
        if (Number.isNaN(n) || n < 0 || n > 2) return { status: "ERROR", errorCode: "#VALUE!" };
        returnMode = n;
      }
      let caseInsensitive = false;
      if (args[3] && args[3].kind !== "empty_arg") {
        const cr = evaluateAst(args[3]!, ctx);
        if (cr.status !== "OK") return cr;
        const n = Math.trunc(toArithNum(cr.value));
        if (Number.isNaN(n) || (n !== 0 && n !== 1)) return { status: "ERROR", errorCode: "#VALUE!" };
        caseInsensitive = n === 1;
      }
      const text = toExcelText(tRes.value);
      const pat = toExcelText(pRes.value);
      if (pat.length > 512 || text.length > 10_000 || isUnsafeRegexPattern(pat)) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      try {
        if (returnMode === 1) {
          const re = new RegExp(pat, caseInsensitive ? "giu" : "gu");
          const matches: EvalScalar[] = [];
          let m: RegExpExecArray | null;
          while ((m = re.exec(text)) !== null) {
            matches.push(m[0]!);
            if (matches.length >= 10_000) break;
            if (m[0]!.length === 0) re.lastIndex++;
          }
          if (matches.length === 0) return { status: "ERROR", errorCode: "#N/A" };
          return { status: "OK", value: matches[0]!, matrix: [matches] };
        }
        const re = new RegExp(pat, caseInsensitive ? "iu" : "u");
        const m = re.exec(text);
        if (!m) return { status: "ERROR", errorCode: "#N/A" };
        if (returnMode === 2) {
          const groups: EvalScalar[] = m.slice(1).map((g) => g ?? "");
          if (groups.length === 0) return { status: "ERROR", errorCode: "#N/A" };
          return { status: "OK", value: groups[0]!, matrix: [groups] };
        }
        return { status: "OK", value: m[0]! };
      } catch {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
    }
    case "REGEXREPLACE": {
      if (args.length < 3 || args.length > 5) return { status: "ERROR", errorCode: "#VALUE!" };
      const tRes = evaluateAst(args[0]!, ctx);
      if (tRes.status !== "OK") return tRes;
      const pRes = evaluateAst(args[1]!, ctx);
      if (pRes.status !== "OK") return pRes;
      const rRes = evaluateAst(args[2]!, ctx);
      if (rRes.status !== "OK") return rRes;
      let occurrence = 0; // 0 = all, >0 = nth, <0 = nth from end
      if (args[3] && args[3].kind !== "empty_arg") {
        const or = evaluateAst(args[3]!, ctx);
        if (or.status !== "OK") return or;
        const n = Math.trunc(toArithNum(or.value));
        if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
        occurrence = n;
      }
      let caseInsensitive = false;
      if (args[4] && args[4].kind !== "empty_arg") {
        const cr = evaluateAst(args[4]!, ctx);
        if (cr.status !== "OK") return cr;
        const n = Math.trunc(toArithNum(cr.value));
        if (Number.isNaN(n) || (n !== 0 && n !== 1)) return { status: "ERROR", errorCode: "#VALUE!" };
        caseInsensitive = n === 1;
      }
      const text = toExcelText(tRes.value);
      const pat = toExcelText(pRes.value);
      const repl = toExcelText(rRes.value);
      // RT25-01, RT25-15, RT25-23: Bounded lengths, ReDoS guard, single bounded exec() pass preserving lookarounds/anchors & $0/$1 expansion!
      if (pat.length > 512 || text.length > 10_000 || repl.length > 2_000 || isUnsafeRegexPattern(pat)) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      try {
        const re = new RegExp(pat, caseInsensitive ? "giu" : "gu");
        const matches: Array<{ index: number; len: number; groups: string[] }> = [];
        let m: RegExpExecArray | null;
        while ((m = re.exec(text)) !== null) {
          matches.push({ index: m.index, len: m[0]!.length, groups: Array.from(m, (g) => g ?? "") });
          if (occurrence > 0 && matches.length >= occurrence) break;
          if (matches.length >= 10_000) return { status: "ERROR", errorCode: "#VALUE!" };
          if (m[0]!.length === 0) re.lastIndex++;
        }
        if (matches.length === 0) return { status: "OK", value: text };
        const expandExcelRepl = (groups: string[]): string =>
          repl.replace(/\$(?:\$|0|[1-9]\d?)/g, (tok) => {
            if (tok === "$$") return "$";
            const idx = Number(tok.slice(1));
            return idx < groups.length ? (groups[idx] ?? "") : "";
          });
        if (occurrence === 0) {
          let out = "";
          let cursor = 0;
          for (const hit of matches) {
            out += text.slice(cursor, hit.index) + expandExcelRepl(hit.groups);
            if (out.length > 32_767) return { status: "ERROR", errorCode: "#VALUE!" };
            cursor = hit.index + hit.len;
          }
          out += text.slice(cursor);
          return out.length > 32_767 ? { status: "ERROR", errorCode: "#VALUE!" } : { status: "OK", value: out };
        }
        const targetIdx = occurrence > 0 ? occurrence - 1 : matches.length + occurrence;
        if (targetIdx < 0 || targetIdx >= matches.length) return { status: "OK", value: text };
        const hit = matches[targetIdx]!;
        const out = text.slice(0, hit.index) + expandExcelRepl(hit.groups) + text.slice(hit.index + hit.len);
        return out.length > 32_767 ? { status: "ERROR", errorCode: "#VALUE!" } : { status: "OK", value: out };
      } catch {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
    }
    case "SINGLE": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      // RT25-21: Proper implicit intersection using ctx.currentRow/ctx.currentCol with allowErrors: true!
      const refNode = resolveAstToRefNode(args[0]!, ctx, ctx._refDepth);
      if (refNode && refNode.kind === "range") {
        const sh = refNode.start.sheet ?? refNode.end.sheet ?? ctx.currentSheet;
        const r1 = Math.min(refNode.start.row, refNode.end.row);
        const r2 = Math.max(refNode.start.row, refNode.end.row);
        const c1 = Math.min(refNode.start.col, refNode.end.col);
        const c2 = Math.max(refNode.start.col, refNode.end.col);
        if (r1 === r2 && c1 === c2) {
          return ctx.getCellValue(sh, c1, r1);
        }
        if (c1 === c2 && ctx.currentRow !== undefined) {
          if (ctx.currentRow >= r1 && ctx.currentRow <= r2) {
            return ctx.getCellValue(sh, c1, ctx.currentRow);
          }
          return { status: "ERROR", errorCode: "#VALUE!" };
        }
        if (r1 === r2 && ctx.currentCol !== undefined) {
          if (ctx.currentCol >= c1 && ctx.currentCol <= c2) {
            return ctx.getCellValue(sh, ctx.currentCol, r1);
          }
          return { status: "ERROR", errorCode: "#VALUE!" };
        }
      }
      const gm = getRangeMatrix(args[0]!, ctx, { allowErrors: true });
      if (gm.status !== "OK") return gm;
      const err = gm.matrixErrors?.["0,0"];
      if (err) return { status: "ERROR", errorCode: err };
      return { status: "OK", value: gm.matrix[0]?.[0] ?? null };
    }
    case "ASC": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const r = evaluateAst(args[0]!, ctx);
      if (r.status !== "OK") return r;
      return { status: "OK", value: convertFullwidthToHalfwidth(toExcelText(r.value)) };
    }
    case "JIS": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const r = evaluateAst(args[0]!, ctx);
      if (r.status !== "OK") return r;
      return { status: "OK", value: convertHalfwidthToFullwidth(toExcelText(r.value)) };
    }
    case "RAND": {
      if (args.length !== 0) return { status: "ERROR", errorCode: "#VALUE!" };
      return { status: "OK", value: Math.random() };
    }
    case "RANDBETWEEN":
    case "RANDBETWEEN_ADD": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      const bRes = evaluateAst(args[0]!, ctx);
      if (bRes.status !== "OK") return bRes;
      const tRes = evaluateAst(args[1]!, ctx);
      if (tRes.status !== "OK") return tRes;
      const b = Math.ceil(toArithNum(bRes.value));
      const t = Math.floor(toArithNum(tRes.value));
      if (Number.isNaN(b) || Number.isNaN(t)) return { status: "ERROR", errorCode: "#VALUE!" };
      // RT42-06: Guard non-finite inputs & span overflow (e.g. RANDBETWEEN_ADD(-1E308, 1E308)) -> #NUM!
      if (!Number.isFinite(b) || !Number.isFinite(t) || b > t || !Number.isFinite(t - b + 1)) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const out = b + Math.floor(Math.random() * (t - b + 1));
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "RANDARRAY": {
      if (args.length > 5) return { status: "ERROR", errorCode: "#VALUE!" };
      const getNumOpt = (idx: number, def: number): { status: "OK"; val: number } | EvalResult => {
        if (!args[idx] || args[idx]!.kind === "empty_arg") return { status: "OK", val: def };
        const r = evaluateAst(args[idx]!, ctx);
        if (r.status !== "OK") return r;
        const n = toArithNum(r.value);
        if (Number.isNaN(n) || !Number.isFinite(n)) return { status: "ERROR", errorCode: "#VALUE!" };
        return { status: "OK", val: n };
      };
      const rR = getNumOpt(0, 1);
      if (!("val" in rR)) return rR;
      const cR = getNumOpt(1, 1);
      if (!("val" in cR)) return cR;
      const minR = getNumOpt(2, 0);
      if (!("val" in minR)) return minR;
      const maxR = getNumOpt(3, 1);
      if (!("val" in maxR)) return maxR;
      let whole = false;
      if (args[4] && args[4].kind !== "empty_arg") {
        const wRes = evaluateAst(args[4]!, ctx);
        if (wRes.status !== "OK") return wRes;
        if (typeof wRes.value === "boolean") whole = wRes.value;
        else {
          const wn = toArithNum(wRes.value);
          if (Number.isNaN(wn)) return { status: "ERROR", errorCode: "#VALUE!" };
          whole = wn !== 0;
        }
      }
      const rows = Math.trunc(rR.val);
      const cols = Math.trunc(cR.val);
      if (rows < 1 || cols < 1) return { status: "ERROR", errorCode: "#CALC!" };
      if (minR.val > maxR.val) return { status: "ERROR", errorCode: "#VALUE!" };
      if (whole && (!Number.isInteger(minR.val) || !Number.isInteger(maxR.val))) return { status: "ERROR", errorCode: "#VALUE!" };
      if (rows * cols > MAX_RANGE_CELLS) return { status: "UNSUPPORTED", reason: "RANDARRAY exceeds cap." };
      const out: EvalScalar[][] = [];
      for (let r = 0; r < rows; r++) {
        const row: EvalScalar[] = [];
        for (let c = 0; c < cols; c++) {
          row.push(
            whole
              ? minR.val + Math.floor(Math.random() * (maxR.val - minR.val + 1))
              : minR.val + Math.random() * (maxR.val - minR.val),
          );
        }
        out.push(row);
      }
      return { status: "OK", value: out[0]![0]!, matrix: out };
    }
    case "FORECAST.ETS":
    case "FORECAST.ETS.CONFINT":
    case "FORECAST.ETS.SEASONALITY":
    case "FORECAST.ETS.STAT":
    case "FORECAST.ETS.ADD":
    case "FORECAST.ETS.PI.ADD":
    case "FORECAST.ETS.STAT.ADD":
    case "FORECAST.ETS.MULT":
    case "FORECAST.ETS.PI.MULT":
    case "FORECAST.ETS.STAT.MULT": {
      return evaluateForecastEtsFamily(fn, args, ctx);
    }
    // --- v3.6.0: +20 Institutional Excel 365, Financial, Statistical & Complex Functions (455 -> 475 Canonical Functions!) ---
    // PERMUTA, DBCS, EUROCONVERT, GROUPBY, PIVOTBY, RAWSUBTRACT, ROUNDSIG, REGEX,
    // CHISQDIST, CHISQINV, ECMA.CEILING, CEILING.XCL, FLOOR.XCL, USDOLLAR, PHONETIC,
    // IMTANH, IMCOTH, IMASIN, IMACOS, IMATAN!
    case "PERMUTA": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      const nR = evaluateAst(args[0]!, ctx);
      if (nR.status !== "OK") return nR;
      const kR = evaluateAst(args[1]!, ctx);
      if (kR.status !== "OK") return kR;
      const n = Math.trunc(toArithNum(nR.value));
      const k = Math.trunc(toArithNum(kR.value));
      if (Number.isNaN(n) || Number.isNaN(k)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (n < 0 || k < 0) return { status: "ERROR", errorCode: "#NUM!" };
      const out = n === 0 && k === 0 ? 1 : Math.pow(n, k);
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "DBCS": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const r = evaluateAst(args[0]!, ctx);
      if (r.status !== "OK") return r;
      return { status: "OK", value: convertHalfwidthToFullwidth(toExcelText(r.value)) };
    }
    case "EUROCONVERT":
    case "EUROCONVERT_ADD": {
      if (args.length < 3 || args.length > 5) return { status: "ERROR", errorCode: "#VALUE!" };
      const nR = evaluateAst(args[0]!, ctx);
      if (nR.status !== "OK") return nR;
      const srcR = evaluateAst(args[1]!, ctx);
      if (srcR.status !== "OK") return srcR;
      const tgtR = evaluateAst(args[2]!, ctx);
      if (tgtR.status !== "OK") return tgtR;
      if (fn === "EUROCONVERT_ADD" && typeof nR.value === "boolean") {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const num = toArithNum(nR.value);
      if (Number.isNaN(num) || !Number.isFinite(num)) return { status: "ERROR", errorCode: "#VALUE!" };
      const src = toExcelText(srcR.value).trim().toUpperCase();
      const tgt = toExcelText(tgtR.value).trim().toUpperCase();
      let fullPrec = false;
      if (args[3] && args[3].kind !== "empty_arg") {
        const fp = evaluateAst(args[3]!, ctx);
        if (fp.status !== "OK") return fp;
        const fpFlag = toExcelBoolFlag(fp.value);
        if (fpFlag === null) return { status: "ERROR", errorCode: "#VALUE!" };
        fullPrec = fpFlag;
      }
      let triPrec: number | undefined;
      if (args[4] && args[4].kind !== "empty_arg") {
        const tp = evaluateAst(args[4]!, ctx);
        if (tp.status !== "OK") return tp;
        const rawTp = toArithNum(tp.value);
        if (Number.isNaN(rawTp)) return { status: "ERROR", errorCode: "#VALUE!" };
        if (!Number.isFinite(rawTp) || Math.trunc(rawTp) < 3) return { status: "ERROR", errorCode: "#VALUE!" };
        triPrec = Math.trunc(rawTp);
      }
      return evaluateEuroConvert(num, src, tgt, fullPrec, triPrec);
    }
    case "RAWSUBTRACT": {
      if (args.length < 2) return { status: "ERROR", errorCode: "#VALUE!" };
      const first = evaluateAst(args[0]!, ctx);
      if (first.status !== "OK") return first;
      let acc = toArithNum(first.value);
      if (Number.isNaN(acc)) return { status: "ERROR", errorCode: "#VALUE!" };
      for (let i = 1; i < args.length; i++) {
        const r = evaluateAst(args[i]!, ctx);
        if (r.status !== "OK") return r;
        const v = toArithNum(r.value);
        if (Number.isNaN(v)) return { status: "ERROR", errorCode: "#VALUE!" };
        acc -= v;
      }
      return Number.isFinite(acc) ? { status: "OK", value: acc } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "ROUNDSIG": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      const vR = evaluateAst(args[0]!, ctx);
      if (vR.status !== "OK") return vR;
      const dR = evaluateAst(args[1]!, ctx);
      if (dR.status !== "OK") return dR;
      const v = toArithNum(vR.value);
      const rawD = toArithNum(dR.value);
      if (Number.isNaN(v) || Number.isNaN(rawD)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(v) || !Number.isFinite(rawD)) return { status: "ERROR", errorCode: "#NUM!" };
      const d = Math.trunc(rawD);
      if (d < 1) return { status: "ERROR", errorCode: "#NUM!" };
      const out = roundSignificantDigits(v, d);
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "REGEX": {
      if (args.length < 2 || args.length > 4) return { status: "ERROR", errorCode: "#VALUE!" };
      const tR = evaluateAst(args[0]!, ctx);
      if (tR.status !== "OK") return tR;
      const pR = evaluateAst(args[1]!, ctx);
      if (pR.status !== "OK") return pR;
      const text = toExcelText(tR.value);
      const pat = toExcelText(pR.value);
      if (pat.length > 512 || text.length > 10_000 || isUnsafeRegexPattern(pat)) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const hasRepl = args[2] !== undefined && args[2]!.kind !== "empty_arg";
      let repl = "";
      if (hasRepl) {
        const rR = evaluateAst(args[2]!, ctx);
        if (rR.status !== "OK") return rR;
        repl = toExcelText(rR.value);
        if (repl.length > 2_000) return { status: "ERROR", errorCode: "#VALUE!" };
      }
      let replaceAll = false;
      let occurrence = 1;
      if (args[3] && args[3]!.kind !== "empty_arg") {
        const fR = evaluateAst(args[3]!, ctx);
        if (fR.status !== "OK") return fR;
        // RT26-15: Calc REGEX strictly accepts exact lowercase `"g"` ONLY when replacement is provided!
        if (typeof fR.value === "string") {
          if (fR.value === "g" && hasRepl) {
            replaceAll = true;
          } else {
            return { status: "ERROR", errorCode: "#VALUE!" };
          }
        } else {
          const n = Math.trunc(toArithNum(fR.value));
          if (Number.isNaN(n) || n < 0) return { status: "ERROR", errorCode: "#VALUE!" };
          occurrence = n;
        }
      }
      try {
        const re = new RegExp(pat, "gu");
        const matches: Array<{ index: number; len: number; groups: string[] }> = [];
        let m: RegExpExecArray | null;
        while ((m = re.exec(text)) !== null) {
          matches.push({ index: m.index, len: m[0]!.length, groups: Array.from(m, (g) => g ?? "") });
          if (!replaceAll && occurrence > 0 && matches.length >= occurrence) break;
          if (matches.length >= 10_000) return { status: "ERROR", errorCode: "#VALUE!" };
          if (m[0]!.length === 0) {
            // RT26-15: Advance by full Unicode code point (never split UTF-16 astral surrogate pairs!)
            const cp = text.codePointAt(re.lastIndex);
            re.lastIndex += cp !== undefined && cp > 0xffff ? 2 : 1;
          }
        }
        if (!hasRepl) {
          if (occurrence === 0) return { status: "OK", value: text };
          const hit = matches[occurrence - 1];
          return hit ? { status: "OK", value: hit.groups[0]! } : { status: "ERROR", errorCode: "#N/A" };
        }
        if (matches.length === 0) return { status: "OK", value: text };
        const expandRepl = (groups: string[]): string =>
          repl.replace(/\$(?:\$|0|[1-9]\d?)/g, (tok) => {
            if (tok === "$$") return "$";
            const idx = Number(tok.slice(1));
            return idx < groups.length ? (groups[idx] ?? "") : "";
          });
        if (replaceAll) {
          let out = "";
          let cur = 0;
          for (const h of matches) {
            out += text.slice(cur, h.index) + expandRepl(h.groups);
            if (out.length > 32_767) return { status: "ERROR", errorCode: "#VALUE!" };
            cur = h.index + h.len;
          }
          out += text.slice(cur);
          return out.length > 32_767 ? { status: "ERROR", errorCode: "#VALUE!" } : { status: "OK", value: out };
        }
        if (occurrence === 0) return { status: "OK", value: text };
        const hit = matches[occurrence - 1];
        if (!hit) return { status: "OK", value: text };
        const out = text.slice(0, hit.index) + expandRepl(hit.groups) + text.slice(hit.index + hit.len);
        return out.length > 32_767 ? { status: "ERROR", errorCode: "#VALUE!" } : { status: "OK", value: out };
      } catch {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
    }
    // RT26-19: LibreOffice Calc CEILING.XCL / FLOOR.XCL (rounds negative values with positive sig toward 0 / -inf per Calc spec) with finite guards & scaled tol!
    case "CEILING.XCL":
    case "FLOOR.XCL": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      const nR = evaluateAst(args[0]!, ctx);
      if (nR.status !== "OK") return nR;
      const sR = evaluateAst(args[1]!, ctx);
      if (sR.status !== "OK") return sR;
      const num = toArithNum(nR.value);
      const sig = toArithNum(sR.value);
      if (Number.isNaN(num) || Number.isNaN(sig)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(num) || !Number.isFinite(sig)) return { status: "ERROR", errorCode: "#NUM!" };
      if (num === 0) return { status: "OK", value: 0 };
      if (sig === 0) return fn === "FLOOR.XCL" ? { status: "ERROR", errorCode: "#DIV/0!" } : { status: "OK", value: 0 };
      if (num > 0 && sig < 0) return { status: "ERROR", errorCode: "#NUM!" };
      const q = num / sig;
      if (!Number.isFinite(q)) return { status: "ERROR", errorCode: "#NUM!" };
      const eps = 1e-14 * Math.max(1, Math.abs(q));
      const rounded =
        fn === "CEILING.XCL"
          ? num >= 0
            ? Math.ceil(q - eps) * sig
            : sig > 0
              ? -Math.floor(-q + eps) * sig
              : Math.ceil(q - eps) * sig
          : num >= 0
            ? Math.floor(q + eps) * sig
            : sig > 0
              ? -Math.ceil(-q - eps) * sig
              : Math.floor(q + eps) * sig;
      if (!Number.isFinite(rounded)) return { status: "ERROR", errorCode: "#NUM!" };
      return { status: "OK", value: rounded === 0 ? 0 : rounded };
    }
    case "PHONETIC": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      // RT26-22: Excel PHONETIC requires a cell/range reference (rejects literal non-references with #VALUE!)
      const refNode = resolveAstToRefNode(args[0]!, ctx, ctx._refDepth);
      if (!refNode) return { status: "ERROR", errorCode: "#VALUE!" };
      const gm = getRangeMatrix(args[0]!, ctx);
      if (gm.status !== "OK") return gm;
      let out = "";
      for (const row of gm.matrix) {
        for (const cell of row) {
          if (typeof cell === "string") out += cell;
        }
      }
      return { status: "OK", value: out };
    }
    case "IMTANH":
    case "IMTANH_ADD":
    case "LEGACY.IMTANH":
    case "IMCOTH":
    case "IMCOTH_ADD":
    case "LEGACY.IMCOTH":
    case "IMASIN":
    case "IMASIN_ADD":
    case "LEGACY.IMASIN":
    case "IMACOS":
    case "IMACOS_ADD":
    case "LEGACY.IMACOS":
    case "IMATAN":
    case "IMATAN_ADD":
    case "LEGACY.IMATAN":
    case "IMASINH":
    case "IMASINH_ADD":
    case "LEGACY.IMASINH":
    case "IMACOSH":
    case "IMACOSH_ADD":
    case "LEGACY.IMACOSH":
    case "IMATANH":
    case "IMATANH_ADD":
    case "LEGACY.IMATANH": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn.startsWith("LEGACY.") && (args[0]!.kind === "empty_arg" || (args[1] && args[1].kind === "empty_arg"))) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      const z = parseExcelComplex(r0.value);
      if (!z.ok) return { status: "ERROR", errorCode: z.errorCode };
      const baseFn = fn.startsWith("LEGACY.") ? fn.slice(7) : fn.endsWith("_ADD") ? fn.slice(0, -4) : fn;
      return evaluateExtendedComplexUnary(baseFn, z.re, z.im, z.suffix ?? "i");
    }
    case "IMLOG":
    case "IMLOG_ADD":
    case "LEGACY.IMLOG": {
      // v3.7.0: General base-b complex logarithm IMLOG(inumber, [base]) (defaults to base 10 like Excel LOG!)
      if (args.length < 1 || args.length > 2) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "LEGACY.IMLOG" && args[0]!.kind === "empty_arg") return { status: "ERROR", errorCode: "#VALUE!" };
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      const z = parseExcelComplex(r0.value);
      if (!z.ok) return { status: "ERROR", errorCode: z.errorCode };
      let base = 10;
      if (args.length === 2 && args[1]!.kind !== "empty_arg") {
        const bR = evaluateAst(args[1]!, ctx);
        if (bR.status !== "OK") return bR;
        // RT65-04: Reject boolean base consistently with args[0]!
        if (typeof bR.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        const bVal = toArithNum(bR.value);
        if (Number.isNaN(bVal)) return { status: "ERROR", errorCode: "#VALUE!" };
        if (!Number.isFinite(bVal) || bVal <= 0 || bVal === 1) return { status: "ERROR", errorCode: "#NUM!" };
        base = bVal;
      }
      if (z.re === 0 && z.im === 0) return { status: "ERROR", errorCode: "#NUM!" };
      const maxAbs = Math.max(Math.abs(z.re), Math.abs(z.im));
      const logMod =
        maxAbs > 1e150 || (maxAbs > 0 && maxAbs < 1e-150)
          ? Math.log(maxAbs) + Math.log(Math.hypot(z.re / maxAbs, z.im / maxAbs))
          : Math.log(Math.hypot(z.re, z.im));
      const arg = Math.atan2(z.im, z.re);
      const lnBase = Math.log(base);
      const re = logMod / lnBase;
      const im = arg / lnBase;
      if (!Number.isFinite(re) || !Number.isFinite(im)) return { status: "ERROR", errorCode: "#NUM!" };
      return { status: "OK", value: formatExcelComplex(re, im, z.suffix ?? "i") };
    }
    case "BAHTTEXT": {
      // v3.7.0: Official Microsoft Excel & LibreOffice Calc Thai Baht currency text converter!
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      const n = toArithNum(r0.value);
      if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(n) || Math.abs(n) >= 1e14) return { status: "ERROR", errorCode: "#NUM!" };
      return { status: "OK", value: formatThaiBahtText(n) };
    }
    case "NUMBERSTRING": {
      // v3.7.0: Official Excel / Lotus / Calc CJK financial numeral converter (type 1=lowercase, 2=accounting uppercase, 3=digit-by-digit)
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      const vR = evaluateAst(args[0]!, ctx);
      if (vR.status !== "OK") return vR;
      const tR = evaluateAst(args[1]!, ctx);
      if (tR.status !== "OK") return tR;
      const v = toArithNum(vR.value);
      const t = toArithNum(tR.value);
      if (Number.isNaN(v) || Number.isNaN(t)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(v) || v < 0 || v >= 1e12) return { status: "ERROR", errorCode: "#NUM!" };
      const mode = Math.trunc(t);
      if (mode < 1 || mode > 3) return { status: "ERROR", errorCode: "#VALUE!" };
      return { status: "OK", value: formatChineseNumberString(Math.floor(v), mode as 1 | 2 | 3) };
    }
    case "OPT_PROB_INMONEY":
    case "OPT_PROB_HIT":
    case "OPT_TOUCH":
    case "OPT_BARRIER": {
      return evaluateBlackScholesExoticOption(fn, args, ctx);
    }
    // --- v3.8.0: +15 Canonical Institutional Functions (485 -> SMASHED 500 CANONICAL EXCEL/CALC/SHEETS FUNCTIONS!!) ---
    case "B": {
      // ODF / Calc binomial range probability B(trials, SP, T [, T2]) === BINOM.DIST.RANGE
      if (args.length < 3 || args.length > 4) return { status: "ERROR", errorCode: "#VALUE!" };
      const evals = args.map((a) => evaluateAst(a, ctx));
      for (const r of evals) if (r.status !== "OK") return r;
      const rawN = toArithNum(evals[0]!.value);
      const p = toArithNum(evals[1]!.value);
      const rawS1 = toArithNum(evals[2]!.value);
      const rawS2 = args[3] && args[3].kind !== "empty_arg" ? toArithNum(evals[3]!.value) : rawS1;
      if ([rawN, p, rawS1, rawS2].some((v) => Number.isNaN(v))) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(rawN) || !Number.isFinite(p) || !Number.isFinite(rawS1) || !Number.isFinite(rawS2)) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      // RT28-10: Reject negative fractional values in (-1, 0) BEFORE Math.trunc!
      if (rawN < 0 || rawS1 < 0 || rawS2 < 0) return { status: "ERROR", errorCode: "#NUM!" };
      const n = Math.trunc(rawN);
      const s1 = Math.trunc(rawS1);
      const s2 = Math.trunc(rawS2);
      if (n < 0 || p < 0 || p > 1 || s1 < 0 || s2 < 0 || s1 > n || s2 > n || s2 < s1) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      if (n > 100_000) return { status: "UNSUPPORTED", reason: "B() trials > 100,000 cap." };
      let sum = 0;
      const logN = gammaLnLanczos(n + 1);
      for (let k = s1; k <= s2; k++) {
        if (p === 0) sum += k === 0 ? 1 : 0;
        else if (p === 1) sum += k === n ? 1 : 0;
        else {
          const lp = logN - gammaLnLanczos(k + 1) - gammaLnLanczos(n - k + 1) + k * Math.log(p) + (n - k) * Math.log1p(-p);
          sum += Math.exp(lp);
        }
      }
      return { status: "OK", value: Math.min(1, Math.max(0, sum)) };
    }
    case "ISLEAPYEAR":
    case "DAYSINMONTH":
    case "DAYSINYEAR":
    case "WEEKSINYEAR": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      const ser = parseExcelDateArg(r0.value);
      if (Number.isNaN(ser)) return { status: "ERROR", errorCode: "#VALUE!" };
      const ymd = excelSerialToYmd(ser);
      if (!ymd || ymd.y < 1900) return { status: "ERROR", errorCode: "#NUM!" };
      const gregLeap = (ymd.y % 4 === 0 && ymd.y % 100 !== 0) || ymd.y % 400 === 0;
      if (fn === "ISLEAPYEAR") return { status: "OK", value: gregLeap };
      if (fn === "DAYSINYEAR") return { status: "OK", value: gregLeap ? 366 : 365 };
      if (fn === "DAYSINMONTH") {
        const md = [31, gregLeap ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
        return { status: "OK", value: md[ymd.m - 1]! };
      }
      // WEEKSINYEAR: ISO-8601 week count (53 iff Jan 1 is Thursday, or leap year with Jan 1 Wednesday!)
      const jan1Dow = new Date(Date.UTC(ymd.y, 0, 1)).getUTCDay(); // 0=Sun..4=Thu
      return { status: "OK", value: jan1Dow === 4 || (gregLeap && jan1Dow === 3) ? 53 : 52 };
    }
    case "WEEKS":
    case "MONTHS":
    case "YEARS": {
      if (args.length !== 3) return { status: "ERROR", errorCode: "#VALUE!" };
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      const r1 = evaluateAst(args[1]!, ctx);
      if (r1.status !== "OK") return r1;
      const r2 = evaluateAst(args[2]!, ctx);
      if (r2.status !== "OK") return r2;
      const s0 = parseExcelDateArg(r0.value);
      const s1 = parseExcelDateArg(r1.value);
      const tp = toArithNum(r2.value);
      if (Number.isNaN(s0) || Number.isNaN(s1) || Number.isNaN(tp)) return { status: "ERROR", errorCode: "#VALUE!" };
      const y0 = excelSerialToYmd(s0);
      const y1 = excelSerialToYmd(s1);
      if (!y0 || !y1) return { status: "ERROR", errorCode: "#NUM!" };
      const mode = Math.trunc(tp);
      if (mode !== 0 && mode !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      if (fn === "WEEKS") {
        const d0 = Math.trunc(s0);
        const d1 = Math.trunc(s1);
        if (mode === 0) return { status: "OK", value: Math.trunc((d1 - d0) / 7) };
        // RT28-09: Shift pre-1900-03-01 Excel serials (+1) so Monday-aligned calendar weeks match Gregorian & LibreOffice Calc!
        const adj0 = d0 < 60 ? d0 + 1 : d0;
        const adj1 = d1 < 60 ? d1 + 1 : d1;
        const mon0 = Math.floor((adj0 - 2) / 7);
        const mon1 = Math.floor((adj1 - 2) / 7);
        return { status: "OK", value: mon1 - mon0 };
      }
      if (fn === "MONTHS") {
        const calDiff = (y1.y - y0.y) * 12 + (y1.m - y0.m);
        if (mode === 1) return { status: "OK", value: calDiff };
        if (s1 >= s0) return { status: "OK", value: calDiff - (y1.d < y0.d ? 1 : 0) };
        return { status: "OK", value: calDiff + (y1.d > y0.d ? 1 : 0) };
      }
      // YEARS
      const yDiff = y1.y - y0.y;
      if (mode === 1) return { status: "OK", value: yDiff };
      if (s1 >= s0) {
        const beforeAnniv = y1.m < y0.m || (y1.m === y0.m && y1.d < y0.d);
        return { status: "OK", value: yDiff - (beforeAnniv ? 1 : 0) };
      }
      const afterAnniv = y1.m > y0.m || (y1.m === y0.m && y1.d > y0.d);
      return { status: "OK", value: yDiff + (afterAnniv ? 1 : 0) };
    }
    case "EASTERSUNDAY": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      const yrRaw = toArithNum(r0.value);
      if (Number.isNaN(yrRaw)) return { status: "ERROR", errorCode: "#VALUE!" };
      const Y = Math.trunc(yrRaw);
      if (!Number.isFinite(Y) || Y < 1900 || Y > 9956) return { status: "ERROR", errorCode: "#NUM!" };
      // Meeus / Jones / Butcher Anonymous Gregorian Computus algorithm (exact 1900..9956!)
      const a = Y % 19;
      const b = Math.floor(Y / 100);
      const c = Y % 100;
      const d = Math.floor(b / 4);
      const e = b % 4;
      const f = Math.floor((b + 8) / 25);
      const g = Math.floor((b - f + 1) / 3);
      const h = (19 * a + b - d - g + 15) % 30;
      const i = Math.floor(c / 4);
      const k = c % 4;
      const l = (32 + 2 * e + 2 * i - h - k) % 7;
      const m = Math.floor((a + 11 * h + 22 * l) / 451);
      const month = Math.floor((h + l - 7 * m + 114) / 31);
      const day = ((h + l - 7 * m + 114) % 31) + 1;
      const ser = ymdToExcelSerial(Y, month, day);
      return ser === null ? { status: "ERROR", errorCode: "#NUM!" } : { status: "OK", value: ser };
    }
    case "ROT13": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      const txt = toExcelText(r0.value);
      const out = txt.replace(/[A-Za-z]/g, (ch) => {
        const base = ch <= "Z" ? 65 : 97;
        return String.fromCharCode(((ch.charCodeAt(0) - base + 13) % 26) + base);
      });
      return { status: "OK", value: out };
    }
    case "OPT_BS":
    case "OPT_BS_GREEKS": {
      return evaluateBlackScholesVanillaAndGreeks(fn, args, ctx);
    }
    case "COLOR": {
      if (args.length < 3 || args.length > 4) return { status: "ERROR", errorCode: "#VALUE!" };
      const vals: number[] = [];
      for (let i = 0; i < args.length; i++) {
        if (args[i]!.kind === "empty_arg") {
          vals.push(0);
          continue;
        }
        const r = evaluateAst(args[i]!, ctx);
        if (r.status !== "OK") return r;
        const n = toArithNum(r.value);
        if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
        // RT28-10: Reject negative fractional values in (-1, 0) BEFORE Math.trunc!
        if (!Number.isFinite(n) || n < 0) return { status: "ERROR", errorCode: "#NUM!" };
        const t = Math.trunc(n);
        if (t > 255) return { status: "ERROR", errorCode: "#NUM!" };
        vals.push(t);
      }
      const rC = vals[0]!;
      const gC = vals[1]!;
      const bC = vals[2]!;
      const aC = vals[3] ?? 0;
      return { status: "OK", value: aC * 16_777_216 + rC * 65_536 + gC * 256 + bC };
    }
    case "TO_TEXT": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      return { status: "OK", value: toExcelText(r0.value) };
    }
    case "TO_PURE_NUMBER": {
      // RT28-06: Strict currency/accounting/percent/EU-decimal/date parser (rejects bare "%", 0x/0b/0o radix literals, malformed grouping!)
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      if (typeof r0.value === "number") return { status: "OK", value: r0.value };
      if (typeof r0.value === "boolean") return { status: "OK", value: r0.value ? 1 : 0 };
      if (r0.value === null || r0.value === undefined) return { status: "OK", value: 0 };
      const raw = String(r0.value).trim();
      if (!raw) return { status: "ERROR", errorCode: "#VALUE!" };

      let s = raw;
      let neg = false;
      // Optional accounting parens `($1,250.50)` or `(1,250.50)`
      if (s.startsWith("(") && s.endsWith(")")) {
        neg = true;
        s = s.slice(1, -1).trim();
      }
      // Optional sign BEFORE currency (`-$1,250.50`) or AFTER currency (`$-1,250.50`), rejecting double signs!
      let seenSign = false;
      if (s.startsWith("-") || s.startsWith("+")) {
        if (neg) return { status: "ERROR", errorCode: "#VALUE!" };
        if (s.startsWith("-")) neg = true;
        seenSign = true;
        s = s.slice(1).trim();
      }
      if (/^[$€£¥]/.test(s)) {
        s = s.slice(1).trim();
        if (s.startsWith("-") || s.startsWith("+")) {
          if (seenSign || neg) return { status: "ERROR", errorCode: "#VALUE!" };
          if (s.startsWith("-")) neg = true;
          s = s.slice(1).trim();
        }
      }
      let isPct = false;
      if (s.endsWith("%")) {
        isPct = true;
        s = s.slice(0, -1).trim();
      }
      if (s.length > 0) {
        // Strict US decimal/grouped OR EU decimal-comma (`1.234,56`) OR scientific — NEVER JS `0x`/`0b`/`0o` or malformed `1,2,3`!
        let normalized: string | null = null;
        if (/^(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(s) || /^\.\d+(?:[eE][+-]?\d+)?$/.test(s)) {
          normalized = s.replace(/,/g, "");
        } else if (/^(?:\d{1,3}(?:\.\d{3})+|\d+),\d+$/.test(s)) {
          // EU format `1.234,56` -> `1234.56`
          normalized = s.replace(/\./g, "").replace(",", ".");
        }
        if (normalized !== null) {
          const n = Number(normalized);
          if (Number.isFinite(n)) {
            const out = (neg ? -n : n) / (isPct ? 100 : 1);
            return { status: "OK", value: out === 0 ? 0 : out };
          }
        }
      }
      const dt = parseExcelDateValueString(raw);
      if (dt !== null) return { status: "OK", value: dt };
      return { status: "ERROR", errorCode: "#VALUE!" };
    }
    // --- v3.9.0: +10 Canonical Institutional & Google Sheets Coercion / Array / Predicate Functions (500 -> 510!) ---
    // TO_PERCENT, TO_DOLLARS, TO_DATE, ISBETWEEN, JOIN, SPLIT, FLATTEN, ARRAY_CONSTRAIN, REGEXMATCH, ISURL
    case "TO_PERCENT":
    case "TO_DOLLARS": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      if (typeof r0.value === "number") return { status: "OK", value: r0.value };
      if (typeof r0.value === "boolean") return { status: "OK", value: r0.value ? 1 : 0 };
      if (r0.value === null || r0.value === undefined) return { status: "OK", value: 0 };
      const raw = String(r0.value);
      const trimmed = raw.trim();
      if (!trimmed) return { status: "OK", value: raw };
      let s = trimmed;
      let neg = false;
      if (s.startsWith("(") && s.endsWith(")")) {
        neg = true;
        s = s.slice(1, -1).trim();
      }
      let seenSign = false;
      if (s.startsWith("-") || s.startsWith("+")) {
        if (neg) return { status: "OK", value: raw };
        if (s.startsWith("-")) neg = true;
        seenSign = true;
        s = s.slice(1).trim();
      }
      if (/^[$€£¥]/.test(s)) {
        s = s.slice(1).trim();
        if (s.startsWith("-") || s.startsWith("+")) {
          if (seenSign || neg) return { status: "OK", value: raw };
          if (s.startsWith("-")) neg = true;
          s = s.slice(1).trim();
        }
      }
      let isPct = false;
      if (s.endsWith("%")) {
        isPct = true;
        s = s.slice(0, -1).trim();
      }
      let normalized: string | null = null;
      if (/^(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(s) || /^\.\d+(?:[eE][+-]?\d+)?$/.test(s)) {
        normalized = s.replace(/,/g, "");
      } else if (/^(?:\d{1,3}(?:\.\d{3})+|\d+),\d+$/.test(s)) {
        normalized = s.replace(/\./g, "").replace(",", ".");
      }
      if (normalized !== null) {
        const n = Number(normalized);
        if (Number.isFinite(n)) {
          const out = (neg ? -n : n) / (isPct ? 100 : 1);
          return { status: "OK", value: out === 0 ? 0 : out };
        }
      }
      return { status: "OK", value: raw };
    }
    case "TO_DATE": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status !== "OK") return r0;
      if (typeof r0.value === "number") return Number.isFinite(r0.value) ? { status: "OK", value: r0.value } : { status: "ERROR", errorCode: "#NUM!" };
      if (typeof r0.value === "boolean") return { status: "OK", value: r0.value ? 1 : 0 };
      if (r0.value === null || r0.value === undefined) return { status: "OK", value: 0 };
      const raw = String(r0.value);
      // RT29-15: Preserve parsed time fraction on date-time strings (`"2025-07-01 12:00:00"` -> `45839.5`)!
      const dt = parseExcelDateTimeValueString(raw.trim());
      if (dt !== null) return { status: "OK", value: dt };
      return { status: "OK", value: raw };
    }
    case "ISBETWEEN": {
      if (args.length < 3 || args.length > 5) return { status: "ERROR", errorCode: "#VALUE!" };
      const vR = evaluateAst(args[0]!, ctx);
      if (vR.status !== "OK") return vR;
      const loR = evaluateAst(args[1]!, ctx);
      if (loR.status !== "OK") return loR;
      const hiR = evaluateAst(args[2]!, ctx);
      if (hiR.status !== "OK") return hiR;
      let loInc = true;
      if (args[3] && args[3].kind !== "empty_arg") {
        const r3 = evaluateAst(args[3]!, ctx);
        if (r3.status !== "OK") return r3;
        const b = toExcelBoolFlag(r3.value);
        if (b === null) return { status: "ERROR", errorCode: "#VALUE!" };
        loInc = b;
      }
      let hiInc = true;
      if (args[4] && args[4].kind !== "empty_arg") {
        const r4 = evaluateAst(args[4]!, ctx);
        if (r4.status !== "OK") return r4;
        const b = toExcelBoolFlag(r4.value);
        if (b === null) return { status: "ERROR", errorCode: "#VALUE!" };
        hiInc = b;
      }
      const v = vR.value ?? 0;
      const lo = loR.value ?? 0;
      const hi = hiR.value ?? 0;
      if (excelCompareScalars(lo, hi) > 0) return { status: "OK", value: false };
      const cLo = excelCompareScalars(v, lo);
      const cHi = excelCompareScalars(v, hi);
      return { status: "OK", value: (loInc ? cLo >= 0 : cLo > 0) && (hiInc ? cHi <= 0 : cHi < 0) };
    }
    case "JOIN": {
      if (args.length < 2) return { status: "ERROR", errorCode: "#VALUE!" };
      const dR = evaluateAst(args[0]!, ctx);
      if (dR.status !== "OK") return dR;
      const delim = toExcelText(dR.value);
      const parts: string[] = [];
      let totalLen = 0;
      for (let i = 1; i < args.length; i++) {
        const gm = getRangeMatrix(args[i]!, ctx, { allowErrors: false });
        if (gm.status !== "OK") return gm;
        for (const row of gm.matrix) {
          for (const cell of row) {
            const s = toExcelText(cell);
            // RT29-15: Only add delimiter length when joining subsequent elements (no off-by-one on 1-element JOIN)!
            totalLen += s.length + (parts.length > 0 ? delim.length : 0);
            if (totalLen > 1_000_000) return { status: "ERROR", errorCode: "#VALUE!" };
            parts.push(s);
          }
        }
      }
      return { status: "OK", value: parts.join(delim) };
    }
    case "SPLIT": {
      if (args.length < 2 || args.length > 4) return { status: "ERROR", errorCode: "#VALUE!" };
      const tR = evaluateAst(args[0]!, ctx);
      if (tR.status !== "OK") return tR;
      const dR = evaluateAst(args[1]!, ctx);
      if (dR.status !== "OK") return dR;
      const text = toExcelText(tR.value);
      const delim = toExcelText(dR.value);
      if (text.length === 0 || delim.length === 0) return { status: "ERROR", errorCode: "#VALUE!" };
      let splitByEach = true;
      if (args[2] && args[2].kind !== "empty_arg") {
        const r2 = evaluateAst(args[2]!, ctx);
        if (r2.status !== "OK") return r2;
        const b = toExcelBoolFlag(r2.value);
        if (b === null) return { status: "ERROR", errorCode: "#VALUE!" };
        splitByEach = b;
      }
      let removeEmpty = true;
      if (args[3] && args[3].kind !== "empty_arg") {
        const r3 = evaluateAst(args[3]!, ctx);
        if (r3.status !== "OK") return r3;
        const b = toExcelBoolFlag(r3.value);
        if (b === null) return { status: "ERROR", errorCode: "#VALUE!" };
        removeEmpty = b;
      }
      let rawParts: string[];
      if (splitByEach) {
        const delims = new Set(Array.from(delim));
        rawParts = [];
        let cur = "";
        for (const ch of text) {
          if (delims.has(ch)) {
            rawParts.push(cur);
            cur = "";
          } else {
            cur += ch;
          }
        }
        rawParts.push(cur);
      } else {
        rawParts = text.split(delim);
      }
      const parts = removeEmpty ? rawParts.filter((p) => p.length > 0) : rawParts;
      if (parts.length === 0) return { status: "ERROR", errorCode: "#VALUE!" };
      if (parts.length > MAX_RANGE_CELLS) return { status: "UNSUPPORTED", reason: "SPLIT exceeds safety cell cap." };
      return { status: "OK", value: parts[0]!, matrix: [parts] };
    }
    case "FLATTEN": {
      if (args.length < 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const out: EvalScalar[][] = [];
      const matrixErrors: Record<string, string> = {};
      for (let i = 0; i < args.length; i++) {
        const gm = getRangeMatrix(args[i]!, ctx, { allowErrors: true });
        if (gm.status !== "OK") return gm;
        for (let r = 0; r < gm.matrix.length; r++) {
          for (let c = 0; c < gm.matrix[r]!.length; c++) {
            if (out.length >= MAX_RANGE_CELLS) return { status: "UNSUPPORTED", reason: "FLATTEN exceeds safety cell cap." };
            const err = gm.matrixErrors?.[`${r},${c}`];
            if (err) {
              matrixErrors[`${out.length},0`] = err;
              out.push([null]);
            } else {
              out.push([gm.matrix[r]![c] ?? null]);
            }
          }
        }
      }
      if (out.length === 0) return { status: "ERROR", errorCode: "#N/A" };
      // RT29-02: Propagate 1x1 cell error directly so scalar evaluation never swallows #DIV/0! / #REF!
      if (out.length === 1 && matrixErrors["0,0"]) {
        return { status: "ERROR", errorCode: matrixErrors["0,0"]! };
      }
      return {
        status: "OK",
        value: out[0]![0]!,
        matrix: out,
        matrixErrors: Object.keys(matrixErrors).length > 0 ? matrixErrors : undefined,
      };
    }
    case "ARRAY_CONSTRAIN": {
      if (args.length !== 3) return { status: "ERROR", errorCode: "#VALUE!" };
      const gm = getRangeMatrix(args[0]!, ctx, { allowErrors: true });
      if (gm.status !== "OK") return gm;
      const rR = evaluateAst(args[1]!, ctx);
      if (rR.status !== "OK") return rR;
      const cR = evaluateAst(args[2]!, ctx);
      if (cR.status !== "OK") return cR;
      const rawR = toArithNum(rR.value);
      const rawC = toArithNum(cR.value);
      if (Number.isNaN(rawR) || Number.isNaN(rawC)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(rawR) || !Number.isFinite(rawC) || rawR < 1 || rawC < 1) {
        return { status: "ERROR", errorCode: "#NUM!" };
      }
      const maxR = Math.min(gm.matrix.length, Math.trunc(rawR));
      const maxC = Math.min(gm.matrix[0]?.length ?? 0, Math.trunc(rawC));
      if (maxR < 1 || maxC < 1) return { status: "ERROR", errorCode: "#REF!" };
      const out: EvalScalar[][] = [];
      const matrixErrors: Record<string, string> = {};
      for (let r = 0; r < maxR; r++) {
        const row: EvalScalar[] = [];
        for (let c = 0; c < maxC; c++) {
          const err = gm.matrixErrors?.[`${r},${c}`];
          if (err) {
            matrixErrors[`${r},${c}`] = err;
            row.push(null);
          } else {
            row.push(gm.matrix[r]![c] ?? null);
          }
        }
        out.push(row);
      }
      if (maxR === 1 && maxC === 1 && matrixErrors["0,0"]) {
        return { status: "ERROR", errorCode: matrixErrors["0,0"]! };
      }
      return {
        status: "OK",
        value: out[0]![0]!,
        matrix: out,
        matrixErrors: Object.keys(matrixErrors).length > 0 ? matrixErrors : undefined,
      };
    }
    case "REGEXMATCH": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      const tRes = evaluateAst(args[0]!, ctx);
      if (tRes.status !== "OK") return tRes;
      const pRes = evaluateAst(args[1]!, ctx);
      if (pRes.status !== "OK") return pRes;
      const text = toExcelText(tRes.value);
      const pat = toExcelText(pRes.value);
      if (pat.length > 512 || text.length > 10_000 || isUnsafeRegexPattern(pat)) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      try {
        // RT29-15: Only enable `"u"` when Unicode escapes/properties are used so RE2-valid identity escapes (`\-`, `\/`, `\_`) succeed!
        const needsUnicode = /\\[pPu]\{/.test(pat);
        const re = new RegExp(pat, needsUnicode ? "u" : "");
        return { status: "OK", value: re.test(text) };
      } catch {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
    }
    case "ISURL": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const r0 = evaluateAst(args[0]!, ctx);
      if (r0.status === "UNSUPPORTED") return r0;
      if (r0.status === "ERROR") return { status: "OK", value: false };
      if (typeof r0.value !== "string") return { status: "OK", value: false };
      const s = r0.value.trim();
      if (!s || s.length > 2048 || /\s/.test(s)) return { status: "OK", value: false };
      // RT29-14: Strict RFC host/IPv4/IPv6/port/TLD/mailto validation!
      const isValidPort = (portStr?: string): boolean => {
        if (!portStr) return true;
        const p = Number(portStr);
        return Number.isInteger(p) && p >= 1 && p <= 65535;
      };
      const isValidIpv4 = (h: string): boolean => {
        const m = /^(\d{1,3})\.(\d{1,3})\.(\d{1,3})\.(\d{1,3})$/.exec(h);
        if (!m) return false;
        return m.slice(1).every((oct) => {
          const n = Number(oct);
          return n >= 0 && n <= 255 && String(n) === oct;
        });
      };
      const isValidIpv6 = (h: string): boolean => {
        if (!h.startsWith("[") || !h.endsWith("]")) return false;
        const inner = h.slice(1, -1);
        if (!inner || !/^[0-9a-fA-F:.]+$/.test(inner)) return false;
        const dCol = inner.split("::");
        if (dCol.length > 2) return false;
        const parts = inner.split(":").filter((p) => p.length > 0);
        if (dCol.length === 1 && parts.length !== 8) return false;
        if (dCol.length === 2 && parts.length > 7) return false;
        return parts.every((p) => /^[0-9a-fA-F]{1,4}$/.test(p));
      };
      const isValidDomain = (h: string): boolean => {
        if (h.toLowerCase() === "localhost") return true;
        const labels = h.split(".");
        if (labels.length < 2) return false;
        const tld = labels[labels.length - 1]!;
        if (!/^(?:[a-z]{2,63}|xn--[a-z0-9-]{2,59})$/i.test(tld)) return false;
        return labels.every((lbl) => /^[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?$/i.test(lbl));
      };
      const mailM = /^mailto:([^\s@]+)@([^\s@]+)$/i.exec(s);
      if (mailM) {
        return { status: "OK", value: !mailM[1]!.includes("..") && isValidDomain(mailM[2]!) };
      }
      const schemeM = /^(?:https?|ftp):\/\/(\[[^\]]+\]|[^/?#:]+)(?::(\d+))?(?:[/?#][^\s]*)?$/i.exec(s);
      if (schemeM) {
        const host = schemeM[1]!;
        const port = schemeM[2];
        if (!isValidPort(port)) return { status: "OK", value: false };
        return { status: "OK", value: isValidIpv6(host) || isValidIpv4(host) || isValidDomain(host) };
      }
      const wwwM = /^(www\.[^/?#:]+)(?::(\d+))?(?:[/?#][^\s]*)?$/i.exec(s);
      if (wwwM) {
        return { status: "OK", value: isValidPort(wwwM[2]) && isValidDomain(wwwM[1]!) };
      }
      return { status: "OK", value: false };
    }
    // --- v4.0.0 (RT30-17 hardened): +10 Canonical Functional Arithmetic & Comparison Operator Functions (510 -> 520!) ---
    // ADD, MINUS, MULTIPLY, DIVIDE, GT, GTE, LT, LTE, EQ, NE (with LAMBDA rejection + 2D dynamic-array broadcasting!)
    case "ADD":
    case "MINUS":
    case "MULTIPLY":
    case "DIVIDE":
    case "GT":
    case "GTE":
    case "LT":
    case "LTE":
    case "EQ":
    case "NE": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      const evalBinArg = (node: ExprNode): EvalResult => {
        if (node.kind !== "range") return evaluateAst(node, ctx);
        const gm = getRangeMatrix(node, ctx, { allowErrors: true });
        if (gm.status !== "OK") return gm;
        return { status: "OK", value: gm.matrix[0]?.[0] ?? null, matrix: gm.matrix, matrixErrors: gm.matrixErrors };
      };
      const aR = evalBinArg(args[0]!);
      if (aR.status !== "OK") return aR;
      const bR = evalBinArg(args[1]!);
      if (bR.status !== "OK") return bR;
      if (aR.lambda || bR.lambda) return { status: "ERROR", errorCode: "#VALUE!" };
      const isArith = fn === "ADD" || fn === "MINUS" || fn === "MULTIPLY" || fn === "DIVIDE";
      const evalPair = (av: EvalScalar, bv: EvalScalar): EvalResult => {
        if (isArith) {
          const a = toArithNum(av);
          const b = toArithNum(bv);
          if (Number.isNaN(a) || Number.isNaN(b)) return { status: "ERROR", errorCode: "#VALUE!" };
          if (fn === "DIVIDE" && b === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
          const out = fn === "ADD" ? a + b : fn === "MINUS" ? a - b : fn === "MULTIPLY" ? a * b : a / b;
          return Number.isFinite(out) ? { status: "OK", value: out === 0 ? 0 : out } : { status: "ERROR", errorCode: "#NUM!" };
        }
        const lhs: EvalScalar = av === null ? (typeof bv === "string" ? "" : typeof bv === "boolean" ? false : 0) : av;
        const rhs: EvalScalar = bv === null ? (typeof av === "string" ? "" : typeof av === "boolean" ? false : 0) : bv;
        const cmp = excelCompareScalars(lhs, rhs);
        const res =
          fn === "GT" ? cmp > 0 : fn === "GTE" ? cmp >= 0 : fn === "LT" ? cmp < 0 : fn === "LTE" ? cmp <= 0 : fn === "EQ" ? cmp === 0 : cmp !== 0;
        return { status: "OK", value: res };
      };
      if (!aR.matrix && !bR.matrix) {
        return evalPair(aR.value ?? null, bR.value ?? null);
      }
      const mA = aR.matrix ?? [[aR.value ?? null]];
      const mB = bR.matrix ?? [[bR.value ?? null]];
      const rA = mA.length;
      const cA = mA[0]?.length ?? 1;
      const rB = mB.length;
      const cB = mB[0]?.length ?? 1;
      const nR = Math.max(rA, rB);
      const nC = Math.max(cA, cB);
      if (nR * nC > MAX_RANGE_CELLS) return { status: "UNSUPPORTED", reason: `${fn} exceeds safety cell cap.` };
      const out: EvalScalar[][] = [];
      const matrixErrors: Record<string, string> = {};
      for (let r = 0; r < nR; r++) {
        const row: EvalScalar[] = [];
        for (let c = 0; c < nC; c++) {
          const aRowIdx = rA === 1 ? 0 : r;
          const aColIdx = cA === 1 ? 0 : c;
          const bRowIdx = rB === 1 ? 0 : r;
          const bColIdx = cB === 1 ? 0 : c;
          if (aRowIdx >= rA || aColIdx >= cA || bRowIdx >= rB || bColIdx >= cB) {
            matrixErrors[`${r},${c}`] = "#N/A";
            row.push(null);
            continue;
          }
          const eA = aR.matrixErrors?.[`${aRowIdx},${aColIdx}`];
          const eB = bR.matrixErrors?.[`${bRowIdx},${bColIdx}`];
          if (eA || eB) {
            matrixErrors[`${r},${c}`] = eA ?? eB!;
            row.push(null);
            continue;
          }
          const res = evalPair(mA[aRowIdx]![aColIdx] ?? null, mB[bRowIdx]![bColIdx] ?? null);
          if (res.status === "ERROR") {
            matrixErrors[`${r},${c}`] = res.errorCode ?? "#VALUE!";
            row.push(null);
          } else {
            row.push(res.value ?? null);
          }
        }
        out.push(row);
      }
      if (nR === 1 && nC === 1 && matrixErrors["0,0"]) {
        return { status: "ERROR", errorCode: matrixErrors["0,0"]! };
      }
      return {
        status: "OK",
        value: out[0]![0]!,
        matrix: out,
        matrixErrors: Object.keys(matrixErrors).length > 0 ? matrixErrors : undefined,
      };
    }
    // --- v4.1.0 (RT31-08..RT31-12, RT31-17 hardened): +10 Canonical Financial, Analytics & Sheets Operator Functions (520 -> 530!) ---
    // POW, UMINUS, UPLUS, UNARY_PERCENT, AVERAGE.WEIGHTED, COUNTUNIQUE, COUNTUNIQUEIFS, ISDATE, PERCENTIF, SORTN
    case "POW": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      // RT31-09: Use getRangeMatrix when argument is a direct range so `=POW(A2:A3, 2)` works!
      const evalArgOrRange = (node: ExprNode): EvalResult => {
        if (node.kind !== "range") return evaluateAst(node, ctx);
        const gm = getRangeMatrix(node, ctx, { allowErrors: true });
        if (gm.status !== "OK") return gm;
        return { status: "OK", value: gm.matrix[0]?.[0] ?? null, matrix: gm.matrix, matrixErrors: gm.matrixErrors };
      };
      const aR = evalArgOrRange(args[0]!);
      if (aR.status !== "OK") return aR;
      const bR = evalArgOrRange(args[1]!);
      if (bR.status !== "OK") return bR;
      if (aR.lambda || bR.lambda) return { status: "ERROR", errorCode: "#VALUE!" };
      const evalPow = (av: EvalScalar, bv: EvalScalar): EvalResult => {
        const a = toArithNum(av);
        const b = toArithNum(bv);
        if (Number.isNaN(a) || Number.isNaN(b)) return { status: "ERROR", errorCode: "#VALUE!" };
        if (a === 0 && b === 0) return { status: "ERROR", errorCode: "#NUM!" };
        const res = Math.pow(a, b);
        return Number.isFinite(res) ? { status: "OK", value: res === 0 ? 0 : res } : { status: "ERROR", errorCode: "#NUM!" };
      };
      if (!aR.matrix && !bR.matrix) return evalPow(aR.value ?? null, bR.value ?? null);
      const mA = aR.matrix ?? [[aR.value ?? null]];
      const mB = bR.matrix ?? [[bR.value ?? null]];
      const rA = mA.length, cA = mA[0]?.length ?? 1;
      const rB = mB.length, cB = mB[0]?.length ?? 1;
      const nR = Math.max(rA, rB), nC = Math.max(cA, cB);
      if (nR * nC > MAX_RANGE_CELLS) return { status: "UNSUPPORTED", reason: "POW exceeds safety cell cap." };
      const out: EvalScalar[][] = [];
      const matrixErrors: Record<string, string> = {};
      for (let r = 0; r < nR; r++) {
        const row: EvalScalar[] = [];
        for (let c = 0; c < nC; c++) {
          const ar = rA === 1 ? 0 : r, ac = cA === 1 ? 0 : c;
          const br = rB === 1 ? 0 : r, bc = cB === 1 ? 0 : c;
          if (ar >= rA || ac >= cA || br >= rB || bc >= cB) {
            matrixErrors[`${r},${c}`] = "#N/A";
            row.push(null);
            continue;
          }
          const eA = aR.matrixErrors?.[`${ar},${ac}`];
          const eB = bR.matrixErrors?.[`${br},${bc}`];
          if (eA || eB) {
            matrixErrors[`${r},${c}`] = eA ?? eB!;
            row.push(null);
            continue;
          }
          const p = evalPow(mA[ar]![ac] ?? null, mB[br]![bc] ?? null);
          if (p.status === "ERROR") {
            matrixErrors[`${r},${c}`] = p.errorCode ?? "#NUM!";
            row.push(null);
          } else row.push(p.value ?? null);
        }
        out.push(row);
      }
      if (nR === 1 && nC === 1 && matrixErrors["0,0"]) return { status: "ERROR", errorCode: matrixErrors["0,0"]! };
      return { status: "OK", value: out[0]![0]!, matrix: out, matrixErrors: Object.keys(matrixErrors).length ? matrixErrors : undefined };
    }
    case "UMINUS":
    case "UPLUS":
    case "UNARY_PERCENT": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      // RT31-09: Support direct cell ranges (`=UMINUS(A2:A3)`, `=UNARY_PERCENT(A2:A3)`)!
      let aR: EvalResult;
      if (args[0]!.kind === "range") {
        const gm = getRangeMatrix(args[0]!, ctx, { allowErrors: true });
        if (gm.status !== "OK") return gm;
        aR = { status: "OK", value: gm.matrix[0]?.[0] ?? null, matrix: gm.matrix, matrixErrors: gm.matrixErrors };
      } else {
        aR = evaluateAst(args[0]!, ctx);
      }
      if (aR.status !== "OK") return aR;
      if (aR.lambda) return { status: "ERROR", errorCode: "#VALUE!" };
      const evalUn = (av: EvalScalar): EvalResult => {
        // RT31-17: UPLUS passes text through unchanged per Google Sheets & Excel unary `+`!
        if (fn === "UPLUS" && typeof av === "string") return { status: "OK", value: av };
        const n = toArithNum(av);
        if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
        const out = fn === "UMINUS" ? -n : fn === "UNARY_PERCENT" ? n / 100 : n;
        return Number.isFinite(out) ? { status: "OK", value: out === 0 ? 0 : out } : { status: "ERROR", errorCode: "#NUM!" };
      };
      if (!aR.matrix) return evalUn(aR.value ?? null);
      const out: EvalScalar[][] = [];
      const matrixErrors: Record<string, string> = {};
      for (let r = 0; r < aR.matrix.length; r++) {
        const row: EvalScalar[] = [];
        for (let c = 0; c < aR.matrix[r]!.length; c++) {
          const e = aR.matrixErrors?.[`${r},${c}`];
          if (e) {
            matrixErrors[`${r},${c}`] = e;
            row.push(null);
            continue;
          }
          const res = evalUn(aR.matrix[r]![c] ?? null);
          if (res.status === "ERROR") {
            matrixErrors[`${r},${c}`] = res.errorCode ?? "#VALUE!";
            row.push(null);
          } else row.push(res.value ?? null);
        }
        out.push(row);
      }
      if (out.length === 1 && (out[0]?.length ?? 0) === 1 && matrixErrors["0,0"]) {
        return { status: "ERROR", errorCode: matrixErrors["0,0"]! };
      }
      return { status: "OK", value: out[0]![0]!, matrix: out, matrixErrors: Object.keys(matrixErrors).length ? matrixErrors : undefined };
    }
    case "AVERAGE.WEIGHTED": {
      // RT31-10: Strict Google Sheets semantics — reject non-empty text & ANY negative weight, treat blank weight as 0 (#DIV/0! when sum=0)!
      if (args.length < 2 || args.length % 2 !== 0) return { status: "ERROR", errorCode: "#VALUE!" };
      let weightedSum = 0;
      let totalWeight = 0;
      for (let i = 0; i < args.length; i += 2) {
        const vm = getRangeMatrix(args[i]!, ctx, { allowErrors: false });
        if (vm.status !== "OK") return vm;
        const wm = getRangeMatrix(args[i + 1]!, ctx, { allowErrors: false });
        if (wm.status !== "OK") return wm;
        if (vm.matrix.length !== wm.matrix.length || (vm.matrix[0]?.length ?? 0) !== (wm.matrix[0]?.length ?? 0)) {
          return { status: "ERROR", errorCode: "#VALUE!" };
        }
        for (let r = 0; r < vm.matrix.length; r++) {
          for (let c = 0; c < vm.matrix[r]!.length; c++) {
            const vCell = vm.matrix[r]![c] ?? null;
            const wCell = wm.matrix[r]![c] ?? null;
            if (typeof wCell === "number" && (!Number.isFinite(wCell) || wCell < 0)) {
              return { status: "ERROR", errorCode: "#VALUE!" };
            }
            if ((typeof vCell === "string" && vCell !== "") || (typeof wCell === "string" && wCell !== "")) {
              return { status: "ERROR", errorCode: "#VALUE!" };
            }
            if (vCell === null || vCell === "" || wCell === null || wCell === "") continue;
            const vn = typeof vCell === "number" ? vCell : Number.NaN;
            const wn = typeof wCell === "number" ? wCell : Number.NaN;
            if (!Number.isFinite(vn) || !Number.isFinite(wn) || wn < 0) {
              return { status: "ERROR", errorCode: "#VALUE!" };
            }
            weightedSum += vn * wn;
            totalWeight += wn;
          }
        }
      }
      if (totalWeight <= 0) return { status: "ERROR", errorCode: "#DIV/0!" };
      const out = weightedSum / totalWeight;
      return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
    }
    case "COUNTUNIQUE": {
      // RT31-11: Case-sensitive per Google Sheets & counts formula-generated "" (only skips truly empty null)!
      if (args.length < 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const seen = new Set<string>();
      for (const a of args) {
        const gm = getRangeMatrix(a, ctx, { allowErrors: true });
        if (gm.status !== "OK") return gm;
        for (let r = 0; r < gm.matrix.length; r++) {
          for (let c = 0; c < gm.matrix[r]!.length; c++) {
            const err = gm.matrixErrors?.[`${r},${c}`];
            if (err) {
              seen.add(`E:${err}`);
              continue;
            }
            const v = gm.matrix[r]![c] ?? null;
            if (v === null) continue;
            if (typeof v === "number") seen.add(`N:${v === 0 ? 0 : v}`);
            else if (typeof v === "boolean") seen.add(`B:${v ? 1 : 0}`);
            else seen.add(`S:${String(v)}`);
          }
        }
      }
      return { status: "OK", value: seen.size };
    }
    case "COUNTUNIQUEIFS": {
      // RT31-11: Case-sensitive & counts "" (skips only null)!
      if (args.length < 3 || (args.length - 1) % 2 !== 0) return { status: "ERROR", errorCode: "#VALUE!" };
      const base = getRangeMatrix(args[0]!, ctx, { allowErrors: true });
      if (base.status !== "OK") return base;
      const nR = base.matrix.length;
      const nC = base.matrix[0]?.length ?? 0;
      const pairs: Array<{ mat: EvalScalar[][]; errs?: Record<string, string>; crit: EvalScalar }> = [];
      for (let i = 1; i < args.length; i += 2) {
        const cm = getRangeMatrix(args[i]!, ctx, { allowErrors: true });
        if (cm.status !== "OK") return cm;
        if (cm.matrix.length !== nR || (cm.matrix[0]?.length ?? 0) !== nC) {
          return { status: "ERROR", errorCode: "#VALUE!" };
        }
        const cr = evaluateAst(args[i + 1]!, ctx);
        if (cr.status !== "OK") return cr;
        pairs.push({ mat: cm.matrix, errs: cm.matrixErrors, crit: cr.value ?? "" });
      }
      const seen = new Set<string>();
      for (let r = 0; r < nR; r++) {
        for (let c = 0; c < nC; c++) {
          let ok = true;
          for (const p of pairs) {
            if (p.errs?.[`${r},${c}`]) {
              ok = false;
              break;
            }
            if (!matchesCriteria(p.mat[r]![c] ?? null, p.crit)) {
              ok = false;
              break;
            }
          }
          if (!ok) continue;
          const err = base.matrixErrors?.[`${r},${c}`];
          if (err) {
            seen.add(`E:${err}`);
            continue;
          }
          const v = base.matrix[r]![c] ?? null;
          if (v === null) continue;
          if (typeof v === "number") seen.add(`N:${v === 0 ? 0 : v}`);
          else if (typeof v === "boolean") seen.add(`B:${v ? 1 : 0}`);
          else seen.add(`S:${String(v)}`);
        }
      }
      return { status: "OK", value: seen.size };
    }
    case "ISDATE": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const argNode = args[0]!;
      const r0 = evaluateAst(argNode, ctx);
      if (r0.status === "UNSUPPORTED") return r0;
      if (r0.status === "ERROR") return { status: "OK", value: false };
      if (typeof r0.value === "string") {
        return { status: "OK", value: parseExcelDateTimeValueString(r0.value.trim()) !== null };
      }
      if (typeof r0.value === "number") {
        // RT31-08: Inspect Excel date-formatted cells, date-producing AST calls, IF branches & DATE+/-n arithmetic!
        const DATE_PRODUCING_FNS = new Set(["DATE", "DATEVALUE", "EDATE", "EDATE_ADD", "LEGACY.EDATE", "EOMONTH", "EOMONTH_ADD", "LEGACY.EOMONTH", "WORKDAY", "WORKDAY_ADD", "LEGACY.WORKDAY", "WORKDAY.INTL", "LEGACY.WORKDAY.INTL", "COUPNCD", "COUPNCD_ADD", "LEGACY.COUPNCD", "COUPPCD", "COUPPCD_ADD", "LEGACY.COUPPCD", "TODAY", "NOW", "TO_DATE"]);
        const isDateExpr = (n: ExprNode, depth = 0): boolean => {
          if (depth > 8) return false;
          if (n.kind === "call") {
            if (DATE_PRODUCING_FNS.has(n.fn)) return true;
            if (n.fn === "IF" && n.args.length >= 2) {
              const cond = evaluateAst(n.args[0]!, ctx);
              if (cond.status === "OK") {
                const chosen = Boolean(cond.value) ? n.args[1] : n.args[2];
                return chosen ? isDateExpr(chosen, depth + 1) : false;
              }
            }
          }
          if (n.kind === "binary" && (n.op === "+" || n.op === "-")) {
            return isDateExpr(n.left, depth + 1) || (n.op === "+" && isDateExpr(n.right, depth + 1));
          }
          if (n.kind === "ref") {
            const sh = n.ref.sheet ?? ctx.currentSheet;
            if (ctx.isDateCell?.(sh, n.ref.col, n.ref.row)) return true;
            const f = ctx.getCellFormula?.(sh, n.ref.col, n.ref.row);
            if (f) {
              const pf = parseFormulaAst(f);
              if (pf.ast && isDateExpr(pf.ast, depth + 1)) return true;
            }
          }
          return false;
        };
        if (isDateExpr(argNode)) return { status: "OK", value: true };
      }
      return { status: "OK", value: false };
    }
    case "PERCENTIF": {
      if (args.length !== 2) return { status: "ERROR", errorCode: "#VALUE!" };
      const gm = getRangeMatrix(args[0]!, ctx, { allowErrors: false });
      if (gm.status !== "OK") return gm;
      const cr = evaluateAst(args[1]!, ctx);
      if (cr.status !== "OK") return cr;
      const crit = cr.value ?? "";
      const isBlankCrit = crit === "" || crit === "=";
      let total = 0;
      let matched = 0;
      for (const row of gm.matrix) {
        for (const v of row) {
          // RT31-17: Include empty cells when counting empty criterion `""`, and include `""` strings in COUNTA denominator!
          if (isBlankCrit) {
            total++;
            if (v === null || v === "") matched++;
          } else {
            if (v === null) continue;
            total++;
            if (matchesCriteria(v, crit)) matched++;
          }
        }
      }
      if (total === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
      return { status: "OK", value: matched / total };
    }
    case "SORTN": {
      if (args.length < 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const gm = getRangeMatrix(args[0]!, ctx, { allowErrors: true });
      if (gm.status !== "OK") return gm;
      const nRows = gm.matrix.length;
      const nCols = gm.matrix[0]?.length ?? 0;
      if (nRows === 0 || nCols === 0) return { status: "ERROR", errorCode: "#N/A" };
      let nLimit = 1;
      if (args[1] && args[1].kind !== "empty_arg") {
        const nr = evaluateAst(args[1]!, ctx);
        if (nr.status !== "OK") return nr;
        const nv = toArithNum(nr.value);
        if (Number.isNaN(nv)) return { status: "ERROR", errorCode: "#VALUE!" };
        if (!Number.isFinite(nv) || nv < 1) return { status: "ERROR", errorCode: "#NUM!" };
        nLimit = Math.trunc(nv);
      }
      let tiesMode = 0;
      if (args[2] && args[2].kind !== "empty_arg") {
        const tr = evaluateAst(args[2]!, ctx);
        if (tr.status !== "OK") return tr;
        const tv = toArithNum(tr.value);
        if (Number.isNaN(tv)) return { status: "ERROR", errorCode: "#VALUE!" };
        tiesMode = Math.trunc(tv);
        if (tiesMode < 0 || tiesMode > 3) return { status: "ERROR", errorCode: "#NUM!" };
      }
      // RT31-09: Support both column index AND 1-column range as `sort_column`!
      const sortSpecs: Array<{
        colIdx?: number;
        extVals?: EvalScalar[];
        extErrs?: Record<string, string>;
        asc: boolean;
      }> = [];
      if (args.length > 3) {
        if ((args.length - 3) % 2 !== 0) return { status: "ERROR", errorCode: "#VALUE!" };
        for (let i = 3; i < args.length; i += 2) {
          const ascR = evaluateAst(args[i + 1]!, ctx);
          if (ascR.status !== "OK") return ascR;
          const ascFlag = toExcelBoolFlag(ascR.value);
          if (ascFlag === null) return { status: "ERROR", errorCode: "#VALUE!" };
          if (args[i]!.kind === "range") {
            const km = getRangeMatrix(args[i]!, ctx, { allowErrors: true });
            if (km.status !== "OK") return km;
            if (km.matrix.length !== nRows || (km.matrix[0]?.length ?? 0) !== 1) {
              return { status: "ERROR", errorCode: "#VALUE!" };
            }
            sortSpecs.push({ extVals: km.matrix.map((r) => r[0] ?? null), extErrs: km.matrixErrors, asc: ascFlag });
          } else {
            const colR = evaluateAst(args[i]!, ctx);
            if (colR.status !== "OK") return colR;
            const colNum = Math.trunc(toArithNum(colR.value));
            if (Number.isNaN(colNum) || colNum < 1 || colNum > nCols) return { status: "ERROR", errorCode: "#VALUE!" };
            sortSpecs.push({ colIdx: colNum - 1, asc: ascFlag });
          }
        }
      } else {
        sortSpecs.push({ colIdx: 0, asc: true });
      }
      // RT31-11: Case-sensitive row deduplication key for tiesMode=2!
      const rowKey = (r: number) =>
        gm.matrix[r]!.map((v, c) => {
          const e = gm.matrixErrors?.[`${r},${c}`];
          if (e) return `E:${e}`;
          if (v === null) return "0:";
          if (typeof v === "number") return `N:${v === 0 ? 0 : v}`;
          if (typeof v === "boolean") return `B:${v ? 1 : 0}`;
          return `S:${String(v)}`;
        }).join("\u001f");
      // RT31-12: Distinguish matrixErrors from null blanks so #DIV/0! NEVER merges with blank cells in tiesMode 1/3!
      const cmpRows = (ra: number, rb: number): number => {
        for (const sp of sortSpecs) {
          const ea = sp.extVals ? sp.extErrs?.[`${ra},0`] : gm.matrixErrors?.[`${ra},${sp.colIdx!}`];
          const eb = sp.extVals ? sp.extErrs?.[`${rb},0`] : gm.matrixErrors?.[`${rb},${sp.colIdx!}`];
          if (ea || eb) {
            if (ea && eb) {
              if (ea !== eb) return ea < eb ? -1 : 1;
              continue;
            }
            // Errors sort after values, before blanks (or strictly distinct from blanks!)
            const vaOther = ea ? (sp.extVals ? sp.extVals[rb] : gm.matrix[rb]![sp.colIdx!]) : (sp.extVals ? sp.extVals[ra] : gm.matrix[ra]![sp.colIdx!]);
            if (vaOther === null || vaOther === undefined) return ea ? -1 : 1;
            return ea ? 1 : -1;
          }
          const va = (sp.extVals ? sp.extVals[ra] : gm.matrix[ra]![sp.colIdx!]) ?? null;
          const vb = (sp.extVals ? sp.extVals[rb] : gm.matrix[rb]![sp.colIdx!]) ?? null;
          if (va === null && vb === null) continue;
          if (va === null) return 1;
          if (vb === null) return -1;
          const c = excelCompareScalars(va, vb);
          if (c !== 0) return sp.asc ? c : -c;
        }
        return 0;
      };
      let indices = Array.from({ length: nRows }, (_, i) => i).sort((a, b) => cmpRows(a, b) || a - b);
      if (tiesMode === 2) {
        const seen = new Set<string>();
        indices = indices.filter((r) => {
          const k = rowKey(r);
          if (seen.has(k)) return false;
          seen.add(k);
          return true;
        });
      }
      let picked: number[] = [];
      if (tiesMode === 0 || tiesMode === 2) {
        picked = indices.slice(0, nLimit);
      } else if (tiesMode === 1) {
        picked = indices.slice(0, nLimit);
        if (picked.length === nLimit && indices.length > nLimit) {
          const boundary = picked[picked.length - 1]!;
          for (let i = nLimit; i < indices.length; i++) {
            if (cmpRows(indices[i]!, boundary) === 0) picked.push(indices[i]!);
            else break;
          }
        }
      } else {
        let distinctCount = 0;
        let lastRow: number | null = null;
        for (const r of indices) {
          if (lastRow === null || cmpRows(r, lastRow) !== 0) {
            distinctCount++;
            if (distinctCount > nLimit) break;
            lastRow = r;
          }
          picked.push(r);
        }
      }
      const out: EvalScalar[][] = [];
      const matrixErrors: Record<string, string> = {};
      for (let outR = 0; outR < picked.length; outR++) {
        const srcR = picked[outR]!;
        const row: EvalScalar[] = [];
        for (let c = 0; c < nCols; c++) {
          const err = gm.matrixErrors?.[`${srcR},${c}`];
          if (err) {
            matrixErrors[`${outR},${c}`] = err;
            row.push(null);
          } else row.push(gm.matrix[srcR]![c] ?? null);
        }
        out.push(row);
      }
      if (out.length === 1 && nCols === 1 && matrixErrors["0,0"]) return { status: "ERROR", errorCode: matrixErrors["0,0"]! };
      return { status: "OK", value: out[0]![0]!, matrix: out, matrixErrors: Object.keys(matrixErrors).length ? matrixErrors : undefined };
    }
    // --- v4.2.0 (RT32-01, RT32-12, RT32-13 hardened): +10 Canonical Institutional Google Sheets & ODF / LibreOffice Calc Functions (530 -> 540!) ---
    // ISEMAIL, EPOCHTODATE, ARRAYFORMULA, SKEWP, FORECAST.ETS.ADD, FORECAST.ETS.PI.ADD,
    // FORECAST.ETS.STAT.ADD, FORECAST.ETS.MULT, FORECAST.ETS.PI.MULT, FORECAST.ETS.STAT.MULT
    case "ISEMAIL": {
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      const r = evaluateAst(args[0]!, ctx);
      if (r.status === "UNSUPPORTED") return r;
      if (r.status === "ERROR" || typeof r.value !== "string") return { status: "OK", value: false };
      const raw = r.value;
      if (raw.length === 0 || raw.length > 254) return { status: "OK", value: false };
      // RT32-13: Split on last `@` outside quotes so quoted local parts (`"john doe"@example.com`) and comments (`john(c)@example.com`) work!
      let inQ = false;
      let atIdx = -1;
      for (let i = 0; i < raw.length; i++) {
        const ch = raw[i]!;
        if (ch === '"') inQ = !inQ;
        else if (ch === "@" && !inQ) atIdx = i;
      }
      if (inQ || atIdx <= 0 || atIdx >= raw.length - 1) return { status: "OK", value: false };
      let local = raw.slice(0, atIdx);
      let domain = raw.slice(atIdx + 1);
      // Strip RFC 5322 comments `(comment)` outside quotes
      if (!local.startsWith('"')) local = local.replace(/\([^()]*\)/g, "");
      domain = domain.replace(/\([^()]*\)/g, "");
      if (local.length === 0 || local.length > 64 || domain.length < 3 || domain.length > 253) {
        return { status: "OK", value: false };
      }
      if (local.startsWith('"') && local.endsWith('"') && local.length >= 2) {
        const inner = local.slice(1, -1);
        if (/[\r\n]/.test(inner)) return { status: "OK", value: false };
      } else {
        if (/\s/.test(local) || local.startsWith(".") || local.endsWith(".") || local.includes("..")) {
          return { status: "OK", value: false };
        }
        if (!/^[A-Za-z0-9.!#$%&'*+/=?^_`{|}~-]+$/.test(local)) return { status: "OK", value: false };
      }
      if (/\s/.test(domain)) return { status: "OK", value: false };
      // Support bracketed IPv4/IPv6 domain literals (`[192.168.1.1]`, `[IPv6:2001:db8::1]`)
      if (domain.startsWith("[") && domain.endsWith("]")) {
        const inner = domain.slice(1, -1);
        const ipv4M = /^(\d{1,3})\.(\d{1,3})\.(\d{1,3})\.(\d{1,3})$/.exec(inner);
        if (ipv4M) {
          const ok4 = ipv4M.slice(1).every((oct) => {
            const n = Number(oct);
            return n >= 0 && n <= 255 && String(n) === oct;
          });
          return { status: "OK", value: ok4 };
        }
        if (/^ipv6:/i.test(inner)) {
          const v6 = inner.slice(5);
          if (!v6 || !/^[0-9a-fA-F:.]+$/.test(v6)) return { status: "OK", value: false };
          const dCol = v6.split("::");
          if (dCol.length > 2) return { status: "OK", value: false };
          const parts = v6.split(":").filter((p) => p.length > 0);
          if (dCol.length === 1 && parts.length !== 8) return { status: "OK", value: false };
          if (dCol.length === 2 && parts.length > 7) return { status: "OK", value: false };
          return { status: "OK", value: parts.every((p) => /^[0-9a-fA-F]{1,4}$/.test(p)) };
        }
        return { status: "OK", value: false };
      }
      if (domain.startsWith(".") || domain.endsWith(".") || domain.includes("..")) return { status: "OK", value: false };
      const labels = domain.split(".");
      if (labels.length < 2) return { status: "OK", value: false };
      const tld = labels[labels.length - 1]!;
      // Allow standard alpha TLDs and valid ICANN punycode TLDs (`xn--...`)!
      if (!/^(?:[A-Za-z]{2,63}|xn--[A-Za-z0-9-]{2,59})$/i.test(tld)) return { status: "OK", value: false };
      for (const lbl of labels) {
        if (!/^[A-Za-z0-9](?:[A-Za-z0-9-]{0,61}[A-Za-z0-9])?$/.test(lbl)) return { status: "OK", value: false };
      }
      return { status: "OK", value: true };
    }
    case "EPOCHTODATE": {
      // RT32-12: Truncate fractional timestamps per Google Sheets spec & strictly reject boolean/non-integer `unit`!
      if (args.length < 1 || args.length > 2) return { status: "ERROR", errorCode: "#VALUE!" };
      const tsR = evaluateAst(args[0]!, ctx);
      if (tsR.status !== "OK") return tsR;
      if (typeof tsR.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
      const rawTs = toArithNum(tsR.value);
      if (Number.isNaN(rawTs)) return { status: "ERROR", errorCode: "#VALUE!" };
      if (!Number.isFinite(rawTs) || rawTs < 0) return { status: "ERROR", errorCode: "#NUM!" };
      const ts = Math.trunc(rawTs);
      let unit = 1;
      if (args[1] && args[1].kind !== "empty_arg") {
        const uR = evaluateAst(args[1]!, ctx);
        if (uR.status !== "OK") return uR;
        if (typeof uR.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
        const rawU = toArithNum(uR.value);
        if (Number.isNaN(rawU)) return { status: "ERROR", errorCode: "#VALUE!" };
        if (!Number.isInteger(rawU) || (rawU !== 1 && rawU !== 2 && rawU !== 3)) {
          return { status: "ERROR", errorCode: "#NUM!" };
        }
        unit = rawU;
      }
      const div = unit === 1 ? 1 : unit === 2 ? 1e3 : 1e6;
      const serial = 25569 + ts / div / 86400;
      if (!Number.isFinite(serial) || serial >= 2958466) return { status: "ERROR", errorCode: "#NUM!" };
      return { status: "OK", value: serial };
    }
    case "ARRAYFORMULA": {
      // RT32-01: Propagate `_arrayContext: true` so bare ranges, binary/unary operators, IF, SUM & scalar functions broadcast!
      if (args.length !== 1) return { status: "ERROR", errorCode: "#VALUE!" };
      return evaluateAst(args[0]!, { ...ctx, _arrayContext: true });
    }
    case "GROUPBY":
    case "PIVOTBY": {
      return evaluateGroupOrPivotBy(fn, args, ctx);
    }
    default:
      return { status: "UNSUPPORTED", reason: `Function '${fn}' is not modeled in MIT-safe evaluator.` };
  }
}

/** v3.2.0 (RT22-10 hardened): Format number/date/time via Excel `TEXT(val, format_text)` codes. */
function formatExcelTextValue(val: EvalScalar | undefined, fmtRaw: string): string {
  if (typeof val === "string") return val;
  if (typeof val === "boolean") return val ? "TRUE" : "FALSE";
  const num = typeof val === "number" ? val : 0;
  const fmt = fmtRaw.trim();
  if (!fmt || fmt.toLowerCase() === "general") return toExcelText(num);

  // Split sections outside quoted literals
  const sections: string[] = [];
  let curSec = "";
  let inQ = false;
  for (let i = 0; i < fmt.length; i++) {
    const ch = fmt[i]!;
    if (ch === '"') {
      inQ = !inQ;
      curSec += ch;
    } else if (ch === ";" && !inQ) {
      sections.push(curSec);
      curSec = "";
    } else {
      curSec += ch;
    }
  }
  sections.push(curSec);

  const sec = num < 0 && sections[1] !== undefined ? sections[1] : num === 0 && sections[2] !== undefined ? sections[2] : sections[0]!;
  const isExplicitNegSec = num < 0 && sections[1] !== undefined;

  // Mask quoted literals `"..."` using Private-Use-Area codepoints (U+E000+idx) so NO digits (`0`) or format letters (`y/m/d/h/s`) appear in `masked`!
  const lits: string[] = [];
  const masked = sec.replace(/"((?:""|[^"])*)"/g, (_m, inner: string) => {
    const idx = lits.length;
    lits.push(inner.replace(/""/g, '"'));
    return String.fromCharCode(0xe000 + idx);
  });
  const restoreLits = (s: string) => s.replace(/[\uE000-\uE0FF]/g, (ch) => lits[ch.charCodeAt(0) - 0xe000] ?? "");

  // Pure literal text section (e.g. 3rd zero section `0.00;-0.00;"zero"`)
  if (!/[#0?ymdhs]/i.test(masked)) {
    return restoreLits(masked);
  }

  // Date/Time format check (with RT22-10 midnight day carry + `mm:ss` minute support!)
  if (/[ymdhs]/i.test(masked) && !/[#0?]/.test(masked)) {
    const rawDays = Math.floor(Math.max(0, num));
    const frac = Math.max(0, num) - rawDays;
    let totalSec = Math.round(frac * 86400);
    let carryDays = 0;
    if (totalSec >= 86400) {
      carryDays = Math.floor(totalSec / 86400);
      totalSec = totalSec % 86400;
    }
    const ymd = excelSerialToYmd(rawDays + carryDays);
    const hh24 = Math.floor(totalSec / 3600);
    const mm = Math.floor((totalSec % 3600) / 60);
    const ss = totalSec % 60;
    const hasAmPm = /AM\/PM/i.test(masked);
    const hh = hasAmPm ? (hh24 % 12 === 0 ? 12 : hh24 % 12) : hh24;
    const ampm = hh24 < 12 ? "AM" : "PM";
    const monShort = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
    const monLong = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
    if (!ymd) return toExcelText(num);
    let out = masked.replace(/AM\/PM/gi, ampm);
    // Replace time minutes (`:mm` / `:m` AND `mm:` / `m:` like `mm:ss`!) BEFORE date months!
    out = out.replace(/(:)(mm?)/gi, (_m, sep: string, tok: string) => `${sep}${tok.length === 2 ? String(mm).padStart(2, "0") : String(mm)}`);
    out = out.replace(/(mm?)(:)/gi, (_m, tok: string, sep: string) => `${tok.length === 2 ? String(mm).padStart(2, "0") : String(mm)}${sep}`);
    out = out.replace(/yyyy/gi, String(ymd.y));
    out = out.replace(/yy/gi, String(ymd.y % 100).padStart(2, "0"));
    out = out.replace(/mmmm/gi, monLong[ymd.m - 1]!);
    out = out.replace(/mmm/gi, monShort[ymd.m - 1]!);
    out = out.replace(/mm/gi, String(ymd.m).padStart(2, "0"));
    out = out.replace(/\bm\b/gi, String(ymd.m));
    out = out.replace(/dd/gi, String(ymd.d).padStart(2, "0"));
    out = out.replace(/\bd\b/gi, String(ymd.d));
    out = out.replace(/hh/gi, String(hh).padStart(2, "0"));
    out = out.replace(/\bh\b/gi, String(hh));
    out = out.replace(/ss/gi, String(ss).padStart(2, "0"));
    return restoreLits(out);
  }

  // Scientific notation (`0.00E+00`)
  const sciM = /^([^#0]*)(0(?:\.(0+))?)E([+-])(0+)(.*)$/i.exec(masked);
  if (sciM) {
    const dec = sciM[3]?.length ?? 0;
    const expDigits = sciM[5]!.length;
    const s = Math.abs(num).toExponential(dec);
    const [mant, expPart] = s.split("e");
    const eNum = Number(expPart ?? 0);
    const eSign = eNum >= 0 ? "+" : "-";
    const eStr = String(Math.abs(eNum)).padStart(expDigits, "0");
    const signPrefix = num < 0 && !isExplicitNegSec ? "-" : "";
    return restoreLits(`${signPrefix}${sciM[1]}${mant}E${eSign}${eStr}${sciM[6]}`);
  }

  // Standard / Currency / Percent / Comma-Scaled / Zero-Padded / Optional-# numeric format
  const isPct = masked.includes("%");
  // RT22-10: Detect trailing comma scaling (`#,##0,` -> /1e3, `$#,##0.0,,` -> /1e6)
  const coreMatch = /^([^#0?]*)([#0?.,]+)([^#0?]*)$/.exec(masked);
  const lead = coreMatch ? coreMatch[1]! : "";
  const numSpec = coreMatch ? coreMatch[2]! : masked;
  const trail = coreMatch ? coreMatch[3]! : "";

  const trailCommasMatch = /(,+)$/.exec(numSpec);
  const trailCommaCount = trailCommasMatch ? trailCommasMatch[1]!.length : 0;
  const cleanNumSpec = trailCommaCount > 0 ? numSpec.slice(0, -trailCommaCount) : numSpec;

  const scaleDiv = trailCommaCount > 0 ? Math.pow(1000, trailCommaCount) : 1;
  const scaled = (isPct ? num * 100 : num) / scaleDiv;
  const absScaled = Math.abs(scaled);
  const useComma = /[#0],[#0]/.test(cleanNumSpec);

  const [intSpecRaw, fracSpecRaw] = cleanNumSpec.split(".");
  const minIntZeros = (intSpecRaw ?? "").replace(/[^0]/g, "").length;
  const maxFracDigits = fracSpecRaw ? fracSpecRaw.replace(/[^0#?]/g, "").length : 0;
  const minFracZeros = fracSpecRaw ? fracSpecRaw.replace(/[^0]/g, "").length : 0;

  const fixedStr = absScaled.toFixed(maxFracDigits);
  const [intPartRaw, fracPartRaw] = fixedStr.split(".");
  let intPadded = intPartRaw!;
  if (minIntZeros > intPadded.length) intPadded = intPadded.padStart(minIntZeros, "0");
  const intPart = useComma ? intPadded.replace(/\B(?=(\d{3})+(?!\d))/g, ",") : intPadded;

  let fracPart = fracPartRaw;
  if (fracPart !== undefined && maxFracDigits > minFracZeros) {
    // Strip optional trailing `#` zeros down to `minFracZeros`
    let endIdx = fracPart.length;
    while (endIdx > minFracZeros && fracPart[endIdx - 1] === "0") endIdx--;
    fracPart = fracPart.slice(0, endIdx);
  }
  const formattedNum = fracPart !== undefined && fracPart.length > 0 ? `${intPart}.${fracPart}` : intPart;
  const signPrefix = num < 0 && !isExplicitNegSec ? "-" : "";
  if (signPrefix && lead.startsWith("(")) {
    return restoreLits(`(${signPrefix}${lead.slice(1)}${formattedNum}${trail}`);
  }
  return restoreLits(`${signPrefix}${lead}${formattedNum}${trail}`);
}

/** v3.2.0 (RT22-04 hardened): High-precision Bessel functions J_n(x), Y_n(x), I_n(x), K_n(x) for integer order n >= 0! */
function besselJ(x: number, n: number): number {
  if (x === 0) return n === 0 ? 1 : 0;
  const neg = x < 0;
  const ax = Math.abs(x);
  let res: number;
  if (ax <= 12) {
    // Direct power series (zero cancellation for ax <= 12!)
    const half = ax / 2;
    let term = Math.exp(n * Math.log(half) - gammaLnLanczos(n + 1));
    let sum = term;
    const h2 = half * half;
    for (let k = 1; k <= 120; k++) {
      term *= -h2 / (k * (n + k));
      sum += term;
      if (Math.abs(term) <= Math.abs(sum) * 1e-16) break;
    }
    res = sum;
  } else if (ax > 4 * n * n + 30) {
    // Hankel asymptotic expansion ONLY when x >> n^2 (guaranteed rapid convergence!)
    const mu = 4 * n * n;
    const x8 = 8 * ax;
    const t1 = (mu - 1) / x8;
    const t2 = (mu - 1) * (mu - 9) / (2 * x8 * x8);
    const t3 = (mu - 1) * (mu - 9) * (mu - 25) / (6 * x8 * x8 * x8);
    const t4 = (mu - 1) * (mu - 9) * (mu - 25) * (mu - 49) / (24 * Math.pow(x8, 4));
    const p = 1 - t2 + t4;
    const q = t1 - t3;
    const chi = ax - (n / 2 + 0.25) * Math.PI;
    res = Math.sqrt(2 / (Math.PI * ax)) * (p * Math.cos(chi) - q * Math.sin(chi));
  } else {
    // RT22-04: Miller's backward recurrence (unconditionally stable to ~1e-13 across ALL (x, n) including J_20(30)!)
    const baseM = Math.max(n, Math.ceil(ax));
    let M = baseM + Math.ceil(40 + 3 * Math.sqrt(baseM));
    if (M % 2 === 1) M++;
    let jNext = 0;
    let jCur = 1e-30;
    let targetVal = 0;
    let normSum = 0;
    for (let k = M; k >= 1; k--) {
      const jPrev = (2 * k * jCur) / ax - jNext;
      jNext = jCur;
      jCur = jPrev;
      if (Math.abs(jCur) > 1e100) {
        jCur *= 1e-100;
        jNext *= 1e-100;
        targetVal *= 1e-100;
        normSum *= 1e-100;
      }
      const idx = k - 1;
      if (idx === n) targetVal = jCur;
      if (idx === 0) normSum += jCur;
      else if (idx % 2 === 0) normSum += 2 * jCur;
    }
    res = targetVal / normSum;
  }
  return neg && n % 2 === 1 ? -res : res;
}

function besselY(x: number, n: number): number {
  const gammaE = 0.5772156649015329;
  const hankelY = (xx: number, order: number): number => {
    const mu = 4 * order * order;
    const x8 = 8 * xx;
    const t1 = (mu - 1) / x8;
    const t2 = (mu - 1) * (mu - 9) / (2 * x8 * x8);
    const t3 = (mu - 1) * (mu - 9) * (mu - 25) / (6 * x8 * x8 * x8);
    const t4 = (mu - 1) * (mu - 9) * (mu - 25) * (mu - 49) / (24 * Math.pow(x8, 4));
    const t5 = (mu - 1) * (mu - 9) * (mu - 25) * (mu - 49) * (mu - 81) / (120 * Math.pow(x8, 5));
    const p = 1 - t2 + t4;
    const q = t1 - t3 + t5;
    const chi = xx - (order / 2 + 0.25) * Math.PI;
    return Math.sqrt(2 / (Math.PI * xx)) * (p * Math.sin(chi) + q * Math.cos(chi));
  };
  const y0 = (xx: number): number => {
    // RT22-04: Switch to 5-term Hankel at x > 14 (zero alternating-series cancellation at x = 24.9!)
    if (xx > 14) return hankelY(xx, 0);
    const half = xx / 2;
    const h2 = half * half;
    let j0Val = 1;
    let term = 1;
    let sumH = 0;
    let Hk = 0;
    for (let k = 1; k <= 100; k++) {
      term *= -h2 / (k * k);
      j0Val += term;
      Hk += 1 / k;
      sumH += term * Hk;
      if (Math.abs(term * Hk) <= 1e-16) break;
    }
    return (2 / Math.PI) * ((Math.log(half) + gammaE) * j0Val - sumH);
  };
  const y1 = (xx: number): number => {
    if (xx > 14) return hankelY(xx, 1);
    const half = xx / 2;
    const h2 = half * half;
    let j1Val = half;
    let term = half;
    let sumH = term;
    let Hk = 0;
    for (let k = 1; k <= 100; k++) {
      term *= -h2 / (k * (k + 1));
      j1Val += term;
      Hk += 1 / k;
      const Hk1 = Hk + 1 / (k + 1);
      sumH += term * (Hk + Hk1);
      if (Math.abs(term * (Hk + Hk1)) <= 1e-16) break;
    }
    return (2 / Math.PI) * ((Math.log(half) + gammaE) * j1Val - 1 / xx - 0.5 * sumH);
  };
  if (n === 0) return y0(x);
  if (n === 1) return y1(x);
  let ym = y0(x);
  let yc = y1(x);
  for (let k = 1; k < n; k++) {
    const yn = (2 * k * yc) / x - ym;
    ym = yc;
    yc = yn;
  }
  return yc;
}

function besselI(x: number, n: number): number {
  if (x === 0) return n === 0 ? 1 : 0;
  const neg = x < 0;
  const ax = Math.abs(x);
  let res: number;
  // RT22-04: All terms of I_n(x) are strictly positive (ZERO cancellation!) — only use Hankel when ax > max(50, 4*n^2 + 30)!
  if (ax <= Math.max(50, 4 * n * n + 30)) {
    const half = ax / 2;
    let term = Math.exp(n * Math.log(half) - gammaLnLanczos(n + 1));
    let sum = term;
    const h2 = half * half;
    for (let k = 1; k <= 200; k++) {
      term *= h2 / (k * (n + k));
      sum += term;
      if (Math.abs(term) <= Math.abs(sum) * 1e-16) break;
    }
    res = sum;
  } else {
    const mu = 4 * n * n;
    const x8 = 8 * ax;
    let poly = 1;
    let term = 1;
    for (let k = 1; k <= 8; k++) {
      term *= -(mu - (2 * k - 1) * (2 * k - 1)) / (k * x8);
      poly += term;
    }
    res = (Math.exp(ax) / Math.sqrt(2 * Math.PI * ax)) * poly;
  }
  return neg && n % 2 === 1 ? -res : res;
}

function besselK(x: number, n: number): number {
  const gammaE = 0.5772156649015329;
  const k0 = (xx: number): number => {
    if (xx > 10) {
      const x8 = 8 * xx;
      let poly = 1;
      let term = 1;
      for (let k = 1; k <= 10; k++) {
        term *= -((2 * k - 1) * (2 * k - 1)) / (k * x8);
        poly += term;
      }
      return Math.sqrt(Math.PI / (2 * xx)) * Math.exp(-xx) * poly;
    }
    const half = xx / 2;
    const h2 = half * half;
    let i0Val = 1;
    let term = 1;
    let sumH = 0;
    let Hk = 0;
    for (let k = 1; k <= 100; k++) {
      term *= h2 / (k * k);
      i0Val += term;
      Hk += 1 / k;
      sumH += term * Hk;
      if (Math.abs(term * Hk) <= 1e-16) break;
    }
    return -(Math.log(half) + gammaE) * i0Val + sumH;
  };
  const k1 = (xx: number): number => {
    if (xx > 10) {
      const x8 = 8 * xx;
      let poly = 1;
      let term = 1;
      for (let k = 1; k <= 10; k++) {
        term *= (4 - (2 * k - 1) * (2 * k - 1)) / (k * x8);
        poly += term;
      }
      return Math.sqrt(Math.PI / (2 * xx)) * Math.exp(-xx) * poly;
    }
    const half = xx / 2;
    const h2 = half * half;
    let i1Val = half;
    let term = half;
    let sumH = term; // k=0: H_0 + H_1 = 1
    let Hk = 0;
    for (let k = 1; k <= 100; k++) {
      term *= h2 / (k * (k + 1));
      i1Val += term;
      Hk += 1 / k;
      const Hk1 = Hk + 1 / (k + 1);
      sumH += term * (Hk + Hk1);
      if (Math.abs(term * (Hk + Hk1)) <= 1e-16) break;
    }
    return 1 / xx + (Math.log(half) + gammaE) * i1Val - 0.5 * sumH;
  };
  if (n === 0) return k0(x);
  if (n === 1) return k1(x);
  let km = k0(x);
  let kc = k1(x);
  for (let k = 1; k < n; k++) {
    const kn = km + (2 * k * kc) / x;
    km = kc;
    kc = kn;
  }
  return kc;
}

/** v3.2.0: Excel `CONVERT(number, from_unit, to_unit)` across Mass, Distance, Time, Temp, Volume, Area, Info, Speed, Energy, Power & Pressure + SI prefixes! */
function excelConvertUnit(val: number, fromUnit: string, toUnit: string): number | null {
  if (fromUnit === toUnit) return val;
  // Temperature (affine, not linear!)
  const tempToK = (v: number, u: string): number | null => {
    if (u === "C" || u === "cel") return v + 273.15;
    if (u === "F" || u === "fah") return (v - 32) * (5 / 9) + 273.15;
    if (u === "K" || u === "kel") return v;
    if (u === "Rank") return v * (5 / 9);
    if (u === "Reau") return v * 1.25 + 273.15;
    return null;
  };
  const kToTemp = (k: number, u: string): number | null => {
    if (u === "C" || u === "cel") return k - 273.15;
    if (u === "F" || u === "fah") return (k - 273.15) * (9 / 5) + 32;
    if (u === "K" || u === "kel") return k;
    if (u === "Rank") return k * (9 / 5);
    if (u === "Reau") return (k - 273.15) * 0.8;
    return null;
  };
  const tk = tempToK(val, fromUnit);
  if (tk !== null) return kToTemp(tk, toUnit);

  const LINEAR_UNITS: Record<string, { dim: string; toBase: number; si?: boolean }> = {
    // Mass (base: g)
    g: { dim: "mass", toBase: 1, si: true },
    sg: { dim: "mass", toBase: 14593.902937206364 },
    lbm: { dim: "mass", toBase: 453.59237 },
    u: { dim: "mass", toBase: 1.66053886e-24, si: true },
    ozm: { dim: "mass", toBase: 28.349523125 },
    ton: { dim: "mass", toBase: 907184.74 },
    stone: { dim: "mass", toBase: 6350.29318 },
    // Distance (base: m)
    m: { dim: "dist", toBase: 1, si: true },
    mi: { dim: "dist", toBase: 1609.344 },
    Nmi: { dim: "dist", toBase: 1852 },
    in: { dim: "dist", toBase: 0.0254, si: true },
    ft: { dim: "dist", toBase: 0.3048 },
    yd: { dim: "dist", toBase: 0.9144 },
    ang: { dim: "dist", toBase: 1e-10, si: true },
    // Time (base: sec) — RT22-07: "mn" is minute; NEVER map "min" (that's milli-inch = m + in)!
    sec: { dim: "time", toBase: 1, si: true },
    s: { dim: "time", toBase: 1, si: true },
    mn: { dim: "time", toBase: 60 },
    hr: { dim: "time", toBase: 3600 },
    day: { dim: "time", toBase: 86400 },
    d: { dim: "time", toBase: 86400 },
    yr: { dim: "time", toBase: 31557600 },
    // Volume (base: l)
    l: { dim: "vol", toBase: 1, si: true },
    L: { dim: "vol", toBase: 1, si: true },
    lt: { dim: "vol", toBase: 1, si: true },
    gal: { dim: "vol", toBase: 3.785411784 },
    qt: { dim: "vol", toBase: 0.946352946 },
    pt: { dim: "vol", toBase: 0.473176473 },
    cup: { dim: "vol", toBase: 0.2365882365 },
    oz: { dim: "vol", toBase: 0.0295735295625 },
    // Area (base: m2)
    m2: { dim: "area", toBase: 1 },
    ft2: { dim: "area", toBase: 0.09290304 },
    yd2: { dim: "area", toBase: 0.83612736 },
    mi2: { dim: "area", toBase: 2589988.110336 },
    ha: { dim: "area", toBase: 10000 },
    us_acre: { dim: "area", toBase: 4046.872609874252 },
    // Information (base: bit)
    bit: { dim: "info", toBase: 1, si: true },
    byte: { dim: "info", toBase: 8, si: true },
    // Speed (base: m/s)
    "m/s": { dim: "speed", toBase: 1 },
    "m/h": { dim: "speed", toBase: 1 / 3600 },
    mph: { dim: "speed", toBase: 0.44704 },
    kn: { dim: "speed", toBase: 1852 / 3600 },
    // Energy (base: J)
    J: { dim: "energy", toBase: 1, si: true },
    e: { dim: "energy", toBase: 1e-7, si: true },
    c: { dim: "energy", toBase: 4.184, si: true },
    cal: { dim: "energy", toBase: 4.1868, si: true },
    Wh: { dim: "energy", toBase: 3600, si: true },
    wh: { dim: "energy", toBase: 3600, si: true },
    BTU: { dim: "energy", toBase: 1055.05585262 },
    btu: { dim: "energy", toBase: 1055.05585262 },
    // Power (base: W)
    W: { dim: "power", toBase: 1, si: true },
    w: { dim: "power", toBase: 1, si: true },
    HP: { dim: "power", toBase: 745.6998715822702 },
    h: { dim: "power", toBase: 745.6998715822702 },
    // Pressure (base: Pa) — RT22-07: "at" is technical atmosphere = 98066.5 Pa (1 kgf/cm²), NOT 101325 Pa!
    Pa: { dim: "press", toBase: 1, si: true },
    p: { dim: "press", toBase: 1, si: true },
    atm: { dim: "press", toBase: 101325 },
    at: { dim: "press", toBase: 98066.5 },
    mmHg: { dim: "press", toBase: 133.32236842105263 },
    psi: { dim: "press", toBase: 6894.757293168361 },
  };
  const SI_PREFIXES: Record<string, number> = {
    Y: 1e24, Z: 1e21, E: 1e18, P: 1e15, T: 1e12, G: 1e9, M: 1e6, k: 1e3, h: 1e2, da: 1e1,
    d: 1e-1, c: 1e-2, m: 1e-3, u: 1e-6, n: 1e-9, p: 1e-12, f: 1e-15, a: 1e-18, z: 1e-21, y: 1e-24,
  };
  // RT22-07: Binary IEC prefixes apply ONLY to `info` units (bit/byte), NEVER to `m`/`g`!
  const BIN_PREFIXES: Record<string, number> = {
    Ki: 1024, Mi: 1024 ** 2, Gi: 1024 ** 3, Ti: 1024 ** 4, Pi: 1024 ** 5, Ei: 1024 ** 6,
  };

  const resolveUnit = (u: string): { dim: string; toBase: number } | null => {
    if (LINEAR_UNITS[u]) return LINEAR_UNITS[u]!;
    for (const pref of Object.keys(BIN_PREFIXES)) {
      if (u.startsWith(pref) && u.length > pref.length) {
        const base = LINEAR_UNITS[u.slice(pref.length)];
        if (base?.dim === "info") return { dim: base.dim, toBase: base.toBase * BIN_PREFIXES[pref]! };
      }
    }
    for (const pref of Object.keys(SI_PREFIXES)) {
      if (u.startsWith(pref) && u.length > pref.length) {
        const base = LINEAR_UNITS[u.slice(pref.length)];
        if (base?.si) return { dim: base.dim, toBase: base.toBase * SI_PREFIXES[pref]! };
      }
    }
    return null;
  };

  const fu = resolveUnit(fromUnit);
  const tu = resolveUnit(toUnit);
  if (!fu || !tu || fu.dim !== tu.dim) return null;
  return (val * fu.toBase) / tu.toBase;
}

type LazyCell =
  | { status: "OK"; value: EvalScalar }
  | { status: "ERROR"; errorCode: string }
  | { status: "UNSUPPORTED"; reason: string };

type LazyMatrix2DResult =
  | { status: "OK"; rows: number; cols: number; grid: LazyCell[][] }
  | { status: "UNSUPPORTED"; reason: string };

function readRefOrRangeMatrix2DLazy(
  node: Extract<ExprNode, { kind: "ref" | "range" }>,
  ctx: EvalContext,
): LazyMatrix2DResult {
  if (node.kind === "range") return readRangeMatrix2DLazy(node, ctx);
  const sh = node.ref.sheet ?? ctx.currentSheet;
  const ev = ctx.getCellValue(sh, node.ref.col, node.ref.row);
  const cell: LazyCell =
    ev.status === "ERROR"
      ? { status: "ERROR", errorCode: ev.errorCode ?? "#VALUE!" }
      : ev.status === "UNSUPPORTED"
        ? { status: "UNSUPPORTED", reason: ev.reason ?? "Unsupported cell" }
        : { status: "OK", value: ev.value ?? null };
  return { status: "OK", rows: 1, cols: 1, grid: [[cell]] };
}

function readRangeMatrix2DLazy(
  node: Extract<ExprNode, { kind: "range" }>,
  ctx: EvalContext,
): LazyMatrix2DResult {
  const sheet = node.start.sheet ?? ctx.currentSheet;
  const c1 = Math.min(node.start.col, node.end.col);
  const c2 = Math.max(node.start.col, node.end.col);
  const r1 = Math.min(node.start.row, node.end.row);
  const r2 = Math.max(node.start.row, node.end.row);
  const rows = r2 - r1 + 1;
  const cols = c2 - c1 + 1;
  if (rows * cols > MAX_RANGE_CELLS) {
    return { status: "UNSUPPORTED", reason: "Range exceeded safety cell cap." };
  }
  const grid: LazyCell[][] = [];
  for (let r = r1; r <= r2; r++) {
    const rowArr: LazyCell[] = [];
    for (let c = c1; c <= c2; c++) {
      const ev = ctx.getCellValue(sheet, c, r);
      if (ev.status === "ERROR") rowArr.push({ status: "ERROR", errorCode: ev.errorCode ?? "#VALUE!" });
      else if (ev.status === "UNSUPPORTED") rowArr.push({ status: "UNSUPPORTED", reason: ev.reason ?? "Unsupported cell" });
      else rowArr.push({ status: "OK", value: ev.value ?? null });
    }
    grid.push(rowArr);
  }
  return { status: "OK", rows, cols, grid };
}

type Matrix2DResult =
  | { status: "OK"; rows: number; cols: number; grid: EvalScalar[][] }
  | { status: "ERROR"; errorCode: string }
  | { status: "UNSUPPORTED"; reason: string };

/** v3.1.0: Read a 2D range into a rectangular grid (row-major), enforcing MAX_RANGE_CELLS & propagating errors. */
function readRangeMatrix2D(
  node: Extract<ExprNode, { kind: "range" }>,
  ctx: EvalContext,
): Matrix2DResult {
  const sheet = node.start.sheet ?? ctx.currentSheet;
  const c1 = Math.min(node.start.col, node.end.col);
  const c2 = Math.max(node.start.col, node.end.col);
  const r1 = Math.min(node.start.row, node.end.row);
  const r2 = Math.max(node.start.row, node.end.row);
  const rows = r2 - r1 + 1;
  const cols = c2 - c1 + 1;
  if (rows * cols > MAX_RANGE_CELLS) {
    return { status: "UNSUPPORTED", reason: "Range exceeded safety cell cap." };
  }
  const grid: EvalScalar[][] = [];
  for (let r = r1; r <= r2; r++) {
    const rowArr: EvalScalar[] = [];
    for (let c = c1; c <= c2; c++) {
      const ev = ctx.getCellValue(sheet, c, r);
      if (ev.status === "ERROR") return { status: "ERROR", errorCode: ev.errorCode ?? "#VALUE!" };
      if (ev.status === "UNSUPPORTED") return { status: "UNSUPPORTED", reason: ev.reason ?? "Unsupported cell" };
      rowArr.push(ev.value ?? null);
    }
    grid.push(rowArr);
  }
  return { status: "OK", rows, cols, grid };
}

/** v3.1.0 (RT21-06 & RT21-11): Excel Database (`D*`) criterion matching (operators, wildcards, empty-string, boolean text, and prefix match!). */
function matchesDatabaseCriterion(cellVal: EvalScalar, criteria: EvalScalar): boolean {
  if (typeof criteria === "string") {
    if (criteria === "") {
      return cellVal === null || cellVal === undefined || cellVal === "";
    }
    if (/^(<=|>=|<>|=|<|>)/.test(criteria) || criteria.includes("*") || criteria.includes("?") || criteria.includes("~")) {
      return matchesCriteria(cellVal, criteria);
    }
    // RT21-11: Match "TRUE"/"FALSE" text criteria against boolean database cells!
    if (typeof cellVal === "boolean") {
      const up = criteria.trim().toUpperCase();
      if (up === "TRUE") return cellVal === true;
      if (up === "FALSE") return cellVal === false;
      return false;
    }
    const cn = Number(criteria);
    if (criteria.trim() !== "" && Number.isFinite(cn) && typeof cellVal === "number") {
      return cellVal === cn;
    }
    if (typeof cellVal === "string") {
      return cellVal.toLowerCase().startsWith(criteria.toLowerCase());
    }
    return false;
  }
  return matchesCriteria(cellVal, criteria);
}

/** v3.1.0 (RT21-13 / RT73-10): Parse Excel time text (`"14:30"`, `"2:30:15 PM"`, `"01-Jul-2025 14:30"`, ISO with optional Z) into `[0, 1)`, strictly validating any leading date prefix! */
function parseExcelTimeString(raw: string): number | null {
  const s = raw.trim();
  if (!s) return null;
  const datePrefixRe =
    /^(\d{4}[-/]\d{1,2}[-/]\d{1,2}|\d{1,2}\/\d{1,2}\/\d{2,4}|\d{1,2}[-\s][A-Za-z]+[-\s]\d{2,4}|[A-Za-z]+\s+\d{1,2},?\s+\d{4})[T\s]+(.+)$/;
  const dpMatch = datePrefixRe.exec(s);
  let timePart = s;
  if (dpMatch) {
    // RT73-10: Reject impossible leading calendar dates like "2027-99-99 12:00" or "2027-02-30 12:00"!
    if (parseExcelDateValueString(dpMatch[1]!) === null) return null;
    timePart = dpMatch[2]!;
  }
  timePart = timePart.replace(/Z$/i, "").trim();
  const m = /^(\d{1,2}):(\d{2})(?::(\d{2}(?:\.\d+)?))?\s*(AM|PM)?$/i.exec(timePart);
  if (!m) return null;
  let hh = Number(m[1]!);
  const mm = Number(m[2]!);
  const ss = m[3] ? Number(m[3]!) : 0;
  const ampm = m[4]?.toUpperCase();
  if (!Number.isFinite(hh) || !Number.isFinite(mm) || !Number.isFinite(ss) || mm >= 60 || ss >= 60) return null;
  if (ampm) {
    if (hh < 1 || hh > 12) return null;
    if (ampm === "AM") hh = hh === 12 ? 0 : hh;
    else hh = hh === 12 ? 12 : hh + 12;
  } else if (hh > 23) {
    return null;
  }
  return ((hh * 3600 + mm * 60 + ss) % 86400) / 86400;
}

/** v3.1.0 (RT21-13): Parse Excel date text and STRICTLY validate any trailing time suffix! */
function parseExcelDateValueString(raw: string): number | null {
  const dt = parseExcelDateTimeParts(raw);
  return dt ? dt.dateSerial : null;
}

/** RT29-15: Parse Excel date-time string preserving fractional time for `TO_DATE`! */
function parseExcelDateTimeValueString(raw: string): number | null {
  const dt = parseExcelDateTimeParts(raw);
  return dt ? dt.dateSerial + dt.timeFrac : null;
}

function parseExcelDateTimeParts(raw: string): { dateSerial: number; timeFrac: number } | null {
  const trimmed = raw.trim();
  if (!trimmed) return null;
  const timeSuffixMatch = /^(.+?)[T\s]+(\d{1,2}:\d{2}(?::\d{2}(?:\.\d+)?)?(?:\s*(?:AM|PM))?Z?)$/i.exec(trimmed);
  let datePart = trimmed;
  let timeFrac = 0;
  if (timeSuffixMatch) {
    // RT21-13: Reject invalid trailing times like "2025-07-01 99:99"!
    const tf = parseExcelTimeString(timeSuffixMatch[2]!);
    if (tf === null) return null;
    timeFrac = tf;
    datePart = timeSuffixMatch[1]!.trim();
  }
  const s = datePart;
  if (!s) return null;
  const months: Record<string, number> = {
    jan: 1, january: 1, feb: 2, february: 2, mar: 3, march: 3, apr: 4, april: 4,
    may: 5, jun: 6, june: 6, jul: 7, july: 7, aug: 8, august: 8,
    sep: 9, sept: 9, september: 9, oct: 10, october: 10, nov: 11, november: 11, dec: 12, december: 12,
  };
  let y: number | null = null;
  let mo: number | null = null;
  let d: number | null = null;

  let m = /^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/.exec(s);
  if (m) {
    y = Number(m[1]!);
    mo = Number(m[2]!);
    d = Number(m[3]!);
  } else if ((m = /^(\d{1,2})\/(\d{1,2})\/(\d{2,4})$/.exec(s))) {
    mo = Number(m[1]!);
    d = Number(m[2]!);
    const yr = Number(m[3]!);
    y = m[3]!.length === 2 ? (yr < 30 ? 2000 + yr : 1900 + yr) : yr;
  } else if ((m = /^(\d{1,2})[-\s]([A-Za-z]+)[-\s](\d{2,4})$/.exec(s))) {
    d = Number(m[1]!);
    mo = months[m[2]!.toLowerCase()] ?? null;
    const yr = Number(m[3]!);
    y = m[3]!.length === 2 ? (yr < 30 ? 2000 + yr : 1900 + yr) : yr;
  } else if ((m = /^([A-Za-z]+)\s+(\d{1,2}),?\s+(\d{4})$/.exec(s))) {
    mo = months[m[1]!.toLowerCase()] ?? null;
    d = Number(m[2]!);
    y = Number(m[3]!);
  }
  if (y === null || mo === null || d === null || mo < 1 || mo > 12 || d < 1 || y < 1900 || y > 9999) return null;
  if (y === 1900 && mo === 2 && d === 29) return { dateSerial: 60, timeFrac };
  const maxD = daysInMonthExcel(y, mo);
  if (d > maxD) return null;
  const serial = ymdToExcelSerial(y, mo, d);
  return serial !== null ? { dateSerial: serial, timeFrac } : null;
}

/** RT20-13: Token-aware stripper removing OOXML `_xlfn._xlws.` / `_xlfn.` prefixes outside `"..."` and `'...'` literals. */
function stripXlfnPrefixesOutsideQuotes(formula: string): string {
  let out = "";
  let i = 0;
  const n = formula.length;
  while (i < n) {
    const ch = formula[i]!;
    if (ch === '"' || ch === "'") {
      const q = ch;
      out += ch;
      i++;
      while (i < n) {
        const c2 = formula[i]!;
        out += c2;
        i++;
        if (c2 === q) {
          if (formula[i] === q) {
            out += formula[i]!;
            i++;
            continue;
          }
          break;
        }
      }
      continue;
    }
    const prev = i > 0 ? formula[i - 1]! : "";
    const prevIsIdent = /[A-Za-z0-9_.]/.test(prev);
    if (!prevIsIdent) {
      const rest = formula.slice(i);
      // RT26-16 & v3.8.0: Strip `_xlfn.`, `_xlfn._xlws.`, `ORG.LIBREOFFICE.`, `ORG.OPENOFFICE.`, and Calc Add-in prefixes!
      const m = /^(?:(?:_xlfn\.(?:_xlws\.)?)?(?:org\.(?:libreoffice|openoffice)\.|com\.sun\.star\.sheet\.addin\.(?:pricingfunctions|datefunctions)\.)|_xlfn\.(?:_xlws\.)?)(?=[A-Za-z_][A-Za-z0-9_.]*\s*\()/i.exec(rest);
      if (m) {
        i += m[0].length;
        continue;
      }
    }
    out += ch;
    i++;
  }
  return out;
}

/** v3.0.0: Overflow-safe pre-scaled Smith's complex division `(a+bi)/(c+di)`. */
function complexDivSafe(aIn: number, bIn: number, cIn: number, dIn: number): [number, number] | null {
  if ((cIn === 0 && dIn === 0) || !Number.isFinite(aIn) || !Number.isFinite(bIn) || !Number.isFinite(cIn) || !Number.isFinite(dIn)) {
    return null;
  }
  let a = aIn;
  let b = bIn;
  let c = cIn;
  let d = dIn;
  const m2 = Math.max(Math.abs(c), Math.abs(d));
  if (m2 > 1e150 || m2 < 1e-150) {
    a /= m2;
    b /= m2;
    c /= m2;
    d /= m2;
  }
  let re: number;
  let im: number;
  if (Math.abs(c) >= Math.abs(d)) {
    const r = d / c;
    const denom = c + d * r;
    re = (a + b * r) / denom;
    im = (b - a * r) / denom;
  } else {
    const r = c / d;
    const denom = d + c * r;
    re = (a * r + b) / denom;
    im = (b * r - a) / denom;
  }
  return Number.isFinite(re) && Number.isFinite(im) ? [re, im] : null;
}

/** RT19-06 + RT91-14: Overflow/underflow-proof pre-scaled 2-pass mean/variance for `T.TEST` & `F.TEST`! */
function scaledMeanAndSd(nums: number[]): { mean: number; scale: number; ssNorm: number; varNorm: number; sdNorm: number; logScale: number } {
  const n = nums.length;
  let maxAbs = 0;
  for (let i = 0; i < n; i++) {
    const av = Math.abs(nums[i]!);
    if (av > maxAbs) maxAbs = av;
  }
  if (maxAbs === 0) return { mean: 0, scale: 0, ssNorm: 0, varNorm: 0, sdNorm: 0, logScale: -Infinity };
  const preScale = maxAbs >= 1e150 || maxAbs <= 1e-150 ? maxAbs : 1;
  const x0 = nums[0]! / preScale;
  let deltaSum = 0;
  for (let i = 0; i < n; i++) deltaSum += (nums[i]! / preScale - x0) / n;
  const meanP = x0 + deltaSum;
  let localScale = 0;
  for (let i = 0; i < n; i++) {
    const ad = Math.abs(nums[i]! / preScale - meanP);
    if (ad > localScale) localScale = ad;
  }
  if (localScale === 0) return { mean: meanP * preScale, scale: 0, ssNorm: 0, varNorm: 0, sdNorm: 0, logScale: -Infinity };
  let ssNorm = 0;
  for (let i = 0; i < n; i++) {
    const u = (nums[i]! / preScale - meanP) / localScale;
    ssNorm += u * u;
  }
  const varNorm = n > 1 ? ssNorm / (n - 1) : 0;
  const scale = localScale * preScale;
  const logScale = Math.log(localScale) + Math.log(preScale);
  return { mean: meanP * preScale, scale, ssNorm, varNorm, sdNorm: Math.sqrt(varNorm), logScale };
}

/** RT19-15: Collect raw cell scalars with `{ rows, cols }` dimensions AND defined-name range resolution! */
function collectRawCellsForStats(
  node: ExprNode,
  ctx: EvalContext,
): { values: EvalScalar[]; rows: number; cols: number; error?: EvalResult } {
  const resolved = resolveAstToRefNode(node, ctx);
  if (resolved?.kind === "range") {
    const sh = resolved.start.sheet ?? ctx.currentSheet;
    const r1 = Math.min(resolved.start.row, resolved.end.row);
    const r2 = Math.max(resolved.start.row, resolved.end.row);
    const c1 = Math.min(resolved.start.col, resolved.end.col);
    const c2 = Math.max(resolved.start.col, resolved.end.col);
    const rows = r2 - r1 + 1;
    const cols = c2 - c1 + 1;
    if (rows * cols > 50_000) {
      return { values: [], rows: 0, cols: 0, error: { status: "UNSUPPORTED", reason: "Range exceeds 50,000-cell bound." } };
    }
    const out: EvalScalar[] = [];
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        const res = ctx.getCellValue(sh, c, r);
        if (res.status !== "OK") return { values: [], rows: 0, cols: 0, error: res };
        out.push(res.value ?? null);
      }
    }
    return { values: out, rows, cols };
  }
  if (resolved?.kind === "ref") {
    const sh = resolved.ref.sheet ?? ctx.currentSheet;
    const res = ctx.getCellValue(sh, resolved.ref.col, resolved.ref.row);
    if (res.status !== "OK") return { values: [], rows: 0, cols: 0, error: res };
    return { values: [res.value ?? null], rows: 1, cols: 1 };
  }
  const ev = evaluateAst(node, ctx);
  if (ev.status !== "OK") return { values: [], rows: 0, cols: 0, error: ev };
  return { values: [ev.value ?? null], rows: 1, cols: 1 };
}

/** v2.9.0 + RT19-18: Strict Excel complex number parser (rejects leading/trailing whitespace with `#NUM!`). */
function parseExcelComplex(
  val: EvalScalar | undefined,
): { ok: true; re: number; im: number; suffix?: "i" | "j" } | { ok: false; errorCode: string } {
  if (val === null || val === undefined) return { ok: true, re: 0, im: 0 };
  if (typeof val === "boolean") return { ok: false, errorCode: "#VALUE!" };
  if (typeof val === "number") {
    return Number.isFinite(val) ? { ok: true, re: val, im: 0 } : { ok: false, errorCode: "#NUM!" };
  }
  // RT19-18: Excel rejects ANY whitespace (leading, trailing, or internal) in complex strings!
  const s = val;
  if (s.length === 0 || /\s/.test(s)) return { ok: false, errorCode: "#NUM!" };

  if (/^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/.test(s)) {
    const n = Number(s);
    return Number.isFinite(n) ? { ok: true, re: n, im: 0 } : { ok: false, errorCode: "#NUM!" };
  }

  const last = s[s.length - 1];
  if (last !== "i" && last !== "j") return { ok: false, errorCode: "#NUM!" };
  const suffix = last;
  const body = s.slice(0, -1);
  if (body === "" || body === "+") return { ok: true, re: 0, im: 1, suffix };
  if (body === "-") return { ok: true, re: 0, im: -1, suffix };

  if (/^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/.test(body)) {
    const im = Number(body);
    return Number.isFinite(im) ? { ok: true, re: 0, im, suffix } : { ok: false, errorCode: "#NUM!" };
  }

  let splitIdx = -1;
  for (let i = body.length - 1; i >= 1; i--) {
    const ch = body[i]!;
    const prev = body[i - 1]!;
    if ((ch === "+" || ch === "-") && prev !== "e" && prev !== "E") {
      splitIdx = i;
      break;
    }
  }
  if (splitIdx <= 0) return { ok: false, errorCode: "#NUM!" };
  const reStr = body.slice(0, splitIdx);
  const imStr = body.slice(splitIdx);
  if (!/^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/.test(reStr)) {
    return { ok: false, errorCode: "#NUM!" };
  }
  const re = Number(reStr);
  let im: number;
  if (imStr === "+") im = 1;
  else if (imStr === "-") im = -1;
  else if (/^[+-](?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/.test(imStr)) im = Number(imStr);
  else return { ok: false, errorCode: "#NUM!" };
  if (!Number.isFinite(re) || !Number.isFinite(im)) return { ok: false, errorCode: "#NUM!" };
  return { ok: true, re, im, suffix };
}

/** v2.9.0 + RT19-18 + RT61-22: Exact 15-sig-fig Excel complex formatter (`1e-10` -> `"1E-10"`, `0.30000000000000004` -> `"0.3"`). */
function formatExcelComplex(reIn: number, imIn: number, suffix: "i" | "j"): string {
  const clean = (x: number) => {
    if (!Number.isFinite(x) || Math.abs(x) === 0) return 0;
    const rounded = Number(x.toPrecision(15));
    return Math.abs(rounded) === 0 ? 0 : rounded;
  };
  const re = clean(reIn);
  const im = clean(imIn);
  const reStr = toExcelText(re);
  if (im === 0) return reStr;
  const imPart = im === 1 ? suffix : im === -1 ? `-${suffix}` : `${toExcelText(im)}${suffix}`;
  if (re === 0) return imPart;
  return im > 0 ? `${reStr}+${imPart}` : `${reStr}${imPart}`;
}

/** RT18-07 & v3.3.0 (RT23-01, RT23-14): Resolve direct ref/range, defined name, OR lazy OFFSET/INDIRECT ref with bounded depth! */
function resolveAstToRefNode(
  node: ExprNode,
  ctx: EvalContext,
  depth = 0,
): Extract<ExprNode, { kind: "ref" | "range" }> | null {
  const curDepth = Math.max(depth, ctx._refDepth ?? 0);
  if (curDepth >= 16) return null;
  if (node.kind === "ref" || node.kind === "range") return node;
  if (node.kind === "name") {
    const cleanName = node.name.replace(/^_xlpm\./i, "");
    const letBound = ctx._letBindings?.get(cleanName.toLowerCase());
    if (letBound?.status === "OK" && letBound.refNode) return letBound.refNode;
    if (ctx.resolveDefinedName) {
      const key = node.name.toLowerCase();
      if (ctx._activeNames?.has(key)) return null;
      const def = ctx.resolveDefinedName(node.name);
      if (def) {
        const sub = parseFormulaAst(def);
        if (sub.ast) {
          const nextNames = new Set(ctx._activeNames ?? []);
          nextNames.add(key);
          return resolveAstToRefNode(
            sub.ast,
            { ...ctx, _activeNames: nextNames, _refDepth: curDepth + 1 },
            curDepth + 1,
          );
        }
      }
    }
  }
  if (node.kind === "call" && (node.fn === "OFFSET" || node.fn === "LEGACY.OFFSET")) {
    if (node.fn === "LEGACY.OFFSET" && node.args.some((a) => a.kind === "empty_arg")) return null;
    const r = resolveOffsetRefNode(node.args, { ...ctx, _refDepth: curDepth + 1 }, node.fn === "LEGACY.OFFSET");
    return r.status === "OK" && r.refNode ? r.refNode : null;
  }
  if (node.kind === "call" && (node.fn === "INDIRECT" || node.fn === "LEGACY.INDIRECT")) {
    if (node.fn === "LEGACY.INDIRECT" && node.args.some((a) => a.kind === "empty_arg")) return null;
    const r = resolveIndirectRefNode(node.args, { ...ctx, _refDepth: curDepth + 1 });
    return r.status === "OK" && r.refNode ? r.refNode : null;
  }
  // RT78-18: Resolve INDEX, CHOOSE & IF reference returns so ROW(INDEX(...)) and OFFSET(INDEX(...),1,0) work!
  if (node.kind === "call" && (node.fn === "INDEX" || node.fn === "LEGACY.INDEX") && node.args.length >= 2 && node.args.length <= 3) {
    const childCtx: EvalContext = { ...ctx, _refDepth: curDepth + 1 };
    const baseRef = resolveAstToRefNode(node.args[0]!, childCtx, curDepth + 1);
    if (!baseRef) return null;
    const rRes = evaluateAst(node.args[1]!, childCtx);
    if (rRes.status !== "OK") return null;
    if (node.fn === "LEGACY.INDEX" && typeof rRes.value === "boolean") return null;
    const rIdx = Math.trunc(toArithNum(rRes.value));
    if (Number.isNaN(rIdx) || rIdx < 0) return null;
    const baseSh = baseRef.kind === "ref" ? baseRef.ref.sheet : baseRef.start.sheet;
    const r1 = baseRef.kind === "ref" ? baseRef.ref.row : Math.min(baseRef.start.row, baseRef.end.row);
    const r2 = baseRef.kind === "ref" ? baseRef.ref.row : Math.max(baseRef.start.row, baseRef.end.row);
    const c1 = baseRef.kind === "ref" ? baseRef.ref.col : Math.min(baseRef.start.col, baseRef.end.col);
    const c2 = baseRef.kind === "ref" ? baseRef.ref.col : Math.max(baseRef.start.col, baseRef.end.col);
    const nRows = r2 - r1 + 1;
    const nCols = c2 - c1 + 1;
    let cIdx = 1;
    if (node.args[2] && node.args[2].kind !== "empty_arg") {
      const cRes = evaluateAst(node.args[2]!, childCtx);
      if (cRes.status !== "OK") return null;
      if (node.fn === "LEGACY.INDEX" && typeof cRes.value === "boolean") return null;
      cIdx = Math.trunc(toArithNum(cRes.value));
      if (Number.isNaN(cIdx) || cIdx < 0) return null;
    } else if (nRows === 1 && nCols > 1) {
      if (rIdx === 0) return baseRef;
      if (rIdx > nCols) return null;
      return { kind: "ref", ref: { sheet: baseSh, col: c1 + rIdx - 1, row: r1, colAbs: false, rowAbs: false } };
    } else if (nRows > 1 && nCols > 1) {
      return rIdx === 0 ? baseRef : null;
    }
    if (rIdx === 0 && cIdx === 0) return baseRef;
    if (rIdx === 0) {
      if (cIdx < 1 || cIdx > nCols) return null;
      return {
        kind: "range",
        start: { sheet: baseSh, col: c1 + cIdx - 1, row: r1, colAbs: false, rowAbs: false },
        end: { sheet: baseSh, col: c1 + cIdx - 1, row: r2, colAbs: false, rowAbs: false },
      };
    }
    if (cIdx === 0) {
      if (rIdx < 1 || rIdx > nRows) return null;
      return {
        kind: "range",
        start: { sheet: baseSh, col: c1, row: r1 + rIdx - 1, colAbs: false, rowAbs: false },
        end: { sheet: baseSh, col: c2, row: r1 + rIdx - 1, colAbs: false, rowAbs: false },
      };
    }
    if (rIdx > nRows || cIdx > nCols) return null;
    return { kind: "ref", ref: { sheet: baseSh, col: c1 + cIdx - 1, row: r1 + rIdx - 1, colAbs: false, rowAbs: false } };
  }
  if (node.kind === "call" && (node.fn === "CHOOSE" || node.fn === "LEGACY.CHOOSE") && node.args.length >= 2) {
    const childCtx: EvalContext = { ...ctx, _refDepth: curDepth + 1 };
    const idxRes = evaluateAst(node.args[0]!, childCtx);
    if (idxRes.status !== "OK") return null;
    if (node.fn === "LEGACY.CHOOSE" && typeof idxRes.value === "boolean") return null;
    const n = Math.trunc(toArithNum(idxRes.value));
    if (!Number.isFinite(n) || n < 1 || n >= node.args.length) return null;
    return resolveAstToRefNode(node.args[n]!, childCtx, curDepth + 1);
  }
  if (node.kind === "call" && (node.fn === "IF" || node.fn === "LEGACY.IF") && node.args.length >= 2 && node.args.length <= 3) {
    const childCtx: EvalContext = { ...ctx, _refDepth: curDepth + 1 };
    const condRes = evaluateAst(node.args[0]!, childCtx);
    if (condRes.status !== "OK") return null;
    const v = condRes.value;
    const truthy = typeof v === "boolean" ? v : typeof v === "number" ? v !== 0 : v === null ? false : null;
    if (truthy === null) return null;
    const branch = truthy ? node.args[1]! : node.args[2];
    return branch ? resolveAstToRefNode(branch, childCtx, curDepth + 1) : null;
  }
  return null;
}

function resolveOffsetRefNode(
  args: ExprNode[],
  ctx: EvalContext,
  rejectBooleans = false,
): {
  status: "OK" | "UNSUPPORTED" | "ERROR";
  refNode?: Extract<ExprNode, { kind: "ref" | "range" }>;
  errorCode?: string;
  reason?: string;
} {
  if ((ctx._refDepth ?? 0) >= 16) return { status: "ERROR", errorCode: "#REF!", reason: "Circular OFFSET depth exceeded." };
  if (args.length < 3 || args.length > 5) return { status: "ERROR", errorCode: "#VALUE!" };
  const childCtx: EvalContext = { ...ctx, _refDepth: (ctx._refDepth ?? 0) + 1 };
  const baseRef = resolveAstToRefNode(args[0]!, childCtx, childCtx._refDepth);
  if (!baseRef) return { status: "ERROR", errorCode: "#VALUE!" };
  const rOffRes = evaluateAst(args[1]!, childCtx);
  if (rOffRes.status !== "OK") return rOffRes;
  const cOffRes = evaluateAst(args[2]!, childCtx);
  if (cOffRes.status !== "OK") return cOffRes;
  // RT78-17: Enforce consistent boolean rejection in LEGACY.OFFSET!
  if (rejectBooleans && (typeof rOffRes.value === "boolean" || typeof cOffRes.value === "boolean")) {
    return { status: "ERROR", errorCode: "#VALUE!" };
  }
  const rOff = toArithNum(rOffRes.value);
  const cOff = toArithNum(cOffRes.value);
  if (Number.isNaN(rOff) || Number.isNaN(cOff) || !Number.isFinite(rOff) || !Number.isFinite(cOff)) {
    return { status: "ERROR", errorCode: "#VALUE!" };
  }
  const baseSheet = baseRef.kind === "ref" ? baseRef.ref.sheet : baseRef.start.sheet;
  const baseR1 = baseRef.kind === "ref" ? baseRef.ref.row : Math.min(baseRef.start.row, baseRef.end.row);
  const baseC1 = baseRef.kind === "ref" ? baseRef.ref.col : Math.min(baseRef.start.col, baseRef.end.col);
  const baseH = baseRef.kind === "ref" ? 1 : Math.abs(baseRef.end.row - baseRef.start.row) + 1;
  const baseW = baseRef.kind === "ref" ? 1 : Math.abs(baseRef.end.col - baseRef.start.col) + 1;
  let height = baseH;
  let width = baseW;
  if (args[3] && args[3].kind !== "empty_arg") {
    const hRes = evaluateAst(args[3]!, childCtx);
    if (hRes.status !== "OK") return hRes;
    if (rejectBooleans && typeof hRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
    const hn = toArithNum(hRes.value);
    if (Number.isNaN(hn) || !Number.isFinite(hn)) return { status: "ERROR", errorCode: "#VALUE!" };
    height = Math.trunc(hn);
  }
  if (args[4] && args[4].kind !== "empty_arg") {
    const wRes = evaluateAst(args[4]!, childCtx);
    if (wRes.status !== "OK") return wRes;
    if (rejectBooleans && typeof wRes.value === "boolean") return { status: "ERROR", errorCode: "#VALUE!" };
    const wn = toArithNum(wRes.value);
    if (Number.isNaN(wn) || !Number.isFinite(wn)) return { status: "ERROR", errorCode: "#VALUE!" };
    width = Math.trunc(wn);
  }
  if (height === 0 || width === 0) return { status: "ERROR", errorCode: "#REF!" };
  const startRowRaw = baseR1 + Math.trunc(rOff);
  const startColRaw = baseC1 + Math.trunc(cOff);
  const r1 = height > 0 ? startRowRaw : startRowRaw + height + 1;
  const r2 = height > 0 ? startRowRaw + height - 1 : startRowRaw;
  const c1 = width > 0 ? startColRaw : startColRaw + width + 1;
  const c2 = width > 0 ? startColRaw + width - 1 : startColRaw;
  if (r1 < 1 || c1 < 1 || r2 > 1_048_576 || c2 > 16_384) {
    return { status: "ERROR", errorCode: "#REF!" };
  }
  if (r1 === r2 && c1 === c2) {
    return { status: "OK", refNode: { kind: "ref", ref: { sheet: baseSheet, col: c1, row: r1, colAbs: false, rowAbs: false } } };
  }
  return {
    status: "OK",
    refNode: {
      kind: "range",
      start: { sheet: baseSheet, col: c1, row: r1, colAbs: false, rowAbs: false },
      end: { sheet: baseSheet, col: c2, row: r2, colAbs: false, rowAbs: false },
    },
  };
}

function resolveIndirectRefNode(
  args: ExprNode[],
  ctx: EvalContext,
): {
  status: "OK" | "UNSUPPORTED" | "ERROR";
  refNode?: Extract<ExprNode, { kind: "ref" | "range" }>;
  errorCode?: string;
  reason?: string;
} {
  if ((ctx._refDepth ?? 0) >= 16) return { status: "ERROR", errorCode: "#REF!", reason: "Circular INDIRECT depth exceeded." };
  if (args.length < 1 || args.length > 2) return { status: "ERROR", errorCode: "#VALUE!" };
  const childCtx: EvalContext = { ...ctx, _refDepth: (ctx._refDepth ?? 0) + 1 };
  const txtRes = evaluateAst(args[0]!, childCtx);
  if (txtRes.status !== "OK") return txtRes;
  const refText = toExcelText(txtRes.value).trim();
  if (!refText) return { status: "ERROR", errorCode: "#REF!" };
  let isA1 = true;
  if (args[1] && args[1].kind !== "empty_arg") {
    const a1Res = evaluateAst(args[1]!, childCtx);
    if (a1Res.status !== "OK") return a1Res;
    if (typeof a1Res.value === "boolean") {
      isA1 = a1Res.value;
    } else {
      const n = toArithNum(a1Res.value);
      if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
      isA1 = n !== 0;
    }
  }
  const parsedRef = isA1
    ? parseIndirectA1Ref(refText, childCtx)
    : parseIndirectR1C1Ref(refText, ctx.currentRow ?? 1, ctx.currentCol ?? 1);
  if (!parsedRef) return { status: "ERROR", errorCode: "#REF!" };
  const targetSh = parsedRef.kind === "ref" ? parsedRef.ref.sheet : parsedRef.start.sheet;
  if (targetSh && ctx.getSheetIndex && ctx.getSheetIndex(targetSh) === undefined) {
    return { status: "ERROR", errorCode: "#REF!" };
  }
  return { status: "OK", refNode: parsedRef };
}

// --- v3.3.0 Helper Suite: INDIRECT, OLS Regression, Odd-First Bond, XMATCH, Elementwise Matrix & UTF-8 Byte Text ---

// RT23-22: Strict INDIRECT A1 ref regex rejects unquoted spaces in sheet names ("Sheet 1!A1" -> #REF!, "'Sheet 1'!A1" -> OK!)
const STRICT_INDIRECT_A1_RE = /^(?:(?:'((?:[^']|'')+)'|([A-Za-z0-9_.\u00A0&\-]+))!)?(\$?)([A-Za-z]{1,3})(\$?)(\d+)$/;

function parseStrictIndirectCellRef(raw: string): CellCoord | null {
  const m = STRICT_INDIRECT_A1_RE.exec(raw.trim());
  if (!m) return null;
  const sheet = m[1] ? m[1].replace(/''/g, "'") : m[2];
  const col = colLetterToIndex(m[4]!);
  const row = Number.parseInt(m[6]!, 10);
  if (col < 1 || col > 16384 || row < 1 || row > 1048576) return null;
  return { sheet, col, row, colAbs: m[3] === "$", rowAbs: m[5] === "$" };
}

function parseIndirectA1Ref(
  raw: string,
  ctx: EvalContext,
): Extract<ExprNode, { kind: "ref" | "range" }> | null {
  const trimmed = raw.trim();
  if (!trimmed || /\[\d+\]/.test(trimmed)) return null;
  // Support defined names inside INDIRECT("RevenueRange") with RT23-01 circular-name protection!
  if (/^[A-Za-z_][A-Za-z0-9_.]*$/.test(trimmed) && !parseStrictIndirectCellRef(trimmed) && ctx.resolveDefinedName) {
    const key = trimmed.toLowerCase();
    if (ctx._activeNames?.has(key) || (ctx._refDepth ?? 0) >= 16) return null;
    const def = ctx.resolveDefinedName(trimmed);
    if (def) {
      const parsed = parseFormulaAst(def);
      if (parsed.ast) {
        const nextNames = new Set(ctx._activeNames ?? []);
        nextNames.add(key);
        return resolveAstToRefNode(
          parsed.ast,
          { ...ctx, _activeNames: nextNames, _refDepth: (ctx._refDepth ?? 0) + 1 },
          (ctx._refDepth ?? 0) + 1,
        );
      }
    }
  }
  const colonIdx = trimmed.indexOf(":");
  if (colonIdx >= 0) {
    const left = trimmed.slice(0, colonIdx).trim();
    const right = trimmed.slice(colonIdx + 1).trim();
    const s = parseStrictIndirectCellRef(left);
    const e = parseStrictIndirectCellRef(right);
    if (!s || !e) return null;
    // RT23-14: Reject cross-sheet range endpoints ("S!A1:OTHER!A2" -> #REF!)
    if (e.sheet && s.sheet && e.sheet.toLowerCase() !== s.sheet.toLowerCase()) return null;
    if (e.sheet && !s.sheet) return null;
    if (s.sheet && !e.sheet) e.sheet = s.sheet;
    return { kind: "range", start: s, end: e };
  }
  const single = parseStrictIndirectCellRef(trimmed);
  return single ? { kind: "ref", ref: single } : null;
}

function parseSingleR1C1(part: string, curRow: number, curCol: number): CellCoord | null {
  // RT23-22: Support full R1C1 AND single-axis R / C / R1 / C1 / R[-1] / C[1] references!
  const m =
    /^(?:(?:'((?:[^']|'')+)'|([A-Za-z0-9_.\u00A0&\-]+))!)?(?:[Rr](?:\[(-?\d+)\]|(\d+))?)?(?:[Cc](?:\[(-?\d+)\]|(\d+))?)?$/.exec(
      part.trim(),
    );
  if (!m) return null;
  const body = part.trim().replace(/^(?:(?:'(?:[^']|'')+'|[A-Za-z0-9_.\u00A0&\-]+)!)/, "");
  if (!body || !/[RrCc]/.test(body)) return null;
  const sheet = m[1] ? m[1].replace(/''/g, "'") : m[2];
  const row = m[3] !== undefined ? curRow + Number.parseInt(m[3], 10) : m[4] !== undefined ? Number.parseInt(m[4], 10) : curRow;
  const col = m[5] !== undefined ? curCol + Number.parseInt(m[5], 10) : m[6] !== undefined ? Number.parseInt(m[6], 10) : curCol;
  if (row < 1 || row > 1_048_576 || col < 1 || col > 16_384) return null;
  return { sheet, row, col, rowAbs: m[4] !== undefined, colAbs: m[6] !== undefined };
}

function parseIndirectR1C1Ref(
  raw: string,
  curRow: number,
  curCol: number,
): Extract<ExprNode, { kind: "ref" | "range" }> | null {
  const trimmed = raw.trim();
  // RT78-02: Allow positive/zero relative R1C1 offsets (`R[1]C1`, `R[0]C[2]`) while still rejecting external workbook prefixes (`[1]Sheet!R1C1`)!
  if (!trimmed || /^(?:'?\[\d+\]|\[[^\]]+\.xls)/i.test(trimmed)) return null;
  const colonIdx = trimmed.indexOf(":");
  if (colonIdx >= 0) {
    const s = parseSingleR1C1(trimmed.slice(0, colonIdx), curRow, curCol);
    const e = parseSingleR1C1(trimmed.slice(colonIdx + 1), curRow, curCol);
    if (!s || !e) return null;
    if (e.sheet && s.sheet && e.sheet.toLowerCase() !== s.sheet.toLowerCase()) return null;
    if (e.sheet && !s.sheet) return null;
    if (s.sheet && !e.sheet) e.sheet = s.sheet;
    return { kind: "range", start: s, end: e };
  }
  const single = parseSingleR1C1(trimmed, curRow, curCol);
  return single ? { kind: "ref", ref: single } : null;
}

interface OlsRegressionResult {
  slope: number;
  intercept: number;
  seSlope: number;
  seIntercept: number;
  r2: number;
  seY: number;
  fStat: number;
  df: number;
  ssReg: number;
  ssResid: number;
}

function computeSimpleOlsRegression(xs: number[], ys: number[], useConst: boolean): OlsRegressionResult | null {
  const n = xs.length;
  if (n < 1 || ys.length !== n) return null;
  // RT83-13: Scale extreme magnitudes (>1e100 or <1e-100) to prevent sxx/syy overflow to Infinity while keeping exact direct math for normal magnitudes!
  let maxAbsX = 0;
  let maxAbsY = 0;
  for (let i = 0; i < n; i++) {
    const ax = Math.abs(xs[i]!);
    const ay = Math.abs(ys[i]!);
    if (ax > maxAbsX) maxAbsX = ax;
    if (ay > maxAbsY) maxAbsY = ay;
  }
  const sxScale = maxAbsX > 1e100 || (maxAbsX > 0 && maxAbsX < 1e-100) ? maxAbsX : 1;
  const syScale = maxAbsY > 1e100 || (maxAbsY > 0 && maxAbsY < 1e-100) ? maxAbsY : 1;
  const scaledXs = sxScale === 1 ? xs : xs.map((x) => x / sxScale);
  const scaledYs = syScale === 1 ? ys : ys.map((y) => y / syScale);
  const slopeFactor = syScale / sxScale;

  let slopeScaled: number;
  let interceptScaled: number;
  let ssRegScaled: number;
  let ssResidScaled: number;
  let seSlopeScaled: number;
  let seInterceptScaled: number;
  let seYScaled: number;
  let df: number;
  let syyScaled: number;

  if (useConst) {
    let sx = 0;
    let sy = 0;
    for (let i = 0; i < n; i++) {
      sx += scaledXs[i]!;
      sy += scaledYs[i]!;
    }
    const mx = sx / n;
    const my = sy / n;
    let sxx = 0;
    let sxy = 0;
    let syy = 0;
    for (let i = 0; i < n; i++) {
      const dx = scaledXs[i]! - mx;
      const dy = scaledYs[i]! - my;
      sxx += dx * dx;
      sxy += dx * dy;
      syy += dy * dy;
    }
    if (sxx === 0 || !Number.isFinite(sxx)) return null;
    slopeScaled = sxy / sxx;
    interceptScaled = my - slopeScaled * mx;
    let ssResid = 0;
    for (let i = 0; i < n; i++) {
      const err = scaledYs[i]! - (slopeScaled * scaledXs[i]! + interceptScaled);
      ssResid += err * err;
    }
    // RT83-13: Clamp tiny IEEE-754 floating-point noise on exact collinear lines to 0 so F-stat cleanly emits #NUM!
    if (ssResid <= 1e-24 * Math.max(1, syy)) ssResid = 0;
    ssResidScaled = ssResid;
    syyScaled = syy;
    ssRegScaled = Math.max(0, syy - ssResid);
    df = Math.max(0, n - 2);
    seYScaled = df > 0 ? Math.sqrt(ssResid / df) : 0;
    seSlopeScaled = df > 0 ? seYScaled / Math.sqrt(sxx) : 0;
    seInterceptScaled = df > 0 ? seYScaled * Math.sqrt(1 / n + (mx * mx) / sxx) : 0;
  } else {
    let sxx = 0;
    let sxy = 0;
    let syy = 0;
    for (let i = 0; i < n; i++) {
      sxx += scaledXs[i]! * scaledXs[i]!;
      sxy += scaledXs[i]! * scaledYs[i]!;
      syy += scaledYs[i]! * scaledYs[i]!;
    }
    if (sxx === 0 || !Number.isFinite(sxx)) return null;
    slopeScaled = sxy / sxx;
    interceptScaled = 0;
    let ssResid = 0;
    for (let i = 0; i < n; i++) {
      const err = scaledYs[i]! - slopeScaled * scaledXs[i]!;
      ssResid += err * err;
    }
    if (ssResid <= 1e-24 * Math.max(1, syy)) ssResid = 0;
    ssResidScaled = ssResid;
    syyScaled = syy;
    ssRegScaled = Math.max(0, syy - ssResid);
    df = Math.max(0, n - 1);
    seYScaled = df > 0 ? Math.sqrt(ssResid / df) : 0;
    seSlopeScaled = df > 0 ? seYScaled / Math.sqrt(sxx) : 0;
    seInterceptScaled = 0;
  }

  const slope = slopeScaled * slopeFactor;
  const intercept = interceptScaled * syScale;
  const seSlope = seSlopeScaled * slopeFactor;
  const seIntercept = seInterceptScaled * syScale;
  const seY = seYScaled * syScale;
  const ssReg = ssRegScaled * syScale * syScale;
  const ssResid = ssResidScaled * syScale * syScale;
  const r2 = syyScaled === 0 ? 1 : ssRegScaled / syyScaled;
  const fStat = df > 0 && ssResidScaled > 0 ? ssRegScaled / (ssResidScaled / df) : 0;
  return { slope, intercept, seSlope, seIntercept, r2, seY, fStat, df, ssReg, ssResid };
}

function dayCountBetweenBondPoints(p1: BondDatePoint, p2: BondDatePoint, basis: number): number {
  if (basis === 0) {
    const origD1 = p1.d;
    let d1 = p1.d;
    let d2 = p2.d;
    const eomFeb1 = isEndOfFebExcel(p1.y, p1.m, d1);
    const eomFeb2 = isEndOfFebExcel(p2.y, p2.m, d2);
    if (eomFeb1 && eomFeb2) d2 = 30;
    if (d2 === 31 && origD1 >= 30) d2 = 30;
    if (eomFeb1 || d1 === 31) d1 = 30;
    return (p2.y - p1.y) * 360 + (p2.m - p1.m) * 30 + (d2 - d1);
  }
  if (basis === 4) {
    const d1 = Math.min(p1.d, 30);
    const d2 = Math.min(p2.d, 30);
    return (p2.y - p1.y) * 360 + (p2.m - p1.m) * 30 + (d2 - d1);
  }
  return p2.serial - p1.serial;
}

function computeOddFirstBondPrice(
  settlement: number,
  maturity: number,
  issue: number,
  firstCoupon: number,
  rate: number,
  yld: number,
  redemption: number,
  freq: number,
  basis: number,
): number | null {
  const fcYmd = excelSerialToYmd(firstCoupon);
  const matYmd = excelSerialToYmd(maturity);
  const setYmd = excelSerialToYmd(settlement);
  const issYmd = excelSerialToYmd(issue);
  if (!fcYmd || !matYmd || !setYmd || !issYmd) return null;

  const step = 12 / freq;
  // RT23-15: Determine EOM from BOTH firstCoupon AND maturity so a 28th-of-month bond landing on non-leap Feb 28 does NOT jump to Aug 31!
  const fcIsEom =
    fcYmd.d === daysInMonthExcel(fcYmd.y, fcYmd.m) &&
    matYmd.d === daysInMonthExcel(matYmd.y, matYmd.m);
  const fcPt: BondDatePoint = { serial: firstCoupon, y: fcYmd.y, m: fcYmd.m, d: fcYmd.d };
  const setPt: BondDatePoint = { serial: settlement, y: setYmd.y, m: setYmd.m, d: setYmd.d };
  const issPt: BondDatePoint = { serial: issue, y: issYmd.y, m: issYmd.m, d: issYmd.d };

  // Count total coupons N from firstCoupon (inclusive) through maturity (inclusive)
  // Step forward from firstCoupon until reaching maturity (exact cadence check!)
  let nCoup = 1;
  let guard = 0;
  while (guard++ < 4000) {
    const nextPt = addMonthsBondPoint(fcYmd.y, fcYmd.m, fcYmd.d, nCoup * step, fcIsEom);
    if (!nextPt) return null;
    if (nextPt.serial === maturity) {
      nCoup += 1;
      break;
    }
    if (nextPt.serial > maturity) {
      // Allow EOM/month-alignment check (matching Excel ODDFPRICE when maturity is on coupon grid)
      if (nextPt.y === matYmd.y && nextPt.m === matYmd.m && matYmd.d === daysInMonthExcel(matYmd.y, matYmd.m)) {
        nCoup += 1;
        break;
      }
      return null;
    }
    nCoup++;
  }
  if (guard >= 4000) return null;

  const prevCoup = addMonthsBondPoint(fcYmd.y, fcYmd.m, fcYmd.d, -step, fcIsEom);
  if (!prevCoup) return null;

  const rPer = 1 + yld / freq;
  if (rPer <= 0) return null;
  const coupPay = (100 * rate) / freq;

  // Short first coupon period: prevCoup <= issue < firstCoupon
  if (prevCoup.serial <= issue) {
    const eDays =
      basis === 1 ? firstCoupon - prevCoup.serial : basis === 3 ? 365 / freq : 360 / freq;
    if (eDays <= 0) return null;
    const dsc = dayCountBetweenBondPoints(setPt, fcPt, basis);
    const dfc = dayCountBetweenBondPoints(issPt, fcPt, basis);
    const aDays = dayCountBetweenBondPoints(issPt, setPt, basis);
    const dscFrac = dsc / eDays;
    const dfcFrac = dfc / eDays;
    const aFrac = aDays / eDays;
    const t1 = redemption / Math.pow(rPer, nCoup - 1 + dscFrac);
    const t2 = (coupPay * dfcFrac) / Math.pow(rPer, dscFrac);
    let t3 = 0;
    for (let k = 2; k <= nCoup; k++) {
      t3 += coupPay / Math.pow(rPer, k - 1 + dscFrac);
    }
    return t1 + t2 + t3 - coupPay * aFrac;
  }

  // Long first coupon period: walk quasi-coupon dates backward from firstCoupon until q_k <= issue
  const qPts: BondDatePoint[] = [fcPt];
  for (let k = 1; k <= 200; k++) {
    const qp = addMonthsBondPoint(fcYmd.y, fcYmd.m, fcYmd.d, -k * step, fcIsEom);
    if (!qp) return null;
    qPts.push(qp);
    if (qp.serial <= issue) break;
  }
  const nc = qPts.length - 1;
  if (qPts[nc]!.serial > issue) return null;

  let sumDc = 0;
  let sumA = 0;
  let sumDsc = 0;
  for (let j = 1; j <= nc; j++) {
    const qEnd = qPts[j - 1]!;
    const qStart = qPts[j]!;
    const nl = basis === 1 ? qEnd.serial - qStart.serial : basis === 3 ? 365 / freq : 360 / freq;
    if (nl <= 0) return null;

    // Issue-to-first-coupon fraction in quasi-period j
    const dcStart = issPt.serial > qStart.serial ? issPt : qStart;
    if (dcStart.serial < qEnd.serial) {
      sumDc += dayCountBetweenBondPoints(dcStart, qEnd, basis) / nl;
    }
    // Issue-to-settlement accrued fraction in quasi-period j
    const aStart = issPt.serial > qStart.serial ? issPt : qStart;
    const aEnd = setPt.serial < qEnd.serial ? setPt : qEnd;
    if (aStart.serial < aEnd.serial) {
      sumA += dayCountBetweenBondPoints(aStart, aEnd, basis) / nl;
    }
    // Settlement-to-first-coupon remaining fraction in quasi-period j
    const dscStart = setPt.serial > qStart.serial ? setPt : qStart;
    if (dscStart.serial < qEnd.serial) {
      sumDsc += dayCountBetweenBondPoints(dscStart, qEnd, basis) / nl;
    }
  }
  const t1 = redemption / Math.pow(rPer, nCoup - 1 + sumDsc);
  const t2 = (coupPay * sumDc) / Math.pow(rPer, sumDsc);
  let t3 = 0;
  for (let k = 2; k <= nCoup; k++) {
    t3 += coupPay / Math.pow(rPer, k - 1 + sumDsc);
  }
  return t1 + t2 + t3 - coupPay * sumA;
}

function computeOddFirstBondYield(
  settlement: number,
  maturity: number,
  issue: number,
  firstCoupon: number,
  rate: number,
  pr: number,
  redemption: number,
  freq: number,
  basis: number,
): number | null {
  const f = (y: number): number | null => {
    const p = computeOddFirstBondPrice(settlement, maturity, issue, firstCoupon, rate, y, redemption, freq, basis);
    return p === null ? null : p - pr;
  };
  // Bracket root on (-freq + 1e-6, hi)
  let lo = 0;
  let fLo = f(lo);
  if (fLo === null) return null;
  if (Math.abs(fLo) < 1e-12) return 0;

  let hi: number;
  if (fLo > 0) {
    // Need higher yield to lower price
    hi = Math.max(0.1, rate * 2);
    let fHi = f(hi);
    let guard = 0;
    while (fHi !== null && fHi > 0 && guard++ < 60) {
      hi *= 2;
      fHi = f(hi);
    }
    if (fHi === null || fHi > 0) return null;
  } else {
    // Need negative yield to raise price
    hi = 0;
    let fHi = fLo;
    lo = -0.05;
    let fNeg = f(lo);
    let guard = 0;
    while (fNeg !== null && fNeg < 0 && lo > -freq + 1e-4 && guard++ < 40) {
      lo = Math.max(-freq + 1e-5, lo * 2);
      fNeg = f(lo);
    }
    if (fNeg === null || fNeg < 0) return null;
    fLo = fNeg;
    if (Math.abs(fHi) < 1e-12) return hi;
  }

  // Safeguarded bisection + secant to 1e-12 tolerance
  let a = lo;
  let b = hi;
  let fa = f(a);
  let fb = f(b);
  if (fa === null || fb === null) return null;
  for (let iter = 0; iter < 120; iter++) {
    const mid = 0.5 * (a + b);
    const fm = f(mid);
    if (fm === null) return null;
    if (Math.abs(fm) < 1e-11 || Math.abs(b - a) < 1e-12) return mid;
    if ((fa > 0 && fm > 0) || (fa < 0 && fm < 0)) {
      a = mid;
      fa = fm;
    } else {
      b = mid;
      fb = fm;
    }
  }
  return 0.5 * (a + b);
}

function executeXMatchSearch(
  lookup: EvalScalar,
  values: EvalScalar[],
  matchMode: number,
  searchMode: number,
): number {
  const n = values.length;
  if (n === 0) return -1;
  const exactEq = (v: EvalScalar): boolean => {
    if (typeof v === "string" && typeof lookup === "string") return v.toLowerCase() === lookup.toLowerCase();
    return v === lookup;
  };
  if (matchMode === 0 || matchMode === 2) {
    const useWildcard = matchMode === 2 && typeof lookup === "string";
    const isMatch = (v: EvalScalar): boolean => {
      if (useWildcard) return typeof v === "string" && matchExcelWildcard(lookup, v);
      return exactEq(v);
    };
    if (searchMode === -1) {
      for (let i = n - 1; i >= 0; i--) if (isMatch(values[i] ?? null)) return i;
      return -1;
    }
    if ((searchMode === 2 || searchMode === -2) && !useWildcard) {
      const asc = searchMode === 2;
      let lo = 0;
      let hi = n - 1;
      while (lo <= hi) {
        const mid = (lo + hi) >> 1;
        const v = values[mid] ?? null;
        if (exactEq(v)) return mid;
        // RT23-13: In binary search, blank cells (null) NEVER coerce to 0 — scan past contiguous blanks cleanly!
        if (v === null) {
          let left = mid - 1;
          while (left >= lo && (values[left] ?? null) === null) left--;
          let right = mid + 1;
          while (right <= hi && (values[right] ?? null) === null) right++;
          if (right <= hi) {
            const rv = values[right]!;
            if (exactEq(rv)) return right;
            const rCmp = excelCompareScalars(rv, lookup);
            if ((asc && rCmp < 0) || (!asc && rCmp > 0)) {
              lo = right + 1;
              continue;
            }
          }
          hi = left;
          continue;
        }
        const cmp = excelCompareScalars(v, lookup);
        if ((asc && cmp < 0) || (!asc && cmp > 0)) lo = mid + 1;
        else hi = mid - 1;
      }
      return -1;
    }
    for (let i = 0; i < n; i++) if (isMatch(values[i] ?? null)) return i;
    return -1;
  }

  // Approximate match: -1 (exact or next smaller), 1 (exact or next larger)
  let bestIdx = -1;
  let bestVal: EvalScalar = null;
  const start = searchMode === -1 ? n - 1 : 0;
  const step = searchMode === -1 ? -1 : 1;
  for (let i = start; i >= 0 && i < n; i += step) {
    const v = values[i] ?? null;
    if (v === null) continue;
    if (typeof v !== typeof lookup) continue;
    const cmp = excelCompareScalars(v, lookup);
    if (cmp === 0) return i;
    if (matchMode === -1 && cmp < 0) {
      if (bestIdx === -1 || excelCompareScalars(v, bestVal) > 0) {
        bestIdx = i;
        bestVal = v;
      }
    } else if (matchMode === 1 && cmp > 0) {
      if (bestIdx === -1 || excelCompareScalars(v, bestVal) < 0) {
        bestIdx = i;
        bestVal = v;
      }
    }
  }
  return bestIdx;
}

function evalElementwiseMatrix(
  node: ExprNode,
  ctx: EvalContext,
): { status: "OK" | "UNSUPPORTED" | "ERROR"; matrix: EvalScalar[][]; errorCode?: string; reason?: string } {
  if (node.kind === "unary") {
    const am = evalElementwiseMatrix(node.arg, ctx);
    if (am.status !== "OK") return am;
    const out: EvalScalar[][] = [];
    for (const row of am.matrix) {
      const rOut: EvalScalar[] = [];
      for (const v of row) {
        const n = toArithNum(v);
        if (Number.isNaN(n)) return { status: "ERROR", matrix: [], errorCode: "#VALUE!" };
        rOut.push(node.op === "-" ? -n : node.op === "%" ? n / 100 : n);
      }
      out.push(rOut);
    }
    return { status: "OK", matrix: out };
  }
  if (node.kind === "binary") {
    const lm = evalElementwiseMatrix(node.left, ctx);
    if (lm.status !== "OK") return lm;
    const rm = evalElementwiseMatrix(node.right, ctx);
    if (rm.status !== "OK") return rm;
    const lRows = lm.matrix.length;
    const lCols = lm.matrix[0]?.length ?? 1;
    const rRows = rm.matrix.length;
    const rCols = rm.matrix[0]?.length ?? 1;
    // RT23-11: Strict broadcast check — only size 1 may broadcast; mismatched sizes (e.g. 2 vs 4) return #N/A!
    if ((lRows !== rRows && lRows !== 1 && rRows !== 1) || (lCols !== rCols && lCols !== 1 && rCols !== 1)) {
      return { status: "ERROR", matrix: [], errorCode: "#N/A" };
    }
    const rows = Math.max(lRows, rRows);
    const cols = Math.max(lCols, rCols);
    const out: EvalScalar[][] = [];
    for (let r = 0; r < rows; r++) {
      const row: EvalScalar[] = [];
      for (let c = 0; c < cols; c++) {
        const lv = lm.matrix[lRows === 1 ? 0 : r]?.[lCols === 1 ? 0 : c] ?? null;
        const rv = rm.matrix[rRows === 1 ? 0 : r]?.[rCols === 1 ? 0 : c] ?? null;
        if (["=", "<>", "<", "<=", ">", ">="].includes(node.op)) {
          // RT23-11: In Excel, blank cell (null) equals "" under = and <>!
          const blankEqEmpty = (lv === null && rv === "") || (lv === "" && rv === null);
          const cmp = blankEqEmpty ? 0 : excelCompareScalars(lv, rv);
          row.push(
            node.op === "="
              ? cmp === 0
              : node.op === "<>"
                ? cmp !== 0
                : node.op === "<"
                  ? cmp < 0
                  : node.op === "<="
                    ? cmp <= 0
                    : node.op === ">"
                      ? cmp > 0
                      : cmp >= 0,
          );
        } else if (node.op === "&") {
          row.push(`${lv ?? ""}${rv ?? ""}`);
        } else {
          const ln = toArithNum(lv);
          const rn = toArithNum(rv);
          if (Number.isNaN(ln) || Number.isNaN(rn)) return { status: "ERROR", matrix: [], errorCode: "#VALUE!" };
          if (node.op === "+") row.push(ln + rn);
          else if (node.op === "-") row.push(ln - rn);
          else if (node.op === "*") row.push(ln * rn);
          else if (node.op === "/") {
            if (rn === 0) return { status: "ERROR", matrix: [], errorCode: "#DIV/0!" };
            row.push(ln / rn);
          } else if (node.op === "^") {
            if (ln === 0 && rn === 0) return { status: "ERROR", matrix: [], errorCode: "#NUM!" };
            const pw = Math.pow(ln, rn);
            if (!Number.isFinite(pw)) return { status: "ERROR", matrix: [], errorCode: "#NUM!" };
            row.push(pw);
          } else {
            return { status: "UNSUPPORTED", matrix: [], reason: `Unsupported matrix operator ${node.op}` };
          }
        }
      }
      out.push(row);
    }
    return { status: "OK", matrix: out };
  }
  return getRangeMatrix(node, ctx);
}

const UTF8_ENC = new TextEncoder();

function sliceUtf8BytesLeft(str: string, maxBytes: number): string {
  let bytes = 0;
  let out = "";
  for (const ch of str) {
    const bl = UTF8_ENC.encode(ch).length;
    if (bytes + bl > maxBytes) break;
    out += ch;
    bytes += bl;
  }
  return out;
}

function sliceUtf8BytesRight(str: string, maxBytes: number): string {
  const chars = [...str];
  let bytes = 0;
  const kept: string[] = [];
  for (let i = chars.length - 1; i >= 0; i--) {
    const bl = UTF8_ENC.encode(chars[i]!).length;
    if (bytes + bl > maxBytes) break;
    kept.push(chars[i]!);
    bytes += bl;
  }
  return kept.reverse().join("");
}

function sliceUtf8BytesMid(str: string, startByte1: number, countBytes: number): string {
  const start0 = startByte1 - 1;
  const end0 = start0 + countBytes;
  let pos = 0;
  let out = "";
  for (const ch of str) {
    const bl = UTF8_ENC.encode(ch).length;
    if (pos >= start0 && pos + bl <= end0) {
      out += ch;
    }
    pos += bl;
    if (pos >= end0) break;
  }
  return out;
}

/** RT23-18: Byte-safe REPLACEB that NEVER silently deletes intact multi-byte characters when countBytes === 0! */
function replaceUtf8Bytes(oldTxt: string, startByte1: number, countBytes: number, newTxt: string): string {
  const start0 = startByte1 - 1;
  const end0 = start0 + countBytes;
  let pos = 0;
  let prefix = "";
  let suffix = "";
  for (const ch of oldTxt) {
    const bl = UTF8_ENC.encode(ch).length;
    const chEnd = pos + bl;
    if (countBytes === 0) {
      if (chEnd <= start0) prefix += ch;
      else suffix += ch;
    } else {
      if (chEnd <= start0) prefix += ch;
      else if (pos >= end0) suffix += ch;
    }
    pos = chEnd;
  }
  return `${prefix}${newTxt}${suffix}`;
}

/** RT23-18: Linear-time O(n*m) Unicode-codepoint wildcard matcher (ZERO ReDoS, supports astral emoji & newlines!) */
function findWildcardSubstrLinear(pattern: string, hayChars: string[], startCharIdx: number): number {
  const patTokens: Array<{ kind: "star" | "q" | "lit"; ch?: string }> = [];
  const pChars = [...pattern];
  for (let i = 0; i < pChars.length; i++) {
    const ch = pChars[i]!;
    if (ch === "~" && i + 1 < pChars.length) {
      patTokens.push({ kind: "lit", ch: pChars[++i]!.toLowerCase() });
    } else if (ch === "*") {
      if (patTokens[patTokens.length - 1]?.kind !== "star") patTokens.push({ kind: "star" });
    } else if (ch === "?") {
      patTokens.push({ kind: "q" });
    } else {
      patTokens.push({ kind: "lit", ch: ch.toLowerCase() });
    }
  }
  const m = patTokens.length;
  const n = hayChars.length;
  if (m === 0) return startCharIdx;

  // Try each start position s in [startCharIdx..n]; O(m*n) greedy star-backtrack per start is bounded linear-polynomial, zero exponential ReDoS!
  for (let s = startCharIdx; s <= n; s++) {
    let pi = 0;
    let hi = s;
    let starPi = -1;
    let starHi = -1;
    while (pi < m) {
      const tok = patTokens[pi]!;
      if (tok.kind === "star") {
        starPi = pi++;
        starHi = hi;
      } else if (hi < n && (tok.kind === "q" || hayChars[hi]!.toLowerCase() === tok.ch)) {
        pi++;
        hi++;
      } else if (starPi >= 0 && starHi < n) {
        starHi++;
        hi = starHi;
        pi = starPi + 1;
      } else {
        break;
      }
    }
    while (pi < m && patTokens[pi]!.kind === "star") pi++;
    if (pi === m) return s;
  }
  return -1;
}

function findUtf8BytePos(needle: string, hay: string, startByte1: number, wildcardCaseInsensitive: boolean): number {
  const chars = [...hay];
  const byteOffsets: number[] = [];
  let acc = 0;
  for (const ch of chars) {
    byteOffsets.push(acc + 1);
    acc += UTF8_ENC.encode(ch).length;
  }
  byteOffsets.push(acc + 1);
  let startCharIdx = chars.length;
  for (let i = 0; i < byteOffsets.length; i++) {
    if (byteOffsets[i]! >= startByte1) {
      startCharIdx = i;
      break;
    }
  }
  if (!needle) return byteOffsets[startCharIdx] ?? startByte1;
  if (!wildcardCaseInsensitive) {
    const sub = chars.slice(startCharIdx).join("");
    const idx = sub.indexOf(needle);
    if (idx < 0) return -1;
    const prefixChars = [...sub.slice(0, idx)].length;
    return byteOffsets[startCharIdx + prefixChars] ?? -1;
  }
  const matchCharIdx = findWildcardSubstrLinear(needle, chars, startCharIdx);
  return matchCharIdx >= 0 ? (byteOffsets[matchCharIdx] ?? -1) : -1;
}

// --- v3.5.0 Helper Suite (Round 25 Hardened): Excel 365 LAMBDA Invocation, ReDoS Guard, DBCS/SBCS & Holt-Winters FORECAST.ETS.* ---

/** RT25-01, RT26-01 & RT29-01: Static catastrophic-backtracking (ReDoS) detector rejecting nested quantifiers, quantified alternations, chained unquantified alternations `(a|aa)(a|aa)...`, backreferences & chained polynomial backtracking. */
function isUnsafeRegexPattern(pat: string): boolean {
  const stack: Array<{ hasQuantifier: boolean; hasAlt: boolean; altBranches: number; seqUnbounded: number }> = [
    { hasQuantifier: false, hasAlt: false, altBranches: 1, seqUnbounded: 0 },
  ];
  let inClass = false;
  let i = 0;
  let totalUnbounded = 0;
  let altGroupCount = 0;
  let altBranchProduct = 1;
  while (i < pat.length) {
    const ch = pat[i]!;
    if (ch === "\\") {
      if (!inClass && i + 1 < pat.length && /[1-9]/.test(pat[i + 1]!)) return true;
      i += 2;
      continue;
    }
    if (inClass) {
      if (ch === "]") inClass = false;
      i++;
      continue;
    }
    if (ch === "[") {
      inClass = true;
      i++;
      continue;
    }
    if (ch === "(") {
      stack.push({ hasQuantifier: false, hasAlt: false, altBranches: 1, seqUnbounded: 0 });
      i++;
      continue;
    }
    if (ch === "|") {
      const top = stack[stack.length - 1]!;
      top.hasAlt = true;
      top.altBranches++;
      top.seqUnbounded = 0;
      i++;
      continue;
    }
    if (ch === ")") {
      if (stack.length <= 1) {
        i++;
        continue;
      }
      const grp = stack.pop()!;
      i++;
      if (grp.hasAlt) {
        // RT29-01: Bound total & multiplicative branching across sequential unquantified alternations (`(a|aa)^n`)!
        altGroupCount++;
        altBranchProduct *= grp.altBranches;
        if (altGroupCount >= 6 || altBranchProduct > 256) return true;
      }
      const next = pat[i];
      const isQuant = next === "+" || next === "*" || next === "{" || next === "?";
      // Reject any quantified group containing an inner quantifier (including `?` -> `(a?a?){14}`, `((a)?)+`) or alternation!
      if ((next === "+" || next === "*" || next === "{") && (grp.hasQuantifier || grp.hasAlt)) return true;
      const parent = stack[stack.length - 1]!;
      if (isQuant || grp.hasQuantifier) parent.hasQuantifier = true;
      if (next === "+" || next === "*") {
        parent.seqUnbounded++;
        totalUnbounded++;
        if (parent.seqUnbounded >= 3 || totalUnbounded >= 5) return true;
      }
      continue;
    }
    if (ch === "+" || ch === "*" || ch === "?" || ch === "{") {
      const top = stack[stack.length - 1]!;
      top.hasQuantifier = true;
      if (ch === "+" || ch === "*") {
        // Note: lazy modifier `+?` / `*?` is single quantifier, not chained
        top.seqUnbounded++;
        totalUnbounded++;
        if (top.seqUnbounded >= 3 || totalUnbounded >= 5) return true;
        if (pat[i + 1] === "?") i++;
      } else if (ch === "{") {
        const endBrace = pat.indexOf("}", i + 1);
        if (endBrace > i) {
          const inner = pat.slice(i + 1, endBrace);
          const after = pat[endBrace + 1];
          if (after === "+" || after === "*" || after === "{") return true;
          if (/^\d+,\s*$/.test(inner) || /,\s*(\d+)$/.test(inner)) {
            top.seqUnbounded++;
            totalUnbounded++;
            if (top.seqUnbounded >= 3 || totalUnbounded >= 5) return true;
          }
          i = endBrace + 1;
          continue;
        }
      }
      i++;
      continue;
    }
    i++;
  }
  return false;
}

function isNonScalarLambdaResult(res: EvalResult): boolean {
  if (res.lambda) return true;
  if (res.matrix && (res.matrix.length > 1 || (res.matrix[0]?.length ?? 0) > 1)) return true;
  return false;
}

/** RT25-12: Collect parameter names referenced via `ISOMITTED(param)` in a LAMBDA body. */
function collectIsOmittedParamNames(node: ExprNode, out = new Set<string>()): Set<string> {
  switch (node.kind) {
    case "call":
      if (node.fn === "ISOMITTED" && node.args.length === 1 && node.args[0]!.kind === "name") {
        out.add(node.args[0]!.name.replace(/^_xlpm\./i, "").toLowerCase());
      }
      for (const a of node.args) collectIsOmittedParamNames(a, out);
      break;
    case "unary":
      collectIsOmittedParamNames(node.arg, out);
      break;
    case "binary":
      collectIsOmittedParamNames(node.left, out);
      collectIsOmittedParamNames(node.right, out);
      break;
    case "invoke":
      collectIsOmittedParamNames(node.callee, out);
      for (const a of node.args) collectIsOmittedParamNames(a, out);
      break;
  }
  return out;
}

const FW_KATA_PAIRS: Array<[string, string]> = [
  ["。", "｡"], ["「", "｢"], ["」", "｣"], ["、", "､"], ["・", "･"],
  ["ヲ", "ｦ"], ["ァ", "ｧ"], ["ィ", "ｨ"], ["ゥ", "ｩ"], ["ェ", "ｪ"], ["ォ", "ｫ"],
  ["ャ", "ｬ"], ["ュ", "ｭ"], ["ョ", "ｮ"], ["ッ", "ｯ"], ["ー", "ｰ"],
  ["ア", "ｱ"], ["イ", "ｲ"], ["ウ", "ｳ"], ["エ", "ｴ"], ["オ", "ｵ"],
  ["カ", "ｶ"], ["キ", "ｷ"], ["ク", "ｸ"], ["ケ", "ｹ"], ["コ", "ｺ"],
  ["サ", "ｻ"], ["シ", "ｼ"], ["ス", "ｽ"], ["セ", "ｾ"], ["ソ", "ｿ"],
  ["タ", "ﾀ"], ["チ", "ﾁ"], ["ツ", "ﾂ"], ["テ", "ﾃ"], ["ト", "ﾄ"],
  ["ナ", "ﾅ"], ["ニ", "ﾆ"], ["ヌ", "ﾇ"], ["ネ", "ﾈ"], ["ノ", "ﾉ"],
  ["ハ", "ﾊ"], ["ヒ", "ﾋ"], ["フ", "ﾌ"], ["ヘ", "ﾍ"], ["ホ", "ﾎ"],
  ["マ", "ﾏ"], ["ミ", "ﾐ"], ["ム", "ﾑ"], ["メ", "ﾒ"], ["モ", "ﾓ"],
  ["ヤ", "ﾔ"], ["ユ", "ﾕ"], ["ヨ", "ﾖ"],
  ["ラ", "ﾗ"], ["リ", "ﾘ"], ["ル", "ﾙ"], ["レ", "ﾚ"], ["ロ", "ﾛ"],
  ["ワ", "ﾜ"], ["ン", "ﾝ"], ["゛", "ﾞ"], ["゜", "ﾟ"],
];
const FW_TO_HW_KATA = new Map<string, string>(FW_KATA_PAIRS);
const HW_TO_FW_KATA = new Map<string, string>(FW_KATA_PAIRS.map(([fw, hw]) => [hw, fw]));

function convertFullwidthToHalfwidth(s: string): string {
  let out = "";
  for (const ch of s) {
    const cp = ch.codePointAt(0)!;
    if (cp === 0x3000) out += " ";
    else if (cp >= 0xff01 && cp <= 0xff5e) out += String.fromCharCode(cp - 0xfee0);
    else out += FW_TO_HW_KATA.get(ch) ?? ch;
  }
  return out;
}

function convertHalfwidthToFullwidth(s: string): string {
  let out = "";
  for (const ch of s) {
    const cp = ch.codePointAt(0)!;
    if (cp === 0x20) out += "\u3000";
    else if (cp >= 0x21 && cp <= 0x7e) out += String.fromCharCode(cp + 0xfee0);
    else out += HW_TO_FW_KATA.get(ch) ?? ch;
  }
  return out;
}

function invokeExcelLambdaFromAstArgs(
  lambda: ExcelLambdaClosure,
  argNodes: ExprNode[],
  ctx: EvalContext,
): EvalResult {
  if ((ctx._refDepth ?? 0) >= 32) return { status: "ERROR", errorCode: "#NUM!", reason: "LAMBDA recursion depth exceeded." };
  if (ctx._evalBudget && ++ctx._evalBudget.steps > ctx._evalBudget.limit) {
    return { status: "ERROR", errorCode: "#NUM!", reason: "Formula evaluation step budget exceeded." };
  }
  if (argNodes.length > lambda.params.length) return { status: "ERROR", errorCode: "#VALUE!" };
  const optionalParams = argNodes.length < lambda.params.length ? collectIsOmittedParamNames(lambda.body) : null;
  const evaluatedArgs: EvalResult[] = [];
  for (let i = 0; i < lambda.params.length; i++) {
    const aNode = argNodes[i];
    if (!aNode || aNode.kind === "empty_arg") {
      if (!aNode && optionalParams && !optionalParams.has(lambda.params[i]!)) {
        return { status: "ERROR", errorCode: "#VALUE!" };
      }
      evaluatedArgs.push({ status: "OK", value: null, isOmitted: true });
      continue;
    }
    const refN = resolveAstToRefNode(aNode, ctx, ctx._refDepth);
    if (refN) {
      if (refN.kind === "ref") {
        const cr = ctx.getCellValue(refN.ref.sheet ?? ctx.currentSheet, refN.ref.col, refN.ref.row);
        if (cr.status === "UNSUPPORTED") return cr;
        evaluatedArgs.push(cr.status === "OK" ? { ...cr, refNode: refN } : cr);
      } else {
        const gm = getRangeMatrix(aNode, ctx, { allowErrors: true });
        if (gm.status === "UNSUPPORTED") return gm;
        evaluatedArgs.push({
          status: "OK",
          value: gm.matrix[0]?.[0] ?? null,
          matrix: gm.matrix,
          matrixErrors: gm.matrixErrors,
          refNode: refN,
        });
      }
    } else {
      const ev = evaluateAst(aNode, ctx);
      if (ev.status === "UNSUPPORTED") return ev;
      evaluatedArgs.push(ev);
    }
  }
  return invokeExcelLambdaWithEvalArgs(lambda, evaluatedArgs, ctx);
}

function invokeExcelLambdaWithEvalArgs(
  lambda: ExcelLambdaClosure,
  evalArgs: EvalResult[],
  ctx: EvalContext,
): EvalResult {
  if ((ctx._refDepth ?? 0) >= 32) return { status: "ERROR", errorCode: "#NUM!", reason: "LAMBDA recursion depth exceeded." };
  if (ctx._evalBudget && ++ctx._evalBudget.steps > ctx._evalBudget.limit) {
    return { status: "ERROR", errorCode: "#NUM!", reason: "Formula evaluation step budget exceeded." };
  }
  if (evalArgs.length > lambda.params.length) return { status: "ERROR", errorCode: "#VALUE!" };
  const bindings = new Map<string, EvalResult>(lambda.closureBindings ?? []);
  for (let i = 0; i < lambda.params.length; i++) {
    const pName = lambda.params[i]!;
    const val = evalArgs[i] ?? { status: "OK" as const, value: null, isOmitted: true };
    bindings.set(pName, val);
  }
  return evaluateAst(lambda.body, { ...ctx, _letBindings: bindings, _refDepth: (ctx._refDepth ?? 0) + 1 });
}

interface EtsFitResult {
  alpha: number;
  beta: number;
  gamma: number;
  seasonLen: number;
  stepSize: number;
  lastT: number;
  seriesLen: number;
  isMonthlySerial: boolean;
  multiplicative: boolean;
  level: number;
  trend: number;
  seasonals: number[];
  mae: number;
  rmse: number;
  smape: number;
  mase: number;
}

function excelSerialToYearMonth(serial: number): number {
  const adj = serial <= 60 ? serial + 1 : serial;
  const dt = new Date(Date.UTC(1899, 11, 30) + Math.round(adj) * 86_400_000);
  return dt.getUTCFullYear() * 12 + dt.getUTCMonth();
}

function fitAdditiveHoltWinters(
  rawValues: Array<number | null>,
  rawTimeline: number[],
  seasonalityParam: number,
  dataCompletion: number,
  aggregation: number,
  multiplicative = false,
): EtsFitResult | { errorCode: string } {
  if (rawValues.length !== rawTimeline.length || rawValues.length < 2) return { errorCode: "#N/A" };
  const grouped = new Map<number, Array<number | null>>();
  for (let i = 0; i < rawTimeline.length; i++) {
    const t = rawTimeline[i]!;
    const v = rawValues[i] ?? null;
    const list = grouped.get(t) ?? [];
    list.push(v);
    grouped.set(t, list);
  }
  const sortedTimes = [...grouped.keys()].sort((a, b) => a - b);
  if (sortedTimes.length < 2) return { errorCode: "#NUM!" };

  const aggVals: Array<number | null> = sortedTimes.map((t) => {
    const rawArr = grouped.get(t)!;
    const nums = rawArr.filter((x): x is number => typeof x === "number" && Number.isFinite(x));
    if (aggregation === 2) return nums.length;
    if (aggregation === 3) return rawArr.filter((x) => x !== null).length;
    if (nums.length === 0) return null;
    if (aggregation === 4) return Math.max(...nums);
    if (aggregation === 6) return Math.min(...nums);
    if (aggregation === 7) return nums.reduce((a, b) => a + b, 0);
    if (aggregation === 5) {
      const s = [...nums].sort((a, b) => a - b);
      const mid = s.length >> 1;
      return s.length % 2 === 1 ? s[mid]! : (s[mid - 1]! + s[mid]!) / 2;
    }
    return nums.reduce((a, b) => a + b, 0) / nums.length; // 1 = AVERAGE
  });

  // RT25-22: Detect monthly Excel date serials (deltas between 28..31 days) to avoid 28-day drift!
  const deltas: number[] = [];
  for (let i = 1; i < sortedTimes.length; i++) {
    const d = sortedTimes[i]! - sortedTimes[i - 1]!;
    if (d > 0) deltas.push(d);
  }
  if (deltas.length === 0) return { errorCode: "#NUM!" };
  const isMonthlySerial =
    sortedTimes[0]! > 20_000 &&
    deltas.every((d) => d >= 28 && d <= 31) &&
    deltas.some((d) => d !== deltas[0]!);

  let stepSize: number;
  let totalSteps: number;
  let timeToIdx: (t: number) => number;
  const tStart = sortedTimes[0]!;
  const tEnd = sortedTimes[sortedTimes.length - 1]!;
  if (isMonthlySerial) {
    const ymStart = excelSerialToYearMonth(tStart);
    const ymEnd = excelSerialToYearMonth(tEnd);
    stepSize = 30.4375;
    totalSteps = ymEnd - ymStart + 1;
    timeToIdx = (t) => excelSerialToYearMonth(t) - ymStart;
  } else {
    stepSize = Math.min(...deltas);
    if (!Number.isFinite(stepSize) || stepSize <= 0) return { errorCode: "#NUM!" };
    totalSteps = Math.round((tEnd - tStart) / stepSize) + 1;
    timeToIdx = (t) => Math.round((t - tStart) / stepSize);
  }
  if (totalSteps > 4000 || totalSteps < 2) return { errorCode: "#NUM!" };
  const series = new Array<number | null>(totalSteps).fill(null);
  for (let i = 0; i < sortedTimes.length; i++) {
    const idx = timeToIdx(sortedTimes[i]!);
    if (idx >= 0 && idx < totalSteps) series[idx] = aggVals[i]!;
  }
  // RT25-11: Strictly enforce Excel's 30% maximum missing-point limit -> #NUM!
  let missingCount = 0;
  for (const x of series) if (x === null) missingCount++;
  if (missingCount / totalSteps > 0.3 + 1e-12) return { errorCode: "#NUM!" };
  if (series.every((x) => x === null)) return { errorCode: "#NUM!" };
  const vals: number[] = new Array<number>(totalSteps);
  for (let i = 0; i < totalSteps; i++) {
    if (series[i] !== null) {
      vals[i] = series[i]!;
    } else if (dataCompletion === 0) {
      vals[i] = 0;
    } else {
      let prev = i - 1;
      while (prev >= 0 && series[prev] === null) prev--;
      let next = i + 1;
      while (next < totalSteps && series[next] === null) next++;
      if (prev >= 0 && next < totalSteps) {
        vals[i] = series[prev]! + ((series[next]! - series[prev]!) * (i - prev)) / (next - prev);
      } else {
        vals[i] = prev >= 0 ? series[prev]! : series[next]!;
      }
    }
  }

  // Detect seasonality when seasonalityParam === 1 (auto)
  let seasonLen = seasonalityParam === 0 ? 1 : seasonalityParam;
  if (seasonalityParam === 1) {
    const n = vals.length;
    seasonLen = 1;
    if (n >= 6) {
      // Detrend via OLS linear slope before autocorrelation so pure linear trends report seasonality = 0!
      const meanT = (n - 1) / 2;
      const meanY = vals.reduce((a, b) => a + b, 0) / n;
      let covTY = 0;
      let varT = 0;
      for (let i = 0; i < n; i++) {
        covTY += (i - meanT) * (vals[i]! - meanY);
        varT += (i - meanT) ** 2;
      }
      const slope = varT > 0 ? covTY / varT : 0;
      const resid = vals.map((v, i) => v - (meanY + slope * (i - meanT)));
      let bestLag = 1;
      let bestCorr = 0.35;
      const maxLag = Math.min(Math.floor(n / 2), 24);
      let varDen = 0;
      for (const r of resid) varDen += r * r;
      if (varDen > 1e-12) {
        for (let lag = 2; lag <= maxLag; lag++) {
          let num = 0;
          for (let i = lag; i < n; i++) num += resid[i]! * resid[i - lag]!;
          const corr = num / varDen;
          if (corr > bestCorr) {
            bestCorr = corr;
            bestLag = lag;
          }
        }
      }
      seasonLen = bestLag;
    }
  }
  if (seasonLen < 1) seasonLen = 1;
  if (seasonLen > 1 && vals.length < 2 * seasonLen) seasonLen = 1;

  const evalParams = (alpha: number, beta: number, gamma: number, multiplicative: boolean) => {
    const n = vals.length;
    const useMult = multiplicative && seasonLen > 1;
    const seasonals = new Array<number>(seasonLen).fill(useMult ? 1 : 0);
    let level: number;
    let trend: number;
    if (seasonLen === 1) {
      level = vals[0]!;
      trend = vals[1]! - vals[0]!;
    } else {
      const avg1 = vals.slice(0, seasonLen).reduce((a, b) => a + b, 0) / seasonLen;
      const avg2 = vals.slice(seasonLen, 2 * seasonLen).reduce((a, b) => a + b, 0) / seasonLen;
      if (useMult && (avg1 <= 0 || vals.some((v) => v <= 0))) {
        return { level: Number.NaN, trend: Number.NaN, seasonals, rmse: Number.POSITIVE_INFINITY, mae: Number.POSITIVE_INFINITY, smape: Number.POSITIVE_INFINITY, mase: Number.POSITIVE_INFINITY };
      }
      level = avg1;
      trend = (avg2 - avg1) / seasonLen;
      for (let i = 0; i < seasonLen; i++) seasonals[i] = useMult ? vals[i]! / avg1 : vals[i]! - avg1;
    }
    let sqErr = 0;
    let absErr = 0;
    let smapeSum = 0;
    let count = 0;
    const startT = seasonLen === 1 ? 1 : 0;
    for (let t = startT; t < n; t++) {
      const sIdx = t % seasonLen;
      const sPrev = seasonals[sIdx]!;
      const pred = useMult ? (level + trend) * sPrev : level + trend + (seasonLen > 1 ? sPrev : 0);
      const actual = vals[t]!;
      if (t >= startT) {
        const e = actual - pred;
        sqErr += e * e;
        absErr += Math.abs(e);
        const den = Math.abs(actual) + Math.abs(pred);
        smapeSum += den === 0 ? 0 : (2 * Math.abs(e)) / den;
        count++;
      }
      const prevLevel = level;
      if (useMult) {
        if (sPrev <= 1e-12) return { level: Number.NaN, trend: Number.NaN, seasonals, rmse: Number.POSITIVE_INFINITY, mae: Number.POSITIVE_INFINITY, smape: Number.POSITIVE_INFINITY, mase: Number.POSITIVE_INFINITY };
        level = alpha * (actual / sPrev) + (1 - alpha) * (level + trend);
        // RT32-02: Guard `level <= 0` so negative level never flips multiplicative seasonal index sign!
        if (level <= 1e-12) return { level: Number.NaN, trend: Number.NaN, seasonals, rmse: Number.POSITIVE_INFINITY, mae: Number.POSITIVE_INFINITY, smape: Number.POSITIVE_INFINITY, mase: Number.POSITIVE_INFINITY };
        trend = beta * (level - prevLevel) + (1 - beta) * trend;
        seasonals[sIdx] = gamma * (actual / level) + (1 - gamma) * sPrev;
      } else {
        level = alpha * (actual - (seasonLen > 1 ? sPrev : 0)) + (1 - alpha) * (level + trend);
        trend = beta * (level - prevLevel) + (1 - beta) * trend;
        if (seasonLen > 1) seasonals[sIdx] = gamma * (actual - level) + (1 - gamma) * sPrev;
      }
    }
    const rmse = count > 0 ? Math.sqrt(sqErr / count) : 0;
    const mae = count > 0 ? absErr / count : 0;
    const smape = count > 0 ? smapeSum / count : 0;
    let naiveSum = 0;
    for (let i = 1; i < n; i++) naiveSum += Math.abs(vals[i]! - vals[i - 1]!);
    const naiveMae = n > 1 ? naiveSum / (n - 1) : 1;
    const mase = naiveMae > 0 ? mae / naiveMae : 0;
    return { level, trend, seasonals, rmse, mae, smape, mase };
  };

  if (multiplicative && seasonLen > 1 && vals.some((v) => v <= 0)) {
    return { errorCode: "#NUM!" };
  }

  // Compact deterministic grid search for optimal (alpha, beta, gamma) minimizing RMSE
  const alphas = [0.2, 0.5, 0.8, 0.99];
  const betas = [0.05, 0.2, 0.5, 0.9];
  const gammas = seasonLen > 1 ? [0.1, 0.4, 0.8] : [0];
  let best = { alpha: 0.5, beta: 0.2, gamma: 0, ...evalParams(0.5, 0.2, 0, multiplicative) };
  for (const a of alphas) {
    for (const b of betas) {
      for (const g of gammas) {
        const cur = evalParams(a, b, g, multiplicative);
        if (cur.rmse < best.rmse) best = { alpha: a, beta: b, gamma: g, ...cur };
      }
    }
  }
  if (!Number.isFinite(best.level) || !Number.isFinite(best.rmse)) return { errorCode: "#NUM!" };

  return {
    alpha: best.alpha,
    beta: best.beta,
    gamma: best.gamma,
    seasonLen,
    stepSize,
    lastT: tEnd,
    seriesLen: totalSteps,
    isMonthlySerial,
    multiplicative: multiplicative && seasonLen > 1,
    level: best.level,
    trend: best.trend,
    seasonals: best.seasonals,
    mae: best.mae,
    rmse: best.rmse,
    smape: best.smape,
    mase: best.mase,
  };
}

function evaluateForecastEtsFamily(fn: string, args: ExprNode[], ctx: EvalContext): EvalResult {
  const isMult = fn.endsWith(".MULT");
  const isOdfStat = fn === "FORECAST.ETS.STAT.ADD" || fn === "FORECAST.ETS.STAT.MULT";
  const isStat = fn === "FORECAST.ETS.STAT" || isOdfStat;
  const isPi = fn === "FORECAST.ETS.CONFINT" || fn === "FORECAST.ETS.PI.ADD" || fn === "FORECAST.ETS.PI.MULT";
  const isForecast = fn === "FORECAST.ETS" || fn === "FORECAST.ETS.ADD" || fn === "FORECAST.ETS.MULT";
  const isPredict = isForecast || isPi;
  // RT32-02: LibreOffice Calc `FORECAST.ETS.STAT.ADD`/`MULT` requires mandatory 3rd arg `stat_type`!
  const minArgs = fn === "FORECAST.ETS.SEASONALITY" ? 2 : isOdfStat ? 3 : isStat ? 2 : 3;
  const maxArgs = isPi ? 7 : fn === "FORECAST.ETS.SEASONALITY" ? 4 : 6;
  if (args.length < minArgs || args.length > maxArgs) return { status: "ERROR", errorCode: "#VALUE!" };

  let targetDate = 0;
  let valArgIdx = 0;
  let timeArgIdx = 1;
  let confLevel = 0.95;
  let statType = 1;
  let seasonArgIdx = 2;
  let compArgIdx = 3;
  let aggArgIdx = 4;

  if (isPredict) {
    const tdRes = evaluateAst(args[0]!, ctx);
    if (tdRes.status !== "OK") return tdRes;
    targetDate = toArithNum(tdRes.value);
    if (Number.isNaN(targetDate) || !Number.isFinite(targetDate)) return { status: "ERROR", errorCode: "#VALUE!" };
    valArgIdx = 1;
    timeArgIdx = 2;
    if (isPi) {
      if (args[3] && args[3].kind !== "empty_arg") {
        const cl = evaluateAst(args[3]!, ctx);
        if (cl.status !== "OK") return cl;
        confLevel = toArithNum(cl.value);
        if (Number.isNaN(confLevel) || confLevel <= 0 || confLevel >= 1) return { status: "ERROR", errorCode: "#NUM!" };
      }
      seasonArgIdx = 4;
      compArgIdx = 5;
      aggArgIdx = 6;
    } else {
      seasonArgIdx = 3;
      compArgIdx = 4;
      aggArgIdx = 5;
    }
  } else if (isStat) {
    if (isOdfStat && (!args[2] || args[2].kind === "empty_arg")) {
      return { status: "ERROR", errorCode: "#VALUE!" };
    }
    if (args[2] && args[2].kind !== "empty_arg") {
      const st = evaluateAst(args[2]!, ctx);
      if (st.status !== "OK") return st;
      statType = Math.trunc(toArithNum(st.value));
      const maxStat = isOdfStat ? 9 : 8;
      if (Number.isNaN(statType) || statType < 1 || statType > maxStat) return { status: "ERROR", errorCode: "#NUM!" };
    }
    seasonArgIdx = 3;
    compArgIdx = 4;
    aggArgIdx = 5;
  } else {
    // FORECAST.ETS.SEASONALITY(values, timeline, [data_completion], [aggregation])
    seasonArgIdx = -1;
    compArgIdx = 2;
    aggArgIdx = 3;
  }

  const vCells = collectRangeCells(args[valArgIdx]!, ctx);
  if (vCells.status !== "OK") return vCells;
  const tCells = collectRangeCells(args[timeArgIdx]!, ctx);
  if (tCells.status !== "OK") return tCells;
  if (vCells.values.length !== tCells.values.length) return { status: "ERROR", errorCode: "#N/A" };
  const vals: Array<number | null> = [];
  const times: number[] = [];
  for (let i = 0; i < vCells.values.length; i++) {
    const v = vCells.values[i];
    const t = tCells.values[i];
    if (typeof t !== "number" || !Number.isFinite(t)) {
      return { status: "ERROR", errorCode: "#VALUE!" };
    }
    if (v === null || v === undefined || v === "") {
      vals.push(null);
    } else if (typeof v === "number" && Number.isFinite(v)) {
      vals.push(v);
    } else {
      return { status: "ERROR", errorCode: "#VALUE!" };
    }
    times.push(t);
  }

  let seasonality = 1;
  if (seasonArgIdx >= 0 && args[seasonArgIdx] && args[seasonArgIdx]!.kind !== "empty_arg") {
    const sr = evaluateAst(args[seasonArgIdx]!, ctx);
    if (sr.status !== "OK") return sr;
    seasonality = Math.trunc(toArithNum(sr.value));
    if (Number.isNaN(seasonality) || seasonality < 0) return { status: "ERROR", errorCode: "#NUM!" };
  }
  let completion = 1;
  if (args[compArgIdx] && args[compArgIdx]!.kind !== "empty_arg") {
    const cr = evaluateAst(args[compArgIdx]!, ctx);
    if (cr.status !== "OK") return cr;
    completion = Math.trunc(toArithNum(cr.value));
    if (Number.isNaN(completion) || (completion !== 0 && completion !== 1)) return { status: "ERROR", errorCode: "#NUM!" };
  }
  let aggregation = 1;
  if (args[aggArgIdx] && args[aggArgIdx]!.kind !== "empty_arg") {
    const ar = evaluateAst(args[aggArgIdx]!, ctx);
    if (ar.status !== "OK") return ar;
    aggregation = Math.trunc(toArithNum(ar.value));
    if (Number.isNaN(aggregation) || aggregation < 1 || aggregation > 7) return { status: "ERROR", errorCode: "#NUM!" };
  }

  const fit = fitAdditiveHoltWinters(vals, times, seasonality, completion, aggregation, isMult);
  if ("errorCode" in fit) return { status: "ERROR", errorCode: fit.errorCode };

  if (fn === "FORECAST.ETS.SEASONALITY") {
    return { status: "OK", value: fit.seasonLen === 1 ? 0 : fit.seasonLen };
  }
  if (isStat) {
    // RT32-02: Per LibreOffice Calc ODF spec, `stat_type = 9` returns periodicity (samples per period, 0 when non-seasonal)!
    const periodicity = fit.seasonLen === 1 ? 0 : fit.seasonLen;
    const statsMap = [0, fit.alpha, fit.beta, fit.gamma, fit.mase, fit.smape, fit.mae, fit.rmse, fit.stepSize, periodicity];
    return { status: "OK", value: statsMap[statType]! };
  }
  const h = fit.isMonthlySerial
    ? excelSerialToYearMonth(targetDate) - excelSerialToYearMonth(fit.lastT)
    : (targetDate - fit.lastT) / fit.stepSize;
  if (h < 0) return { status: "ERROR", errorCode: "#NUM!" };
  const sIdx =
    fit.seasonLen > 1
      ? (((fit.seriesLen - 1 + Math.round(h)) % fit.seasonLen) + fit.seasonLen) % fit.seasonLen
      : 0;
  const sTerm = fit.seasonLen > 1 ? fit.seasonals[sIdx]! : fit.multiplicative ? 1 : 0;
  if (isForecast) {
    // RT25-11: Use completed/deduplicated `fit.seriesLen` (NOT raw `vals.length`) and handle h === 0 cleanly!
    const pred = fit.multiplicative ? (fit.level + h * fit.trend) * sTerm : fit.level + h * fit.trend + sTerm;
    return Number.isFinite(pred) ? { status: "OK", value: pred } : { status: "ERROR", errorCode: "#NUM!" };
  }
  // RT32-02: Scale `FORECAST.ETS.PI.MULT` prediction interval proportionally by seasonal amplitude & level ratio!
  const z = normalInvCdf(0.5 + confLevel / 2);
  const multScale = fit.multiplicative
    ? Math.max(1e-6, Math.abs(sTerm)) * Math.max(1, Math.abs(fit.level + h * fit.trend) / Math.max(1e-6, Math.abs(fit.level)))
    : 1;
  const ci = z * fit.rmse * Math.sqrt(Math.max(1, h)) * multScale;
  return Number.isFinite(ci) ? { status: "OK", value: ci } : { status: "ERROR", errorCode: "#NUM!" };
}

// --- v3.6.0 Helpers: EUROCONVERT, Extended Complex (IMTANH..IMATAN) & Excel 365 GROUPBY / PIVOTBY ---

const EMU_EURO_RATES: Record<string, { rate: number; calcDecimals: number }> = {
  EUR: { rate: 1, calcDecimals: 2 },
  BEF: { rate: 40.3399, calcDecimals: 0 },
  LUF: { rate: 40.3399, calcDecimals: 0 },
  DEM: { rate: 1.95583, calcDecimals: 2 },
  ESP: { rate: 166.386, calcDecimals: 0 },
  FRF: { rate: 6.55957, calcDecimals: 2 },
  IEP: { rate: 0.787564, calcDecimals: 2 },
  ITL: { rate: 1936.27, calcDecimals: 0 },
  NLG: { rate: 2.20371, calcDecimals: 2 },
  ATS: { rate: 13.7603, calcDecimals: 2 },
  // Verified against LIVE LibreOffice Calc CI #52578033528: PTE & GRD have 2 display decimals (only BEF/LUF/ESP/ITL have 0)!
  PTE: { rate: 200.482, calcDecimals: 2 },
  FIM: { rate: 5.94573, calcDecimals: 2 },
  GRD: { rate: 340.75, calcDecimals: 2 },
  SIT: { rate: 239.64, calcDecimals: 2 },
  CYP: { rate: 0.585274, calcDecimals: 2 },
  MTL: { rate: 0.4293, calcDecimals: 2 },
  SKK: { rate: 30.126, calcDecimals: 2 },
  EEK: { rate: 15.6466, calcDecimals: 2 },
  LVL: { rate: 0.702804, calcDecimals: 2 },
  LTL: { rate: 3.4528, calcDecimals: 2 },
  HRK: { rate: 7.5345, calcDecimals: 2 },
};

/** RT26-07: Exact half-away-from-zero significant-digit rounding across full IEEE-754 range (`1e-305..1e305`, `d >= 16`!). */
function roundSignificantDigits(v: number, digits: number): number {
  if (!Number.isFinite(v)) return Number.NaN;
  if (v === 0) return 0;
  if (digits >= 16) return v;
  const sign = v < 0 ? -1 : 1;
  const absV = Math.abs(v);
  // Extract exact scientific mantissa in [1, 10) and base-10 exponent via toExponential(15)
  const expParts = absV.toExponential(15).split("e");
  const mantissa = Number(expParts[0]!);
  const exp10 = Number(expParts[1]!);
  const scale = Math.pow(10, digits - 1);
  const roundedMant = Math.floor(mantissa * scale + 0.5 + 1e-12) / scale;
  const out = sign * Number(`${roundedMant.toFixed(digits - 1)}e${exp10}`);
  return out === 0 ? 0 : out;
}

function evaluateEuroConvert(
  num: number,
  src: string,
  tgt: string,
  fullPrec: boolean,
  triPrec?: number,
): EvalResult {
  const sInfo = EMU_EURO_RATES[src];
  const tInfo = EMU_EURO_RATES[tgt];
  if (!sInfo || !tInfo) return { status: "ERROR", errorCode: "#VALUE!" };
  if (src === tgt) return { status: "OK", value: num };
  let eurVal = num / sInfo.rate;
  // RT26-08: Per Microsoft Excel EUROCONVERT spec, `triangulation_precision` (>=3) rounds intermediate EUR to SIGNIFICANT DIGITS!
  if (src !== "EUR" && tgt !== "EUR" && triPrec !== undefined) {
    eurVal = roundSignificantDigits(eurVal, triPrec);
  }
  const rawOut = eurVal * tInfo.rate;
  const out = fullPrec ? rawOut : roundHalfAwayExcel(rawOut, tInfo.calcDecimals);
  return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
}

/** RT26-12: C99 / IEEE-754 overflow-proof & branch-cut-exact `IMTANH`, `IMCOTH`, `IMASIN`, `IMACOS`, `IMATAN`! */
function evaluateExtendedComplexUnary(fn: string, a: number, b: number, suf: "i" | "j"): EvalResult {
  let re = 0;
  let im = 0;
  if (fn === "IMTANH" || fn === "IMCOTH") {
    // Asymptotic saturation for |2a| > 36 prevents Math.cosh/sinh overflow to Infinity/Infinity = NaN!
    if (Math.abs(a) > 18) {
      re = a > 0 ? 1 : -1;
      im = 0;
    } else {
      if (a === 0) {
        if (fn === "IMTANH" && Math.abs(Math.cos(b)) < 1e-14) return { status: "ERROR", errorCode: "#NUM!" };
        // RT43-15: Exact poles at b = k*pi (including b = 0), WITHOUT rejecting tiny finite b = 1e-200!
        if (fn === "IMCOTH" && (b === 0 || (Math.round(b / Math.PI) !== 0 && Math.abs(Math.sin(b)) < 1e-14))) {
          return { status: "ERROR", errorCode: "#NUM!" };
        }
      }
      if (fn === "IMTANH") {
        // RT64-06: Cancellation-free denominator 2*sinh^2(a) + 2*cos^2(b) prevents false #NUM! near a=1e-10, b=pi/2!
        const shA = Math.sinh(a);
        const cB = Math.cos(b);
        const den = 2 * shA * shA + 2 * cB * cB;
        if (den === 0 || !Number.isFinite(den)) return { status: "ERROR", errorCode: "#NUM!" };
        re = Math.sinh(2 * a) / den;
        im = Math.sin(2 * b) / den;
      } else {
        // RT64-06 + RT43-15: Direct cancellation-free coth(a+bi) = (sinh(2a) - i*sin(2b)) / (2*sinh^2(a) + 2*sin^2(b))
        // with tiny-|z| asymptotic 1/z (underflow-proof down to 1e-200!) and exact "0" at z = i*(k+0.5)*pi!
        if (a === 0 && Math.abs(Math.cos(b)) < 1e-14) {
          re = 0;
          im = 0;
        } else if (Math.max(Math.abs(a), Math.abs(b)) < 1e-8) {
          const inv = complexDivSafe(1, 0, a, b);
          if (!inv) return { status: "ERROR", errorCode: "#NUM!" };
          re = inv[0];
          im = inv[1];
        } else {
          const shA = Math.sinh(a);
          const sB = Math.sin(b);
          const den = 2 * shA * shA + 2 * sB * sB;
          if (den === 0 || !Number.isFinite(den)) return { status: "ERROR", errorCode: "#NUM!" };
          re = Math.sinh(2 * a) / den;
          im = -Math.sin(2 * b) / den;
        }
      }
    }
  } else if (fn === "IMASIN" || fn === "IMACOS") {
    // Hull / Kahan overflow-proof & cancellation-free complex arcsin / arccos (matches C99 / Python cmath!)
    const x = Math.abs(a);
    const y = Math.abs(b);
    let asinRe: number;
    let asinIm: number;
    if (Math.max(x, y) < 1e-4) {
      // RT44-11: Exact 3-term complex Taylor series z + z^3/6 + 3*z^5/40 (zero cancellation down to 1e-300!)
      const z2r = a * a - b * b;
      const z2i = 2 * a * b;
      const z3r = z2r * a - z2i * b;
      const z3i = z2r * b + z2i * a;
      const z5r = z3r * z2r - z3i * z2i;
      const z5i = z3r * z2i + z3i * z2r;
      asinRe = a + z3r / 6 + (3 * z5r) / 40;
      asinIm = b + z3i / 6 + (3 * z5i) / 40;
    } else if (Math.max(x, y) > 1e8) {
      // RT64-20: Pre-scale by m = max(x, y) so IMASIN("1.5e308+1.5e308i") never overflows Math.hypot!
      const m = Math.max(x, y);
      asinRe = Math.atan2(a, y);
      asinIm = Math.log(2) + Math.log(m) + Math.log(Math.hypot(x / m, y / m));
      if (b < 0) asinIm = -asinIm;
    } else {
      const r1 = Math.hypot(x + 1, y);
      const r2 = Math.hypot(x - 1, y);
      const alpha = 0.5 * (r1 + r2);
      const beta = 0.5 * (r1 - r2);
      const clampedBeta = Math.max(-1, Math.min(1, beta));
      asinRe = Math.asin(clampedBeta) * (a < 0 ? -1 : 1);
      // Use log1p-stable acosh(alpha) = log(alpha + sqrt(alpha^2 - 1))
      const acoshA = alpha <= 1 ? 0 : Math.acosh(alpha);
      // RT44-11: C99 Annex G.6 / Python cmath principal branch (`b < 0 ? -1 : 1` for +0i even when a < -1)!
      const imSign = b < 0 || Object.is(b, -0) ? -1 : 1;
      asinIm = imSign * acoshA;
    }
    if (fn === "IMASIN") {
      re = asinRe;
      im = asinIm;
    } else {
      re = Math.PI / 2 - asinRe;
      im = -asinIm;
    }
  } else if (fn === "IMASINH") {
    // v3.7.0 & RT27-07: C99 / IEEE-754 overflow-proof, cancellation-free & branch-cut-exact asinh(z)!
    const x = Math.abs(b);
    const y = Math.abs(a);
    const maxAbs = Math.max(x, y);
    if (b === 0) {
      re = Math.asinh(a);
      im = 0;
    } else if (a === 0 && x <= 1) {
      re = 0;
      im = Math.asin(b);
    } else if (maxAbs < 1e-4) {
      // Exact 3-term complex Taylor series: z - z^3/6 + 3*z^5/40 (zero cancellation down to 1e-300!)
      const z2r = a * a - b * b;
      const z2i = 2 * a * b;
      const z3r = z2r * a - z2i * b;
      const z3i = z2r * b + z2i * a;
      const z5r = z3r * z2r - z3i * z2i;
      const z5i = z3r * z2i + z3i * z2r;
      re = a - z3r / 6 + (3 * z5r) / 40;
      im = b - z3i / 6 + (3 * z5i) / 40;
    } else if (maxAbs > 1e8) {
      // RT65-02: Pre-scale by maxAbs so IMASINH("1.5e308+1.5e308i") never overflows Math.hypot!
      const mag = Math.log(2) + Math.log(maxAbs) + Math.log(Math.hypot(x / maxAbs, y / maxAbs));
      re = a < 0 ? -mag : mag;
      im = Math.atan2(b, Math.abs(a));
    } else {
      const r1 = Math.hypot(x + 1, y);
      const r2 = Math.hypot(x - 1, y);
      const alpha = 0.5 * (r1 + r2);
      const beta = Math.max(-1, Math.min(1, 0.5 * (r1 - r2)));
      const acoshA = alpha <= 1 ? 0 : Math.acosh(alpha);
      re = a < 0 ? -acoshA : acoshA;
      im = (b < 0 || Object.is(b, -0) ? -1 : 1) * Math.asin(beta);
    }
  } else if (fn === "IMACOSH") {
    // v3.7.0 + RT44-11 + RT65-01/02/03: Exact Kahan/CPython acosh(z) — 15-digit accurate near ±1, overflow-proof at 1.5e308 & exact -0 branch cut!
    const maxAbs = Math.max(Math.abs(a), Math.abs(b));
    if (maxAbs > 1e8) {
      re = Math.log(2) + Math.log(maxAbs) + Math.log(Math.hypot(a / maxAbs, b / maxAbs));
      im = Math.atan2(b, a);
    } else {
      const csqrtSigned = (xr: number, xi: number): [number, number] => {
        if (xr === 0 && xi === 0) return [0, 0];
        const m = Math.max(Math.abs(xr), Math.abs(xi));
        const h = Math.hypot(xr / m, xi / m);
        const sm = Math.sqrt(m);
        const negIm = xi < 0 || Object.is(xi, -0);
        if (xr >= 0) {
          const u = sm * Math.sqrt(0.5 * (h + xr / m));
          const v = u === 0 ? 0 : xi / (2 * u);
          return [u, v === 0 ? (negIm ? -0 : 0) : v];
        }
        const absV = sm * Math.sqrt(0.5 * (h - xr / m));
        const v = negIm ? -absV : absV;
        const u = absV === 0 ? 0 : Math.abs(xi) / (2 * absV);
        return [u, v];
      };
      const [s1r, s1i] = csqrtSigned(a - 1, b);
      const [s2r, s2i] = csqrtSigned(a + 1, b);
      re = Math.asinh(s1r * s2r + s1i * s2i);
      im = 2 * Math.atan2(s1i, s2r);
    }
  } else if (fn === "IMATANH") {
    // v3.7.0 & RT27-07 & RT44-11: C99 Annex G.6.2.3 overflow-proof, cancellation-free & exact pole guard at ±1!
    if (b === 0 && Math.abs(a) === 1) return { status: "ERROR", errorCode: "#NUM!" };
    const maxAbs = Math.max(Math.abs(a), Math.abs(b));
    if (maxAbs > 1e150) {
      const u = a / maxAbs;
      const v = b / maxAbs;
      re = u / (maxAbs * (u * u + v * v));
      im = Object.is(b, -0) || b < 0 ? -Math.PI / 2 : Math.PI / 2;
    } else {
      const a2 = a * a;
      const b2 = b * b;
      // Cancellation-free log1p formulation for Re(atanh(z)) (full 15-digit accuracy down to |z|=1e-300!)
      if (a >= 0) {
        const den = (1 - a) * (1 - a) + b2;
        if (den === 0) return { status: "ERROR", errorCode: "#NUM!" };
        re = 0.25 * Math.log1p((4 * a) / den);
      } else {
        const den = (1 + a) * (1 + a) + b2;
        if (den === 0) return { status: "ERROR", errorCode: "#NUM!" };
        re = -0.25 * Math.log1p((-4 * a) / den);
      }
      if (b === 0 && Math.abs(a) > 1) {
        // C99 Annex G.6.2.3: atanh(x + 0i) has +pi/2 imaginary part for |x| > 1 (and -pi/2 for -0i)
        im = Object.is(b, -0) ? -Math.PI / 2 : Math.PI / 2;
      } else {
        im = 0.5 * Math.atan2(2 * b, 1 - a2 - b2);
      }
    }
  } else {
    // IMATAN (RT44-11): C99 principal branch (exact poles at ±i -> #NUM!; cancellation-free log1p down to 1e-300!)
    if (a === 0 && Math.abs(b) === 1) return { status: "ERROR", errorCode: "#NUM!" };
    const maxAbs = Math.max(Math.abs(a), Math.abs(b));
    if (maxAbs > 1e150) {
      re = a < 0 ? -Math.PI / 2 : Math.PI / 2;
      im = (b / maxAbs) / (maxAbs * ((a / maxAbs) ** 2 + (b / maxAbs) ** 2));
    } else {
      const a2 = a * a;
      const b2 = b * b;
      if (a === 0 && Math.abs(b) > 1) {
        re = Object.is(a, -0) ? -Math.PI / 2 : Math.PI / 2; // C99: atan(2i) = +pi/2 + 0.549306i
      } else {
        re = 0.5 * Math.atan2(2 * a, 1 - a2 - b2);
      }
      if (b >= 0) {
        const den = a2 + (1 - b) * (1 - b);
        if (den === 0) return { status: "ERROR", errorCode: "#NUM!" };
        im = 0.25 * Math.log1p((4 * b) / den);
      } else {
        const num = a2 + (1 + b) * (1 + b);
        if (num === 0) return { status: "ERROR", errorCode: "#NUM!" };
        im = -0.25 * Math.log1p((-4 * b) / num);
      }
    }
  }
  if (!Number.isFinite(re) || !Number.isFinite(im)) return { status: "ERROR", errorCode: "#NUM!" };
  return { status: "OK", value: formatExcelComplex(re, im, suf) };
}

// --- v3.7.0 Helpers (Round 27 Hardened): BAHTTEXT, NUMBERSTRING & Black-Scholes Exotic Barrier/Touch Quant Suite ---

/** RT27-04 & v3.8.0: Map LibreOffice Calc UNO PricingFunctions & DateFunctions method names (`GETOPTBARRIER` -> `OPT_BARRIER`, `GETISLEAPYEAR` -> `ISLEAPYEAR`, etc.). */
function normalizePricingAddinName(up: string): string {
  if (up === "GETOPTBARRIER") return "OPT_BARRIER";
  if (up === "GETOPTTOUCH") return "OPT_TOUCH";
  if (up === "GETOPTPROBHIT") return "OPT_PROB_HIT";
  if (up === "GETOPTPROBINMONEY") return "OPT_PROB_INMONEY";
  if (up === "GETDIFFWEEKS") return "WEEKS";
  if (up === "GETDIFFMONTHS") return "MONTHS";
  if (up === "GETDIFFYEARS") return "YEARS";
  if (up === "GETISLEAPYEAR") return "ISLEAPYEAR";
  if (up === "GETDAYSINMONTH") return "DAYSINMONTH";
  if (up === "GETDAYSINYEAR") return "DAYSINYEAR";
  if (up === "GETWEEKSINYEAR") return "WEEKSINYEAR";
  if (up === "GETROT13") return "ROT13";
  return up;
}

const THAI_DIGITS = ["", "หนึ่ง", "สอง", "สาม", "สี่", "ห้า", "หก", "เจ็ด", "แปด", "เก้า"];
const THAI_POS = ["", "สิบ", "ร้อย", "พัน", "หมื่น", "แสน"];

function thaiIntStringToWords(strRaw: string): string {
  const str = strRaw.replace(/^0+/, "") || "0";
  if (str === "0") return "ศูนย์";
  // Split into 6-digit groups from right to left (millions = ล้าน)
  const groups: string[] = [];
  for (let end = str.length; end > 0; end -= 6) {
    groups.push(str.slice(Math.max(0, end - 6), end));
  }
  groups.reverse();
  let out = "";
  for (let gIdx = 0; gIdx < groups.length; gIdx++) {
    const grp = groups[gIdx]!;
    const len = grp.length;
    const tensDigit = len >= 2 ? Number(grp[len - 2]!) : 0;
    let grpOut = "";
    for (let i = 0; i < len; i++) {
      const d = Number(grp[i]!);
      const pos = len - 1 - i;
      if (d === 0) continue;
      // Verified against LIVE LibreOffice Calc CI #52577702692 & Excel BAHTTEXT spec:
      // `เอ็ด` is used for units digit 1 ONLY when the tens digit in the group is non-zero (11, 21, 121 -> เอ็ด; 101 -> หนึ่งร้อยหนึ่ง)!
      if (pos === 0 && d === 1) {
        grpOut += tensDigit !== 0 ? "เอ็ด" : "หนึ่ง";
      } else if (pos === 1 && d === 1) {
        grpOut += "สิบ";
      } else if (pos === 1 && d === 2) {
        grpOut += "ยี่สิบ";
      } else {
        grpOut += `${THAI_DIGITS[d]!}${THAI_POS[pos]!}`;
      }
    }
    out += grpOut;
    if (gIdx < groups.length - 1) out += "ล้าน";
  }
  return out;
}

/** RT27-08: Exact Excel 15-sig-fig decimal half-away-from-zero rounding without `num * 100 > MAX_SAFE_INTEGER` precision loss! */
function formatThaiBahtText(num: number): string {
  const absNum = Math.abs(num);
  // Convert to canonical decimal representation with Excel's 15 significant digits
  const sci = absNum.toPrecision(15);
  const [mantPart, expPart] = sci.split("e");
  const exp10 = expPart ? Number(expPart) : 0;
  const dotIdx = mantPart!.indexOf(".");
  const rawDigits = mantPart!.replace(".", "");
  const fracLen = dotIdx >= 0 ? mantPart!.length - dotIdx - 1 : 0;
  // Value = rawDigits * 10^(exp10 - fracLen). Shift right by +2 to align at satang (10^-2)!
  const shift = exp10 - fracLen + 2;
  let totalSatangBig: bigint;
  if (shift >= 0) {
    totalSatangBig = BigInt(rawDigits + "0".repeat(shift));
  } else {
    const cut = rawDigits.length + shift;
    if (cut < 0) {
      totalSatangBig = 0n;
    } else {
      const kept = cut === 0 ? "0" : rawDigits.slice(0, cut);
      const nextDigit = Number(rawDigits[cut] ?? "0");
      totalSatangBig = BigInt(kept) + (nextDigit >= 5 ? 1n : 0n);
    }
  }
  if (totalSatangBig === 0n) return "ศูนย์บาทถ้วน";
  const prefix = num < 0 ? "ลบ" : "";
  const bahtBig = totalSatangBig / 100n;
  const satangBig = totalSatangBig % 100n;
  if (bahtBig === 0n) return `${prefix}${thaiIntStringToWords(satangBig.toString())}สตางค์`;
  if (satangBig === 0n) return `${prefix}${thaiIntStringToWords(bahtBig.toString())}บาทถ้วน`;
  return `${prefix}${thaiIntStringToWords(bahtBig.toString())}บาท${thaiIntStringToWords(satangBig.toString())}สตางค์`;
}

function formatChineseNumberString(intVal: number, mode: 1 | 2 | 3): string {
  const digits =
    mode === 2
      ? ["零", "壹", "贰", "叁", "肆", "伍", "陆", "柒", "捌", "玖"]
      : ["零", "一", "二", "三", "四", "五", "六", "七", "八", "九"];
  const s = String(intVal);
  if (mode === 3) {
    return [...s].map((ch) => digits[Number(ch)]!).join("");
  }
  if (intVal === 0) return "零";
  const smallUnits = mode === 2 ? ["", "拾", "佰", "仟"] : ["", "十", "百", "千"];
  const bigUnits = ["", "万", "亿"];
  const chunks: string[] = [];
  for (let end = s.length; end > 0; end -= 4) {
    chunks.push(s.slice(Math.max(0, end - 4), end));
  }
  let out = "";
  let needZero = false;
  for (let cIdx = chunks.length - 1; cIdx >= 0; cIdx--) {
    const ch = chunks[cIdx]!;
    const val = Number(ch);
    if (val === 0) {
      if (out.length > 0) needZero = true;
      continue;
    }
    // RT27-06: Fold inter-chunk `needZero` into `zeroPending` so `100000010` NEVER emits double `零零`!
    let chunkStr = "";
    let zeroPending = needZero;
    needZero = false;
    for (let i = 0; i < ch.length; i++) {
      const d = Number(ch[i]!);
      const pos = ch.length - 1 - i;
      if (d === 0) {
        if (chunkStr.length > 0 || (out.length > 0 && i === 0)) zeroPending = true;
      } else {
        if (zeroPending) {
          chunkStr += "零";
          zeroPending = false;
        }
        // In lowercase Chinese (mode 1), leading 10..19 omits "一" ("十", "十五"), whereas mode 2 keeps "壹拾"!
        if (mode === 1 && pos === 1 && d === 1 && chunkStr.length === 0 && out.length === 0) {
          chunkStr += smallUnits[pos]!;
        } else {
          chunkStr += `${digits[d]!}${smallUnits[pos]!}`;
        }
      }
    }
    out += chunkStr + bigUnits[cIdx]!;
  }
  return out;
}

/** RT27-01: Overflow-safe log-space `ln(Phi(x))` preventing `Infinity * 0 = NaN` in barrier powers! */
function logNormalCdf(x: number): number {
  if (x > -25) {
    const p = normalCdf(x);
    return p <= 0 ? -Infinity : Math.log(p);
  }
  // Exact Mill's ratio asymptotic expansion for far left tail x <= -25
  const ax = -x;
  const inv2 = 1 / (ax * ax);
  const series = 1 - inv2 * (1 - inv2 * (3 - 15 * inv2));
  return -0.5 * ax * ax - Math.log(ax) - 0.5 * Math.log(2 * Math.PI) + Math.log(Math.max(1e-300, series));
}

function powerTimesNormalCdf(base: number, exponent: number, z: number): number {
  if (base <= 0) return 0;
  const logVal = exponent * Math.log(base) + logNormalCdf(z);
  if (!Number.isFinite(logVal)) return logVal > 0 ? Infinity : 0;
  if (logVal < -745) return 0;
  return Math.exp(logVal);
}

function bsProbInMoney(
  spot: number,
  vol: number,
  drift: number,
  T: number,
  lower: number,
  upper: number,
): number {
  const sigT = vol * Math.sqrt(T);
  const muT = (drift - 0.5 * vol * vol) * T;
  const pLo = lower > 0 ? normalCdf((Math.log(lower / spot) - muT) / sigT) : 0;
  const pHi = upper > 0 ? normalCdf((Math.log(upper / spot) - muT) / sigT) : 1;
  return Math.max(0, Math.min(1, pHi - pLo));
}

function bsProbHit(
  spot: number,
  vol: number,
  drift: number,
  T: number,
  lower: number,
  upper: number,
): number {
  if ((lower > 0 && spot <= lower) || (upper > 0 && spot >= upper)) return 1;
  if (lower <= 0 && upper <= 0) return 0;
  const sigT = vol * Math.sqrt(T);
  const mu = drift - 0.5 * vol * vol;
  const muT = mu * T;
  const lam = (2 * mu) / (vol * vol);

  const hitUpperSingle = (u: number): number => {
    const b = Math.log(u / spot);
    const t1 = normalCdf((-b + muT) / sigT);
    const t2 = powerTimesNormalCdf(u / spot, lam, (-b - muT) / sigT);
    return Math.max(0, Math.min(1, t1 + t2));
  };
  const hitLowerSingle = (l: number): number => {
    const a = Math.log(l / spot); // negative
    const t1 = normalCdf((a - muT) / sigT);
    const t2 = powerTimesNormalCdf(l / spot, lam, (a + muT) / sigT);
    return Math.max(0, Math.min(1, t1 + t2));
  };

  if (lower <= 0) return hitUpperSingle(upper);
  if (upper <= 0) return hitLowerSingle(lower);
  if (lower >= upper) return 1;

  // Double-barrier survival probability via Kunitomo-Ikeda / He-Keirstead-Rebholz method of images!
  const a = Math.log(lower / spot); // < 0
  const b = Math.log(upper / spot); // > 0
  const L = b - a;
  let survival = 0;
  for (let n = -20; n <= 20; n++) {
    const shift1 = 2 * n * L;
    const logW1 = (2 * mu * n * L) / (vol * vol);
    const term1 =
      Math.abs(logW1) < 700
        ? Math.exp(logW1) * (normalCdf((b - shift1 - muT) / sigT) - normalCdf((a - shift1 - muT) / sigT))
        : 0;
    const shift2 = 2 * b - 2 * n * L;
    const logW2 = (2 * mu * (b - n * L)) / (vol * vol);
    const term2 =
      Math.abs(logW2) < 700
        ? Math.exp(logW2) * (normalCdf((b - shift2 - muT) / sigT) - normalCdf((a - shift2 - muT) / sigT))
        : 0;
    survival += term1 - term2;
  }
  return Math.max(0, Math.min(1, 1 - survival));
}

function bsVanillaPrice(
  spot: number,
  vol: number,
  r: number,
  rf: number,
  T: number,
  strike: number,
  isCall: boolean,
): number {
  const sigT = vol * Math.sqrt(T);
  const d1 = (Math.log(spot / strike) + (r - rf + 0.5 * vol * vol) * T) / sigT;
  const d2 = d1 - sigT;
  const dfR = Math.exp(-r * T);
  const dfQ = Math.exp(-rf * T);
  return isCall
    ? spot * dfQ * normalCdf(d1) - strike * dfR * normalCdf(d2)
    : strike * dfR * normalCdf(-d2) - spot * dfQ * normalCdf(-d1);
}

/**
 * RT27-02: Exact Ikeda-Kunitomo (1992) closed-form European Double-Barrier Knock-Out Call/Put (zero-rebate)!
 * Reference: Haug, "The Complete Guide to Option Pricing Formulas" §4.17.2.
 */
function bsDoubleBarrierKnockOutZeroRebate(
  spot: number,
  vol: number,
  r: number,
  rf: number,
  T: number,
  strike: number,
  L: number,
  U: number,
  isCall: boolean,
): number {
  if (L >= U || spot <= L || spot >= U) return 0;
  if (isCall && strike >= U) return 0;
  if (!isCall && strike <= L) return 0;

  const b = r - rf;
  const sig2 = vol * vol;
  const sigT = vol * Math.sqrt(T);
  const dfR = Math.exp(-r * T);
  const dfQ = Math.exp(-rf * T);
  const mu1 = (2 * b) / sig2 + 1;
  const mu3 = (2 * b) / sig2 - 1;
  const ul = U / L;
  const effLower = Math.max(L, strike);
  const effUpper = Math.min(U, strike);

  let sum1 = 0;
  let sum2 = 0;
  for (let n = -10; n <= 10; n++) {
    const uln = Math.pow(ul, n);
    const l2OverS = (L * L) / (spot * uln * uln);
    const su2 = spot * uln * uln;

    if (isCall) {
      const d1 = (Math.log(su2 / effLower) + (b + 0.5 * sig2) * T) / sigT;
      const d2 = (Math.log(su2 / U) + (b + 0.5 * sig2) * T) / sigT;
      const d3 = (Math.log(l2OverS / effLower) + (b + 0.5 * sig2) * T) / sigT;
      const d4 = (Math.log(l2OverS / U) + (b + 0.5 * sig2) * T) / sigT;

      const t1 =
        powerTimesNormalCdf(ul, n * mu1, d1) -
        powerTimesNormalCdf(ul, n * mu1, d2) -
        (powerTimesNormalCdf(L / (spot * uln), mu1, d3) - powerTimesNormalCdf(L / (spot * uln), mu1, d4));
      const t2 =
        powerTimesNormalCdf(ul, n * mu3, d1 - sigT) -
        powerTimesNormalCdf(ul, n * mu3, d2 - sigT) -
        (powerTimesNormalCdf(L / (spot * uln), mu3, d3 - sigT) - powerTimesNormalCdf(L / (spot * uln), mu3, d4 - sigT));
      sum1 += t1;
      sum2 += t2;
    } else {
      const y1 = (Math.log(su2 / effUpper) + (b + 0.5 * sig2) * T) / sigT;
      const y2 = (Math.log(su2 / L) + (b + 0.5 * sig2) * T) / sigT;
      const y3 = (Math.log(l2OverS / effUpper) + (b + 0.5 * sig2) * T) / sigT;
      const y4 = (Math.log(l2OverS / L) + (b + 0.5 * sig2) * T) / sigT;

      const t1 =
        powerTimesNormalCdf(ul, n * mu3, y2 - sigT) -
        powerTimesNormalCdf(ul, n * mu3, y1 - sigT) -
        (powerTimesNormalCdf(L / (spot * uln), mu3, y4 - sigT) - powerTimesNormalCdf(L / (spot * uln), mu3, y3 - sigT));
      const t2 =
        powerTimesNormalCdf(ul, n * mu1, y2) -
        powerTimesNormalCdf(ul, n * mu1, y1) -
        (powerTimesNormalCdf(L / (spot * uln), mu1, y4) - powerTimesNormalCdf(L / (spot * uln), mu1, y3));
      sum1 += t1;
      sum2 += t2;
    }
  }
  const price = isCall
    ? spot * dfQ * sum1 - strike * dfR * sum2
    : strike * dfR * sum1 - spot * dfQ * sum2;
  return Number.isFinite(price) ? Math.max(0, price) : Number.NaN;
}

/**
 * Reiner-Rubinstein (1991) Single-Barrier, Ikeda-Kunitomo (1992) Double-Barrier,
 * and Exact European End-of-Period (`continuous = "e"`) Barrier Option pricing (RT27-01, RT27-02, RT27-03 hardened!).
 */
function bsBarrierPrice(
  spot: number,
  vol: number,
  r: number,
  rf: number,
  T: number,
  strike: number,
  lower: number,
  upper: number,
  rebate: number,
  isCall: boolean,
  isKnockIn: boolean,
  isContinuous: boolean,
): number {
  const hasLower = lower > 0;
  const hasUpper = upper > 0;
  const vanilla = bsVanillaPrice(spot, vol, r, rf, T, strike, isCall);
  const dfR = Math.exp(-r * T);
  const dfQ = Math.exp(-rf * T);

  if (!hasLower && !hasUpper) return isKnockIn ? 0 : vanilla;

  // RT27-03: Exact European / End-of-Period ("e") barrier monitoring via truncated lognormal integral!
  if (!isContinuous) {
    if (hasLower && hasUpper && lower >= upper) {
      return isKnockIn ? vanilla : rebate * dfR;
    }
    const sigT = vol * Math.sqrt(T);
    const b = r - rf;
    const d1Of = (x: number) => (Math.log(spot / x) + (b + 0.5 * vol * vol) * T) / sigT;
    const pSurvive = bsProbInMoney(spot, vol, b, T, hasLower ? lower : 0, hasUpper ? upper : 0);
    const pOut = 1 - pSurvive;

    let koZero = 0;
    if (isCall) {
      const lo = hasLower ? Math.max(lower, strike) : strike;
      const hi = hasUpper ? upper : Infinity;
      if (lo < hi) {
        const n1Lo = normalCdf(d1Of(lo));
        const n2Lo = normalCdf(d1Of(lo) - sigT);
        const n1Hi = Number.isFinite(hi) ? normalCdf(d1Of(hi)) : 0;
        const n2Hi = Number.isFinite(hi) ? normalCdf(d1Of(hi) - sigT) : 0;
        koZero = Math.max(0, spot * dfQ * (n1Lo - n1Hi) - strike * dfR * (n2Lo - n2Hi));
      }
    } else {
      const lo = hasLower ? lower : 0;
      const hi = hasUpper ? Math.min(upper, strike) : strike;
      if (lo < hi) {
        const n1Hi = normalCdf(-d1Of(hi));
        const n2Hi = normalCdf(-(d1Of(hi) - sigT));
        const n1Lo = lo > 0 ? normalCdf(-d1Of(lo)) : 0;
        const n2Lo = lo > 0 ? normalCdf(-(d1Of(lo) - sigT)) : 0;
        koZero = Math.max(0, strike * dfR * (n2Hi - n2Lo) - spot * dfQ * (n1Hi - n1Lo));
      }
    }
    return isKnockIn ? Math.max(0, vanilla - koZero + rebate * dfR * pSurvive) : Math.max(0, koZero + rebate * dfR * pOut);
  }

  // Immediate knock-in / knock-out if barrier already breached at t=0 (or invalid crossed barriers L >= U)
  if ((hasLower && hasUpper && lower >= upper) || (hasLower && spot <= lower) || (hasUpper && spot >= upper)) {
    return isKnockIn ? vanilla : rebate;
  }

  // RT27-02: Exact Ikeda-Kunitomo (1992) double-barrier pricing (NO independence approximation, NO double-subtracted rebate!)
  if (hasLower && hasUpper) {
    const koZero = bsDoubleBarrierKnockOutZeroRebate(spot, vol, r, rf, T, strike, lower, upper, isCall);
    if (!Number.isFinite(koZero)) return Number.NaN;
    const pHit = bsProbHit(spot, vol, r - rf, T, lower, upper);
    if (isKnockIn) {
      return Math.max(0, vanilla - koZero + rebate * dfR * (1 - pHit));
    }
    return Math.max(0, koZero + rebate * dfR * pHit);
  }

  // Single-barrier exact Reiner-Rubinstein (1991) equations (A..F) with log-space overflow protection (RT27-01!)
  const H = hasLower ? lower : upper;
  const isDown = hasLower;
  const eta = isDown ? 1 : -1;
  const phi = isCall ? 1 : -1;
  const b = r - rf;
  const sig2 = vol * vol;
  const sigT = vol * Math.sqrt(T);
  const mu = (b - 0.5 * sig2) / sig2;

  const x1 = Math.log(spot / strike) / sigT + (1 + mu) * sigT;
  const x2 = Math.log(spot / H) / sigT + (1 + mu) * sigT;
  const y1 = Math.log((H * H) / (spot * strike)) / sigT + (1 + mu) * sigT;
  const y2 = Math.log(H / spot) / sigT + (1 + mu) * sigT;

  const hs = H / spot;
  const A = phi * spot * dfQ * normalCdf(phi * x1) - phi * strike * dfR * normalCdf(phi * (x1 - sigT));
  const B = phi * spot * dfQ * normalCdf(phi * x2) - phi * strike * dfR * normalCdf(phi * (x2 - sigT));
  const C =
    phi * spot * dfQ * powerTimesNormalCdf(hs, 2 * (mu + 1), eta * y1) -
    phi * strike * dfR * powerTimesNormalCdf(hs, 2 * mu, eta * (y1 - sigT));
  const D =
    phi * spot * dfQ * powerTimesNormalCdf(hs, 2 * (mu + 1), eta * y2) -
    phi * strike * dfR * powerTimesNormalCdf(hs, 2 * mu, eta * (y2 - sigT));
  const E =
    rebate === 0
      ? 0
      : rebate * dfR * (normalCdf(eta * (x2 - sigT)) - powerTimesNormalCdf(hs, 2 * mu, eta * (y2 - sigT)));

  // RT27-01: Skip F completely when rebate === 0 (avoids sqrt(neg) NaN under negative r!); fail closed to NaN -> #NUM! if rebate !== 0 & disc < 0!
  let F = 0;
  if (rebate !== 0) {
    const disc = mu * mu + (2 * r) / sig2;
    if (disc < 0) return Number.NaN;
    const lam = Math.sqrt(disc);
    const z = Math.log(H / spot) / sigT + lam * sigT;
    F =
      rebate *
      (powerTimesNormalCdf(hs, mu + lam, eta * z) +
        powerTimesNormalCdf(hs, mu - lam, eta * (z - 2 * lam * sigT)));
  }

  let price: number;
  if (isCall) {
    if (isDown) {
      if (isKnockIn) price = strike > H ? C + E : A - B + D + E;
      else price = strike > H ? A - C + F : B - D + F;
    } else {
      if (isKnockIn) price = strike > H ? A + E : B - C + D + E;
      else price = strike > H ? F : A - B + C - D + F;
    }
  } else {
    if (isDown) {
      if (isKnockIn) price = strike > H ? B - C + D + E : A + E;
      else price = strike > H ? A - B + C - D + F : F;
    } else {
      if (isKnockIn) price = strike > H ? A - B + D + E : C + E;
      else price = strike > H ? B - D + F : A - C + F;
    }
  }
  return Number.isFinite(price) ? Math.max(0, price) : Number.NaN;
}

function bsTouchPrice(
  spot: number,
  vol: number,
  r: number,
  rf: number,
  T: number,
  lower: number,
  upper: number,
  isForeign: boolean,
  isKnockIn: boolean,
  isContinuous: boolean,
): number {
  const drift = isForeign ? r - rf + vol * vol : r - rf;
  const disc = Math.exp(-(isForeign ? rf : r) * T);
  const scale = isForeign ? spot : 1;
  if (!isContinuous) {
    const pBetween = bsProbInMoney(spot, vol, drift, T, lower, upper);
    const prob = isKnockIn ? 1 - pBetween : pBetween;
    return scale * disc * prob;
  }
  const pHit = bsProbHit(spot, vol, drift, T, lower, upper);
  const prob = isKnockIn ? pHit : 1 - pHit;
  return scale * disc * prob;
}

function evaluateBlackScholesExoticOption(
  fn: "OPT_PROB_INMONEY" | "OPT_PROB_HIT" | "OPT_TOUCH" | "OPT_BARRIER",
  args: ExprNode[],
  ctx: EvalContext,
): EvalResult {
  const ev = (idx: number): EvalResult =>
    args[idx] && args[idx]!.kind !== "empty_arg" ? evaluateAst(args[idx]!, ctx) : { status: "OK", value: null };

  if (fn === "OPT_PROB_INMONEY") {
    if (args.length < 6 || args.length > 8) return { status: "ERROR", errorCode: "#VALUE!" };
    const vals: number[] = [];
    for (let i = 0; i < 6; i++) {
      const r = ev(i);
      if (r.status !== "OK") return r;
      const n = toArithNum(r.value);
      if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
      vals.push(n);
    }
    const [spot, vol, drift, T, rawLower, rawUpper] = vals as [number, number, number, number, number, number];
    if (spot <= 0 || vol <= 0 || T <= 0 || !Number.isFinite(spot + vol + drift + T)) {
      return { status: "ERROR", errorCode: "#NUM!" };
    }
    let lower = rawLower;
    let upper = rawUpper;
    if (args.length >= 7 && args[6]!.kind !== "empty_arg") {
      const kR = ev(6);
      if (kR.status !== "OK") return kR;
      const strike = toArithNum(kR.value);
      if (Number.isNaN(strike)) return { status: "ERROR", errorCode: "#VALUE!" };
      let pc = "c";
      if (args.length >= 8 && args[7]!.kind !== "empty_arg") {
        const pcR = ev(7);
        if (pcR.status !== "OK") return pcR;
        pc = toExcelText(pcR.value).trim().toLowerCase();
      }
      if (pc !== "c" && pc !== "p") return { status: "ERROR", errorCode: "#VALUE!" };
      if (strike > 0) {
        if (pc === "c") lower = lower > 0 ? Math.max(lower, strike) : strike;
        else upper = upper > 0 ? Math.min(upper, strike) : strike;
      }
    }
    if (lower > 0 && upper > 0 && lower >= upper) return { status: "OK", value: 0 };
    const out = bsProbInMoney(spot, vol, drift, T, lower, upper);
    return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
  }

  if (fn === "OPT_PROB_HIT") {
    if (args.length !== 6) return { status: "ERROR", errorCode: "#VALUE!" };
    const vals: number[] = [];
    for (let i = 0; i < 6; i++) {
      const r = ev(i);
      if (r.status !== "OK") return r;
      const n = toArithNum(r.value);
      if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
      vals.push(n);
    }
    const [spot, vol, drift, T, lower, upper] = vals as [number, number, number, number, number, number];
    if (spot <= 0 || vol <= 0 || T <= 0 || !Number.isFinite(spot + vol + drift + T)) {
      return { status: "ERROR", errorCode: "#NUM!" };
    }
    const out = bsProbHit(spot, vol, drift, T, lower, upper);
    return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
  }

  if (fn === "OPT_TOUCH") {
    if (args.length < 10 || args.length > 11) return { status: "ERROR", errorCode: "#VALUE!" };
    const nums: number[] = [];
    for (let i = 0; i < 7; i++) {
      const r = ev(i);
      if (r.status !== "OK") return r;
      const n = toArithNum(r.value);
      if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
      nums.push(n);
    }
    const [spot, vol, rRate, rf, T, lower, upper] = nums as [number, number, number, number, number, number, number];
    if (spot <= 0 || vol <= 0 || T <= 0 || !Number.isFinite(spot + vol + rRate + rf + T)) {
      return { status: "ERROR", errorCode: "#NUM!" };
    }
    const fdR = ev(7);
    const ioR = ev(8);
    const bcR = ev(9);
    const grR = args.length === 11 ? ev(10) : { status: "OK" as const, value: "v" };
    for (const x of [fdR, ioR, bcR, grR]) if (x.status !== "OK") return x;
    const fd = toExcelText(fdR.value).trim().toLowerCase();
    const io = toExcelText(ioR.value).trim().toLowerCase();
    const bc = toExcelText(bcR.value).trim().toLowerCase();
    const greek = grR.value === null ? "v" : toExcelText(grR.value).trim().toLowerCase();
    if (!["d", "f"].includes(fd) || !["i", "o"].includes(io) || !["c", "e"].includes(bc)) {
      return { status: "ERROR", errorCode: "#VALUE!" };
    }
    const evalFn = (s: number, v: number, r0: number, rf0: number, t0: number) =>
      bsTouchPrice(s, v, r0, rf0, t0, lower, upper, fd === "f", io === "i", bc === "c");
    const out = computeOptionGreek(greek, spot, vol, rRate, rf, T, evalFn, { lower, upper });
    if (out === null) return { status: "ERROR", errorCode: "#VALUE!" };
    return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
  }

  // OPT_BARRIER(spot, vol, r, rf, T, strike, lower, upper, rebate, put_call, in_out, continuous [, greek])
  if (args.length < 12 || args.length > 13) return { status: "ERROR", errorCode: "#VALUE!" };
  const nums: number[] = [];
  for (let i = 0; i < 9; i++) {
    const r = ev(i);
    if (r.status !== "OK") return r;
    const n = toArithNum(r.value);
    if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
    nums.push(n);
  }
  const [spot, vol, rRate, rf, T, strike, lower, upper, rebate] = nums as [
    number, number, number, number, number, number, number, number, number,
  ];
  if (spot <= 0 || vol <= 0 || T <= 0 || strike <= 0 || !Number.isFinite(spot + vol + rRate + rf + T + strike + rebate)) {
    return { status: "ERROR", errorCode: "#NUM!" };
  }
  const pcR = ev(9);
  const ioR = ev(10);
  const contR = ev(11);
  const grR = args.length === 13 ? ev(12) : { status: "OK" as const, value: "v" };
  for (const x of [pcR, ioR, contR, grR]) if (x.status !== "OK") return x;
  const pc = toExcelText(pcR.value).trim().toLowerCase();
  const io = toExcelText(ioR.value).trim().toLowerCase();
  const cont = toExcelText(contR.value).trim().toLowerCase();
  const greek = grR.value === null ? "v" : toExcelText(grR.value).trim().toLowerCase();
  if (!["c", "p"].includes(pc) || !["i", "o"].includes(io) || !["c", "e"].includes(cont)) {
    return { status: "ERROR", errorCode: "#VALUE!" };
  }
  const evalFn = (s: number, v: number, r0: number, rf0: number, t0: number) =>
    bsBarrierPrice(s, v, r0, rf0, t0, strike, lower, upper, rebate, pc === "c", io === "i", cont === "c");
  const out = computeOptionGreek(greek, spot, vol, rRate, rf, T, evalFn, { lower, upper });
  if (out === null) return { status: "ERROR", errorCode: "#VALUE!" };
  return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
}

/** RT27-05: Barrier-safe finite-difference Greeks (never steps across L/U!) + Calc `"p"`/`"price"` aliases! */
function computeOptionGreek(
  greek: string,
  spot: number,
  vol: number,
  r: number,
  rf: number,
  T: number,
  priceFn: (s: number, v: number, r0: number, rf0: number, t0: number) => number,
  barriers?: { lower: number; upper: number },
): number | null {
  let epsS = Math.max(1e-5, spot * 1e-4);
  if (barriers) {
    if (barriers.lower > 0 && spot > barriers.lower) {
      epsS = Math.min(epsS, (spot - barriers.lower) * 0.25);
    }
    if (barriers.upper > 0 && spot < barriers.upper) {
      epsS = Math.min(epsS, (barriers.upper - spot) * 0.25);
    }
    epsS = Math.max(epsS, spot * 1e-8);
  }
  const epsV = Math.min(1e-4, vol * 0.1);
  const epsR = 1e-4;
  const epsT = Math.min(1e-4, T * 0.1);
  switch (greek) {
    case "v":
    case "value":
    case "p":
    case "price":
      return priceFn(spot, vol, r, rf, T);
    case "d":
    case "delta":
      return (priceFn(spot + epsS, vol, r, rf, T) - priceFn(Math.max(1e-9, spot - epsS), vol, r, rf, T)) / (2 * epsS);
    case "g":
    case "gamma":
      return (
        (priceFn(spot + epsS, vol, r, rf, T) - 2 * priceFn(spot, vol, r, rf, T) + priceFn(Math.max(1e-9, spot - epsS), vol, r, rf, T)) /
        (epsS * epsS)
      );
    case "t":
    case "theta":
      return -(priceFn(spot, vol, r, rf, T + epsT) - priceFn(spot, vol, r, rf, Math.max(1e-9, T - epsT))) / (2 * epsT);
    case "e":
    case "vega":
      return (priceFn(spot, vol + epsV, r, rf, T) - priceFn(spot, Math.max(1e-9, vol - epsV), r, rf, T)) / (2 * epsV);
    case "r":
    case "rho":
      return (priceFn(spot, vol, r + epsR, rf, T) - priceFn(spot, vol, r - epsR, rf, T)) / (2 * epsR);
    case "f":
    case "rhof":
      return (priceFn(spot, vol, r, rf + epsR, T) - priceFn(spot, vol, r, rf - epsR, T)) / (2 * epsR);
    default:
      return null;
  }
}

/** v3.8.0: Exact Analytical Black-Scholes-Merton Option Pricing (`OPT_BS`) & Full Analytical Greeks (`OPT_BS_GREEKS`)! */
function evaluateBlackScholesVanillaAndGreeks(
  fn: "OPT_BS" | "OPT_BS_GREEKS",
  args: ExprNode[],
  ctx: EvalContext,
): EvalResult {
  const expectedArgs = fn === "OPT_BS" ? 7 : 8;
  if (args.length !== expectedArgs) return { status: "ERROR", errorCode: "#VALUE!" };
  const nums: number[] = [];
  for (let i = 0; i < 6; i++) {
    const r = evaluateAst(args[i]!, ctx);
    if (r.status !== "OK") return r;
    const n = toArithNum(r.value);
    if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
    nums.push(n);
  }
  const [S, vol, rRate, rf, T, K] = nums as [number, number, number, number, number, number];
  if (S <= 0 || vol <= 0 || T <= 0 || K <= 0 || !Number.isFinite(S + vol + rRate + rf + T + K)) {
    return { status: "ERROR", errorCode: "#NUM!" };
  }
  const pcR = evaluateAst(args[6]!, ctx);
  if (pcR.status !== "OK") return pcR;
  const pc = toExcelText(pcR.value).trim().toLowerCase();
  if (pc !== "c" && pc !== "p" && pc !== "call" && pc !== "put") return { status: "ERROR", errorCode: "#VALUE!" };
  const isCall = pc === "c" || pc === "call";

  const sqrtT = Math.sqrt(T);
  const sigT = vol * sqrtT;
  const d1 = (Math.log(S / K) + (rRate - rf + 0.5 * vol * vol) * T) / sigT;
  const d2 = d1 - sigT;
  const dfR = Math.exp(-rRate * T);
  const dfQ = Math.exp(-rf * T);
  const pdfD1 = Math.exp(-0.5 * d1 * d1) / Math.sqrt(2 * Math.PI);
  const value = isCall
    ? S * dfQ * normalCdf(d1) - K * dfR * normalCdf(d2)
    : K * dfR * normalCdf(-d2) - S * dfQ * normalCdf(-d1);

  if (fn === "OPT_BS") {
    return Number.isFinite(value) ? { status: "OK", value: Math.max(0, value) } : { status: "ERROR", errorCode: "#NUM!" };
  }
  const gR = evaluateAst(args[7]!, ctx);
  if (gR.status !== "OK") return gR;
  const greek = toExcelText(gR.value).trim().toLowerCase();
  let out: number;
  switch (greek) {
    case "v":
    case "value":
    case "p":
    case "price":
      out = Math.max(0, value);
      break;
    case "d":
    case "delta":
      out = isCall ? dfQ * normalCdf(d1) : -dfQ * normalCdf(-d1);
      break;
    case "g":
    case "gamma":
      out = (dfQ * pdfD1) / (S * sigT);
      break;
    case "e":
    case "vega":
      out = S * dfQ * pdfD1 * sqrtT;
      break;
    case "t":
    case "theta":
      out = isCall
        ? -(S * dfQ * pdfD1 * vol) / (2 * sqrtT) - rRate * K * dfR * normalCdf(d2) + rf * S * dfQ * normalCdf(d1)
        : -(S * dfQ * pdfD1 * vol) / (2 * sqrtT) + rRate * K * dfR * normalCdf(-d2) - rf * S * dfQ * normalCdf(-d1);
      break;
    case "r":
    case "rho":
      out = isCall ? K * T * dfR * normalCdf(d2) : -K * T * dfR * normalCdf(-d2);
      break;
    case "f":
    case "rhof":
      out = isCall ? -S * T * dfQ * normalCdf(d1) : S * T * dfQ * normalCdf(-d1);
      break;
    case "a":
    case "vanna":
      out = (-dfQ * pdfD1 * d2) / vol;
      break;
    case "o":
    case "volga":
    case "vomma":
      out = (S * dfQ * pdfD1 * sqrtT * d1 * d2) / vol;
      break;
    default:
      return { status: "ERROR", errorCode: "#VALUE!" };
  }
  return Number.isFinite(out) ? { status: "OK", value: out } : { status: "ERROR", errorCode: "#NUM!" };
}

function aggregateEtaSlice(
  aggSpec: { kind: "eta"; fn: string } | { kind: "lambda"; lambda: ExcelLambdaClosure },
  values: EvalScalar[],
  allValues: EvalScalar[],
  ctx: EvalContext,
): EvalResult {
  if (ctx._evalBudget && ++ctx._evalBudget.steps > ctx._evalBudget.limit) {
    return { status: "ERROR", errorCode: "#NUM!", reason: "Formula evaluation step budget exceeded." };
  }
  if (aggSpec.kind === "lambda") {
    const mat: EvalScalar[][] = values.map((v) => [v]);
    const res = invokeExcelLambdaWithEvalArgs(
      aggSpec.lambda,
      [{ status: "OK", value: mat[0]?.[0] ?? null, matrix: mat }],
      ctx,
    );
    // RT26-10: Reject non-scalar array or uninvoked lambda results with #CALC!
    if (res.status === "OK" && isNonScalarLambdaResult(res)) {
      return { status: "ERROR", errorCode: "#CALC!" };
    }
    return res;
  }
  const nums = values.filter((v): v is number => typeof v === "number" && Number.isFinite(v));
  switch (aggSpec.fn) {
    case "SUM":
      return { status: "OK", value: nums.reduce((a, b) => a + b, 0) };
    case "AVERAGE":
      return nums.length > 0 ? { status: "OK", value: nums.reduce((a, b) => a + b, 0) / nums.length } : { status: "ERROR", errorCode: "#DIV/0!" };
    case "COUNT":
      return { status: "OK", value: nums.length };
    case "COUNTA":
      return { status: "OK", value: values.filter((v) => v !== null && v !== undefined && v !== "").length };
    case "MIN":
      return { status: "OK", value: nums.length > 0 ? Math.min(...nums) : 0 };
    case "MAX":
      return { status: "OK", value: nums.length > 0 ? Math.max(...nums) : 0 };
    case "PRODUCT":
      return { status: "OK", value: nums.length > 0 ? nums.reduce((a, b) => a * b, 1) : 0 };
    case "MEDIAN": {
      if (nums.length === 0) return { status: "ERROR", errorCode: "#NUM!" };
      const s = [...nums].sort((a, b) => a - b);
      const mid = s.length >> 1;
      return { status: "OK", value: s.length % 2 === 1 ? s[mid]! : (s[mid - 1]! + s[mid]!) / 2 };
    }
    case "PERCENTOF": {
      const allNums = allValues.filter((v): v is number => typeof v === "number" && Number.isFinite(v));
      const den = allNums.reduce((a, b) => a + b, 0);
      if (den === 0) return { status: "ERROR", errorCode: "#DIV/0!" };
      return { status: "OK", value: nums.reduce((a, b) => a + b, 0) / den };
    }
    default:
      return { status: "ERROR", errorCode: "#VALUE!" };
  }
}

function makeGroupKeyTuple(vals: EvalScalar[]): string {
  // RT26-10: Collision-free, type-tagged, case-folded group key (distinguishes 1 vs "1", folds "Apple" === "apple")!
  return JSON.stringify(
    vals.map((v) => {
      if (v === null || v === undefined || v === "") return ["e"];
      if (typeof v === "string") return ["s", v.toLowerCase()];
      if (typeof v === "boolean") return ["b", v ? 1 : 0];
      return ["n", v];
    }),
  );
}

function compareKeyTuples(a: EvalScalar[], b: EvalScalar[]): number {
  const len = Math.max(a.length, b.length);
  for (let i = 0; i < len; i++) {
    const cmp = excelCompareScalars(a[i] ?? "", b[i] ?? "");
    if (cmp !== 0) return cmp;
  }
  return 0;
}

function parseGroupByFuncArg(
  node: ExprNode,
  ctx: EvalContext,
): { kind: "eta"; fn: string } | { kind: "lambda"; lambda: ExcelLambdaClosure } | EvalResult {
  if (node.kind === "name") {
    const up = node.name.replace(/^_xlfn\.|_xlpm\./i, "").toUpperCase();
    if (["SUM", "AVERAGE", "COUNT", "COUNTA", "MIN", "MAX", "PRODUCT", "MEDIAN", "PERCENTOF"].includes(up)) {
      return { kind: "eta", fn: up };
    }
  }
  const ev = evaluateAst(node, ctx);
  if (ev.status !== "OK") return ev;
  if (ev.lambda) return { kind: "lambda", lambda: ev.lambda };
  return { status: "ERROR", errorCode: "#VALUE!" };
}

function evaluateGroupOrPivotBy(fn: "GROUPBY" | "PIVOTBY", args: ExprNode[], ctx: EvalContext): EvalResult {
  const isPivot = fn === "PIVOTBY";
  const minArgs = isPivot ? 4 : 3;
  const maxArgs = isPivot ? 11 : 8;
  if (args.length < minArgs || args.length > maxArgs) return { status: "ERROR", errorCode: "#VALUE!" };

  // RT26-10: Allow errors during initial fetch so rows excluded by `filter_array` do NOT poison the result!
  const rowGm = getRangeMatrix(args[0]!, ctx, { allowErrors: true });
  if (rowGm.status !== "OK") return rowGm;
  const colGm = isPivot ? getRangeMatrix(args[1]!, ctx, { allowErrors: true }) : null;
  if (colGm && colGm.status !== "OK") return colGm;
  const valGm = getRangeMatrix(args[isPivot ? 2 : 1]!, ctx, { allowErrors: true });
  if (valGm.status !== "OK") return valGm;

  const funcArg = parseGroupByFuncArg(args[isPivot ? 3 : 2]!, ctx);
  if ("status" in funcArg) return funcArg;

  const nRows = rowGm.matrix.length;
  if (valGm.matrix.length !== nRows || (colGm && colGm.matrix.length !== nRows)) {
    return { status: "ERROR", errorCode: "#VALUE!" };
  }

  const evalOptInt = (idx: number, def: number): { status: "OK"; val: number } | EvalResult => {
    if (!args[idx] || args[idx]!.kind === "empty_arg") return { status: "OK", val: def };
    const r = evaluateAst(args[idx]!, ctx);
    if (r.status !== "OK") return r;
    const n = Math.trunc(toArithNum(r.value));
    if (Number.isNaN(n)) return { status: "ERROR", errorCode: "#VALUE!" };
    return { status: "OK", val: n };
  };

  // RT26-09: Evaluate & validate ALL optional arguments!
  const fhRes = evalOptInt(isPivot ? 4 : 3, 0);
  if (!("val" in fhRes)) return fhRes;
  const fieldHeaders = fhRes.val;
  if (fieldHeaders < 0 || fieldHeaders > 3) return { status: "ERROR", errorCode: "#VALUE!" };

  const rowTdRes = evalOptInt(isPivot ? 5 : 4, 1);
  if (!("val" in rowTdRes)) return rowTdRes;
  const rowTotalDepth = rowTdRes.val;

  const rowSortRes = evalOptInt(isPivot ? 6 : 5, 0);
  if (!("val" in rowSortRes)) return rowSortRes;
  const rowSortOrder = rowSortRes.val;

  let colTotalDepth = 1;
  let colSortOrder = 0;
  if (isPivot) {
    const colTdRes = evalOptInt(7, 1);
    if (!("val" in colTdRes)) return colTdRes;
    colTotalDepth = colTdRes.val;
    const colSortRes = evalOptInt(8, 0);
    if (!("val" in colSortRes)) return colSortRes;
    colSortOrder = colSortRes.val;
    if (args[10] && args[10]!.kind !== "empty_arg") {
      const relRes = evalOptInt(10, 0);
      if (!("val" in relRes)) return relRes;
    }
  } else if (args[7] && args[7]!.kind !== "empty_arg") {
    const relRes = evalOptInt(7, 0);
    if (!("val" in relRes)) return relRes;
  }

  // Optional filter_array (RT26-10: strictly validate boolean/number/empty, reject text strings with #VALUE!)
  const filterIdx = isPivot ? 9 : 6;
  let filterVec: boolean[] | null = null;
  if (args[filterIdx] && args[filterIdx]!.kind !== "empty_arg") {
    const fGm = getRangeMatrix(args[filterIdx]!, ctx);
    if (fGm.status !== "OK") return fGm;
    if (fGm.matrix.length !== nRows) return { status: "ERROR", errorCode: "#VALUE!" };
    filterVec = [];
    for (const r of fGm.matrix) {
      const v = r[0];
      if (typeof v === "boolean") filterVec.push(v);
      else if (typeof v === "number") filterVec.push(v !== 0);
      else if (v === null || v === undefined) filterVec.push(false);
      else return { status: "ERROR", errorCode: "#VALUE!" };
    }
  }

  const hasHeader = fieldHeaders === 1 || fieldHeaders === 3;
  const showHeader = fieldHeaders === 2 || fieldHeaders === 3;
  const startRow = hasHeader ? 1 : 0;
  const nRowKeyCols = rowGm.matrix[0]?.length ?? 1;
  const nValCols = valGm.matrix[0]?.length ?? 1;

  // Collect surviving rows & propagate errors ONLY for surviving rows!
  const filteredRows: number[] = [];
  for (let r = startRow; r < nRows; r++) {
    if (filterVec && !filterVec[r]) continue;
    for (let c = 0; c < nRowKeyCols; c++) {
      const err = rowGm.matrixErrors?.[`${r},${c}`];
      if (err) return { status: "ERROR", errorCode: err };
    }
    if (colGm) {
      const nColKeyCols = colGm.matrix[0]?.length ?? 1;
      for (let c = 0; c < nColKeyCols; c++) {
        const err = colGm.matrixErrors?.[`${r},${c}`];
        if (err) return { status: "ERROR", errorCode: err };
      }
    }
    for (let c = 0; c < nValCols; c++) {
      const err = valGm.matrixErrors?.[`${r},${c}`];
      if (err) return { status: "ERROR", errorCode: err };
    }
    filteredRows.push(r);
  }
  if (filteredRows.length === 0) return { status: "ERROR", errorCode: "#CALC!" };

  const allValsByCol: EvalScalar[][] = Array.from({ length: nValCols }, (_, vc) =>
    filteredRows.map((r) => valGm.matrix[r]![vc] ?? null),
  );

  if (!isPivot) {
    const groups = new Map<string, { keys: EvalScalar[]; indices: number[] }>();
    for (const r of filteredRows) {
      const keys = rowGm.matrix[r]!;
      const kStr = makeGroupKeyTuple(keys);
      const g = groups.get(kStr);
      if (g) g.indices.push(r);
      else groups.set(kStr, { keys: [...keys], indices: [r] });
    }
    if ((groups.size + 2) * (nRowKeyCols + nValCols) > MAX_RANGE_CELLS) {
      return { status: "UNSUPPORTED", reason: "GROUPBY output exceeds safety cell cap." };
    }

    const builtRows: EvalScalar[][] = [];
    for (const ent of groups.values()) {
      const rowOut: EvalScalar[] = [...ent.keys];
      for (let vc = 0; vc < nValCols; vc++) {
        const slice = ent.indices.map((r) => valGm.matrix[r]![vc] ?? null);
        const res = aggregateEtaSlice(funcArg, slice, allValsByCol[vc]!, ctx);
        if (res.status !== "OK") return res;
        rowOut.push(res.value ?? null);
      }
      builtRows.push(rowOut);
    }

    // RT26-09: Full multi-column lexicographic sort + `sort_order` (1-indexed ascending / negative descending)!
    if (rowSortOrder === 0) {
      builtRows.sort((a, b) => compareKeyTuples(a.slice(0, nRowKeyCols), b.slice(0, nRowKeyCols)));
    } else {
      const colIdx = Math.abs(rowSortOrder) - 1;
      const dir = rowSortOrder > 0 ? 1 : -1;
      if (colIdx >= nRowKeyCols + nValCols) return { status: "ERROR", errorCode: "#VALUE!" };
      builtRows.sort((a, b) => dir * excelCompareScalars(a[colIdx] ?? "", b[colIdx] ?? ""));
    }

    const out: EvalScalar[][] = [];
    if (showHeader) {
      if (fieldHeaders === 3 && nRows > 0) {
        out.push([...rowGm.matrix[0]!, ...valGm.matrix[0]!]);
      } else {
        out.push([
          ...Array.from({ length: nRowKeyCols }, (_, i) => `Row Field ${i + 1}`),
          ...Array.from({ length: nValCols }, (_, i) => `Value ${i + 1}`),
        ]);
      }
    }
    const buildGrandTotalRow = (): EvalScalar[] | EvalResult => {
      const gt: EvalScalar[] = Array.from({ length: nRowKeyCols }, (_, i) => (i === 0 ? "Total" : ""));
      for (let vc = 0; vc < nValCols; vc++) {
        const res = aggregateEtaSlice(funcArg, allValsByCol[vc]!, allValsByCol[vc]!, ctx);
        if (res.status !== "OK") return res;
        gt.push(res.value ?? null);
      }
      return gt;
    };
    if (rowTotalDepth < 0) {
      const gt = buildGrandTotalRow();
      if (!Array.isArray(gt)) return gt;
      out.push(gt);
    }
    out.push(...builtRows);
    if (rowTotalDepth > 0) {
      const gt = buildGrandTotalRow();
      if (!Array.isArray(gt)) return gt;
      out.push(gt);
    }
    return { status: "OK", value: out[0]![0] ?? null, matrix: out };
  }

  // PIVOTBY 2D cross-tabulation (RT26-02 OOM cap + RT26-09 separate rowTotalDepth/colTotalDepth + sort orders + multi-col keys!)
  const rowKeysMap = new Map<string, EvalScalar[]>();
  const colKeysMap = new Map<string, EvalScalar[]>();
  const buckets = new Map<string, EvalScalar[]>();
  for (const r of filteredRows) {
    const rk = rowGm.matrix[r]!;
    const ck = colGm!.matrix[r]!;
    const rKey = makeGroupKeyTuple(rk);
    const cKey = makeGroupKeyTuple(ck);
    if (!rowKeysMap.has(rKey)) rowKeysMap.set(rKey, [...rk]);
    if (!colKeysMap.has(cKey)) colKeysMap.set(cKey, [...ck]);
    const bk = `${rKey}|${cKey}`;
    const arr = buckets.get(bk) ?? [];
    arr.push(valGm.matrix[r]![0] ?? null);
    buckets.set(bk, arr);
  }

  // RT26-02: Enforce hard output matrix size cap BEFORE allocating `out`!
  const estOutCells = (rowKeysMap.size + 2) * (colKeysMap.size + nRowKeyCols + 2);
  if (estOutCells > MAX_RANGE_CELLS) {
    return { status: "UNSUPPORTED", reason: `PIVOTBY output (${estOutCells} cells) exceeds safety cap.` };
  }

  const sortedRows = [...rowKeysMap.entries()].sort((a, b) => {
    const cmp = compareKeyTuples(a[1], b[1]);
    return rowSortOrder < 0 ? -cmp : cmp;
  });
  const sortedCols = [...colKeysMap.entries()].sort((a, b) => {
    const cmp = compareKeyTuples(a[1], b[1]);
    return colSortOrder < 0 ? -cmp : cmp;
  });

  const colLabels = sortedCols.map(([, ck]) => (ck.length === 1 ? ck[0] ?? "" : ck.map((x) => String(x ?? "")).join(" / ")));
  const out: EvalScalar[][] = [];
  const headerRow: EvalScalar[] = [
    ...(showHeader && fieldHeaders === 3 && nRows > 0
      ? rowGm.matrix[0]!
      : showHeader
        ? Array.from({ length: nRowKeyCols }, (_, i) => `Row Field ${i + 1}`)
        : Array.from({ length: nRowKeyCols }, () => "")),
    ...(colTotalDepth < 0 ? ["Total"] : []),
    ...colLabels,
    ...(colTotalDepth > 0 ? ["Total"] : []),
  ];
  out.push(headerRow);

  const buildPivotGrandTotalRow = (): EvalScalar[] | EvalResult => {
    const gtRow: EvalScalar[] = Array.from({ length: nRowKeyCols }, (_, i) => (i === 0 ? "Total" : ""));
    const allRes = aggregateEtaSlice(funcArg, allValsByCol[0]!, allValsByCol[0]!, ctx);
    if (allRes.status !== "OK") return allRes;
    if (colTotalDepth < 0) gtRow.push(allRes.value ?? null);
    for (const [cKey] of sortedCols) {
      const colAll: EvalScalar[] = [];
      for (const [rKey] of sortedRows) colAll.push(...(buckets.get(`${rKey}|${cKey}`) ?? []));
      const cRes = aggregateEtaSlice(funcArg, colAll, allValsByCol[0]!, ctx);
      if (cRes.status !== "OK") return cRes;
      gtRow.push(cRes.value ?? null);
    }
    if (colTotalDepth > 0) gtRow.push(allRes.value ?? null);
    return gtRow;
  };

  if (rowTotalDepth < 0) {
    const gt = buildPivotGrandTotalRow();
    if (!Array.isArray(gt)) return gt;
    out.push(gt);
  }

  for (const [rKey, rVals] of sortedRows) {
    const rowOut: EvalScalar[] = [...rVals];
    const rowAll: EvalScalar[] = [];
    const colCells: EvalScalar[] = [];
    for (const [cKey] of sortedCols) {
      const slice = buckets.get(`${rKey}|${cKey}`) ?? [];
      rowAll.push(...slice);
      if (slice.length === 0) {
        colCells.push(null);
      } else {
        const res = aggregateEtaSlice(funcArg, slice, allValsByCol[0]!, ctx);
        if (res.status !== "OK") return res;
        colCells.push(res.value ?? null);
      }
    }
    if (colTotalDepth !== 0) {
      const totRes = aggregateEtaSlice(funcArg, rowAll, allValsByCol[0]!, ctx);
      if (totRes.status !== "OK") return totRes;
      if (colTotalDepth < 0) rowOut.push(totRes.value ?? null);
      rowOut.push(...colCells);
      if (colTotalDepth > 0) rowOut.push(totRes.value ?? null);
    } else {
      rowOut.push(...colCells);
    }
    out.push(rowOut);
  }

  if (rowTotalDepth > 0) {
    const gt = buildPivotGrandTotalRow();
    if (!Array.isArray(gt)) return gt;
    out.push(gt);
  }
  return { status: "OK", value: out[0]![0] ?? null, matrix: out };
}

/** RT18-07 & RT77-16: Check whether an AST node evaluates to a cell/range reference (direct, defined name, `INDEX`, `IF`/`LEGACY.IF`, or `CHOOSE` branch)! */
function isAstReferenceExpr(node: ExprNode, ctx: EvalContext, depth = 0): boolean {
  if (depth > 8) return false;
  if (resolveAstToRefNode(node, ctx, depth)) return true;
  if (node.kind === "call") {
    if ((node.fn === "INDEX" || node.fn === "LEGACY.INDEX") && node.args.length >= 2) {
      if (!resolveAstToRefNode(node.args[0]!, ctx, depth + 1)) return false;
      const ev = evaluateAst(node, ctx);
      return ev.status === "OK";
    }
    if ((node.fn === "IF" || node.fn === "LEGACY.IF") && node.args.length >= 2) {
      const condRes = evaluateAst(node.args[0]!, ctx);
      if (condRes.status !== "OK") return false;
      const v = condRes.value;
      const truthy = typeof v === "boolean" ? v : typeof v === "number" ? v !== 0 : v === null ? false : null;
      if (truthy === null) return false;
      const branch = truthy ? node.args[1]! : node.args[2];
      return branch ? isAstReferenceExpr(branch, ctx, depth + 1) : false;
    }
    if ((node.fn === "CHOOSE" || node.fn === "LEGACY.CHOOSE") && node.args.length >= 2) {
      const idxRes = evaluateAst(node.args[0]!, ctx);
      if (idxRes.status !== "OK") return false;
      if (node.fn === "LEGACY.CHOOSE" && typeof idxRes.value === "boolean") return false;
      const n = Math.trunc(toArithNum(idxRes.value));
      if (!Number.isFinite(n) || n < 1 || n >= node.args.length) return false;
      return isAstReferenceExpr(node.args[n]!, ctx, depth + 1);
    }
  }
  return false;
}

/** RT18-08: Exact Excel half-away-from-zero decimal rounding for `FIXED` / `DOLLAR` with full negative decimals & scaled EPSILON! */
function roundHalfAwayExcel(x: number, decimals: number): number {
  if (!Number.isFinite(x) || x === 0) return 0;
  const sign = x < 0 ? -1 : 1;
  const absX = Math.abs(x);
  if (decimals >= 0) {
    const f = Math.pow(10, Math.min(decimals, 15));
    const scaled = absX * f;
    if (!Number.isFinite(scaled) || scaled >= 1e16) return x;
    return sign * (Math.floor(scaled + 0.5 + 4 * Number.EPSILON * Math.max(1, scaled)) / f);
  }
  const negD = -decimals;
  if (negD > 308) return 0;
  const f = Math.pow(10, negD);
  if (!Number.isFinite(f) || absX < 0.5 * f) return 0;
  const q = absX / f;
  return sign * Math.floor(q + 0.5 + 4 * Number.EPSILON * Math.max(1, q)) * f;
}

/** RT18-08: Format non-negative number to exact `[intDigits, fracDigits]` string WITHOUT scientific notation (`1e+22`)! */
function formatDecimalFixedNoSci(absX: number, fracDigits: number): [string, string] {
  if (absX < 1e20) {
    const s = absX.toFixed(Math.min(fracDigits, 100));
    const [ip, fp = ""] = s.split(".");
    const paddedFrac = fracDigits > 0 ? fp.padEnd(fracDigits, "0").slice(0, fracDigits) : "";
    return [ip!, paddedFrac];
  }
  // Expand `1.23456e+22` to full integer digits + zero-filled fractional part!
  const expStr = absX.toExponential(15);
  const m = /^(\d)(?:\.(\d+))?e([+-]\d+)$/i.exec(expStr);
  if (!m) return [String(absX), "0".repeat(fracDigits)];
  const digits = (m[1]! + (m[2] ?? "")).replace(/0+$/, "") || "0";
  const exp = Number(m[3]!);
  const intLen = exp + 1;
  const intPart = intLen >= digits.length ? digits + "0".repeat(intLen - digits.length) : digits.slice(0, intLen);
  return [intPart, "0".repeat(fracDigits)];
}

/** v2.8.0: Exact Excel `ROMAN(n, form)` supporting forms `0` (classic) through `4` (most concise)! */
function formatExcelRoman(num: number, form: number): string {
  const tables: Array<Array<[number, string]>> = [
    // form 0: classic
    [
      [1000, "M"], [900, "CM"], [500, "D"], [400, "CD"],
      [100, "C"], [90, "XC"], [50, "L"], [40, "XL"],
      [10, "X"], [9, "IX"], [5, "V"], [4, "IV"], [1, "I"],
    ],
    // form 1: more concise (adds LM, LD, VL, VC, etc.)
    [
      [1000, "M"], [950, "LM"], [900, "CM"], [500, "D"], [450, "LD"], [400, "CD"],
      [100, "C"], [95, "VC"], [90, "XC"], [50, "L"], [45, "VL"], [40, "XL"],
      [10, "X"], [9, "IX"], [5, "V"], [4, "IV"], [1, "I"],
    ],
    // form 2: even more concise (adds XM, XD, IL, IC)
    [
      [1000, "M"], [990, "XM"], [950, "LM"], [900, "CM"], [500, "D"], [490, "XD"], [450, "LD"], [400, "CD"],
      [100, "C"], [99, "IC"], [95, "VC"], [90, "XC"], [50, "L"], [49, "IL"], [45, "VL"], [40, "XL"],
      [10, "X"], [9, "IX"], [5, "V"], [4, "IV"], [1, "I"],
    ],
    // form 3: adds VM, VD
    [
      [1000, "M"], [995, "VM"], [990, "XM"], [950, "LM"], [900, "CM"],
      [500, "D"], [495, "VD"], [490, "XD"], [450, "LD"], [400, "CD"],
      [100, "C"], [99, "IC"], [95, "VC"], [90, "XC"], [50, "L"], [49, "IL"], [45, "VL"], [40, "XL"],
      [10, "X"], [9, "IX"], [5, "V"], [4, "IV"], [1, "I"],
    ],
    // form 4: simplified (adds IM, ID)
    [
      [1000, "M"], [999, "IM"], [995, "VM"], [990, "XM"], [950, "LM"], [900, "CM"],
      [500, "D"], [499, "ID"], [495, "VD"], [490, "XD"], [450, "LD"], [400, "CD"],
      [100, "C"], [99, "IC"], [95, "VC"], [90, "XC"], [50, "L"], [49, "IL"], [45, "VL"], [40, "XL"],
      [10, "X"], [9, "IX"], [5, "V"], [4, "IV"], [1, "I"],
    ],
  ];
  const tbl = tables[form] ?? tables[0]!;
  let rem = num;
  let out = "";
  for (const [val, sym] of tbl) {
    while (rem >= val) {
      out += sym;
      rem -= val;
    }
  }
  return out;
}

/** RT17-17: Exact Windows-1252 (CP1252) code points for Excel `CHAR(128..159)` / `CODE`! */
const CP1252_128_159 = [
  "\u20AC", "\u0081", "\u201A", "\u0192", "\u201E", "\u2026", "\u2020", "\u2021",
  "\u02C6", "\u2030", "\u0160", "\u2039", "\u0152", "\u008D", "\u017D", "\u008F",
  "\u0090", "\u2018", "\u2019", "\u201C", "\u201D", "\u2022", "\u2013", "\u2014",
  "\u02DC", "\u2122", "\u0161", "\u203A", "\u0153", "\u009D", "\u017E", "\u0178",
];

/**
 * v2.7.0 + RT17-02: Log-space safeguarded Newton-Bisection inverse of incomplete gamma `P(a, x) = p` / `Q(a, x) = p`!
 * Solves `ln(P or Q) = ln(p)` over `ln(x)` so extreme tails (`1e-100`, `1 - 1e-15`) & tiny shapes (`a = 1e-6`) converge to `< 1e-12`!
 */
function gammaInvTail(p: number, a: number, rightTail: boolean): number {
  // Always work in the smaller tail (<= 0.5) so CDF never saturates at 1.0!
  if (!rightTail && p > 0.5) return gammaInvTail(1 - p, a, true);
  if (rightTail && p > 0.5) return gammaInvTail(1 - p, a, false);
  // Exact closed form for exponential / chi-square(df=2) (a === 1)!
  if (a === 1) return rightTail ? -Math.log(p) : -Math.log1p(-p);

  const lnP = Math.log(p);
  const gln = gammaLnLanczos(a);

  // Accurate initial estimate in log(x)
  let logGuess: number;
  if (a >= 1) {
    const z = rightTail ? -normalInvCdf(p) : normalInvCdf(p);
    const t = 1 - 1 / (9 * a) + z / Math.sqrt(9 * a);
    if (t > 0.05) {
      logGuess = Math.log(a) + 3 * Math.log(t);
    } else if (!rightTail) {
      logGuess = (lnP + Math.log(a) + gln) / a;
    } else {
      logGuess = Math.log(Math.max(a, -lnP + a * Math.log(Math.max(1, -lnP))));
    }
  } else if (!rightTail) {
    // Small shape left tail: P(a, x) ≈ x^a / (a * Gamma(a))
    logGuess = (lnP + Math.log(a) + gln) / a;
    if (logGuess < -745) return 0; // true root underflows Float64 cleanly to 0!
  } else {
    logGuess = Math.log(Math.max(1e-6, -lnP));
  }

  // Exact log-probability evaluator avoiding underflow/saturation
  const evalLogTail = (u: number): number => {
    if (u < -745) return rightTail ? 0 : -Infinity;
    const x = Math.exp(u);
    if (!Number.isFinite(x)) return rightTail ? -Infinity : 0;
    const val = rightTail ? gammaQ(a, x) : gammaP(a, x);
    if (val > 0) return Math.log(val);
    // Asymptotic fallback when Float64 tail underflows (< 5e-324):
    return rightTail ? (a - 1) * u - x - gln : a * u - Math.log(a) - gln;
  };

  // RT91-02: For huge shapes (a >= 1e10), Wilson-Hilferty closed form is accurate to >10 digits and avoids exp(40) clamp
  if (a >= 1e10) {
    const z = rightTail ? -normalInvCdf(p) : normalInvCdf(p);
    const wh = 1 - 1 / (9 * a) + z / Math.sqrt(9 * a);
    if (wh > 0) {
      const xWh = a * wh * wh * wh;
      if (Number.isFinite(xWh)) return xWh;
    }
  }

  let lo = Math.max(-745, logGuess - 2);
  let hi = Math.min(709, logGuess + 2);
  if (!rightTail) {
    while (evalLogTail(lo) > lnP && lo > -745) lo = Math.max(-745, lo - 4);
    while (evalLogTail(hi) < lnP && hi < 709) hi = Math.min(709, hi + 4);
    if (lo <= -745 && evalLogTail(-745) > lnP) return 0;
  } else {
    while (evalLogTail(lo) < lnP && lo > -745) lo = Math.max(-745, lo - 4);
    while (evalLogTail(hi) > lnP && hi < 709) hi = Math.min(709, hi + 4);
  }

  let u = logGuess > lo && logGuess < hi ? logGuess : 0.5 * (lo + hi);
  for (let iter = 0; iter < 100; iter++) {
    const f = evalLogTail(u) - lnP;
    if (Math.abs(f) <= 1e-13 * Math.max(1, Math.abs(lnP))) break;
    if (rightTail ? f > 0 : f < 0) lo = u;
    else hi = u;
    // Derivative of ln(P or Q) wrt u = ln(x) is ±(x * pdf(x)) / prob(x) = ±exp(a*u - x - gln - logTail)!
    const x = Math.exp(u);
    const logTailVal = f + lnP;
    const logAbsDeriv = a * u - x - gln - logTailVal;
    let next = 0.5 * (lo + hi);
    if (Number.isFinite(logAbsDeriv) && logAbsDeriv > -50 && logAbsDeriv < 50) {
      const deriv = (rightTail ? -1 : 1) * Math.exp(logAbsDeriv);
      const newton = u - f / deriv;
      if (newton > lo && newton < hi) next = newton;
    }
    if (Math.abs(next - u) <= 1e-13 * Math.max(1, Math.abs(u))) {
      u = next;
      break;
    }
    u = next;
  }
  return u < -745 ? 0 : Math.exp(u);
}

/**
 * v2.7.0 + RT17-03: Log-space safeguarded Newton-Bisection inverse of regularized incomplete beta `I_x(a, b) = p`!
 * Uses symmetry `p > 0.5 -> 1 - betaInv(1 - p, b, a)` and solves in `u = ln(x)` so extreme `p = 1e-15` & tiny `a = 1e-3` are exact!
 */
function betaInv(p: number, a: number, b: number): number {
  if (p > 0.5) return 1 - betaInv(1 - p, b, a);
  // RT90-04: Exact symmetry closed form for a === b at median p === 0.5!
  if (p === 0.5 && a === b) return 0.5;
  // Exact closed forms for b === 1 (`I_x(a, 1) = x^a`) and a === 1 (`I_x(1, b) = 1 - (1-x)^b`)!
  if (b === 1) return Math.exp(Math.log(p) / a);
  if (a === 1) return -Math.expm1(Math.log1p(-p) / b);
  if (a === 0.5 && b === 0.5) {
    const s = Math.sin((Math.PI * p) / 2);
    return s * s;
  }

  const lnP = Math.log(p);
  const logB = gammaLnLanczos(a) + gammaLnLanczos(b) - gammaLnLanczos(a + b);
  // Initial estimate in u = ln(x)
  let logGuess: number;
  let tightDelta = 2;
  if (a >= 1 && b >= 1) {
    const mu = a / (a + b);
    const sig = Math.sqrt((a * b) / ((a + b) * (a + b) * (a + b + 1)));
    const z = normalInvCdf(p);
    const lin = mu + z * sig;
    logGuess = lin > 0 && lin < 1 ? Math.log(lin) : (lnP + Math.log(a) + logB) / a;
    if (a >= 200 && b >= 200) {
      // RT90-04: Tighten bracket around exact mu/sig scale so huge (a, b = 5e9) stay inside non-underflowing support!
      tightDelta = Math.min(2, Math.max(1e-7, (12 * sig) / Math.max(mu, 1e-12)));
    }
  } else {
    logGuess = (lnP + Math.log(a) + logB) / a;
  }
  if (!Number.isFinite(logGuess) || logGuess >= 0) logGuess = Math.log(a / (a + b));
  if (logGuess < -745) return 0;

  const evalLogI = (u: number): number => {
    if (u < -745) return -Infinity;
    const x = Math.exp(u);
    if (x >= 1) return 0;
    const v = betaInc(a, b, x);
    if (v > 0) return Math.log(v);
    // RT90-04: Never use small-x fallback `a*u - log(a) - logB` when `x * b >= 0.1` (omits `(1-x)^b`, causing false roots near x=0.25 for huge a,b)!
    if (x * b < 0.1) return a * u - Math.log(a) - logB;
    const lp = logBetaPdf(a, b, x);
    const slope = (a - 1) / x - (b - 1) / (1 - x);
    return slope > 0 ? lp - Math.log(slope) : lp;
  };

  let lo = Math.max(-745, logGuess - tightDelta);
  let hi = Math.min(-1e-15, logGuess + tightDelta);
  let stepLo = tightDelta;
  while (evalLogI(lo) > lnP && lo > -745) {
    lo = Math.max(-745, lo - stepLo);
    stepLo = Math.min(4, stepLo * 2);
  }
  let stepHi = tightDelta;
  while (evalLogI(hi) < lnP && hi < -1e-15) {
    const cand = hi + stepHi;
    hi = cand >= -1e-15 ? Math.min(-1e-15, hi * 0.5) : cand;
    stepHi = Math.min(4, stepHi * 2);
  }
  if (lo <= -745 && evalLogI(-745) > lnP) return 0;

  let u = logGuess > lo && logGuess < hi ? logGuess : 0.5 * (lo + hi);
  for (let iter = 0; iter < 100; iter++) {
    const f = evalLogI(u) - lnP;
    if (Math.abs(f) <= 1e-13 * Math.max(1, Math.abs(lnP))) break;
    if (f < 0) lo = u;
    else hi = u;
    const x = Math.exp(u);
    const logVal = f + lnP;
    // d/du ln(I_x) = x * BetaPDF(x) / I_x = exp(u + logBetaPdf(a,b,x) - logVal)
    const logDeriv = u + logBetaPdf(a, b, x) - logVal;
    let next = 0.5 * (lo + hi);
    if (Number.isFinite(logDeriv) && logDeriv > -50 && logDeriv < 50) {
      const newton = u - f / Math.exp(logDeriv);
      if (newton > lo && newton < hi) next = newton;
    }
    if (Math.abs(next - u) <= 1e-13 * Math.max(1, Math.abs(u))) {
      u = next;
      break;
    }
    u = next;
  }
  return u < -745 ? 0 : Math.exp(u);
}

/**
 * v2.6.0 + RT16-02: Exact Regularized Incomplete Beta `I_x(a, b)` via 20-pt Gauss-Legendre quadrature
 * for large `(a >= 200 && b >= 200)` (O(1) exact to <1e-11 up to `a = b = 1e10`!) and modified Lentz CF otherwise!
 */
function log1pMinus(u: number): number {
  if (Math.abs(u) < 1e-3) {
    return -u * u * (0.5 - u * (1 / 3 - u * (0.25 - u * (0.2 - u / 6))));
  }
  return Math.log1p(u) - u;
}

function stirlingCorrection(z: number): number {
  const iz = 1 / z;
  const iz2 = iz * iz;
  return iz * (1 / 12 - iz2 * (1 / 360 - iz2 / 1260));
}

/** Cancellation-free `ln(BetaPDF(u; a, b))` even when `a, b = 1e100`! */
function logBetaPdf(a: number, b: number, u: number): number {
  if (a >= 200 && b >= 200) {
    const a1 = a - 1;
    const b1 = b - 1;
    const s1 = a1 + b1;
    const x0 = a1 / s1;
    const du = (u - x0) / x0;
    const dv = -(u - x0) / (1 - x0);
    // Exact cancellation-free log(BetaPDF(x0; a, b)) via Stirling decomposition
    const ab = a + b;
    const lnC =
      -0.5 * Math.log(2 * Math.PI) +
      1.5 * Math.log(ab) -
      0.5 * Math.log(a) -
      0.5 * Math.log(b) +
      (1 / a + a1 * log1pMinus(-1 / a)) +
      (1 / b + b1 * log1pMinus(-1 / b)) -
      (4 / ab + s1 * log1pMinus(-2 / ab)) +
      stirlingCorrection(ab) -
      stirlingCorrection(a) -
      stirlingCorrection(b);
    return lnC + a1 * log1pMinus(du) + b1 * log1pMinus(dv);
  }
  const logB = gammaLnLanczos(a) + gammaLnLanczos(b) - gammaLnLanczos(a + b);
  return (a - 1) * Math.log(u) + (b - 1) * Math.log1p(-u) - logB;
}

function betaIncApproxLarge(a: number, b: number, x: number): number {
  const a1 = a - 1;
  const b1 = b - 1;
  const s1 = a1 + b1;
  const x0 = a1 / s1;
  const ab = a + b;
  const sig = Math.sqrt((a * b) / (ab * ab * (ab + 1)));
  // Exact cancellation-free log peak density at mode x0
  const lnC =
    -0.5 * Math.log(2 * Math.PI) +
    1.5 * Math.log(ab) -
    0.5 * Math.log(a) -
    0.5 * Math.log(b) +
    (1 / a + a1 * log1pMinus(-1 / a)) +
    (1 / b + b1 * log1pMinus(-1 / b)) -
    (4 / ab + s1 * log1pMinus(-2 / ab)) +
    stirlingCorrection(ab) -
    stirlingCorrection(a) -
    stirlingCorrection(b);

  const integrate = (lo: number, hi: number): number => {
    if (hi <= lo) return 0;
    const mid = 0.5 * (lo + hi);
    const half = 0.5 * (hi - lo);
    const evalF = (t: number): number => {
      if (t <= 0 || t >= 1) return 0;
      const du = (t - x0) / x0;
      const dv = -(t - x0) / (1 - x0);
      const ex = a1 * log1pMinus(du) + b1 * log1pMinus(dv);
      return ex < -745 ? 0 : Math.exp(ex);
    };
    let sum = 0;
    for (let i = 0; i < 10; i++) {
      const dx = half * GL20_HALF_X[i]!;
      sum += GL20_HALF_W[i]! * (evalF(mid - dx) + evalF(mid + dx));
    }
    return Math.min(1, Math.max(0, half * sum * Math.exp(lnC)));
  };

  if (x <= x0) {
    const lo = Math.max(0, Math.min(x0 - 10 * sig, x - 6 * sig));
    return integrate(lo, x);
  }
  const hi = Math.min(1, Math.max(x0 + 10 * sig, x + 6 * sig));
  return Math.min(1, Math.max(0, 1 - integrate(x, hi)));
}

function betaCf(a: number, b: number, x: number): number {
  const FPMIN = 1e-300;
  const qab = a + b;
  const qap = a + 1;
  const qam = a - 1;
  let c = 1;
  let d = 1 - (qab * x) / qap;
  if (Math.abs(d) < FPMIN) d = FPMIN;
  d = 1 / d;
  let h = d;
  for (let m = 1; m <= 2000; m++) {
    const m2 = 2 * m;
    // Even step
    let aa = (m * (b - m) * x) / ((qam + m2) * (a + m2));
    d = 1 + aa * d;
    if (Math.abs(d) < FPMIN) d = FPMIN;
    c = 1 + aa / c;
    if (Math.abs(c) < FPMIN) c = FPMIN;
    d = 1 / d;
    h *= d * c;
    // Odd step
    aa = (-(a + m) * (qab + m) * x) / ((a + m2) * (qap + m2));
    d = 1 + aa * d;
    if (Math.abs(d) < FPMIN) d = FPMIN;
    c = 1 + aa / c;
    if (Math.abs(c) < FPMIN) c = FPMIN;
    d = 1 / d;
    const del = d * c;
    h *= del;
    if (Math.abs(del - 1) <= 1e-14) break;
  }
  return h;
}

function betaInc(a: number, b: number, x: number): number {
  if (x <= 0) return 0;
  if (x >= 1) return 1;
  if (a >= 200 && b >= 200) return betaIncApproxLarge(a, b, x);
  const logBt =
    gammaLnLanczos(a + b) - gammaLnLanczos(a) - gammaLnLanczos(b) + a * Math.log(x) + b * Math.log1p(-x);
  const bt = logBt < -745 ? 0 : Math.exp(logBt);
  if (x < (a + 1) / (a + b + 2)) {
    return Math.min(1, Math.max(0, (bt * betaCf(a, b, x)) / a));
  }
  return Math.min(1, Math.max(0, 1 - (bt * betaCf(b, a, 1 - x)) / b));
}

function studentTPdf(x: number, df: number): number {
  if (df >= 1e7) {
    // Exact normal + 1/df asymptotic correction (zero cancellation for huge df!)
    const x2 = x * x;
    const normPdf = Math.exp(-0.5 * x2) / Math.sqrt(2 * Math.PI);
    return normPdf * (1 + (x2 * x2 - 2 * x2 - 1) / (4 * df));
  }
  const logP =
    gammaLnLanczos((df + 1) / 2) -
    gammaLnLanczos(df / 2) -
    0.5 * Math.log(df * Math.PI) -
    ((df + 1) / 2) * Math.log1p((x * x) / df);
  return logP < -745 ? 0 : Math.exp(logP);
}

/**
 * RT16-03: Cancellation-free right-tail Student's t probability `P(T_df >= x)` for `x >= 0`!
 * Uses `u = x^2 / (df + x^2)` + `0.5 * (1 - I_u(0.5, df/2))` when `x^2 < df`, and exact normal + 1/df expansion for `df >= 1e7`!
 */
function studentTRt(xAbs: number, df: number): number {
  if (xAbs === 0) return 0.5;
  if (df >= 1e7) {
    // Exact normal + 1/df correction: P(T_df >= x) ≈ Phi(-x) + x*(x^2+1)*phi(x)/(4*df)
    const x2 = xAbs * xAbs;
    const phi = Math.exp(-0.5 * x2) / Math.sqrt(2 * Math.PI);
    return Math.min(0.5, Math.max(0, normalCdf(-xAbs) + (xAbs * (x2 + 1) * phi) / (4 * df)));
  }
  const x2 = xAbs * xAbs;
  if (x2 < df) {
    const u = x2 / (df + x2);
    if (u < 1e-12) {
      // Exact small-x Taylor integral: 0.5 - pdf(0) * x * (1 - (df+1)*x^2/(6*df))
      const p0 = studentTPdf(0, df);
      return Math.min(0.5, Math.max(0, 0.5 - p0 * xAbs * (1 - ((df + 1) * x2) / (6 * df))));
    }
    return Math.min(0.5, Math.max(0, 0.5 * (1 - betaInc(0.5, df / 2, u))));
  }
  const z = df / (df + x2);
  return Math.min(0.5, Math.max(0, 0.5 * betaInc(df / 2, 0.5, z)));
}

/** Safeguarded Newton-Bisection solver for `P(T_df >= t) = q` (`0 < q < 0.5`), exact to `< 1e-13` (RT16-03)! */
function studentTInvRt(q: number, df: number): number {
  if (q === 0.5) return 0;
  if (df === 1) return 1 / Math.tan(Math.PI * q); // exact Cauchy inverse!
  if (df === 2) {
    const a = 1 - 2 * q;
    return a / Math.sqrt(2 * q * (1 - q));
  }
  // Normal Cornish-Fisher expansion (exact to <1e-14 for df >= 1e7, including CONFIDENCE.T(0.05, 1, 1e100)!)
  const z = -normalInvCdf(q);
  const z2 = z * z;
  const cfGuess = z + (z * (z2 + 1)) / (4 * df) + (z * (5 * z2 * z2 + 16 * z2 + 3)) / (96 * df * df);
  if (df >= 1e7) return cfGuess;

  // Small deviation from 0.5: linear inversion via pdf(0) avoids 0.5 - q rounding loss!
  const delta = 0.5 - q;
  let guess = delta < 1e-6 ? delta / studentTPdf(0, df) : cfGuess;
  if (!Number.isFinite(guess) || guess <= 0) guess = Math.max(1e-15, delta / studentTPdf(0, df));

  let lo = 0;
  let hi = Math.max(guess * 2, 1e-12);
  while (studentTRt(hi, df) > q && hi < 1e15) hi *= 2;
  let t = guess > lo && guess < hi ? guess : 0.5 * (lo + hi);

  for (let iter = 0; iter < 80; iter++) {
    const f = studentTRt(t, df) - q;
    if (Math.abs(f) <= 1e-15 * Math.max(delta, q, 1e-300)) break;
    if (f > 0) lo = t;
    else hi = t;
    const pdf = studentTPdf(t, df);
    const newton = pdf > 1e-300 ? t + f / pdf : NaN;
    const next = newton > lo && newton < hi ? newton : 0.5 * (lo + hi);
    if (Math.abs(next - t) <= 1e-13 * Math.max(Math.abs(t), 1e-300)) {
      t = next;
      break;
    }
    t = next;
  }
  return t;
}

/** Lanczos 9-term `ln(Gamma(x))` accurate to ~1e-13 for all x > 0 (exact 0 at x=1,2 per RT15-10; small-x recursion per RT16-12)! */
function gammaLnLanczos(x: number): number {
  if (x === 1 || x === 2) return 0;
  // RT16-12: For 0 < x < 0.5, use Gamma(x) = Gamma(x + 1) / x so x < 1e-16 never rounds x - 1 to -1!
  if (x < 0.5) return gammaLnLanczos(x + 1) - Math.log(x);
  const coeffs = [
    0.99999999999980993, 676.5203681218851, -1259.1392167224028, 771.32342877765313, -176.61502916214059,
    12.507343278686905, -0.13857109526572012, 9.9843695780195716e-6, 1.5056327351493116e-7,
  ];
  const z = x - 1;
  let sum = coeffs[0]!;
  for (let i = 1; i < coeffs.length; i++) sum += coeffs[i]! / (z + i);
  const t = z + 7.5;
  return 0.5 * Math.log(2 * Math.PI) + (z + 0.5) * Math.log(t) - t + Math.log(sum);
}

/**
 * RT15-03: 20-point Gauss-Legendre quadrature (Press et al. *Numerical Recipes* §6.2.1) for large `a >= 100`.
 * Evaluates both `P(a, x)` and `Q(a, x)` in O(1) (20 terms) with < 1e-13 accuracy up to `a = 1e10`!
 */
const GL20_HALF_X = [
  0.07652652113349733, 0.22778585114164508, 0.37370608871541956, 0.5108670019508271, 0.636053680726515,
  0.7463319064601508, 0.8391169718222188, 0.9122344282513259, 0.9639719272779138, 0.9931285991850949,
];
const GL20_HALF_W = [
  0.15275338713072585, 0.14917298647260375, 0.14209610931838205, 0.13168863844917663, 0.11819453196151842,
  0.10193011981724044, 0.08327674157670475, 0.06267204833410906, 0.04060142980038694, 0.017614007139152118,
];

function gammaApproxLargeA(a: number, x: number, wantP: boolean): number {
  // RT91-01: For ultra-large a >= 1e10, Wilson-Hilferty cube-root normal transform avoids float64 hi<=lo collapse (e.g. a=1e100)
  if (a >= 1e10) {
    const u = (x - a) / a;
    const cbrtM1 =
      Math.abs(u) < 1e-3
        ? u / 3 - (u * u) / 9 + (5 * u * u * u) / 81 - (10 * u * u * u * u) / 243
        : Math.cbrt(x / a) - 1;
    const z = 3 * Math.sqrt(a) * cbrtM1 + 1 / (3 * Math.sqrt(a));
    return wantP ? normalCdf(z) : normalCdf(-z);
  }
  const a1 = a - 1;
  const lna1 = Math.log(a1);
  const sqrta1 = Math.sqrt(a1);
  const gln = gammaLnLanczos(a);
  // Integrate strictly over the smaller tail `[x, xu]` (when x > a1) or `[xu, x]` (when x <= a1)
  const hi = x > a1 ? Math.max(a1 + 11.5 * sqrta1, x + 6 * sqrta1) : x;
  const lo = x > a1 ? x : Math.max(0, Math.min(a1 - 7.5 * sqrta1, x - 5 * sqrta1));
  if (hi <= lo) return x > a1 ? (wantP ? 1 : 0) : wantP ? 0 : 1;
  const mid = 0.5 * (lo + hi);
  const half = 0.5 * (hi - lo);

  const evalIntegrand = (t: number): number => {
    if (t <= 0) return 0;
    const u = (t - a1) / a1;
    // Cancellation-free a1 * (log(1 + u) - u) even when a1 = 1e10 and |u| = 1e-5!
    const exponent =
      Math.abs(u) < 1e-3
        ? -a1 * u * u * (0.5 - u * (1 / 3 - u * (0.25 - u * (0.2 - u / 6))))
        : a1 * (Math.log1p(u) - u);
    return exponent < -745 ? 0 : Math.exp(exponent);
  };

  let sum = 0;
  for (let i = 0; i < 10; i++) {
    const dx = half * GL20_HALF_X[i]!;
    sum += GL20_HALF_W[i]! * (evalIntegrand(mid - dx) + evalIntegrand(mid + dx));
  }
  const scale = half * Math.exp(a1 * (lna1 - 1) - gln);
  const tailVal = Math.min(1, Math.max(0, sum * scale));
  if (x > a1) {
    // tailVal is Q(a, x)
    return wantP ? Math.min(1, Math.max(0, 1 - tailVal)) : tailVal;
  }
  // tailVal is P(a, x)
  return wantP ? tailVal : Math.min(1, Math.max(0, 1 - tailVal));
}

/** Regularized lower incomplete gamma `P(a, x)` via Gauss-Legendre (a >= 100), series (x < a + 1), or Lentz CF (x >= a + 1). */
function gammaP(a: number, x: number): number {
  if (x <= 0) return 0;
  if (a >= 100) return gammaApproxLargeA(a, x, true);
  if (x < a + 1) {
    const gln = gammaLnLanczos(a);
    let ap = a;
    let term = 1 / a;
    let sum = term;
    for (let n = 1; n <= 1000; n++) {
      ap += 1;
      term *= x / ap;
      sum += term;
      if (Math.abs(term) <= Math.abs(sum) * 1e-14) break;
    }
    return Math.min(1, Math.max(0, sum * Math.exp(-x + a * Math.log(x) - gln)));
  }
  return Math.min(1, Math.max(0, 1 - gammaQ(a, x)));
}

/** Regularized upper incomplete gamma `Q(a, x)` via Gauss-Legendre (a >= 100), Lentz CF (x >= a + 1), or `1 - P(a, x)`. */
function gammaQ(a: number, x: number): number {
  if (x <= 0) return 1;
  if (a >= 100) return gammaApproxLargeA(a, x, false);
  if (x < a + 1) return Math.min(1, Math.max(0, 1 - gammaP(a, x)));
  const gln = gammaLnLanczos(a);
  const FPMIN = 1e-300;
  let b = x + 1 - a;
  let c = 1 / FPMIN;
  let d = 1 / b;
  let h = d;
  for (let i = 1; i <= 1000; i++) {
    const an = -i * (i - a);
    b += 2;
    d = an * d + b;
    if (Math.abs(d) < FPMIN) d = FPMIN;
    c = b + an / c;
    if (Math.abs(c) < FPMIN) c = FPMIN;
    d = 1 / d;
    const del = d * c;
    h *= del;
    if (Math.abs(del - 1) <= 1e-14) break;
  }
  return Math.min(1, Math.max(0, Math.exp(-x + a * Math.log(x) - gln) * h));
}

function computeIsoWeekNum(serial: number): number | null {
  const ymd = excelSerialToYmd(serial);
  if (!ymd) return null;
  // RT15-14: Excel serials 0 and 1 (1900-01-00 / 1900-01-01) belong to ISO week 52 of 1899!
  if (serial <= 1) return 52;
  // ISO weekday: Mon=1..Sun=7
  const dow = (((serial - 2) % 7) + 7) % 7 + 1;
  const thuSerial = serial + (4 - dow);
  if (thuSerial < 1) return 52;
  const thuYmd = excelSerialToYmd(thuSerial);
  if (!thuYmd) return null;
  const jan1 = ymdToExcelSerial(thuYmd.y, 1, 1);
  if (jan1 === null) return null;
  return Math.floor((thuSerial - jan1) / 7) + 1;
}

/** RT15-13: Distinct `#NUM!` (invalid numeric weekend code) vs `#VALUE!` (invalid string/boolean)! */
function parseExcelWeekendMask(v: EvalScalar | undefined): boolean[] | "#NUM!" | "#VALUE!" {
  if (typeof v === "string") {
    if (!/^[01]{7}$/.test(v)) return "#VALUE!";
    const mask = Array.from(v, (ch) => ch === "1");
    return mask.every(Boolean) ? "#VALUE!" : mask;
  }
  if (typeof v === "boolean") return "#VALUE!";
  const n = toArithNum(v);
  if (Number.isNaN(n)) return "#VALUE!";
  if (!Number.isFinite(n)) return "#NUM!";
  const code = Math.trunc(n);
  // Mon=0, Tue=1, Wed=2, Thu=3, Fri=4, Sat=5, Sun=6
  const pairs: Record<number, [number, number]> = {
    1: [5, 6],
    2: [6, 0],
    3: [0, 1],
    4: [1, 2],
    5: [2, 3],
    6: [3, 4],
    7: [4, 5],
  };
  if (pairs[code]) {
    const mask = [false, false, false, false, false, false, false];
    mask[pairs[code]![0]] = true;
    mask[pairs[code]![1]] = true;
    return mask;
  }
  // 11=Sun(6), 12=Mon(0), 13=Tue(1), 14=Wed(2), 15=Thu(3), 16=Fri(4), 17=Sat(5)
  if (code >= 11 && code <= 17) {
    const mask = [false, false, false, false, false, false, false];
    mask[(code - 11 + 6) % 7] = true;
    return mask;
  }
  return "#NUM!";
}

function toExcelBoolFlag(v: EvalScalar | undefined): boolean | null {
  if (typeof v === "boolean") return v;
  if (typeof v === "number") return v !== 0;
  if (v === null || v === undefined) return false;
  const up = String(v).trim().toUpperCase();
  if (up === "TRUE" || up === "1") return true;
  if (up === "FALSE" || up === "0") return false;
  return null;
}

function collectPairedArrayShape(
  arg: ExprNode,
  ctx: EvalContext,
):
  | { status: "OK"; values: EvalScalar[]; rows: number; cols: number; isScalar: boolean }
  | { status: "ERROR"; errorCode?: string; reason?: string }
  | { status: "UNSUPPORTED"; errorCode?: string; reason?: string } {
  if (arg.kind === "range") {
    const r = collectRangeCells(arg, ctx);
    if (r.status !== "OK") return { status: r.status, errorCode: r.errorCode, reason: r.reason };
    const rows = Math.abs(arg.end.row - arg.start.row) + 1;
    const cols = Math.abs(arg.end.col - arg.start.col) + 1;
    return { status: "OK", values: r.values, rows, cols, isScalar: false };
  }
  const r = evaluateAst(arg, ctx);
  if (r.status !== "OK") return { status: r.status, errorCode: r.errorCode, reason: r.reason };
  if (r.matrix) {
    const rows = r.matrix.length;
    const cols = r.matrix[0]?.length ?? 0;
    const values: EvalScalar[] = [];
    for (let rr = 0; rr < rows; rr++) {
      const row = r.matrix[rr]!;
      for (let cc = 0; cc < row.length; cc++) {
        const ec = r.matrixErrors?.[`${rr},${cc}`];
        if (ec) return { status: "ERROR", errorCode: ec };
        values.push(row[cc] ?? null);
      }
    }
    return { status: "OK", values, rows, cols, isScalar: false };
  }
  return { status: "OK", values: [r.value ?? null], rows: 1, cols: 1, isScalar: true };
}

function normalPdf(z: number): number {
  return Math.exp(-0.5 * z * z) / Math.sqrt(2 * Math.PI);
}

/**
 * Cody's rational Chebyshev approximation of `erfc(x)` accurate to ~1.5e-15 across all x ∈ (-∞, +∞)!
 * Guarantees full tail precision for `NORM.S.DIST` / `NORM.DIST` / `LOGNORM.DIST`.
 */
function erfcCody(x: number): number {
  const z = Math.abs(x);
  if (z === 0) return 1;
  if (z > 27) return x < 0 ? 2 : 0;
  let result: number;
  if (z <= 0.46875) {
    const y = z * z;
    // Standard Cody 5/4 rational form: erf(z) = z * (a4*y^4 + ... + a0) / (y^4 + b3*y^3 + ... + b0)
    const num =
      ((((1.8577770618460315e-1 * y + 3.1611237438705656e0) * y + 1.1386415415105016e2) * y + 3.7748523768530202e2) * y +
        3.2093775891384695e3);
    const den =
      ((((1.0 * y + 2.3601290952344121e1) * y + 2.4402463793444417e2) * y + 1.2826165260773723e3) * y +
        2.8442368334391706e3);
    const erfVal = (z * num) / den;
    return x < 0 ? 1 + erfVal : 1 - erfVal;
  } else if (z <= 4.0) {
    const num =
      ((((((((2.1531153547440385e-8 * z + 5.6418849698867009e-1) * z + 8.8831497943883759e0) * z +
        6.6119190637141629e1) * z +
        2.9863513819740013e2) * z +
        8.8195222124176909e2) * z +
        1.7120476126340706e3) * z +
        2.0510783778260715e3) * z +
        1.2303393547979973e3);
    const den =
      ((((((((1.0 * z + 1.5744926110709835e1) * z + 1.176939508913125e2) * z + 5.3718110186200986e2) * z +
        1.6213895745666902e3) * z +
        3.2907992357334596e3) * z +
        4.3626190901432472e3) * z +
        3.4393676741437216e3) * z +
        1.2303393548037494e3);
    result = Math.exp(-z * z) * (num / den);
  } else {
    const y = 1 / (z * z);
    const num =
      (((((1.6315387137302098e-2 * y + 3.0532663496123234e-1) * y + 3.6034489994980444e-1) * y +
        1.2578172611122925e-1) * y +
        1.6083785148742277e-2) * y +
        6.587491615298378e-4);
    const den =
      (((((1.0 * y + 2.5685201922898224e0) * y + 1.8729528499234605e0) * y + 5.2790510295142841e-1) * y +
        6.0518341312441319e-2) * y +
        2.3352049762686919e-3);
    result = (Math.exp(-z * z) / z) * (1 / Math.sqrt(Math.PI) - (y * num) / den);
  }
  return x < 0 ? 2 - result : result;
}

function normalCdf(z: number): number {
  return 0.5 * erfcCody(-z / Math.SQRT2);
}

/** Acklam minimax inverse normal CDF + 2 Halley refinement steps (< 1e-14 accuracy!). */
function normalInvCdf(p: number): number {
  const a1 = -3.969683028665376e1;
  const a2 = 2.209460984245205e2;
  const a3 = -2.759285104469687e2;
  const a4 = 1.38357751867269e2;
  const a5 = -3.066479806614716e1;
  const a6 = 2.506628277459239;
  const b1 = -5.447609879822406e1;
  const b2 = 1.615858368580409e2;
  const b3 = -1.556989798598866e2;
  const b4 = 6.680131188771972e1;
  const b5 = -1.328068155288572e1;
  const c1 = -7.784894002430293e-3;
  const c2 = -3.223964580411365e-1;
  const c3 = -2.400758277161838;
  const c4 = -2.549732539343734;
  const c5 = 4.374664141464968;
  const c6 = 2.938163982698783;
  const d1 = 7.784695709041462e-3;
  const d2 = 3.224671290700398e-1;
  const d3 = 2.445134137142996;
  const d4 = 3.754408661907416;

  let x: number;
  if (p < 0.02425) {
    const q = Math.sqrt(-2 * Math.log(p));
    x = (((((c1 * q + c2) * q + c3) * q + c4) * q + c5) * q + c6) / ((((d1 * q + d2) * q + d3) * q + d4) * q + 1);
  } else if (p <= 1 - 0.02425) {
    const q = p - 0.5;
    const r = q * q;
    x = (((((a1 * r + a2) * r + a3) * r + a4) * r + a5) * r + a6) * q / (((((b1 * r + b2) * r + b3) * r + b4) * r + b5) * r + 1);
  } else {
    const q = Math.sqrt(-2 * Math.log(1 - p));
    x = -(((((c1 * q + c2) * q + c3) * q + c4) * q + c5) * q + c6) / ((((d1 * q + d2) * q + d3) * q + d4) * q + 1);
  }
  // 2 Halley refinement iterations for full Float64 precision
  for (let i = 0; i < 2; i++) {
    const err = normalCdf(x) - p;
    const pdf = normalPdf(x);
    if (pdf === 0) break;
    const u = err / pdf;
    x -= u / (1 + 0.5 * x * u);
  }
  return x;
}

/** Wildcard search for Excel `SEARCH` (case-insensitive, supports `*`, `?`, `~*`, `~?`, `~~`) in linear/bounded time! */
function excelWildcardSearch(pattern: string, text: string, startIdx: number): number {
  const hay = text.toLowerCase();
  const pat = pattern.toLowerCase();
  // Fast path: no wildcards or escape tilde
  if (!/[*?~]/.test(pat)) {
    return hay.indexOf(pat, startIdx);
  }
  // Parse pattern into tokens: literal char, '?', or '*' (collapsing adjacent '*')
  const tokens: Array<{ kind: "lit" | "any" | "star"; ch?: string }> = [];
  for (let i = 0; i < pat.length; i++) {
    const ch = pat[i]!;
    if (ch === "~" && i + 1 < pat.length) {
      tokens.push({ kind: "lit", ch: pat[++i]! });
    } else if (ch === "*") {
      if (tokens[tokens.length - 1]?.kind !== "star") tokens.push({ kind: "star" });
    } else if (ch === "?") {
      tokens.push({ kind: "any" });
    } else {
      tokens.push({ kind: "lit", ch });
    }
  }
  // Linear/DP prefix match at each candidate start position `s` (zero catastrophic regex backtracking!)
  const matchFrom = (s: number): boolean => {
    let ti = 0;
    let hi = s;
    let starTi = -1;
    let starHi = -1;
    while (ti < tokens.length) {
      const tok = tokens[ti]!;
      if (tok.kind === "star") {
        starTi = ti++;
        starHi = hi;
        continue;
      }
      if (hi < hay.length && (tok.kind === "any" || hay[hi] === tok.ch)) {
        ti++;
        hi++;
      } else if (starTi !== -1 && starHi < hay.length) {
        starHi++;
        hi = starHi;
        ti = starTi + 1;
      } else {
        return false;
      }
    }
    return true;
  };
  // RT13-12: If pattern begins with `*`, failing at `startIdx` proves NO later `s > startIdx` can match (eliminates O(N^2) DoS!)
  if (tokens[0]?.kind === "star") {
    return matchFrom(startIdx) ? startIdx : -1;
  }
  for (let s = startIdx; s <= hay.length; s++) {
    if (matchFrom(s)) return s;
  }
  return -1;
}

/** Exact Bond Price evaluator shared by `YIELD` solver (supports negative yields down to `-freq + 1e-6`). */
function evalBondPriceForYield(sched: BondCouponSchedule, rate: number, yld: number, redemption: number): number {
  const { coupNum: N, coupDays: E, coupDayBs: A, coupDaysNc: DSC, freq } = sched;
  const c = (100 * rate) / freq;
  const d = DSC / E;
  const x = yld / freq;
  if (1 + x <= 0) return Number.NaN;
  if (N === 1) {
    const denom = 1 + x * d;
    if (denom <= 0) return Number.NaN;
    return (redemption + c) / denom - c * (A / E);
  }
  if (x === 0 || Math.abs(N * x) < 1e-15) {
    return redemption + N * c - c * (A / E);
  }
  const lnG = Math.log1p(x);
  let pvCoupons = 0;
  if (N <= 5000) {
    for (let k = 1; k <= N; k++) {
      pvCoupons += c * Math.exp(-(k - 1 + d) * lnG);
    }
  } else {
    pvCoupons = (c * Math.exp((1 - d) * lnG) * -Math.expm1(-N * lnG)) / x;
  }
  return redemption * Math.exp(-(N - 1 + d) * lnG) + pvCoupons - c * (A / E);
}

/** Safeguarded Newton-Bisection solver inverting `PRICE(y) = pr` for Excel `YIELD()`. */
function solveBondYieldFromSchedule(
  sched: BondCouponSchedule,
  rate: number,
  pr: number,
  redemption: number,
): number | null {
  const { coupNum: N, coupDays: E, coupDayBs: A, coupDaysNc: DSC, freq } = sched;
  const c = (100 * rate) / freq;
  // Exact closed-form for N === 1 (official Excel/ODF specification!)
  if (N === 1) {
    const denom = pr + c * (A / E);
    if (denom <= 0 || DSC <= 0) return null;
    return ((redemption + c - denom) / denom) * ((freq * E) / DSC);
  }

  const f = (y: number) => evalBondPriceForYield(sched, rate, y, redemption) - pr;
  // Bracket root: f(y) is strictly decreasing in y
  let lo = 0;
  let hi = Math.max(0.2, rate * 2 + 0.05);
  let fLo = f(lo);
  let fHi = f(hi);
  if (!Number.isFinite(fLo) || !Number.isFinite(fHi)) return null;
  if (Math.abs(fLo) < 1e-12) return lo;

  // If price > zero-yield price, yield is negative; search down toward -freq
  if (fLo < 0) {
    hi = 0;
    fHi = fLo;
    lo = -0.05;
    let guard = 0;
    while (guard++ < 60) {
      if (lo <= -freq + 1e-6) lo = -freq + 1e-6;
      fLo = f(lo);
      if (Number.isFinite(fLo) && fLo >= 0) break;
      if (lo <= -freq + 1e-6) return null;
      lo = lo * 2;
    }
    if (!Number.isFinite(fLo) || fLo < 0) return null;
  } else {
    // Expand hi until f(hi) <= 0
    let guard = 0;
    while (fHi > 0 && guard++ < 60) {
      hi *= 2;
      fHi = f(hi);
      if (!Number.isFinite(fHi)) return null;
    }
    if (fHi > 0) return null;
  }

  let y = 0.5 * (lo + hi);
  for (let iter = 0; iter < 100; iter++) {
    const fy = f(y);
    if (!Number.isFinite(fy)) return null;
    if (Math.abs(fy) < 1e-11 || Math.abs(hi - lo) < 1e-12) return y;
    if (fy > 0) lo = y;
    else hi = y;

    // Safeguarded central finite-difference Newton step inside (lo, hi)
    const h = Math.max(1e-7, Math.abs(y) * 1e-6);
    const df = (f(y + h) - f(Math.max(-freq + 1e-7, y - h))) / (y + h - Math.max(-freq + 1e-7, y - h));
    if (Number.isFinite(df) && Math.abs(df) > 1e-14) {
      const cand = y - fy / df;
      if (cand > lo && cand < hi) {
        y = cand;
        continue;
      }
    }
    y = 0.5 * (lo + hi);
  }
  return y;
}

function toExcelText(v: EvalScalar | undefined): string {
  if (v === null || v === undefined) return "";
  if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
  if (typeof v === "number") {
    if (!Number.isFinite(v)) return String(v);
    if (v === 0) return "0";
    // RT12-09: Excel/Calc 15-significant-digit General number formatting (e.g. 0.1+0.2 -> "0.3", 1/3 -> 17 chars, 1e-7 -> "0.0000001")!
    const sig = Number(v.toPrecision(15));
    const abs = Math.abs(sig);
    if (abs >= 1e-9 && abs < 1e11) {
      const str = sig.toString();
      if (!/[eE]/.test(str)) return str;
      // Convert JS scientific notation for 1e-9 <= abs < 1e-6 into fixed decimal without trailing zeros
      const exp = Math.floor(Math.log10(abs));
      const decPlaces = Math.min(24, Math.max(0, 14 - exp));
      return sig.toFixed(decPlaces).replace(/\.?0+$/, "");
    }
    const expStr = sig.toExponential().replace(/e([+-])(\d)$/, "E$10$2").replace(/e([+-])(\d{2,})$/, "E$1$2");
    return expStr;
  }
  return String(v);
}

function daysInMonthExcel(y: number, m: number): number {
  if (m === 2) return isExcelLeapYear(y) ? 29 : 28;
  return [0, 31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31][m] ?? 30;
}

interface BondDatePoint {
  serial: number;
  y: number;
  m: number;
  d: number;
}

/** RT12-06: Support theoretical pre-1900 previous coupon dates (e.g. 1899) for valid early-1900 bonds! */
function addMonthsBondPoint(
  y: number,
  m: number,
  d: number,
  deltaMonths: number,
  preserveEom: boolean,
): BondDatePoint | null {
  const totalM = y * 12 + (m - 1) + deltaMonths;
  const ny = Math.floor(totalM / 12);
  const nm = (((totalM % 12) + 12) % 12) + 1;
  if (ny < 1800 || ny > 9999) return null;
  const dim = daysInMonthExcel(ny, nm);
  const nd = preserveEom ? dim : Math.min(d, dim);
  if (ny >= 1900) {
    const s = ymdToExcelSerial(ny, nm, nd);
    if (s === null) return null;
    return { serial: s, y: ny, m: nm, d: nd };
  }
  // Exact Gregorian serial offset relative to 1900-01-01 (serial 1)
  const preSerial = 1 + Math.round((Date.UTC(ny, nm - 1, nd) - Date.UTC(1900, 0, 1)) / 86_400_000);
  return { serial: preSerial, y: ny, m: nm, d: nd };
}

interface BondCouponSchedule {
  coupNum: number;
  coupDays: number;
  coupDayBs: number;
  coupDaysNc: number;
  pcd: number;
  ncd: number;
  freq: number;
  basis: number;
}

function computeBondCouponSchedule(
  rawSet: number,
  rawMat: number,
  rawFreq: number,
  rawBasis: number,
): BondCouponSchedule | null {
  if (
    !Number.isFinite(rawSet) ||
    !Number.isFinite(rawMat) ||
    !Number.isFinite(rawFreq) ||
    !Number.isFinite(rawBasis) ||
    rawSet < 0 ||
    rawMat < 0 ||
    rawSet >= 2958466 ||
    rawMat >= 2958466
  ) {
    return null;
  }
  const settlement = Math.trunc(rawSet);
  const maturity = Math.trunc(rawMat);
  const freq = Math.trunc(rawFreq);
  const basis = Math.trunc(rawBasis);
  if (settlement >= maturity) return null;
  if (freq !== 1 && freq !== 2 && freq !== 4) return null;
  if (basis < 0 || basis > 4) return null;

  const setYmd = excelSerialToYmd(settlement);
  const matYmd = excelSerialToYmd(maturity);
  if (!setYmd || !matYmd) return null;

  const step = 12 / freq;
  const matIsEom = matYmd.d === daysInMonthExcel(matYmd.y, matYmd.m);
  const coupAt = (kBack: number): BondDatePoint | null =>
    kBack === 0
      ? { serial: maturity, y: matYmd.y, m: matYmd.m, d: matYmd.d }
      : addMonthsBondPoint(matYmd.y, matYmd.m, matYmd.d, -kBack * step, matIsEom);

  // O(1) initial estimate of coupon periods from settlement to maturity
  let k = Math.max(1, Math.floor(((matYmd.y - setYmd.y) * 12 + (matYmd.m - setYmd.m)) / step));
  // Guard loop bounds
  let guard = 0;
  while (guard++ < 32) {
    const pcdPt = coupAt(k);
    const ncdPt = coupAt(k - 1);
    if (!pcdPt || !ncdPt) return null;
    const pcd = pcdPt.serial;
    const ncd = ncdPt.serial;
    if (pcd <= settlement && settlement < ncd) {
      let coupDays: number;
      let coupDayBs: number;
      let coupDaysNc: number;
      if (basis === 0) {
        coupDays = 360 / freq;
        const origD1 = pcdPt.d;
        let d1 = pcdPt.d;
        let d2 = setYmd.d;
        const eomFeb1 = isEndOfFebExcel(pcdPt.y, pcdPt.m, d1);
        const eomFeb2 = isEndOfFebExcel(setYmd.y, setYmd.m, d2);
        if (eomFeb1 && eomFeb2) d2 = 30;
        if (d2 === 31 && origD1 >= 30) d2 = 30;
        if (eomFeb1 || d1 === 31) d1 = 30;
        coupDayBs = (setYmd.y - pcdPt.y) * 360 + (setYmd.m - pcdPt.m) * 30 + (d2 - d1);
        coupDaysNc = coupDays - coupDayBs;
      } else if (basis === 1) {
        coupDays = ncd - pcd;
        coupDayBs = settlement - pcd;
        coupDaysNc = ncd - settlement;
      } else if (basis === 2) {
        coupDays = 360 / freq;
        coupDayBs = settlement - pcd;
        coupDaysNc = ncd - settlement;
      } else if (basis === 3) {
        coupDays = 365 / freq;
        coupDayBs = settlement - pcd;
        coupDaysNc = ncd - settlement;
      } else {
        // Basis 4: European 30/360
        coupDays = 360 / freq;
        const d1 = Math.min(pcdPt.d, 30);
        const d2 = Math.min(setYmd.d, 30);
        coupDayBs = (setYmd.y - pcdPt.y) * 360 + (setYmd.m - pcdPt.m) * 30 + (d2 - d1);
        coupDaysNc = coupDays - coupDayBs;
      }
      if (coupDays <= 0) return null;
      return { coupNum: k, coupDays, coupDayBs, coupDaysNc, pcd, ncd, freq, basis };
    }
    if (pcd > settlement) {
      k++;
    } else if (k > 1) {
      k--;
    } else {
      return null;
    }
  }
  return null;
}

function computeExcelYearFrac(rawStart: number, rawEnd: number, basisInt: number): number | null {
  // RT9-09: Reject negative fractional serials BEFORE truncating!
  if (
    !Number.isFinite(rawStart) ||
    !Number.isFinite(rawEnd) ||
    basisInt < 0 ||
    basisInt > 4 ||
    rawStart < 0 ||
    rawEnd < 0 ||
    rawStart >= 2958466 ||
    rawEnd >= 2958466
  ) {
    return null;
  }
  const sSerial = Math.trunc(rawStart);
  const eSerial = Math.trunc(rawEnd);
  if (sSerial === eSerial) return 0;
  let s = sSerial;
  let e = eSerial;
  if (s > e) {
    const tmp = s;
    s = e;
    e = tmp;
  }
  const d1Obj = excelSerialToYmd(s)!;
  const d2Obj = excelSerialToYmd(e)!;
  if (basisInt === 2) return (e - s) / 360;
  if (basisInt === 3) return (e - s) / 365;
  if (basisInt === 4) {
    const day1 = Math.min(d1Obj.d, 30);
    const day2 = Math.min(d2Obj.d, 30);
    return ((d2Obj.y - d1Obj.y) * 360 + (d2Obj.m - d1Obj.m) * 30 + (day2 - day1)) / 360;
  }
  if (basisInt === 0) {
    const origDay1 = d1Obj.d;
    let day1 = d1Obj.d;
    let day2 = d2Obj.d;
    const eomFeb1 = isEndOfFebExcel(d1Obj.y, d1Obj.m, day1);
    const eomFeb2 = isEndOfFebExcel(d2Obj.y, d2Obj.m, day2);
    if (eomFeb1 && eomFeb2) day2 = 30;
    if (day2 === 31 && origDay1 >= 30) day2 = 30;
    if (eomFeb1 || day1 === 31) day1 = 30;
    return ((d2Obj.y - d1Obj.y) * 360 + (d2Obj.m - d1Obj.m) * 30 + (day2 - day1)) / 360;
  }
  // Basis 1: Actual/Actual (ISDA / ODF / Excel exact rule, O(1) multi-year leap count!)
  const isLeqOneYear =
    d1Obj.y === d2Obj.y ||
    (d2Obj.y === d1Obj.y + 1 &&
      (d2Obj.m < d1Obj.m || (d2Obj.m === d1Obj.m && d2Obj.d <= d1Obj.d)));
  let denom: number;
  if (isLeqOneYear) {
    if (d1Obj.y === d2Obj.y) {
      denom = isExcelLeapYear(d1Obj.y) ? 366 : 365;
    } else {
      const feb29InY1 =
        isExcelLeapYear(d1Obj.y) && (d1Obj.m < 2 || (d1Obj.m === 2 && d1Obj.d <= 29));
      const feb29InY2 =
        isExcelLeapYear(d2Obj.y) && (d2Obj.m > 2 || (d2Obj.m === 2 && d2Obj.d >= 29));
      denom = feb29InY1 || feb29InY2 ? 366 : 365;
    }
  } else {
    const nYears = d2Obj.y - d1Obj.y + 1;
    const leapCount = excelLeapsUpTo(d2Obj.y) - excelLeapsUpTo(d1Obj.y - 1);
    denom = (nYears * 365 + leapCount) / nYears;
  }
  return (e - s) / denom;
}

function isExcelLeapYear(y: number): boolean {
  return y === 1900 || (y % 4 === 0 && y % 100 !== 0) || y % 400 === 0;
}

function isEndOfFebExcel(y: number, m: number, d: number): boolean {
  return m === 2 && d === (isExcelLeapYear(y) ? 29 : 28);
}

function excelLeapsUpTo(y: number): number {
  if (y < 1) return 0;
  const gregorian = Math.floor(y / 4) - Math.floor(y / 100) + Math.floor(y / 400);
  return y >= 1900 ? gregorian + 1 : gregorian;
}

function excelSerialToYmd(serial: number): { y: number; m: number; d: number } | null {
  // RT9-09: Reject negative fractional serials (e.g. -0.5) BEFORE Math.trunc()!
  if (!Number.isFinite(serial) || serial < 0 || serial >= 2958466) return null;
  const s = Math.trunc(serial);
  if (s === 0) return { y: 1900, m: 1, d: 0 };
  if (s === 60) return { y: 1900, m: 2, d: 29 };
  const adj = s < 60 ? s + 1 : s;
  const ms = Date.UTC(1899, 11, 30) + adj * 86_400_000;
  const dt = new Date(ms);
  return { y: dt.getUTCFullYear(), m: dt.getUTCMonth() + 1, d: dt.getUTCDate() };
}

function ymdToExcelSerial(year: number, month: number, day: number): number | null {
  // RT9-01: Normalize (year, month) FIRST, compute Excel serial of 1st of (ty, tm)
  // respecting Excel's phantom 1900-02-29 (serial 60), THEN add (day - 1) directly!
  if (!Number.isFinite(year) || !Number.isFinite(month) || !Number.isFinite(day)) return null;
  let y = Math.trunc(year);
  const m = Math.trunc(month);
  const d = Math.trunc(day);
  if (y < 0 || y >= 10000) return null;
  if (y < 1900) y += 1900;

  const totalMonths = y * 12 + (m - 1);
  const ty = Math.floor(totalMonths / 12);
  const tm = (((totalMonths % 12) + 12) % 12) + 1;

  // Excel serial of the 1st day of (ty, tm)
  let firstOfMonthSerial: number;
  if (ty === 1900 && tm === 1) {
    firstOfMonthSerial = 1;
  } else if (ty === 1900 && tm === 2) {
    firstOfMonthSerial = 32;
  } else {
    const utcMs = Date.UTC(ty, tm - 1, 1);
    if (!Number.isFinite(utcMs)) return null;
    firstOfMonthSerial = Math.round((utcMs - Date.UTC(1899, 11, 30)) / 86_400_000);
    // For dates strictly before 1900-03-01 (ty < 1900), Gregorian has no 1900-02-29 so offset by -1
    if (ty < 1900) firstOfMonthSerial -= 1;
  }

  const serial = firstOfMonthSerial + (d - 1);
  if (serial < 0 || serial > 2958465) return null;
  return serial;
}

function parseExcelDateArg(v: EvalScalar | undefined): number {
  if (typeof v === "string") {
    const m = /^\s*(\d{4})-(\d{2})-(\d{2})\s*$/.exec(v);
    if (m) {
      const yy = Number(m[1]);
      const mm = Number(m[2]);
      const dd = Number(m[3]);
      const dt = new Date(Date.UTC(yy, mm - 1, dd));
      if (dt.getUTCFullYear() === yy && dt.getUTCMonth() + 1 === mm && dt.getUTCDate() === dd) {
        const rawDays = Math.round((dt.getTime() - Date.UTC(1899, 11, 30)) / 86_400_000);
        return rawDays <= 60 ? rawDays - 1 : rawDays;
      }
      return Number.NaN;
    }
    // RT73-10: Support Excel/Calc date & date-time strings ("2027-08-19 14:30", "19-Aug-2027", etc.)!
    const dtSerial = parseExcelDateTimeValueString(v);
    if (dtSerial !== null) return dtSerial;
  }
  return toArithNum(v);
}

export function evaluateFormula(formula: string, ctx: EvalContext): EvalResult {
  const parsed = parseFormulaAst(formula);
  if (!parsed.ast) {
    return { status: "UNSUPPORTED", reason: parsed.unsupportedReason };
  }
  const budgetedCtx: EvalContext = ctx._evalBudget
    ? ctx
    : { ...ctx, _evalBudget: { steps: 0, limit: 100_000 } };
  const res = evaluateAst(parsed.ast, budgetedCtx);
  // RT25-12: Uninvoked top-level LAMBDA returns #CALC! per Excel 365!
  if (res.status === "OK" && res.lambda) {
    return { status: "ERROR", errorCode: "#CALC!", reason: "LAMBDA must be invoked with arguments." };
  }
  // RT29-02 + RT57-09: Propagate top-left matrixErrors["0,0"] so direct scalar cell evaluation NEVER swallows #DIV/0! / #REF!,
  // while preserving `matrix` and `matrixErrors` on multi-cell spilled results so sibling elements are never lost!
  if (res.status === "OK" && res.matrixErrors?.["0,0"]) {
    return {
      status: "ERROR",
      errorCode: res.matrixErrors["0,0"]!,
      ...(res.matrix ? { matrix: res.matrix, matrixErrors: res.matrixErrors } : {}),
    };
  }
  return res;
}

export interface FormulaPrecedentRef {
  sheet: string;
  address: string;
}

/**
 * Extract direct cell precedents referenced by an Excel formula AST (v1.2.0 Formula Precedent Drill-Down!).
 * Bounds range expansion to 40 cells per range so huge column ranges never blow up memory.
 */
export function extractFormulaPrecedents(
  formula: string,
  defaultSheet: string,
  maxPrecedents = 48,
  perRangeCap = 40,
): FormulaPrecedentRef[] {
  const parsed = parseFormulaAst(formula);
  if (!parsed.ast) return [];

  const out: FormulaPrecedentRef[] = [];
  const seen = new Set<string>();
  const safeMax = Number.isFinite(maxPrecedents) ? Math.max(0, Math.trunc(maxPrecedents)) : 48;
  const safeRangeCap = Number.isFinite(perRangeCap) ? Math.max(1, Math.trunc(perRangeCap)) : 40;

  const pushRef = (sheet: string, col: number, row: number) => {
    if (out.length >= safeMax) return;
    const addr = formatCellAddress(col, row);
    const key = `${sheet}!${addr}`;
    if (seen.has(key)) return;
    seen.add(key);
    out.push({ sheet, address: addr });
  };

  const walk = (node: ExprNode): void => {
    if (out.length >= safeMax) return;
    switch (node.kind) {
      case "ref":
        pushRef(node.ref.sheet ?? defaultSheet, node.ref.col, node.ref.row);
        return;
      case "range": {
        const sh = node.start.sheet ?? node.end.sheet ?? defaultSheet;
        const r1 = Math.min(node.start.row, node.end.row);
        const r2 = Math.max(node.start.row, node.end.row);
        const c1 = Math.min(node.start.col, node.end.col);
        const c2 = Math.max(node.start.col, node.end.col);
        let added = 0;
        for (let r = r1; r <= r2 && added < safeRangeCap && out.length < safeMax; r++) {
          for (let c = c1; c <= c2 && added < safeRangeCap && out.length < safeMax; c++) {
            pushRef(sh, c, r);
            added++;
          }
        }
        return;
      }
      case "unary":
        walk(node.arg);
        return;
      case "binary":
        walk(node.left);
        walk(node.right);
        return;
      case "call":
        for (const a of node.args) walk(a);
        return;
      case "invoke":
        walk(node.callee);
        for (const a of node.args) walk(a);
        return;
      default:
        return;
    }
  };

  walk(parsed.ast);
  return out;
}

export interface FormulaPrecedentTreeNode {
  sheet: string;
  address: string;
  depth: number;
  rowLabel?: string;
  colHeader?: string;
  formula?: string;
  displayValue: string;
  isCycle?: boolean;
  isTruncated?: boolean;
  riskKinds: XlsxStructuralFindingKind[];
  children: FormulaPrecedentTreeNode[];
}

/**
 * Crossfoot v1.8.0 — Interactive Multi-Hop Formula Dependency Precedent Tree!
 * Walks upstream formula dependencies up to `maxDepth` (default 3) with cycle protection & node budget,
 * surfacing upstream row labels, values, formulas, and structural AST risks at every hop.
 */
export function buildFormulaPrecedentTree(
  workbook: XlsxWorkbookModel,
  sheetName: string,
  address: string,
  options?: { maxDepth?: number; maxTotalNodes?: number; maxChildrenPerNode?: number },
): FormulaPrecedentTreeNode | null {
  // RT8-19: Guard NaN/Infinity options before clamping so depth/node caps can NEVER be bypassed!
  const rawMaxDepth = options?.maxDepth;
  const rawMaxTotal = options?.maxTotalNodes;
  const rawMaxChildren = options?.maxChildrenPerNode;
  const maxDepth = Number.isFinite(rawMaxDepth) ? Math.max(0, Math.min(Math.trunc(rawMaxDepth!), 6)) : 3;
  const maxTotalNodes = Number.isFinite(rawMaxTotal) ? Math.max(1, Math.min(Math.trunc(rawMaxTotal!), 200)) : 60;
  const maxChildrenPerNode = Number.isFinite(rawMaxChildren)
    ? Math.max(1, Math.min(Math.trunc(rawMaxChildren!), 48))
    : 16;

  const sheetByLower = new Map<string, (typeof workbook.sheets)[number]>();
  for (const s of workbook.sheets) sheetByLower.set(s.name.toLowerCase(), s);

  const risksByCell = new Map<string, XlsxStructuralFindingKind[]>();
  for (const f of workbook.structuralFindings) {
    const k = `${f.sheet.toLowerCase()}!${f.address.toUpperCase()}`;
    const arr = risksByCell.get(k) ?? [];
    if (!arr.includes(f.kind)) arr.push(f.kind);
    risksByCell.set(k, arr);
  }

  const rootSheet = sheetByLower.get(sheetName.toLowerCase());
  const normRootAddr = address.toUpperCase();
  if (!rootSheet) return null;

  let visitedNodes = 0;

  const formatCellDisplay = (val: number | string | boolean | null | undefined): string => {
    if (val === undefined || val === null || val === "") return "(empty)";
    if (typeof val === "number") {
      return Math.abs(val) >= 1000
        ? val.toLocaleString("en-US", { maximumFractionDigits: 2 })
        : String(Number(val.toPrecision(6)));
    }
    return String(val);
  };

  const buildNode = (
    shName: string,
    addr: string,
    depth: number,
    ancestors: Set<string>,
  ): FormulaPrecedentTreeNode => {
    visitedNodes++;
    const sh = sheetByLower.get(shName.toLowerCase());
    const canonicalSheet = sh?.name ?? shName;
    const upperAddr = addr.toUpperCase();
    const key = `${canonicalSheet.toLowerCase()}!${upperAddr}`;
    const cell = sh?.cells.get(upperAddr);
    const val = cell?.evaluatedValue !== undefined ? cell.evaluatedValue : cell?.cachedValue;
    const riskKinds = risksByCell.get(key) ?? [];

    if (ancestors.has(key)) {
      return {
        sheet: canonicalSheet,
        address: upperAddr,
        depth,
        rowLabel: cell?.rowLabel,
        colHeader: cell?.colHeader,
        formula: cell?.formula,
        displayValue: formatCellDisplay(val),
        isCycle: true,
        riskKinds,
        children: [],
      };
    }

    const node: FormulaPrecedentTreeNode = {
      sheet: canonicalSheet,
      address: upperAddr,
      depth,
      rowLabel: cell?.rowLabel,
      colHeader: cell?.colHeader,
      formula: cell?.formula,
      displayValue: formatCellDisplay(val),
      riskKinds,
      children: [],
    };

    if (!cell?.formula || depth >= maxDepth) return node;

    const precs = extractFormulaPrecedents(
      cell.formula,
      canonicalSheet,
      maxChildrenPerNode + 1,
      Math.max(40, maxChildrenPerNode + 1),
    );
    const nextAncestors = new Set(ancestors);
    nextAncestors.add(key);

    for (let i = 0; i < precs.length; i++) {
      if (i >= maxChildrenPerNode || visitedNodes >= maxTotalNodes) {
        node.isTruncated = true;
        break;
      }
      const p = precs[i]!;
      node.children.push(buildNode(p.sheet, p.address, depth + 1, nextAncestors));
    }
    return node;
  };

  return buildNode(rootSheet.name, normRootAddr, 0, new Set());
}

// RT7-11 + RT42-05: Full official Excel + ODF volatile function list (including RANDBETWEEN_ADD, CELL, INFO, RANDARRAY)!
const VOLATILE_EXCEL_FNS = new Set(["NOW", "TODAY", "RAND", "RANDBETWEEN", "RANDBETWEEN_ADD", "RANDARRAY", "OFFSET", "INDIRECT", "CELL", "INFO"]);
// RT7-12: Only genuine additive calendar constants are benign on `+`/`-` (NEVER drop +1000/+10000/+1000000 manual plugs!)
const BENIGN_ADDITIVE_CONSTANTS = new Set([0, 1, 2, 3, 4, 5, 6, 7, 10, 12, 24, 30, 31, 52, 60, 90, 120, 180, 360, 365, 366]);

/** Strip double-quoted `"..."` strings and single-quoted `'...'` sheet names for safe fallback lexical scanning. */
function stripQuotedLiterals(formula: string): string {
  let out = "";
  let i = 0;
  while (i < formula.length) {
    const ch = formula[i]!;
    if (ch === '"' || ch === "'") {
      const q = ch;
      out += " ";
      i++;
      while (i < formula.length) {
        if (formula[i] === q) {
          if (formula[i + 1] === q) {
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
    out += ch;
    i++;
  }
  return out;
}

/** v1.7.0 (RT7-11 hardened): Detect volatile Excel functions even in formulas using unsupported syntax (`[1]`, `Table1[Col]`, `{1,2}`, `#`). */
export function findVolatileFunctionsInFormula(formula: string): string[] {
  const found = new Set<string>();
  const parsed = parseFormulaAst(formula);
  if (parsed.ast) {
    const walk = (node: ExprNode): void => {
      switch (node.kind) {
        case "unary":
          walk(node.arg);
          return;
        case "binary":
          walk(node.left);
          walk(node.right);
          return;
        case "call":
          if (VOLATILE_EXCEL_FNS.has(node.fn)) found.add(node.fn);
          for (const a of node.args) walk(a);
          return;
        case "invoke":
          walk(node.callee);
          for (const a of node.args) walk(a);
          return;
        default:
          return;
      }
    };
    walk(parsed.ast);
    return [...found];
  }
  // RT7-11 lexical fallback when formula contains syntax outside our AST grammar
  const stripped = stripQuotedLiterals(formula);
  for (const m of stripped.matchAll(/(?<![A-Za-z0-9_.])(?:_xlfn\.)?([A-Za-z_][A-Za-z0-9_.]*)\s*\(/gi)) {
    const fn = m[1]!.toUpperCase();
    if (VOLATILE_EXCEL_FNS.has(fn)) found.add(fn);
  }
  return [...found];
}

/**
 * v1.7.0 (RT7-12 hardened): Detect non-trivial hardcoded plug constants added/subtracted directly inside
 * cell-referencing formulas (recursively folding pure constant subtrees like `+(1000+250)` or `+2*2500`,
 * catching `+$1,000` / `+$1,000,000`, while ignoring calendar years `1900..2100` and additive day constants `360`/`365`/`366`).
 */
export function findEmbeddedPlugConstants(formula: string): number[] {
  const parsed = parseFormulaAst(formula);
  if (!parsed.ast) return [];
  const plugs: number[] = [];

  const hasCellOrRange = (n: ExprNode): boolean => {
    switch (n.kind) {
      case "ref":
      case "range":
      case "name":
        return true;
      case "unary":
        return hasCellOrRange(n.arg);
      case "binary":
        return hasCellOrRange(n.left) || hasCellOrRange(n.right);
      case "call":
        return n.args.some(hasCellOrRange);
      case "invoke":
        return hasCellOrRange(n.callee) || n.args.some(hasCellOrRange);
      default:
        return false;
    }
  };

  // RT7-12: Recursively fold pure constant numeric subtrees (no ref/range/name/call) so `+(1000+250)` & `+2*2500` are caught!
  const foldPureConst = (n: ExprNode): number | null => {
    if (n.kind === "num") return n.value;
    if (n.kind === "unary") {
      const inner = foldPureConst(n.arg);
      if (inner === null) return null;
      if (n.op === "-") return -inner;
      if (n.op === "+") return inner;
      if (n.op === "%") return inner / 100;
      return null;
    }
    if (n.kind === "binary") {
      const l = foldPureConst(n.left);
      const r = foldPureConst(n.right);
      if (l === null || r === null) return null;
      if (n.op === "+") return l + r;
      if (n.op === "-") return l - r;
      if (n.op === "*") return l * r;
      if (n.op === "/" && r !== 0) return l / r;
      if (n.op === "^") return Math.pow(l, r);
      return null;
    }
    return null;
  };

  const isPlausibleCalendarYear = (absVal: number): boolean =>
    Number.isInteger(absVal) && absVal >= 1900 && absVal <= 2100;

  const maybePushPlug = (signedVal: number) => {
    const absV = Math.abs(signedVal);
    if (absV < 100) return;
    if (BENIGN_ADDITIVE_CONSTANTS.has(absV)) return;
    if (isPlausibleCalendarYear(absV)) return;
    plugs.push(signedVal);
  };

  const walk = (node: ExprNode): void => {
    if (node.kind === "binary") {
      if (node.op === "+" || node.op === "-") {
        const lNum = foldPureConst(node.left);
        const rNum = foldPureConst(node.right);
        if (rNum !== null && hasCellOrRange(node.left)) {
          maybePushPlug(node.op === "-" ? -rNum : rNum);
          walk(node.left);
          return;
        }
        if (lNum !== null && hasCellOrRange(node.right)) {
          maybePushPlug(lNum);
          walk(node.right);
          return;
        }
      }
      walk(node.left);
      walk(node.right);
      return;
    }
    if (node.kind === "unary") walk(node.arg);
    else if (node.kind === "call") {
      for (const a of node.args) walk(a);
    } else if (node.kind === "invoke") {
      walk(node.callee);
      for (const a of node.args) walk(a);
    }
  };

  walk(parsed.ast);
  return plugs;
}
