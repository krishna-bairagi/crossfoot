/**
 * Crossfoot Accounting Identity Engine, Vertical Footing Verifier,
 * Deterministic Financial Synonym Dictionary, Cross-Document Tie-Out & Rollover Diff.
 *
 * Hardened against RT-01, RT-02, RT-09, RT-12:
 *  - RT-01: Clears `accum` cleanly on ANY subtotal/total regardless of `accum.length`; separates
 *           intermediate subtotals from grand totals so nested footings never leak!
 *  - RT-02: Word-boundary + exact-first + longest-alias-first concept matching with qualifier
 *           exclusions (`deferred`, `tax`, `payable`, `warranty`, `debit`, `growth`) — `"Cost of Revenue"` -> `"cogs"`,
 *           `"Net Revenue Retention"` -> `"nrr"`, `"Total Liabilities and Equity"` -> `"total_liab_equity"`!
 *  - RT-09: Passes `excelCell.isPercentFmt` into `classifyPdfVsExcel`!
 *  - RT-12: Structured `(year, periodKind, periodNum)` period compatibility; unperioded executive
 *           headlines prioritize latest/rightmost period FIRST (never silently matching Q1 to mask a Q4 break!);
 *           Income Statement identity verifies ALL 3 legs' periods; `NUMERIC_FINGERPRINT` ranks by period + score + proximity!
 */

import {
  absBigInt,
  addIntervals,
  classifyPdfVsExcel,
  formatMicroMoney,
  intervalGap,
  intervalsIntersect,
  parseFinancialNumber,
  subIntervals,
} from "./decimal.ts";
import {
  CROSSFOOT_VERSION,
  type CrossfootAuditOptions,
  type CrossfootReport,
  type FootingCheckResult,
  type PdfExtractionResult,
  type PdfNumericCell,
  type RolloverDiffItem,
  type RolloverDiffResult,
  type RoundingInterval,
  type TieOutResult,
  type XlsxCellModel,
  type XlsxWorkbookModel,
} from "./types.ts";

const SYNONYM_CLUSTERS: Array<[string, string[]]> = [
  ["total_liab_equity", ["total liabilities and stockholders equity", "total liabilities and shareholders equity", "total liabilities and equity"]],
  ["total_liabilities", ["total liabilities", "liabilities total"]],
  ["total_equity", ["total stockholders equity", "total shareholders equity", "total equity", "stockholders equity", "shareholders equity"]],
  ["total_assets", ["total assets", "assets total"]],
  ["nrr", ["net dollar retention", "net revenue retention", "dollar based net retention", "nrr", "ndr", "dbner"]],
  ["arr", ["annualized recurring revenue", "annual recurring revenue", "ending arr", "total arr", "exit arr", "run rate arr", "arr"]],
  ["mrr", ["monthly recurring revenue", "ending mrr", "mrr"]],
  ["cogs", ["cost of goods sold", "cost of revenues", "cost of revenue", "cost of sales", "direct costs", "cogs"]],
  ["gross_profit", ["gross profit", "gross income", "gross margin dollars"]],
  ["gross_margin", ["gross profit margin", "gross margin", "gm"]],
  ["opex", ["total operating expenses", "operating expenses", "total opex", "opex"]],
  ["rd", ["research and development", "r and d", "product development"]],
  ["sm", ["sales and marketing", "s and m"]],
  ["ga", ["general and administrative", "g and a"]],
  ["operating_income", ["income from operations", "operating income", "operating profit", "operating loss", "ebit"]],
  ["adjusted_ebitda", ["adjusted ebitda", "adj ebitda"]],
  ["ebitda", ["ebitda"]],
  ["net_income", ["net income", "net profit", "net earnings", "net loss"]],
  ["revenue", ["total net sales", "operating revenue", "total revenue", "net revenue", "revenue net", "net sales", "revenues", "revenue", "sales"]],
  ["beginning_cash", [
    "cash and cash equivalents at beginning of period",
    "cash and cash equivalents beginning of period",
    "cash at beginning of period",
    "cash beginning of period",
    "beginning cash and cash equivalents",
    "beginning cash balance",
    "beginning cash",
    "opening cash balance",
    "opening cash",
  ]],
  ["ending_cash", [
    "cash and cash equivalents at end of period",
    "cash and cash equivalents end of period",
    "cash at end of period",
    "cash end of period",
    "ending cash and cash equivalents",
    "ending cash balance",
    "ending cash",
  ]],
  ["cash", ["cash and cash equivalents", "cash and equivalents", "cash balance", "total cash"]],
  ["operating_cf", [
    "net cash provided by used in operating activities",
    "net cash provided by operating activities",
    "net cash used in operating activities",
    "cash flow from operating activities",
    "operating cash flow",
    "cash from operations",
    "cfo",
  ]],
  ["investing_cf", [
    "net cash provided by used in investing activities",
    "net cash provided by investing activities",
    "net cash used in investing activities",
    "cash flow from investing activities",
    "investing cash flow",
    "cash from investing",
    "cfi",
  ]],
  ["financing_cf", [
    "net cash provided by used in financing activities",
    "net cash provided by financing activities",
    "net cash used in financing activities",
    "cash flow from financing activities",
    "financing cash flow",
    "cash from financing",
    "cff",
  ]],
  ["fx_cash_effect", [
    "effect of exchange rate changes on cash",
    "effect of foreign exchange on cash",
    "foreign exchange effect on cash",
    "fx effect on cash",
  ]],
  ["net_change_cash", [
    "net increase decrease in cash and cash equivalents",
    "net increase in cash and cash equivalents",
    "net decrease in cash and cash equivalents",
    "net increase decrease in cash",
    "net increase in cash",
    "net decrease in cash",
    "net change in cash",
    "change in cash and cash equivalents",
  ]],
  ["free_cash_flow", ["free cash flow", "fcf"]],
  ["eps_diluted", ["diluted earnings per share", "earnings per share diluted", "diluted eps", "eps diluted"]],
  ["burn", ["monthly burn", "cash burn", "net burn"]],
];

// Exclude rows with qualifying accounting modifiers from colliding with headline dollar concepts (RT-02 & RT2-15!)
const REVENUE_EXCLUSION_RE = /\b(?:deferred|unearned|tax|payable|receivable|growth|warranty|carryforward|debit|credit|cost|retention|margin|per\s+share|recurring)\b/;
const DOLLAR_METRIC_EXCLUSION_RE = /\b(?:margin|ratio|rate|percent|pct|bps|per\s+share|growth)\b/;
const INCOME_EXCLUSION_RE = /\b(?:tax|deferred|debit|credit|other\s+comprehensive|margin|ratio|per\s+share)\b/;

export function normalizeFinancialLabel(raw: string): string {
  return raw
    .toLowerCase()
    .replace(/[()[\],.:;'"\u2018\u2019\u201C\u201D$€£¥%]/g, " ")
    .replace(/[-/]/g, " ")
    .replace(/&/g, " and ")
    .replace(/\s+/g, " ")
    .trim();
}

function escapeRegExp(s: string): string {
  return s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

/**
 * Word-boundary, exact-first, longest-alias-first concept resolver (RT-02 hardened!).
 */
export function canonicalConceptForLabel(raw: string): string | null {
  // RT2-15: "Gross Margin ($)" or "Gross Margin ($M)" is dollar gross_profit, NOT % gross_margin!
  if (/gross\s+margin\s*\(\s*[$€£¥]/i.test(raw)) return "gross_profit";

  const norm = normalizeFinancialLabel(raw);
  if (!norm) return null;

  // 1. Exact alias match first
  for (const [concept, aliases] of SYNONYM_CLUSTERS) {
    for (const a of aliases) {
      if (norm === a) return concept;
    }
  }

  // 2. Longest word-boundary alias match across ALL clusters (RT-02 & RT2-15!)
  let bestConcept: string | null = null;
  let bestLen = 0;

  for (const [concept, aliases] of SYNONYM_CLUSTERS) {
    if (concept === "revenue" && REVENUE_EXCLUSION_RE.test(norm)) continue;
    if ((concept === "operating_income" || concept === "net_income") && INCOME_EXCLUSION_RE.test(norm)) continue;
    if ((concept === "ebitda" || concept === "adjusted_ebitda" || concept === "free_cash_flow" || concept === "operating_cf" || concept === "gross_profit") && DOLLAR_METRIC_EXCLUSION_RE.test(norm)) {
      if (!(concept === "gross_profit" && /\bgross\s+margin\s+dollars?\b/.test(norm))) continue;
    }
    if (concept === "gross_margin" && /\bdollars?\b/.test(norm)) continue;
    for (const a of aliases) {
      if (a.length <= bestLen) continue;
      const re = new RegExp(`(?:^|\\s)${escapeRegExp(a)}(?:$|\\s)`);
      if (re.test(norm)) {
        bestConcept = concept;
        bestLen = a.length;
      }
    }
  }

  return bestConcept;
}

interface ParsedPeriod {
  year?: number;
  kind?: "Q" | "H" | "M" | "FY" | "YTD";
  num?: number;
  rawNorm: string;
}

function parsePeriodTuple(raw: string | undefined): ParsedPeriod | null {
  if (!raw) return null;
  const s = raw.trim();
  if (!s) return null;
  const rawNorm = s.toLowerCase().replace(/[^a-z0-9]/g, "");
  if (!rawNorm || /^col\d+$/.test(rawNorm)) return null;

  // RT2-16: Support 4-digit years AND 2-digit shorthand years (`FY25`, `Q1 '25`, `H2 '25`, `9M '25`)!
  const y4 = /(?:19|20)\d{2}/.exec(s);
  const y2 = !y4
    ? (/(?:fy|q[1-4]|h[1-2]|(?:3|6|9|12)m)\s*'?\s*(\d{2})\b/i.exec(s) ?? /'(\d{2})\b/.exec(s))
    : null;
  const year = y4 ? Number(y4[0]) : y2 ? 2000 + Number(y2[1]) : undefined;

  const qMatch = /\bq([1-4])(?:\b|'?\d{2,4}\b)/i.exec(s);
  if (qMatch) return { year, kind: "Q", num: Number(qMatch[1]), rawNorm };

  const hMatch = /\bh([1-2])(?:\b|'?\d{2,4}\b)/i.exec(s);
  if (hMatch) return { year, kind: "H", num: Number(hMatch[1]), rawNorm };

  const mMatch = /\b(3|6|9|12)m(?:\b|'?\d{2,4}\b)/i.exec(s);
  if (mMatch) return { year, kind: "M", num: Number(mMatch[1]), rawNorm };

  if (/\bytd(?:\b|'?\d{2,4}\b)/i.test(s)) return { year, kind: "YTD", rawNorm };
  if (/\bfy(?:\b|'?\d{2,4}\b)/i.test(s) || (year !== undefined && /^\d{4}$/.test(rawNorm))) return { year, kind: "FY", rawNorm };

  return { year, rawNorm };
}

/** Extract inline period from narrative text (RT2-20: e.g. "Q4 2025 Revenue reached $48.2M" -> "Q4 2025") */
export function extractInlinePeriod(text: string): string | undefined {
  const m = /\b(?:Q[1-4]\s*'?\d{2,4}|H[1-2]\s*'?\d{2,4}|FY\s*'?\d{2,4}|YTD\s*'?\d{2,4}|Q[1-4]|(?:19|20)\d{2})\b/i.exec(text);
  return m ? m[0].trim() : undefined;
}

/** Deterministic FNV-1a 32-bit hash for content-addressed finding IDs (RT2-01!). */
function stableHash8(input: string): string {
  let h = 0x811c9dc5;
  for (let i = 0; i < input.length; i++) {
    h ^= input.charCodeAt(i);
    h = Math.imul(h, 0x01000193);
  }
  return (h >>> 0).toString(16).padStart(8, "0");
}

/** RT4-07: True only when `raw` carries an explicit fiscal period kind (Q/H/FY/YTD) or year (rejects fallback `Col 2`). */
export function hasExplicitPeriod(raw: string | undefined): boolean {
  const p = parsePeriodTuple(raw);
  return Boolean(p && (p.kind !== undefined || p.year !== undefined));
}

/** Strict period compatibility (RT-12: `"2025"` does NOT match `"Q1 2025"`, `"Q1 2024"` does NOT match `"Q1 2025"`!). */
export function periodsCompatible(a: string | undefined, b: string | undefined): boolean {
  const pa = parsePeriodTuple(a);
  const pb = parsePeriodTuple(b);
  if (!pa || !pb) return true;
  if (pa.year !== undefined && pb.year !== undefined && pa.year !== pb.year) return false;
  if (pa.kind !== undefined && pb.kind !== undefined) {
    if (pa.kind !== pb.kind) return false;
    if (pa.num !== undefined && pb.num !== undefined && pa.num !== pb.num) return false;
    return true;
  }
  return pa.rawNorm === pb.rawNorm;
}

export function normalizePeriodKey(raw: string | undefined): string {
  const p = parsePeriodTuple(raw);
  if (!p) return "";
  if (p.kind) return `${p.kind}${p.num ?? ""}_${p.year ?? ""}`;
  return p.rawNorm;
}

/**
 * Deterministic vertical footing & accounting-identity checks on extracted PDF tables (RT-01 & RT-12 hardened!).
 */
export function runPdfFootingAndIdentityChecks(pdf: PdfExtractionResult): FootingCheckResult[] {
  const checks: FootingCheckResult[] = [];

  for (const table of pdf.tables) {
    const colIndices = new Set<number>();
    for (const row of table.rows) {
      for (const cell of row.cells) colIndices.add(cell.colIndex);
    }

    for (const colIdx of colIndices) {
      const accum: PdfNumericCell[] = [];
      for (const row of table.rows) {
        const cell = row.cells.find((c) => c.colIndex === colIdx);
        if (!cell) continue;
        if (cell.parsed.isPercent || cell.parsed.isBps) continue;

        if (row.isSubtotal || row.isTotal) {
          if (accum.length >= 2) {
            let sumIv: RoundingInterval = accum[0]!.parsed.interval;
            for (let k = 1; k < accum.length; k++) {
              sumIv = addIntervals(sumIv, accum[k]!.parsed.interval);
            }

            const overlaps = intervalsIntersect(sumIv, cell.parsed.interval);
            const gap = intervalGap(sumIv, cell.parsed.interval);
            const isBoundaryOnly = !overlaps && gap === 0n;
            const colLabel = cell.colHeader ? ` (${cell.colHeader})` : "";
            const footId = `FOOT-${stableHash8(`V|${table.id}|${row.rowIndex}|${colIdx}|${normalizeFinancialLabel(row.label)}`)}`;

            checks.push({
              id: footId,
              severity: overlaps ? "GREEN" : isBoundaryOnly ? "AMBER" : "RED",
              kind: "VERTICAL_FOOTING",
              page: table.page,
              tableId: table.id,
              title: `${table.title}: "${row.label}"${colLabel} vertical footing (${accum.length} line items)`,
              reportedTotalMicro: cell.parsed.valueMicro,
              computedInterval: sumIv,
              outsideRoundingMicro: gap,
              proofSummary: overlaps
                ? `FOOTS OK: Reported ${cell.rawText} ∈ [${formatMicroMoney(sumIv.lo)}, ${formatMicroMoney(sumIv.hi)}] ✓`
                : isBoundaryOnly
                  ? `TIE-BREAK BOUNDARY: Reported ${cell.rawText} touches open bound of sum [${formatMicroMoney(sumIv.lo)}, ${formatMicroMoney(sumIv.hi)}] (> $0; check rounding mode)`
                  : `FOOTING BREAK: Reported ${cell.rawText} vs sum [${formatMicroMoney(sumIv.lo)}, ${formatMicroMoney(sumIv.hi)}] (off by ≥${formatMicroMoney(gap)})`,
              bbox: cell.bbox,
            });
          }

          // RT-01: ALWAYS clear accum on subtotal/total regardless of accum.length;
          // re-seed ONLY for intermediate subtotals (not grand totals!).
          accum.length = 0;
          if (row.isSubtotal && !row.isTotal) {
            accum.push(cell);
          }
        } else {
          accum.push(cell);
        }
      }
    }
  }

  // 1b. Horizontal Cross-Footing (v1.3.0 hardened against RT3-01 & RT3-02!)
  // Verifies additive partitions ONLY:
  //  - If right-edge total is `FY YYYY` / `Full Year` / `Annual`: accepts ONLY exact 4-quarter `Q1..Q4`
  //    or 2-half `H1+H2` partitions of the SAME year (never mixes years, never sums 2023+2024, never double-counts H1!)
  //  - If right-edge total is `Total`: accepts segment/region/entity columns (rejecting mixed FY/period columns!).
  const HORIZ_FY_HDR_RE = /^(?:fy\s*'?\d{2,4}|full\s*year|annual)$/i;
  const HORIZ_TOTAL_HDR_RE = /^total$/i;
  const HORIZ_YTD_HDR_RE = /^ytd(?:\s*'?\d{2,4})?$/i;
  const NON_ADDITIVE_ROW_RE =
    /(?:%|\b(?:margin|retention|nrr|ndr|eps|per\s+share|ratio|rate|percent|pct|bps|arr|mrr|headcount|employees|customers|cash|receivable|inventory|prepaid|property|equipment|goodwill|intangible|deferred\s+revenue|payable|debt|borrowing|lease|assets|liabilities|equity|working\s+capital|growth|multiple|price|yield|shares)\b)/i;

  for (const table of pdf.tables) {
    // Skip balance sheets completely for horizontal flow summation!
    if (/\bbalance\s+sheet/i.test(table.title)) continue;

    const headerByCol = new Map<number, string>();
    for (const row of table.rows) {
      for (const cell of row.cells) {
        if (!headerByCol.has(cell.colIndex) && cell.colHeader) {
          headerByCol.set(cell.colIndex, cell.colHeader.trim());
        }
      }
    }
    const sortedCols = [...headerByCol.keys()].sort((a, b) => a - b);
    if (sortedCols.length < 3) continue;
    const lastCol = sortedCols[sortedCols.length - 1]!;
    const lastHdr = headerByCol.get(lastCol) ?? "";
    const lastParsed = parsePeriodTuple(lastHdr);

    let componentCols: number[] = [];
    const candidateCols = sortedCols.slice(0, -1).filter((c) => {
      const h = headerByCol.get(c) ?? "";
      return !/(?:%|yoy|qoq|var|diff|change|notes?|total|full\s*year|annual|ytd)/i.test(h);
    });

    if (HORIZ_FY_HDR_RE.test(lastHdr)) {
      // Must be a clean same-year additive partition: either Q1+Q2+Q3+Q4 OR H1+H2!
      const qCols: Array<{ col: number; num: number }> = [];
      const hCols: Array<{ col: number; num: number }> = [];
      for (const c of candidateCols) {
        const p = parsePeriodTuple(headerByCol.get(c));
        if (!p) continue;
        if (lastParsed?.year !== undefined && p.year !== undefined && p.year !== lastParsed.year) continue;
        if (p.kind === "Q" && p.num !== undefined) qCols.push({ col: c, num: p.num });
        else if (p.kind === "H" && p.num !== undefined) hCols.push({ col: c, num: p.num });
      }
      const qSet = new Set(qCols.map((q) => q.num));
      const hSet = new Set(hCols.map((h) => h.num));
      if (qSet.size === 4 && qCols.length === 4) {
        componentCols = qCols.map((q) => q.col);
      } else if (hSet.size === 2 && hCols.length === 2 && qCols.length === 0) {
        componentCols = hCols.map((h) => h.col);
      }
    } else if (HORIZ_YTD_HDR_RE.test(lastHdr)) {
      const qCols: Array<{ col: number; num: number }> = [];
      for (const c of candidateCols) {
        const p = parsePeriodTuple(headerByCol.get(c));
        if (!p || p.kind !== "Q" || p.num === undefined) continue;
        if (lastParsed?.year !== undefined && p.year !== undefined && p.year !== lastParsed.year) continue;
        qCols.push({ col: c, num: p.num });
      }
      const nums = qCols.map((q) => q.num).sort((a, b) => a - b);
      // Must be contiguous prefix starting from Q1 (e.g., Q1+Q2 or Q1+Q2+Q3)
      if (nums.length >= 2 && nums.every((n, idx) => n === idx + 1)) {
        componentCols = qCols.map((q) => q.col);
      }
    } else if (HORIZ_TOTAL_HDR_RE.test(lastHdr)) {
      // Total over segment/region/entity columns OR uniform same-year quarters (NEVER mixed FY + Q!)
      const parsedAll = candidateCols.map((c) => ({ col: c, p: parsePeriodTuple(headerByCol.get(c)) }));
      const hasFyOrBareYear = parsedAll.some(({ p }) => p?.kind === "FY" || (p?.year !== undefined && !p.kind));
      const hasH = parsedAll.some(({ p }) => p?.kind === "H");
      const hasQ = parsedAll.some(({ p }) => p?.kind === "Q");
      if (!hasFyOrBareYear && !(hasH && hasQ)) {
        // Ensure all dated columns share the same year if years are present
        const years = new Set(parsedAll.map(({ p }) => p?.year).filter((y): y is number => y !== undefined));
        if (years.size <= 1) {
          componentCols = candidateCols;
        }
      }
    }

    if (componentCols.length < 2) continue;

    for (const row of table.rows) {
      if (NON_ADDITIVE_ROW_RE.test(row.label)) continue;
      const totalCell = row.cells.find((c) => c.colIndex === lastCol);
      if (!totalCell || totalCell.parsed.isPercent || totalCell.parsed.isBps) continue;
      const compCells = componentCols
        .map((ci) => row.cells.find((c) => c.colIndex === ci))
        .filter((c): c is PdfNumericCell => Boolean(c && !c.parsed.isPercent && !c.parsed.isBps));
      if (compCells.length !== componentCols.length) continue;

      let sumIv: RoundingInterval = compCells[0]!.parsed.interval;
      for (let k = 1; k < compCells.length; k++) {
        sumIv = addIntervals(sumIv, compCells[k]!.parsed.interval);
      }
      const overlaps = intervalsIntersect(sumIv, totalCell.parsed.interval);
      const gap = intervalGap(sumIv, totalCell.parsed.interval);
      const isBoundary = !overlaps && gap === 0n;
      const hId = `FOOT-${stableHash8(`H|${table.id}|${row.rowIndex}|${lastCol}|${normalizeFinancialLabel(row.label)}`)}`;

      checks.push({
        id: hId,
        severity: overlaps ? "GREEN" : isBoundary ? "AMBER" : "RED",
        kind: "HORIZONTAL_CROSSFOOT",
        page: table.page,
        tableId: table.id,
        title: `${table.title}: "${row.label}" horizontal crossfoot (${compCells.length} cols → ${lastHdr})`,
        reportedTotalMicro: totalCell.parsed.valueMicro,
        computedInterval: sumIv,
        outsideRoundingMicro: gap,
        proofSummary: overlaps
          ? `CROSSFOOTS OK: ${lastHdr} ${totalCell.rawText} ∈ [${formatMicroMoney(sumIv.lo)}, ${formatMicroMoney(sumIv.hi)}] ✓`
          : isBoundary
            ? `TIE-BREAK BOUNDARY: ${lastHdr} ${totalCell.rawText} touches open bound of row sum (> $0)`
            : `CROSSFOOT BREAK: ${lastHdr} ${totalCell.rawText} ≠ row sum [${formatMicroMoney(sumIv.lo)}, ${formatMicroMoney(sumIv.hi)}] (off by ≥${formatMicroMoney(gap)})`,
        bbox: totalCell.bbox,
      });
    }
  }

  // RT2-16: Check Balance Sheet & Income Statement identities across EVERY column/period
  // (using `periodsCompatible` so both multi-column comparative statements AND split-section
  // statements where the Liabilities section omits a repeated header work cleanly!).
  const assetsCells = pdf.allNumericCells.filter((c) => canonicalConceptForLabel(c.rowLabel) === "total_assets");
  const liabEqCells = pdf.allNumericCells.filter((c) => canonicalConceptForLabel(c.rowLabel) === "total_liab_equity");
  const liabCells = pdf.allNumericCells.filter((c) => canonicalConceptForLabel(c.rowLabel) === "total_liabilities");
  const eqCells = pdf.allNumericCells.filter((c) => canonicalConceptForLabel(c.rowLabel) === "total_equity");

  const seenBs = new Set<string>();
  for (const assets of assetsCells) {
    const pk = normalizePeriodKey(assets.colHeader) || `col${assets.colIndex}`;
    const pSuffix = assets.colHeader && !/^col\d+$/i.test(assets.colHeader) ? ` (${assets.colHeader})` : "";
    const pickMatch = (pool: PdfNumericCell[]): PdfNumericCell | undefined =>
      pool.find((c) => periodsCompatible(assets.colHeader, c.colHeader) && normalizePeriodKey(c.colHeader) === normalizePeriodKey(assets.colHeader)) ??
      pool.find((c) => periodsCompatible(assets.colHeader, c.colHeader) && c.colIndex === assets.colIndex) ??
      pool.find((c) => periodsCompatible(assets.colHeader, c.colHeader));

    const liabEq = pickMatch(liabEqCells);
    if (liabEq) {
      const key = `BS1|${pk}|${assets.id}|${liabEq.id}`;
      if (seenBs.has(key)) continue;
      seenBs.add(key);
      const ok = intervalsIntersect(assets.parsed.interval, liabEq.parsed.interval);
      const gap = intervalGap(assets.parsed.interval, liabEq.parsed.interval);
      const isBoundary = !ok && gap === 0n;
      checks.push({
        id: `FOOT-${stableHash8(key)}`,
        severity: ok ? "GREEN" : isBoundary ? "AMBER" : "RED",
        kind: "BALANCE_SHEET_IDENTITY",
        page: assets.page,
        title: `Balance Sheet Identity${pSuffix}: Total Assets = Total Liabilities & Equity`,
        reportedTotalMicro: assets.parsed.valueMicro,
        computedInterval: liabEq.parsed.interval,
        outsideRoundingMicro: gap,
        proofSummary: ok
          ? `BALANCES: Assets ${assets.rawText} = L+E ${liabEq.rawText} ✓`
          : isBoundary
            ? `TIE-BREAK BOUNDARY: Assets ${assets.rawText} touches open bound of L+E ${liabEq.rawText} (> $0)`
            : `BALANCE SHEET BREAK: Assets ${assets.rawText} ≠ L+E ${liabEq.rawText} (off by ≥${formatMicroMoney(gap)})`,
        bbox: assets.bbox,
      });
      continue;
    }

    const liab = pickMatch(liabCells);
    const eq = pickMatch(eqCells);
    if (liab && eq && periodsCompatible(liab.colHeader, eq.colHeader)) {
      const key = `BS2|${pk}|${assets.id}|${liab.id}|${eq.id}`;
      if (seenBs.has(key)) continue;
      seenBs.add(key);
      const sumLE = addIntervals(liab.parsed.interval, eq.parsed.interval);
      const ok = intervalsIntersect(assets.parsed.interval, sumLE);
      const gap = intervalGap(assets.parsed.interval, sumLE);
      const isBoundary = !ok && gap === 0n;
      checks.push({
        id: `FOOT-${stableHash8(key)}`,
        severity: ok ? "GREEN" : isBoundary ? "AMBER" : "RED",
        kind: "BALANCE_SHEET_IDENTITY",
        page: assets.page,
        title: `Balance Sheet Identity${pSuffix}: Total Assets = Liabilities + Equity`,
        reportedTotalMicro: assets.parsed.valueMicro,
        computedInterval: sumLE,
        outsideRoundingMicro: gap,
        proofSummary: ok
          ? `BALANCES: Assets ${assets.rawText} = ${liab.rawText} + ${eq.rawText} ✓`
          : isBoundary
            ? `TIE-BREAK BOUNDARY: Assets ${assets.rawText} touches open bound of L+E sum (> $0)`
            : `BALANCE SHEET BREAK: Assets ${assets.rawText} ≠ L+E sum (off by ≥${formatMicroMoney(gap)})`,
        bbox: assets.bbox,
      });
    }
  }

  // 3. Income Statement Identity: Gross Profit = Revenue − COGS (per column/period!)
  const gpCells = pdf.allNumericCells.filter((c) => canonicalConceptForLabel(c.rowLabel) === "gross_profit");
  const revCells = pdf.allNumericCells.filter((c) => canonicalConceptForLabel(c.rowLabel) === "revenue");
  const cogsCells = pdf.allNumericCells.filter((c) => canonicalConceptForLabel(c.rowLabel) === "cogs");
  const seenIs = new Set<string>();
  for (const gp of gpCells) {
    const pk = normalizePeriodKey(gp.colHeader) || `col${gp.colIndex}`;
    const pSuffix = gp.colHeader && !/^col\d+$/i.test(gp.colHeader) ? ` (${gp.colHeader})` : "";
    const pickIsMatch = (pool: PdfNumericCell[]): PdfNumericCell | undefined =>
      pool.find((c) => c.page === gp.page && periodsCompatible(gp.colHeader, c.colHeader) && normalizePeriodKey(c.colHeader) === normalizePeriodKey(gp.colHeader)) ??
      pool.find((c) => periodsCompatible(gp.colHeader, c.colHeader) && c.colIndex === gp.colIndex) ??
      pool.find((c) => periodsCompatible(gp.colHeader, c.colHeader));

    const rev = pickIsMatch(revCells);
    const cogs = pickIsMatch(cogsCells);
    if (rev && cogs && periodsCompatible(rev.colHeader, cogs.colHeader)) {
      const key = `IS|${pk}|${gp.id}|${rev.id}|${cogs.id}`;
      if (seenIs.has(key)) continue;
      seenIs.add(key);
      const expectedGp =
        cogs.parsed.valueMicro >= 0n
          ? subIntervals(rev.parsed.interval, cogs.parsed.interval)
          : addIntervals(rev.parsed.interval, cogs.parsed.interval);
      const ok = intervalsIntersect(expectedGp, gp.parsed.interval);
      const gap = intervalGap(expectedGp, gp.parsed.interval);
      const isBoundary = !ok && gap === 0n;
      checks.push({
        id: `FOOT-${stableHash8(key)}`,
        severity: ok ? "GREEN" : isBoundary ? "AMBER" : "RED",
        kind: "INCOME_STATEMENT_IDENTITY",
        page: gp.page,
        title: `Income Statement Identity${pSuffix}: Gross Profit = Revenue − COGS`,
        reportedTotalMicro: gp.parsed.valueMicro,
        computedInterval: expectedGp,
        outsideRoundingMicro: gap,
        proofSummary: ok
          ? `TIES: Gross Profit ${gp.rawText} = Revenue − COGS ✓`
          : isBoundary
            ? `TIE-BREAK BOUNDARY: Gross Profit ${gp.rawText} touches open bound of Revenue − COGS (> $0)`
            : `INCOME STATEMENT BREAK: Gross Profit ${gp.rawText} vs expected (off by ≥${formatMicroMoney(gap)})`,
        bbox: gp.bbox,
      });
    }
  }

  // 4. Cash Flow Statement Identity (v1.3.0 hardened against RT3-03, RT3-04, RT3-05!)
  // Scoped strictly to same table/page so Cash Flow checks NEVER collide with Page 1 Balance Sheet Cash;
  // respects `"used in"` / `"decrease in"` unsigned-positive sign convention AND optional FX translation line!
  const cellTableId = new Map<string, string>();
  for (const t of pdf.tables) {
    for (const r of t.rows) {
      for (const c of r.cells) cellTableId.set(c.id, t.id);
    }
  }
  const signedFlowInterval = (cell: PdfNumericCell): RoundingInterval => {
    const lbl = cell.rowLabel.toLowerCase();
    const explicitlyOutflow =
      (/\bused\s+in\b/.test(lbl) && !/\bprovided\s+by\b/.test(lbl)) ||
      (/\bdecrease\s+in\b/.test(lbl) && !/\bincrease\b/.test(lbl));
    if (explicitlyOutflow && cell.parsed.valueMicro > 0n) {
      return {
        lo: -cell.parsed.interval.hi,
        hi: -cell.parsed.interval.lo,
        loInclusive: cell.parsed.interval.hiInclusive,
        hiInclusive: cell.parsed.interval.loInclusive,
      };
    }
    return cell.parsed.interval;
  };

  const opCfCells = pdf.allNumericCells.filter((c) => canonicalConceptForLabel(c.rowLabel) === "operating_cf");
  const invCfCells = pdf.allNumericCells.filter((c) => canonicalConceptForLabel(c.rowLabel) === "investing_cf");
  const finCfCells = pdf.allNumericCells.filter((c) => canonicalConceptForLabel(c.rowLabel) === "financing_cf");
  const fxCfCells = pdf.allNumericCells.filter((c) => canonicalConceptForLabel(c.rowLabel) === "fx_cash_effect");
  const netChgCells = pdf.allNumericCells.filter((c) => canonicalConceptForLabel(c.rowLabel) === "net_change_cash");
  const begCashCells = pdf.allNumericCells.filter((c) => canonicalConceptForLabel(c.rowLabel) === "beginning_cash");
  const endCashOnlyCells = pdf.allNumericCells.filter((c) => canonicalConceptForLabel(c.rowLabel) === "ending_cash");
  const seenCf = new Set<string>();

  const pickSameScope = (anchor: PdfNumericCell, pool: PdfNumericCell[]): PdfNumericCell | undefined => {
    const anchorTid = cellTableId.get(anchor.id);
    const anchorPk = normalizePeriodKey(anchor.colHeader);
    // 1. Exact same table AND exact same period/column
    if (anchorTid) {
      const hit =
        pool.find((c) => cellTableId.get(c.id) === anchorTid && anchorPk !== "" && normalizePeriodKey(c.colHeader) === anchorPk) ??
        pool.find((c) => cellTableId.get(c.id) === anchorTid && c.colIndex === anchor.colIndex && periodsCompatible(anchor.colHeader, c.colHeader));
      if (hit) return hit;
    }
    // 2. Same page AND exact same period/column (never cross-page into Page 1 Balance Sheet!)
    return (
      pool.find((c) => c.page === anchor.page && anchorPk !== "" && normalizePeriodKey(c.colHeader) === anchorPk) ??
      pool.find((c) => c.page === anchor.page && c.colIndex === anchor.colIndex && periodsCompatible(anchor.colHeader, c.colHeader))
    );
  };

  for (const op of opCfCells) {
    const pk = normalizePeriodKey(op.colHeader) || `col${op.colIndex}`;
    const pSuffix = op.colHeader && !/^col\d+$/i.test(op.colHeader) ? ` (${op.colHeader})` : "";

    const inv = pickSameScope(op, invCfCells);
    const fin = pickSameScope(op, finCfCells);
    const netChg = pickSameScope(op, netChgCells);
    const fx = pickSameScope(op, fxCfCells);
    if (inv && fin && netChg) {
      const key = `CF1|${pk}|${op.id}|${inv.id}|${fin.id}|${netChg.id}`;
      if (!seenCf.has(key)) {
        seenCf.add(key);
        let sumCf = addIntervals(
          addIntervals(signedFlowInterval(op), signedFlowInterval(inv)),
          signedFlowInterval(fin),
        );
        if (fx) sumCf = addIntervals(sumCf, signedFlowInterval(fx));
        const netIv = signedFlowInterval(netChg);
        const ok = intervalsIntersect(sumCf, netIv);
        const gap = intervalGap(sumCf, netIv);
        const isBoundary = !ok && gap === 0n;
        checks.push({
          id: `FOOT-${stableHash8(key)}`,
          severity: ok ? "GREEN" : isBoundary ? "AMBER" : "RED",
          kind: "CASH_FLOW_TIE",
          page: netChg.page,
          title: `Cash Flow Identity${pSuffix}: Operating + Investing + Financing${fx ? " + FX" : ""} = Net Change in Cash`,
          reportedTotalMicro: netChg.parsed.valueMicro,
          computedInterval: sumCf,
          outsideRoundingMicro: gap,
          proofSummary: ok
            ? `CF TIES: ${op.rawText} + ${inv.rawText} + ${fin.rawText}${fx ? ` + ${fx.rawText}` : ""} = ${netChg.rawText} ✓`
            : isBoundary
              ? `TIE-BREAK BOUNDARY: Net Change in Cash ${netChg.rawText} touches open bound of CF sum (> $0)`
              : `CASH FLOW BREAK: Net Change in Cash ${netChg.rawText} ≠ Operating + Investing + Financing${fx ? " + FX" : ""} (off by ≥${formatMicroMoney(gap)})`,
          bbox: netChg.bbox,
        });
      }
    }
  }

  for (const beg of begCashCells) {
    const pk = normalizePeriodKey(beg.colHeader) || `col${beg.colIndex}`;
    const pSuffix = beg.colHeader && !/^col\d+$/i.test(beg.colHeader) ? ` (${beg.colHeader})` : "";
    const netChg = pickSameScope(beg, netChgCells);
    // RT3-05: Only match explicit `ending_cash` cells in the SAME table/page (never collide with Balance Sheet "Cash and cash equivalents"!)
    const endC = pickSameScope(beg, endCashOnlyCells);
    if (netChg && endC) {
      const key = `CF2|${pk}|${beg.id}|${netChg.id}|${endC.id}`;
      if (!seenCf.has(key)) {
        seenCf.add(key);
        const expectedEnd = addIntervals(beg.parsed.interval, signedFlowInterval(netChg));
        const ok = intervalsIntersect(expectedEnd, endC.parsed.interval);
        const gap = intervalGap(expectedEnd, endC.parsed.interval);
        const isBoundary = !ok && gap === 0n;
        checks.push({
          id: `FOOT-${stableHash8(key)}`,
          severity: ok ? "GREEN" : isBoundary ? "AMBER" : "RED",
          kind: "CASH_FLOW_TIE",
          page: endC.page,
          title: `Cash Rollforward${pSuffix}: Beginning Cash + Net Change = Ending Cash`,
          reportedTotalMicro: endC.parsed.valueMicro,
          computedInterval: expectedEnd,
          outsideRoundingMicro: gap,
          proofSummary: ok
            ? `CASH ROLLFORWARD OK: ${beg.rawText} + ${netChg.rawText} = ${endC.rawText} ✓`
            : isBoundary
              ? `TIE-BREAK BOUNDARY: Ending Cash ${endC.rawText} touches open bound of rollforward (> $0)`
              : `CASH ROLLFORWARD BREAK: Ending Cash ${endC.rawText} ≠ Beginning + Net Change (off by ≥${formatMicroMoney(gap)})`,
          bbox: endC.bbox,
        });
      }
    }
  }

  return checks;
}

function collectExcelNumericCandidates(xlsx: XlsxWorkbookModel): XlsxCellModel[] {
  const out: XlsxCellModel[] = [];
  for (const sheet of xlsx.sheets) {
    if (sheet.hidden) continue;
    for (const cell of sheet.cells.values()) {
      if (cell.valueMicro !== undefined) {
        out.push(cell);
      }
    }
  }
  return out;
}

export function applyTableScaleOverrides(
  pdf: PdfExtractionResult,
  overrides: Record<string, bigint> | undefined,
  roundingMode: CrossfootAuditOptions["roundingMode"],
): PdfExtractionResult {
  if (!overrides || Object.keys(overrides).length === 0) return pdf;

  const updatedById = new Map<string, PdfNumericCell>();
  const newTables = pdf.tables.map((t) => {
    const overrideScale = overrides[t.id];
    if (overrideScale === undefined) {
      for (const r of t.rows) {
        for (const c of r.cells) updatedById.set(c.id, c);
      }
      return t;
    }
    const newRows = t.rows.map((r) => {
      const effectiveScale = r.rowScaleOverride ?? overrideScale;
      const newCells = r.cells.map((c) => {
        if (c.scaleSource === "suffix" || c.parsed.isPercent || c.parsed.isBps) {
          updatedById.set(c.id, c);
          return c;
        }
        const reparsed = parseFinancialNumber(c.rawText, {
          locale: pdf.detectedLocale,
          bannerScale: effectiveScale,
          roundingMode,
        });
        if (!reparsed) {
          updatedById.set(c.id, c);
          return c;
        }
        const updated: PdfNumericCell = {
          ...c,
          parsed: reparsed,
          appliedScale: effectiveScale,
          scaleSource: r.rowScaleOverride ? "row_override" : "banner",
        };
        updatedById.set(c.id, updated);
        return updated;
      });
      return { ...r, cells: newCells };
    });
    return { ...t, bannerScale: overrideScale, rows: newRows };
  });

  // RT2-02: Preserve ALL cells from `pdf.allNumericCells` in original order, including orphan non-table cells!
  const newAllCells = pdf.allNumericCells.map((c) => updatedById.get(c.id) ?? c);

  return {
    ...pdf,
    tables: newTables,
    allNumericCells: newAllCells,
  };
}

export function runCrossfootAudit(
  rawPdf: PdfExtractionResult,
  xlsx: XlsxWorkbookModel,
  opts: CrossfootAuditOptions = {},
): CrossfootReport {
  const startMs = performance.now();
  const roundingMode = opts.roundingMode ?? "half-away-from-zero";
  const materialityMicro = opts.materialityMicro ?? 0n;
  const pdf = applyTableScaleOverrides(rawPdf, opts.tableScaleOverrides, roundingMode);
  const materialityBps =
    typeof opts.materialityBps === "number" && Number.isFinite(opts.materialityBps) && opts.materialityBps > 0
      ? Math.min(10_000, Math.round(opts.materialityBps))
      : 0;

  const excelCells = collectExcelNumericCandidates(xlsx);
  const excelByKey = new Map<string, XlsxCellModel>();
  for (const c of excelCells) {
    excelByKey.set(`${c.sheet}!${c.address.toUpperCase()}`, c);
  }

  const tieOuts: TieOutResult[] = [];
  const usedIds = new Map<string, number>();

  function allocateStableId(prefix: string, seed: string): string {
    const base = `${prefix}-${stableHash8(seed)}`;
    const prev = usedIds.get(base) ?? 0;
    usedIds.set(base, prev + 1);
    return prev === 0 ? base : `${base}-${prev + 1}`;
  }

  function buildTieOut(
    item: {
      stableId: string;
      label: string;
      period?: string;
      pdfPage: number;
      pdfRaw: string;
      pdfBBox: PdfNumericCell["bbox"];
      parsed: PdfNumericCell["parsed"];
      scale: bigint;
    },
    excelCell: XlsxCellModel | undefined,
    matchMethod: TieOutResult["matchMethod"],
  ): TieOutResult {
    if (!excelCell || excelCell.valueMicro === undefined) {
      return {
        id: item.stableId,
        severity: "AMBER",
        classification: "UNMATCHED_PDF",
        matchMethod: "UNMATCHED",
        label: item.label,
        period: item.period,
        pdfPage: item.pdfPage,
        pdfRaw: item.pdfRaw,
        pdfBBox: item.pdfBBox,
        pdfValueMicro: item.parsed.valueMicro,
        pdfInterval: item.parsed.interval,
        pdfScale: item.scale,
        proofSummary: `UNMATCHED: No matching Excel cell found for "${item.label}" (${item.pdfRaw})`,
        explanation: `Use Drag-to-Snip to link this PDF figure to its source cell in Excel and save a Mapping Recipe.`,
      };
    }

    // RT10-02: Preserve exact XBRL scale/decimals interval when flagged instead of reparsing display string!
    const reparsed = item.parsed.preserveExactInterval
      ? item.parsed
      : (parseFinancialNumber(item.pdfRaw, {
          locale: pdf.detectedLocale,
          bannerScale: item.scale,
          roundingMode,
        }) ?? item.parsed);

    const res = classifyPdfVsExcel({
      pdf: reparsed,
      excelMicro: excelCell.valueMicro,
      excelIsPercentFmt: excelCell.isPercentFmt,
      materialityMicro,
      materialityBps,
    });

    return {
      id: item.stableId,
      severity: res.severity,
      classification: res.classification,
      matchMethod,
      label: item.label,
      period: item.period,
      pdfPage: item.pdfPage,
      pdfRaw: item.pdfRaw,
      pdfBBox: item.pdfBBox,
      pdfValueMicro: reparsed.valueMicro,
      pdfInterval: reparsed.interval,
      pdfScale: item.scale,
      excelSheet: excelCell.sheet,
      excelAddress: excelCell.address,
      excelFormula: excelCell.formula,
      excelRowLabel: excelCell.rowLabel,
      excelValueMicro: excelCell.valueMicro,
      deltaMicro: res.deltaMicro,
      outsideRoundingMicro: res.outsideRoundingMicro,
      deltaBps: res.deltaBps,
      proofSummary: res.proofSummary,
      explanation: res.explanation,
    };
  }

  /**
   * RT-12: For unperioded executive headlines (`!hasPeriod`), ALWAYS prioritize the rightmost/latest
   * period column FIRST so a stale Q1 number never masks a real Q4 headline break!
   */
  function rankCandidateCells(candidates: XlsxCellModel[], pdfValMicro: bigint, hasPeriod: boolean): XlsxCellModel[] {
    return [...candidates].sort((a, b) => {
      if (!hasPeriod && a.col !== b.col) {
        return b.col - a.col;
      }
      const av = a.valueMicro ?? 0n;
      const bv = b.valueMicro ?? 0n;
      const isScaleHit = (v: bigint) =>
        v === pdfValMicro ||
        v * 1000n === pdfValMicro ||
        v * 1_000_000n === pdfValMicro ||
        pdfValMicro * 1000n === v ||
        pdfValMicro * 1_000_000n === v;
      const aHit = isScaleHit(av) ? 0 : 1;
      const bHit = isScaleHit(bv) ? 0 : 1;
      if (aHit !== bHit) return aHit - bHit;

      const da = absBigInt(av - pdfValMicro);
      const db = absBigInt(bv - pdfValMicro);
      return da < db ? -1 : da > db ? 1 : b.col - a.col;
    });
  }

  function findBestExcelMatch(
    label: string,
    period: string | undefined,
    pdfValMicro: bigint,
  ): { cell?: XlsxCellModel; method: TieOutResult["matchMethod"] } {
    const normLabel = normalizeFinancialLabel(label);
    const normPeriod = normalizePeriodKey(period);
    const hasPeriod = Boolean(normPeriod);

    if (opts.recipe) {
      const rec = opts.recipe.entries.find(
        (e) =>
          e.pdfLabelNormalized === normLabel &&
          (!e.pdfPeriodNormalized || normalizePeriodKey(e.pdfPeriodNormalized) === normPeriod),
      );
      if (rec) {
        const hit = excelByKey.get(`${rec.excelSheet}!${rec.excelAddress.toUpperCase()}`);
        if (hit) return { cell: hit, method: "MAPPING_RECIPE" };
      }
    }

    const exactMatches = excelCells.filter(
      (c) =>
        c.rowLabel &&
        normalizeFinancialLabel(c.rowLabel) === normLabel &&
        periodsCompatible(period, c.colHeader),
    );
    if (exactMatches.length > 0) {
      return { cell: rankCandidateCells(exactMatches, pdfValMicro, hasPeriod)[0], method: "EXACT_LABEL" };
    }

    const pdfConcept = canonicalConceptForLabel(label);
    if (pdfConcept) {
      const synMatches = excelCells.filter(
        (c) =>
          c.rowLabel &&
          canonicalConceptForLabel(c.rowLabel) === pdfConcept &&
          periodsCompatible(period, c.colHeader),
      );
      if (synMatches.length > 0) {
        return { cell: rankCandidateCells(synMatches, pdfValMicro, hasPeriod)[0], method: "SYNONYM" };
      }
    }

    // RT-12: Token-overlap fallback ranks by (tokenScore desc, latest column desc, numeric proximity asc)!
    const pdfTokens = new Set(normLabel.split(" ").filter((t) => t.length >= 3));
    if (pdfTokens.size > 0) {
      const scored: Array<{ cell: XlsxCellModel; score: number }> = [];
      for (const c of excelCells) {
        if (!c.rowLabel || !periodsCompatible(period, c.colHeader)) continue;
        const cTokens = normalizeFinancialLabel(c.rowLabel).split(" ").filter((t) => t.length >= 3);
        const overlap = cTokens.filter((t) => pdfTokens.has(t)).length;
        const score = overlap / Math.max(pdfTokens.size, cTokens.length || 1);
        if (score >= 0.5) scored.push({ cell: c, score });
      }
      if (scored.length > 0) {
        scored.sort((a, b) => {
          if (b.score !== a.score) return b.score - a.score;
          if (!hasPeriod && a.cell.col !== b.cell.col) return b.cell.col - a.cell.col;
          const da = absBigInt((a.cell.valueMicro ?? 0n) - pdfValMicro);
          const db = absBigInt((b.cell.valueMicro ?? 0n) - pdfValMicro);
          return da < db ? -1 : da > db ? 1 : 0;
        });
        return { cell: scored[0]!.cell, method: "NUMERIC_FINGERPRINT" };
      }
    }

    return { method: "UNMATCHED" };
  }

  for (const snip of opts.manualSnips ?? []) {
    const parsed = parseFinancialNumber(snip.pdfRaw, {
      locale: pdf.detectedLocale,
      bannerScale: snip.pdfScale ?? 1n,
      roundingMode,
    });
    if (!parsed) continue;
    const targetCell = excelByKey.get(`${snip.excelSheet}!${snip.excelAddress.toUpperCase()}`);
    // RT2-01: Dedicated `SNIP-*` IDs NEVER collide with or shift existing `TIE-*` IDs!
    const stableId = allocateStableId(
      "SNIP",
      `${snip.id}|${snip.pdfPage}|${snip.excelSheet}|${snip.excelAddress.toUpperCase()}|${snip.pdfRaw}`,
    );
    tieOuts.push(
      buildTieOut(
        {
          stableId,
          label: snip.label,
          pdfPage: snip.pdfPage,
          pdfRaw: snip.pdfRaw,
          pdfBBox: snip.pdfBBox,
          parsed,
          scale: snip.pdfScale ?? 1n,
        },
        targetCell,
        "MANUAL_SNIP",
      ),
    );
  }

  for (const claim of pdf.narrativeClaims) {
    // RT2-20: Extract inline period from narrative claim context/label instead of always passing `undefined`!
    const inferredPeriod = extractInlinePeriod(`${claim.label} ${claim.contextSnippet}`);
    const { cell, method } = findBestExcelMatch(claim.label, inferredPeriod, claim.parsed.valueMicro);
    const stableId = allocateStableId(
      "TIE",
      `NARR|${claim.page}|${normalizeFinancialLabel(claim.label)}|${claim.rawText}|${Math.round(claim.bbox.x)}|${Math.round(claim.bbox.y)}`,
    );
    tieOuts.push(
      buildTieOut(
        {
          stableId,
          label: claim.label,
          period: inferredPeriod,
          pdfPage: claim.page,
          pdfRaw: claim.rawText,
          pdfBBox: claim.bbox,
          parsed: claim.parsed,
          scale: claim.parsed.scaleMultiplier,
        },
        cell,
        method,
      ),
    );
  }

  for (const cell of pdf.allNumericCells) {
    const { cell: excelCell, method } = findBestExcelMatch(
      cell.rowLabel,
      cell.colHeader,
      cell.parsed.valueMicro,
    );
    const stableId = allocateStableId(
      "TIE",
      `CELL|${cell.page}|${normalizeFinancialLabel(cell.rowLabel)}|${normalizePeriodKey(cell.colHeader)}|${cell.rawText}|${Math.round(cell.bbox.x)}|${Math.round(cell.bbox.y)}`,
    );
    tieOuts.push(
      buildTieOut(
        {
          stableId,
          label: cell.rowLabel,
          period: cell.colHeader,
          pdfPage: cell.page,
          pdfRaw: cell.rawText,
          pdfBBox: cell.bbox,
          parsed: cell.parsed,
          scale: cell.appliedScale,
        },
        excelCell,
        method,
      ),
    );
  }

  const footingChecks = runPdfFootingAndIdentityChecks(pdf);
  const xlsxFindings = xlsx.structuralFindings;

  const sevRank = { RED: 0, AMBER: 1, GREEN: 2 };
  tieOuts.sort((a, b) => sevRank[a.severity] - sevRank[b.severity]);

  let redBreaks = 0;
  let amberReviews = 0;
  let greenVerified = 0;
  let roundingCompatibleCount = 0;
  let totalMaterialVarianceMicro = 0n;

  for (const t of tieOuts) {
    if (t.severity === "RED") {
      redBreaks++;
      if (t.outsideRoundingMicro) totalMaterialVarianceMicro += absBigInt(t.outsideRoundingMicro);
    } else if (t.severity === "AMBER") {
      amberReviews++;
    } else {
      greenVerified++;
      if (t.classification === "ROUNDING_PLAUSIBLE") roundingCompatibleCount++;
    }
  }

  let footingBreaks = 0;
  for (const f of footingChecks) {
    if (f.severity === "RED") {
      redBreaks++;
      footingBreaks++;
      totalMaterialVarianceMicro += absBigInt(f.outsideRoundingMicro);
    } else if (f.severity === "AMBER") {
      amberReviews++;
    } else if (f.severity === "GREEN") {
      greenVerified++;
    }
  }

  for (const x of xlsxFindings) {
    if (x.severity === "RED") redBreaks++;
    else amberReviews++;
  }

  const warnings = [...pdf.warnings, ...xlsx.warnings];
  if (pdf.isScannedOrLowText) {
    warnings.unshift(
      `SCANNED / LOW-TEXT PDF DETECTED on page(s) ${pdf.scannedPages.join(", ")}: automatic text extraction blocked from passing silently. Use Manual Drag-to-Snip to link figures.`,
    );
  }

  const elapsedMs = Math.max(0.1, Number((performance.now() - startMs).toFixed(2)));

  return {
    toolVersion: CROSSFOOT_VERSION,
    generatedAtIso: new Date().toISOString(),
    roundingMode,
    materialityMicro,
    materialityBps,
    pdfFileName: pdf.fileName,
    pdfSha256Hex: pdf.sha256Hex,
    xlsxFileName: xlsx.fileName,
    xlsxSha256Hex: xlsx.sha256Hex,
    isScannedPdf: pdf.isScannedOrLowText,
    scannedPages: pdf.scannedPages,
    engagement: opts.engagement,
    summary: {
      totalChecks: tieOuts.length + footingChecks.length + xlsxFindings.length,
      redBreaks,
      amberReviews,
      greenVerified,
      roundingCompatibleCount,
      xlsxStructuralIssues: xlsxFindings.length,
      footingBreaks,
      totalMaterialVarianceMicro,
    },
    tieOuts,
    footingChecks,
    xlsxFindings,
    signOffs: [],
    warnings,
    elapsedMs,
  };
}

export function computeRolloverDiff(
  prior: CrossfootReport,
  current: CrossfootReport,
): RolloverDiffResult {
  const items: RolloverDiffItem[] = [];

  const priorOverrides = new Set(
    prior.xlsxFindings
      .filter((f) => f.kind === "HARDCODED_OVERRIDE" || f.kind === "SKIPPED_TRAILING_ROW")
      .map((f) => `${f.sheet}!${f.address}`),
  );
  for (const cur of current.xlsxFindings) {
    const key = `${cur.sheet}!${cur.address}`;
    if (priorOverrides.has(key)) {
      items.push({
        label: `${key} (${cur.rowLabel})`,
        kind: "PERSISTENT_OVERRIDE",
        severity: "RED",
        priorSummary: `Flagged in prior pack (${cur.kind})`,
        currentSummary: `Still unfixed in current pack: ${cur.title}`,
      });
    }
  }

  const priorByKey = new Map<string, TieOutResult>();
  for (const t of prior.tieOuts) {
    priorByKey.set(`${normalizeFinancialLabel(t.label)}||${normalizePeriodKey(t.period)}`, t);
  }
  for (const cur of current.tieOuts) {
    const key = `${normalizeFinancialLabel(cur.label)}||${normalizePeriodKey(cur.period)}`;
    const prev = priorByKey.get(key);
    if (!prev) continue;

    if (prev.period && cur.period && periodsCompatible(prev.period, cur.period)) {
      if (prev.pdfValueMicro !== cur.pdfValueMicro) {
        items.push({
          label: `${cur.label} (${cur.period})`,
          kind: "PRIOR_RESTATED",
          severity: "AMBER",
          priorSummary: `Reported ${prev.pdfRaw} in prior pack`,
          currentSummary: `Quietly changed to ${cur.pdfRaw} in current pack (Δ ${formatMicroMoney(cur.pdfValueMicro - prev.pdfValueMicro)})`,
        });
      }
    }

    if (prev.severity === "GREEN" && cur.severity === "RED") {
      items.push({
        label: cur.label,
        kind: "NEW_BREAK",
        severity: "RED",
        priorSummary: `Tied clean (${prev.pdfRaw})`,
        currentSummary: cur.proofSummary,
      });
    } else if (prev.severity === "RED" && cur.severity === "GREEN") {
      items.push({
        label: cur.label,
        kind: "RESOLVED_BREAK",
        severity: "GREEN",
        priorSummary: prev.proofSummary,
        currentSummary: `Resolved (${cur.pdfRaw})`,
      });
    }
  }

  return {
    priorPackName: prior.pdfFileName,
    currentPackName: current.pdfFileName,
    items,
  };
}
