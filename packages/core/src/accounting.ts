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
  ["arr", ["annual recurring revenue", "ending arr", "total arr", "exit arr", "run rate arr", "arr"]],
  ["mrr", ["monthly recurring revenue", "ending mrr", "mrr"]],
  ["cogs", ["cost of goods sold", "cost of revenue", "cost of sales", "direct costs", "cogs"]],
  ["gross_margin", ["gross profit margin", "gross margin", "gm"]],
  ["gross_profit", ["gross profit", "gross income", "gross margin dollars"]],
  ["opex", ["total operating expenses", "operating expenses", "total opex", "opex"]],
  ["rd", ["research and development", "r and d", "product development"]],
  ["sm", ["sales and marketing", "s and m"]],
  ["ga", ["general and administrative", "g and a"]],
  ["operating_income", ["income from operations", "operating income", "operating profit", "operating loss", "ebit"]],
  ["ebitda", ["adjusted ebitda", "adj ebitda", "ebitda"]],
  ["net_income", ["net income", "net profit", "net earnings", "net loss"]],
  ["revenue", ["total net sales", "operating revenue", "total revenue", "net revenue", "revenue net", "net sales", "revenues", "revenue", "sales"]],
  ["cash", ["cash and cash equivalents", "cash at end of period", "ending cash balance", "ending cash", "cash balance", "total cash"]],
  ["operating_cf", ["net cash provided by operating activities", "operating cash flow", "cash from operations", "cfo"]],
  ["free_cash_flow", ["free cash flow", "fcf"]],
  ["eps_diluted", ["diluted earnings per share", "earnings per share diluted", "diluted eps", "eps diluted"]],
  ["burn", ["monthly burn", "cash burn", "net burn"]],
];

// Exclude rows with qualifying accounting modifiers from colliding with headline revenue/income concepts (RT-02!)
const REVENUE_EXCLUSION_RE = /\b(?:deferred|unearned|tax|payable|receivable|growth|warranty|carryforward|debit|credit|cost|retention|margin|per\s+share)\b/;
const INCOME_EXCLUSION_RE = /\b(?:tax|deferred|debit|credit|other\s+comprehensive)\b/;

export function normalizeFinancialLabel(raw: string): string {
  return raw
    .toLowerCase()
    .replace(/[()[\],.:;'"$€£¥%]/g, " ")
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
  const norm = normalizeFinancialLabel(raw);
  if (!norm) return null;

  // 1. Exact alias match first
  for (const [concept, aliases] of SYNONYM_CLUSTERS) {
    for (const a of aliases) {
      if (norm === a) return concept;
    }
  }

  // 2. Longest word-boundary alias match across ALL clusters (so "cost of revenue" beats "revenue",
  //    "total liabilities and equity" beats "total liabilities", "net revenue retention" beats "revenue"!)
  let bestConcept: string | null = null;
  let bestLen = 0;

  for (const [concept, aliases] of SYNONYM_CLUSTERS) {
    if (concept === "revenue" && REVENUE_EXCLUSION_RE.test(norm)) continue;
    if ((concept === "operating_income" || concept === "net_income") && INCOME_EXCLUSION_RE.test(norm)) continue;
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
  kind?: "Q" | "H" | "FY" | "YTD";
  num?: number;
  rawNorm: string;
}

function parsePeriodTuple(raw: string | undefined): ParsedPeriod | null {
  if (!raw) return null;
  const s = raw.trim();
  if (!s) return null;
  const rawNorm = s.toLowerCase().replace(/[^a-z0-9]/g, "");
  if (!rawNorm || /^col\d+$/.test(rawNorm)) return null;

  const yearMatch = /(?:19|20)(\d{2})/.exec(s) ?? /fy\s*'?(\d{2})\b/i.exec(s);
  const year = yearMatch ? (yearMatch[0]!.length >= 4 && !yearMatch[0]!.toLowerCase().startsWith("fy") ? Number(yearMatch[0]) : 2000 + Number(yearMatch[1])) : undefined;

  const qMatch = /\bq([1-4])\b/i.exec(s);
  if (qMatch) return { year, kind: "Q", num: Number(qMatch[1]), rawNorm };

  const hMatch = /\bh([1-2])\b/i.exec(s);
  if (hMatch) return { year, kind: "H", num: Number(hMatch[1]), rawNorm };

  if (/\bytd\b/i.test(s)) return { year, kind: "YTD", rawNorm };
  if (/\bfy\b/i.test(s) || (year !== undefined && /^\d{4}$/.test(rawNorm))) return { year, kind: "FY", rawNorm };

  return { year, rawNorm };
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

function normalizePeriodKey(raw: string | undefined): string {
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
  let seq = 1;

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
            const colLabel = cell.colHeader ? ` (${cell.colHeader})` : "";

            checks.push({
              id: `FOOT-${seq++}`,
              severity: overlaps ? "GREEN" : "RED",
              kind: "VERTICAL_FOOTING",
              page: table.page,
              tableId: table.id,
              title: `${table.title}: "${row.label}"${colLabel} vertical footing (${accum.length} line items)`,
              reportedTotalMicro: cell.parsed.valueMicro,
              computedInterval: sumIv,
              outsideRoundingMicro: gap,
              proofSummary: overlaps
                ? `FOOTS OK: Reported ${cell.rawText} ∈ [${formatMicroMoney(sumIv.lo)}, ${formatMicroMoney(sumIv.hi)}] ✓`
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

  const findConceptCell = (concept: string): PdfNumericCell | undefined =>
    pdf.allNumericCells.find((c) => canonicalConceptForLabel(c.rowLabel) === concept);

  // 2. Balance Sheet Identity: Total Assets = Total Liabilities & Equity
  const assets = findConceptCell("total_assets");
  const liabEq = findConceptCell("total_liab_equity");
  const liab = findConceptCell("total_liabilities");
  const eq = findConceptCell("total_equity");

  if (assets && liabEq && periodsCompatible(assets.colHeader, liabEq.colHeader)) {
    const ok = intervalsIntersect(assets.parsed.interval, liabEq.parsed.interval);
    const gap = intervalGap(assets.parsed.interval, liabEq.parsed.interval);
    checks.push({
      id: `FOOT-${seq++}`,
      severity: ok ? "GREEN" : "RED",
      kind: "BALANCE_SHEET_IDENTITY",
      page: assets.page,
      title: `Balance Sheet Identity: Total Assets = Total Liabilities & Equity`,
      reportedTotalMicro: assets.parsed.valueMicro,
      computedInterval: liabEq.parsed.interval,
      outsideRoundingMicro: gap,
      proofSummary: ok
        ? `BALANCES: Assets ${assets.rawText} = L+E ${liabEq.rawText} ✓`
        : `BALANCE SHEET BREAK: Assets ${assets.rawText} ≠ L+E ${liabEq.rawText} (off by ≥${formatMicroMoney(gap)})`,
      bbox: assets.bbox,
    });
  } else if (assets && liab && eq && periodsCompatible(assets.colHeader, liab.colHeader) && periodsCompatible(assets.colHeader, eq.colHeader)) {
    const sumLE = addIntervals(liab.parsed.interval, eq.parsed.interval);
    const ok = intervalsIntersect(assets.parsed.interval, sumLE);
    const gap = intervalGap(assets.parsed.interval, sumLE);
    checks.push({
      id: `FOOT-${seq++}`,
      severity: ok ? "GREEN" : "RED",
      kind: "BALANCE_SHEET_IDENTITY",
      page: assets.page,
      title: `Balance Sheet Identity: Total Assets = Liabilities + Equity`,
      reportedTotalMicro: assets.parsed.valueMicro,
      computedInterval: sumLE,
      outsideRoundingMicro: gap,
      proofSummary: ok
        ? `BALANCES: Assets ${assets.rawText} = ${liab.rawText} + ${eq.rawText} ✓`
        : `BALANCE SHEET BREAK: Assets ${assets.rawText} ≠ L+E sum (off by ≥${formatMicroMoney(gap)})`,
      bbox: assets.bbox,
    });
  }

  // 3. Income Statement Identity: Gross Profit = Revenue - COGS (RT-12: checks ALL 3 legs' periods!)
  const rev = findConceptCell("revenue");
  const cogs = findConceptCell("cogs");
  const gp = findConceptCell("gross_profit");
  if (
    rev &&
    cogs &&
    gp &&
    periodsCompatible(rev.colHeader, gp.colHeader) &&
    periodsCompatible(cogs.colHeader, gp.colHeader) &&
    periodsCompatible(rev.colHeader, cogs.colHeader)
  ) {
    const expectedGp =
      cogs.parsed.valueMicro >= 0n
        ? subIntervals(rev.parsed.interval, cogs.parsed.interval)
        : addIntervals(rev.parsed.interval, cogs.parsed.interval);
    const ok = intervalsIntersect(expectedGp, gp.parsed.interval);
    const gap = intervalGap(expectedGp, gp.parsed.interval);
    checks.push({
      id: `FOOT-${seq++}`,
      severity: ok ? "GREEN" : "RED",
      kind: "INCOME_STATEMENT_IDENTITY",
      page: gp.page,
      title: `Income Statement Identity: Gross Profit = Revenue − COGS`,
      reportedTotalMicro: gp.parsed.valueMicro,
      computedInterval: expectedGp,
      outsideRoundingMicro: gap,
      proofSummary: ok
        ? `TIES: Gross Profit ${gp.rawText} = Revenue − COGS ✓`
        : `INCOME STATEMENT BREAK: Gross Profit ${gp.rawText} vs expected (off by ≥${formatMicroMoney(gap)})`,
      bbox: gp.bbox,
    });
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

function applyTableScaleOverrides(
  pdf: PdfExtractionResult,
  overrides: Record<string, bigint> | undefined,
  roundingMode: CrossfootAuditOptions["roundingMode"],
): PdfExtractionResult {
  if (!overrides || Object.keys(overrides).length === 0) return pdf;

  const newAllCells: PdfNumericCell[] = [];
  const newTables = pdf.tables.map((t) => {
    const overrideScale = overrides[t.id];
    if (overrideScale === undefined) {
      for (const r of t.rows) newAllCells.push(...r.cells);
      return t;
    }
    const newRows = t.rows.map((r) => {
      const effectiveScale = r.rowScaleOverride ?? overrideScale;
      const newCells = r.cells.map((c) => {
        // Respect explicit inline suffix (e.g. "$4.2M") or percentages — override only banner/unscaled cells!
        if (c.scaleSource === "suffix" || c.parsed.isPercent || c.parsed.isBps) {
          newAllCells.push(c);
          return c;
        }
        const reparsed = parseFinancialNumber(c.rawText, {
          locale: pdf.detectedLocale,
          bannerScale: effectiveScale,
          roundingMode,
        });
        if (!reparsed) {
          newAllCells.push(c);
          return c;
        }
        const updated: PdfNumericCell = {
          ...c,
          parsed: reparsed,
          appliedScale: effectiveScale,
          scaleSource: r.rowScaleOverride ? "row_override" : "banner",
        };
        newAllCells.push(updated);
        return updated;
      });
      return { ...r, cells: newCells };
    });
    return { ...t, bannerScale: overrideScale, rows: newRows };
  });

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
  const materialityBps = opts.materialityBps ?? 0;

  const excelCells = collectExcelNumericCandidates(xlsx);
  const excelByKey = new Map<string, XlsxCellModel>();
  for (const c of excelCells) {
    excelByKey.set(`${c.sheet}!${c.address.toUpperCase()}`, c);
  }

  const tieOuts: TieOutResult[] = [];
  let seq = 1;

  function buildTieOut(
    item: {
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
        id: `TIE-${seq++}`,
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

    const reparsed =
      parseFinancialNumber(item.pdfRaw, {
        locale: pdf.detectedLocale,
        bannerScale: item.scale,
        roundingMode,
      }) ?? item.parsed;

    const res = classifyPdfVsExcel({
      pdf: reparsed,
      excelMicro: excelCell.valueMicro,
      excelIsPercentFmt: excelCell.isPercentFmt,
      materialityMicro,
      materialityBps,
    });

    return {
      id: `TIE-${seq++}`,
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
    tieOuts.push(
      buildTieOut(
        {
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
    const { cell, method } = findBestExcelMatch(claim.label, undefined, claim.parsed.valueMicro);
    tieOuts.push(
      buildTieOut(
        {
          label: claim.label,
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
    tieOuts.push(
      buildTieOut(
        {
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
    pdfFileName: pdf.fileName,
    pdfSha256Hex: pdf.sha256Hex,
    xlsxFileName: xlsx.fileName,
    xlsxSha256Hex: xlsx.sha256Hex,
    isScannedPdf: pdf.isScannedOrLowText,
    scannedPages: pdf.scannedPages,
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
