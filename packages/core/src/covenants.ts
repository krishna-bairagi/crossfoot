/**
 * Crossfoot v2.3.0 — Exact-Interval Institutional Debt Covenant & Credit Agreement Compliance Engine!
 *
 * Hardened against RT13-01 .. RT13-10:
 *  - RT13-01: Strict period compatibility (ZERO cross-period Debt/EBITDA mixing!) + latest-period recency ranking!
 *  - RT13-02: Straddle-zero denominator positive sub-interval proof (catches Debt $50M / EBITDA $0M BREACH!)
 *             + fail-closed `overallStatus` (NEVER stamps COMPLIANT when any covenant is INSUFFICIENT_DATA!).
 *  - RT13-03: Uses `numberToMicro()` from `decimal.ts` + strict magnitude guard `< 1e15` (ZERO BigInt crash on `1e21`!).
 *  - RT13-04: Audited statement tables strictly outrank narrative claims (+500 bonus), deduplicated aliases,
 *             and `label` period checked before `contextSnippet`.
 *  - RT13-05: Unperioded `verifiedExcelByCellKey` normalized identically to `"current"`, skips tightening on
 *             multi-cell collisions, and restricts loss sign-flipping to income-statement loss lines (never reserves!).
 *  - RT13-08: Propagates scanned/low-text PDF warnings and blocks false `"COMPLIANT"` on scanned documents.
 *  - RT13-10: Escapes HTML `<>&` in Markdown cells and uses CommonMark variable-length backtick code spans.
 */

import { extractInlinePeriod, normalizeFinancialLabel, normalizePeriodKey } from "./accounting.ts";
import { numberToMicro } from "./decimal.ts";
import {
  CROSSFOOT_VERSION,
  DECIMAL_SCALE,
  type AuditSeverity,
  type CrossfootReport,
  type EngagementMetadata,
  type PdfExtractionResult,
  type RoundingInterval,
} from "./types.ts";

export type CovenantOperator = "<=" | ">=" | "<" | ">";
export type CovenantUnit = "x" | "%" | "$";
export type CovenantStatus = "PASS" | "BREACH" | "AMBIGUOUS_ROUNDING" | "INSUFFICIENT_DATA";

export const MAX_COVENANT_THRESHOLD_ABS = 1e15;

export interface CovenantDefinition {
  id: string;
  name: string;
  /** Primary metric aliases (numerator for ratio covenants, or standalone metric for `$` covenants) */
  numeratorAliases: string[];
  /** Optional denominator aliases (omitted for standalone `$` / liquidity covenants) */
  denominatorAliases?: string[];
  /** True when denominator is an expense (e.g. Interest Expense) that may be reported negative on P&L */
  denominatorIsExpense?: boolean;
  /** True when negative/zero denominator with positive numerator implies automatic BREACH (e.g. Leverage = Debt / EBITDA) */
  nonPositiveDenominatorBreaches?: boolean;
  operator: CovenantOperator;
  /** Threshold value in natural units: e.g. `4.0` for `4.0x`, `50` for `50%`, `1000000` for `$1,000,000` */
  threshold: number;
  unit: CovenantUnit;
}

export interface CovenantCheckResult {
  id: string;
  name: string;
  period: string;
  operator: CovenantOperator;
  threshold: number;
  unit: CovenantUnit;
  status: CovenantStatus;
  severity: AuditSeverity;
  numeratorLabel?: string;
  denominatorLabel?: string;
  numeratorMicro?: bigint;
  denominatorMicro?: bigint;
  /** Point estimate in natural units (x, %, or $) */
  actualValue?: number;
  /** Worst-case and best-case exact rounding-interval bounds in natural units */
  intervalMin?: number;
  intervalMax?: number;
  /** Signed headroom in natural units (positive = safe cushion; negative = breach amount) */
  headroom?: number;
  /** Mathematical proof & compliance detail */
  detail: string;
}

export interface CovenantComplianceReport {
  documentName: string;
  evaluatedAtIso: string;
  overallStatus: "COMPLIANT" | "REVIEW_REQUIRED" | "BREACH" | "INSUFFICIENT_DATA";
  passCount: number;
  breachCount: number;
  ambiguousCount: number;
  insufficientCount: number;
  warnings: string[];
  checks: CovenantCheckResult[];
}

export const DEFAULT_CREDIT_COVENANTS: CovenantDefinition[] = [
  {
    id: "MAX_LEVERAGE",
    name: "Max Total Leverage (Debt / EBITDA)",
    numeratorAliases: ["total debt", "long term debt", "total borrowings", "long term debt and short term debt"],
    denominatorAliases: ["adjusted ebitda", "adj ebitda", "ebitda"],
    nonPositiveDenominatorBreaches: true,
    operator: "<=",
    threshold: 4.0,
    unit: "x",
  },
  {
    id: "MIN_INTEREST_COVERAGE",
    name: "Min Interest Coverage (EBITDA / Interest)",
    numeratorAliases: ["adjusted ebitda", "adj ebitda", "ebitda", "operating income", "ebit"],
    denominatorAliases: ["interest expense", "interest expense net", "net interest expense"],
    denominatorIsExpense: true,
    operator: ">=",
    threshold: 3.0,
    unit: "x",
  },
  {
    id: "MIN_CURRENT_RATIO",
    name: "Min Current Ratio (Current Assets / Liabilities)",
    numeratorAliases: ["total current assets", "current assets"],
    denominatorAliases: ["total current liabilities", "current liabilities"],
    operator: ">=",
    threshold: 1.25,
    unit: "x",
  },
  {
    id: "MAX_DEBT_TO_EQUITY",
    name: "Max Debt-to-Equity",
    numeratorAliases: ["total debt", "long term debt", "total borrowings"],
    denominatorAliases: ["total stockholders equity", "total shareholders equity", "total equity"],
    nonPositiveDenominatorBreaches: true,
    operator: "<=",
    threshold: 2.0,
    unit: "x",
  },
  {
    id: "MIN_LIQUIDITY_CASH",
    name: "Min Cash & Liquidity",
    numeratorAliases: [
      "ending cash",
      "cash and cash equivalents",
      "cash and equivalents",
      "cash",
    ],
    operator: ">=",
    threshold: 1_000_000,
    unit: "$",
  },
  {
    id: "MIN_GROSS_MARGIN",
    name: "Min Gross Margin %",
    numeratorAliases: ["gross profit", "gross margin dollars"],
    denominatorAliases: ["total revenue", "revenue", "net revenue", "total net revenue", "net sales"],
    operator: ">=",
    threshold: 50.0,
    unit: "%",
  },
  {
    id: "MIN_EBITDA_MARGIN",
    name: "Min EBITDA Margin %",
    numeratorAliases: ["adjusted ebitda", "adj ebitda", "ebitda"],
    denominatorAliases: ["total revenue", "revenue", "net revenue", "total net revenue", "net sales"],
    operator: ">=",
    threshold: 15.0,
    unit: "%",
  },
];

interface ExtractedMetric {
  label: string;
  normLabel: string;
  period: string;
  periodKey: string;
  periodRecency: number;
  hasExplicitPeriod: boolean;
  valueMicro: bigint;
  interval: RoundingInterval;
  currency?: string;
  tableId: string;
  isNarrative: boolean;
  sourceOrder: number;
}

function negateInterval(iv: RoundingInterval): RoundingInterval {
  return {
    lo: -iv.hi,
    hi: -iv.lo,
    loInclusive: iv.hiInclusive,
    hiInclusive: iv.loInclusive,
  };
}

function absInterval(iv: RoundingInterval): RoundingInterval {
  if (iv.lo >= 0n) return iv;
  if (iv.hi <= 0n) return negateInterval(iv);
  const absLo = -iv.lo;
  const absHi = iv.hi;
  if (absLo > absHi) {
    return { lo: 0n, hi: absLo, loInclusive: true, hiInclusive: iv.loInclusive };
  }
  if (absHi > absLo) {
    return { lo: 0n, hi: absHi, loInclusive: true, hiInclusive: iv.hiInclusive };
  }
  return { lo: 0n, hi: absHi, loInclusive: true, hiInclusive: iv.loInclusive || iv.hiInclusive };
}

/** RT13-01: Extract sortable recency key from normalized period (e.g. `2025-FY` -> 202599, `2025-Q4` -> 202540). */
function computePeriodRecency(periodKey: string): number {
  const mFy = /^(\d{4})-FY$/i.exec(periodKey);
  if (mFy) return Number(mFy[1]) * 100 + 99;
  const mQ = /^(\d{4})-Q([1-4])$/i.exec(periodKey);
  if (mQ) return Number(mQ[1]) * 100 + Number(mQ[2]) * 10;
  const mH = /^(\d{4})-H([1-2])$/i.exec(periodKey);
  if (mH) return Number(mH[1]) * 100 + Number(mH[2]) * 25;
  const mY = /\b(19\d{2}|20\d{2})\b/.exec(periodKey);
  if (mY) return Number(mY[1]) * 100 + 50;
  return 0;
}

function bigIntRatioToNumber(num: bigint, den: bigint, scaleFactor: bigint): number {
  if (den === 0n) return Number.NaN;
  const PREC = 10_000_000_000n;
  const scaled = (num * scaleFactor * PREC) / den;
  return Number(scaled) / Number(PREC);
}

function formatCovenantValue(val: number, unit: CovenantUnit): string {
  if (!Number.isFinite(val)) return "N/A";
  if (unit === "x") return `${val.toFixed(2)}x`;
  if (unit === "%") return `${val.toFixed(2)}%`;
  const abs = Math.abs(val);
  const sign = val < 0 ? "-" : "";
  if (abs >= 1_000_000_000) return `${sign}$${(abs / 1_000_000_000).toFixed(2)}B`;
  if (abs >= 1_000_000) return `${sign}$${(abs / 1_000_000).toFixed(2)}M`;
  if (abs >= 1_000) return `${sign}$${(abs / 1_000).toFixed(1)}K`;
  return `${sign}$${abs.toFixed(0)}`;
}

/**
 * Exact BigInt check of whether EVERY value in interval `[lo, hi]` satisfies `val <op> threshold`
 * (allPass) and whether ANY value satisfies it (anyPass).
 */
function testIntervalAgainstThreshold(
  lo: bigint,
  loInc: boolean,
  hi: bigint,
  hiInc: boolean,
  op: CovenantOperator,
  threshold: bigint,
): { allPass: boolean; anyPass: boolean } {
  if (op === "<=") {
    const allPass = hi <= threshold;
    const anyPass = lo < threshold || (lo === threshold && loInc);
    return { allPass, anyPass };
  }
  if (op === "<") {
    const allPass = hi < threshold || (hi === threshold && !hiInc);
    const anyPass = lo < threshold;
    return { allPass, anyPass };
  }
  if (op === ">=") {
    const allPass = lo >= threshold;
    const anyPass = hi > threshold || (hi === threshold && hiInc);
    return { allPass, anyPass };
  }
  // op === ">"
  const allPass = lo > threshold || (lo === threshold && !loInc);
  const anyPass = hi > threshold;
  return { allPass, anyPass };
}

/**
 * Sound BigInt ratio covenant test: checks `num / den <op> T` across the entire exact rectangle
 * `numIv × denIv` (requires `denIv.lo > 0n`).
 */
function testRatioIntervalAgainstThreshold(
  numIv: RoundingInterval,
  denIv: RoundingInterval,
  op: CovenantOperator,
  thresholdMicro: bigint,
  scaleFactor: bigint,
): { allPass: boolean; anyPass: boolean; minRatio: number; maxRatio: number } {
  const S = scaleFactor * DECIMAL_SCALE;
  const corners = [
    { n: numIv.lo, d: denIv.lo, inc: numIv.loInclusive && denIv.loInclusive },
    { n: numIv.lo, d: denIv.hi, inc: numIv.loInclusive && denIv.hiInclusive },
    { n: numIv.hi, d: denIv.lo, inc: numIv.hiInclusive && denIv.loInclusive },
    { n: numIv.hi, d: denIv.hi, inc: numIv.hiInclusive && denIv.hiInclusive },
  ];

  let minDiff: bigint | null = null;
  let minDiffInc = false;
  let maxDiff: bigint | null = null;
  let maxDiffInc = false;
  let minRatio = Number.POSITIVE_INFINITY;
  let maxRatio = Number.NEGATIVE_INFINITY;

  for (const c of corners) {
    const diff = c.n * S - thresholdMicro * c.d;
    if (minDiff === null || diff < minDiff) {
      minDiff = diff;
      minDiffInc = c.inc;
    } else if (diff === minDiff) {
      minDiffInc = minDiffInc || c.inc;
    }
    if (maxDiff === null || diff > maxDiff) {
      maxDiff = diff;
      maxDiffInc = c.inc;
    } else if (diff === maxDiff) {
      maxDiffInc = maxDiffInc || c.inc;
    }
    const r = bigIntRatioToNumber(c.n, c.d, scaleFactor);
    if (r < minRatio) minRatio = r;
    if (r > maxRatio) maxRatio = r;
  }

  const res = testIntervalAgainstThreshold(minDiff!, minDiffInc, maxDiff!, maxDiffInc, op, 0n);
  return { ...res, minRatio, maxRatio };
}

/** RT13-05: Restrict automatic loss sign-flipping to income-statement loss labels, never loss reserves/allowances! */
function isIncomeStatementLossLabel(normLabel: string): boolean {
  if (/\b(reserve|allowance|provision|carryforward|benefit|tax)\b/.test(normLabel)) return false;
  if (/\b(income|profit|earnings)\b/.test(normLabel)) return false;
  return /\b(net|operating|pretax|pre tax|gross)?\s*loss\b/.test(normLabel);
}

function collectFinancialMetrics(
  pdfModel: PdfExtractionResult,
  report?: CrossfootReport,
): ExtractedMetric[] {
  const metrics: ExtractedMetric[] = [];
  let seq = 0;

  // RT13-05: Normalize both sides to `|| "current"` AND track collisions so duplicate keys never cross-tighten!
  const verifiedExcelByCellKey = new Map<string, bigint | "COLLISION">();
  if (report) {
    for (const t of report.tieOuts) {
      if (t.severity === "GREEN" && t.excelValueMicro !== undefined) {
        const pKey = normalizePeriodKey(t.period) || "current";
        const key = `${normalizeFinancialLabel(t.label)}|${pKey}|${t.pdfValueMicro.toString()}`;
        if (verifiedExcelByCellKey.has(key)) {
          verifiedExcelByCellKey.set(key, "COLLISION");
        } else {
          verifiedExcelByCellKey.set(key, t.excelValueMicro);
        }
      }
    }
  }

  // First count PDF cells per key so multi-cell PDF collisions also skip ambiguous tightening
  const pdfKeyCounts = new Map<string, number>();
  const rawEntries: Array<{
    id: string;
    label: string;
    rawPeriodInput: string;
    parsed: PdfExtractionResult["allNumericCells"][number]["parsed"];
    tableId: string;
    isNarrative: boolean;
  }> = [];
  const seenIds = new Set<string>();
  const enqueue = (
    id: string,
    label: string,
    rawPeriodInput: string,
    parsed: PdfExtractionResult["allNumericCells"][number]["parsed"],
    tableId: string,
    isNarrative: boolean,
  ) => {
    if (seenIds.has(id)) return;
    seenIds.add(id);
    if (parsed.isPercent || parsed.isBps) return;
    const normLabel = normalizeFinancialLabel(label);
    if (!normLabel) return;
    const rawPeriod = rawPeriodInput || extractInlinePeriod(label) || "Current";
    const normP = normalizePeriodKey(rawPeriod);
    const periodKey = normP || "current";
    const k = `${normLabel}|${periodKey}|${parsed.valueMicro.toString()}`;
    pdfKeyCounts.set(k, (pdfKeyCounts.get(k) ?? 0) + 1);
    rawEntries.push({ id, label, rawPeriodInput, parsed, tableId, isNarrative });
  };

  for (const tbl of pdfModel.tables) {
    for (const row of tbl.rows) {
      for (const cell of row.cells) {
        enqueue(cell.id, cell.rowLabel || row.label, cell.colHeader, cell.parsed, tbl.id, false);
      }
    }
  }
  for (const cell of pdfModel.allNumericCells) {
    enqueue(cell.id, cell.rowLabel, cell.colHeader, cell.parsed, `p${cell.page}`, false);
  }
  for (const claim of pdfModel.narrativeClaims ?? []) {
    // RT13-04: Prefer inline period on claim.label BEFORE contextSnippet (matches accounting.ts!)
    enqueue(
      claim.id,
      claim.label,
      extractInlinePeriod(claim.label) ?? extractInlinePeriod(claim.contextSnippet) ?? "",
      claim.parsed,
      "narrative",
      true,
    );
  }

  for (const entry of rawEntries) {
    const normLabel = normalizeFinancialLabel(entry.label);
    const rawPeriod = entry.rawPeriodInput || extractInlinePeriod(entry.label) || "Current";
    const normP = normalizePeriodKey(rawPeriod);
    const hasExplicitPeriod = normP.length > 0;
    const periodKey = hasExplicitPeriod ? normP : "current";

    let valueMicro = entry.parsed.valueMicro;
    let interval = entry.parsed.interval;

    const isPureLoss = isIncomeStatementLossLabel(normLabel);
    if (isPureLoss && valueMicro > 0n) {
      valueMicro = -valueMicro;
      interval = negateInterval(interval);
    }

    const exactKey = `${normLabel}|${periodKey}|${entry.parsed.valueMicro.toString()}`;
    const exactExcel = verifiedExcelByCellKey.get(exactKey);
    if (exactExcel !== undefined && exactExcel !== "COLLISION" && (pdfKeyCounts.get(exactKey) ?? 0) === 1) {
      valueMicro = isPureLoss && exactExcel > 0n ? -exactExcel : exactExcel;
      interval = { lo: valueMicro, hi: valueMicro, loInclusive: true, hiInclusive: true };
    }

    metrics.push({
      label: entry.label,
      normLabel,
      period: rawPeriod,
      periodKey,
      periodRecency: computePeriodRecency(periodKey),
      hasExplicitPeriod,
      valueMicro,
      interval,
      currency: entry.parsed.currency,
      tableId: entry.tableId,
      isNarrative: entry.isNarrative,
      sourceOrder: seq++,
    });
  }

  return metrics;
}

/**
 * RT13-01 & RT13-04: Find best metric with:
 *  - Audited statement table priority (+500 > any alias rank spread!)
 *  - Latest reporting period priority (FY2025 beats FY2024!)
 *  - Strict period compatibility when `requirePeriodMatch` is provided (ZERO cross-period Debt/EBITDA mixing!)
 */
function findBestMetric(
  metrics: ExtractedMetric[],
  aliases: string[],
  opts?: {
    requirePeriodKey?: string;
    requireSameTableIfUnperioded?: { tableId: string; hasExplicitPeriod: boolean };
    preferredTableId?: string;
  },
): ExtractedMetric | null {
  const normAliases = aliases.map((a) => normalizeFinancialLabel(a)).filter(Boolean);
  let best: { m: ExtractedMetric; score: number } | null = null;

  for (const m of metrics) {
    // RT13-01: Enforce STRICT period compatibility for denominator lookups!
    if (opts?.requirePeriodKey !== undefined) {
      if (opts.requireSameTableIfUnperioded && !opts.requireSameTableIfUnperioded.hasExplicitPeriod) {
        // When numerator has no explicit period, denominator must ALSO lack a different period AND share the same table!
        if (m.hasExplicitPeriod || m.tableId !== opts.requireSameTableIfUnperioded.tableId) continue;
      } else {
        if (!m.hasExplicitPeriod || m.periodKey !== opts.requirePeriodKey) continue;
      }
    }

    let aliasRank = -1;
    for (let i = 0; i < normAliases.length; i++) {
      if (m.normLabel === normAliases[i]) {
        aliasRank = i;
        break;
      }
    }
    if (aliasRank === -1) continue;

    // Score hierarchy: Audited table (+500) >> Latest period recency >> Same table (+50) >> Alias priority
    let score = (m.isNarrative ? 0 : 500) + (normAliases.length - aliasRank) * 10;
    if (opts?.preferredTableId && m.tableId === opts.preferredTableId) score += 50;

    if (!best) {
      best = { m, score };
    } else if (!opts?.requirePeriodKey && m.isNarrative === best.m.isNarrative && m.periodRecency !== best.m.periodRecency) {
      // Among equal-trust sources (both tables or both narrative), ALWAYS prefer the latest reporting period!
      if (m.periodRecency > best.m.periodRecency) best = { m, score };
    } else if (score > best.score) {
      best = { m, score };
    }
  }
  return best?.m ?? null;
}

/**
 * Find the best compatible (numerator, denominator) pair across ALL available periods,
 * ranking audited tables & latest period first so FY2025 pairs always beat FY2024 pairs!
 */
function findBestMetricPair(
  metrics: ExtractedMetric[],
  numAliases: string[],
  denAliases: string[],
): { num: ExtractedMetric; den: ExtractedMetric } | null {
  const normNum = numAliases.map((a) => normalizeFinancialLabel(a)).filter(Boolean);
  const candidates = metrics.filter((m) => normNum.includes(m.normLabel));
  // Sort candidate numerators: audited tables first, then latest period recency, then alias priority
  candidates.sort((a, b) => {
    if (a.isNarrative !== b.isNarrative) return a.isNarrative ? 1 : -1;
    if (a.periodRecency !== b.periodRecency) return b.periodRecency - a.periodRecency;
    return normNum.indexOf(a.normLabel) - normNum.indexOf(b.normLabel);
  });

  for (const num of candidates) {
    const den = findBestMetric(metrics, denAliases, {
      requirePeriodKey: num.periodKey,
      requireSameTableIfUnperioded: { tableId: num.tableId, hasExplicitPeriod: num.hasExplicitPeriod },
      preferredTableId: num.tableId,
    });
    if (den) return { num, den };
  }
  return null;
}

/**
 * Evaluate a financial document (+ optional Crossfoot audit report) against Debt Covenant rules.
 */
export function evaluateDebtCovenants(
  pdfModel: PdfExtractionResult,
  opts?: {
    covenants?: CovenantDefinition[];
    report?: CrossfootReport;
  },
): CovenantComplianceReport {
  const covenants = opts?.covenants && opts.covenants.length > 0 ? opts.covenants : DEFAULT_CREDIT_COVENANTS;
  const metrics = collectFinancialMetrics(pdfModel, opts?.report);
  const checks: CovenantCheckResult[] = [];
  const warnings: string[] = [];

  // RT13-08: Propagate scanned / low-text PDF warnings explicitly so scanned filings NEVER stamp COMPLIANT!
  if (pdfModel.isScannedOrLowText || pdfModel.scannedPages.length > 0) {
    warnings.push(
      `Document contains scanned/low-text page(s) (${pdfModel.scannedPages.join(", ") || "all"}) — extracted covenant metrics may be incomplete.`,
    );
  }

  for (const cov of covenants) {
    // RT13-03: Guard finite & magnitude bounds before converting threshold to exact BigInt micro-units!
    if (!Number.isFinite(cov.threshold) || Math.abs(cov.threshold) >= MAX_COVENANT_THRESHOLD_ABS) {
      checks.push({
        id: cov.id,
        name: cov.name,
        period: "N/A",
        operator: cov.operator,
        threshold: cov.threshold,
        unit: cov.unit,
        status: "INSUFFICIENT_DATA",
        severity: "AMBER",
        detail: `Invalid or out-of-range threshold for covenant "${cov.name}" (must be finite and < 1e15).`,
      });
      continue;
    }

    // Standalone monetary covenant (e.g. Minimum Cash & Liquidity >= $1.0M)
    if (!cov.denominatorAliases || cov.denominatorAliases.length === 0) {
      const num = findBestMetric(metrics, cov.numeratorAliases);
      if (!num) {
        checks.push({
          id: cov.id,
          name: cov.name,
          period: "N/A",
          operator: cov.operator,
          threshold: cov.threshold,
          unit: cov.unit,
          status: "INSUFFICIENT_DATA",
          severity: "AMBER",
          detail: `Primary metric not found in document (searched: ${cov.numeratorAliases.slice(0, 3).join(", ")}).`,
        });
        continue;
      }

      const threshMicro = numberToMicro(cov.threshold);
      const { allPass, anyPass } = testIntervalAgainstThreshold(
        num.interval.lo,
        num.interval.loInclusive,
        num.interval.hi,
        num.interval.hiInclusive,
        cov.operator,
        threshMicro,
      );
      const actualVal = Number(num.valueMicro) / Number(DECIMAL_SCALE);
      const intMin = Number(num.interval.lo) / Number(DECIMAL_SCALE);
      const intMax = Number(num.interval.hi) / Number(DECIMAL_SCALE);
      const isUpperBound = cov.operator === "<=" || cov.operator === "<";
      const headroom = isUpperBound ? cov.threshold - actualVal : actualVal - cov.threshold;

      const status: CovenantStatus = allPass ? "PASS" : anyPass ? "AMBIGUOUS_ROUNDING" : "BREACH";
      const severity: AuditSeverity = status === "PASS" ? "GREEN" : status === "BREACH" ? "RED" : "AMBER";
      const detail =
        status === "PASS"
          ? `COMPLIANT: ${num.label} (${formatCovenantValue(actualVal, cov.unit)}) ${cov.operator} ${formatCovenantValue(cov.threshold, cov.unit)} (headroom ${formatCovenantValue(headroom, cov.unit)}; exact interval [${formatCovenantValue(intMin, cov.unit)}, ${formatCovenantValue(intMax, cov.unit)}]).`
          : status === "BREACH"
            ? `COVENANT BREACH: ${num.label} (${formatCovenantValue(actualVal, cov.unit)}) violates ${cov.operator} ${formatCovenantValue(cov.threshold, cov.unit)} by ${formatCovenantValue(Math.abs(headroom), cov.unit)}.`
            : `ROUNDING-AMBIGUOUS: ${num.label} interval [${formatCovenantValue(intMin, cov.unit)}, ${formatCovenantValue(intMax, cov.unit)}] straddles limit ${cov.operator} ${formatCovenantValue(cov.threshold, cov.unit)} — verify unrounded Excel model.`;

      checks.push({
        id: cov.id,
        name: cov.name,
        period: num.period,
        operator: cov.operator,
        threshold: cov.threshold,
        unit: cov.unit,
        status,
        severity,
        numeratorLabel: num.label,
        numeratorMicro: num.valueMicro,
        actualValue: actualVal,
        intervalMin: intMin,
        intervalMax: intMax,
        headroom,
        detail,
      });
      continue;
    }

    // Ratio / Margin covenant (`numerator / denominator`) — strictly matched on SAME period!
    const pair = findBestMetricPair(metrics, cov.numeratorAliases, cov.denominatorAliases);
    if (!pair) {
      const anyNum = findBestMetric(metrics, cov.numeratorAliases);
      checks.push({
        id: cov.id,
        name: cov.name,
        period: anyNum?.period ?? "N/A",
        operator: cov.operator,
        threshold: cov.threshold,
        unit: cov.unit,
        status: "INSUFFICIENT_DATA",
        severity: "AMBER",
        numeratorLabel: anyNum?.label,
        numeratorMicro: anyNum?.valueMicro,
        detail: anyNum
          ? `No same-period denominator found for ${anyNum.label} (${anyNum.period}) (searched: ${cov.denominatorAliases.slice(0, 3).join(", ")}).`
          : `Primary metric not found in document (searched: ${cov.numeratorAliases.slice(0, 3).join(", ")}).`,
      });
      continue;
    }
    const { num, den } = pair;

    // Currency mismatch guard (e.g. USD Debt / EUR EBITDA is invalid!)
    if (num.currency && den.currency && num.currency !== den.currency) {
      checks.push({
        id: cov.id,
        name: cov.name,
        period: num.period,
        operator: cov.operator,
        threshold: cov.threshold,
        unit: cov.unit,
        status: "INSUFFICIENT_DATA",
        severity: "AMBER",
        numeratorLabel: num.label,
        denominatorLabel: den.label,
        detail: `Currency mismatch between ${num.label} (${num.currency}) and ${den.label} (${den.currency}).`,
      });
      continue;
    }

    // Normalize expense denominator sign (e.g. Interest Expense reported as negative ($450K) on P&L)
    const denIv = cov.denominatorIsExpense ? absInterval(den.interval) : den.interval;
    const denMicro = cov.denominatorIsExpense && den.valueMicro < 0n ? -den.valueMicro : den.valueMicro;
    const scaleFactor = cov.unit === "%" ? 100n : 1n;
    const threshMicro = numberToMicro(cov.threshold);

    // Handle zero / negative / straddle-zero denominator edge cases rigorously (RT13-02)!
    if (denIv.lo <= 0n) {
      if (cov.nonPositiveDenominatorBreaches && num.interval.lo > 0n) {
        if (denIv.hi <= 0n) {
          checks.push({
            id: cov.id,
            name: cov.name,
            period: num.period,
            operator: cov.operator,
            threshold: cov.threshold,
            unit: cov.unit,
            status: "BREACH",
            severity: "RED",
            numeratorLabel: num.label,
            denominatorLabel: den.label,
            numeratorMicro: num.valueMicro,
            denominatorMicro: denMicro,
            detail: `COVENANT BREACH: ${den.label} is non-positive (${formatCovenantValue(Number(denMicro) / Number(DECIMAL_SCALE), "$")}) while ${num.label} is positive (${formatCovenantValue(Number(num.valueMicro) / Number(DECIMAL_SCALE), "$")}).`,
          });
          continue;
        }
        // RT13-02: Denominator straddles 0 (`denIv.lo <= 0 < denIv.hi`) with positive numerator!
        // For upper-bound leverage (`<= T` or `< T`), lowest possible positive ratio is `numIv.lo / denIv.hi`!
        if (cov.operator === "<=" || cov.operator === "<") {
          const S = scaleFactor * DECIMAL_SCALE;
          const minPosDiff = num.interval.lo * S - threshMicro * denIv.hi;
          const minPosBreaches =
            cov.operator === "<="
              ? minPosDiff > 0n
              : minPosDiff > 0n || (minPosDiff === 0n && num.interval.loInclusive && denIv.hiInclusive);
          const minPosRatio = bigIntRatioToNumber(num.interval.lo, denIv.hi, scaleFactor);
          checks.push({
            id: cov.id,
            name: cov.name,
            period: num.period,
            operator: cov.operator,
            threshold: cov.threshold,
            unit: cov.unit,
            status: minPosBreaches ? "BREACH" : "AMBIGUOUS_ROUNDING",
            severity: minPosBreaches ? "RED" : "AMBER",
            numeratorLabel: num.label,
            denominatorLabel: den.label,
            numeratorMicro: num.valueMicro,
            denominatorMicro: denMicro,
            intervalMin: minPosRatio,
            detail: minPosBreaches
              ? `COVENANT BREACH: ${den.label} straddles zero and even at max positive bound (${formatCovenantValue(Number(denIv.hi) / Number(DECIMAL_SCALE), "$")}) leverage is ≥${formatCovenantValue(minPosRatio, cov.unit)} (violates ${cov.operator} ${formatCovenantValue(cov.threshold, cov.unit)}).`
              : `ROUNDING-AMBIGUOUS: ${den.label} straddles zero (non-positive values breach, while max bound yields ${formatCovenantValue(minPosRatio, cov.unit)}) — verify unrounded Excel.`,
          });
          continue;
        }
      }
      if (cov.denominatorIsExpense && denIv.hi === 0n && num.interval.lo > 0n && (cov.operator === ">=" || cov.operator === ">")) {
        checks.push({
          id: cov.id,
          name: cov.name,
          period: num.period,
          operator: cov.operator,
          threshold: cov.threshold,
          unit: cov.unit,
          status: "PASS",
          severity: "GREEN",
          numeratorLabel: num.label,
          denominatorLabel: den.label,
          numeratorMicro: num.valueMicro,
          denominatorMicro: 0n,
          detail: `COMPLIANT: Zero ${den.label} with positive ${num.label} (infinite coverage).`,
        });
      } else {
        checks.push({
          id: cov.id,
          name: cov.name,
          period: num.period,
          operator: cov.operator,
          threshold: cov.threshold,
          unit: cov.unit,
          status: "INSUFFICIENT_DATA",
          severity: "AMBER",
          numeratorLabel: num.label,
          denominatorLabel: den.label,
          numeratorMicro: num.valueMicro,
          denominatorMicro: denMicro,
          detail: `Denominator ${den.label} interval includes zero/negative values — cannot compute bounded ratio.`,
        });
      }
      continue;
    }

    const { allPass, anyPass, minRatio, maxRatio } = testRatioIntervalAgainstThreshold(
      num.interval,
      denIv,
      cov.operator,
      threshMicro,
      scaleFactor,
    );
    const actualVal = bigIntRatioToNumber(num.valueMicro, denMicro, scaleFactor);
    const isUpperBound = cov.operator === "<=" || cov.operator === "<";
    const headroom = isUpperBound ? cov.threshold - actualVal : actualVal - cov.threshold;

    const status: CovenantStatus = allPass ? "PASS" : anyPass ? "AMBIGUOUS_ROUNDING" : "BREACH";
    const severity: AuditSeverity = status === "PASS" ? "GREEN" : status === "BREACH" ? "RED" : "AMBER";
    const detail =
      status === "PASS"
        ? `COMPLIANT: ${formatCovenantValue(actualVal, cov.unit)} ${cov.operator} ${formatCovenantValue(cov.threshold, cov.unit)} (${num.label} / ${den.label}; headroom ${headroom >= 0 ? "+" : ""}${formatCovenantValue(headroom, cov.unit)}; interval [${formatCovenantValue(minRatio, cov.unit)}, ${formatCovenantValue(maxRatio, cov.unit)}]).`
        : status === "BREACH"
          ? `COVENANT BREACH: ${formatCovenantValue(actualVal, cov.unit)} violates ${cov.operator} ${formatCovenantValue(cov.threshold, cov.unit)} by ${formatCovenantValue(Math.abs(headroom), cov.unit)} (${num.label} / ${den.label}).`
          : `ROUNDING-AMBIGUOUS: Exact interval [${formatCovenantValue(minRatio, cov.unit)}, ${formatCovenantValue(maxRatio, cov.unit)}] straddles ${cov.operator} ${formatCovenantValue(cov.threshold, cov.unit)} (${num.label} / ${den.label}) — verify unrounded Excel.`;

    checks.push({
      id: cov.id,
      name: cov.name,
      period: num.period,
      operator: cov.operator,
      threshold: cov.threshold,
      unit: cov.unit,
      status,
      severity,
      numeratorLabel: num.label,
      denominatorLabel: den.label,
      numeratorMicro: num.valueMicro,
      denominatorMicro: denMicro,
      actualValue: actualVal,
      intervalMin: minRatio,
      intervalMax: maxRatio,
      headroom,
      detail,
    });
  }

  let passCount = 0;
  let breachCount = 0;
  let ambiguousCount = 0;
  let insufficientCount = 0;
  for (const c of checks) {
    if (c.status === "PASS") passCount++;
    else if (c.status === "BREACH") breachCount++;
    else if (c.status === "AMBIGUOUS_ROUNDING") ambiguousCount++;
    else insufficientCount++;
  }

  // RT13-02 & RT13-08: NEVER stamp "COMPLIANT" on partial data (insufficientCount > 0) or scanned documents!
  const overallStatus =
    breachCount > 0
      ? "BREACH"
      : warnings.length > 0 || ambiguousCount > 0 || (passCount > 0 && insufficientCount > 0)
        ? "REVIEW_REQUIRED"
        : passCount > 0 && insufficientCount === 0
          ? "COMPLIANT"
          : "INSUFFICIENT_DATA";

  return {
    documentName: pdfModel.fileName,
    evaluatedAtIso: new Date().toISOString(),
    overallStatus,
    passCount,
    breachCount,
    ambiguousCount,
    insufficientCount,
    warnings,
    checks,
  };
}

/** RT13-10: Escape HTML (`&`, `<`, `>`) + Markdown table pipes/newlines/backticks! */
function escMdCell(s: string): string {
  return s
    .replace(/[\r\n]+/g, " ")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/\|/g, "\\|")
    .replace(/`/g, "\\`");
}

/** RT13-10: CommonMark variable-length backtick code span (cannot be broken out of by embedded backticks!). */
function formatMdCodeSpan(raw: string): string {
  const clean = raw.replace(/[\r\n]+/g, " ");
  const runs = clean.match(/`+/g);
  const maxRun = runs ? Math.max(...runs.map((r) => r.length)) : 0;
  const fence = "`".repeat(maxRun + 1);
  const needsPad = clean.startsWith("`") || clean.endsWith("`");
  return needsPad ? `${fence} ${clean} ${fence}` : `${fence}${clean}${fence}`;
}

/**
 * Build a lender/board-ready Markdown Debt Covenant Compliance Certificate.
 */
export function buildCovenantCertificateMarkdown(
  covReport: CovenantComplianceReport,
  engagement?: EngagementMetadata,
): string {
  const lines: string[] = [];
  lines.push("# Crossfoot Credit Agreement Covenant Compliance Certificate");
  lines.push("");
  if (engagement?.clientName) lines.push(`- **Borrower / Entity:** ${escMdCell(engagement.clientName)}`);
  if (engagement?.engagementPeriod) lines.push(`- **Reporting Period:** ${escMdCell(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy) lines.push(`- **Prepared By:** ${escMdCell(engagement.preparedBy)}`);
  lines.push(`- **Source Document:** ${formatMdCodeSpan(covReport.documentName)}`);
  lines.push(`- **Overall Status:** **${covReport.overallStatus}** (${covReport.passCount} Pass · ${covReport.breachCount} Breach · ${covReport.ambiguousCount} Rounding-Ambiguous · ${covReport.insufficientCount} N/A)`);
  lines.push(`- **Generated:** ${covReport.evaluatedAtIso}`);
  for (const w of covReport.warnings) {
    lines.push(`- **WARNING:** ${escMdCell(w)}`);
  }
  lines.push("");
  lines.push("| Covenant | Period | Limit | Actual | Exact Interval | Headroom | Verdict |");
  lines.push("| --- | --- | --- | --- | --- | --- | --- |");

  for (const c of covReport.checks) {
    const limit = `${c.operator} ${formatCovenantValue(c.threshold, c.unit)}`;
    const actual = c.actualValue !== undefined ? formatCovenantValue(c.actualValue, c.unit) : "N/A";
    const interval =
      c.intervalMin !== undefined && c.intervalMax !== undefined
        ? `[${formatCovenantValue(c.intervalMin, c.unit)}, ${formatCovenantValue(c.intervalMax, c.unit)}]`
        : "—";
    const headroom =
      c.headroom !== undefined
        ? `${c.headroom >= 0 ? "+" : ""}${formatCovenantValue(c.headroom, c.unit)}`
        : "—";
    lines.push(
      `| ${escMdCell(c.name)} | ${escMdCell(c.period)} | ${limit} | ${actual} | ${interval} | ${headroom} | **${c.status}** |`,
    );
  }

  lines.push("");
  lines.push(`_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (exact BigInt rounding-interval proof; not a legal or GAAP compliance opinion)._`);
  return lines.join("\n");
}
