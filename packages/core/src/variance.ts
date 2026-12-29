/**
 * Crossfoot v2.5.0 — Multi-Period Financial Variance Bridge & YoY/QoQ Driver Analysis Engine!
 *
 * Automatically compares two consecutive or selected reporting periods (e.g. `Q3 2025 -> Q4 2025`
 * or `FY2024 -> FY2025`) from any multi-period PDF, SEC iXBRL, or Excel financial statement using
 * exact BigInt micro-unit arithmetic:
 *  - Computes exact Dollar Variance (`deltaMicro`), Relative Variance (`deltaPct` & `deltaBps`),
 *    and financial polarity (`FAVORABLE` vs `UNFAVORABLE` — recognizing cost/expense/debt lines!).
 *  - Ranks Top Favorable & Unfavorable Drivers by absolute dollar impact.
 *  - Detects currency mismatches, sign flips, and missing prior/current comparatives cleanly.
 */

import { hasExplicitPeriod, normalizeFinancialLabel, normalizePeriodKey } from "./accounting.ts";
import {
  CROSSFOOT_VERSION,
  DECIMAL_SCALE,
  type EngagementMetadata,
  type PdfExtractionResult,
  type XlsxWorkbookModel,
} from "./types.ts";

export type VarianceDirection = "FAVORABLE" | "UNFAVORABLE" | "NEUTRAL";

export interface VarianceLineItem {
  id: string;
  label: string;
  isCostOrLiability: boolean;
  isPercent: boolean;
  currency?: string;
  priorPeriod: string;
  currentPeriod: string;
  priorMicro: bigint;
  currentMicro: bigint;
  deltaMicro: bigint;
  /** Relative change ratio (e.g. 0.15 for +15.0%); undefined when prior is 0 or sign-flipped */
  deltaPct?: number;
  /** Basis-point shift (100 bps = 1.00%); for `%` lines, this is exact pp*100! */
  deltaBps?: number;
  direction: VarianceDirection;
  signFlipped: boolean;
}

export interface PeriodVarianceBridgeReport {
  sourceName: string;
  evaluatedAtIso: string;
  availablePeriods: string[];
  priorPeriod: string;
  currentPeriod: string;
  items: VarianceLineItem[];
  topFavorable: VarianceLineItem[];
  topUnfavorable: VarianceLineItem[];
  totalFavorableCount: number;
  totalUnfavorableCount: number;
  warnings: string[];
}

/** RT15-01: Match exact `normalizePeriodKey()` grammar (`Q4_2024`, `H1_2025`, `FY_2024`, `YTD_2025`, `Q1_`)! */
function periodRecencyRank(pKey: string): number {
  const mFy = /^(?:FY|YTD)_(\d{4})$/i.exec(pKey);
  if (mFy) return Number(mFy[1]) * 100 + (pKey.startsWith("YTD_") ? 85 : 99);
  const mQ = /^Q([1-4])_(\d{4})$/i.exec(pKey);
  if (mQ) return Number(mQ[2]) * 100 + Number(mQ[1]) * 10;
  const mH = /^H([1-2])_(\d{4})$/i.exec(pKey);
  if (mH) return Number(mH[2]) * 100 + Number(mH[1]) * 25;
  const mYearlessQ = /^Q([1-4])_$/i.exec(pKey);
  if (mYearlessQ) return Number(mYearlessQ[1]) * 10;
  const mYearlessH = /^H([1-2])_$/i.exec(pKey);
  if (mYearlessH) return Number(mYearlessH[1]) * 25;
  const mY = /(?:^|[^0-9])(19\d{2}|20\d{2})(?:$|[^0-9])/.exec(pKey);
  if (mY) return Number(mY[1]) * 100 + 50;
  return 0;
}

/** RT15-05: Account for normalized `& -> and` (`r and d`, `sg and a`) and compound cost/churn/burn/debt labels! */
function isExpenseOrDebtLabel(normLabel: string): boolean {
  if (
    /\b(cost of (?:revenue|sales|goods|services)|sales (?:and|&) marketing|deferred revenue|unearned revenue|accounts payable|interest expense|tax expense|income tax(?:es)?|provision for (?:income )?tax(?:es)?|deferred tax liabilit(?:y|ies)|cash burn|(?:arr|revenue|gross|customer|logo) churn|loss on|depreciation|amortization|debt to equity|net debt|r and d|sg and a|research and development|selling general and administrative)\b/.test(
      normLabel,
    )
  ) {
    return true;
  }
  if (/\b(revenue|sales|gross profit|gross margin|ebitda|operating income|net income|cash|assets|equity|arr|nrr)\b/.test(normLabel)) {
    return false;
  }
  return /\b(costs?|cogs|expenses?|opex|sga|r&d|research|marketing|general|admin(?:istrative)?|payroll|rent|depreciation|amortization|debt|liabilit(?:y|ies)|payables?|churn|burn|loss(?:es)?)\b/.test(
    normLabel,
  );
}

/** RT15-16: Preserve currency symbol (€, £, ¥, $) and avoid `-$0`! */
function currencySymbol(code?: string): string {
  if (!code || code === "USD") return "$";
  if (code === "EUR") return "€";
  if (code === "GBP") return "£";
  if (code === "JPY") return "¥";
  return `${code} `;
}

function formatMoneyMicro(micro: bigint, isPercent: boolean, currency?: string): string {
  const n = Number(micro) / Number(DECIMAL_SCALE);
  if (!Number.isFinite(n)) return "N/A";
  if (isPercent) return `${Math.abs(n) < 0.005 ? "0.00" : n.toFixed(2)}%`;
  const sym = currencySymbol(currency);
  const abs = Math.abs(n);
  if (abs < 0.5) return `${sym}0`;
  const sign = n < 0 ? "-" : "";
  if (abs >= 1_000_000_000) return `${sign}${sym}${(abs / 1_000_000_000).toFixed(2)}B`;
  if (abs >= 1_000_000) return `${sign}${sym}${(abs / 1_000_000).toFixed(2)}M`;
  if (abs >= 1_000) return `${sign}${sym}${(abs / 1_000).toFixed(1)}K`;
  return `${sign}${sym}${abs.toFixed(0)}`;
}

/** RT15-02: Convert finite number to exact BigInt micro-units without losing low digits on large ($10B+) values! */
function numberToExactMicro(val: number): bigint | null {
  if (!Number.isFinite(val) || Math.abs(val) >= 1e15) return null;
  const whole = Math.trunc(val);
  const fracMicro = Math.round((val - whole) * 1_000_000);
  return BigInt(whole) * DECIMAL_SCALE + BigInt(fracMicro);
}

interface PeriodMetricObs {
  label: string;
  normLabel: string;
  scopeKey: string;
  periodRaw: string;
  periodKey: string;
  valueMicro: bigint;
  isPercent: boolean;
  currency?: string;
}

function extractPdfObs(pdfModel: PdfExtractionResult): { obs: PeriodMetricObs[]; warnings: string[] } {
  const obs: PeriodMetricObs[] = [];
  const warnings: string[] = [];
  if (pdfModel.isScannedOrLowText) {
    warnings.push("PDF appears scanned or low-text — period variance bridge may be incomplete.");
  }
  const cellToTable = new Map<string, string>();
  for (const tbl of pdfModel.tables) {
    for (const row of tbl.rows) {
      for (const c of row.cells) cellToTable.set(c.id, tbl.id);
    }
  }
  for (const cell of pdfModel.allNumericCells) {
    if (cell.parsed.isBps) continue;
    const normLabel = normalizeFinancialLabel(cell.rowLabel);
    if (!normLabel) continue;
    const periodRaw = cell.colHeader.trim();
    // RT15-04: Reject non-period headers (e.g. Budget, Variance, Total, Target)!
    if (!hasExplicitPeriod(periodRaw)) continue;
    const periodKey = normalizePeriodKey(periodRaw);
    if (!periodKey) continue;
    obs.push({
      label: cell.rowLabel.trim(),
      normLabel,
      scopeKey: cellToTable.get(cell.id) ?? `p${cell.page}`,
      periodRaw,
      periodKey,
      valueMicro: cell.parsed.valueMicro,
      isPercent: cell.parsed.isPercent,
      currency: cell.parsed.currency,
    });
  }
  return { obs, warnings };
}

function extractXlsxObs(xlsxModel: XlsxWorkbookModel): PeriodMetricObs[] {
  const obs: PeriodMetricObs[] = [];
  for (const sh of xlsxModel.sheets) {
    if (sh.hidden) continue;
    for (const cell of sh.cells.values()) {
      if (cell.isDateFmt) continue;
      if (!cell.rowLabel || !cell.colHeader) continue;
      const normLabel = normalizeFinancialLabel(cell.rowLabel);
      const periodRaw = cell.colHeader.trim();
      // RT15-04: Reject non-period headers (e.g. Budget, Total, Variance)!
      if (!hasExplicitPeriod(periodRaw)) continue;
      const periodKey = normalizePeriodKey(periodRaw);
      if (!normLabel || !periodKey) continue;
      // RT15-02: Never fall back to stale cachedValue when formula evaluated to an error, and NEVER multiply by numFmtScale (OOXML values are already in base units)!
      if (cell.staleCheckStatus === "EVAL_ERROR") continue;
      const val =
        typeof cell.evaluatedValue === "number" && Number.isFinite(cell.evaluatedValue)
          ? cell.evaluatedValue
          : typeof cell.cachedValue === "number" && Number.isFinite(cell.cachedValue)
            ? cell.cachedValue
            : undefined;
      if (val === undefined) continue;
      const scaled = cell.isPercentFmt ? val * 100 : val;
      const micro = numberToExactMicro(scaled);
      if (micro === null) continue;
      obs.push({
        label: cell.rowLabel.trim(),
        normLabel,
        scopeKey: sh.name,
        periodRaw,
        periodKey,
        valueMicro: micro,
        isPercent: cell.isPercentFmt,
      });
    }
  }
  return obs;
}

function extractPeriodObservations(input: {
  pdfModel?: PdfExtractionResult;
  xlsxModel?: XlsxWorkbookModel;
}): { obs: PeriodMetricObs[]; sourceName: string; warnings: string[] } {
  const pdfExtracted = input.pdfModel ? extractPdfObs(input.pdfModel) : null;
  const pdfPeriods = pdfExtracted ? new Set(pdfExtracted.obs.map((o) => o.periodKey)).size : 0;
  // RT15-07: Only short-circuit on PDF when PDF actually has >= 2 distinct periods; otherwise check XLSX fallback!
  if (pdfExtracted && pdfPeriods >= 2) {
    return { obs: pdfExtracted.obs, sourceName: input.pdfModel!.fileName, warnings: pdfExtracted.warnings };
  }
  if (input.xlsxModel) {
    const xlsxObs = extractXlsxObs(input.xlsxModel);
    const xlsxPeriods = new Set(xlsxObs.map((o) => o.periodKey)).size;
    if (xlsxPeriods >= 2 || pdfPeriods === 0) {
      return { obs: xlsxObs, sourceName: input.xlsxModel.fileName, warnings: [] };
    }
  }
  if (pdfExtracted) {
    return { obs: pdfExtracted.obs, sourceName: input.pdfModel!.fileName, warnings: pdfExtracted.warnings };
  }
  return { obs: [], sourceName: "document", warnings: [] };
}

/**
 * Compute a Multi-Period Financial Variance Bridge (`priorPeriod -> currentPeriod`) with exact BigInt
 * deltas, favorable/unfavorable polarity classification, and top driver ranking.
 */
export function computePeriodVarianceBridge(
  input: {
    pdfModel?: PdfExtractionResult;
    xlsxModel?: XlsxWorkbookModel;
  },
  opts?: {
    priorPeriod?: string;
    currentPeriod?: string;
  },
): PeriodVarianceBridgeReport {
  const { obs, sourceName, warnings } = extractPeriodObservations(input);

  // Collect distinct periods ordered chronologically (oldest -> newest)
  const periodLabelByKey = new Map<string, string>();
  for (const o of obs) {
    if (!periodLabelByKey.has(o.periodKey)) periodLabelByKey.set(o.periodKey, o.periodRaw);
  }
  const sortedKeys = [...periodLabelByKey.keys()].sort((a, b) => periodRecencyRank(a) - periodRecencyRank(b) || a.localeCompare(b));
  const availablePeriods = sortedKeys.map((k) => periodLabelByKey.get(k)!);

  if (sortedKeys.length < 2) {
    warnings.push(
      `Found ${sortedKeys.length} distinct reporting period(s) — at least 2 periods (e.g. Q3 2025 & Q4 2025) are required for a variance bridge.`,
    );
    return {
      sourceName,
      evaluatedAtIso: new Date().toISOString(),
      availablePeriods,
      priorPeriod: availablePeriods[0] ?? "N/A",
      currentPeriod: availablePeriods[availablePeriods.length - 1] ?? "N/A",
      items: [],
      topFavorable: [],
      topUnfavorable: [],
      totalFavorableCount: 0,
      totalUnfavorableCount: 0,
      warnings,
    };
  }

  const reqPriorKey = opts?.priorPeriod ? normalizePeriodKey(opts.priorPeriod) : "";
  const reqCurKey = opts?.currentPeriod ? normalizePeriodKey(opts.currentPeriod) : "";
  // RT15-06: Emit explicit warnings whenever user-supplied priorPeriod/currentPeriod is unrecognized!
  if (opts?.priorPeriod && (!reqPriorKey || !periodLabelByKey.has(reqPriorKey))) {
    warnings.push(
      `Requested prior period "${opts.priorPeriod}" was not found (available: ${availablePeriods.join(", ")}) — defaulted to "${periodLabelByKey.get(sortedKeys[sortedKeys.length - 2]!)!}".`,
    );
  }
  if (opts?.currentPeriod && (!reqCurKey || !periodLabelByKey.has(reqCurKey))) {
    warnings.push(
      `Requested current period "${opts.currentPeriod}" was not found (available: ${availablePeriods.join(", ")}) — defaulted to "${periodLabelByKey.get(sortedKeys[sortedKeys.length - 1]!)!}".`,
    );
  }
  const priorKey =
    reqPriorKey && periodLabelByKey.has(reqPriorKey) ? reqPriorKey : sortedKeys[sortedKeys.length - 2]!;
  const currentKey =
    reqCurKey && periodLabelByKey.has(reqCurKey) ? reqCurKey : sortedKeys[sortedKeys.length - 1]!;

  const priorLabel = periodLabelByKey.get(priorKey)!;
  const currentLabel = periodLabelByKey.get(currentKey)!;

  if (priorKey === currentKey) {
    warnings.push(`Prior and current periods are identical ("${priorLabel}") — select two distinct periods.`);
  }

  // RT15-16: Pair by (scopeKey, normLabel, isPercent) first so different tables/sheets never silently cross-pair!
  const priorScoped = new Map<string, PeriodMetricObs>();
  const currentScoped = new Map<string, PeriodMetricObs>();
  const priorGlobal = new Map<string, PeriodMetricObs>();
  const currentGlobal = new Map<string, PeriodMetricObs>();
  for (const o of obs) {
    const sKey = `${o.scopeKey}|${o.normLabel}|${o.isPercent ? "P" : "M"}`;
    const gKey = `${o.normLabel}|${o.isPercent ? "P" : "M"}`;
    if (o.periodKey === priorKey) {
      if (!priorScoped.has(sKey)) priorScoped.set(sKey, o);
      if (!priorGlobal.has(gKey)) priorGlobal.set(gKey, o);
    }
    if (o.periodKey === currentKey) {
      if (!currentScoped.has(sKey)) currentScoped.set(sKey, o);
      if (!currentGlobal.has(gKey)) currentGlobal.set(gKey, o);
    }
  }

  // Prefer same-scope (same table/sheet) pairs; only fall back across scopes when a label appears in strictly one scope per period
  const matchedPairs: Array<{ pri: PeriodMetricObs; cur: PeriodMetricObs }> = [];
  const usedGlobalKeys = new Set<string>();
  for (const [sKey, cur] of currentScoped.entries()) {
    const pri = priorScoped.get(sKey);
    if (!pri) continue;
    const gKey = `${cur.normLabel}|${cur.isPercent ? "P" : "M"}`;
    if (usedGlobalKeys.has(gKey)) continue;
    usedGlobalKeys.add(gKey);
    matchedPairs.push({ pri, cur });
  }
  for (const [gKey, cur] of currentGlobal.entries()) {
    if (usedGlobalKeys.has(gKey)) continue;
    const pri = priorGlobal.get(gKey);
    if (!pri) continue;
    usedGlobalKeys.add(gKey);
    matchedPairs.push({ pri, cur });
  }

  const items: VarianceLineItem[] = [];
  let seq = 1;

  for (const { pri, cur } of matchedPairs) {
    if (pri.currency && cur.currency && pri.currency !== cur.currency) {
      warnings.push(`Skipped "${cur.label}" due to currency mismatch (${pri.currency} vs ${cur.currency}).`);
      continue;
    }

    const deltaMicro = cur.valueMicro - pri.valueMicro;
    const isCost = isExpenseOrDebtLabel(cur.normLabel);
    const signFlipped =
      (pri.valueMicro > 0n && cur.valueMicro < 0n) || (pri.valueMicro < 0n && cur.valueMicro > 0n);

    let deltaPct: number | undefined;
    let deltaBps: number | undefined;
    if (cur.isPercent) {
      // Percentage line item: delta in percentage points -> bps = pp * 100
      deltaBps = Number(deltaMicro) / Number(DECIMAL_SCALE) * 100;
    } else if (pri.valueMicro !== 0n && !signFlipped) {
      const denomAbs = pri.valueMicro < 0n ? -pri.valueMicro : pri.valueMicro;
      const ratioScaled = (deltaMicro * 1_000_000n) / denomAbs;
      deltaPct = Number(ratioScaled) / 1_000_000;
      deltaBps = deltaPct * 10_000;
    }

    let direction: VarianceDirection = "NEUTRAL";
    if (deltaMicro !== 0n) {
      if (isCost) {
        // RT15-05: If both expenses use parenthetical negative convention (<= 0), more negative (larger |x|) is UNFAVORABLE;
        // otherwise (positive expense convention OR expense reversing to a negative credit/refund), lower signed value is FAVORABLE!
        if (pri.valueMicro <= 0n && cur.valueMicro <= 0n) {
          const priorAbs = -pri.valueMicro;
          const curAbs = -cur.valueMicro;
          direction = curAbs > priorAbs ? "UNFAVORABLE" : curAbs < priorAbs ? "FAVORABLE" : "NEUTRAL";
        } else {
          direction = deltaMicro < 0n ? "FAVORABLE" : "UNFAVORABLE";
        }
      } else {
        direction = deltaMicro > 0n ? "FAVORABLE" : "UNFAVORABLE";
      }
    }

    items.push({
      id: `VAR-${seq++}`,
      label: cur.label,
      isCostOrLiability: isCost,
      isPercent: cur.isPercent,
      currency: cur.currency ?? pri.currency,
      priorPeriod: priorLabel,
      currentPeriod: currentLabel,
      priorMicro: pri.valueMicro,
      currentMicro: cur.valueMicro,
      deltaMicro,
      deltaPct,
      deltaBps,
      direction,
      signFlipped,
    });
  }

  // Sort by absolute monetary magnitude descending (putting monetary items before percentage-only items)
  items.sort((a, b) => {
    if (a.isPercent !== b.isPercent) return a.isPercent ? 1 : -1;
    const absA = a.deltaMicro < 0n ? -a.deltaMicro : a.deltaMicro;
    const absB = b.deltaMicro < 0n ? -b.deltaMicro : b.deltaMicro;
    return absB > absA ? 1 : absB < absA ? -1 : a.label.localeCompare(b.label);
  });

  const monetary = items.filter((i) => !i.isPercent);
  const topFavorable = monetary.filter((i) => i.direction === "FAVORABLE").slice(0, 5);
  const topUnfavorable = monetary.filter((i) => i.direction === "UNFAVORABLE").slice(0, 5);

  return {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    availablePeriods,
    priorPeriod: priorLabel,
    currentPeriod: currentLabel,
    items,
    topFavorable,
    topUnfavorable,
    totalFavorableCount: items.filter((i) => i.direction === "FAVORABLE").length,
    totalUnfavorableCount: items.filter((i) => i.direction === "UNFAVORABLE").length,
    warnings,
  };
}

/** RT15-16: Strip ASCII control/ANSI characters in addition to HTML/Markdown metacharacters! */
function escMd(s: string): string {
  return s
    .replace(/[\r\n]+/g, " ")
    .replace(/[\x00-\x1f\x7f]/g, "?")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/\|/g, "\\|")
    .replace(/`/g, "\\`");
}

function codeSpan(raw: string): string {
  const clean = raw.replace(/[\r\n]+/g, " ").replace(/[\x00-\x1f\x7f]/g, "?");
  const runs = clean.match(/`+/g);
  const maxRun = runs ? Math.max(...runs.map((r) => r.length)) : 0;
  const fence = "`".repeat(maxRun + 1);
  const pad = clean.startsWith("`") || clean.endsWith("`");
  return pad ? `${fence} ${clean} ${fence}` : `${fence}${clean}${fence}`;
}

/**
 * Build a board-ready Markdown Multi-Period Variance Bridge Memo.
 */
export function buildVarianceBridgeMarkdown(
  report: PeriodVarianceBridgeReport,
  engagement?: EngagementMetadata,
): string {
  const lines: string[] = [];
  lines.push("# Crossfoot Multi-Period Financial Variance Bridge");
  lines.push("");
  if (engagement?.clientName) lines.push(`- **Client / Entity:** ${escMd(engagement.clientName)}`);
  if (engagement?.engagementPeriod) lines.push(`- **Engagement:** ${escMd(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy) lines.push(`- **Prepared By:** ${escMd(engagement.preparedBy)}`);
  lines.push(`- **Source:** ${codeSpan(report.sourceName)}`);
  lines.push(
    `- **Comparison:** **${escMd(report.priorPeriod)} → ${escMd(report.currentPeriod)}** (${report.items.length} matched lines · ${report.totalFavorableCount} Favorable · ${report.totalUnfavorableCount} Unfavorable)`,
  );
  for (const w of report.warnings) lines.push(`- **NOTE:** ${escMd(w)}`);
  lines.push("");
  lines.push(`| Line Item | ${escMd(report.priorPeriod)} | ${escMd(report.currentPeriod)} | Variance (Δ) | Δ % / bps | Polarity |`);
  lines.push("| --- | --- | --- | --- | --- | --- |");

  for (const it of report.items) {
    const priStr = formatMoneyMicro(it.priorMicro, it.isPercent, it.currency);
    const curStr = formatMoneyMicro(it.currentMicro, it.isPercent, it.currency);
    const deltaSign = it.deltaMicro > 0n ? "+" : "";
    const delStr = `${deltaSign}${formatMoneyMicro(it.deltaMicro, it.isPercent, it.currency)}`;
    const pctStr = it.isPercent
      ? it.deltaBps !== undefined
        ? `${it.deltaBps >= 0 ? "+" : ""}${Math.round(it.deltaBps)} bps`
        : "—"
      : it.deltaPct !== undefined
        ? `${it.deltaPct >= 0 ? "+" : ""}${(it.deltaPct * 100).toFixed(1)}%`
        : it.signFlipped
          ? "SIGN FLIP"
          : "N/M";
    lines.push(
      `| ${escMd(it.label)} | ${priStr} | ${curStr} | ${delStr} | ${pctStr} | **${it.direction}** |`,
    );
  }
  lines.push("");
  lines.push(`_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (exact BigInt period variance bridge)._`);
  return lines.join("\n");
}
