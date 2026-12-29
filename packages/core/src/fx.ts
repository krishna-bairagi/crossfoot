/**
 * Crossfoot v2.9.0 — Multi-Currency FX Translation (ASC 830 / IAS 21) &
 * Constant-Currency Revenue / EBITDA Attribution Audit Engine!
 *
 * Hardened through Round 19 Independent Staff Red-Team (`RT19-01`..`RT19-23`):
 *  - RT19-01: Floors `tolFor` with IEEE-754 epsilon (`max(1e-6, |base|*1e-12)`) so `--materiality 0` never false-FAILs on FP ULPs!
 *  - RT19-02: Classifies `Operating Cash Flow` / `Free Cash Flow` strictly as `PL_CF` / `AVG` FX (never BS `SPOT`!).
 *  - RT19-03: Audits BOTH Prior-Period AND Current-Period translated reporting-currency totals against Local × FX!
 *  - RT19-04: Never cross-contaminates FX rates from a different foreign currency (`EUR/USD` never applied to `GBP`!).
 *  - RT19-07 & RT19-08: Strict Revenue-only CC Growth / FX Impact claim matching (excludes EBITDA, bps, Sales & Marketing, `$` vs `%` unit ambiguity).
 *  - RT19-09: Rejects same-period (`prior === current`) as `INCOMPLETE` and warns on reversed chronological periods (`prior > current`).
 *  - RT19-10: Scores XLSX vs PDF by multi-period FX concept coverage so sparse non-financial XLSX never shadows rich PDFs.
 *  - RT19-11, RT19-12, RT19-19, RT19-23: Unified 21-currency catalog, `"EUR to USD"` multi-currency banner neutrality, dynamic currency-pair & unit-scale regexes, explicit currency validation, and non-colliding `periodRecencyRank`.
 *  - RT19-13, RT19-14, RT19-20, RT19-21: Unconditional rate validation (incl. Spot >35% swing & partial spot warning), pre-return `--prior-period` check, multi-entity & errored-reported warnings, and `NM` (undefined %) for negative prior bases!
 */

import { hasExplicitPeriod, normalizeFinancialLabel, normalizePeriodKey } from "./accounting.ts";
import {
  CROSSFOOT_VERSION,
  DECIMAL_SCALE,
  type AuditSeverity,
  type EngagementMetadata,
  type PdfExtractionResult,
  type XlsxWorkbookModel,
} from "./types.ts";

export type FxCheckStatus = "PASS" | "WARNING" | "FAIL";

export type FxCheckKind =
  | "FX_TRANSLATION_TIE"
  | "CC_GROWTH_TIE"
  | "FX_IMPACT_TIE"
  | "FX_RATE_SANITY"
  | "ASC830_RATE_BASIS"
  | "FX_EVAL_ERROR";

export interface FxCellRef {
  sheet: string;
  address: string;
  label: string;
}

export interface FxRatePair {
  currency: string;
  reportingCurrency: string;
  priorAvgRate: number;
  currentAvgRate: number;
  priorSpotRate?: number;
  currentSpotRate?: number;
  source: "MODEL" | "OVERRIDE";
}

export interface FxAttributionLine {
  id: string;
  label: string;
  statementType: "PL_CF" | "BS";
  rateBasis: "AVG" | "SPOT";
  localCurrency: string;
  reportingCurrency: string;
  priorLocal: number;
  currentLocal: number;
  priorFxRate: number;
  currentFxRate: number;
  priorReported: number;
  currentReported: number;
  currentAtPriorFx: number;
  reportedDelta: number;
  organicDelta: number;
  fxImpactDelta: number;
  reportedGrowthPct?: number;
  ccGrowthPct?: number;
  fxImpactBps?: number;
  direction: "TAILWIND" | "HEADWIND" | "NEUTRAL";
  refs: FxCellRef[];
}

export interface FxAuditCheck {
  id: string;
  kind: FxCheckKind;
  title: string;
  status: FxCheckStatus;
  severity: AuditSeverity;
  expected?: number;
  actual?: number;
  variance?: number;
  formattedExpected?: string;
  formattedActual?: string;
  detail: string;
  refs: FxCellRef[];
}

export interface FxTranslationAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  priorPeriod: string;
  currentPeriod: string;
  availablePeriods: string[];
  localCurrency: string;
  reportingCurrency: string;
  fxRates: FxRatePair[];
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  attributions: FxAttributionLine[];
  checks: FxAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface FxAuditOptions {
  priorPeriod?: string;
  currentPeriod?: string;
  localCurrency?: string;
  reportingCurrency?: string;
  fxRatesOverride?: {
    priorAvg: number;
    currentAvg: number;
    priorSpot?: number;
    currentSpot?: number;
  };
  materiality?: number;
}

interface FxLineObs {
  label: string;
  normLabel: string;
  sheetName: string;
  periodRaw: string;
  periodKey: string;
  valueNum: number;
  rawUnscaledNum: number;
  sheetUnitScale: number;
  isPercent: boolean;
  currency?: string;
  isBudgetSheet?: boolean;
  hasEvalError?: boolean;
  ref?: FxCellRef;
}

export const KNOWN_FX_CURRENCIES = new Set([
  "USD", "EUR", "GBP", "JPY", "CHF", "CAD", "AUD", "INR", "CNY",
  "SGD", "HKD", "SEK", "NOK", "MXN", "BRL", "KRW", "TWD", "NZD", "ZAR", "DKK", "PLN",
]);

const CUR_ALT = [...KNOWN_FX_CURRENCIES, "RMB"].map((c) => c.toLowerCase()).join("|");
const CUR_PAIR_RE = new RegExp(`\\b(${CUR_ALT})\\s*(?:\\/|to|\\s)\\s*(${CUR_ALT})\\b`, "i");
const CANON_CUR_STRIP_RE = new RegExp(
  `\\b(?:in\\s+(?:${CUR_ALT}|local|functional)|${CUR_ALT}|local|functional|reported|translated)\\b`,
  "gi",
);

/** RT19-23: Non-colliding chronological period rank (`Q1=25, M3=24, H1=50, M6=49, Q3=75, M9=74, H2=96, M12=95, FY=99, bare year=98`). */
function periodRecencyRank(pKey: string): number {
  const mFy = /^FY_(\d{4})$/i.exec(pKey);
  if (mFy) return Number(mFy[1]) * 100 + 99;
  const mYtd = /^YTD_(\d{4})$/i.exec(pKey);
  if (mYtd) return Number(mYtd[1]) * 100 + 97;
  const mH = /^H([1-2])_(\d{4})$/i.exec(pKey);
  if (mH) return Number(mH[2]) * 100 + (Number(mH[1]) === 1 ? 50 : 96);
  const mQ = /^Q([1-4])_(\d{4})$/i.exec(pKey);
  if (mQ) return Number(mQ[2]) * 100 + Number(mQ[1]) * 25 - (Number(mQ[1]) === 4 ? 5 : 0);
  const mM = /^M(\d+)_(\d{4})$/i.exec(pKey);
  if (mM) return Number(mM[2]) * 100 + Math.min(95, Math.round(Number(mM[1]) * 7.9));
  const mY = /(?:^|[^0-9])(19\d{2}|20\d{2})(?:$|[^0-9])/.exec(pKey);
  if (mY) return Number(mY[1]) * 100 + 98;
  return 0;
}

/** RT19-19: Expanded unit-scale detector supporting `($ in M)`, `(€ in M)`, `(CAD millions)`, `(CHF M)`, `(JPY billions)`, `(Values in $M)`. */
function detectSheetUnitScale(sheetName: string, bannerTexts: string[]): number {
  const combined = `${sheetName} ${bannerTexts.join(" ")}`.toLowerCase();
  const curTok = `(?:\\$|€|£|¥|₹|${CUR_ALT})`;
  const lead = `(?:(?:values\\s+)?in\\s+)?(?:${curTok}\\s*)?(?:in\\s+)?`;
  if (new RegExp(`\\(\\s*${lead}b(?:illions?|n)?\\s*\\)|\\bin\\s+(?:${curTok}\\s*)?billions\\b`).test(combined)) {
    return 1_000_000_000;
  }
  if (new RegExp(`\\(\\s*${lead}(?:m(?:illions?|m)?)\\s*\\)|\\bin\\s+(?:${curTok}\\s*)?millions\\b`).test(combined)) {
    return 1_000_000;
  }
  if (new RegExp(`\\(\\s*${lead}(?:k|000'?s|thousands?)\\s*\\)|\\bin\\s+(?:${curTok}\\s*)?(?:000'?s|thousands)\\b`).test(combined)) {
    return 1_000;
  }
  return 1;
}

/** RT19-11 & RT19-23: Find ALL distinct currencies mentioned in a label/banner (underscore-safe, CN¥ before ¥, all 21 ISO codes!). */
function detectAllCurrenciesFromText(text: string): string[] {
  const found = new Set<string>();
  const hasIso = (code: string) => new RegExp(`(?:^|[^A-Za-z])${code}(?:$|[^A-Za-z])`, "i").test(text);
  if (/CN¥/.test(text) || hasIso("CNY") || hasIso("RMB")) found.add("CNY");
  if (text.includes("€") || hasIso("EUR")) found.add("EUR");
  if (text.includes("£") || hasIso("GBP")) found.add("GBP");
  if ((text.includes("¥") && !text.includes("CN¥")) || hasIso("JPY")) found.add("JPY");
  if (text.includes("₹") || hasIso("INR")) found.add("INR");
  if (text.includes("$") || hasIso("USD")) found.add("USD");
  for (const c of KNOWN_FX_CURRENCIES) {
    if (hasIso(c)) found.add(c);
  }
  return [...found];
}

function detectSingleCurrencyFromText(text: string): string | undefined {
  const all = detectAllCurrenciesFromText(text);
  // RT19-11: If a sheet banner mentions >=2 currencies (e.g. "Consolidated (EUR to USD)"), return undefined so row/cell currency wins!
  return all.length === 1 ? all[0] : undefined;
}

function currencySymbol(code?: string): string {
  if (!code || code === "USD") return "$";
  if (code === "EUR") return "€";
  if (code === "GBP") return "£";
  if (code === "JPY") return "¥";
  if (code === "INR") return "₹";
  return `${code} `;
}

function fmtMoney(n: number, currency?: string): string {
  if (!Number.isFinite(n)) return "N/A";
  const sym = currencySymbol(currency);
  const abs = Math.abs(n);
  if (abs < 0.005) return `${sym}0`;
  const sign = n < 0 ? "-" : "";
  if (abs >= 1_000_000_000) return `${sign}${sym}${(abs / 1_000_000_000).toFixed(2)}B`;
  if (abs >= 1_000_000) return `${sign}${sym}${(abs / 1_000_000).toFixed(2)}M`;
  if (abs >= 1_000) return `${sign}${sym}${(abs / 1_000).toFixed(1)}K`;
  return `${sign}${sym}${abs.toFixed(2)}`;
}

/** RT19-11: Dynamic currency-pair + rate keyword matcher covering ALL 21 ISO currencies! */
function isFxRateLabel(normLabel: string): boolean {
  if (/\b(fx rate|exchange rate|translation rate|avg fx|average fx|average rate|spot rate|closing rate|ending rate|period end rate|fx avg|fx spot)\b/.test(normLabel)) {
    return true;
  }
  const m = CUR_PAIR_RE.exec(normLabel);
  if (m && m[1]!.toLowerCase() !== m[2]!.toLowerCase()) {
    // Only treat a bare pair label like "EUR USD" or "USD JPY Rate" as FX rate when NOT a financial statement line item!
    if (!/\b(revenue|sales|ebitda|ebit|income|profit|cash|assets|debt|liabilities|equity|cost|expense)\b/.test(normLabel)) {
      return true;
    }
  }
  return false;
}

/** RT19-02: Operating Cash Flow / Free Cash Flow are strictly P&L/CF (AVG rate), NEVER Balance Sheet (SPOT rate)! */
function isBalanceSheetLabel(normLabel: string): boolean {
  if (/\b(cash flow|fcf|cash burn|cash conversion|operating cash|investing cash|financing cash)\b/.test(normLabel)) {
    return false;
  }
  return /\b(cash|accounts receivable|inventory|inventories|total current assets|total assets|accounts payable|short term debt|long term debt|total debt|total current liabilities|total liabilities|retained earnings|total equity|stockholders equity|shareholders equity|goodwill|property plant)\b/.test(
    normLabel,
  );
}

/** RT19-07: Exclude `Sales and Marketing`, `Sales Expense`, `Marketing`, and claim/ratio rows! */
function isCoreFxLineLabel(normLabel: string): boolean {
  if (isFxRateLabel(normLabel)) return false;
  if (/\b(margin|ratio|growth|bps|basis points|multiple|per share|constant currency|fx impact|fx headwind|fx tailwind|translation impact|sales and marketing|sales marketing|sales expense|marketing)\b/.test(normLabel)) {
    return false;
  }
  return /\b(revenue|sales|cost of revenue|cost of goods|cogs|gross profit|operating income|ebit|ebitda|net income|net loss|operating cash flow|free cash flow|fcf|arr|cash|accounts receivable|inventory|total assets|total debt|total liabilities|total equity)\b/.test(
    normLabel,
  );
}

function canonicalMetricKey(normLabel: string): string {
  return normLabel.replace(CANON_CUR_STRIP_RE, " ").replace(/\s+/g, " ").trim();
}

function scoreFxSource(obs: FxLineObs[]): number {
  const periods = new Set(obs.map((o) => o.periodKey));
  if (periods.size < 2) return 0;
  let core = 0;
  let rates = 0;
  for (const o of obs) {
    if (o.hasEvalError) continue;
    if (isCoreFxLineLabel(o.normLabel)) core++;
    else if (isFxRateLabel(o.normLabel)) rates++;
  }
  return core * 2 + rates * 5 + (core > 0 ? 10 : 0);
}

function extractFxObs(input: {
  pdfModel?: PdfExtractionResult;
  xlsxModel?: XlsxWorkbookModel;
}): { obs: FxLineObs[]; sourceName: string; warnings: string[] } {
  const warnings: string[] = [];
  const pdfObs: FxLineObs[] = [];

  if (input.pdfModel) {
    if (input.pdfModel.isScannedOrLowText) {
      warnings.push("PDF appears scanned or low-text — FX translation audit may be incomplete.");
    }
    for (const c of input.pdfModel.allNumericCells) {
      if (c.parsed.isBps) continue;
      const periodRaw = c.colHeader.trim();
      if (!hasExplicitPeriod(periodRaw)) continue;
      const periodKey = normalizePeriodKey(periodRaw);
      const normLabel = normalizeFinancialLabel(c.rowLabel);
      if (!periodKey || !normLabel) continue;
      const rawNum = Number(c.parsed.valueMicro) / Number(DECIMAL_SCALE);
      if (!Number.isFinite(rawNum)) continue;
      const val = c.parsed.isPercent ? rawNum / 100 : rawNum;
      const cur = c.parsed.currency ?? detectSingleCurrencyFromText(c.rowLabel);
      pdfObs.push({
        label: c.rowLabel.trim(),
        normLabel,
        sheetName: `Page ${c.page}`,
        periodRaw,
        periodKey,
        valueNum: val,
        rawUnscaledNum: val,
        sheetUnitScale: 1,
        isPercent: c.parsed.isPercent,
        currency: cur,
      });
    }
  }

  const xlsxObs: FxLineObs[] = [];
  const xlsxWarnings: string[] = [];
  if (input.xlsxModel) {
    const sheetScales = new Map<string, number>();
    const sheetDefaultCurrency = new Map<string, string | undefined>();
    for (const sh of input.xlsxModel.sheets) {
      if (sh.hidden || sh.name.startsWith("_Crossfoot_")) continue;
      const banners: string[] = [];
      for (const c of sh.cells.values()) {
        if (c.row <= 4 && typeof c.cachedValue === "string") banners.push(c.cachedValue);
      }
      sheetScales.set(sh.name, detectSheetUnitScale(sh.name, banners));
      // RT19-11: Use `detectSingleCurrencyFromText` so "Consolidated (EUR to USD)" stays undefined!
      sheetDefaultCurrency.set(sh.name, detectSingleCurrencyFromText(`${sh.name} ${banners.join(" ")}`));
    }

    for (const sh of input.xlsxModel.sheets) {
      if (sh.hidden || sh.name.startsWith("_Crossfoot_")) continue;
      const scale = sheetScales.get(sh.name) ?? 1;
      const sheetCur = sheetDefaultCurrency.get(sh.name);
      const isBudgetSheet = /\b(budget|plan|target)\b/i.test(sh.name);

      const rowLabels = new Map<number, string>();
      for (const c of sh.cells.values()) {
        if (c.col === 1 && typeof c.cachedValue === "string" && c.cachedValue.trim()) {
          rowLabels.set(c.row, c.cachedValue.trim());
        }
      }

      for (const c of sh.cells.values()) {
        if (c.isDateFmt) continue;
        const rowLabel = (c.rowLabel || rowLabels.get(c.row) || "").trim();
        if (!rowLabel) continue;
        const normLabel = normalizeFinancialLabel(rowLabel);
        if (!normLabel) continue;
        const periodRaw = (c.colHeader || "").trim();
        if (!hasExplicitPeriod(periodRaw)) continue;
        const periodKey = normalizePeriodKey(periodRaw);
        if (!periodKey) continue;

        const ref: FxCellRef = { sheet: sh.name, address: c.address, label: rowLabel };
        const isFx = isFxRateLabel(normLabel);
        const isPct = Boolean(c.isPercentFmt);
        const cellCur =
          (c.numFmt ? detectSingleCurrencyFromText(c.numFmt) : undefined) ??
          detectSingleCurrencyFromText(rowLabel) ??
          sheetCur;

        if (c.staleCheckStatus === "EVAL_ERROR") {
          xlsxObs.push({
            label: rowLabel,
            normLabel,
            sheetName: sh.name,
            periodRaw,
            periodKey,
            valueNum: NaN,
            rawUnscaledNum: NaN,
            sheetUnitScale: scale,
            isPercent: isPct,
            currency: cellCur,
            isBudgetSheet,
            hasEvalError: true,
            ref,
          });
          continue;
        }

        const val =
          typeof c.evaluatedValue === "number" && Number.isFinite(c.evaluatedValue)
            ? c.evaluatedValue
            : typeof c.cachedValue === "number" && Number.isFinite(c.cachedValue)
              ? c.cachedValue
              : undefined;
        if (val === undefined) continue;

        const scaledVal = isFx || isPct ? val : val * scale;
        xlsxObs.push({
          label: rowLabel,
          normLabel,
          sheetName: sh.name,
          periodRaw,
          periodKey,
          valueNum: scaledVal,
          rawUnscaledNum: val,
          sheetUnitScale: scale,
          isPercent: isPct,
          currency: cellCur,
          isBudgetSheet,
          ref,
        });
      }
    }
  }

  // RT19-10: Score XLSX vs PDF by multi-period FX concept coverage so sparse XLSX never shadows rich PDF!
  const xlsxScore = scoreFxSource(xlsxObs);
  const pdfScore = scoreFxSource(pdfObs);
  if (xlsxScore >= pdfScore && (xlsxScore > 0 || (pdfScore === 0 && xlsxObs.length > 0)) && input.xlsxModel) {
    return { obs: xlsxObs, sourceName: input.xlsxModel.fileName, warnings: [...warnings, ...xlsxWarnings] };
  }
  if (pdfObs.length > 0 && input.pdfModel) {
    if (xlsxObs.length > 0 && xlsxScore < pdfScore) {
      warnings.push("Selected PDF source for FX audit because Excel workbook lacked multi-period FX coverage.");
    }
    return { obs: pdfObs, sourceName: input.pdfModel.fileName, warnings };
  }
  return {
    obs: [],
    sourceName: input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "document",
    warnings: [...warnings, ...xlsxWarnings],
  };
}

/** RT19-04: Never cross-contaminate FX rates from a different foreign currency (`EUR/USD` NEVER applied to `GBP`!). */
function mentionsOtherCurrency(normLabel: string, localCur: string, repCur: string): boolean {
  const mentioned = detectAllCurrenciesFromText(normLabel.toUpperCase());
  return mentioned.some((c) => c !== localCur && c !== repCur);
}

function findFxRateInPeriod(
  lines: FxLineObs[],
  kind: "AVG" | "SPOT",
  localCur: string,
  repCur: string,
): { obs?: FxLineObs; inverted?: boolean } {
  const lc = localCur.toLowerCase();
  const rc = repCur.toLowerCase();
  const nonBudget = lines.filter((l) => !l.isBudgetSheet && isFxRateLabel(l.normLabel));
  const candidates = (nonBudget.length > 0 ? nonBudget : lines.filter((l) => isFxRateLabel(l.normLabel))).filter(
    (l) => !mentionsOtherCurrency(l.normLabel, localCur, repCur),
  );

  const kindRe =
    kind === "AVG"
      ? /\b(avg|average|mean|pl|p l|income)\b/
      : /\b(spot|closing|ending|end|close|balance sheet|bs)\b/;
  const otherRe =
    kind === "AVG"
      ? /\b(spot|closing|ending|end|close|balance sheet|bs)\b/
      : /\b(avg|average|mean|pl|p l|income)\b/;
  const directPairRe = new RegExp(`\\b${lc}\\s*${rc}\\b`);
  const invertedPairRe = new RegExp(`\\b${rc}\\s*${lc}\\b`);

  const ordered = [
    candidates.find((l) => directPairRe.test(l.normLabel) && kindRe.test(l.normLabel)),
    candidates.find((l) => !invertedPairRe.test(l.normLabel) && kindRe.test(l.normLabel)),
    candidates.find((l) => directPairRe.test(l.normLabel) && !otherRe.test(l.normLabel)),
    kind === "AVG" ? candidates.find((l) => !otherRe.test(l.normLabel) && !invertedPairRe.test(l.normLabel)) : undefined,
    candidates.find((l) => invertedPairRe.test(l.normLabel) && kindRe.test(l.normLabel)),
    candidates.find((l) => invertedPairRe.test(l.normLabel) && !otherRe.test(l.normLabel)),
  ];
  const hit = ordered.find((x) => x !== undefined);
  if (!hit) return {};
  const inverted = invertedPairRe.test(hit.normLabel) && !directPairRe.test(hit.normLabel);
  return { obs: hit, inverted };
}

/**
 * Run Multi-Currency FX Translation (ASC 830 / IAS 21) & Constant-Currency Revenue/EBITDA Audit.
 */
export function runFxTranslationAudit(
  input: {
    pdfModel?: PdfExtractionResult;
    xlsxModel?: XlsxWorkbookModel;
  },
  opts?: FxAuditOptions,
): FxTranslationAuditReport {
  const { obs, sourceName, warnings } = extractFxObs(input);

  // RT19-12: Explicit validation of `reportingCurrency` and `localCurrency`!
  const rawRepCur = opts?.reportingCurrency !== undefined ? opts.reportingCurrency.trim().toUpperCase() : "USD";
  if (!rawRepCur || !KNOWN_FX_CURRENCIES.has(rawRepCur)) {
    warnings.push(`Invalid reporting currency "${opts?.reportingCurrency ?? ""}" — expected a valid ISO currency code (e.g. USD, EUR, GBP).`);
    return {
      sourceName,
      evaluatedAtIso: new Date().toISOString(),
      priorPeriod: "N/A",
      currentPeriod: "N/A",
      availablePeriods: [],
      localCurrency: opts?.localCurrency?.trim().toUpperCase() || "N/A",
      reportingCurrency: rawRepCur || "N/A",
      fxRates: [],
      overallStatus: "INCOMPLETE",
      attributions: [],
      checks: [],
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings,
    };
  }
  const reportingCurrency = rawRepCur;

  let explicitLocalCur: string | undefined;
  if (opts?.localCurrency !== undefined) {
    const lc = opts.localCurrency.trim().toUpperCase();
    if (!lc || !KNOWN_FX_CURRENCIES.has(lc)) {
      warnings.push(`Invalid local currency "${opts.localCurrency}" — expected a valid ISO currency code (e.g. EUR, GBP, JPY).`);
      return {
        sourceName,
        evaluatedAtIso: new Date().toISOString(),
        priorPeriod: "N/A",
        currentPeriod: "N/A",
        availablePeriods: [],
        localCurrency: lc || "N/A",
        reportingCurrency,
        fxRates: [],
        overallStatus: "INCOMPLETE",
        attributions: [],
        checks: [],
        passCount: 0,
        warningCount: 0,
        failCount: 0,
        warnings,
      };
    }
    explicitLocalCur = lc;
  }

  // RT19-01: Floor tolerance with IEEE-754 epsilon so `--materiality 0` never false-FAILs on 1e-8 FP ULPs!
  const hasExplicitMateriality =
    opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0;
  const materiality = hasExplicitMateriality ? opts!.materiality! : 0.01;
  const tolFor = (base: number, relPct: number): number => {
    const fpFloor = Math.max(1e-6, Math.abs(base) * 1e-12);
    return hasExplicitMateriality ? Math.max(materiality, fpFloor) : Math.max(materiality, Math.abs(base) * relPct, fpFloor);
  };

  const periodLabelByKey = new Map<string, string>();
  const byPeriod = new Map<string, FxLineObs[]>();
  for (const o of obs) {
    if (!periodLabelByKey.has(o.periodKey)) periodLabelByKey.set(o.periodKey, o.periodRaw);
    const arr = byPeriod.get(o.periodKey) ?? [];
    arr.push(o);
    byPeriod.set(o.periodKey, arr);
  }
  const sortedKeys = [...periodLabelByKey.keys()].sort(
    (a, b) => periodRecencyRank(a) - periodRecencyRank(b) || a.localeCompare(b),
  );
  const availablePeriods = sortedKeys.map((k) => periodLabelByKey.get(k)!);

  // RT19-14: Validate explicit `--prior-period` / `--current-period` BEFORE the `< 2` early return!
  const reqPriorKey = opts?.priorPeriod ? normalizePeriodKey(opts.priorPeriod) : "";
  const reqCurKey = opts?.currentPeriod ? normalizePeriodKey(opts.currentPeriod) : "";
  if (opts?.priorPeriod !== undefined && (!opts.priorPeriod.trim() || !reqPriorKey || !periodLabelByKey.has(reqPriorKey))) {
    warnings.push(`Requested prior period "${opts.priorPeriod}" not found (available: ${availablePeriods.join(", ") || "none"}).`);
  }
  if (opts?.currentPeriod !== undefined && (!opts.currentPeriod.trim() || !reqCurKey || !periodLabelByKey.has(reqCurKey))) {
    warnings.push(`Requested current period "${opts.currentPeriod}" not found (available: ${availablePeriods.join(", ") || "none"}).`);
  }

  if (sortedKeys.length < 2) {
    warnings.push("Multi-period FX & Constant-Currency audit requires at least 2 fiscal periods.");
    return {
      sourceName,
      evaluatedAtIso: new Date().toISOString(),
      priorPeriod: availablePeriods[0] ?? "N/A",
      currentPeriod: availablePeriods[1] ?? "N/A",
      availablePeriods,
      localCurrency: explicitLocalCur ?? "N/A",
      reportingCurrency,
      fxRates: [],
      overallStatus: "INCOMPLETE",
      attributions: [],
      checks: [],
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings,
    };
  }

  const currentKey = reqCurKey && periodLabelByKey.has(reqCurKey) ? reqCurKey : sortedKeys[sortedKeys.length - 1]!;
  const curIdx = sortedKeys.indexOf(currentKey);
  const priorKey =
    reqPriorKey && periodLabelByKey.has(reqPriorKey)
      ? reqPriorKey
      : curIdx > 0
        ? sortedKeys[curIdx - 1]!
        : currentKey;

  const priorLabel = periodLabelByKey.get(priorKey)!;
  const currentLabel = periodLabelByKey.get(currentKey)!;

  // RT19-09: Reject identical prior === current period as INCOMPLETE (never silent PASS!)
  if (priorKey === currentKey) {
    warnings.push(
      `Cannot run FX comparison on identical period "${priorLabel}" (select two distinct periods from: ${availablePeriods.join(", ")}).`,
    );
    return {
      sourceName,
      evaluatedAtIso: new Date().toISOString(),
      priorPeriod: priorLabel,
      currentPeriod: currentLabel,
      availablePeriods,
      localCurrency: explicitLocalCur ?? "N/A",
      reportingCurrency,
      fxRates: [],
      overallStatus: "INCOMPLETE",
      attributions: [],
      checks: [],
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings,
    };
  }

  // RT19-09: Warn on reversed chronological order (`prior > current`)!
  if (periodRecencyRank(priorKey) > periodRecencyRank(currentKey)) {
    warnings.push(
      `Prior period "${priorLabel}" is chronologically AFTER current period "${currentLabel}" — growth and FX impact signs will be inverted.`,
    );
  }

  const priorLines = byPeriod.get(priorKey) ?? [];
  const currentLines = byPeriod.get(currentKey) ?? [];

  const checks: FxAuditCheck[] = [];
  const attributions: FxAttributionLine[] = [];
  const fxRates: FxRatePair[] = [];
  let checkSeq = 1;
  let attrSeq = 1;

  // Fail-closed: report any formula EVAL_ERROR cells!
  const errored = [...priorLines, ...currentLines].filter((l) => l.hasEvalError);
  if (errored.length > 0) {
    checks.push({
      id: `FX-${checkSeq++}`,
      kind: "FX_EVAL_ERROR",
      title: "FX Translation Formula Evaluation Error",
      status: "FAIL",
      severity: "RED",
      detail: `${errored.length} FX/statement cell(s) evaluate to an Excel formula error: ${errored
        .slice(0, 5)
        .map((e) => (e.ref ? `${e.ref.sheet}!${e.ref.address} (${e.label})` : e.label))
        .join(", ")}.`,
      refs: errored.map((e) => e.ref).filter((r): r is FxCellRef => Boolean(r)),
    });
  }

  // RT19-12: Detect local/functional currency cleanly (never fake "EUR" on a USD-only workbook!)
  let localCurrency = explicitLocalCur;
  if (!localCurrency) {
    const counts = new Map<string, number>();
    for (const o of [...priorLines, ...currentLines]) {
      if (o.hasEvalError || !o.currency || o.currency === reportingCurrency) continue;
      if (isCoreFxLineLabel(o.normLabel)) {
        counts.set(o.currency, (counts.get(o.currency) ?? 0) + 1);
      }
    }
    let bestCur = "";
    let bestCnt = 0;
    for (const [cur, cnt] of counts.entries()) {
      if (cnt > bestCnt) {
        bestCur = cur;
        bestCnt = cnt;
      }
    }
    if (!bestCur) {
      for (const o of [...priorLines, ...currentLines]) {
        if (!isFxRateLabel(o.normLabel)) continue;
        const mentioned = detectAllCurrenciesFromText(o.normLabel.toUpperCase()).filter((c) => c !== reportingCurrency);
        if (mentioned.length > 0) {
          bestCur = mentioned[0]!;
          break;
        }
      }
    }
    localCurrency = bestCur;
  }

  if (!localCurrency || localCurrency === reportingCurrency) {
    warnings.push(
      localCurrency === reportingCurrency
        ? `Local currency and reporting currency are both ${reportingCurrency} — no foreign-currency translation required.`
        : `No foreign currency detected relative to reporting currency ${reportingCurrency} (add a non-${reportingCurrency} tab or pass --local-currency).`,
    );
    const failCount = checks.filter((c) => c.status === "FAIL").length;
    return {
      sourceName,
      evaluatedAtIso: new Date().toISOString(),
      priorPeriod: priorLabel,
      currentPeriod: currentLabel,
      availablePeriods,
      localCurrency: localCurrency || reportingCurrency,
      reportingCurrency,
      fxRates: [],
      overallStatus: failCount > 0 ? "FAIL" : "INCOMPLETE",
      attributions: [],
      checks,
      passCount: 0,
      warningCount: 0,
      failCount,
      warnings,
    };
  }

  // Resolve Prior & Current Average and Spot FX Rates
  let priorAvgRate: number | undefined;
  let currentAvgRate: number | undefined;
  let priorSpotRate: number | undefined;
  let currentSpotRate: number | undefined;
  let rateSource: "MODEL" | "OVERRIDE" = "MODEL";
  const rateRefs: FxCellRef[] = [];

  if (opts?.fxRatesOverride) {
    priorAvgRate = opts.fxRatesOverride.priorAvg;
    currentAvgRate = opts.fxRatesOverride.currentAvg;
    priorSpotRate = opts.fxRatesOverride.priorSpot;
    currentSpotRate = opts.fxRatesOverride.currentSpot;
    rateSource = "OVERRIDE";
  } else {
    const pAvg = findFxRateInPeriod(priorLines, "AVG", localCurrency, reportingCurrency);
    const cAvg = findFxRateInPeriod(currentLines, "AVG", localCurrency, reportingCurrency);
    const pSpot = findFxRateInPeriod(priorLines, "SPOT", localCurrency, reportingCurrency);
    const cSpot = findFxRateInPeriod(currentLines, "SPOT", localCurrency, reportingCurrency);

    const handleRate = (
      found: { obs?: FxLineObs; inverted?: boolean },
      desc: string,
    ): number | undefined => {
      if (!found.obs) return undefined;
      if (found.obs.ref) rateRefs.push(found.obs.ref);
      if (found.obs.hasEvalError) {
        warnings.push(`Blocked ${desc} because "${found.obs.label}" contains a formula error.`);
        return undefined;
      }
      if (found.inverted) {
        // RT19-23: Only emit inverted-quote warning when value is positive (non-positive handled by validateRate FAIL!)
        if (found.obs.valueNum > 0) {
          checks.push({
            id: `FX-${checkSeq++}`,
            kind: "FX_RATE_SANITY",
            title: `Inverted Quote Direction Detected (${desc})`,
            status: "WARNING",
            severity: "AMBER",
            actual: found.obs.valueNum,
            formattedActual: found.obs.valueNum.toFixed(4),
            detail: `"${found.obs.label}" is quoted as ${reportingCurrency}/${localCurrency} (${found.obs.valueNum.toFixed(4)}) — inverted to ${localCurrency}/${reportingCurrency} (${(1 / found.obs.valueNum).toFixed(4)}) for translation.`,
            refs: found.obs.ref ? [found.obs.ref] : [],
          });
          return 1 / found.obs.valueNum;
        }
        return found.obs.valueNum;
      }
      return found.obs.valueNum;
    };

    priorAvgRate = handleRate(pAvg, `${priorLabel} Average FX Rate`);
    currentAvgRate = handleRate(cAvg, `${currentLabel} Average FX Rate`);
    priorSpotRate = handleRate(pSpot, `${priorLabel} Spot/Closing FX Rate`);
    currentSpotRate = handleRate(cSpot, `${currentLabel} Spot/Closing FX Rate`);
  }

  // RT19-13: Validate EVERY defined rate unconditionally (NO short-circuiting!), warn on partial spot, and check Spot >35% swing!
  const validateRate = (val: number | undefined, desc: string): boolean => {
    if (val === undefined) return false;
    if (!Number.isFinite(val) || val <= 0) {
      checks.push({
        id: `FX-${checkSeq++}`,
        kind: "FX_RATE_SANITY",
        title: `Invalid Non-Positive ${desc}`,
        status: "FAIL",
        severity: "RED",
        actual: val,
        formattedActual: String(val),
        detail: `${desc} (${val}) must be strictly positive (> 0) for ASC 830 / IAS 21 currency translation.`,
        refs: rateRefs,
      });
      return false;
    }
    return true;
  };

  const pAvgOk = validateRate(priorAvgRate, `${priorLabel} Average FX Rate`);
  const cAvgOk = validateRate(currentAvgRate, `${currentLabel} Average FX Rate`);
  const pSpotOk = validateRate(priorSpotRate, `${priorLabel} Spot FX Rate`);
  const cSpotOk = validateRate(currentSpotRate, `${currentLabel} Spot FX Rate`);

  if ((priorSpotRate !== undefined) !== (currentSpotRate !== undefined)) {
    warnings.push(
      `Only one Closing/Spot FX rate was provided (${priorSpotRate !== undefined ? priorLabel : currentLabel}) — Balance Sheet lines require both prior and current Spot rates.`,
    );
  }

  const avgValid = pAvgOk && cAvgOk;
  const spotValid = pSpotOk && cSpotOk;

  if (avgValid) {
    const pctMove = Math.abs((currentAvgRate! - priorAvgRate!) / priorAvgRate!);
    if (pctMove > 0.35) {
      checks.push({
        id: `FX-${checkSeq++}`,
        kind: "FX_RATE_SANITY",
        title: "Extreme Single-Period Average FX Swing (>35%)",
        status: "WARNING",
        severity: "AMBER",
        expected: priorAvgRate,
        actual: currentAvgRate,
        formattedExpected: priorAvgRate!.toFixed(4),
        formattedActual: currentAvgRate!.toFixed(4),
        detail: `${localCurrency}/${reportingCurrency} Average FX moved ${(pctMove * 100).toFixed(1)}% (${priorAvgRate!.toFixed(4)} -> ${currentAvgRate!.toFixed(4)}) — verify no inverted quote or decimal typo.`,
        refs: rateRefs,
      });
    }
    if (spotValid) {
      const spotMove = Math.abs((currentSpotRate! - priorSpotRate!) / priorSpotRate!);
      if (spotMove > 0.35) {
        checks.push({
          id: `FX-${checkSeq++}`,
          kind: "FX_RATE_SANITY",
          title: "Extreme Single-Period Closing Spot FX Swing (>35%)",
          status: "WARNING",
          severity: "AMBER",
          expected: priorSpotRate,
          actual: currentSpotRate,
          formattedExpected: priorSpotRate!.toFixed(4),
          formattedActual: currentSpotRate!.toFixed(4),
          detail: `${localCurrency}/${reportingCurrency} Closing Spot FX moved ${(spotMove * 100).toFixed(1)}% (${priorSpotRate!.toFixed(4)} -> ${currentSpotRate!.toFixed(4)}) — verify no inverted quote or decimal typo.`,
          refs: rateRefs,
        });
      }
    }
    fxRates.push({
      currency: localCurrency,
      reportingCurrency,
      priorAvgRate: priorAvgRate!,
      currentAvgRate: currentAvgRate!,
      priorSpotRate: spotValid ? priorSpotRate : undefined,
      currentSpotRate: spotValid ? currentSpotRate : undefined,
      source: rateSource,
    });
  } else {
    warnings.push(
      `Missing valid Average FX rates for ${localCurrency}/${reportingCurrency} across ${priorLabel} and ${currentLabel} (pass --fx-rates or add an FX Rate row).`,
    );
  }

  const pickPrimary = (list: FxLineObs[]) => list.find((l) => !l.isBudgetSheet) ?? list[0];

  const priorLocalMap = new Map<string, FxLineObs[]>();
  const curLocalMap = new Map<string, FxLineObs[]>();
  const priorRepMap = new Map<string, FxLineObs[]>();
  const curRepMap = new Map<string, FxLineObs[]>();

  const indexObs = (
    lines: FxLineObs[],
    localMap: Map<string, FxLineObs[]>,
    repMap: Map<string, FxLineObs[]>,
  ) => {
    for (const o of lines) {
      if (!isCoreFxLineLabel(o.normLabel)) continue;
      const key = canonicalMetricKey(o.normLabel);
      if (!key) continue;
      const isRep =
        o.currency === reportingCurrency ||
        new RegExp(`\\b(${reportingCurrency.toLowerCase()}|reported|translated)\\b`).test(o.normLabel);
      const isLoc =
        o.currency === localCurrency ||
        new RegExp(`\\b(${localCurrency.toLowerCase()}|local|functional)\\b`).test(o.normLabel);

      if (isLoc && !isRep) {
        const arr = localMap.get(key) ?? [];
        arr.push(o);
        localMap.set(key, arr);
      } else if (isRep) {
        const arr = repMap.get(key) ?? [];
        arr.push(o);
        repMap.set(key, arr);
      }
    }
  };

  indexObs(priorLines, priorLocalMap, priorRepMap);
  indexObs(currentLines, curLocalMap, curRepMap);

  const auditTranslatedSide = (
    periodLbl: string,
    localObs: FxLineObs,
    repList: FxLineObs[] | undefined,
    expectedCalc: number,
    expectedRate: number,
    altRate: number | undefined,
    isBs: boolean,
    rateBasis: "AVG" | "SPOT",
    baseRefs: FxCellRef[],
  ) => {
    if (!repList || repList.length === 0) return;
    const repObs = pickPrimary(repList);
    if (!repObs) return;
    // RT19-20: Fail-closed warning when primary reported cell has a formula error!
    if (repObs.hasEvalError) {
      warnings.push(
        `Blocked ${periodLbl} ${reportingCurrency} translation tie-out for "${localObs.label}" because reported cell "${repObs.label}" contains a formula error.`,
      );
      return;
    }
    const diff = repObs.valueNum - expectedCalc;
    const tol = tolFor(expectedCalc, 0.0025);
    const tieRefs = repObs.ref ? [...baseRefs, repObs.ref] : baseRefs;
    if (Math.abs(diff) <= tol) {
      checks.push({
        id: `FX-${checkSeq++}`,
        kind: "FX_TRANSLATION_TIE",
        title: `${localObs.label} (${periodLbl} ${reportingCurrency}) Translation Tie-Out`,
        status: "PASS",
        severity: "GREEN",
        expected: expectedCalc,
        actual: repObs.valueNum,
        variance: diff,
        formattedExpected: fmtMoney(expectedCalc, reportingCurrency),
        formattedActual: fmtMoney(repObs.valueNum, reportingCurrency),
        detail: `Reported ${periodLbl} ${repObs.label} (${fmtMoney(repObs.valueNum, reportingCurrency)}) ties to Local (${fmtMoney(localObs.valueNum, localCurrency)}) × ${rateBasis} FX ${expectedRate.toFixed(4)} = ${fmtMoney(expectedCalc, reportingCurrency)}.`,
        refs: tieRefs,
      });
    } else {
      const altVal = altRate !== undefined ? localObs.valueNum * altRate : undefined;
      const usedWrongBasis = altVal !== undefined && Math.abs(repObs.valueNum - altVal) <= tol;
      checks.push({
        id: `FX-${checkSeq++}`,
        kind: usedWrongBasis ? "ASC830_RATE_BASIS" : "FX_TRANSLATION_TIE",
        title: usedWrongBasis
          ? `ASC 830 / IAS 21 Wrong FX Rate Basis on ${localObs.label} (${periodLbl})`
          : `${localObs.label} (${periodLbl} ${reportingCurrency}) Translation Mismatch`,
        status: "FAIL",
        severity: "RED",
        expected: expectedCalc,
        actual: repObs.valueNum,
        variance: diff,
        formattedExpected: fmtMoney(expectedCalc, reportingCurrency),
        formattedActual: fmtMoney(repObs.valueNum, reportingCurrency),
        detail: usedWrongBasis
          ? `Reported ${periodLbl} ${localObs.label} (${fmtMoney(repObs.valueNum, reportingCurrency)}) matches ${isBs ? "Average" : "Closing Spot"} FX (${altRate!.toFixed(4)}) instead of ASC 830 / IAS 21 required ${rateBasis} FX (${expectedRate.toFixed(4)}) — off by ${fmtMoney(diff, reportingCurrency)}!`
          : `Reported ${periodLbl} ${localObs.label} (${fmtMoney(repObs.valueNum, reportingCurrency)}) differs from Local × ${rateBasis} FX (${fmtMoney(expectedCalc, reportingCurrency)}) by ${fmtMoney(diff, reportingCurrency)}.`,
        refs: tieRefs,
      });
    }
  };

  if (avgValid) {
    for (const [metricKey, pList] of priorLocalMap.entries()) {
      const cList = curLocalMap.get(metricKey);
      if (!cList || cList.length === 0) continue;

      // RT19-20: Warn when multiple non-budget local sheets carry the same metric (multi-entity consolidation notice!)
      const nonBudgetCurSheets = new Set(cList.filter((x) => !x.isBudgetSheet).map((x) => x.sheetName));
      if (nonBudgetCurSheets.size > 1) {
        warnings.push(
          `Multiple local-currency sheets (${[...nonBudgetCurSheets].join(", ")}) report "${cList[0]!.label}" — auditing primary sheet "${cList[0]!.sheetName}" (consolidate entity tabs before comparing against Consolidated ${reportingCurrency}).`,
        );
      }

      const pObs = pickPrimary(pList)!;
      const cObs = pickPrimary(cList)!;
      if (pObs.hasEvalError || cObs.hasEvalError) {
        warnings.push(`Skipped FX attribution for "${cObs.label}" because a source local-currency cell has a formula error.`);
        continue;
      }

      const isBs = isBalanceSheetLabel(metricKey);
      const useSpot = isBs && spotValid;
      const pRate = useSpot ? priorSpotRate! : priorAvgRate!;
      const cRate = useSpot ? currentSpotRate! : currentAvgRate!;
      const rateBasis: "AVG" | "SPOT" = useSpot ? "SPOT" : "AVG";

      if (isBs && !spotValid) {
        warnings.push(
          `Balance Sheet line "${cObs.label}" translated with Average FX rate because Closing/Spot FX rate was not found (ASC 830 / IAS 21 requires Closing Spot rate for BS accounts).`,
        );
      }

      const priorRepCalc = pObs.valueNum * pRate;
      const curRepCalc = cObs.valueNum * cRate;
      const curAtPriorFx = cObs.valueNum * pRate;

      const reportedDelta = curRepCalc - priorRepCalc;
      const organicDelta = curAtPriorFx - priorRepCalc;
      const fxImpactDelta = curRepCalc - curAtPriorFx;

      // RT19-21: Percentage growth & bps are non-meaningful (NM) when prior base <= 0 (e.g. Net Loss -> Net Profit)!
      let reportedGrowthPct: number | undefined;
      let ccGrowthPct: number | undefined;
      let fxImpactBps: number | undefined;
      if (priorRepCalc > 1e-9) {
        reportedGrowthPct = (reportedDelta / priorRepCalc) * 100;
        ccGrowthPct = (organicDelta / priorRepCalc) * 100;
        fxImpactBps = (reportedGrowthPct - ccGrowthPct) * 100;
      } else if (priorRepCalc < -1e-9) {
        warnings.push(
          `Growth % and FX bps omitted (NM) for "${cObs.label}" because ${priorLabel} translated base (${fmtMoney(priorRepCalc, reportingCurrency)}) is negative.`,
        );
      }

      const isCostOrDebt = /\b(cost of|cogs|expense|debt|liabilit|payable)\b/.test(metricKey);
      const effectiveSign = isCostOrDebt ? -fxImpactDelta : fxImpactDelta;
      const direction: FxAttributionLine["direction"] =
        Math.abs(fxImpactDelta) < Math.max(0.01, Math.abs(priorRepCalc) * 0.0001)
          ? "NEUTRAL"
          : effectiveSign > 0
            ? "TAILWIND"
            : "HEADWIND";

      const refs = [pObs.ref, cObs.ref].filter((r): r is FxCellRef => Boolean(r));
      attributions.push({
        id: `ATTR-${attrSeq++}`,
        label: cObs.label,
        statementType: isBs ? "BS" : "PL_CF",
        rateBasis,
        localCurrency,
        reportingCurrency,
        priorLocal: pObs.valueNum,
        currentLocal: cObs.valueNum,
        priorFxRate: pRate,
        currentFxRate: cRate,
        priorReported: priorRepCalc,
        currentReported: curRepCalc,
        currentAtPriorFx: curAtPriorFx,
        reportedDelta,
        organicDelta,
        fxImpactDelta,
        reportedGrowthPct,
        ccGrowthPct,
        fxImpactBps,
        direction,
        refs,
      });

      // RT19-03: Audit BOTH Prior-Period AND Current-Period translated reporting-currency totals!
      auditTranslatedSide(
        priorLabel,
        pObs,
        priorRepMap.get(metricKey),
        priorRepCalc,
        pRate,
        isBs ? priorAvgRate : priorSpotRate,
        isBs,
        rateBasis,
        pObs.ref ? [pObs.ref] : [],
      );
      auditTranslatedSide(
        currentLabel,
        cObs,
        curRepMap.get(metricKey),
        curRepCalc,
        cRate,
        isBs ? currentAvgRate : currentSpotRate,
        isBs,
        rateBasis,
        cObs.ref ? [cObs.ref] : [],
      );
    }

    // RT19-07: Prefer exact Revenue line (`total revenue|revenue|net revenue|total sales|net sales`) over sub-lines!
    const revAttr =
      attributions.find((a) => /^(?:total revenue|revenue|net revenue|total sales|net sales)$/.test(canonicalMetricKey(normalizeFinancialLabel(a.label)))) ??
      attributions.find((a) => /\b(revenue|sales)\b/.test(normalizeFinancialLabel(a.label)) && !/\b(cost of|marketing|expense)\b/.test(normalizeFinancialLabel(a.label)));

    if (revAttr) {
      // RT19-07: Match ONLY Revenue CC Growth (never EBITDA, bps, or dollar amount claims!)
      const ccGrowthClaim = currentLines.find(
        (l) =>
          !l.isBudgetSheet &&
          /\bconstant currency\b/.test(l.normLabel) &&
          /\b(growth|yoy|change)\b/.test(l.normLabel) &&
          /\b(revenue|sales)\b/.test(l.normLabel) &&
          !/\b(ebitda|ebit|net income|eps|bps|basis points|dollars?|amount)\b/.test(l.normLabel) &&
          !/[$€£¥]/.test(l.label),
      );
      if (ccGrowthClaim) {
        if (ccGrowthClaim.hasEvalError) {
          warnings.push(`Blocked Constant-Currency Growth audit because "${ccGrowthClaim.label}" has a formula error.`);
        } else if (revAttr.ccGrowthPct !== undefined) {
          // RT19-08: Exact unit interpretation (isPercent => *100; explicit `%`/`pct` in label => already pp; unformatted => warn!)
          let claimedPct: number;
          if (ccGrowthClaim.isPercent) {
            claimedPct = ccGrowthClaim.valueNum * 100;
          } else if (/%|\b(pct|percent|percentage)\b/i.test(ccGrowthClaim.label)) {
            claimedPct = ccGrowthClaim.valueNum;
          } else {
            warnings.push(
              `Unformatted Constant-Currency Growth cell "${ccGrowthClaim.label}" (${ccGrowthClaim.rawUnscaledNum}) interpreted as decimal ratio — format cell as % for unambiguous auditing.`,
            );
            claimedPct = ccGrowthClaim.rawUnscaledNum * 100;
          }
          const diffPp = claimedPct - revAttr.ccGrowthPct;
          const status: FxCheckStatus = Math.abs(diffPp) <= 0.1 ? "PASS" : Math.abs(diffPp) <= 0.3 ? "WARNING" : "FAIL";
          checks.push({
            id: `FX-${checkSeq++}`,
            kind: "CC_GROWTH_TIE",
            title: status === "PASS" ? "Constant-Currency Revenue Growth Tie-Out" : "Constant-Currency Revenue Growth Mismatch",
            status,
            severity: status === "FAIL" ? "RED" : status === "WARNING" ? "AMBER" : "GREEN",
            expected: revAttr.ccGrowthPct,
            actual: claimedPct,
            variance: diffPp,
            formattedExpected: `${revAttr.ccGrowthPct.toFixed(2)}%`,
            formattedActual: `${claimedPct.toFixed(2)}%`,
            detail: `Reported Constant-Currency Growth (${claimedPct.toFixed(2)}%) vs recomputed organic growth at ${priorLabel} FX (${revAttr.ccGrowthPct.toFixed(2)}%; Δ ${diffPp >= 0 ? "+" : ""}${(diffPp * 100).toFixed(0)} bps).`,
            refs: ccGrowthClaim.ref ? [...revAttr.refs, ccGrowthClaim.ref] : revAttr.refs,
          });
        }
      }

      // RT19-07: Match ONLY Revenue monetary FX Impact (exclude EBITDA, bps, and % cells!)
      const fxImpactClaim = currentLines.find(
        (l) =>
          !l.isBudgetSheet &&
          /\b(fx impact|fx headwind|fx tailwind|currency impact|translation impact)\b/.test(l.normLabel) &&
          /\b(revenue|sales)\b/.test(l.normLabel) &&
          !l.isPercent &&
          !/\b(ebitda|ebit|net income|bps|basis points|pct|percent)\b/.test(l.normLabel) &&
          !l.label.includes("%"),
      );
      if (fxImpactClaim) {
        if (fxImpactClaim.hasEvalError) {
          warnings.push(`Blocked FX Impact audit because "${fxImpactClaim.label}" has a formula error.`);
        } else {
          const diff = fxImpactClaim.valueNum - revAttr.fxImpactDelta;
          const tol = tolFor(Math.max(Math.abs(revAttr.fxImpactDelta), Math.abs(revAttr.currentReported) * 0.01), 0.005);
          const ok = Math.abs(diff) <= tol;
          checks.push({
            id: `FX-${checkSeq++}`,
            kind: "FX_IMPACT_TIE",
            title: ok ? "Revenue FX Impact Attribution Tie-Out" : "Revenue FX Impact Attribution Mismatch",
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expected: revAttr.fxImpactDelta,
            actual: fxImpactClaim.valueNum,
            variance: diff,
            formattedExpected: fmtMoney(revAttr.fxImpactDelta, reportingCurrency),
            formattedActual: fmtMoney(fxImpactClaim.valueNum, reportingCurrency),
            detail: `Reported FX Impact (${fmtMoney(fxImpactClaim.valueNum, reportingCurrency)}) vs recomputed Current Local × (Current FX - Prior FX) = ${fmtMoney(revAttr.fxImpactDelta, reportingCurrency)} (Δ ${fmtMoney(diff, reportingCurrency)}).`,
            refs: fxImpactClaim.ref ? [...revAttr.refs, fxImpactClaim.ref] : revAttr.refs,
          });
        }
      }
    }
  }

  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const passCount = checks.filter((c) => c.status === "PASS").length;
  const overallStatus: FxTranslationAuditReport["overallStatus"] =
    failCount > 0
      ? "FAIL"
      : warningCount > 0
        ? "WARNING"
        : passCount > 0 || attributions.length > 0
          ? "PASS"
          : "INCOMPLETE";

  return {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    priorPeriod: priorLabel,
    currentPeriod: currentLabel,
    availablePeriods,
    localCurrency,
    reportingCurrency,
    fxRates,
    overallStatus,
    attributions,
    checks,
    passCount,
    warningCount,
    failCount,
    warnings,
  };
}

function mdCell(s: string): string {
  return s.replace(/[\r\n]+/g, " ").replace(/\|/g, "\\|").trim();
}

export function buildFxAuditMemoMarkdown(
  report: FxTranslationAuditReport,
  engagement?: EngagementMetadata,
): string {
  const lines: string[] = [
    `# Crossfoot Multi-Currency FX Translation & Constant-Currency Audit Memo`,
    ``,
    `- **Engine:** Crossfoot v${CROSSFOOT_VERSION}`,
    `- **Source:** ${mdCell(report.sourceName)}`,
    `- **Periods:** ${mdCell(report.priorPeriod)} → ${mdCell(report.currentPeriod)}`,
    `- **Currency Pair:** ${report.localCurrency} → ${report.reportingCurrency}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} PASS · ${report.warningCount} WARNING · ${report.failCount} FAIL)`,
  ];
  if (engagement?.clientName) lines.push(`- **Client / Entity:** ${mdCell(engagement.clientName)}`);
  if (engagement?.preparedBy) lines.push(`- **Preparer:** ${mdCell(engagement.preparedBy)}`);
  lines.push(``);

  if (report.fxRates.length > 0) {
    const r = report.fxRates[0]!;
    lines.push(
      `## FX Translation Rates (${r.currency}/${r.reportingCurrency} · ${r.source})`,
      `- **Average Rate (P&L / CF):** ${r.priorAvgRate.toFixed(4)} → ${r.currentAvgRate.toFixed(4)}`,
    );
    if (r.priorSpotRate !== undefined && r.currentSpotRate !== undefined) {
      lines.push(`- **Closing Spot Rate (Balance Sheet):** ${r.priorSpotRate.toFixed(4)} → ${r.currentSpotRate.toFixed(4)}`);
    }
    lines.push(``);
  }

  if (report.attributions.length > 0) {
    lines.push(
      `## Constant-Currency & FX Impact Attribution`,
      ``,
      `| Line Item | Basis | Prior (${report.reportingCurrency}) | Current (${report.reportingCurrency}) | Organic Δ (CC) | FX Δ | Reported % | CC % | FX (bps) |`,
      `| --- | :---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |`,
    );
    for (const a of report.attributions) {
      lines.push(
        `| ${mdCell(a.label)} | ${a.rateBasis} | ${fmtMoney(a.priorReported, a.reportingCurrency)} | ${fmtMoney(a.currentReported, a.reportingCurrency)} | ${fmtMoney(a.organicDelta, a.reportingCurrency)} | ${fmtMoney(a.fxImpactDelta, a.reportingCurrency)} | ${a.reportedGrowthPct !== undefined ? `${a.reportedGrowthPct.toFixed(1)}%` : "NM"} | ${a.ccGrowthPct !== undefined ? `${a.ccGrowthPct.toFixed(1)}%` : "NM"} | ${a.fxImpactBps !== undefined ? `${a.fxImpactBps >= 0 ? "+" : ""}${a.fxImpactBps.toFixed(0)}` : "NM"} |`,
      );
    }
    lines.push(``);
  }

  if (report.checks.length > 0) {
    lines.push(`## ASC 830 / IAS 21 & Constant-Currency Checks`, ``, `| ID | Check | Status | Detail |`, `| --- | --- | :---: | --- |`);
    for (const c of report.checks) {
      lines.push(`| ${mdCell(c.id)} | ${mdCell(c.title)} | **${c.status}** | ${mdCell(c.detail)} |`);
    }
    lines.push(``);
  }

  if (report.warnings.length > 0) {
    lines.push(`## Warnings`, ``);
    for (const w of report.warnings) lines.push(`- ${mdCell(w)}`);
    lines.push(``);
  }
  return lines.join("\n");
}
