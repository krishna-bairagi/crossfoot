/**
 * Crossfoot v3.8.0 — Institutional ASC 718 / IFRS 2 Stock-Based Compensation (SBC),
 * Black-Scholes-Merton Option Fair Value, Vesting Amortization, Forfeiture True-Up,
 * Unrecognized Compensation Expense & Option Activity Rollforward Audit Engine!
 *
 * Deterministically audits Big 4 & Corporate Controllership ASC 718 / IFRS 2 workpapers
 * across grant-level tables, horizontal multi-period schedules, and vertical schedules:
 *  1. Black-Scholes-Merton Grant-Date Fair Value Proof (`SBC_BS_FAIR_VALUE_PROOF`, ASC 718-10-30-6):
 *     - Recomputes exact BS-M call value `S*exp(-qT)*N(d1) - K*exp(-rT)*N(d2)` from grant assumptions
 *       (Stock Price, Exercise Price, Expected Term, Expected Volatility, Risk-Free Rate, Dividend Yield)
 *     - Proves `Total Grant-Date Fair Value === Shares/Options Granted * Fair Value per Share/Option`
 *  2. Option / RSU Activity Rollforward (`SBC_GRANT_ROLLFORWARD`, ASC 718-10-50-2(c)(1)):
 *     - `Ending Outstanding === Beginning Outstanding + Granted - |Exercised/Vested| - |Forfeited| - |Expired/Cancelled|`
 *     - Inter-period carryforward `Beg(t) === End(t-1)` (excluding mixed-granularity summary rollups!)
 *     - Non-negativity & Vested/Exercisable ceiling (`Exercisable <= Ending Outstanding`)
 *  3. Vesting Amortization & Departmental Allocation (`SBC_EXPENSE_AMORTIZATION`, ASC 718-10-35-2..8):
 *     - Straight-line annual/period expense `= Net Grant Fair Value * (1 - Forfeiture Rate) / Vesting Years`
 *     - Departmental P&L tie-out: `COGS SBC + R&D SBC + S&M SBC + G&A SBC === Total SBC Expense`
 *  4. Unrecognized Compensation Cost Rollforward (`SBC_UNRECOGNIZED_ROLLFORWARD`, ASC 718-10-50-2(i)):
 *     - `Ending Unrecognized === Beginning Unrecognized + New Grants Fair Value - |Recognized SBC Expense| - |Forfeited Unrecognized|`
 *     - Inter-period continuity & non-negativity (`Ending Unrecognized >= 0`)
 *  5. Aggregate Intrinsic Value & WAEP Bounds (`SBC_WAEP_INTRINSIC_VALUE`, ASC 718-10-50-2(c)(2)):
 *     - Single-grant exact proof: `Intrinsic Value === max(0, Stock Price - WAEP) * Outstanding`
 *     - Portfolio Jensen's Inequality lower/upper bounds: `max(0, S - WAEP) * N <= Aggregate Intrinsic <= S * N`
 *  6. Fail-closed `SBC_EVAL_ERROR` halting & strict non-SBC 3-statement exclusion (0 false positives on plain P&Ls!)
 */

import {
  CROSSFOOT_VERSION,
  type AuditSeverity,
  type EngagementMetadata,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxSheetModel,
  type XlsxWorkbookModel,
} from "./types.ts";

export type SbcCheckKind =
  | "SBC_BS_FAIR_VALUE_PROOF"
  | "SBC_GRANT_ROLLFORWARD"
  | "SBC_EXPENSE_AMORTIZATION"
  | "SBC_UNRECOGNIZED_ROLLFORWARD"
  | "SBC_WAEP_INTRINSIC_VALUE"
  | "SBC_EVAL_ERROR";

export type SbcCheckStatus = "PASS" | "WARNING" | "FAIL";

export interface SbcCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface SbcAuditCheck {
  id: string;
  kind: SbcCheckKind;
  sheet?: string;
  period?: string;
  title: string;
  status: SbcCheckStatus;
  severity: AuditSeverity;
  expectedValue?: number;
  actualValue?: number;
  formattedExpected?: string;
  formattedActual?: string;
  detail: string;
  refs: SbcCellRef[];
}

export interface SbcPeriodSnapshot {
  period: string;
  periodIndex: number;
  // Option / RSU share activity (in units / shares)
  begOutstanding?: number;
  granted?: number;
  exercisedOrVested?: number;
  forfeited?: number;
  expiredOrCancelled?: number;
  endOutstanding?: number;
  exercisableOrVestedEnd?: number;
  // Valuation / BS-M inputs & fair value
  stockPrice?: number;
  exercisePriceWaep?: number;
  expectedTermYears?: number;
  expectedVolatility?: number;
  riskFreeRate?: number;
  dividendYield?: number;
  grantDateFairValuePerShare?: number;
  totalGrantDateFairValue?: number;
  vestingPeriodYears?: number;
  forfeitureRate?: number;
  aggregateIntrinsicValue?: number;
  // Expense & departmental allocation (in dollars)
  sbcCogs?: number;
  sbcRd?: number;
  sbcSm?: number;
  sbcGa?: number;
  sbcOtherDept?: number;
  totalSbcExpense?: number;
  // Unrecognized compensation cost rollforward (in dollars)
  begUnrecognizedComp?: number;
  newGrantsUnrecComp?: number;
  forfeitedUnrecComp?: number;
  endUnrecognizedComp?: number;
  weightedAvgRemainingYears?: number;
  refs: SbcCellRef[];
}

export interface SbcSummaryMetrics {
  standardLabel: "ASC 718 / IFRS 2";
  periodCount: number;
  latestPeriod?: string;
  latestTotalSbcExpense?: number;
  latestEndingOutstanding?: number;
  latestEndingUnrecognizedComp?: number;
  latestFairValuePerOption?: number;
  latestExpectedVolatility?: number;
  latestWaep?: number;
  latestAggregateIntrinsicValue?: number;
}

export interface SbcAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  sheetEvaluated?: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: SbcSummaryMetrics;
  schedule: SbcPeriodSnapshot[];
  checks: SbcAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface SbcAuditOptions {
  materiality?: number;
}

type SbcSeriesKey =
  | "BEG_OUTSTANDING"
  | "GRANTED"
  | "EXERCISED_VESTED"
  | "FORFEITED"
  | "EXPIRED_CANCELLED"
  | "END_OUTSTANDING"
  | "EXERCISABLE_END"
  | "STOCK_PRICE"
  | "GRANT_DATE_STOCK_PRICE"
  | "PERIOD_END_STOCK_PRICE"
  | "EXERCISE_PRICE_WAEP"
  | "EXPECTED_TERM"
  | "EXPECTED_VOL"
  | "RISK_FREE_RATE"
  | "DIVIDEND_YIELD"
  | "FV_PER_OPTION"
  | "TOTAL_GRANT_FV"
  | "VESTING_YEARS"
  | "FORFEITURE_RATE"
  | "INTRINSIC_VALUE"
  | "SBC_COGS"
  | "SBC_RD"
  | "SBC_SM"
  | "SBC_GA"
  | "SBC_OTHER_DEPT"
  | "TOTAL_SBC_EXPENSE"
  | "BEG_UNRECOGNIZED"
  | "NEW_GRANTS_UNREC"
  | "RECOGNIZED_UNREC_EXPENSE"
  | "FORFEITED_UNREC"
  | "END_UNRECOGNIZED"
  | "REMAINING_YEARS";

type PeriodGranularity = "MONTH" | "QUARTER" | "HALF" | "YEAR" | "GENERIC";

interface ExtractedSbcCell {
  value: number;
  rawNumber: number;
  scale: number;
  isPercentFmt: boolean;
  label: string;
  ref: SbcCellRef;
  extraRefs?: SbcCellRef[];
}

const EXCEL_ERROR_LITERAL_RE =
  /^#(DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A!?|NULL!|CALC!|SPILL!|FIELD!|BLOCKED!|CONNECT!|BUSY!|UNKNOWN!|GETTING_DATA)$/i;
const SHEET_STRONG_SBC_HINT_RE =
  /\b(asc\s*718|ifrs\s*2|stock[\s-]?based\s+comp|share[\s-]?based\s+(?:comp|payment)|sbc\s+(?:sched|roll|audit|exp|water)|option\s+(?:grant|activity|valuation|roll|black[\s-]?scholes)|rsu\s+(?:sched|roll|activity)|unrecognized\s+comp)\b/i;

const PER_SHARE_OR_RATE_KEYS = new Set<SbcSeriesKey>([
  "STOCK_PRICE",
  "GRANT_DATE_STOCK_PRICE",
  "PERIOD_END_STOCK_PRICE",
  "EXERCISE_PRICE_WAEP",
  "EXPECTED_TERM",
  "EXPECTED_VOL",
  "RISK_FREE_RATE",
  "DIVIDEND_YIELD",
  "FV_PER_OPTION",
  "VESTING_YEARS",
  "FORFEITURE_RATE",
  "REMAINING_YEARS",
]);

const PCT_KEYS = new Set<SbcSeriesKey>([
  "EXPECTED_VOL",
  "RISK_FREE_RATE",
  "DIVIDEND_YIELD",
  "FORFEITURE_RATE",
]);

const SHARE_COUNT_KEYS = new Set<SbcSeriesKey>([
  "BEG_OUTSTANDING",
  "GRANTED",
  "EXERCISED_VESTED",
  "FORFEITED",
  "EXPIRED_CANCELLED",
  "END_OUTSTANDING",
  "EXERCISABLE_END",
]);

/** High-precision Abramowitz-Stegun / Cody standard normal CDF for exact BS-M valuation. */
function stdNormalCdf(x: number): number {
  const a1 = 0.254829592;
  const a2 = -0.284496736;
  const a3 = 1.421413741;
  const a4 = -1.453152027;
  const a5 = 1.061405429;
  const p = 0.3275911;
  const sign = x < 0 ? -1 : 1;
  const ax = Math.abs(x) / Math.SQRT2;
  const t = 1 / (1 + p * ax);
  const erf = 1 - (((((a5 * t + a4) * t + a3) * t + a2) * t + a1) * t) * Math.exp(-ax * ax);
  return 0.5 * (1 + sign * erf);
}

/** Exact Black-Scholes-Merton European Call Fair Value per Option (ASC 718-10-30-6). */
export function computeBlackScholesCallFairValue(
  spot: number,
  strike: number,
  termYears: number,
  riskFreeRate: number,
  volatility: number,
  dividendYield = 0,
): number | null {
  if (
    !Number.isFinite(spot) ||
    !Number.isFinite(strike) ||
    !Number.isFinite(termYears) ||
    !Number.isFinite(riskFreeRate) ||
    !Number.isFinite(volatility) ||
    !Number.isFinite(dividendYield) ||
    spot <= 0 ||
    strike < 0 ||
    termYears <= 0 ||
    volatility <= 0
  ) {
    return null;
  }
  if (strike === 0) {
    // RSU / zero-strike award: S * exp(-q*T)
    return spot * Math.exp(-dividendYield * termYears);
  }
  const sigSqrtT = volatility * Math.sqrt(termYears);
  const d1 = (Math.log(spot / strike) + (riskFreeRate - dividendYield + 0.5 * volatility * volatility) * termYears) / sigSqrtT;
  const d2 = d1 - sigSqrtT;
  const val = spot * Math.exp(-dividendYield * termYears) * stdNormalCdf(d1) - strike * Math.exp(-riskFreeRate * termYears) * stdNormalCdf(d2);
  return Number.isFinite(val) ? Math.max(0, val) : null;
}

function normLabel(s: string): string {
  return s.replace(/\s+/g, " ").trim();
}

function currencySymbol(currency: string): string {
  if (currency === "EUR") return "€";
  if (currency === "GBP") return "£";
  return "$";
}

function formatMoney(val: number, currency = "USD"): string {
  const sym = currencySymbol(currency);
  const abs = Math.abs(val);
  const sign = val < 0 && abs >= 0.005 ? "-" : "";
  if (abs >= 1_000_000_000) return `${sign}${sym}${(abs / 1_000_000_000).toFixed(2)}B`;
  if (abs >= 1_000_000) return `${sign}${sym}${(abs / 1_000_000).toFixed(2)}M`;
  if (abs >= 1_000) return `${sign}${sym}${(abs / 1_000).toFixed(2)}K`;
  return `${sign}${sym}${abs.toFixed(2)}`;
}

function formatShares(val: number): string {
  const abs = Math.abs(val);
  const sign = val < 0 && abs >= 0.5 ? "-" : "";
  if (abs >= 1_000_000) return `${sign}${(abs / 1_000_000).toFixed(2)}M`;
  if (abs >= 1_000) return `${sign}${Math.round(abs).toLocaleString("en-US")}`;
  return `${sign}${abs.toFixed(2)}`;
}

function mdEsc(s: string): string {
  return s.replace(/[\r\n]+/g, " ").replace(/\|/g, "\\|").trim();
}

function isErrorVal(v: unknown): string | null {
  if (typeof v === "string" && EXCEL_ERROR_LITERAL_RE.test(v.trim())) {
    return v.trim().toUpperCase();
  }
  return null;
}

/** RT28-01: Strip share-unit clauses (`shares in millions`) BEFORE matching dollar scale so `$ in thousands, shares in millions` returns $K (1,000), NEVER $M! */
function detectDollarScale(bannerText: string): number {
  const lower = bannerText
    .toLowerCase()
    .replace(/\b(?:shares?|options?|units?|awards?)\s+in\s+(?:billions?|millions?|thousands?|000'?s?|k|mm|bn)\b/gi, "");
  if (/\(\s*(?:(?:in\s+)?(?:usd|eur|gbp|\$|€|£)\s*(?:in\s+)?(?:billions?|bn|b)|in\s+billions?)\s*\)|\b(?:in\s+)?(?:usd|eur|gbp|\$|€|£)?\s*in\s+billions?\b/.test(lower)) {
    return 1_000_000_000;
  }
  if (/\(\s*(?:(?:in\s+)?(?:usd|eur|gbp|\$|€|£)\s*(?:in\s+)?(?:millions?|mm|m)|in\s+millions?)\s*\)|\b(?:in\s+)?(?:usd|eur|gbp|\$|€|£)?\s*in\s+millions?\b/.test(lower)) {
    return 1_000_000;
  }
  if (/\(\s*(?:(?:in\s+)?(?:usd|eur|gbp|\$|€|£)\s*(?:in\s+)?(?:thousands?|000'?s?|k)|in\s+thousands?)\s*\)|\b(?:in\s+)?(?:usd|eur|gbp|\$|€|£)?\s*in\s+thousands?\b/.test(lower)) {
    return 1_000;
  }
  return 1;
}

function detectShareScale(bannerText: string): number {
  const lower = bannerText.toLowerCase();
  if (/\b(?:shares?|options?|units?|awards?)\s+in\s+millions?\b|\(\s*shares?\s+in\s+millions?\s*\)/.test(lower)) return 1_000_000;
  if (/\b(?:shares?|options?|units?|awards?)\s+in\s+thousands?\b|\(\s*shares?\s+in\s+thousands?\s*\)/.test(lower)) return 1_000;
  // If banner says `($ and shares in thousands)` / `(in thousands, except per share data)`
  if (/\bin\s+thousands?,?\s+except\s+per\s+share\b|\b(?:and\s+)?shares?\s+in\s+thousands?\b/.test(lower)) return 1_000;
  if (/\bin\s+millions?,?\s+except\s+per\s+share\b|\b(?:and\s+)?shares?\s+in\s+millions?\b/.test(lower)) return 1_000_000;
  return 1;
}

function detectSheetCurrency(bannerText: string): string {
  if (/\bEUR\b|€/.test(bannerText)) return "EUR";
  if (/\bGBP\b|£/.test(bannerText)) return "GBP";
  return "USD";
}

function getPeriodGranularity(raw: string): PeriodGranularity | null {
  const s = normLabel(raw);
  if (!s) return null;
  if (/^(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*[\s-]+\d{2,4}$/i.test(s)) return "MONTH";
  if (/^(?:month|mo|m)\s*\d+(?:\s*[-/]\s*\d{2,4})?$/i.test(s)) return "MONTH";
  if (/^q[1-4](?:\s*['’]?\d{2,4}|\s+fy\d{2,4})?$/i.test(s) || /^(?:q|qtr|quarter)\s*\d+(?:\s*[-/]\s*\d{2,4})?$/i.test(s)) return "QUARTER";
  if (/^(?:h[12]|ytd)(?:\s*['’]?\d{2,4})?$/i.test(s)) return "HALF";
  if (/^(?:fy\s*)?20\d{2}[ae]?$/i.test(s) || /^(?:year|yr|fy)\s*\d+(?:\s*[-/]\s*\d{2,4})?$/i.test(s)) return "YEAR";
  if (/^(?:period|per|grant|tranche|award)\s*#?\s*\d+[a-z]?$/i.test(s)) return "GENERIC";
  return null;
}

function getNumericFromCell(cell: XlsxCellModel): number | null {
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (typeof v === "number" && Number.isFinite(v)) return v;
  return null;
}

function getErrorFromCell(cell: XlsxCellModel): string | null {
  const lit = isErrorVal(cell.evaluatedValue) ?? isErrorVal(cell.cachedValue);
  if (lit) return lit;
  if (cell.rawType === "error" || cell.staleCheckStatus === "EVAL_ERROR") return "#ERROR!";
  return null;
}

function getStringFromCell(cell: XlsxCellModel): string | null {
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (typeof v === "string" && v.trim()) return v.trim();
  return null;
}

type SbcSectionHint = "DEFAULT" | "ACTIVITY" | "VALUATION" | "EXPENSE" | "UNRECOGNIZED";

function detectSbcSectionHint(rawLabel: string): SbcSectionHint | null {
  const s = normLabel(rawLabel).toLowerCase();
  if (!s) return null;
  if (/\b(option\s+activity|rsu\s+activity|award\s+activity|grant\s+rollforward|share\s+activity|options?\s+rollforward)\b/.test(s)) {
    return "ACTIVITY";
  }
  if (/\b(black[\s-]?scholes|bsm\s+assumptions?|valuation\s+assumptions?|fair\s+value\s+assumptions?|grant\s+assumptions?)\b/.test(s)) {
    return "VALUATION";
  }
  if (/\b(sbc\s+expense|stock[\s-]?based\s+comp(?:ensation)?\s+expense|expense\s+allocation|departmental\s+sbc)\b/.test(s) && !/\btotal\b/.test(s)) {
    return "EXPENSE";
  }
  if (/\b(unrecognized\s+(?:stock[\s-]?based\s+)?comp(?:ensation)?\s*(?:cost|expense)?\s*(?:rollforward|schedule)?)\b/.test(s)) {
    return "UNRECOGNIZED";
  }
  return null;
}

function classifySbcLabel(rawLabel: string, sectionHint: SbcSectionHint): SbcSeriesKey | null {
  const s = normLabel(rawLabel).toLowerCase();
  if (!s) return null;

  // Unrecognized compensation cost rollforward (check before generic Granted/Forfeited!)
  if (/\bunrecognized\b/.test(s) || sectionHint === "UNRECOGNIZED") {
    if (/\b(beg(?:inning)?|opening|start(?:ing)?)\b/.test(s)) return "BEG_UNRECOGNIZED";
    if (/\b(end(?:ing)?|closing)\b/.test(s)) return "END_UNRECOGNIZED";
    if (/\b(new\s+grants?|grants?\s+added|additions?|granted\s+fair\s+value|new\s+awards?)\b/.test(s)) return "NEW_GRANTS_UNREC";
    if (/\b(forfeit(?:ed|ures?)|cancell?(?:ed|ations?)|reversal)\b/.test(s)) return "FORFEITED_UNREC";
    // RT28-11: Use distinct key for recognized expense line inside Unrecognized Comp rollforward (no collision with positive departmental Total SBC!)
    if (/\b(recognized|amortiz(?:ed|ation)|sbc\s+expense|comp(?:ensation)?\s+expense)\b/.test(s)) return "RECOGNIZED_UNREC_EXPENSE";
    if (/\b(remaining\s+(?:recognition\s+)?(?:period|term|years?)|weighted[\s-]?avg\.?\s+remaining)\b/.test(s)) return "REMAINING_YEARS";
  }

  // Remaining recognition period
  if (/\b(weighted[\s-]?avg\.?\s+remaining\s+(?:recognition\s+)?(?:period|term|life)|remaining\s+amortization\s+(?:period|years?))\b/.test(s)) {
    return "REMAINING_YEARS";
  }

  // RT28-02: Separate Grant-Date Stock Price (BSM) vs Period-End Stock Price (Aggregate Intrinsic Value) + generic fallback!
  if (/\bgrant[\s-]?date\s+(?:stock|share)\s+price\b/.test(s)) {
    return "GRANT_DATE_STOCK_PRICE";
  }
  if (/\b(?:period[\s-]?end|year[\s-]?end|ending|closing)\s+(?:stock|share|market)\s+price\b/.test(s)) {
    return "PERIOD_END_STOCK_PRICE";
  }
  if (/\b(stock\s+price|share\s+price|underlying\s+(?:stock\s+)?price|409a\s+(?:fmv|price)|fair\s+market\s+value\s+per\s+share)\b/.test(s)) {
    return "STOCK_PRICE";
  }
  if (/\b(exercise\s+price|strike\s+price|waep\b|weighted[\s-]?average\s+exercise\s+price)\b/.test(s)) {
    return "EXERCISE_PRICE_WAEP";
  }
  if (/\b(expected\s+(?:option\s+)?(?:term|life))\b/.test(s)) return "EXPECTED_TERM";
  if (/\b(expected\s+volatilit(?:y|ies)|implied\s+volatilit(?:y|ies)|^volatility$)\b/.test(s)) return "EXPECTED_VOL";
  if (/\b(risk[\s-]?free\s+(?:interest\s+)?rate)\b/.test(s)) return "RISK_FREE_RATE";
  if (/\b(expected\s+dividend\s+yield|^dividend\s+yield$)\b/.test(s)) return "DIVIDEND_YIELD";
  if (/\b(forfeiture\s+rate|estimated\s+forfeiture\s+rate|expected\s+forfeitures?\s*\(%\))\b/.test(s)) return "FORFEITURE_RATE";
  if (/\b(vesting\s+(?:period|term|years?|schedule\s+years?))\b/.test(s)) return "VESTING_YEARS";
  if (/\b(total\s+grant[\s-]?date\s+fair\s+value|aggregate\s+grant[\s-]?date\s+fair\s+value|total\s+fair\s+value\s+granted)\b/.test(s)) {
    return "TOTAL_GRANT_FV";
  }
  if (/\b(grant[\s-]?date\s+fair\s+value(?:\s+per\s+(?:option|share|unit))?|fair\s+value\s+per\s+(?:option|share|unit|grant)|black[\s-]?scholes\s+(?:fair\s+)?value|bsm\s+fair\s+value)\b/.test(s)) {
    return "FV_PER_OPTION";
  }
  if (/\b(aggregate\s+intrinsic\s+value|total\s+intrinsic\s+value|intrinsic\s+value)\b/.test(s)) {
    return "INTRINSIC_VALUE";
  }

  // Departmental SBC Expense Breakdown & Total SBC Expense
  if (/\b(sbc|stock[\s-]?based\s+comp(?:ensation)?|share[\s-]?based\s+(?:comp(?:ensation)?|payment))\b/.test(s) || sectionHint === "EXPENSE") {
    if (/\b(cogs|cost\s+of\s+(?:revenue|goods|sales))\b/.test(s)) return "SBC_COGS";
    if (/\b(r\s*&\s*d|research\s+(?:&|and)\s+dev(?:elopment)?|engineering)\b/.test(s)) return "SBC_RD";
    if (/\b(s\s*&\s*m|sales\s+(?:&|and)\s+market(?:ing)?)\b/.test(s)) return "SBC_SM";
    if (/\b(g\s*&\s*a|general\s+(?:&|and)\s+admin(?:istrative)?)\b/.test(s)) return "SBC_GA";
    // RT28-08: Require explicit SBC or departmental operating context so unrelated "Other Non-Operating Income" never leaks into SBC_OTHER_DEPT!
    if (
      /\bother\b/.test(s) &&
      !/\btotal\b/.test(s) &&
      (/\b(sbc|stock[\s-]?based|share[\s-]?based)\b/.test(s) || /\bother\s+(?:dept|department|operating|opex|comp(?:ensation)?)\b/.test(s))
    ) {
      return "SBC_OTHER_DEPT";
    }
    if (
      /^(?:total\s+)?(?:sbc|stock[\s-]?based\s+comp(?:ensation)?|share[\s-]?based\s+(?:comp(?:ensation)?|payment))(?:\s+expense)?$/.test(s) ||
      /\b(total\s+(?:sbc|stock[\s-]?based\s+comp(?:ensation)?|share[\s-]?based\s+comp(?:ensation)?)\s+expense|recognized\s+sbc\s+expense|annual\s+sbc\s+expense)\b/.test(s)
    ) {
      return "TOTAL_SBC_EXPENSE";
    }
  }

  // Option / RSU Activity Rollforward
  if (/\b(beg(?:inning)?|opening)\s+(?:options?|rsus?|awards?|shares?|unvested)?\s*outstanding\b/.test(s) || (sectionHint === "ACTIVITY" && /^(?:beginning|opening)\b/.test(s))) {
    return "BEG_OUTSTANDING";
  }
  if (/\b(end(?:ing)?|closing)\s+(?:options?|rsus?|awards?|shares?|unvested)?\s*outstanding\b/.test(s) || (sectionHint === "ACTIVITY" && /^(?:ending|closing)\b/.test(s))) {
    return "END_OUTSTANDING";
  }
  if (/\b(exercisable|vested\s+and\s+exercisable|options?\s+exercisable)\b/.test(s)) {
    return "EXERCISABLE_END";
  }
  if (/\b(options?\s+granted|rsus?\s+granted|shares?\s+granted|awards?\s+granted|grants?\s+\(shares?\)|^granted$)\b/.test(s)) {
    return "GRANTED";
  }
  if (/\b(options?\s+exercised|rsus?\s+vested|shares?\s+exercised|exercised\s*\/?\s*vested|^exercised$|^vested$)\b/.test(s)) {
    return "EXERCISED_VESTED";
  }
  if (/\b(options?\s+forfeited|rsus?\s+forfeited|shares?\s+forfeited|forfeitures?\s*\(shares?\)|^forfeited$)\b/.test(s)) {
    return "FORFEITED";
  }
  if (/\b(options?\s+expired|options?\s+cancelled|expired\s*\/?\s*cancelled|^expired$|^cancelled$)\b/.test(s)) {
    return "EXPIRED_CANCELLED";
  }

  return null;
}

interface ParsedSbcPeriod {
  period: string;
  granularity: PeriodGranularity;
  scalars: Map<SbcSeriesKey, ExtractedSbcCell>;
}

interface SbcSheetExtraction {
  sheetName: string;
  currency: string;
  dollarScale: number;
  shareScale: number;
  isVerticalLayout: boolean;
  periods: ParsedSbcPeriod[];
  evalErrors: Array<{ ref: SbcCellRef; code: string; period?: string }>;
  duplicateWarnings: string[];
  strongSbcEvidence: boolean;
}

/** RT28-05: Per-key percentage normalization so `Risk-Free Rate = 4` NEVER divides decimal `Expected Volatility = 1.5` (150%) by 100! */
function normalizeSbcPctByKey(key: SbcSeriesKey, raw: number, isPercentFmt: boolean): number {
  if (isPercentFmt) return raw;
  const threshold = key === "EXPECTED_VOL" ? 2.5 : 1.5;
  if (Math.abs(raw) > threshold && Math.abs(raw) <= 300) return raw / 100;
  return raw;
}

/** RT28-03: Shared scalar setter / accumulator used in BOTH single-sheet extraction and multi-sheet merging! */
function setOrAccumulateSbcCell(
  map: Map<SbcSeriesKey, ExtractedSbcCell>,
  key: SbcSeriesKey,
  cell: ExtractedSbcCell,
  period: string,
  duplicateWarnings: string[],
): void {
  const prev = map.get(key);
  if (!prev) {
    map.set(key, cell);
    return;
  }
  if (key === "SBC_OTHER_DEPT") {
    prev.value += cell.value;
    prev.rawNumber += cell.rawNumber;
    prev.scale = Math.max(prev.scale, cell.scale);
    prev.extraRefs = [...(prev.extraRefs ?? []), cell.ref];
    return;
  }
  if (key === "TOTAL_SBC_EXPENSE" && /^total\b/i.test(cell.label) && !/^total\b/i.test(prev.label)) {
    map.set(key, cell);
    return;
  }
  const tol = PER_SHARE_OR_RATE_KEYS.has(key) ? 0.005 : Math.max(1, Math.max(prev.scale, cell.scale) * 0.005);
  if (Math.abs(prev.value - cell.value) > tol) {
    duplicateWarnings.push(
      `Duplicate contradictory ${key} row in ${period}: ${prev.ref.sheet}!${prev.ref.address} vs ${cell.ref.sheet}!${cell.ref.address}.`,
    );
  }
}

function extractSbcFromSheet(sheet: XlsxSheetModel): SbcSheetExtraction {
  const byRow = new Map<number, XlsxCellModel[]>();
  const bannerChunks: string[] = [];
  for (const cell of sheet.cells.values()) {
    const arr = byRow.get(cell.row) ?? [];
    arr.push(cell);
    byRow.set(cell.row, arr);
    if (cell.row <= 5) {
      const s = getStringFromCell(cell);
      if (s) bannerChunks.push(s);
    }
  }
  for (const arr of byRow.values()) arr.sort((a, b) => a.col - b.col);

  const bannerText = `${sheet.name} ${bannerChunks.join(" ")}`;
  const dollarScale = detectDollarScale(bannerText);
  const shareScale = detectShareScale(bannerText);
  const currency = detectSheetCurrency(bannerText);

  const evalErrors: Array<{ ref: SbcCellRef; code: string; period?: string }> = [];
  const errSeen = new Set<string>();
  const pushErr = (cell: XlsxCellModel, code: string, period?: string) => {
    const k = `${sheet.name}!${cell.address}`;
    if (errSeen.has(k)) return;
    errSeen.add(k);
    evalErrors.push({ ref: { sheet: sheet.name, address: cell.address }, code, period });
  };

  const rowNums = [...byRow.keys()].sort((a, b) => a - b);

  // Horizontal period header detection
  let bestHorizRow = -1;
  let bestHorizCols: Array<{ col: number; period: string; granularity: PeriodGranularity }> = [];
  for (const r of rowNums) {
    const cells = byRow.get(r)!;
    const found: Array<{ col: number; period: string; granularity: PeriodGranularity }> = [];
    for (const c of cells) {
      const s = getStringFromCell(c);
      if (!s) continue;
      const g = getPeriodGranularity(s);
      if (g) found.push({ col: c.col, period: normLabel(s), granularity: g });
    }
    if (found.length > bestHorizCols.length && (found.length >= 2 || (found.length === 1 && cells.length <= 5))) {
      bestHorizCols = found;
      bestHorizRow = r;
    }
  }

  // Vertical header detection (common for Grant-by-Grant Black-Scholes tables!)
  let bestVertRow = -1;
  let bestVertCols: Array<{ col: number; key: SbcSeriesKey; label: string }> = [];
  let bestVertPeriodCol = 1;
  for (const r of rowNums) {
    const cells = byRow.get(r)!;
    const found: Array<{ col: number; key: SbcSeriesKey; label: string }> = [];
    let pCol = 1;
    for (const c of cells) {
      const s = getStringFromCell(c);
      if (!s) continue;
      if (/^(?:period|year|fiscal\s+year|quarter|fy|grant(?:\s+id|\s+name)?|tranche|award)$/i.test(normLabel(s))) {
        pCol = c.col;
        continue;
      }
      const k = classifySbcLabel(s, "DEFAULT");
      if (k) found.push({ col: c.col, key: k, label: normLabel(s) });
    }
    if (found.length > bestVertCols.length) {
      bestVertCols = found;
      bestVertRow = r;
      bestVertPeriodCol = pCol;
    }
  }

  const periods: ParsedSbcPeriod[] = [];
  const duplicateWarnings: string[] = [];
  const allFoundKeys = new Set<SbcSeriesKey>();

  const scaleForKey = (key: SbcSeriesKey): number => {
    if (PER_SHARE_OR_RATE_KEYS.has(key)) return 1;
    if (SHARE_COUNT_KEYS.has(key)) return shareScale;
    return dollarScale;
  };

  const setOrAccumulate = (
    map: Map<SbcSeriesKey, ExtractedSbcCell>,
    key: SbcSeriesKey,
    cell: ExtractedSbcCell,
    period: string,
  ) => setOrAccumulateSbcCell(map, key, cell, period, duplicateWarnings);

  const useVertical = bestVertCols.length >= 3 && bestVertCols.length >= bestHorizCols.length;

  if (useVertical) {
    for (const r of rowNums) {
      if (r <= bestVertRow) continue;
      const cells = byRow.get(r)!;
      const cellByCol = new Map(cells.map((c) => [c.col, c]));
      const pCell = cellByCol.get(bestVertPeriodCol);
      const rawP = pCell ? getStringFromCell(pCell) ?? (getNumericFromCell(pCell) !== null ? `Grant ${getNumericFromCell(pCell)}` : null) : null;
      if (!rawP) continue;
      if (/^(?:total|sum|average|avg|check|notes?)\b/i.test(rawP)) continue;
      const gran = getPeriodGranularity(rawP) ?? "GENERIC";
      const scalars = new Map<SbcSeriesKey, ExtractedSbcCell>();
      let anyData = false;

      for (const colDef of bestVertCols) {
        const c = cellByCol.get(colDef.col);
        if (!c) continue;
        const err = getErrorFromCell(c);
        if (err) {
          pushErr(c, err, normLabel(rawP));
          anyData = true;
          continue;
        }
        const rawNum = getNumericFromCell(c);
        if (rawNum === null) continue;
        anyData = true;
        allFoundKeys.add(colDef.key);
        const sc = scaleForKey(colDef.key);
        setOrAccumulate(
          scalars,
          colDef.key,
          {
            value: PCT_KEYS.has(colDef.key) ? rawNum : rawNum * sc,
            rawNumber: rawNum,
            scale: sc,
            isPercentFmt: Boolean(c.isPercentFmt),
            label: colDef.label,
            ref: { sheet: sheet.name, address: c.address, label: colDef.label },
          },
          normLabel(rawP),
        );
      }
      if (anyData) periods.push({ period: normLabel(rawP), granularity: gran, scalars });
    }
  } else if (bestHorizCols.length >= 1) {
    const pByCol = new Map<number, ParsedSbcPeriod>();
    for (const hc of bestHorizCols) {
      const pd: ParsedSbcPeriod = { period: hc.period, granularity: hc.granularity, scalars: new Map() };
      pByCol.set(hc.col, pd);
      periods.push(pd);
    }
    const firstDataCol = Math.min(...bestHorizCols.map((c) => c.col));
    let sectionHint: SbcSectionHint = detectSbcSectionHint(bannerText) ?? "DEFAULT";

    for (const r of rowNums) {
      if (r <= bestHorizRow) continue;
      const cells = byRow.get(r)!;
      const cellByCol = new Map(cells.map((c) => [c.col, c]));

      let label = "";
      for (const c of cells) {
        if (c.col >= firstDataCol) break;
        const s = getStringFromCell(c);
        if (s) {
          label = normLabel(s);
          break;
        }
      }
      if (!label) continue;

      let hasPeriodValues = false;
      for (const hc of bestHorizCols) {
        const c = cellByCol.get(hc.col);
        if (c && (getNumericFromCell(c) !== null || getErrorFromCell(c) !== null)) {
          hasPeriodValues = true;
          break;
        }
      }
      if (!hasPeriodValues) {
        sectionHint = detectSbcSectionHint(label) ?? "DEFAULT";
        continue;
      }

      const key = classifySbcLabel(label, sectionHint);
      if (!key) {
        if (SHEET_STRONG_SBC_HINT_RE.test(bannerText)) {
          for (const hc of bestHorizCols) {
            const c = cellByCol.get(hc.col);
            if (!c) continue;
            const err = getErrorFromCell(c);
            if (err) pushErr(c, err, hc.period);
          }
        }
        continue;
      }
      // RT28-08: Reset EXPENSE sectionHint immediately after TOTAL_SBC_EXPENSE so trailing non-SBC lines never leak into SBC_OTHER_DEPT!
      if (key === "TOTAL_SBC_EXPENSE" && sectionHint === "EXPENSE") {
        sectionHint = "DEFAULT";
      }

      allFoundKeys.add(key);
      const sc = scaleForKey(key);
      for (const hc of bestHorizCols) {
        const c = cellByCol.get(hc.col);
        if (!c) continue;
        const pd = pByCol.get(hc.col)!;
        const err = getErrorFromCell(c);
        if (err) {
          pushErr(c, err, hc.period);
          continue;
        }
        const rawNum = getNumericFromCell(c);
        if (rawNum === null) continue;
        setOrAccumulate(
          pd.scalars,
          key,
          {
            value: PCT_KEYS.has(key) ? rawNum : rawNum * sc,
            rawNumber: rawNum,
            scale: sc,
            isPercentFmt: Boolean(c.isPercentFmt),
            label,
            ref: { sheet: sheet.name, address: c.address, label },
          },
          hc.period,
        );
      }
    }
  }

  // RT28-05: Per-key percentage normalization (never let Risk-Free Rate = 4 crush decimal Volatility = 1.5!)
  for (const pd of periods) {
    for (const k of PCT_KEYS) {
      const c = pd.scalars.get(k);
      if (c) c.value = normalizeSbcPctByKey(k, c.rawNumber, c.isPercentFmt);
    }
  }

  // Strict non-SBC 3-statement exclusion: NEVER fire on a plain P&L/CF that only has `TOTAL_SBC_EXPENSE` or `STOCK_PRICE`!
  const strongKeys = [...allFoundKeys].filter(
    (k) => k !== "TOTAL_SBC_EXPENSE" && k !== "STOCK_PRICE" && k !== "GRANT_DATE_STOCK_PRICE" && k !== "PERIOD_END_STOCK_PRICE",
  );
  const strongSbcEvidence =
    strongKeys.length >= 2 ||
    allFoundKeys.has("FV_PER_OPTION") ||
    allFoundKeys.has("BEG_UNRECOGNIZED") ||
    allFoundKeys.has("BEG_OUTSTANDING") ||
    (SHEET_STRONG_SBC_HINT_RE.test(bannerText) && (allFoundKeys.size > 0 || evalErrors.length > 0));

  return {
    sheetName: sheet.name,
    currency,
    dollarScale,
    shareScale,
    isVerticalLayout: useVertical,
    periods,
    evalErrors,
    duplicateWarnings,
    strongSbcEvidence,
  };
}

function collectRefs(...cells: Array<ExtractedSbcCell | undefined>): SbcCellRef[] {
  const out: SbcCellRef[] = [];
  const seen = new Set<string>();
  for (const c of cells) {
    if (!c) continue;
    for (const r of [c.ref, ...(c.extraRefs ?? [])]) {
      const k = `${r.sheet}!${r.address}`;
      if (!seen.has(k)) {
        seen.add(k);
        out.push(r);
      }
    }
  }
  return out;
}

/**
 * Run Crossfoot's Institutional ASC 718 / IFRS 2 Stock-Based Compensation,
 * Black-Scholes-Merton Fair Value, Vesting Amortization & Rollforward Audit!
 */
export function runSbcAudit(
  input: {
    xlsxModel?: XlsxWorkbookModel;
    pdfModel?: PdfExtractionResult;
  },
  opts?: SbcAuditOptions,
): SbcAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "sbc_model";
  const warnings: string[] = [];
  const checks: SbcAuditCheck[] = [];

  const emptyMetrics: SbcSummaryMetrics = {
    standardLabel: "ASC 718 / IFRS 2",
    periodCount: 0,
  };

  if (!input.xlsxModel || input.xlsxModel.sheets.length === 0) {
    return {
      sourceName,
      evaluatedAtIso: new Date().toISOString(),
      currency: "USD",
      overallStatus: "INCOMPLETE",
      metrics: emptyMetrics,
      schedule: [],
      checks: [],
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings: ["No Excel/CSV workbook provided for ASC 718 / IFRS 2 stock-based compensation audit."],
    };
  }

  let safeMat = 0;
  if (opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0) {
    safeMat = opts.materiality;
  }

  const sheetResults = input.xlsxModel.sheets.map((sh) => extractSbcFromSheet(sh)).filter((sr) => sr.strongSbcEvidence);
  if (sheetResults.length === 0) {
    return {
      sourceName,
      evaluatedAtIso: new Date().toISOString(),
      currency: "USD",
      overallStatus: "INCOMPLETE",
      metrics: emptyMetrics,
      schedule: [],
      checks: [],
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings: [
        "No ASC 718 / IFRS 2 stock-based compensation, Black-Scholes grant valuation, option activity, or unrecognized comp schedule detected.",
      ],
    };
  }

  const primaryCurrency = sheetResults[0]!.currency;
  const compatibleSheets = sheetResults.filter((sr) => {
    if (sr.currency !== primaryCurrency) {
      warnings.push(
        `Skipped cross-currency merge of sheet "${sr.sheetName}" (${sr.currency}) into primary ${primaryCurrency} SBC audit.`,
      );
      return false;
    }
    return true;
  });

  const mergedOrder: string[] = [];
  const mergedByKey = new Map<string, ParsedSbcPeriod>();
  const allEvalErrors: Array<{ ref: SbcCellRef; code: string; period?: string }> = [];

  for (const sr of compatibleSheets) {
    allEvalErrors.push(...sr.evalErrors);
    warnings.push(...sr.duplicateWarnings);
    for (const p of sr.periods) {
      const pk = normLabel(p.period).toUpperCase();
      let dst = mergedByKey.get(pk);
      if (!dst) {
        dst = { period: p.period, granularity: p.granularity, scalars: new Map() };
        mergedByKey.set(pk, dst);
        mergedOrder.push(pk);
      }
      for (const [k, cell] of p.scalars.entries()) {
        // RT28-03: Surface cross-sheet contradictions and accumulate SBC_OTHER_DEPT across tabs!
        setOrAccumulateSbcCell(dst.scalars, k, cell, p.period, warnings);
      }
    }
  }

  const moneyTol = (refMag = 1, cells?: Array<ExtractedSbcCell | undefined>): number => {
    const sc = cells && cells.length > 0 ? Math.max(1, ...cells.map((c) => c?.scale ?? 1)) : 1;
    return Math.max(safeMat, Math.max(1, sc * 0.005, Math.abs(refMag) * 1e-6));
  };
  const perShareTol = (refMag = 1): number => Math.max(0.02, Math.abs(refMag) * 0.002); // $0.02 or 20 bps for BS-M display rounding
  const shareTol = (refMag = 1, cells?: Array<ExtractedSbcCell | undefined>): number => {
    const sc = cells && cells.length > 0 ? Math.max(1, ...cells.map((c) => c?.scale ?? 1)) : 1;
    return Math.max(1, sc * 0.005, Math.abs(refMag) * 1e-6);
  };

  let checkIdx = 0;
  const pushCheck = (c: Omit<SbcAuditCheck, "id">) => {
    checkIdx++;
    checks.push({ id: `SBC-${checkIdx}`, ...c });
  };

  for (const ee of allEvalErrors) {
    pushCheck({
      kind: "SBC_EVAL_ERROR",
      sheet: ee.ref.sheet,
      period: ee.period,
      title: `Formula Error (${ee.code}) at ${ee.ref.sheet}!${ee.ref.address}`,
      status: "FAIL",
      severity: "RED",
      formattedExpected: "Valid numeric value",
      formattedActual: ee.code,
      detail: `ASC 718 schedule cell ${ee.ref.sheet}!${ee.ref.address} evaluated to ${ee.code}; audit sign-off halted.`,
      refs: [ee.ref],
    });
  }

  const granCounts = new Map<PeriodGranularity, number>();
  for (const pk of mergedOrder) {
    const g = mergedByKey.get(pk)!.granularity;
    granCounts.set(g, (granCounts.get(g) ?? 0) + 1);
  }
  // RT28-12: Include HALF >= 2 in hasSubAnnual so H1/H2 + FY summary tables exclude FY from H1->H2 carryforward!
  const hasSubAnnual =
    (granCounts.get("MONTH") ?? 0) >= 2 ||
    (granCounts.get("QUARTER") ?? 0) >= 2 ||
    (granCounts.get("HALF") ?? 0) >= 2;
  const isSummaryRollup = (g: PeriodGranularity): boolean => hasSubAnnual && g === "YEAR";
  const anyVerticalSheet = compatibleSheets.some((s) => s.isVerticalLayout);

  const schedule: SbcPeriodSnapshot[] = [];
  let prevNonSummary: ParsedSbcPeriod | null = null;

  for (let idx = 0; idx < mergedOrder.length; idx++) {
    const pk = mergedOrder[idx]!;
    const pd = mergedByKey.get(pk)!;
    const get = (k: SbcSeriesKey) => pd.scalars.get(k);

    const begOut = get("BEG_OUTSTANDING");
    const granted = get("GRANTED");
    const exer = get("EXERCISED_VESTED");
    const forf = get("FORFEITED");
    const expi = get("EXPIRED_CANCELLED");
    const endOut = get("END_OUTSTANDING");
    const exerEnd = get("EXERCISABLE_END");

    const grantStockP = get("GRANT_DATE_STOCK_PRICE") ?? get("STOCK_PRICE");
    const periodEndStockP = get("PERIOD_END_STOCK_PRICE") ?? get("STOCK_PRICE") ?? get("GRANT_DATE_STOCK_PRICE");
    const stockP = grantStockP ?? periodEndStockP;
    const waep = get("EXERCISE_PRICE_WAEP");
    const term = get("EXPECTED_TERM");
    const vol = get("EXPECTED_VOL");
    const rf = get("RISK_FREE_RATE");
    const divY = get("DIVIDEND_YIELD");
    const fvPer = get("FV_PER_OPTION");
    const totFv = get("TOTAL_GRANT_FV");
    const vestYrs = get("VESTING_YEARS");
    const forfRate = get("FORFEITURE_RATE");
    const intrVal = get("INTRINSIC_VALUE");

    const sbcCogs = get("SBC_COGS");
    const sbcRd = get("SBC_RD");
    const sbcSm = get("SBC_SM");
    const sbcGa = get("SBC_GA");
    const sbcOther = get("SBC_OTHER_DEPT");
    const totExp = get("TOTAL_SBC_EXPENSE");

    const begUnrec = get("BEG_UNRECOGNIZED");
    const newUnrec = get("NEW_GRANTS_UNREC");
    const recUnrecExp = get("RECOGNIZED_UNREC_EXPENSE");
    const forfUnrec = get("FORFEITED_UNREC");
    const endUnrec = get("END_UNRECOGNIZED");
    const remYrs = get("REMAINING_YEARS");

    schedule.push({
      period: pd.period,
      periodIndex: idx + 1,
      begOutstanding: begOut?.value,
      granted: granted?.value,
      exercisedOrVested: exer?.value,
      forfeited: forf?.value,
      expiredOrCancelled: expi?.value,
      endOutstanding: endOut?.value,
      exercisableOrVestedEnd: exerEnd?.value,
      stockPrice: stockP?.value,
      exercisePriceWaep: waep?.value,
      expectedTermYears: term?.value,
      expectedVolatility: vol?.value,
      riskFreeRate: rf?.value,
      dividendYield: divY?.value,
      grantDateFairValuePerShare: fvPer?.value,
      totalGrantDateFairValue: totFv?.value,
      vestingPeriodYears: vestYrs?.value,
      forfeitureRate: forfRate?.value,
      aggregateIntrinsicValue: intrVal?.value,
      sbcCogs: sbcCogs?.value,
      sbcRd: sbcRd?.value,
      sbcSm: sbcSm?.value,
      sbcGa: sbcGa?.value,
      sbcOtherDept: sbcOther?.value,
      totalSbcExpense: totExp?.value,
      begUnrecognizedComp: begUnrec?.value,
      newGrantsUnrecComp: newUnrec?.value,
      forfeitedUnrecComp: forfUnrec?.value,
      endUnrecognizedComp: endUnrec?.value,
      weightedAvgRemainingYears: remYrs?.value,
      refs: collectRefs(begOut, endOut, fvPer, totFv, totExp, begUnrec, endUnrec),
    });

    // ── Check 1: Black-Scholes-Merton Grant-Date Fair Value Proof (ASC 718-10-30-6, RT28-02 uses Grant-Date Stock Price!) ──
    if (grantStockP && waep && term && vol && rf && fvPer) {
      const q = divY?.value ?? 0;
      const bsmVal = computeBlackScholesCallFairValue(grantStockP.value, waep.value, term.value, rf.value, vol.value, q);
      if (bsmVal !== null) {
        const diff = fvPer.value - bsmVal;
        const ok = Math.abs(diff) <= perShareTol(Math.max(bsmVal, fvPer.value));
        pushCheck({
          kind: "SBC_BS_FAIR_VALUE_PROOF",
          sheet: fvPer.ref.sheet,
          period: pd.period,
          title: `${pd.period}: Black-Scholes-Merton Grant-Date Fair Value / Option`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: bsmVal,
          actualValue: fvPer.value,
          formattedExpected: formatMoney(bsmVal, primaryCurrency),
          formattedActual: formatMoney(fvPer.value, primaryCurrency),
          detail: ok
            ? `BSM(S=${formatMoney(grantStockP.value, primaryCurrency)}, K=${formatMoney(waep.value, primaryCurrency)}, T=${term.value.toFixed(2)}y, σ=${(vol.value * 100).toFixed(1)}%, r=${(rf.value * 100).toFixed(2)}%, q=${(q * 100).toFixed(2)}%) = ${formatMoney(bsmVal, primaryCurrency)} ties to reported ${formatMoney(fvPer.value, primaryCurrency)}.`
            : `BSM recomputation yields ${formatMoney(bsmVal, primaryCurrency)} vs reported Grant-Date Fair Value ${formatMoney(fvPer.value, primaryCurrency)} (variance ${formatMoney(diff, primaryCurrency)}/option).`,
          refs: collectRefs(grantStockP, waep, term, vol, rf, divY, fvPer),
        });
      }
    }

    // Total Grant-Date Fair Value = Granted Shares/Options × Fair Value per Option (rounding-interval aware when FV/Option is displayed to 2 or 4 decimals!)
    if (granted && fvPer && totFv) {
      const expTotFv = granted.value * fvPer.value;
      const diff = totFv.value - expTotFv;
      const fvIs2Dec = Math.abs(fvPer.rawNumber * 100 - Math.round(fvPer.rawNumber * 100)) < 1e-9;
      const fvIs4Dec = Math.abs(fvPer.rawNumber * 10_000 - Math.round(fvPer.rawNumber * 10_000)) < 1e-9;
      const fvHalfStep = fvIs2Dec ? 0.005 : fvIs4Dec ? 0.00005 : 0;
      const roundEnv = Math.min(Math.abs(expTotFv) * 0.002, Math.abs(granted.value) * fvHalfStep);
      const ok = Math.abs(diff) <= Math.max(moneyTol(Math.max(Math.abs(expTotFv), Math.abs(totFv.value)), [totFv]), roundEnv);
      pushCheck({
        kind: "SBC_BS_FAIR_VALUE_PROOF",
        sheet: totFv.ref.sheet,
        period: pd.period,
        title: `${pd.period}: Total Grant-Date Fair Value = Granted × FV/Option`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: expTotFv,
        actualValue: totFv.value,
        formattedExpected: formatMoney(expTotFv, primaryCurrency),
        formattedActual: formatMoney(totFv.value, primaryCurrency),
        detail: ok
          ? `Granted (${formatShares(granted.value)}) × Fair Value (${formatMoney(fvPer.value, primaryCurrency)}) ties to Total Grant-Date Fair Value (${formatMoney(totFv.value, primaryCurrency)}).`
          : `Granted × FV/Option = ${formatMoney(expTotFv, primaryCurrency)} vs reported Total Grant-Date Fair Value ${formatMoney(totFv.value, primaryCurrency)} (variance ${formatMoney(diff, primaryCurrency)}).`,
        refs: collectRefs(granted, fvPer, totFv),
      });
    }

    // ── Check 2: Option / RSU Activity Rollforward (ASC 718-10-50-2(c)(1)) ──
    if (begOut && endOut) {
      const gr = granted?.value ?? 0;
      const exAbs = exer ? Math.abs(exer.value) : 0;
      const foAbs = forf ? Math.abs(forf.value) : 0;
      const xpAbs = expi ? Math.abs(expi.value) : 0;
      const expEnd = begOut.value + gr - exAbs - foAbs - xpAbs;
      const diff = endOut.value - expEnd;
      const tol = shareTol(Math.max(Math.abs(begOut.value), Math.abs(endOut.value), Math.abs(gr)), [begOut, endOut]);
      const domainBreach =
        begOut.value < -tol || endOut.value < -tol || gr < -tol || exAbs + foAbs + xpAbs > begOut.value + gr + tol;
      const ok = !domainBreach && Math.abs(diff) <= tol;
      pushCheck({
        kind: "SBC_GRANT_ROLLFORWARD",
        sheet: endOut.ref.sheet,
        period: pd.period,
        title: `${pd.period}: Option / RSU Activity Rollforward`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: expEnd,
        actualValue: endOut.value,
        formattedExpected: formatShares(expEnd),
        formattedActual: formatShares(endOut.value),
        detail: domainBreach
          ? `Option/RSU rollforward domain violation (negative balance or reductions exceed Beg + Granted).`
          : ok
            ? `Beg (${formatShares(begOut.value)}) + Granted (${formatShares(gr)}) - Exercised/Vested (${formatShares(exAbs)}) - Forfeited (${formatShares(foAbs)})${xpAbs > 0 ? ` - Expired (${formatShares(xpAbs)})` : ""} ties to Ending Outstanding (${formatShares(endOut.value)}).`
            : `Expected Ending Outstanding ${formatShares(expEnd)} vs reported ${formatShares(endOut.value)} (variance ${formatShares(diff)}).`,
        refs: collectRefs(begOut, granted, exer, forf, expi, endOut),
      });

      // (Exercisable ceiling also checked below outside `begOut && endOut` per RT28-07!)
    }

    // RT28-07: Enforce Exercisable >= 0 and Exercisable <= Ending Outstanding even when Beg Outstanding is omitted!
    if (exerEnd) {
      const eTol = shareTol(Math.max(Math.abs(exerEnd.value), Math.abs(endOut?.value ?? 0)), [exerEnd, endOut]);
      const negFail = exerEnd.value < -eTol;
      const capFail = endOut !== undefined && exerEnd.value > endOut.value + eTol;
      if (negFail || capFail) {
        pushCheck({
          kind: "SBC_GRANT_ROLLFORWARD",
          sheet: exerEnd.ref.sheet,
          period: pd.period,
          title: `${pd.period}: Exercisable / Vested Domain Violation`,
          status: "FAIL",
          severity: "RED",
          expectedValue: endOut?.value ?? 0,
          actualValue: exerEnd.value,
          formattedExpected: endOut !== undefined ? `0 .. ${formatShares(endOut.value)}` : ">= 0",
          formattedActual: formatShares(exerEnd.value),
          detail: negFail
            ? `Options Exercisable (${formatShares(exerEnd.value)}) cannot be negative.`
            : `Options Exercisable (${formatShares(exerEnd.value)}) exceeds Ending Outstanding (${formatShares(endOut!.value)}).`,
          refs: collectRefs(exerEnd, endOut),
        });
      }
    }

    if (!isSummaryRollup(pd.granularity) && prevNonSummary && begOut) {
      const prevEnd = prevNonSummary.scalars.get("END_OUTSTANDING");
      if (prevEnd && prevNonSummary.granularity === pd.granularity) {
        const diff = begOut.value - prevEnd.value;
        if (Math.abs(diff) > shareTol(Math.max(Math.abs(prevEnd.value), Math.abs(begOut.value)), [prevEnd, begOut])) {
          pushCheck({
            kind: "SBC_GRANT_ROLLFORWARD",
            sheet: begOut.ref.sheet,
            period: pd.period,
            title: `${pd.period}: Option Outstanding Carryforward Break`,
            status: "FAIL",
            severity: "RED",
            expectedValue: prevEnd.value,
            actualValue: begOut.value,
            formattedExpected: formatShares(prevEnd.value),
            formattedActual: formatShares(begOut.value),
            detail: `Beginning Outstanding (${formatShares(begOut.value)}) does not match ${prevNonSummary.period} Ending Outstanding (${formatShares(prevEnd.value)}).`,
            refs: collectRefs(prevEnd, begOut),
          });
        }
      }
    }

    // ── Check 3: Departmental SBC Allocation & Straight-Line Amortization Proof ──
    const deptParts = [sbcCogs, sbcRd, sbcSm, sbcGa, sbcOther].filter((c): c is ExtractedSbcCell => c !== undefined);
    if (deptParts.length >= 2 && totExp) {
      const expTot = deptParts.reduce((a, c) => a + c.value, 0);
      const diff = totExp.value - expTot;
      const ok = Math.abs(diff) <= moneyTol(Math.max(Math.abs(expTot), Math.abs(totExp.value)), [...deptParts, totExp]);
      pushCheck({
        kind: "SBC_EXPENSE_AMORTIZATION",
        sheet: totExp.ref.sheet,
        period: pd.period,
        title: `${pd.period}: Departmental SBC Allocation = Total SBC Expense`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: expTot,
        actualValue: totExp.value,
        formattedExpected: formatMoney(expTot, primaryCurrency),
        formattedActual: formatMoney(totExp.value, primaryCurrency),
        detail: ok
          ? `Departmental SBC lines (${deptParts.map((p) => p.label).join(" + ")}) tie to Total SBC Expense (${formatMoney(totExp.value, primaryCurrency)}).`
          : `Departmental SBC sums to ${formatMoney(expTot, primaryCurrency)} vs reported Total SBC Expense ${formatMoney(totExp.value, primaryCurrency)} (variance ${formatMoney(diff, primaryCurrency)}).`,
        refs: collectRefs(...deptParts, totExp),
      });
    }

    // RT28-07: Explicit domain validation on Forfeiture Rate [0, 1), Vesting Years > 0, and Remaining Recognition Period >= 0!
    if (forfRate && (forfRate.value < -1e-9 || forfRate.value >= 1)) {
      pushCheck({
        kind: "SBC_EXPENSE_AMORTIZATION",
        sheet: forfRate.ref.sheet,
        period: pd.period,
        title: `${pd.period}: Invalid Estimated Forfeiture Rate`,
        status: "FAIL",
        severity: "RED",
        expectedValue: 0,
        actualValue: forfRate.value,
        formattedExpected: "0.00% .. <100.00%",
        formattedActual: `${(forfRate.value * 100).toFixed(2)}%`,
        detail: `Estimated Forfeiture Rate (${(forfRate.value * 100).toFixed(2)}%) must be in [0%, 100%) under ASC 718.`,
        refs: collectRefs(forfRate),
      });
    }
    if (vestYrs && vestYrs.value <= 0) {
      pushCheck({
        kind: "SBC_EXPENSE_AMORTIZATION",
        sheet: vestYrs.ref.sheet,
        period: pd.period,
        title: `${pd.period}: Invalid Vesting Period (<= 0 Years)`,
        status: "FAIL",
        severity: "RED",
        expectedValue: 1,
        actualValue: vestYrs.value,
        formattedExpected: "> 0 years",
        formattedActual: `${vestYrs.value} years`,
        detail: `Vesting Period (${vestYrs.value} years) must be strictly positive.`,
        refs: collectRefs(vestYrs),
      });
    }
    if (remYrs && remYrs.value < -1e-9) {
      pushCheck({
        kind: "SBC_UNRECOGNIZED_ROLLFORWARD",
        sheet: remYrs.ref.sheet,
        period: pd.period,
        title: `${pd.period}: Negative Remaining Recognition Period`,
        status: "FAIL",
        severity: "RED",
        expectedValue: 0,
        actualValue: remYrs.value,
        formattedExpected: ">= 0 years",
        formattedActual: `${remYrs.value} years`,
        detail: `Weighted-Average Remaining Recognition Period (${remYrs.value} years) cannot be negative.`,
        refs: collectRefs(remYrs),
      });
    }

    // RT28-04: Gate single-grant straight-line annual SBC proof to single-grant / single-period / vertical layouts (never multi-year cumulative P&Ls!)
    const isSingleGrantContext = anyVerticalSheet || mergedOrder.length === 1 || pd.granularity === "GENERIC";
    if (isSingleGrantContext && totFv && vestYrs && vestYrs.value > 0 && totExp && !begUnrec) {
      const fr = forfRate?.value ?? 0;
      const validFr = fr >= -1e-9 && fr < 1;
      const netGrantFv = totFv.value * Math.max(0, 1 - fr);
      const expAnnual = netGrantFv / vestYrs.value;
      const diff = totExp.value - expAnnual;
      const ok = validFr && Math.abs(diff) <= moneyTol(Math.max(Math.abs(expAnnual), Math.abs(totExp.value)), [totFv, totExp]);
      pushCheck({
        kind: "SBC_EXPENSE_AMORTIZATION",
        sheet: totExp.ref.sheet,
        period: pd.period,
        title: `${pd.period}: Straight-Line Annual SBC Amortization Proof`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: expAnnual,
        actualValue: totExp.value,
        formattedExpected: formatMoney(expAnnual, primaryCurrency),
        formattedActual: formatMoney(totExp.value, primaryCurrency),
        detail: !validFr
          ? `Cannot validate straight-line amortization with out-of-range Forfeiture Rate (${(fr * 100).toFixed(2)}%).`
          : ok
            ? `Net Grant FV (${formatMoney(netGrantFv, primaryCurrency)}) / ${vestYrs.value}y vesting ties to Annual SBC Expense (${formatMoney(totExp.value, primaryCurrency)}).`
            : `Expected straight-line annual SBC ${formatMoney(expAnnual, primaryCurrency)} vs reported ${formatMoney(totExp.value, primaryCurrency)} (variance ${formatMoney(diff, primaryCurrency)}).`,
        refs: collectRefs(totFv, vestYrs, forfRate, totExp),
      });
    }

    // ── Check 4: Unrecognized Compensation Cost Rollforward (ASC 718-10-50-2(i), RT28-07 & RT28-11 hardened!) ──
    if (begUnrec && endUnrec) {
      const newG = newUnrec?.value ?? totFv?.value ?? 0;
      const recCell = recUnrecExp ?? totExp;
      const recAbs = recCell ? Math.abs(recCell.value) : 0;
      const forfAbs = forfUnrec ? Math.abs(forfUnrec.value) : 0;
      const expEndUnrec = begUnrec.value + newG - recAbs - forfAbs;
      const diff = endUnrec.value - expEndUnrec;
      const tol = moneyTol(Math.max(Math.abs(begUnrec.value), Math.abs(endUnrec.value), Math.abs(newG)), [begUnrec, endUnrec]);
      const domainBreach =
        begUnrec.value < -tol ||
        endUnrec.value < -tol ||
        newG < -tol ||
        forfAbs > begUnrec.value + newG + tol;
      const ok = !domainBreach && Math.abs(diff) <= tol;
      pushCheck({
        kind: "SBC_UNRECOGNIZED_ROLLFORWARD",
        sheet: endUnrec.ref.sheet,
        period: pd.period,
        title: `${pd.period}: Unrecognized Compensation Cost Rollforward`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: expEndUnrec,
        actualValue: endUnrec.value,
        formattedExpected: formatMoney(expEndUnrec, primaryCurrency),
        formattedActual: formatMoney(endUnrec.value, primaryCurrency),
        detail: domainBreach
          ? `Unrecognized compensation domain breach (negative balance or forfeited unrecognized exceeds Beg + New Grants).`
          : ok
            ? `Beg Unrecognized (${formatMoney(begUnrec.value, primaryCurrency)}) + New Grants (${formatMoney(newG, primaryCurrency)}) - Recognized SBC (${formatMoney(recAbs, primaryCurrency)})${forfAbs > 0 ? ` - Forfeited (${formatMoney(forfAbs, primaryCurrency)})` : ""} ties to Ending Unrecognized Comp (${formatMoney(endUnrec.value, primaryCurrency)}).`
            : `Expected Ending Unrecognized Comp ${formatMoney(expEndUnrec, primaryCurrency)} vs reported ${formatMoney(endUnrec.value, primaryCurrency)} (variance ${formatMoney(diff, primaryCurrency)}).`,
        refs: collectRefs(begUnrec, newUnrec ?? totFv, recCell, forfUnrec, endUnrec),
      });
    }

    if (!isSummaryRollup(pd.granularity) && prevNonSummary && begUnrec) {
      const prevEndU = prevNonSummary.scalars.get("END_UNRECOGNIZED");
      if (prevEndU && prevNonSummary.granularity === pd.granularity) {
        const diff = begUnrec.value - prevEndU.value;
        if (Math.abs(diff) > moneyTol(Math.max(Math.abs(prevEndU.value), Math.abs(begUnrec.value)), [prevEndU, begUnrec])) {
          pushCheck({
            kind: "SBC_UNRECOGNIZED_ROLLFORWARD",
            sheet: begUnrec.ref.sheet,
            period: pd.period,
            title: `${pd.period}: Unrecognized Comp Carryforward Break`,
            status: "FAIL",
            severity: "RED",
            expectedValue: prevEndU.value,
            actualValue: begUnrec.value,
            formattedExpected: formatMoney(prevEndU.value, primaryCurrency),
            formattedActual: formatMoney(begUnrec.value, primaryCurrency),
            detail: `Beginning Unrecognized Comp (${formatMoney(begUnrec.value, primaryCurrency)}) does not match ${prevNonSummary.period} Ending (${formatMoney(prevEndU.value, primaryCurrency)}).`,
            refs: collectRefs(prevEndU, begUnrec),
          });
        }
      }
    }

    // ── Check 5: Aggregate Intrinsic Value & WAEP Jensen's Inequality Proof (ASC 718-10-50-2(c)(2), RT28-02 & RT28-07!) ──
    const optCount = endOut ?? granted;
    if (intrVal && periodEndStockP && waep && optCount && optCount.value > 0) {
      if (periodEndStockP.value < 0 || waep.value < 0) {
        pushCheck({
          kind: "SBC_WAEP_INTRINSIC_VALUE",
          sheet: intrVal.ref.sheet,
          period: pd.period,
          title: `${pd.period}: Invalid Negative Stock Price or WAEP`,
          status: "FAIL",
          severity: "RED",
          formattedExpected: "Stock Price >= 0, WAEP >= 0",
          formattedActual: `S=${formatMoney(periodEndStockP.value, primaryCurrency)}, WAEP=${formatMoney(waep.value, primaryCurrency)}`,
          detail: `Stock Price and WAEP must be non-negative to validate Aggregate Intrinsic Value.`,
          refs: collectRefs(periodEndStockP, waep, intrVal),
        });
      } else {
        const lowerBound = Math.max(0, periodEndStockP.value - waep.value) * optCount.value;
        const upperBound = Math.max(0, periodEndStockP.value) * optCount.value;
        const tol = moneyTol(Math.max(lowerBound, intrVal.value), [intrVal]);
        const ok = intrVal.value >= lowerBound - tol && intrVal.value <= upperBound + tol && intrVal.value >= -tol;
        pushCheck({
          kind: "SBC_WAEP_INTRINSIC_VALUE",
          sheet: intrVal.ref.sheet,
          period: pd.period,
          title: `${pd.period}: Aggregate Intrinsic Value vs WAEP Bounds`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: lowerBound,
          actualValue: intrVal.value,
          formattedExpected: `${formatMoney(lowerBound, primaryCurrency)} .. ${formatMoney(upperBound, primaryCurrency)}`,
          formattedActual: formatMoney(intrVal.value, primaryCurrency),
          detail: ok
            ? `Aggregate Intrinsic Value (${formatMoney(intrVal.value, primaryCurrency)}) satisfies ASC 718 Jensen bounds [max(0, S - WAEP) × N = ${formatMoney(lowerBound, primaryCurrency)}, S × N = ${formatMoney(upperBound, primaryCurrency)}].`
            : `Aggregate Intrinsic Value (${formatMoney(intrVal.value, primaryCurrency)}) violates ASC 718 bounds [${formatMoney(lowerBound, primaryCurrency)}, ${formatMoney(upperBound, primaryCurrency)}] for S=${formatMoney(periodEndStockP.value, primaryCurrency)}, WAEP=${formatMoney(waep.value, primaryCurrency)}, N=${formatShares(optCount.value)}.`,
          refs: collectRefs(periodEndStockP, waep, optCount, intrVal),
        });
      }
    }

    if (!isSummaryRollup(pd.granularity)) prevNonSummary = pd;
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: SbcAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const latest = schedule[schedule.length - 1];
  const metrics: SbcSummaryMetrics = {
    standardLabel: "ASC 718 / IFRS 2",
    periodCount: schedule.length,
    latestPeriod: latest?.period,
    latestTotalSbcExpense: latest?.totalSbcExpense,
    latestEndingOutstanding: latest?.endOutstanding,
    latestEndingUnrecognizedComp: latest?.endUnrecognizedComp,
    latestFairValuePerOption: latest?.grantDateFairValuePerShare,
    latestExpectedVolatility: latest?.expectedVolatility,
    latestWaep: latest?.exercisePriceWaep,
    latestAggregateIntrinsicValue: latest?.aggregateIntrinsicValue,
  };

  if (checks.length === 0) {
    warnings.push("SBC schedule labels detected, but insufficient paired components to execute ASC 718 verification checks.");
  }

  return {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    sheetEvaluated: compatibleSheets.map((s) => s.sheetName).join(", "),
    currency: primaryCurrency,
    overallStatus,
    metrics,
    schedule,
    checks,
    passCount,
    warningCount,
    failCount,
    warnings,
  };
}

/** Build Big 4 / Controllership ASC 718 / IFRS 2 Stock-Based Compensation Audit Memo Markdown! */
export function buildSbcAuditMemoMarkdown(
  report: SbcAuditReport,
  engagement?: EngagementMetadata,
): string {
  const cur = report.currency;
  const m = report.metrics;
  const lines: string[] = [
    `# Crossfoot Institutional ASC 718 / IFRS 2 Stock-Based Compensation Audit Memo`,
    ``,
    `- **Engine:** Crossfoot v${CROSSFOOT_VERSION}`,
    `- **Source:** ${mdEsc(report.sourceName)}${report.sheetEvaluated ? ` (${mdEsc(report.sheetEvaluated)})` : ""}`,
    `- **Accounting Standard:** ${m.standardLabel}`,
    `- **Currency:** ${cur}`,
    `- **Overall Verdict:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
  ];
  if (engagement?.clientName) lines.push(`- **Client / Entity:** ${mdEsc(engagement.clientName)}`);
  if (engagement?.engagementPeriod) lines.push(`- **Period:** ${mdEsc(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy) lines.push(`- **Prepared By:** ${mdEsc(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${mdEsc(engagement.reviewer)}`);
  lines.push(``);

  if (m.periodCount > 0) {
    lines.push(`## Executive SBC Summary (${mdEsc(m.latestPeriod ?? "Latest Period")})`, ``);
    if (m.latestTotalSbcExpense !== undefined) lines.push(`- **Total SBC Expense:** ${formatMoney(m.latestTotalSbcExpense, cur)}`);
    if (m.latestFairValuePerOption !== undefined) {
      lines.push(
        `- **Grant-Date Fair Value / Option:** ${formatMoney(m.latestFairValuePerOption, cur)}${
          m.latestExpectedVolatility !== undefined ? ` (Volatility ${(m.latestExpectedVolatility * 100).toFixed(1)}%)` : ""
        }`,
      );
    }
    if (m.latestEndingOutstanding !== undefined) lines.push(`- **Ending Options / RSUs Outstanding:** ${formatShares(m.latestEndingOutstanding)}`);
    if (m.latestEndingUnrecognizedComp !== undefined) lines.push(`- **Ending Unrecognized Comp Cost:** ${formatMoney(m.latestEndingUnrecognizedComp, cur)}`);
    if (m.latestAggregateIntrinsicValue !== undefined) lines.push(`- **Aggregate Intrinsic Value:** ${formatMoney(m.latestAggregateIntrinsicValue, cur)}`);
    lines.push(``);
  }

  if (report.checks.length > 0) {
    lines.push(
      `## ASC 718 / IFRS 2 Mathematical Verification Schedule`,
      ``,
      `| ID | Period | Check | Expected | Actual | Status | Cells | Detail |`,
      `| --- | --- | --- | ---: | ---: | :---: | --- | --- |`,
    );
    for (const c of report.checks) {
      const refsStr = c.refs.length > 0 ? c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") : "—";
      lines.push(
        `| ${c.id} | ${mdEsc(c.period ?? "—")} | ${mdEsc(c.title)} | ${mdEsc(c.formattedExpected ?? "—")} | ${mdEsc(c.formattedActual ?? "—")} | **${c.status}** | ${mdEsc(refsStr)} | ${mdEsc(c.detail)} |`,
      );
    }
    lines.push(``);
  }

  if (report.warnings.length > 0) {
    lines.push(`## Warnings`, ``);
    for (const w of report.warnings) lines.push(`- ${mdEsc(w)}`);
    lines.push(``);
  }
  return lines.join("\n");
}
