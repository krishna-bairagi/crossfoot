import {
  CROSSFOOT_VERSION,
  type EngagementMetadata,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxWorkbookModel,
} from "./types.ts";

/**
 * Crossfoot v6.8.0 — Commercial Engine #46:
 * Institutional Regulated Utilities, Power Generation & Infrastructure Rate-Base Economics Audit Engine
 * (FERC / ASC 980 / IFRS 14 Rate Base, Allowed ROE, Revenue Requirement, Exact-Calendar-Hour Capacity Factor,
 * Realized Power Price, Thermal Heat Rate, Fuel Cost/MWh, Moody's/S&P FFO/Debt, Interest Coverage & Payout).
 *
 * 100% browser-native, zero-upload, deterministic, zero-Node dependencies.
 */

export type UtilityCheckStatus = "PASS" | "WARNING" | "FAIL";

export type UtilityCheckKind =
  | "UTIL_RATEBASE_PROOF"
  | "UTIL_GEN_PROOF"
  | "UTIL_CREDIT_PROOF"
  | "UTIL_RISK_WATCH"
  | "UTIL_EVAL_ERROR";

export interface UtilityCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface UtilityAuditCheck {
  id: string;
  kind: UtilityCheckKind;
  sheet: string;
  period?: string;
  priorPeriod?: string;
  accountKey?: string;
  title: string;
  status: UtilityCheckStatus;
  expectedValue?: number;
  actualValue?: number;
  formattedExpected?: string;
  formattedActual?: string;
  detail: string;
  refs: UtilityCellRef[];
}

export interface UtilityPeriodSchedule {
  sheet: string;
  period: string;
  currency: string;
  monthsInPeriod: number;
  hoursInPeriod: number;
  moneyTol: number;
  begRateBase?: number;
  regCapex?: number;
  regDepreciation?: number;
  aditChange?: number;
  endRateBase?: number;
  avgRateBase?: number;
  equityRatio?: number;
  debtRatio?: number;
  allowedRoe?: number;
  costOfDebt?: number;
  allowedRor?: number;
  allowedReturn?: number;
  omExpense?: number;
  taxExpense?: number;
  revRequirement?: number;
  regNetIncome?: number;
  regCommonEquity?: number;
  earnedRoe?: number;
  nameplateMw?: number;
  netGenMwh?: number;
  capacityFactor?: number;
  genRevenue?: number;
  realizedPricePerMwh?: number;
  fuelMmbtu?: number;
  heatRateBtuKwh?: number;
  fuelExpense?: number;
  fuelCostPerMwh?: number;
  ffo?: number;
  totalDebt?: number;
  ffoToDebt?: number;
  ebitda?: number;
  interestExpense?: number;
  interestCoverage?: number;
  dividendsPaid?: number;
  payoutRatio?: number;
}

export interface UtilityAuditMetrics {
  standardLabel: string;
  periodCount: number;
  latestPeriod?: string;
  latestEndRateBase?: number;
  latestEndRateBaseCurrency?: string;
  latestAllowedRoe?: number;
  latestEarnedRoe?: number;
  latestAllowedRor?: number;
  latestRevRequirement?: number;
  latestRevRequirementCurrency?: string;
  latestNameplateMw?: number;
  latestNetGenMwh?: number;
  latestCapacityFactor?: number;
  latestRealizedPricePerMwh?: number;
  latestRealizedPriceCurrency?: string;
  latestHeatRateBtuKwh?: number;
  latestFfoToDebt?: number;
  latestInterestCoverage?: number;
  latestPayoutRatio?: number;
}

export interface UtilityAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  currency: string;
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: UtilityAuditMetrics;
  schedule: UtilityPeriodSchedule[];
  checks: UtilityAuditCheck[];
  warnings: string[];
}

export interface UtilityAuditOptions {
  materiality?: number;
  currency?: string;
}

type UtilKey =
  | "BEG_RATE_BASE"
  | "REG_CAPEX"
  | "REG_DEPRECIATION"
  | "ADIT_CHANGE"
  | "END_RATE_BASE"
  | "AVG_RATE_BASE"
  | "EQUITY_RATIO"
  | "DEBT_RATIO"
  | "ALLOWED_ROE"
  | "COST_OF_DEBT"
  | "ALLOWED_ROR"
  | "ALLOWED_RETURN"
  | "OM_EXPENSE"
  | "TAXES_OTHER_THAN_INCOME"
  | "INCOME_TAX_EXPENSE"
  | "REV_REQUIREMENT"
  | "REG_NET_INCOME"
  | "REG_COMMON_EQUITY"
  | "EARNED_ROE"
  | "NAMEPLATE_MW"
  | "NET_GEN_MWH"
  | "CAPACITY_FACTOR"
  | "GEN_REVENUE"
  | "REALIZED_PRICE_MWH"
  | "FUEL_MMBTU"
  | "HEAT_RATE"
  | "FUEL_EXPENSE"
  | "FUEL_COST_MWH"
  | "FFO"
  | "TOTAL_DEBT"
  | "FFO_TO_DEBT"
  | "EBITDA"
  | "INTEREST_EXPENSE"
  | "INTEREST_COVERAGE"
  | "DIVIDENDS_PAID"
  | "PAYOUT_RATIO";

const PCT_KEYS = new Set<UtilKey>([
  "EQUITY_RATIO",
  "DEBT_RATIO",
  "ALLOWED_ROE",
  "COST_OF_DEBT",
  "ALLOWED_ROR",
  "EARNED_ROE",
  "CAPACITY_FACTOR",
  "FFO_TO_DEBT",
  "PAYOUT_RATIO",
]);

const BOUNDED_PCT_KEYS = new Set<UtilKey>([
  "EQUITY_RATIO",
  "DEBT_RATIO",
  "ALLOWED_ROE",
  "COST_OF_DEBT",
  "ALLOWED_ROR",
  "CAPACITY_FACTOR",
]);

const MW_KEYS = new Set<UtilKey>(["NAMEPLATE_MW"]);
const MWH_KEYS = new Set<UtilKey>(["NET_GEN_MWH"]);
const FUEL_VOL_KEYS = new Set<UtilKey>(["FUEL_MMBTU"]);
const PER_MWH_KEYS = new Set<UtilKey>(["REALIZED_PRICE_MWH", "FUEL_COST_MWH"]);
const HEAT_RATE_KEYS = new Set<UtilKey>(["HEAT_RATE"]);
const MULT_KEYS = new Set<UtilKey>(["INTEREST_COVERAGE"]);

const CARRYFORWARD_GRANS = new Set(["YEAR", "HALF", "QUARTER", "MONTH"]);

function colIndexToLetter(colIdx: number): string {
  let n = colIdx + 1;
  let s = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function currencySymbol(ccy: string): string {
  const c = ccy.toUpperCase();
  if (c === "USD") return "$";
  if (c === "EUR") return "€";
  if (c === "GBP") return "£";
  if (c === "JPY" || c === "CNY") return "¥";
  if (c === "KRW") return "₩";
  if (c === "INR") return "₹";
  if (c === "CAD") return "C$";
  if (c === "AUD") return "A$";
  if (c === "SGD") return "S$";
  if (c === "HKD") return "HK$";
  if (c === "BRL") return "R$";
  if (c === "CHF") return "CHF ";
  return `${c} `;
}

function isZeroDecCurrency(ccy: string): boolean {
  const c = ccy.toUpperCase();
  return c === "JPY" || c === "KRW";
}

function fmtMoney(v: number, ccy: string): string {
  const sym = currencySymbol(ccy);
  const abs = Math.abs(v);
  const sign = v < 0 ? "-" : "";
  if (abs < (isZeroDecCurrency(ccy) ? 0.5 : 0.005)) return isZeroDecCurrency(ccy) ? `${sym}0` : `${sym}0.00`;
  if (abs >= 1e12) return `${sign}${sym}${(abs / 1e12).toFixed(2)}T`;
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(2)}K`;
  const fd = isZeroDecCurrency(ccy) ? 0 : 2;
  return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: fd, maximumFractionDigits: fd })}`;
}

function fmtPerMwh(v: number, ccy: string): string {
  const sym = currencySymbol(ccy);
  const sign = v < 0 ? "-" : "";
  const fd = isZeroDecCurrency(ccy) ? 0 : 2;
  return `${sign}${sym}${Math.abs(v).toLocaleString("en-US", { minimumFractionDigits: fd, maximumFractionDigits: fd })}/MWh`;
}

function fmtPct(v: number): string {
  return `${(v * 100).toFixed(2)}%`;
}

function fmtMult(v: number): string {
  return `${v.toFixed(2)}x`;
}

function fmtNum(v: number, unit = ""): string {
  const abs = Math.abs(v);
  const sign = v < 0 ? "-" : "";
  const suffix = unit ? ` ${unit}` : "";
  if (abs >= 1e9) return `${sign}${(abs / 1e9).toFixed(2)}B${suffix}`;
  if (abs >= 1e6) return `${sign}${(abs / 1e6).toFixed(2)}M${suffix}`;
  return `${sign}${abs.toLocaleString("en-US", { maximumFractionDigits: Math.abs(v - Math.round(v)) < 1e-6 ? 0 : 2 })}${suffix}`;
}

function inferCurrencyFromText(text: string): string | null {
  const t = text.replace(/[\u2018\u2019]/g, "'");
  if (/\bUSD\b|(?<![A-Z])US\$/i.test(t) || /\(\s*\$\s*(?:in\b|millions?|billions?|thousands?|M|B|K)?/i.test(t)) return "USD";
  if (/\bEUR\b|€/i.test(t)) return "EUR";
  if (/\bGBP\b|£/i.test(t)) return "GBP";
  if (/\bJPY\b|¥\s*(?:in\b|millions?|billions?|thousands?|\d)/i.test(t)) return "JPY";
  if (/\bKRW\b|₩/i.test(t)) return "KRW";
  if (/\bCNY\b|\bRMB\b/i.test(t)) return "CNY";
  if (/\bINR\b|₹/i.test(t)) return "INR";
  if (/\bCAD\b|(?<![A-Z])C\$/i.test(t)) return "CAD";
  if (/\bAUD\b|(?<![A-Z])A\$/i.test(t)) return "AUD";
  if (/\bSGD\b|(?<![A-Z])S\$/i.test(t)) return "SGD";
  if (/\bHKD\b|(?<![A-Z])HK\$/i.test(t)) return "HKD";
  if (/\bBRL\b|(?<![A-Z])R\$/i.test(t)) return "BRL";
  if (/\bCHF\b/i.test(t)) return "CHF";
  if (/\$/.test(t)) return "USD";
  return null;
}

const NON_MONEY_UTIL_NOUNS = "mwh|gwh|twh|kwh|mw|gw|kw|mmbtu|btu|generation|capacity|output|dispatch|fuel\\s+volume";

function inferMoneyScaleFromText(text: string): number | undefined {
  const t = text.replace(/[\u2018\u2019]/g, "'");
  if (
    /\(\s*(?:(?:[$€£¥₹₩]|USD|EUR|GBP|CAD|AUD|JPY|KRW|CNY|INR|BRL)\s+)?(?:in\s+)?(?:actual|exact|raw|unscaled|ones|dollars?|euros?|pounds?|yen)\s*\)/i.test(
      t,
    ) ||
    /\b(?:in\s+)?(?:actual\s+)?(?:dollars?|euros?|pounds?|yen)\b/i.test(t) ||
    /(?:[$€£¥₹₩]|USD|EUR|GBP|CAD|AUD|JPY|KRW|CNY|INR|BRL)\s+(?:in\s+)?(?:actual|exact|raw|unscaled|ones)\b/i.test(t)
  ) {
    return 1;
  }
  if (
    /(?:[$€£¥₹₩]|USD|EUR|GBP|CAD|AUD|CHF|SGD|HKD|JPY|KRW|CNY|INR|BRL)\s*(?:in\s+)?(?:billions?|bn\b|B\b)/i.test(t) ||
    /\bbillions?\s+of\s+(?:USD|EUR|GBP|CAD|AUD|CHF|SGD|HKD|JPY|KRW|CNY|INR|BRL|dollars?|euros?|pounds?|yen)/i.test(t)
  ) {
    return 1e9;
  }
  if (
    /(?:[$€£¥₹₩]|USD|EUR|GBP|CAD|AUD|CHF|SGD|HKD|JPY|KRW|CNY|INR|BRL)\s*(?:in\s+)?(?:millions?|mn\b|MM\b|M\b)/i.test(t) ||
    /\bmillions?\s+of\s+(?:USD|EUR|GBP|CAD|AUD|CHF|SGD|HKD|JPY|KRW|CNY|INR|BRL|dollars?|euros?|pounds?|yen)/i.test(t)
  ) {
    return 1e6;
  }
  if (
    /(?:[$€£¥₹₩]|USD|EUR|GBP|CAD|AUD|CHF|SGD|HKD|JPY|KRW|CNY|INR|BRL)\s*(?:in\s+)?(?:thousands?|000s?|K\b)/i.test(t) ||
    /\bthousands?\s+of\s+(?:USD|EUR|GBP|CAD|AUD|CHF|SGD|HKD|JPY|KRW|CNY|INR|BRL|dollars?|euros?|pounds?|yen)/i.test(t)
  ) {
    return 1e3;
  }
  const stripped = t
    .replace(
      new RegExp(
        `(?:${NON_MONEY_UTIL_NOUNS})\\s*(?:in\\s+|\\(\\s*(?:in\\s+)?)?(?:billions?|millions?|thousands?|000s?|actual|exact|raw|unscaled|ones|units?)\\s*\\)?`,
        "gi",
      ),
      " ",
    )
    .replace(new RegExp(`\\b(?:billions?|millions?|thousands?)\\s+of\\s+(?:${NON_MONEY_UTIL_NOUNS})`, "gi"), " ");
  if (/\bin\s+billions?\b|\(\s*billions?\s*\)/i.test(stripped)) return 1e9;
  if (/\bin\s+millions?\b|\(\s*millions?\s*\)/i.test(stripped)) return 1e6;
  if (/\bin\s+thousands?\b|\(\s*thousands?\s*\)|\(\s*000s?\s*\)/i.test(stripped)) return 1e3;
  return undefined;
}

/** Convert energy generation unit (MWh / GWh / TWh / kWh + optional scale) to base MWh. */
function inferEnergyToMwhScale(text: string, isRowLabel = false): number | undefined {
  const t = text.replace(/[\u2018\u2019]/g, "'");
  if (/(?:per|\/)\s*(?:mwh|kwh|gwh|twh)\b/i.test(t)) return undefined;
  if (/\btwh\b|terawatt[- ]?hours?/i.test(t)) return 1e6;
  if (/\bgwh\b|gigawatt[- ]?hours?/i.test(t)) {
    if (/\bgwh\s+(?:in\s+)?thousands?\b|\bthousands?\s+of\s+gwh\b/i.test(t)) return 1e6;
    return 1e3;
  }
  if (/\bmwh\b|megawatt[- ]?hours?|generation|output|dispatch/i.test(t)) {
    if (/\b(?:mwh|generation|output)\s+(?:in\s+)?millions?\b|\bmillions?\s+of\s+mwh\b|\(\s*(?:in\s+)?(?:millions?|mn|MM)\s+mwh\s*\)/i.test(t)) return 1e6;
    if (/\b(?:mwh|generation|output)\s+(?:in\s+)?thousands?\b|\bthousands?\s+of\s+mwh\b|\(\s*(?:000s?|thousands?)\s+mwh\s*\)/i.test(t)) return 1e3;
    if (/\b(?:mwh|generation|output)\s+(?:in\s+)?(?:actual|exact|raw|unscaled)\b/i.test(t)) return 1;
    if (isRowLabel) {
      if (/\(\s*(?:in\s+)?(?:millions?|mn|MM)\s*\)|\(\s*M\s*\)/i.test(t)) return 1e6;
      if (/\(\s*(?:in\s+)?(?:thousands?|000s?)\s*\)|\(\s*K\s*\)/i.test(t)) return 1e3;
    }
    // RT58-07: Explicit base `(MWh)` without a scale multiplier resets to 1 MWh!
    if (/\(\s*mwh(?:\s+in\s+(?:actual|exact|raw|unscaled))?\s*\)/i.test(t)) return 1;
  }
  if (/\bkwh\b|kilowatt[- ]?hours?/i.test(t) && !/\bbtu\s*\/\s*kwh\b/i.test(t)) {
    if (/\bkwh\s+(?:in\s+)?millions?\b|\bmillions?\s+of\s+kwh\b/i.test(t)) return 1e3;
    if (/\bkwh\s+(?:in\s+)?thousands?\b|\bthousands?\s+of\s+kwh\b/i.test(t)) return 1;
    return 1e-3;
  }
  return undefined;
}

/** Convert nameplate capacity unit (MW / GW / kW) to base MW (RT58-07: supports kW and bare (MW) reset!). */
function inferCapacityToMwScale(text: string, isRowLabel = false): number | undefined {
  const t = text.replace(/[\u2018\u2019]/g, "'");
  if (/\(\s*gw\s*\)|\bgw\b|\bgigawatts?\b/i.test(t) && !/\bgwh\b/i.test(t)) return 1e3;
  if (/\bkw\b|\bkilowatts?\b/i.test(t) && !/\bkwh\b/i.test(t)) {
    if (/\bkw\s+(?:in\s+)?thousands?\b|\bthousands?\s+of\s+kw\b/i.test(t)) return 1;
    return 1e-3;
  }
  if (/\b(?:mw|capacity)\s+(?:in\s+)?thousands?\b|\bthousands?\s+of\s+mw\b|\(\s*(?:000s?|thousands?)\s+mw\s*\)/i.test(t)) return 1e3;
  if (isRowLabel && /\(\s*(?:in\s+)?thousands?\s*\)/i.test(t)) return 1e3;
  if (/\(\s*mw(?:\s+in\s+(?:actual|exact|raw|unscaled))?\s*\)|\b(?:mw|capacity)\s+(?:in\s+)?(?:actual|exact|raw|unscaled)\b/i.test(t)) return 1;
  return undefined;
}

/** Convert fuel energy volume (MMBTU / millions of MMBTU / thousands of MMBTU) to base MMBTU. */
function inferFuelToMmbtuScale(text: string, isRowLabel = false): number | undefined {
  const t = text.replace(/[\u2018\u2019]/g, "'");
  if (/(?:per|\/)\s*mmbtu\b/i.test(t)) return undefined;
  if (/\bmmbtu\s+(?:in\s+)?millions?\b|\bmillions?\s+of\s+mmbtu\b|\(\s*(?:in\s+)?(?:millions?|mn|MM)\s+mmbtu\s*\)/i.test(t)) return 1e6;
  if (/\bmmbtu\s+(?:in\s+)?thousands?\b|\bthousands?\s+of\s+mmbtu\b|\(\s*(?:000s?|thousands?)\s+mmbtu\s*\)/i.test(t)) return 1e3;
  if (/\bmmbtu\s+(?:in\s+)?(?:actual|exact|raw)\b/i.test(t)) return 1;
  if (isRowLabel) {
    if (/\(\s*(?:in\s+)?(?:millions?|mn|MM)\s*\)/i.test(t)) return 1e6;
    if (/\(\s*(?:in\s+)?(?:thousands?|000s?)\s*\)/i.test(t)) return 1e3;
  }
  if (/\(\s*mmbtu(?:\s+in\s+(?:actual|exact|raw|unscaled))?\s*\)/i.test(t)) return 1;
  return undefined;
}

function cellEffectiveValue(cell: XlsxCellModel | undefined): number | string | boolean | null | undefined {
  if (!cell) return undefined;
  if (cell.formula !== undefined && cell.evaluatedValue !== undefined) return cell.evaluatedValue;
  return cell.cachedValue;
}

function cellErrorCode(cell: XlsxCellModel | undefined): string | null {
  if (!cell) return null;
  const errRe = /^#(?:DIV\/0!|REF!|VALUE!|NAME\?|N\/A|NUM!|NULL!|CALC!|SPILL!|ERROR!)$/i;
  if (typeof cell.evaluatedValue === "string" && errRe.test(cell.evaluatedValue.trim())) {
    return cell.evaluatedValue.trim().toUpperCase();
  }
  if (typeof cell.cachedValue === "string" && errRe.test(cell.cachedValue.trim())) {
    return cell.cachedValue.trim().toUpperCase();
  }
  if (cell.rawType === "error") return "#ERROR!";
  if (cell.staleCheckStatus === "EVAL_ERROR") return "#ERROR!";
  return null;
}

function cellNumericValue(
  cell: XlsxCellModel | undefined,
  isPctField: boolean,
  opts?: { isBoundedPct?: boolean; labelHasPctCue?: boolean },
): number | null {
  if (!cell) return null;
  const eff = cellEffectiveValue(cell);
  if (typeof eff === "number" && Number.isFinite(eff)) {
    const v = eff;
    if (isPctField && !cell.isPercentFmt) {
      if (opts?.labelHasPctCue) return v / 100;
      if (!opts?.isBoundedPct && Math.abs(v) > 1.0 && Math.abs(v) <= 100) return v / 100;
    }
    return v;
  }
  if (typeof eff === "string") {
    const raw = eff.trim();
    if (!raw || raw === "-" || raw === "—" || /^#[A-Z0-9/!?]+$/i.test(raw)) return null;
    const isPctStr = raw.endsWith("%");
    const isMultStr = /x$/i.test(raw);
    const unitSuffixRe = "(?:\\s*\\/\\s*(?:mwh|kwh|mmbtu)|\\s*(?:btu\\s*\\/\\s*kwh|mw|gw|mwh|gwh|twh|mmbtu))?";
    const ccyPrefixParen =
      "(?:(?:USD|EUR|GBP|CAD|AUD|CHF|SGD|HKD|JPY|KRW|CNY|INR|BRL)(?:\\s+(?:US|CA|AU|SG|HK|[CASR])\\$|\\s*[$€£¥₹₩]?)?|(?:US|CA|AU|SG|HK|[CASR])\\$|[$€£¥₹₩])?";
    // RT58-16: Support "(" before multi-token ISO+symbol like "(BRL R$48.00)/MWh" as well as "BRL R$(48.00)/MWh"!
    const isParen =
      new RegExp(`^\\s*${ccyPrefixParen}\\s*\\(\\s*[^()]+\\s*\\)\\s*[%xX]?${unitSuffixRe}\\s*$`, "i").test(raw) ||
      new RegExp(`^\\s*\\(\\s*${ccyPrefixParen}\\s*[^()]+\\s*\\)\\s*[%xX]?${unitSuffixRe}\\s*$`, "i").test(raw);
    const strippedParen = raw.replace(new RegExp(`${unitSuffixRe}\\s*$`, "i"), "").replace(/[()]/g, "");
    const cleaned = strippedParen
      .replace(
        /^(\s*[+-]?\s*)(?:(?:USD|EUR|GBP|CAD|AUD|CHF|SGD|HKD|JPY|KRW|CNY|INR|BRL)(?:\s+(?:US|CA|AU|SG|HK|[CASR])\$|\s*(?=[$€£¥₹₩\d+-]))|(?:US|CA|AU|SG|HK|[CASR])(?=\$))/i,
        "$1",
      )
      .replace(/[$€£¥₹₩,\s%xX]/g, "");
    if (!/^[+-]?(?:\d+\.?\d*|\.\d+)$/.test(cleaned)) return null;
    let num = Number(cleaned);
    if (!Number.isFinite(num)) return null;
    if (isParen && num > 0) num = -num;
    if (isPctStr) return num / 100;
    if (isPctField && !isMultStr) {
      if (opts?.labelHasPctCue) return num / 100;
      if (!opts?.isBoundedPct && Math.abs(num) > 1.0 && Math.abs(num) <= 100) return num / 100;
    }
    return num;
  }
  return null;
}

interface ParsedUtilPeriod {
  granularity: "YEAR" | "HALF" | "QUARTER" | "MONTH" | "YTD_Q1" | "YTD_Q2" | "YTD_Q3" | "M3" | "M6" | "M9" | "UNKNOWN";
  seq: number;
  months: number;
  hours: number;
  endSortKey: number;
}

function isLeapYear(yr: number): boolean {
  return (yr % 4 === 0 && yr % 100 !== 0) || yr % 400 === 0;
}

function daysInMonth(yr: number, month1To12: number): number {
  const days = [31, isLeapYear(yr) ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
  return days[month1To12 - 1] ?? 30;
}

function quarterDays(yr: number, q: number): number {
  if (q === 1) return 31 + (isLeapYear(yr) ? 29 : 28) + 31;
  if (q === 2) return 30 + 31 + 30;
  if (q === 3) return 31 + 31 + 30;
  return 31 + 30 + 31;
}

function trailingMonthsDays(yr: number, endMonth1To12: number, countMonths: number): number {
  let total = 0;
  for (let i = 0; i < countMonths; i++) {
    let m = endMonth1To12 - i;
    let y = yr;
    while (m <= 0) {
      m += 12;
      y -= 1;
    }
    total += daysInMonth(y, m);
  }
  return total;
}

function parseUtilPeriodOrder(label: string): ParsedUtilPeriod {
  const s = label.trim().replace(/\s+/g, " ");
  const normYr = (yRaw: number) => (yRaw < 100 ? 2000 + yRaw : yRaw);
  const monthNames: Record<string, number> = {
    jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6,
    jul: 7, aug: 8, sep: 9, sept: 9, oct: 10, nov: 11, dec: 12,
  };
  const extractEndMonth = (str: string, defaultMo: number): number => {
    const mm = str.match(/\b(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\b/i);
    return mm ? (monthNames[mm[1]!.toLowerCase()] ?? defaultMo) : defaultMo;
  };
  // RT58-04: Compute exact calendar days/hours & endSortKey from ending month in "Three/Six/Nine Months Ended <Month> <Day>, <Year>"!
  const nineM = s.match(/\b(?:9M(?=\d|\b)|nine\s+months?\s+ended\b)[\s'’/,-]*(?:[a-z]+\s+\d{1,2},?\s*)?((?:19|20)?\d{2})\b/i);
  if (nineM) {
    const yr = normYr(Number(nineM[1]));
    const endMo = extractEndMonth(s, 9);
    return { granularity: "M9", seq: yr, months: 9, hours: trailingMonthsDays(yr, endMo, 9) * 24, endSortKey: yr * 100 + endMo };
  }
  const sixM = s.match(/\b(?:6M(?=\d|\b)|six\s+months?\s+ended\b)[\s'’/,-]*(?:[a-z]+\s+\d{1,2},?\s*)?((?:19|20)?\d{2})\b/i);
  if (sixM) {
    const yr = normYr(Number(sixM[1]));
    const endMo = extractEndMonth(s, 6);
    return { granularity: "M6", seq: yr, months: 6, hours: trailingMonthsDays(yr, endMo, 6) * 24, endSortKey: yr * 100 + endMo };
  }
  const threeM = s.match(/\b(?:3M(?=\d|\b)|three\s+months?\s+ended\b)[\s'’/,-]*(?:[a-z]+\s+\d{1,2},?\s*)?((?:19|20)?\d{2})\b/i);
  if (threeM) {
    const yr = normYr(Number(threeM[1]));
    const endMo = extractEndMonth(s, 3);
    return { granularity: "M3", seq: yr, months: 3, hours: trailingMonthsDays(yr, endMo, 3) * 24, endSortKey: yr * 100 + endMo };
  }
  // RT58-04: Support "FY25 YTD Q2" in addition to "YTD Q2 2025" and "Q2 2025 YTD"!
  const ytdQ =
    s.match(/\bYTD\s*Q([1-3])\s*(?:FY\s*)?['’]?((?:19|20)?\d{2})\b/i) ??
    s.match(/\bQ([1-3])\s*(?:FY\s*)?['’]?((?:19|20)?\d{2})\s+YTD\b/i) ??
    s.match(/\b(?:FY\s*)?['’]?((?:19|20)?\d{2})\s+YTD\s*Q([1-3])\b/i);
  if (ytdQ) {
    const isYrFirst = !/^(?:YTD|Q)/i.test(ytdQ[0]!);
    const q = Number(isYrFirst ? ytdQ[2] : ytdQ[1]);
    const yr = normYr(Number(isYrFirst ? ytdQ[1] : ytdQ[2]));
    let d = 0;
    for (let i = 1; i <= q; i++) d += quarterDays(yr, i);
    return {
      granularity: q === 1 ? "YTD_Q1" : q === 2 ? "YTD_Q2" : "YTD_Q3",
      seq: yr,
      months: q * 3,
      hours: d * 24,
      endSortKey: yr * 100 + q * 3,
    };
  }
  // RT58-18: Support "1Q25" / "2Q2025" in addition to "Q1 2025" / "FY25 Q1"!
  const qtr =
    s.match(/\bQ([1-4])\s*(?:FY\s*)?['’]?((?:19|20)?\d{2})\b/i) ??
    s.match(/\b([1-4])Q\s*['’]?((?:19|20)?\d{2})\b/i) ??
    s.match(/\b(?:FY\s*)['’]?((?:19|20)?\d{2})\s*[-/ ]?\s*Q([1-4])\b/i) ??
    s.match(/\b((?:19|20)\d{2})\s*[-/ ]?\s*Q([1-4])\b/i);
  if (qtr) {
    const isQFirst = /^(?:Q[1-4]|[1-4]Q)/i.test(qtr[0]!);
    const q = Number(isQFirst ? qtr[1] : qtr[2]);
    const yr = normYr(Number(isQFirst ? qtr[2] : qtr[1]));
    return { granularity: "QUARTER", seq: yr * 4 + (q - 1), months: 3, hours: quarterDays(yr, q) * 24, endSortKey: yr * 100 + q * 3 };
  }
  const half =
    s.match(/\b([12])H\s*(?:FY\s*)?['’]?((?:19|20)?\d{2})\b/i) ??
    s.match(/\bH([12])\s*(?:FY\s*)?['’]?((?:19|20)?\d{2})\b/i) ??
    s.match(/\b(?:FY\s*)['’]?((?:19|20)?\d{2})\s*[-/ ]?\s*H([12])\b/i) ??
    s.match(/\b((?:19|20)\d{2})\s*[-/ ]?\s*H([12])\b/i);
  if (half) {
    const isHFirst = /^(?:[12]H|H[12])/i.test(half[0]!);
    const h = Number(isHFirst ? half[1] : half[2]);
    const yr = normYr(Number(isHFirst ? half[2] : half[1]));
    const d = h === 1 ? quarterDays(yr, 1) + quarterDays(yr, 2) : quarterDays(yr, 3) + quarterDays(yr, 4);
    return { granularity: "HALF", seq: yr * 2 + (h - 1), months: 6, hours: d * 24, endSortKey: yr * 100 + h * 6 };
  }
  const moM = s.match(/\b(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*[\s\-/,]+((?:19|20)\d{2})\b/i);
  if (moM && !/\b(?:year\s+ended|fiscal\s+year|12\s+months|twelve\s+months|ytd|ended)\b/i.test(s)) {
    const mNum = monthNames[moM[1]!.toLowerCase()] ?? 1;
    const yr = Number(moM[2]);
    return { granularity: "MONTH", seq: yr * 12 + (mNum - 1), months: 1, hours: daysInMonth(yr, mNum) * 24, endSortKey: yr * 100 + mNum };
  }
  const fy =
    s.match(/\b(?:FY|CY|LTM|TTM)?\s*['’]?((?:19|20)\d{2})[EA]?\b/i) ??
    s.match(/\bFY\s*['’]?(\d{2})[EA]?\b/i);
  if (fy) {
    const yr = normYr(Number(fy[1]));
    return { granularity: "YEAR", seq: yr, months: 12, hours: (isLeapYear(yr) ? 366 : 365) * 24, endSortKey: yr * 100 + 12 };
  }
  return { granularity: "UNKNOWN", seq: 0, months: 12, hours: 8760, endSortKey: 0 };
}

function isPeriodHeaderCell(raw: string): boolean {
  const s = raw.trim();
  if (!s || s.length > 48) return false;
  if (/^\d{1,3}(?:,\d{3})*(?:\.\d+)?$/.test(s)) return false;
  return (
    /\b(?:FY|CY|Q[1-4]|[1-4]Q|H[12]|[12]H|YTD|3M|6M|9M|LTM|TTM)\s*['’]?\d{2,4}[EA]?\b/i.test(s) ||
    /\b(?:19|20)\d{2}[EA]?\b/.test(s) ||
    /\b(?:three|six|nine|twelve)\s+months?\s+ended\b/i.test(s)
  );
}

interface ClassifiedUtilRow {
  key: UtilKey;
  priority: number;
  isAditDecrease?: boolean;
  isExplicitRegRoe?: boolean;
  hasPowerUnit?: boolean;
}

function classifyUtilityRow(labelRaw: string): ClassifiedUtilRow | null {
  const l = labelRaw.trim().replace(/[\u2018\u2019]/g, "'").replace(/\s+/g, " ");
  if (!l || l.length > 130) return null;
  const lClean = l
    .replace(
      /\(\s*(?:(?:[$€£¥₹₩]|USD|EUR|GBP|CAD|AUD|JPY|KRW|CNY|INR|BRL|CHF|SGD|HKD)\s*(?:in\s+(?:billions?|millions?|thousands?|actual))?|in\s+(?:billions?|millions?|thousands?|actual|dollars?|euros?|pounds?|yen)|000s?|actual|exact|unscaled|x|mw|gw|kw|mwh|gwh|twh|mmbtu|btu\s*\/\s*kwh|\$\s*\/\s*mwh)\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();

  // RT58-18: Allow "Target Equity Ratio" / "Target Debt Ratio" while rejecting guidance/budget/targets!
  const isTargetCapRatio = /\btarget\s+(?:regulated\s+|common\s+)?(?:equity|debt)\s+(?:ratio|layer|weight)\b/i.test(l);
  if (!isTargetCapRatio && /\b(?:target|guidance|consensus|budget|forecast\s+range|benchmark|covenant|minimum|maximum|policy|note\s+\d)\b/i.test(l)) {
    return null;
  }
  if (/\b(?:yoy\s+change|bps|basis\s+points?|variance|delta\s+vs)\b/i.test(l)) return null;

  const isTotal = /\b(?:total|consolidated|regulated|system-?wide|combined|fleet-?wide|utility)\b/i.test(l);
  const isSegment = /\b(?:merchant|unregulated|wholesale|non-?regulated|solar\s+only|wind\s+only|gas\s+only|nuclear\s+only|international|transmission\s+only|distribution\s+only)\b/i.test(l);
  const prio = isTotal && !isSegment ? 3 : isSegment ? 1 : 2;

  // 1. FERC / ASC 980 / IFRS 14 Rate Base, RAB & RAV (RT58-11!)
  const rbToken = "(?:rate\\s+base|regulatory\\s+asset\\s+(?:base|value)|\\brab\\b|\\brav\\b)";
  if (new RegExp(`\\b(?:beginning|opening)\\s+(?:regulated\\s+)?${rbToken}|${rbToken}\\s+at\\s+(?:beginning|start)\\b`, "i").test(lClean)) {
    return { key: "BEG_RATE_BASE", priority: prio };
  }
  if (new RegExp(`\\b(?:ending|closing)\\s+(?:regulated\\s+)?${rbToken}|${rbToken}\\s+at\\s+(?:end|close)\\b`, "i").test(lClean)) {
    return { key: "END_RATE_BASE", priority: prio };
  }
  if (new RegExp(`\\b(?:average|avg\\.?|weighted\\s+average)\\s+(?:regulated\\s+)?${rbToken}`, "i").test(lClean)) {
    return { key: "AVG_RATE_BASE", priority: prio };
  }
  if (/\b(?:regulated\s+|utility\s+|rate\s+base\s+)?(?:capital\s+expenditures?|capex|plant\s+additions?)\b/i.test(lClean) && !/\b(?:%|intensity|ratio|growth)\b/i.test(l)) {
    return { key: "REG_CAPEX", priority: prio };
  }
  if (/\b(?:regulated\s+|utility\s+)?(?:depreciation(?:\s+and\s+amortization|\s*&\s*amortization)?|d&a)\b/i.test(lClean) && !/\b(?:accumulated|%|rate|ratio)\b/i.test(l)) {
    return { key: "REG_DEPRECIATION", priority: prio };
  }
  // RT58-06: Require explicit flow cue (change|increase|decrease|deduction|adjustment|delta|movement) so stock ADIT balance NEVER matches!
  if (
    /\b(?:adit|accumulated\s+deferred\s+income\s+tax(?:es)?)\b/i.test(lClean) &&
    /\b(?:change|increase|decrease|reduction|reversal|deduction|adjustment|delta|movement)\b/i.test(lClean)
  ) {
    return {
      key: "ADIT_CHANGE",
      priority: prio,
      isAditDecrease: /\b(?:decrease|reduction|reversal)\b/i.test(lClean),
    };
  }
  if (/\b(?:regulated\s+|authorized\s+|allowed\s+|approved\s+|target\s+)?(?:common\s+)?equity\s+(?:ratio|layer|weight|capitalization\s*%)\b/i.test(lClean)) {
    return { key: "EQUITY_RATIO", priority: prio };
  }
  if (/\b(?:regulated\s+|authorized\s+|allowed\s+|approved\s+|target\s+)?debt\s+(?:ratio|layer|weight|capitalization\s*%)\b/i.test(lClean) && !/\bffo\b/i.test(l)) {
    return { key: "DEBT_RATIO", priority: prio };
  }
  if (/\b(?:allowed|authorized|approved|regulatory)\s+(?:return\s+on\s+equity|\broe\b)\b/i.test(lClean)) {
    return { key: "ALLOWED_ROE", priority: prio };
  }
  if (/\b(?:earned|actual|realized|achieved)\s+(?:return\s+on\s+equity|\broe\b)\b|\bregulated\s+roe\b/i.test(lClean)) {
    return { key: "EARNED_ROE", priority: prio, isExplicitRegRoe: /\bregulated\s+roe\b/i.test(lClean) };
  }
  if (/\b(?:embedded\s+|weighted\s+average\s+|regulated\s+)?cost\s+of\s+debt\b/i.test(lClean)) {
    return { key: "COST_OF_DEBT", priority: prio };
  }
  if (/\b(?:allowed|authorized|approved|regulated)\s+(?:rate\s+of\s+return|\bror\b|\bwacc\b)\b|\boverall\s+rate\s+of\s+return\b/i.test(lClean)) {
    return { key: "ALLOWED_ROR", priority: prio };
  }
  if (/\b(?:allowed|authorized|approved)\s+return\s+on\s+rate\s+base\b|\boperating\s+return\s+on\s+rate\s+base\b/i.test(lClean)) {
    return { key: "ALLOWED_RETURN", priority: prio };
  }
  if (/\b(?:o&m|operations?\s+and\s+maintenance|operating\s+and\s+maintenance)\s*(?:expense|expenses|costs?)?\b/i.test(lClean) && !/(?:%|ratio|(?:per|\/)\s*(?:mwh|kwh|mmbtu))/i.test(l)) {
    return { key: "OM_EXPENSE", priority: prio };
  }
  // RT58-05: Split FERC 408.1 Taxes Other Than Income Taxes vs FERC 409.1 Income Tax Expense!
  if (/\btaxes?\s+other\s+than\s+income(?:\s+taxes?)?\b|\bproperty\s+and\s+other\s+taxes?\b/i.test(lClean) && !/\b(?:rate|%)\b/i.test(l)) {
    return { key: "TAXES_OTHER_THAN_INCOME", priority: prio };
  }
  if (/\b(?:regulated\s+)?(?:income\s+tax(?:es)?|tax\s+(?:expense|benefit|provision)|regulatory\s+tax(?:es)?)\b/i.test(lClean) && !/\b(?:deferred|adit|rate|%|other\s+than\s+income)\b/i.test(l)) {
    return { key: "INCOME_TAX_EXPENSE", priority: prio };
  }
  if (/\b(?:regulated\s+|authorized\s+|allowed\s+|total\s+)?revenue\s+requirement\b/i.test(lClean)) {
    return { key: "REV_REQUIREMENT", priority: prio };
  }
  // RT58-09: Check DIVIDENDS_PAID & PAYOUT_RATIO BEFORE REG_COMMON_EQUITY so "Common Equity Dividends Paid" never collides!
  if (/\b(?:common\s+(?:equity\s+)?)?dividend\s+payout(?:\s+ratio)?\b|\bpayout\s+ratio\b/i.test(lClean)) {
    return { key: "PAYOUT_RATIO", priority: prio };
  }
  if (/\b(?:common\s+(?:equity\s+)?)?dividends?\s+(?:paid|declared)\b/i.test(lClean) && !/\b(?:per\s+share|yield|payout|%)\b/i.test(l)) {
    return { key: "DIVIDENDS_PAID", priority: prio };
  }
  // RT58-09: Prefer Common Equity (prio 3) over generic Total Equity (prio 2), and exclude debt-to-equity / preferred / NCI!
  if (
    /\b(?:regulated\s+|utility\s+)?(?:common\s+)?equity(?:\s+in\s+rate\s+base)?\b/i.test(lClean) &&
    !/\b(?:ratio|return|roe|weight|%|cost|debt[- ]to[- ]equity|dividends?|payout|preferred|noncontrolling|minority|issuance|method)\b/i.test(l)
  ) {
    const eqPrio = /\bcommon\s+equity\b|\bequity\s+in\s+rate\s+base\b/i.test(l) ? 3 : isSegment ? 1 : 2;
    return { key: "REG_COMMON_EQUITY", priority: eqPrio };
  }
  if (/\b(?:regulated\s+|utility\s+)?net\s+income(?:\s+available\s+to\s+common)?\b/i.test(lClean) && !/\b(?:%|margin|growth)\b/i.test(l)) {
    return { key: "REG_NET_INCOME", priority: prio };
  }

  // 2. Power Generation, Dispatch & Thermal Fleet (RT58-08 & RT58-13!)
  if (
    /\b(?:nameplate|installed|generating|generation|net\s+summer|fleet)\s+capacity\b/i.test(lClean) &&
    !/\b(?:factor|ktpa|mtpa|tpa|kbpd|bpd|bbl|barrels?|tons?|tonnes?)\b/i.test(l)
  ) {
    const hasPowerUnit = /\b(?:mw|gw|kw|megawatts?|gigawatts?|kilowatts?)\b/i.test(l);
    return { key: "NAMEPLATE_MW", priority: prio, hasPowerUnit };
  }
  if (/\b(?:net\s+|total\s+|fleet\s+|electricity\s+|power\s+)?(?:generation|power\s+output|energy\s+generated|mwh\s+generated|gwh\s+generated|twh\s+generated)\b/i.test(lClean) && !/(?:revenue|cost|price|capacity|factor|(?:per|\/)\s*(?:mwh|kwh))/i.test(l)) {
    return { key: "NET_GEN_MWH", priority: prio, hasPowerUnit: true };
  }
  if (/\b(?:fleet\s+|plant\s+|average\s+|net\s+)?capacity\s+factor\b/i.test(lClean)) {
    return { key: "CAPACITY_FACTOR", priority: prio };
  }
  if (/\b(?:average\s+)?(?:realized\s+(?:power\s+)?price|ppa\s+price|power\s+price\s+per\s+mwh|revenue\s+per\s+mwh)\b/i.test(lClean)) {
    return { key: "REALIZED_PRICE_MWH", priority: prio };
  }
  if (/\b(?:power\s+|electricity\s+)?(?:generation\s+revenues?|ppa\s+revenues?|power\s+sales\s+revenues?)\b/i.test(lClean) && !/(?:per|\/)\s*(?:mwh|kwh)/i.test(l)) {
    return { key: "GEN_REVENUE", priority: prio };
  }
  if (/\b(?:average\s+|net\s+|plant\s+|thermal\s+)?heat\s+rate\b/i.test(lClean)) {
    return { key: "HEAT_RATE", priority: prio };
  }
  if (/\b(?:fuel\s+(?:consumed|burned|consumption|volume|input)|natural\s+gas\s+consumed)\b/i.test(lClean) && !/(?:expense|cost|price|\$|(?:per|\/)\s*mmbtu)/i.test(l)) {
    return { key: "FUEL_MMBTU", priority: prio };
  }
  // RT58-08: Match "Fuel Cost ($/MWh)", "Fuel Cost / MWh", "Fuel Cost per MWh" BEFORE FUEL_EXPENSE!
  if (
    /\b(?:variable\s+)?fuel\s+(?:cost|expense)s?\s*(?:per\s+mwh|\/\s*mwh|\(\s*[^)]*\/\s*mwh\s*\))/i.test(l)
  ) {
    return { key: "FUEL_COST_MWH", priority: prio };
  }
  if (/\b(?:total\s+|generation\s+|plant\s+)?fuel\s+(?:expense|expenses|costs?)\b/i.test(lClean) && !/(?:per|\/)\s*(?:mwh|kwh|mmbtu)/i.test(l)) {
    return { key: "FUEL_EXPENSE", priority: prio };
  }

  // 3. Moody's / S&P Regulated Utility Credit (RT58-10: Check INTEREST_COVERAGE BEFORE FFO & exclude Net Debt!)
  if (/\b(?:ffo\s*\/\s*(?:total\s+)?debt|ffo\s+to\s+(?:total\s+)?debt|funds\s+from\s+operations\s+to\s+debt)\b/i.test(lClean)) {
    return { key: "FFO_TO_DEBT", priority: prio };
  }
  if (/\b(?:ebitda\s*\/\s*interest|interest\s+coverage(?:\s+ratio)?)\b/i.test(lClean) && !/\bffo\b/i.test(l)) {
    return { key: "INTEREST_COVERAGE", priority: prio };
  }
  if (/\b(?:funds\s+from\s+operations|\bffo\b)\b/i.test(lClean) && !/\b(?:per\s+share|debt|ratio|%|nareit|core|affo|reit|interest|coverage|payout)\b/i.test(l)) {
    return { key: "FFO", priority: prio };
  }
  if (
    /\b(?:total\s+|consolidated\s+|adjusted\s+)?debt\b/i.test(lClean) &&
    !/\b(?:ratio|cost|ffo|service|issuance|amort|extinguish|equity|net\s+debt|short-?term|long-?term|ebitda)\b/i.test(l)
  ) {
    return { key: "TOTAL_DEBT", priority: prio };
  }
  if (/\b(?:adjusted\s+|regulated\s+|utility\s+)?ebitda\b/i.test(lClean) && !/\b(?:margin|%|interest|coverage|debt|ratio|4-?wall|store)\b/i.test(l)) {
    return { key: "EBITDA", priority: prio };
  }
  if (/\b(?:total\s+|utility\s+)?interest\s+expense\b/i.test(lClean) && !/\b(?:coverage|capitalized|net\s+interest\s+income)\b/i.test(l)) {
    return { key: "INTEREST_EXPENSE", priority: prio };
  }

  return null;
}

const UTIL_ANCHOR_KEYS = new Set<UtilKey>([
  "BEG_RATE_BASE",
  "END_RATE_BASE",
  "AVG_RATE_BASE",
  "ADIT_CHANGE",
  "ALLOWED_ROE",
  "ALLOWED_ROR",
  "ALLOWED_RETURN",
  "REV_REQUIREMENT",
  "NAMEPLATE_MW",
  "NET_GEN_MWH",
  "CAPACITY_FACTOR",
  "GEN_REVENUE",
  "REALIZED_PRICE_MWH",
  "FUEL_MMBTU",
  "HEAT_RATE",
  "FUEL_COST_MWH",
  "FFO_TO_DEBT",
]);

function dedupRefs(refs: UtilityCellRef[]): UtilityCellRef[] {
  const seen = new Set<string>();
  const out: UtilityCellRef[] = [];
  for (const r of refs) {
    const k = `${r.sheet}!${r.address}`;
    if (!seen.has(k)) {
      seen.add(k);
      out.push(r);
    }
  }
  return out;
}

export function runUtilityRateBaseAudit(
  input: { pdfModel?: PdfExtractionResult; xlsxModel?: XlsxWorkbookModel },
  options?: UtilityAuditOptions,
): UtilityAuditReport {
  const evaluatedAtIso = new Date().toISOString();
  const wb = input.xlsxModel;
  const sourceName = wb?.fileName ?? input.pdfModel?.fileName ?? "Workbook";
  const warnings: string[] = [];
  const checks: UtilityAuditCheck[] = [];
  const schedule: UtilityPeriodSchedule[] = [];

  const emptyMetrics: UtilityAuditMetrics = {
    standardLabel: "FERC / ASC 980 Regulated Utilities & Power",
    periodCount: 0,
  };

  if (!wb || wb.sheets.length === 0) {
    return {
      sourceName,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      currency: options?.currency?.toUpperCase() ?? "USD",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: emptyMetrics,
      schedule,
      checks,
      warnings,
    };
  }

  let checkIdx = 1;
  const nextId = () => `UTIL-${checkIdx++}`;
  const detectedCurrencies = new Set<string>();
  let hasRateBaseSignals = false;
  let hasGenSignals = false;
  let hasIfrsSignals = false;

  for (const sheet of wb.sheets) {
    const byRow = new Map<number, XlsxCellModel[]>();
    let maxRow = 0;
    for (const cell of sheet.cells.values()) {
      const r = cell.row;
      if (r > maxRow) maxRow = r;
      let arr = byRow.get(r);
      if (!arr) {
        arr = [];
        byRow.set(r, arr);
      }
      arr.push(cell);
    }

    let headerRowIdx = -1;
    let labelColIdx = 1;
    let periodCols: Array<{ colIdx: number; period: string }> = [];
    for (let r = 1; r <= Math.min(9, maxRow); r++) {
      const rowCells = byRow.get(r);
      if (!rowCells) continue;
      const found: Array<{ colIdx: number; period: string }> = [];
      for (const c of rowCells) {
        if (c.col <= 1) continue;
        const eff = cellEffectiveValue(c);
        const s =
          typeof eff === "string"
            ? eff.trim()
            : typeof eff === "number" && eff >= 1990 && eff <= 2099 && Number.isInteger(eff)
              ? `FY ${eff}`
              : "";
        if (s && isPeriodHeaderCell(s)) found.push({ colIdx: c.col, period: s });
      }
      if (found.length >= 1) {
        found.sort((a, b) => a.colIdx - b.colIdx);
        headerRowIdx = r;
        periodCols = found;
        const firstPeriodCol = found[0]!.colIdx;
        const candidateLbl = rowCells.find((c) => c.col < firstPeriodCol && typeof cellEffectiveValue(c) === "string");
        labelColIdx = candidateLbl ? candidateLbl.col : 1;
        break;
      }
    }
    if (headerRowIdx < 1 || periodCols.length === 0) continue;

    // Only include sheet name + rows at or above the period header row in bannerText (never data rows!)
    const bannerParts: string[] = [sheet.name];
    for (let r = 1; r <= Math.min(headerRowIdx, maxRow); r++) {
      const rowCells = byRow.get(r);
      if (!rowCells) continue;
      for (const c of rowCells) {
        const eff = cellEffectiveValue(c);
        if (typeof eff === "string" && eff.trim()) bannerParts.push(eff.trim());
      }
    }
    const bannerText = bannerParts.join(" | ");
    if (/\b(?:IFRS\s*14|Ofgem|RAV\b|RAB\b|RIIO|IFRS)\b/i.test(bannerText)) hasIfrsSignals = true;

    // RT58-12 & RT58-13: Disambiguate hospitality ADR vs American Depositary Receipt (Enel SpA (ADR)) + power-specific banner anchors only!
    const isNonUtilBanner =
      /\b(?:reit|nareit|epra|same-?store\s+noi|saas|arr|mrr|basel\s+iii|cet1|airline|aviation|rasm|casm|telecom|arpu|revpar|average\s+daily\s+rate|usali|gmv|same-?store\s+sales|proved\s+reserves|smog|asc\s+944|ifrs\s+17)\b/i.test(
        bannerText,
      );
    const hasUtilBannerAnchor =
      /\b(?:ferc|asc\s*980|ifrs\s*14|ofgem|riio|\brab\b|\brav\b|rate\s+base|regulated\s+utilit|electric\s+utilit|power\s+generation|power\s+plant|renewable|grid|transmission|distribution|heat\s+rate|\bmwh\b|\bgwh\b|\btwh\b|\bmw\b|\bgw\b|megawatt|gigawatt)\b/i.test(
        bannerText,
      );

    const sheetCcy = options?.currency?.toUpperCase() ?? inferCurrencyFromText(bannerText) ?? "USD";
    const sheetMoneyScale = inferMoneyScaleFromText(bannerText) ?? 1;
    const sheetMwScale = inferCapacityToMwScale(bannerText) ?? 1;
    const sheetMwhScale = inferEnergyToMwhScale(bannerText) ?? 1;
    const sheetFuelScale = inferFuelToMmbtuScale(bannerText) ?? 1;

    interface MappedRow {
      rowIdx: number;
      label: string;
      key: UtilKey;
      priority: number;
      isAditDecrease?: boolean;
      isExplicitRegRoe?: boolean;
      hasPowerUnit?: boolean;
      sectionMoneyScale?: number;
      sectionMwScale?: number;
      sectionMwhScale?: number;
      sectionFuelScale?: number;
    }

    const mappedRows: MappedRow[] = [];
    const distinctKeys = new Set<UtilKey>();
    const anchorKeysFound = new Set<UtilKey>();
    let hasExplicitRegRoe = false;
    let hasPowerUnitSignal = false;
    let activeSectionMoneyScale: number | undefined;
    let activeSectionMwScale: number | undefined;
    let activeSectionMwhScale: number | undefined;
    let activeSectionFuelScale: number | undefined;

    for (let r = headerRowIdx + 1; r <= maxRow; r++) {
      const rowCells = byRow.get(r);
      if (!rowCells || rowCells.length === 0) continue;
      const labelCell = rowCells.find((c) => c.col === labelColIdx) ?? rowCells.find((c) => c.col < periodCols[0]!.colIdx) ?? rowCells[0];
      const lblVal = cellEffectiveValue(labelCell);
      const label = typeof lblVal === "string" ? lblVal.trim() : "";
      if (!label) continue;

      const hasNumericData = periodCols.some((pc) => {
        const c = rowCells.find((rc) => rc.col === pc.colIdx);
        if (!c) return false;
        if (cellErrorCode(c) !== null || c.formula !== undefined) return true;
        const ev = cellEffectiveValue(c);
        return ev !== undefined && ev !== null && ev !== "";
      });

      if (!hasNumericData) {
        const secMw = inferCapacityToMwScale(label);
        const secMwh = inferEnergyToMwhScale(label);
        const secFuel = inferFuelToMmbtuScale(label);
        const secMoney = inferMoneyScaleFromText(label);
        const hasPhysScale = secMw !== undefined || secMwh !== undefined || secFuel !== undefined;
        const mentionsMoney =
          /[$€£¥₹₩]|\b(?:usd|eur|gbp|jpy|krw|cad|aud|brl|chf|rate\s+base|revenue|capex|o&m|ebitda|ffo|debt|credit|financials?|dollars?|euros?|pounds?)\b/i.test(
            label,
          );
        if (secMw !== undefined) activeSectionMwScale = secMw;
        if (secMwh !== undefined) activeSectionMwhScale = secMwh;
        if (secFuel !== undefined) activeSectionFuelScale = secFuel;
        if (secMoney !== undefined && (mentionsMoney || !hasPhysScale)) {
          activeSectionMoneyScale = secMoney;
        }
        continue;
      }

      const cls = classifyUtilityRow(label);
      if (!cls) continue;
      distinctKeys.add(cls.key);
      if (UTIL_ANCHOR_KEYS.has(cls.key)) anchorKeysFound.add(cls.key);
      if (cls.isExplicitRegRoe) hasExplicitRegRoe = true;
      if (cls.hasPowerUnit) hasPowerUnitSignal = true;
      mappedRows.push({
        rowIdx: r,
        label,
        key: cls.key,
        priority: cls.priority,
        isAditDecrease: cls.isAditDecrease,
        isExplicitRegRoe: cls.isExplicitRegRoe,
        hasPowerUnit: cls.hasPowerUnit,
        sectionMoneyScale: activeSectionMoneyScale,
        sectionMwScale: activeSectionMwScale,
        sectionMwhScale: activeSectionMwhScale,
        sectionFuelScale: activeSectionFuelScale,
      });
    }

    if (anchorKeysFound.size === 0 && !hasExplicitRegRoe) continue;
    if (distinctKeys.size < 2) continue;
    if (isNonUtilBanner && !hasUtilBannerAnchor) continue;
    // Reject REIT sheets that only have FFO / Total Debt without any utility rate-base or power-gen anchor!
    if (anchorKeysFound.size === 1 && anchorKeysFound.has("FFO_TO_DEBT") && !hasUtilBannerAnchor) continue;
    // RT58-13: Reject non-power industrial/chemical sheets with only CAPACITY_FACTOR / NAMEPLATE_MW (no MW/GW/MWh power unit and no utility banner)!
    const onlyGenericCap =
      anchorKeysFound.size > 0 &&
      Array.from(anchorKeysFound).every((k) => k === "NAMEPLATE_MW" || k === "CAPACITY_FACTOR");
    if (onlyGenericCap && !hasPowerUnitSignal && !hasUtilBannerAnchor) continue;

    detectedCurrencies.add(sheetCcy);

    interface FieldVal {
      value: number;
      rawValue: number;
      label: string;
      localScale: number;
      isAditDecrease?: boolean;
      ref: UtilityCellRef;
    }

    interface PeriodSnap {
      period: string;
      colIdx: number;
      m: Map<UtilKey, FieldVal>;
      errKeys: Set<UtilKey>;
      parsed: ParsedUtilPeriod;
    }

    const periodSnapshots: PeriodSnap[] = [];

    for (const pc of periodCols) {
      const m = new Map<UtilKey, FieldVal>();
      const mPrio = new Map<UtilKey, number>();
      const errKeys = new Set<UtilKey>();

      for (const mr of mappedRows) {
        const rowCells = byRow.get(mr.rowIdx);
        const cell = rowCells?.find((c) => c.col === pc.colIdx);
        if (!cell) continue;
        const addr = cell.address || `${colIndexToLetter(pc.colIdx - 1)}${mr.rowIdx}`;
        const err = cellErrorCode(cell);
        if (err) {
          errKeys.add(mr.key);
          checks.push({
            id: nextId(),
            kind: "UTIL_EVAL_ERROR",
            sheet: sheet.name,
            period: pc.period,
            accountKey: `${mr.key}_ERR`,
            title: `Formula Error on ${mr.label} (${pc.period})`,
            status: "FAIL",
            formattedExpected: "Finite numeric value",
            formattedActual: err,
            detail: `Cell ${sheet.name}!${addr} (${mr.label}) evaluated to ${err} — halts dependent utility proofs.`,
            refs: [{ sheet: sheet.name, address: addr, label: mr.label }],
          });
          continue;
        }

        const isPct = PCT_KEYS.has(mr.key);
        const labelHasPctCue = /\(\s*%\s*\)|\bin\s*%\b/i.test(mr.label);
        const rawNum = cellNumericValue(cell, isPct, {
          isBoundedPct: BOUNDED_PCT_KEYS.has(mr.key),
          labelHasPctCue,
        });
        if (rawNum === null) continue;
        // RT58-16: Detect cross-currency string cell mismatch against sheet currency!
        const effStr = cellEffectiveValue(cell);
        if (typeof effStr === "string") {
          const cellCcy = inferCurrencyFromText(effStr);
          if (cellCcy && cellCcy !== sheetCcy) {
            warnings.push(
              `Sheet "${sheet.name}" (${pc.period}) cell ${addr} (${mr.label}) uses explicit currency ${cellCcy} vs sheet currency ${sheetCcy}.`,
            );
          }
        }

        let localScale = 1;
        let val = rawNum;
        if (isPct || PER_MWH_KEYS.has(mr.key) || HEAT_RATE_KEYS.has(mr.key) || MULT_KEYS.has(mr.key)) {
          val = rawNum;
        } else if (MW_KEYS.has(mr.key)) {
          localScale = inferCapacityToMwScale(mr.label, true) ?? mr.sectionMwScale ?? sheetMwScale;
          val = rawNum * localScale;
        } else if (MWH_KEYS.has(mr.key)) {
          localScale = inferEnergyToMwhScale(mr.label, true) ?? mr.sectionMwhScale ?? sheetMwhScale;
          val = rawNum * localScale;
        } else if (FUEL_VOL_KEYS.has(mr.key)) {
          localScale = inferFuelToMmbtuScale(mr.label, true) ?? mr.sectionFuelScale ?? sheetFuelScale;
          val = rawNum * localScale;
        } else {
          const rowMoneyScale = inferMoneyScaleFromText(mr.label);
          localScale = rowMoneyScale ?? mr.sectionMoneyScale ?? sheetMoneyScale;
          val = rawNum * localScale;
        }

        if (m.has(mr.key)) {
          const prevPrio = mPrio.get(mr.key) ?? 0;
          if (mr.priority > prevPrio) {
            const prevLbl = m.get(mr.key)!.label;
            warnings.push(`Sheet "${sheet.name}" (${pc.period}) preferred higher-priority ${mr.key} ("${mr.label}") over earlier "${prevLbl}".`);
            m.set(mr.key, {
              value: val,
              rawValue: rawNum,
              label: mr.label,
              localScale,
              isAditDecrease: mr.isAditDecrease,
              ref: { sheet: sheet.name, address: addr, label: mr.label },
            });
            mPrio.set(mr.key, mr.priority);
            continue;
          }
          warnings.push(`Sheet "${sheet.name}" (${pc.period}) has duplicate row matching ${mr.key} ("${mr.label}") — keeping first occurrence.`);
          continue;
        }
        m.set(mr.key, {
          value: val,
          rawValue: rawNum,
          label: mr.label,
          localScale,
          isAditDecrease: mr.isAditDecrease,
          ref: { sheet: sheet.name, address: addr, label: mr.label },
        });
        mPrio.set(mr.key, mr.priority);
      }

      periodSnapshots.push({ period: pc.period, colIdx: pc.colIdx, m, errKeys, parsed: parseUtilPeriodOrder(pc.period) });
    }

    const orderedSnaps = [...periodSnapshots].sort((a, b) => {
      if (a.parsed.endSortKey && b.parsed.endSortKey && a.parsed.endSortKey !== b.parsed.endSortKey) {
        return a.parsed.endSortKey - b.parsed.endSortKey;
      }
      return a.colIdx - b.colIdx;
    });

    // RT58-18: Track previous snapshot PER granularity so mixed FY + Q columns never drop FY->FY carryforward!
    const prevSnapByGran = new Map<string, PeriodSnap>();

    for (const snap of orderedSnaps) {
      const { period, m, errKeys, parsed } = snap;
      const hasErr = (...keys: UtilKey[]) => keys.some((k) => errKeys.has(k));

      const begRb = m.get("BEG_RATE_BASE");
      const regCapex = m.get("REG_CAPEX");
      const regDep = m.get("REG_DEPRECIATION");
      const aditChg = m.get("ADIT_CHANGE");
      const endRb = m.get("END_RATE_BASE");
      const avgRb = m.get("AVG_RATE_BASE");
      const eqRatio = m.get("EQUITY_RATIO");
      const debtRatio = m.get("DEBT_RATIO");
      const allowedRoe = m.get("ALLOWED_ROE");
      const costOfDebt = m.get("COST_OF_DEBT");
      const allowedRor = m.get("ALLOWED_ROR");
      const allowedRet = m.get("ALLOWED_RETURN");
      const omExp = m.get("OM_EXPENSE");
      const taxOtherExp = m.get("TAXES_OTHER_THAN_INCOME");
      const incTaxExp = m.get("INCOME_TAX_EXPENSE");
      const revReq = m.get("REV_REQUIREMENT");
      const regNi = m.get("REG_NET_INCOME");
      const regEq = m.get("REG_COMMON_EQUITY");
      const earnedRoe = m.get("EARNED_ROE");
      const nameplateMw = m.get("NAMEPLATE_MW");
      const netGenMwh = m.get("NET_GEN_MWH");
      const capFactor = m.get("CAPACITY_FACTOR");
      const genRev = m.get("GEN_REVENUE");
      const realPrice = m.get("REALIZED_PRICE_MWH");
      const fuelMmbtu = m.get("FUEL_MMBTU");
      const heatRate = m.get("HEAT_RATE");
      const fuelExp = m.get("FUEL_EXPENSE");
      const fuelCostMwh = m.get("FUEL_COST_MWH");
      const ffo = m.get("FFO");
      const totalDebt = m.get("TOTAL_DEBT");
      const ffoDebt = m.get("FFO_TO_DEBT");
      const ebitda = m.get("EBITDA");
      const intExp = m.get("INTEREST_EXPENSE");
      const intCov = m.get("INTEREST_COVERAGE");
      const divPaid = m.get("DIVIDENDS_PAID");
      const payout = m.get("PAYOUT_RATIO");

      if (begRb || endRb || avgRb || allowedRoe || allowedRor || revReq) hasRateBaseSignals = true;
      if (nameplateMw || netGenMwh || capFactor || heatRate || realPrice) hasGenSignals = true;

      const monthsInPeriod = parsed.months;
      const hoursInPeriod = parsed.hours;
      const annFactor = 12 / monthsInPeriod;

      const maxMoneyScale = Math.max(
        sheetMoneyScale,
        begRb?.localScale ?? 1,
        endRb?.localScale ?? 1,
        revReq?.localScale ?? 1,
        genRev?.localScale ?? 1,
        totalDebt?.localScale ?? 1,
        ffo?.localScale ?? 1,
      );
      const moneyTol =
        options?.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0
          ? options.materiality
          : Math.max(1.0, maxMoneyScale * 0.005);
      const pctTol = 0.0015; // 15 bps
      const perMwhFloor = isZeroDecCurrency(sheetCcy) ? 1.0 : 0.025;

      // ── Domain Guards ──
      const domainBad = new Set<UtilKey>();
      const failDomain = (key: UtilKey, fv: FieldVal, domainKey: string, kind: UtilityCheckKind, expText: string, actText: string, detail: string) => {
        domainBad.add(key);
        checks.push({
          id: nextId(),
          kind,
          sheet: sheet.name,
          period,
          accountKey: domainKey,
          title: `Domain Violation: ${fv.label} (${period})`,
          status: "FAIL",
          actualValue: fv.value,
          formattedExpected: expText,
          formattedActual: actText,
          detail,
          refs: [fv.ref],
        });
      };

      if (begRb && begRb.value <= 0) failDomain("BEG_RATE_BASE", begRb, "BEG_RATE_BASE_DOMAIN", "UTIL_RATEBASE_PROOF", `> ${fmtMoney(0, sheetCcy)}`, fmtMoney(begRb.value, sheetCcy), `Beginning Rate Base must be positive.`);
      if (endRb && endRb.value <= 0) failDomain("END_RATE_BASE", endRb, "END_RATE_BASE_DOMAIN", "UTIL_RATEBASE_PROOF", `> ${fmtMoney(0, sheetCcy)}`, fmtMoney(endRb.value, sheetCcy), `Ending Rate Base must be positive.`);
      if (eqRatio && (eqRatio.value <= 0 || eqRatio.value > 1.0001)) failDomain("EQUITY_RATIO", eqRatio, "EQUITY_RATIO_DOMAIN", "UTIL_RATEBASE_PROOF", "0.00% .. 100.00%", fmtPct(eqRatio.value), `Regulated Equity Ratio must be in (0%, 100%].`);
      if (debtRatio && (debtRatio.value < 0 || debtRatio.value > 1.0001)) failDomain("DEBT_RATIO", debtRatio, "DEBT_RATIO_DOMAIN", "UTIL_RATEBASE_PROOF", "0.00% .. 100.00%", fmtPct(debtRatio.value), `Regulated Debt Ratio must be in [0%, 100%].`);
      if (allowedRoe && (allowedRoe.value <= 0 || allowedRoe.value > 0.5)) failDomain("ALLOWED_ROE", allowedRoe, "ALLOWED_ROE_DOMAIN", "UTIL_RATEBASE_PROOF", "0.00% .. 50.00%", fmtPct(allowedRoe.value), `Allowed ROE (${fmtPct(allowedRoe.value)}) is out of valid regulatory bounds.`);
      if (costOfDebt && (costOfDebt.value < 0 || costOfDebt.value > 0.5)) failDomain("COST_OF_DEBT", costOfDebt, "COST_OF_DEBT_DOMAIN", "UTIL_RATEBASE_PROOF", "0.00% .. 50.00%", fmtPct(costOfDebt.value), `Cost of Debt (${fmtPct(costOfDebt.value)}) is out of valid bounds.`);
      if (allowedRor && (allowedRor.value <= 0 || allowedRor.value > 0.5)) failDomain("ALLOWED_ROR", allowedRor, "ALLOWED_ROR_DOMAIN", "UTIL_RATEBASE_PROOF", "0.00% .. 50.00%", fmtPct(allowedRor.value), `Allowed Rate of Return (${fmtPct(allowedRor.value)}) is out of valid regulatory bounds.`);
      if (nameplateMw && nameplateMw.value <= 0) failDomain("NAMEPLATE_MW", nameplateMw, "NAMEPLATE_MW_DOMAIN", "UTIL_GEN_PROOF", "> 0 MW", fmtNum(nameplateMw.value, "MW"), `Nameplate Capacity must be positive.`);
      if (netGenMwh && netGenMwh.value < 0) failDomain("NET_GEN_MWH", netGenMwh, "NET_GEN_MWH_DOMAIN", "UTIL_GEN_PROOF", "≥ 0 MWh", fmtNum(netGenMwh.value, "MWh"), `Net Generation cannot be negative.`);
      if (capFactor && (capFactor.value < 0 || capFactor.value > 1.0001)) failDomain("CAPACITY_FACTOR", capFactor, "CAPACITY_FACTOR_DOMAIN", "UTIL_GEN_PROOF", "0.00% .. 100.00%", fmtPct(capFactor.value), `Capacity Factor (${fmtPct(capFactor.value)}) cannot exceed 100% or be negative.`);
      if (fuelMmbtu && fuelMmbtu.value < 0) failDomain("FUEL_MMBTU", fuelMmbtu, "FUEL_MMBTU_DOMAIN", "UTIL_GEN_PROOF", "≥ 0 MMBTU", fmtNum(fuelMmbtu.value, "MMBTU"), `Fuel Consumed cannot be negative.`);
      if (heatRate && heatRate.value <= 0) failDomain("HEAT_RATE", heatRate, "HEAT_RATE_DOMAIN", "UTIL_GEN_PROOF", "> 0 BTU/kWh", fmtNum(heatRate.value, "BTU/kWh"), `Thermal Heat Rate must be strictly positive.`);
      if (totalDebt && totalDebt.value <= 0) failDomain("TOTAL_DEBT", totalDebt, "TOTAL_DEBT_DOMAIN", "UTIL_CREDIT_PROOF", `> ${fmtMoney(0, sheetCcy)}`, fmtMoney(totalDebt.value, sheetCcy), `Total Debt must be positive for FFO/Debt ratio.`);

      // ── Pillar 1: FERC / ASC 980 Rate Base & Revenue Requirement Proofs ──
      // 1A: Rate Base Rollforward = Beg + |CapEx| - |Depreciation| - (ADIT Increase; + if ADIT Decrease!) (RT58-02 & RT58-06!)
      if (
        !hasErr("BEG_RATE_BASE", "REG_CAPEX", "REG_DEPRECIATION", "ADIT_CHANGE", "END_RATE_BASE") &&
        begRb &&
        regCapex &&
        regDep &&
        endRb &&
        !domainBad.has("BEG_RATE_BASE") &&
        !domainBad.has("END_RATE_BASE")
      ) {
        const aditAdj = aditChg ? (aditChg.isAditDecrease && aditChg.value > 0 ? -aditChg.value : aditChg.value) : 0;
        const expEnd = begRb.value + Math.abs(regCapex.value) - Math.abs(regDep.value) - aditAdj;
        const pass = Math.abs(endRb.value - expEnd) <= moneyTol;
        const rollRefs = [begRb.ref, regCapex.ref, regDep.ref, endRb.ref, ...(aditChg ? [aditChg.ref] : [])];
        checks.push({
          id: nextId(),
          kind: "UTIL_RATEBASE_PROOF",
          sheet: sheet.name,
          period,
          accountKey: "UTIL_RATEBASE_ROLLFORWARD_PROOF",
          title: `FERC / ASC 980 Rate Base Rollforward (${period})`,
          status: pass ? "PASS" : "FAIL",
          expectedValue: expEnd,
          actualValue: endRb.value,
          formattedExpected: fmtMoney(expEnd, sheetCcy),
          formattedActual: fmtMoney(endRb.value, sheetCcy),
          detail: pass
            ? `Beg Rate Base (${fmtMoney(begRb.value, sheetCcy)}) + CapEx (${fmtMoney(Math.abs(regCapex.value), sheetCcy)}) − Dep (${fmtMoney(Math.abs(regDep.value), sheetCcy)})${aditChg ? (aditAdj < 0 ? ` + ADIT Decrease (${fmtMoney(Math.abs(aditAdj), sheetCcy)})` : ` − ADIT (${fmtMoney(aditAdj, sheetCcy)})`) : ""} = ${fmtMoney(expEnd, sheetCcy)} ties to Ending Rate Base.`
            : `Rate Base Rollforward Break: expected ${fmtMoney(expEnd, sheetCcy)} vs reported Ending Rate Base ${fmtMoney(endRb.value, sheetCcy)}.`,
          refs: dedupRefs(rollRefs),
        });
      }

      // 1B: Contiguous Multi-Period Rate Base Carryforward (per-granularity tracking, RT58-18!)
      const prevGranSnap = prevSnapByGran.get(parsed.granularity);
      if (
        prevGranSnap &&
        CARRYFORWARD_GRANS.has(parsed.granularity) &&
        parsed.seq - prevGranSnap.parsed.seq === 1
      ) {
        const prevEnd = prevGranSnap.m.get("END_RATE_BASE");
        if (prevEnd && begRb && !prevGranSnap.errKeys.has("END_RATE_BASE") && !hasErr("BEG_RATE_BASE") && !domainBad.has("BEG_RATE_BASE")) {
          const pass = Math.abs(begRb.value - prevEnd.value) <= moneyTol;
          checks.push({
            id: nextId(),
            kind: "UTIL_RATEBASE_PROOF",
            sheet: sheet.name,
            period,
            priorPeriod: prevGranSnap.period,
            accountKey: "UTIL_RATEBASE_CARRYFORWARD_PROOF",
            title: `Rate Base Carryforward (${prevGranSnap.period} → ${period})`,
            status: pass ? "PASS" : "FAIL",
            expectedValue: prevEnd.value,
            actualValue: begRb.value,
            formattedExpected: fmtMoney(prevEnd.value, sheetCcy),
            formattedActual: fmtMoney(begRb.value, sheetCcy),
            detail: pass
              ? `${period} Beginning Rate Base (${fmtMoney(begRb.value, sheetCcy)}) ties to ${prevGranSnap.period} Ending Rate Base.`
              : `Rate Base Carryforward Break: ${period} Beginning (${fmtMoney(begRb.value, sheetCcy)}) ≠ ${prevGranSnap.period} Ending (${fmtMoney(prevEnd.value, sheetCcy)}).`,
            refs: dedupRefs([prevEnd.ref, begRb.ref]),
          });
        }
      }

      // 1C: Average Rate Base = (Beg + End) / 2
      const compAvgRb =
        !hasErr("BEG_RATE_BASE", "END_RATE_BASE") && begRb && endRb && !domainBad.has("BEG_RATE_BASE") && !domainBad.has("END_RATE_BASE")
          ? (begRb.value + endRb.value) / 2
          : undefined;
      if (compAvgRb !== undefined && avgRb && !hasErr("AVG_RATE_BASE")) {
        const pass = Math.abs(avgRb.value - compAvgRb) <= moneyTol;
        checks.push({
          id: nextId(),
          kind: "UTIL_RATEBASE_PROOF",
          sheet: sheet.name,
          period,
          accountKey: "UTIL_AVG_RATEBASE_PROOF",
          title: `Average Rate Base Proof (${period})`,
          status: pass ? "PASS" : "FAIL",
          expectedValue: compAvgRb,
          actualValue: avgRb.value,
          formattedExpected: fmtMoney(compAvgRb, sheetCcy),
          formattedActual: fmtMoney(avgRb.value, sheetCcy),
          detail: pass
            ? `(Beg ${fmtMoney(begRb!.value, sheetCcy)} + End ${fmtMoney(endRb!.value, sheetCcy)}) / 2 = ${fmtMoney(compAvgRb, sheetCcy)} ties to Average Rate Base.`
            : `Average Rate Base Break: expected ${fmtMoney(compAvgRb, sheetCcy)} vs reported ${fmtMoney(avgRb.value, sheetCcy)}.`,
          refs: dedupRefs([begRb!.ref, endRb!.ref, avgRb.ref]),
        });
      }

      // 1D: Regulatory Capital Structure & Allowed ROR (WACC) = Equity% × Allowed ROE + Debt% × Cost of Debt
      if (eqRatio && debtRatio && !hasErr("EQUITY_RATIO", "DEBT_RATIO") && !domainBad.has("EQUITY_RATIO") && !domainBad.has("DEBT_RATIO")) {
        const sumCap = eqRatio.value + debtRatio.value;
        if (Math.abs(sumCap - 1.0) > pctTol) {
          checks.push({
            id: nextId(),
            kind: "UTIL_RATEBASE_PROOF",
            sheet: sheet.name,
            period,
            accountKey: "UTIL_CAP_STRUCT_SUM_PROOF",
            title: `Regulatory Capital Structure Sum Break (${period})`,
            status: "FAIL",
            expectedValue: 1.0,
            actualValue: sumCap,
            formattedExpected: "100.00%",
            formattedActual: fmtPct(sumCap),
            detail: `Equity Ratio (${fmtPct(eqRatio.value)}) + Debt Ratio (${fmtPct(debtRatio.value)}) = ${fmtPct(sumCap)} ≠ 100.00%.`,
            refs: dedupRefs([eqRatio.ref, debtRatio.ref]),
          });
        }
      }
      const effDebtRatio =
        hasErr("DEBT_RATIO") || domainBad.has("DEBT_RATIO")
          ? undefined
          : debtRatio
            ? debtRatio.value
            : eqRatio && !hasErr("EQUITY_RATIO") && !domainBad.has("EQUITY_RATIO")
              ? 1 - eqRatio.value
              : undefined;
      const compAllowedRor =
        !hasErr("EQUITY_RATIO", "ALLOWED_ROE", "COST_OF_DEBT") &&
        eqRatio &&
        allowedRoe &&
        costOfDebt &&
        effDebtRatio !== undefined &&
        !domainBad.has("EQUITY_RATIO") &&
        !domainBad.has("ALLOWED_ROE") &&
        !domainBad.has("COST_OF_DEBT")
          ? eqRatio.value * allowedRoe.value + effDebtRatio * costOfDebt.value
          : undefined;
      if (compAllowedRor !== undefined && allowedRor && !hasErr("ALLOWED_ROR") && !domainBad.has("ALLOWED_ROR")) {
        const pass = Math.abs(allowedRor.value - compAllowedRor) <= pctTol;
        checks.push({
          id: nextId(),
          kind: "UTIL_RATEBASE_PROOF",
          sheet: sheet.name,
          period,
          accountKey: "UTIL_WACC_PROOF",
          title: `Regulated Allowed ROR (WACC) Proof (${period})`,
          status: pass ? "PASS" : "FAIL",
          expectedValue: compAllowedRor,
          actualValue: allowedRor.value,
          formattedExpected: fmtPct(compAllowedRor),
          formattedActual: fmtPct(allowedRor.value),
          detail: pass
            ? `(${fmtPct(eqRatio!.value)} × ${fmtPct(allowedRoe!.value)}) + (${fmtPct(effDebtRatio!)} × ${fmtPct(costOfDebt!.value)}) = ${fmtPct(compAllowedRor)} ties to Allowed ROR (${fmtPct(allowedRor.value)}).`
            : `Allowed ROR Break: weighted cost of capital = ${fmtPct(compAllowedRor)} vs reported ${fmtPct(allowedRor.value)}.`,
          refs: dedupRefs([eqRatio!.ref, allowedRoe!.ref, costOfDebt!.ref, ...(debtRatio ? [debtRatio.ref] : []), allowedRor.ref]),
        });
      }

      // 1E: Allowed Return on Rate Base = Rate Base × Allowed ROR (periodicized by monthsInPeriod/12!)
      // RT58-01: NEVER fall back to END_RATE_BASE when AVG_RATE_BASE has an eval error!
      const rbForRet = hasErr("AVG_RATE_BASE")
        ? undefined
        : avgRb
          ? avgRb
          : compAvgRb !== undefined
            ? { value: compAvgRb, ref: endRb!.ref, extraRefs: [begRb!.ref, endRb!.ref] }
            : !hasErr("END_RATE_BASE") && endRb && !domainBad.has("END_RATE_BASE")
              ? endRb
              : undefined;
      const effRor =
        hasErr("ALLOWED_ROR") || domainBad.has("ALLOWED_ROR")
          ? undefined
          : allowedRor
            ? allowedRor.value
            : compAllowedRor;
      const rbRefsForRet: UtilityCellRef[] = rbForRet ? ("extraRefs" in rbForRet ? rbForRet.extraRefs : [rbForRet.ref]) : [];
      const rorRefsForRet: UtilityCellRef[] = allowedRor
        ? [allowedRor.ref]
        : eqRatio && allowedRoe && costOfDebt
          ? [eqRatio.ref, allowedRoe.ref, costOfDebt.ref, ...(debtRatio ? [debtRatio.ref] : [])]
          : [];
      const compAllowedRet =
        rbForRet !== undefined && effRor !== undefined ? (rbForRet.value * effRor) / annFactor : undefined;
      if (compAllowedRet !== undefined && allowedRet && !hasErr("ALLOWED_RETURN")) {
        const pass = Math.abs(allowedRet.value - compAllowedRet) <= moneyTol;
        const interimTxt = monthsInPeriod < 12 ? ` × (${monthsInPeriod}/12)` : "";
        checks.push({
          id: nextId(),
          kind: "UTIL_RATEBASE_PROOF",
          sheet: sheet.name,
          period,
          accountKey: "UTIL_ALLOWED_RETURN_PROOF",
          title: `Allowed Return on Rate Base Proof (${period})`,
          status: pass ? "PASS" : "FAIL",
          expectedValue: compAllowedRet,
          actualValue: allowedRet.value,
          formattedExpected: fmtMoney(compAllowedRet, sheetCcy),
          formattedActual: fmtMoney(allowedRet.value, sheetCcy),
          detail: pass
            ? `Rate Base (${fmtMoney(rbForRet!.value, sheetCcy)}) × Allowed ROR (${fmtPct(effRor!)})${interimTxt} = ${fmtMoney(compAllowedRet, sheetCcy)} ties to Allowed Return.`
            : `Allowed Return Break: Rate Base × Allowed ROR${interimTxt} = ${fmtMoney(compAllowedRet, sheetCcy)} vs reported ${fmtMoney(allowedRet.value, sheetCcy)}.`,
          refs: dedupRefs([...rbRefsForRet, ...rorRefsForRet, allowedRet.ref]),
        });
      }

      // 1F: FERC Revenue Requirement = O&M + Depreciation + Allowed Return + Taxes Other Than Income + Signed Income Tax (RT58-03, RT58-05, RT58-15!)
      const effAllowedRet = hasErr("ALLOWED_RETURN") ? undefined : allowedRet ? allowedRet.value : compAllowedRet;
      const totalTaxVal =
        (taxOtherExp ? Math.abs(taxOtherExp.value) : 0) + (incTaxExp ? incTaxExp.value : 0);
      if (
        !hasErr("OM_EXPENSE", "REG_DEPRECIATION", "TAXES_OTHER_THAN_INCOME", "INCOME_TAX_EXPENSE", "REV_REQUIREMENT") &&
        omExp &&
        regDep &&
        effAllowedRet !== undefined &&
        revReq
      ) {
        const expRevReq = Math.abs(omExp.value) + Math.abs(regDep.value) + effAllowedRet + totalTaxVal;
        const pass = Math.abs(revReq.value - expRevReq) <= moneyTol;
        const reqRefs: UtilityCellRef[] = [omExp.ref, regDep.ref, revReq.ref];
        if (allowedRet) reqRefs.push(allowedRet.ref);
        else reqRefs.push(...rbRefsForRet, ...rorRefsForRet);
        if (taxOtherExp) reqRefs.push(taxOtherExp.ref);
        if (incTaxExp) reqRefs.push(incTaxExp.ref);
        const taxParts: string[] = [];
        if (taxOtherExp) taxParts.push(`Taxes Other (${fmtMoney(Math.abs(taxOtherExp.value), sheetCcy)})`);
        if (incTaxExp) taxParts.push(`Income Tax (${fmtMoney(incTaxExp.value, sheetCcy)})`);
        checks.push({
          id: nextId(),
          kind: "UTIL_RATEBASE_PROOF",
          sheet: sheet.name,
          period,
          accountKey: "UTIL_REV_REQ_PROOF",
          title: `FERC Revenue Requirement Proof (${period})`,
          status: pass ? "PASS" : "FAIL",
          expectedValue: expRevReq,
          actualValue: revReq.value,
          formattedExpected: fmtMoney(expRevReq, sheetCcy),
          formattedActual: fmtMoney(revReq.value, sheetCcy),
          detail: pass
            ? `O&M (${fmtMoney(Math.abs(omExp.value), sheetCcy)}) + Dep (${fmtMoney(Math.abs(regDep.value), sheetCcy)}) + Allowed Return (${fmtMoney(effAllowedRet, sheetCcy)})${taxParts.length ? ` + ${taxParts.join(" + ")}` : ""} = ${fmtMoney(expRevReq, sheetCcy)} ties to Revenue Requirement.`
            : `Revenue Requirement Break: expected ${fmtMoney(expRevReq, sheetCcy)} vs reported ${fmtMoney(revReq.value, sheetCcy)}.`,
          refs: dedupRefs(reqRefs),
        });
      }

      // 1G: Earned ROE = Annualized Regulated Net Income / Regulated Common Equity (or Rate Base × Equity Ratio)
      const effEqBase =
        !hasErr("REG_COMMON_EQUITY") && regEq && regEq.value > 0
          ? { value: regEq.value, refs: [regEq.ref] }
          : !hasErr("REG_COMMON_EQUITY", "EQUITY_RATIO") && rbForRet && eqRatio && !domainBad.has("EQUITY_RATIO")
            ? {
                value: rbForRet.value * eqRatio.value,
                refs: [...("extraRefs" in rbForRet ? rbForRet.extraRefs : [rbForRet.ref]), eqRatio.ref],
              }
            : undefined;
      if (
        !hasErr("REG_NET_INCOME", "EARNED_ROE") &&
        regNi &&
        effEqBase &&
        effEqBase.value > 0 &&
        earnedRoe
      ) {
        const expEarnedRoe = (regNi.value * annFactor) / effEqBase.value;
        const pass = Math.abs(earnedRoe.value - expEarnedRoe) <= pctTol;
        checks.push({
          id: nextId(),
          kind: "UTIL_RATEBASE_PROOF",
          sheet: sheet.name,
          period,
          accountKey: "UTIL_EARNED_ROE_PROOF",
          title: `Earned Regulated ROE Proof (${period})`,
          status: pass ? "PASS" : "FAIL",
          expectedValue: expEarnedRoe,
          actualValue: earnedRoe.value,
          formattedExpected: fmtPct(expEarnedRoe),
          formattedActual: fmtPct(earnedRoe.value),
          detail: pass
            ? `${monthsInPeriod < 12 ? `Annualized Net Income (${fmtMoney(regNi.value * annFactor, sheetCcy)})` : `Net Income (${fmtMoney(regNi.value, sheetCcy)})`} / Regulated Equity (${fmtMoney(effEqBase.value, sheetCcy)}) = ${fmtPct(expEarnedRoe)} ties to Earned ROE.`
            : `Earned ROE Break: computed ${fmtPct(expEarnedRoe)} vs reported ${fmtPct(earnedRoe.value)}.`,
          refs: dedupRefs([regNi.ref, ...effEqBase.refs, earnedRoe.ref]),
        });
      }

      // ── Pillar 2: Power Generation, Dispatch & Thermal Fleet Proofs ──
      // 2A: Exact-Calendar-Hour Capacity Factor = Net Generation (MWh) / (Nameplate MW × Hours in Period)
      const compCf =
        !hasErr("NET_GEN_MWH", "NAMEPLATE_MW") &&
        netGenMwh &&
        nameplateMw &&
        !domainBad.has("NET_GEN_MWH") &&
        !domainBad.has("NAMEPLATE_MW")
          ? netGenMwh.value / (nameplateMw.value * hoursInPeriod)
          : undefined;
      if (compCf !== undefined && capFactor && !hasErr("CAPACITY_FACTOR") && !domainBad.has("CAPACITY_FACTOR")) {
        const pass = Math.abs(capFactor.value - compCf) <= pctTol;
        checks.push({
          id: nextId(),
          kind: "UTIL_GEN_PROOF",
          sheet: sheet.name,
          period,
          accountKey: "UTIL_CAPACITY_FACTOR_PROOF",
          title: `Fleet Capacity Factor Proof (${period} · ${hoursInPeriod.toLocaleString("en-US")} hrs)`,
          status: pass ? "PASS" : "FAIL",
          expectedValue: compCf,
          actualValue: capFactor.value,
          formattedExpected: fmtPct(compCf),
          formattedActual: fmtPct(capFactor.value),
          detail: pass
            ? `Net Generation (${fmtNum(netGenMwh!.value, "MWh")}) / (${fmtNum(nameplateMw!.value, "MW")} × ${hoursInPeriod} hrs) = ${fmtPct(compCf)} ties to Capacity Factor.`
            : `Capacity Factor Break: computed ${fmtPct(compCf)} vs reported ${fmtPct(capFactor.value)}.`,
          refs: dedupRefs([netGenMwh!.ref, nameplateMw!.ref, capFactor.ref]),
        });
      }

      // 2B: Realized Power Price ($/MWh) = Generation Revenue / Net Generation (MWh)
      if (
        !hasErr("GEN_REVENUE", "NET_GEN_MWH", "REALIZED_PRICE_MWH") &&
        genRev &&
        netGenMwh &&
        netGenMwh.value > 0 &&
        realPrice &&
        !domainBad.has("NET_GEN_MWH")
      ) {
        const expPrice = genRev.value / netGenMwh.value;
        const tol = Math.max(perMwhFloor, 0.005 * Math.abs(expPrice));
        const pass = Math.abs(realPrice.value - expPrice) <= tol;
        checks.push({
          id: nextId(),
          kind: "UTIL_GEN_PROOF",
          sheet: sheet.name,
          period,
          accountKey: "UTIL_REALIZED_PRICE_PROOF",
          title: `Realized Power Price ($/MWh) Proof (${period})`,
          status: pass ? "PASS" : "FAIL",
          expectedValue: expPrice,
          actualValue: realPrice.value,
          formattedExpected: fmtPerMwh(expPrice, sheetCcy),
          formattedActual: fmtPerMwh(realPrice.value, sheetCcy),
          detail: pass
            ? `Generation Revenue (${fmtMoney(genRev.value, sheetCcy)}) / Net Gen (${fmtNum(netGenMwh.value, "MWh")}) = ${fmtPerMwh(expPrice, sheetCcy)} ties to Realized Power Price.`
            : `Realized Power Price Break: expected ${fmtPerMwh(expPrice, sheetCcy)} vs reported ${fmtPerMwh(realPrice.value, sheetCcy)}.`,
          refs: dedupRefs([genRev.ref, netGenMwh.ref, realPrice.ref]),
        });
      }

      // 2C: Thermal Heat Rate (BTU/kWh) = (Fuel Consumed [MMBTU] × 1,000) / Net Generation (MWh)
      if (
        !hasErr("FUEL_MMBTU", "NET_GEN_MWH", "HEAT_RATE") &&
        fuelMmbtu &&
        netGenMwh &&
        netGenMwh.value > 0 &&
        heatRate &&
        !domainBad.has("FUEL_MMBTU") &&
        !domainBad.has("NET_GEN_MWH") &&
        !domainBad.has("HEAT_RATE")
      ) {
        const expHr = (fuelMmbtu.value * 1000) / netGenMwh.value;
        const tol = Math.max(5.0, 0.005 * Math.abs(expHr));
        const pass = Math.abs(heatRate.value - expHr) <= tol;
        checks.push({
          id: nextId(),
          kind: "UTIL_GEN_PROOF",
          sheet: sheet.name,
          period,
          accountKey: "UTIL_HEAT_RATE_PROOF",
          title: `Thermal Plant Heat Rate Proof (${period})`,
          status: pass ? "PASS" : "FAIL",
          expectedValue: expHr,
          actualValue: heatRate.value,
          formattedExpected: fmtNum(expHr, "BTU/kWh"),
          formattedActual: fmtNum(heatRate.value, "BTU/kWh"),
          detail: pass
            ? `Fuel (${fmtNum(fuelMmbtu.value, "MMBTU")} × 1,000) / Net Gen (${fmtNum(netGenMwh.value, "MWh")}) = ${fmtNum(expHr, "BTU/kWh")} ties to Heat Rate.`
            : `Heat Rate Break: expected ${fmtNum(expHr, "BTU/kWh")} vs reported ${fmtNum(heatRate.value, "BTU/kWh")}.`,
          refs: dedupRefs([fuelMmbtu.ref, netGenMwh.ref, heatRate.ref]),
        });
      }

      // 2D: Variable Fuel Cost per MWh = |Fuel Expense| / Net Generation (MWh)
      if (
        !hasErr("FUEL_EXPENSE", "NET_GEN_MWH", "FUEL_COST_MWH") &&
        fuelExp &&
        netGenMwh &&
        netGenMwh.value > 0 &&
        fuelCostMwh &&
        !domainBad.has("NET_GEN_MWH")
      ) {
        const expFuelMwh = Math.abs(fuelExp.value) / netGenMwh.value;
        const tol = Math.max(perMwhFloor, 0.005 * Math.abs(expFuelMwh));
        const pass = Math.abs(fuelCostMwh.value - expFuelMwh) <= tol;
        checks.push({
          id: nextId(),
          kind: "UTIL_GEN_PROOF",
          sheet: sheet.name,
          period,
          accountKey: "UTIL_FUEL_COST_MWH_PROOF",
          title: `Fuel Cost per MWh Proof (${period})`,
          status: pass ? "PASS" : "FAIL",
          expectedValue: expFuelMwh,
          actualValue: fuelCostMwh.value,
          formattedExpected: fmtPerMwh(expFuelMwh, sheetCcy),
          formattedActual: fmtPerMwh(fuelCostMwh.value, sheetCcy),
          detail: pass
            ? `Fuel Expense (${fmtMoney(Math.abs(fuelExp.value), sheetCcy)}) / Net Gen (${fmtNum(netGenMwh.value, "MWh")}) = ${fmtPerMwh(expFuelMwh, sheetCcy)} ties to Fuel Cost/MWh.`
            : `Fuel Cost/MWh Break: expected ${fmtPerMwh(expFuelMwh, sheetCcy)} vs reported ${fmtPerMwh(fuelCostMwh.value, sheetCcy)}.`,
          refs: dedupRefs([fuelExp.ref, netGenMwh.ref, fuelCostMwh.ref]),
        });
      }

      // ── Pillar 3: Moody's / S&P Regulated Utility Credit & Dividend Coverage Proofs ──
      // 3A: FFO / Total Debt = Annualized FFO / Total Debt
      const compFfoDebt =
        !hasErr("FFO", "TOTAL_DEBT") && ffo && totalDebt && !domainBad.has("TOTAL_DEBT")
          ? (ffo.value * annFactor) / totalDebt.value
          : undefined;
      if (compFfoDebt !== undefined && ffoDebt && !hasErr("FFO_TO_DEBT")) {
        const pass = Math.abs(ffoDebt.value - compFfoDebt) <= pctTol;
        checks.push({
          id: nextId(),
          kind: "UTIL_CREDIT_PROOF",
          sheet: sheet.name,
          period,
          accountKey: "UTIL_FFO_DEBT_PROOF",
          title: `Moody's / S&P FFO-to-Debt Proof (${period})`,
          status: pass ? "PASS" : "FAIL",
          expectedValue: compFfoDebt,
          actualValue: ffoDebt.value,
          formattedExpected: fmtPct(compFfoDebt),
          formattedActual: fmtPct(ffoDebt.value),
          detail: pass
            ? `${monthsInPeriod < 12 ? `Annualized FFO (${fmtMoney(ffo!.value * annFactor, sheetCcy)})` : `FFO (${fmtMoney(ffo!.value, sheetCcy)})`} / Total Debt (${fmtMoney(totalDebt!.value, sheetCcy)}) = ${fmtPct(compFfoDebt)} ties to FFO/Debt.`
            : `FFO/Debt Break: expected ${fmtPct(compFfoDebt)} vs reported ${fmtPct(ffoDebt.value)}.`,
          refs: dedupRefs([ffo!.ref, totalDebt!.ref, ffoDebt.ref]),
        });
      }

      // 3B: Interest Coverage = EBITDA / |Interest Expense|
      const compIntCov =
        !hasErr("EBITDA", "INTEREST_EXPENSE") && ebitda && intExp && Math.abs(intExp.value) > 1e-6
          ? ebitda.value / Math.abs(intExp.value)
          : undefined;
      if (compIntCov !== undefined && intCov && !hasErr("INTEREST_COVERAGE")) {
        const tol = Math.max(0.025, 0.005 * Math.abs(compIntCov));
        const pass = Math.abs(intCov.value - compIntCov) <= tol;
        checks.push({
          id: nextId(),
          kind: "UTIL_CREDIT_PROOF",
          sheet: sheet.name,
          period,
          accountKey: "UTIL_INT_COV_PROOF",
          title: `Utility Interest Coverage Proof (${period})`,
          status: pass ? "PASS" : "FAIL",
          expectedValue: compIntCov,
          actualValue: intCov.value,
          formattedExpected: fmtMult(compIntCov),
          formattedActual: fmtMult(intCov.value),
          detail: pass
            ? `EBITDA (${fmtMoney(ebitda!.value, sheetCcy)}) / Interest Expense (${fmtMoney(Math.abs(intExp!.value), sheetCcy)}) = ${fmtMult(compIntCov)} ties to Interest Coverage.`
            : `Interest Coverage Break: expected ${fmtMult(compIntCov)} vs reported ${fmtMult(intCov.value)}.`,
          refs: dedupRefs([ebitda!.ref, intExp!.ref, intCov.ref]),
        });
      }

      // 3C: Dividend Payout Ratio = |Dividends Paid| / Regulated Net Income
      const compPayout =
        !hasErr("DIVIDENDS_PAID", "REG_NET_INCOME") && divPaid && regNi && regNi.value > 0
          ? Math.abs(divPaid.value) / regNi.value
          : undefined;
      if (compPayout !== undefined && payout && !hasErr("PAYOUT_RATIO")) {
        const pass = Math.abs(payout.value - compPayout) <= pctTol;
        checks.push({
          id: nextId(),
          kind: "UTIL_CREDIT_PROOF",
          sheet: sheet.name,
          period,
          accountKey: "UTIL_PAYOUT_PROOF",
          title: `Utility Dividend Payout Ratio Proof (${period})`,
          status: pass ? "PASS" : "FAIL",
          expectedValue: compPayout,
          actualValue: payout.value,
          formattedExpected: fmtPct(compPayout),
          formattedActual: fmtPct(payout.value),
          detail: pass
            ? `Dividends Paid (${fmtMoney(Math.abs(divPaid!.value), sheetCcy)}) / Net Income (${fmtMoney(regNi!.value, sheetCcy)}) = ${fmtPct(compPayout)} ties to Payout Ratio.`
            : `Dividend Payout Break: expected ${fmtPct(compPayout)} vs reported ${fmtPct(payout.value)}.`,
          refs: dedupRefs([divPaid!.ref, regNi!.ref, payout.ref]),
        });
      }

      // ── Pillar 4: 4 Independent AMBER Utility & Infrastructure Risk Watches ──
      // Watch 4A: Regulatory Lag (Earned ROE < Allowed ROE - 100 bps) or Rate Base Contraction
      const w4aReasons: string[] = [];
      const w4aRefs: UtilityCellRef[] = [];
      const effEarnedRoe = hasErr("EARNED_ROE")
        ? undefined
        : earnedRoe
          ? earnedRoe.value
          : regNi && effEqBase && !hasErr("REG_NET_INCOME")
            ? (regNi.value * annFactor) / effEqBase.value
            : undefined;
      if (effEarnedRoe !== undefined && allowedRoe && !hasErr("ALLOWED_ROE") && !domainBad.has("ALLOWED_ROE") && effEarnedRoe < allowedRoe.value - 0.01) {
        w4aReasons.push(`Regulatory Lag: Earned ROE (${fmtPct(effEarnedRoe)}) trails Allowed ROE (${fmtPct(allowedRoe.value)}) by ${((allowedRoe.value - effEarnedRoe) * 10000).toFixed(0)} bps`);
        if (earnedRoe) w4aRefs.push(earnedRoe.ref);
        else if (regNi && effEqBase) w4aRefs.push(regNi.ref, ...effEqBase.refs);
        w4aRefs.push(allowedRoe.ref);
      }
      if (begRb && endRb && !hasErr("BEG_RATE_BASE", "END_RATE_BASE") && !domainBad.has("BEG_RATE_BASE") && !domainBad.has("END_RATE_BASE") && endRb.value < begRb.value) {
        w4aReasons.push(`Rate Base Contraction (${fmtMoney(begRb.value, sheetCcy)} → ${fmtMoney(endRb.value, sheetCcy)})`);
        w4aRefs.push(begRb.ref, endRb.ref);
      }
      if (w4aReasons.length > 0) {
        checks.push({
          id: nextId(),
          kind: "UTIL_RISK_WATCH",
          sheet: sheet.name,
          period,
          accountKey: "UTIL_ROE_LAG_WATCH",
          title: `Regulatory Lag / Rate Base Contraction Watch (${period})`,
          status: "WARNING",
          formattedExpected: "Earned ROE ≥ Allowed − 100 bps · Rate Base Growth ≥ 0%",
          formattedActual: w4aReasons.join(" · "),
          detail: `AMBER FERC / ASC 980 Watch: ${w4aReasons.join("; ")}.`,
          refs: dedupRefs(w4aRefs),
        });
      }

      // Watch 4B: Credit Downgrade Stress (FFO/Debt < 13% or Interest Coverage < 3.0x)
      const w4bReasons: string[] = [];
      const w4bRefs: UtilityCellRef[] = [];
      const effFfoDebt = hasErr("FFO_TO_DEBT") ? undefined : ffoDebt ? ffoDebt.value : compFfoDebt;
      if (effFfoDebt !== undefined && effFfoDebt < 0.13) {
        w4bReasons.push(`FFO / Total Debt (${fmtPct(effFfoDebt)}) below 13.00% Moody's/S&P IG threshold`);
        if (ffoDebt) w4bRefs.push(ffoDebt.ref);
        else if (ffo && totalDebt) w4bRefs.push(ffo.ref, totalDebt.ref);
      }
      const effIntCov = hasErr("INTEREST_COVERAGE") ? undefined : intCov ? intCov.value : compIntCov;
      if (effIntCov !== undefined && effIntCov < 3.0) {
        w4bReasons.push(`Interest Coverage (${fmtMult(effIntCov)}) below 3.00x`);
        if (intCov) w4bRefs.push(intCov.ref);
        else if (ebitda && intExp) w4bRefs.push(ebitda.ref, intExp.ref);
      }
      if (w4bReasons.length > 0) {
        checks.push({
          id: nextId(),
          kind: "UTIL_RISK_WATCH",
          sheet: sheet.name,
          period,
          accountKey: "UTIL_CREDIT_WATCH",
          title: `Utility Investment-Grade Credit Watch (${period})`,
          status: "WARNING",
          formattedExpected: "FFO/Debt ≥ 13.00% · Int Cov ≥ 3.00x",
          formattedActual: w4bReasons.join(" · "),
          detail: `AMBER Credit Watch: ${w4bReasons.join("; ")}.`,
          refs: dedupRefs(w4bRefs),
        });
      }

      // Watch 4C: Fleet Capacity Factor < 20% or Thermal Heat Rate > 11,000 BTU/kWh
      const w4cReasons: string[] = [];
      const w4cRefs: UtilityCellRef[] = [];
      const effCf = hasErr("CAPACITY_FACTOR") || domainBad.has("CAPACITY_FACTOR") ? undefined : capFactor ? capFactor.value : compCf;
      if (effCf !== undefined && effCf < 0.2) {
        w4cReasons.push(`Low Capacity Factor (${fmtPct(effCf)} < 20.00%)`);
        if (capFactor) w4cRefs.push(capFactor.ref);
        else if (netGenMwh && nameplateMw) w4cRefs.push(netGenMwh.ref, nameplateMw.ref);
      }
      if (heatRate && !hasErr("HEAT_RATE") && !domainBad.has("HEAT_RATE") && heatRate.value > 11000) {
        w4cReasons.push(`High Thermal Heat Rate (${fmtNum(heatRate.value, "BTU/kWh")} > 11,000)`);
        w4cRefs.push(heatRate.ref);
      }
      if (w4cReasons.length > 0) {
        checks.push({
          id: nextId(),
          kind: "UTIL_RISK_WATCH",
          sheet: sheet.name,
          period,
          accountKey: "UTIL_GEN_WATCH",
          title: `Power Generation Fleet Efficiency Watch (${period})`,
          status: "WARNING",
          formattedExpected: "Capacity Factor ≥ 20.00% · Heat Rate ≤ 11,000 BTU/kWh",
          formattedActual: w4cReasons.join(" · "),
          detail: `AMBER Generation Watch: ${w4cReasons.join("; ")}.`,
          refs: dedupRefs(w4cRefs),
        });
      }

      // Watch 4D: Elevated Dividend Payout Ratio > 80%
      const effPayout = hasErr("PAYOUT_RATIO") ? undefined : payout ? payout.value : compPayout;
      if (effPayout !== undefined && effPayout > 0.8) {
        const w4dRefs = payout ? [payout.ref] : divPaid && regNi ? [divPaid.ref, regNi.ref] : [];
        checks.push({
          id: nextId(),
          kind: "UTIL_RISK_WATCH",
          sheet: sheet.name,
          period,
          accountKey: "UTIL_PAYOUT_WATCH",
          title: `Elevated Utility Dividend Payout Watch (${period})`,
          status: "WARNING",
          formattedExpected: "Payout Ratio ≤ 80.00%",
          formattedActual: fmtPct(effPayout),
          detail: `AMBER Dividend Coverage Watch: Payout ratio (${fmtPct(effPayout)}) exceeds 80.00% — check external equity/debt funding needs for CapEx.`,
          refs: dedupRefs(w4dRefs),
        });
      }

      // RT58-01 & RT58-17: Gate ALL schedule fields on !hasErr and !domainBad so invalid/errored values never leak into schedule or metrics!
      const schedTaxExp =
        taxOtherExp || incTaxExp
          ? (taxOtherExp ? Math.abs(taxOtherExp.value) : 0) + (incTaxExp ? incTaxExp.value : 0)
          : undefined;
      schedule.push({
        sheet: sheet.name,
        period,
        currency: sheetCcy,
        monthsInPeriod,
        hoursInPeriod,
        moneyTol,
        begRateBase: !domainBad.has("BEG_RATE_BASE") ? begRb?.value : undefined,
        regCapex: regCapex ? Math.abs(regCapex.value) : undefined,
        regDepreciation: regDep ? Math.abs(regDep.value) : undefined,
        aditChange: aditChg ? (aditChg.isAditDecrease && aditChg.value > 0 ? -aditChg.value : aditChg.value) : undefined,
        endRateBase: !domainBad.has("END_RATE_BASE") ? endRb?.value : undefined,
        avgRateBase: hasErr("AVG_RATE_BASE") ? undefined : (avgRb?.value ?? compAvgRb),
        equityRatio: !domainBad.has("EQUITY_RATIO") ? eqRatio?.value : undefined,
        debtRatio: !domainBad.has("DEBT_RATIO") ? effDebtRatio : undefined,
        allowedRoe: !domainBad.has("ALLOWED_ROE") ? allowedRoe?.value : undefined,
        costOfDebt: !domainBad.has("COST_OF_DEBT") ? costOfDebt?.value : undefined,
        allowedRor: effRor,
        allowedReturn: effAllowedRet,
        omExpense: omExp ? Math.abs(omExp.value) : undefined,
        taxExpense: schedTaxExp,
        revRequirement: revReq?.value,
        regNetIncome: regNi?.value,
        regCommonEquity: effEqBase?.value,
        earnedRoe: effEarnedRoe,
        nameplateMw: !domainBad.has("NAMEPLATE_MW") ? nameplateMw?.value : undefined,
        netGenMwh: !domainBad.has("NET_GEN_MWH") ? netGenMwh?.value : undefined,
        capacityFactor: effCf,
        genRevenue: genRev?.value,
        realizedPricePerMwh: realPrice?.value,
        fuelMmbtu: !domainBad.has("FUEL_MMBTU") ? fuelMmbtu?.value : undefined,
        heatRateBtuKwh: !domainBad.has("HEAT_RATE") ? heatRate?.value : undefined,
        fuelExpense: fuelExp ? Math.abs(fuelExp.value) : undefined,
        fuelCostPerMwh: fuelCostMwh?.value,
        ffo: ffo?.value,
        totalDebt: !domainBad.has("TOTAL_DEBT") ? totalDebt?.value : undefined,
        ffoToDebt: effFfoDebt,
        ebitda: ebitda?.value,
        interestExpense: intExp ? Math.abs(intExp.value) : undefined,
        interestCoverage: effIntCov,
        dividendsPaid: divPaid ? Math.abs(divPaid.value) : undefined,
        payoutRatio: effPayout,
      });

      if (CARRYFORWARD_GRANS.has(parsed.granularity)) {
        prevSnapByGran.set(parsed.granularity, snap);
      }
    }
  }

  if (checks.length === 0) {
    return {
      sourceName,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      currency: options?.currency?.toUpperCase() ?? (detectedCurrencies.values().next().value ?? "USD"),
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: emptyMetrics,
      schedule,
      checks,
      warnings,
    };
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus = failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";
  const primaryCurrency = options?.currency?.toUpperCase() ?? (detectedCurrencies.values().next().value ?? "USD");

  const standardLabel =
    hasGenSignals && !hasRateBaseSignals
      ? hasIfrsSignals
        ? "IFRS Power Generation & Renewables"
        : "FERC Power Generation & IPP"
      : hasIfrsSignals
        ? "IFRS 14 / Ofgem Regulated Utilities"
        : "FERC / ASC 980 Regulated Utilities";

  const chronoSchedule = [...schedule].sort((a, b) => {
    const ka = parseUtilPeriodOrder(a.period).endSortKey;
    const kb = parseUtilPeriodOrder(b.period).endSortKey;
    return ka - kb;
  });

  const latestOf = <T>(getter: (s: UtilityPeriodSchedule) => T | undefined): { val: T; sched: UtilityPeriodSchedule } | undefined => {
    for (let i = chronoSchedule.length - 1; i >= 0; i--) {
      const v = getter(chronoSchedule[i]!);
      if (v !== undefined) return { val: v, sched: chronoSchedule[i]! };
    }
    return undefined;
  };

  const lRb = latestOf((s) => s.endRateBase);
  const lARoe = latestOf((s) => s.allowedRoe);
  const lERoe = latestOf((s) => s.earnedRoe);
  const lRor = latestOf((s) => s.allowedRor);
  const lRevReq = latestOf((s) => s.revRequirement);
  const lMw = latestOf((s) => s.nameplateMw);
  const lMwh = latestOf((s) => s.netGenMwh);
  const lCf = latestOf((s) => s.capacityFactor);
  const lPrice = latestOf((s) => s.realizedPricePerMwh);
  const lHr = latestOf((s) => s.heatRateBtuKwh);
  const lFfoDebt = latestOf((s) => s.ffoToDebt);
  const lIntCov = latestOf((s) => s.interestCoverage);
  const lPayout = latestOf((s) => s.payoutRatio);

  const metrics: UtilityAuditMetrics = {
    standardLabel,
    periodCount: schedule.length,
    latestPeriod: chronoSchedule[chronoSchedule.length - 1]?.period,
    latestEndRateBase: lRb?.val,
    latestEndRateBaseCurrency: lRb?.sched.currency,
    latestAllowedRoe: lARoe?.val,
    latestEarnedRoe: lERoe?.val,
    latestAllowedRor: lRor?.val,
    latestRevRequirement: lRevReq?.val,
    latestRevRequirementCurrency: lRevReq?.sched.currency,
    latestNameplateMw: lMw?.val,
    latestNetGenMwh: lMwh?.val,
    latestCapacityFactor: lCf?.val,
    latestRealizedPricePerMwh: lPrice?.val,
    latestRealizedPriceCurrency: lPrice?.sched.currency,
    latestHeatRateBtuKwh: lHr?.val,
    latestFfoToDebt: lFfoDebt?.val,
    latestInterestCoverage: lIntCov?.val,
    latestPayoutRatio: lPayout?.val,
  };

  return {
    sourceName,
    evaluatedAtIso,
    overallStatus,
    currency: primaryCurrency,
    passCount,
    warningCount,
    failCount,
    metrics,
    schedule,
    checks,
    warnings,
  };
}

export function buildUtilityRateBaseAuditMemoMarkdown(
  report: UtilityAuditReport,
  engagement?: EngagementMetadata,
): string {
  const esc = (s: string) => s.replace(/\|/g, "\\|").replace(/\r?\n/g, " ");
  const lines: string[] = [
    `# Crossfoot FERC / ASC 980 Regulated Utilities & Power Generation Audit Memo`,
    ``,
    `- **Utility / IPP:** ${esc(engagement?.clientName ?? report.sourceName)}`,
    ...(engagement?.engagementPeriod ? [`- **Engagement Period:** ${esc(engagement.engagementPeriod)}`] : []),
    ...(engagement?.preparedBy ? [`- **Prepared By:** ${esc(engagement.preparedBy)}`] : []),
    ...(engagement?.reviewer ? [`- **Reviewer:** ${esc(engagement.reviewer)}`] : []),
    `- **Standard:** ${report.metrics.standardLabel}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
    `- **Currency:** ${report.currency} · **Periods Audited:** ${report.metrics.periodCount}`,
  ];
  const m = report.metrics;
  if (m.latestEndRateBase !== undefined || m.latestAllowedRoe !== undefined || m.latestEarnedRoe !== undefined) {
    const parts: string[] = [];
    if (m.latestEndRateBase !== undefined) parts.push(`Ending Rate Base ${fmtMoney(m.latestEndRateBase, m.latestEndRateBaseCurrency ?? report.currency)}`);
    if (m.latestAllowedRoe !== undefined) parts.push(`Allowed ROE ${fmtPct(m.latestAllowedRoe)}`);
    if (m.latestEarnedRoe !== undefined) parts.push(`Earned ROE ${fmtPct(m.latestEarnedRoe)}`);
    if (m.latestAllowedRor !== undefined) parts.push(`Allowed ROR ${fmtPct(m.latestAllowedRor)}`);
    lines.push(`- **Rate Base & Regulatory Returns:** ${parts.join(" · ")}`);
  }
  if (m.latestCapacityFactor !== undefined || m.latestRealizedPricePerMwh !== undefined || m.latestHeatRateBtuKwh !== undefined) {
    const parts: string[] = [];
    if (m.latestNameplateMw !== undefined) parts.push(`Capacity ${fmtNum(m.latestNameplateMw, "MW")}`);
    if (m.latestCapacityFactor !== undefined) parts.push(`Capacity Factor ${fmtPct(m.latestCapacityFactor)}`);
    if (m.latestRealizedPricePerMwh !== undefined) parts.push(`Realized Price ${fmtPerMwh(m.latestRealizedPricePerMwh, m.latestRealizedPriceCurrency ?? report.currency)}`);
    if (m.latestHeatRateBtuKwh !== undefined) parts.push(`Heat Rate ${fmtNum(m.latestHeatRateBtuKwh, "BTU/kWh")}`);
    lines.push(`- **Power Generation & Dispatch:** ${parts.join(" · ")}`);
  }
  if (m.latestFfoToDebt !== undefined || m.latestInterestCoverage !== undefined || m.latestPayoutRatio !== undefined) {
    const parts: string[] = [];
    if (m.latestFfoToDebt !== undefined) parts.push(`FFO / Debt ${fmtPct(m.latestFfoToDebt)}`);
    if (m.latestInterestCoverage !== undefined) parts.push(`Interest Coverage ${fmtMult(m.latestInterestCoverage)}`);
    if (m.latestPayoutRatio !== undefined) parts.push(`Payout Ratio ${fmtPct(m.latestPayoutRatio)}`);
    lines.push(`- **Moody's / S&P Utility Credit & Payout:** ${parts.join(" · ")}`);
  }
  lines.push(
    ``,
    `## Audit Checks`,
    `| ID | Period | Check | Expected | Actual | Cells | Status | Detail |`,
    `| --- | --- | --- | --- | --- | --- | --- | --- |`,
  );
  for (const c of report.checks) {
    const refs = c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—";
    lines.push(
      `| ${c.id} | ${esc(c.period ?? "—")} | ${esc(c.title)} | ${esc(c.formattedExpected ?? "—")} | ${esc(c.formattedActual ?? "—")} | ${esc(refs)} | **${c.status}** | ${esc(c.detail)} |`,
    );
  }
  if (report.warnings.length > 0) {
    lines.push(``, `## Advisory Notes`);
    for (const w of report.warnings) lines.push(`- ${esc(w)}`);
  }
  lines.push(``, `_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload deterministic FERC / ASC 980 regulated utility & power generation verifier)._`);
  return lines.join("\n");
}
