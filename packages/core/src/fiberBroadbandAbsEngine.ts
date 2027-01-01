/**
 * Crossfoot v20.1.0 — 76th Enterprise Super-Engine:
 * Institutional Fiber-to-the-Home (FTTH) Broadband, Fiber-Network ABS & Securitized Digital-Infra Credit Engine
 * (Frontier Fiber ABS / Metronet / Ziply Fiber / Allo / Brightspeed / CityFibre UK / Deutsche Glasfaser / Open Fiber).
 *
 * Deterministic FTTH & Fiber ABS credit audit covering:
 *  - FTTH-01A/B/C/D: Subscriber Penetration Bridge (Active Subs / Passings >= 32% mature / >= 25% ramp),
 *    Fiber Passings Rollforward (Beg + New Passings = End), Net Subscriber Additions Rollforward (Beg + Gross Adds − Churn = End)
 *    & Monthly Subscriber Churn Ceiling (<= 1.50%/mo)
 *  - FTTH-02A/B/C/D: Annualized Broadband Revenue Tie (Subs × Monthly ARPU × 12 + Enterprise/Wholesale = Total Fiber Rev),
 *    Fiber EBITDA Bridge & Margin Floor (>= 45%), Build Cost/Passing (<= $1,200) & Drop Cost/Install (<= $900) Unit Economics,
 *    and Unlevered Payback Runway (<= 7.0 yrs)
 *  - FTTH-03A/B/C/D/E: ABS Capital Structure Sum Tie (Class A-2 + Class B + Class C = Total ABS Debt),
 *    Debt/Passing (<= $1,500) & Debt/Subscriber (<= $4,500) Ceilings, Net ABS Leverage (Net Debt / EBITDA <= 7.0x),
 *    ABS DSCR Tie & Covenant (SNCF / Debt Service >= 1.85x; Cash Trap < 1.75x; Rapid Amort < 1.40x),
 *    and Interest Reserve Runway (>= 3.0 mos) / Anticipated Repayment Date (ARD >= 2.0 yrs)
 *  - FTTH-04A/B/C: MSA / Market Schedule Sum Reconciliation, Single-MSA Geographic Concentration Cap (<= 35%)
 *    & Gigabit Overbuilder Overlap Exposure Ceiling (<= 40%)
 *  - FTTH-ERR / FTTH-NEG: Fail-closed Formula Error / Stale Cache Gate & Physical/Credit Bounds Gate
 */

import {
  CROSSFOOT_VERSION,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxWorkbookModel,
} from "./types.ts";
import { parseFinancialNumber } from "./decimal.ts";

export type FiberAbsCheckStatus = "PASS" | "WATCH" | "FAIL";
export type FiberAbsOverallStatus = "PASS" | "WATCH" | "FAIL" | "INCOMPLETE";

export interface FiberAbsCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface FiberAbsCheck {
  id: string;
  category:
    | "Network Build, Penetration & Churn"
    | "ARPU, Revenue Stack, EBITDA & Unit Economics"
    | "Fiber ABS Capital Structure, Leverage & DSCR"
    | "MSA Geographic Concentration & Overbuilder Risk"
    | "Formula & Integrity Gate";
  title: string;
  status: FiberAbsCheckStatus;
  expected?: string;
  actual?: string;
  delta?: string;
  detail: string;
  refs: FiberAbsCellRef[];
}

export interface FiberMarketRow {
  market: string;
  marketGroup: string;
  passings?: number;
  subscribers?: number;
  penetrationPct?: number;
  sharePct?: number;
  overbuilderOverlapPct?: number;
  refs: FiberAbsCellRef[];
}

export interface FiberBroadbandAbsMetrics {
  beginningPassings?: number;
  newPassingsAdded?: number;
  endingPassings?: number;
  beginningSubscribers?: number;
  grossSubscriberAdds?: number;
  churnDisconnects?: number;
  endingSubscribers?: number;
  penetrationPct?: number;
  monthlyChurnPct?: number;
  monthlyArpu?: number;
  residentialBroadbandRev?: number;
  enterpriseWholesaleRev?: number;
  totalFiberRevenue?: number;
  networkOpex?: number;
  sgaBillingExpense?: number;
  fiberEbitda?: number;
  ebitdaMarginPct?: number;
  buildCapex?: number;
  dropCapex?: number;
  costPerPassing?: number;
  costPerDrop?: number;
  unleveredPaybackYrs?: number;
  classA2SeniorNotes?: number;
  classBMezzNotes?: number;
  classCSubNotes?: number;
  totalAbsDebt?: number;
  unrestrictedCash?: number;
  netAbsDebt?: number;
  debtPerPassing?: number;
  debtPerSubscriber?: number;
  netLeverageX?: number;
  securitizedNcf?: number;
  annualDebtService?: number;
  absDscr?: number;
  interestReserveMonths?: number;
  ardRemainingYrs?: number;
  maxMarketSharePct?: number;
  maxMarketName?: string;
  weightedOverbuilderOverlapPct?: number;
  fiberScore: number;
  fiberGrade: "A+" | "A" | "B" | "C" | "D" | "F";
}

export interface FiberBroadbandAbsAuditOptions {
  /** Minimum FTTH penetration % (default 32.0%; ramp watch < 32%, distress fail < 15.0%) */
  minPenetrationPct?: number;
  /** Maximum monthly subscriber churn % (default 1.50%; fail > 2.50%) */
  maxMonthlyChurnPct?: number;
  /** Minimum Fiber EBITDA margin % (default 45.0%; fail < 30.0%) */
  minEbitdaMarginPct?: number;
  /** Maximum build cost per fiber passing in base currency (default 1200 in USD/EUR/GBP) */
  maxCostPerPassing?: number;
  /** Maximum drop/install cost per connected premise in base currency (default 900 in USD/EUR/GBP) */
  maxCostPerDrop?: number;
  /** Maximum unlevered payback years (default 7.0; fail > 10.0) */
  maxPaybackYrs?: number;
  /** Maximum ABS debt per passing in base currency (default 1500 in USD/EUR/GBP) */
  maxDebtPerPassing?: number;
  /** Maximum ABS debt per subscriber in base currency (default 4500 in USD/EUR/GBP) */
  maxDebtPerSub?: number;
  /** Maximum Net ABS Debt / Annualized EBITDA leverage (default 7.0x; fail > 9.0x) */
  maxNetLeverageX?: number;
  /** Minimum ABS DSCR (default 1.85x; Cash Trap watch < 1.85x, Rapid Amort fail < 1.40x) */
  minAbsDscr?: number;
  /** Minimum interest reserve liquidity runway in months (default 3.0; fail < 1.5) */
  minInterestReserveMos?: number;
  /** Minimum remaining Anticipated Repayment Date (ARD) runway in years (default 2.0; fail < 1.0) */
  minArdYrs?: number;
  /** Maximum single-MSA geographic share % (default 35.0%; fail > 50.0%) */
  maxMarketSharePct?: number;
  /** Maximum weighted-average 2+ gigabit overbuilder overlap % (default 40.0%; fail > 65.0%) */
  maxOverbuilderPct?: number;
  /** Monetary materiality tolerance in base currency units (default 10,000; 0 = exact) */
  materiality?: number;
  /** Currency override (ISO-4217) */
  currency?: string;
}

export interface FiberBroadbandAbsAuditReport {
  engineVersion: string;
  sourceName: string;
  sourceKind: "XLSX" | "PDF";
  currency: string;
  periodLabel: string;
  overallStatus: FiberAbsOverallStatus;
  passCount: number;
  watchCount: number;
  failCount: number;
  metrics: FiberBroadbandAbsMetrics;
  markets: FiberMarketRow[];
  checks: FiberAbsCheck[];
  warnings: string[];
  summary: string;
}

interface ExtractedMetric {
  value: number;
  ref: FiberAbsCellRef;
  rawLabel: string;
}

const VALID_CURRENCIES = new Set([
  "USD", "EUR", "GBP", "CAD", "AUD", "NZD", "CHF", "JPY", "KRW", "CNY", "INR", "SGD", "HKD", "BRL", "MXN",
  "SEK", "NOK", "DKK", "ZAR", "TWD", "PLN", "AED", "SAR",
]);

function ccySymbol(ccy: string): string {
  switch (ccy.toUpperCase()) {
    case "EUR": return "€";
    case "GBP": return "£";
    case "JPY": return "¥";
    case "CNY": return "CN¥";
    case "KRW": return "₩";
    case "INR": return "₹";
    case "CAD": return "C$";
    case "AUD": return "A$";
    case "NZD": return "NZ$";
    case "CHF": return "CHF ";
    case "HKD": return "HK$";
    case "SGD": return "S$";
    case "BRL": return "R$";
    case "MXN": return "MX$";
    case "SEK": return "SEK ";
    case "NOK": return "NOK ";
    case "DKK": return "DKK ";
    case "ZAR": return "ZAR ";
    case "TWD": return "NT$";
    case "PLN": return "PLN ";
    case "AED": return "AED ";
    case "SAR": return "SAR ";
    default: return "$";
  }
}

function fmtMoney(v: number | undefined, ccy: string): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  const sym = ccySymbol(ccy);
  const abs = Math.abs(v);
  const sign = v < 0 ? "-" : "";
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${sym}${abs.toFixed(ccy === "JPY" || ccy === "KRW" ? 0 : 2)}`;
}

function fmtCount(v: number | undefined): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  const abs = Math.abs(v);
  const sign = v < 0 ? "-" : "";
  if (abs >= 1e6) return `${sign}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${Math.round(abs).toLocaleString("en-US")}`;
}

function fmtPct(v: number | undefined, dec = 2): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  return `${v.toFixed(dec)}%`;
}

function fmtMult(v: number | undefined, dec = 2): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  return `${v.toFixed(dec)}x`;
}

function cleanLabel(s: string): string {
  return s
    .replace(/[\u0000-\u001f\u007f-\u009f\u200b-\u200f\u202a-\u202e\u2066-\u2069\ufeff]/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function mdCell(s: string): string {
  return cleanLabel(s)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/\\/g, "\\\\")
    .replace(/\|/g, "\\|")
    .replace(/\[/g, "\\[")
    .replace(/\]/g, "\\]")
    .replace(/`/g, "\\`");
}

function detectCurrencyFromText(text: string): string | undefined {
  const t = text;
  if (/(?:CN¥|\bCNY\b|\bRMB\b)/i.test(t)) return "CNY";
  if (/\b(?:GBP|sterling|pounds?)\b|£/i.test(t)) return "GBP";
  if (/\b(?:EUR|euros?)\b|€/i.test(t)) return "EUR";
  if (/\b(?:JPY|yen)\b|¥/i.test(t)) return "JPY";
  if (/\bCAD\b|C\$(?=$|\s|\d|\)|[KMBTkmbt])/i.test(t)) return "CAD";
  if (/\bAUD\b|A\$(?=$|\s|\d|\)|[KMBTkmbt])/i.test(t)) return "AUD";
  if (/\bCHF\b/i.test(t)) return "CHF";
  if (/\bHKD\b|HK\$(?=$|\s|\d|\)|[KMBTkmbt])/i.test(t)) return "HKD";
  if (/\bNZD\b|NZ\$(?=$|\s|\d|\)|[KMBTkmbt])/i.test(t)) return "NZD";
  if (/\bSGD\b|S\$(?=$|\s|\d|\)|[KMBTkmbt])/i.test(t)) return "SGD";
  if (/\bBRL\b|R\$(?=$|\s|\d|\)|[KMBTkmbt])/i.test(t)) return "BRL";
  if (/\bMXN\b|MX\$(?=$|\s|\d|\)|[KMBTkmbt])/i.test(t)) return "MXN";
  if (/\bTWD\b|NT\$(?=$|\s|\d|\)|[KMBTkmbt])/i.test(t)) return "TWD";
  if (/\bKRW\b|₩/i.test(t)) return "KRW";
  if (/\bINR\b|₹/i.test(t)) return "INR";
  if (/\bSEK\b/i.test(t)) return "SEK";
  if (/\bNOK\b/i.test(t)) return "NOK";
  if (/\bDKK\b/i.test(t)) return "DKK";
  if (/\bZAR\b/i.test(t)) return "ZAR";
  if (/\bPLN\b/i.test(t)) return "PLN";
  if (/\bAED\b/i.test(t)) return "AED";
  if (/\bSAR\b/i.test(t)) return "SAR";
  if (/\bUSD\b|US\$(?=$|\s|\d|\)|[KMBTkmbt])|\$/i.test(t)) return "USD";
  return undefined;
}

const CCY_PREFIX_RE = "(?:(?:us|ca|au|nz|hk|s|c|a|r|mx|nt|cn)?[$€£¥₹₩]|usd|eur|gbp|cad|aud|nzd|chf|jpy|krw|cny|inr|sgd|hkd|brl|mxn|sek|nok|dkk|zar|twd|pln|aed|sar)";

function detectBannerScaleFromText(text: string): number | undefined {
  const low = text.toLowerCase();
  if (
    new RegExp(`(?:in\\s+|${CCY_PREFIX_RE}\\s*)(?:billions?|bn\\b|b\\b)`).test(low) ||
    new RegExp(`\\(\\s*(?:${CCY_PREFIX_RE}\\s*(?:billions?|bn|b)|(?:billions?|bn))\\s*\\)`).test(low)
  ) return 1e9;
  if (
    new RegExp(`(?:in\\s+|${CCY_PREFIX_RE}\\s*)(?:millions?|mm\\b|mn\\b|m\\b)`).test(low) ||
    new RegExp(`\\(\\s*(?:${CCY_PREFIX_RE}\\s*(?:millions?|mm|mn|m)|(?:millions?|mm|mn))\\s*\\)`).test(low)
  ) return 1e6;
  if (
    new RegExp(`(?:in\\s+|${CCY_PREFIX_RE}\\s*)(?:thousands?|k\\b)`).test(low) ||
    new RegExp(`\\(\\s*(?:${CCY_PREFIX_RE}\\s*(?:thousands?|k)|thousands?)\\s*\\)`).test(low)
  ) return 1e3;
  if (new RegExp(`\\(\\s*(?:exact|units|dollars|whole\\s+dollars|${CCY_PREFIX_RE})\\s*\\)`).test(low)) return 1;
  return undefined;
}

function detectRowScaleHint(label: string): number | undefined {
  const low = label.toLowerCase();
  if (new RegExp(`\\(\\s*(?:${CCY_PREFIX_RE}\\s*(?:billions?|bn|b)|(?:billions?|bn))\\s*\\)`).test(low)) return 1e9;
  if (new RegExp(`\\(\\s*(?:${CCY_PREFIX_RE}\\s*(?:millions?|mm|mn|m)|(?:millions?|mm|mn))\\s*\\)`).test(low)) return 1e6;
  if (new RegExp(`\\(\\s*(?:${CCY_PREFIX_RE}\\s*(?:thousands?|000s?|k)|thousands?|000s?)\\s*\\)`).test(low)) return 1e3;
  if (new RegExp(`\\(\\s*(?:exact|units|dollars|whole\\s+dollars|${CCY_PREFIX_RE})\\s*\\)`).test(low)) return 1;
  return undefined;
}

function detectCountScaleHint(label: string): number | undefined {
  const low = label.toLowerCase();
  if (/\(\s*(?:millions?|mm|mn|m)\s*\)|\bin\s+millions?\b/i.test(low)) return 1e6;
  if (/\(\s*(?:thousands?|000s?|k)\s*\)|\bin\s+thousands?\b/i.test(low)) return 1e3;
  if (/\(\s*(?:exact|count|homes?|premises?|passings?|subs(?:cribers?)?)\s*\)/i.test(low)) return 1;
  return undefined;
}

function stripFtthUnits(raw: string): string {
  return raw
    .replace(/\b(?:months?|mos?\.?|years?|yrs?\.?)\b/gi, "")
    .replace(/\/\s*(?:mo(?:nth)?|passing|home|sub(?:scriber)?|drop|premise)\b/gi, "")
    .replace(/(\d)\s*x\b/gi, "$1")
    .replace(/\s+/g, " ")
    .trim();
}

function parseCellNumeric(cell: XlsxCellModel): {
  value: number;
  isPercentFmt: boolean;
  isAlreadyPctPoints: boolean;
  inlineSuffixScaled: boolean;
} | undefined {
  if (cell.rawType === "empty" || cell.rawType === "boolean" || cell.rawType === "error") return undefined;
  const rawVal = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof rawVal === "number" && Number.isFinite(rawVal)) {
    const nfScale = Number(cell.numFmtScale || 1n);
    const val = nfScale > 1 ? rawVal * nfScale : rawVal;
    return {
      value: val,
      isPercentFmt: Boolean(cell.isPercentFmt),
      isAlreadyPctPoints: false,
      inlineSuffixScaled: Boolean(cell.inlineSuffixScaled),
    };
  }
  if (typeof rawVal === "string") {
    const trimmed = rawVal.trim();
    if (!trimmed || /^[-—–]+$/.test(trimmed)) return undefined;
    const isPct = /%/.test(trimmed);
    const cleaned = stripFtthUnits(trimmed);
    const parsed = parseFinancialNumber(cleaned, { bannerScale: 1n });
    if (!parsed || parsed.isZeroDash) return undefined;
    const val = Number(parsed.valueMicro) / 1e6;
    if (!Number.isFinite(val)) return undefined;
    return {
      value: val,
      isPercentFmt: false,
      isAlreadyPctPoints: isPct || parsed.isPercent,
      inlineSuffixScaled: parsed.scaleMultiplier > 1n,
    };
  }
  return undefined;
}

function normalizePct(val: number, fromPercentFmt?: boolean, isAlreadyPctPoints?: boolean, labelHasPct?: boolean): number {
  if (isAlreadyPctPoints) return val;
  if (fromPercentFmt) return Math.abs(val) <= 1.5 ? val * 100 : val;
  // RT188-06: When row/column header explicitly declares `(%)`, raw 1.0 is 1.0% (not 100%!)
  if (!labelHasPct && Math.abs(val) > 0 && Math.abs(val) <= 1.0) return val * 100;
  return val;
}

function normalizeChurnPct(val: number, fromPercentFmt?: boolean, isAlreadyPctPoints?: boolean, labelHasPct?: boolean): number {
  if (isAlreadyPctPoints) return val;
  if (fromPercentFmt) return Math.abs(val) <= 1.5 ? val * 100 : val;
  if (!labelHasPct && Math.abs(val) > 0 && Math.abs(val) <= 0.15) return val * 100;
  return val;
}

function normalizeMarketGroup(name: string): string {
  return cleanLabel(name)
    .toLowerCase()
    .replace(/\b(?:msa|metro|area|market|region|cluster|division|footprint|fib(?:er|re)|ftth|fttp|network)\b/gi, "")
    .replace(/[^a-z0-9]+/g, " ")
    .trim();
}

function hasFiberAbsAnchor(corpus: string): boolean {
  const low = corpus.toLowerCase();
  // Explicit exclusions: dietary/textile fiber, tower-only ABS, cable HFC/DOCSIS-only MSO, 5G FWA-only wireless
  const isNonBroadbandFiber =
    /(?:dietary\s+fiber|soluble\s+fiber|cotton\s+fiber|textile|apparel|pulp\s+and\s+paper|paperboard|corrugated|carbon\s+fiber\s+composite)/i.test(low) &&
    !/(?:ftth|fttp|fib(?:er|re)\s+passings?|broadband|fib(?:er|re)\s+abs|fib(?:er|re)\s+subscribers?)/i.test(low);
  if (isNonBroadbandFiber) return false;

  // RT188-05: Support UK/EU `fibre`, `glasfaser`, `fibra ottica` AND never let bare `homes passed` qualify cable/HFC/5G FWA!
  const hasDirectFtth =
    /(?:\bftth\b|\bfttp\b|fib(?:er|re)[\s-]+to[\s-]+the[\s-]+(?:home|premise)|fib(?:er|re)\s+passings?|fib(?:er|re)[\s-]+network\s+abs|fib(?:er|re)\s+abs|fib(?:er|re)\s+broadband|securitized\s+fib(?:er|re)|cost\s+per\s+passing|debt\s+per\s+passing|glasfaser|fibra\s+ottica|cityfibre|open\s+fib(?:er|re))/i.test(low);
  const isNonFiberTelecom =
    /(?:telecom\s+tower|cell\s+tower|tenancy\s+ratio|ground[\s-]+lease|macro\s+tower|colocation\s+tower|\bdocsis\b|\bhfc\b|coax(?:ial)?\s+cable|5g\s+fwa|fixed\s+wireless\s+access)/i.test(low) &&
    !hasDirectFtth;
  if (isNonFiberTelecom) return false;

  let hits = 0;
  if (/(?:\bftth\b|\bfttp\b|fib(?:er|re)[\s-]+to[\s-]+the[\s-]+(?:home|premise)|fib(?:er|re)\s+broadband\s+abs|fib(?:er|re)[\s-]+network\s+abs|fib(?:er|re)\s+abs|glasfaser|fibra\s+ottica)/i.test(low)) hits += 3;
  if (/(?:fib(?:er|re)\s+passings?|homes?\s+passed|premises?\s+passed|ending\s+passings?)/i.test(low)) hits += 2;
  if (/(?:fib(?:er|re)\s+subscribers?|broadband\s+subscribers?|active\s+subscribers?|penetration\s+(?:rate|%)|monthly\s+(?:arpu|churn))/i.test(low)) hits += 1;
  if (/(?:cost\s+per\s+passing|drop\s+capex|cost\s+per\s+drop|debt\s+per\s+passing|debt\s+per\s+subscriber)/i.test(low)) hits += 2;
  if (/(?:securitized\s+net\s+cash\s+flow|\bsncf\b|class\s+a[\s-]*2|anticipated\s+repayment\s+date|\bard\b|overbuilder\s+overlap)/i.test(low)) hits += 1;
  if (/(?:frontier\s+fib(?:er|re)|metronet|ziply|allo\s+fib(?:er|re)|brightspeed|cityfibre|deutsche\s+glasfaser|open\s+fib(?:er|re))/i.test(low)) hits += 2;
  return hasDirectFtth && hits >= 3;
}

interface ParsedFiberSchedule {
  currency: string;
  periodLabel: string;
  hasAnchor: boolean;
  metrics: {
    beginningPassings?: ExtractedMetric;
    newPassingsAdded?: ExtractedMetric;
    endingPassings?: ExtractedMetric;
    beginningSubscribers?: ExtractedMetric;
    grossSubscriberAdds?: ExtractedMetric;
    churnDisconnects?: ExtractedMetric;
    endingSubscribers?: ExtractedMetric;
    penetrationPct?: ExtractedMetric;
    monthlyChurnPct?: ExtractedMetric;
    monthlyArpu?: ExtractedMetric;
    residentialBroadbandRev?: ExtractedMetric;
    enterpriseWholesaleRev?: ExtractedMetric;
    totalFiberRevenue?: ExtractedMetric;
    networkOpex?: ExtractedMetric;
    sgaBillingExpense?: ExtractedMetric;
    fiberEbitda?: ExtractedMetric;
    ebitdaMarginPct?: ExtractedMetric;
    buildCapex?: ExtractedMetric;
    dropCapex?: ExtractedMetric;
    costPerPassing?: ExtractedMetric;
    costPerDrop?: ExtractedMetric;
    unleveredPaybackYrs?: ExtractedMetric;
    classA2SeniorNotes?: ExtractedMetric;
    classBMezzNotes?: ExtractedMetric;
    classCSubNotes?: ExtractedMetric;
    totalAbsDebt?: ExtractedMetric;
    unrestrictedCash?: ExtractedMetric;
    netAbsDebt?: ExtractedMetric;
    debtPerPassing?: ExtractedMetric;
    debtPerSubscriber?: ExtractedMetric;
    netLeverageX?: ExtractedMetric;
    securitizedNcf?: ExtractedMetric;
    annualDebtService?: ExtractedMetric;
    absDscr?: ExtractedMetric;
    interestReserveMonths?: ExtractedMetric;
    ardRemainingYrs?: ExtractedMetric;
  };
  markets: FiberMarketRow[];
  formulaErrors: FiberAbsCellRef[];
  staleCells: FiberAbsCellRef[];
  warnings: string[];
}

function classifyFiberMetricRow(
  rawLabel: string,
  val: number,
  isPctFmt: boolean,
  isAlreadyPctPoints: boolean,
  inlineSuffixScaled: boolean,
  effectiveScale: number,
  ref: FiberAbsCellRef,
  out: ParsedFiberSchedule["metrics"],
): boolean {
  const lbl = cleanLabel(rawLabel);
  const low = lbl.toLowerCase();
  const rowScaleHint = detectRowScaleHint(lbl);
  const moneyScale = inlineSuffixScaled ? 1 : (rowScaleHint ?? effectiveScale);
  const moneyVal = val * moneyScale;
  const unitMoneyVal = inlineSuffixScaled ? val : val * (rowScaleHint ?? 1);
  const countScaleHint = detectCountScaleHint(lbl);
  const countVal = inlineSuffixScaled ? val : val * (countScaleHint ?? 1);
  const labelHasPct = /%|(?:\b(?:pct|percent)\b)/i.test(low);
  const isCovenantOrLimit = /\b(?:min(?:imum)?|max(?:imum)?|covenant|floor|ceiling|trigger|threshold|limit|cap|requirement|cash\s+trap|rapid\s+amort(?:ization)?|target|sweep|trap)\b|[<>]/i.test(low);
  const isDeltaOrAux = /\b(?:growth|delta|change|yoy|qoq|expansion|pipeline|committed|projected|forecast)\b/i.test(low);

  const setIfEmpty = (key: keyof ParsedFiberSchedule["metrics"], v: number) => {
    if (out[key] === undefined) out[key] = { value: v, ref, rawLabel: lbl };
  };

  // RT188-03: Match Leverage Ratio (`Net Debt to Fiber EBITDA`) BEFORE `fiberEbitda` so it NEVER hijacks EBITDA!
  if (/(?:(?:abs\s+)?net\s+leverage|net\s+(?:abs\s+)?debt\s*(?:\/|to)\s*(?:run[\s-]+rate\s+|annual(?:ized)?\s+|fib(?:er|re)\s+|broadband\s+)?ebitda)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("netLeverageX", val);
    return true;
  }

  // 1. Passings & Subscribers (counts — never accidentally scaled by $M banner!)
  if (/(?:beginning|opening|prior)\s+(?:fib(?:er|re)\s+)?(?:passings?|homes?\s+passed|premises?\s+passed)/i.test(low) && !/(?:cost|debt|capex|\$|€|£)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("beginningPassings", countVal);
    return true;
  }
  if (/(?:new|added|incremental|net\s+new)\s+(?:fib(?:er|re)\s+)?(?:passings?|homes?\s+passed|premises?\s+passed)/i.test(low) && !/(?:cost|debt|capex|\$|€|£)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("newPassingsAdded", countVal);
    return true;
  }
  if (/(?:(?:ending|total|active|securitized)\s+)?(?:fib(?:er|re)\s+)?(?:passings?|homes?\s+passed|premises?\s+passed)/i.test(low) && !/(?:beginning|opening|prior|new|added|cost|debt|capex|per\s+passing|overbuild|overlap|avg|average|\$|€|£|%)/i.test(low) && !isCovenantOrLimit && !isDeltaOrAux) {
    setIfEmpty("endingPassings", countVal);
    return true;
  }
  if (/(?:beginning|opening|prior)\s+(?:fib(?:er|re)\s+|broadband\s+|active\s+)?subscribers?/i.test(low) && !/(?:cost|debt|rev|arpu|\$|€|£)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("beginningSubscribers", countVal);
    return true;
  }
  if (/(?:gross\s+(?:fib(?:er|re)\s+|broadband\s+)?(?:subscriber\s+)?add(?:ition)?s?|new\s+(?:fib(?:er|re)\s+)?subscribers?\s+added|gross\s+installs?)/i.test(low) && !/(?:cost|capex|\$|€|£|%)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("grossSubscriberAdds", countVal);
    return true;
  }
  if (/(?:churn\s+disconnects?|subscriber\s+(?:churn\s+)?disconnects?|disconnected\s+subscribers?)/i.test(low) && !/(?:%|pct|rate)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("churnDisconnects", countVal);
    return true;
  }
  if (/(?:(?:ending|total|active|securitized)\s+)?(?:fib(?:er|re)\s+|broadband\s+)?subscribers?/i.test(low) && !/(?:beginning|opening|prior|gross|add|disconnect|churn|cost|debt|per\s+sub|arpu|rev|avg|average|enterprise|voice|video|\$|€|£|%)/i.test(low) && !isCovenantOrLimit && !isDeltaOrAux) {
    setIfEmpty("endingSubscribers", countVal);
    return true;
  }
  if (/(?:(?:subscriber|fib(?:er|re)|ftth|fttp|broadband|network)\s+penetration|penetration\s+(?:rate|%)|take\s+rate)/i.test(low) && !isCovenantOrLimit && !isDeltaOrAux) {
    setIfEmpty("penetrationPct", normalizePct(val, isPctFmt, isAlreadyPctPoints, labelHasPct));
    return true;
  }
  if (/(?:monthly\s+(?:subscriber\s+|broadband\s+|fib(?:er|re)\s+)?churn|churn\s+rate\s*\(\s*%\s*\/?\s*mo)/i.test(low) && !isCovenantOrLimit && !isDeltaOrAux) {
    setIfEmpty("monthlyChurnPct", normalizeChurnPct(val, isPctFmt, isAlreadyPctPoints, labelHasPct));
    return true;
  }

  // 2. ARPU, Revenue Stack, EBITDA & Unit Economics (RT188-03 + RT188-08)
  if (/(?:(?:monthly\s+|blended\s+|residential\s+|fib(?:er|re)\s+|broadband\s+)?arpu)/i.test(low) && !/(?:annual|quarterly|enterprise|commercial|business|%)/i.test(low) && !isCovenantOrLimit && !isDeltaOrAux) {
    setIfEmpty("monthlyArpu", unitMoneyVal);
    return true;
  }
  if (/(?:residential\s+(?:fib(?:er|re)\s+|broadband\s+)?rev(?:enue)?|consumer\s+broadband\s+rev(?:enue)?)/i.test(low) && !/(?:%|share|mix)/i.test(low) && !isDeltaOrAux) {
    setIfEmpty("residentialBroadbandRev", moneyVal);
    return true;
  }
  if (/(?:enterprise(?:\s*(?:&|\/|and)\s*wholesale)?|wholesale(?:\s*(?:&|\/|and)\s*enterprise)?|commercial\s+fib(?:er|re))\s+rev(?:enue)?/i.test(low) && !/(?:%|share|mix)/i.test(low) && !isDeltaOrAux) {
    setIfEmpty("enterpriseWholesaleRev", moneyVal);
    return true;
  }
  if (/(?:total\s+(?:fib(?:er|re)|broadband|securitized)\s+rev(?:enue)?|annual(?:ized)?\s+(?:fib(?:er|re)|broadband)\s+rev(?:enue)?|total\s+revenue)/i.test(low) && !/(?:residential|enterprise|wholesale|%|margin)/i.test(low) && !isDeltaOrAux) {
    setIfEmpty("totalFiberRevenue", moneyVal);
    return true;
  }
  if (/(?:network\s+(?:opex|operating\s+expense|maintenance|cost)|direct\s+network\s+(?:opex|cost))/i.test(low) && !/(?:%|margin)/i.test(low)) {
    setIfEmpty("networkOpex", moneyVal);
    return true;
  }
  if (/(?:sg&a(?:\s*(?:&|\/|and)\s*billing)?|billing(?:\s*(?:&|\/|and)\s*sg&a)?|customer\s+(?:care|service)\s*(?:&|and)\s*sg&a|operating\s+sg&a)/i.test(low) && !/(?:%|margin)/i.test(low)) {
    setIfEmpty("sgaBillingExpense", moneyVal);
    return true;
  }
  if (/(?:(?:fib(?:er|re)|broadband|run[\s-]+rate|annual(?:ized)?|adjusted)\s+ebitda\s+margin|ebitda\s+margin)/i.test(low) && !isCovenantOrLimit && !isDeltaOrAux) {
    setIfEmpty("ebitdaMarginPct", normalizePct(val, isPctFmt, isAlreadyPctPoints, labelHasPct));
    return true;
  }
  if (/(?:(?:fib(?:er|re)|broadband|run[\s-]+rate|annual(?:ized)?|adjusted|securitized)\s+ebitda|^ebitda\b)/i.test(low) && !/(?:margin|%|debt\s*(?:\/|to)|leverage|multiple|per\s+(?:passing|sub)|x\b)/i.test(low) && !isCovenantOrLimit && !isDeltaOrAux) {
    setIfEmpty("fiberEbitda", moneyVal);
    return true;
  }
  if (/(?:build\s+capex|network\s+(?:build|construction)\s+capex|fib(?:er|re)\s+build\s+capex)/i.test(low) && !/(?:per\s+passing|\/passing|%)/i.test(low)) {
    setIfEmpty("buildCapex", moneyVal);
    return true;
  }
  if (/(?:drop\s+capex|install(?:ation)?\s+capex|connect(?:ion)?\s+capex|cpe\s*(?:&|and)\s*drop\s+capex)/i.test(low) && !/(?:per\s+(?:drop|sub|install)|\/drop|%)/i.test(low)) {
    setIfEmpty("dropCapex", moneyVal);
    return true;
  }
  if (/(?:(?:build\s+)?cost\s+per\s+(?:(?:fib(?:er|re)\s+)?passing|home\s+passed)|capex\s+per\s+passing|cost\s*\/\s*passing)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("costPerPassing", unitMoneyVal);
    return true;
  }
  if (/(?:(?:drop|install(?:ation)?|connect(?:ion)?)\s+cost\s+per\s+(?:sub(?:scriber)?|premise|drop|install|connected\s+premise)|cost\s+per\s+(?:drop|connected\s+premise|install))/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("costPerDrop", unitMoneyVal);
    return true;
  }
  if (/(?:unlevered\s+payback|unit\s+payback|cohort\s+payback)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("unleveredPaybackYrs", val);
    return true;
  }

  // 3. Fiber ABS Securitization Capital Structure, Leverage & DSCR (RT188-03: exclude interest/expense/service/amort/ard/reserve/prior/change!)
  const isTrancheAux = /(?:rate|coupon|%|spread|bps|dscr|ltv|interest|expense|debt\s+service|amort|maturity|ard|reserve|prior|change)/i.test(low);
  if (/(?:class\s+a[\s-]*2|senior\s+(?:abs\s+)?notes?)/i.test(low) && !isTrancheAux && !isCovenantOrLimit) {
    setIfEmpty("classA2SeniorNotes", moneyVal);
    return true;
  }
  if (/(?:class\s+b|mezz(?:anine)?\s+(?:abs\s+)?notes?)/i.test(low) && !isTrancheAux && !isCovenantOrLimit) {
    setIfEmpty("classBMezzNotes", moneyVal);
    return true;
  }
  if (/(?:class\s+c|sub(?:ordinated)?\s+(?:abs\s+)?notes?)/i.test(low) && !isTrancheAux && !isCovenantOrLimit) {
    setIfEmpty("classCSubNotes", moneyVal);
    return true;
  }
  if (/(?:total\s+(?:fib(?:er|re)\s+)?abs\s+debt|total\s+securitized\s+notes?|aggregate\s+abs\s+notes?|total\s+abs\s+notes?)/i.test(low) && !/(?:net\s+|per\s+|\/|leverage|service|dscr|%)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("totalAbsDebt", moneyVal);
    return true;
  }
  if (/(?:unrestricted\s+cash|cash\s*(?:&|and)\s*equivalents?|trust\s+cash\s+balance)/i.test(low) && !/(?:flow|reserve\s+months|%|ratio)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("unrestrictedCash", moneyVal);
    return true;
  }
  if (/(?:net\s+(?:fib(?:er|re)\s+)?abs\s+debt|net\s+securitized\s+debt)/i.test(low) && !/(?:\/|to\s+ebitda|leverage|x\b|%)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("netAbsDebt", moneyVal);
    return true;
  }
  if (/(?:(?:abs\s+)?debt\s+per\s+(?:fib(?:er|re)\s+)?passing|debt\s*\/\s*passing)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("debtPerPassing", unitMoneyVal);
    return true;
  }
  if (/(?:(?:abs\s+)?debt\s+per\s+(?:active\s+)?sub(?:scriber)?|debt\s*\/\s*sub(?:scriber)?)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("debtPerSubscriber", unitMoneyVal);
    return true;
  }
  if (/(?:securitized\s+net\s+cash\s+flow|\bsncf\b|net\s+cash\s+flow\s+available\s+for\s+debt\s+service)/i.test(low) && !/(?:%|margin|dscr)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("securitizedNcf", moneyVal);
    return true;
  }
  if (/(?:annual(?:ized)?\s+(?:abs\s+|total\s+)?debt\s+service|total\s+abs\s+debt\s+service|scheduled\s+debt\s+service)/i.test(low) && !/(?:coverage|dscr|ratio|reserve)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("annualDebtService", moneyVal);
    return true;
  }
  if (/(?:(?:fib(?:er|re)\s+)?abs\s+dscr|debt\s+service\s+coverage(?:\s+ratio)?|\bdscr\b)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("absDscr", val);
    return true;
  }
  if (/(?:interest\s+reserve\s+(?:runway|months?|coverage)|liquidity\s+reserve\s+months?)/i.test(low) && !isCovenantOrLimit && !/(?:\$|€|£|usd|eur|gbp)/i.test(low)) {
    setIfEmpty("interestReserveMonths", val);
    return true;
  }
  if (/(?:(?:remaining\s+)?(?:anticipated\s+repayment\s+date|ard)\s+(?:term|runway|years?|tenor)|years?\s+to\s+ard)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("ardRemainingYrs", val);
    return true;
  }

  return false;
}

function colNumToLetter(col: number): string {
  let n = col;
  let s = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function parseFiberWorkbook(wb: XlsxWorkbookModel, opts: FiberBroadbandAbsAuditOptions): ParsedFiberSchedule {
  const warnings: string[] = [];
  const metrics: ParsedFiberSchedule["metrics"] = {};
  const markets: FiberMarketRow[] = [];
  const formulaErrors: FiberAbsCellRef[] = [];
  const staleCells: FiberAbsCellRef[] = [];

  const corpusParts: string[] = [wb.fileName];
  for (const s of wb.sheets) {
    corpusParts.push(s.name);
    for (const c of s.cells.values()) {
      const v = c.evaluatedValue ?? c.cachedValue;
      if (typeof v === "string") corpusParts.push(v);
    }
  }
  const corpus = corpusParts.join(" | ");
  const hasAnchor = hasFiberAbsAnchor(corpus);
  const currency = (opts.currency && VALID_CURRENCIES.has(opts.currency.toUpperCase())
    ? opts.currency.toUpperCase()
    : detectCurrencyFromText(corpus)) ?? "USD";

  let periodLabel = "Current Reporting Period";
  const periodMatch = corpus.match(/\b((?:Q[1-4]\s*20\d{2})|(?:FY\s*20\d{2})|(?:20\d{2}[-/]\d{2}[-/]\d{2})|(?:(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s+\d{1,2},?\s+20\d{2}))\b/i);
  if (periodMatch) periodLabel = periodMatch[1]!;

  for (const sheet of wb.sheets) {
    if (sheet.hidden) continue;
    for (const cell of sheet.cells.values()) {
      if (cell.rawType === "error" || cell.staleCheckStatus === "EVAL_ERROR") {
        formulaErrors.push({ sheet: sheet.name, address: cell.address, label: cell.rowLabel });
      } else if (cell.staleCheckStatus === "STALE_CACHE") {
        staleCells.push({ sheet: sheet.name, address: cell.address, label: cell.rowLabel });
      }
    }
  }

  let capturedPrimaryMarketTable = false;
  for (const sheet of wb.sheets) {
    if (sheet.hidden) continue;
    let sheetScale = 1;
    // RT188-10: Allow banner rows that pair a text title with a numeric year cell (e.g. `["FTTH ABS ($M)", 2026]`)!
    const isBannerLikeRow = (rCells: XlsxCellModel[]) =>
      rCells.length > 0 &&
      rCells.some((c) => typeof (c.evaluatedValue ?? c.cachedValue) === "string") &&
      rCells.every((c) => {
        const v = c.evaluatedValue ?? c.cachedValue;
        return typeof v === "string" || (typeof v === "number" && Number.isInteger(v) && v >= 1990 && v <= 2100);
      });
    const topTexts: string[] = [sheet.name];
    for (let r = 1; r <= Math.min(5, sheet.rowCount); r++) {
      const rCells: XlsxCellModel[] = [];
      for (let c = 1; c <= Math.min(8, sheet.colCount); c++) {
        const cell = sheet.cells.get(`${colNumToLetter(c)}${r}`);
        if (cell && cell.rawType !== "empty") rCells.push(cell);
      }
      if (isBannerLikeRow(rCells)) {
        for (const c of rCells) {
          const v = c.evaluatedValue ?? c.cachedValue;
          if (typeof v === "string") topTexts.push(v);
        }
      }
    }
    const detectedTopScale = detectBannerScaleFromText(topTexts.join(" "));
    if (detectedTopScale !== undefined) sheetScale = detectedTopScale;

    let currentSectionScale = sheetScale;
    let inMarketTable = false;
    let mktCols: { name: number; passings?: number; subs?: number; pen?: number; share?: number; overlap?: number; penHasPct?: boolean; shareHasPct?: boolean; ovHasPct?: boolean } | null = null;
    let mktPassScale = 1;
    let mktSubScale = 1;
    const sheetMarkets: FiberMarketRow[] = [];

    for (let r = 1; r <= sheet.rowCount; r++) {
      const rowCells: XlsxCellModel[] = [];
      for (let c = 1; c <= sheet.colCount; c++) {
        const cell = sheet.cells.get(`${colNumToLetter(c)}${r}`);
        if (cell && cell.rawType !== "empty") rowCells.push(cell);
      }
      if (rowCells.length === 0) {
        if (inMarketTable) {
          inMarketTable = false;
          mktCols = null;
        }
        continue;
      }

      const rowText = rowCells
        .map((c) => {
          const v = c.evaluatedValue ?? c.cachedValue;
          return typeof v === "string" ? v : "";
        })
        .join(" ")
        .trim();
      const allTextRow = rowCells.every((c) => typeof (c.evaluatedValue ?? c.cachedValue) === "string");

      if (isBannerLikeRow(rowCells)) {
        const secScale = detectBannerScaleFromText(rowText);
        if (secScale !== undefined) currentSectionScale = secScale;
      }

      const looksLikeMarketHeader =
        allTextRow &&
        rowCells.length >= 2 &&
        /(?:market|msa|region|footprint|city|metro)/i.test(rowText) &&
        /(?:passings?|homes?\s+passed|subscribers?|penetration|share|%|overlap|overbuild)/i.test(rowText) &&
        !/\b(?:limit|cap|covenant|max(?:imum)?|min(?:imum)?)\b/i.test(rowText);

      if (looksLikeMarketHeader) {
        const mapped: { name: number; passings?: number; subs?: number; pen?: number; share?: number; overlap?: number; penHasPct?: boolean; shareHasPct?: boolean; ovHasPct?: boolean } = { name: rowCells[0]!.col };
        mktPassScale = 1;
        mktSubScale = 1;
        for (const c of rowCells) {
          const txt = cleanLabel(String(c.evaluatedValue ?? c.cachedValue ?? "")).toLowerCase();
          if (/(?:market|msa|region|footprint|city|metro)/i.test(txt) && !/(?:share|%|passings?|subs|overlap)/i.test(txt)) {
            mapped.name = c.col;
          } else if (/(?:overbuild|overlap|competitor)/i.test(txt)) {
            mapped.overlap = c.col;
            mapped.ovHasPct = /%|pct|percent/i.test(txt);
          } else if (/(?:penetration|take\s+rate)/i.test(txt)) {
            mapped.pen = c.col;
            mapped.penHasPct = /%|pct|percent/i.test(txt);
          } else if (/(?:passings?|homes?\s+passed|premises?)/i.test(txt) && !/(?:share|%)/i.test(txt)) {
            mapped.passings = c.col;
            mktPassScale = detectCountScaleHint(txt) ?? 1;
          } else if (/(?:subscribers?|subs\b)/i.test(txt) && !/(?:share|%)/i.test(txt)) {
            mapped.subs = c.col;
            mktSubScale = detectCountScaleHint(txt) ?? 1;
          } else if (/(?:share|mix|%|pct|weight|concentration)/i.test(txt) && !/(?:penetration|overlap|overbuild|churn)/i.test(txt)) {
            mapped.share = c.col;
            mapped.shareHasPct = /%|pct|percent/i.test(txt);
          }
        }
        inMarketTable = true;
        mktCols = mapped;
        continue;
      }

      if (inMarketTable && mktCols) {
        const nameCell = sheet.cells.get(`${colNumToLetter(mktCols.name)}${r}`);
        const nameStr = cleanLabel(String(nameCell?.evaluatedValue ?? nameCell?.cachedValue ?? ""));
        if (!nameStr || /^(?:total|subtotal|sum|all\s+markets|all\s+msas|footprint\s+total|aggregate|weighted\s+average|grand\s+total)\b/i.test(nameStr)) {
          inMarketTable = false;
          mktCols = null;
          continue;
        }
        const refs: FiberAbsCellRef[] = [];
        if (nameCell) refs.push({ sheet: sheet.name, address: nameCell.address, label: nameStr });
        let passings: number | undefined;
        let subscribers: number | undefined;
        let penetrationPct: number | undefined;
        let sharePct: number | undefined;
        let overbuilderOverlapPct: number | undefined;

        if (mktCols.passings !== undefined) {
          const pc = sheet.cells.get(`${colNumToLetter(mktCols.passings)}${r}`);
          if (pc) {
            const p = parseCellNumeric(pc);
            if (p) {
              passings = p.inlineSuffixScaled ? p.value : p.value * mktPassScale;
              refs.push({ sheet: sheet.name, address: pc.address, label: `${nameStr} Passings` });
            }
          }
        }
        if (mktCols.subs !== undefined) {
          const sc = sheet.cells.get(`${colNumToLetter(mktCols.subs)}${r}`);
          if (sc) {
            const p = parseCellNumeric(sc);
            if (p) {
              subscribers = p.inlineSuffixScaled ? p.value : p.value * mktSubScale;
              refs.push({ sheet: sheet.name, address: sc.address, label: `${nameStr} Subscribers` });
            }
          }
        }
        if (mktCols.pen !== undefined) {
          const pnc = sheet.cells.get(`${colNumToLetter(mktCols.pen)}${r}`);
          if (pnc) {
            const p = parseCellNumeric(pnc);
            if (p) penetrationPct = normalizePct(p.value, p.isPercentFmt, p.isAlreadyPctPoints, mktCols.penHasPct);
          }
        }
        if (mktCols.share !== undefined) {
          const shc = sheet.cells.get(`${colNumToLetter(mktCols.share)}${r}`);
          if (shc) {
            const p = parseCellNumeric(shc);
            if (p) {
              sharePct = normalizePct(p.value, p.isPercentFmt, p.isAlreadyPctPoints, mktCols.shareHasPct);
              refs.push({ sheet: sheet.name, address: shc.address, label: `${nameStr} Share` });
            }
          }
        }
        if (mktCols.overlap !== undefined) {
          const ovc = sheet.cells.get(`${colNumToLetter(mktCols.overlap)}${r}`);
          if (ovc) {
            const p = parseCellNumeric(ovc);
            if (p) overbuilderOverlapPct = normalizePct(p.value, p.isPercentFmt, p.isAlreadyPctPoints, mktCols.ovHasPct);
          }
        }
        if (passings !== undefined || subscribers !== undefined || sharePct !== undefined) {
          sheetMarkets.push({
            market: nameStr,
            marketGroup: normalizeMarketGroup(nameStr) || nameStr.toLowerCase(),
            passings,
            subscribers,
            penetrationPct,
            sharePct,
            overbuilderOverlapPct,
            refs,
          });
        }
        continue;
      }

      const firstTextCell = rowCells.find((c) => typeof (c.evaluatedValue ?? c.cachedValue) === "string" && cleanLabel(String(c.evaluatedValue ?? c.cachedValue)).length > 0);
      if (!firstTextCell) continue;
      const label = cleanLabel(String(firstTextCell.evaluatedValue ?? firstTextCell.cachedValue));
      const numCell = rowCells.find((c) => c.col > firstTextCell.col && parseCellNumeric(c) !== undefined);
      if (!numCell) continue;
      const parsed = parseCellNumeric(numCell);
      if (!parsed) continue;
      const colHeader = sheet.headersByCol.get(numCell.col) ?? "";
      const colHeaderScale = detectRowScaleHint(colHeader) ?? detectBannerScaleFromText(colHeader);
      const effectiveScale = colHeaderScale ?? currentSectionScale;
      classifyFiberMetricRow(
        label,
        parsed.value,
        parsed.isPercentFmt,
        parsed.isAlreadyPctPoints,
        parsed.inlineSuffixScaled,
        effectiveScale,
        { sheet: sheet.name, address: numCell.address, label },
        metrics,
      );
    }

    // RT188-09: Keep primary MSA table only so Summary + Detail multi-sheet duplicates never double-count to 200%!
    if (sheetMarkets.length > 0) {
      if (!capturedPrimaryMarketTable) {
        markets.push(...sheetMarkets);
        capturedPrimaryMarketTable = true;
      } else {
        warnings.push(`Ignored secondary MSA/market table on sheet "${sheet.name}" (${sheetMarkets.length} rows) to avoid double-counting primary MSA schedule.`);
      }
    }
  }

  return { currency, periodLabel, hasAnchor, metrics, markets, formulaErrors, staleCells, warnings };
}

function parseFiberPdf(pdf: PdfExtractionResult, opts: FiberBroadbandAbsAuditOptions): ParsedFiberSchedule {
  const warnings: string[] = [];
  const metrics: ParsedFiberSchedule["metrics"] = {};
  const markets: FiberMarketRow[] = [];

  const corpusParts: string[] = [pdf.fileName];
  for (const t of pdf.tables) {
    corpusParts.push(t.title, t.bannerText ?? "", ...t.headers);
    for (const r of t.rows) corpusParts.push(r.label);
  }
  for (const c of pdf.narrativeClaims) corpusParts.push(c.label, c.contextSnippet);
  const corpus = corpusParts.join(" | ");
  const hasAnchor = hasFiberAbsAnchor(corpus);
  const currency = (opts.currency && VALID_CURRENCIES.has(opts.currency.toUpperCase())
    ? opts.currency.toUpperCase()
    : detectCurrencyFromText(corpus)) ?? "USD";

  let periodLabel = "Current Reporting Period";
  const periodMatch = corpus.match(/\b((?:Q[1-4]\s*20\d{2})|(?:FY\s*20\d{2})|(?:20\d{2}[-/]\d{2}[-/]\d{2}))\b/i);
  if (periodMatch) periodLabel = periodMatch[1]!;

  for (const table of pdf.tables) {
    const headerStr = `${table.title} ${table.bannerText ?? ""} ${table.headers.join(" ")}`;
    const explicitBanner = table.bannerScale !== undefined ? Number(table.bannerScale) : (detectBannerScaleFromText(headerStr) ?? 1);
    const isMarketTable =
      /(?:market|msa|region|footprint)/i.test(headerStr) &&
      /(?:passings?|homes?\s+passed|subscribers?|share|%|overlap)/i.test(headerStr);

    if (isMarketTable) {
      const headersLow = table.headers.map((h) => h.toLowerCase());
      const hasLeadingLabelCol =
        headersLow.length > 0 &&
        /(?:market|msa|region|footprint|city|metro|name)/i.test(headersLow[0]!) &&
        !/(?:passings?|subs|share|%|overlap)/i.test(headersLow[0]!);
      const numHeaders = hasLeadingLabelCol ? headersLow.slice(1) : headersLow;
      const passIdx = numHeaders.findIndex((h) => /(?:passings?|homes?\s+passed|premises?)/i.test(h) && !/%|share/i.test(h));
      const subIdx = numHeaders.findIndex((h) => /(?:subscribers?|subs\b)/i.test(h) && !/%|share/i.test(h));
      const penIdx = numHeaders.findIndex((h) => /(?:penetration|take\s+rate)/i.test(h));
      const shareIdx = numHeaders.findIndex((h) => /(?:share|mix|%|pct|weight)/i.test(h) && !/(?:penetration|overlap|overbuild)/i.test(h));
      const ovIdx = numHeaders.findIndex((h) => /(?:overbuild|overlap|competitor)/i.test(h));
      const passScale = passIdx >= 0 ? (detectCountScaleHint(numHeaders[passIdx]!) ?? 1) : 1;
      const subScale = subIdx >= 0 ? (detectCountScaleHint(numHeaders[subIdx]!) ?? 1) : 1;
      const penHasPct = penIdx >= 0 ? /%|pct|percent/i.test(numHeaders[penIdx]!) : false;
      const shareHasPct = shareIdx >= 0 ? /%|pct|percent/i.test(numHeaders[shareIdx]!) : false;
      const ovHasPct = ovIdx >= 0 ? /%|pct|percent/i.test(numHeaders[ovIdx]!) : false;

      for (const row of table.rows) {
        const lbl = cleanLabel(row.label);
        if (!lbl || /^(?:total|subtotal|sum|all\s+markets|all\s+msas|footprint\s+total|aggregate)\b/i.test(lbl)) continue;
        const getValAt = (idx: number, undoBannerScale = false) => {
          if (idx < 0) return undefined;
          const c = row.cells.find((x) => x.colIndex === idx);
          // RT188-07: Skip zero-dash placeholder cells ("—") & strip spurious banner appliedScale on count/rate columns!
          if (!c || c.parsed.isZeroDash) return undefined;
          let val = Number(c.parsed.valueMicro) / 1e6;
          const hasInlineSuffix = c.scaleSource === "suffix" && c.parsed.scaleMultiplier > 1n;
          if (undoBannerScale && !hasInlineSuffix && c.scaleSource === "banner" && c.appliedScale > 1n) {
            val = val / Number(c.appliedScale);
          }
          return {
            val,
            isAlreadyPct: c.parsed.isPercent,
            inlineSuffixScaled: hasInlineSuffix,
          };
        };
        const p = getValAt(passIdx, true);
        const s = getValAt(subIdx, true);
        const pn = getValAt(penIdx, true);
        const sh = getValAt(shareIdx, true);
        const ov = getValAt(ovIdx, true);
        const passings = p ? (p.inlineSuffixScaled ? p.val : p.val * passScale) : undefined;
        const subscribers = s ? (s.inlineSuffixScaled ? s.val : s.val * subScale) : undefined;
        const sharePct = sh ? normalizePct(sh.val, false, sh.isAlreadyPct, shareHasPct) : undefined;
        if (passings !== undefined || subscribers !== undefined || sharePct !== undefined) {
          markets.push({
            market: lbl,
            marketGroup: normalizeMarketGroup(lbl) || lbl.toLowerCase(),
            passings,
            subscribers,
            penetrationPct: pn ? normalizePct(pn.val, false, pn.isAlreadyPct, penHasPct) : undefined,
            sharePct,
            overbuilderOverlapPct: ov ? normalizePct(ov.val, false, ov.isAlreadyPct, ovHasPct) : undefined,
            refs: [{ sheet: `PDF p.${table.page}`, address: `R${row.rowIndex}`, label: lbl }],
          });
        }
      }
      continue;
    }

    const isNonBannerRow = (l: string) =>
      /(?:passings?|homes?\s+passed|premises?\s+passed|subscribers?|penetration|churn|arpu|per\s+(?:passing|home\s+passed|drop|sub|install|premise)|dscr|leverage|payback|reserve\s+(?:runway|months?)|ard\s+(?:term|runway|years?)|margin)/i.test(l);

    for (const row of table.rows) {
      const lbl = cleanLabel(row.label);
      if (!lbl || row.cells.length === 0) continue;
      // RT188-07: Pick first non-zero-dash numeric cell & undo spurious banner scaling on count/rate/unit rows!
      const cell = row.cells.find((c) => !c.parsed.isZeroDash);
      if (!cell) continue;
      let rawNum = Number(cell.parsed.valueMicro) / 1e6;
      if (!Number.isFinite(rawNum)) continue;
      const hasInlineSuffix = cell.scaleSource === "suffix" && cell.parsed.scaleMultiplier > 1n;
      const undoBanner = isNonBannerRow(lbl) && !hasInlineSuffix && cell.scaleSource === "banner" && cell.appliedScale > 1n;
      if (undoBanner) {
        rawNum = rawNum / Number(cell.appliedScale);
      }
      const alreadyScaled = undoBanner ? false : (cell.parsed.scaleMultiplier > 1n || cell.appliedScale > 1n);
      const scale = alreadyScaled ? 1 : explicitBanner;
      classifyFiberMetricRow(
        lbl,
        rawNum,
        false,
        cell.parsed.isPercent,
        alreadyScaled,
        scale,
        { sheet: `PDF p.${table.page}`, address: `R${row.rowIndex}`, label: lbl },
        metrics,
      );
    }
  }

  for (const claim of pdf.narrativeClaims) {
    const rawNum = Number(claim.parsed.valueMicro) / 1e6;
    if (!Number.isFinite(rawNum)) continue;
    classifyFiberMetricRow(
      claim.label,
      rawNum,
      false,
      claim.parsed.isPercent,
      claim.parsed.scaleMultiplier > 1n,
      1,
      { sheet: `PDF p.${claim.page}`, address: claim.id, label: claim.label },
      metrics,
    );
  }

  return { currency, periodLabel, hasAnchor, metrics, markets, formulaErrors: [], staleCells: [], warnings };
}

export function auditFiberBroadbandAbs(
  source: XlsxWorkbookModel | PdfExtractionResult,
  opts: FiberBroadbandAbsAuditOptions = {},
): FiberBroadbandAbsAuditReport {
  const isPdf = "tables" in source;
  const parsed = isPdf ? parseFiberPdf(source, opts) : parseFiberWorkbook(source, opts);
  const ccy = parsed.currency;
  const warnings = [...parsed.warnings];
  const checks: FiberAbsCheck[] = [];

  const isBenchmarkCcy = ccy === "USD" || ccy === "EUR" || ccy === "GBP";
  const minPenetrationPct = opts.minPenetrationPct ?? 32.0;
  const maxMonthlyChurnPct = opts.maxMonthlyChurnPct ?? 1.5;
  const minEbitdaMarginPct = opts.minEbitdaMarginPct ?? 45.0;
  const maxCostPerPassing = opts.maxCostPerPassing ?? (isBenchmarkCcy ? 1200 : undefined);
  const maxCostPerDrop = opts.maxCostPerDrop ?? (isBenchmarkCcy ? 900 : undefined);
  const maxPaybackYrs = opts.maxPaybackYrs ?? 7.0;
  const maxDebtPerPassing = opts.maxDebtPerPassing ?? (isBenchmarkCcy ? 1500 : undefined);
  const maxDebtPerSub = opts.maxDebtPerSub ?? (isBenchmarkCcy ? 4500 : undefined);
  const maxNetLeverageX = opts.maxNetLeverageX ?? 7.0;
  const minAbsDscr = opts.minAbsDscr ?? 1.85;
  const minInterestReserveMos = opts.minInterestReserveMos ?? 3.0;
  const minArdYrs = opts.minArdYrs ?? 2.0;
  const maxMarketSharePct = opts.maxMarketSharePct ?? 35.0;
  const maxOverbuilderPct = opts.maxOverbuilderPct ?? 40.0;
  const materiality = opts.materiality !== undefined ? opts.materiality : 10_000;
  const tol = (base: number) =>
    materiality === 0 ? Math.max(1e-6, Math.abs(base) * 1e-12) : Math.max(materiality, Math.abs(base) * 1e-6);

  const m = parsed.metrics;
  const extractedCount = Object.values(m).filter((x) => x !== undefined).length;
  if (!parsed.hasAnchor || (extractedCount < 3 && parsed.formulaErrors.length === 0)) {
    return {
      engineVersion: CROSSFOOT_VERSION,
      sourceName: source.fileName,
      sourceKind: isPdf ? "PDF" : "XLSX",
      currency: ccy,
      periodLabel: parsed.periodLabel,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      watchCount: 0,
      failCount: 0,
      metrics: { fiberScore: 0, fiberGrade: "F" },
      markets: [],
      checks: [],
      warnings: ["No institutional Fiber-to-the-Home (FTTH) Broadband or Fiber-Network ABS schedule detected."],
      summary: "INCOMPLETE — Source does not contain an institutional FTTH Broadband / Fiber ABS credit schedule.",
    };
  }

  // ── FTTH-ERR: Fail-Closed Formula Error & Stale Cache Gate ──
  if (parsed.formulaErrors.length > 0 || parsed.staleCells.length > 0) {
    const errCount = parsed.formulaErrors.length;
    const staleCount = parsed.staleCells.length;
    checks.push({
      id: "FTTH-ERR",
      category: "Formula & Integrity Gate",
      title: "Fail-Closed Formula Error & Stale Cache Integrity Gate",
      status: errCount > 0 ? "FAIL" : "WATCH",
      expected: "0 formula errors, 0 stale cached cells",
      actual: `${errCount} formula error(s), ${staleCount} stale cell(s)`,
      detail:
        errCount > 0
          ? `Detected ${errCount} Excel formula error cell(s) (${parsed.formulaErrors.slice(0, 4).map((r) => `${r.sheet}!${r.address}`).join(", ")}) — Fiber ABS audit fails closed.`
          : `Detected ${staleCount} stale cached formula cell(s).`,
      refs: [...parsed.formulaErrors, ...parsed.staleCells].slice(0, 6),
    });
  }

  // ── FTTH-NEG: Physical & Financial Non-Negativity / Bounds Gate ──
  const negViolations: string[] = [];
  const negRefs: FiberAbsCellRef[] = [];
  const checkNonNeg = (em: ExtractedMetric | undefined, name: string) => {
    if (em && em.value < 0) {
      negViolations.push(`${name} = ${em.value}`);
      negRefs.push(em.ref);
    }
  };
  checkNonNeg(m.beginningPassings, "Beginning Passings");
  checkNonNeg(m.newPassingsAdded, "New Passings");
  checkNonNeg(m.endingPassings, "Ending Passings");
  checkNonNeg(m.beginningSubscribers, "Beginning Subscribers");
  checkNonNeg(m.grossSubscriberAdds, "Gross Subscriber Adds");
  checkNonNeg(m.endingSubscribers, "Ending Subscribers");
  checkNonNeg(m.monthlyArpu, "Monthly ARPU");
  checkNonNeg(m.residentialBroadbandRev, "Residential Broadband Revenue");
  checkNonNeg(m.enterpriseWholesaleRev, "Enterprise/Wholesale Revenue");
  checkNonNeg(m.totalFiberRevenue, "Total Fiber Revenue");
  checkNonNeg(m.fiberEbitda, "Fiber EBITDA");
  checkNonNeg(m.buildCapex, "Build CapEx");
  checkNonNeg(m.dropCapex, "Drop CapEx");
  checkNonNeg(m.costPerPassing, "Cost / Passing");
  checkNonNeg(m.costPerDrop, "Cost / Drop");
  checkNonNeg(m.unleveredPaybackYrs, "Unlevered Payback (yrs)");
  checkNonNeg(m.classA2SeniorNotes, "Class A-2 Notes");
  checkNonNeg(m.classBMezzNotes, "Class B Notes");
  checkNonNeg(m.classCSubNotes, "Class C Notes");
  checkNonNeg(m.totalAbsDebt, "Total ABS Debt");
  checkNonNeg(m.unrestrictedCash, "Unrestricted Cash");
  checkNonNeg(m.netAbsDebt, "Net ABS Debt");
  checkNonNeg(m.debtPerPassing, "Debt / Passing");
  checkNonNeg(m.debtPerSubscriber, "Debt / Subscriber");
  checkNonNeg(m.netLeverageX, "Net Leverage");
  checkNonNeg(m.securitizedNcf, "Securitized Net Cash Flow");
  checkNonNeg(m.annualDebtService, "Annual Debt Service");
  checkNonNeg(m.absDscr, "ABS DSCR");
  checkNonNeg(m.interestReserveMonths, "Interest Reserve Months");
  checkNonNeg(m.ardRemainingYrs, "Remaining ARD Term");
  if (m.endingPassings && m.endingSubscribers && m.endingSubscribers.value > m.endingPassings.value) {
    negViolations.push(`Subscribers (${m.endingSubscribers.value}) > Passings (${m.endingPassings.value})`);
    negRefs.push(m.endingSubscribers.ref, m.endingPassings.ref);
  }
  if (m.penetrationPct && (m.penetrationPct.value < 0 || m.penetrationPct.value > 100)) {
    negViolations.push(`Penetration ${m.penetrationPct.value}% outside [0, 100%]`);
    negRefs.push(m.penetrationPct.ref);
  }
  if (m.monthlyChurnPct && (m.monthlyChurnPct.value < 0 || m.monthlyChurnPct.value > 50)) {
    negViolations.push(`Monthly Churn ${m.monthlyChurnPct.value}% outside [0, 50%]`);
    negRefs.push(m.monthlyChurnPct.ref);
  }
  for (const mk of parsed.markets) {
    if ((mk.passings !== undefined && mk.passings < 0) || (mk.subscribers !== undefined && mk.subscribers < 0)) {
      negViolations.push(`Market ${mk.market} negative passings/subscribers`);
      if (mk.refs[0]) negRefs.push(mk.refs[0]);
    }
    if (mk.passings !== undefined && mk.subscribers !== undefined && mk.subscribers > mk.passings) {
      negViolations.push(`Market ${mk.market} Subscribers (${mk.subscribers}) > Passings (${mk.passings})`);
      if (mk.refs[0]) negRefs.push(mk.refs[0]);
    }
    if (mk.overbuilderOverlapPct !== undefined && (mk.overbuilderOverlapPct < 0 || mk.overbuilderOverlapPct > 100)) {
      negViolations.push(`Market ${mk.market} Overbuilder Overlap ${mk.overbuilderOverlapPct}% outside [0, 100%]`);
      if (mk.refs[0]) negRefs.push(mk.refs[0]);
    }
    if (mk.penetrationPct !== undefined && (mk.penetrationPct < 0 || mk.penetrationPct > 100)) {
      negViolations.push(`Market ${mk.market} Penetration ${mk.penetrationPct}% outside [0, 100%]`);
      if (mk.refs[0]) negRefs.push(mk.refs[0]);
    }
    if (mk.sharePct !== undefined && (mk.sharePct < 0 || mk.sharePct > 100)) {
      negViolations.push(`Market ${mk.market} Share ${mk.sharePct}% outside [0, 100%]`);
      if (mk.refs[0]) negRefs.push(mk.refs[0]);
    }
  }
  if (negViolations.length > 0) {
    checks.push({
      id: "FTTH-NEG",
      category: "Formula & Integrity Gate",
      title: "Physical & Credit Bounds Integrity Gate",
      status: "FAIL",
      expected: "Valid non-negative counts, balances & Subs <= Passings",
      actual: negViolations.slice(0, 3).join("; "),
      detail: `Impossible negative or out-of-range Fiber ABS figures detected: ${negViolations.join("; ")}.`,
      refs: negRefs.slice(0, 6),
    });
  }

  // ── Category 1: Network Build, Penetration & Churn ──
  const effPassings = m.endingPassings?.value;
  const effSubs = m.endingSubscribers?.value;
  const computedPen = effPassings && effPassings > 0 && effSubs !== undefined ? (effSubs / effPassings) * 100 : m.penetrationPct?.value;
  if (computedPen !== undefined) {
    const tieBroken =
      effPassings && effPassings > 0 && effSubs !== undefined && m.penetrationPct
        ? Math.abs((effSubs / effPassings) * 100 - m.penetrationPct.value) > 0.25
        : false;
    const hardFloor = Math.min(15.0, minPenetrationPct);
    const status: FiberAbsCheckStatus =
      tieBroken || computedPen < hardFloor ? "FAIL" : computedPen < minPenetrationPct ? "WATCH" : "PASS";
    const refs: FiberAbsCellRef[] = [];
    if (m.penetrationPct) refs.push(m.penetrationPct.ref);
    if (m.endingSubscribers) refs.push(m.endingSubscribers.ref);
    if (m.endingPassings) refs.push(m.endingPassings.ref);
    checks.push({
      id: "FTTH-01A",
      category: "Network Build, Penetration & Churn",
      title: `FTTH Subscriber Penetration Tie & Maturity Floor (>= ${fmtPct(minPenetrationPct, 1)})`,
      status,
      expected: effPassings && effSubs !== undefined ? `${fmtPct((effSubs / effPassings) * 100)} (>= ${fmtPct(minPenetrationPct, 1)})` : `>= ${fmtPct(minPenetrationPct, 1)}`,
      actual: fmtPct(m.penetrationPct?.value ?? computedPen),
      detail: tieBroken
        ? `Reported Penetration (${fmtPct(m.penetrationPct!.value)}) diverges from Subscribers / Passings (${fmtPct(computedPen)}).`
        : status === "PASS"
          ? `Fiber penetration (${fmtPct(computedPen)}) meets institutional securitization maturity floor (>= ${fmtPct(minPenetrationPct, 1)}).`
          : `Fiber penetration (${fmtPct(computedPen)}) is below maturity benchmark (${fmtPct(minPenetrationPct, 1)}), elevating lease-up execution risk.`,
      refs,
    });
  }

  if (m.beginningPassings && m.newPassingsAdded && m.endingPassings) {
    const expected = m.beginningPassings.value + m.newPassingsAdded.value;
    const actual = m.endingPassings.value;
    const delta = actual - expected;
    const ok = Math.abs(delta) <= Math.max(1, Math.abs(expected) * 1e-6);
    checks.push({
      id: "FTTH-01B",
      category: "Network Build, Penetration & Churn",
      title: "Fiber Passings Rollforward (Beginning + New Homes Passed = Ending)",
      status: ok ? "PASS" : "FAIL",
      expected: fmtCount(expected),
      actual: fmtCount(actual),
      delta: fmtCount(delta),
      detail: ok
        ? `Ending Fiber Passings (${fmtCount(actual)}) reconciles exactly to Beginning (${fmtCount(m.beginningPassings.value)}) + New Build (${fmtCount(m.newPassingsAdded.value)}).`
        : `Ending Fiber Passings (${fmtCount(actual)}) breaks rollforward (${fmtCount(expected)}) by ${fmtCount(delta)}.`,
      refs: [m.endingPassings.ref, m.beginningPassings.ref, m.newPassingsAdded.ref],
    });
  }

  if (m.beginningSubscribers && m.grossSubscriberAdds && m.churnDisconnects && m.endingSubscribers) {
    if (m.churnDisconnects.value < 0) {
      warnings.push(`Churn Disconnects (${fmtCount(m.churnDisconnects.value)}) reported as negative outflow; normalized to magnitude for rollforward.`);
    }
    const churnMag = Math.abs(m.churnDisconnects.value);
    const expected = m.beginningSubscribers.value + m.grossSubscriberAdds.value - churnMag;
    const actual = m.endingSubscribers.value;
    const delta = actual - expected;
    const ok = Math.abs(delta) <= Math.max(1, Math.abs(expected) * 1e-6);
    checks.push({
      id: "FTTH-01C",
      category: "Network Build, Penetration & Churn",
      title: "Net Subscriber Additions Rollforward (Beg + Gross Adds − Churn Disconnects = End)",
      status: ok ? "PASS" : "FAIL",
      expected: fmtCount(expected),
      actual: fmtCount(actual),
      delta: fmtCount(delta),
      detail: ok
        ? `Ending Subscribers (${fmtCount(actual)}) ties exactly to Beg (${fmtCount(m.beginningSubscribers.value)}) + Adds (${fmtCount(m.grossSubscriberAdds.value)}) − Churn (${fmtCount(churnMag)}).`
        : `Ending Subscribers (${fmtCount(actual)}) breaks rollforward (${fmtCount(expected)}) by ${fmtCount(delta)}.`,
      refs: [m.endingSubscribers.ref, m.beginningSubscribers.ref, m.grossSubscriberAdds.ref, m.churnDisconnects.ref],
    });
  }

  if (m.monthlyChurnPct) {
    const ch = m.monthlyChurnPct.value;
    const hardCap = Math.max(2.5, maxMonthlyChurnPct + 1.0);
    const status: FiberAbsCheckStatus = ch > hardCap ? "FAIL" : ch > maxMonthlyChurnPct ? "WATCH" : "PASS";
    checks.push({
      id: "FTTH-01D",
      category: "Network Build, Penetration & Churn",
      title: `Monthly Broadband Subscriber Churn Ceiling (<= ${fmtPct(maxMonthlyChurnPct)}/mo)`,
      status,
      expected: `<= ${fmtPct(maxMonthlyChurnPct)}/mo`,
      actual: `${fmtPct(ch)}/mo`,
      detail:
        status === "PASS"
          ? `Monthly churn (${fmtPct(ch)}/mo) reflects sticky gigabit fiber retention (<= ${fmtPct(maxMonthlyChurnPct)}/mo).`
          : `Elevated monthly churn (${fmtPct(ch)}/mo) breaches fiber ABS stability threshold (${fmtPct(maxMonthlyChurnPct)}/mo).`,
      refs: [m.monthlyChurnPct.ref],
    });
  }

  // ── Category 2: ARPU, Revenue Stack, EBITDA & Unit Economics ──
  // RT188-02: Tie Residential Broadband Revenue (= Subs × ARPU × 12) AND Total Fiber Revenue (= Res + Enterprise/Wholesale)!
  if (effSubs !== undefined && m.monthlyArpu && (m.totalFiberRevenue || m.residentialBroadbandRev)) {
    const resImplied = effSubs * m.monthlyArpu.value * 12;
    const entRev = m.enterpriseWholesaleRev?.value ?? 0;
    const resTieBroken =
      m.residentialBroadbandRev !== undefined &&
      Math.abs(m.residentialBroadbandRev.value - resImplied) > tol(Math.max(resImplied, m.residentialBroadbandRev.value));
    const expectedTotal = resImplied + entRev;
    const totalTieBroken =
      m.totalFiberRevenue !== undefined &&
      Math.abs(m.totalFiberRevenue.value - expectedTotal) > tol(Math.max(expectedTotal, m.totalFiberRevenue.value));
    const ok = !resTieBroken && !totalTieBroken;
    const refs: FiberAbsCellRef[] = [m.endingSubscribers!.ref, m.monthlyArpu.ref];
    if (m.residentialBroadbandRev) refs.push(m.residentialBroadbandRev.ref);
    if (m.enterpriseWholesaleRev) refs.push(m.enterpriseWholesaleRev.ref);
    if (m.totalFiberRevenue) refs.push(m.totalFiberRevenue.ref);
    const actualShown = m.totalFiberRevenue?.value ?? m.residentialBroadbandRev!.value;
    const expectedShown = m.totalFiberRevenue ? expectedTotal : resImplied;
    const deltaShown = actualShown - expectedShown;
    checks.push({
      id: "FTTH-02A",
      category: "ARPU, Revenue Stack, EBITDA & Unit Economics",
      title: "Annualized Fiber Revenue Tie (Subscribers × Monthly ARPU × 12 + Enterprise/Wholesale)",
      status: ok ? "PASS" : "FAIL",
      expected: fmtMoney(expectedShown, ccy),
      actual: fmtMoney(actualShown, ccy),
      delta: fmtMoney(deltaShown, ccy),
      detail: resTieBroken
        ? `Reported Residential Broadband Revenue (${fmtMoney(m.residentialBroadbandRev!.value, ccy)}) breaks against Subscribers × Monthly ARPU × 12 (${fmtMoney(resImplied, ccy)}).`
        : totalTieBroken
          ? `Total Fiber Revenue (${fmtMoney(m.totalFiberRevenue!.value, ccy)}) breaks against Subs × ARPU × 12 + Enterprise (${fmtMoney(expectedTotal, ccy)}) by ${fmtMoney(m.totalFiberRevenue!.value - expectedTotal, ccy)}.`
          : `Fiber Revenue (${fmtMoney(actualShown, ccy)}) reconciles exactly to Implied Broadband Revenue (${fmtMoney(resImplied, ccy)})${entRev > 0 ? ` + Enterprise/Wholesale (${fmtMoney(entRev, ccy)})` : ""}.`,
      refs,
    });
  }

  const computedEbitdaMargin =
    m.fiberEbitda && m.totalFiberRevenue && m.totalFiberRevenue.value > 0
      ? (m.fiberEbitda.value / m.totalFiberRevenue.value) * 100
      : m.ebitdaMarginPct?.value;
  // RT188-02: Verify reported ebitdaMarginPct against computed EBITDA / Total Fiber Revenue!
  const marginTieBroken =
    m.fiberEbitda && m.totalFiberRevenue && m.totalFiberRevenue.value > 0 && m.ebitdaMarginPct
      ? Math.abs((m.fiberEbitda.value / m.totalFiberRevenue.value) * 100 - m.ebitdaMarginPct.value) > 0.25
      : false;
  if (m.totalFiberRevenue && m.networkOpex && m.sgaBillingExpense && m.fiberEbitda) {
    if (m.networkOpex.value < 0) warnings.push(`Network OpEx (${fmtMoney(m.networkOpex.value, ccy)}) reported as negative outflow; normalized to cost magnitude.`);
    if (m.sgaBillingExpense.value < 0) warnings.push(`SG&A & Billing Expense (${fmtMoney(m.sgaBillingExpense.value, ccy)}) reported as negative outflow; normalized to cost magnitude.`);
    const opexMag = Math.abs(m.networkOpex.value);
    const sgaMag = Math.abs(m.sgaBillingExpense.value);
    const expected = m.totalFiberRevenue.value - opexMag - sgaMag;
    const actual = m.fiberEbitda.value;
    const delta = actual - expected;
    const tieOk = Math.abs(delta) <= tol(Math.max(Math.abs(expected), m.totalFiberRevenue.value)) && !marginTieBroken;
    const marginHard = Math.min(30.0, minEbitdaMarginPct);
    const marginStatus: FiberAbsCheckStatus =
      computedEbitdaMargin !== undefined && computedEbitdaMargin < marginHard
        ? "FAIL"
        : computedEbitdaMargin !== undefined && computedEbitdaMargin < minEbitdaMarginPct
          ? "WATCH"
          : "PASS";
    const status: FiberAbsCheckStatus = !tieOk ? "FAIL" : marginStatus;
    const refs = [m.fiberEbitda.ref, m.totalFiberRevenue.ref, m.networkOpex.ref, m.sgaBillingExpense.ref];
    if (m.ebitdaMarginPct) refs.push(m.ebitdaMarginPct.ref);
    checks.push({
      id: "FTTH-02B",
      category: "ARPU, Revenue Stack, EBITDA & Unit Economics",
      title: `Fiber EBITDA Bridge & Margin Floor (>= ${fmtPct(minEbitdaMarginPct, 1)})`,
      status,
      expected: `${fmtMoney(expected, ccy)} (${fmtPct(computedEbitdaMargin)} >= ${fmtPct(minEbitdaMarginPct, 1)})`,
      actual: `${fmtMoney(actual, ccy)} (${fmtPct(m.ebitdaMarginPct?.value ?? computedEbitdaMargin)})`,
      delta: fmtMoney(delta, ccy),
      detail: marginTieBroken
        ? `Reported EBITDA Margin (${fmtPct(m.ebitdaMarginPct!.value)}) breaks against Fiber EBITDA / Total Revenue (${fmtPct(computedEbitdaMargin)}).`
        : Math.abs(delta) > tol(Math.max(Math.abs(expected), m.totalFiberRevenue.value))
          ? `Fiber EBITDA (${fmtMoney(actual, ccy)}) breaks against Rev − OpEx − SG&A (${fmtMoney(expected, ccy)}) by ${fmtMoney(delta, ccy)}.`
          : `Fiber EBITDA (${fmtMoney(actual, ccy)}, ${fmtPct(computedEbitdaMargin)} margin) reconciles cleanly to operating waterfall.`,
      refs,
    });
  } else if (computedEbitdaMargin !== undefined) {
    const marginHard = Math.min(30.0, minEbitdaMarginPct);
    const status: FiberAbsCheckStatus =
      marginTieBroken || computedEbitdaMargin < marginHard ? "FAIL" : computedEbitdaMargin < minEbitdaMarginPct ? "WATCH" : "PASS";
    const refs: FiberAbsCellRef[] = [];
    if (m.ebitdaMarginPct) refs.push(m.ebitdaMarginPct.ref);
    if (m.fiberEbitda) refs.push(m.fiberEbitda.ref);
    if (m.totalFiberRevenue) refs.push(m.totalFiberRevenue.ref);
    checks.push({
      id: "FTTH-02B",
      category: "ARPU, Revenue Stack, EBITDA & Unit Economics",
      title: `Fiber EBITDA Margin Tie & Floor (>= ${fmtPct(minEbitdaMarginPct, 1)})`,
      status,
      expected: m.fiberEbitda && m.totalFiberRevenue ? `${fmtPct(computedEbitdaMargin)} (>= ${fmtPct(minEbitdaMarginPct, 1)})` : `>= ${fmtPct(minEbitdaMarginPct, 1)}`,
      actual: fmtPct(m.ebitdaMarginPct?.value ?? computedEbitdaMargin),
      detail: marginTieBroken
        ? `Reported EBITDA Margin (${fmtPct(m.ebitdaMarginPct!.value)}) breaks against Fiber EBITDA / Total Revenue (${fmtPct(computedEbitdaMargin)}).`
        : `Fiber EBITDA margin is ${fmtPct(computedEbitdaMargin)} against institutional benchmark (>= ${fmtPct(minEbitdaMarginPct, 1)}).`,
      refs,
    });
  }

  const calcCostPerPassing =
    m.buildCapex && m.newPassingsAdded && m.newPassingsAdded.value > 0 ? m.buildCapex.value / m.newPassingsAdded.value : undefined;
  const calcCostPerDrop =
    m.dropCapex && m.grossSubscriberAdds && m.grossSubscriberAdds.value > 0 ? m.dropCapex.value / m.grossSubscriberAdds.value : undefined;
  const effCostPerPassing = m.costPerPassing?.value ?? calcCostPerPassing;
  const effCostPerDrop = m.costPerDrop?.value ?? calcCostPerDrop;
  const costPassTieBroken =
    m.costPerPassing && calcCostPerPassing !== undefined && Math.abs(m.costPerPassing.value - calcCostPerPassing) > Math.max(1, calcCostPerPassing * 0.005);
  const costDropTieBroken =
    m.costPerDrop && calcCostPerDrop !== undefined && Math.abs(m.costPerDrop.value - calcCostPerDrop) > Math.max(1, calcCostPerDrop * 0.005);
  if ((effCostPerPassing !== undefined && maxCostPerPassing !== undefined) || (effCostPerDrop !== undefined && maxCostPerDrop !== undefined) || costPassTieBroken || costDropTieBroken) {
    const passFail = Boolean(costPassTieBroken) || (effCostPerPassing !== undefined && maxCostPerPassing !== undefined && effCostPerPassing > maxCostPerPassing * 1.5);
    const passWatch = effCostPerPassing !== undefined && maxCostPerPassing !== undefined && effCostPerPassing > maxCostPerPassing;
    const dropFail = Boolean(costDropTieBroken) || (effCostPerDrop !== undefined && maxCostPerDrop !== undefined && effCostPerDrop > maxCostPerDrop * 1.5);
    const dropWatch = effCostPerDrop !== undefined && maxCostPerDrop !== undefined && effCostPerDrop > maxCostPerDrop;
    const status: FiberAbsCheckStatus = passFail || dropFail ? "FAIL" : passWatch || dropWatch ? "WATCH" : "PASS";
    const refs: FiberAbsCellRef[] = [];
    if (m.costPerPassing) refs.push(m.costPerPassing.ref);
    if (m.costPerDrop) refs.push(m.costPerDrop.ref);
    if (m.buildCapex) refs.push(m.buildCapex.ref);
    if (m.dropCapex) refs.push(m.dropCapex.ref);
    const parts: string[] = [];
    if (effCostPerPassing !== undefined) parts.push(`${fmtMoney(effCostPerPassing, ccy)}/passing`);
    if (effCostPerDrop !== undefined) parts.push(`${fmtMoney(effCostPerDrop, ccy)}/drop`);
    checks.push({
      id: "FTTH-02C",
      category: "ARPU, Revenue Stack, EBITDA & Unit Economics",
      title: "Fiber Build Cost per Passing & Drop Installation Cost Benchmark",
      status,
      expected: `${maxCostPerPassing !== undefined ? `<= ${fmtMoney(maxCostPerPassing, ccy)}/pass` : "—"}${maxCostPerDrop !== undefined ? ` · <= ${fmtMoney(maxCostPerDrop, ccy)}/drop` : ""}`,
      actual: parts.join(" · "),
      detail:
        costPassTieBroken
          ? `Reported Cost/Passing (${fmtMoney(m.costPerPassing!.value, ccy)}) breaks against Build CapEx / New Passings (${fmtMoney(calcCostPerPassing, ccy)}).`
          : costDropTieBroken
            ? `Reported Cost/Drop (${fmtMoney(m.costPerDrop!.value, ccy)}) breaks against Drop CapEx / Gross Adds (${fmtMoney(calcCostPerDrop, ccy)}).`
            : status === "PASS"
              ? `Deployment unit economics (${parts.join(", ")}) stay inside institutional FTTH build benchmarks.`
              : `Deployment cost overrun detected (${parts.join(", ")}), compressing unlevered FTTH build IRR.`,
      refs,
    });
  }

  // FTTH-02D: Unlevered Cohort Payback Runway (RT188-02 + RT188-04: tie reported vs computed & never PASS negative payback!)
  const calcPayback =
    effCostPerPassing !== undefined && effCostPerDrop !== undefined && computedPen && computedPen > 0 && m.monthlyArpu && m.monthlyArpu.value > 0 && computedEbitdaMargin && computedEbitdaMargin > 0
      ? (effCostPerPassing / (computedPen / 100) + effCostPerDrop) / (m.monthlyArpu.value * 12 * (computedEbitdaMargin / 100))
      : undefined;
  const computedPayback = m.unleveredPaybackYrs?.value ?? calcPayback;
  const paybackTieBroken =
    m.unleveredPaybackYrs && calcPayback !== undefined && Math.abs(m.unleveredPaybackYrs.value - calcPayback) > 0.1;
  if (computedPayback !== undefined && Number.isFinite(computedPayback)) {
    const hardCap = Math.max(10.0, maxPaybackYrs + 3.0);
    const status: FiberAbsCheckStatus =
      computedPayback < 0 || Boolean(paybackTieBroken) || computedPayback > hardCap
        ? "FAIL"
        : computedPayback > maxPaybackYrs
          ? "WATCH"
          : "PASS";
    checks.push({
      id: "FTTH-02D",
      category: "ARPU, Revenue Stack, EBITDA & Unit Economics",
      title: `Unlevered Fiber Cohort Payback Period (<= ${maxPaybackYrs.toFixed(1)} yrs)`,
      status,
      expected: calcPayback !== undefined ? `${calcPayback.toFixed(2)} yrs (<= ${maxPaybackYrs.toFixed(1)} yrs)` : `<= ${maxPaybackYrs.toFixed(1)} yrs`,
      actual: `${computedPayback.toFixed(2)} yrs`,
      detail:
        computedPayback < 0
          ? `Impossible negative cohort payback (${computedPayback.toFixed(2)} yrs).`
          : paybackTieBroken
            ? `Reported Unlevered Payback (${m.unleveredPaybackYrs!.value.toFixed(2)} yrs) breaks against unit-economics payback (${calcPayback!.toFixed(2)} yrs).`
            : status === "PASS"
              ? `Unlevered cohort payback (${computedPayback.toFixed(2)} yrs) supports long-dated fiber ABS refinancing.`
              : `Extended cohort payback (${computedPayback.toFixed(2)} yrs) exceeds institutional threshold (${maxPaybackYrs.toFixed(1)} yrs).`,
      refs: m.unleveredPaybackYrs ? [m.unleveredPaybackYrs.ref] : m.costPerPassing ? [m.costPerPassing.ref] : [],
    });
  }

  // ── Category 3: Fiber ABS Capital Structure, Leverage & DSCR ──
  const trancheSum =
    (m.classA2SeniorNotes?.value ?? 0) + (m.classBMezzNotes?.value ?? 0) + (m.classCSubNotes?.value ?? 0);
  const hasTranches = Boolean(m.classA2SeniorNotes || m.classBMezzNotes || m.classCSubNotes);
  const effTotalDebt = m.totalAbsDebt?.value ?? (hasTranches ? trancheSum : undefined);
  const calcNetDebt = effTotalDebt !== undefined && m.unrestrictedCash ? effTotalDebt - m.unrestrictedCash.value : undefined;
  const netDebtTieBroken =
    m.netAbsDebt !== undefined && calcNetDebt !== undefined && Math.abs(m.netAbsDebt.value - calcNetDebt) > tol(Math.max(effTotalDebt!, Math.abs(calcNetDebt)));
  if ((hasTranches && m.totalAbsDebt) || netDebtTieBroken) {
    const trancheOk = !(hasTranches && m.totalAbsDebt) || Math.abs(m.totalAbsDebt.value - trancheSum) <= tol(Math.max(m.totalAbsDebt.value, trancheSum));
    const ok = trancheOk && !netDebtTieBroken;
    const refs: FiberAbsCellRef[] = [];
    if (m.totalAbsDebt) refs.push(m.totalAbsDebt.ref);
    if (m.classA2SeniorNotes) refs.push(m.classA2SeniorNotes.ref);
    if (m.classBMezzNotes) refs.push(m.classBMezzNotes.ref);
    if (m.classCSubNotes) refs.push(m.classCSubNotes.ref);
    if (m.netAbsDebt) refs.push(m.netAbsDebt.ref);
    if (m.unrestrictedCash) refs.push(m.unrestrictedCash.ref);
    checks.push({
      id: "FTTH-03A",
      category: "Fiber ABS Capital Structure, Leverage & DSCR",
      title: "ABS Capital Structure & Net Debt Bridge (Tranches = Total Debt; Total − Cash = Net Debt)",
      status: ok ? "PASS" : "FAIL",
      expected: !trancheOk ? fmtMoney(trancheSum, ccy) : netDebtTieBroken ? fmtMoney(calcNetDebt, ccy) : fmtMoney(trancheSum, ccy),
      actual: !trancheOk ? fmtMoney(m.totalAbsDebt?.value, ccy) : netDebtTieBroken ? fmtMoney(m.netAbsDebt?.value, ccy) : fmtMoney(m.totalAbsDebt?.value, ccy),
      delta: !trancheOk && m.totalAbsDebt ? fmtMoney(m.totalAbsDebt.value - trancheSum, ccy) : netDebtTieBroken && m.netAbsDebt ? fmtMoney(m.netAbsDebt.value - calcNetDebt!, ccy) : fmtMoney(0, ccy),
      detail: !trancheOk
        ? `Total Fiber ABS Debt (${fmtMoney(m.totalAbsDebt!.value, ccy)}) diverges from Class A-2 + B + C sum (${fmtMoney(trancheSum, ccy)}).`
        : netDebtTieBroken
          ? `Reported Net ABS Debt (${fmtMoney(m.netAbsDebt!.value, ccy)}) breaks against Total ABS Debt − Unrestricted Cash (${fmtMoney(calcNetDebt, ccy)}).`
          : `Total Fiber ABS Debt (${fmtMoney(m.totalAbsDebt!.value, ccy)}) reconciles cleanly to tranche stack and Net ABS Debt bridge.`,
      refs,
    });
  }

  const calcDebtPerPass = effTotalDebt !== undefined && effPassings && effPassings > 0 ? effTotalDebt / effPassings : undefined;
  const calcDebtPerSub = effTotalDebt !== undefined && effSubs && effSubs > 0 ? effTotalDebt / effSubs : undefined;
  const effDebtPerPass = m.debtPerPassing?.value ?? calcDebtPerPass;
  const effDebtPerSub = m.debtPerSubscriber?.value ?? calcDebtPerSub;
  const dpTieBroken = m.debtPerPassing && calcDebtPerPass !== undefined && Math.abs(m.debtPerPassing.value - calcDebtPerPass) > Math.max(1, calcDebtPerPass * 0.005);
  const dsTieBroken = m.debtPerSubscriber && calcDebtPerSub !== undefined && Math.abs(m.debtPerSubscriber.value - calcDebtPerSub) > Math.max(1, calcDebtPerSub * 0.005);
  if ((effDebtPerPass !== undefined && maxDebtPerPassing !== undefined) || (effDebtPerSub !== undefined && maxDebtPerSub !== undefined) || dpTieBroken || dsTieBroken) {
    const dpFail = Boolean(dpTieBroken) || (effDebtPerPass !== undefined && maxDebtPerPassing !== undefined && effDebtPerPass > maxDebtPerPassing * 1.4);
    const dpWatch = effDebtPerPass !== undefined && maxDebtPerPassing !== undefined && effDebtPerPass > maxDebtPerPassing;
    const dsFail = Boolean(dsTieBroken) || (effDebtPerSub !== undefined && maxDebtPerSub !== undefined && effDebtPerSub > maxDebtPerSub * 1.4);
    const dsWatch = effDebtPerSub !== undefined && maxDebtPerSub !== undefined && effDebtPerSub > maxDebtPerSub;
    const status: FiberAbsCheckStatus = dpFail || dsFail ? "FAIL" : dpWatch || dsWatch ? "WATCH" : "PASS";
    const refs: FiberAbsCellRef[] = [];
    if (m.debtPerPassing) refs.push(m.debtPerPassing.ref);
    if (m.debtPerSubscriber) refs.push(m.debtPerSubscriber.ref);
    if (m.totalAbsDebt) refs.push(m.totalAbsDebt.ref);
    const actualParts: string[] = [];
    if (effDebtPerPass !== undefined) actualParts.push(`${fmtMoney(effDebtPerPass, ccy)}/pass`);
    if (effDebtPerSub !== undefined) actualParts.push(`${fmtMoney(effDebtPerSub, ccy)}/sub`);
    checks.push({
      id: "FTTH-03B",
      category: "Fiber ABS Capital Structure, Leverage & DSCR",
      title: "ABS Debt per Passing & Debt per Subscriber Tie & Ceiling",
      status,
      expected: `${maxDebtPerPassing !== undefined ? `<= ${fmtMoney(maxDebtPerPassing, ccy)}/pass` : "—"}${maxDebtPerSub !== undefined ? ` · <= ${fmtMoney(maxDebtPerSub, ccy)}/sub` : ""}`,
      actual: actualParts.join(" · "),
      detail:
        dpTieBroken
          ? `Reported Debt/Passing (${fmtMoney(m.debtPerPassing!.value, ccy)}) breaks against Total ABS Debt / Passings (${fmtMoney(calcDebtPerPass, ccy)}).`
          : dsTieBroken
            ? `Reported Debt/Subscriber (${fmtMoney(m.debtPerSubscriber!.value, ccy)}) breaks against Total ABS Debt / Subscribers (${fmtMoney(calcDebtPerSub, ccy)}).`
            : status === "PASS"
              ? `Asset-backed debt intensity (${actualParts.join(", ")}) stays inside rating-agency fiber ABS advance limits.`
              : `Asset-backed debt intensity (${actualParts.join(", ")}) breaches institutional per-passing / per-subscriber ceilings.`,
      refs,
    });
  }

  const effNetDebt = m.netAbsDebt?.value ?? (effTotalDebt !== undefined ? Math.max(0, effTotalDebt - (m.unrestrictedCash?.value ?? 0)) : undefined);
  const calcLeverage = effNetDebt !== undefined && m.fiberEbitda && m.fiberEbitda.value > 0 ? effNetDebt / m.fiberEbitda.value : undefined;
  const effLeverage = m.netLeverageX?.value ?? calcLeverage;
  const levTieBroken = m.netLeverageX && calcLeverage !== undefined && Math.abs(m.netLeverageX.value - calcLeverage) > 0.05;
  if (effLeverage !== undefined) {
    const hardCap = Math.max(9.0, maxNetLeverageX + 2.0);
    const status: FiberAbsCheckStatus =
      effLeverage < 0 || Boolean(levTieBroken) || effLeverage > hardCap ? "FAIL" : effLeverage > maxNetLeverageX ? "WATCH" : "PASS";
    const refs: FiberAbsCellRef[] = [];
    if (m.netLeverageX) refs.push(m.netLeverageX.ref);
    if (m.netAbsDebt) refs.push(m.netAbsDebt.ref);
    else if (m.totalAbsDebt) refs.push(m.totalAbsDebt.ref);
    if (m.fiberEbitda) refs.push(m.fiberEbitda.ref);
    checks.push({
      id: "FTTH-03C",
      category: "Fiber ABS Capital Structure, Leverage & DSCR",
      title: `Net ABS Debt / Annualized Fiber EBITDA Leverage Tie & Ceiling (<= ${fmtMult(maxNetLeverageX, 1)})`,
      status,
      expected: calcLeverage !== undefined ? `${fmtMult(calcLeverage)} (<= ${fmtMult(maxNetLeverageX, 1)})` : `<= ${fmtMult(maxNetLeverageX, 1)}`,
      actual: fmtMult(effLeverage),
      detail:
        effLeverage < 0
          ? `Impossible negative ABS net leverage (${fmtMult(effLeverage)}).`
          : levTieBroken
            ? `Reported Net Leverage (${fmtMult(m.netLeverageX!.value)}) breaks against Net ABS Debt / Fiber EBITDA (${fmtMult(calcLeverage)}).`
            : status === "PASS"
              ? `ABS net leverage (${fmtMult(effLeverage)}) sits comfortably below investment-grade fiber ABS leverage cap (${fmtMult(maxNetLeverageX, 1)}).`
              : `ABS net leverage (${fmtMult(effLeverage)}) breaches leverage cap (${fmtMult(maxNetLeverageX, 1)}), risking rating downgrade or cash-sweep trigger.`,
      refs,
    });
  }

  const computedDscr =
    m.securitizedNcf && m.annualDebtService && m.annualDebtService.value > 0
      ? m.securitizedNcf.value / m.annualDebtService.value
      : m.absDscr?.value;
  if (computedDscr !== undefined) {
    const tieBroken =
      m.securitizedNcf && m.annualDebtService && m.annualDebtService.value > 0 && m.absDscr
        ? Math.abs(m.securitizedNcf.value / m.annualDebtService.value - m.absDscr.value) > 0.03
        : false;
    const rapidAmortFloor = Math.min(1.4, minAbsDscr);
    const cashTrapFloor = Math.min(1.75, minAbsDscr);
    const status: FiberAbsCheckStatus =
      tieBroken || computedDscr < rapidAmortFloor ? "FAIL" : computedDscr < minAbsDscr ? "WATCH" : "PASS";
    const refs: FiberAbsCellRef[] = [];
    if (m.absDscr) refs.push(m.absDscr.ref);
    if (m.securitizedNcf) refs.push(m.securitizedNcf.ref);
    if (m.annualDebtService) refs.push(m.annualDebtService.ref);
    checks.push({
      id: "FTTH-03D",
      category: "Fiber ABS Capital Structure, Leverage & DSCR",
      title: `ABS Debt Service Coverage Ratio (SNCF / Debt Service >= ${fmtMult(minAbsDscr)})`,
      status,
      expected: m.securitizedNcf && m.annualDebtService ? `${fmtMult(m.securitizedNcf.value / m.annualDebtService.value)} (>= ${fmtMult(minAbsDscr)})` : `>= ${fmtMult(minAbsDscr)}`,
      actual: fmtMult(m.absDscr?.value ?? computedDscr),
      detail: tieBroken
        ? `Reported ABS DSCR (${fmtMult(m.absDscr!.value)}) breaks against SNCF / Debt Service (${fmtMult(computedDscr)}).`
        : computedDscr < rapidAmortFloor
          ? `RAPID AMORTIZATION TRIGGER: ABS DSCR (${fmtMult(computedDscr)}) breached hard rapid-amortization floor (${fmtMult(rapidAmortFloor)}).`
          : computedDscr < cashTrapFloor
            ? `CASH TRAP TRIGGER: ABS DSCR (${fmtMult(computedDscr)}) fell below cash-trap floor (${fmtMult(cashTrapFloor)}).`
            : status === "WATCH"
              ? `DSCR CUSHION WATCH: ABS DSCR (${fmtMult(computedDscr)}) sits below target covenant (${fmtMult(minAbsDscr)}) but above cash-trap trigger (${fmtMult(cashTrapFloor)}).`
              : `ABS DSCR (${fmtMult(computedDscr)}) comfortably clears cash-trap and rapid-amortization indenture triggers.`,
      refs,
    });
  }

  if (m.interestReserveMonths || m.ardRemainingYrs) {
    const resFail = m.interestReserveMonths !== undefined && m.interestReserveMonths.value < Math.min(1.5, minInterestReserveMos);
    const resWatch = m.interestReserveMonths !== undefined && m.interestReserveMonths.value < minInterestReserveMos;
    const ardFail = m.ardRemainingYrs !== undefined && m.ardRemainingYrs.value < Math.min(1.0, minArdYrs);
    const ardWatch = m.ardRemainingYrs !== undefined && m.ardRemainingYrs.value < minArdYrs;
    const status: FiberAbsCheckStatus = resFail || ardFail ? "FAIL" : resWatch || ardWatch ? "WATCH" : "PASS";
    const refs: FiberAbsCellRef[] = [];
    const parts: string[] = [];
    if (m.interestReserveMonths) {
      refs.push(m.interestReserveMonths.ref);
      parts.push(`Reserve ${m.interestReserveMonths.value.toFixed(1)} mos`);
    }
    if (m.ardRemainingYrs) {
      refs.push(m.ardRemainingYrs.ref);
      parts.push(`ARD ${m.ardRemainingYrs.value.toFixed(1)} yrs`);
    }
    checks.push({
      id: "FTTH-03E",
      category: "Fiber ABS Capital Structure, Leverage & DSCR",
      title: `Interest Reserve Runway (>= ${minInterestReserveMos.toFixed(1)} mos) & ARD Term (>= ${minArdYrs.toFixed(1)} yrs)`,
      status,
      expected: `Reserve >= ${minInterestReserveMos.toFixed(1)} mos · ARD >= ${minArdYrs.toFixed(1)} yrs`,
      actual: parts.join(" · "),
      detail:
        status === "PASS"
          ? `Indenture liquidity reserve and Anticipated Repayment Date (ARD) runway (${parts.join(", ")}) provide healthy refinancing cushion.`
          : `Liquidity reserve or ARD refinancing runway breach (${parts.join(", ")}) — step-up coupon risk approaching.`,
      refs,
    });
  }

  // ── Category 4: MSA Geographic Concentration & Overbuilder Risk ──
  let maxMarketShare: number | undefined;
  let maxMarketName: string | undefined;
  let weightedOverlap: number | undefined;

  if (parsed.markets.length > 0) {
    const sumPass = parsed.markets.reduce((a, mk) => a + (mk.passings ?? 0), 0);
    const hasPass = parsed.markets.some((mk) => mk.passings !== undefined);
    const sumSubs = parsed.markets.reduce((a, mk) => a + (mk.subscribers ?? 0), 0);
    const hasSubs = parsed.markets.some((mk) => mk.subscribers !== undefined);
    const hasShare = parsed.markets.some((mk) => mk.sharePct !== undefined);

    const rowMismatches: string[] = [];
    for (const mk of parsed.markets) {
      if (mk.passings !== undefined && sumPass > 0) {
        const calcSh = (mk.passings / sumPass) * 100;
        if (mk.sharePct === undefined) {
          mk.sharePct = calcSh;
        } else if (Math.abs(mk.sharePct - calcSh) > 0.5) {
          rowMismatches.push(`${mk.market} reported share ${fmtPct(mk.sharePct, 1)} vs passings share ${fmtPct(calcSh, 1)}`);
        }
      }
      if (mk.passings && mk.passings > 0 && mk.subscribers !== undefined) {
        const calcPen = (mk.subscribers / mk.passings) * 100;
        if (mk.penetrationPct === undefined) {
          mk.penetrationPct = calcPen;
        } else if (Math.abs(mk.penetrationPct - calcPen) > 0.5) {
          rowMismatches.push(`${mk.market} reported penetration ${fmtPct(mk.penetrationPct, 1)} vs ${fmtPct(calcPen, 1)}`);
        }
      }
    }
    const finalSumShare = parsed.markets.reduce((a, mk) => a + (mk.sharePct ?? 0), 0);

    // RT188-09: Respect materiality === 0 on count ties + per-row share/penetration ties + clean `; ` joining!
    const countTol = (n: number) => (materiality === 0 ? 1e-6 : Math.max(1, n * 1e-4));
    const passOk = !hasPass || effPassings === undefined || Math.abs(sumPass - effPassings) <= countTol(effPassings);
    const subsOk = !hasSubs || effSubs === undefined || Math.abs(sumSubs - effSubs) <= countTol(effSubs);
    const shareOk = !hasShare || Math.abs(finalSumShare - 100) <= 0.5;
    const ok = passOk && subsOk && shareOk && rowMismatches.length === 0;
    const breakParts: string[] = [];
    if (!passOk) breakParts.push(`Passings sum ${fmtCount(sumPass)} vs ${fmtCount(effPassings)}`);
    if (!subsOk) breakParts.push(`Subs sum ${fmtCount(sumSubs)} vs ${fmtCount(effSubs)}`);
    if (!shareOk) breakParts.push(`Share sum ${fmtPct(finalSumShare, 1)} vs 100.0%`);
    if (rowMismatches.length > 0) breakParts.push(...rowMismatches.slice(0, 2));
    checks.push({
      id: "FTTH-04A",
      category: "MSA Geographic Concentration & Overbuilder Risk",
      title: "MSA / Market Footprint Schedule Sum Reconciliation",
      status: ok ? "PASS" : "FAIL",
      expected: `${effPassings !== undefined ? fmtCount(effPassings) : "—"}${hasShare ? " (100.0%)" : ""}`,
      actual: `${hasPass ? fmtCount(sumPass) : "—"}${hasShare ? ` (${fmtPct(finalSumShare, 1)})` : ""}`,
      detail: ok
        ? `Sum of ${parsed.markets.length} MSA fiber markets reconciles cleanly to consolidated passings, subscribers & 100% share.`
        : `MSA footprint schedule breaks reconciliation (${breakParts.join("; ")}).`,
      refs: parsed.markets.flatMap((mk) => mk.refs).slice(0, 6),
    });

    // FTTH-04B: Single-MSA Geographic Concentration Cap (use passings-derived share if passings present to prevent gaming!)
    const byGroup = new Map<string, { label: string; share: number; refs: FiberAbsCellRef[] }>();
    for (const mk of parsed.markets) {
      const s = mk.passings !== undefined && sumPass > 0 ? (mk.passings / sumPass) * 100 : (mk.sharePct ?? 0);
      const prev = byGroup.get(mk.marketGroup);
      if (prev) {
        prev.share += s;
        prev.refs.push(...mk.refs);
      } else {
        byGroup.set(mk.marketGroup, { label: mk.market, share: s, refs: [...mk.refs] });
      }
    }
    let topMkt: { label: string; share: number; refs: FiberAbsCellRef[] } | undefined;
    for (const g of byGroup.values()) {
      if (!topMkt || g.share > topMkt.share) topMkt = g;
    }
    if (topMkt && topMkt.share > 0) {
      maxMarketShare = topMkt.share;
      maxMarketName = topMkt.label;
      const status: FiberAbsCheckStatus =
        topMkt.share > maxMarketSharePct + 15 ? "FAIL" : topMkt.share > maxMarketSharePct ? "WATCH" : "PASS";
      checks.push({
        id: "FTTH-04B",
        category: "MSA Geographic Concentration & Overbuilder Risk",
        title: `Single-MSA Geographic Concentration Ceiling (<= ${fmtPct(maxMarketSharePct, 1)})`,
        status,
        expected: `<= ${fmtPct(maxMarketSharePct, 1)}`,
        actual: `${topMkt.label}: ${fmtPct(topMkt.share, 1)}`,
        detail:
          status === "PASS"
            ? `Largest MSA market (${topMkt.label} at ${fmtPct(topMkt.share, 1)}) stays within geographic diversification cap.`
            : `Single-MSA concentration (${topMkt.label} at ${fmtPct(topMkt.share, 1)}) exceeds cap (${fmtPct(maxMarketSharePct, 1)}).`,
        refs: topMkt.refs.slice(0, 4),
      });
    }

    // FTTH-04C: Weighted Gigabit Overbuilder Overlap Exposure (RT188-09: uniform weight basis — NEVER mix passings with share%!)
    const overlapMarkets = parsed.markets.filter((mk) => mk.overbuilderOverlapPct !== undefined);
    if (overlapMarkets.length > 0) {
      const allHavePassings = overlapMarkets.every((mk) => mk.passings !== undefined && mk.passings > 0);
      const allHaveShare = overlapMarkets.every((mk) => mk.sharePct !== undefined && mk.sharePct > 0);
      let wNum = 0;
      let wDen = 0;
      for (const mk of overlapMarkets) {
        const w = allHavePassings ? mk.passings! : allHaveShare ? mk.sharePct! : 1;
        wNum += (mk.overbuilderOverlapPct ?? 0) * w;
        wDen += w;
      }
      if (wDen > 0) {
        weightedOverlap = wNum / wDen;
        const hardCap = Math.max(65.0, maxOverbuilderPct + 25.0);
        const status: FiberAbsCheckStatus =
          weightedOverlap > hardCap ? "FAIL" : weightedOverlap > maxOverbuilderPct ? "WATCH" : "PASS";
        checks.push({
          id: "FTTH-04C",
          category: "MSA Geographic Concentration & Overbuilder Risk",
          title: `Weighted Gigabit Overbuilder Overlap Exposure (<= ${fmtPct(maxOverbuilderPct, 1)})`,
          status,
          expected: `<= ${fmtPct(maxOverbuilderPct, 1)}`,
          actual: fmtPct(weightedOverlap, 1),
          detail:
            status === "PASS"
              ? `Weighted-average fiber overbuilder overlap (${fmtPct(weightedOverlap, 1)}) preserves moat and ARPU pricing power.`
              : `High fiber overbuilder overlap (${fmtPct(weightedOverlap, 1)}) threatens terminal penetration and ARPU stability.`,
          refs: overlapMarkets.flatMap((mk) => mk.refs).slice(0, 6),
        });
      }
    }
  }

  let passCount = 0;
  let watchCount = 0;
  let failCount = 0;
  for (const ch of checks) {
    if (ch.status === "PASS") passCount++;
    else if (ch.status === "WATCH") watchCount++;
    else failCount++;
  }

  let score = 100 - failCount * 18 - watchCount * 7;
  const hasCriticalFail = checks.some(
    (c) => c.status === "FAIL" && (c.id === "FTTH-ERR" || c.id === "FTTH-NEG" || c.id === "FTTH-03A" || c.id === "FTTH-03D"),
  );
  if (hasCriticalFail) score = Math.min(score, 40);
  score = Math.max(0, Math.min(100, Math.round(score)));

  const grade: FiberBroadbandAbsMetrics["fiberGrade"] =
    score >= 95 ? "A+" : score >= 85 ? "A" : score >= 75 ? "B" : score >= 65 ? "C" : score >= 50 ? "D" : "F";
  const overallStatus: FiberAbsOverallStatus =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : watchCount > 0 ? "WATCH" : "PASS";

  const metricsOut: FiberBroadbandAbsMetrics = {
    beginningPassings: m.beginningPassings?.value,
    newPassingsAdded: m.newPassingsAdded?.value,
    endingPassings: effPassings,
    beginningSubscribers: m.beginningSubscribers?.value,
    grossSubscriberAdds: m.grossSubscriberAdds?.value,
    churnDisconnects: m.churnDisconnects?.value,
    endingSubscribers: effSubs,
    penetrationPct: computedPen,
    monthlyChurnPct: m.monthlyChurnPct?.value,
    monthlyArpu: m.monthlyArpu?.value,
    residentialBroadbandRev: m.residentialBroadbandRev?.value,
    enterpriseWholesaleRev: m.enterpriseWholesaleRev?.value,
    totalFiberRevenue: m.totalFiberRevenue?.value,
    networkOpex: m.networkOpex?.value,
    sgaBillingExpense: m.sgaBillingExpense?.value,
    fiberEbitda: m.fiberEbitda?.value,
    ebitdaMarginPct: computedEbitdaMargin,
    buildCapex: m.buildCapex?.value,
    dropCapex: m.dropCapex?.value,
    costPerPassing: effCostPerPassing,
    costPerDrop: effCostPerDrop,
    unleveredPaybackYrs: computedPayback,
    classA2SeniorNotes: m.classA2SeniorNotes?.value,
    classBMezzNotes: m.classBMezzNotes?.value,
    classCSubNotes: m.classCSubNotes?.value,
    totalAbsDebt: effTotalDebt,
    unrestrictedCash: m.unrestrictedCash?.value,
    netAbsDebt: effNetDebt,
    debtPerPassing: effDebtPerPass,
    debtPerSubscriber: effDebtPerSub,
    netLeverageX: effLeverage,
    securitizedNcf: m.securitizedNcf?.value,
    annualDebtService: m.annualDebtService?.value,
    absDscr: computedDscr,
    interestReserveMonths: m.interestReserveMonths?.value,
    ardRemainingYrs: m.ardRemainingYrs?.value,
    maxMarketSharePct: maxMarketShare,
    maxMarketName: maxMarketName,
    weightedOverbuilderOverlapPct: weightedOverlap,
    fiberScore: score,
    fiberGrade: grade,
  };

  return {
    engineVersion: CROSSFOOT_VERSION,
    sourceName: source.fileName,
    sourceKind: isPdf ? "PDF" : "XLSX",
    currency: ccy,
    periodLabel: parsed.periodLabel,
    overallStatus,
    passCount,
    watchCount,
    failCount,
    metrics: metricsOut,
    markets: parsed.markets,
    checks,
    warnings,
    summary: `${overallStatus} — Fiber ABS Score ${score}/100 (${grade}) · ${passCount} Pass / ${watchCount} Watch / ${failCount} Fail · Pen ${fmtPct(computedPen, 1)} · DSCR ${fmtMult(computedDscr)} · Lev ${fmtMult(effLeverage)}`,
  };
}

export function formatFiberBroadbandAbsMarkdown(report: FiberBroadbandAbsAuditReport): string {
  const m = report.metrics;
  const ccy = report.currency;
  const lines: string[] = [
    "# Crossfoot Institutional FTTH Broadband & Fiber-Network ABS Credit Audit Memo",
    "",
    `- **Engine Version:** v${mdCell(report.engineVersion)}`,
    `- **Source:** ${mdCell(report.sourceName)} (${report.sourceKind})`,
    `- **Period:** ${mdCell(report.periodLabel)}`,
    `- **Overall Verdict:** **${report.overallStatus}** — Fiber ABS Score **${m.fiberScore}/100 (${m.fiberGrade})** (${report.passCount} Pass / ${report.watchCount} Watch / ${report.failCount} Fail)`,
    "",
    `## Key FTTH Network, Unit Economics & ABS Credit Metrics (${mdCell(ccy)})`,
    "",
    "| Metric | Value |",
    "| --- | --- |",
    `| Fiber Passings / Active Subscribers / Penetration | ${fmtCount(m.endingPassings)} / ${fmtCount(m.endingSubscribers)} / ${fmtPct(m.penetrationPct)} |`,
    `| Monthly ARPU / Monthly Churn | ${fmtMoney(m.monthlyArpu, ccy)} / ${fmtPct(m.monthlyChurnPct)} |`,
    `| Total Fiber Revenue / Fiber EBITDA (Margin) | ${fmtMoney(m.totalFiberRevenue, ccy)} / ${fmtMoney(m.fiberEbitda, ccy)} (${fmtPct(m.ebitdaMarginPct)}) |`,
    `| Build Cost/Passing / Drop Cost/Install / Payback | ${fmtMoney(m.costPerPassing, ccy)} / ${fmtMoney(m.costPerDrop, ccy)} / ${m.unleveredPaybackYrs !== undefined ? `${m.unleveredPaybackYrs.toFixed(2)} yrs` : "—"} |`,
    `| Total ABS Debt / Net ABS Debt / Net Leverage | ${fmtMoney(m.totalAbsDebt, ccy)} / ${fmtMoney(m.netAbsDebt, ccy)} / ${fmtMult(m.netLeverageX)} |`,
    `| Debt per Passing / Debt per Subscriber | ${fmtMoney(m.debtPerPassing, ccy)} / ${fmtMoney(m.debtPerSubscriber, ccy)} |`,
    `| Securitized NCF / Debt Service / ABS DSCR | ${fmtMoney(m.securitizedNcf, ccy)} / ${fmtMoney(m.annualDebtService, ccy)} / ${fmtMult(m.absDscr)} |`,
    `| Interest Reserve / Remaining ARD Term | ${m.interestReserveMonths !== undefined ? `${m.interestReserveMonths.toFixed(1)} mos` : "—"} / ${m.ardRemainingYrs !== undefined ? `${m.ardRemainingYrs.toFixed(1)} yrs` : "—"} |`,
    "",
  ];

  if (report.markets.length > 0) {
    lines.push("## MSA / Market Footprint Schedule", "", "| Market / MSA | Passings | Subscribers | Penetration | Share % | Overbuilder Overlap |", "| --- | --- | --- | --- | --- | --- |");
    for (const mk of report.markets) {
      lines.push(
        `| ${mdCell(mk.market)} | ${fmtCount(mk.passings)} | ${fmtCount(mk.subscribers)} | ${fmtPct(mk.penetrationPct, 1)} | ${fmtPct(mk.sharePct, 1)} | ${fmtPct(mk.overbuilderOverlapPct, 1)} |`,
      );
    }
    lines.push("");
  }

  lines.push(`## Deterministic Audit Proofs (${report.checks.length} Checks)`, "", "| ID | Category | Proof | Expected | Actual | Status | Cells |", "| --- | --- | --- | --- | --- | --- | --- |");
  for (const ch of report.checks) {
    const refStr = ch.refs.length > 0 ? ch.refs.map((r) => `${mdCell(r.sheet)}!${mdCell(r.address)}`).join(", ") : "—";
    lines.push(
      `| ${mdCell(ch.id)} | ${mdCell(ch.category)} | ${mdCell(ch.title)} | ${mdCell(ch.expected ?? "—")} | ${mdCell(ch.actual ?? "—")} | **${ch.status}** | ${refStr} |`,
    );
  }

  if (report.warnings.length > 0) {
    lines.push("", "## Warnings", "");
    for (const w of report.warnings) lines.push(`- ${mdCell(w)}`);
  }

  return lines.join("\n") + "\n";
}
