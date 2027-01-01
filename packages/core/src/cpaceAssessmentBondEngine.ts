/**
 * Crossfoot v20.3.0 — 78th Enterprise Super-Engine:
 * Institutional Commercial PACE (C-PACE) Assessment Bond & Green-Building Retrofit Securitization Engine
 * (Nuveen Green Capital / Petros PACE / Counterpointe SRE / Peachtree / Stonehill / KBRA & DBRS C-PACE ABS).
 *
 * Deterministic C-PACE property-assessed clean-energy & ABS securitization audit covering:
 *  - CPAC-01A/B/C: C-PACE Assessment-to-Value (LTV <= 25%), Combined Senior+PACE LTV (CLTV <= 85%)
 *    & Senior Mortgage Lender Consent Gate (100% Consent Required for Tax-Lien Super-Priority)
 *  - CPAC-02A/B/C: Statutory Savings-to-Investment Ratio (SIR >= 1.00x / 1.15x Institutional),
 *    Weighted-Average Useful Life (WUL) vs Assessment Term Maturity Gate (Term <= Useful Life)
 *    & Capitalized Interest / Construction Holdback Runway (>= 12 mos)
 *  - CPAC-03A/B/C: Property NOI & Combined DSCR (NOI / (Senior DS + Annual PACE Assessment) >= 1.25x),
 *    Municipal Tax-Collection Rate (>= 98.5%) & Delinquency Ceiling (<= 2.0%),
 *    & Annual Energy Savings Efficiency Tie
 *  - CPAC-04A/B/C: C-PACE ABS Tranche Sum & Overcollateralization (OC >= 5.0%),
 *    Excess Spread (WAC − Coupon − Servicing >= 75 bps) & Reserve Liquidity (>= 2.0% / 12 mos),
 *    & ABS Bond Debt Service Coverage (>= 1.15x)
 *  - CPAC-05A/B/C: C-PACE Assessment Pool Asset Schedule Sum/Share Reconciliation,
 *    Single-Property Concentration Ceiling (<= 15%) & Single-State Concentration Ceiling (<= 35%)
 *  - CPAC-ERR / CPAC-NEG: Fail-closed Formula Error / Stale Cache Gate & Physical/Statutory Bounds Gate
 */

import {
  CROSSFOOT_VERSION,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxWorkbookModel,
} from "./types.ts";
import { parseFinancialNumber } from "./decimal.ts";

export type CpaceCheckStatus = "PASS" | "WATCH" | "FAIL";
export type CpaceOverallStatus = "PASS" | "WATCH" | "FAIL" | "INCOMPLETE";

export interface CpaceCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface CpaceCheck {
  id: string;
  category:
    | "C-PACE Lien-to-Value, CLTV & Lender Consent"
    | "Statutory SIR, Useful Life & Cap-I Reserve"
    | "Property NOI, Combined DSCR & Tax Collections"
    | "C-PACE ABS Capital Structure, OC & Excess Spread"
    | "Pool Property & State Geographic Concentration"
    | "Formula & Integrity Gate";
  title: string;
  status: CpaceCheckStatus;
  expected?: string;
  actual?: string;
  delta?: string;
  detail: string;
  refs: CpaceCellRef[];
}

export interface CpaceAssetRow {
  property: string;
  propertyGroup: string;
  state?: string;
  propertyType?: string;
  assessmentBalance?: number;
  propertyValue?: number;
  paceLtvPct?: number;
  sir?: number;
  lenderConsent?: boolean;
  sharePct?: number;
  refs: CpaceCellRef[];
}

export interface CpaceMetrics {
  poolAssessmentBalance?: number;
  totalPropertyValue?: number;
  seniorMortgageBalance?: number;
  paceLtvPct?: number;
  combinedLtvPct?: number;
  lenderConsentPct?: number;
  cumulativeEnergySavings?: number;
  annualEnergySavings?: number;
  savingsToInvestmentRatio?: number;
  weightedAvgUsefulLifeYrs?: number;
  assessmentTermYrs?: number;
  capInterestReserve?: number;
  capInterestMonths?: number;
  annualPropertyNoi?: number;
  seniorDebtService?: number;
  annualPaceAssessment?: number;
  combinedDscr?: number;
  taxCollectionRatePct?: number;
  taxDelinquencyPct?: number;
  classANotes?: number;
  classBNotes?: number;
  subordinateNotes?: number;
  totalAbsNotes?: number;
  initialOcPct?: number;
  poolWacPct?: number;
  waNoteCouponPct?: number;
  servicingFeeBps?: number;
  excessSpreadBps?: number;
  liquidityReserveAmt?: number;
  liquidityReservePct?: number;
  annualAbsDebtService?: number;
  absDscr?: number;
  maxPropertySharePct?: number;
  maxPropertyName?: string;
  maxStateSharePct?: number;
  maxStateName?: string;
  cpaceScore: number;
  cpaceGrade: "A+" | "A" | "B" | "C" | "D" | "F";
}

export interface CpaceAuditOptions {
  /** Maximum C-PACE Assessment-to-Value LTV % (default 25.0%; fail > 35.0%) */
  maxPaceLtvPct?: number;
  /** Maximum Combined Senior + C-PACE LTV % (default 85.0%; fail > 95.0%) */
  maxCombinedLtvPct?: number;
  /** Minimum Senior Mortgage Lender Consent coverage % (default 100.0%; fail < 100.0%) */
  minLenderConsentPct?: number;
  /** Minimum Institutional Savings-to-Investment Ratio (default 1.15x; statutory fail < 1.00x) */
  minSir?: number;
  /** Maximum Assessment Term in years (default 30.0 yrs; also statutory fail if Term > Useful Life) */
  maxTermYrs?: number;
  /** Minimum Capitalized Interest Reserve runway in months (default 12.0 mos; fail < 6.0 mos) */
  minCapIMos?: number;
  /** Minimum Combined Property DSCR (default 1.25x; fail < 1.10x) */
  minCombinedDscr?: number;
  /** Minimum Property Tax Collection Rate % (default 98.5%; fail < 95.0%) */
  minTaxCollectionPct?: number;
  /** Maximum Property Tax Delinquency % (default 2.0%; fail > 5.0%) */
  maxTaxDelinqPct?: number;
  /** Minimum Initial ABS Overcollateralization % (default 5.0%; fail < 2.0%) */
  minOcPct?: number;
  /** Minimum ABS Excess Spread in bps (default 75 bps; fail < 25 bps) */
  minExcessSpreadBps?: number;
  /** Minimum Liquidity Reserve % of ABS Notes (default 2.0%; fail < 1.0%) */
  minReservePct?: number;
  /** Minimum ABS Bond DSCR (default 1.15x; fail < 1.05x) */
  minAbsDscr?: number;
  /** Maximum Single-Property / Assessment Concentration % (default 15.0%; fail > 25.0%) */
  maxSingleAssetPct?: number;
  /** Maximum Single-State Concentration % (default 35.0%; fail > 55.0%) */
  maxSingleStatePct?: number;
  /** Monetary materiality tolerance in base currency units (default 10,000; 0 = exact) */
  materiality?: number;
  /** Currency override (ISO-4217) */
  currency?: string;
}

export interface CpaceAuditReport {
  engineVersion: string;
  sourceName: string;
  sourceKind: "XLSX" | "PDF";
  currency: string;
  periodLabel: string;
  overallStatus: CpaceOverallStatus;
  passCount: number;
  watchCount: number;
  failCount: number;
  metrics: CpaceMetrics;
  assets: CpaceAssetRow[];
  checks: CpaceCheck[];
  warnings: string[];
  summary: string;
}

const VALID_CURRENCIES = new Set([
  "USD", "EUR", "GBP", "JPY", "AUD", "CAD", "NZD", "CHF", "INR", "KRW",
  "SEK", "NOK", "DKK", "HKD", "SGD", "CNY", "ZAR", "BRL", "MXN", "TWD",
  "PLN", "AED", "SAR",
]);

function ccySymbol(ccy: string): string {
  switch (ccy) {
    case "USD": return "$";
    case "EUR": return "€";
    case "GBP": return "£";
    case "JPY": return "¥";
    case "CNY": return "CN¥";
    case "CAD": return "C$";
    case "AUD": return "A$";
    case "NZD": return "NZ$";
    case "HKD": return "HK$";
    case "SGD": return "S$";
    case "INR": return "₹";
    case "KRW": return "₩";
    case "BRL": return "R$";
    case "MXN": return "MX$";
    case "TWD": return "NT$";
    case "CHF": return "CHF ";
    default: return `${ccy} `;
  }
}

function fmtMoney(v: number | undefined, ccy: string): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  const neg = v < 0;
  const a = Math.abs(v);
  const sym = ccySymbol(ccy);
  const isZeroDec = ccy === "JPY" || ccy === "KRW";
  const body =
    a >= 1e12
      ? `${(a / 1e12).toFixed(2)}T`
      : a >= 1e9
        ? `${(a / 1e9).toFixed(2)}B`
        : a >= 1e6
          ? `${(a / 1e6).toFixed(2)}M`
          : a >= 1e3
            ? `${(a / 1e3).toFixed(2)}K`
            : isZeroDec
              ? Math.round(a).toLocaleString("en-US")
              : a.toFixed(2);
  return `${neg ? "-" : ""}${sym}${body}`;
}

function fmtPct(v: number | undefined, dec = 2): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  return `${v.toFixed(dec)}%`;
}

function fmtMult(v: number | undefined, dec = 2): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  return `${v.toFixed(dec)}x`;
}

function fmtBps(v: number | undefined): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  return `${v.toFixed(0)} bps`;
}

function cleanLabel(s: string): string {
  return s
    .replace(/[\u0000-\u001f\u007f-\u009f\u200b-\u200f\u202a-\u202e\u2066-\u2069\ufeff]/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function mdCell(s: string, neutralizeFormula = false): string {
  const escaped = cleanLabel(s)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/\\/g, "\\\\")
    .replace(/\|/g, "\\|")
    .replace(/\[/g, "\\[")
    .replace(/\]/g, "\\]")
    .replace(/`/g, "\\`");
  return neutralizeFormula && /^[=+\-@\t\r]/.test(escaped) ? `'${escaped}` : escaped;
}

function detectCurrencyFromText(text: string): string | undefined {
  const t = text;
  if (/(?:CN¥|\bCNY\b|\bRMB\b)/i.test(t)) return "CNY";
  if (/\b(?:GBP|sterling|pounds?)\b|£/i.test(t)) return "GBP";
  if (/\b(?:EUR|euros?)\b|€/i.test(t)) return "EUR";
  if (/\b(?:JPY|yen)\b|¥/i.test(t)) return "JPY";
  if (/\bCAD\b|C\$(?=$|\s|\d|\)|\/|[KMBTkmbt])/i.test(t)) return "CAD";
  if (/\bAUD\b|A\$(?=$|\s|\d|\)|\/|[KMBTkmbt])/i.test(t)) return "AUD";
  if (/\bCHF\b/i.test(t)) return "CHF";
  if (/\bHKD\b|HK\$(?=$|\s|\d|\)|\/|[KMBTkmbt])/i.test(t)) return "HKD";
  if (/\bNZD\b|NZ\$(?=$|\s|\d|\)|\/|[KMBTkmbt])/i.test(t)) return "NZD";
  if (/\bSGD\b|S\$(?=$|\s|\d|\)|\/|[KMBTkmbt])/i.test(t)) return "SGD";
  if (/\bBRL\b|R\$(?=$|\s|\d|\)|\/|[KMBTkmbt])/i.test(t)) return "BRL";
  if (/\bMXN\b|MX\$(?=$|\s|\d|\)|\/|[KMBTkmbt])/i.test(t)) return "MXN";
  if (/\bTWD\b|NT\$(?=$|\s|\d|\)|\/|[KMBTkmbt])/i.test(t)) return "TWD";
  if (/\bKRW\b|₩/i.test(t)) return "KRW";
  if (/\bINR\b|₹/i.test(t)) return "INR";
  if (/\bSEK\b/i.test(t)) return "SEK";
  if (/\bNOK\b/i.test(t)) return "NOK";
  if (/\bDKK\b/i.test(t)) return "DKK";
  if (/\bZAR\b/i.test(t)) return "ZAR";
  if (/\bPLN\b/i.test(t)) return "PLN";
  if (/\bAED\b/i.test(t)) return "AED";
  if (/\bSAR\b/i.test(t)) return "SAR";
  if (/\bUSD\b|US\$(?=$|\s|\d|\)|\/|[KMBTkmbt])|\$/i.test(t)) return "USD";
  return undefined;
}

const CCY_PREFIX_RE =
  "(?:(?:\\b(?:us|ca|au|nz|hk|s|c|a|r|mx|nt|cn))?[$€£¥₹₩]|\\b(?:usd|eur|gbp|cad|aud|nzd|chf|jpy|krw|cny|inr|sgd|hkd|brl|mxn|sek|nok|dkk|zar|twd|pln|aed|sar)\\b)";

function detectBannerScaleFromText(text: string): number | undefined {
  const low = text.toLowerCase();
  if (
    new RegExp(`(?:\\bin\\s+|${CCY_PREFIX_RE}\\s*)(?:billions?|bn\\b|b\\b)`).test(low) ||
    new RegExp(`\\(\\s*(?:${CCY_PREFIX_RE}\\s*(?:billions?|bn|b)|(?:billions?|bn))\\s*\\)`).test(low)
  ) return 1e9;
  if (
    new RegExp(`(?:\\bin\\s+|${CCY_PREFIX_RE}\\s*)(?:millions?|mm\\b|mn\\b|m\\b)`).test(low) ||
    new RegExp(`\\(\\s*(?:${CCY_PREFIX_RE}\\s*(?:millions?|mm|mn|m)|(?:millions?|mm|mn))\\s*\\)`).test(low)
  ) return 1e6;
  if (
    new RegExp(`(?:\\bin\\s+|${CCY_PREFIX_RE}\\s*)(?:thousands?|'?000s?|k\\b)`).test(low) ||
    new RegExp(`\\(\\s*(?:${CCY_PREFIX_RE}\\s*(?:thousands?|'?000s?|k)|thousands?|'?000s?)\\s*\\)`).test(low)
  ) return 1e3;
  // RT190-04: Only reset section scale to 1 on explicit exact-unit phrases (NOT bare "(USD)" on cutoff/metadata rows!)
  if (
    new RegExp(`\\(\\s*(?:(?:in\\s+)?(?:exact(?:\\s+dollars)?|units|whole\\s+dollars)|in\\s+(?:exact\\s+|whole\\s+)?(?:${CCY_PREFIX_RE}|dollars|euros|pounds|yen))\\s*\\)`).test(low) ||
    new RegExp(`\\bin\\s+(?:exact\\s+|whole\\s+)(?:usd|eur|gbp|cad|aud|nzd|chf|jpy|krw|cny|inr|sgd|hkd|brl|mxn|dollars|euros|pounds|yen)\\b`).test(low)
  ) return 1;
  return undefined;
}

function detectRowScaleHint(label: string): number | undefined {
  const low = label.toLowerCase();
  if (new RegExp(`\\(\\s*(?:${CCY_PREFIX_RE}\\s*(?:billions?|bn|b)|(?:billions?|bn))\\s*\\)`).test(low)) return 1e9;
  if (new RegExp(`\\(\\s*(?:${CCY_PREFIX_RE}\\s*(?:millions?|mm|mn|m)|(?:millions?|mm|mn))\\s*\\)`).test(low)) return 1e6;
  if (new RegExp(`\\(\\s*(?:${CCY_PREFIX_RE}\\s*(?:thousands?|'?000s?|k)|thousands?|'?000s?)\\s*\\)`).test(low)) return 1e3;
  if (new RegExp(`\\(\\s*(?:(?:in\\s+)?(?:exact(?:\\s+dollars)?|units|dollars|whole\\s+dollars)|in\\s+(?:exact\\s+|whole\\s+)?${CCY_PREFIX_RE})\\s*\\)`).test(low)) return 1;
  return undefined;
}

function extractCpaceUnit(raw: string): "yrs" | "mos" | "bps" | undefined {
  if (/\d\s*(?:years?|yrs?)\b/i.test(raw)) return "yrs";
  if (/\d\s*(?:months?|mos?)\b/i.test(raw)) return "mos";
  if (/\d\s*(?:bps|bp)\b/i.test(raw)) return "bps";
  return undefined;
}

function stripCpaceUnits(raw: string): string {
  return raw
    .replace(/(\d)\s*(?:years?|yrs?|months?|mos?|bps|bp)\b/gi, "$1")
    .replace(/\b(?:years?|yrs?|months?|mos?|bps|bp)\b/gi, "")
    .replace(/(\d)\s*x\b/gi, "$1")
    .replace(/\s+/g, " ")
    .trim();
}

function parseCellNumeric(cell: XlsxCellModel): {
  value: number;
  isPercentFmt: boolean;
  isAlreadyPctPoints: boolean;
  isBps: boolean;
  inlineSuffixScaled: boolean;
  rawUnit?: "yrs" | "mos" | "bps";
} | undefined {
  if (cell.rawType === "empty" || cell.rawType === "boolean" || cell.rawType === "error") return undefined;
  const rawVal = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof rawVal === "number" && Number.isFinite(rawVal)) {
    const nfScale = Number(cell.numFmtScale || 1n);
    // RT190-03: In OOXML `#,##0,,"M"`, rawVal is already full unscaled units — mark inlineSuffixScaled so banner doesn't double-scale!
    return {
      value: rawVal,
      isPercentFmt: Boolean(cell.isPercentFmt),
      isAlreadyPctPoints: false,
      isBps: false,
      inlineSuffixScaled: Boolean(cell.inlineSuffixScaled) || nfScale > 1,
    };
  }
  if (typeof rawVal === "string") {
    const trimmed = rawVal.trim();
    if (!trimmed || /^[-—–]+$/.test(trimmed)) return undefined;
    const isPct = /%/.test(trimmed);
    const rawUnit = extractCpaceUnit(trimmed);
    const isBps = rawUnit === "bps" || /\bbps?\b/i.test(trimmed);
    const cleaned = stripCpaceUnits(trimmed);
    const parsed = parseFinancialNumber(cleaned, { bannerScale: 1n });
    if (!parsed || parsed.isZeroDash) return undefined;
    const val = Number(parsed.valueMicro) / 1e6;
    if (!Number.isFinite(val)) return undefined;
    return {
      value: val,
      isPercentFmt: false,
      isAlreadyPctPoints: isPct || parsed.isPercent,
      isBps: isBps || parsed.isBps,
      inlineSuffixScaled: parsed.scaleMultiplier > 1n,
      rawUnit,
    };
  }
  return undefined;
}

function normalizePct(val: number, fromPercentFmt?: boolean, isAlreadyPctPoints?: boolean, maxDecimalCutoff = 1.0, labelHasPct = false): number {
  if (isAlreadyPctPoints) return val;
  // RT190-20: Excel percent-formatted cells ALWAYS store decimal fractions (e.g. 2.0 = 200%, 0.18 = 18%)!
  if (fromPercentFmt) return val * 100;
  // RT190-14: When label explicitly has (%) and cutoff is low (< 0.5, e.g. delinquency/reserve), only scale values <= 0.10 so "0.20" under "Delinquency (%)" stays 0.20%!
  const effectiveCutoff = labelHasPct && maxDecimalCutoff < 0.5 ? Math.min(maxDecimalCutoff, 0.1) : maxDecimalCutoff;
  if (Math.abs(val) > 0 && Math.abs(val) <= effectiveCutoff) return val * 100;
  return val;
}

function normalizeBps(val: number, fromPercentFmt?: boolean, isAlreadyPctPoints?: boolean, isBps?: boolean, labelHasBps?: boolean, labelHasPct?: boolean): number {
  if (isBps) return val;
  if (isAlreadyPctPoints) return val * 100; // e.g. "0.35%" -> 35 bps
  if (fromPercentFmt) return val * 10_000;
  if (labelHasBps) return val;
  // RT190-14: Consistent percentage-point conversion when label has (%): "0.30" under "Excess Spread (%)" = 0.30% = 30 bps, "0.20" under "Servicing Fee (%)" = 0.20% = 20 bps (and 0.0020 -> 20 bps)!
  if (labelHasPct) return Math.abs(val) > 0 && Math.abs(val) <= 0.05 ? val * 10_000 : val * 100;
  if (Math.abs(val) > 0 && Math.abs(val) <= 0.05) return val * 10_000;
  if (Math.abs(val) > 0.05 && Math.abs(val) <= 5.0) return val * 100; // e.g. unlabeled 0.35 (percent pts) -> 35 bps
  return val;
}

function parseConsentFlag(raw: string | boolean | undefined): boolean | undefined {
  if (typeof raw === "boolean") return raw;
  if (!raw) return undefined;
  const s = cleanLabel(raw).toLowerCase();
  if (/^(?:yes|y|true|consented|obtained|executed|waived|no\s+mortgage|unencumbered|n\/a\s*\(unencumbered\))$/.test(s)) return true;
  if (/^(?:no|n|false|pending|missing|unconsented|required|declined|denied|tbd|in\s+progress|outstanding|none)$/.test(s)) return false;
  return undefined;
}

function normalizePropertyGroup(name: string): string {
  // RT190-10: Strip ONLY legal-entity suffixes & trailing retrofit/C-PACE tags (NEVER core property identity nouns like hotel/tower/plaza/apartments!)
  return cleanLabel(name)
    .toLowerCase()
    .replace(/\b(?:llc|l\.l\.c\.|inc\.?|corp\.?|corporation|lp|l\.p\.|ltd\.?|owner|borrower|retrofit|c[\s-]*pace)\b/gi, "")
    .replace(/[^a-z0-9]+/g, " ")
    .trim();
}

const US_STATE_CODES = new Set([
  "AL", "AK", "AZ", "AR", "CA", "CO", "CT", "DE", "DC", "FL", "GA", "HI", "ID", "IL", "IN", "IA",
  "KS", "KY", "LA", "ME", "MD", "MA", "MI", "MN", "MS", "MO", "MT", "NE", "NV", "NH", "NJ", "NM",
  "NY", "NC", "ND", "OH", "OK", "OR", "PA", "PR", "RI", "SC", "SD", "TN", "TX", "UT", "VT", "VA",
  "WA", "WV", "WI", "WY",
]);

function hasCpaceAnchor(corpus: string): boolean {
  const low = corpus.toLowerCase();
  // RT190-05: Strip negated mentions like "C-PACE Permitted: No" or "No C-PACE" before checking PACE anchors!
  const cleanedLow = low.replace(/(?:c[\s-]*pace\s+permitted\s*:\s*no|\bno\s+c[\s-]*pace\b|\bwithout\s+c[\s-]*pace\b|\bc[\s-]*pace\s+(?:prohibited|excluded|not\s+permitted)\b)/gi, " ");
  const hasStrictPaceAnchor =
    /(?:\bc[\s-]*pace\b|commercial\s+pace\b|property[\s-]+assessed\s+clean\s+energy|pace\s+assessment|pace\s+(?:bond|abs|securitization|trust|lien|program)|nuveen\s+green\s+capital|petros\s+pace|counterpointe\s+sre|stonehill\s+pace|pace\s+loan\s+group)/i.test(cleanedLow);
  const isUnrelated =
    /(?:§\s*6418|section\s+6418|tax[\s-]+credit\s+transfer|offshore\s+wind|nuclear\s+smr|lng\s+liquefaction|ftth|fiber[\s-]+to[\s-]+the[\s-]+home|mortgage\s+warehouse|rmbs|semiconductor\s+fab|clean\s+hydrogen)/i.test(cleanedLow) &&
    !hasStrictPaceAnchor;
  if (isUnrelated) return false;

  let hits = 0;
  if (hasStrictPaceAnchor) hits += 3;
  if (/(?:savings[\s-]+to[\s-]+investment|\bsir\b|weighted[\s-]+(?:average|avg\.?)\s+useful\s+life|\bwul\b|useful\s+life)/i.test(cleanedLow)) hits += 2;
  if (/(?:lender\s+consent|mortgage\s+lender\s+consent|tax[\s-]+lien|super[\s-]+priority|combined\s+ltv|\bcltv\b|pace\s+ltv|assessment[\s-]+to[\s-]+value)/i.test(cleanedLow)) hits += 2;
  if (/(?:overcollateralization|excess\s+spread|tax\s+collection\s+rate|capitalized\s+interest|assessment\s+balance|special\s+assessment)/i.test(cleanedLow)) hits += 1;
  return hasStrictPaceAnchor && hits >= 4;
}

interface ExtractedMetric {
  value: number;
  ref: CpaceCellRef;
  rawLabel: string;
}

interface ParsedCpaceSchedule {
  currency: string;
  periodLabel: string;
  hasAnchor: boolean;
  metrics: {
    poolAssessmentBalance?: ExtractedMetric;
    totalPropertyValue?: ExtractedMetric;
    seniorMortgageBalance?: ExtractedMetric;
    paceLtvPct?: ExtractedMetric;
    combinedLtvPct?: ExtractedMetric;
    lenderConsentPct?: ExtractedMetric;
    cumulativeEnergySavings?: ExtractedMetric;
    annualEnergySavings?: ExtractedMetric;
    savingsToInvestmentRatio?: ExtractedMetric;
    weightedAvgUsefulLifeYrs?: ExtractedMetric;
    assessmentTermYrs?: ExtractedMetric;
    capInterestReserve?: ExtractedMetric;
    capInterestMonths?: ExtractedMetric;
    annualPropertyNoi?: ExtractedMetric;
    seniorDebtService?: ExtractedMetric;
    annualPaceAssessment?: ExtractedMetric;
    combinedDscr?: ExtractedMetric;
    taxCollectionRatePct?: ExtractedMetric;
    taxDelinquencyPct?: ExtractedMetric;
    classANotes?: ExtractedMetric;
    classBNotes?: ExtractedMetric;
    subordinateNotes?: ExtractedMetric;
    totalAbsNotes?: ExtractedMetric;
    initialOcPct?: ExtractedMetric;
    poolWacPct?: ExtractedMetric;
    waNoteCouponPct?: ExtractedMetric;
    servicingFeeBps?: ExtractedMetric;
    excessSpreadBps?: ExtractedMetric;
    liquidityReserveAmt?: ExtractedMetric;
    liquidityReservePct?: ExtractedMetric;
    annualAbsDebtService?: ExtractedMetric;
    absDscr?: ExtractedMetric;
  };
  assets: CpaceAssetRow[];
  formulaErrors: CpaceCellRef[];
  staleCells: CpaceCellRef[];
  warnings: string[];
}

function classifyCpaceMetricRow(
  rawLabel: string,
  val: number,
  isPctFmt: boolean,
  isAlreadyPctPoints: boolean,
  isBps: boolean,
  inlineSuffixScaled: boolean,
  effectiveScale: number,
  ref: CpaceCellRef,
  out: ParsedCpaceSchedule["metrics"],
  rawUnit?: "yrs" | "mos" | "bps",
): boolean {
  const lbl = cleanLabel(rawLabel);
  const low = lbl.toLowerCase();
  const rowScaleHint = detectRowScaleHint(lbl);
  const moneyScale = inlineSuffixScaled ? 1 : (rowScaleHint ?? effectiveScale);
  const moneyVal = val * moneyScale;
  const labelHasPct = /%|(?:\b(?:pct|percent)\b)/i.test(low);
  const labelHasBps = /\bbps?\b/i.test(low);
  // RT190-02: Never let "Cap-I" (Capitalized Interest) match `\bcap\b`!
  const isCovenantOrLimit = /\b(?:min(?:imum)?|max(?:imum)?|covenant|floor|ceiling|trigger|threshold|limit|cap(?!\s*[-–]?\s*i\b|\s+rate\b)|requirement)\b|[<>]/i.test(low);

  const setIfEmpty = (key: keyof ParsedCpaceSchedule["metrics"], v: number) => {
    if (out[key] === undefined) out[key] = { value: v, ref, rawLabel: lbl };
  };

  // RT190-06: Match specific rate/delinquency/collection/coupon rows BEFORE broad balance matchers!
  if (/(?:(?:municipal\s+|property\s+)?tax\s+collection\s+rate|assessment\s+collection\s+rate)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("taxCollectionRatePct", normalizePct(val, isPctFmt, isAlreadyPctPoints, 1.0, labelHasPct));
    return true;
  }
  if (/(?:(?:property\s+|c[\s-]*pace\s+)?(?:tax|assessment)\s+delinquenc(?:y|ies)(?:\s+rate)?)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("taxDelinquencyPct", normalizePct(val, isPctFmt, isAlreadyPctPoints, 0.25, labelHasPct));
    return true;
  }
  if (/(?:(?:pool\s+|(?:c[\s-]*pace\s+)?assessment\s+|weighted[\s-]+(?:average|avg\.?)\s+|wa\s+)(?:coupon|interest\s+rate|\bwac\b)|pool\s+wac)/i.test(low) && !/note|bond|abs|tranche/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("poolWacPct", normalizePct(val, isPctFmt, isAlreadyPctPoints, 0.3, labelHasPct));
    return true;
  }

  // 1. Lien-to-Value, CLTV & Senior Lender Consent
  if (/(?:combined\s+(?:ltv|loan[\s-]+to[\s-]+value)|\bcltv\b|total\s+ltv\s*\(?(?:senior|mortgage)\s*\+\s*(?:c[\s-]*)?pace)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("combinedLtvPct", normalizePct(val, isPctFmt, isAlreadyPctPoints, 1.0, labelHasPct));
    return true;
  }
  if (/(?:(?:c[\s-]*)?pace\s+(?:ltv|assessment[\s-]+to[\s-]+value)|assessment[\s-]+to[\s-]+value(?:\s+ratio)?)/i.test(low) && !/combined|cltv/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("paceLtvPct", normalizePct(val, isPctFmt, isAlreadyPctPoints, 1.0, labelHasPct));
    return true;
  }
  if (/(?:(?:senior\s+)?(?:mortgage\s+)?lender\s+consent(?:\s+(?:coverage|rate|share|ratio))?)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("lenderConsentPct", normalizePct(val, isPctFmt, isAlreadyPctPoints, 1.0, labelHasPct));
    return true;
  }
  if (/(?:(?:total\s+|pool\s+|aggregate\s+|initial\s+)?(?:c[\s-]*)?pace\s+assessment(?:\s+(?:pool\s+)?(?:balance|principal|amount))?|pool\s+assessment\s+balance|total\s+assessment\s+balance)/i.test(low) && !/(?:annual|payment|installment|%|ltv|ratio|term|life|service|delinquenc|collection|coupon|rate|wac|spread|reserve|yield|count|price|interest)/i.test(low)) {
    setIfEmpty("poolAssessmentBalance", moneyVal);
    return true;
  }
  if (/(?:(?:total\s+|as[\s-]+stabilized\s+|appraised\s+|aggregate\s+)?property\s+(?:appraised\s+)?value|as[\s-]+stabilized\s+value|appraised\s+collateral\s+value)/i.test(low) && !/(?:%|ltv|ratio|to[\s-]+value|appreciation|growth|change|decline|haircut|discount|psf|per\s+sf)/i.test(low)) {
    setIfEmpty("totalPropertyValue", moneyVal);
    return true;
  }
  if (/(?:(?:existing\s+|total\s+|aggregate\s+)?senior\s+mortgage(?:\s+(?:debt|balance|loan))?|first[\s-]+lien\s+mortgage\s+balance)/i.test(low) && !/(?:%|rate|service|dscr|consent|ltv|spread|coupon|margin|interest|yield|term|maturity)/i.test(low)) {
    setIfEmpty("seniorMortgageBalance", moneyVal);
    return true;
  }

  // 2. Statutory SIR, Useful Life & Cap-I Reserve
  if (/(?:savings[\s-]+to[\s-]+investment(?:\s+ratio)?|\bsir\b)/i.test(low) && !isCovenantOrLimit && !/(?:\$|€|£|usd)/i.test(low)) {
    setIfEmpty("savingsToInvestmentRatio", val);
    return true;
  }
  if (/(?:(?:cumulative|lifetime|total\s+projected|total)\s+(?:energy|utility|water|resiliency)\s+(?:cost\s+)?savings)/i.test(low) && !/(?:annual|%|ratio|sir)/i.test(low)) {
    setIfEmpty("cumulativeEnergySavings", moneyVal);
    return true;
  }
  if (/(?:annual\s+(?:energy|utility|water|resiliency)\s+(?:cost\s+)?savings)/i.test(low) && !/(?:cumulative|lifetime|%|ratio|sir)/i.test(low)) {
    setIfEmpty("annualEnergySavings", moneyVal);
    return true;
  }
  if (/(?:(?:weighted[\s-]+(?:average|avg\.?)|wa|eul|expected)\s+(?:equipment\s+|measure\s+)?useful\s+life|\bwul\b|\beul\b)/i.test(low) && !isCovenantOrLimit) {
    const yrs = rawUnit === "mos" || (!rawUnit && /\bmos?\b|\bmonths?\b/i.test(low)) ? val / 12 : val;
    setIfEmpty("weightedAvgUsefulLifeYrs", yrs);
    return true;
  }
  if (/(?:(?:(?:c[\s-]*)?pace\s+)?assessment\s+(?:term|tenor|maturity|amortization\s+term)|(?:wa|weighted[\s-]+(?:average|avg\.?))\s+assessment\s+(?:term|maturity))/i.test(low) && !isCovenantOrLimit) {
    const yrs = rawUnit === "mos" || (!rawUnit && /\bmos?\b|\bmonths?\b/i.test(low)) ? val / 12 : val;
    setIfEmpty("assessmentTermYrs", yrs);
    return true;
  }
  if (/(?:(?:capitalized|cap[\s-]*i)\s+(?:interest\s+)?(?:reserve\s+)?(?:runway|months?|period)|cap[\s-]*i\s+(?:runway|months?))/i.test(low) && !isCovenantOrLimit && !/(?:\$|€|£|usd|balance|amount)/i.test(low)) {
    const mos = rawUnit === "yrs" || (!rawUnit && /\byrs?\b|\byears?\b/i.test(low)) ? val * 12 : val;
    setIfEmpty("capInterestMonths", mos);
    return true;
  }
  if (/(?:(?:capitalized|cap[\s-]*i)\s+interest\s+reserve(?:\s+balance|\s+amount)?|construction\s+interest\s+holdback)/i.test(low) && !/(?:months?|mos?|runway|%)/i.test(low)) {
    setIfEmpty("capInterestReserve", moneyVal);
    return true;
  }

  // 3. Property NOI, Combined DSCR & Tax Collections
  if (/(?:(?:annual\s+|stabilized\s+|aggregate\s+|property\s+)?(?:net\s+operating\s+income|\bnoi\b))/i.test(low) && !/(?:%|margin|yield|dscr|ratio)/i.test(low)) {
    setIfEmpty("annualPropertyNoi", moneyVal);
    return true;
  }
  if (/(?:(?:annual\s+)?senior\s+(?:mortgage\s+)?debt\s+service)/i.test(low) && !/(?:dscr|coverage|ratio|abs|note|bond)/i.test(low)) {
    setIfEmpty("seniorDebtService", moneyVal);
    return true;
  }
  if (/(?:annual\s+(?:c[\s-]*)?pace\s+(?:assessment|payment|installment|collections?)|scheduled\s+(?:c[\s-]*)?pace\s+assessment)/i.test(low) && !/(?:%|ltv|term|life|dscr|ratio)/i.test(low)) {
    setIfEmpty("annualPaceAssessment", moneyVal);
    return true;
  }
  if (/(?:combined\s+(?:property\s+)?dscr|property\s+combined\s+dscr|total\s+property\s+dscr)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("combinedDscr", val);
    return true;
  }

  // 4. C-PACE ABS Securitization Tranches, OC, Excess Spread & DSCR
  // RT190-06: Accumulate sub-tranches (Class A-1 + Class A-2) instead of dropping Class A-2!
  if (/(?:class\s+a(?:[\s-]*[123])?\s+(?:(?:abs|c[\s-]*pace|pace|senior)\s+){0,2}(?:notes?|bonds?|tranche))/i.test(low) && !/(?:%|coupon|rate|spread|interest|service|maturity|term|wal|rating|price|subordination|count)/i.test(low)) {
    if (out.classANotes === undefined) {
      out.classANotes = { value: moneyVal, ref, rawLabel: lbl };
    } else if (/class\s+a[\s-]*[123]/i.test(low) && out.classANotes.rawLabel.toLowerCase() !== low) {
      out.classANotes = { value: out.classANotes.value + moneyVal, ref: out.classANotes.ref, rawLabel: `${out.classANotes.rawLabel} + ${lbl}` };
    }
    return true;
  }
  if (/(?:class\s+b(?:[\s-]*[12])?\s+(?:(?:abs|c[\s-]*pace|pace|mezzanine)\s+){0,2}(?:notes?|bonds?|tranche))/i.test(low) && !/(?:%|coupon|rate|spread|interest|service|maturity|term|wal|rating|price|subordination|count)/i.test(low)) {
    if (out.classBNotes === undefined) {
      out.classBNotes = { value: moneyVal, ref, rawLabel: lbl };
    } else if (/class\s+b[\s-]*[12]/i.test(low) && out.classBNotes.rawLabel.toLowerCase() !== low) {
      out.classBNotes = { value: out.classBNotes.value + moneyVal, ref: out.classBNotes.ref, rawLabel: `${out.classBNotes.rawLabel} + ${lbl}` };
    }
    return true;
  }
  if (/(?:(?:class\s+c|subordinate(?:d)?|junior)\s+(?:(?:abs|c[\s-]*pace|pace)\s+){0,2}(?:notes?|bonds?|tranche))/i.test(low) && !/(?:%|coupon|rate|spread|interest|service|maturity|term|wal|rating|price|subordination|count)/i.test(low)) {
    setIfEmpty("subordinateNotes", moneyVal);
    return true;
  }
  if (/(?:total\s+(?:c[\s-]*)?(?:pace\s+)?(?:abs\s+)?(?:notes?|bonds?)(?:\s+issued|\s+balance)?|aggregate\s+(?:abs\s+)?(?:notes?|bonds?))/i.test(low) && !/(?:%|coupon|rate|service|dscr|reserve|interest|spread|yield|count|maturity|term|wal|price)/i.test(low)) {
    setIfEmpty("totalAbsNotes", moneyVal);
    return true;
  }
  if (/(?:(?:initial\s+|closing\s+|pool\s+)?(?:overcollateralization|\boc\b)(?:\s+ratio|\s+pct|\s+%)?)/i.test(low) && !isCovenantOrLimit && !/(?:\$|€|£|usd|amount|balance|shortfall|deficit|haircut|test|cure|trigger|target)/i.test(low)) {
    setIfEmpty("initialOcPct", normalizePct(val, isPctFmt, isAlreadyPctPoints, 0.5, labelHasPct));
    return true;
  }
  if (/(?:(?:weighted[\s-]+(?:average|avg\.?)|wa)\s+(?:abs\s+|bond\s+)?note\s+(?:coupon|rate)|wa\s+bond\s+coupon|blended\s+note\s+coupon)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("waNoteCouponPct", normalizePct(val, isPctFmt, isAlreadyPctPoints, 0.3, labelHasPct));
    return true;
  }
  if (/(?:(?:annual\s+|master\s+)?(?:servicing|administration|trustee)\s+(?:(?:&|and|\+)\s*(?:admin(?:istration)?|servicing)\s+)?fee(?:\s+rate)?)/i.test(low) && !isCovenantOrLimit && !/(?:\$|€|£|usd|amount|expense)/i.test(low)) {
    setIfEmpty("servicingFeeBps", normalizeBps(val, isPctFmt, isAlreadyPctPoints, isBps, labelHasBps, labelHasPct));
    return true;
  }
  if (/(?:(?:net\s+|initial\s+|annualized\s+)?excess\s+spread)/i.test(low) && !isCovenantOrLimit && !/(?:\$|€|£|usd|amount)/i.test(low)) {
    setIfEmpty("excessSpreadBps", normalizeBps(val, isPctFmt, isAlreadyPctPoints, isBps, labelHasBps, labelHasPct));
    return true;
  }
  if (/(?:(?:liquidity|debt\s+service)\s+reserve\s+(?:account\s+)?(?:\(\s*(?:%|pct|percent)\s*\)|%|pct|percent|ratio|coverage))/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("liquidityReservePct", normalizePct(val, isPctFmt, isAlreadyPctPoints, 0.25, labelHasPct));
    return true;
  }
  if (/(?:(?:liquidity|debt\s+service)\s+reserve\s+(?:account|balance|amount|funded))/i.test(low) && !/(?:%|pct|ratio|months?|mos?)/i.test(low)) {
    setIfEmpty("liquidityReserveAmt", moneyVal);
    return true;
  }
  if (/(?:annual\s+(?:abs|bond|note|securitization)\s+debt\s+service|scheduled\s+(?:abs|note|bond)\s+debt\s+service)/i.test(low) && !/(?:dscr|coverage|ratio|reserve)/i.test(low)) {
    setIfEmpty("annualAbsDebtService", moneyVal);
    return true;
  }
  if (/(?:(?:abs|bond|securitization|trust)\s+dscr|debt\s+service\s+coverage\s+ratio\s*\(\s*abs\s*\))/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("absDscr", val);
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

function parseCpaceWorkbook(wb: XlsxWorkbookModel, opts: CpaceAuditOptions): ParsedCpaceSchedule {
  const warnings: string[] = [];
  const formulaErrors: CpaceCellRef[] = [];
  const staleCells: CpaceCellRef[] = [];
  const metrics: ParsedCpaceSchedule["metrics"] = {};
  const assets: CpaceAssetRow[] = [];

  const corpusParts: string[] = [wb.fileName];
  for (const sheet of wb.sheets) {
    if (sheet.hidden) continue;
    corpusParts.push(sheet.name);
    for (const cell of sheet.cells.values()) {
      if (
        cell.rawType === "error" ||
        cell.staleCheckStatus === "EVAL_ERROR" ||
        (typeof cell.evaluatedValue === "string" && /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|NULL!|CALC!|SPILL!)$/i.test(cell.evaluatedValue)) ||
        (typeof cell.cachedValue === "string" && /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|NULL!|CALC!|SPILL!)$/i.test(cell.cachedValue))
      ) {
        formulaErrors.push({ sheet: sheet.name, address: cell.address });
      } else if (cell.staleCheckStatus === "STALE_CACHE") {
        staleCells.push({ sheet: sheet.name, address: cell.address });
      }
      const v = cell.evaluatedValue ?? cell.cachedValue;
      if (typeof v === "string" && v.trim()) corpusParts.push(v.trim());
    }
  }
  const corpus = corpusParts.join(" | ");
  const hasAnchor = hasCpaceAnchor(corpus);
  const currency = (opts.currency && VALID_CURRENCIES.has(opts.currency.toUpperCase())
    ? opts.currency.toUpperCase()
    : detectCurrencyFromText(corpus)) ?? "USD";

  let periodLabel = "Current Securitization Cutoff";
  const periodMatch = corpus.match(/\b((?:Q[1-4]\s*20\d{2})|(?:FY\s*20\d{2})|(?:20\d{2}[-/]\d{2}[-/]\d{2}))\b/i);
  if (periodMatch) periodLabel = periodMatch[1]!;

  let capturedPrimaryAssets = false;

  for (const sheet of wb.sheets) {
    if (sheet.hidden) continue;
    const isBannerLikeRow = (rCells: XlsxCellModel[]) =>
      rCells.length > 0 &&
      rCells.some((c) => typeof (c.evaluatedValue ?? c.cachedValue) === "string") &&
      rCells.every((c) => {
        const v = c.evaluatedValue ?? c.cachedValue;
        return typeof v === "string" || (typeof v === "number" && Number.isInteger(v) && v >= 1990 && v <= 2100);
      });

    let sheetScale = 1;
    const topTexts: string[] = [sheet.name];
    for (let r = 1; r <= Math.min(5, sheet.rowCount); r++) {
      const rCells: XlsxCellModel[] = [];
      for (let c = 1; c <= Math.min(10, sheet.colCount); c++) {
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

    type AssetColMap = {
      name: number;
      state?: number;
      type?: number;
      bal?: number;
      val?: number;
      ltv?: number;
      sir?: number;
      consent?: number;
      share?: number;
    };
    let currentSectionScale = sheetScale;
    let inAssetTable = false;
    let aCols: AssetColMap | null = null;
    let aBalScale = sheetScale;
    let aValScale = sheetScale;
    const sheetAssets: CpaceAssetRow[] = [];

    for (let r = 1; r <= sheet.rowCount; r++) {
      const rowCells: XlsxCellModel[] = [];
      for (let c = 1; c <= sheet.colCount; c++) {
        const cell = sheet.cells.get(`${colNumToLetter(c)}${r}`);
        if (cell && cell.rawType !== "empty") rowCells.push(cell);
      }
      if (rowCells.length === 0) {
        if (inAssetTable) {
          inAssetTable = false;
          aCols = null;
        }
        continue;
      }
      const rowText = rowCells.map((c) => { const v = c.evaluatedValue ?? c.cachedValue; return typeof v === "string" ? v : ""; }).join(" ").trim();
      const allTextRow = rowCells.every((c) => typeof (c.evaluatedValue ?? c.cachedValue) === "string");

      if (isBannerLikeRow(rowCells)) {
        const secScale = detectBannerScaleFromText(rowText);
        if (secScale !== undefined) currentSectionScale = secScale;
      }

      const looksLikeAssetHeader =
        allTextRow &&
        rowCells.length >= 3 &&
        /(?:property(?:\s+name)?|asset(?:\s+name)?|building|project|borrower)/i.test(rowText) &&
        /(?:assessment|balance|principal|share|%|ltv|sir|state)/i.test(rowText) &&
        !/\b(?:limit|cap|covenant|max(?:imum)?|min(?:imum)?)\b/i.test(rowText);

      if (looksLikeAssetHeader) {
        // RT190-11: Ignore secondary asset tables on the SAME sheet once primary asset block is already captured!
        if (sheetAssets.length > 0 || capturedPrimaryAssets) {
          inAssetTable = false;
          aCols = null;
          warnings.push(`Ignored secondary C-PACE asset table on sheet "${sheet.name}" (row ${r}) to avoid double-counting.`);
          continue;
        }
        const mapped: AssetColMap = { name: rowCells[0]!.col };
        aBalScale = currentSectionScale;
        aValScale = currentSectionScale;
        for (const c of rowCells) {
          const txt = cleanLabel(String(c.evaluatedValue ?? c.cachedValue ?? "")).toLowerCase();
          if (/(?:property|asset|building|project|borrower)/i.test(txt) && !/(?:type|sector|value|assessment|balance|ltv|share|%|state|\bgroup\b)/i.test(txt)) {
            mapped.name = c.col;
          } else if (/(?:(?:property\s+)?state$|^state\b|jurisdiction|municipality|state\s*\/)/i.test(txt)) {
            mapped.state = c.col;
          } else if (/(?:property\s+type|asset\s+type|sector|use\s+type)/i.test(txt)) {
            mapped.type = c.col;
          } else if (/(?:ltv|assessment[\s-]+to[\s-]+value)/i.test(txt)) {
            mapped.ltv = c.col;
          } else if (/(?:\bsir\b|savings[\s-]+to[\s-]+inv)/i.test(txt)) {
            mapped.sir = c.col;
          } else if (/(?:consent|lender\s+consent)/i.test(txt)) {
            mapped.consent = c.col;
          } else if (/(?:(?:property|appraised|stabilized|market)\s+value)/i.test(txt) && !/ltv|to[\s-]+value/i.test(txt)) {
            mapped.val = c.col;
            const vs = detectRowScaleHint(txt);
            if (vs !== undefined) aValScale = vs;
          } else if (/(?:assessment|balance|principal|amount)/i.test(txt) && !/%|share|ltv|value/i.test(txt)) {
            mapped.bal = c.col;
            const bs = detectRowScaleHint(txt);
            if (bs !== undefined) aBalScale = bs;
          } else if (/(?:share|mix|%|pct|weight)/i.test(txt) && !/ltv|consent/i.test(txt)) {
            mapped.share = c.col;
          }
        }
        inAssetTable = true;
        aCols = mapped;
        continue;
      }

      if (inAssetTable && aCols) {
        const nameCell = sheet.cells.get(`${colNumToLetter(aCols.name)}${r}`);
        const nameStr = cleanLabel(String(nameCell?.evaluatedValue ?? nameCell?.cachedValue ?? ""));
        // RT190-11: Match total/subtotal summary rows accurately without stopping on properties like "Total Health Tower"!
        const isTotalRow =
          !nameStr ||
          /^(?:(?:portfolio|pool|c[\s-]*pace|combined|grand)\s+)?(?:total|subtotal|sum)\b(?:\s*:|\s*$|\s+(?:c[\s-]*pace|pool|balance|assets?|properties|portfolio|assessments?)\b)|^(?:all\s+(?:properties|assets)|aggregate|weighted\s+average)\b/i.test(nameStr);
        if (isTotalRow) {
          inAssetTable = false;
          aCols = null;
          continue;
        }
        const refs: CpaceCellRef[] = [];
        if (nameCell) refs.push({ sheet: sheet.name, address: nameCell.address, label: nameStr });
        let state: string | undefined;
        let propertyType: string | undefined;
        let assessmentBalance: number | undefined;
        let propertyValue: number | undefined;
        let paceLtvPct: number | undefined;
        let sir: number | undefined;
        let lenderConsent: boolean | undefined;
        let sharePct: number | undefined;

        if (aCols.state !== undefined) {
          const sc = sheet.cells.get(`${colNumToLetter(aCols.state)}${r}`);
          const sv = cleanLabel(String(sc?.evaluatedValue ?? sc?.cachedValue ?? ""));
          if (sv) state = sv.toUpperCase();
        }
        if (aCols.type !== undefined) {
          const tc = sheet.cells.get(`${colNumToLetter(aCols.type)}${r}`);
          const tv = cleanLabel(String(tc?.evaluatedValue ?? tc?.cachedValue ?? ""));
          if (tv) propertyType = tv;
        }
        if (aCols.bal !== undefined) {
          const bc = sheet.cells.get(`${colNumToLetter(aCols.bal)}${r}`);
          if (bc) {
            const p = parseCellNumeric(bc);
            if (p) {
              assessmentBalance = p.inlineSuffixScaled ? p.value : p.value * aBalScale;
              refs.push({ sheet: sheet.name, address: bc.address, label: `${nameStr} Assessment` });
            }
          }
        }
        if (aCols.val !== undefined) {
          const vc = sheet.cells.get(`${colNumToLetter(aCols.val)}${r}`);
          if (vc) {
            const p = parseCellNumeric(vc);
            if (p) propertyValue = p.inlineSuffixScaled ? p.value : p.value * aValScale;
          }
        }
        if (aCols.ltv !== undefined) {
          const lc = sheet.cells.get(`${colNumToLetter(aCols.ltv)}${r}`);
          if (lc) {
            const p = parseCellNumeric(lc);
            if (p) paceLtvPct = normalizePct(p.value, p.isPercentFmt, p.isAlreadyPctPoints);
          }
        }
        if (aCols.sir !== undefined) {
          const rc = sheet.cells.get(`${colNumToLetter(aCols.sir)}${r}`);
          if (rc) {
            const p = parseCellNumeric(rc);
            if (p) sir = p.value;
          }
        }
        if (aCols.consent !== undefined) {
          const cc = sheet.cells.get(`${colNumToLetter(aCols.consent)}${r}`);
          const cv = cc?.evaluatedValue ?? cc?.cachedValue;
          if (typeof cv === "boolean" || typeof cv === "string") {
            const parsedConsent = parseConsentFlag(cv);
            // RT190-07: Unknown/unrecognized consent string in an explicit Consent column fails closed as unconsented (false)!
            lenderConsent = parsedConsent !== undefined ? parsedConsent : false;
          } else {
            lenderConsent = false;
          }
        }
        if (aCols.share !== undefined) {
          const shc = sheet.cells.get(`${colNumToLetter(aCols.share)}${r}`);
          if (shc) {
            const p = parseCellNumeric(shc);
            if (p) {
              sharePct = normalizePct(p.value, p.isPercentFmt, p.isAlreadyPctPoints);
              refs.push({ sheet: sheet.name, address: shc.address, label: `${nameStr} Share` });
            }
          }
        }
        if (assessmentBalance !== undefined || sharePct !== undefined) {
          sheetAssets.push({
            property: nameStr,
            propertyGroup: normalizePropertyGroup(nameStr) || nameStr.toLowerCase(),
            state,
            propertyType,
            assessmentBalance,
            propertyValue,
            paceLtvPct,
            sir,
            lenderConsent,
            sharePct,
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
      classifyCpaceMetricRow(
        label,
        parsed.value,
        parsed.isPercentFmt,
        parsed.isAlreadyPctPoints,
        parsed.isBps,
        parsed.inlineSuffixScaled,
        effectiveScale,
        { sheet: sheet.name, address: numCell.address, label },
        metrics,
        parsed.rawUnit,
      );
    }

    if (sheetAssets.length > 0) {
      if (!capturedPrimaryAssets) {
        assets.push(...sheetAssets);
        capturedPrimaryAssets = true;
      } else {
        warnings.push(`Ignored secondary C-PACE asset schedule on sheet "${sheet.name}" (${sheetAssets.length} rows) to avoid double-counting.`);
      }
    }
  }

  return { currency, periodLabel, hasAnchor, metrics, assets, formulaErrors, staleCells, warnings };
}

function parseCpacePdf(pdf: PdfExtractionResult, opts: CpaceAuditOptions): ParsedCpaceSchedule {
  const warnings: string[] = [];
  const metrics: ParsedCpaceSchedule["metrics"] = {};
  const assets: CpaceAssetRow[] = [];

  const corpusParts: string[] = [pdf.fileName];
  for (const t of pdf.tables) {
    corpusParts.push(t.title, t.bannerText ?? "", ...t.headers);
    for (const r of t.rows) corpusParts.push(r.label);
  }
  for (const c of pdf.narrativeClaims) corpusParts.push(c.label, c.contextSnippet);
  const corpus = corpusParts.join(" | ");
  const hasAnchor = hasCpaceAnchor(corpus);
  const currency = (opts.currency && VALID_CURRENCIES.has(opts.currency.toUpperCase())
    ? opts.currency.toUpperCase()
    : detectCurrencyFromText(corpus)) ?? "USD";

  let periodLabel = "Current Securitization Cutoff";
  const periodMatch = corpus.match(/\b((?:Q[1-4]\s*20\d{2})|(?:FY\s*20\d{2})|(?:20\d{2}[-/]\d{2}[-/]\d{2}))\b/i);
  if (periodMatch) periodLabel = periodMatch[1]!;

  // RT190-08: Align PDF isNonBannerRow with classifyCpaceMetricRow (including Servicing & Admin Fee, Reserve Account %, Cap-I Months, Assessment Collection/Delinquency)
  const isNonBannerRow = (l: string) =>
    /(?:ltv|cltv|assessment[\s-]+to[\s-]+value|lender\s+consent|savings[\s-]+to[\s-]+investment|\bsir\b|useful\s+life|\bwul\b|\beul\b|assessment\s+(?:term|tenor|maturity)|cap[\s-]*i\s+(?:interest\s+)?(?:reserve\s+)?(?:runway|months?|period)|capitalized\s+interest\s+(?:reserve\s+)?(?:runway|months?|period)|dscr|collection\s+rate|delinquenc|overcollateralization|\boc\b|\bwac\b|note\s+coupon|bond\s+coupon|(?:servicing|administration|trustee)\s+(?:(?:&|and|\+)\s*(?:admin(?:istration)?|servicing)\s+)?fee|excess\s+spread|reserve\s+(?:account\s+)?(?:\(\s*(?:%|pct|percent)\s*\)|%|pct|percent|ratio|coverage))/i.test(l);

  let capturedPrimaryPdfAssets = false;

  for (const table of pdf.tables) {
    const headerStr = `${table.title} ${table.bannerText ?? ""} ${table.headers.join(" ")}`;
    const explicitBanner = table.bannerScale !== undefined ? Number(table.bannerScale) : (detectBannerScaleFromText(headerStr) ?? 1);
    const isAssetTable =
      /(?:property(?:\s+name)?|asset(?:\s+name)?|building|project|borrower)/i.test(headerStr) &&
      /(?:assessment|balance|principal|share|%|ltv|sir|state)/i.test(headerStr);

    if (isAssetTable) {
      const headersLow = table.headers.map((h) => h.toLowerCase());
      const hasConsentCol = headersLow.some((h) => /consent/i.test(h));
      const numericHeaders = headersLow.filter(
        (h) => !/(?:property|asset|building|project|borrower|state|jurisdiction|type|sector|consent|\bgroup\b)/i.test(h) || /(?:assessment|balance|value|ltv|sir|share|%)/i.test(h),
      );
      const balIdx = numericHeaders.findIndex((h) => /(?:assessment|balance|principal|amount)/i.test(h) && !/%|share|ltv|value/i.test(h));
      const valIdx = numericHeaders.findIndex((h) => /(?:(?:property|appraised|stabilized|market)\s+value)/i.test(h) && !/ltv/i.test(h));
      const ltvIdx = numericHeaders.findIndex((h) => /(?:ltv|assessment[\s-]+to[\s-]+value)/i.test(h));
      const sirIdx = numericHeaders.findIndex((h) => /(?:\bsir\b|savings[\s-]+to[\s-]+inv)/i.test(h));
      const shareIdx = numericHeaders.findIndex((h) => /(?:share|mix|%|pct|weight)/i.test(h) && !/ltv/i.test(h));
      const balScale = balIdx >= 0 ? (detectRowScaleHint(numericHeaders[balIdx]!) ?? explicitBanner) : explicitBanner;
      const valScale = valIdx >= 0 ? (detectRowScaleHint(numericHeaders[valIdx]!) ?? explicitBanner) : explicitBanner;
      const tableAssets: CpaceAssetRow[] = [];

      for (const row of table.rows) {
        const lbl = cleanLabel(row.label);
        const isTotalRow =
          !lbl ||
          /^(?:(?:portfolio|pool|c[\s-]*pace|combined|grand)\s+)?(?:total|subtotal|sum)\b(?:\s*:|\s*$|\s+(?:c[\s-]*pace|pool|balance|assets?|properties|portfolio|assessments?)\b)|^(?:all\s+(?:properties|assets)|aggregate|weighted\s+average)\b/i.test(lbl);
        if (isTotalRow) continue;
        const pickCell = (headerRe: RegExp, excludeRe: RegExp | null, fallbackIdx: number) => {
          const byHeader = row.cells.find((x) => {
            const ch = (x.colHeader ?? "").toLowerCase();
            return ch.length > 0 && headerRe.test(ch) && (!excludeRe || !excludeRe.test(ch));
          });
          if (byHeader) return byHeader;
          if (fallbackIdx < 0) return undefined;
          return row.cells.find((x) => x.colIndex === fallbackIdx) ?? row.cells[fallbackIdx];
        };
        const parsePdfAssetCell = (c: typeof row.cells[number] | undefined, undoBanner = false, explicitColScale?: number) => {
          if (!c || c.parsed.isZeroDash) return undefined;
          let val = Number(c.parsed.valueMicro) / 1e6;
          const hasInline = c.scaleSource === "suffix" && c.parsed.scaleMultiplier > 1n;
          const hdrScale = detectRowScaleHint(c.colHeader ?? "") ?? explicitColScale;
          // RT190-08: Undo banner scale if either non-monetary column OR column header specifies an explicit unit ($K/$M/$B/$)!
          const shouldUndo = !hasInline && c.scaleSource === "banner" && c.appliedScale > 1n && (undoBanner || hdrScale !== undefined);
          if (shouldUndo) val = val / Number(c.appliedScale);
          const alreadyScaled = !undoBanner && !shouldUndo && (c.parsed.scaleMultiplier > 1n || c.appliedScale > 1n);
          return { val, isAlreadyPct: c.parsed.isPercent, scaled: alreadyScaled, header: c.colHeader ?? "", hdrScale };
        };
        const b = parsePdfAssetCell(pickCell(/(?:assessment|balance|principal|amount)/i, /%|share|ltv|value/i, balIdx), false, balIdx >= 0 ? detectRowScaleHint(numericHeaders[balIdx]!) : undefined);
        const v = parsePdfAssetCell(pickCell(/(?:(?:property|appraised|stabilized|market)\s+value)/i, /ltv/i, valIdx), false, valIdx >= 0 ? detectRowScaleHint(numericHeaders[valIdx]!) : undefined);
        const l = parsePdfAssetCell(pickCell(/(?:ltv|assessment[\s-]+to[\s-]+value)/i, null, ltvIdx), true);
        const sr = parsePdfAssetCell(pickCell(/(?:\bsir\b|savings[\s-]+to[\s-]+inv)/i, null, sirIdx), true);
        const sh = parsePdfAssetCell(pickCell(/(?:share|mix|%|pct|weight)/i, /ltv/i, shareIdx), true);

        // RT190-11: Validate extracted 2-letter state code against official US states + DC/PR allowlist (never match ", LP"!)
        const stateMatch = lbl.match(/\(\s*([A-Z]{2})\s*\)|,\s*([A-Z]{2})\b/);
        const rawSt = stateMatch ? (stateMatch[1] ?? stateMatch[2]) : undefined;
        const state = rawSt && US_STATE_CODES.has(rawSt) ? rawSt : undefined;
        const consentMatch = lbl.match(/\b(consented|unconsented|consent\s*:\s*(?:yes|no|pending))\b/i);
        const lenderConsent = consentMatch ? parseConsentFlag(consentMatch[1]!.replace(/^consent\s*:\s*/i, "")) : undefined;
        const bScale = b?.hdrScale ?? balScale;
        const vScale = v?.hdrScale ?? valScale;
        const assessmentBalance = b ? (b.scaled ? b.val : b.val * bScale) : undefined;
        const propertyValue = v ? (v.scaled ? v.val : v.val * vScale) : undefined;
        const sharePct = sh ? normalizePct(sh.val, false, sh.isAlreadyPct) : undefined;
        if (assessmentBalance !== undefined || sharePct !== undefined) {
          tableAssets.push({
            property: lbl,
            propertyGroup: normalizePropertyGroup(lbl) || lbl.toLowerCase(),
            state,
            assessmentBalance,
            propertyValue,
            paceLtvPct: l ? normalizePct(l.val, false, l.isAlreadyPct) : undefined,
            sir: sr?.val,
            lenderConsent,
            sharePct,
            refs: [{ sheet: `PDF p.${table.page}`, address: `R${row.rowIndex}`, label: lbl }],
          });
        }
      }
      if (hasConsentCol && tableAssets.length > 0 && tableAssets.every((a) => a.lenderConsent === undefined)) {
        warnings.push(`PDF asset table on page ${table.page} contains a text Lender Consent column; verify 100% written senior mortgage lender consent manually or upload XLSX.`);
      }
      if (tableAssets.length > 0) {
        if (!capturedPrimaryPdfAssets) {
          assets.push(...tableAssets);
          capturedPrimaryPdfAssets = true;
        } else {
          warnings.push(`Ignored secondary PDF C-PACE asset table on page ${table.page} (${tableAssets.length} rows) to avoid double-counting.`);
        }
      }
      continue;
    }

    for (const row of table.rows) {
      const lbl = cleanLabel(row.label);
      if (!lbl || row.cells.length === 0) continue;
      const cell = row.cells.find((c) => !c.parsed.isZeroDash);
      if (!cell) continue;
      let val = Number(cell.parsed.valueMicro) / 1e6;
      const hasInline = cell.scaleSource === "suffix" && cell.parsed.scaleMultiplier > 1n;
      const nonBanner = isNonBannerRow(lbl);
      const rowHint = detectRowScaleHint(lbl);
      // RT190-08: Undo banner scale on BOTH non-monetary rows AND rows with explicit row unit hints ($K/$M/$B/$)!
      const shouldUndo = !hasInline && cell.scaleSource === "banner" && cell.appliedScale > 1n && (nonBanner || rowHint !== undefined);
      if (shouldUndo) {
        val = val / Number(cell.appliedScale);
      }
      const alreadyScaled = !nonBanner && !shouldUndo && (cell.parsed.scaleMultiplier > 1n || cell.appliedScale > 1n);
      classifyCpaceMetricRow(
        lbl,
        val,
        false,
        cell.parsed.isPercent,
        cell.parsed.isBps,
        alreadyScaled,
        alreadyScaled ? 1 : explicitBanner,
        { sheet: `PDF p.${table.page}`, address: `R${row.rowIndex}`, label: lbl },
        metrics,
        extractCpaceUnit(cell.rawText),
      );
    }
  }

  return { currency, periodLabel, hasAnchor, metrics, assets, formulaErrors: [], staleCells: [], warnings };
}

export function auditCpaceAssessmentBond(
  source: XlsxWorkbookModel | PdfExtractionResult,
  opts: CpaceAuditOptions = {},
): CpaceAuditReport {
  const isPdf = "tables" in source;
  const parsed = isPdf ? parseCpacePdf(source, opts) : parseCpaceWorkbook(source, opts);
  const ccy = parsed.currency;
  const checks: CpaceCheck[] = [];
  const warnings = [...parsed.warnings];

  const maxPaceLtvPct = opts.maxPaceLtvPct ?? 25.0;
  const maxCombinedLtvPct = opts.maxCombinedLtvPct ?? 85.0;
  const minLenderConsentPct = opts.minLenderConsentPct ?? 100.0;
  const minSir = opts.minSir ?? 1.15;
  const maxTermYrs = opts.maxTermYrs ?? 30.0;
  const minCapIMos = opts.minCapIMos ?? 12.0;
  const minCombinedDscr = opts.minCombinedDscr ?? 1.25;
  const minTaxCollectionPct = opts.minTaxCollectionPct ?? 98.5;
  const maxTaxDelinqPct = opts.maxTaxDelinqPct ?? 2.0;
  const minOcPct = opts.minOcPct ?? 5.0;
  const minExcessSpreadBps = opts.minExcessSpreadBps ?? 75;
  const minReservePct = opts.minReservePct ?? 2.0;
  const minAbsDscr = opts.minAbsDscr ?? 1.15;
  const maxSingleAssetPct = opts.maxSingleAssetPct ?? 15.0;
  const maxSingleStatePct = opts.maxSingleStatePct ?? 35.0;
  const materiality = opts.materiality !== undefined ? opts.materiality : 10_000;
  const tol = (base: number) =>
    materiality === 0 ? Math.max(1e-6, Math.abs(base) * 1e-12) : Math.max(materiality, Math.abs(base) * 1e-6);

  const m = parsed.metrics;
  const extractedCount = Object.values(m).filter((x) => x !== undefined).length;
  if (!parsed.hasAnchor || (extractedCount < 3 && parsed.assets.length === 0 && parsed.formulaErrors.length === 0)) {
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
      metrics: { cpaceScore: 0, cpaceGrade: "F" },
      assets: [],
      checks: [],
      warnings: ["No institutional Commercial PACE (C-PACE) Assessment Bond or Green-Building Retrofit Securitization schedule detected."],
      summary: "INCOMPLETE — Source does not contain a Commercial PACE (C-PACE) Assessment Bond schedule.",
    };
  }

  // ── CPAC-ERR: Fail-Closed Formula Error & Stale Cache Gate ──
  if (parsed.formulaErrors.length > 0 || parsed.staleCells.length > 0) {
    const errCount = parsed.formulaErrors.length;
    const staleCount = parsed.staleCells.length;
    checks.push({
      id: "CPAC-ERR",
      category: "Formula & Integrity Gate",
      title: "Fail-Closed Formula Error & Stale Cache Integrity Gate",
      status: errCount > 0 ? "FAIL" : "WATCH",
      expected: "0 formula errors, 0 stale cached cells",
      actual: `${errCount} formula error(s), ${staleCount} stale cell(s)`,
      detail:
        errCount > 0
          ? `Detected ${errCount} Excel formula error cell(s) (${parsed.formulaErrors.slice(0, 4).map((r) => `${r.sheet}!${r.address}`).join(", ")}) — C-PACE securitization audit fails closed.`
          : `Detected ${staleCount} stale cached formula cell(s).`,
      refs: [...parsed.formulaErrors, ...parsed.staleCells].slice(0, 6),
    });
  }

  // ── CPAC-NEG: Physical & Statutory Bounds Integrity Gate ──
  const negViolations: string[] = [];
  const negRefs: CpaceCellRef[] = [];
  const checkNonNeg = (em: ExtractedMetric | undefined, name: string) => {
    if (em && em.value < 0) {
      negViolations.push(`${name} = ${em.value}`);
      negRefs.push(em.ref);
    }
  };
  checkNonNeg(m.poolAssessmentBalance, "Pool Assessment Balance");
  checkNonNeg(m.totalPropertyValue, "Total Property Value");
  checkNonNeg(m.seniorMortgageBalance, "Senior Mortgage Balance");
  checkNonNeg(m.cumulativeEnergySavings, "Cumulative Energy Savings");
  checkNonNeg(m.annualEnergySavings, "Annual Energy Savings");
  checkNonNeg(m.savingsToInvestmentRatio, "SIR");
  checkNonNeg(m.weightedAvgUsefulLifeYrs, "Weighted-Avg Useful Life");
  checkNonNeg(m.assessmentTermYrs, "Assessment Term");
  checkNonNeg(m.capInterestReserve, "Cap-I Reserve");
  checkNonNeg(m.capInterestMonths, "Cap-I Months");
  checkNonNeg(m.annualPropertyNoi, "Property NOI");
  checkNonNeg(m.seniorDebtService, "Senior Debt Service");
  checkNonNeg(m.annualPaceAssessment, "Annual PACE Assessment");
  checkNonNeg(m.combinedDscr, "Combined DSCR");
  checkNonNeg(m.classANotes, "Class A Notes");
  checkNonNeg(m.classBNotes, "Class B Notes");
  checkNonNeg(m.subordinateNotes, "Subordinate Notes");
  checkNonNeg(m.totalAbsNotes, "Total ABS Notes");
  checkNonNeg(m.servicingFeeBps, "Servicing Fee");
  checkNonNeg(m.liquidityReserveAmt, "Liquidity Reserve");
  checkNonNeg(m.annualAbsDebtService, "Annual ABS Debt Service");
  checkNonNeg(m.absDscr, "ABS DSCR");

  if (m.paceLtvPct && (m.paceLtvPct.value < 0 || m.paceLtvPct.value > 100)) {
    negViolations.push(`PACE LTV ${m.paceLtvPct.value}% outside [0, 100%]`);
    negRefs.push(m.paceLtvPct.ref);
  }
  if (m.combinedLtvPct && (m.combinedLtvPct.value < 0 || m.combinedLtvPct.value > 150)) {
    negViolations.push(`Combined LTV ${m.combinedLtvPct.value}% outside [0, 150%]`);
    negRefs.push(m.combinedLtvPct.ref);
  }
  if (m.lenderConsentPct && (m.lenderConsentPct.value < 0 || m.lenderConsentPct.value > 100)) {
    negViolations.push(`Lender Consent ${m.lenderConsentPct.value}% outside [0, 100%]`);
    negRefs.push(m.lenderConsentPct.ref);
  }
  if (m.taxCollectionRatePct && (m.taxCollectionRatePct.value < 0 || m.taxCollectionRatePct.value > 100)) {
    negViolations.push(`Tax Collection Rate ${m.taxCollectionRatePct.value}% outside [0, 100%]`);
    negRefs.push(m.taxCollectionRatePct.ref);
  }
  if (m.taxDelinquencyPct && (m.taxDelinquencyPct.value < 0 || m.taxDelinquencyPct.value > 100)) {
    negViolations.push(`Tax Delinquency ${m.taxDelinquencyPct.value}% outside [0, 100%]`);
    negRefs.push(m.taxDelinquencyPct.ref);
  }
  if (m.poolWacPct && (m.poolWacPct.value < 0 || m.poolWacPct.value > 30)) {
    negViolations.push(`Pool WAC ${m.poolWacPct.value}% outside [0, 30%]`);
    negRefs.push(m.poolWacPct.ref);
  }
  if (m.waNoteCouponPct && (m.waNoteCouponPct.value < 0 || m.waNoteCouponPct.value > 30)) {
    negViolations.push(`WA Note Coupon ${m.waNoteCouponPct.value}% outside [0, 30%]`);
    negRefs.push(m.waNoteCouponPct.ref);
  }
  if (m.liquidityReservePct && (m.liquidityReservePct.value < 0 || m.liquidityReservePct.value > 100)) {
    negViolations.push(`Liquidity Reserve ${m.liquidityReservePct.value}% outside [0, 100%]`);
    negRefs.push(m.liquidityReservePct.ref);
  }
  for (const a of parsed.assets) {
    if (a.assessmentBalance !== undefined && a.assessmentBalance < 0) {
      negViolations.push(`Asset ${a.property} negative assessment`);
      if (a.refs[0]) negRefs.push(a.refs[0]);
    }
    if (a.propertyValue !== undefined && a.propertyValue < 0) {
      negViolations.push(`Asset ${a.property} negative property value`);
      if (a.refs[0]) negRefs.push(a.refs[0]);
    }
    if (a.paceLtvPct !== undefined && (a.paceLtvPct < 0 || a.paceLtvPct > 100)) {
      negViolations.push(`Asset ${a.property} LTV ${a.paceLtvPct}% outside [0, 100%]`);
      if (a.refs[0]) negRefs.push(a.refs[0]);
    }
    if (a.sir !== undefined && a.sir < 0) {
      negViolations.push(`Asset ${a.property} negative SIR`);
      if (a.refs[0]) negRefs.push(a.refs[0]);
    }
    if (a.sharePct !== undefined && (a.sharePct < 0 || a.sharePct > 100)) {
      negViolations.push(`Asset ${a.property} share ${a.sharePct}% outside [0, 100%]`);
      if (a.refs[0]) negRefs.push(a.refs[0]);
    }
  }
  if (negViolations.length > 0) {
    checks.push({
      id: "CPAC-NEG",
      category: "Formula & Integrity Gate",
      title: "Physical & Statutory C-PACE Bounds Integrity Gate",
      status: "FAIL",
      expected: "Valid non-negative balances & statutory ratio bounds",
      actual: negViolations.slice(0, 3).join("; "),
      detail: `Impossible negative or out-of-range C-PACE figures detected: ${negViolations.join("; ")}.`,
      refs: negRefs.slice(0, 6),
    });
  }

  // ── Category 1: C-PACE Lien-to-Value, CLTV & Senior Lender Consent ──
  const calcPaceLtv =
    m.poolAssessmentBalance && m.totalPropertyValue && m.totalPropertyValue.value > 0
      ? (m.poolAssessmentBalance.value / m.totalPropertyValue.value) * 100
      : undefined;
  const effPaceLtv = m.paceLtvPct?.value ?? calcPaceLtv;
  if (effPaceLtv !== undefined) {
    const tieBroken = m.paceLtvPct && calcPaceLtv !== undefined && Math.abs(m.paceLtvPct.value - calcPaceLtv) > 0.25;
    const hardCap = Math.max(35.0, maxPaceLtvPct + 10.0);
    const status: CpaceCheckStatus = tieBroken || effPaceLtv > hardCap ? "FAIL" : effPaceLtv > maxPaceLtvPct ? "WATCH" : "PASS";
    const refs: CpaceCellRef[] = [];
    if (m.paceLtvPct) refs.push(m.paceLtvPct.ref);
    if (m.poolAssessmentBalance) refs.push(m.poolAssessmentBalance.ref);
    if (m.totalPropertyValue) refs.push(m.totalPropertyValue.ref);
    checks.push({
      id: "CPAC-01A",
      category: "C-PACE Lien-to-Value, CLTV & Lender Consent",
      title: `C-PACE Assessment-to-Value (PACE LTV) Tie & Cap (<= ${fmtPct(maxPaceLtvPct, 1)})`,
      status,
      expected: calcPaceLtv !== undefined ? `${fmtPct(calcPaceLtv, 1)} (<= ${fmtPct(maxPaceLtvPct, 1)})` : `<= ${fmtPct(maxPaceLtvPct, 1)}`,
      actual: fmtPct(m.paceLtvPct?.value ?? effPaceLtv, 1),
      detail: tieBroken
        ? `Reported PACE LTV (${fmtPct(m.paceLtvPct!.value, 1)}) breaks against Pool Assessment / Property Value (${fmtPct(calcPaceLtv, 1)}).`
        : status === "PASS"
          ? `C-PACE Assessment-to-Value (${fmtPct(effPaceLtv, 1)}) sits well inside statutory municipal attachment caps.`
          : `Elevated C-PACE Assessment-to-Value (${fmtPct(effPaceLtv, 1)}) pressures collateral recovery cushion.`,
      refs,
    });
  }

  const calcCltv =
    m.poolAssessmentBalance && m.seniorMortgageBalance !== undefined && m.totalPropertyValue && m.totalPropertyValue.value > 0
      ? ((m.seniorMortgageBalance.value + m.poolAssessmentBalance.value) / m.totalPropertyValue.value) * 100
      : undefined;
  const effCltv = m.combinedLtvPct?.value ?? calcCltv;
  if (effCltv !== undefined) {
    const tieBroken = m.combinedLtvPct && calcCltv !== undefined && Math.abs(m.combinedLtvPct.value - calcCltv) > 0.25;
    const hardCap = Math.max(95.0, maxCombinedLtvPct + 10.0);
    const status: CpaceCheckStatus = tieBroken || effCltv > hardCap ? "FAIL" : effCltv > maxCombinedLtvPct ? "WATCH" : "PASS";
    const refs: CpaceCellRef[] = [];
    if (m.combinedLtvPct) refs.push(m.combinedLtvPct.ref);
    if (m.seniorMortgageBalance) refs.push(m.seniorMortgageBalance.ref);
    if (m.poolAssessmentBalance) refs.push(m.poolAssessmentBalance.ref);
    if (m.totalPropertyValue) refs.push(m.totalPropertyValue.ref);
    checks.push({
      id: "CPAC-01B",
      category: "C-PACE Lien-to-Value, CLTV & Lender Consent",
      title: `Combined Senior Mortgage + C-PACE LTV (CLTV) Tie & Cap (<= ${fmtPct(maxCombinedLtvPct, 1)})`,
      status,
      expected: calcCltv !== undefined ? `${fmtPct(calcCltv, 1)} (<= ${fmtPct(maxCombinedLtvPct, 1)})` : `<= ${fmtPct(maxCombinedLtvPct, 1)}`,
      actual: fmtPct(m.combinedLtvPct?.value ?? effCltv, 1),
      detail: tieBroken
        ? `Reported Combined LTV (${fmtPct(m.combinedLtvPct!.value, 1)}) breaks against (Senior Mortgage + C-PACE) / Value (${fmtPct(calcCltv, 1)}).`
        : status === "PASS"
          ? `Combined Senior + C-PACE leverage (${fmtPct(effCltv, 1)}) preserves substantial property equity cushion.`
          : `Over-levered Combined LTV (${fmtPct(effCltv, 1)}) elevates foreclosure & senior-lender workout risk.`,
      refs,
    });
  }

  // CPAC-01C: Senior Mortgage Lender Consent (100% Statutory Requirement — Balance-Weighted when balances exist!)
  const assetConsentKnown = parsed.assets.filter((a) => a.lenderConsent !== undefined);
  let calcAssetConsentPct: number | undefined;
  if (assetConsentKnown.length > 0) {
    const hasWeights = assetConsentKnown.some((a) => (a.assessmentBalance ?? 0) > 0 || (a.sharePct ?? 0) > 0);
    const totalW = assetConsentKnown.reduce((s, a) => s + (hasWeights ? (a.assessmentBalance ?? a.sharePct ?? 0) : 1), 0);
    const okW = assetConsentKnown.reduce(
      (s, a) => s + (a.lenderConsent === true ? (hasWeights ? (a.assessmentBalance ?? a.sharePct ?? 0) : 1) : 0),
      0,
    );
    if (totalW > 0) calcAssetConsentPct = (okW / totalW) * 100;
  }
  const effConsentPct =
    m.lenderConsentPct !== undefined && calcAssetConsentPct !== undefined
      ? Math.min(m.lenderConsentPct.value, calcAssetConsentPct)
      : (m.lenderConsentPct?.value ?? calcAssetConsentPct);
  if (effConsentPct !== undefined) {
    const status: CpaceCheckStatus = effConsentPct < minLenderConsentPct - 1e-6 ? "FAIL" : "PASS";
    const refs: CpaceCellRef[] = [];
    if (m.lenderConsentPct) refs.push(m.lenderConsentPct.ref);
    for (const a of assetConsentKnown.filter((x) => x.lenderConsent === false).slice(0, 4)) {
      if (a.refs[0]) refs.push(a.refs[0]);
    }
    checks.push({
      id: "CPAC-01C",
      category: "C-PACE Lien-to-Value, CLTV & Lender Consent",
      title: `Senior Mortgage Lender Consent Gate (>= ${fmtPct(minLenderConsentPct, 1)} Statutory Super-Priority)`,
      status,
      expected: `>= ${fmtPct(minLenderConsentPct, 1)}`,
      actual: fmtPct(effConsentPct, 1),
      detail:
        status === "PASS"
          ? `100% written senior mortgage lender consent documented for super-priority C-PACE tax-lien attachment.`
          : `STATUTORY LENDER CONSENT BREACH: Only ${fmtPct(effConsentPct, 1)} lender consent — unconsented C-PACE triggers senior mortgage Event of Default & lien challenge.`,
      refs,
    });
  }

  // ── Category 2: Statutory SIR, Useful Life & Cap-I Reserve ──
  const calcSir =
    m.cumulativeEnergySavings && m.poolAssessmentBalance && m.poolAssessmentBalance.value > 0
      ? m.cumulativeEnergySavings.value / m.poolAssessmentBalance.value
      : undefined;
  const effSir = m.savingsToInvestmentRatio?.value ?? calcSir;
  if (effSir !== undefined) {
    const sirTieBroken = m.savingsToInvestmentRatio && calcSir !== undefined && Math.abs(m.savingsToInvestmentRatio.value - calcSir) > 0.05;
    // Statutory PACE threshold: SIR MUST be >= 1.00x (lifetime savings >= financed assessment)!
    const status: CpaceCheckStatus = sirTieBroken || effSir < 1.0 ? "FAIL" : effSir < minSir ? "WATCH" : "PASS";
    const refs: CpaceCellRef[] = [];
    if (m.savingsToInvestmentRatio) refs.push(m.savingsToInvestmentRatio.ref);
    if (m.cumulativeEnergySavings) refs.push(m.cumulativeEnergySavings.ref);
    if (m.poolAssessmentBalance) refs.push(m.poolAssessmentBalance.ref);
    checks.push({
      id: "CPAC-02A",
      category: "Statutory SIR, Useful Life & Cap-I Reserve",
      title: `Statutory Savings-to-Investment Ratio (SIR >= ${fmtMult(minSir)} / 1.00x Statutory Floor)`,
      status,
      expected: calcSir !== undefined ? `${fmtMult(calcSir)} (>= ${fmtMult(minSir)})` : `>= ${fmtMult(minSir)}`,
      actual: fmtMult(m.savingsToInvestmentRatio?.value ?? effSir),
      detail: sirTieBroken
        ? `Reported SIR (${fmtMult(m.savingsToInvestmentRatio!.value)}) breaks against Cumulative Savings / Assessment (${fmtMult(calcSir)}).`
        : effSir < 1.0
          ? `STATUTORY SIR BREACH: Savings-to-Investment Ratio (${fmtMult(effSir)}) is below 1.00x — ineligible under state C-PACE enabling statutes.`
          : `Savings-to-Investment Ratio (${fmtMult(effSir)}) confirms net-positive energy & resiliency payback over assessment life.`,
      refs,
    });
  }

  // CPAC-02B: Weighted-Average Useful Life (WUL) vs Assessment Term Maturity Gate (Term <= Useful Life!)
  if (m.assessmentTermYrs || m.weightedAvgUsefulLifeYrs) {
    const term = m.assessmentTermYrs?.value;
    const wul = m.weightedAvgUsefulLifeYrs?.value;
    const exceedsUsefulLife = term !== undefined && wul !== undefined && term > wul + 1e-6;
    const exceedsMaxTerm = term !== undefined && term > maxTermYrs + 1e-6;
    const status: CpaceCheckStatus = exceedsUsefulLife ? "FAIL" : exceedsMaxTerm ? "WATCH" : "PASS";
    const refs: CpaceCellRef[] = [];
    if (m.assessmentTermYrs) refs.push(m.assessmentTermYrs.ref);
    if (m.weightedAvgUsefulLifeYrs) refs.push(m.weightedAvgUsefulLifeYrs.ref);
    checks.push({
      id: "CPAC-02B",
      category: "Statutory SIR, Useful Life & Cap-I Reserve",
      title: `Assessment Term vs Equipment Useful Life Gate (Term <= WUL & <= ${maxTermYrs.toFixed(0)} yrs)`,
      status,
      expected: wul !== undefined ? `<= ${Math.min(wul, maxTermYrs).toFixed(1)} yrs (WUL ${wul.toFixed(1)} yrs)` : `<= ${maxTermYrs.toFixed(0)} yrs`,
      actual: term !== undefined ? `${term.toFixed(1)} yrs${wul !== undefined ? ` (WUL ${wul.toFixed(1)} yrs)` : ""}` : `WUL ${wul!.toFixed(1)} yrs`,
      detail: exceedsUsefulLife
        ? `STATUTORY USEFUL-LIFE BREACH: Assessment Term (${term!.toFixed(1)} yrs) exceeds Equipment Useful Life (${wul!.toFixed(1)} yrs), violating state C-PACE law.`
        : exceedsMaxTerm
          ? `Assessment Term (${term!.toFixed(1)} yrs) exceeds standard ${maxTermYrs.toFixed(0)}-year institutional C-PACE tenor.`
          : `Assessment maturity (${term !== undefined ? `${term.toFixed(1)} yrs` : "—"}) sits cleanly within equipment useful life (${wul !== undefined ? `${wul.toFixed(1)} yrs` : "—"}).`,
      refs,
    });
  }

  // CPAC-02C: Capitalized Interest Reserve Runway
  const calcCapIMos =
    m.capInterestReserve && m.annualPaceAssessment && m.annualPaceAssessment.value > 0
      ? (m.capInterestReserve.value / m.annualPaceAssessment.value) * 12
      : undefined;
  const effCapIMos = m.capInterestMonths?.value ?? calcCapIMos;
  if (effCapIMos !== undefined) {
    const tieBroken = m.capInterestMonths && calcCapIMos !== undefined && Math.abs(m.capInterestMonths.value - calcCapIMos) > 0.5;
    const hardFloor = Math.min(6.0, minCapIMos);
    const status: CpaceCheckStatus = tieBroken || effCapIMos < hardFloor ? "FAIL" : effCapIMos < minCapIMos ? "WATCH" : "PASS";
    const refs: CpaceCellRef[] = [];
    if (m.capInterestMonths) refs.push(m.capInterestMonths.ref);
    if (m.capInterestReserve) refs.push(m.capInterestReserve.ref);
    if (m.annualPaceAssessment) refs.push(m.annualPaceAssessment.ref);
    checks.push({
      id: "CPAC-02C",
      category: "Statutory SIR, Useful Life & Cap-I Reserve",
      title: `Capitalized Interest Reserve Runway (>= ${minCapIMos.toFixed(0)} mos)`,
      status,
      expected: calcCapIMos !== undefined ? `${calcCapIMos.toFixed(1)} mos (>= ${minCapIMos.toFixed(0)} mos)` : `>= ${minCapIMos.toFixed(0)} mos`,
      actual: `${(m.capInterestMonths?.value ?? effCapIMos).toFixed(1)} mos`,
      detail: tieBroken
        ? `Reported Cap-I runway (${m.capInterestMonths!.value.toFixed(1)} mos) breaks against Cap-I Reserve / Annual Assessment (${calcCapIMos!.toFixed(1)} mos).`
        : status === "PASS"
          ? `Capitalized interest reserve (${effCapIMos.toFixed(1)} months) fully bridges construction/stabilization before first tax-bill installment.`
          : `Thin capitalized interest reserve (${effCapIMos.toFixed(1)} months) risks early payment liquidity stress.`,
      refs,
    });
  }

  // ── Category 3: Property NOI, Combined DSCR & Tax Collections ──
  const calcCombinedDscr =
    m.annualPropertyNoi && m.annualPaceAssessment && (m.seniorDebtService !== undefined) && (m.seniorDebtService.value + m.annualPaceAssessment.value) > 0
      ? m.annualPropertyNoi.value / (m.seniorDebtService.value + m.annualPaceAssessment.value)
      : undefined;
  const effCombinedDscr = m.combinedDscr?.value ?? calcCombinedDscr;
  if (effCombinedDscr !== undefined) {
    const tieBroken = m.combinedDscr && calcCombinedDscr !== undefined && Math.abs(m.combinedDscr.value - calcCombinedDscr) > 0.03;
    const hardFloor = Math.min(1.1, minCombinedDscr);
    const status: CpaceCheckStatus = tieBroken || effCombinedDscr < hardFloor ? "FAIL" : effCombinedDscr < minCombinedDscr ? "WATCH" : "PASS";
    const refs: CpaceCellRef[] = [];
    if (m.combinedDscr) refs.push(m.combinedDscr.ref);
    if (m.annualPropertyNoi) refs.push(m.annualPropertyNoi.ref);
    if (m.seniorDebtService) refs.push(m.seniorDebtService.ref);
    if (m.annualPaceAssessment) refs.push(m.annualPaceAssessment.ref);
    checks.push({
      id: "CPAC-03A",
      category: "Property NOI, Combined DSCR & Tax Collections",
      title: `Combined Property DSCR Tie (NOI / (Senior DS + Annual PACE) >= ${fmtMult(minCombinedDscr)})`,
      status,
      expected: calcCombinedDscr !== undefined ? `${fmtMult(calcCombinedDscr)} (>= ${fmtMult(minCombinedDscr)})` : `>= ${fmtMult(minCombinedDscr)}`,
      actual: fmtMult(m.combinedDscr?.value ?? effCombinedDscr),
      detail: tieBroken
        ? `Reported Combined DSCR (${fmtMult(m.combinedDscr!.value)}) breaks against NOI / (Senior DS + PACE) (${fmtMult(calcCombinedDscr)}).`
        : status === "PASS"
          ? `Combined property cash-flow coverage (${fmtMult(effCombinedDscr)}) comfortably covers senior mortgage plus super-priority C-PACE installment.`
          : `Weak combined property DSCR (${fmtMult(effCombinedDscr)}) heightens property tax & mortgage default probability.`,
      refs,
    });
  }

  // CPAC-03B: Municipal Tax Collection Rate & Delinquency Ceiling
  if (m.taxCollectionRatePct || m.taxDelinquencyPct) {
    const colFail = m.taxCollectionRatePct !== undefined && m.taxCollectionRatePct.value < Math.min(95.0, minTaxCollectionPct);
    const colWatch = m.taxCollectionRatePct !== undefined && m.taxCollectionRatePct.value < minTaxCollectionPct;
    const dqFail = m.taxDelinquencyPct !== undefined && m.taxDelinquencyPct.value > Math.max(5.0, maxTaxDelinqPct + 3.0);
    const dqWatch = m.taxDelinquencyPct !== undefined && m.taxDelinquencyPct.value > maxTaxDelinqPct;
    // Also cross-check collection + delinquency <= 100.5%
    const sumBreak =
      m.taxCollectionRatePct !== undefined &&
      m.taxDelinquencyPct !== undefined &&
      Math.abs(m.taxCollectionRatePct.value + m.taxDelinquencyPct.value - 100) > 1.5;
    const status: CpaceCheckStatus = colFail || dqFail || sumBreak ? "FAIL" : colWatch || dqWatch ? "WATCH" : "PASS";
    const refs: CpaceCellRef[] = [];
    const parts: string[] = [];
    if (m.taxCollectionRatePct) {
      refs.push(m.taxCollectionRatePct.ref);
      parts.push(`Collection ${fmtPct(m.taxCollectionRatePct.value, 1)}`);
    }
    if (m.taxDelinquencyPct) {
      refs.push(m.taxDelinquencyPct.ref);
      parts.push(`Delinquency ${fmtPct(m.taxDelinquencyPct.value, 1)}`);
    }
    checks.push({
      id: "CPAC-03B",
      category: "Property NOI, Combined DSCR & Tax Collections",
      title: `Municipal Tax-Collection Rate (>= ${fmtPct(minTaxCollectionPct, 1)}) & Delinquency Cap (<= ${fmtPct(maxTaxDelinqPct, 1)})`,
      status,
      expected: `Collection >= ${fmtPct(minTaxCollectionPct, 1)} · Delinq <= ${fmtPct(maxTaxDelinqPct, 1)}`,
      actual: parts.join(" · "),
      detail: sumBreak
        ? `Collection Rate (${fmtPct(m.taxCollectionRatePct!.value, 1)}) + Tax Delinquency (${fmtPct(m.taxDelinquencyPct!.value, 1)}) breaks 100% identity.`
        : status === "PASS"
          ? `Municipal property-tax billing & remittance performance (${parts.join(", ")}) supports AAA/AA C-PACE ABS credit ratings.`
          : `Elevated municipal tax delinquency or sub-par collection efficiency (${parts.join(", ")}) impairs timely bond remittance.`,
      refs,
    });
  }

  // CPAC-03C: Annual Energy Savings vs Cumulative Savings / Term Tie
  if (m.annualEnergySavings && m.cumulativeEnergySavings && m.assessmentTermYrs && m.assessmentTermYrs.value > 0 && m.annualEnergySavings.value > 0) {
    const expectedCum = m.annualEnergySavings.value * m.assessmentTermYrs.value;
    const actualCum = m.cumulativeEnergySavings.value;
    // Allow reasonable utility-rate escalation (up to 3.5%/yr -> ~1.6x undiscounted) while flagging obvious under/over-statement (> 2.2x or < 0.85x)
    const ratio = expectedCum > 0 ? actualCum / expectedCum : 0;
    const status: CpaceCheckStatus = ratio < 0.85 || ratio > 2.2 ? "FAIL" : ratio > 1.7 ? "WATCH" : "PASS";
    checks.push({
      id: "CPAC-03C",
      category: "Property NOI, Combined DSCR & Tax Collections",
      title: "Cumulative vs Annual Energy Savings Consistency (Escalation Sanity Gate)",
      status,
      expected: `${fmtMoney(expectedCum, ccy)} – ${fmtMoney(expectedCum * 1.7, ccy)} (0%–3.5%/yr escalation)`,
      actual: `${fmtMoney(actualCum, ccy)} (${ratio.toFixed(2)}x undiscounted)`,
      detail:
        status === "PASS"
          ? `Cumulative energy savings (${fmtMoney(actualCum, ccy)}) align cleanly with Annual Savings (${fmtMoney(m.annualEnergySavings.value, ccy)}) over ${m.assessmentTermYrs.value.toFixed(0)} yrs.`
          : `Cumulative energy savings (${fmtMoney(actualCum, ccy)}) imply aggressive or inconsistent utility escalation (${ratio.toFixed(2)}x undiscounted) relative to annual savings.`,
      refs: [m.cumulativeEnergySavings.ref, m.annualEnergySavings.ref, m.assessmentTermYrs.ref],
    });
  }

  // ── Category 4: C-PACE ABS Capital Structure, OC & Excess Spread ──
  const hasTranches = Boolean(m.classANotes || m.classBNotes || m.subordinateNotes);
  const trancheSum = (m.classANotes?.value ?? 0) + (m.classBNotes?.value ?? 0) + (m.subordinateNotes?.value ?? 0);
  const effTotalNotes = m.totalAbsNotes?.value ?? (hasTranches ? trancheSum : undefined);
  const calcOcPct =
    m.poolAssessmentBalance && effTotalNotes !== undefined && m.poolAssessmentBalance.value > 0
      ? ((m.poolAssessmentBalance.value - effTotalNotes) / m.poolAssessmentBalance.value) * 100
      : undefined;
  const effOcPct = m.initialOcPct?.value ?? calcOcPct;

  if (effTotalNotes !== undefined || effOcPct !== undefined) {
    const trancheTieBroken = hasTranches && m.totalAbsNotes !== undefined && Math.abs(m.totalAbsNotes.value - trancheSum) > tol(Math.max(m.totalAbsNotes.value, trancheSum));
    const ocTieBroken = m.initialOcPct && calcOcPct !== undefined && Math.abs(m.initialOcPct.value - calcOcPct) > 0.25;
    const hardOcFloor = Math.min(2.0, minOcPct);
    const ocFail = effOcPct !== undefined && effOcPct < hardOcFloor;
    const ocWatch = effOcPct !== undefined && effOcPct < minOcPct;
    const status: CpaceCheckStatus = trancheTieBroken || ocTieBroken || ocFail ? "FAIL" : ocWatch ? "WATCH" : "PASS";
    const refs: CpaceCellRef[] = [];
    if (m.totalAbsNotes) refs.push(m.totalAbsNotes.ref);
    if (m.classANotes) refs.push(m.classANotes.ref);
    if (m.classBNotes) refs.push(m.classBNotes.ref);
    if (m.subordinateNotes) refs.push(m.subordinateNotes.ref);
    if (m.initialOcPct) refs.push(m.initialOcPct.ref);
    if (m.poolAssessmentBalance) refs.push(m.poolAssessmentBalance.ref);
    checks.push({
      id: "CPAC-04A",
      category: "C-PACE ABS Capital Structure, OC & Excess Spread",
      title: `C-PACE ABS Tranche Sum & Overcollateralization (OC >= ${fmtPct(minOcPct, 1)})`,
      status,
      expected: `${hasTranches ? fmtMoney(trancheSum, ccy) : "—"}${calcOcPct !== undefined ? ` · OC ${fmtPct(calcOcPct, 1)}` : ` · OC >= ${fmtPct(minOcPct, 1)}`}`,
      actual: `${effTotalNotes !== undefined ? fmtMoney(effTotalNotes, ccy) : "—"}${effOcPct !== undefined ? ` · OC ${fmtPct(effOcPct, 1)}` : ""}`,
      detail: trancheTieBroken
        ? `Reported Total ABS Notes (${fmtMoney(m.totalAbsNotes!.value, ccy)}) breaks against Tranche Sum (${fmtMoney(trancheSum, ccy)}).`
        : ocTieBroken
          ? `Reported Initial OC (${fmtPct(m.initialOcPct!.value, 1)}) breaks against (Pool Balance − Notes) / Pool Balance (${fmtPct(calcOcPct, 1)}).`
          : ocFail
            ? `INSUFFICIENT OVERCOLLATERALIZATION: Initial OC (${fmtPct(effOcPct, 1)}) breaches investment-grade C-PACE ABS credit-enhancement floor.`
            : `ABS capital structure (${effTotalNotes !== undefined ? fmtMoney(effTotalNotes, ccy) : "—"}) & Initial OC (${fmtPct(effOcPct, 1)}) reconcile cleanly.`,
      refs,
    });
  }

  // CPAC-04B: ABS Excess Spread & Liquidity Reserve
  const calcExcessBps =
    m.poolWacPct && m.waNoteCouponPct
      ? (m.poolWacPct.value - m.waNoteCouponPct.value) * 100 - (m.servicingFeeBps?.value ?? 0)
      : undefined;
  const effExcessBps = m.excessSpreadBps?.value ?? calcExcessBps;
  const calcReservePct =
    m.liquidityReserveAmt && effTotalNotes && effTotalNotes > 0
      ? (m.liquidityReserveAmt.value / effTotalNotes) * 100
      : undefined;
  const effReservePct = m.liquidityReservePct?.value ?? calcReservePct;

  if (effExcessBps !== undefined || effReservePct !== undefined) {
    // RT190-19: Only enforce strict excess-spread tie when servicingFeeBps is explicitly present!
    const spreadTieBroken =
      m.excessSpreadBps &&
      calcExcessBps !== undefined &&
      m.servicingFeeBps !== undefined &&
      Math.abs(m.excessSpreadBps.value - calcExcessBps) > 5;
    const resTieBroken = m.liquidityReservePct && calcReservePct !== undefined && Math.abs(m.liquidityReservePct.value - calcReservePct) > 0.15;
    const spFail = effExcessBps !== undefined && effExcessBps < Math.min(25, minExcessSpreadBps);
    const spWatch = effExcessBps !== undefined && effExcessBps < minExcessSpreadBps;
    const rFail = effReservePct !== undefined && effReservePct < Math.min(1.0, minReservePct);
    const rWatch = effReservePct !== undefined && effReservePct < minReservePct;
    const status: CpaceCheckStatus = spreadTieBroken || resTieBroken || spFail || rFail ? "FAIL" : spWatch || rWatch ? "WATCH" : "PASS";
    const refs: CpaceCellRef[] = [];
    const parts: string[] = [];
    if (effExcessBps !== undefined) {
      if (m.excessSpreadBps) refs.push(m.excessSpreadBps.ref);
      if (m.poolWacPct) refs.push(m.poolWacPct.ref);
      if (m.waNoteCouponPct) refs.push(m.waNoteCouponPct.ref);
      if (m.servicingFeeBps) refs.push(m.servicingFeeBps.ref);
      parts.push(`Excess Spread ${fmtBps(effExcessBps)}`);
    }
    if (effReservePct !== undefined) {
      if (m.liquidityReservePct) refs.push(m.liquidityReservePct.ref);
      if (m.liquidityReserveAmt) refs.push(m.liquidityReserveAmt.ref);
      parts.push(`Reserve ${fmtPct(effReservePct, 2)}`);
    }
    checks.push({
      id: "CPAC-04B",
      category: "C-PACE ABS Capital Structure, OC & Excess Spread",
      title: `ABS Excess Spread (>= ${minExcessSpreadBps} bps) & Liquidity Reserve (>= ${fmtPct(minReservePct, 1)})`,
      status,
      expected: `Spread >= ${minExcessSpreadBps} bps · Reserve >= ${fmtPct(minReservePct, 1)}`,
      actual: parts.join(" · "),
      detail: spreadTieBroken
        ? `Reported Excess Spread (${fmtBps(m.excessSpreadBps!.value)}) breaks against Pool WAC − Note Coupon − Servicing (${fmtBps(calcExcessBps)}).`
        : resTieBroken
          ? `Reported Liquidity Reserve (${fmtPct(m.liquidityReservePct!.value, 2)}) breaks against Reserve / Notes (${fmtPct(calcReservePct, 2)}).`
          : status === "PASS"
            ? `Trust excess spread and cash liquidity reserve (${parts.join(", ")}) provide strong bond payment stability.`
            : `Compressed excess spread or thin liquidity reserve (${parts.join(", ")}) weakens stress-case bond protection.`,
      refs,
    });
  }

  // CPAC-04C: ABS Bond DSCR
  const calcAbsDscr =
    m.annualPaceAssessment && m.annualAbsDebtService && m.annualAbsDebtService.value > 0
      ? m.annualPaceAssessment.value / m.annualAbsDebtService.value
      : undefined;
  const effAbsDscr = m.absDscr?.value ?? calcAbsDscr;
  if (effAbsDscr !== undefined) {
    const tieBroken = m.absDscr && calcAbsDscr !== undefined && Math.abs(m.absDscr.value - calcAbsDscr) > 0.03;
    const hardFloor = Math.min(1.05, minAbsDscr);
    const status: CpaceCheckStatus = tieBroken || effAbsDscr < hardFloor ? "FAIL" : effAbsDscr < minAbsDscr ? "WATCH" : "PASS";
    const refs: CpaceCellRef[] = [];
    if (m.absDscr) refs.push(m.absDscr.ref);
    if (m.annualPaceAssessment) refs.push(m.annualPaceAssessment.ref);
    if (m.annualAbsDebtService) refs.push(m.annualAbsDebtService.ref);
    checks.push({
      id: "CPAC-04C",
      category: "C-PACE ABS Capital Structure, OC & Excess Spread",
      title: `C-PACE ABS Bond DSCR Tie (>= ${fmtMult(minAbsDscr)})`,
      status,
      expected: calcAbsDscr !== undefined ? `${fmtMult(calcAbsDscr)} (>= ${fmtMult(minAbsDscr)})` : `>= ${fmtMult(minAbsDscr)}`,
      actual: fmtMult(m.absDscr?.value ?? effAbsDscr),
      detail: tieBroken
        ? `Reported ABS DSCR (${fmtMult(m.absDscr!.value)}) breaks against Annual Assessment / ABS Debt Service (${fmtMult(calcAbsDscr)}).`
        : status === "PASS"
          ? `ABS bond debt service coverage (${fmtMult(effAbsDscr)}) comfortably covers scheduled note principal and interest.`
          : `ABS bond DSCR (${fmtMult(effAbsDscr)}) breaches securitization indenture coverage covenant.`,
      refs,
    });
  }

  // ── Category 5: Pool Property & State Geographic Concentration ──
  let maxPropertySharePct: number | undefined;
  let maxPropertyName: string | undefined;
  let maxStateSharePct: number | undefined;
  let maxStateName: string | undefined;

  if (parsed.assets.length > 0) {
    const sumBal = parsed.assets.reduce((a, b) => a + (b.assessmentBalance ?? 0), 0);
    const hasBal = parsed.assets.some((a) => a.assessmentBalance !== undefined);
    const hasShare = parsed.assets.some((a) => a.sharePct !== undefined);
    const rowBreaks: string[] = [];

    for (const a of parsed.assets) {
      if (a.assessmentBalance !== undefined && sumBal > 0) {
        const calcSh = (a.assessmentBalance / sumBal) * 100;
        if (a.sharePct === undefined) a.sharePct = calcSh;
        else if (Math.abs(a.sharePct - calcSh) > 0.5) rowBreaks.push(`${a.property} share ${fmtPct(a.sharePct, 1)} vs ${fmtPct(calcSh, 1)}`);
      }
      if (a.assessmentBalance !== undefined && a.propertyValue !== undefined && a.propertyValue > 0) {
        const calcRowLtv = (a.assessmentBalance / a.propertyValue) * 100;
        if (a.paceLtvPct === undefined) a.paceLtvPct = calcRowLtv;
        else if (Math.abs(a.paceLtvPct - calcRowLtv) > 0.5) rowBreaks.push(`${a.property} LTV ${fmtPct(a.paceLtvPct, 1)} vs ${fmtPct(calcRowLtv, 1)}`);
      }
      if (a.sir !== undefined && a.sir < 1.0) {
        rowBreaks.push(`${a.property} SIR ${a.sir.toFixed(2)}x < 1.00x`);
      }
    }
    const sumShare = parsed.assets.reduce((a, b) => a + (b.sharePct ?? 0), 0);
    const balTarget = m.poolAssessmentBalance?.value;
    const balOk = !hasBal || balTarget === undefined || Math.abs(sumBal - balTarget) <= tol(Math.max(balTarget, sumBal));
    const shareOk = !hasShare || Math.abs(sumShare - 100) <= 0.5;
    const ok = balOk && shareOk && rowBreaks.length === 0;
    const breakParts: string[] = [];
    if (!balOk) breakParts.push(`Asset balance sum ${fmtMoney(sumBal, ccy)} vs Pool Balance ${fmtMoney(balTarget, ccy)}`);
    if (!shareOk) breakParts.push(`Share sum ${fmtPct(sumShare, 1)} vs 100.0%`);
    if (rowBreaks.length > 0) breakParts.push(...rowBreaks.slice(0, 2));

    checks.push({
      id: "CPAC-05A",
      category: "Pool Property & State Geographic Concentration",
      title: "C-PACE Assessment Pool Asset Schedule Sum, Share & Asset-Level LTV/SIR Reconciliation",
      status: ok ? "PASS" : "FAIL",
      expected: `${balTarget !== undefined ? fmtMoney(balTarget, ccy) : "—"}${hasShare ? " (100.0%)" : ""}`,
      actual: `${hasBal ? fmtMoney(sumBal, ccy) : "—"}${hasShare ? ` (${fmtPct(sumShare, 1)})` : ""}`,
      detail: ok
        ? `Sum of ${parsed.assets.length} C-PACE commercial properties reconciles cleanly to Pool Balance, 100% share & asset-level LTV/SIR.`
        : `Assessment schedule breaks reconciliation (${breakParts.join("; ")}).`,
      refs: parsed.assets.flatMap((a) => a.refs).slice(0, 6),
    });

    // CPAC-05B: Single-Property Concentration Cap
    const byProp = new Map<string, { label: string; share: number; refs: CpaceCellRef[] }>();
    for (const a of parsed.assets) {
      const sh = a.assessmentBalance !== undefined && sumBal > 0 ? (a.assessmentBalance / sumBal) * 100 : (a.sharePct ?? 0);
      const prev = byProp.get(a.propertyGroup);
      if (prev) {
        prev.share += sh;
        prev.refs.push(...a.refs);
      } else {
        byProp.set(a.propertyGroup, { label: a.property, share: sh, refs: [...a.refs] });
      }
    }
    let topProp: { label: string; share: number; refs: CpaceCellRef[] } | undefined;
    for (const entry of byProp.values()) {
      if (!topProp || entry.share > topProp.share) topProp = entry;
    }
    if (topProp) {
      maxPropertySharePct = topProp.share;
      maxPropertyName = topProp.label;
      const hardCap = Math.max(25.0, maxSingleAssetPct + 10.0);
      const status: CpaceCheckStatus = topProp.share > hardCap ? "FAIL" : topProp.share > maxSingleAssetPct ? "WATCH" : "PASS";
      checks.push({
        id: "CPAC-05B",
        category: "Pool Property & State Geographic Concentration",
        title: `Single-Property Assessment Concentration Ceiling (<= ${fmtPct(maxSingleAssetPct, 1)})`,
        status,
        expected: `<= ${fmtPct(maxSingleAssetPct, 1)}`,
        actual: `${fmtPct(topProp.share, 1)} (${topProp.label})`,
        detail:
          status === "PASS"
            ? `Largest single C-PACE assessment (${topProp.label} at ${fmtPct(topProp.share, 1)}) maintains strong pool granularity.`
            : `Single-property concentration (${topProp.label} at ${fmtPct(topProp.share, 1)}) breaches C-PACE ABS diversity guidelines.`,
        refs: topProp.refs.slice(0, 4),
      });
    }

    // CPAC-05C: Single-State Geographic Concentration Cap
    const byState = new Map<string, { share: number; refs: CpaceCellRef[] }>();
    for (const a of parsed.assets) {
      if (!a.state) continue;
      const sh = a.assessmentBalance !== undefined && sumBal > 0 ? (a.assessmentBalance / sumBal) * 100 : (a.sharePct ?? 0);
      const prev = byState.get(a.state);
      if (prev) {
        prev.share += sh;
        prev.refs.push(...a.refs);
      } else {
        byState.set(a.state, { share: sh, refs: [...a.refs] });
      }
    }
    let topState: { state: string; share: number; refs: CpaceCellRef[] } | undefined;
    for (const [st, info] of byState.entries()) {
      if (!topState || info.share > topState.share) topState = { state: st, share: info.share, refs: info.refs };
    }
    if (topState) {
      maxStateSharePct = topState.share;
      maxStateName = topState.state;
      const hardCap = Math.max(55.0, maxSingleStatePct + 20.0);
      const status: CpaceCheckStatus = topState.share > hardCap ? "FAIL" : topState.share > maxSingleStatePct ? "WATCH" : "PASS";
      checks.push({
        id: "CPAC-05C",
        category: "Pool Property & State Geographic Concentration",
        title: `Single-State / Municipal Program Concentration Ceiling (<= ${fmtPct(maxSingleStatePct, 1)})`,
        status,
        expected: `<= ${fmtPct(maxSingleStatePct, 1)}`,
        actual: `${fmtPct(topState.share, 1)} (${topState.state})`,
        detail:
          status === "PASS"
            ? `Largest state exposure (${topState.state} at ${fmtPct(topState.share, 1)}) stays diversified across municipal PACE programs.`
            : `Heavy single-state exposure (${topState.state} at ${fmtPct(topState.share, 1)}) concentrates municipal tax-remittance & statutory risk.`,
        refs: topState.refs.slice(0, 4),
      });
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const watchCount = checks.filter((c) => c.status === "WATCH").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: CpaceOverallStatus =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : watchCount > 0 ? "WATCH" : "PASS";

  let score = 100 - failCount * 20 - watchCount * 8;
  if (checks.some((c) => (c.id === "CPAC-ERR" || c.id === "CPAC-NEG" || c.id === "CPAC-01C" || c.id === "CPAC-02A" || c.id === "CPAC-02B") && c.status === "FAIL")) {
    score = Math.min(score, 40);
  }
  score = Math.max(0, Math.min(100, score));
  const grade: CpaceMetrics["cpaceGrade"] =
    score >= 95 ? "A+" : score >= 85 ? "A" : score >= 75 ? "B" : score >= 65 ? "C" : score >= 50 ? "D" : "F";

  const metricsOut: CpaceMetrics = {
    poolAssessmentBalance: m.poolAssessmentBalance?.value,
    totalPropertyValue: m.totalPropertyValue?.value,
    seniorMortgageBalance: m.seniorMortgageBalance?.value,
    paceLtvPct: effPaceLtv,
    combinedLtvPct: effCltv,
    lenderConsentPct: effConsentPct,
    cumulativeEnergySavings: m.cumulativeEnergySavings?.value,
    annualEnergySavings: m.annualEnergySavings?.value,
    savingsToInvestmentRatio: effSir,
    weightedAvgUsefulLifeYrs: m.weightedAvgUsefulLifeYrs?.value,
    assessmentTermYrs: m.assessmentTermYrs?.value,
    capInterestReserve: m.capInterestReserve?.value,
    capInterestMonths: effCapIMos,
    annualPropertyNoi: m.annualPropertyNoi?.value,
    seniorDebtService: m.seniorDebtService?.value,
    annualPaceAssessment: m.annualPaceAssessment?.value,
    combinedDscr: effCombinedDscr,
    taxCollectionRatePct: m.taxCollectionRatePct?.value,
    taxDelinquencyPct: m.taxDelinquencyPct?.value,
    classANotes: m.classANotes?.value,
    classBNotes: m.classBNotes?.value,
    subordinateNotes: m.subordinateNotes?.value,
    totalAbsNotes: effTotalNotes,
    initialOcPct: effOcPct,
    poolWacPct: m.poolWacPct?.value,
    waNoteCouponPct: m.waNoteCouponPct?.value,
    servicingFeeBps: m.servicingFeeBps?.value,
    excessSpreadBps: effExcessBps,
    liquidityReserveAmt: m.liquidityReserveAmt?.value,
    liquidityReservePct: effReservePct,
    annualAbsDebtService: m.annualAbsDebtService?.value,
    absDscr: effAbsDscr,
    maxPropertySharePct,
    maxPropertyName,
    maxStateSharePct,
    maxStateName,
    cpaceScore: score,
    cpaceGrade: grade,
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
    assets: parsed.assets,
    checks,
    warnings,
    summary: `${overallStatus} — C-PACE ABS Score ${score}/100 (${grade}) · ${passCount} Pass / ${watchCount} Watch / ${failCount} Fail · PACE LTV ${fmtPct(effPaceLtv, 1)} · SIR ${fmtMult(effSir)} · OC ${fmtPct(effOcPct, 1)} · ABS DSCR ${fmtMult(effAbsDscr)}`,
  };
}

export function formatCpaceAssessmentBondMarkdown(report: CpaceAuditReport): string {
  const m = report.metrics;
  const ccy = report.currency;
  const lines: string[] = [
    "# Crossfoot Institutional Commercial PACE (C-PACE) Assessment Bond & ABS Audit Memo",
    "",
    `- **Engine Version:** v${mdCell(report.engineVersion, true)}`,
    `- **Source:** ${mdCell(report.sourceName, true)} (${report.sourceKind})`,
    `- **Period / Cutoff:** ${mdCell(report.periodLabel, true)}`,
    `- **Overall Verdict:** **${report.overallStatus}** — C-PACE ABS Score **${m.cpaceScore}/100 (${m.cpaceGrade})** (${report.passCount} Pass / ${report.watchCount} Watch / ${report.failCount} Fail)`,
    "",
    `## Key C-PACE Collateral, Statutory SIR & ABS Securitization Metrics (${mdCell(ccy)})`,
    "",
    "| Metric | Value |",
    "| --- | --- |",
    `| Pool Assessment Balance / Property Value / PACE LTV | ${fmtMoney(m.poolAssessmentBalance, ccy)} / ${fmtMoney(m.totalPropertyValue, ccy)} / ${fmtPct(m.paceLtvPct, 1)} |`,
    `| Senior Mortgage Balance / Combined LTV (CLTV) / Lender Consent | ${fmtMoney(m.seniorMortgageBalance, ccy)} / ${fmtPct(m.combinedLtvPct, 1)} / ${fmtPct(m.lenderConsentPct, 1)} |`,
    `| Statutory SIR / Assessment Term / Useful Life (WUL) | ${fmtMult(m.savingsToInvestmentRatio)} / ${m.assessmentTermYrs !== undefined ? `${m.assessmentTermYrs.toFixed(1)} yrs` : "—"} / ${m.weightedAvgUsefulLifeYrs !== undefined ? `${m.weightedAvgUsefulLifeYrs.toFixed(1)} yrs` : "—"} |`,
    `| Property NOI / Combined DSCR / Tax Collection / Delinquency | ${fmtMoney(m.annualPropertyNoi, ccy)} / ${fmtMult(m.combinedDscr)} / ${fmtPct(m.taxCollectionRatePct, 1)} / ${fmtPct(m.taxDelinquencyPct, 1)} |`,
    `| Total ABS Notes / Initial OC / Excess Spread / Reserve | ${fmtMoney(m.totalAbsNotes, ccy)} / ${fmtPct(m.initialOcPct, 1)} / ${fmtBps(m.excessSpreadBps)} / ${fmtPct(m.liquidityReservePct, 2)} |`,
    `| ABS Bond DSCR / Cap-I Runway / Top Property / Top State | ${fmtMult(m.absDscr)} / ${m.capInterestMonths !== undefined ? `${m.capInterestMonths.toFixed(1)} mos` : "—"} / ${fmtPct(m.maxPropertySharePct, 1)} / ${fmtPct(m.maxStateSharePct, 1)} |`,
    "",
  ];

  if (report.assets.length > 0) {
    lines.push("## C-PACE Assessment Pool Asset Schedule", "", "| Property | State | Type | Assessment | PACE LTV | SIR | Consent | Share % |", "| --- | --- | --- | --- | --- | --- | --- | --- |");
    for (const a of report.assets) {
      lines.push(
        `| ${mdCell(a.property, true)} | ${mdCell(a.state ?? "—", true)} | ${mdCell(a.propertyType ?? "—", true)} | ${fmtMoney(a.assessmentBalance, ccy)} | ${fmtPct(a.paceLtvPct, 1)} | ${fmtMult(a.sir)} | ${a.lenderConsent === true ? "Yes" : a.lenderConsent === false ? "No" : "—"} | ${fmtPct(a.sharePct, 1)} |`,
      );
    }
    lines.push("");
  }

  lines.push(`## Deterministic Audit Proofs (${report.checks.length} Checks)`, "", "| ID | Category | Proof | Expected | Actual | Status | Cells | Detail |", "| --- | --- | --- | --- | --- | --- | --- | --- |");
  for (const ch of report.checks) {
    const refStr = ch.refs.length > 0 ? ch.refs.map((r) => `${mdCell(r.sheet, true)}!${mdCell(r.address, true)}`).join(", ") : "—";
    lines.push(
      `| ${mdCell(ch.id)} | ${mdCell(ch.category)} | ${mdCell(ch.title, true)} | ${mdCell(ch.expected ?? "—", true)} | ${mdCell(ch.actual ?? "—", true)} | **${ch.status}** | ${refStr} | ${mdCell(ch.detail, true)} |`,
    );
  }

  if (report.warnings.length > 0) {
    lines.push("", "## Warnings", "");
    for (const w of report.warnings) lines.push(`- ${mdCell(w, true)}`);
  }

  return lines.join("\n") + "\n";
}
