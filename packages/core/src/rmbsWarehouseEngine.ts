/**
 * Crossfoot v20.0.0 — 75th Enterprise Super-Engine (LANDMARK RELEASE):
 * Institutional Whole-Loan Mortgage Warehouse, Non-QM Jumbo & RMBS-Securitization Credit-Facility Engine
 * (PennyMac / UWM / Angel Oak / Onslow Bay / Invictus / Redwood Trust / MRA Repurchase Facilities).
 *
 * Deterministic mortgage warehouse & RMBS credit-facility audit covering:
 *  - RMBSW-01A/B/C/D: Eligible Collateral UPB Bridge (Total UPB − Ineligible UPB), Borrowing Base Valuation Tie
 *    (min(Eligible UPB, Market Value) × Advance Rate), Mark-to-Market Haircut Coverage & Undrawn Capacity Reconciliation
 *  - RMBSW-02A/B/C/D: Borrowing Base Sufficiency / Margin Call Gate (Drawn <= Borrowing Base), Commitment Ceiling,
 *    Wet-Funding Sublimit (<= 25% of Eligible UPB) & Aged-Loan (>60d) Dwell Sublimit (<= 10% / Avg Dwell <= 60d)
 *  - RMBSW-03A/B/C/D: Pool Credit Quality — WA FICO (>= 720), WA LTV (<= 75%), WA DTI (<= 43%) & Investor WA DSCR (>= 1.15x),
 *    and 30+ Day Delinquency Trigger (<= 3.0%)
 *  - RMBSW-04A/B/C: Net Interest Carry Spread Tie ((WAC − Warehouse Repo Rate) × 100 bps >= 75 bps), Annualized Net Interest
 *    Income Bridge (Interest Income − Funding Cost) & Target RMBS Securitization Takeout Price Coverage (>= Advance Rate)
 *  - RMBSW-05A/B/C: Seller/Servicer Financial Covenants — Adjusted Tangible Net Worth (TNW >= floor), Unrestricted Cash &
 *    Liquidity (>= max(floor, 5% × Drawn)) & Total Debt / TNW Leverage Ratio (<= 10.0x)
 *  - RMBSW-06A/B/C: Originator / Correspondent Schedule Sum Tie, Single-Originator Concentration Cap (<= 30%) & Approved Counterparty Gate
 *  - RMBSW-ERR / RMBSW-NEG: Fail-closed Formula Error / Stale Cache Gate & Physical/Credit Bounds Gate
 */

import {
  CROSSFOOT_VERSION,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxSheetModel,
  type XlsxWorkbookModel,
} from "./types.ts";
import { parseFinancialNumber } from "./decimal.ts";

export type RmbsWarehouseCheckStatus = "PASS" | "WATCH" | "FAIL";
export type RmbsWarehouseOverallStatus = "PASS" | "WATCH" | "FAIL" | "INCOMPLETE";

export interface RmbsWarehouseCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface RmbsWarehouseCheck {
  id: string;
  category:
    | "Collateral Pool & Borrowing Base"
    | "Facility Capacity, Margin Call & Sublimits"
    | "Whole-Loan Credit Quality & Delinquency"
    | "Carry Spread, NII & RMBS Execution"
    | "Seller/Servicer Financial Covenants"
    | "Originator Concentration & Approval"
    | "Formula & Integrity Gate";
  title: string;
  status: RmbsWarehouseCheckStatus;
  expected?: string;
  actual?: string;
  delta?: string;
  detail: string;
  refs: RmbsWarehouseCellRef[];
}

export interface RmbsOriginatorRow {
  originator: string;
  originatorGroup: string;
  approved: boolean;
  upb?: number;
  sharePct?: number;
  waFico?: number;
  waLtvPct?: number;
  dq30PlusPct?: number;
  refs: RmbsWarehouseCellRef[];
}

export interface RmbsWarehouseMetrics {
  totalPoolUpb?: number;
  ineligibleUpb?: number;
  eligibleUpb?: number;
  wetFundedUpb?: number;
  agedLoansUpb?: number;
  marketValue?: number;
  advanceRatePct?: number;
  mtmHaircutPct?: number;
  borrowingBase?: number;
  facilityCommitment?: number;
  drawnBalance?: number;
  availableCapacity?: number;
  marginDeficit?: number;
  waFico?: number;
  waLtvPct?: number;
  waDtiPct?: number;
  waDscr?: number;
  nonQmMixPct?: number;
  wetFundingPct?: number;
  agedLoanPct?: number;
  avgDwellDays?: number;
  dq30PlusPct?: number;
  waCouponPct?: number;
  warehouseRatePct?: number;
  netCarrySpreadBps?: number;
  annualInterestIncome?: number;
  annualFundingCost?: number;
  netInterestIncome?: number;
  secExecutionPrice?: number;
  gainOnSaleBps?: number;
  tangibleNetWorth?: number;
  unrestrictedLiquidity?: number;
  debtToTnwRatio?: number;
  maxOriginatorSharePct?: number;
  maxOriginatorName?: string;
  unapprovedOriginatorCount: number;
  rmbsScore: number;
  rmbsGrade: "A+" | "A" | "B" | "C" | "D" | "F";
}

export interface RmbsWarehouseAuditOptions {
  /** Minimum weighted-average FICO score (default 720; distress breach < 660) */
  minWaFico?: number;
  /** Maximum weighted-average LTV % (default 75.0%; hard breach > 85.0%) */
  maxWaLtvPct?: number;
  /** Maximum weighted-average DTI % (default 43.0%; hard breach > 50.0%) */
  maxWaDtiPct?: number;
  /** Minimum investor DSCR ratio for DSCR / Non-QM pools (default 1.15x; breach < 1.00x) */
  minWaDscr?: number;
  /** Maximum wet-funded loan share % of eligible UPB (default 25.0%; hard breach > 35.0%) */
  maxWetFundingPct?: number;
  /** Maximum aged (>60d) loan share % of eligible UPB (default 10.0%; hard breach > 20.0%) */
  maxAgedLoanPct?: number;
  /** Maximum average warehouse dwell days (default 60; hard breach > 90) */
  maxDwellDays?: number;
  /** Maximum 30+ day delinquency % (default 3.0%; hard breach > 5.0%) */
  maxDq30Pct?: number;
  /** Minimum net interest carry spread in bps (default 75; negative carry < 0 = FAIL) */
  minCarrySpreadBps?: number;
  /** Minimum seller/servicer Adjusted Tangible Net Worth in base currency (default 50,000,000 in USD/EUR/GBP/etc.) */
  minTnw?: number;
  /** Minimum seller/servicer unrestricted liquidity floor in base currency (default 15,000,000; also checks 5% of Drawn) */
  minLiquidity?: number;
  /** Maximum Total Debt / Adjusted TNW leverage ratio (default 10.0x; hard breach > 15.0x) */
  maxDebtToTnw?: number;
  /** Maximum single originator/correspondent concentration % (default 30.0%; severe > 45.0%) */
  maxOriginatorPct?: number;
  /** Monetary materiality tolerance in base currency units (default 10,000; 0 = exact) */
  materiality?: number;
  /** Currency override (ISO-4217) */
  currency?: string;
}

export interface RmbsWarehouseAuditReport {
  engineVersion: string;
  sourceName: string;
  sourceKind: "XLSX" | "PDF";
  currency: string;
  periodLabel: string;
  overallStatus: RmbsWarehouseOverallStatus;
  passCount: number;
  watchCount: number;
  failCount: number;
  metrics: RmbsWarehouseMetrics;
  originators: RmbsOriginatorRow[];
  checks: RmbsWarehouseCheck[];
  warnings: string[];
  summary: string;
}

interface ExtractedMetric {
  value: number;
  ref: RmbsWarehouseCellRef;
  rawLabel: string;
  fromPercentFmt?: boolean;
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
  return `${v.toFixed(1)} bps`;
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
  // Require currency prefix or spelled-out scale word so bare "(B)" in "Class (B)" never scales!
  if (
    new RegExp(`(?:in\\s+|${CCY_PREFIX_RE}\\s*)(?:billions?|bn\\b|b\\b)`).test(low) ||
    new RegExp(`\\(\\s*(?:${CCY_PREFIX_RE}\\s*(?:billions?|bn|b)|(?:billions?|bn))\\s*\\)`).test(low)
  ) {
    return 1e9;
  }
  if (
    new RegExp(`(?:in\\s+|${CCY_PREFIX_RE}\\s*)(?:millions?|mm\\b|mn\\b|m\\b)`).test(low) ||
    new RegExp(`\\(\\s*(?:${CCY_PREFIX_RE}\\s*(?:millions?|mm|mn|m)|(?:millions?|mm|mn))\\s*\\)`).test(low)
  ) {
    return 1e6;
  }
  if (
    new RegExp(`(?:in\\s+|${CCY_PREFIX_RE}\\s*)(?:thousands?|k\\b)`).test(low) ||
    new RegExp(`\\(\\s*(?:${CCY_PREFIX_RE}\\s*(?:thousands?|k)|thousands?)\\s*\\)`).test(low)
  ) {
    return 1e3;
  }
  if (
    new RegExp(`\\(\\s*(?:exact|units|dollars|whole\\s+dollars|${CCY_PREFIX_RE})\\s*\\)`).test(low)
  ) {
    return 1;
  }
  return undefined;
}

function detectRowScaleHint(label: string): number | undefined {
  const low = label.toLowerCase();
  if (new RegExp(`\\(\\s*(?:${CCY_PREFIX_RE}\\s*(?:billions?|bn|b)|(?:billions?|bn))\\s*\\)`).test(low)) return 1e9;
  if (new RegExp(`\\(\\s*(?:${CCY_PREFIX_RE}\\s*(?:millions?|mm|mn|m)|(?:millions?|mm|mn))\\s*\\)`).test(low)) return 1e6;
  if (new RegExp(`\\(\\s*(?:${CCY_PREFIX_RE}\\s*(?:thousands?|k)|thousands?)\\s*\\)`).test(low)) return 1e3;
  if (new RegExp(`\\(\\s*(?:exact|units|dollars|whole\\s+dollars|${CCY_PREFIX_RE})\\s*\\)`).test(low)) return 1;
  return undefined;
}

function stripRmbsUnits(raw: string): string {
  return raw
    .replace(/\b(?:bps|bp)\b/gi, "")
    .replace(/\b(?:days?|d)\b/gi, "")
    .replace(/\b(?:pts?|points?|%\s*of\s*par|%\s*par)\b/gi, "")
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
  const rawVal = cell.rawType === "formula" ? (cell.evaluatedValue ?? cell.cachedValue) : (cell.evaluatedValue ?? cell.cachedValue);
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
    const cleaned = stripRmbsUnits(trimmed);
    const parsed = parseFinancialNumber(cleaned, { bannerScale: 1n });
    if (!parsed || parsed.isZeroDash) return undefined;
    const val = Number(parsed.valueMicro) / 1e6;
    if (!Number.isFinite(val)) return undefined;
    // RT187-01: parseFinancialNumber("0.85%") already returns 0.85 in percentage points (NOT 0.0085)!
    const alreadyPctPts = isPct || parsed.isPercent;
    return {
      value: val,
      isPercentFmt: false,
      isAlreadyPctPoints: alreadyPctPts,
      inlineSuffixScaled: parsed.scaleMultiplier > 1n,
    };
  }
  return undefined;
}

function normalizePct(val: number, fromPercentFmt?: boolean, isAlreadyPctPoints?: boolean, maxFractionThreshold = 1.5): number {
  if (isAlreadyPctPoints) return val;
  if (fromPercentFmt) {
    if (Math.abs(val) <= maxFractionThreshold) return val * 100;
    return val;
  }
  // Unformatted ratio (e.g. 0.88 for 88% advance rate, 0.715 for 71.5% LTV)
  if (Math.abs(val) > 0 && Math.abs(val) <= 1.0) return val * 100;
  return val;
}

function normalizeSmallRatePct(val: number, fromPercentFmt?: boolean, isAlreadyPctPoints?: boolean, labelHasPct?: boolean): number {
  if (isAlreadyPctPoints) return val;
  if (fromPercentFmt) {
    if (Math.abs(val) <= 1.5) return val * 100;
    return val;
  }
  // RT187-01: When the row label explicitly declares `(%)` (e.g. "30+ Days Delinquency (%)" = 0.45), treat unformatted numbers as percentage points;
  // only convert unformatted decimals <= 0.25 without `(%)` label (e.g. "WAC" = 0.0765 -> 7.65%).
  if (!labelHasPct && Math.abs(val) > 0 && Math.abs(val) <= 0.25) return val * 100;
  return val;
}

function normalizeOriginatorGroup(name: string): string {
  return cleanLabel(name)
    .toLowerCase()
    .replace(/\b(?:llc|l\.l\.c\.|inc\.?|corp\.?|corporation|ltd\.?|limited|lp|l\.p\.|n\.a\.|na|fsb|bank|mortgage|home\s+loans?|lending|financial|funding|correspondent|originations?|services?|group|holdings?)\b/gi, "")
    .replace(/[^a-z0-9]+/g, " ")
    .trim();
}

function hasRmbsWarehouseAnchor(corpus: string): boolean {
  const low = corpus.toLowerCase();
  // Explicit exclusions for non-mortgage commercial/industrial logistics warehouses & unrelated asset classes
  const isIndustrialLogisticsWarehouse =
    /(?:prologis|rexford|stag\s+industrial|cold\s+storage|fulfillment\s+center|distribution\s+center|pallet\s+position|dock\s+doors?|square\s+feet|sq\.?\s*ft\.?|industrial\s+reit|warehouse\s+occupancy|logistics\s+warehouse|warehouse\s+lease)/i.test(low) &&
    !/(?:whole[\s-]+loan|non[\s-]+qm|rmbs|mortgage\s+warehouse|master\s+repurchase|borrowing\s+base|wa\s+fico|weighted[\s-]+average\s+fico|wet[\s-]+fund)/i.test(low);
  if (isIndustrialLogisticsWarehouse) return false;

  // RT187-10: Reject CLO/leveraged-loan warehouse and MSR-only repo facilities unless whole-loan/Non-QM/RMBS/wet-fund anchors exist!
  const hasWholeLoanRmbsAnchor =
    /(?:whole[\s-]+loan|non[\s-]+qm|rmbs|mortgage\s+warehouse|wet[\s-]+fund|jumbo\s+(?:mortgage|loan)|dscr\s+investor|home\s+loan|securitization\s+(?:takeout|execution))/i.test(low);
  const isUnrelatedSector =
    /(?:offshore\s+wind|nuclear\s+smr|lng\s+liquefaction|aircraft\s+engine|auto\s+abs|credit\s+card\s+master\s+trust|student\s+loan\s+abs|catastrophe\s+bond|timberland|clo\s+(?:tranche|warehouse)|leveraged\s+loan\s+(?:clo|warehouse)|msr[\s-]+only|mortgage\s+servicing\s+rights?\s+(?:\(msr\)\s+)?(?:financing|repo|facility|line)|semiconductor\s+fab)/i.test(low) &&
    !hasWholeLoanRmbsAnchor;
  if (isUnrelatedSector) return false;

  // Positive mortgage warehouse / Non-QM / RMBS repo facility signals
  let hits = 0;
  if (/(?:mortgage\s+warehouse|whole[\s-]+loan\s+warehouse|rmbs\s+warehouse|warehouse\s+(?:repurchase|credit|repo)\s+facility|master\s+repurchase\s+agreement|\bmra\s+facility\b)/i.test(low)) hits += 3;
  if (/(?:non[\s-]+qm|jumbo\s+(?:mortgage|whole[\s-]+loan|rmbs)|rmbs\s+securitization|whole[\s-]+loan\s+pool|residential\s+mortgage\s+backed)/i.test(low)) hits += 2;
  if (/(?:borrowing\s+base|eligible\s+(?:collateral\s+)?upb|ineligible\s+upb|advance\s+rate)/i.test(low)) hits += 1;
  if (/(?:wet[\s-]+fund(?:ed|ing)|aged\s+loans?|warehouse\s+dwell|dwell\s+time)/i.test(low)) hits += 2;
  if (/(?:(?:wa|weighted[\s-]+(?:average|avg\.?))\s+fico|fico\s+score)/i.test(low)) hits += 1;
  if (/(?:(?:wa|weighted[\s-]+(?:average|avg\.?))\s+(?:ltv|cltv|dti|coupon|wac)|warehouse\s+(?:repo\s+)?rate|net\s+carry\s+spread)/i.test(low)) hits += 1;
  if (/(?:tangible\s+net\s+worth|\btnw\b|seller\s*\/\s*servicer|originator\s+concentration|correspondent\s+lender)/i.test(low)) hits += 1;
  if (/(?:securitization\s+(?:takeout|execution)\s+price|rmbs\s+execution|gain[\s-]+on[\s-]+sale)/i.test(low)) hits += 1;
  // RT187-10: Require a genuine mortgage/RMBS anchor (not bare `servicer` from CLO/ABS!)
  const hasMortgageAnchor =
    /(?:mortgage\s+warehouse|rmbs|non[\s-]+qm|whole[\s-]+loan|wet[\s-]+fund|fico|wac|dscr\s+investor|jumbo\s+(?:mortgage|loan)|home\s+loan|correspondent\s+(?:lender|lending|originator)|securitization\s+(?:takeout|execution)|residential\s+mortgage)/i.test(low);
  return hasMortgageAnchor && hits >= 3;
}

interface ParsedSchedule {
  currency: string;
  periodLabel: string;
  hasAnchor: boolean;
  metrics: {
    totalPoolUpb?: ExtractedMetric;
    ineligibleUpb?: ExtractedMetric;
    eligibleUpb?: ExtractedMetric;
    wetFundedUpb?: ExtractedMetric;
    agedLoansUpb?: ExtractedMetric;
    marketValue?: ExtractedMetric;
    advanceRatePct?: ExtractedMetric;
    mtmHaircutPct?: ExtractedMetric;
    borrowingBase?: ExtractedMetric;
    facilityCommitment?: ExtractedMetric;
    drawnBalance?: ExtractedMetric;
    availableCapacity?: ExtractedMetric;
    marginDeficit?: ExtractedMetric;
    waFico?: ExtractedMetric;
    waLtvPct?: ExtractedMetric;
    waDtiPct?: ExtractedMetric;
    waDscr?: ExtractedMetric;
    nonQmMixPct?: ExtractedMetric;
    wetFundingPct?: ExtractedMetric;
    agedLoanPct?: ExtractedMetric;
    avgDwellDays?: ExtractedMetric;
    dq30PlusPct?: ExtractedMetric;
    waCouponPct?: ExtractedMetric;
    warehouseRatePct?: ExtractedMetric;
    netCarrySpreadBps?: ExtractedMetric;
    annualInterestIncome?: ExtractedMetric;
    annualFundingCost?: ExtractedMetric;
    netInterestIncome?: ExtractedMetric;
    secExecutionPrice?: ExtractedMetric;
    gainOnSaleBps?: ExtractedMetric;
    tangibleNetWorth?: ExtractedMetric;
    unrestrictedLiquidity?: ExtractedMetric;
    debtToTnwRatio?: ExtractedMetric;
  };
  originators: RmbsOriginatorRow[];
  formulaErrors: RmbsWarehouseCellRef[];
  staleCells: RmbsWarehouseCellRef[];
  warnings: string[];
}

function classifyMetricRow(
  rawLabel: string,
  val: number,
  isPctFmt: boolean,
  isAlreadyPctPoints: boolean,
  inlineSuffixScaled: boolean,
  effectiveScale: number,
  ref: RmbsWarehouseCellRef,
  out: ParsedSchedule["metrics"],
): boolean {
  const lbl = cleanLabel(rawLabel);
  const low = lbl.toLowerCase();
  const rowScaleHint = detectRowScaleHint(lbl);
  const moneyScale = inlineSuffixScaled ? 1 : (rowScaleHint ?? effectiveScale);
  const moneyVal = val * moneyScale;
  const labelHasPct = /%|(?:\b(?:pct|percent)\b)/i.test(low);
  const isCovenantOrLimit = /\b(?:min(?:imum)?|max(?:imum)?|covenant|floor|ceiling|trigger|threshold|limit|cap|requirement|sublimit|bucket|count|below|above)\b|[<>]/i.test(low);

  const setIfEmpty = (key: keyof ParsedSchedule["metrics"], v: number, fromPct?: boolean) => {
    if (out[key] === undefined) {
      out[key] = { value: v, ref, rawLabel: lbl, fromPercentFmt: fromPct };
    }
  };

  // 1. Pool UPB & Borrowing Base Waterfall (careful ordering so Ineligible/Eligible/Wet/Aged never hijack Total Pool UPB!)
  if (/(?:ineligible|defective|excluded)\s+(?:collateral\s+|loan\s+|mortgage\s+)?(?:upb|balance|principal|loans?)/i.test(low) && !/(?:%|pct|percent|share|ratio)/i.test(low)) {
    setIfEmpty("ineligibleUpb", moneyVal);
    return true;
  }
  if (/(?:eligible)\s+(?:collateral\s+|mortgage\s+|whole[\s-]+loan\s+|pool\s+)?(?:upb|balance|principal)/i.test(low) && !/(?:%|pct|percent|share|ratio|market\s+value)/i.test(low)) {
    setIfEmpty("eligibleUpb", moneyVal);
    return true;
  }
  if (/(?:wet[\s-]+fund(?:ed|ing))\s+(?:loan(?:s)?\s+|collateral\s+)?(?:upb|balance|principal|amount)/i.test(low) && !/(?:%|pct|percent|share|ratio|sublimit|cap|limit|advance)/i.test(low)) {
    setIfEmpty("wetFundedUpb", moneyVal);
    return true;
  }
  if (/(?:aged|stale|>?\s*60[\s-]*d(?:ay)?s?)\s+(?:loan(?:s)?\s+|collateral\s+)?(?:upb|balance|principal|amount)/i.test(low) && !/(?:%|pct|percent|share|ratio|sublimit|cap|limit|days|advance)/i.test(low)) {
    setIfEmpty("agedLoansUpb", moneyVal);
    return true;
  }
  if (/(?:total\s+(?:whole[\s-]+loan\s+|mortgage\s+|collateral\s+)?pool|aggregate\s+(?:pool\s+)?(?:upb|principal\s+balance)|gross\s+(?:pool\s+|mortgage\s+)?upb|total\s+pool\s+upb|whole[\s-]+loan\s+pool\s+upb)/i.test(low) && !/(?:%|pct|percent|ineligible|eligible|wet|aged|market\s+value)/i.test(low)) {
    setIfEmpty("totalPoolUpb", moneyVal);
    return true;
  }
  if (/(?:mark[\s-]+to[\s-]+market|mtm|fair\s+market|collateral\s+market|eligible\s+(?:pool\s+)?market)\s+value/i.test(low) && !/(?:%|pct|percent|haircut|ratio|price)/i.test(low)) {
    setIfEmpty("marketValue", moneyVal);
    return true;
  }
  if (/(?:(?:contractual|warehouse|blended|weighted[\s-]+average|wa)?\s*advance\s+rate)/i.test(low) && !/(?:wet|aged|stale|step[\s-]+down)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("advanceRatePct", normalizePct(val, isPctFmt, isAlreadyPctPoints), isPctFmt || isAlreadyPctPoints);
    return true;
  }
  if (/(?:(?:mtm|mark[\s-]+to[\s-]+market|collateral|valuation)\s+haircut)/i.test(low) && !/(?:upb|balance|\$)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("mtmHaircutPct", normalizeSmallRatePct(val, isPctFmt, isAlreadyPctPoints, labelHasPct), isPctFmt || isAlreadyPctPoints);
    return true;
  }
  if (/(?:borrowing\s+base|maximum\s+borrowing\s+base|net\s+borrowing\s+base|computed\s+borrowing\s+base|eligible\s+borrowing\s+base)/i.test(low) && !/(?:deficit|shortfall|excess|headroom|surplus|utilization|availab|undrawn|cushion|minimum|%|pct)/i.test(low)) {
    setIfEmpty("borrowingBase", moneyVal);
    return true;
  }
  if (/(?:(?:total\s+)?(?:warehouse\s+)?facility\s+commitment|maximum\s+aggregate\s+purchase\s+price|committed\s+warehouse\s+line|facility\s+size|warehouse\s+line\s+limit)/i.test(low) && !/(?:available|undrawn|unused|utilization|%|pct)/i.test(low)) {
    setIfEmpty("facilityCommitment", moneyVal);
    return true;
  }
  if (/(?:drawn\s+(?:warehouse\s+)?(?:balance|advance|amount|debt|facility)|outstanding\s+(?:warehouse\s+|repo\s+|repurchase\s+)?(?:balance|advance|purchase\s+price)|warehouse\s+(?:debt|balance)\s+drawn|current\s+warehouse\s+draw)/i.test(low) && !/(?:available|undrawn|unused|commitment|cap|limit|ineligible|%|pct|rate|cost)/i.test(low)) {
    setIfEmpty("drawnBalance", moneyVal);
    return true;
  }
  if (/(?:available\s+(?:warehouse\s+|borrowing\s+|facility\s+)?capacity|undrawn\s+(?:warehouse\s+|facility\s+)?(?:capacity|availability|headroom)|borrowing\s+base\s+(?:headroom|excess|availability))/i.test(low) && !/(?:%|pct)/i.test(low)) {
    setIfEmpty("availableCapacity", moneyVal);
    return true;
  }
  if (/(?:margin\s+(?:call|deficit|shortfall)|borrowing\s+base\s+(?:deficit|shortfall))/i.test(low) && !/(?:%|pct|trigger|threshold|minimum)/i.test(low)) {
    setIfEmpty("marginDeficit", moneyVal);
    return true;
  }

  // 2. Collateral Credit Quality & Sublimits (RT187-06: never allow covenant/trigger/limit rows to hijack pool actuals!)
  if (/(?:(?:wa|weighted[\s-]+(?:average|avg\.?)|pool\s+avg\.?|average)?\s*fico(?:\s+score)?)/i.test(low) && !isCovenantOrLimit && !/(?:share|%|pct|bucket)/i.test(low)) {
    setIfEmpty("waFico", val);
    return true;
  }
  if (/(?:(?:wa|weighted[\s-]+(?:average|avg\.?)|pool)?\s*(?:c?ltv|loan[\s-]+to[\s-]+value))/i.test(low) && !/(?:haircut|advance|share|bucket)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("waLtvPct", normalizePct(val, isPctFmt, isAlreadyPctPoints), isPctFmt || isAlreadyPctPoints);
    return true;
  }
  if (/(?:(?:wa|weighted[\s-]+(?:average|avg\.?)|pool)?\s*(?:dti|debt[\s-]+to[\s-]+income))/i.test(low) && !/(?:share|bucket)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("waDtiPct", normalizePct(val, isPctFmt, isAlreadyPctPoints), isPctFmt || isAlreadyPctPoints);
    return true;
  }
  if (/(?:(?:wa|weighted[\s-]+(?:average|avg\.?)|investor|pool)?\s*dscr)/i.test(low) && !/(?:share|%|pct|bucket)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("waDscr", val);
    return true;
  }
  if (/(?:non[\s-]+qm|expanded[\s-]+credit)\s+(?:pool\s+)?(?:mix|share|concentration|%)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("nonQmMixPct", normalizePct(val, isPctFmt, isAlreadyPctPoints), isPctFmt || isAlreadyPctPoints);
    return true;
  }
  if ((/(?:wet[\s-]+fund(?:ed|ing))\s+(?:share|mix|ratio|%|pct|percent|concentration)/i.test(low) || /^wet[\s-]+fund(?:ed|ing)\s*\(%\)$/i.test(low)) && !isCovenantOrLimit) {
    setIfEmpty("wetFundingPct", normalizeSmallRatePct(val, isPctFmt, isAlreadyPctPoints, labelHasPct), isPctFmt || isAlreadyPctPoints);
    return true;
  }
  if ((/(?:aged|stale|>?\s*60[\s-]*d(?:ay)?s?)\s+(?:loan(?:s)?\s+)?(?:share|mix|ratio|%|pct|percent|concentration)/i.test(low) || /^aged\s+loans?\s*\(%\)$/i.test(low)) && !isCovenantOrLimit) {
    setIfEmpty("agedLoanPct", normalizeSmallRatePct(val, isPctFmt, isAlreadyPctPoints, labelHasPct), isPctFmt || isAlreadyPctPoints);
    return true;
  }
  if (/(?:(?:average|avg\.?|wa|weighted[\s-]+average)\s+(?:warehouse\s+)?dwell(?:\s+(?:time|days|period))?|warehouse\s+dwell\s+days)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("avgDwellDays", val);
    return true;
  }
  if (/(?:30\+?\s*d(?:ay)?s?\s+(?:delinquency|dq)|delinquency\s*(?:rate|30\+)|dq\s*30\+)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("dq30PlusPct", normalizeSmallRatePct(val, isPctFmt, isAlreadyPctPoints, labelHasPct), isPctFmt || isAlreadyPctPoints);
    return true;
  }

  // 3. Carry Spread, NII & Securitization Execution
  if (/(?:(?:wa|weighted[\s-]+(?:average|avg\.?))\s+(?:mortgage\s+)?(?:coupon|note\s+rate)|gross\s+wac|\bwac\b)/i.test(low) && !/(?:spread|income|cost|funding)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("waCouponPct", normalizeSmallRatePct(val, isPctFmt, isAlreadyPctPoints, labelHasPct), isPctFmt || isAlreadyPctPoints);
    return true;
  }
  if (/(?:warehouse\s+(?:repo\s+|financing\s+|funding\s+)?rate|repo\s+(?:financing\s+)?rate|all[\s-]+in\s+warehouse\s+(?:rate|cost)|sofr\s*\+\s*spread)/i.test(low) && !/(?:cost\s*\(|expense|interest\s+cost\s*\()/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("warehouseRatePct", normalizeSmallRatePct(val, isPctFmt, isAlreadyPctPoints, labelHasPct), isPctFmt || isAlreadyPctPoints);
    return true;
  }
  if (/(?:net\s+(?:interest\s+)?carry\s+spread|warehouse\s+carry\s+spread|wac[\s-]+to[\s-]+repo\s+spread|net\s+carry\s*\(\s*(?:bps|%)\s*\))/i.test(low) && !/(?:[$€£¥₹₩]|usd|eur|gbp|millions?|mm|mn|bn|\$m|\$k)/i.test(low) && !isCovenantOrLimit) {
    const isBpsLbl = /\bbps\b|\bbp\b/i.test(low);
    let bpsVal: number;
    if (isAlreadyPctPoints) {
      // RT187-01: String/PDF "0.75%" already has val = 0.75 percentage points -> 75 bps (multiply by 100 ONCE!)
      bpsVal = val * 100;
    } else if (isPctFmt && !isBpsLbl) {
      // Excel percent-formatted 0.0075 -> 75 bps
      bpsVal = val * 10_000;
    } else if (!isBpsLbl && labelHasPct) {
      // Label says "(%)" with unformatted 1.50 -> 150 bps
      bpsVal = val * 100;
    } else {
      bpsVal = val;
    }
    setIfEmpty("netCarrySpreadBps", bpsVal);
    return true;
  }
  if (/(?:annual(?:ized)?\s+(?:gross\s+)?(?:mortgage\s+)?interest\s+income|gross\s+interest\s+income|pool\s+interest\s+income)/i.test(low) && !/(?:net\s+interest|rate|%)/i.test(low)) {
    setIfEmpty("annualInterestIncome", moneyVal);
    return true;
  }
  if (/(?:annual(?:ized)?\s+(?:warehouse\s+)?(?:funding|financing|repo\s+interest|interest)\s+(?:cost|expense)|warehouse\s+interest\s+expense)/i.test(low) && !/(?:rate|%|bps)/i.test(low)) {
    setIfEmpty("annualFundingCost", moneyVal);
    return true;
  }
  if (/(?:(?:annual(?:ized)?\s+)?net\s+interest\s+(?:income|carry)|warehouse\s+net\s+interest\s+income|\bnii\b)/i.test(low) && !/(?:spread|bps|margin|%)/i.test(low)) {
    setIfEmpty("netInterestIncome", moneyVal);
    return true;
  }
  if (/(?:(?:target\s+)?(?:rmbs\s+)?securitization\s+(?:takeout\s+|exit\s+)?(?:execution\s+)?price|rmbs\s+execution\s+price|takeout\s+execution\s+price)/i.test(low) && !isCovenantOrLimit) {
    // RT187-09: Unformatted decimal 1.0235 (= 102.35% of par) normalizes to 102.35 pts whether or not % format is applied!
    const px = !isAlreadyPctPoints && val > 0 && val <= 2.0 ? val * 100 : val;
    setIfEmpty("secExecutionPrice", px);
    return true;
  }
  if (/(?:(?:implied\s+|rmbs\s+)?gain[\s-]+on[\s-]+sale|securitization\s+execution\s+margin)/i.test(low) && /(?:bps|bp|margin|%)/i.test(low) && !/(?:[$€£¥₹₩]|usd|eur|gbp|millions?|mm|mn|bn)/i.test(low) && !isCovenantOrLimit) {
    const isBpsLbl = /\bbps\b|\bbp\b/i.test(low);
    const bpsVal = isAlreadyPctPoints ? val * 100 : isPctFmt && !isBpsLbl ? val * 10_000 : !isBpsLbl && labelHasPct ? val * 100 : val;
    setIfEmpty("gainOnSaleBps", bpsVal);
    return true;
  }

  // 4. Seller / Servicer Financial Covenants
  if (/(?:(?:seller\s*\/\s*servicer\s+|adjusted\s+)?tangible\s+net\s+worth|adjusted\s+tnw|\btnw\b)/i.test(low) && !/(?:debt\s*(?:\/|to)|leverage|ratio|x\b)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("tangibleNetWorth", moneyVal);
    return true;
  }
  if (/(?:unrestricted\s+(?:cash(?:\s*(?:&|and)\s*liquidity)?|liquidity)|seller\s*\/\s*servicer\s+liquidity|cash\s*(?:&|and)\s*unrestricted\s+liquidity)/i.test(low) && !/(?:%|ratio)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("unrestrictedLiquidity", moneyVal);
    return true;
  }
  if (/(?:(?:total\s+)?debt\s*(?:\/|to)\s*(?:adjusted\s+)?tnw|seller\s*\/\s*servicer\s+leverage|tnw\s+leverage\s+ratio)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("debtToTnwRatio", val);
    return true;
  }

  return false;
}

function parseRmbsWarehouseWorkbook(wb: XlsxWorkbookModel, opts: RmbsWarehouseAuditOptions): ParsedSchedule {
  const warnings: string[] = [];
  const metrics: ParsedSchedule["metrics"] = {};
  const originators: RmbsOriginatorRow[] = [];
  const formulaErrors: RmbsWarehouseCellRef[] = [];
  const staleCells: RmbsWarehouseCellRef[] = [];

  const corpusParts: string[] = [wb.fileName];
  for (const s of wb.sheets) {
    corpusParts.push(s.name);
    for (const c of s.cells.values()) {
      const v = c.evaluatedValue ?? c.cachedValue;
      if (typeof v === "string") corpusParts.push(v);
    }
  }
  const corpus = corpusParts.join(" | ");
  const hasAnchor = hasRmbsWarehouseAnchor(corpus);
  const currency = (opts.currency && VALID_CURRENCIES.has(opts.currency.toUpperCase())
    ? opts.currency.toUpperCase()
    : detectCurrencyFromText(corpus)) ?? "USD";

  let periodLabel = "Current Reporting Date";
  const periodMatch = corpus.match(/\b((?:Q[1-4]\s*20\d{2})|(?:FY\s*20\d{2})|(?:20\d{2}[-/]\d{2}[-/]\d{2})|(?:(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s+\d{1,2},?\s+20\d{2}))\b/i);
  if (periodMatch) periodLabel = periodMatch[1]!;

  // Track formula errors & stale cache cells on all non-hidden sheets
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

  for (const sheet of wb.sheets) {
    if (sheet.hidden) continue;
    let sheetScale = 1;
    // Detect sheet banner scale from text-only banner/title rows in top 5 rows & sheet name
    const topTexts: string[] = [sheet.name];
    for (let r = 1; r <= Math.min(5, sheet.rowCount); r++) {
      const rCells: XlsxCellModel[] = [];
      for (let c = 1; c <= Math.min(8, sheet.colCount); c++) {
        const cell = sheet.cells.get(`${colNumToLetter(c)}${r}`);
        if (cell && cell.rawType !== "empty") rCells.push(cell);
      }
      if (rCells.length > 0 && rCells.every((c) => typeof (c.evaluatedValue ?? c.cachedValue) === "string")) {
        for (const c of rCells) topTexts.push(String(c.evaluatedValue ?? c.cachedValue));
      }
    }
    const detectedTopScale = detectBannerScaleFromText(topTexts.join(" "));
    if (detectedTopScale !== undefined) sheetScale = detectedTopScale;

    let currentSectionScale = sheetScale;
    let inOriginatorTable = false;
    let origCols: { name: number; upb?: number; share?: number; fico?: number; ltv?: number; dq?: number; approved?: number } | null = null;
    let origUpbScale = sheetScale;

    for (let r = 1; r <= sheet.rowCount; r++) {
      const rowCells: XlsxCellModel[] = [];
      for (let c = 1; c <= sheet.colCount; c++) {
        const cell = sheet.cells.get(`${colNumToLetter(c)}${r}`);
        if (cell && cell.rawType !== "empty") rowCells.push(cell);
      }
      if (rowCells.length === 0) {
        if (inOriginatorTable) {
          inOriginatorTable = false;
          origCols = null;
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

      // RT187-04: Allow section header scale to reset down to 1 (exact units) or change between $K/$M/$B!
      if (allTextRow) {
        const secScale = detectBannerScaleFromText(rowText);
        if (secScale !== undefined) currentSectionScale = secScale;
      }

      // RT187-05: Originator table headers MUST be multi-column text-only rows and never KV limit/covenant rows!
      const looksLikeOrigHeader =
        allTextRow &&
        rowCells.length >= 2 &&
        /(?:originator|correspondent|seller\s+name|lender\s+name)/i.test(rowText) &&
        /(?:upb|balance|share|%|fico|ltv|approved|status)/i.test(rowText) &&
        !/\b(?:limit|cap|covenant|max(?:imum)?|min(?:imum)?|count)\b/i.test(rowText);
      if (looksLikeOrigHeader) {
        const mapped: { name: number; upb?: number; share?: number; fico?: number; ltv?: number; dq?: number; approved?: number } = { name: rowCells[0]!.col };
        origUpbScale = currentSectionScale;
        for (const c of rowCells) {
          const txt = cleanLabel(String(c.evaluatedValue ?? c.cachedValue ?? "")).toLowerCase();
          if (/(?:originator|correspondent|seller|lender)/i.test(txt) && !/(?:approved|status|share|%|upb)/i.test(txt)) {
            mapped.name = c.col;
          } else if (/(?:upb|balance|principal|amount)/i.test(txt) && !/(?:share|%)/i.test(txt)) {
            // RT187-11: Check UPB before `approved` so "Approved UPB ($M)" maps to UPB!
            mapped.upb = c.col;
            const colScale = detectRowScaleHint(txt);
            if (colScale !== undefined) origUpbScale = colScale;
          } else if (/(?:approved|status|eligib)/i.test(txt)) {
            mapped.approved = c.col;
          } else if (/fico/i.test(txt)) {
            mapped.fico = c.col;
          } else if (/ltv/i.test(txt)) {
            mapped.ltv = c.col;
          } else if (/(?:dq|delinq)/i.test(txt)) {
            mapped.dq = c.col;
          } else if (/(?:share|mix|%|pct|weight|concentration)/i.test(txt) && !/(?:ltv|dti|dq|delinq|fico)/i.test(txt)) {
            mapped.share = c.col;
          }
        }
        inOriginatorTable = true;
        origCols = mapped;
        continue;
      }

      if (inOriginatorTable && origCols) {
        const nameCell = sheet.cells.get(`${colNumToLetter(origCols.name)}${r}`);
        const nameStr = cleanLabel(String(nameCell?.evaluatedValue ?? nameCell?.cachedValue ?? ""));
        // RT187-11: Terminate originator table on Total / All Originators / Aggregate / Weighted Average rows!
        if (!nameStr || /^(?:total|subtotal|sum|all\s+originators|all\s+correspondents|aggregate|weighted\s+average|pool\s+average|portfolio\s+total|pool\s+total|grand\s+total)\b/i.test(nameStr)) {
          inOriginatorTable = false;
          origCols = null;
          continue;
        }
        const refs: RmbsWarehouseCellRef[] = [];
        if (nameCell) refs.push({ sheet: sheet.name, address: nameCell.address, label: nameStr });
        let upb: number | undefined;
        let sharePct: number | undefined;
        let waFico: number | undefined;
        let waLtvPct: number | undefined;
        let dq30PlusPct: number | undefined;
        let approved = true;

        if (origCols.upb !== undefined) {
          const uc = sheet.cells.get(`${colNumToLetter(origCols.upb)}${r}`);
          if (uc) {
            const p = parseCellNumeric(uc);
            if (p) {
              upb = p.inlineSuffixScaled ? p.value : p.value * origUpbScale;
              refs.push({ sheet: sheet.name, address: uc.address, label: `${nameStr} UPB` });
            }
          }
        }
        if (origCols.share !== undefined) {
          const sc = sheet.cells.get(`${colNumToLetter(origCols.share)}${r}`);
          if (sc) {
            const p = parseCellNumeric(sc);
            if (p) {
              sharePct = normalizePct(p.value, p.isPercentFmt, p.isAlreadyPctPoints);
              refs.push({ sheet: sheet.name, address: sc.address, label: `${nameStr} Share` });
            }
          }
        }
        if (origCols.fico !== undefined) {
          const fc = sheet.cells.get(`${colNumToLetter(origCols.fico)}${r}`);
          if (fc) {
            const p = parseCellNumeric(fc);
            if (p) waFico = p.value;
          }
        }
        if (origCols.ltv !== undefined) {
          const lc = sheet.cells.get(`${colNumToLetter(origCols.ltv)}${r}`);
          if (lc) {
            const p = parseCellNumeric(lc);
            if (p) waLtvPct = normalizePct(p.value, p.isPercentFmt, p.isAlreadyPctPoints);
          }
        }
        if (origCols.dq !== undefined) {
          const dc = sheet.cells.get(`${colNumToLetter(origCols.dq)}${r}`);
          if (dc) {
            const p = parseCellNumeric(dc);
            if (p) dq30PlusPct = normalizeSmallRatePct(p.value, p.isPercentFmt, p.isAlreadyPctPoints, true);
          }
        }
        if (origCols.approved !== undefined) {
          const ac = sheet.cells.get(`${colNumToLetter(origCols.approved)}${r}`);
          const av = cleanLabel(String(ac?.evaluatedValue ?? ac?.cachedValue ?? "")).toLowerCase();
          // RT187-11: Fail closed on non-affirmative approval strings ("n", "pending", "conditional", "inactive", "expired", "not approved", etc.)!
          if (av && !/^(?:yes|y|true|approved|active|eligible|pass|ok|1)$/i.test(av)) {
            approved = false;
          }
        }
        if (upb !== undefined || sharePct !== undefined) {
          originators.push({
            originator: nameStr,
            originatorGroup: normalizeOriginatorGroup(nameStr) || nameStr.toLowerCase(),
            approved,
            upb,
            sharePct,
            waFico,
            waLtvPct,
            dq30PlusPct,
            refs,
          });
        }
        continue;
      }

      // Standard key-value metric row: label in first text cell, value in first numeric cell to its right
      const firstTextCell = rowCells.find((c) => typeof (c.evaluatedValue ?? c.cachedValue) === "string" && cleanLabel(String(c.evaluatedValue ?? c.cachedValue)).length > 0);
      if (!firstTextCell) continue;
      const label = cleanLabel(String(firstTextCell.evaluatedValue ?? firstTextCell.cachedValue));
      const numCell = rowCells.find((c) => c.col > firstTextCell.col && parseCellNumeric(c) !== undefined);
      if (!numCell) continue;
      const parsed = parseCellNumeric(numCell);
      if (!parsed) continue;
      const colHeader = sheet.headersByCol.get(numCell.col) ?? "";
      const colHeaderScale = detectRowScaleHint(colHeader);
      const effectiveScale = colHeaderScale ?? currentSectionScale;
      classifyMetricRow(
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
  }

  return {
    currency,
    periodLabel,
    hasAnchor,
    metrics,
    originators,
    formulaErrors,
    staleCells,
    warnings,
  };
}

function parseRmbsWarehousePdf(pdf: PdfExtractionResult, opts: RmbsWarehouseAuditOptions): ParsedSchedule {
  const warnings: string[] = [];
  const metrics: ParsedSchedule["metrics"] = {};
  const originators: RmbsOriginatorRow[] = [];

  const corpusParts: string[] = [pdf.fileName];
  for (const t of pdf.tables) {
    corpusParts.push(t.title, t.bannerText ?? "", ...t.headers);
    for (const r of t.rows) corpusParts.push(r.label);
  }
  for (const c of pdf.narrativeClaims) {
    corpusParts.push(c.label, c.contextSnippet);
  }
  const corpus = corpusParts.join(" | ");
  const hasAnchor = hasRmbsWarehouseAnchor(corpus);
  const currency = (opts.currency && VALID_CURRENCIES.has(opts.currency.toUpperCase())
    ? opts.currency.toUpperCase()
    : detectCurrencyFromText(corpus)) ?? "USD";

  let periodLabel = "Current Reporting Date";
  const periodMatch = corpus.match(/\b((?:Q[1-4]\s*20\d{2})|(?:FY\s*20\d{2})|(?:20\d{2}[-/]\d{2}[-/]\d{2})|(?:(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s+\d{1,2},?\s+20\d{2}))\b/i);
  if (periodMatch) periodLabel = periodMatch[1]!;

  for (const table of pdf.tables) {
    const headerStr = `${table.title} ${table.bannerText ?? ""} ${table.headers.join(" ")}`;
    // RT187-03: Respect explicit table.bannerScale (including explicit 1n) as authoritative; only fall back to regex if undefined!
    const explicitBanner =
      table.bannerScale !== undefined
        ? Number(table.bannerScale)
        : (detectBannerScaleFromText(headerStr) ?? 1);
    const isOrigTable =
      /(?:originator|correspondent)/i.test(headerStr) &&
      /(?:upb|balance|share|%|fico|ltv|approved)/i.test(headerStr);

    if (isOrigTable) {
      // RT187-02: Strip leading label column from headers so numeric column indices align with row.cells[].colIndex (0-based)!
      const headersLow = table.headers.map((h) => h.toLowerCase());
      const hasLeadingLabelCol =
        headersLow.length > 0 &&
        /(?:originator|correspondent|seller|lender|name)/i.test(headersLow[0]!) &&
        !/(?:upb|balance|share|%|fico|ltv|dq)/i.test(headersLow[0]!);
      const numHeaders = hasLeadingLabelCol ? headersLow.slice(1) : headersLow;
      const upbIdx = numHeaders.findIndex((h) => /(?:upb|balance|principal|amount)/i.test(h) && !/%|share/i.test(h));
      const shareIdx = numHeaders.findIndex((h) => /(?:share|mix|%|pct|weight|concentration)/i.test(h) && !/(?:ltv|dti|dq|delinq|fico)/i.test(h));
      const ficoIdx = numHeaders.findIndex((h) => /fico/i.test(h));
      const ltvIdx = numHeaders.findIndex((h) => /ltv/i.test(h));
      const dqIdx = numHeaders.findIndex((h) => /(?:dq|delinq)/i.test(h));
      const appIdx = numHeaders.findIndex((h) => /(?:approved|status|eligib)/i.test(h) && !/(?:upb|balance|principal|amount)/i.test(h));
      const upbColScale = upbIdx >= 0 ? (detectRowScaleHint(numHeaders[upbIdx]!) ?? explicitBanner) : explicitBanner;

      for (const row of table.rows) {
        const lbl = cleanLabel(row.label);
        if (!lbl || /^(?:total|subtotal|sum|all\s+originators|all\s+correspondents|aggregate|weighted\s+average|pool\s+total)\b/i.test(lbl)) continue;
        const findCell = (idx: number) => {
          if (idx < 0) return undefined;
          return row.cells.find((x) => x.colIndex === idx);
        };
        const getValAt = (idx: number) => {
          const c = findCell(idx);
          if (!c) return undefined;
          return {
            val: Number(c.parsed.valueMicro) / 1e6,
            isAlreadyPct: c.parsed.isPercent,
            scaled: c.parsed.scaleMultiplier > 1n || c.appliedScale > 1n,
          };
        };
        const u = getValAt(upbIdx >= 0 ? upbIdx : 0);
        const s = getValAt(shareIdx);
        const f = getValAt(ficoIdx);
        const l = getValAt(ltvIdx);
        const dq = getValAt(dqIdx);
        const appCell = findCell(appIdx);
        const upb = u ? (u.scaled ? u.val : u.val * upbColScale) : undefined;
        const sharePct = s ? normalizePct(s.val, false, s.isAlreadyPct) : undefined;
        let approved = !/\b(?:unapproved|suspended|revoked|ineligible|not\s+approved|non[\s-]+approved|disqualified)\b/i.test(lbl);
        if (appCell) {
          const av = cleanLabel(appCell.rawText).toLowerCase();
          if (av && !/^(?:yes|y|true|approved|active|eligible|pass|ok|1)$/i.test(av)) approved = false;
        }
        if (upb !== undefined || sharePct !== undefined) {
          originators.push({
            originator: lbl,
            originatorGroup: normalizeOriginatorGroup(lbl) || lbl.toLowerCase(),
            approved,
            upb,
            sharePct,
            waFico: f?.val,
            waLtvPct: l ? normalizePct(l.val, false, l.isAlreadyPct) : undefined,
            dq30PlusPct: dq ? normalizeSmallRatePct(dq.val, false, dq.isAlreadyPct, true) : undefined,
            refs: [{ sheet: `PDF p.${table.page}`, address: `R${row.rowIndex}`, label: lbl }],
          });
        }
      }
      continue;
    }

    for (const row of table.rows) {
      const lbl = cleanLabel(row.label);
      if (!lbl || row.cells.length === 0) continue;
      const cell = row.cells[0]!;
      const rawNum = Number(cell.parsed.valueMicro) / 1e6;
      if (!Number.isFinite(rawNum)) continue;
      const alreadyScaled = cell.parsed.scaleMultiplier > 1n || cell.appliedScale > 1n;
      const scale = alreadyScaled ? 1 : explicitBanner;
      // RT187-01: PDF parsed.isPercent values are ALREADY percentage points (not fractional Excel percent)!
      classifyMetricRow(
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
    classifyMetricRow(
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

  return {
    currency,
    periodLabel,
    hasAnchor,
    metrics,
    originators,
    formulaErrors: [],
    staleCells: [],
    warnings,
  };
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

export function auditRmbsWarehouse(
  source: XlsxWorkbookModel | PdfExtractionResult,
  opts: RmbsWarehouseAuditOptions = {},
): RmbsWarehouseAuditReport {
  const isPdf = "tables" in source;
  const parsed = isPdf
    ? parseRmbsWarehousePdf(source, opts)
    : parseRmbsWarehouseWorkbook(source, opts);

  const ccy = parsed.currency;
  const warnings = [...parsed.warnings];
  const checks: RmbsWarehouseCheck[] = [];

  const minWaFico = opts.minWaFico ?? 720;
  const maxWaLtvPct = opts.maxWaLtvPct ?? 75.0;
  const maxWaDtiPct = opts.maxWaDtiPct ?? 43.0;
  const minWaDscr = opts.minWaDscr ?? 1.15;
  const maxWetFundingPct = opts.maxWetFundingPct ?? 25.0;
  const maxAgedLoanPct = opts.maxAgedLoanPct ?? 10.0;
  const maxDwellDays = opts.maxDwellDays ?? 60;
  const maxDq30Pct = opts.maxDq30Pct ?? 3.0;
  const minCarrySpreadBps = opts.minCarrySpreadBps ?? 75.0;
  const isSmallUnitCcy = ccy === "JPY" || ccy === "KRW" || ccy === "INR";
  const minTnw = opts.minTnw ?? (isSmallUnitCcy ? undefined : 50_000_000);
  const minLiquidity = opts.minLiquidity ?? (isSmallUnitCcy ? undefined : 15_000_000);
  const maxDebtToTnw = opts.maxDebtToTnw ?? 10.0;
  const maxOriginatorPct = opts.maxOriginatorPct ?? 30.0;
  const materiality = opts.materiality !== undefined ? opts.materiality : 10_000;
  // RT187-07: Respect exact $0 materiality (IEEE-754 noise 1e-12 only) and user materiality without silent 1bp override!
  const addTol = (base: number) => (materiality === 0 ? Math.max(1e-6, Math.abs(base) * 1e-12) : Math.max(materiality, Math.abs(base) * 1e-6));
  const multTol = (base: number) => (materiality === 0 ? Math.max(1e-6, Math.abs(base) * 1e-12) : Math.max(materiality, Math.abs(base) * 1e-6));

  const m = parsed.metrics;
  const extractedCount = Object.values(m).filter((x) => x !== undefined).length;

  // Reject non-mortgage-warehouse workbooks cleanly as INCOMPLETE
  if (!parsed.hasAnchor || extractedCount < 3) {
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
      metrics: {
        unapprovedOriginatorCount: 0,
        rmbsScore: 0,
        rmbsGrade: "F",
      },
      originators: [],
      checks: [],
      warnings: [
        "No institutional Whole-Loan Mortgage Warehouse, Non-QM Jumbo, or RMBS-Securitization credit-facility schedule detected.",
      ],
      summary: "INCOMPLETE — Source does not contain an institutional Mortgage Warehouse / Non-QM / RMBS credit-facility schedule.",
    };
  }

  // ── RMBSW-ERR: Fail-Closed Formula Error & Stale Cache Gate ──
  if (parsed.formulaErrors.length > 0 || parsed.staleCells.length > 0) {
    const errCount = parsed.formulaErrors.length;
    const staleCount = parsed.staleCells.length;
    checks.push({
      id: "RMBSW-ERR",
      category: "Formula & Integrity Gate",
      title: "Fail-Closed Formula Error & Stale Cache Integrity Gate",
      status: errCount > 0 ? "FAIL" : "WATCH",
      expected: "0 formula errors, 0 stale cached cells",
      actual: `${errCount} formula error(s), ${staleCount} stale cell(s)`,
      detail:
        errCount > 0
          ? `Detected ${errCount} Excel formula error cell(s) (${parsed.formulaErrors.slice(0, 4).map((r) => `${r.sheet}!${r.address}`).join(", ")}) — audit fails closed.`
          : `Detected ${staleCount} stale cached formula cell(s) whose cached value diverges from AST evaluation.`,
      refs: [...parsed.formulaErrors, ...parsed.staleCells].slice(0, 6),
    });
  }

  // ── RMBSW-NEG: Physical & Financial Non-Negativity / Bounds Gate ──
  const negViolations: string[] = [];
  const negRefs: RmbsWarehouseCellRef[] = [];
  const checkNonNeg = (em: ExtractedMetric | undefined, name: string) => {
    if (em && em.value < 0) {
      negViolations.push(`${name} = ${em.value}`);
      negRefs.push(em.ref);
    }
  };
  checkNonNeg(m.totalPoolUpb, "Total Pool UPB");
  checkNonNeg(m.ineligibleUpb, "Ineligible UPB");
  checkNonNeg(m.eligibleUpb, "Eligible UPB");
  checkNonNeg(m.wetFundedUpb, "Wet-Funded UPB");
  checkNonNeg(m.agedLoansUpb, "Aged Loans UPB");
  checkNonNeg(m.marketValue, "Market Value");
  checkNonNeg(m.borrowingBase, "Borrowing Base");
  checkNonNeg(m.facilityCommitment, "Facility Commitment");
  checkNonNeg(m.drawnBalance, "Drawn Balance");
  checkNonNeg(m.marginDeficit, "Margin Deficit");
  checkNonNeg(m.avgDwellDays, "Avg Dwell Days");
  checkNonNeg(m.tangibleNetWorth, "Tangible Net Worth");
  checkNonNeg(m.unrestrictedLiquidity, "Unrestricted Liquidity");
  checkNonNeg(m.debtToTnwRatio, "Debt / TNW");
  for (const o of parsed.originators) {
    if (o.upb !== undefined && o.upb < 0) {
      negViolations.push(`Originator ${o.originator} UPB = ${o.upb}`);
      if (o.refs[0]) negRefs.push(o.refs[0]);
    }
  }
  if (m.waFico && (m.waFico.value < 300 || m.waFico.value > 850)) {
    negViolations.push(`WA FICO ${m.waFico.value} outside [300, 850]`);
    negRefs.push(m.waFico.ref);
  }
  if (m.advanceRatePct && (m.advanceRatePct.value < 0 || m.advanceRatePct.value > 100)) {
    negViolations.push(`Advance Rate ${m.advanceRatePct.value}% outside [0, 100%]`);
    negRefs.push(m.advanceRatePct.ref);
  }
  if (m.mtmHaircutPct && (m.mtmHaircutPct.value < 0 || m.mtmHaircutPct.value > 100)) {
    negViolations.push(`MTM Haircut ${m.mtmHaircutPct.value}% outside [0, 100%]`);
    negRefs.push(m.mtmHaircutPct.ref);
  }
  if (m.waLtvPct && (m.waLtvPct.value < 0 || m.waLtvPct.value > 150)) {
    negViolations.push(`WA LTV ${m.waLtvPct.value}% outside [0, 150%]`);
    negRefs.push(m.waLtvPct.ref);
  }
  if (m.waDtiPct && (m.waDtiPct.value < 0 || m.waDtiPct.value > 100)) {
    negViolations.push(`WA DTI ${m.waDtiPct.value}% outside [0, 100%]`);
    negRefs.push(m.waDtiPct.ref);
  }
  if (m.dq30PlusPct && (m.dq30PlusPct.value < 0 || m.dq30PlusPct.value > 100)) {
    negViolations.push(`30+ DQ ${m.dq30PlusPct.value}% outside [0, 100%]`);
    negRefs.push(m.dq30PlusPct.ref);
  }
  if (negViolations.length > 0) {
    checks.push({
      id: "RMBSW-NEG",
      category: "Formula & Integrity Gate",
      title: "Physical & Credit Bounds Integrity Gate",
      status: "FAIL",
      expected: "Valid non-negative balances & bounded credit metrics",
      actual: negViolations.slice(0, 3).join("; "),
      detail: `Impossible negative or out-of-range warehouse figures detected: ${negViolations.join("; ")}.`,
      refs: negRefs.slice(0, 6),
    });
  }

  // ── Category 1: Collateral Pool & Borrowing Base ──
  // RMBSW-01A: Eligible Collateral UPB Bridge
  const effectiveEligibleUpb = m.eligibleUpb?.value ?? (m.totalPoolUpb && m.ineligibleUpb ? m.totalPoolUpb.value - m.ineligibleUpb.value : m.totalPoolUpb?.value);
  if (m.totalPoolUpb && m.ineligibleUpb && m.eligibleUpb) {
    const expected = m.totalPoolUpb.value - m.ineligibleUpb.value;
    const actual = m.eligibleUpb.value;
    const delta = actual - expected;
    const ok = Math.abs(delta) <= addTol(expected);
    checks.push({
      id: "RMBSW-01A",
      category: "Collateral Pool & Borrowing Base",
      title: "Eligible Collateral UPB Bridge (Total Pool UPB − Ineligible UPB)",
      status: ok ? "PASS" : "FAIL",
      expected: fmtMoney(expected, ccy),
      actual: fmtMoney(actual, ccy),
      delta: fmtMoney(delta, ccy),
      detail: ok
        ? `Eligible Collateral UPB (${fmtMoney(actual, ccy)}) reconciles exactly to Total Pool UPB (${fmtMoney(m.totalPoolUpb.value, ccy)}) minus Ineligible UPB (${fmtMoney(m.ineligibleUpb.value, ccy)}).`
        : `Eligible Collateral UPB (${fmtMoney(actual, ccy)}) breaks against Total Pool UPB − Ineligible UPB (${fmtMoney(expected, ccy)}) by ${fmtMoney(delta, ccy)}.`,
      refs: [m.eligibleUpb.ref, m.totalPoolUpb.ref, m.ineligibleUpb.ref],
    });
  }

  // RMBSW-01B: Borrowing Base Valuation Bridge = min(Eligible UPB, Market Value) × Advance Rate
  if (effectiveEligibleUpb !== undefined && m.advanceRatePct && m.borrowingBase) {
    const collateralBase = m.marketValue !== undefined ? Math.min(effectiveEligibleUpb, m.marketValue.value) : effectiveEligibleUpb;
    const expected = collateralBase * (m.advanceRatePct.value / 100);
    const actual = m.borrowingBase.value;
    const delta = actual - expected;
    const ok = Math.abs(delta) <= multTol(expected);
    const refs = [m.borrowingBase.ref, m.advanceRatePct.ref];
    if (m.eligibleUpb) refs.push(m.eligibleUpb.ref);
    else if (m.totalPoolUpb) refs.push(m.totalPoolUpb.ref);
    if (m.marketValue) refs.push(m.marketValue.ref);
    checks.push({
      id: "RMBSW-01B",
      category: "Collateral Pool & Borrowing Base",
      title: "Borrowing Base Valuation Tie (Lesser of Eligible UPB / Market Value × Advance Rate)",
      status: ok ? "PASS" : "FAIL",
      expected: fmtMoney(expected, ccy),
      actual: fmtMoney(actual, ccy),
      delta: fmtMoney(delta, ccy),
      detail: ok
        ? `Reported Borrowing Base (${fmtMoney(actual, ccy)}) ties to Lesser-of-UPB/MV Collateral Base (${fmtMoney(collateralBase, ccy)}) × ${fmtPct(m.advanceRatePct.value)} Advance Rate.`
        : `Reported Borrowing Base (${fmtMoney(actual, ccy)}) diverges from Collateral Base (${fmtMoney(collateralBase, ccy)}) × ${fmtPct(m.advanceRatePct.value)} (${fmtMoney(expected, ccy)}) by ${fmtMoney(delta, ccy)}.`,
      refs,
    });
  }

  // RMBSW-01C: Mark-to-Market Collateral Coverage & Haircut Buffer
  if (effectiveEligibleUpb !== undefined && effectiveEligibleUpb > 0 && m.marketValue) {
    const mvPctOfPar = (m.marketValue.value / effectiveEligibleUpb) * 100;
    const haircut = m.mtmHaircutPct?.value ?? (m.advanceRatePct ? Math.max(0, 100 - m.advanceRatePct.value) : 10);
    const minCoveragePct = 100 - haircut;
    const status: RmbsWarehouseCheckStatus = mvPctOfPar < minCoveragePct - 5 ? "FAIL" : mvPctOfPar < 95 ? "WATCH" : "PASS";
    const refs = [m.marketValue.ref];
    if (m.eligibleUpb) refs.push(m.eligibleUpb.ref);
    if (m.mtmHaircutPct) refs.push(m.mtmHaircutPct.ref);
    checks.push({
      id: "RMBSW-01C",
      category: "Collateral Pool & Borrowing Base",
      title: "Mark-to-Market Collateral Valuation vs Haircut Floor",
      status,
      expected: `>= 95.00% of par (Haircut floor ${fmtPct(minCoveragePct)})`,
      actual: `${fmtPct(mvPctOfPar)} of Eligible UPB`,
      detail:
        status === "PASS"
          ? `Mark-to-Market value (${fmtMoney(m.marketValue.value, ccy)}) equals ${fmtPct(mvPctOfPar)} of Eligible UPB, well above haircut floor (${fmtPct(minCoveragePct)}).`
          : `Mark-to-Market value (${fmtPct(mvPctOfPar)} of Eligible UPB) signals valuation impairment / margin-call sensitivity against ${fmtPct(haircut)} haircut.`,
      refs,
    });
  }

  // RMBSW-01D: Undrawn Capacity Reconciliation
  if (m.borrowingBase && m.drawnBalance && m.availableCapacity) {
    const capCeiling = m.facilityCommitment ? Math.min(m.facilityCommitment.value, m.borrowingBase.value) : m.borrowingBase.value;
    const expected = Math.max(0, capCeiling - m.drawnBalance.value);
    const actual = m.availableCapacity.value;
    const delta = actual - expected;
    const ok = Math.abs(delta) <= addTol(Math.max(capCeiling, actual));
    const refs = [m.availableCapacity.ref, m.borrowingBase.ref, m.drawnBalance.ref];
    if (m.facilityCommitment) refs.push(m.facilityCommitment.ref);
    checks.push({
      id: "RMBSW-01D",
      category: "Collateral Pool & Borrowing Base",
      title: "Available Warehouse Capacity Reconciliation (min(Commitment, Borrowing Base) − Drawn)",
      status: ok ? "PASS" : "FAIL",
      expected: fmtMoney(expected, ccy),
      actual: fmtMoney(actual, ccy),
      delta: fmtMoney(delta, ccy),
      detail: ok
        ? `Available Capacity (${fmtMoney(actual, ccy)}) reconciles exactly to Effective Facility Ceiling (${fmtMoney(capCeiling, ccy)}) minus Drawn Balance (${fmtMoney(m.drawnBalance.value, ccy)}).`
        : `Available Capacity (${fmtMoney(actual, ccy)}) breaks against Effective Ceiling − Drawn (${fmtMoney(expected, ccy)}) by ${fmtMoney(delta, ccy)}.`,
      refs,
    });
  }

  // ── Category 2: Facility Capacity, Margin Call & Sublimits ──
  let computedMarginDeficit = 0;
  if (m.borrowingBase && m.drawnBalance) {
    computedMarginDeficit = Math.max(0, m.drawnBalance.value - m.borrowingBase.value);
    const headroom = m.borrowingBase.value - m.drawnBalance.value;
    const headroomPct = m.borrowingBase.value > 0 ? (headroom / m.borrowingBase.value) * 100 : 0;
    // RT187-08: Also reconcile reported marginDeficit against computedMarginDeficit when present!
    const reportedDeficitMismatch =
      m.marginDeficit !== undefined &&
      m.marginDeficit.value >= 0 &&
      Math.abs(m.marginDeficit.value - computedMarginDeficit) > addTol(Math.max(m.borrowingBase.value, m.drawnBalance.value));
    const status: RmbsWarehouseCheckStatus =
      computedMarginDeficit > addTol(m.borrowingBase.value) || reportedDeficitMismatch
        ? "FAIL"
        : headroomPct < 5
          ? "WATCH"
          : "PASS";
    const refs = [m.drawnBalance.ref, m.borrowingBase.ref];
    if (m.marginDeficit) refs.push(m.marginDeficit.ref);
    checks.push({
      id: "RMBSW-02A",
      category: "Facility Capacity, Margin Call & Sublimits",
      title: "Borrowing Base Sufficiency & Margin Call Coverage (Drawn <= Borrowing Base)",
      status,
      expected: `<= ${fmtMoney(m.borrowingBase.value, ccy)} (0 Margin Deficit)`,
      actual: `${fmtMoney(m.drawnBalance.value, ccy)} (${computedMarginDeficit > 0 ? `Deficit ${fmtMoney(computedMarginDeficit, ccy)}` : `Headroom ${fmtMoney(headroom, ccy)} / ${fmtPct(headroomPct)}`})`,
      delta: computedMarginDeficit > 0 ? fmtMoney(-computedMarginDeficit, ccy) : fmtMoney(headroom, ccy),
      detail:
        reportedDeficitMismatch
          ? `Reported Margin Deficit (${fmtMoney(m.marginDeficit!.value, ccy)}) diverges from max(0, Drawn − Borrowing Base) = ${fmtMoney(computedMarginDeficit, ccy)}.`
          : status === "FAIL"
            ? `CRITICAL MARGIN CALL: Drawn Balance (${fmtMoney(m.drawnBalance.value, ccy)}) exceeds Borrowing Base (${fmtMoney(m.borrowingBase.value, ccy)}) by ${fmtMoney(computedMarginDeficit, ccy)}.`
            : status === "WATCH"
              ? `Thin Borrowing Base headroom (${fmtPct(headroomPct)} / ${fmtMoney(headroom, ccy)}) — vulnerable to 1-day rate/MTM margin call.`
              : `Drawn Balance (${fmtMoney(m.drawnBalance.value, ccy)}) is comfortably inside Borrowing Base (${fmtMoney(m.borrowingBase.value, ccy)}) with ${fmtMoney(headroom, ccy)} (${fmtPct(headroomPct)}) headroom.`,
      refs,
    });
  }

  // RMBSW-02B: Facility Commitment Ceiling
  if (m.facilityCommitment && m.drawnBalance) {
    const utilPct = m.facilityCommitment.value > 0 ? (m.drawnBalance.value / m.facilityCommitment.value) * 100 : 0;
    const overLine = m.drawnBalance.value - m.facilityCommitment.value;
    const status: RmbsWarehouseCheckStatus =
      overLine > addTol(m.facilityCommitment.value) ? "FAIL" : utilPct > 92 ? "WATCH" : "PASS";
    checks.push({
      id: "RMBSW-02B",
      category: "Facility Capacity, Margin Call & Sublimits",
      title: "Warehouse Facility Commitment Ceiling (Drawn <= Facility Commitment)",
      status,
      expected: `<= ${fmtMoney(m.facilityCommitment.value, ccy)} (<= 92% util)`,
      actual: `${fmtMoney(m.drawnBalance.value, ccy)} (${fmtPct(utilPct)} utilized)`,
      detail:
        status === "FAIL"
          ? `Drawn Balance (${fmtMoney(m.drawnBalance.value, ccy)}) exceeds Contractual Facility Commitment (${fmtMoney(m.facilityCommitment.value, ccy)}) by ${fmtMoney(overLine, ccy)}.`
          : `Facility utilization is ${fmtPct(utilPct)} (${fmtMoney(m.drawnBalance.value, ccy)} / ${fmtMoney(m.facilityCommitment.value, ccy)}).`,
      refs: [m.drawnBalance.ref, m.facilityCommitment.ref],
    });
  }

  // RMBSW-02C: Wet-Funding Sublimit (<= 25% of Eligible UPB)
  const effectiveWetPct =
    m.wetFundedUpb && effectiveEligibleUpb && effectiveEligibleUpb > 0
      ? (m.wetFundedUpb.value / effectiveEligibleUpb) * 100
      : m.wetFundingPct?.value;
  if (effectiveWetPct !== undefined) {
    const tieBroken =
      m.wetFundedUpb && m.wetFundingPct && effectiveEligibleUpb && effectiveEligibleUpb > 0
        ? Math.abs((m.wetFundedUpb.value / effectiveEligibleUpb) * 100 - m.wetFundingPct.value) > 0.25
        : false;
    const status: RmbsWarehouseCheckStatus =
      tieBroken || effectiveWetPct > maxWetFundingPct + 10
        ? "FAIL"
        : effectiveWetPct > maxWetFundingPct
          ? "WATCH"
          : "PASS";
    const refs: RmbsWarehouseCellRef[] = [];
    if (m.wetFundedUpb) refs.push(m.wetFundedUpb.ref);
    if (m.wetFundingPct) refs.push(m.wetFundingPct.ref);
    if (m.eligibleUpb) refs.push(m.eligibleUpb.ref);
    checks.push({
      id: "RMBSW-02C",
      category: "Facility Capacity, Margin Call & Sublimits",
      title: `Wet-Funding Sublimit Compliance (<= ${fmtPct(maxWetFundingPct, 1)} of Eligible UPB)`,
      status,
      expected: `<= ${fmtPct(maxWetFundingPct, 1)}`,
      actual: fmtPct(effectiveWetPct),
      detail: tieBroken
        ? `Reported Wet-Funding % (${fmtPct(m.wetFundingPct!.value)}) diverges from Wet-Funded UPB / Eligible UPB (${fmtPct(effectiveWetPct)}).`
        : status === "PASS"
          ? `Wet-Funded share (${fmtPct(effectiveWetPct)}) is within contractual warehouse sublimit (<= ${fmtPct(maxWetFundingPct, 1)}).`
          : `Wet-Funded share (${fmtPct(effectiveWetPct)}) exceeds warehouse sublimit (${fmtPct(maxWetFundingPct, 1)}), elevating collateral perfection / bailee risk.`,
      refs,
    });
  }

  // RMBSW-02D: Aged-Loan (>60d) Dwell Sublimit & Average Dwell Days
  const effectiveAgedPct =
    m.agedLoansUpb && effectiveEligibleUpb && effectiveEligibleUpb > 0
      ? (m.agedLoansUpb.value / effectiveEligibleUpb) * 100
      : m.agedLoanPct?.value;
  if (effectiveAgedPct !== undefined || m.avgDwellDays !== undefined) {
    const agedFail = effectiveAgedPct !== undefined && effectiveAgedPct > maxAgedLoanPct * 2;
    const agedWatch = effectiveAgedPct !== undefined && effectiveAgedPct > maxAgedLoanPct;
    const dwellFail = m.avgDwellDays !== undefined && m.avgDwellDays.value > maxDwellDays * 1.5;
    const dwellWatch = m.avgDwellDays !== undefined && m.avgDwellDays.value > maxDwellDays;
    const status: RmbsWarehouseCheckStatus = agedFail || dwellFail ? "FAIL" : agedWatch || dwellWatch ? "WATCH" : "PASS";
    const refs: RmbsWarehouseCellRef[] = [];
    if (m.agedLoansUpb) refs.push(m.agedLoansUpb.ref);
    if (m.agedLoanPct) refs.push(m.agedLoanPct.ref);
    if (m.avgDwellDays) refs.push(m.avgDwellDays.ref);
    const actualParts: string[] = [];
    if (effectiveAgedPct !== undefined) actualParts.push(`Aged ${fmtPct(effectiveAgedPct)}`);
    if (m.avgDwellDays !== undefined) actualParts.push(`Avg Dwell ${m.avgDwellDays.value.toFixed(1)}d`);
    checks.push({
      id: "RMBSW-02D",
      category: "Facility Capacity, Margin Call & Sublimits",
      title: `Aged-Loan (>60d) Sublimit (<= ${fmtPct(maxAgedLoanPct, 1)}) & Avg Dwell (<= ${maxDwellDays}d)`,
      status,
      expected: `Aged <= ${fmtPct(maxAgedLoanPct, 1)} / Dwell <= ${maxDwellDays}d`,
      actual: actualParts.join(" · "),
      detail:
        status === "PASS"
          ? `Warehouse collateral velocity is healthy (${actualParts.join(", ")}), avoiding aged-loan step-down haircuts.`
          : `Collateral aging breach (${actualParts.join(", ")}) triggers mandatory aged-loan advance-rate step-downs or buyout covenants.`,
      refs,
    });
  }

  // ── Category 3: Whole-Loan Credit Quality & Delinquency ──
  if (m.waFico) {
    const fico = m.waFico.value;
    const status: RmbsWarehouseCheckStatus = fico < minWaFico - 60 ? "FAIL" : fico < minWaFico ? "WATCH" : "PASS";
    checks.push({
      id: "RMBSW-03A",
      category: "Whole-Loan Credit Quality & Delinquency",
      title: `Weighted-Average FICO Credit Floor (>= ${minWaFico})`,
      status,
      expected: `>= ${minWaFico}`,
      actual: fico.toFixed(0),
      detail:
        status === "PASS"
          ? `Pool WA FICO (${fico.toFixed(0)}) meets institutional prime/Non-QM credit floor (>= ${minWaFico}).`
          : `Pool WA FICO (${fico.toFixed(0)}) falls below warehouse covenant floor (${minWaFico}), increasing RMBS credit enhancement requirements.`,
      refs: [m.waFico.ref],
    });
  }

  if (m.waLtvPct) {
    const ltv = m.waLtvPct.value;
    const status: RmbsWarehouseCheckStatus = ltv > maxWaLtvPct + 10 ? "FAIL" : ltv > maxWaLtvPct ? "WATCH" : "PASS";
    checks.push({
      id: "RMBSW-03B",
      category: "Whole-Loan Credit Quality & Delinquency",
      title: `Weighted-Average LTV Ceiling (<= ${fmtPct(maxWaLtvPct, 1)})`,
      status,
      expected: `<= ${fmtPct(maxWaLtvPct, 1)}`,
      actual: fmtPct(ltv),
      detail:
        status === "PASS"
          ? `Pool WA LTV (${fmtPct(ltv)}) stays within institutional collateral ceiling (<= ${fmtPct(maxWaLtvPct, 1)}).`
          : `Pool WA LTV (${fmtPct(ltv)}) breaches ceiling (${fmtPct(maxWaLtvPct, 1)}), elevating loss severity on home-price stress.`,
      refs: [m.waLtvPct.ref],
    });
  }

  if (m.waDtiPct || m.waDscr) {
    const dtiFail = m.waDtiPct !== undefined && m.waDtiPct.value > maxWaDtiPct + 7;
    const dtiWatch = m.waDtiPct !== undefined && m.waDtiPct.value > maxWaDtiPct;
    // RT187-13: Respect user `--min-wa-dscr` when < 1.0 so FAIL never contradicts threshold!
    const dscrHardFloor = Math.min(1.0, minWaDscr);
    const dscrFail = m.waDscr !== undefined && m.waDscr.value < dscrHardFloor;
    const dscrWatch = m.waDscr !== undefined && m.waDscr.value < minWaDscr;
    const status: RmbsWarehouseCheckStatus = dtiFail || dscrFail ? "FAIL" : dtiWatch || dscrWatch ? "WATCH" : "PASS";
    const refs: RmbsWarehouseCellRef[] = [];
    const actualParts: string[] = [];
    if (m.waDtiPct) {
      refs.push(m.waDtiPct.ref);
      actualParts.push(`DTI ${fmtPct(m.waDtiPct.value)}`);
    }
    if (m.waDscr) {
      refs.push(m.waDscr.ref);
      actualParts.push(`DSCR ${fmtMult(m.waDscr.value)}`);
    }
    checks.push({
      id: "RMBSW-03C",
      category: "Whole-Loan Credit Quality & Delinquency",
      title: `Borrower Underwriting — WA DTI (<= ${fmtPct(maxWaDtiPct, 1)}) & Investor WA DSCR (>= ${fmtMult(minWaDscr)})`,
      status,
      expected: `DTI <= ${fmtPct(maxWaDtiPct, 1)} / DSCR >= ${fmtMult(minWaDscr)}`,
      actual: actualParts.join(" · "),
      detail:
        status === "PASS"
          ? `Borrower underwriting metrics (${actualParts.join(", ")}) satisfy institutional QM / Non-QM DSCR guidelines.`
          : `Underwriting deterioration detected (${actualParts.join(", ")}) against thresholds (DTI <= ${fmtPct(maxWaDtiPct, 1)}, DSCR >= ${fmtMult(minWaDscr)}).`,
      refs,
    });
  }

  if (m.dq30PlusPct) {
    const dq = m.dq30PlusPct.value;
    const status: RmbsWarehouseCheckStatus = dq > Math.max(5.0, maxDq30Pct + 2.0) ? "FAIL" : dq > maxDq30Pct ? "WATCH" : "PASS";
    checks.push({
      id: "RMBSW-03D",
      category: "Whole-Loan Credit Quality & Delinquency",
      title: `30+ Day Delinquency Trigger (<= ${fmtPct(maxDq30Pct, 1)})`,
      status,
      expected: `<= ${fmtPct(maxDq30Pct, 1)}`,
      actual: fmtPct(dq),
      detail:
        status === "PASS"
          ? `Pool 30+ day delinquency (${fmtPct(dq)}) is well below warehouse early-amortization / ineligible trigger (${fmtPct(maxDq30Pct, 1)}).`
          : `Elevated 30+ day delinquency (${fmtPct(dq)}) exceeds trigger (${fmtPct(maxDq30Pct, 1)}), risking loan ineligibility and forced repurchase.`,
      refs: [m.dq30PlusPct.ref],
    });
  }

  // ── Category 4: Carry Spread, NII & RMBS Execution ──
  const computedCarryBps =
    m.waCouponPct && m.warehouseRatePct ? (m.waCouponPct.value - m.warehouseRatePct.value) * 100 : m.netCarrySpreadBps?.value;
  if (computedCarryBps !== undefined) {
    const tieBroken =
      m.waCouponPct && m.warehouseRatePct && m.netCarrySpreadBps
        ? Math.abs((m.waCouponPct.value - m.warehouseRatePct.value) * 100 - m.netCarrySpreadBps.value) > 2.0
        : false;
    // RT187-13: Respect user `--min-carry-bps < 0` override instead of contradicting `expected`!
    const carryHardFloor = Math.min(0, minCarrySpreadBps);
    const status: RmbsWarehouseCheckStatus =
      tieBroken || computedCarryBps < carryHardFloor
        ? "FAIL"
        : computedCarryBps < minCarrySpreadBps
          ? "WATCH"
          : "PASS";
    const refs: RmbsWarehouseCellRef[] = [];
    if (m.netCarrySpreadBps) refs.push(m.netCarrySpreadBps.ref);
    if (m.waCouponPct) refs.push(m.waCouponPct.ref);
    if (m.warehouseRatePct) refs.push(m.warehouseRatePct.ref);
    checks.push({
      id: "RMBSW-04A",
      category: "Carry Spread, NII & RMBS Execution",
      title: `Net Interest Carry Spread Tie ((WAC − Repo Rate) >= ${minCarrySpreadBps.toFixed(0)} bps)`,
      status,
      expected: m.waCouponPct && m.warehouseRatePct ? `${fmtBps((m.waCouponPct.value - m.warehouseRatePct.value) * 100)} (>= ${minCarrySpreadBps.toFixed(0)} bps)` : `>= ${minCarrySpreadBps.toFixed(0)} bps`,
      actual: fmtBps(m.netCarrySpreadBps?.value ?? computedCarryBps),
      detail: tieBroken
        ? `Reported Net Carry Spread (${fmtBps(m.netCarrySpreadBps!.value)}) breaks against (WAC ${fmtPct(m.waCouponPct!.value)} − Repo ${fmtPct(m.warehouseRatePct!.value)}) = ${fmtBps(computedCarryBps)}.`
        : computedCarryBps < carryHardFloor
          ? `NEGATIVE CARRY: Warehouse repo rate (${fmtPct(m.warehouseRatePct?.value)}) exceeds mortgage WAC (${fmtPct(m.waCouponPct?.value)}), creating ${fmtBps(computedCarryBps)} negative carry bleed.`
          : status === "WATCH"
            ? `Thin warehouse carry spread (${fmtBps(computedCarryBps)}) below target floor (${minCarrySpreadBps.toFixed(0)} bps).`
            : `Warehouse carry spread of ${fmtBps(computedCarryBps)} satisfies facility floor (>= ${minCarrySpreadBps.toFixed(0)} bps).`,
      refs,
    });
  }

  if (m.annualInterestIncome && m.annualFundingCost && m.netInterestIncome) {
    // RT187-08: Support negative expense-sign convention (Funding Cost = -$22.14M -> NII = Interest Income - |Funding Cost|)
    const fundingMag = Math.abs(m.annualFundingCost.value);
    if (m.annualFundingCost.value < 0) {
      warnings.push(
        `Annualized Warehouse Funding Cost (${fmtMoney(m.annualFundingCost.value, ccy)}) was reported as negative outflow; normalized to absolute cost magnitude for NII reconciliation.`,
      );
    }
    const expected = m.annualInterestIncome.value - fundingMag;
    const actual = m.netInterestIncome.value;
    const delta = actual - expected;
    const ok = Math.abs(delta) <= addTol(Math.max(Math.abs(expected), m.annualInterestIncome.value));
    checks.push({
      id: "RMBSW-04B",
      category: "Carry Spread, NII & RMBS Execution",
      title: "Annualized Net Interest Income Bridge (Interest Income − Warehouse Funding Cost)",
      status: ok ? "PASS" : "FAIL",
      expected: fmtMoney(expected, ccy),
      actual: fmtMoney(actual, ccy),
      delta: fmtMoney(delta, ccy),
      detail: ok
        ? `Net Interest Income (${fmtMoney(actual, ccy)}) ties exactly to Gross Mortgage Interest (${fmtMoney(m.annualInterestIncome.value, ccy)}) minus Funding Cost (${fmtMoney(fundingMag, ccy)}).`
        : `Net Interest Income (${fmtMoney(actual, ccy)}) diverges from Interest Income − Funding Cost (${fmtMoney(expected, ccy)}) by ${fmtMoney(delta, ccy)}.`,
      refs: [m.netInterestIncome.ref, m.annualInterestIncome.ref, m.annualFundingCost.ref],
    });
  }

  if (m.secExecutionPrice) {
    const px = m.secExecutionPrice.value;
    const advFloor = m.advanceRatePct?.value ?? 90;
    const status: RmbsWarehouseCheckStatus = px < advFloor ? "FAIL" : px < 100.0 ? "WATCH" : "PASS";
    const refs = [m.secExecutionPrice.ref];
    if (m.advanceRatePct) refs.push(m.advanceRatePct.ref);
    checks.push({
      id: "RMBSW-04C",
      category: "Carry Spread, NII & RMBS Execution",
      title: "Target RMBS Securitization Takeout Price vs Warehouse Advance Rate",
      status,
      expected: `>= 100.00 pts (Hard takeout floor >= ${advFloor.toFixed(2)} pts)`,
      actual: `${px.toFixed(2)} pts`,
      detail:
        status === "FAIL"
          ? `Underwater RMBS Takeout: Target execution price (${px.toFixed(2)}) is below warehouse advance rate (${advFloor.toFixed(2)}%), causing cash shortfall at securitization closing.`
          : status === "WATCH"
            ? `Sub-par RMBS execution price (${px.toFixed(2)}) erodes gain-on-sale margin though still above ${advFloor.toFixed(2)}% advance rate.`
            : `Target RMBS takeout price (${px.toFixed(2)} pts) provides ${(px - advFloor).toFixed(2)} pts of equity cushion above warehouse payoff.`,
      refs,
    });
  }

  // ── Category 5: Seller / Servicer Financial Covenants ──
  if (m.tangibleNetWorth && minTnw !== undefined) {
    const tnw = m.tangibleNetWorth.value;
    const status: RmbsWarehouseCheckStatus = tnw < minTnw ? "FAIL" : tnw < minTnw * 1.15 ? "WATCH" : "PASS";
    checks.push({
      id: "RMBSW-05A",
      category: "Seller/Servicer Financial Covenants",
      title: `Seller/Servicer Adjusted Tangible Net Worth Covenant (>= ${fmtMoney(minTnw, ccy)})`,
      status,
      expected: `>= ${fmtMoney(minTnw, ccy)}`,
      actual: fmtMoney(tnw, ccy),
      delta: fmtMoney(tnw - minTnw, ccy),
      detail:
        status === "FAIL"
          ? `COVENANT BREACH: Adjusted TNW (${fmtMoney(tnw, ccy)}) is below minimum MRA covenant (${fmtMoney(minTnw, ccy)}).`
          : `Adjusted TNW (${fmtMoney(tnw, ccy)}) satisfies seller/servicer net-worth covenant (>= ${fmtMoney(minTnw, ccy)}).`,
      refs: [m.tangibleNetWorth.ref],
    });
  }

  if (m.unrestrictedLiquidity) {
    const liq = m.unrestrictedLiquidity.value;
    const drawnLiqFloor = m.drawnBalance ? m.drawnBalance.value * 0.05 : 0;
    const reqLiq = Math.max(minLiquidity ?? 0, drawnLiqFloor);
    if (reqLiq > 0) {
      const status: RmbsWarehouseCheckStatus = liq < reqLiq ? "FAIL" : liq < reqLiq * 1.15 ? "WATCH" : "PASS";
      const refs = [m.unrestrictedLiquidity.ref];
      if (m.drawnBalance) refs.push(m.drawnBalance.ref);
      checks.push({
        id: "RMBSW-05B",
        category: "Seller/Servicer Financial Covenants",
        title: "Seller/Servicer Unrestricted Liquidity Covenant (>= max(Floor, 5% of Drawn))",
        status,
        expected: `>= ${fmtMoney(reqLiq, ccy)}`,
        actual: fmtMoney(liq, ccy),
        delta: fmtMoney(liq - reqLiq, ccy),
        detail:
          status === "FAIL"
            ? `LIQUIDITY COVENANT BREACH: Unrestricted liquidity (${fmtMoney(liq, ccy)}) is below required minimum (${fmtMoney(reqLiq, ccy)}).`
            : `Unrestricted liquidity (${fmtMoney(liq, ccy)}) covers ${m.drawnBalance && m.drawnBalance.value > 0 ? fmtPct((liq / m.drawnBalance.value) * 100) : "—"} of drawn advances (floor ${fmtMoney(reqLiq, ccy)}).`,
        refs,
      });
    }
  }

  if (m.debtToTnwRatio) {
    const lev = m.debtToTnwRatio.value;
    const status: RmbsWarehouseCheckStatus = lev > maxDebtToTnw * 1.5 ? "FAIL" : lev > maxDebtToTnw ? "WATCH" : "PASS";
    checks.push({
      id: "RMBSW-05C",
      category: "Seller/Servicer Financial Covenants",
      title: `Seller/Servicer Leverage Ratio Covenant (Total Debt / TNW <= ${fmtMult(maxDebtToTnw, 1)})`,
      status,
      expected: `<= ${fmtMult(maxDebtToTnw, 1)}`,
      actual: fmtMult(lev),
      detail:
        status === "PASS"
          ? `Seller/servicer leverage (${fmtMult(lev)}) is well within MRA maximum (${fmtMult(maxDebtToTnw, 1)}).`
          : `Seller/servicer leverage (${fmtMult(lev)}) breaches MRA threshold (${fmtMult(maxDebtToTnw, 1)}).`,
      refs: [m.debtToTnwRatio.ref],
    });
  }

  // ── Category 6: Originator / Correspondent Concentration & Approval ──
  let maxOrigShare: number | undefined;
  let maxOrigName: string | undefined;
  let unapprovedCount = 0;

  if (parsed.originators.length > 0) {
    const sumUpb = parsed.originators.reduce((acc, o) => acc + (o.upb ?? 0), 0);
    const hasUpb = parsed.originators.some((o) => o.upb !== undefined);
    const sumShare = parsed.originators.reduce((acc, o) => acc + (o.sharePct ?? 0), 0);
    const hasShare = parsed.originators.some((o) => o.sharePct !== undefined);

    // Compute shares from UPB if missing & identify active unapproved originators (RT187-11)
    const activeUnapprovedOrigs: RmbsOriginatorRow[] = [];
    for (const o of parsed.originators) {
      if (o.sharePct === undefined && o.upb !== undefined && sumUpb > 0) {
        o.sharePct = (o.upb / sumUpb) * 100;
      }
      const hasPositiveExposure =
        o.upb !== undefined ? o.upb > 0 || (o.sharePct !== undefined && o.sharePct > 0) : (o.sharePct === undefined || o.sharePct > 0);
      if (!o.approved && hasPositiveExposure) {
        unapprovedCount++;
        activeUnapprovedOrigs.push(o);
      }
    }

    // Recompute sumShare AFTER filling missing shares (RT187-14)
    const finalSumShare = parsed.originators.reduce((acc, o) => acc + (o.sharePct ?? 0), 0);

    // RMBSW-06A: Originator Schedule Sum Tie
    const targetUpb = m.eligibleUpb?.value ?? m.totalPoolUpb?.value;
    if (hasUpb && targetUpb !== undefined) {
      const tieElig = m.eligibleUpb ? Math.abs(sumUpb - m.eligibleUpb.value) <= addTol(m.eligibleUpb.value) : false;
      const tieTotal = m.totalPoolUpb ? Math.abs(sumUpb - m.totalPoolUpb.value) <= addTol(m.totalPoolUpb.value) : false;
      const upbOk = tieElig || tieTotal;
      const shareOk = !hasShare || Math.abs(finalSumShare - 100) <= 0.5;
      const expectedTarget = tieTotal && m.totalPoolUpb ? m.totalPoolUpb.value : targetUpb;
      const delta = sumUpb - expectedTarget;
      checks.push({
        id: "RMBSW-06A",
        category: "Originator Concentration & Approval",
        title: "Originator Schedule UPB & Allocation Share Sum Reconciliation",
        status: upbOk && shareOk ? "PASS" : "FAIL",
        expected: `${fmtMoney(expectedTarget, ccy)}${hasShare ? " (100.0%)" : ""}`,
        actual: `${fmtMoney(sumUpb, ccy)}${hasShare ? ` (${fmtPct(finalSumShare, 1)})` : ""}`,
        delta: fmtMoney(delta, ccy),
        detail:
          upbOk && shareOk
            ? `Sum of ${parsed.originators.length} originator balances (${fmtMoney(sumUpb, ccy)}) and shares (${hasShare ? fmtPct(finalSumShare, 1) : "100.0%"}) reconcile cleanly to pool UPB.`
            : !upbOk && !shareOk
              ? `Originator UPB sum (${fmtMoney(sumUpb, ccy)}) diverges from pool UPB (${fmtMoney(expectedTarget, ccy)}) by ${fmtMoney(delta, ccy)}, and shares sum to ${fmtPct(finalSumShare, 1)} (expected 100.0%).`
              : !shareOk
                ? `Originator UPB reconciles (${fmtMoney(sumUpb, ccy)}), but reported allocation shares sum to ${fmtPct(finalSumShare, 1)} instead of 100.0%.`
                : `Sum of originator balances (${fmtMoney(sumUpb, ccy)}) diverges from pool UPB (${fmtMoney(expectedTarget, ccy)}) by ${fmtMoney(delta, ccy)}.`,
        refs: parsed.originators.flatMap((o) => o.refs).slice(0, 6),
      });
    } else if (hasShare) {
      const ok = Math.abs(finalSumShare - 100) <= 0.5;
      checks.push({
        id: "RMBSW-06A",
        category: "Originator Concentration & Approval",
        title: "Originator Schedule Allocation Share Sum (= 100%)",
        status: ok ? "PASS" : "FAIL",
        expected: "100.0%",
        actual: fmtPct(finalSumShare, 1),
        detail: ok
          ? `Originator shares sum cleanly to ${fmtPct(finalSumShare, 1)}.`
          : `Originator shares sum to ${fmtPct(finalSumShare, 1)}, breaking 100% allocation tie.`,
        refs: parsed.originators.flatMap((o) => o.refs).slice(0, 6),
      });
    }

    // RMBSW-06B: Single-Originator Group Concentration Cap
    const byGroup = new Map<string, { label: string; share: number; refs: RmbsWarehouseCellRef[] }>();
    for (const o of parsed.originators) {
      const prev = byGroup.get(o.originatorGroup);
      const s = o.sharePct ?? 0;
      if (prev) {
        prev.share += s;
        prev.refs.push(...o.refs);
      } else {
        byGroup.set(o.originatorGroup, { label: o.originator, share: s, refs: [...o.refs] });
      }
    }
    let topGroup: { label: string; share: number; refs: RmbsWarehouseCellRef[] } | undefined;
    for (const g of byGroup.values()) {
      if (!topGroup || g.share > topGroup.share) topGroup = g;
    }
    if (topGroup && topGroup.share > 0) {
      maxOrigShare = topGroup.share;
      maxOrigName = topGroup.label;
      const status: RmbsWarehouseCheckStatus =
        topGroup.share > maxOriginatorPct + 15 ? "FAIL" : topGroup.share > maxOriginatorPct ? "WATCH" : "PASS";
      checks.push({
        id: "RMBSW-06B",
        category: "Originator Concentration & Approval",
        title: `Single-Originator Concentration Cap (<= ${fmtPct(maxOriginatorPct, 1)})`,
        status,
        expected: `<= ${fmtPct(maxOriginatorPct, 1)}`,
        actual: `${topGroup.label}: ${fmtPct(topGroup.share, 1)}`,
        detail:
          status === "PASS"
            ? `Largest originator (${topGroup.label} at ${fmtPct(topGroup.share, 1)}) is within single-counterparty concentration limit (<= ${fmtPct(maxOriginatorPct, 1)}).`
            : `Single-originator concentration (${topGroup.label} at ${fmtPct(topGroup.share, 1)}) exceeds limit (${fmtPct(maxOriginatorPct, 1)}), increasing rep-and-warranty put-back risk.`,
        refs: topGroup.refs.slice(0, 4),
      });
    }

    // RMBSW-06C: Approved Originator Counterparty Gate (RT187-11: only attach refs for active unapproved originators!)
    checks.push({
      id: "RMBSW-06C",
      category: "Originator Concentration & Approval",
      title: "Approved Correspondent / Originator Counterparty Gate",
      status: unapprovedCount > 0 ? "FAIL" : "PASS",
      expected: "0 unapproved originators",
      actual: `${unapprovedCount} unapproved originator(s)`,
      detail:
        unapprovedCount > 0
          ? `CRITICAL: ${unapprovedCount} unapproved/suspended originator(s) have funded balances in the warehouse pool — immediate loan ineligibility.`
          : `All ${parsed.originators.length} active originators in the collateral tape are on the warehouse lender's approved correspondent list.`,
      refs: activeUnapprovedOrigs.flatMap((o) => o.refs).slice(0, 6),
    });
  }

  // Score & Grade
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
    (c) => c.status === "FAIL" && (c.id === "RMBSW-02A" || c.id === "RMBSW-ERR" || c.id === "RMBSW-NEG" || c.id === "RMBSW-05A" || c.id === "RMBSW-05B" || c.id === "RMBSW-06C"),
  );
  if (hasCriticalFail) score = Math.min(score, 40);
  score = Math.max(0, Math.min(100, Math.round(score)));

  const grade: RmbsWarehouseMetrics["rmbsGrade"] =
    score >= 95 ? "A+" : score >= 85 ? "A" : score >= 75 ? "B" : score >= 65 ? "C" : score >= 50 ? "D" : "F";
  const overallStatus: RmbsWarehouseOverallStatus =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : watchCount > 0 ? "WATCH" : "PASS";

  const metricsOut: RmbsWarehouseMetrics = {
    totalPoolUpb: m.totalPoolUpb?.value,
    ineligibleUpb: m.ineligibleUpb?.value,
    eligibleUpb: effectiveEligibleUpb,
    wetFundedUpb: m.wetFundedUpb?.value,
    agedLoansUpb: m.agedLoansUpb?.value,
    marketValue: m.marketValue?.value,
    advanceRatePct: m.advanceRatePct?.value,
    mtmHaircutPct: m.mtmHaircutPct?.value,
    borrowingBase: m.borrowingBase?.value,
    facilityCommitment: m.facilityCommitment?.value,
    drawnBalance: m.drawnBalance?.value,
    availableCapacity: m.availableCapacity?.value,
    marginDeficit: m.marginDeficit?.value ?? computedMarginDeficit,
    waFico: m.waFico?.value,
    waLtvPct: m.waLtvPct?.value,
    waDtiPct: m.waDtiPct?.value,
    waDscr: m.waDscr?.value,
    nonQmMixPct: m.nonQmMixPct?.value,
    wetFundingPct: effectiveWetPct,
    agedLoanPct: effectiveAgedPct,
    avgDwellDays: m.avgDwellDays?.value,
    dq30PlusPct: m.dq30PlusPct?.value,
    waCouponPct: m.waCouponPct?.value,
    warehouseRatePct: m.warehouseRatePct?.value,
    netCarrySpreadBps: m.netCarrySpreadBps?.value ?? computedCarryBps,
    annualInterestIncome: m.annualInterestIncome?.value,
    annualFundingCost: m.annualFundingCost?.value,
    netInterestIncome: m.netInterestIncome?.value,
    secExecutionPrice: m.secExecutionPrice?.value,
    gainOnSaleBps: m.gainOnSaleBps?.value,
    tangibleNetWorth: m.tangibleNetWorth?.value,
    unrestrictedLiquidity: m.unrestrictedLiquidity?.value,
    debtToTnwRatio: m.debtToTnwRatio?.value,
    maxOriginatorSharePct: maxOrigShare,
    maxOriginatorName: maxOrigName,
    unapprovedOriginatorCount: unapprovedCount,
    rmbsScore: score,
    rmbsGrade: grade,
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
    originators: parsed.originators,
    checks,
    warnings,
    summary: `${overallStatus} — RMBS Warehouse Score ${score}/100 (${grade}) · ${passCount} Pass / ${watchCount} Watch / ${failCount} Fail · Borrowing Base ${fmtMoney(metricsOut.borrowingBase, ccy)} vs Drawn ${fmtMoney(metricsOut.drawnBalance, ccy)}`,
  };
}

export function formatRmbsWarehouseAuditMarkdown(report: RmbsWarehouseAuditReport): string {
  const m = report.metrics;
  const ccy = report.currency;
  const lines: string[] = [
    "# Crossfoot Institutional Mortgage Warehouse, Non-QM & RMBS Facility Audit Memo",
    "",
    `- **Engine Version:** v${mdCell(report.engineVersion)}`,
    `- **Source:** ${mdCell(report.sourceName)} (${report.sourceKind})`,
    `- **Period / Tape Date:** ${mdCell(report.periodLabel)}`,
    `- **Overall Verdict:** **${report.overallStatus}** — RMBS Warehouse Score **${m.rmbsScore}/100 (${m.rmbsGrade})** (${report.passCount} Pass / ${report.watchCount} Watch / ${report.failCount} Fail)`,
    "",
    `## Key Collateral, Borrowing Base & Credit Metrics (${mdCell(ccy)})`,
    "",
    "| Metric | Value |",
    "| --- | --- |",
    `| Total Pool UPB / Eligible Collateral UPB | ${fmtMoney(m.totalPoolUpb, ccy)} / ${fmtMoney(m.eligibleUpb, ccy)} |`,
    `| Mark-to-Market Value / Advance Rate | ${fmtMoney(m.marketValue, ccy)} / ${fmtPct(m.advanceRatePct)} |`,
    `| Borrowing Base / Facility Commitment | ${fmtMoney(m.borrowingBase, ccy)} / ${fmtMoney(m.facilityCommitment, ccy)} |`,
    `| Drawn Balance / Available Capacity | ${fmtMoney(m.drawnBalance, ccy)} / ${fmtMoney(m.availableCapacity, ccy)} |`,
    `| Margin Call Deficit | ${fmtMoney(m.marginDeficit, ccy)} |`,
    `| WA FICO / WA LTV / WA DTI / WA DSCR | ${m.waFico !== undefined ? m.waFico.toFixed(0) : "—"} / ${fmtPct(m.waLtvPct)} / ${fmtPct(m.waDtiPct)} / ${fmtMult(m.waDscr)} |`,
    `| Wet-Funded % / Aged (>60d) % / Avg Dwell | ${fmtPct(m.wetFundingPct)} / ${fmtPct(m.agedLoanPct)} / ${m.avgDwellDays !== undefined ? `${m.avgDwellDays.toFixed(1)}d` : "—"} |`,
    `| 30+ Day Delinquency / Non-QM Mix | ${fmtPct(m.dq30PlusPct)} / ${fmtPct(m.nonQmMixPct)} |`,
    `| WAC / Warehouse Repo Rate / Net Carry Spread | ${fmtPct(m.waCouponPct)} / ${fmtPct(m.warehouseRatePct)} / ${fmtBps(m.netCarrySpreadBps)} |`,
    `| Annualized NII / Target RMBS Takeout Price | ${fmtMoney(m.netInterestIncome, ccy)} / ${m.secExecutionPrice !== undefined ? `${m.secExecutionPrice.toFixed(2)} pts` : "—"} |`,
    `| Seller/Servicer TNW / Unrestricted Liquidity / Debt-to-TNW | ${fmtMoney(m.tangibleNetWorth, ccy)} / ${fmtMoney(m.unrestrictedLiquidity, ccy)} / ${fmtMult(m.debtToTnwRatio)} |`,
    "",
  ];

  if (report.originators.length > 0) {
    lines.push("## Originator / Correspondent Concentration Schedule", "", "| Originator | Approved | Pool UPB | Share % | WA FICO | WA LTV |", "| --- | --- | --- | --- | --- | --- |");
    for (const o of report.originators) {
      lines.push(
        `| ${mdCell(o.originator)} | ${o.approved ? "YES" : "NO"} | ${fmtMoney(o.upb, ccy)} | ${fmtPct(o.sharePct, 1)} | ${o.waFico !== undefined ? o.waFico.toFixed(0) : "—"} | ${fmtPct(o.waLtvPct, 1)} |`,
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
