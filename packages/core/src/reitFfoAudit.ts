/**
 * Crossfoot v6.3.0 — Institutional Commercial Real Estate / REIT FFO, AFFO, Same-Store NOI,
 * Cap Rate Valuation, NAV per Share, Debt Yield, DSCR & Lease Rollover Audit Engine
 * (NAREIT / US GAAP ASC 842 Lessor / EPRA / IAS 40).
 *
 * Deterministic Proofs:
 *  1. NAREIT FFO & Core FFO Reconciliation + FFO per Diluted Share
 *  2. AFFO / FAD Bridge (Straight-Line Rent, Stock Comp, Lease Intangibles, Debt Amort, CapEx/TI/LC) + AFFO/Share & Payout Ratio
 *  3. Property NOI, NOI Margin, Same-Store NOI & YoY Same-Store NOI Growth %
 *  4. Implied Gross Asset Value (Annualized NOI / Cap Rate), NAV Bridge & NAV per Share
 *  5. CRE Credit Metrics: Debt Yield (Annualized NOI / Debt), Loan-to-Value (LTV) & DSCR (NOI / Debt Service)
 *  6. 4 Independent Institutional CRE / REIT Risk Watches (AMBER):
 *     - High AFFO Payout Ratio (> 90%)
 *     - Low Debt Yield (< 8.0%) or High LTV (> 65%)
 *     - Tight DSCR (< 1.25x)
 *     - Low Occupancy (< 85%), Short WALT (< 3.0 yrs) or Near-Term Lease Rollover (> 25%)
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
import { parsePureTemporalPeriod } from "./hedgeAudit.ts";

export interface ReitCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export type ReitCheckKind =
  | "REIT_FFO_PROOF"
  | "REIT_AFFO_PROOF"
  | "REIT_NOI_PROOF"
  | "REIT_NAV_VALUATION_PROOF"
  | "REIT_CRE_DEBT_PROOF"
  | "REIT_RISK_WATCH"
  | "REIT_EVAL_ERROR";

export interface ReitAuditCheck {
  id: string;
  kind: ReitCheckKind;
  accountKey: string;
  sheet: string;
  period?: string;
  priorPeriod?: string;
  title: string;
  status: "PASS" | "WARNING" | "FAIL";
  severity: AuditSeverity;
  expectedValue?: number;
  actualValue?: number;
  formattedExpected?: string;
  formattedActual?: string;
  detail: string;
  refs: ReitCellRef[];
}

export interface ReitPeriodSchedule {
  sheet: string;
  currency: string;
  period: string;
  periodIndex: number;
  periodsPerYear: number;
  // NAREIT FFO & Core FFO
  netIncomeCommon?: number;
  realEstateDa?: number;
  realEstateImpairment?: number;
  gainOnSaleRe?: number;
  lossOnSaleRe?: number;
  jvFfoAdj?: number;
  nareitFfo?: number;
  coreFfoAdj?: number;
  coreFfo?: number;
  ffoPerShare?: number;
  // AFFO / FAD Bridge
  straightLineRent?: number;
  nonCashStockComp?: number;
  aboveBelowLeaseAmort?: number;
  deferredFinAmort?: number;
  maintCapex?: number;
  tenantImprovements?: number;
  leasingCommissions?: number;
  affo?: number;
  affoPerShare?: number;
  dividendsPaid?: number;
  dividendsPerShare?: number;
  affoPayoutRatio?: number;
  // NOI & Same-Store NOI
  rentalRevenue?: number;
  propertyOpex?: number;
  noi?: number;
  noiIsAnnualized?: boolean;
  noiMargin?: number;
  sameStoreRevenue?: number;
  sameStoreOpex?: number;
  sameStoreNoi?: number;
  sameStoreNoiGrowth?: number;
  // Cap Rate Valuation & NAV
  impliedCapRate?: number;
  impliedGav?: number;
  cashAndOtherAssets?: number;
  totalDebt?: number;
  preferredAndOtherLiab?: number;
  nav?: number;
  dilutedShares?: number;
  navPerShare?: number;
  // CRE Debt Metrics & Operating KPIs
  interestExpense?: number;
  principalAmort?: number;
  totalDebtService?: number;
  debtServiceIsAnnualized?: boolean;
  debtYield?: number;
  ltv?: number;
  dscr?: number;
  occupancy?: number;
  waltYears?: number;
  nearTermRollover?: number;
  refs: ReitCellRef[];
}

export interface ReitMetrics {
  standardLabel: string;
  periodCount: number;
  hasFfoBridge: boolean;
  hasAffoBridge: boolean;
  hasNoiSchedule: boolean;
  hasNavValuation: boolean;
  hasCreDebt: boolean;
  latestFfo?: number;
  latestFfoCurrency?: string;
  latestAffo?: number;
  latestAffoCurrency?: string;
  latestAffoPerShare?: number;
  latestAffoPayoutPct?: number;
  latestNoi?: number;
  latestNoiCurrency?: string;
  latestCapRatePct?: number;
  latestNavPerShare?: number;
  latestNavCurrency?: string;
  latestDebtYieldPct?: number;
  latestLtvPct?: number;
  latestDscr?: number;
  latestOccupancyPct?: number;
  latestWaltYears?: number;
  latestCurrency?: string;
}

export interface ReitAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: ReitMetrics;
  schedule: ReitPeriodSchedule[];
  checks: ReitAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface ReitAuditOptions {
  materiality?: number;
  currency?: string;
}

type ReitKey =
  | "NET_INCOME_COMMON"
  | "RE_DA"
  | "RE_IMPAIRMENT"
  | "GAIN_ON_SALE_RE"
  | "LOSS_ON_SALE_RE"
  | "JV_FFO_ADJ"
  | "NAREIT_FFO"
  | "CORE_FFO_ADJ"
  | "CORE_FFO"
  | "NAREIT_FFO_PER_SHARE"
  | "CORE_FFO_PER_SHARE"
  | "FFO_PER_SHARE"
  | "SL_RENT"
  | "STOCK_COMP"
  | "LEASE_INTANG_AMORT"
  | "DEF_FIN_AMORT"
  | "MAINT_CAPEX"
  | "TENANT_IMP"
  | "LEASING_COMM"
  | "TI_LC_COMBINED"
  | "RECURRING_CAPEX_TI_LC"
  | "AFFO"
  | "AFFO_PER_SHARE"
  | "DIVIDENDS_PAID"
  | "DIVIDENDS_PER_SHARE"
  | "AFFO_PAYOUT_RATIO"
  | "RENTAL_REV"
  | "PROP_OPEX"
  | "NOI"
  | "NOI_MARGIN"
  | "SS_REV"
  | "SS_OPEX"
  | "SS_NOI"
  | "SS_NOI_GROWTH"
  | "IMPLIED_CAP_RATE"
  | "IMPLIED_GAV"
  | "CASH_OTHER_ASSETS"
  | "CASH_EQ"
  | "OTHER_ASSETS"
  | "TOTAL_DEBT"
  | "NET_DEBT"
  | "PREF_OTHER_LIAB"
  | "PREF_EQUITY"
  | "OTHER_LIAB"
  | "NAV"
  | "DILUTED_SHARES"
  | "NAV_PER_SHARE"
  | "INTEREST_EXP"
  | "PRINCIPAL_AMORT"
  | "TOTAL_DEBT_SERVICE"
  | "DEBT_YIELD"
  | "LTV"
  | "DSCR"
  | "OCCUPANCY"
  | "WALT_YEARS"
  | "LEASE_ROLLOVER";

const PCT_KEYS = new Set<ReitKey>([
  "AFFO_PAYOUT_RATIO",
  "NOI_MARGIN",
  "SS_NOI_GROWTH",
  "IMPLIED_CAP_RATE",
  "DEBT_YIELD",
  "LTV",
  "OCCUPANCY",
  "LEASE_ROLLOVER",
]);
// RT53-01: Ratios that can legitimately exceed 100%..500% (e.g. 160% AFFO payout, 155% underwater LTV)
const UNBOUNDED_PCT_KEYS = new Set<ReitKey>(["AFFO_PAYOUT_RATIO", "LTV", "SS_NOI_GROWTH"]);
const UNIT_RATIO_KEYS = new Set<ReitKey>([
  "NAREIT_FFO_PER_SHARE",
  "CORE_FFO_PER_SHARE",
  "FFO_PER_SHARE",
  "AFFO_PER_SHARE",
  "DIVIDENDS_PER_SHARE",
  "NAV_PER_SHARE",
  "DSCR",
  "WALT_YEARS",
]);
const SHARE_KEYS = new Set<ReitKey>(["DILUTED_SHARES"]);
const EXCEL_ERROR_RE = /^#(?:DIV\/0!|N\/A|NAME\?|NULL!|NUM!|REF!|VALUE!|CALC!|SPILL!|GETTING_DATA|ERROR!)$/i;

function detectCurrencyFromText(text: string): string | null {
  if (/\b(?:EUR|euros?|€)\b|€/i.test(text)) return "EUR";
  if (/\b(?:GBP|£)\b|£/i.test(text)) return "GBP";
  if (/\b(?:CNY|RMB)\b/i.test(text)) return "CNY";
  if (/\b(?:JPY|¥)\b|¥/i.test(text)) return "JPY";
  if (/\bCHF\b/i.test(text)) return "CHF";
  if (/\bSGD\b|(?<![A-Z&])S\$/i.test(text)) return "SGD";
  if (/\bHKD\b|(?<![A-Z&])HK\$/i.test(text)) return "HKD";
  if (/\bINR\b|₹/i.test(text)) return "INR";
  if (/\bCAD\b|(?<![A-Z&])CA?\$|(?<![A-Z&])C\$/i.test(text)) return "CAD";
  if (/\bAUD\b|(?<![A-Z&])A\$/i.test(text)) return "AUD";
  if (/\bSEK\b/i.test(text)) return "SEK";
  if (/\bUSD\b|(?<![A-Z&])US\$/i.test(text)) return "USD";
  if (/(?<![A-Z])\$/.test(text)) return "USD";
  return null;
}

function currencySymbol(code: string): string {
  switch (code.toUpperCase()) {
    case "USD": return "$";
    case "EUR": return "€";
    case "GBP": return "£";
    case "JPY":
    case "CNY": return "¥";
    case "CAD": return "C$";
    case "AUD": return "A$";
    case "SGD": return "S$";
    case "HKD": return "HK$";
    case "INR": return "₹";
    case "SEK": return "kr ";
    case "CHF": return "CHF ";
    default: return `${code.toUpperCase()} `;
  }
}

function fmtCurrency(v: number, currency: string): string {
  const sym = currencySymbol(currency);
  const abs = Math.abs(v);
  if (abs < 0.005) return `${sym}0.00`;
  const sign = v < 0 ? "-" : "";
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
}

function fmtPerShare(v: number, currency: string): string {
  const sym = currencySymbol(currency);
  const sign = v < 0 ? "-" : "";
  return `${sign}${sym}${Math.abs(v).toFixed(2)}/sh`;
}

function fmtPct(v: number): string {
  return `${(v * 100).toFixed(2)}%`;
}

function inferMoneyScaleFromText(text: string): number {
  const cleaned = text
    .replace(/\b(?:class|series|tranche|tier|annex|exhibit|schedule|property|building|tower)\s*\(\s*[a-zA-Z]\s*\)/gi, " ")
    .replace(/\b(?:in\s+)?(?:billions?|millions?|thousands?)\s+of\s+(?:sq\.?\s*ft\.?|square\s+feet|sf|sqm|units?|beds?|keys?|rooms?)\b/gi, " ")
    .replace(/\b(?:except\s+per\s+share|per\s+share\s+data)\b/gi, " ");
  const CCY_TOK = `(?:USD|EUR|GBP|CHF|CAD|AUD|SGD|HKD|INR|SEK|JPY|CNY|euros?)`;
  if (
    new RegExp(`(?:[\\$€£¥₹]|\\b${CCY_TOK}\\b)\\s*(?:in\\s+)?(?:billions?|bn\\b|[bB]\\b)|\\(\\s*(?:in\\s+)?(?:${CCY_TOK}\\s+|[\\$€£¥₹])\\s*(?:billions?|bn|[bB])\\s*\\)`, "i").test(
      cleaned,
    )
  ) {
    return 1e9;
  }
  if (
    new RegExp(`(?:[\\$€£¥₹]|\\b${CCY_TOK}\\b)\\s*(?:in\\s+)?(?:millions?|mn\\b|mm\\b|[mM]\\b)|\\(\\s*(?:in\\s+)?(?:${CCY_TOK}\\s+|[\\$€£¥₹])\\s*(?:millions?|mn|mm|[mM])\\s*\\)`, "i").test(
      cleaned,
    )
  ) {
    return 1e6;
  }
  if (
    new RegExp(`(?:[\\$€£¥₹]|\\b${CCY_TOK}\\b)\\s*(?:in\\s+)?(?:thousands?|000s?\\b|[kK]\\b)|\\(\\s*(?:in\\s+)?(?:${CCY_TOK}\\s+|[\\$€£¥₹])\\s*(?:thousands?|000s?|[kK])\\s*\\)`, "i").test(
      cleaned,
    )
  ) {
    return 1e3;
  }
  if (/\b(?:in\s+)?billions?\b|\(\s*bn\s*\)/i.test(cleaned)) return 1e9;
  if (/\b(?:in\s+)?millions?\b|\(\s*(?:mn|mm)\s*\)/i.test(cleaned)) return 1e6;
  if (/\b(?:in\s+)?thousands?\b|\(\s*(?:in\s+)?000s?\s*\)/i.test(cleaned)) return 1e3;
  return 1;
}

function inferBannerShareScale(bannerText: string): number | null {
  // RT53-09: Parse explicit "; shares in thousands" / "shares in millions" clauses from banner BEFORE defaulting to sheetMoneyScale!
  const m = /\bshares?\s+(?:and\s+units?\s+)?(?:in\s+)?(billions?|millions?|thousands?|000s?)\b/i.exec(bannerText);
  if (!m) return null;
  const u = m[1]!.toLowerCase();
  if (u.startsWith("b")) return 1e9;
  if (u.startsWith("m")) return 1e6;
  return 1e3;
}

function inferShareScaleFromText(label: string, defaultScale: number, rawNum?: number): number {
  if (/\b(?:in\s+billions?|bn\s+shares?)\b|\(\s*(?:in\s+)?(?:billions?|bn|[bB])\s*\)/i.test(label)) return 1e9;
  if (/\b(?:in\s+millions?|mm\s+shares?|m\s+shares?)\b|\(\s*(?:in\s+)?(?:millions?|mn|mm|[mM])\s*\)/i.test(label)) return 1e6;
  if (/\b(?:in\s+thousands?|000s?\s*shares?|k\s+shares?)\b|\(\s*(?:in\s+)?(?:thousands?|000s?|[kK])\s*\)/i.test(label)) return 1e3;
  // RT53-09: Guard raw unscaled share counts (e.g. 100,000,000 shares on a $M sheet) from 1e6 double-scaling!
  if (rawNum !== undefined && defaultScale >= 1e6 && Math.abs(rawNum) >= 1_000_000) return 1;
  return defaultScale;
}

function colIdxToLetters(col0: number): string {
  let n = col0 + 1;
  let out = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

function cellNumericValue(cell: XlsxCellModel | undefined, isPctField = false, isUnboundedPct = false): number | null {
  if (!cell) return null;
  const v = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof v === "number" && Number.isFinite(v)) {
    if (isPctField && !cell.isPercentFmt) {
      // RT53-01: Unbounded ratios (AFFO Payout, LTV, SS-NOI Growth) can legitimately be 1.51..5.00 (151%..500%)!
      // Only treat whole-percent points > 5..500 as percentage points; bounded [0,1] ratios treat > 1.0..100 as percentage points!
      if (isUnboundedPct) {
        if (Math.abs(v) > 5 && Math.abs(v) <= 500) return v / 100;
      } else {
        if (Math.abs(v) > 1.0 && Math.abs(v) <= 100) return v / 100;
      }
    }
    return v;
  }
  if (typeof v === "string") {
    const s = v.trim();
    if (!s || s === "-" || s === "—" || s === "–" || /^n\/a$/i.test(s) || EXCEL_ERROR_RE.test(s)) return null;
    const isParen = /^(?:(?:USD|EUR|GBP|CAD|AUD|CHF|SGD|HKD|JPY|CNY|INR|SEK|US|CA)?\s*[$€£¥₹]?\s*)?\([^)]*\)\s*[%x×]?$/i.test(s);
    const isPct = s.endsWith("%") || /\(\s*[\d.,]+%\s*\)/.test(s) || /\(\s*[\d.,]+\s*\)\s*%$/.test(s);
    const cleaned = s
      .replace(/[(),$€£¥₹%\s,x×]/gi, "")
      .replace(/^(?:USD|EUR|GBP|CAD|AUD|CHF|SGD|HKD|JPY|CNY|INR|SEK|US|CA)/i, "");
    if (!cleaned || !/^[+-]?\d+(?:\.\d+)?(?:e[+-]?\d+)?$/i.test(cleaned)) return null;
    const n = Number(cleaned);
    if (!Number.isFinite(n)) return null;
    const signed = isParen ? -Math.abs(n) : n;
    if (isPct) return signed / 100;
    if (isPctField) {
      if (isUnboundedPct) {
        if (Math.abs(signed) > 5 && Math.abs(signed) <= 500) return signed / 100;
      } else {
        if (Math.abs(signed) > 1.0 && Math.abs(signed) <= 100) return signed / 100;
      }
    }
    return signed;
  }
  return null;
}

function cellErrorCode(cell: XlsxCellModel | undefined): string | null {
  if (!cell) return null;
  if (typeof cell.evaluatedValue === "string" && EXCEL_ERROR_RE.test(cell.evaluatedValue.trim())) {
    return cell.evaluatedValue.trim().toUpperCase();
  }
  if (typeof cell.cachedValue === "string" && EXCEL_ERROR_RE.test(cell.cachedValue.trim())) {
    return cell.cachedValue.trim().toUpperCase();
  }
  if (cell.rawType === "error") {
    const raw = typeof cell.cachedValue === "string" ? cell.cachedValue.trim().toUpperCase() : "";
    return raw || "#ERROR!";
  }
  if (cell.staleCheckStatus === "EVAL_ERROR") return "#ERROR!";
  return null;
}

function normalizeLabel(s: string): string {
  return s.replace(/[\u2010-\u2015\u2212]/g, "-").replace(/\s+/g, " ").trim();
}

function stripOnlyUnitParens(s: string): string {
  return s
    .replace(/\(\s*(?:in\s+(?:thousands?|millions?|billions?)|note\s+\d+|usd|eur|gbp|cad|aud|chf|sgd|hkd|\$[kmb]|000s?|%|x|×|yrs?|years?|per\s+share|\/sh|diluted)\s*\)/gi, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function isReitContext(text: string): boolean {
  return /\b(?:reit|nareit|epra|\bffo\b|\baffo\b|funds?\s+from\s+operations?|same[\s-]*store\s+noi|net\s+operating\s+income|\bnoi\b|cap\s+rate|capitalization\s+rate|debt\s+yield|\bdscr\b|\bwalt\b|ias\s*40|investment\s+propert(?:y|ies)|commercial\s+real\s+estate)\b/i.test(
    text,
  );
}

function isEpraIfrsContext(text: string): boolean {
  return /\b(?:epra|ias\s*40|ifrs\b|epra\s+nta|epra\s+nrv|epra\s+earnings)\b/i.test(text);
}

function isNareitGaapContext(text: string): boolean {
  return /\b(?:nareit|us\s*gaap|u\.s\.\s*gaap|asc\s*842|sec\b)\b/i.test(text);
}

interface ParsedReitPeriod {
  granularity: string;
  seq: number;
  endSortKey: number;
  periodsPerYear: number;
  dateMonthIndex?: number;
}

function parseReitPeriodOrder(label: string): ParsedReitPeriod | null {
  const stripped = label.trim().replace(/\s*\(\s*(?:est\.?|e|p|a|act\.?|actual|audited|unaudited)\s*\)\s*$/i, "").trim();
  const pure = parsePureTemporalPeriod(stripped);
  if (pure) {
    if (pure.granularity === "YEAR") return { granularity: "YEAR", seq: pure.seq, endSortKey: pure.seq * 10000 + 1231, periodsPerYear: 1 };
    if (pure.granularity === "HALF") {
      const yr = Math.floor(pure.seq / 2);
      const h = (pure.seq % 2) + 1;
      return { granularity: "HALF", seq: pure.seq, endSortKey: yr * 10000 + (h === 1 ? 630 : 1231), periodsPerYear: 2 };
    }
    if (pure.granularity === "QUARTER") {
      const yr = Math.floor(pure.seq / 4);
      const q = (pure.seq % 4) + 1;
      const md = q === 1 ? 331 : q === 2 ? 630 : q === 3 ? 930 : 1231;
      return { granularity: "QUARTER", seq: pure.seq, endSortKey: yr * 10000 + md, periodsPerYear: 4 };
    }
    return { granularity: pure.granularity, seq: pure.seq, endSortKey: pure.seq * 10000 + 1231, periodsPerYear: 1 };
  }
  const monMap: Record<string, number> = {
    jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12,
  };
  const ym = /^((?:19|20)\d{2})-(\d{2})$/.exec(stripped);
  if (ym) {
    const yr = Number(ym[1]), mo = Number(ym[2]);
    if (mo >= 1 && mo <= 12) return { granularity: "MONTH", seq: yr * 12 + (mo - 1), endSortKey: yr * 10000 + mo * 100 + 28, periodsPerYear: 12 };
  }
  const monYr = /^(?:(?:month\s+ended)\s+)?(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\s+((?:19|20)\d{2})$/i.exec(stripped);
  if (monYr) {
    const mo = monMap[monYr[1]!.slice(0, 3).toLowerCase()] ?? 12;
    const yr = Number(monYr[2]);
    return { granularity: "MONTH", seq: yr * 12 + (mo - 1), endSortKey: yr * 10000 + mo * 100 + 28, periodsPerYear: 12 };
  }
  const explicitPrefix = /^(three\s+months?\s+ended|six\s+months?\s+ended|nine\s+months?\s+ended|month\s+ended|year\s+ended|twelve\s+months?\s+ended|fiscal\s+year\s+ended)\s+/i.exec(stripped);
  const explicitPpy = explicitPrefix
    ? /three/i.test(explicitPrefix[1]!)
      ? 4
      : /six/i.test(explicitPrefix[1]!)
        ? 2
        : /nine/i.test(explicitPrefix[1]!)
          ? 4 / 3
          : /month\s+ended/i.test(explicitPrefix[1]!) && !/months/i.test(explicitPrefix[1]!)
            ? 12
            : 1
    : undefined;
  const datePart = explicitPrefix ? stripped.slice(explicitPrefix[0].length).trim() : stripped.replace(/^(?:as\s+of|as\s+at)\s+/i, "").trim();

  const buildDatePeriod = (yr: number, mo: number, day: number): ParsedReitPeriod => {
    const mIdx = yr * 12 + (mo - 1);
    const endSortKey = yr * 10000 + mo * 100 + day;
    if (explicitPpy === 4) return { granularity: "QUARTER", seq: yr * 4 + Math.floor((mo - 1) / 3), endSortKey, periodsPerYear: 4 };
    if (explicitPpy === 2) return { granularity: "HALF", seq: yr * 2 + (mo <= 6 ? 0 : 1), endSortKey, periodsPerYear: 2 };
    if (explicitPpy === 12) return { granularity: "MONTH", seq: mIdx, endSortKey, periodsPerYear: 12 };
    if (explicitPpy !== undefined) return { granularity: `DATE_${mo}_${day}`, seq: yr, endSortKey, periodsPerYear: explicitPpy };
    return { granularity: "DATE_AUTO", seq: mIdx, endSortKey, periodsPerYear: 1, dateMonthIndex: mIdx };
  };

  const iso = /^((?:19|20)\d{2})-(\d{2})-(\d{2})$/.exec(datePart);
  if (iso) return buildDatePeriod(Number(iso[1]), Number(iso[2]), Number(iso[3]));
  const usSlash = /^(\d{1,2})\/(\d{1,2})\/((?:19|20)\d{2})$/.exec(datePart);
  if (usSlash) {
    const p1 = Number(usSlash[1]), p2 = Number(usSlash[2]), yr = Number(usSlash[3]);
    const mo = p1 <= 12 ? p1 : p2;
    const day = p1 <= 12 ? p2 : p1;
    if (mo >= 1 && mo <= 12 && day >= 1 && day <= 31) return buildDatePeriod(yr, mo, day);
  }
  const euDot = /^(\d{1,2})\.(\d{1,2})\.((?:19|20)\d{2})$/.exec(datePart);
  if (euDot) return buildDatePeriod(Number(euDot[3]), Number(euDot[2]), Number(euDot[1]));
  const euDayMon = /^(\d{1,2})\s+(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?),?\s+((?:19|20)\d{2})$/i.exec(
    datePart,
  );
  if (euDayMon) {
    const mo = monMap[euDayMon[2]!.slice(0, 3).toLowerCase()] ?? 12;
    return buildDatePeriod(Number(euDayMon[3]), mo, Number(euDayMon[1]));
  }
  const m = /^(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\s+(\d{1,2}),?\s+((?:19|20)\d{2})$/i.exec(
    datePart,
  );
  if (m) {
    const mo = monMap[m[1]!.slice(0, 3).toLowerCase()] ?? 12;
    return buildDatePeriod(Number(m[3]), mo, Number(m[2]));
  }
  return null;
}

type ActiveReitSection = "FFO" | "AFFO" | "NOI" | "NAV" | "DEBT" | undefined;

function classifyReitRow(rawLabel: string, activeSection?: ActiveReitSection): ReitKey | null {
  const l = normalizeLabel(rawLabel);
  if (!l || l.length > 180) return null;
  if (/^(?:note|memo|total\s+assets|total\s+liabilities|total\s+equity|ebitda|operating\s+income)\b/i.test(l)) {
    return null;
  }
  const lClean = stripOnlyUnitParens(l);
  const lNoParen = lClean.replace(/[()]/g, " ").replace(/\s+/g, " ").trim();

  // 1. Ratio / Per-Share / Percentage / Operating KPI lines FIRST (before currency/total lines!)
  if (/\b(?:affo|fad|cad)\s+payout(?:\s+ratio)?\b/i.test(lNoParen)) return "AFFO_PAYOUT_RATIO";
  if (/\b(?:affo|fad|cad|adjusted\s+(?:ffo|funds?\s+from\s+operations?))\s+per\s+(?:diluted\s+)?(?:common\s+)?share\b/i.test(lNoParen)) {
    return "AFFO_PER_SHARE";
  }
  if (/\b(?:core|normalized)\s+(?:ffo|funds?\s+from\s+operations?)\s+per\s+(?:diluted\s+)?(?:common\s+)?share\b/i.test(lNoParen)) {
    return "CORE_FFO_PER_SHARE";
  }
  if (/\b(?:nareit\s+(?:ffo|funds?\s+from\s+operations?)|epra\s+earnings)\s+per\s+(?:diluted\s+)?(?:common\s+)?share\b/i.test(lNoParen)) {
    return "NAREIT_FFO_PER_SHARE";
  }
  if (/\b(?:ffo|funds?\s+from\s+operations?)\s+per\s+(?:diluted\s+)?(?:common\s+)?share\b/i.test(lNoParen)) return "FFO_PER_SHARE";
  if (/\b(?:dividends?\s+per\s+(?:common\s+)?share|\bdps\b)\b/i.test(lNoParen)) return "DIVIDENDS_PER_SHARE";
  if (/\b(?:(?:epra\s+)?(?:nav|nta|nrv)|net\s+asset\s+value)\s+per\s+(?:diluted\s+)?(?:common\s+)?share\b/i.test(lNoParen)) return "NAV_PER_SHARE";
  if (/\b(?:noi\s+margin|net\s+operating\s+income\s+margin)\b/i.test(lNoParen)) return "NOI_MARGIN";
  if (/\b(?:same[\s-]*(?:store|property)\s+noi\s+(?:growth|change|yoy)|ss[\s-]*noi\s+growth|like[\s-]*for[\s-]*like\s+(?:rental|noi)\s+growth)\b/i.test(lNoParen)) {
    return "SS_NOI_GROWTH";
  }
  if (/\b(?:(?:implied|applied|valuation|exit|going[\s-]*in)\s+(?:cap(?:italization)?\s+rate)|cap(?:italization)?\s+rate)\b/i.test(lNoParen)) return "IMPLIED_CAP_RATE";
  if (/\b(?:debt\s+yield)\b/i.test(lNoParen)) return "DEBT_YIELD";
  if (/\b(?:loan[\s-]*to[\s-]*value|\bltv\b(?:\s+ratio)?)\b/i.test(lNoParen)) return "LTV";
  if (/\b(?:debt\s+service\s+coverage(?:\s+ratio)?|\bdscr\b)\b/i.test(lNoParen)) return "DSCR";
  if (/\b(?:(?:portfolio\s+|economic\s+|physical\s+|average\s+|ending\s+)?occupancy(?:\s+rate)?|leased\s+percentage)\b|^%\s*leased\b/i.test(lNoParen)) return "OCCUPANCY";
  if (/\b(?:weighted[\s-]*average\s+(?:remaining\s+)?lease\s+term|\bwalt\b|\bwaul[et]\b)\b/i.test(lNoParen)) return "WALT_YEARS";
  if (/\b(?:near[\s-]*term\s+lease\s+rollover|(?:12[\s-]*month|1[\s-]*year|annual|upcoming|near[\s-]*term|(?:19|20)\d{2})\s+(?:lease\s+)?(?:expirations?|rollover))\b/i.test(lNoParen)) {
    return "LEASE_ROLLOVER";
  }

  // Share count
  if (/\b(?:(?:weighted[\s-]*average\s+)?diluted\s+(?:common\s+)?shares?(?:\s+(?:and\s+(?:op\s+)?units?|outstanding))?|diluted\s+shares?\s+and\s+op\s+units?)\b/i.test(lNoParen)) {
    return "DILUTED_SHARES";
  }

  // Block unrelated % / multiples / rates / NAV-discount ratios after specific KPI lines
  if (/%|\b(?:ratio|margin|pct|percent|multiple|rate|yield|bps|count)\b/i.test(lNoParen)) {
    return null;
  }

  // 2. NAREIT FFO & Core FFO Reconciliation (RT53-06, RT53-07, RT53-15)
  if (
    /\b(?:(?:gaap\s+)?net\s+(?:income|loss)(?:\s+(?:attributable|available)\s+to\s+(?:common\s+)?(?:stockholders?|shareholders?|unitholders?))?|profit\s+(?:for\s+the\s+period|attributable\s+to\s+(?:common\s+)?shareholders?))\b/i.test(
      lNoParen,
    ) &&
    !/\b(?:noncontrolling|minority|preferred|before\s+(?:noncontrolling|preferred))\b/i.test(lNoParen)
  ) {
    return "NET_INCOME_COMMON";
  }
  if (/\b(?:real\s+estate(?:[\s-]*related)?\s+depreciation(?:\s+(?:and|&)\s+amortization)?|depreciation\s+(?:and|&)\s+amortization\s+of\s+real\s+estate|re\s+d&a)\b/i.test(lNoParen)) {
    return "RE_DA";
  }
  // RT53-07: Strictly real estate / depreciable property impairment — NEVER goodwill/AR/CECL/credit impairment!
  if (
    /\b(?:impairment)\b/i.test(lNoParen) &&
    /\b(?:real\s+estate|propert(?:y|ies)|depreciable|building|re\s+impairment)\b/i.test(lNoParen) &&
    !/\b(?:goodwill|receivable|loan|cecl|credit|intangible|securit(?:y|ies)|inventory)\b/i.test(lNoParen)
  ) {
    return "RE_IMPAIRMENT";
  }
  if (/\b(?:(?:less\s*:?\s*)?gains?(?:\s+or\s+loss(?:es)?|\s+loss(?:es)?)?\s+on\s+sales?\s+of\s+(?:real\s+estate|operating\s+propert(?:y|ies)|investment\s+propert(?:y|ies)))\b/i.test(lNoParen)) {
    return "GAIN_ON_SALE_RE";
  }
  if (/\b(?:loss(?:es)?(?:\s+or\s+gains?|\s+gains?)?\s+on\s+sales?\s+of\s+(?:real\s+estate|operating\s+propert(?:y|ies)|investment\s+propert(?:y|ies)))\b/i.test(lNoParen)) {
    return "LOSS_ON_SALE_RE";
  }
  if (/\b(?:(?:unconsolidated\s+)?(?:jv|joint\s+venture)\s+ffo\s+adjustments?|ffo\s+adjustments?\s+(?:from|for)\s+(?:jv|unconsolidated))\b/i.test(lNoParen)) {
    return "JV_FFO_ADJ";
  }
  if (/\b(?:core\s+ffo\s+adjustments?|non[\s-]*recurring\s+ffo\s+adjustments?)\b/i.test(lNoParen)) return "CORE_FFO_ADJ";
  if (/\b(?:core\s+ffo|core\s+funds?\s+from\s+operations?|normalized\s+ffo)\b/i.test(lNoParen)) return "CORE_FFO";
  if (/\b(?:(?:adjusted\s+funds?\s+from\s+operations?|\baffo\b|funds?\s+available\s+for\s+distribution|\bfad\b|cash\s+available\s+for\s+distribution|\bcad\b))\b/i.test(lNoParen)) {
    return "AFFO";
  }
  if (/\b(?:(?:nareit\s+|epra\s+)?(?:funds?\s+from\s+operations?|\bffo\b)|epra\s+earnings)\b/i.test(lNoParen)) {
    return "NAREIT_FFO";
  }

  // 3. AFFO Bridge Items (RT53-15: combined Recurring CapEx+TI+LC & TI+LC BEFORE individual items!)
  if (/\b(?:straight[\s-]*line\s+rent(?:\s+burn[\s-]*off)?(?:\s+adjustments?|\s+revenue|\s+add[\s-]*back)?)\b/i.test(lNoParen)) return "SL_RENT";
  if (/\b(?:(?:non[\s-]*cash\s+)?(?:stock|share|equity)[\s-]*based\s+compensation)\b/i.test(lNoParen)) return "STOCK_COMP";
  if (/\b(?:(?:amortization\s+of\s+)?above[\s/-]*below[\s-]*market\s+leases?|in[\s-]*place\s+lease\s+amortization)\b/i.test(lNoParen)) {
    return "LEASE_INTANG_AMORT";
  }
  if (/\b(?:amortization\s+of\s+deferred\s+financing\s+costs?|non[\s-]*cash\s+interest\s+amortization)\b/i.test(lNoParen)) {
    return "DEF_FIN_AMORT";
  }
  if (/\b(?:recurring\s+cap(?:ital\s+expenditures?|ex)|maintenance\s+cap(?:ital\s+expenditures?|ex))\b/i.test(lNoParen) && /\b(?:tis?|tenant\s+improvements?)\b/i.test(lNoParen)) {
    return "RECURRING_CAPEX_TI_LC";
  }
  if (/\b(?:tenant\s+improvements?|\btis?\b)\b/i.test(lNoParen) && /\b(?:leasing\s+commissions?|\blcs?\b)\b/i.test(lNoParen)) {
    return "TI_LC_COMBINED";
  }
  if (/\b(?:(?:recurring\s+)?maintenance\s+cap(?:ital\s+expenditures?|ex)|recurring\s+cap(?:ital\s+expenditures?|ex))\b/i.test(lNoParen)) {
    return "MAINT_CAPEX";
  }
  if (/\b(?:tenant\s+improvements?(?:\s+tis?)?|second[\s-]*generation\s+tis?)\b/i.test(lNoParen)) return "TENANT_IMP";
  if (/\b(?:leasing\s+commissions?(?:\s+lcs?)?)\b/i.test(lNoParen)) return "LEASING_COMM";
  if (/\b(?:(?:common\s+)?dividends?\s+(?:paid|declared)(?:\s+and\s+distributions?)?|total\s+common\s+dividends?)\b/i.test(lNoParen)) {
    return "DIVIDENDS_PAID";
  }

  // 4. NOI & Same-Store / Same-Property NOI (RT53-05, RT53-15)
  if (/\b(?:same[\s-]*(?:store|property)\s+(?:rental\s+|property\s+)?revenues?|ss\s+revenues?)\b/i.test(lNoParen)) return "SS_REV";
  if (/\b(?:same[\s-]*(?:store|property)\s+(?:property\s+)?(?:operating\s+)?expenses?|ss\s+opex)\b/i.test(lNoParen)) return "SS_OPEX";
  if (/\b(?:same[\s-]*(?:store|property)\s+(?:net\s+operating\s+income|noi)|ss[\s-]*noi)\b/i.test(lNoParen)) return "SS_NOI";
  if (/\b(?:(?:total\s+|gross\s+)?(?:rental|property|lease)\s+(?:revenues?|income)|rental\s+and\s+other\s+property\s+revenues?)\b/i.test(lNoParen)) {
    return "RENTAL_REV";
  }
  if (/\b(?:(?:direct\s+)?property\s+(?:operating\s+)?expenses?|operating\s+and\s+maintenance\s+expenses?|real\s+estate\s+operating\s+expenses?)\b/i.test(lNoParen)) {
    return "PROP_OPEX";
  }
  if (/\b(?:(?:total\s+|cash\s+|annualized\s+|run[\s-]*rate\s+|pro[\s-]*rata\s+|property\s+|portfolio\s+|gaap\s+)?net\s+operating\s+income|^(?:total\s+|cash\s+|annualized\s+|run[\s-]*rate\s+|pro[\s-]*rata\s+|property\s+|portfolio\s+)?noi$)\b/i.test(lNoParen)) {
    return "NOI";
  }

  // 5. Implied Real Estate Valuation (Cap Rate GAV) & NAV Bridge (RT53-13, RT53-14)
  if (/\b(?:implied\s+(?:gross\s+)?(?:real\s+estate|asset|property)\s+value|gross\s+asset\s+value|\bgav\b|implied\s+gav)\b/i.test(lNoParen)) {
    return "IMPLIED_GAV";
  }
  if (/\b(?:cash\s+(?:and|&)\s+other\s+assets?|cash,?\s+equivalents?\s+(?:and|&)\s+other\s+assets?|other\s+tangible\s+assets?)\b/i.test(lNoParen)) {
    return "CASH_OTHER_ASSETS";
  }
  if (/^(?:cash(?:\s+(?:and|&)\s+(?:cash\s+)?equivalents?)?)$/i.test(lNoParen)) return "CASH_EQ";
  if (/^(?:other\s+(?:tangible\s+)?assets?)$/i.test(lNoParen)) return "OTHER_ASSETS";
  if (/\b(?:preferred\s+(?:equity|stock)\s+(?:and|&)\s+other\s+liabilities?|other\s+liabilities?\s+(?:and|&)\s+preferred)\b/i.test(lNoParen)) {
    return "PREF_OTHER_LIAB";
  }
  if (/^(?:preferred\s+(?:equity|stock|shares?))$/i.test(lNoParen)) return "PREF_EQUITY";
  if (/^(?:other\s+liabilities?)$/i.test(lNoParen)) return "OTHER_LIAB";
  if (
    /\b(?:(?:total\s+|epra\s+)?(?:net\s+asset\s+value|\bnav\b|\bnta\b|\bnrv\b))\b/i.test(lNoParen) &&
    !/\b(?:discount|premium|price\s+(?:to|\/)|market\s+cap|vs\.?)\b/i.test(lNoParen)
  ) {
    return "NAV";
  }

  // 6. CRE Debt & Debt Service (RT53-08: exclude Net Debt, Loss on Extinguishment, Cost of Debt, etc.!)
  if (/\b(?:(?:total|annual|annualized|scheduled)\s+debt\s+service)\b/i.test(lNoParen)) return "TOTAL_DEBT_SERVICE";
  if (/^(?:consolidated\s+|pro[\s-]*rata\s+)?net\s+debt$/i.test(lNoParen)) return "NET_DEBT";
  if (
    /\b(?:(?:total\s+|consolidated\s+|pro[\s-]*rata\s+)?(?:mortgage\s+)?debt|total\s+indebtedness)\b/i.test(lNoParen) &&
    !/\b(?:net\s+debt|service|yield|amortization|cost\s+of\s+debt|extinguishment|issuance|maturity|ebitda|enterprise|loss|gain|swap|hedge|rate|ratio)\b/i.test(
      lNoParen,
    )
  ) {
    return "TOTAL_DEBT";
  }
  if (/\b(?:(?:cash\s+)?interest\s+expense)\b/i.test(lNoParen) && (activeSection === "DEBT" || !/\bcapitalized\b/i.test(lNoParen))) {
    return "INTEREST_EXP";
  }
  if (/\b(?:(?:scheduled\s+)?principal\s+(?:amortization|repayments?|payments?))\b/i.test(lNoParen)) return "PRINCIPAL_AMORT";

  return null;
}

interface ExtractedCell {
  value: number;
  rawValue: number;
  label: string;
  ref: ReitCellRef;
}

function findHeaderRowAndPeriods(sheet: XlsxSheetModel): {
  headerRow: number;
  periodCols: Array<{ col: number; label: string }>;
  labelCol: number;
} | null {
  const maxScanRows = Math.min(sheet.rowCount, 12);
  let bestRow = -1;
  let bestPeriods: Array<{ col: number; label: string }> = [];
  let bestLabelCol = 0;

  for (let r = 0; r < maxScanRows; r++) {
    const periods: Array<{ col: number; label: string }> = [];
    for (let c = 0; c < Math.min(sheet.colCount, 64); c++) {
      const cell = sheet.cells.get(`${colIdxToLetters(c)}${r + 1}`);
      if (!cell) continue;
      const raw = cell.evaluatedValue ?? cell.cachedValue;
      const text =
        typeof raw === "string"
          ? raw.trim()
          : typeof raw === "number" && Number.isInteger(raw) && raw >= 1990 && raw <= 2099
            ? String(raw)
            : "";
      if (!text) continue;
      if (parseReitPeriodOrder(text)) {
        periods.push({ col: c, label: text });
      }
    }
    if (periods.length > bestPeriods.length) {
      bestRow = r;
      bestPeriods = periods;
      const firstPeriodCol = periods[0]!.col;
      if (firstPeriodCol <= 0) {
        bestLabelCol = 1;
      } else {
        let bestCol = 0;
        let bestCount = -1;
        for (let lc = 0; lc < firstPeriodCol; lc++) {
          let cnt = 0;
          for (let rr = r + 1; rr < Math.min(sheet.rowCount, r + 55); rr++) {
            const c = sheet.cells.get(`${colIdxToLetters(lc)}${rr + 1}`);
            const v = c?.evaluatedValue ?? c?.cachedValue;
            if (typeof v === "string" && v.trim().length > 1) cnt++;
          }
          if (cnt > bestCount) {
            bestCount = cnt;
            bestCol = lc;
          }
        }
        bestLabelCol = bestCol;
      }
    }
  }
  if (bestRow < 0 || bestPeriods.length === 0) return null;
  return { headerRow: bestRow, periodCols: bestPeriods, labelCol: bestLabelCol };
}

function emptyReport(sourceName: string, currency: string, warnings: string[]): ReitAuditReport {
  return {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    currency,
    overallStatus: "INCOMPLETE",
    metrics: {
      standardLabel: "NAREIT / US GAAP",
      periodCount: 0,
      hasFfoBridge: false,
      hasAffoBridge: false,
      hasNoiSchedule: false,
      hasNavValuation: false,
      hasCreDebt: false,
    },
    schedule: [],
    checks: [],
    passCount: 0,
    warningCount: 0,
    failCount: 0,
    warnings,
  };
}

export function runReitFfoAudit(
  input: { xlsxModel?: XlsxWorkbookModel; pdfModel?: PdfExtractionResult },
  opts?: ReitAuditOptions,
): ReitAuditReport {
  const wb = input.xlsxModel;
  const sourceName = wb?.fileName ?? input.pdfModel?.fileName ?? "unknown";
  const warnings: string[] = [];
  const safeMat =
    opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0 ? opts.materiality : undefined;
  const wbCurrency = opts?.currency?.toUpperCase() ?? "USD";

  if (!wb || wb.sheets.length === 0) {
    return emptyReport(sourceName, wbCurrency, warnings);
  }

  const checks: ReitAuditCheck[] = [];
  const schedule: ReitPeriodSchedule[] = [];
  let checkSeq = 1;
  const pushCheck = (c: Omit<ReitAuditCheck, "id">) => {
    checks.push({ id: `REIT-${checkSeq++}`, ...c });
  };

  let anySheetMatched = false;
  let hasFfoBridge = false;
  let hasAffoBridge = false;
  let hasNoiSchedule = false;
  let hasNavValuation = false;
  let hasCreDebt = false;
  let hasAnyEpra = false;
  let hasAnyNareit = false;
  let primaryCurrency: string | null = opts?.currency?.toUpperCase() ?? null;
  let primarySheetName: string | null = null;
  const seenCurrencies = new Set<string>();

  for (const sheet of wb.sheets) {
    if (sheet.name.startsWith("_Crossfoot_")) continue;

    const headerInfo = findHeaderRowAndPeriods(sheet);
    if (!headerInfo) continue;

    const bannerParts: string[] = [sheet.name];
    for (let r = 0; r <= Math.min(sheet.rowCount - 1, headerInfo.headerRow); r++) {
      for (let c = 0; c < Math.min(sheet.colCount, 12); c++) {
        const cell = sheet.cells.get(`${colIdxToLetters(c)}${r + 1}`);
        if (!cell) continue;
        const v = cell.evaluatedValue ?? cell.cachedValue;
        if (typeof v === "string" && v.trim()) bannerParts.push(v.trim());
      }
    }
    const bannerText = bannerParts.join(" ");
    const sheetContext = isReitContext(bannerText);

    const seenPeriodLabels = new Set<string>();
    const periodCols: Array<{ col: number; label: string }> = [];
    for (const pc of headerInfo.periodCols) {
      const normP = pc.label.toUpperCase();
      if (seenPeriodLabels.has(normP)) {
        warnings.push(`Sheet "${sheet.name}" has duplicate period column "${pc.label}" — keeping first occurrence.`);
        continue;
      }
      seenPeriodLabels.add(normP);
      periodCols.push(pc);
    }

    const matchedRows: Array<{ row: number; label: string; key: ReitKey; sectionMoneyScale?: number }> = [];
    const distinctKeys = new Set<ReitKey>();
    let activeSection: ActiveReitSection = undefined;
    let activeSectionMoneyScale: number | undefined = undefined;
    let consecutiveBlanks = 0;

    for (let r = headerInfo.headerRow + 1; r < sheet.rowCount; r++) {
      const lblCell = sheet.cells.get(`${colIdxToLetters(headerInfo.labelCol)}${r + 1}`);
      const lbl = lblCell ? String(lblCell.evaluatedValue ?? lblCell.cachedValue ?? "").trim() : "";
      if (!lbl) {
        consecutiveBlanks++;
        if (consecutiveBlanks >= 2) {
          activeSection = undefined;
          activeSectionMoneyScale = undefined;
        }
        continue;
      }
      consecutiveBlanks = 0;

      const rowHasNumericData = periodCols.some((pc) => {
        const c = sheet.cells.get(`${colIdxToLetters(pc.col)}${r + 1}`);
        return cellNumericValue(c) !== null || cellErrorCode(c) !== null;
      });
      if (!rowHasNumericData) {
        if (/\b(?:affo|fad|cad|adjusted\s+funds)\b/i.test(lbl)) activeSection = "AFFO";
        else if (/\b(?:nareit|ffo|funds\s+from\s+operations|epra\s+earnings)\b/i.test(lbl)) activeSection = "FFO";
        else if (/\b(?:same[\s-]*(?:store|property)|net\s+operating\s+income|\bnoi\b)\b/i.test(lbl)) activeSection = "NOI";
        else if (/\b(?:net\s+asset\s+value|\bnav\b|cap\s+rate|valuation)\b/i.test(lbl)) activeSection = "NAV";
        else if (/\b(?:debt\s+yield|\bdscr\b|\bltv\b|debt\s+metrics|credit\s+metrics)\b/i.test(lbl)) activeSection = "DEBT";
        const secScale = inferMoneyScaleFromText(lbl);
        if (secScale !== 1) activeSectionMoneyScale = secScale;
        // RT53-23: Text-only section headings do NOT enter matchedRows / distinctKeys!
        continue;
      }

      const key = classifyReitRow(lbl, activeSection);
      if (key) {
        if (key === "NAREIT_FFO" || key === "CORE_FFO") activeSection = "FFO";
        else if (key === "AFFO") activeSection = "AFFO";
        else if (key === "NOI" || key === "SS_NOI") activeSection = "NOI";
        else if (key === "NAV" || key === "IMPLIED_GAV") activeSection = "NAV";
        else if (key === "DEBT_YIELD" || key === "DSCR") activeSection = "DEBT";
        matchedRows.push({ row: r, label: lbl, key, sectionMoneyScale: activeSectionMoneyScale });
        distinctKeys.add(key);
      }
    }

    const minKeys = sheetContext ? 2 : 3;
    const hasCoreAnchor =
      distinctKeys.has("NAREIT_FFO") ||
      distinctKeys.has("CORE_FFO") ||
      distinctKeys.has("AFFO") ||
      distinctKeys.has("NOI") ||
      distinctKeys.has("SS_NOI") ||
      distinctKeys.has("IMPLIED_GAV") ||
      distinctKeys.has("NAV") ||
      distinctKeys.has("DEBT_YIELD") ||
      distinctKeys.has("DSCR");
    if (distinctKeys.size < minKeys || !hasCoreAnchor) continue;

    anySheetMatched = true;
    const sheetMoneyScale = inferMoneyScaleFromText(bannerText);
    const bannerShareScale = inferBannerShareScale(bannerText);
    const effectiveMaxMoneyScale = Math.max(sheetMoneyScale, ...matchedRows.map((mr) => mr.sectionMoneyScale ?? 1));
    const sheetCurrency = opts?.currency?.toUpperCase() ?? detectCurrencyFromText(bannerText) ?? wbCurrency;
    seenCurrencies.add(sheetCurrency);
    if (!primaryCurrency) primaryCurrency = sheetCurrency;
    if (!primarySheetName) primarySheetName = sheet.name;

    const sheetEpra = isEpraIfrsContext(bannerText);
    const sheetNareit = isNareitGaapContext(bannerText);
    if (sheetEpra && !sheetNareit) hasAnyEpra = true;
    else if (sheetEpra && sheetNareit) {
      hasAnyEpra = true;
      hasAnyNareit = true;
    } else {
      hasAnyNareit = true;
    }
    const stdTag = sheetEpra && !sheetNareit ? "EPRA / IAS 40" : "NAREIT";

    const moneyTol = safeMat !== undefined ? safeMat : Math.max(0.01 * effectiveMaxMoneyScale, 1);
    const tolMoney = (exp: number, act: number) => Math.max(moneyTol, 1e-9 * Math.max(1, effectiveMaxMoneyScale, Math.abs(exp), Math.abs(act)));
    const tolPerShare = safeMat === 0 ? 1e-6 : 0.015; // $0.015/sh rounding tolerance for 2-decimal FFO/AFFO/NAV per share
    const tolPct = safeMat === 0 ? 1e-6 : 0.0015; // 15 bps tolerance for 1-decimal percentage display
    const tolRatio = safeMat === 0 ? 1e-6 : 0.015; // 0.015x tolerance for 2-decimal DSCR
    const zeroCcy = fmtCurrency(0, sheetCurrency);

    const periodSnapshots: Array<{ period: string; colIdx: number; m: Map<ReitKey, ExtractedCell>; errKeys: Set<ReitKey> }> = [];
    for (let pcIdx = 0; pcIdx < periodCols.length; pcIdx++) {
      const pc = periodCols[pcIdx]!;
      const period = pc.label;
      const colLet = colIdxToLetters(pc.col);
      const m = new Map<ReitKey, ExtractedCell>();
      const errKeys = new Set<ReitKey>();

      for (const mr of matchedRows) {
        const addr = `${colLet}${mr.row + 1}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const err = cellErrorCode(cell);
        if (err) {
          errKeys.add(mr.key);
          pushCheck({
            kind: "REIT_EVAL_ERROR",
            accountKey: `${mr.key}_ERR`,
            sheet: sheet.name,
            period,
            title: `Formula Error (${err}) on ${mr.label} (${period})`,
            status: "FAIL",
            severity: "RED",
            formattedExpected: "Finite numeric value",
            formattedActual: err,
            detail: `Cell ${sheet.name}!${addr} (${mr.label}) evaluated to ${err} — halts affected REIT FFO/NOI/NAV checks.`,
            refs: [{ sheet: sheet.name, address: addr, label: mr.label }],
          });
          continue;
        }
        const isPct = PCT_KEYS.has(mr.key);
        const rawNum = cellNumericValue(cell, isPct, UNBOUNDED_PCT_KEYS.has(mr.key));
        if (rawNum === null) continue;
        let val: number;
        if (isPct || UNIT_RATIO_KEYS.has(mr.key)) {
          val = rawNum;
        } else if (SHARE_KEYS.has(mr.key)) {
          val = rawNum * inferShareScaleFromText(mr.label, bannerShareScale ?? mr.sectionMoneyScale ?? sheetMoneyScale, rawNum);
        } else {
          const localScale = inferMoneyScaleFromText(mr.label);
          val = rawNum * (localScale !== 1 ? localScale : mr.sectionMoneyScale ?? sheetMoneyScale);
        }
        if (m.has(mr.key)) {
          // RT53-06: Prefer explicit "attributable/available to common" over bare consolidated "Net income"!
          if (
            mr.key === "NET_INCOME_COMMON" &&
            /\b(?:common|available\s+to\s+common)\b/i.test(mr.label) &&
            !/\b(?:common|available\s+to\s+common)\b/i.test(m.get(mr.key)!.label)
          ) {
            m.set(mr.key, {
              value: val,
              rawValue: rawNum,
              label: mr.label,
              ref: { sheet: sheet.name, address: addr, label: mr.label },
            });
            continue;
          }
          warnings.push(`Sheet "${sheet.name}" (${period}) has duplicate row matching ${mr.key} ("${mr.label}") — keeping first occurrence.`);
          continue;
        }
        m.set(mr.key, {
          value: val,
          rawValue: rawNum,
          label: mr.label,
          ref: { sheet: sheet.name, address: addr, label: mr.label },
        });
      }
      periodSnapshots.push({ period, colIdx: pcIdx, m, errKeys });
    }

    // Infer bare-date spacing across periods on this sheet
    const dateMonthVals = periodSnapshots
      .map((s) => parseReitPeriodOrder(s.period)?.dateMonthIndex)
      .filter((v): v is number => v !== undefined)
      .sort((a, b) => a - b);
    let inferredDateStepMonths = 12;
    if (dateMonthVals.length >= 2) {
      let minPosDiff = Infinity;
      for (let i = 1; i < dateMonthVals.length; i++) {
        const diff = dateMonthVals[i]! - dateMonthVals[i - 1]!;
        if (diff > 0 && diff < minPosDiff) minPosDiff = diff;
      }
      if (minPosDiff === 1 || minPosDiff === 3 || minPosDiff === 6 || minPosDiff === 12) {
        inferredDateStepMonths = minPosDiff;
      }
    }
    const resolvePeriod = (label: string): ParsedReitPeriod | null => {
      const p = parseReitPeriodOrder(label);
      if (!p) return null;
      if (p.granularity === "DATE_AUTO" && p.dateMonthIndex !== undefined) {
        if (inferredDateStepMonths === 3) return { granularity: "QUARTER", seq: Math.floor(p.dateMonthIndex / 3), endSortKey: p.endSortKey, periodsPerYear: 4 };
        if (inferredDateStepMonths === 6) return { granularity: "HALF", seq: Math.floor(p.dateMonthIndex / 6), endSortKey: p.endSortKey, periodsPerYear: 2 };
        if (inferredDateStepMonths === 1) return { granularity: "MONTH", seq: p.dateMonthIndex, endSortKey: p.endSortKey, periodsPerYear: 12 };
        return { granularity: `YEAR_M${p.dateMonthIndex % 12}`, seq: Math.floor(p.dateMonthIndex / 12), endSortKey: p.endSortKey, periodsPerYear: 1 };
      }
      return p;
    };

    // RT53-03: YoY Same-Store NOI Growth compares same quarter/half/month one year prior (`seq - periodsPerYear`)!
    const snapByGranSeq = new Map<string, (typeof periodSnapshots)[number]>();
    for (const snap of periodSnapshots) {
      const p = resolvePeriod(snap.period);
      if (p) snapByGranSeq.set(`${p.granularity}:${p.seq}`, snap);
    }
    const prevSsNoiByPeriod = new Map<string, { period: string; val: number; ref: ReitCellRef }>();
    for (const cur of periodSnapshots) {
      const cp = resolvePeriod(cur.period);
      if (!cp) continue;
      const yoyStep = Math.round(cp.periodsPerYear);
      const yoyPrev = snapByGranSeq.get(`${cp.granularity}:${cp.seq - yoyStep}`);
      if (yoyPrev) {
        const pSs = yoyPrev.m.get("SS_NOI");
        if (pSs && !yoyPrev.errKeys.has("SS_NOI")) {
          prevSsNoiByPeriod.set(cur.period, { period: yoyPrev.period, val: pSs.value, ref: pSs.ref });
        }
      }
    }

    for (const { period, m, errKeys } of periodSnapshots) {
      if (m.size === 0 && errKeys.size === 0) continue;
      const hasErr = (...keys: ReitKey[]) => keys.some((k) => errKeys.has(k));
      const pMeta = resolvePeriod(period);
      const ppy = pMeta?.periodsPerYear ?? 1;

      const netInc = m.get("NET_INCOME_COMMON");
      const reDa = m.get("RE_DA");
      const reImp = m.get("RE_IMPAIRMENT");
      const gainSale = m.get("GAIN_ON_SALE_RE");
      const lossSale = m.get("LOSS_ON_SALE_RE");
      const jvFfo = m.get("JV_FFO_ADJ");
      const nareitFfo = m.get("NAREIT_FFO");
      const coreAdj = m.get("CORE_FFO_ADJ");
      const coreFfo = m.get("CORE_FFO");
      const nareitFfoPs = m.get("NAREIT_FFO_PER_SHARE");
      const coreFfoPs = m.get("CORE_FFO_PER_SHARE");
      const ffoPs = m.get("FFO_PER_SHARE");

      const slRent = m.get("SL_RENT");
      const stockComp = m.get("STOCK_COMP");
      const leaseIntang = m.get("LEASE_INTANG_AMORT");
      const defFinAmort = m.get("DEF_FIN_AMORT");
      const maintCapex = m.get("MAINT_CAPEX");
      const tenantImp = m.get("TENANT_IMP");
      const leasingComm = m.get("LEASING_COMM");
      const tiLcComb = m.get("TI_LC_COMBINED");
      const recCapexTiLc = m.get("RECURRING_CAPEX_TI_LC");
      const affo = m.get("AFFO");
      const affoPs = m.get("AFFO_PER_SHARE");
      const divPaid = m.get("DIVIDENDS_PAID");
      const divPs = m.get("DIVIDENDS_PER_SHARE");
      const payoutRatio = m.get("AFFO_PAYOUT_RATIO");

      const rentalRev = m.get("RENTAL_REV");
      const propOpex = m.get("PROP_OPEX");
      const noi = m.get("NOI");
      const noiIsAnn = noi ? /\b(?:annualized|run[\s-]*rate|annual|ltm|ttm)\b/i.test(noi.label) : false;
      const noiMargin = m.get("NOI_MARGIN");
      const ssRev = m.get("SS_REV");
      const ssOpex = m.get("SS_OPEX");
      const ssNoi = m.get("SS_NOI");
      const ssNoiGrowth = m.get("SS_NOI_GROWTH");

      const capRate = m.get("IMPLIED_CAP_RATE");
      const gav = m.get("IMPLIED_GAV");
      const cashOther = m.get("CASH_OTHER_ASSETS");
      const cashEq = m.get("CASH_EQ");
      const otherAssets = m.get("OTHER_ASSETS");
      const totalDebt = m.get("TOTAL_DEBT");
      const netDebt = m.get("NET_DEBT");
      const prefOther = m.get("PREF_OTHER_LIAB");
      const prefEq = m.get("PREF_EQUITY");
      const otherLiab = m.get("OTHER_LIAB");
      const nav = m.get("NAV");
      const shares = m.get("DILUTED_SHARES");
      const navPs = m.get("NAV_PER_SHARE");

      const intExp = m.get("INTEREST_EXP");
      const prinAmort = m.get("PRINCIPAL_AMORT");
      const totDebtSvc = m.get("TOTAL_DEBT_SERVICE");
      const debtSvcIsAnn = totDebtSvc ? /\b(?:annualized|run[\s-]*rate|annual|ltm|ttm)\b/i.test(totDebtSvc.label) : false;
      const debtYield = m.get("DEBT_YIELD");
      const ltv = m.get("LTV");
      const dscr = m.get("DSCR");
      const occupancy = m.get("OCCUPANCY");
      const walt = m.get("WALT_YEARS");
      const rollover = m.get("LEASE_ROLLOVER");

      const effCashOther =
        cashOther !== undefined ? cashOther.value : cashEq !== undefined || otherAssets !== undefined ? (cashEq?.value ?? 0) + (otherAssets?.value ?? 0) : undefined;
      const effPrefOther =
        prefOther !== undefined
          ? Math.abs(prefOther.value)
          : prefEq !== undefined || otherLiab !== undefined
            ? Math.abs(prefEq?.value ?? 0) + Math.abs(otherLiab?.value ?? 0)
            : undefined;
      const effDebtForSched = totalDebt?.value ?? netDebt?.value;

      schedule.push({
        sheet: sheet.name,
        currency: sheetCurrency,
        period,
        periodIndex: schedule.length,
        periodsPerYear: ppy,
        netIncomeCommon: netInc?.value,
        realEstateDa: reDa?.value,
        realEstateImpairment: reImp?.value,
        gainOnSaleRe: gainSale?.value,
        lossOnSaleRe: lossSale?.value,
        jvFfoAdj: jvFfo?.value,
        nareitFfo: nareitFfo?.value,
        coreFfoAdj: coreAdj?.value,
        coreFfo: coreFfo?.value,
        ffoPerShare: coreFfoPs?.value ?? ffoPs?.value ?? nareitFfoPs?.value,
        straightLineRent: slRent?.value,
        nonCashStockComp: stockComp?.value,
        aboveBelowLeaseAmort: leaseIntang?.value,
        deferredFinAmort: defFinAmort?.value,
        maintCapex: maintCapex?.value ?? recCapexTiLc?.value,
        tenantImprovements: tenantImp?.value ?? tiLcComb?.value,
        leasingCommissions: leasingComm?.value,
        affo: affo?.value,
        affoPerShare: affoPs?.value,
        dividendsPaid: divPaid?.value,
        dividendsPerShare: divPs?.value,
        affoPayoutRatio: payoutRatio?.value,
        rentalRevenue: rentalRev?.value,
        propertyOpex: propOpex?.value,
        noi: noi?.value,
        noiIsAnnualized: noiIsAnn,
        noiMargin: noiMargin?.value,
        sameStoreRevenue: ssRev?.value,
        sameStoreOpex: ssOpex?.value,
        sameStoreNoi: ssNoi?.value,
        sameStoreNoiGrowth: ssNoiGrowth?.value,
        impliedCapRate: capRate?.value,
        impliedGav: gav?.value,
        cashAndOtherAssets: effCashOther,
        totalDebt: effDebtForSched,
        preferredAndOtherLiab: effPrefOther,
        nav: nav?.value,
        dilutedShares: shares?.value,
        navPerShare: navPs?.value,
        interestExpense: intExp?.value,
        principalAmort: prinAmort?.value,
        totalDebtService: totDebtSvc?.value,
        debtServiceIsAnnualized: debtSvcIsAnn,
        debtYield: debtYield?.value,
        ltv: ltv?.value,
        dscr: dscr?.value,
        occupancy: occupancy?.value,
        waltYears: walt?.value,
        nearTermRollover: rollover?.value,
        refs: Array.from(m.values()).map((v) => v.ref),
      });

      // Domain-Bound Guards
      if (!hasErr("DILUTED_SHARES") && shares && shares.value <= 0) {
        pushCheck({
          kind: "REIT_FFO_PROOF",
          accountKey: "DILUTED_SHARES_DOMAIN",
          sheet: sheet.name,
          period,
          title: `Invalid Non-Positive Diluted Shares (${period})`,
          status: "FAIL",
          severity: "RED",
          formattedExpected: "> 0 shares",
          formattedActual: String(shares.value),
          detail: `Diluted Shares must be strictly positive.`,
          refs: [shares.ref],
        });
      }
      if (!hasErr("IMPLIED_CAP_RATE") && capRate && (capRate.value <= 0 || capRate.value > 0.5)) {
        pushCheck({
          kind: "REIT_NAV_VALUATION_PROOF",
          accountKey: "IMPLIED_CAP_RATE_DOMAIN",
          sheet: sheet.name,
          period,
          title: `Invalid Implied Cap Rate (${fmtPct(capRate.value)}) (${period})`,
          status: "FAIL",
          severity: "RED",
          formattedExpected: "(0.00%, 50.00%]",
          formattedActual: fmtPct(capRate.value),
          detail: `Implied Cap Rate (${fmtPct(capRate.value)}) is outside valid commercial real estate bounds.`,
          refs: [capRate.ref],
        });
      }
      if (!hasErr("TOTAL_DEBT") && totalDebt && totalDebt.value < -1e-6) {
        pushCheck({
          kind: "REIT_CRE_DEBT_PROOF",
          accountKey: "TOTAL_DEBT_DOMAIN",
          sheet: sheet.name,
          period,
          title: `Invalid Negative Total Debt (${period})`,
          status: "FAIL",
          severity: "RED",
          formattedExpected: `>= ${zeroCcy}`,
          formattedActual: fmtCurrency(totalDebt.value, sheetCurrency),
          detail: `Total Debt cannot be negative.`,
          refs: [totalDebt.ref],
        });
      }
      if (!hasErr("OCCUPANCY") && occupancy && (occupancy.value < -1e-6 || occupancy.value > 1.0001)) {
        pushCheck({
          kind: "REIT_RISK_WATCH",
          accountKey: "OCCUPANCY_DOMAIN",
          sheet: sheet.name,
          period,
          title: `Invalid Portfolio Occupancy (${fmtPct(occupancy.value)}) (${period})`,
          status: "FAIL",
          severity: "RED",
          formattedExpected: "[0.00%, 100.00%]",
          formattedActual: fmtPct(occupancy.value),
          detail: `Portfolio Occupancy (${fmtPct(occupancy.value)}) must be between 0% and 100%.`,
          refs: [occupancy.ref],
        });
      }
      if (!hasErr("WALT_YEARS") && walt && walt.value < -1e-6) {
        pushCheck({
          kind: "REIT_RISK_WATCH",
          accountKey: "WALT_DOMAIN",
          sheet: sheet.name,
          period,
          title: `Invalid Negative WALT (${walt.value.toFixed(1)} yrs) (${period})`,
          status: "FAIL",
          severity: "RED",
          formattedExpected: ">= 0.0 years",
          formattedActual: `${walt.value.toFixed(1)} years`,
          detail: `Weighted-Average Lease Term (WALT) cannot be negative.`,
          refs: [walt.ref],
        });
      }
      if (!hasErr("LEASE_ROLLOVER") && rollover && (rollover.value < -1e-6 || rollover.value > 1.0001)) {
        pushCheck({
          kind: "REIT_RISK_WATCH",
          accountKey: "LEASE_ROLLOVER_DOMAIN",
          sheet: sheet.name,
          period,
          title: `Invalid Lease Rollover Percentage (${fmtPct(rollover.value)}) (${period})`,
          status: "FAIL",
          severity: "RED",
          formattedExpected: "[0.00%, 100.00%]",
          formattedActual: fmtPct(rollover.value),
          detail: `Near-Term Lease Rollover (${fmtPct(rollover.value)}) must be between 0% and 100%.`,
          refs: [rollover.ref],
        });
      }

      // ── CHECK 1A: NAREIT FFO Reconciliation Proof (RT53-07: preserve sign on combined Gain (loss) on sale!) ──
      if (
        !hasErr("NET_INCOME_COMMON", "RE_DA", "RE_IMPAIRMENT", "GAIN_ON_SALE_RE", "LOSS_ON_SALE_RE", "JV_FFO_ADJ", "NAREIT_FFO") &&
        netInc &&
        nareitFfo &&
        (reDa || reImp || gainSale || lossSale || jvFfo)
      ) {
        hasFfoBridge = true;
        const gainIsCombined = gainSale ? /\bloss(?:es)?\b/i.test(gainSale.label) : false;
        const lossIsCombined = lossSale ? /\bgains?\b/i.test(lossSale.label) : false;
        const gainAdj = gainSale ? (gainIsCombined ? -gainSale.value : -Math.abs(gainSale.value)) : 0;
        const lossAdj = lossSale ? (lossIsCombined ? lossSale.value : Math.abs(lossSale.value)) : 0;
        const expFfo =
          netInc.value +
          Math.abs(reDa?.value ?? 0) +
          Math.abs(reImp?.value ?? 0) +
          gainAdj +
          lossAdj +
          (jvFfo?.value ?? 0);
        const ok = Math.abs(nareitFfo.value - expFfo) <= tolMoney(expFfo, nareitFfo.value);
        pushCheck({
          kind: "REIT_FFO_PROOF",
          accountKey: "REIT_NAREIT_FFO_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `${stdTag} FFO Reconciliation Proof (${period})` : `${stdTag} FFO Reconciliation Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expFfo,
          actualValue: nareitFfo.value,
          formattedExpected: fmtCurrency(expFfo, sheetCurrency),
          formattedActual: fmtCurrency(nareitFfo.value, sheetCurrency),
          detail: ok
            ? `Net Income (${fmtCurrency(netInc.value, sheetCurrency)}) + RE D&A & Impairment − Gain on Sale ties to ${stdTag} FFO (${fmtCurrency(nareitFfo.value, sheetCurrency)}).`
            : `Expected ${stdTag} FFO ${fmtCurrency(expFfo, sheetCurrency)}, but schedule reports ${fmtCurrency(nareitFfo.value, sheetCurrency)}.`,
          refs: [netInc.ref, reDa?.ref, reImp?.ref, gainSale?.ref, lossSale?.ref, jvFfo?.ref, nareitFfo.ref].filter((x): x is ReitCellRef => Boolean(x)),
        });
      }

      // ── CHECK 1B: Core FFO Bridge (when Core FFO & Core Adj present) ──
      if (!hasErr("NAREIT_FFO", "CORE_FFO_ADJ", "CORE_FFO") && nareitFfo && coreAdj && coreFfo) {
        hasFfoBridge = true;
        const expCore = nareitFfo.value + coreAdj.value;
        const ok = Math.abs(coreFfo.value - expCore) <= tolMoney(expCore, coreFfo.value);
        pushCheck({
          kind: "REIT_FFO_PROOF",
          accountKey: "REIT_CORE_FFO_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Core FFO Reconciliation Proof (${period})` : `Core FFO Reconciliation Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expCore,
          actualValue: coreFfo.value,
          formattedExpected: fmtCurrency(expCore, sheetCurrency),
          formattedActual: fmtCurrency(coreFfo.value, sheetCurrency),
          detail: ok
            ? `NAREIT FFO (${fmtCurrency(nareitFfo.value, sheetCurrency)}) + Core Adjustments (${fmtCurrency(coreAdj.value, sheetCurrency)}) ties to Core FFO (${fmtCurrency(coreFfo.value, sheetCurrency)}).`
            : `Expected Core FFO ${fmtCurrency(expCore, sheetCurrency)}, but schedule reports ${fmtCurrency(coreFfo.value, sheetCurrency)}.`,
          refs: [nareitFfo.ref, coreAdj.ref, coreFfo.ref],
        });
      }

      // ── CHECK 1C: FFO per Diluted Share Proofs (RT53-04 & RT53-10: separate NAREIT vs Core FFO/sh + halt on CORE_FFO error!) ──
      const primaryFfo = coreFfo ?? nareitFfo;
      const primaryFfoErr = hasErr("CORE_FFO") || (!coreFfo && hasErr("NAREIT_FFO"));
      if (!hasErr("NAREIT_FFO", "DILUTED_SHARES", "NAREIT_FFO_PER_SHARE") && nareitFfo && shares && shares.value > 0 && nareitFfoPs) {
        hasFfoBridge = true;
        const expPs = nareitFfo.value / shares.value;
        const ok = Math.abs(nareitFfoPs.value - expPs) <= tolPerShare;
        pushCheck({
          kind: "REIT_FFO_PROOF",
          accountKey: "REIT_NAREIT_FFO_PER_SHARE_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `${stdTag} FFO per Diluted Share Proof (${period})` : `${stdTag} FFO per Diluted Share Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expPs,
          actualValue: nareitFfoPs.value,
          formattedExpected: fmtPerShare(expPs, sheetCurrency),
          formattedActual: fmtPerShare(nareitFfoPs.value, sheetCurrency),
          detail: ok
            ? `${stdTag} FFO (${fmtCurrency(nareitFfo.value, sheetCurrency)}) ÷ Diluted Shares ties to ${fmtPerShare(nareitFfoPs.value, sheetCurrency)}.`
            : `Expected ${stdTag} FFO/share ${fmtPerShare(expPs, sheetCurrency)}, but schedule reports ${fmtPerShare(nareitFfoPs.value, sheetCurrency)}.`,
          refs: [nareitFfo.ref, shares.ref, nareitFfoPs.ref],
        });
      }
      if (!hasErr("CORE_FFO", "DILUTED_SHARES", "CORE_FFO_PER_SHARE") && coreFfo && shares && shares.value > 0 && coreFfoPs) {
        hasFfoBridge = true;
        const expPs = coreFfo.value / shares.value;
        const ok = Math.abs(coreFfoPs.value - expPs) <= tolPerShare;
        pushCheck({
          kind: "REIT_FFO_PROOF",
          accountKey: "REIT_CORE_FFO_PER_SHARE_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Core FFO per Diluted Share Proof (${period})` : `Core FFO per Diluted Share Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expPs,
          actualValue: coreFfoPs.value,
          formattedExpected: fmtPerShare(expPs, sheetCurrency),
          formattedActual: fmtPerShare(coreFfoPs.value, sheetCurrency),
          detail: ok
            ? `Core FFO (${fmtCurrency(coreFfo.value, sheetCurrency)}) ÷ Diluted Shares ties to ${fmtPerShare(coreFfoPs.value, sheetCurrency)}.`
            : `Expected Core FFO/share ${fmtPerShare(expPs, sheetCurrency)}, but schedule reports ${fmtPerShare(coreFfoPs.value, sheetCurrency)}.`,
          refs: [coreFfo.ref, shares.ref, coreFfoPs.ref],
        });
      }
      if (!primaryFfoErr && !hasErr("DILUTED_SHARES", "FFO_PER_SHARE") && primaryFfo && shares && shares.value > 0 && ffoPs) {
        hasFfoBridge = true;
        const expPs = primaryFfo.value / shares.value;
        const ok = Math.abs(ffoPs.value - expPs) <= tolPerShare;
        pushCheck({
          kind: "REIT_FFO_PROOF",
          accountKey: "REIT_FFO_PER_SHARE_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `FFO per Diluted Share Proof (${period})` : `FFO per Diluted Share Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expPs,
          actualValue: ffoPs.value,
          formattedExpected: fmtPerShare(expPs, sheetCurrency),
          formattedActual: fmtPerShare(ffoPs.value, sheetCurrency),
          detail: ok
            ? `FFO (${fmtCurrency(primaryFfo.value, sheetCurrency)}) ÷ Diluted Shares ties to ${fmtPerShare(ffoPs.value, sheetCurrency)}.`
            : `Expected FFO/share ${fmtPerShare(expPs, sheetCurrency)}, but schedule reports ${fmtPerShare(ffoPs.value, sheetCurrency)}.`,
          refs: [primaryFfo.ref, shares.ref, ffoPs.ref],
        });
      }

      // ── CHECK 2A: AFFO / FAD Bridge Proof (RT53-12 & RT53-15: straight-line burn-off + combined TI/LC & Recurring CapEx/TI/LC!) ──
      if (
        !primaryFfoErr &&
        !hasErr("SL_RENT", "STOCK_COMP", "LEASE_INTANG_AMORT", "DEF_FIN_AMORT", "MAINT_CAPEX", "TENANT_IMP", "LEASING_COMM", "TI_LC_COMBINED", "RECURRING_CAPEX_TI_LC", "AFFO") &&
        primaryFfo &&
        affo &&
        (slRent || stockComp || leaseIntang || defFinAmort || maintCapex || tenantImp || leasingComm || tiLcComb || recCapexTiLc)
      ) {
        hasAffoBridge = true;
        const capexTiLcOutflow = recCapexTiLc
          ? Math.abs(recCapexTiLc.value)
          : Math.abs(maintCapex?.value ?? 0) + (tiLcComb ? Math.abs(tiLcComb.value) : Math.abs(tenantImp?.value ?? 0) + Math.abs(leasingComm?.value ?? 0));
        const baseNonSl =
          primaryFfo.value +
          Math.abs(stockComp?.value ?? 0) +
          (leaseIntang?.value ?? 0) +
          Math.abs(defFinAmort?.value ?? 0) -
          capexTiLcOutflow;
        const slIsAddBack = slRent ? /\b(?:burn[\s-]*off|add[\s-]*back|cash\s*>\s*gaap)\b/i.test(slRent.label) : false;
        const expAffo = slRent
          ? slIsAddBack
            ? baseNonSl + slRent.value
            : baseNonSl - Math.abs(slRent.value)
          : baseNonSl;
        const ok = Math.abs(affo.value - expAffo) <= tolMoney(expAffo, affo.value);
        pushCheck({
          kind: "REIT_AFFO_PROOF",
          accountKey: "REIT_AFFO_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `AFFO / FAD Bridge Proof (${period})` : `AFFO / FAD Bridge Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expAffo,
          actualValue: affo.value,
          formattedExpected: fmtCurrency(expAffo, sheetCurrency),
          formattedActual: fmtCurrency(affo.value, sheetCurrency),
          detail: ok
            ? `FFO (${fmtCurrency(primaryFfo.value, sheetCurrency)}) ± Non-Cash Adjustments − Maint CapEx / TIs / LCs ties to AFFO (${fmtCurrency(affo.value, sheetCurrency)}).`
            : `Expected AFFO ${fmtCurrency(expAffo, sheetCurrency)}, but schedule reports ${fmtCurrency(affo.value, sheetCurrency)}.`,
          refs: [primaryFfo.ref, slRent?.ref, stockComp?.ref, leaseIntang?.ref, defFinAmort?.ref, maintCapex?.ref, tenantImp?.ref, leasingComm?.ref, tiLcComb?.ref, recCapexTiLc?.ref, affo.ref].filter(
            (x): x is ReitCellRef => Boolean(x),
          ),
        });
      }

      // ── CHECK 2B: AFFO per Diluted Share & AFFO Payout Ratio Proofs ──
      if (!hasErr("AFFO", "DILUTED_SHARES", "AFFO_PER_SHARE") && affo && shares && shares.value > 0 && affoPs) {
        hasAffoBridge = true;
        const expAffoPs = affo.value / shares.value;
        const ok = Math.abs(affoPs.value - expAffoPs) <= tolPerShare;
        pushCheck({
          kind: "REIT_AFFO_PROOF",
          accountKey: "REIT_AFFO_PER_SHARE_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `AFFO per Diluted Share Proof (${period})` : `AFFO per Diluted Share Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expAffoPs,
          actualValue: affoPs.value,
          formattedExpected: fmtPerShare(expAffoPs, sheetCurrency),
          formattedActual: fmtPerShare(affoPs.value, sheetCurrency),
          detail: ok
            ? `AFFO (${fmtCurrency(affo.value, sheetCurrency)}) ÷ Diluted Shares ties to ${fmtPerShare(affoPs.value, sheetCurrency)}.`
            : `Expected AFFO/share ${fmtPerShare(expAffoPs, sheetCurrency)}, but schedule reports ${fmtPerShare(affoPs.value, sheetCurrency)}.`,
          refs: [affo.ref, shares.ref, affoPs.ref],
        });
      }
      const computedPayout =
        !hasErr("DIVIDENDS_PAID", "AFFO") && divPaid && affo && affo.value > moneyTol
          ? Math.abs(divPaid.value) / affo.value
          : !hasErr("DIVIDENDS_PER_SHARE", "AFFO_PER_SHARE") && divPs && affoPs && affoPs.value > 1e-6
            ? Math.abs(divPs.value) / affoPs.value
            : undefined;
      if (!hasErr("AFFO_PAYOUT_RATIO") && payoutRatio && computedPayout !== undefined) {
        hasAffoBridge = true;
        const ok = Math.abs(payoutRatio.value - computedPayout) <= tolPct;
        pushCheck({
          kind: "REIT_AFFO_PROOF",
          accountKey: "REIT_AFFO_PAYOUT_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `AFFO Dividend Payout Ratio Proof (${period})` : `AFFO Dividend Payout Ratio Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: computedPayout,
          actualValue: payoutRatio.value,
          formattedExpected: fmtPct(computedPayout),
          formattedActual: fmtPct(payoutRatio.value),
          detail: ok
            ? `Dividends ÷ AFFO ties to AFFO Payout Ratio (${fmtPct(payoutRatio.value)}).`
            : `Expected AFFO Payout Ratio ${fmtPct(computedPayout)}, but schedule reports ${fmtPct(payoutRatio.value)}.`,
          refs: [divPaid?.ref, affo?.ref, divPs?.ref, affoPs?.ref, payoutRatio.ref].filter((x): x is ReitCellRef => Boolean(x)),
        });
      }

      // ── CHECK 3: Property NOI, NOI Margin, Same-Store NOI & YoY SS-NOI Growth Proofs ──
      if (!hasErr("RENTAL_REV", "PROP_OPEX", "NOI") && rentalRev && propOpex && noi) {
        hasNoiSchedule = true;
        const expNoi = rentalRev.value - Math.abs(propOpex.value);
        const ok = Math.abs(noi.value - expNoi) <= tolMoney(expNoi, noi.value);
        pushCheck({
          kind: "REIT_NOI_PROOF",
          accountKey: "REIT_NOI_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Net Operating Income (NOI) Proof (${period})` : `Net Operating Income (NOI) Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expNoi,
          actualValue: noi.value,
          formattedExpected: fmtCurrency(expNoi, sheetCurrency),
          formattedActual: fmtCurrency(noi.value, sheetCurrency),
          detail: ok
            ? `Rental Revenue (${fmtCurrency(rentalRev.value, sheetCurrency)}) − Property OpEx (${fmtCurrency(Math.abs(propOpex.value), sheetCurrency)}) ties to NOI (${fmtCurrency(noi.value, sheetCurrency)}).`
            : `Expected NOI ${fmtCurrency(expNoi, sheetCurrency)}, but schedule reports ${fmtCurrency(noi.value, sheetCurrency)}.`,
          refs: [rentalRev.ref, propOpex.ref, noi.ref],
        });
      }
      if (!hasErr("NOI", "RENTAL_REV", "NOI_MARGIN") && noi && rentalRev && rentalRev.value > moneyTol && noiMargin) {
        hasNoiSchedule = true;
        const expMargin = noi.value / rentalRev.value;
        const ok = Math.abs(noiMargin.value - expMargin) <= tolPct;
        pushCheck({
          kind: "REIT_NOI_PROOF",
          accountKey: "REIT_NOI_MARGIN_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `NOI Margin Proof (${period})` : `NOI Margin Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expMargin,
          actualValue: noiMargin.value,
          formattedExpected: fmtPct(expMargin),
          formattedActual: fmtPct(noiMargin.value),
          detail: ok
            ? `NOI (${fmtCurrency(noi.value, sheetCurrency)}) ÷ Rental Revenue (${fmtCurrency(rentalRev.value, sheetCurrency)}) ties to NOI Margin (${fmtPct(noiMargin.value)}).`
            : `Expected NOI Margin ${fmtPct(expMargin)}, but schedule reports ${fmtPct(noiMargin.value)}.`,
          refs: [noi.ref, rentalRev.ref, noiMargin.ref],
        });
      }
      if (!hasErr("SS_REV", "SS_OPEX", "SS_NOI") && ssRev && ssOpex && ssNoi) {
        hasNoiSchedule = true;
        const expSs = ssRev.value - Math.abs(ssOpex.value);
        const ok = Math.abs(ssNoi.value - expSs) <= tolMoney(expSs, ssNoi.value);
        pushCheck({
          kind: "REIT_NOI_PROOF",
          accountKey: "REIT_SS_NOI_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Same-Store NOI Proof (${period})` : `Same-Store NOI Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expSs,
          actualValue: ssNoi.value,
          formattedExpected: fmtCurrency(expSs, sheetCurrency),
          formattedActual: fmtCurrency(ssNoi.value, sheetCurrency),
          detail: ok
            ? `Same-Store Revenue (${fmtCurrency(ssRev.value, sheetCurrency)}) − Same-Store OpEx (${fmtCurrency(Math.abs(ssOpex.value), sheetCurrency)}) ties to Same-Store NOI (${fmtCurrency(ssNoi.value, sheetCurrency)}).`
            : `Expected Same-Store NOI ${fmtCurrency(expSs, sheetCurrency)}, but schedule reports ${fmtCurrency(ssNoi.value, sheetCurrency)}.`,
          refs: [ssRev.ref, ssOpex.ref, ssNoi.ref],
        });
      }
      const prevSs = prevSsNoiByPeriod.get(period);
      if (prevSs && !hasErr("SS_NOI", "SS_NOI_GROWTH") && ssNoi && ssNoiGrowth && Math.abs(prevSs.val) > moneyTol) {
        hasNoiSchedule = true;
        const expGrowth = (ssNoi.value - prevSs.val) / Math.abs(prevSs.val);
        const ok = Math.abs(ssNoiGrowth.value - expGrowth) <= tolPct;
        pushCheck({
          kind: "REIT_NOI_PROOF",
          accountKey: "REIT_SS_NOI_GROWTH_PROOF",
          sheet: sheet.name,
          period,
          priorPeriod: prevSs.period,
          title: ok ? `Same-Store NOI Growth Proof (${prevSs.period} -> ${period})` : `Same-Store NOI Growth Break (${prevSs.period} -> ${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expGrowth,
          actualValue: ssNoiGrowth.value,
          formattedExpected: fmtPct(expGrowth),
          formattedActual: fmtPct(ssNoiGrowth.value),
          detail: ok
            ? `Same-Store NOI growth from ${prevSs.period} to ${period} ties to ${fmtPct(ssNoiGrowth.value)}.`
            : `Expected Same-Store NOI Growth ${fmtPct(expGrowth)}, but schedule reports ${fmtPct(ssNoiGrowth.value)}.`,
          refs: [prevSs.ref, ssNoi.ref, ssNoiGrowth.ref],
        });
      }

      // ── CHECK 4: Implied Real Estate Valuation (Cap Rate GAV), NAV Bridge & NAV per Share (RT53-05, RT53-08, RT53-13) ──
      const annNoi = noi ? (noiIsAnn ? noi.value : noi.value * ppy) : undefined;
      if (!hasErr("NOI", "IMPLIED_CAP_RATE", "IMPLIED_GAV") && annNoi !== undefined && capRate && capRate.value > 0 && capRate.value <= 0.5 && gav) {
        hasNavValuation = true;
        const expGav = annNoi / capRate.value;
        const ok = Math.abs(gav.value - expGav) <= tolMoney(expGav, gav.value);
        pushCheck({
          kind: "REIT_NAV_VALUATION_PROOF",
          accountKey: "REIT_CAP_RATE_GAV_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Cap Rate Implied Gross Asset Value (GAV) Proof (${period})` : `Cap Rate Implied Gross Asset Value (GAV) Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expGav,
          actualValue: gav.value,
          formattedExpected: fmtCurrency(expGav, sheetCurrency),
          formattedActual: fmtCurrency(gav.value, sheetCurrency),
          detail: ok
            ? `${!noiIsAnn && ppy > 1 ? "Annualized " : ""}NOI (${fmtCurrency(annNoi, sheetCurrency)}) ÷ Implied Cap Rate (${fmtPct(capRate.value)}) ties to GAV (${fmtCurrency(gav.value, sheetCurrency)}).`
            : `Expected Implied GAV ${fmtCurrency(expGav, sheetCurrency)}, but schedule reports ${fmtCurrency(gav.value, sheetCurrency)}.`,
          refs: [noi!.ref, capRate.ref, gav.ref],
        });
      }
      const navCashErr = cashOther ? hasErr("CASH_OTHER_ASSETS") : hasErr("CASH_EQ", "OTHER_ASSETS");
      const navPrefErr = prefOther ? hasErr("PREF_OTHER_LIAB") : hasErr("PREF_EQUITY", "OTHER_LIAB");
      const navDebtErr = totalDebt ? hasErr("TOTAL_DEBT") : hasErr("NET_DEBT");
      if (!hasErr("IMPLIED_GAV", "NAV") && !navCashErr && !navPrefErr && !navDebtErr && gav && nav && (totalDebt || netDebt || effCashOther !== undefined || effPrefOther !== undefined)) {
        hasNavValuation = true;
        // RT53-08: When using Net Debt (Total Debt - Cash), do NOT double-add Cash!
        const expNav = totalDebt
          ? gav.value + (effCashOther ?? 0) - Math.abs(totalDebt.value) - (effPrefOther ?? 0)
          : netDebt
            ? gav.value + (otherAssets?.value ?? 0) - Math.abs(netDebt.value) - (effPrefOther ?? 0)
            : gav.value + (effCashOther ?? 0) - (effPrefOther ?? 0);
        const ok = Math.abs(nav.value - expNav) <= tolMoney(expNav, nav.value);
        pushCheck({
          kind: "REIT_NAV_VALUATION_PROOF",
          accountKey: "REIT_NAV_BRIDGE_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Net Asset Value (NAV) Bridge Proof (${period})` : `Net Asset Value (NAV) Bridge Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expNav,
          actualValue: nav.value,
          formattedExpected: fmtCurrency(expNav, sheetCurrency),
          formattedActual: fmtCurrency(nav.value, sheetCurrency),
          detail: ok
            ? `Implied GAV (${fmtCurrency(gav.value, sheetCurrency)}) + Cash/Other − Debt & Preferred ties to NAV (${fmtCurrency(nav.value, sheetCurrency)}).`
            : `Expected NAV ${fmtCurrency(expNav, sheetCurrency)}, but schedule reports ${fmtCurrency(nav.value, sheetCurrency)}.`,
          refs: [gav.ref, cashOther?.ref, cashEq?.ref, otherAssets?.ref, totalDebt?.ref, netDebt?.ref, prefOther?.ref, prefEq?.ref, otherLiab?.ref, nav.ref].filter((x): x is ReitCellRef => Boolean(x)),
        });
      }
      if (!hasErr("NAV", "DILUTED_SHARES", "NAV_PER_SHARE") && nav && shares && shares.value > 0 && navPs) {
        hasNavValuation = true;
        const expNavPs = nav.value / shares.value;
        const ok = Math.abs(navPs.value - expNavPs) <= tolPerShare;
        pushCheck({
          kind: "REIT_NAV_VALUATION_PROOF",
          accountKey: "REIT_NAV_PER_SHARE_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `NAV per Diluted Share Proof (${period})` : `NAV per Diluted Share Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expNavPs,
          actualValue: navPs.value,
          formattedExpected: fmtPerShare(expNavPs, sheetCurrency),
          formattedActual: fmtPerShare(navPs.value, sheetCurrency),
          detail: ok
            ? `NAV (${fmtCurrency(nav.value, sheetCurrency)}) ÷ Diluted Shares ties to ${fmtPerShare(navPs.value, sheetCurrency)}.`
            : `Expected NAV/share ${fmtPerShare(expNavPs, sheetCurrency)}, but schedule reports ${fmtPerShare(navPs.value, sheetCurrency)}.`,
          refs: [nav.ref, shares.ref, navPs.ref],
        });
      }

      // ── CHECK 5: CRE Credit Metrics (Debt Yield, LTV & DSCR — RT53-05 & RT53-22) ──
      const computedDebtYield =
        !hasErr("NOI", "TOTAL_DEBT") && annNoi !== undefined && totalDebt && totalDebt.value > moneyTol
          ? annNoi / totalDebt.value
          : undefined;
      if (!hasErr("DEBT_YIELD") && debtYield && computedDebtYield !== undefined) {
        hasCreDebt = true;
        const ok = Math.abs(debtYield.value - computedDebtYield) <= tolPct;
        pushCheck({
          kind: "REIT_CRE_DEBT_PROOF",
          accountKey: "REIT_DEBT_YIELD_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `CRE Debt Yield Proof (${period})` : `CRE Debt Yield Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: computedDebtYield,
          actualValue: debtYield.value,
          formattedExpected: fmtPct(computedDebtYield),
          formattedActual: fmtPct(debtYield.value),
          detail: ok
            ? `${!noiIsAnn && ppy > 1 ? "Annualized " : ""}NOI (${fmtCurrency(annNoi!, sheetCurrency)}) ÷ Total Debt (${fmtCurrency(totalDebt!.value, sheetCurrency)}) ties to Debt Yield (${fmtPct(debtYield.value)}).`
            : `Expected Debt Yield ${fmtPct(computedDebtYield)}, but schedule reports ${fmtPct(debtYield.value)}.`,
          refs: [noi!.ref, totalDebt!.ref, debtYield.ref],
        });
      }
      const computedLtv =
        !hasErr("TOTAL_DEBT", "IMPLIED_GAV") && totalDebt && totalDebt.value >= 0 && gav && gav.value > moneyTol
          ? totalDebt.value / gav.value
          : undefined;
      if (!hasErr("LTV") && ltv && computedLtv !== undefined) {
        hasCreDebt = true;
        const ok = Math.abs(ltv.value - computedLtv) <= tolPct;
        pushCheck({
          kind: "REIT_CRE_DEBT_PROOF",
          accountKey: "REIT_LTV_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Loan-to-Value (LTV) Proof (${period})` : `Loan-to-Value (LTV) Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: computedLtv,
          actualValue: ltv.value,
          formattedExpected: fmtPct(computedLtv),
          formattedActual: fmtPct(ltv.value),
          detail: ok
            ? `Total Debt (${fmtCurrency(totalDebt!.value, sheetCurrency)}) ÷ Implied GAV (${fmtCurrency(gav!.value, sheetCurrency)}) ties to LTV (${fmtPct(ltv.value)}).`
            : `Expected LTV ${fmtPct(computedLtv)}, but schedule reports ${fmtPct(ltv.value)}.`,
          refs: [totalDebt!.ref, gav!.ref, ltv.ref],
        });
      }
      // RT53-22: Halt DSCR if TOTAL_DEBT_SERVICE has an eval error (do NOT silently fall back to Interest+Principal!)
      const effDebtService = hasErr("TOTAL_DEBT_SERVICE")
        ? undefined
        : totDebtSvc
          ? Math.abs(totDebtSvc.value)
          : !hasErr("INTEREST_EXP", "PRINCIPAL_AMORT") && intExp
            ? Math.abs(intExp.value) + Math.abs(prinAmort?.value ?? 0)
            : undefined;
      // RT53-05: Align NOI periodicity with Debt Service periodicity (if Debt Service says Annual/Annualized, compare against annNoi!)
      const dscrNoi = debtSvcIsAnn ? annNoi : noiIsAnn ? noi?.value : noi?.value;
      const dscrSvc = !debtSvcIsAnn && noiIsAnn && effDebtService !== undefined ? effDebtService * ppy : effDebtService;
      const computedDscr =
        !hasErr("NOI") && dscrNoi !== undefined && dscrSvc !== undefined && dscrSvc > moneyTol
          ? dscrNoi / dscrSvc
          : undefined;
      if (!hasErr("DSCR") && dscr && computedDscr !== undefined) {
        hasCreDebt = true;
        const ok = Math.abs(dscr.value - computedDscr) <= tolRatio;
        pushCheck({
          kind: "REIT_CRE_DEBT_PROOF",
          accountKey: "REIT_DSCR_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Debt Service Coverage Ratio (DSCR) Proof (${period})` : `Debt Service Coverage Ratio (DSCR) Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: computedDscr,
          actualValue: dscr.value,
          formattedExpected: `${computedDscr.toFixed(2)}x`,
          formattedActual: `${dscr.value.toFixed(2)}x`,
          detail: ok
            ? `NOI (${fmtCurrency(dscrNoi!, sheetCurrency)}) ÷ Debt Service (${fmtCurrency(dscrSvc!, sheetCurrency)}) ties to DSCR (${dscr.value.toFixed(2)}x).`
            : `Expected DSCR ${computedDscr.toFixed(2)}x, but schedule reports ${dscr.value.toFixed(2)}x.`,
          refs: [noi!.ref, totDebtSvc?.ref, intExp?.ref, prinAmort?.ref, dscr.ref].filter((x): x is ReitCellRef => Boolean(x)),
        });
      }

      // ── CHECK 6: 4 Independent Institutional CRE / REIT Risk Watches (AMBER!) ──
      // 6A. High AFFO Dividend Payout Watch (> 90%) OR Debt-Funded Dividend on Non-Positive AFFO (RT53-02 & RT53-18!)
      const nonPosAffoDivBurn =
        (!hasErr("DIVIDENDS_PAID", "AFFO") && divPaid !== undefined && Math.abs(divPaid.value) > moneyTol && affo !== undefined && affo.value <= moneyTol) ||
        (!hasErr("DIVIDENDS_PER_SHARE", "AFFO_PER_SHARE") && divPs !== undefined && Math.abs(divPs.value) > 1e-6 && affoPs !== undefined && affoPs.value <= 1e-6);
      const effPayout = computedPayout ?? (!hasErr("AFFO_PAYOUT_RATIO") ? payoutRatio?.value : undefined);
      if (nonPosAffoDivBurn) {
        hasAffoBridge = true;
        pushCheck({
          kind: "REIT_RISK_WATCH",
          accountKey: "REIT_AFFO_PAYOUT_WATCH",
          sheet: sheet.name,
          period,
          title: `Debt-Funded Dividend Watch (Non-Positive AFFO with Common Dividends Paid) (${period})`,
          status: "WARNING",
          severity: "AMBER",
          expectedValue: 0.9,
          actualValue: undefined,
          formattedExpected: "<= 90.00% AFFO Payout (Positive AFFO)",
          formattedActual: affo ? fmtCurrency(affo.value, sheetCurrency) : "Non-Positive AFFO",
          detail: `Common dividends were paid while AFFO is zero or negative — dividend is unfunded by recurring operating cash flow (high dividend cut / balance-sheet erosion risk).`,
          refs: [payoutRatio?.ref, divPaid?.ref, affo?.ref, divPs?.ref, affoPs?.ref].filter((x): x is ReitCellRef => Boolean(x)),
        });
      } else if (effPayout !== undefined && (effPayout > 0.9 + 1e-6 || (effPayout < -1e-6 && (divPaid || divPs)))) {
        hasAffoBridge = true;
        pushCheck({
          kind: "REIT_RISK_WATCH",
          accountKey: "REIT_AFFO_PAYOUT_WATCH",
          sheet: sheet.name,
          period,
          title: `High AFFO Dividend Payout Watch (${fmtPct(effPayout)} > 90%) (${period})`,
          status: "WARNING",
          severity: "AMBER",
          expectedValue: 0.9,
          actualValue: effPayout,
          formattedExpected: "<= 90.00% AFFO Payout",
          formattedActual: fmtPct(effPayout),
          detail: `AFFO Payout Ratio (${fmtPct(effPayout)}) exceeds 90% institutional REIT sustainability threshold — elevated dividend cut risk.`,
          refs: [payoutRatio?.ref, divPaid?.ref, affo?.ref, divPs?.ref, affoPs?.ref].filter((x): x is ReitCellRef => Boolean(x)),
        });
      }

      // 6B. CMBS Refinancing Wall Watch (Debt Yield < 8.0% OR LTV > 65%)
      const effDy = computedDebtYield ?? (!hasErr("DEBT_YIELD") ? debtYield?.value : undefined);
      const effLtv = computedLtv ?? (!hasErr("LTV") ? ltv?.value : undefined);
      if ((effDy !== undefined && effDy < 0.08 - 1e-6) || (effLtv !== undefined && effLtv > 0.65 + 1e-6)) {
        hasCreDebt = true;
        const dyBreach = effDy !== undefined && effDy < 0.08 - 1e-6;
        const ltvBreach = effLtv !== undefined && effLtv > 0.65 + 1e-6;
        pushCheck({
          kind: "REIT_RISK_WATCH",
          accountKey: "REIT_DEBT_YIELD_LTV_WATCH",
          sheet: sheet.name,
          period,
          title: `CRE Refinancing Leverage Watch (${dyBreach ? `Debt Yield ${fmtPct(effDy!)}` : ""}${dyBreach && ltvBreach ? " · " : ""}${ltvBreach ? `LTV ${fmtPct(effLtv!)}` : ""}) (${period})`,
          status: "WARNING",
          severity: "AMBER",
          expectedValue: dyBreach ? 0.08 : 0.65,
          actualValue: dyBreach ? effDy! : effLtv!,
          formattedExpected: dyBreach ? ">= 8.00% Debt Yield" : "<= 65.00% LTV",
          formattedActual: dyBreach ? fmtPct(effDy!) : fmtPct(effLtv!),
          detail: `CRE credit profile breaches institutional CMBS underwriting bounds (Debt Yield >= 8.0%, LTV <= 65%) — refinancing equity gap risk.`,
          refs: [debtYield?.ref, ltv?.ref, totalDebt?.ref, noi?.ref, gav?.ref].filter((x): x is ReitCellRef => Boolean(x)),
        });
      }

      // 6C. Tight DSCR Cash-Trap Watch (< 1.25x — RT53-18: include prinAmort?.ref!)
      const effDscr = computedDscr ?? (!hasErr("DSCR") ? dscr?.value : undefined);
      if (effDscr !== undefined && effDscr < 1.25 - 1e-6) {
        hasCreDebt = true;
        pushCheck({
          kind: "REIT_RISK_WATCH",
          accountKey: "REIT_DSCR_WATCH",
          sheet: sheet.name,
          period,
          title: `Tight CRE DSCR Cash-Trap Watch (${effDscr.toFixed(2)}x < 1.25x) (${period})`,
          status: "WARNING",
          severity: "AMBER",
          expectedValue: 1.25,
          actualValue: effDscr,
          formattedExpected: ">= 1.25x DSCR",
          formattedActual: `${effDscr.toFixed(2)}x`,
          detail: `Debt Service Coverage Ratio (${effDscr.toFixed(2)}x) is below the 1.25x senior mortgage cash-sweep covenant threshold.`,
          refs: [dscr?.ref, noi?.ref, totDebtSvc?.ref, intExp?.ref, prinAmort?.ref].filter((x): x is ReitCellRef => Boolean(x)),
        });
      }

      // 6D. Leasing Cliff Watch (Occupancy < 85% OR WALT < 3.0 yrs OR Near-Term Rollover > 25%)
      const occLow = !hasErr("OCCUPANCY") && occupancy && occupancy.value >= 0 && occupancy.value < 0.85 - 1e-6;
      const waltLow = !hasErr("WALT_YEARS") && walt && walt.value >= 0 && walt.value < 3.0 - 1e-6;
      const rollHigh = !hasErr("LEASE_ROLLOVER") && rollover && rollover.value > 0.25 + 1e-6;
      if (occLow || waltLow || rollHigh) {
        hasNoiSchedule = true;
        const reasons: string[] = [];
        if (occLow) reasons.push(`Occupancy ${fmtPct(occupancy!.value)} < 85%`);
        if (waltLow) reasons.push(`WALT ${walt!.value.toFixed(1)} yrs < 3.0 yrs`);
        if (rollHigh) reasons.push(`Rollover ${fmtPct(rollover!.value)} > 25%`);
        pushCheck({
          kind: "REIT_RISK_WATCH",
          accountKey: "REIT_OCCUPANCY_ROLLOVER_WATCH",
          sheet: sheet.name,
          period,
          title: `Tenant Occupancy / Lease Rollover Cliff Watch (${reasons.join(" · ")}) (${period})`,
          status: "WARNING",
          severity: "AMBER",
          expectedValue: occLow ? 0.85 : waltLow ? 3.0 : 0.25,
          actualValue: occLow ? occupancy!.value : waltLow ? walt!.value : rollover!.value,
          formattedExpected: occLow ? ">= 85.00% Occupancy" : waltLow ? ">= 3.0 yrs WALT" : "<= 25.00% Rollover",
          formattedActual: occLow ? fmtPct(occupancy!.value) : waltLow ? `${walt!.value.toFixed(1)} yrs` : fmtPct(rollover!.value),
          detail: `Portfolio leasing stability risk flagged (${reasons.join("; ")}) — evaluate tenant credit quality and re-leasing TI/LC budget.`,
          refs: [occupancy?.ref, walt?.ref, rollover?.ref].filter((x): x is ReitCellRef => Boolean(x)),
        });
      }
    }
  }

  if (!anySheetMatched || checks.length === 0) {
    return emptyReport(sourceName, primaryCurrency ?? wbCurrency, warnings);
  }

  if (seenCurrencies.size > 1) {
    warnings.push(`Multiple currencies detected across REIT schedules (${Array.from(seenCurrencies).join(", ")}) — each sheet audited natively.`);
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: ReitAuditReport["overallStatus"] =
    failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const standardLabel =
    hasAnyEpra && !hasAnyNareit
      ? "EPRA / IAS 40"
      : hasAnyEpra && hasAnyNareit
        ? "NAREIT / EPRA"
        : "NAREIT / US GAAP";

  const primarySched = primarySheetName ? schedule.filter((s) => s.sheet === primarySheetName) : schedule;
  const pickLatest = <T,>(getter: (s: ReitPeriodSchedule) => T | undefined): { item: ReitPeriodSchedule; val: T } | undefined => {
    const scan = (rows: ReitPeriodSchedule[]) => {
      const candidates = rows
        .map((s, idx) => ({ s, idx, val: getter(s), parsed: parseReitPeriodOrder(s.period) }))
        .filter((x): x is { s: ReitPeriodSchedule; idx: number; val: T; parsed: ReturnType<typeof parseReitPeriodOrder> } => x.val !== undefined);
      if (candidates.length === 0) return undefined;
      candidates.sort((a, b) => {
        const ka = a.parsed?.endSortKey ?? -1;
        const kb = b.parsed?.endSortKey ?? -1;
        if (ka !== kb) return kb - ka;
        return b.idx - a.idx;
      });
      return { item: candidates[0]!.s, val: candidates[0]!.val };
    };
    return scan(primarySched) ?? scan(schedule);
  };

  const latestFfo = pickLatest((s) => s.coreFfo ?? s.nareitFfo);
  const latestAffo = pickLatest((s) => s.affo);
  const latestAffoPs = pickLatest((s) => s.affoPerShare);
  const latestPayout = pickLatest((s) =>
    s.affoPayoutRatio !== undefined
      ? s.affoPayoutRatio
      : s.dividendsPaid !== undefined && s.affo !== undefined && s.affo > 1e-6
        ? Math.abs(s.dividendsPaid) / s.affo
        : undefined,
  );
  const latestNoi = pickLatest((s) => s.noi);
  const latestCap = pickLatest((s) => s.impliedCapRate);
  const latestNavPs = pickLatest((s) => s.navPerShare);
  const latestDy = pickLatest((s) =>
    s.debtYield !== undefined
      ? s.debtYield
      : s.noi !== undefined && s.totalDebt !== undefined && s.totalDebt > 1e-6
        ? (s.noi * s.periodsPerYear) / s.totalDebt
        : undefined,
  );
  const latestLtv = pickLatest((s) =>
    s.ltv !== undefined
      ? s.ltv
      : s.totalDebt !== undefined && s.impliedGav !== undefined && s.impliedGav > 1e-6
        ? s.totalDebt / s.impliedGav
        : undefined,
  );
  const latestDscr = pickLatest((s) => s.dscr);
  const latestOcc = pickLatest((s) => s.occupancy);
  const latestWalt = pickLatest((s) => s.waltYears);

  return {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    currency: primaryCurrency ?? wbCurrency,
    overallStatus,
    metrics: {
      standardLabel,
      periodCount: schedule.length,
      hasFfoBridge,
      hasAffoBridge,
      hasNoiSchedule,
      hasNavValuation,
      hasCreDebt,
      latestFfo: latestFfo?.val,
      latestFfoCurrency: latestFfo?.item.currency ?? primaryCurrency ?? wbCurrency,
      latestAffo: latestAffo?.val,
      latestAffoCurrency: latestAffo?.item.currency ?? primaryCurrency ?? wbCurrency,
      latestAffoPerShare: latestAffoPs?.val,
      latestAffoPayoutPct: latestPayout?.val,
      latestNoi: latestNoi?.val,
      latestNoiCurrency: latestNoi?.item.currency ?? primaryCurrency ?? wbCurrency,
      latestCapRatePct: latestCap?.val,
      latestNavPerShare: latestNavPs?.val,
      latestNavCurrency: latestNavPs?.item.currency ?? primaryCurrency ?? wbCurrency,
      latestDebtYieldPct: latestDy?.val,
      latestLtvPct: latestLtv?.val,
      latestDscr: latestDscr?.val,
      latestOccupancyPct: latestOcc?.val,
      latestWaltYears: latestWalt?.val,
      latestCurrency: latestFfo?.item.currency ?? latestNoi?.item.currency ?? primaryCurrency ?? wbCurrency,
    },
    schedule,
    checks,
    passCount,
    warningCount,
    failCount,
    warnings,
  };
}

function mdCell(s: string): string {
  return s
    .replace(/[\r\n]+/g, " ")
    .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ")
    .replace(/\|/g, "\\|");
}

export function buildReitFfoAuditMemoMarkdown(
  report: ReitAuditReport,
  engagement?: EngagementMetadata,
): string {
  const lines: string[] = [];
  const ffoCcy = report.metrics.latestFfoCurrency ?? report.metrics.latestCurrency ?? report.currency;
  const affoCcy = report.metrics.latestAffoCurrency ?? ffoCcy;
  const noiCcy = report.metrics.latestNoiCurrency ?? report.metrics.latestCurrency ?? report.currency;
  const navCcy = report.metrics.latestNavCurrency ?? noiCcy;
  lines.push("# Crossfoot NAREIT / EPRA REIT FFO, AFFO, Same-Store NOI & Cap Rate Valuation Audit Memo");
  lines.push("");
  lines.push(`- **Client / REIT:** ${mdCell(engagement?.clientName || report.sourceName)}`);
  if (engagement?.engagementPeriod) lines.push(`- **Period:** ${mdCell(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy) lines.push(`- **Preparer:** ${mdCell(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${mdCell(engagement.reviewer)}`);
  lines.push(`- **Standard:** ${report.metrics.standardLabel}`);
  lines.push(`- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`);
  lines.push(`- **Currency:** ${report.currency} · **Periods Audited:** ${report.metrics.periodCount}`);
  if (report.metrics.latestFfo !== undefined) {
    lines.push(`- **Latest FFO:** ${fmtCurrency(report.metrics.latestFfo, ffoCcy)}`);
  }
  if (report.metrics.latestAffo !== undefined) {
    lines.push(
      `- **Latest AFFO:** ${fmtCurrency(report.metrics.latestAffo, affoCcy)}${report.metrics.latestAffoPerShare !== undefined ? ` (${fmtPerShare(report.metrics.latestAffoPerShare, affoCcy)})` : ""}${report.metrics.latestAffoPayoutPct !== undefined ? ` · Payout ${fmtPct(report.metrics.latestAffoPayoutPct)}` : ""}`,
    );
  }
  if (report.metrics.latestNoi !== undefined) {
    lines.push(
      `- **Latest Property NOI:** ${fmtCurrency(report.metrics.latestNoi, noiCcy)}${report.metrics.latestCapRatePct !== undefined ? ` · Implied Cap Rate ${fmtPct(report.metrics.latestCapRatePct)}` : ""}`,
    );
  }
  if (report.metrics.latestNavPerShare !== undefined) {
    lines.push(`- **Implied NAV per Share:** ${fmtPerShare(report.metrics.latestNavPerShare, navCcy)}`);
  }
  if (report.metrics.latestDebtYieldPct !== undefined || report.metrics.latestDscr !== undefined) {
    lines.push(
      `- **CRE Credit:** ${report.metrics.latestDebtYieldPct !== undefined ? `Debt Yield ${fmtPct(report.metrics.latestDebtYieldPct)}` : ""}${report.metrics.latestDebtYieldPct !== undefined && report.metrics.latestDscr !== undefined ? " · " : ""}${report.metrics.latestDscr !== undefined ? `DSCR ${report.metrics.latestDscr.toFixed(2)}x` : ""}${report.metrics.latestLtvPct !== undefined ? ` · LTV ${fmtPct(report.metrics.latestLtvPct)}` : ""}`,
    );
  }
  lines.push("");
  lines.push("## Audit Checks");
  lines.push("| ID | Period | Check | Expected | Actual | Cells | Status | Detail |");
  lines.push("| --- | --- | --- | --- | --- | --- | --- | --- |");
  for (const c of report.checks) {
    const cellsStr = c.refs.length > 0 ? c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") : "—";
    lines.push(
      `| ${mdCell(c.id)} | ${mdCell(c.period ?? "—")} | ${mdCell(c.title)} | ${mdCell(c.formattedExpected ?? "—")} | ${mdCell(c.formattedActual ?? "—")} | ${mdCell(cellsStr)} | **${c.status}** | ${mdCell(c.detail)} |`,
    );
  }
  if (report.warnings.length > 0) {
    lines.push("");
    lines.push("## Warnings");
    for (const w of report.warnings) lines.push(`- ${mdCell(w)}`);
  }
  lines.push("");
  lines.push(
    `_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload deterministic NAREIT / EPRA REIT FFO, AFFO, NOI & Cap Rate verifier)._`,
  );
  return lines.join("\n");
}
