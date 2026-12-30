/**
 * Crossfoot v6.6.0 — Institutional Telecom, Media, Cable & Tower Subscriber Economics Audit Engine
 * (US GAAP / IFRS / FCC / Ofcom — Wireless, Broadband, Streaming & Tower Infrastructure KPIs).
 *
 * Deterministic Proofs:
 *  1. Subscriber Waterfall & Retention:
 *     - Net Additions = Gross Additions − Disconnections (Churn)
 *     - Ending Subscribers = Beginning Subscribers + Gross Additions − Disconnections (or Beginning + Net Additions)
 *     - Period-to-Period Carryforward (strictly contiguous full periods: YEAR/HALF/QUARTER/MONTH)
 *     - Average Subscribers = (Beginning + Ending) / 2
 *     - Monthly Churn Rate = Disconnections / (Average Subscribers × Months in Period) [or Annual Churn if labeled]
 *  2. Monetization & Unit Economics (ARPU, ARPA, SAC, LTV):
 *     - Monthly ARPU = Service Revenue / (Average Subscribers × Months in Period) [or Annual ARPU if labeled]
 *     - Monthly ARPA = Service Revenue / (Average Accounts × Months in Period)
 *     - SAC / CPGA = Subscriber Acquisition Cost Expense / Gross Additions
 *     - Subscriber LTV = (Monthly ARPU × Gross Margin) / Monthly Churn Rate (2-decimal displayed churn/ARPU rounding aware!)
 *     - LTV / SAC Multiple = Subscriber LTV / SAC
 *  3. Telecom Cash Generation & Infrastructure:
 *     - OIBDA / Telecom EBITDA Margin = OIBDA / Total Revenue
 *     - CapEx Intensity = Capital Expenditures / Total Revenue
 *     - Operating Free Cash Flow (OFCF) = OIBDA − Capital Expenditures
 *     - Tower Tenancy Ratio = Billed Tenants / Total Towers
 *  4. 4 Independent Telecom / Media Risk Watches (AMBER):
 *     - Subscriber Churn / Contraction Watch (Monthly Churn > 2.50% or Net Additions < 0)
 *     - LTV / SAC Unit Economics Watch (LTV / SAC < 3.0x or CAC Payback > 18 months)
 *     - CapEx Intensity / Cash Burn Watch (CapEx Intensity > 25% or OFCF <= 0)
 *     - Margin / Infrastructure Watch (OIBDA Margin < 25% or Tower Tenancy < 1.50x)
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

export interface TelecomCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export type TelecomCheckKind =
  | "TEL_SUBSCRIBER_PROOF"
  | "TEL_UNIT_ECON_PROOF"
  | "TEL_INFRA_CASH_PROOF"
  | "TEL_OPERATIONAL_WATCH"
  | "TEL_EVAL_ERROR";

export interface TelecomAuditCheck {
  id: string;
  kind: TelecomCheckKind;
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
  refs: TelecomCellRef[];
}

export interface TelecomPeriodSchedule {
  sheet: string;
  currency: string;
  period: string;
  periodIndex: number;
  monthsInPeriod: number;
  moneyTol?: number;
  subTol?: number;
  // Subscriber Waterfall
  begSubscribers?: number;
  grossAdditions?: number;
  disconnections?: number;
  netAdditions?: number;
  endSubscribers?: number;
  avgSubscribers?: number;
  avgAccounts?: number;
  monthlyChurnRate?: number;
  churnIsAnnual?: boolean;
  // Monetization & Unit Economics
  serviceRevenue?: number;
  totalRevenue?: number;
  arpu?: number;
  arpuIsAnnual?: boolean;
  arpa?: number;
  grossMargin?: number;
  sacExpense?: number;
  sac?: number;
  subscriberLtv?: number;
  ltvToSac?: number;
  // Telecom Cash Flow & Tower Infrastructure
  oibda?: number;
  oibdaMargin?: number;
  capex?: number;
  capexIntensity?: number;
  ofcf?: number;
  totalTowers?: number;
  billedTenants?: number;
  tenancyRatio?: number;
  refs: TelecomCellRef[];
}

export interface TelecomMetrics {
  standardLabel: string;
  periodCount: number;
  hasSubscriberWaterfall: boolean;
  hasUnitEcon: boolean;
  hasInfraCash: boolean;
  latestEndSubscribers?: number;
  latestNetAdditions?: number;
  latestMonthlyChurn?: number;
  latestArpu?: number;
  latestArpuCurrency?: string;
  latestSac?: number;
  latestSacCurrency?: string;
  latestLtvToSac?: number;
  latestOibdaMargin?: number;
  latestCapexIntensity?: number;
  latestOfcf?: number;
  latestOfcfCurrency?: string;
  latestTenancyRatio?: number;
}

export interface TelecomAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: TelecomMetrics;
  schedule: TelecomPeriodSchedule[];
  checks: TelecomAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface TelecomAuditOptions {
  materiality?: number;
  currency?: string;
}

type TelKey =
  | "BEG_SUBS"
  | "GROSS_ADDS"
  | "DISCONNECTS"
  | "NET_ADDS"
  | "END_SUBS"
  | "AVG_SUBS"
  | "AVG_ACCOUNTS"
  | "CHURN_RATE"
  | "SERVICE_REV"
  | "TOTAL_REV"
  | "ARPU"
  | "ARPA"
  | "GROSS_MARGIN"
  | "SAC_EXPENSE"
  | "SAC"
  | "LTV"
  | "LTV_SAC"
  | "OIBDA"
  | "OIBDA_MARGIN"
  | "CAPEX"
  | "CAPEX_INTENSITY"
  | "OFCF"
  | "TOWERS"
  | "TENANTS"
  | "TENANCY_RATIO";

const PCT_KEYS = new Set<TelKey>(["CHURN_RATE", "GROSS_MARGIN", "OIBDA_MARGIN", "CAPEX_INTENSITY"]);
const PER_SUB_MONEY_KEYS = new Set<TelKey>(["ARPU", "ARPA", "SAC", "LTV"]);
const MULT_KEYS = new Set<TelKey>(["LTV_SAC", "TENANCY_RATIO"]);
const SUB_COUNT_KEYS = new Set<TelKey>(["BEG_SUBS", "GROSS_ADDS", "DISCONNECTS", "NET_ADDS", "END_SUBS", "AVG_SUBS", "AVG_ACCOUNTS"]);
const TOWER_COUNT_KEYS = new Set<TelKey>(["TOWERS", "TENANTS"]);
const ZERO_DECIMAL_CCYS = new Set(["JPY", "KRW", "VND", "IDR"]);
const CARRYFORWARD_GRANS = new Set(["YEAR", "HALF", "QUARTER", "MONTH"]);
const EXCEL_ERROR_RE = /^#(?:DIV\/0!|N\/A|NAME\?|NULL!|NUM!|REF!|VALUE!|CALC!|SPILL!|GETTING_DATA|ERROR!)$/i;

function detectCurrencyFromText(text: string): string | null {
  if (/\b(?:EUR|euros?|€)\b|€/i.test(text)) return "EUR";
  if (/\b(?:GBP|£)\b|£/i.test(text)) return "GBP";
  if (/\b(?:CNY|RMB)\b/i.test(text)) return "CNY";
  if (/\b(?:JPY|¥)\b|¥/i.test(text)) return "JPY";
  if (/\bKRW\b|₩/i.test(text)) return "KRW";
  if (/\bCHF\b/i.test(text)) return "CHF";
  if (/\bSGD\b|(?<![A-Z&])S\$/i.test(text)) return "SGD";
  if (/\bHKD\b|(?<![A-Z&])HK\$/i.test(text)) return "HKD";
  if (/\bINR\b|₹/i.test(text)) return "INR";
  if (/\bCAD\b|(?<![A-Z&])CA?\$|(?<![A-Z&])C\$/i.test(text)) return "CAD";
  if (/\bAUD\b|(?<![A-Z&])A\$/i.test(text)) return "AUD";
  if (/\bBRL\b|(?<![A-Z&])R\$/i.test(text)) return "BRL";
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
    case "KRW": return "₩";
    case "INR": return "₹";
    case "CAD": return "C$";
    case "AUD": return "A$";
    case "SGD": return "S$";
    case "HKD": return "HK$";
    case "BRL": return "R$";
    case "CHF": return "CHF ";
    default: return `${code.toUpperCase()} `;
  }
}

function fmtCurrency(v: number, currency: string): string {
  const sym = currencySymbol(currency);
  const abs = Math.abs(v);
  if (abs < 0.005) return `${sym}0.00`;
  const sign = v < 0 ? "-" : "";
  if (abs >= 1e12) return `${sign}${sym}${(abs / 1e12).toFixed(2)}T`;
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  const dec = ZERO_DECIMAL_CCYS.has(currency.toUpperCase()) ? 0 : 2;
  return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: dec, maximumFractionDigits: dec })}`;
}

// RT56-15: Format zero-decimal JPY/KRW ARPU/SAC/LTV with 0 fraction digits!
function fmtPerSub(v: number, currency: string): string {
  const sym = currencySymbol(currency);
  const sign = v < 0 ? "-" : "";
  const dec = ZERO_DECIMAL_CCYS.has(currency.toUpperCase()) ? 0 : 2;
  return `${sign}${sym}${Math.abs(v).toLocaleString("en-US", { minimumFractionDigits: dec, maximumFractionDigits: dec })}`;
}

function fmtSubs(v: number): string {
  const abs = Math.abs(v);
  const sign = v < 0 ? "-" : "";
  if (abs >= 1e6) return `${sign}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${abs.toLocaleString("en-US", { maximumFractionDigits: 0 })}`;
}

function fmtPct(v: number): string {
  return `${(v * 100).toFixed(2)}%`;
}

function fmtMult(v: number): string {
  return `${v.toFixed(2)}x`;
}

const SUB_NOUNS = `(?:paid\\s+|postpaid\\s+|prepaid\\s+|premium\\s+)?(?:subscribers?|subs?|customers?|accounts?|lines?|connections?|memberships?|members?)`;
const TOWER_NOUNS = `(?:cell\\s+|wireless\\s+|communications?\\s+)?(?:towers?|tower\\s+sites?|sites?|tenants?)`;

function inferMoneyScaleFromText(text: string): number {
  const cleaned = text
    .replace(
      new RegExp(
        `\\b(?:${SUB_NOUNS}|${TOWER_NOUNS})\\b(?:\\s*\\/\\s*(?:${SUB_NOUNS}|${TOWER_NOUNS}))*\\s*(?:\\(\\s*(?:in\\s+)?(?:millions?|billions?|thousands?|mm|mn|bn|k|m|b|000s?|actual|exact|raw|unscaled|ones|units?)\\s*\\)|(?:in\\s+)?(?:millions?|billions?|thousands?|mm|mn|bn|k|000s?|actual|exact|raw|unscaled)\\b)`,
        "gi",
      ),
      " ",
    )
    .replace(
      new RegExp(`\\b(?:in\\s+)?(?:millions?|billions?|thousands?)\\s+of\\s+(?:${SUB_NOUNS}|${TOWER_NOUNS})\\b`, "gi"),
      " ",
    )
    .replace(/\b(?:except\s+(?:per\s+user|arpu|arpa|sac|ltv|per\s+sub)|per\s+(?:user|sub|account|month|line))\b/gi, " ");
  const CCY_TOK = `(?:USD|EUR|GBP|CHF|CAD|AUD|SGD|HKD|INR|BRL|JPY|KRW|CNY|euros?)`;
  if (
    new RegExp(`(?:[\\$€£¥₹₩]|\\b${CCY_TOK}\\b)\\s*(?:in\\s+)?(?:billions?|bn\\b|[bB]\\b)|\\(\\s*(?:in\\s+)?(?:${CCY_TOK}\\s+|[\\$€£¥₹₩])\\s*(?:billions?|bn|[bB])\\s*\\)|\\bbillions?\\s+of\\s+(?:${CCY_TOK}|dollars?|euros?|pounds?)\\b`, "i").test(
      cleaned,
    )
  ) {
    return 1e9;
  }
  if (
    new RegExp(`(?:[\\$€£¥₹₩]|\\b${CCY_TOK}\\b)\\s*(?:in\\s+)?(?:millions?|mn\\b|mm\\b|[mM]\\b)|\\(\\s*(?:in\\s+)?(?:${CCY_TOK}\\s+|[\\$€£¥₹₩])\\s*(?:millions?|mn|mm|[mM])\\s*\\)|\\bmillions?\\s+of\\s+(?:${CCY_TOK}|dollars?|euros?|pounds?)\\b`, "i").test(
      cleaned,
    )
  ) {
    return 1e6;
  }
  if (
    new RegExp(`(?:[\\$€£¥₹₩]|\\b${CCY_TOK}\\b)\\s*(?:in\\s+)?(?:thousands?|000s?\\b|[kK]\\b)|\\(\\s*(?:in\\s+)?(?:${CCY_TOK}\\s+|[\\$€£¥₹₩])\\s*(?:thousands?|000s?|[kK])\\s*\\)|\\bthousands?\\s+of\\s+(?:${CCY_TOK}|dollars?|euros?|pounds?)\\b`, "i").test(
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

function parseScaleToken(tok: string): number {
  const t = tok.toLowerCase();
  if (t.startsWith("act") || t.startsWith("ex") || t.startsWith("raw") || t.startsWith("unsc") || t.startsWith("one") || t.startsWith("unit")) return 1;
  if (t.startsWith("b")) return 1e9;
  if (t.startsWith("m")) return 1e6;
  if (t.startsWith("t") || t.startsWith("0") || t === "k") return 1e3;
  return 1;
}

// RT56-06: Separate subscriber count scale & tower count scale extractors supporting "<scale> of <noun>", "memberships", and "<noun> in actual"!
function inferTargetedCountScale(text: string, nounPattern: string, allowGenericFallback: boolean): number | null {
  if (/\(\s*(?:actual|exact|raw|unscaled|ones|units?)\s*\)/i.test(text)) return 1;
  // Pattern A: "<noun> (in) <scale>" e.g. "subscribers in thousands", "paid memberships in thousands", "subscribers in actual"
  const patA = new RegExp(
    `\\b${nounPattern}\\b\\s*(?:\\(\\s*)?(?:in\\s+)?(actual|exact|raw|unscaled|ones|units?|billions?|bn|millions?|mn|mm|thousands?|000s?|k|m|b)\\b`,
    "i",
  ).exec(text);
  if (patA) return parseScaleToken(patA[1]!);
  // Pattern B: "<scale> of <noun>" e.g. "Thousands of Subscribers", "Millions of Paid Memberships"
  const patB = new RegExp(`\\b(billions?|bn|millions?|mn|mm|thousands?|000s?)\\s+of\\s+${nounPattern}\\b`, "i").exec(text);
  if (patB) return parseScaleToken(patB[1]!);
  if (!allowGenericFallback) return null;
  if (/\b(?:billions?|bn)\b|\(\s*(?:in\s+)?b\s*\)/i.test(text)) return 1e9;
  if (/\b(?:millions?|mn|mm)\b|\(\s*(?:in\s+)?m\s*\)/i.test(text)) return 1e6;
  if (/\b(?:thousands?|000s?)\b|\(\s*(?:in\s+)?k\s*\)/i.test(text)) return 1e3;
  return null;
}

function inferSubCountScaleFromText(text: string, allowGeneric = true): number | null {
  return inferTargetedCountScale(text, SUB_NOUNS, allowGeneric);
}

function inferTowerCountScaleFromText(text: string, allowGeneric = false): number | null {
  return inferTargetedCountScale(text, TOWER_NOUNS, allowGeneric);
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

// RT56-02 & RT56-05: Fix R$(500) sign-flip, C$/A$/S$/HK$ prefix parsing, no bare "R50" strip, & consistent percent-point scaling!
function cellNumericValue(cell: XlsxCellModel | undefined, isPctField = false, pctOpts?: { isMargin?: boolean; labelHasPctCue?: boolean }): number | null {
  if (!cell) return null;
  const v = cell.evaluatedValue ?? cell.cachedValue;
  const scalePct = (n: number, isPercentFmt?: boolean): number => {
    if (!isPctField || isPercentFmt) return n;
    if (pctOpts?.labelHasPctCue) return n / 100;
    // RT56-05: Never silently divide Gross/OIBDA Margin values in (1.0, 2.0] like 1.50 (150% invalid margin!) -> let domain guard catch!
    const thresh = pctOpts?.isMargin ? 2.0 : 1.0;
    if (Math.abs(n) > thresh && Math.abs(n) <= 100) return n / 100;
    return n;
  };
  if (typeof v === "number" && Number.isFinite(v)) {
    return scalePct(v, cell.isPercentFmt);
  }
  if (typeof v === "string") {
    const s = v.trim();
    if (!s || s === "-" || s === "—" || s === "–" || /^n\/a$/i.test(s) || EXCEL_ERROR_RE.test(s)) return null;
    const isParen =
      /^(?:(?:USD|EUR|GBP|CAD|AUD|CHF|SGD|HKD|JPY|KRW|CNY|INR|BRL)\s*[$€£¥₹₩]?|(?:US|CA|AU|SG|HK|[CARS])\$|[$€£¥₹₩])?\s*\([^)]*\)\s*[%x]?$/i.test(
        s,
      );
    const isPct = s.endsWith("%") || /\(\s*[\d.,]+%\s*\)/.test(s) || /\(\s*[\d.,]+\s*\)\s*%$/.test(s);
    const cleaned = s
      .replace(/\s*\/\s*(?:mo(?:nth)?|sub(?:scriber)?|user|acct|account|yr|year|tower)\b/gi, "")
      .replace(/^(?:(?:USD|EUR|GBP|CAD|AUD|CHF|SGD|HKD|JPY|KRW|CNY|INR|BRL)(?=\s*[\d(+-]|[$€£¥₹₩])|(?:US|CA|AU|SG|HK|[CARS])(?=\$))/i, "")
      .replace(/[(),$€£¥₹₩%\s,]/gi, "")
      .replace(/x$/i, "");
    if (!cleaned || !/^[+-]?\d+(?:\.\d+)?(?:e[+-]?\d+)?$/i.test(cleaned)) return null;
    const n = Number(cleaned);
    if (!Number.isFinite(n)) return null;
    const signed = isParen ? -Math.abs(n) : n;
    if (isPct) return signed / 100;
    return scalePct(signed, false);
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
  return s
    .replace(/[\u2010-\u2015\u2212]/g, "-")
    .replace(/[\u2018\u2019]/g, "'")
    .replace(/\s+/g, " ")
    .trim();
}

function stripOnlyUnitParens(s: string): string {
  return s
    .replace(
      /\(\s*(?:in\s+(?:thousands?|millions?|billions?)|note\s+\d+|usd|eur|gbp|cad|aud|chf|sgd|hkd|inr|brl|jpy|krw|\$[kmb]|000s?|%|bps|mm|mn|bn|x)\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();
}

function isTelecomContext(text: string): boolean {
  return /\b(?:telecom|telco|wireless|broadband|cable|streaming|mobile\s+carrier|\bfcc\b|\bofcom\b|\barpu\b|\barpa\b|\boibda\b|\bcpga\b|postpaid|prepaid|subscriber\s+(?:rollforward|waterfall|metrics|economics)|paid\s+memberships?|tower\s+tenancy|tenancy\s+ratio)\b/i.test(
    text,
  );
}

// RT56-09: Detect non-telecom SaaS / CRE / REIT workbooks so generic Customer/LTV/Churn rows never false-positive into Telecom!
function isNonTelecomContext(text: string): boolean {
  return /\b(?:saas|b2b\s+software|\barr\b|\bmrr\b|\bndr\b|\bgrr\b|cohort\s+retention|\breit\b|\bcre\b|loan[\s-]*to[\s-]*value|mortgage|ffo\b|affo\b)\b/i.test(
    text,
  );
}

function isIfrsTelContext(text: string): boolean {
  return /\b(?:ifrs|ofcom|etno|vodafone|deutsche\s+telekom|telefonica|orange\b|cellnex|eur\b|gbp\b)\b/i.test(text);
}

interface ParsedTelPeriod {
  granularity: string;
  seq: number;
  endSortKey: number;
  monthsInPeriod: number;
}

function parseTelPeriodOrder(label: string): ParsedTelPeriod | null {
  const stripped = label.trim().replace(/\s*\(\s*(?:est\.?|e|p|a|act\.?|actual|audited|unaudited)\s*\)\s*$/i, "").trim();
  const ytdQ = /^(?:ytd\s+q([1-3])\s+((?:19|20)\d{2})|q([1-3])\s+((?:19|20)\d{2})\s+ytd)$/i.exec(stripped);
  if (ytdQ) {
    const q = Number(ytdQ[1] ?? ytdQ[3]);
    const yr = Number(ytdQ[2] ?? ytdQ[4]);
    const md = q === 1 ? 331 : q === 2 ? 630 : 930;
    return { granularity: `YTD_Q${q}`, seq: yr, endSortKey: yr * 10000 + md, monthsInPeriod: q * 3 };
  }
  const nMon = /^(3|6|9|12)m\s*(?:fy\s*)?((?:19|20)\d{2})$/i.exec(stripped);
  if (nMon) {
    const mCnt = Number(nMon[1]);
    const yr = Number(nMon[2]);
    const md = mCnt === 3 ? 331 : mCnt === 6 ? 630 : mCnt === 9 ? 930 : 1231;
    return { granularity: `M${mCnt}`, seq: yr, endSortKey: yr * 10000 + md, monthsInPeriod: mCnt };
  }
  const hNum = /^([12])h\s*(?:fy\s*)?((?:19|20)\d{2})$/i.exec(stripped);
  if (hNum) {
    const h = Number(hNum[1]);
    const yr = Number(hNum[2]);
    return { granularity: "HALF", seq: yr * 2 + (h - 1), endSortKey: yr * 10000 + (h === 1 ? 630 : 1231), monthsInPeriod: 6 };
  }
  const monMap: Record<string, number> = {
    jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12,
  };
  const monYr = /^(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\s+((?:19|20)\d{2})$/i.exec(stripped);
  if (monYr) {
    const mo = monMap[monYr[1]!.slice(0, 3).toLowerCase()] ?? 1;
    const yr = Number(monYr[2]);
    return { granularity: "MONTH", seq: yr * 12 + (mo - 1), endSortKey: yr * 10000 + mo * 100 + 28, monthsInPeriod: 1 };
  }
  const pure = parsePureTemporalPeriod(stripped);
  if (pure) {
    if (pure.granularity === "YEAR") return { granularity: "YEAR", seq: pure.seq, endSortKey: pure.seq * 10000 + 1231, monthsInPeriod: 12 };
    if (pure.granularity === "HALF") {
      const yr = Math.floor(pure.seq / 2);
      const h = (pure.seq % 2) + 1;
      return { granularity: "HALF", seq: pure.seq, endSortKey: yr * 10000 + (h === 1 ? 630 : 1231), monthsInPeriod: 6 };
    }
    if (pure.granularity === "QUARTER") {
      const yr = Math.floor(pure.seq / 4);
      const q = (pure.seq % 4) + 1;
      const md = q === 1 ? 331 : q === 2 ? 630 : q === 3 ? 930 : 1231;
      return { granularity: "QUARTER", seq: pure.seq, endSortKey: yr * 10000 + md, monthsInPeriod: 3 };
    }
    return { granularity: pure.granularity, seq: pure.seq, endSortKey: pure.seq * 10000 + 1231, monthsInPeriod: 12 };
  }
  const ym = /^((?:19|20)\d{2})-(\d{2})$/.exec(stripped);
  if (ym) {
    const yr = Number(ym[1]), mo = Number(ym[2]);
    if (mo >= 1 && mo <= 12) return { granularity: "MONTH", seq: yr * 12 + (mo - 1), endSortKey: yr * 10000 + mo * 100 + 28, monthsInPeriod: 1 };
  }
  const explicitPrefix = /^(three\s+months?\s+ended|six\s+months?\s+ended|nine\s+months?\s+ended|month\s+ended|year\s+ended|twelve\s+months?\s+ended|fiscal\s+year\s+ended)\s+/i.exec(stripped);
  const explicitMonths = explicitPrefix
    ? /three/i.test(explicitPrefix[1]!)
      ? 3
      : /six/i.test(explicitPrefix[1]!)
        ? 6
        : /nine/i.test(explicitPrefix[1]!)
          ? 9
          : /month\s+ended/i.test(explicitPrefix[1]!) && !/months/i.test(explicitPrefix[1]!)
            ? 1
            : 12
    : 12;
  const datePart = explicitPrefix ? stripped.slice(explicitPrefix[0].length).trim() : stripped.replace(/^(?:as\s+of|as\s+at)\s+/i, "").trim();

  const buildDate = (yr: number, mo: number, day: number): ParsedTelPeriod => ({
    granularity: explicitMonths === 3 ? "QUARTER" : explicitMonths === 6 ? "HALF" : explicitMonths === 9 ? "M9" : explicitMonths === 1 ? "MONTH" : "YEAR",
    seq: explicitMonths === 3 ? yr * 4 + Math.floor((mo - 1) / 3) : explicitMonths === 6 ? yr * 2 + (mo <= 6 ? 0 : 1) : explicitMonths === 1 ? yr * 12 + (mo - 1) : yr,
    endSortKey: yr * 10000 + mo * 100 + day,
    monthsInPeriod: explicitMonths,
  });
  const iso = /^((?:19|20)\d{2})-(\d{2})-(\d{2})$/.exec(datePart);
  if (iso) return buildDate(Number(iso[1]), Number(iso[2]), Number(iso[3]));
  const m = /^(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\s+(\d{1,2}),?\s+((?:19|20)\d{2})$/i.exec(
    datePart,
  );
  if (m) {
    const mo = monMap[m[1]!.slice(0, 3).toLowerCase()] ?? 12;
    return buildDate(Number(m[3]), mo, Number(m[2]));
  }
  return null;
}

const TEL_BENCHMARK_RE = /\b(?:target|guidance|budget|minimum|covenant\s+max|ceiling|threshold|forecast\s+range|midpoint|prior\s+year\s+change|yoy|%\s*change|variance)\b/i;

// RT56-04: 4-tier priority ranking (total/blended/consolidated=3, unqualified=2, postpaid/premium=1, prepaid/segment/adjusted=0)!
function rowPriorityRank(lNoParen: string): number {
  if (/\b(?:total|blended|consolidated|combined)\b/i.test(lNoParen) && !/\bprepaid\b/i.test(lNoParen)) return 3;
  if (/\b(?:prepaid|legacy|wholesale|reseller|mvno)\b/i.test(lNoParen)) return 0;
  if (/\b(?:postpaid|premium|retail|consumer|business|broadband|video)\b/i.test(lNoParen)) return 1;
  return 2;
}

function classifyTelecomRow(rawLabel: string): { key: TelKey; priority: number } | null {
  const l = normalizeLabel(rawLabel);
  if (!l || l.length > 180) return null;
  if (/^(?:note|memo)\b/i.test(l)) return null;
  const lClean = stripOnlyUnitParens(l);
  const lNoParen = lClean.replace(/[()]/g, " ").replace(/\s+/g, " ").trim();
  if (TEL_BENCHMARK_RE.test(lNoParen)) return null;

  const prio = rowPriorityRank(lNoParen);

  // 1. Ratios, Multiples, Per-Sub Metrics FIRST
  if (
    /\b(?:(?:monthly|annual|postpaid|prepaid|phone|subscriber|customer|wireless|broadband|blended|total)?\s*churn(?:\s+rate)?)\b/i.test(
      lNoParen,
    ) &&
    !/\b(?:subscribers?|customers?|count|volume|disconnections?|memberships?)\b/i.test(lNoParen)
  ) {
    return { key: "CHURN_RATE", priority: prio };
  }
  if (/\b(?:ltv\s*(?:\/|to|:)\s*(?:sac|cac|cpga))\b/i.test(lNoParen)) return { key: "LTV_SAC", priority: prio };
  if (/\b(?:(?:tower\s+)?tenancy\s+ratio|tenants?\s+per\s+tower|collocation\s+ratio)\b/i.test(lNoParen)) return { key: "TENANCY_RATIO", priority: prio };
  if (/\b(?:(?:adjusted\s+)?oibda\s+margin|telecom\s+ebitda\s+margin)\b/i.test(lNoParen)) {
    return { key: "OIBDA_MARGIN", priority: /\badjusted\b/i.test(lNoParen) ? 1 : 2 };
  }
  if (/\b(?:capex\s+intensity|capital\s+(?:expenditure|intensity)(?:\s+ratio|\s+%\s+of\s+revenue)?|capex\s*(?:\/|as\s+a?\s*%\s+of)\s*revenue)\b/i.test(lNoParen)) {
    return { key: "CAPEX_INTENSITY", priority: prio };
  }
  if (/\b(?:(?:service\s+)?gross\s+margin)\b/i.test(lNoParen) && !/\b(?:dollar|amount)\b/i.test(lNoParen)) {
    return { key: "GROSS_MARGIN", priority: prio };
  }
  if (/\b(?:(?:monthly|annual|postpaid|prepaid|blended|wireless|broadband|total)?\s*arpu|average\s+revenue\s+per\s+(?:user|subscriber|unit|membership))\b/i.test(lNoParen)) {
    return { key: "ARPU", priority: prio };
  }
  if (/\b(?:(?:monthly|annual|postpaid|blended|total)?\s*arpa|average\s+revenue\s+per\s+account)\b/i.test(lNoParen)) {
    return { key: "ARPA", priority: prio };
  }
  if (/\b(?:(?:subscriber|customer)\s+(?:lifetime\s+value|\bltv\b)|\bltv\b)\b/i.test(lNoParen) && !/\b(?:loan|mortgage|cre)\b/i.test(lNoParen)) {
    return { key: "LTV", priority: prio };
  }
  if (
    /\b(?:(?:subscriber|customer)\s+acquisition\s+cost\s+per\s+(?:gross\s+add|sub|user)|\bsac\b(?:\s+per\s+(?:add|sub))?|\bcpga\b|cost\s+per\s+gross\s+add(?:ition)?)\b/i.test(
      lNoParen,
    ) &&
    !/\b(?:expense|total\s+sac|spend)\b/i.test(lNoParen)
  ) {
    return { key: "SAC", priority: prio };
  }

  if (/%|\b(?:ratio|margin|pct|percent|multiple|rate|bps|per\s+share|eps)\b/i.test(lNoParen)) return null;

  // 2. Subscriber Waterfall & Accounts (RT56-04 & RT56-10: support "Total Beginning", "Paid Memberships", "Premium Subscribers", "Prepaid")
  const SUB_TYPE = `(?:(?:paid|postpaid|prepaid|premium|total|wireless|broadband|streaming)\\s+)*`;
  const SUB_ENTITY = `(?:subscribers?|customers?|connections?|lines?|memberships?|members?)`;
  if (new RegExp(`\\b(?:total\\s+|consolidated\\s+)?(?:beginning|opening|start(?:ing)?)\\s+${SUB_TYPE}${SUB_ENTITY}\\b`, "i").test(lNoParen)) {
    return { key: "BEG_SUBS", priority: prio };
  }
  if (new RegExp(`\\b(?:total\\s+|consolidated\\s+)?(?:ending|closing)\\s+${SUB_TYPE}${SUB_ENTITY}\\b`, "i").test(lNoParen)) {
    return { key: "END_SUBS", priority: prio };
  }
  if (new RegExp(`\\b(?:total\\s+|consolidated\\s+)?average\\s+${SUB_TYPE}${SUB_ENTITY}\\b`, "i").test(lNoParen)) {
    return { key: "AVG_SUBS", priority: prio };
  }
  if (/\b(?:(?:total\s+)?average\s+(?:postpaid\s+|total\s+)?accounts?)\b/i.test(lNoParen)) {
    return { key: "AVG_ACCOUNTS", priority: prio };
  }
  if (/\b(?:(?:total\s+|consolidated\s+)?(?:(?:postpaid|prepaid|premium|paid|subscriber)\s+)?gross\s+(?:(?:subscriber|postpaid|prepaid|paid|premium)\s+)?add(?:ition)?s?)\b/i.test(lNoParen)) {
    return { key: "GROSS_ADDS", priority: prio };
  }
  if (/\b(?:(?:total\s+|consolidated\s+)?(?:(?:postpaid|prepaid|premium|paid|subscriber)\s+)?net\s+(?:(?:subscriber|postpaid|prepaid|paid|premium)\s+)?add(?:ition)?s?)\b/i.test(lNoParen)) {
    return { key: "NET_ADDS", priority: prio };
  }
  if (/\b(?:(?:total\s+|consolidated\s+)?(?:(?:subscriber|postpaid|prepaid|premium)\s+)?disconnections?|deactivations?|churned\s+(?:subscribers?|customers?|lines?|memberships?)|voluntary\s+and\s+involuntary\s+churn)\b/i.test(lNoParen)) {
    return { key: "DISCONNECTS", priority: prio };
  }

  // 3. Tower Infrastructure Counts
  if (/\b(?:(?:total\s+)?(?:cell\s+|wireless\s+|communications?\s+)?towers?|(?:total\s+)?tower\s+sites?)\b/i.test(lNoParen) && !/\b(?:revenue|rent|cost|expense|capex)\b/i.test(lNoParen)) {
    return { key: "TOWERS", priority: prio };
  }
  if (/\b(?:(?:total\s+|billed\s+)?(?:tower\s+)?tenants?|billed\s+lease\s+agreements?)\b/i.test(lNoParen) && !/\b(?:revenue|improvement|allowance|lease\s+rollover)\b/i.test(lNoParen)) {
    return { key: "TENANTS", priority: prio };
  }

  // 4. Telecom P&L, Acquisition Expense, OIBDA, CapEx & OFCF (RT56-10: support "Subscription Revenue" & "SAC Expense"!)
  if (
    /\b(?:(?:total\s+)?(?:(?:wireless|broadband|subscription|streaming|premium)\s+)?service\s+revenues?|(?:total\s+)?(?:premium\s+)?subscription\s+revenues?)\b/i.test(
      lNoParen,
    ) &&
    !/\b(?:equipment|handset|other)\b/i.test(lNoParen)
  ) {
    return { key: "SERVICE_REV", priority: prio };
  }
  if (/\b(?:total\s+(?:operating\s+)?revenues?)\b/i.test(lNoParen)) return { key: "TOTAL_REV", priority: prio };
  if (/\b(?:(?:total\s+)?(?:subscriber|customer)\s+acquisition\s+(?:expense|costs?|spend)|(?:total\s+)?sac\s+(?:expense|costs?|spend)|total\s+sac|equipment\s+subsidies\s+and\s+sac)\b/i.test(lNoParen)) {
    return { key: "SAC_EXPENSE", priority: prio };
  }
  if (/\b(?:operating\s+free\s+cash\s+flow|\bofcf\b|oibda\s*-\s*capex|oibda\s+less\s+capex)\b/i.test(lNoParen)) {
    return { key: "OFCF", priority: prio };
  }
  if (/\b(?:(?:adjusted\s+)?oibda|telecom\s+ebitda|broadcast\s+oibda)\b/i.test(lNoParen)) {
    return { key: "OIBDA", priority: /\badjusted\b/i.test(lNoParen) ? 1 : 2 };
  }
  if (/\b(?:(?:total\s+)?capital\s+expenditures?|\bcapex\b|network\s+capex)\b/i.test(lNoParen) && !/\b(?:intensity|ratio|maintenance\s+capex)\b/i.test(lNoParen)) {
    return { key: "CAPEX", priority: prio };
  }

  return null;
}

interface ExtractedCell {
  value: number;
  rawValue: number;
  label: string;
  ref: TelecomCellRef;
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
      if (parseTelPeriodOrder(text)) {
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

function emptyReport(sourceName: string, currency: string, warnings: string[]): TelecomAuditReport {
  return {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    currency,
    overallStatus: "INCOMPLETE",
    metrics: {
      standardLabel: "FCC / US GAAP Telecom",
      periodCount: 0,
      hasSubscriberWaterfall: false,
      hasUnitEcon: false,
      hasInfraCash: false,
    },
    schedule: [],
    checks: [],
    passCount: 0,
    warningCount: 0,
    failCount: 0,
    warnings,
  };
}

export function runTelecomSubAudit(
  input: { xlsxModel?: XlsxWorkbookModel; pdfModel?: PdfExtractionResult },
  opts?: TelecomAuditOptions,
): TelecomAuditReport {
  const wb = input.xlsxModel;
  const sourceName = wb?.fileName ?? input.pdfModel?.fileName ?? "unknown";
  const warnings: string[] = [];
  const safeMat =
    opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0 ? opts.materiality : undefined;
  const wbCurrency = opts?.currency?.toUpperCase() ?? "USD";

  if (!wb || wb.sheets.length === 0) {
    return emptyReport(sourceName, wbCurrency, warnings);
  }

  const checks: TelecomAuditCheck[] = [];
  const schedule: TelecomPeriodSchedule[] = [];
  let checkSeq = 1;
  const pushCheck = (c: Omit<TelecomAuditCheck, "id">) => {
    checks.push({ id: `TEL-${checkSeq++}`, ...c });
  };

  let anySheetMatched = false;
  let hasSubscriberWaterfall = false;
  let hasUnitEcon = false;
  let hasInfraCash = false;
  let hasAnyIfrs = false;
  let hasAnyUs = false;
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
    const sheetContext = isTelecomContext(bannerText);
    const nonTelContext = isNonTelecomContext(bannerText);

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

    const matchedRows: Array<{
      row: number;
      label: string;
      key: TelKey;
      priority: number;
      sectionMoneyScale?: number;
      sectionSubScale?: number;
      sectionTowerScale?: number;
    }> = [];
    const distinctKeys = new Set<TelKey>();
    let activeSectionMoneyScale: number | undefined = undefined;
    let activeSectionSubScale: number | undefined = undefined;
    let activeSectionTowerScale: number | undefined = undefined;
    let consecutiveBlanks = 0;

    for (let r = headerInfo.headerRow + 1; r < sheet.rowCount; r++) {
      const lblCell = sheet.cells.get(`${colIdxToLetters(headerInfo.labelCol)}${r + 1}`);
      const lbl = lblCell ? String(lblCell.evaluatedValue ?? lblCell.cachedValue ?? "").trim() : "";
      if (!lbl) {
        consecutiveBlanks++;
        if (consecutiveBlanks >= 2) {
          activeSectionMoneyScale = undefined;
          activeSectionSubScale = undefined;
          activeSectionTowerScale = undefined;
        }
        continue;
      }
      consecutiveBlanks = 0;

      const rowHasNumericData = periodCols.some((pc) => {
        const c = sheet.cells.get(`${colIdxToLetters(pc.col)}${r + 1}`);
        return cellNumericValue(c) !== null || cellErrorCode(c) !== null;
      });
      if (!rowHasNumericData) {
        const isSubHdr = /\b(?:subscribers?|subs?|customers?|accounts?|lines?|memberships?|waterfall)\b/i.test(lbl);
        const isTowerHdr = /\b(?:towers?|sites?|tenants?)\b/i.test(lbl);
        const isMoneyHdr = /[$€£¥₹₩]|\b(?:usd|eur|gbp|revenue|cost|expense|capex|oibda|ofcf|sac|financial)\b/i.test(lbl);
        const secMoney = inferMoneyScaleFromText(lbl);
        const secSub = inferSubCountScaleFromText(lbl, true);
        const secTower = inferTowerCountScaleFromText(lbl, true);
        if (/\b(?:actual|exact|raw|unscaled)\b/i.test(lbl)) {
          activeSectionMoneyScale = 1;
          activeSectionSubScale = 1;
          activeSectionTowerScale = 1;
        } else {
          if (isSubHdr) activeSectionSubScale = secSub ?? undefined;
          if (isTowerHdr) activeSectionTowerScale = secTower ?? undefined;
          if (isMoneyHdr || (!isSubHdr && !isTowerHdr)) {
            activeSectionMoneyScale = secMoney !== 1 ? secMoney : undefined;
          }
          if (!isSubHdr && !isTowerHdr) {
            activeSectionSubScale = undefined;
            activeSectionTowerScale = undefined;
          }
        }
        continue;
      }

      const cls = classifyTelecomRow(lbl);
      if (cls) {
        matchedRows.push({
          row: r,
          label: lbl,
          key: cls.key,
          priority: cls.priority,
          sectionMoneyScale: activeSectionMoneyScale,
          sectionSubScale: activeSectionSubScale,
          sectionTowerScale: activeSectionTowerScale,
        });
        distinctKeys.add(cls.key);
      }
    }

    // RT56-09: Reject non-telecom B2B SaaS / CRE / REIT workbooks unless a genuine telecom anchor exists!
    const hasHardTelecomAnchor =
      distinctKeys.has("ARPU") ||
      distinctKeys.has("ARPA") ||
      distinctKeys.has("OIBDA") ||
      distinctKeys.has("SAC") ||
      distinctKeys.has("TENANCY_RATIO") ||
      distinctKeys.has("TOWERS") ||
      distinctKeys.has("GROSS_ADDS") ||
      distinctKeys.has("DISCONNECTS") ||
      distinctKeys.has("NET_ADDS");
    if (nonTelContext && !sheetContext && !hasHardTelecomAnchor) continue;
    const minKeys = sheetContext ? 2 : 3;
    const hasSubLabel = matchedRows.some((mr) => /\b(?:subscriber|postpaid|prepaid|membership|wireless|broadband|cable|telecom)\b/i.test(mr.label));
    const hasCoreAnchor =
      hasHardTelecomAnchor ||
      ((sheetContext || hasSubLabel) && (distinctKeys.has("BEG_SUBS") || distinctKeys.has("CHURN_RATE") || distinctKeys.has("CAPEX_INTENSITY") || distinctKeys.has("OFCF")));
    if (distinctKeys.size < minKeys || !hasCoreAnchor) continue;

    anySheetMatched = true;
    const sheetMoneyScale = inferMoneyScaleFromText(bannerText);
    // RT56-06: Separate subscriber banner scale and tower banner scale so neither corrupts the other!
    const sheetSubScale = inferSubCountScaleFromText(bannerText, false) ?? sheetMoneyScale;
    const sheetTowerScale = inferTowerCountScaleFromText(bannerText, false) ?? 1;
    const effectiveMaxMoneyScale = Math.max(
      sheetMoneyScale,
      ...matchedRows.map((mr) =>
        PCT_KEYS.has(mr.key) || PER_SUB_MONEY_KEYS.has(mr.key) || MULT_KEYS.has(mr.key) || SUB_COUNT_KEYS.has(mr.key) || TOWER_COUNT_KEYS.has(mr.key)
          ? 1
          : Math.max(mr.sectionMoneyScale ?? 1, inferMoneyScaleFromText(mr.label)),
      ),
    );
    const effectiveMaxSubScale = Math.max(
      sheetSubScale,
      ...matchedRows.map((mr) =>
        SUB_COUNT_KEYS.has(mr.key) ? Math.max(mr.sectionSubScale ?? 1, inferSubCountScaleFromText(mr.label, true) ?? 1) : 1,
      ),
    );
    const sheetCurrency = opts?.currency?.toUpperCase() ?? detectCurrencyFromText(bannerText) ?? wbCurrency;
    seenCurrencies.add(sheetCurrency);
    if (!primaryCurrency) primaryCurrency = sheetCurrency;
    if (!primarySheetName) primarySheetName = sheet.name;

    const sheetIfrs = isIfrsTelContext(bannerText);
    if (sheetIfrs) hasAnyIfrs = true;
    else hasAnyUs = true;

    const moneyTol = safeMat !== undefined ? safeMat : Math.max(0.01 * effectiveMaxMoneyScale, 1);
    const subTol = Math.max(0.01 * effectiveMaxSubScale, 1);
    const tolMoney = (exp: number, act: number) => Math.max(moneyTol, 1e-9 * Math.max(1, effectiveMaxMoneyScale, Math.abs(exp), Math.abs(act)));
    const tolSub = (exp: number, act: number) => Math.max(subTol, 1e-9 * Math.max(1, effectiveMaxSubScale, Math.abs(exp), Math.abs(act)));
    const tolPct = 0.0015; // 15 bps display rounding
    const tolPerSub = ZERO_DECIMAL_CCYS.has(sheetCurrency.toUpperCase()) ? 1.0 : 0.025;
    const tolMult = 0.025; // 0.025x display rounding

    const periodSnapshots: Array<{ period: string; colIdx: number; m: Map<TelKey, ExtractedCell>; errKeys: Set<TelKey>; parsed: ParsedTelPeriod | null }> = [];
    for (let pcIdx = 0; pcIdx < periodCols.length; pcIdx++) {
      const pc = periodCols[pcIdx]!;
      const period = pc.label;
      const colLet = colIdxToLetters(pc.col);
      const m = new Map<TelKey, ExtractedCell>();
      const mPrio = new Map<TelKey, number>();
      const errKeys = new Set<TelKey>();

      for (const mr of matchedRows) {
        const addr = `${colLet}${mr.row + 1}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const err = cellErrorCode(cell);
        if (err) {
          errKeys.add(mr.key);
          pushCheck({
            kind: "TEL_EVAL_ERROR",
            accountKey: `${mr.key}_ERR`,
            sheet: sheet.name,
            period,
            title: `Formula Error (${err}) on ${mr.label} (${period})`,
            status: "FAIL",
            severity: "RED",
            formattedExpected: "Finite numeric value",
            formattedActual: err,
            detail: `Cell ${sheet.name}!${addr} (${mr.label}) evaluated to ${err} — halts affected telecom/subscriber checks.`,
            refs: [{ sheet: sheet.name, address: addr, label: mr.label }],
          });
          continue;
        }
        const isPct = PCT_KEYS.has(mr.key);
        const labelHasPctCue = /\(\s*%\s*\)|\bin\s*%\b/i.test(mr.label);
        const isMargin = mr.key === "GROSS_MARGIN" || mr.key === "OIBDA_MARGIN";
        const rawNum = cellNumericValue(cell, isPct, { isMargin, labelHasPctCue });
        if (rawNum === null) continue;
        let val: number;
        if (isPct || PER_SUB_MONEY_KEYS.has(mr.key) || MULT_KEYS.has(mr.key)) {
          val = rawNum;
        } else if (SUB_COUNT_KEYS.has(mr.key)) {
          const localCntScale = inferSubCountScaleFromText(mr.label, true);
          val = rawNum * (localCntScale ?? mr.sectionSubScale ?? sheetSubScale);
        } else if (TOWER_COUNT_KEYS.has(mr.key)) {
          const localCntScale = inferTowerCountScaleFromText(mr.label, true);
          val = rawNum * (localCntScale ?? mr.sectionTowerScale ?? sheetTowerScale);
        } else {
          const localScale = inferMoneyScaleFromText(mr.label);
          val = rawNum * (localScale !== 1 ? localScale : mr.sectionMoneyScale ?? sheetMoneyScale);
        }
        // RT56-04 & RT56-16: Higher-tier priority beats earlier lower-tier match AND logs a clear informational warning!
        if (m.has(mr.key)) {
          const prevPrio = mPrio.get(mr.key) ?? 0;
          if (mr.priority > prevPrio) {
            const prevLbl = m.get(mr.key)!.label;
            warnings.push(`Sheet "${sheet.name}" (${period}) preferred higher-priority ${mr.key} ("${mr.label}") over earlier "${prevLbl}".`);
            m.set(mr.key, { value: val, rawValue: rawNum, label: mr.label, ref: { sheet: sheet.name, address: addr, label: mr.label } });
            mPrio.set(mr.key, mr.priority);
            continue;
          }
          warnings.push(`Sheet "${sheet.name}" (${period}) has duplicate row matching ${mr.key} ("${mr.label}") — keeping first occurrence.`);
          continue;
        }
        m.set(mr.key, { value: val, rawValue: rawNum, label: mr.label, ref: { sheet: sheet.name, address: addr, label: mr.label } });
        mPrio.set(mr.key, mr.priority);
      }
      periodSnapshots.push({ period, colIdx: pcIdx, m, errKeys, parsed: parseTelPeriodOrder(period) });
    }

    // Chronological order for subscriber carryforward!
    const chronoSnapshots = [...periodSnapshots].sort((a, b) => {
      const ka = a.parsed?.endSortKey ?? a.colIdx;
      const kb = b.parsed?.endSortKey ?? b.colIdx;
      return ka - kb;
    });

    for (let sIdx = 0; sIdx < chronoSnapshots.length; sIdx++) {
      const { period, m, errKeys, parsed } = chronoSnapshots[sIdx]!;
      if (m.size === 0 && errKeys.size === 0) continue;
      const hasErr = (...keys: TelKey[]) => keys.some((k) => errKeys.has(k));
      const monthsInPeriod = parsed?.monthsInPeriod ?? 12;

      const begSubs = m.get("BEG_SUBS");
      const grossAdds = m.get("GROSS_ADDS");
      const disconnects = m.get("DISCONNECTS");
      const netAdds = m.get("NET_ADDS");
      const endSubs = m.get("END_SUBS");
      const avgSubs = m.get("AVG_SUBS");
      const avgAccts = m.get("AVG_ACCOUNTS");
      const churnRate = m.get("CHURN_RATE");
      const churnIsAnnual = churnRate ? /\bannual\b/i.test(churnRate.label) : false;

      const svcRev = m.get("SERVICE_REV");
      const totRev = m.get("TOTAL_REV");
      const arpu = m.get("ARPU");
      const arpuIsAnnual = arpu ? /\bannual\b/i.test(arpu.label) : false;
      const arpa = m.get("ARPA");
      const grossMargin = m.get("GROSS_MARGIN");
      const sacExp = m.get("SAC_EXPENSE");
      const sac = m.get("SAC");
      const ltv = m.get("LTV");
      const ltvSac = m.get("LTV_SAC");

      const oibda = m.get("OIBDA");
      const oibdaMargin = m.get("OIBDA_MARGIN");
      const capex = m.get("CAPEX");
      const capexInt = m.get("CAPEX_INTENSITY");
      const ofcf = m.get("OFCF");
      const towers = m.get("TOWERS");
      const tenants = m.get("TENANTS");
      const tenancy = m.get("TENANCY_RATIO");

      // RT56-12: Halt AVG_SUBS fallback when AVG_SUBS itself has an error!
      const effAvgSubs = hasErr("AVG_SUBS")
        ? undefined
        : avgSubs
          ? avgSubs.value
          : !hasErr("BEG_SUBS", "END_SUBS") && begSubs && endSubs
            ? (begSubs.value + endSubs.value) / 2
            : undefined;
      const effAvgSubsRefs: TelecomCellRef[] = avgSubs
        ? [avgSubs.ref]
        : [begSubs?.ref, endSubs?.ref].filter((x): x is TelecomCellRef => Boolean(x));

      schedule.push({
        sheet: sheet.name,
        currency: sheetCurrency,
        period,
        periodIndex: schedule.length,
        monthsInPeriod,
        moneyTol,
        subTol,
        begSubscribers: begSubs?.value,
        grossAdditions: grossAdds?.value,
        disconnections: disconnects?.value,
        netAdditions: netAdds?.value,
        endSubscribers: endSubs?.value,
        avgSubscribers: effAvgSubs,
        avgAccounts: avgAccts?.value,
        monthlyChurnRate: churnRate ? (churnIsAnnual ? churnRate.value / 12 : churnRate.value) : undefined,
        churnIsAnnual,
        serviceRevenue: svcRev?.value,
        totalRevenue: totRev?.value,
        arpu: arpu?.value,
        arpuIsAnnual,
        arpa: arpa?.value,
        grossMargin: grossMargin?.value,
        sacExpense: sacExp?.value,
        sac: sac?.value,
        subscriberLtv: ltv?.value,
        ltvToSac: ltvSac?.value,
        oibda: oibda?.value,
        oibdaMargin: oibdaMargin?.value,
        capex: capex?.value,
        capexIntensity: capexInt?.value,
        ofcf: ofcf?.value,
        totalTowers: towers?.value,
        billedTenants: tenants?.value,
        tenancyRatio: tenancy?.value,
        refs: Array.from(m.values()).map((v) => v.ref),
      });

      // Domain Guards (RT56-05 & RT56-11: complete domain bounds across all keys!)
      const guardNonNeg = (cell: ExtractedCell | undefined, key: TelKey, name: string, kind: TelecomCheckKind, fmtFn: (v: number) => string) => {
        if (!hasErr(key) && cell && cell.value < -1e-6) {
          pushCheck({
            kind,
            accountKey: `${key}_DOMAIN`,
            sheet: sheet.name,
            period,
            title: `Invalid Negative ${name} (${period})`,
            status: "FAIL",
            severity: "RED",
            formattedExpected: ">= 0",
            formattedActual: fmtFn(cell.value),
            detail: `${name} (${fmtFn(cell.value)}) cannot be negative.`,
            refs: [cell.ref],
          });
        }
      };
      const guardPositive = (cell: ExtractedCell | undefined, key: TelKey, name: string, kind: TelecomCheckKind, fmtFn: (v: number) => string) => {
        if (!hasErr(key) && cell && cell.value <= 0) {
          pushCheck({
            kind,
            accountKey: `${key}_DOMAIN`,
            sheet: sheet.name,
            period,
            title: `Invalid Non-Positive ${name} (${period})`,
            status: "FAIL",
            severity: "RED",
            formattedExpected: "> 0",
            formattedActual: fmtFn(cell.value),
            detail: `${name} (${fmtFn(cell.value)}) must be strictly positive.`,
            refs: [cell.ref],
          });
        }
      };
      const fmtCcyLocal = (v: number) => fmtCurrency(v, sheetCurrency);
      const fmtSubMoney = (v: number) => fmtPerSub(v, sheetCurrency);
      guardNonNeg(begSubs, "BEG_SUBS", "Beginning Subscribers", "TEL_SUBSCRIBER_PROOF", fmtSubs);
      guardNonNeg(grossAdds, "GROSS_ADDS", "Gross Additions", "TEL_SUBSCRIBER_PROOF", fmtSubs);
      guardNonNeg(endSubs, "END_SUBS", "Ending Subscribers", "TEL_SUBSCRIBER_PROOF", fmtSubs);
      guardPositive(avgSubs, "AVG_SUBS", "Average Subscribers", "TEL_SUBSCRIBER_PROOF", fmtSubs);
      guardPositive(avgAccts, "AVG_ACCOUNTS", "Average Accounts", "TEL_SUBSCRIBER_PROOF", fmtSubs);
      guardNonNeg(svcRev, "SERVICE_REV", "Service Revenue", "TEL_UNIT_ECON_PROOF", fmtCcyLocal);
      guardPositive(totRev, "TOTAL_REV", "Total Revenue", "TEL_INFRA_CASH_PROOF", fmtCcyLocal);
      guardNonNeg(arpu, "ARPU", "ARPU", "TEL_UNIT_ECON_PROOF", fmtSubMoney);
      guardNonNeg(arpa, "ARPA", "ARPA", "TEL_UNIT_ECON_PROOF", fmtSubMoney);
      guardNonNeg(sac, "SAC", "SAC / CPGA", "TEL_UNIT_ECON_PROOF", fmtSubMoney);
      guardNonNeg(ltv, "LTV", "Subscriber LTV", "TEL_UNIT_ECON_PROOF", fmtSubMoney);
      guardNonNeg(ltvSac, "LTV_SAC", "LTV / SAC Ratio", "TEL_UNIT_ECON_PROOF", fmtMult);
      guardNonNeg(capexInt, "CAPEX_INTENSITY", "CapEx Intensity", "TEL_INFRA_CASH_PROOF", fmtPct);
      guardPositive(towers, "TOWERS", "Total Towers", "TEL_INFRA_CASH_PROOF", fmtSubs);
      guardNonNeg(tenants, "TENANTS", "Billed Tenants", "TEL_INFRA_CASH_PROOF", fmtSubs);
      guardNonNeg(tenancy, "TENANCY_RATIO", "Tower Tenancy Ratio", "TEL_INFRA_CASH_PROOF", fmtMult);

      if (!hasErr("CHURN_RATE") && churnRate && (churnRate.value < 0 || churnRate.value > 1.0001)) {
        pushCheck({
          kind: "TEL_SUBSCRIBER_PROOF",
          accountKey: "CHURN_RATE_DOMAIN",
          sheet: sheet.name,
          period,
          title: `Impossible Churn Rate (${fmtPct(churnRate.value)}) (${period})`,
          status: "FAIL",
          severity: "RED",
          formattedExpected: "0.00% .. 100.00%",
          formattedActual: fmtPct(churnRate.value),
          detail: `Churn Rate (${fmtPct(churnRate.value)}) must be between 0% and 100%.`,
          refs: [churnRate.ref],
        });
      }
      if (!hasErr("GROSS_MARGIN") && grossMargin && (grossMargin.value < 0 || grossMargin.value > 1.0001)) {
        pushCheck({
          kind: "TEL_UNIT_ECON_PROOF",
          accountKey: "GROSS_MARGIN_DOMAIN",
          sheet: sheet.name,
          period,
          title: `Invalid Service Gross Margin (${fmtPct(grossMargin.value)}) (${period})`,
          status: "FAIL",
          severity: "RED",
          formattedExpected: "0.00% .. 100.00%",
          formattedActual: fmtPct(grossMargin.value),
          detail: `Service Gross Margin (${fmtPct(grossMargin.value)}) must be between 0% and 100%.`,
          refs: [grossMargin.ref],
        });
      }
      if (!hasErr("OIBDA_MARGIN") && oibdaMargin && oibdaMargin.value > 1.0001) {
        pushCheck({
          kind: "TEL_INFRA_CASH_PROOF",
          accountKey: "OIBDA_MARGIN_DOMAIN",
          sheet: sheet.name,
          period,
          title: `Invalid OIBDA Margin > 100% (${fmtPct(oibdaMargin.value)}) (${period})`,
          status: "FAIL",
          severity: "RED",
          formattedExpected: "<= 100.00%",
          formattedActual: fmtPct(oibdaMargin.value),
          detail: `OIBDA Margin (${fmtPct(oibdaMargin.value)}) cannot exceed 100% of revenue.`,
          refs: [oibdaMargin.ref],
        });
      }
      if (
        !hasErr("BEG_SUBS", "GROSS_ADDS", "DISCONNECTS") &&
        begSubs &&
        grossAdds &&
        disconnects &&
        Math.abs(disconnects.value) > begSubs.value + grossAdds.value + subTol
      ) {
        pushCheck({
          kind: "TEL_SUBSCRIBER_PROOF",
          accountKey: "DISCONNECTS_EXCEED_POOL_DOMAIN",
          sheet: sheet.name,
          period,
          title: `Impossible Disconnections > Available Subscriber Pool (${period})`,
          status: "FAIL",
          severity: "RED",
          formattedExpected: `<= ${fmtSubs(begSubs.value + grossAdds.value)}`,
          formattedActual: fmtSubs(Math.abs(disconnects.value)),
          detail: `Disconnections (${fmtSubs(Math.abs(disconnects.value))}) exceed Beginning + Gross Adds (${fmtSubs(begSubs.value + grossAdds.value)}).`,
          refs: [begSubs.ref, grossAdds.ref, disconnects.ref],
        });
      }

      // ── CHECK 1: Subscriber Waterfall, Carryforward & Monthly Churn ──
      if (!hasErr("GROSS_ADDS", "DISCONNECTS", "NET_ADDS") && grossAdds && disconnects && netAdds) {
        hasSubscriberWaterfall = true;
        const expNet = grossAdds.value - Math.abs(disconnects.value);
        const ok = Math.abs(netAdds.value - expNet) <= tolSub(expNet, netAdds.value);
        pushCheck({
          kind: "TEL_SUBSCRIBER_PROOF",
          accountKey: "TEL_NET_ADDS_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Net Subscriber Additions Proof (${period})` : `Net Subscriber Additions Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expNet,
          actualValue: netAdds.value,
          formattedExpected: fmtSubs(expNet),
          formattedActual: fmtSubs(netAdds.value),
          detail: ok
            ? `Gross Additions (${fmtSubs(grossAdds.value)}) − Disconnections (${fmtSubs(Math.abs(disconnects.value))}) ties to Net Adds (${fmtSubs(netAdds.value)}).`
            : `Expected Net Additions ${fmtSubs(expNet)}, but schedule reports ${fmtSubs(netAdds.value)}.`,
          refs: [grossAdds.ref, disconnects.ref, netAdds.ref],
        });
      }

      if (!hasErr("BEG_SUBS", "END_SUBS") && begSubs && endSubs) {
        if (!hasErr("GROSS_ADDS", "DISCONNECTS") && grossAdds && disconnects) {
          hasSubscriberWaterfall = true;
          const expEnd = begSubs.value + grossAdds.value - Math.abs(disconnects.value);
          const ok = Math.abs(endSubs.value - expEnd) <= tolSub(expEnd, endSubs.value);
          pushCheck({
            kind: "TEL_SUBSCRIBER_PROOF",
            accountKey: "TEL_SUB_ROLLFORWARD_PROOF",
            sheet: sheet.name,
            period,
            title: ok ? `Subscriber Rollforward Proof (${period})` : `Subscriber Rollforward Break (${period})`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: expEnd,
            actualValue: endSubs.value,
            formattedExpected: fmtSubs(expEnd),
            formattedActual: fmtSubs(endSubs.value),
            detail: ok
              ? `Beg (${fmtSubs(begSubs.value)}) + Gross Adds (${fmtSubs(grossAdds.value)}) − Disconnects (${fmtSubs(Math.abs(disconnects.value))}) ties to End (${fmtSubs(endSubs.value)}).`
              : `Expected Ending Subscribers ${fmtSubs(expEnd)}, but schedule reports ${fmtSubs(endSubs.value)}.`,
            refs: [begSubs.ref, grossAdds.ref, disconnects.ref, endSubs.ref],
          });
        } else if (!hasErr("NET_ADDS") && netAdds) {
          hasSubscriberWaterfall = true;
          const expEnd = begSubs.value + netAdds.value;
          const ok = Math.abs(endSubs.value - expEnd) <= tolSub(expEnd, endSubs.value);
          pushCheck({
            kind: "TEL_SUBSCRIBER_PROOF",
            accountKey: "TEL_SUB_ROLLFORWARD_PROOF",
            sheet: sheet.name,
            period,
            title: ok ? `Subscriber Rollforward Proof (${period})` : `Subscriber Rollforward Break (${period})`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: expEnd,
            actualValue: endSubs.value,
            formattedExpected: fmtSubs(expEnd),
            formattedActual: fmtSubs(endSubs.value),
            detail: ok
              ? `Beginning Subscribers (${fmtSubs(begSubs.value)}) + Net Additions (${fmtSubs(netAdds.value)}) ties to Ending Subscribers (${fmtSubs(endSubs.value)}).`
              : `Expected Ending Subscribers ${fmtSubs(expEnd)}, but schedule reports ${fmtSubs(endSubs.value)}.`,
            refs: [begSubs.ref, netAdds.ref, endSubs.ref],
          });
        }
      }

      // RT56-01: Strictly carry forward ONLY contiguous full-period granularities (YEAR, HALF, QUARTER, MONTH — NEVER YTD/3M/6M/9M!)
      if (sIdx > 0 && !hasErr("BEG_SUBS") && begSubs) {
        const prevSnap = chronoSnapshots[sIdx - 1]!;
        const prevEnd = !prevSnap.errKeys.has("END_SUBS") ? prevSnap.m.get("END_SUBS") : undefined;
        const consecutive =
          prevSnap.parsed &&
          parsed &&
          CARRYFORWARD_GRANS.has(parsed.granularity) &&
          prevSnap.parsed.granularity === parsed.granularity &&
          parsed.seq - prevSnap.parsed.seq === 1;
        if (prevEnd && consecutive) {
          hasSubscriberWaterfall = true;
          const ok = Math.abs(begSubs.value - prevEnd.value) <= tolSub(prevEnd.value, begSubs.value);
          pushCheck({
            kind: "TEL_SUBSCRIBER_PROOF",
            accountKey: "TEL_SUB_CARRYFORWARD_PROOF",
            sheet: sheet.name,
            period,
            priorPeriod: prevSnap.period,
            title: ok ? `Subscriber Ending->Beginning Carryforward Proof (${period})` : `Subscriber Carryforward Break (${period})`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: prevEnd.value,
            actualValue: begSubs.value,
            formattedExpected: fmtSubs(prevEnd.value),
            formattedActual: fmtSubs(begSubs.value),
            detail: ok
              ? `Prior Ending Subscribers (${fmtSubs(prevEnd.value)}) carries forward to ${period} Beginning Subscribers (${fmtSubs(begSubs.value)}).`
              : `Expected ${period} Beginning Subscribers ${fmtSubs(prevEnd.value)} from ${prevSnap.period} Ending, got ${fmtSubs(begSubs.value)}.`,
            refs: [prevEnd.ref, begSubs.ref],
          });
        }
      }

      if (!hasErr("BEG_SUBS", "END_SUBS", "AVG_SUBS") && begSubs && endSubs && avgSubs) {
        hasSubscriberWaterfall = true;
        const expAvg = (begSubs.value + endSubs.value) / 2;
        const ok = Math.abs(avgSubs.value - expAvg) <= tolSub(expAvg, avgSubs.value);
        pushCheck({
          kind: "TEL_SUBSCRIBER_PROOF",
          accountKey: "TEL_AVG_SUBS_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Average Subscribers Proof (${period})` : `Average Subscribers Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expAvg,
          actualValue: avgSubs.value,
          formattedExpected: fmtSubs(expAvg),
          formattedActual: fmtSubs(avgSubs.value),
          detail: ok
            ? `(Beginning ${fmtSubs(begSubs.value)} + Ending ${fmtSubs(endSubs.value)}) ÷ 2 ties to Average Subscribers (${fmtSubs(avgSubs.value)}).`
            : `Expected Average Subscribers ${fmtSubs(expAvg)}, but schedule reports ${fmtSubs(avgSubs.value)}.`,
          refs: [begSubs.ref, endSubs.ref, avgSubs.ref],
        });
      }

      const compMonthlyChurn =
        !hasErr("DISCONNECTS") && disconnects && effAvgSubs !== undefined && effAvgSubs > 1e-6
          ? Math.abs(disconnects.value) / (effAvgSubs * monthsInPeriod)
          : undefined;
      if (!hasErr("CHURN_RATE") && churnRate && compMonthlyChurn !== undefined) {
        hasSubscriberWaterfall = true;
        const expChurn = churnIsAnnual ? compMonthlyChurn * 12 : compMonthlyChurn;
        const ok = Math.abs(churnRate.value - expChurn) <= tolPct;
        pushCheck({
          kind: "TEL_SUBSCRIBER_PROOF",
          accountKey: "TEL_CHURN_RATE_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `${churnIsAnnual ? "Annual" : "Monthly"} Churn Rate Proof (${period})` : `${churnIsAnnual ? "Annual" : "Monthly"} Churn Rate Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expChurn,
          actualValue: churnRate.value,
          formattedExpected: fmtPct(expChurn),
          formattedActual: fmtPct(churnRate.value),
          detail: ok
            ? `Disconnections (${fmtSubs(Math.abs(disconnects!.value))}) ÷ (Avg Subs × ${monthsInPeriod} mo) ties to ${fmtPct(churnRate.value)}.`
            : `Expected ${churnIsAnnual ? "Annual" : "Monthly"} Churn ${fmtPct(expChurn)}, but schedule reports ${fmtPct(churnRate.value)}.`,
          refs: [disconnects!.ref, ...effAvgSubsRefs, churnRate.ref],
        });
      }

      // ── CHECK 2: Monetization & Unit Economics (ARPU, ARPA, SAC, LTV, LTV/SAC) ──
      // RT56-12: Halt SERVICE_REV -> TOTAL_REV fallback when SERVICE_REV itself has a formula error!
      const revForArpu = hasErr("SERVICE_REV")
        ? undefined
        : svcRev && svcRev.value >= 0
          ? svcRev
          : !hasErr("TOTAL_REV") && totRev && totRev.value > 0
            ? totRev
            : undefined;
      const compArpuMonthly =
        revForArpu && effAvgSubs !== undefined && effAvgSubs > 1e-6 ? revForArpu.value / (effAvgSubs * monthsInPeriod) : undefined;
      if (!hasErr("ARPU") && arpu && compArpuMonthly !== undefined) {
        hasUnitEcon = true;
        const expArpu = arpuIsAnnual ? compArpuMonthly * 12 : compArpuMonthly;
        const ok = Math.abs(arpu.value - expArpu) <= Math.max(tolPerSub, 0.002 * Math.abs(expArpu));
        pushCheck({
          kind: "TEL_UNIT_ECON_PROOF",
          accountKey: "TEL_ARPU_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `${arpuIsAnnual ? "Annual" : "Monthly"} ARPU Proof (${period})` : `${arpuIsAnnual ? "Annual" : "Monthly"} ARPU Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expArpu,
          actualValue: arpu.value,
          formattedExpected: fmtPerSub(expArpu, sheetCurrency),
          formattedActual: fmtPerSub(arpu.value, sheetCurrency),
          detail: ok
            ? `Service Revenue (${fmtCurrency(revForArpu!.value, sheetCurrency)}) ÷ (Avg Subs × ${monthsInPeriod} mo) ties to ARPU (${fmtPerSub(arpu.value, sheetCurrency)}).`
            : `Expected ARPU ${fmtPerSub(expArpu, sheetCurrency)}, but schedule reports ${fmtPerSub(arpu.value, sheetCurrency)}.`,
          refs: [revForArpu!.ref, ...effAvgSubsRefs, arpu.ref],
        });
      }

      const compArpa = revForArpu && !hasErr("AVG_ACCOUNTS") && avgAccts && avgAccts.value > 1e-6 ? revForArpu.value / (avgAccts.value * monthsInPeriod) : undefined;
      if (!hasErr("ARPA") && arpa && compArpa !== undefined) {
        hasUnitEcon = true;
        const ok = Math.abs(arpa.value - compArpa) <= Math.max(tolPerSub, 0.002 * Math.abs(compArpa));
        pushCheck({
          kind: "TEL_UNIT_ECON_PROOF",
          accountKey: "TEL_ARPA_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Monthly ARPA Proof (${period})` : `Monthly ARPA Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: compArpa,
          actualValue: arpa.value,
          formattedExpected: fmtPerSub(compArpa, sheetCurrency),
          formattedActual: fmtPerSub(arpa.value, sheetCurrency),
          detail: ok
            ? `Service Revenue (${fmtCurrency(revForArpu!.value, sheetCurrency)}) ÷ (Avg Accounts × ${monthsInPeriod} mo) ties to ARPA (${fmtPerSub(arpa.value, sheetCurrency)}).`
            : `Expected ARPA ${fmtPerSub(compArpa, sheetCurrency)}, but schedule reports ${fmtPerSub(arpa.value, sheetCurrency)}.`,
          refs: [revForArpu!.ref, avgAccts!.ref, arpa.ref],
        });
      }

      const compSac = !hasErr("SAC_EXPENSE", "GROSS_ADDS") && sacExp && grossAdds && grossAdds.value > 1e-6 ? Math.abs(sacExp.value) / grossAdds.value : undefined;
      if (!hasErr("SAC") && sac && compSac !== undefined) {
        hasUnitEcon = true;
        const ok = Math.abs(sac.value - compSac) <= Math.max(tolPerSub, 0.002 * Math.abs(compSac));
        pushCheck({
          kind: "TEL_UNIT_ECON_PROOF",
          accountKey: "TEL_SAC_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Subscriber Acquisition Cost (SAC / CPGA) Proof (${period})` : `SAC / CPGA Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: compSac,
          actualValue: sac.value,
          formattedExpected: fmtPerSub(compSac, sheetCurrency),
          formattedActual: fmtPerSub(sac.value, sheetCurrency),
          detail: ok
            ? `SAC Expense (${fmtCurrency(Math.abs(sacExp!.value), sheetCurrency)}) ÷ Gross Adds (${fmtSubs(grossAdds!.value)}) ties to SAC (${fmtPerSub(sac.value, sheetCurrency)}).`
            : `Expected SAC ${fmtPerSub(compSac, sheetCurrency)}, but schedule reports ${fmtPerSub(sac.value, sheetCurrency)}.`,
          refs: [sacExp!.ref, grossAdds!.ref, sac.ref],
        });
      }

      // RT56-12 & RT56-13: Halt fallback on explicit ARPU/CHURN errors & track exact provenance refs!
      const dedupRefs = (arr: Array<TelecomCellRef | undefined>): TelecomCellRef[] => {
        const out: TelecomCellRef[] = [];
        for (const r of arr) {
          if (r && !out.some((x) => x.sheet === r.sheet && x.address === r.address)) out.push(r);
        }
        return out;
      };
      const effArpuMonthly = hasErr("ARPU")
        ? undefined
        : compArpuMonthly ?? (arpu ? (arpuIsAnnual ? arpu.value / 12 : arpu.value) : undefined);
      const effArpuRefs = compArpuMonthly !== undefined ? dedupRefs([revForArpu?.ref, ...effAvgSubsRefs, arpu?.ref]) : dedupRefs([arpu?.ref]);
      const effChurnMonthly = hasErr("CHURN_RATE")
        ? undefined
        : compMonthlyChurn ?? (churnRate ? (churnIsAnnual ? churnRate.value / 12 : churnRate.value) : undefined);
      const effChurnRefs = compMonthlyChurn !== undefined ? dedupRefs([disconnects?.ref, ...effAvgSubsRefs, churnRate?.ref]) : dedupRefs([churnRate?.ref]);
      const cellChurnMonthly = !hasErr("CHURN_RATE") && churnRate && churnRate.value > 1e-6 && churnRate.value <= 1.0001
        ? churnIsAnnual
          ? churnRate.value / 12
          : churnRate.value
        : undefined;
      const cellArpuMonthly = !hasErr("ARPU") && arpu && arpu.value >= 0 ? (arpuIsAnnual ? arpu.value / 12 : arpu.value) : undefined;

      const gmValid = !hasErr("GROSS_MARGIN") && grossMargin && grossMargin.value > 0 && grossMargin.value <= 1.0001;
      const compLtv =
        effArpuMonthly !== undefined && effChurnMonthly !== undefined && effChurnMonthly > 1e-6 && gmValid
          ? (effArpuMonthly * grossMargin!.value) / effChurnMonthly
          : undefined;
      // RT56-08: Also accept LTV computed from the tied 2-decimal displayed Churn / ARPU cell (Verizon/AT&T/NTT 0.85% vs 0.8549%)!
      const cellBasedLtv =
        gmValid &&
        cellChurnMonthly !== undefined &&
        (compMonthlyChurn === undefined || Math.abs(cellChurnMonthly - compMonthlyChurn) <= tolPct) &&
        (cellArpuMonthly ?? effArpuMonthly) !== undefined &&
        (compArpuMonthly === undefined || cellArpuMonthly === undefined || Math.abs(cellArpuMonthly - compArpuMonthly) <= Math.max(tolPerSub, 0.002 * Math.abs(compArpuMonthly)))
          ? ((cellArpuMonthly ?? effArpuMonthly)! * grossMargin!.value) / cellChurnMonthly
          : undefined;
      if (!hasErr("LTV") && ltv && compLtv !== undefined) {
        hasUnitEcon = true;
        const ltvTol = Math.max(1.0, 0.005 * Math.abs(compLtv));
        const okDirect = Math.abs(ltv.value - compLtv) <= ltvTol;
        const okCellDisp = cellBasedLtv !== undefined && Math.abs(ltv.value - cellBasedLtv) <= Math.max(1.0, 0.005 * Math.abs(cellBasedLtv));
        const ok = okDirect || okCellDisp;
        const expShow = !okDirect && okCellDisp && cellBasedLtv !== undefined ? cellBasedLtv : compLtv;
        pushCheck({
          kind: "TEL_UNIT_ECON_PROOF",
          accountKey: "TEL_LTV_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Subscriber Lifetime Value (LTV) Proof (${period})` : `Subscriber LTV Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expShow,
          actualValue: ltv.value,
          formattedExpected: fmtPerSub(expShow, sheetCurrency),
          formattedActual: fmtPerSub(ltv.value, sheetCurrency),
          detail: ok
            ? `(ARPU ${fmtPerSub(effArpuMonthly!, sheetCurrency)} × GM ${fmtPct(grossMargin!.value)}) ÷ Monthly Churn (${fmtPct(effChurnMonthly!)}) ties to LTV (${fmtPerSub(ltv.value, sheetCurrency)}).`
            : `Expected Subscriber LTV ${fmtPerSub(compLtv, sheetCurrency)}, but schedule reports ${fmtPerSub(ltv.value, sheetCurrency)}.`,
          refs: dedupRefs([...effArpuRefs, grossMargin!.ref, ...effChurnRefs, ltv.ref]),
        });
      }

      // RT56-12 & RT56-13: Halt LTV/SAC fallback on explicit LTV/SAC cell errors & propagate full provenance refs!
      const effLtv = hasErr("LTV") ? undefined : compLtv ?? ltv?.value;
      const effLtvRefs = compLtv !== undefined ? dedupRefs([...effArpuRefs, grossMargin?.ref, ...effChurnRefs, ltv?.ref]) : dedupRefs([ltv?.ref]);
      const effSac = hasErr("SAC") ? undefined : compSac ?? sac?.value;
      const effSacRefs = compSac !== undefined ? dedupRefs([sacExp?.ref, grossAdds?.ref, sac?.ref]) : dedupRefs([sac?.ref]);
      const compLtvSac = effLtv !== undefined && effSac !== undefined && effSac > 1e-6 ? effLtv / effSac : undefined;
      const cellBasedLtvSac = cellBasedLtv !== undefined && effSac !== undefined && effSac > 1e-6 ? cellBasedLtv / effSac : undefined;
      if (!hasErr("LTV_SAC") && ltvSac && compLtvSac !== undefined) {
        hasUnitEcon = true;
        const okDirect = Math.abs(ltvSac.value - compLtvSac) <= Math.max(tolMult, 0.005 * Math.abs(compLtvSac));
        const okCellDisp = cellBasedLtvSac !== undefined && Math.abs(ltvSac.value - cellBasedLtvSac) <= Math.max(tolMult, 0.005 * Math.abs(cellBasedLtvSac));
        const ok = okDirect || okCellDisp;
        const expShow = !okDirect && okCellDisp && cellBasedLtvSac !== undefined ? cellBasedLtvSac : compLtvSac;
        pushCheck({
          kind: "TEL_UNIT_ECON_PROOF",
          accountKey: "TEL_LTV_SAC_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `LTV / SAC Unit Economics Ratio Proof (${period})` : `LTV / SAC Ratio Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expShow,
          actualValue: ltvSac.value,
          formattedExpected: fmtMult(expShow),
          formattedActual: fmtMult(ltvSac.value),
          detail: ok
            ? `Subscriber LTV (${fmtPerSub(effLtv!, sheetCurrency)}) ÷ SAC (${fmtPerSub(effSac!, sheetCurrency)}) ties to ${fmtMult(ltvSac.value)}.`
            : `Expected LTV / SAC ${fmtMult(compLtvSac)}, but schedule reports ${fmtMult(ltvSac.value)}.`,
          refs: dedupRefs([...effLtvRefs, ...effSacRefs, ltvSac.ref]),
        });
      }

      // ── CHECK 3: Telecom OIBDA Margin, CapEx Intensity, OFCF & Tower Tenancy ──
      const revBase = hasErr("TOTAL_REV")
        ? undefined
        : totRev && totRev.value > 0
          ? totRev
          : !hasErr("SERVICE_REV") && svcRev && svcRev.value > 0
            ? svcRev
            : undefined;
      const compOibdaMargin = !hasErr("OIBDA") && oibda && revBase && revBase.value > 1e-6 ? oibda.value / revBase.value : undefined;
      if (!hasErr("OIBDA_MARGIN") && oibdaMargin && compOibdaMargin !== undefined) {
        hasInfraCash = true;
        const ok = Math.abs(oibdaMargin.value - compOibdaMargin) <= tolPct;
        pushCheck({
          kind: "TEL_INFRA_CASH_PROOF",
          accountKey: "TEL_OIBDA_MARGIN_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `OIBDA / Telecom EBITDA Margin Proof (${period})` : `OIBDA Margin Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: compOibdaMargin,
          actualValue: oibdaMargin.value,
          formattedExpected: fmtPct(compOibdaMargin),
          formattedActual: fmtPct(oibdaMargin.value),
          detail: ok
            ? `OIBDA (${fmtCurrency(oibda!.value, sheetCurrency)}) ÷ Revenue (${fmtCurrency(revBase!.value, sheetCurrency)}) ties to ${fmtPct(oibdaMargin.value)}.`
            : `Expected OIBDA Margin ${fmtPct(compOibdaMargin)}, but schedule reports ${fmtPct(oibdaMargin.value)}.`,
          refs: [oibda!.ref, revBase!.ref, oibdaMargin.ref],
        });
      }

      const compCapexInt = !hasErr("CAPEX") && capex && revBase && revBase.value > 1e-6 ? Math.abs(capex.value) / revBase.value : undefined;
      if (!hasErr("CAPEX_INTENSITY") && capexInt && compCapexInt !== undefined) {
        hasInfraCash = true;
        const ok = Math.abs(capexInt.value - compCapexInt) <= tolPct;
        pushCheck({
          kind: "TEL_INFRA_CASH_PROOF",
          accountKey: "TEL_CAPEX_INTENSITY_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Network CapEx Intensity Proof (${period})` : `Network CapEx Intensity Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: compCapexInt,
          actualValue: capexInt.value,
          formattedExpected: fmtPct(compCapexInt),
          formattedActual: fmtPct(capexInt.value),
          detail: ok
            ? `CapEx (${fmtCurrency(Math.abs(capex!.value), sheetCurrency)}) ÷ Revenue (${fmtCurrency(revBase!.value, sheetCurrency)}) ties to ${fmtPct(capexInt.value)}.`
            : `Expected CapEx Intensity ${fmtPct(compCapexInt)}, but schedule reports ${fmtPct(capexInt.value)}.`,
          refs: [capex!.ref, revBase!.ref, capexInt.ref],
        });
      }

      const compOfcf = !hasErr("OIBDA", "CAPEX") && oibda && capex ? oibda.value - Math.abs(capex.value) : undefined;
      if (!hasErr("OFCF") && ofcf && compOfcf !== undefined) {
        hasInfraCash = true;
        const ok = Math.abs(ofcf.value - compOfcf) <= tolMoney(compOfcf, ofcf.value);
        pushCheck({
          kind: "TEL_INFRA_CASH_PROOF",
          accountKey: "TEL_OFCF_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Operating Free Cash Flow (OIBDA − CapEx) Proof (${period})` : `Operating FCF (OIBDA − CapEx) Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: compOfcf,
          actualValue: ofcf.value,
          formattedExpected: fmtCurrency(compOfcf, sheetCurrency),
          formattedActual: fmtCurrency(ofcf.value, sheetCurrency),
          detail: ok
            ? `OIBDA (${fmtCurrency(oibda!.value, sheetCurrency)}) − CapEx (${fmtCurrency(Math.abs(capex!.value), sheetCurrency)}) ties to OFCF (${fmtCurrency(ofcf.value, sheetCurrency)}).`
            : `Expected OFCF ${fmtCurrency(compOfcf, sheetCurrency)}, but schedule reports ${fmtCurrency(ofcf.value, sheetCurrency)}.`,
          refs: [oibda!.ref, capex!.ref, ofcf.ref],
        });
      }

      const compTenancy = !hasErr("TENANTS", "TOWERS") && tenants && tenants.value >= 0 && towers && towers.value > 1e-6 ? tenants.value / towers.value : undefined;
      if (!hasErr("TENANCY_RATIO") && tenancy && compTenancy !== undefined) {
        hasInfraCash = true;
        const ok = Math.abs(tenancy.value - compTenancy) <= tolMult;
        pushCheck({
          kind: "TEL_INFRA_CASH_PROOF",
          accountKey: "TEL_TENANCY_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Tower Tenancy Ratio Proof (${period})` : `Tower Tenancy Ratio Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: compTenancy,
          actualValue: tenancy.value,
          formattedExpected: fmtMult(compTenancy),
          formattedActual: fmtMult(tenancy.value),
          detail: ok
            ? `Billed Tenants (${fmtSubs(tenants!.value)}) ÷ Towers (${fmtSubs(towers!.value)}) ties to Tenancy Ratio (${fmtMult(tenancy.value)}).`
            : `Expected Tenancy Ratio ${fmtMult(compTenancy)}, but schedule reports ${fmtMult(tenancy.value)}.`,
          refs: [tenants!.ref, towers!.ref, tenancy.ref],
        });
      }

      // ── CHECK 4: 4 Independent Telecom / Media Risk Watches (AMBER!) ──
      // 4A. Subscriber Churn / Contraction Watch
      const effNetAdds = !hasErr("NET_ADDS") && netAdds
        ? netAdds.value
        : !hasErr("GROSS_ADDS", "DISCONNECTS") && grossAdds && disconnects
          ? grossAdds.value - Math.abs(disconnects.value)
          : undefined;
      const churnBreaches: string[] = [];
      const w4aRefs: TelecomCellRef[] = [];
      const push4a = (r?: TelecomCellRef) => {
        if (r && !w4aRefs.some((x) => x.sheet === r.sheet && x.address === r.address)) w4aRefs.push(r);
      };
      if (effChurnMonthly !== undefined && effChurnMonthly > 0.025 + 1e-6 && effChurnMonthly <= 1.0001) {
        churnBreaches.push(`Monthly Churn ${fmtPct(effChurnMonthly)} > 2.50%`);
        for (const r of effChurnRefs) push4a(r);
      }
      if (effNetAdds !== undefined && effNetAdds < -1e-6) {
        churnBreaches.push(`Net Subscriber Contraction (${fmtSubs(effNetAdds)})`);
        push4a(netAdds?.ref);
        push4a(grossAdds?.ref);
        push4a(disconnects?.ref);
      }
      if (churnBreaches.length > 0) {
        hasSubscriberWaterfall = true;
        pushCheck({
          kind: "TEL_OPERATIONAL_WATCH",
          accountKey: "TEL_CHURN_WATCH",
          sheet: sheet.name,
          period,
          title: `Telecom Subscriber Churn / Contraction Watch (${churnBreaches.join(" · ")}) (${period})`,
          status: "WARNING",
          severity: "AMBER",
          formattedExpected: "Monthly Churn <= 2.50% · Net Adds >= 0",
          formattedActual: churnBreaches.join(" · "),
          detail: `Elevated monthly subscriber churn or negative net subscriber additions signals core base erosion.`,
          refs: w4aRefs,
        });
      }

      // 4B. LTV / SAC & CAC Payback Watch (RT56-13: full provenance refs!)
      const effLtvSac = compLtvSac ?? (!hasErr("LTV_SAC") ? ltvSac?.value : undefined);
      const paybackMonths =
        effSac !== undefined && effArpuMonthly !== undefined && gmValid && effArpuMonthly * grossMargin!.value > 1e-6
          ? effSac / (effArpuMonthly * grossMargin!.value)
          : undefined;
      const ueBreaches: string[] = [];
      const w4bRefs: TelecomCellRef[] = [];
      const push4b = (r?: TelecomCellRef) => {
        if (r && !w4bRefs.some((x) => x.sheet === r.sheet && x.address === r.address)) w4bRefs.push(r);
      };
      if (effLtvSac !== undefined && effLtvSac >= 0 && effLtvSac < 3.0 - 1e-6) {
        ueBreaches.push(`LTV/SAC ${fmtMult(effLtvSac)} < 3.00x`);
        push4b(ltvSac?.ref);
        for (const r of effLtvRefs) push4b(r);
        for (const r of effSacRefs) push4b(r);
      }
      if (paybackMonths !== undefined && paybackMonths > 18.0 + 1e-6) {
        ueBreaches.push(`SAC Payback ${paybackMonths.toFixed(1)} mo > 18.0 mo`);
        for (const r of effSacRefs) push4b(r);
        for (const r of effArpuRefs) push4b(r);
        push4b(grossMargin?.ref);
      }
      if (ueBreaches.length > 0) {
        hasUnitEcon = true;
        pushCheck({
          kind: "TEL_OPERATIONAL_WATCH",
          accountKey: "TEL_UNIT_ECON_WATCH",
          sheet: sheet.name,
          period,
          title: `Subscriber Unit Economics Watch (${ueBreaches.join(" · ")}) (${period})`,
          status: "WARNING",
          severity: "AMBER",
          formattedExpected: "LTV/SAC >= 3.00x · Payback <= 18 mo",
          formattedActual: ueBreaches.join(" · "),
          detail: `Weak subscriber LTV/SAC ratio or extended handset/SAC payback period pressures return on acquisition spend.`,
          refs: w4bRefs,
        });
      }

      // 4C. CapEx Intensity / Cash Burn Watch
      const effCapexInt = compCapexInt ?? (!hasErr("CAPEX_INTENSITY") ? capexInt?.value : undefined);
      const effOfcf = compOfcf ?? (!hasErr("OFCF") ? ofcf?.value : undefined);
      const capexBreaches: string[] = [];
      const w4cRefs: TelecomCellRef[] = [];
      const push4c = (r?: TelecomCellRef) => {
        if (r && !w4cRefs.some((x) => x.sheet === r.sheet && x.address === r.address)) w4cRefs.push(r);
      };
      if (effCapexInt !== undefined && effCapexInt > 0.25 + 1e-6) {
        capexBreaches.push(`CapEx Intensity ${fmtPct(effCapexInt)} > 25.00%`);
        push4c(capexInt?.ref);
        push4c(capex?.ref);
        push4c(revBase?.ref);
      }
      if (effOfcf !== undefined && effOfcf <= 0) {
        capexBreaches.push(`Non-positive OFCF (${fmtCcyLocal(effOfcf)})`);
        push4c(ofcf?.ref);
        push4c(oibda?.ref);
        push4c(capex?.ref);
      }
      if (capexBreaches.length > 0) {
        hasInfraCash = true;
        pushCheck({
          kind: "TEL_OPERATIONAL_WATCH",
          accountKey: "TEL_CAPEX_WATCH",
          sheet: sheet.name,
          period,
          title: `Telecom CapEx Intensity / Cash Burn Watch (${capexBreaches.join(" · ")}) (${period})`,
          status: "WARNING",
          severity: "AMBER",
          formattedExpected: "CapEx Intensity <= 25% · OFCF > 0",
          formattedActual: capexBreaches.join(" · "),
          detail: `Heavy 5G/fiber CapEx intensity above 25% of revenue or non-positive Operating Free Cash Flow (OIBDA − CapEx).`,
          refs: w4cRefs,
        });
      }

      // 4D. Margin / Tower Tenancy Watch
      const effOibdaM = compOibdaMargin ?? (!hasErr("OIBDA_MARGIN") ? oibdaMargin?.value : undefined);
      const effTenancy = compTenancy ?? (!hasErr("TENANCY_RATIO") ? tenancy?.value : undefined);
      const marginBreaches: string[] = [];
      const w4dRefs: TelecomCellRef[] = [];
      const push4d = (r?: TelecomCellRef) => {
        if (r && !w4dRefs.some((x) => x.sheet === r.sheet && x.address === r.address)) w4dRefs.push(r);
      };
      if (effOibdaM !== undefined && effOibdaM < 0.25 - 1e-6) {
        marginBreaches.push(`OIBDA Margin ${fmtPct(effOibdaM)} < 25.00%`);
        push4d(oibdaMargin?.ref);
        push4d(oibda?.ref);
        push4d(revBase?.ref);
      }
      if (effTenancy !== undefined && effTenancy >= 0 && effTenancy < 1.5 - 1e-6) {
        marginBreaches.push(`Tower Tenancy ${fmtMult(effTenancy)} < 1.50x`);
        push4d(tenancy?.ref);
        push4d(tenants?.ref);
        push4d(towers?.ref);
      }
      if (marginBreaches.length > 0) {
        hasInfraCash = true;
        pushCheck({
          kind: "TEL_OPERATIONAL_WATCH",
          accountKey: "TEL_MARGIN_WATCH",
          sheet: sheet.name,
          period,
          title: `Telecom Margin / Tower Tenancy Watch (${marginBreaches.join(" · ")}) (${period})`,
          status: "WARNING",
          severity: "AMBER",
          formattedExpected: "OIBDA Margin >= 25% · Tenancy >= 1.50x",
          formattedActual: marginBreaches.join(" · "),
          detail: `Sub-25% telecom OIBDA margin or low tower collocation density (<1.50x tenants/tower) indicates pricing or utilization pressure.`,
          refs: w4dRefs,
        });
      }
    }
  }

  if (!anySheetMatched || checks.length === 0) {
    return emptyReport(sourceName, primaryCurrency ?? wbCurrency, warnings);
  }

  if (seenCurrencies.size > 1) {
    warnings.push(`Multiple currencies detected across telecom schedules (${Array.from(seenCurrencies).join(", ")}) — each sheet audited natively.`);
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: TelecomAuditReport["overallStatus"] =
    failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const standardLabel =
    hasAnyIfrs && !hasAnyUs
      ? "IFRS / Ofcom Telecom"
      : hasAnyIfrs && hasAnyUs
        ? "FCC / US GAAP & IFRS Telecom"
        : "FCC / US GAAP Telecom";

  const primarySched = primarySheetName ? schedule.filter((s) => s.sheet === primarySheetName) : schedule;
  const pickLatest = <T,>(getter: (s: TelecomPeriodSchedule) => T | undefined): { item: TelecomPeriodSchedule; val: T } | undefined => {
    const scan = (rows: TelecomPeriodSchedule[]) => {
      const candidates = rows
        .map((s, idx) => ({ s, idx, val: getter(s), parsed: parseTelPeriodOrder(s.period) }))
        .filter((x): x is { s: TelecomPeriodSchedule; idx: number; val: T; parsed: ReturnType<typeof parseTelPeriodOrder> } => x.val !== undefined);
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

  const latestEndSubs = pickLatest((s) => s.endSubscribers);
  const latestNetAdds = pickLatest((s) =>
    s.netAdditions !== undefined ? s.netAdditions : s.grossAdditions !== undefined && s.disconnections !== undefined ? s.grossAdditions - Math.abs(s.disconnections) : undefined,
  );
  const latestChurn = pickLatest((s) =>
    s.monthlyChurnRate !== undefined
      ? s.monthlyChurnRate
      : s.disconnections !== undefined && s.avgSubscribers !== undefined && s.avgSubscribers > 1e-6
        ? Math.abs(s.disconnections) / (s.avgSubscribers * s.monthsInPeriod)
        : undefined,
  );
  const latestArpu = pickLatest((s) => {
    if (s.arpu !== undefined) return s.arpuIsAnnual ? s.arpu / 12 : s.arpu;
    const rev = s.serviceRevenue ?? s.totalRevenue;
    if (rev !== undefined && s.avgSubscribers !== undefined && s.avgSubscribers > 1e-6) return rev / (s.avgSubscribers * s.monthsInPeriod);
    return undefined;
  });
  const latestSac = pickLatest((s) =>
    s.sac !== undefined ? s.sac : s.sacExpense !== undefined && s.grossAdditions !== undefined && s.grossAdditions > 1e-6 ? Math.abs(s.sacExpense) / s.grossAdditions : undefined,
  );
  const latestLtvSac = pickLatest((s) =>
    s.ltvToSac !== undefined ? s.ltvToSac : s.subscriberLtv !== undefined && s.sac !== undefined && s.sac > 1e-6 ? s.subscriberLtv / s.sac : undefined,
  );
  const latestOibdaM = pickLatest((s) => {
    if (s.oibdaMargin !== undefined) return s.oibdaMargin;
    const rev = s.totalRevenue ?? s.serviceRevenue;
    return s.oibda !== undefined && rev !== undefined && rev > 1e-6 ? s.oibda / rev : undefined;
  });
  const latestCapexInt = pickLatest((s) => {
    if (s.capexIntensity !== undefined) return s.capexIntensity;
    const rev = s.totalRevenue ?? s.serviceRevenue;
    return s.capex !== undefined && rev !== undefined && rev > 1e-6 ? Math.abs(s.capex) / rev : undefined;
  });
  const latestOfcf = pickLatest((s) => (s.ofcf !== undefined ? s.ofcf : s.oibda !== undefined && s.capex !== undefined ? s.oibda - Math.abs(s.capex) : undefined));
  const latestTenancy = pickLatest((s) =>
    s.tenancyRatio !== undefined ? s.tenancyRatio : s.billedTenants !== undefined && s.totalTowers !== undefined && s.totalTowers > 1e-6 ? s.billedTenants / s.totalTowers : undefined,
  );

  return {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    currency: primaryCurrency ?? wbCurrency,
    overallStatus,
    metrics: {
      standardLabel,
      periodCount: schedule.length,
      hasSubscriberWaterfall,
      hasUnitEcon,
      hasInfraCash,
      latestEndSubscribers: latestEndSubs?.val,
      latestNetAdditions: latestNetAdds?.val,
      latestMonthlyChurn: latestChurn?.val,
      latestArpu: latestArpu?.val,
      latestArpuCurrency: latestArpu?.item.currency ?? primaryCurrency ?? wbCurrency,
      latestSac: latestSac?.val,
      latestSacCurrency: latestSac?.item.currency ?? primaryCurrency ?? wbCurrency,
      latestLtvToSac: latestLtvSac?.val,
      latestOibdaMargin: latestOibdaM?.val,
      latestCapexIntensity: latestCapexInt?.val,
      latestOfcf: latestOfcf?.val,
      latestOfcfCurrency: latestOfcf?.item.currency ?? primaryCurrency ?? wbCurrency,
      latestTenancyRatio: latestTenancy?.val,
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

export function buildTelecomSubAuditMemoMarkdown(
  report: TelecomAuditReport,
  engagement?: EngagementMetadata,
): string {
  const lines: string[] = [];
  const arpuCcy = report.metrics.latestArpuCurrency ?? report.currency;
  const sacCcy = report.metrics.latestSacCurrency ?? report.currency;
  const ofcfCcy = report.metrics.latestOfcfCurrency ?? report.currency;
  lines.push("# Crossfoot Telecom, Media & Cable Subscriber Economics Audit Memo");
  lines.push("");
  lines.push(`- **Carrier / Operator:** ${mdCell(engagement?.clientName || report.sourceName)}`);
  if (engagement?.engagementPeriod) lines.push(`- **Period:** ${mdCell(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy) lines.push(`- **Preparer:** ${mdCell(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${mdCell(engagement.reviewer)}`);
  lines.push(`- **Standard:** ${report.metrics.standardLabel}`);
  lines.push(`- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`);
  lines.push(`- **Currency:** ${report.currency} · **Periods Audited:** ${report.metrics.periodCount}`);
  if (
    report.metrics.latestEndSubscribers !== undefined ||
    report.metrics.latestNetAdditions !== undefined ||
    report.metrics.latestMonthlyChurn !== undefined
  ) {
    const subParts: string[] = [];
    if (report.metrics.latestEndSubscribers !== undefined) subParts.push(`Ending Subs ${fmtSubs(report.metrics.latestEndSubscribers)}`);
    if (report.metrics.latestNetAdditions !== undefined) subParts.push(`Net Adds ${fmtSubs(report.metrics.latestNetAdditions)}`);
    if (report.metrics.latestMonthlyChurn !== undefined) subParts.push(`Monthly Churn ${fmtPct(report.metrics.latestMonthlyChurn)}`);
    lines.push(`- **Subscriber Base:** ${subParts.join(" · ")}`);
  }
  if (
    report.metrics.latestArpu !== undefined ||
    report.metrics.latestSac !== undefined ||
    report.metrics.latestLtvToSac !== undefined
  ) {
    const ueParts: string[] = [];
    if (report.metrics.latestArpu !== undefined) ueParts.push(`ARPU ${fmtPerSub(report.metrics.latestArpu, arpuCcy)}`);
    if (report.metrics.latestSac !== undefined) ueParts.push(`SAC ${fmtPerSub(report.metrics.latestSac, sacCcy)}`);
    if (report.metrics.latestLtvToSac !== undefined) ueParts.push(`LTV/SAC ${fmtMult(report.metrics.latestLtvToSac)}`);
    lines.push(`- **Unit Economics:** ${ueParts.join(" · ")}`);
  }
  if (
    report.metrics.latestOibdaMargin !== undefined ||
    report.metrics.latestCapexIntensity !== undefined ||
    report.metrics.latestOfcf !== undefined ||
    report.metrics.latestTenancyRatio !== undefined
  ) {
    const infParts: string[] = [];
    if (report.metrics.latestOibdaMargin !== undefined) infParts.push(`OIBDA Margin ${fmtPct(report.metrics.latestOibdaMargin)}`);
    if (report.metrics.latestCapexIntensity !== undefined) infParts.push(`CapEx Intensity ${fmtPct(report.metrics.latestCapexIntensity)}`);
    if (report.metrics.latestOfcf !== undefined) infParts.push(`OFCF ${fmtCurrency(report.metrics.latestOfcf, ofcfCcy)}`);
    if (report.metrics.latestTenancyRatio !== undefined) infParts.push(`Tower Tenancy ${fmtMult(report.metrics.latestTenancyRatio)}`);
    lines.push(`- **Cash Flow & Infrastructure:** ${infParts.join(" · ")}`);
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
    `_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload deterministic FCC / IFRS telecom, media & cable subscriber economics verifier)._`,
  );
  return lines.join("\n");
}
