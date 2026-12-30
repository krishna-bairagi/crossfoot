/**
 * Crossfoot v6.4.0 — Institutional Bank & Financial Institution Basel III Capital Adequacy,
 * FFIEC Call Report, Net Interest Margin (NIM), Efficiency Ratio, LDR, LCR & NSFR Audit Engine
 * (Basel III / US GAAP ASC 942 / FFIEC 031-041 / CRR-CRD EBA).
 *
 * Deterministic Proofs:
 *  1. Basel III Capital Stack & Adequacy Ratios:
 *     - CET1 + AT1 === Tier 1 Capital; Tier 1 + Tier 2 === Total Regulatory Capital
 *     - CET1 / RWA === CET1 Ratio; Tier 1 / RWA === Tier 1 Ratio; Total Capital / RWA === Total RBC Ratio
 *     - Tier 1 / Leverage Exposure (Avg Assets) === Tier 1 Leverage Ratio
 *     - Tangible Common Equity (TCE = Common Equity - Goodwill - Intangibles) & TCE / Tangible Assets
 *  2. Earnings Quality: Net Interest Income (NII), Annualized NIM, Total Revenue, PPNR & Efficiency Ratio
 *  3. Funding & Basel III Liquidity: Loan-to-Deposit Ratio (LDR), LCR (HQLA / Net Cash Outflows), NSFR (ASF / RSF)
 *  4. Asset Quality: NPL Ratio (NPLs / Total Loans) & NPL Reserve Coverage (ACL / NPLs)
 *  5. 4 Independent Prudential / FDIC / Basel III Risk Watches (AMBER):
 *     - Capital Conservation / PCA Buffer Watch (CET1 < 7.0%, Tier 1 < 8.5%, Total RBC < 10.5%, Leverage < 5.0%)
 *     - Liquidity & Funding Watch (LCR < 100%, NSFR < 100%, LDR > 95%)
 *     - Earnings / Efficiency Watch (Efficiency Ratio > 65% or NIM < 2.25%)
 *     - Asset Quality Watch (NPL Ratio > 2.0% or NPL Coverage < 100%)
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

export interface BankCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export type BankCheckKind =
  | "BANK_CAPITAL_PROOF"
  | "BANK_EARNINGS_PROOF"
  | "BANK_LIQUIDITY_PROOF"
  | "BANK_ASSET_QUALITY_PROOF"
  | "BANK_PRUDENTIAL_WATCH"
  | "BANK_EVAL_ERROR";

export interface BankAuditCheck {
  id: string;
  kind: BankCheckKind;
  accountKey: string;
  sheet: string;
  period?: string;
  title: string;
  status: "PASS" | "WARNING" | "FAIL";
  severity: AuditSeverity;
  expectedValue?: number;
  actualValue?: number;
  formattedExpected?: string;
  formattedActual?: string;
  detail: string;
  refs: BankCellRef[];
}

export interface BankPeriodSchedule {
  sheet: string;
  currency: string;
  period: string;
  periodIndex: number;
  periodsPerYear: number;
  moneyTol?: number;
  // Basel III Capital Stack & Adequacy
  cet1Capital?: number;
  at1Capital?: number;
  tier1Capital?: number;
  tier2Capital?: number;
  totalRegCapital?: number;
  rwa?: number;
  leverageExposure?: number;
  slrExposure?: number;
  cet1Ratio?: number;
  tier1Ratio?: number;
  totalRbcRatio?: number;
  tier1LeverageRatio?: number;
  slrRatio?: number;
  commonEquity?: number;
  goodwill?: number;
  otherIntangibles?: number;
  goodwillIntangibles?: number;
  tangibleCommonEquity?: number;
  totalAssets?: number;
  tangibleAssets?: number;
  tceRatio?: number;
  // Bank Earnings (NII, NIM, PPNR, Efficiency)
  interestIncome?: number;
  interestExpense?: number;
  netInterestIncome?: number;
  netInterestIncomeFte?: number;
  niiIsAnnualized?: boolean;
  avgEarningAssets?: number;
  nim?: number;
  nonInterestIncome?: number;
  totalRevenue?: number;
  nonInterestExpense?: number;
  ppnr?: number;
  efficiencyRatio?: number;
  // Liquidity & Asset Quality (LDR, LCR, NSFR, NPL)
  totalLoans?: number;
  totalDeposits?: number;
  ldr?: number;
  hqla?: number;
  netCashOutflows30d?: number;
  lcr?: number;
  availableStableFunding?: number;
  requiredStableFunding?: number;
  nsfr?: number;
  nonPerformingLoans?: number;
  allowanceCreditLosses?: number;
  nplRatio?: number;
  nplCoverageRatio?: number;
  refs: BankCellRef[];
}

export interface BankMetrics {
  standardLabel: string;
  periodCount: number;
  hasCapitalStack: boolean;
  hasEarningsNim: boolean;
  hasLiquidityLcr: boolean;
  hasAssetQuality: boolean;
  latestCet1Ratio?: number;
  latestTier1Leverage?: number;
  latestSlr?: number;
  latestTotalRbcRatio?: number;
  latestNim?: number;
  latestEfficiencyRatio?: number;
  latestLdr?: number;
  latestLcr?: number;
  latestNsfr?: number;
  latestNplRatio?: number;
  latestCet1Capital?: number;
  latestCet1Currency?: string;
  latestNii?: number;
  latestNiiCurrency?: string;
}

export interface BankAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: BankMetrics;
  schedule: BankPeriodSchedule[];
  checks: BankAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface BankAuditOptions {
  materiality?: number;
  currency?: string;
}

type BankKey =
  | "CET1_CAPITAL"
  | "AT1_CAPITAL"
  | "TIER1_CAPITAL"
  | "TIER2_CAPITAL"
  | "TOTAL_REG_CAPITAL"
  | "RWA"
  | "LEVERAGE_EXPOSURE"
  | "SLR_EXPOSURE"
  | "CET1_RATIO"
  | "TIER1_RATIO"
  | "TOTAL_RBC_RATIO"
  | "TIER1_LEVERAGE_RATIO"
  | "SLR"
  | "COMMON_EQUITY"
  | "GOODWILL"
  | "OTHER_INTANGIBLES"
  | "GOODWILL_INTANG"
  | "TCE"
  | "TOTAL_ASSETS"
  | "TANGIBLE_ASSETS"
  | "TCE_RATIO"
  | "INTEREST_INCOME"
  | "INTEREST_EXPENSE"
  | "NET_INTEREST_INCOME"
  | "NET_INTEREST_INCOME_FTE"
  | "AVG_EARNING_ASSETS"
  | "NIM"
  | "NON_INTEREST_INCOME"
  | "TOTAL_REVENUE"
  | "NON_INTEREST_EXPENSE"
  | "PPNR"
  | "EFFICIENCY_RATIO"
  | "TOTAL_LOANS"
  | "TOTAL_DEPOSITS"
  | "LDR"
  | "HQLA"
  | "NET_CASH_OUTFLOWS"
  | "LCR"
  | "ASF"
  | "RSF"
  | "NSFR"
  | "NPL"
  | "ACL"
  | "NPL_RATIO"
  | "NPL_COVERAGE";

const PCT_KEYS = new Set<BankKey>([
  "CET1_RATIO",
  "TIER1_RATIO",
  "TOTAL_RBC_RATIO",
  "TIER1_LEVERAGE_RATIO",
  "SLR",
  "TCE_RATIO",
  "NIM",
  "EFFICIENCY_RATIO",
  "LDR",
  "LCR",
  "NSFR",
  "NPL_RATIO",
  "NPL_COVERAGE",
]);
// Unbounded ratios that routinely exceed 100% (LCR 120%-200%, NSFR 115%, NPL Coverage 150%-400%, LDR 105%, Efficiency 105%)
const UNBOUNDED_PCT_KEYS = new Set<BankKey>(["LCR", "NSFR", "NPL_COVERAGE", "LDR", "EFFICIENCY_RATIO"]);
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
    case "INR": return "₹";
    case "CAD": return "C$";
    case "AUD": return "A$";
    case "SGD": return "S$";
    case "HKD": return "HK$";
    case "CHF": return "CHF ";
    case "SEK": return "kr ";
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
  return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
}

function fmtPct(v: number): string {
  return `${(v * 100).toFixed(2)}%`;
}

function inferMoneyScaleFromText(text: string): number {
  const cleaned = text
    .replace(/\b(?:tier|class|series|tranche|annex|exhibit|schedule|pillar|basel)\s*\(\s*[a-zA-Z0-9]+\s*\)/gi, " ")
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

function cellNumericValue(
  cell: XlsxCellModel | undefined,
  isPctField = false,
  isUnboundedPct = false,
  maxUnbounded = 1000,
): number | null {
  if (!cell) return null;
  const v = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof v === "number" && Number.isFinite(v)) {
    if (isPctField && !cell.isPercentFmt) {
      if (isUnboundedPct) {
        if (Math.abs(v) > 5 && Math.abs(v) <= maxUnbounded) return v / 100;
      } else {
        if (Math.abs(v) > 1.0 && Math.abs(v) <= 100) return v / 100;
      }
    }
    return v;
  }
  if (typeof v === "string") {
    const s = v.trim();
    if (!s || s === "-" || s === "—" || s === "–" || /^n\/a$/i.test(s) || EXCEL_ERROR_RE.test(s)) return null;
    const isParen = /^(?:(?:USD|EUR|GBP|CAD|AUD|CHF|SGD|HKD|JPY|CNY|INR|SEK|US|CA)?\s*[$€£¥₹]?\s*)?\([^)]*\)\s*%?$/i.test(s);
    const isPct = s.endsWith("%") || /\(\s*[\d.,]+%\s*\)/.test(s) || /\(\s*[\d.,]+\s*\)\s*%$/.test(s);
    const cleaned = s
      .replace(/[(),$€£¥₹%\s,]/gi, "")
      .replace(/^(?:USD|EUR|GBP|CAD|AUD|CHF|SGD|HKD|JPY|CNY|INR|SEK|US|CA)/i, "");
    if (!cleaned || !/^[+-]?\d+(?:\.\d+)?(?:e[+-]?\d+)?$/i.test(cleaned)) return null;
    const n = Number(cleaned);
    if (!Number.isFinite(n)) return null;
    const signed = isParen ? -Math.abs(n) : n;
    if (isPct) return signed / 100;
    if (isPctField) {
      if (isUnboundedPct) {
        if (Math.abs(signed) > 5 && Math.abs(signed) <= maxUnbounded) return signed / 100;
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
  // RT54-08: Normalize Unicode curly apostrophes/quotes alongside dashes & whitespace!
  return s
    .replace(/[\u2010-\u2015\u2212]/g, "-")
    .replace(/[\u2018\u2019]/g, "'")
    .replace(/\s+/g, " ")
    .trim();
}

function stripOnlyUnitParens(s: string): string {
  // RT54-06: Do NOT strip (fte) here so FTE NII stays distinct from GAAP NII!
  return s
    .replace(/\(\s*(?:in\s+(?:thousands?|millions?|billions?)|note\s+\d+|usd|eur|gbp|cad|aud|chf|sgd|hkd|inr|\$[kmb]|000s?|%|bps)\s*\)/gi, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function isBankContext(text: string): boolean {
  return /\b(?:basel\s*(?:iii|3)|ffiec|call\s+report|asc\s*942|\bcet1\b|common\s+equity\s+tier\s*1|tier\s*1\s+capital|risk[\s-]*weighted\s+assets|\brwa\b|net\s+interest\s+margin|\bnim\b|efficiency\s+ratio|liquidity\s+coverage|\blcr\b|\bnsfr\b|hqla|loan[\s-]*to[\s-]*deposit|non[\s-]*performing\s+loans?|\bppnr\b|eba\b|crr\b)\b/i.test(
    text,
  );
}

function isEbaContext(text: string): boolean {
  return /\b(?:eba\b|crr\b|crd\b|ifrs\b|european\s+banking)\b/i.test(text);
}

function isUsBankContext(text: string): boolean {
  return /\b(?:ffiec|fdic|occ\b|fed\b|fr\s*y-9c|asc\s*942|us\s*gaap|u\.s\.\s*gaap)\b/i.test(text);
}

interface ParsedBankPeriod {
  granularity: string;
  seq: number;
  endSortKey: number;
  periodsPerYear: number;
  dateMonthIndex?: number;
}

function parseBankPeriodOrder(label: string): ParsedBankPeriod | null {
  const stripped = label.trim().replace(/\s*\(\s*(?:est\.?|e|p|a|act\.?|actual|audited|unaudited)\s*\)\s*$/i, "").trim();
  // RT54-11: Parse 3M/6M/9M/12M YYYY, 1H/2H YYYY, and Q1..Q3 YYYY YTD / YTD Q1..Q3 YYYY!
  const ytdQ = /^(?:ytd\s+q([1-3])\s+((?:19|20)\d{2})|q([1-3])\s+((?:19|20)\d{2})\s+ytd)$/i.exec(stripped);
  if (ytdQ) {
    const q = Number(ytdQ[1] ?? ytdQ[3]);
    const yr = Number(ytdQ[2] ?? ytdQ[4]);
    const md = q === 1 ? 331 : q === 2 ? 630 : 930;
    const ppy = q === 1 ? 4 : q === 2 ? 2 : 4 / 3;
    return { granularity: `YTD_Q${q}`, seq: yr, endSortKey: yr * 10000 + md, periodsPerYear: ppy };
  }
  const nMon = /^(3|6|9|12)m\s*(?:fy\s*)?((?:19|20)\d{2})$/i.exec(stripped);
  if (nMon) {
    const mCnt = Number(nMon[1]);
    const yr = Number(nMon[2]);
    const md = mCnt === 3 ? 331 : mCnt === 6 ? 630 : mCnt === 9 ? 930 : 1231;
    const ppy = 12 / mCnt;
    return { granularity: `M${mCnt}`, seq: yr, endSortKey: yr * 10000 + md, periodsPerYear: ppy };
  }
  const hNum = /^([12])h\s*(?:fy\s*)?((?:19|20)\d{2})$/i.exec(stripped);
  if (hNum) {
    const h = Number(hNum[1]);
    const yr = Number(hNum[2]);
    return { granularity: "HALF", seq: yr * 2 + (h - 1), endSortKey: yr * 10000 + (h === 1 ? 630 : 1231), periodsPerYear: 2 };
  }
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

  const buildDatePeriod = (yr: number, mo: number, day: number): ParsedBankPeriod => {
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

type ActiveBankSection = "CAPITAL" | "EARNINGS" | "LIQUIDITY" | "CREDIT" | undefined;

const REG_BENCHMARK_RE =
  /\b(?:minimum|min\.?|required\s+(?:capital|cet1|tier|ratio|lcr|nsfr|leverage|slr)|requirement|target|buffer|conservation|countercyclical|threshold|floor|guidance|\bscb\b|stress\s+capital\s+buffer|g[\s-]*sib|gsib|deductions?|excess\s+over|well[\s-]*capitalized)\b/i;

const PNL_SUBLINE_RE =
  /\b(?:on\s+loans|on\s+securities|on\s+deposits|on\s+debt|on\s+borrowings|on\s+unfunded|unfunded\s+commitments?|off[\s-]*balance|debt\s+securities|\bhtm\b|\bafs\b|credit\s+card|wealth\s+management|investment\s+banking|mortgage|service\s+charges|salaries|compensation|occupancy|equipment|marketing|technology|depreciation|amortization|brokered|time\s+deposits)\b/i;

function classifyBankRow(rawLabel: string, activeSection?: ActiveBankSection): { key: BankKey; isPrimary: boolean } | null {
  const l = normalizeLabel(rawLabel);
  if (!l || l.length > 180) return null;
  if (/^(?:note|memo|net\s+income|ebitda|operating\s+income)\b/i.test(l)) return null;
  const lClean = stripOnlyUnitParens(l);
  const lNoParen = lClean.replace(/[()]/g, " ").replace(/\s+/g, " ").trim();

  // RT54-04: Reject regulatory minimums / buffers / targets / SCB / G-SIB / deductions (while keeping Required Stable Funding!)
  if (REG_BENCHMARK_RE.test(lNoParen) && !/\brequired\s+stable\s+funding\b/i.test(lNoParen)) return null;

  const isPrimaryTotal = /\btotal\b/i.test(lNoParen);

  // 1. Ratios & Margins FIRST (before capital/dollar lines!)
  // RT54-04: Support CET1 Risk-Based Capital Ratio!
  if (/\b(?:cet1|common\s+equity\s+tier\s*1)(?:\s+risk[\s-]*based)?(?:\s+capital)?\s+ratio\b/i.test(lNoParen)) {
    return { key: "CET1_RATIO", isPrimary: true };
  }
  // RT54-01: Separate SLR (Supplementary Leverage Ratio) from Tier 1 Leverage Ratio!
  if (/\b(?:(?:enhanced\s+)?supplementary\s+leverage\s+ratio|\be?slr\b(?:\s+ratio)?)\b/i.test(lNoParen) && !/\bexposure\b/i.test(lNoParen)) {
    return { key: "SLR", isPrimary: true };
  }
  if (/\b(?:tier\s*1\s+leverage(?:\s+ratio)?)\b/i.test(lNoParen) && !/\b(?:exposure|assets)\b/i.test(lNoParen)) {
    return { key: "TIER1_LEVERAGE_RATIO", isPrimary: true };
  }
  if (/\b(?:tier\s*1(?:\s+(?:risk[\s-]*based\s+)?capital)?\s+ratio)\b/i.test(lNoParen)) {
    return { key: "TIER1_RATIO", isPrimary: true };
  }
  // RT54-03: Never match bare "car" (e.g. "Car Loans") as Capital Adequacy Ratio!
  if (
    (/\b(?:total(?:\s+risk[\s-]*based)?\s+capital\s+ratio|total\s+rbc\s+ratio|capital\s+adequacy\s+ratio)\b/i.test(lNoParen) ||
      /(?:\bcar\b\s*(?:\(|ratio|%|pct)|^car(?:\s+ratio)?$)/i.test(lClean)) &&
    !/\b(?:loans?|leases?|receivables?|auto)\b/i.test(lNoParen)
  ) {
    return { key: "TOTAL_RBC_RATIO", isPrimary: true };
  }
  if (/\b(?:tce\s*\/\s*ta|tce\s+to\s+tangible\s+assets|tangible\s+common\s+equity\s+ratio)\b/i.test(lNoParen)) {
    return { key: "TCE_RATIO", isPrimary: true };
  }
  if (/\b(?:net\s+interest\s+margin|\bnim\b)\b/i.test(lNoParen)) return { key: "NIM", isPrimary: true };
  if (/\b(?:efficiency\s+ratio|cost[\s-]*to[\s-]*income(?:\s+ratio)?)\b/i.test(lNoParen)) return { key: "EFFICIENCY_RATIO", isPrimary: true };
  if (/\b(?:loan[\s-]*to[\s-]*deposit(?:\s+ratio)?|\bldr\b|loans?\s+to\s+deposits?)\b/i.test(lNoParen)) return { key: "LDR", isPrimary: true };
  if (/\b(?:liquidity\s+coverage(?:\s+ratio)?|\blcr\b)\b/i.test(lNoParen)) return { key: "LCR", isPrimary: true };
  if (/\b(?:net\s+stable\s+funding(?:\s+ratio)?|\bnsfr\b)\b/i.test(lNoParen)) return { key: "NSFR", isPrimary: true };
  if (/\b(?:(?:npl|non[\s-]*performing\s+loans?)\s+(?:reserve\s+)?coverage(?:\s+ratio)?|allowance\s+(?:to|\/)\s+npls?|acl\s*\/\s*npl)\b/i.test(lNoParen)) {
    return { key: "NPL_COVERAGE", isPrimary: true };
  }
  if (/\b(?:(?:npl|non[\s-]*performing\s+loans?)\s+ratio|npls?\s+(?:to|\/)\s+(?:total\s+)?loans?)\b/i.test(lNoParen)) {
    return { key: "NPL_RATIO", isPrimary: true };
  }

  if (/%|\b(?:ratio|margin|pct|percent|multiple|rate|yield|bps|count|shares?)\b/i.test(lNoParen)) return null;

  // 2. Basel III Capital Stack & RWA
  if (/\b(?:common\s+equity\s+tier\s*1(?:\s+capital)?|\bcet1\b(?:\s+capital)?)\b/i.test(lNoParen)) return { key: "CET1_CAPITAL", isPrimary: true };
  if (/\b(?:additional\s+tier\s*1(?:\s+capital)?|\bat1\b(?:\s+capital)?|qualifying\s+preferred\s+stock)\b/i.test(lNoParen)) {
    return { key: "AT1_CAPITAL", isPrimary: true };
  }
  if (/\b(?:tier\s*1\s+capital|total\s+tier\s*1)\b/i.test(lNoParen)) return { key: "TIER1_CAPITAL", isPrimary: true };
  if (/\b(?:tier\s*2\s+capital|total\s+tier\s*2)\b/i.test(lNoParen)) return { key: "TIER2_CAPITAL", isPrimary: true };
  if (/\b(?:total\s+(?:regulatory|risk[\s-]*based)\s+capital|total\s+rbc\s+capital)\b/i.test(lNoParen)) return { key: "TOTAL_REG_CAPITAL", isPrimary: true };
  if (/\b(?:(?:total\s+)?risk[\s-]*weighted\s+assets|\brwa\b)\b/i.test(lNoParen)) return { key: "RWA", isPrimary: true };
  // RT54-01: Separate SLR Total Leverage Exposure from Tier 1 Leverage Average Assets!
  if (/\b(?:total\s+leverage\s+exposure|(?:supplementary|slr)\s+leverage\s+exposure|\bslr\s+exposure\b)\b/i.test(lNoParen)) {
    return { key: "SLR_EXPOSURE", isPrimary: true };
  }
  if (/\b(?:(?:tier\s*1\s+)?leverage\s+(?:exposure|assets)|average\s+total\s+consolidated\s+assets|adjusted\s+average\s+assets)\b/i.test(lNoParen)) {
    return { key: "LEVERAGE_EXPOSURE", isPrimary: true };
  }
  if (/\b(?:tangible\s+common\s+equity|\btce\b)\b/i.test(lNoParen)) return { key: "TCE", isPrimary: true };
  if (/\b(?:tangible\s+(?:total\s+)?assets)\b/i.test(lNoParen)) return { key: "TANGIBLE_ASSETS", isPrimary: true };
  // RT54-08: Total Assets (for Total Assets - Goodwill - Intangibles = Tangible Assets proof)
  if (/^(?:total\s+assets|total\s+consolidated\s+assets)$/i.test(lNoParen)) return { key: "TOTAL_ASSETS", isPrimary: true };
  if (/\b(?:(?:total\s+)?common\s+(?:stockholders'?\s+|shareholders'?\s+)?equity)\b/i.test(lNoParen)) {
    return { key: "COMMON_EQUITY", isPrimary: isPrimaryTotal };
  }
  if (/\b(?:goodwill\s+(?:and|&)\s+(?:other\s+)?intangibles?|goodwill\s+(?:and|&)\s+intangible\s+assets)\b/i.test(lNoParen)) {
    return { key: "GOODWILL_INTANG", isPrimary: true };
  }
  // RT54-08: Separate Goodwill and Other Intangible Assets rows!
  if (/^(?:less:\s*)?goodwill$/i.test(lNoParen)) return { key: "GOODWILL", isPrimary: true };
  if (/^(?:less:\s*)?(?:other\s+)?intangible\s+assets(?:\s*,?\s*net)?$|^(?:less:\s*)?(?:other\s+)?intangibles$/i.test(lNoParen)) {
    return { key: "OTHER_INTANGIBLES", isPrimary: true };
  }

  // 3. Bank Earnings (NII, NIM, Revenue, PPNR) — RT54-05 & RT54-06
  if (/\b(?:(?:total\s+)?non[\s-]*interest\s+income|fee\s+(?:and\s+other\s+)?income)\b/i.test(lNoParen) && !PNL_SUBLINE_RE.test(lNoParen)) {
    return { key: "NON_INTEREST_INCOME", isPrimary: isPrimaryTotal };
  }
  if (
    /\b(?:(?:total\s+)?non[\s-]*interest\s+expense|operating\s+expenses?)\b/i.test(lNoParen) &&
    !PNL_SUBLINE_RE.test(lNoParen) &&
    (activeSection === "EARNINGS" || /\bnon[\s-]*interest\b/i.test(lNoParen))
  ) {
    return { key: "NON_INTEREST_EXPENSE", isPrimary: isPrimaryTotal };
  }
  // RT54-06: Exclude NII after provision; separate FTE NII from GAAP NII!
  if (
    /\b(?:(?:annualized\s+|fte\s+|taxable[\s-]*equivalent\s+)?net\s+interest\s+income|\bnii\b)\b/i.test(lNoParen) &&
    !/\b(?:after\s+provision|net\s+of\s+provision|less\s+provision)\b/i.test(lNoParen)
  ) {
    if (/\b(?:fte|taxable[\s-]*equivalent)\b/i.test(lNoParen)) {
      return { key: "NET_INTEREST_INCOME_FTE", isPrimary: true };
    }
    return { key: "NET_INTEREST_INCOME", isPrimary: true };
  }
  if (
    /\b(?:(?:total\s+)?interest\s+income)\b/i.test(lNoParen) &&
    !/\b(?:net\s+|non[\s-]*)interest\b/i.test(lNoParen) &&
    !PNL_SUBLINE_RE.test(lNoParen)
  ) {
    return { key: "INTEREST_INCOME", isPrimary: isPrimaryTotal };
  }
  if (
    /\b(?:(?:total\s+)?interest\s+expense)\b/i.test(lNoParen) &&
    !/\bnon[\s-]*interest\b/i.test(lNoParen) &&
    !PNL_SUBLINE_RE.test(lNoParen)
  ) {
    return { key: "INTEREST_EXPENSE", isPrimary: isPrimaryTotal };
  }
  if (/\b(?:average\s+(?:interest[\s-]*)?earning\s+assets|\baea\b)\b/i.test(lNoParen)) return { key: "AVG_EARNING_ASSETS", isPrimary: true };
  if (/\b(?:pre[\s-]*provision\s+net\s+revenue|\bppnr\b|pre[\s-]*provision\s+operating\s+profit)\b/i.test(lNoParen)) {
    return { key: "PPNR", isPrimary: true };
  }
  // RT54-06: Support plural Total Revenues / Total Net Revenues / Managed Revenues / Net Revenue(s)!
  if (
    /\b(?:total\s+(?:net\s+)?revenues?|managed\s+revenues?|net\s+revenues?|total\s+operating\s+income)\b/i.test(lNoParen) &&
    !/\b(?:after\s+provision|pre[\s-]*tax)\b/i.test(lNoParen)
  ) {
    return { key: "TOTAL_REVENUE", isPrimary: isPrimaryTotal || /\bmanaged\s+revenues?\b/i.test(lNoParen) };
  }

  // 4. Liquidity (HQLA, ASF, RSF) & Balance Sheet (Loans, Deposits, NPL, ACL)
  if (/\b(?:high[\s-]*quality\s+liquid\s+assets|\bhqla\b)\b/i.test(lNoParen)) return { key: "HQLA", isPrimary: true };
  if (/\b(?:(?:total\s+)?(?:30[\s-]*day\s+)?net\s+cash\s+outflows?)\b/i.test(lNoParen)) return { key: "NET_CASH_OUTFLOWS", isPrimary: true };
  if (/\b(?:available\s+stable\s+funding|\basf\b)\b/i.test(lNoParen)) return { key: "ASF", isPrimary: true };
  if (/\b(?:required\s+stable\s+funding|\brsf\b)\b/i.test(lNoParen)) return { key: "RSF", isPrimary: true };
  if (/\b(?:non[\s-]*performing\s+loans?|\bnpls?\b|non[\s-]*accrual\s+loans?)\b/i.test(lNoParen)) return { key: "NPL", isPrimary: true };
  // RT54-05: Exclude unfunded commitments / off-BS / debt securities ACL sub-lines!
  if (/\b(?:allowance\s+for\s+(?:credit|loan(?:\s+and\s+lease)?)\s+losses?|\bacl\b|\balll\b)\b/i.test(lNoParen) && !PNL_SUBLINE_RE.test(lNoParen)) {
    return { key: "ACL", isPrimary: isPrimaryTotal || /\bon\s+loans\b/i.test(lNoParen) };
  }
  // RT54-02: Require explicit Total/Gross/HFI anchor & reject component/HFS/net/income-statement loan lines!
  if (
    (/\b(?:(?:total|gross)\s+loans?(?:\s+(?:and|&)\s+leases?)?|loans?(?:\s+(?:and|&)\s+leases?)?\s+held\s+for\s+investment)\b/i.test(lNoParen) ||
      /^loans?(?:\s+(?:and|&)\s+leases?)?$/i.test(lNoParen)) &&
    !/\b(?:non[\s-]*performing|non[\s-]*accrual|loss|provision|allowance|held\s+for\s+sale|\bhfs\b|net\s+of|net\s+loans|charge[\s-]*offs?|recoveries|past\s+due|criticized|classified|average|commitments?|unfunded|interest\s+(?:and\s+fees\s+)?on|deferred|unearned|commercial|consumer|residential|credit\s+card|auto|\bcar\b|real\s+estate|related\s+part|officers?)\b/i.test(
      lNoParen,
    )
  ) {
    return { key: "TOTAL_LOANS", isPrimary: isPrimaryTotal || /\bgross\b|\bheld\s+for\s+investment\b/i.test(lNoParen) };
  }
  if (/\b(?:total\s+deposits?|customer\s+deposits?)\b/i.test(lNoParen) && !PNL_SUBLINE_RE.test(lNoParen)) {
    return { key: "TOTAL_DEPOSITS", isPrimary: isPrimaryTotal };
  }

  return null;
}

interface ExtractedCell {
  value: number;
  rawValue: number;
  label: string;
  ref: BankCellRef;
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
      if (parseBankPeriodOrder(text)) {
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

function emptyReport(sourceName: string, currency: string, warnings: string[]): BankAuditReport {
  return {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    currency,
    overallStatus: "INCOMPLETE",
    metrics: {
      standardLabel: "Basel III / FFIEC",
      periodCount: 0,
      hasCapitalStack: false,
      hasEarningsNim: false,
      hasLiquidityLcr: false,
      hasAssetQuality: false,
    },
    schedule: [],
    checks: [],
    passCount: 0,
    warningCount: 0,
    failCount: 0,
    warnings,
  };
}

export function runBankCapitalAudit(
  input: { xlsxModel?: XlsxWorkbookModel; pdfModel?: PdfExtractionResult },
  opts?: BankAuditOptions,
): BankAuditReport {
  const wb = input.xlsxModel;
  const sourceName = wb?.fileName ?? input.pdfModel?.fileName ?? "unknown";
  const warnings: string[] = [];
  const safeMat =
    opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0 ? opts.materiality : undefined;
  const wbCurrency = opts?.currency?.toUpperCase() ?? "USD";

  if (!wb || wb.sheets.length === 0) {
    return emptyReport(sourceName, wbCurrency, warnings);
  }

  const checks: BankAuditCheck[] = [];
  const schedule: BankPeriodSchedule[] = [];
  let checkSeq = 1;
  const pushCheck = (c: Omit<BankAuditCheck, "id">) => {
    checks.push({ id: `BNK-${checkSeq++}`, ...c });
  };

  let anySheetMatched = false;
  let hasCapitalStack = false;
  let hasEarningsNim = false;
  let hasLiquidityLcr = false;
  let hasAssetQuality = false;
  let hasAnyEba = false;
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
    const sheetContext = isBankContext(bannerText);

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

    const matchedRows: Array<{ row: number; label: string; key: BankKey; isPrimary: boolean; sectionMoneyScale?: number }> = [];
    const distinctKeys = new Set<BankKey>();
    let activeSection: ActiveBankSection = undefined;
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
        if (/\b(?:basel|capital\s+adequacy|regulatory\s+capital|cet1|tier\s*1)\b/i.test(lbl)) activeSection = "CAPITAL";
        else if (/\b(?:net\s+interest|earnings|efficiency|ppnr)\b/i.test(lbl)) activeSection = "EARNINGS";
        else if (/\b(?:liquidity|lcr|nsfr|hqla|funding)\b/i.test(lbl)) activeSection = "LIQUIDITY";
        else if (/\b(?:asset\s+quality|credit\s+quality|non[\s-]*performing)\b/i.test(lbl)) activeSection = "CREDIT";
        // RT54-10: Reset activeSectionMoneyScale on explicit actual/unscaled headers or new section headers!
        const secScale = inferMoneyScaleFromText(lbl);
        if (/\b(?:actual|full\s+(?:usd|eur|gbp|dollars?|units?)|exact\s+units?|unscaled|in\s+ones|in\s+units)\b/i.test(lbl)) {
          activeSectionMoneyScale = 1;
        } else if (secScale !== 1) {
          activeSectionMoneyScale = secScale;
        } else {
          activeSectionMoneyScale = undefined;
        }
        continue;
      }

      const cls = classifyBankRow(lbl, activeSection);
      if (cls) {
        const { key, isPrimary } = cls;
        if (key === "CET1_CAPITAL" || key === "TIER1_CAPITAL" || key === "RWA") activeSection = "CAPITAL";
        else if (key === "NET_INTEREST_INCOME" || key === "NET_INTEREST_INCOME_FTE" || key === "NIM") activeSection = "EARNINGS";
        else if (key === "HQLA" || key === "LCR" || key === "NSFR") activeSection = "LIQUIDITY";
        else if (key === "NPL" || key === "NPL_RATIO") activeSection = "CREDIT";
        matchedRows.push({ row: r, label: lbl, key, isPrimary, sectionMoneyScale: activeSectionMoneyScale });
        distinctKeys.add(key);
      }
    }

    // RT54-15: Require genuine bank-specific anchor (never trigger on SaaS/corporate sheet via Efficiency Ratio alone!)
    const minKeys = sheetContext ? 2 : 3;
    const hasCoreAnchor =
      distinctKeys.has("CET1_CAPITAL") ||
      distinctKeys.has("AT1_CAPITAL") ||
      distinctKeys.has("TIER1_CAPITAL") ||
      distinctKeys.has("TIER2_CAPITAL") ||
      distinctKeys.has("TOTAL_REG_CAPITAL") ||
      distinctKeys.has("RWA") ||
      distinctKeys.has("SLR") ||
      distinctKeys.has("NET_INTEREST_INCOME") ||
      distinctKeys.has("NET_INTEREST_INCOME_FTE") ||
      distinctKeys.has("NIM") ||
      distinctKeys.has("PPNR") ||
      distinctKeys.has("HQLA") ||
      distinctKeys.has("LCR") ||
      distinctKeys.has("NSFR") ||
      distinctKeys.has("LDR") ||
      distinctKeys.has("NPL") ||
      distinctKeys.has("ACL") ||
      (sheetContext && distinctKeys.has("EFFICIENCY_RATIO"));
    if (distinctKeys.size < minKeys || !hasCoreAnchor) continue;

    anySheetMatched = true;
    const sheetMoneyScale = inferMoneyScaleFromText(bannerText);
    // RT54-10: Include per-row localScale in effectiveMaxMoneyScale so row-level ($M)/($B) units get proper rounding tolerance!
    const effectiveMaxMoneyScale = Math.max(
      sheetMoneyScale,
      ...matchedRows.map((mr) => Math.max(mr.sectionMoneyScale ?? 1, PCT_KEYS.has(mr.key) ? 1 : inferMoneyScaleFromText(mr.label))),
    );
    const sheetCurrency = opts?.currency?.toUpperCase() ?? detectCurrencyFromText(bannerText) ?? wbCurrency;
    seenCurrencies.add(sheetCurrency);
    if (!primaryCurrency) primaryCurrency = sheetCurrency;
    if (!primarySheetName) primarySheetName = sheet.name;

    const sheetEba = isEbaContext(bannerText);
    const sheetUs = isUsBankContext(bannerText);
    if (sheetEba && !sheetUs) hasAnyEba = true;
    else if (sheetEba && sheetUs) {
      hasAnyEba = true;
      hasAnyUs = true;
    } else {
      hasAnyUs = true;
    }
    const stdTag = sheetEba && !sheetUs ? "Basel III / EBA CRR" : "Basel III / FFIEC";

    const moneyTol = safeMat !== undefined ? safeMat : Math.max(0.01 * effectiveMaxMoneyScale, 1);
    const tolMoney = (exp: number, act: number) => Math.max(moneyTol, 1e-9 * Math.max(1, effectiveMaxMoneyScale, Math.abs(exp), Math.abs(act)));
    const tolPct = 0.0015; // 15 bps institutional rounding tolerance for 2-decimal displayed percentages
    const zeroCcy = fmtCurrency(0, sheetCurrency);

    const periodSnapshots: Array<{ period: string; colIdx: number; m: Map<BankKey, ExtractedCell>; errKeys: Set<BankKey> }> = [];
    for (let pcIdx = 0; pcIdx < periodCols.length; pcIdx++) {
      const pc = periodCols[pcIdx]!;
      const period = pc.label;
      const colLet = colIdxToLetters(pc.col);
      const m = new Map<BankKey, ExtractedCell>();
      const mPrimary = new Map<BankKey, boolean>();
      const errKeys = new Set<BankKey>();

      for (const mr of matchedRows) {
        const addr = `${colLet}${mr.row + 1}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const err = cellErrorCode(cell);
        if (err) {
          errKeys.add(mr.key);
          pushCheck({
            kind: "BANK_EVAL_ERROR",
            accountKey: `${mr.key}_ERR`,
            sheet: sheet.name,
            period,
            title: `Formula Error (${err}) on ${mr.label} (${period})`,
            status: "FAIL",
            severity: "RED",
            formattedExpected: "Finite numeric value",
            formattedActual: err,
            detail: `Cell ${sheet.name}!${addr} (${mr.label}) evaluated to ${err} — halts affected Basel III / Call Report checks.`,
            refs: [{ sheet: sheet.name, address: addr, label: mr.label }],
          });
          continue;
        }
        const isPct = PCT_KEYS.has(mr.key);
        // RT54-14: Raise unbounded percentage heuristic cap to 100,000 for NPL_COVERAGE!
        const rawNum = cellNumericValue(cell, isPct, UNBOUNDED_PCT_KEYS.has(mr.key), mr.key === "NPL_COVERAGE" ? 100000 : 1000);
        if (rawNum === null) continue;
        let val: number;
        if (isPct) {
          val = rawNum;
        } else {
          const localScale = inferMoneyScaleFromText(mr.label);
          val = rawNum * (localScale !== 1 ? localScale : mr.sectionMoneyScale ?? sheetMoneyScale);
        }
        // RT54-05: Primary "Total ..." row beats earlier non-primary row!
        if (m.has(mr.key)) {
          if (mr.isPrimary && !mPrimary.get(mr.key)) {
            m.set(mr.key, {
              value: val,
              rawValue: rawNum,
              label: mr.label,
              ref: { sheet: sheet.name, address: addr, label: mr.label },
            });
            mPrimary.set(mr.key, true);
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
        mPrimary.set(mr.key, mr.isPrimary);
      }
      periodSnapshots.push({ period, colIdx: pcIdx, m, errKeys });
    }

    // RT54-11: Only infer uniform bare-date spacing when >= 3 evenly spaced bare dates exist (never mis-annualize FY + Q1 pairs!)
    const dateMonthVals = periodSnapshots
      .map((s) => parseBankPeriodOrder(s.period)?.dateMonthIndex)
      .filter((v): v is number => v !== undefined)
      .sort((a, b) => a - b);
    let inferredDateStepMonths = 12;
    if (dateMonthVals.length >= 3) {
      let minPosDiff = Infinity;
      let maxPosDiff = 0;
      for (let i = 1; i < dateMonthVals.length; i++) {
        const diff = dateMonthVals[i]! - dateMonthVals[i - 1]!;
        if (diff > 0) {
          if (diff < minPosDiff) minPosDiff = diff;
          if (diff > maxPosDiff) maxPosDiff = diff;
        }
      }
      if (minPosDiff === maxPosDiff && (minPosDiff === 1 || minPosDiff === 3 || minPosDiff === 6 || minPosDiff === 12)) {
        inferredDateStepMonths = minPosDiff;
      }
    }
    const resolvePeriod = (label: string): ParsedBankPeriod | null => {
      const p = parseBankPeriodOrder(label);
      if (!p) return null;
      if (p.granularity === "DATE_AUTO" && p.dateMonthIndex !== undefined) {
        if (inferredDateStepMonths === 3) return { granularity: "QUARTER", seq: Math.floor(p.dateMonthIndex / 3), endSortKey: p.endSortKey, periodsPerYear: 4 };
        if (inferredDateStepMonths === 6) return { granularity: "HALF", seq: Math.floor(p.dateMonthIndex / 6), endSortKey: p.endSortKey, periodsPerYear: 2 };
        if (inferredDateStepMonths === 1) return { granularity: "MONTH", seq: p.dateMonthIndex, endSortKey: p.endSortKey, periodsPerYear: 12 };
        return { granularity: `YEAR_M${p.dateMonthIndex % 12}`, seq: Math.floor(p.dateMonthIndex / 12), endSortKey: p.endSortKey, periodsPerYear: 1 };
      }
      return p;
    };

    for (const { period, m, errKeys } of periodSnapshots) {
      if (m.size === 0 && errKeys.size === 0) continue;
      const hasErr = (...keys: BankKey[]) => keys.some((k) => errKeys.has(k));
      const pMeta = resolvePeriod(period);
      const ppy = pMeta?.periodsPerYear ?? 1;

      const cet1 = m.get("CET1_CAPITAL");
      const at1 = m.get("AT1_CAPITAL");
      const tier1 = m.get("TIER1_CAPITAL");
      const tier2 = m.get("TIER2_CAPITAL");
      const totalRegCap = m.get("TOTAL_REG_CAPITAL");
      const rwa = m.get("RWA");
      const levExp = m.get("LEVERAGE_EXPOSURE");
      const slrExp = m.get("SLR_EXPOSURE");
      const cet1Ratio = m.get("CET1_RATIO");
      const tier1Ratio = m.get("TIER1_RATIO");
      const totalRbcRatio = m.get("TOTAL_RBC_RATIO");
      const tier1LevRatio = m.get("TIER1_LEVERAGE_RATIO");
      const slrRatio = m.get("SLR");
      const commonEq = m.get("COMMON_EQUITY");
      const goodwill = m.get("GOODWILL");
      const otherIntang = m.get("OTHER_INTANGIBLES");
      const gwIntang = m.get("GOODWILL_INTANG");
      const tce = m.get("TCE");
      const totalAssets = m.get("TOTAL_ASSETS");
      const tangAssets = m.get("TANGIBLE_ASSETS");
      const tceRatio = m.get("TCE_RATIO");

      const intInc = m.get("INTEREST_INCOME");
      const intExp = m.get("INTEREST_EXPENSE");
      const nii = m.get("NET_INTEREST_INCOME");
      const niiFte = m.get("NET_INTEREST_INCOME_FTE");
      const niiIsAnn = nii ? /\b(?:annualized|run[\s-]*rate|annual|ltm|ttm)\b/i.test(nii.label) : false;
      const niiFteIsAnn = niiFte ? /\b(?:annualized|run[\s-]*rate|annual|ltm|ttm)\b/i.test(niiFte.label) : false;
      const aea = m.get("AVG_EARNING_ASSETS");
      const nim = m.get("NIM");
      const nonIntInc = m.get("NON_INTEREST_INCOME");
      const totRev = m.get("TOTAL_REVENUE");
      const nonIntExp = m.get("NON_INTEREST_EXPENSE");
      const ppnr = m.get("PPNR");
      const effRatio = m.get("EFFICIENCY_RATIO");

      const loans = m.get("TOTAL_LOANS");
      const deposits = m.get("TOTAL_DEPOSITS");
      const ldr = m.get("LDR");
      const hqla = m.get("HQLA");
      const netOutflows = m.get("NET_CASH_OUTFLOWS");
      const lcr = m.get("LCR");
      const asf = m.get("ASF");
      const rsf = m.get("RSF");
      const nsfr = m.get("NSFR");
      const npl = m.get("NPL");
      const acl = m.get("ACL");
      const nplRatio = m.get("NPL_RATIO");
      const nplCov = m.get("NPL_COVERAGE");

      // RT54-08: Support separate Goodwill + Other Intangibles rows when combined Goodwill & Intangibles is absent!
      const effectiveGwVal = gwIntang
        ? Math.abs(gwIntang.value)
        : !hasErr("GOODWILL", "OTHER_INTANGIBLES") && (goodwill || otherIntang)
          ? Math.abs(goodwill?.value ?? 0) + Math.abs(otherIntang?.value ?? 0)
          : undefined;
      const effectiveGwRefs: BankCellRef[] = gwIntang
        ? [gwIntang.ref]
        : [goodwill?.ref, otherIntang?.ref].filter((x): x is BankCellRef => Boolean(x));
      const hasGwErr = gwIntang ? hasErr("GOODWILL_INTANG") : hasErr("GOODWILL_INTANG", "GOODWILL", "OTHER_INTANGIBLES");

      schedule.push({
        sheet: sheet.name,
        currency: sheetCurrency,
        period,
        periodIndex: schedule.length,
        periodsPerYear: ppy,
        moneyTol,
        cet1Capital: cet1?.value,
        at1Capital: at1?.value,
        tier1Capital: tier1?.value,
        tier2Capital: tier2?.value,
        totalRegCapital: totalRegCap?.value,
        rwa: rwa?.value,
        leverageExposure: levExp?.value,
        slrExposure: slrExp?.value,
        cet1Ratio: cet1Ratio?.value,
        tier1Ratio: tier1Ratio?.value,
        totalRbcRatio: totalRbcRatio?.value,
        tier1LeverageRatio: tier1LevRatio?.value,
        slrRatio: slrRatio?.value,
        commonEquity: commonEq?.value,
        goodwill: goodwill?.value,
        otherIntangibles: otherIntang?.value,
        goodwillIntangibles: effectiveGwVal,
        tangibleCommonEquity: tce?.value,
        totalAssets: totalAssets?.value,
        tangibleAssets: tangAssets?.value,
        tceRatio: tceRatio?.value,
        interestIncome: intInc?.value,
        interestExpense: intExp?.value,
        netInterestIncome: nii?.value,
        netInterestIncomeFte: niiFte?.value,
        niiIsAnnualized: niiIsAnn,
        avgEarningAssets: aea?.value,
        nim: nim?.value,
        nonInterestIncome: nonIntInc?.value,
        totalRevenue: totRev?.value,
        nonInterestExpense: nonIntExp?.value,
        ppnr: ppnr?.value,
        efficiencyRatio: effRatio?.value,
        totalLoans: loans?.value,
        totalDeposits: deposits?.value,
        ldr: ldr?.value,
        hqla: hqla?.value,
        netCashOutflows30d: netOutflows?.value,
        lcr: lcr?.value,
        availableStableFunding: asf?.value,
        requiredStableFunding: rsf?.value,
        nsfr: nsfr?.value,
        nonPerformingLoans: npl?.value,
        allowanceCreditLosses: acl?.value,
        nplRatio: nplRatio?.value,
        nplCoverageRatio: nplCov?.value,
        refs: Array.from(m.values()).map((v) => v.ref),
      });

      // Domain-Bound Guards (RT54-09: complete coverage across all denominator & non-negative balance lines!)
      const guardPositive = (cell: ExtractedCell | undefined, key: BankKey, name: string, kind: BankAuditCheck["kind"]) => {
        if (!hasErr(key) && cell && cell.value <= 0) {
          pushCheck({
            kind,
            accountKey: `${key}_DOMAIN`,
            sheet: sheet.name,
            period,
            title: `Invalid Non-Positive ${name} (${period})`,
            status: "FAIL",
            severity: "RED",
            formattedExpected: `> ${zeroCcy}`,
            formattedActual: fmtCurrency(cell.value, sheetCurrency),
            detail: `${name} (${fmtCurrency(cell.value, sheetCurrency)}) must be strictly positive.`,
            refs: [cell.ref],
          });
        }
      };
      const guardNonNeg = (cell: ExtractedCell | undefined, key: BankKey, name: string, kind: BankAuditCheck["kind"]) => {
        if (!hasErr(key) && cell && cell.value < -1e-6) {
          pushCheck({
            kind,
            accountKey: `${key}_DOMAIN`,
            sheet: sheet.name,
            period,
            title: `Invalid Negative ${name} (${period})`,
            status: "FAIL",
            severity: "RED",
            formattedExpected: `>= ${zeroCcy}`,
            formattedActual: fmtCurrency(cell.value, sheetCurrency),
            detail: `${name} (${fmtCurrency(cell.value, sheetCurrency)}) cannot be negative.`,
            refs: [cell.ref],
          });
        }
      };
      guardPositive(rwa, "RWA", "Risk-Weighted Assets (RWA)", "BANK_CAPITAL_PROOF");
      guardPositive(levExp, "LEVERAGE_EXPOSURE", "Leverage Exposure / Avg Assets", "BANK_CAPITAL_PROOF");
      guardPositive(slrExp, "SLR_EXPOSURE", "Total Leverage Exposure (SLR)", "BANK_CAPITAL_PROOF");
      guardPositive(tangAssets, "TANGIBLE_ASSETS", "Tangible Assets", "BANK_CAPITAL_PROOF");
      guardPositive(aea, "AVG_EARNING_ASSETS", "Average Earning Assets", "BANK_EARNINGS_PROOF");
      guardNonNeg(loans, "TOTAL_LOANS", "Total Loans", "BANK_LIQUIDITY_PROOF");
      guardPositive(deposits, "TOTAL_DEPOSITS", "Total Deposits", "BANK_LIQUIDITY_PROOF");
      guardNonNeg(hqla, "HQLA", "High-Quality Liquid Assets (HQLA)", "BANK_LIQUIDITY_PROOF");
      if (!hasErr("NET_CASH_OUTFLOWS") && netOutflows && Math.abs(netOutflows.value) <= 1e-6) {
        pushCheck({
          kind: "BANK_LIQUIDITY_PROOF",
          accountKey: "NET_CASH_OUTFLOWS_DOMAIN",
          sheet: sheet.name,
          period,
          title: `Invalid Zero 30-Day Net Cash Outflows (${period})`,
          status: "FAIL",
          severity: "RED",
          formattedExpected: `!= ${zeroCcy}`,
          formattedActual: fmtCurrency(netOutflows.value, sheetCurrency),
          detail: `30-Day Net Cash Outflows (${fmtCurrency(netOutflows.value, sheetCurrency)}) cannot be zero in a Basel III LCR denominator.`,
          refs: [netOutflows.ref],
        });
      }
      guardNonNeg(asf, "ASF", "Available Stable Funding (ASF)", "BANK_LIQUIDITY_PROOF");
      guardPositive(rsf, "RSF", "Required Stable Funding (RSF)", "BANK_LIQUIDITY_PROOF");
      guardNonNeg(npl, "NPL", "Non-Performing Loans (NPLs)", "BANK_ASSET_QUALITY_PROOF");
      guardNonNeg(acl, "ACL", "Allowance for Credit Losses (ACL)", "BANK_ASSET_QUALITY_PROOF");

      // ── CHECK 1: Basel III Regulatory Capital Stack & Ratios ──
      if (!hasErr("CET1_CAPITAL", "AT1_CAPITAL", "TIER1_CAPITAL") && cet1 && at1 && tier1) {
        hasCapitalStack = true;
        const expT1 = cet1.value + at1.value;
        const ok = Math.abs(tier1.value - expT1) <= tolMoney(expT1, tier1.value);
        pushCheck({
          kind: "BANK_CAPITAL_PROOF",
          accountKey: "BANK_TIER1_STACK_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `${stdTag} Tier 1 Capital Stack Proof (${period})` : `${stdTag} Tier 1 Capital Stack Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expT1,
          actualValue: tier1.value,
          formattedExpected: fmtCurrency(expT1, sheetCurrency),
          formattedActual: fmtCurrency(tier1.value, sheetCurrency),
          detail: ok
            ? `CET1 (${fmtCurrency(cet1.value, sheetCurrency)}) + AT1 (${fmtCurrency(at1.value, sheetCurrency)}) ties to Tier 1 Capital (${fmtCurrency(tier1.value, sheetCurrency)}).`
            : `Expected Tier 1 Capital ${fmtCurrency(expT1, sheetCurrency)}, but schedule reports ${fmtCurrency(tier1.value, sheetCurrency)}.`,
          refs: [cet1.ref, at1.ref, tier1.ref],
        });
      }
      if (!hasErr("TIER1_CAPITAL", "TIER2_CAPITAL", "TOTAL_REG_CAPITAL") && tier1 && tier2 && totalRegCap) {
        hasCapitalStack = true;
        const expTotCap = tier1.value + tier2.value;
        const ok = Math.abs(totalRegCap.value - expTotCap) <= tolMoney(expTotCap, totalRegCap.value);
        pushCheck({
          kind: "BANK_CAPITAL_PROOF",
          accountKey: "BANK_TOTAL_CAP_STACK_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `${stdTag} Total Regulatory Capital Stack Proof (${period})` : `${stdTag} Total Regulatory Capital Stack Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expTotCap,
          actualValue: totalRegCap.value,
          formattedExpected: fmtCurrency(expTotCap, sheetCurrency),
          formattedActual: fmtCurrency(totalRegCap.value, sheetCurrency),
          detail: ok
            ? `Tier 1 (${fmtCurrency(tier1.value, sheetCurrency)}) + Tier 2 (${fmtCurrency(tier2.value, sheetCurrency)}) ties to Total Capital (${fmtCurrency(totalRegCap.value, sheetCurrency)}).`
            : `Expected Total Regulatory Capital ${fmtCurrency(expTotCap, sheetCurrency)}, but schedule reports ${fmtCurrency(totalRegCap.value, sheetCurrency)}.`,
          refs: [tier1.ref, tier2.ref, totalRegCap.ref],
        });
      }
      const compCet1 = !hasErr("CET1_CAPITAL", "RWA") && cet1 && rwa && rwa.value > 1e-6 ? cet1.value / rwa.value : undefined;
      if (!hasErr("CET1_RATIO") && cet1Ratio && compCet1 !== undefined) {
        hasCapitalStack = true;
        const ok = Math.abs(cet1Ratio.value - compCet1) <= tolPct;
        pushCheck({
          kind: "BANK_CAPITAL_PROOF",
          accountKey: "BANK_CET1_RATIO_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Basel III CET1 Ratio Proof (${period})` : `Basel III CET1 Ratio Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: compCet1,
          actualValue: cet1Ratio.value,
          formattedExpected: fmtPct(compCet1),
          formattedActual: fmtPct(cet1Ratio.value),
          detail: ok
            ? `CET1 (${fmtCurrency(cet1!.value, sheetCurrency)}) ÷ RWA (${fmtCurrency(rwa!.value, sheetCurrency)}) ties to CET1 Ratio (${fmtPct(cet1Ratio.value)}).`
            : `Expected CET1 Ratio ${fmtPct(compCet1)}, but schedule reports ${fmtPct(cet1Ratio.value)}.`,
          refs: [cet1!.ref, rwa!.ref, cet1Ratio.ref],
        });
      }
      const compTier1 = !hasErr("TIER1_CAPITAL", "RWA") && tier1 && rwa && rwa.value > 1e-6 ? tier1.value / rwa.value : undefined;
      if (!hasErr("TIER1_RATIO") && tier1Ratio && compTier1 !== undefined) {
        hasCapitalStack = true;
        const ok = Math.abs(tier1Ratio.value - compTier1) <= tolPct;
        pushCheck({
          kind: "BANK_CAPITAL_PROOF",
          accountKey: "BANK_TIER1_RATIO_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Basel III Tier 1 Capital Ratio Proof (${period})` : `Basel III Tier 1 Capital Ratio Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: compTier1,
          actualValue: tier1Ratio.value,
          formattedExpected: fmtPct(compTier1),
          formattedActual: fmtPct(tier1Ratio.value),
          detail: ok
            ? `Tier 1 (${fmtCurrency(tier1!.value, sheetCurrency)}) ÷ RWA (${fmtCurrency(rwa!.value, sheetCurrency)}) ties to Tier 1 Ratio (${fmtPct(tier1Ratio.value)}).`
            : `Expected Tier 1 Ratio ${fmtPct(compTier1)}, but schedule reports ${fmtPct(tier1Ratio.value)}.`,
          refs: [tier1!.ref, rwa!.ref, tier1Ratio.ref],
        });
      }
      const compTotalRbc = !hasErr("TOTAL_REG_CAPITAL", "RWA") && totalRegCap && rwa && rwa.value > 1e-6 ? totalRegCap.value / rwa.value : undefined;
      if (!hasErr("TOTAL_RBC_RATIO") && totalRbcRatio && compTotalRbc !== undefined) {
        hasCapitalStack = true;
        const ok = Math.abs(totalRbcRatio.value - compTotalRbc) <= tolPct;
        pushCheck({
          kind: "BANK_CAPITAL_PROOF",
          accountKey: "BANK_TOTAL_RBC_RATIO_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Basel III Total Risk-Based Capital (RBC) Ratio Proof (${period})` : `Basel III Total Risk-Based Capital (RBC) Ratio Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: compTotalRbc,
          actualValue: totalRbcRatio.value,
          formattedExpected: fmtPct(compTotalRbc),
          formattedActual: fmtPct(totalRbcRatio.value),
          detail: ok
            ? `Total Capital (${fmtCurrency(totalRegCap!.value, sheetCurrency)}) ÷ RWA (${fmtCurrency(rwa!.value, sheetCurrency)}) ties to Total RBC (${fmtPct(totalRbcRatio.value)}).`
            : `Expected Total RBC Ratio ${fmtPct(compTotalRbc)}, but schedule reports ${fmtPct(totalRbcRatio.value)}.`,
          refs: [totalRegCap!.ref, rwa!.ref, totalRbcRatio.ref],
        });
      }
      const compLev = !hasErr("TIER1_CAPITAL", "LEVERAGE_EXPOSURE") && tier1 && levExp && levExp.value > 1e-6 ? tier1.value / levExp.value : undefined;
      if (!hasErr("TIER1_LEVERAGE_RATIO") && tier1LevRatio && compLev !== undefined) {
        hasCapitalStack = true;
        const ok = Math.abs(tier1LevRatio.value - compLev) <= tolPct;
        pushCheck({
          kind: "BANK_CAPITAL_PROOF",
          accountKey: "BANK_TIER1_LEVERAGE_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Tier 1 Leverage Ratio Proof (${period})` : `Tier 1 Leverage Ratio Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: compLev,
          actualValue: tier1LevRatio.value,
          formattedExpected: fmtPct(compLev),
          formattedActual: fmtPct(tier1LevRatio.value),
          detail: ok
            ? `Tier 1 Capital (${fmtCurrency(tier1!.value, sheetCurrency)}) ÷ Leverage Exposure (${fmtCurrency(levExp!.value, sheetCurrency)}) ties to ${fmtPct(tier1LevRatio.value)}.`
            : `Expected Tier 1 Leverage Ratio ${fmtPct(compLev)}, but schedule reports ${fmtPct(tier1LevRatio.value)}.`,
          refs: [tier1!.ref, levExp!.ref, tier1LevRatio.ref],
        });
      }
      // RT54-01: Dedicated Basel III Supplementary Leverage Ratio (SLR) Proof!
      const compSlr = !hasErr("TIER1_CAPITAL", "SLR_EXPOSURE") && tier1 && slrExp && slrExp.value > 1e-6 ? tier1.value / slrExp.value : undefined;
      if (!hasErr("SLR") && slrRatio && compSlr !== undefined) {
        hasCapitalStack = true;
        const ok = Math.abs(slrRatio.value - compSlr) <= tolPct;
        pushCheck({
          kind: "BANK_CAPITAL_PROOF",
          accountKey: "BANK_SLR_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Supplementary Leverage Ratio (SLR) Proof (${period})` : `Supplementary Leverage Ratio (SLR) Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: compSlr,
          actualValue: slrRatio.value,
          formattedExpected: fmtPct(compSlr),
          formattedActual: fmtPct(slrRatio.value),
          detail: ok
            ? `Tier 1 Capital (${fmtCurrency(tier1!.value, sheetCurrency)}) ÷ Total Leverage Exposure (${fmtCurrency(slrExp!.value, sheetCurrency)}) ties to SLR (${fmtPct(slrRatio.value)}).`
            : `Expected SLR ${fmtPct(compSlr)}, but schedule reports ${fmtPct(slrRatio.value)}.`,
          refs: [tier1!.ref, slrExp!.ref, slrRatio.ref],
        });
      }
      if (!hasErr("COMMON_EQUITY", "TCE") && !hasGwErr && commonEq && effectiveGwVal !== undefined && tce) {
        hasCapitalStack = true;
        const expTce = commonEq.value - effectiveGwVal;
        const ok = Math.abs(tce.value - expTce) <= tolMoney(expTce, tce.value);
        pushCheck({
          kind: "BANK_CAPITAL_PROOF",
          accountKey: "BANK_TCE_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Tangible Common Equity (TCE) Proof (${period})` : `Tangible Common Equity (TCE) Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expTce,
          actualValue: tce.value,
          formattedExpected: fmtCurrency(expTce, sheetCurrency),
          formattedActual: fmtCurrency(tce.value, sheetCurrency),
          detail: ok
            ? `Common Equity (${fmtCurrency(commonEq.value, sheetCurrency)}) − Goodwill & Intangibles (${fmtCurrency(effectiveGwVal, sheetCurrency)}) ties to TCE (${fmtCurrency(tce.value, sheetCurrency)}).`
            : `Expected TCE ${fmtCurrency(expTce, sheetCurrency)}, but schedule reports ${fmtCurrency(tce.value, sheetCurrency)}.`,
          refs: [commonEq.ref, ...effectiveGwRefs, tce.ref],
        });
      }
      // RT54-08: Total Assets - Goodwill - Intangibles === Tangible Assets proof!
      if (!hasErr("TOTAL_ASSETS", "TANGIBLE_ASSETS") && !hasGwErr && totalAssets && effectiveGwVal !== undefined && tangAssets) {
        hasCapitalStack = true;
        const expTangAssets = totalAssets.value - effectiveGwVal;
        const ok = Math.abs(tangAssets.value - expTangAssets) <= tolMoney(expTangAssets, tangAssets.value);
        pushCheck({
          kind: "BANK_CAPITAL_PROOF",
          accountKey: "BANK_TANGIBLE_ASSETS_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Tangible Assets Proof (${period})` : `Tangible Assets Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expTangAssets,
          actualValue: tangAssets.value,
          formattedExpected: fmtCurrency(expTangAssets, sheetCurrency),
          formattedActual: fmtCurrency(tangAssets.value, sheetCurrency),
          detail: ok
            ? `Total Assets (${fmtCurrency(totalAssets.value, sheetCurrency)}) − Goodwill & Intangibles (${fmtCurrency(effectiveGwVal, sheetCurrency)}) ties to Tangible Assets (${fmtCurrency(tangAssets.value, sheetCurrency)}).`
            : `Expected Tangible Assets ${fmtCurrency(expTangAssets, sheetCurrency)}, but schedule reports ${fmtCurrency(tangAssets.value, sheetCurrency)}.`,
          refs: [totalAssets.ref, ...effectiveGwRefs, tangAssets.ref],
        });
      }
      if (!hasErr("TCE", "TANGIBLE_ASSETS", "TCE_RATIO") && tce && tangAssets && tangAssets.value > 1e-6 && tceRatio) {
        hasCapitalStack = true;
        const expTceR = tce.value / tangAssets.value;
        const ok = Math.abs(tceRatio.value - expTceR) <= tolPct;
        pushCheck({
          kind: "BANK_CAPITAL_PROOF",
          accountKey: "BANK_TCE_RATIO_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `TCE / Tangible Assets Ratio Proof (${period})` : `TCE / Tangible Assets Ratio Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expTceR,
          actualValue: tceRatio.value,
          formattedExpected: fmtPct(expTceR),
          formattedActual: fmtPct(tceRatio.value),
          detail: ok
            ? `TCE (${fmtCurrency(tce.value, sheetCurrency)}) ÷ Tangible Assets (${fmtCurrency(tangAssets.value, sheetCurrency)}) ties to ${fmtPct(tceRatio.value)}.`
            : `Expected TCE/TA ${fmtPct(expTceR)}, but schedule reports ${fmtPct(tceRatio.value)}.`,
          refs: [tce.ref, tangAssets.ref, tceRatio.ref],
        });
      }

      // ── CHECK 2: Bank Earnings Quality (NII, NIM, Total Revenue, PPNR & Efficiency Ratio) ──
      if (!hasErr("INTEREST_INCOME", "INTEREST_EXPENSE", "NET_INTEREST_INCOME") && intInc && intExp && nii) {
        hasEarningsNim = true;
        const expNii = intInc.value - Math.abs(intExp.value);
        const ok = Math.abs(nii.value - expNii) <= tolMoney(expNii, nii.value);
        pushCheck({
          kind: "BANK_EARNINGS_PROOF",
          accountKey: "BANK_NII_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Net Interest Income (NII) Proof (${period})` : `Net Interest Income (NII) Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expNii,
          actualValue: nii.value,
          formattedExpected: fmtCurrency(expNii, sheetCurrency),
          formattedActual: fmtCurrency(nii.value, sheetCurrency),
          detail: ok
            ? `Interest Income (${fmtCurrency(intInc.value, sheetCurrency)}) − Interest Expense (${fmtCurrency(Math.abs(intExp.value), sheetCurrency)}) ties to NII (${fmtCurrency(nii.value, sheetCurrency)}).`
            : `Expected NII ${fmtCurrency(expNii, sheetCurrency)}, but schedule reports ${fmtCurrency(nii.value, sheetCurrency)}.`,
          refs: [intInc.ref, intExp.ref, nii.ref],
        });
      }
      // RT54-06: Support FTE NII alongside GAAP NII for NIM without breaking GAAP Interest Income - Expense!
      const annNiiGaap = !hasErr("NET_INTEREST_INCOME") && nii ? (niiIsAnn ? nii.value : nii.value * ppy) : undefined;
      const annNiiFte = !hasErr("NET_INTEREST_INCOME_FTE") && niiFte ? (niiFteIsAnn ? niiFte.value : niiFte.value * ppy) : undefined;
      const nimPrefersFte = nim ? /\b(?:fte|taxable[\s-]*equivalent)\b/i.test(nim.label) : false;
      const compNimGaap = annNiiGaap !== undefined && !hasErr("AVG_EARNING_ASSETS") && aea && aea.value > 1e-6 ? annNiiGaap / aea.value : undefined;
      const compNimFte = annNiiFte !== undefined && !hasErr("AVG_EARNING_ASSETS") && aea && aea.value > 1e-6 ? annNiiFte / aea.value : undefined;
      let useFteForNim = false;
      if (compNimFte !== undefined) {
        if (nimPrefersFte || compNimGaap === undefined) useFteForNim = true;
        else if (nim && Math.abs(nim.value - compNimGaap) > tolPct && Math.abs(nim.value - compNimFte) <= tolPct) useFteForNim = true;
      }
      const compNim = useFteForNim ? compNimFte : compNimGaap;
      const activeNimNiiCell = useFteForNim ? niiFte : nii;
      const activeAnnNii = useFteForNim ? annNiiFte : annNiiGaap;
      const activeNiiIsAnn = useFteForNim ? niiFteIsAnn : niiIsAnn;
      if (!hasErr("NIM") && nim && compNim !== undefined && activeNimNiiCell && activeAnnNii !== undefined) {
        hasEarningsNim = true;
        const ok = Math.abs(nim.value - compNim) <= tolPct;
        pushCheck({
          kind: "BANK_EARNINGS_PROOF",
          accountKey: "BANK_NIM_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Net Interest Margin (NIM) Proof (${period})` : `Net Interest Margin (NIM) Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: compNim,
          actualValue: nim.value,
          formattedExpected: fmtPct(compNim),
          formattedActual: fmtPct(nim.value),
          detail: ok
            ? `${!activeNiiIsAnn && ppy > 1 ? "Annualized " : ""}${useFteForNim ? "FTE " : ""}NII (${fmtCurrency(activeAnnNii, sheetCurrency)}) ÷ Average Earning Assets (${fmtCurrency(aea!.value, sheetCurrency)}) ties to NIM (${fmtPct(nim.value)}).`
            : `Expected NIM ${fmtPct(compNim)}, but schedule reports ${fmtPct(nim.value)}.`,
          refs: [activeNimNiiCell.ref, aea!.ref, nim.ref],
        });
      }
      if (!hasErr("NET_INTEREST_INCOME", "NON_INTEREST_INCOME", "TOTAL_REVENUE") && nii && nonIntInc && totRev) {
        hasEarningsNim = true;
        const expRev = nii.value + nonIntInc.value;
        const ok = Math.abs(totRev.value - expRev) <= tolMoney(expRev, totRev.value);
        pushCheck({
          kind: "BANK_EARNINGS_PROOF",
          accountKey: "BANK_TOTAL_REV_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Total Bank Revenue (NII + Fee Income) Proof (${period})` : `Total Bank Revenue Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expRev,
          actualValue: totRev.value,
          formattedExpected: fmtCurrency(expRev, sheetCurrency),
          formattedActual: fmtCurrency(totRev.value, sheetCurrency),
          detail: ok
            ? `NII (${fmtCurrency(nii.value, sheetCurrency)}) + Non-Interest Income (${fmtCurrency(nonIntInc.value, sheetCurrency)}) ties to Total Revenue (${fmtCurrency(totRev.value, sheetCurrency)}).`
            : `Expected Total Revenue ${fmtCurrency(expRev, sheetCurrency)}, but schedule reports ${fmtCurrency(totRev.value, sheetCurrency)}.`,
          refs: [nii.ref, nonIntInc.ref, totRev.ref],
        });
      }
      // RT54-16: Halt effTotRevVal fallback when TOTAL_REVENUE itself has a formula error!
      const effTotRevVal = hasErr("TOTAL_REVENUE")
        ? undefined
        : totRev
          ? totRev.value
          : !hasErr("NET_INTEREST_INCOME", "NON_INTEREST_INCOME") && nii && nonIntInc
            ? nii.value + nonIntInc.value
            : undefined;
      if (!hasErr("NON_INTEREST_EXPENSE", "PPNR") && effTotRevVal !== undefined && nonIntExp && ppnr) {
        hasEarningsNim = true;
        const expPpnr = effTotRevVal - Math.abs(nonIntExp.value);
        const ok = Math.abs(ppnr.value - expPpnr) <= tolMoney(expPpnr, ppnr.value);
        pushCheck({
          kind: "BANK_EARNINGS_PROOF",
          accountKey: "BANK_PPNR_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Pre-Provision Net Revenue (PPNR) Proof (${period})` : `Pre-Provision Net Revenue (PPNR) Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expPpnr,
          actualValue: ppnr.value,
          formattedExpected: fmtCurrency(expPpnr, sheetCurrency),
          formattedActual: fmtCurrency(ppnr.value, sheetCurrency),
          detail: ok
            ? `Total Revenue (${fmtCurrency(effTotRevVal, sheetCurrency)}) − Non-Interest Expense (${fmtCurrency(Math.abs(nonIntExp.value), sheetCurrency)}) ties to PPNR (${fmtCurrency(ppnr.value, sheetCurrency)}).`
            : `Expected PPNR ${fmtCurrency(expPpnr, sheetCurrency)}, but schedule reports ${fmtCurrency(ppnr.value, sheetCurrency)}.`,
          refs: [totRev?.ref, nii?.ref, nonIntInc?.ref, nonIntExp.ref, ppnr.ref].filter((x): x is BankCellRef => Boolean(x)),
        });
      }
      const compEff = !hasErr("NON_INTEREST_EXPENSE") && nonIntExp && effTotRevVal !== undefined && effTotRevVal > 1e-6 ? Math.abs(nonIntExp.value) / effTotRevVal : undefined;
      if (!hasErr("EFFICIENCY_RATIO") && effRatio && compEff !== undefined) {
        hasEarningsNim = true;
        const ok = Math.abs(effRatio.value - compEff) <= tolPct;
        pushCheck({
          kind: "BANK_EARNINGS_PROOF",
          accountKey: "BANK_EFFICIENCY_RATIO_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Bank Efficiency Ratio Proof (${period})` : `Bank Efficiency Ratio Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: compEff,
          actualValue: effRatio.value,
          formattedExpected: fmtPct(compEff),
          formattedActual: fmtPct(effRatio.value),
          detail: ok
            ? `Non-Interest Expense (${fmtCurrency(Math.abs(nonIntExp!.value), sheetCurrency)}) ÷ Total Revenue (${fmtCurrency(effTotRevVal!, sheetCurrency)}) ties to Efficiency Ratio (${fmtPct(effRatio.value)}).`
            : `Expected Efficiency Ratio ${fmtPct(compEff)}, but schedule reports ${fmtPct(effRatio.value)}.`,
          refs: [nonIntExp!.ref, totRev?.ref, nii?.ref, nonIntInc?.ref, effRatio.ref].filter((x): x is BankCellRef => Boolean(x)),
        });
      }

      // ── CHECK 3: Basel III Liquidity & Funding (LDR, LCR, NSFR) ──
      const compLdr = !hasErr("TOTAL_LOANS", "TOTAL_DEPOSITS") && loans && loans.value >= 0 && deposits && deposits.value > 1e-6 ? loans.value / deposits.value : undefined;
      if (!hasErr("LDR") && ldr && compLdr !== undefined) {
        hasLiquidityLcr = true;
        const ok = Math.abs(ldr.value - compLdr) <= tolPct;
        pushCheck({
          kind: "BANK_LIQUIDITY_PROOF",
          accountKey: "BANK_LDR_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Loan-to-Deposit Ratio (LDR) Proof (${period})` : `Loan-to-Deposit Ratio (LDR) Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: compLdr,
          actualValue: ldr.value,
          formattedExpected: fmtPct(compLdr),
          formattedActual: fmtPct(ldr.value),
          detail: ok
            ? `Total Loans (${fmtCurrency(loans!.value, sheetCurrency)}) ÷ Total Deposits (${fmtCurrency(deposits!.value, sheetCurrency)}) ties to LDR (${fmtPct(ldr.value)}).`
            : `Expected LDR ${fmtPct(compLdr)}, but schedule reports ${fmtPct(ldr.value)}.`,
          refs: [loans!.ref, deposits!.ref, ldr.ref],
        });
      }
      const compLcr = !hasErr("HQLA", "NET_CASH_OUTFLOWS") && hqla && hqla.value >= 0 && netOutflows && Math.abs(netOutflows.value) > 1e-6 ? hqla.value / Math.abs(netOutflows.value) : undefined;
      if (!hasErr("LCR") && lcr && compLcr !== undefined) {
        hasLiquidityLcr = true;
        const ok = Math.abs(lcr.value - compLcr) <= tolPct;
        pushCheck({
          kind: "BANK_LIQUIDITY_PROOF",
          accountKey: "BANK_LCR_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Basel III Liquidity Coverage Ratio (LCR) Proof (${period})` : `Basel III Liquidity Coverage Ratio (LCR) Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: compLcr,
          actualValue: lcr.value,
          formattedExpected: fmtPct(compLcr),
          formattedActual: fmtPct(lcr.value),
          detail: ok
            ? `HQLA (${fmtCurrency(hqla!.value, sheetCurrency)}) ÷ 30-Day Net Cash Outflows (${fmtCurrency(Math.abs(netOutflows!.value), sheetCurrency)}) ties to LCR (${fmtPct(lcr.value)}).`
            : `Expected LCR ${fmtPct(compLcr)}, but schedule reports ${fmtPct(lcr.value)}.`,
          refs: [hqla!.ref, netOutflows!.ref, lcr.ref],
        });
      }
      const compNsfr = !hasErr("ASF", "RSF") && asf && asf.value >= 0 && rsf && rsf.value > 1e-6 ? asf.value / rsf.value : undefined;
      if (!hasErr("NSFR") && nsfr && compNsfr !== undefined) {
        hasLiquidityLcr = true;
        const ok = Math.abs(nsfr.value - compNsfr) <= tolPct;
        pushCheck({
          kind: "BANK_LIQUIDITY_PROOF",
          accountKey: "BANK_NSFR_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Basel III Net Stable Funding Ratio (NSFR) Proof (${period})` : `Basel III Net Stable Funding Ratio (NSFR) Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: compNsfr,
          actualValue: nsfr.value,
          formattedExpected: fmtPct(compNsfr),
          formattedActual: fmtPct(nsfr.value),
          detail: ok
            ? `Available Stable Funding (${fmtCurrency(asf!.value, sheetCurrency)}) ÷ Required Stable Funding (${fmtCurrency(rsf!.value, sheetCurrency)}) ties to NSFR (${fmtPct(nsfr.value)}).`
            : `Expected NSFR ${fmtPct(compNsfr)}, but schedule reports ${fmtPct(nsfr.value)}.`,
          refs: [asf!.ref, rsf!.ref, nsfr.ref],
        });
      }

      // ── CHECK 4: Bank Asset Quality (NPL Ratio & NPL Reserve Coverage) ──
      const compNplR = !hasErr("NPL", "TOTAL_LOANS") && npl && npl.value >= 0 && loans && loans.value > 1e-6 ? npl.value / loans.value : undefined;
      if (!hasErr("NPL_RATIO") && nplRatio && compNplR !== undefined) {
        hasAssetQuality = true;
        const ok = Math.abs(nplRatio.value - compNplR) <= tolPct;
        pushCheck({
          kind: "BANK_ASSET_QUALITY_PROOF",
          accountKey: "BANK_NPL_RATIO_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Non-Performing Loan (NPL) Ratio Proof (${period})` : `Non-Performing Loan (NPL) Ratio Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: compNplR,
          actualValue: nplRatio.value,
          formattedExpected: fmtPct(compNplR),
          formattedActual: fmtPct(nplRatio.value),
          detail: ok
            ? `NPLs (${fmtCurrency(npl!.value, sheetCurrency)}) ÷ Total Loans (${fmtCurrency(loans!.value, sheetCurrency)}) ties to NPL Ratio (${fmtPct(nplRatio.value)}).`
            : `Expected NPL Ratio ${fmtPct(compNplR)}, but schedule reports ${fmtPct(nplRatio.value)}.`,
          refs: [npl!.ref, loans!.ref, nplRatio.ref],
        });
      }
      const compNplCov = !hasErr("ACL", "NPL") && acl && acl.value >= 0 && npl && npl.value > 1e-6 ? acl.value / npl.value : undefined;
      if (!hasErr("NPL_COVERAGE") && nplCov && compNplCov !== undefined) {
        hasAssetQuality = true;
        const ok = Math.abs(nplCov.value - compNplCov) <= tolPct;
        pushCheck({
          kind: "BANK_ASSET_QUALITY_PROOF",
          accountKey: "BANK_NPL_COVERAGE_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `NPL Reserve Coverage Ratio Proof (${period})` : `NPL Reserve Coverage Ratio Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: compNplCov,
          actualValue: nplCov.value,
          formattedExpected: fmtPct(compNplCov),
          formattedActual: fmtPct(nplCov.value),
          detail: ok
            ? `Allowance for Credit Losses (${fmtCurrency(acl!.value, sheetCurrency)}) ÷ NPLs (${fmtCurrency(npl!.value, sheetCurrency)}) ties to ${fmtPct(nplCov.value)}.`
            : `Expected NPL Coverage ${fmtPct(compNplCov)}, but schedule reports ${fmtPct(nplCov.value)}.`,
          refs: [acl!.ref, npl!.ref, nplCov.ref],
        });
      }

      // ── CHECK 5: 4 Independent Institutional Prudential / Basel III / FDIC Risk Watches (AMBER!) ──
      // 5A. Basel III Capital Conservation Buffer / FDIC Well-Capitalized / EBA CRR Watch (RT54-07 + RT54-01 + RT54-16)
      const effCet1 = compCet1 ?? (!hasErr("CET1_RATIO") ? cet1Ratio?.value : undefined);
      const effT1 = compTier1 ?? (!hasErr("TIER1_RATIO") ? tier1Ratio?.value : undefined);
      const effTotRbc = compTotalRbc ?? (!hasErr("TOTAL_RBC_RATIO") ? totalRbcRatio?.value : undefined);
      const effLev = compLev ?? (!hasErr("TIER1_LEVERAGE_RATIO") ? tier1LevRatio?.value : undefined);
      const effSlr = compSlr ?? (!hasErr("SLR") ? slrRatio?.value : undefined);
      const levFloor = sheetEba && !sheetUs ? 0.03 : 0.05;
      const capBreaches: string[] = [];
      if (effCet1 !== undefined && effCet1 < 0.07 - 1e-6) capBreaches.push(`CET1 ${fmtPct(effCet1)} < 7.00%`);
      if (effT1 !== undefined && effT1 < 0.085 - 1e-6) capBreaches.push(`Tier 1 ${fmtPct(effT1)} < 8.50%`);
      if (effTotRbc !== undefined && effTotRbc < 0.105 - 1e-6) capBreaches.push(`Total RBC ${fmtPct(effTotRbc)} < 10.50%`);
      if (effLev !== undefined && effLev < levFloor - 1e-6) {
        capBreaches.push(`Tier 1 Leverage ${fmtPct(effLev)} < ${fmtPct(levFloor)}`);
      }
      if (effSlr !== undefined && effSlr < 0.03 - 1e-6) capBreaches.push(`SLR ${fmtPct(effSlr)} < 3.00%`);
      if (capBreaches.length > 0) {
        hasCapitalStack = true;
        pushCheck({
          kind: "BANK_PRUDENTIAL_WATCH",
          accountKey: "BANK_BASEL3_CAPITAL_WATCH",
          sheet: sheet.name,
          period,
          title: `Basel III Capital Buffer / PCA Threshold Watch (${capBreaches.join(" · ")}) (${period})`,
          status: "WARNING",
          severity: "AMBER",
          formattedExpected: `CET1 >= 7.0% · T1 >= 8.5% · RBC >= 10.5% · Lev >= ${sheetEba && !sheetUs ? "3.0%" : "5.0%"}`,
          formattedActual: capBreaches.join(" · "),
          detail: `Regulatory capital falls below Basel III Capital Conservation Buffer / ${sheetEba && !sheetUs ? "EBA CRR Art. 92" : "FDIC Well-Capitalized"} thresholds — dividend/buyback payout restrictions may apply.`,
          refs: [cet1Ratio?.ref, tier1Ratio?.ref, totalRbcRatio?.ref, tier1LevRatio?.ref, slrRatio?.ref, cet1?.ref, tier1?.ref, totalRegCap?.ref, rwa?.ref, levExp?.ref, slrExp?.ref].filter((x): x is BankCellRef => Boolean(x)),
        });
      }

      // 5B. Basel III Liquidity / Funding Wall Watch (LCR < 100%, NSFR < 100%, LDR > 95%)
      const effLcr = compLcr ?? (!hasErr("LCR") ? lcr?.value : undefined);
      const effNsfr = compNsfr ?? (!hasErr("NSFR") ? nsfr?.value : undefined);
      const effLdr = compLdr ?? (!hasErr("LDR") ? ldr?.value : undefined);
      const liqBreaches: string[] = [];
      if (effLcr !== undefined && effLcr < 1.0 - 1e-6) liqBreaches.push(`LCR ${fmtPct(effLcr)} < 100%`);
      if (effNsfr !== undefined && effNsfr < 1.0 - 1e-6) liqBreaches.push(`NSFR ${fmtPct(effNsfr)} < 100%`);
      if (effLdr !== undefined && effLdr > 0.95 + 1e-6) liqBreaches.push(`LDR ${fmtPct(effLdr)} > 95%`);
      if (liqBreaches.length > 0) {
        hasLiquidityLcr = true;
        pushCheck({
          kind: "BANK_PRUDENTIAL_WATCH",
          accountKey: "BANK_LIQUIDITY_WATCH",
          sheet: sheet.name,
          period,
          title: `Basel III Liquidity / Funding Stress Watch (${liqBreaches.join(" · ")}) (${period})`,
          status: "WARNING",
          severity: "AMBER",
          formattedExpected: "LCR >= 100% · NSFR >= 100% · LDR <= 95%",
          formattedActual: liqBreaches.join(" · "),
          detail: `Bank liquidity/funding profile breaches Basel III regulatory minimums or 95% Loan-to-Deposit ceiling — wholesale funding vulnerability.`,
          refs: [lcr?.ref, nsfr?.ref, ldr?.ref, hqla?.ref, netOutflows?.ref, asf?.ref, rsf?.ref, loans?.ref, deposits?.ref].filter((x): x is BankCellRef => Boolean(x)),
        });
      }

      // 5C. Bank Earnings & Efficiency Watch (Efficiency Ratio > 65% or NIM < 2.25%)
      const effEffR = compEff ?? (!hasErr("EFFICIENCY_RATIO") ? effRatio?.value : undefined);
      const effNim = compNim ?? (!hasErr("NIM") ? nim?.value : undefined);
      const earnBreaches: string[] = [];
      if (effEffR !== undefined && effEffR > 0.65 + 1e-6) earnBreaches.push(`Efficiency ${fmtPct(effEffR)} > 65%`);
      if (effNim !== undefined && effNim < 0.0225 - 1e-6) earnBreaches.push(`NIM ${fmtPct(effNim)} < 2.25%`);
      if (earnBreaches.length > 0) {
        hasEarningsNim = true;
        pushCheck({
          kind: "BANK_PRUDENTIAL_WATCH",
          accountKey: "BANK_EFFICIENCY_WATCH",
          sheet: sheet.name,
          period,
          title: `Bank Earnings Compression / Efficiency Watch (${earnBreaches.join(" · ")}) (${period})`,
          status: "WARNING",
          severity: "AMBER",
          formattedExpected: "Efficiency <= 65% · NIM >= 2.25%",
          formattedActual: earnBreaches.join(" · "),
          detail: `Operating cost ratio or net interest spread indicates earnings compression relative to peer bank benchmarks.`,
          refs: [effRatio?.ref, nim?.ref, activeNimNiiCell?.ref, aea?.ref, totRev?.ref, nonIntInc?.ref, nonIntExp?.ref].filter((x): x is BankCellRef => Boolean(x)),
        });
      }

      // 5D. Asset Quality / Credit Watch (NPL Ratio > 2.0% or NPL Coverage < 100%)
      const effNplR = compNplR ?? (!hasErr("NPL_RATIO") ? nplRatio?.value : undefined);
      const effNplCov = compNplCov ?? (!hasErr("NPL_COVERAGE") ? nplCov?.value : undefined);
      const aqBreaches: string[] = [];
      if (effNplR !== undefined && effNplR > 0.02 + 1e-6) aqBreaches.push(`NPL Ratio ${fmtPct(effNplR)} > 2.00%`);
      if (effNplCov !== undefined && effNplCov < 1.0 - 1e-6) aqBreaches.push(`NPL Coverage ${fmtPct(effNplCov)} < 100%`);
      if (aqBreaches.length > 0) {
        hasAssetQuality = true;
        pushCheck({
          kind: "BANK_PRUDENTIAL_WATCH",
          accountKey: "BANK_ASSET_QUALITY_WATCH",
          sheet: sheet.name,
          period,
          title: `Bank Asset Quality / Under-Reserved NPL Watch (${aqBreaches.join(" · ")}) (${period})`,
          status: "WARNING",
          severity: "AMBER",
          formattedExpected: "NPL <= 2.00% · ACL/NPL >= 100%",
          formattedActual: aqBreaches.join(" · "),
          detail: `Elevated non-performing loans or allowance reserve coverage below 100% of problem loans — inspect CECL ACL adequacy.`,
          refs: [nplRatio?.ref, nplCov?.ref, npl?.ref, acl?.ref, loans?.ref].filter((x): x is BankCellRef => Boolean(x)),
        });
      }
    }
  }

  if (!anySheetMatched || checks.length === 0) {
    return emptyReport(sourceName, primaryCurrency ?? wbCurrency, warnings);
  }

  if (seenCurrencies.size > 1) {
    warnings.push(`Multiple currencies detected across bank regulatory schedules (${Array.from(seenCurrencies).join(", ")}) — each sheet audited natively.`);
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: BankAuditReport["overallStatus"] =
    failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const standardLabel =
    hasAnyEba && !hasAnyUs
      ? "Basel III / EBA CRR"
      : hasAnyEba && hasAnyUs
        ? "Basel III / FFIEC & EBA"
        : "Basel III / FFIEC";

  const primarySched = primarySheetName ? schedule.filter((s) => s.sheet === primarySheetName) : schedule;
  const pickLatest = <T,>(getter: (s: BankPeriodSchedule) => T | undefined): { item: BankPeriodSchedule; val: T } | undefined => {
    const scan = (rows: BankPeriodSchedule[]) => {
      const candidates = rows
        .map((s, idx) => ({ s, idx, val: getter(s), parsed: parseBankPeriodOrder(s.period) }))
        .filter((x): x is { s: BankPeriodSchedule; idx: number; val: T; parsed: ReturnType<typeof parseBankPeriodOrder> } => x.val !== undefined);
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

  const latestCet1R = pickLatest((s) =>
    s.cet1Ratio !== undefined ? s.cet1Ratio : s.cet1Capital !== undefined && s.rwa !== undefined && s.rwa > 1e-6 ? s.cet1Capital / s.rwa : undefined,
  );
  const latestT1Lev = pickLatest((s) =>
    s.tier1LeverageRatio !== undefined
      ? s.tier1LeverageRatio
      : s.tier1Capital !== undefined && s.leverageExposure !== undefined && s.leverageExposure > 1e-6
        ? s.tier1Capital / s.leverageExposure
        : undefined,
  );
  const latestSlr = pickLatest((s) =>
    s.slrRatio !== undefined
      ? s.slrRatio
      : s.tier1Capital !== undefined && s.slrExposure !== undefined && s.slrExposure > 1e-6
        ? s.tier1Capital / s.slrExposure
        : undefined,
  );
  const latestTotRbc = pickLatest((s) =>
    s.totalRbcRatio !== undefined
      ? s.totalRbcRatio
      : s.totalRegCapital !== undefined && s.rwa !== undefined && s.rwa > 1e-6
        ? s.totalRegCapital / s.rwa
        : undefined,
  );
  // RT54-16: Compute fallback latest* ratios from schedule components when the ratio row is omitted!
  const latestNim = pickLatest((s) => {
    if (s.nim !== undefined) return s.nim;
    const baseNii = s.netInterestIncome ?? s.netInterestIncomeFte;
    if (baseNii !== undefined && s.avgEarningAssets !== undefined && s.avgEarningAssets > 1e-6) {
      const ann = s.niiIsAnnualized ? baseNii : baseNii * s.periodsPerYear;
      return ann / s.avgEarningAssets;
    }
    return undefined;
  });
  const latestEff = pickLatest((s) => {
    if (s.efficiencyRatio !== undefined) return s.efficiencyRatio;
    const rev = s.totalRevenue ?? (s.netInterestIncome !== undefined && s.nonInterestIncome !== undefined ? s.netInterestIncome + s.nonInterestIncome : undefined);
    if (s.nonInterestExpense !== undefined && rev !== undefined && rev > 1e-6) return Math.abs(s.nonInterestExpense) / rev;
    return undefined;
  });
  const latestLdr = pickLatest((s) =>
    s.ldr !== undefined ? s.ldr : s.totalLoans !== undefined && s.totalLoans >= 0 && s.totalDeposits !== undefined && s.totalDeposits > 1e-6 ? s.totalLoans / s.totalDeposits : undefined,
  );
  const latestLcr = pickLatest((s) =>
    s.lcr !== undefined ? s.lcr : s.hqla !== undefined && s.hqla >= 0 && s.netCashOutflows30d !== undefined && Math.abs(s.netCashOutflows30d) > 1e-6 ? s.hqla / Math.abs(s.netCashOutflows30d) : undefined,
  );
  const latestNsfr = pickLatest((s) =>
    s.nsfr !== undefined ? s.nsfr : s.availableStableFunding !== undefined && s.availableStableFunding >= 0 && s.requiredStableFunding !== undefined && s.requiredStableFunding > 1e-6 ? s.availableStableFunding / s.requiredStableFunding : undefined,
  );
  const latestNpl = pickLatest((s) =>
    s.nplRatio !== undefined ? s.nplRatio : s.nonPerformingLoans !== undefined && s.nonPerformingLoans >= 0 && s.totalLoans !== undefined && s.totalLoans > 1e-6 ? s.nonPerformingLoans / s.totalLoans : undefined,
  );
  const latestCet1Cap = pickLatest((s) => s.cet1Capital);
  const latestNii = pickLatest((s) => s.netInterestIncome ?? s.netInterestIncomeFte);

  return {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    currency: primaryCurrency ?? wbCurrency,
    overallStatus,
    metrics: {
      standardLabel,
      periodCount: schedule.length,
      hasCapitalStack,
      hasEarningsNim,
      hasLiquidityLcr,
      hasAssetQuality,
      latestCet1Ratio: latestCet1R?.val,
      latestTier1Leverage: latestT1Lev?.val,
      latestSlr: latestSlr?.val,
      latestTotalRbcRatio: latestTotRbc?.val,
      latestNim: latestNim?.val,
      latestEfficiencyRatio: latestEff?.val,
      latestLdr: latestLdr?.val,
      latestLcr: latestLcr?.val,
      latestNsfr: latestNsfr?.val,
      latestNplRatio: latestNpl?.val,
      latestCet1Capital: latestCet1Cap?.val,
      latestCet1Currency: latestCet1Cap?.item.currency ?? primaryCurrency ?? wbCurrency,
      latestNii: latestNii?.val,
      latestNiiCurrency: latestNii?.item.currency ?? primaryCurrency ?? wbCurrency,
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

export function buildBankCapitalAuditMemoMarkdown(
  report: BankAuditReport,
  engagement?: EngagementMetadata,
): string {
  const lines: string[] = [];
  const cet1Ccy = report.metrics.latestCet1Currency ?? report.currency;
  const niiCcy = report.metrics.latestNiiCurrency ?? report.currency;
  lines.push("# Crossfoot Basel III / FFIEC Call Report Capital Adequacy, NIM & Liquidity Audit Memo");
  lines.push("");
  lines.push(`- **Bank / Institution:** ${mdCell(engagement?.clientName || report.sourceName)}`);
  if (engagement?.engagementPeriod) lines.push(`- **Period:** ${mdCell(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy) lines.push(`- **Preparer:** ${mdCell(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${mdCell(engagement.reviewer)}`);
  lines.push(`- **Standard:** ${report.metrics.standardLabel}`);
  lines.push(`- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`);
  lines.push(`- **Currency:** ${report.currency} · **Periods Audited:** ${report.metrics.periodCount}`);
  // RT54-16: Print independent memo headline bullets whenever their own metrics exist!
  if (
    report.metrics.latestCet1Capital !== undefined ||
    report.metrics.latestCet1Ratio !== undefined ||
    report.metrics.latestTier1Leverage !== undefined ||
    report.metrics.latestSlr !== undefined ||
    report.metrics.latestTotalRbcRatio !== undefined
  ) {
    const capParts: string[] = [];
    if (report.metrics.latestCet1Capital !== undefined) capParts.push(fmtCurrency(report.metrics.latestCet1Capital, cet1Ccy));
    if (report.metrics.latestCet1Ratio !== undefined) capParts.push(fmtPct(report.metrics.latestCet1Ratio));
    if (report.metrics.latestTier1Leverage !== undefined) capParts.push(`Tier 1 Leverage ${fmtPct(report.metrics.latestTier1Leverage)}`);
    if (report.metrics.latestSlr !== undefined) capParts.push(`SLR ${fmtPct(report.metrics.latestSlr)}`);
    if (report.metrics.latestTotalRbcRatio !== undefined) capParts.push(`Total RBC ${fmtPct(report.metrics.latestTotalRbcRatio)}`);
    lines.push(`- **CET1 Capital & Ratio:** ${capParts.join(" · ")}`);
  }
  if (
    report.metrics.latestNii !== undefined ||
    report.metrics.latestNim !== undefined ||
    report.metrics.latestEfficiencyRatio !== undefined
  ) {
    const earnParts: string[] = [];
    if (report.metrics.latestNii !== undefined) earnParts.push(fmtCurrency(report.metrics.latestNii, niiCcy));
    if (report.metrics.latestNim !== undefined) earnParts.push(`NIM ${fmtPct(report.metrics.latestNim)}`);
    if (report.metrics.latestEfficiencyRatio !== undefined) earnParts.push(`Efficiency ${fmtPct(report.metrics.latestEfficiencyRatio)}`);
    lines.push(`- **Net Interest Income & Margin:** ${earnParts.join(" · ")}`);
  }
  if (report.metrics.latestLcr !== undefined || report.metrics.latestNsfr !== undefined || report.metrics.latestLdr !== undefined) {
    const parts: string[] = [];
    if (report.metrics.latestLcr !== undefined) parts.push(`LCR ${fmtPct(report.metrics.latestLcr)}`);
    if (report.metrics.latestNsfr !== undefined) parts.push(`NSFR ${fmtPct(report.metrics.latestNsfr)}`);
    if (report.metrics.latestLdr !== undefined) parts.push(`LDR ${fmtPct(report.metrics.latestLdr)}`);
    lines.push(`- **Liquidity & Funding:** ${parts.join(" · ")}`);
  }
  if (report.metrics.latestNplRatio !== undefined) {
    lines.push(`- **Asset Quality:** NPL Ratio ${fmtPct(report.metrics.latestNplRatio)}`);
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
    `_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload deterministic Basel III / FFIEC bank capital, NIM & liquidity verifier)._`,
  );
  return lines.join("\n");
}
