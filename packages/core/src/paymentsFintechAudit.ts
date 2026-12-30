/**
 * Crossfoot v7.4.0 — Commercial Engine #52:
 * Institutional Payments, FinTech, Card Networks & Merchant Acquiring Economics Audit Engine.
 *
 * Audits Visa, Mastercard, Stripe, Adyen, PayPal, Block/Square, Fiserv, Global Payments, Toast,
 * Worldpay, FIS & institutional merchant acquirer / PSP / card-network models:
 *  1. Total / Gross Payment Volume Proof: Processed Transactions × Average Ticket Size = TPV / GPV
 *  2. Gross-to-Net Payment Waterfall: Gross Processing Revenue − Interchange & Scheme/Assessment Fees = Net Processing Revenue
 *  3. Gross Take Rate Proof: Gross Processing Revenue / TPV = Gross Take Rate (% or bps)
 *  4. Net Take Rate Proof: Net Processing (or Total Net) Revenue / TPV = Net Take Rate (% or bps)
 *  5. Processing Gross Profit Bridge: Net Revenue − Transaction Processing / Direct Costs = Processing Gross Profit
 *  6. Processing Gross Margin Proof: Gross Profit / Net Revenue = Processing Gross Margin %
 *  7. Fraud & Chargeback Loss Rate Proof: Chargeback & Fraud Losses / TPV = Loss Rate (% or bps)
 *  8. Active Merchant Rollforward: Beginning + Added − Churned = Ending Active Merchants
 *  9. Contiguous Chronological Merchant Carryforward: Ending[t-1] = Beginning[t]
 * 10. Merchant Churn Rate Proof: Churned Merchants / Beginning (or Avg) Active Merchants = Churn %
 * 11. TPV per Active Merchant Proof: TPV / Ending (or Avg) Active Merchants = TPV / Merchant
 * 12. Customer Funds Float Yield Proof: Float / Interest Income / Customer Funds Held = Float Yield %
 * 13. Cross-Border Volume Share Proof: Cross-Border Volume / TPV = Cross-Border Share %
 * + 5 Independent AMBER Institutional Payments / FinTech Risk Watches (Visa VAMP Loss Breach,
 *   Take Rate Compression, Elevated Merchant Churn, Heavy Interchange Pass-Through Drag, Low Processing Margin).
 */

import type {
  EngagementMetadata,
  PdfExtractionResult,
  XlsxCellModel,
  XlsxSheetModel,
  XlsxWorkbookModel,
} from "./types.ts";
import { CROSSFOOT_VERSION } from "./types.ts";

export type PaymentsCheckUnit = "CURRENCY" | "PERCENT" | "BPS" | "COUNT" | "RATE_UNIT";
export type PaymentsCheckStatus = "PASS" | "WARNING" | "FAIL";

export interface PaymentsCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface PaymentsAuditCheck {
  id: string;
  sheet: string;
  period: string;
  periodColIdx: number;
  currency: string;
  accountKey: string;
  label: string;
  expected: number | string;
  actual: number | string;
  variance?: number;
  unit: PaymentsCheckUnit;
  status: PaymentsCheckStatus;
  detail: string;
  refs: PaymentsCellRef[];
}

export interface PaymentsPeriodSchedule {
  sheet: string;
  period: string;
  periodColIdx: number;
  currency: string;
  tpv?: number;
  transactions?: number;
  avgTicket?: number;
  crossBorderVol?: number;
  crossBorderSharePct?: number;
  grossProcRev?: number;
  interchangeSchemeFees?: number;
  interchangeFees?: number;
  schemeFees?: number;
  netProcRev?: number;
  totalNetRev?: number;
  grossTakeRatePct?: number;
  netTakeRatePct?: number;
  procDirectCost?: number;
  grossProfit?: number;
  grossMarginPct?: number;
  fraudChargebackLoss?: number;
  lossRatePct?: number;
  begMerchants?: number;
  addedMerchants?: number;
  churnedMerchants?: number;
  endMerchants?: number;
  merchantChurnPct?: number;
  tpvPerMerchant?: number;
  customerFunds?: number;
  floatIncome?: number;
  floatYieldPct?: number;
  moneyTol: number;
  /** True when the net take rate check used Total Net Revenue instead of Net Processing Revenue. */
  netTakeRateUsedTotalRev?: boolean;
  /** RT64-19: True when the gross margin check used Total Net Revenue instead of Net Processing Revenue. */
  grossMarginUsedTotalRev?: boolean;
  /** Ref address of the revenue cell used for Net Take Rate / Gross Margin cascade verification. */
  netRevRefAddr?: string;
  tpvRefAddr?: string;
  grossProcRevRefAddr?: string;
  netProcRevRefAddr?: string;
  /** RT64-07: Ref addresses for Active Merchant Carryforward & Deal-Room cascade dedup. */
  begMerchantsRefAddr?: string;
  endMerchantsRefAddr?: string;
}

export interface PaymentsAuditMetrics {
  standardLabel: string;
  periodCount: number;
  latestPeriod?: string;
  latestTpv?: number;
  latestTpvCurrency?: string;
  latestNetTakeRatePct?: number;
  latestGrossTakeRatePct?: number;
  latestLossRatePct?: number;
  latestGrossMarginPct?: number;
  latestMerchantChurnPct?: number;
  latestCrossBorderSharePct?: number;
  latestFloatYieldPct?: number;
  latestActiveMerchants?: number;
}

export interface PaymentsAuditReport {
  sourceName: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: PaymentsAuditMetrics;
  schedule: PaymentsPeriodSchedule[];
  checks: PaymentsAuditCheck[];
  warnings: string[];
}

export interface PaymentsAuditOptions {
  materiality?: number;
  /** RT64-10: Optional 3-letter ISO currency override (e.g. "EUR", "GBP"). */
  currency?: string;
}

const CCY_SYMBOLS: Record<string, string> = {
  USD: "$",
  EUR: "€",
  GBP: "£",
  CHF: "CHF ",
  JPY: "¥",
  KRW: "₩",
  CNY: "CN¥",
  HKD: "HK$",
  CAD: "C$",
  AUD: "A$",
  NZD: "NZ$",
  SGD: "S$",
  BRL: "R$",
  MXN: "MX$",
  INR: "₹",
  DKK: "DKK ",
  SEK: "SEK ",
  NOK: "NOK ",
};

const CCY_TOK =
  "(?:(?:US|HK|NZ|MX|C|A|R|S)\\$|CN¥|[$€£¥₹₩]|\\b(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\\b)";

export function formatPaymentsMoney(val: number, ccy = "USD"): string {
  const sym = CCY_SYMBOLS[ccy] ?? `${ccy} `;
  const sign = val < 0 ? "-" : "";
  const abs = Math.abs(val);
  if (abs >= 1e12) return `${sign}${sym}${(abs / 1e12).toFixed(2)}T`;
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  if (ccy === "JPY" || ccy === "KRW") return `${sign}${sym}${Math.round(abs).toLocaleString("en-US")}`;
  return `${sign}${sym}${abs.toFixed(2)}`;
}

function formatCount(val: number): string {
  const sign = val < 0 ? "-" : "";
  const abs = Math.abs(val);
  if (abs >= 1e9) return `${sign}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${Math.round(abs).toLocaleString("en-US")}`;
}

function formatBps(decimalRatio: number): string {
  return `${(decimalRatio * 10000).toFixed(1)} bps`;
}

function colToLetter(col: number): string {
  let c = col;
  let out = "";
  while (c > 0) {
    const r = (c - 1) % 26;
    out = String.fromCharCode(65 + r) + out;
    c = Math.floor((c - 1) / 26);
  }
  return out || "A";
}

function cellEffectiveValue(cell: XlsxCellModel | undefined): number | string | boolean | null | undefined {
  if (!cell) return undefined;
  if (cell.formula !== undefined && cell.evaluatedValue !== undefined) return cell.evaluatedValue;
  if (cell.cachedValue !== undefined) return cell.cachedValue;
  return cell.evaluatedValue;
}

function cellErrorCode(cell: XlsxCellModel | undefined): string | null {
  if (!cell) return null;
  if (typeof cell.evaluatedValue === "string" && /^#[A-Z0-9/!?]+$/.test(cell.evaluatedValue.trim())) {
    return cell.evaluatedValue.trim();
  }
  if (typeof cell.cachedValue === "string" && /^#[A-Z0-9/!?]+$/.test(cell.cachedValue.trim())) {
    return cell.cachedValue.trim();
  }
  if (cell.staleCheckStatus === "EVAL_ERROR") return "#ERROR!";
  return null;
}

function inferCurrencyFromText(text: string): string | undefined {
  if (!text) return undefined;
  const iso = text.match(/\b(USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\b/i);
  if (iso) {
    const code = iso[1]!.toUpperCase();
    return code === "RMB" ? "CNY" : code;
  }
  if (/CN¥/i.test(text)) return "CNY";
  if (/HK\$/i.test(text)) return "HKD";
  if (/NZ\$/i.test(text)) return "NZD";
  if (/MX\$/i.test(text)) return "MXN";
  if (/C\$/i.test(text)) return "CAD";
  if (/A\$/i.test(text)) return "AUD";
  if (/R\$/i.test(text)) return "BRL";
  if (/S\$/i.test(text)) return "SGD";
  if (/US\$/i.test(text)) return "USD";
  if (text.includes("€")) return "EUR";
  if (text.includes("£")) return "GBP";
  if (text.includes("¥")) return "JPY";
  if (text.includes("₩")) return "KRW";
  if (text.includes("₹")) return "INR";
  if (text.includes("$")) return "USD";
  return undefined;
}

function inferCurrencyFromNumFmt(nf: string | undefined): string | undefined {
  if (!nf) return undefined;
  const m = nf.match(/\[\$([^-\]]+)/);
  if (m) return inferCurrencyFromText(m[1]!);
  if (nf.includes("€")) return "EUR";
  if (nf.includes("£")) return "GBP";
  if (nf.includes("¥")) return "JPY";
  if (nf.includes("₩")) return "KRW";
  if (nf.includes("₹")) return "INR";
  if (nf.includes("$")) return "USD";
  return undefined;
}

function inferMoneyScaleFromText(text: string): number | undefined {
  if (!text) return undefined;
  // RT64-01 & RT64-04: Strip count/volume/TPV/GPV/GDV/payment-volume/seller/location clauses BEFORE scanning for money scale!
  const cleaned = text
    .replace(/\b(?:tpv|gpv|gdv|payment\s+volume|cross[- ]?border\s+volume)\s*\(?\s*(?:in\s+)?(?:(?:US|HK|NZ|MX|C|A|R|S)\$|CN¥|[$€£¥₹₩]|USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)?\s*(?:in\s+)?(?:trillions?|billions?|millions?|thousands?|'?000s?|actual|exact|ones|unscaled|mm|[tbmk])\s*\)?/gi, " ")
    .replace(/\b(?:transactions?|txns?|payments?\s+count|(?:active\s+)?merchants?|sellers?|locations?|accounts?|users?|cards?|customers?)\s+in\s+(?:trillions?|billions?|millions?|thousands?|'?000s?|actual|exact|ones|unscaled|mm|[tbmk])\b/gi, " ")
    .replace(/\(\s*(?:in\s+)?(?:trillions?|billions?|millions?|thousands?|'?000s?)\s+(?:of\s+)?(?:active\s+)?(?:transactions?|txns?|merchants?|sellers?|locations?|accounts?|cards?)\s*\)/gi, " ")
    .replace(/(?:\/|\bper\s+)(?:1,?000,?000|1,?000|million|thousand)\s*(?:transactions?|txns?|merchants?|sellers?|locations?|accounts?)/gi, " ")
    .replace(/\b(?:in\s+)?(?:trillions?|billions?|millions?|thousands?)\s+(?:of\s+)?(?:active\s+)?(?:transactions?|txns?|merchants?|sellers?|locations?|accounts?|cards?)\b/gi, " ");

  const ccyFirst = new RegExp(`${CCY_TOK}\\s*(?:in\\s+)?(trillions?|billions?|millions?|thousands?|'?000s?|actual|exact|ones|unscaled|mm|[tbmk])\\b`, "i").exec(cleaned);
  if (ccyFirst) {
    const u = ccyFirst[1]!.toLowerCase();
    if (u === "t" || u.startsWith("tril")) return 1e12;
    if (u === "b" || u.startsWith("bil")) return 1e9;
    if (u === "m" || u === "mm" || u.startsWith("mil")) return 1e6;
    if (u === "k" || u.startsWith("th") || u.includes("000")) return 1e3;
    return 1;
  }
  const ccyParen = new RegExp(`\\(\\s*(?:in\\s+)?(trillions?|billions?|millions?|thousands?|'?000s?|actual|exact|ones|unscaled)\\s*(?:of\\s+)?${CCY_TOK}`, "i").exec(cleaned);
  if (ccyParen) {
    const u = ccyParen[1]!.toLowerCase();
    if (u.startsWith("t")) return 1e12;
    if (u.startsWith("b")) return 1e9;
    if (u.startsWith("m")) return 1e6;
    if (u.startsWith("th") || u.includes("000")) return 1e3;
    return 1;
  }
  if (/\b(?:in\s+)?trillions?\b/i.test(cleaned)) return 1e12;
  if (/\b(?:in\s+)?billions?\b|(?:[$€£¥₹₩]|\b(?:usd|eur|gbp|chf|cad|aud))\s*b\b/i.test(cleaned)) return 1e9;
  if (/\b(?:in\s+)?millions?\b|(?:[$€£¥₹₩]|\b(?:usd|eur|gbp|chf|cad|aud))\s*mm?\b/i.test(cleaned)) return 1e6;
  if (/\b(?:in\s+)?(?:thousands?|'?000s?)\b/i.test(cleaned)) return 1e3;
  if (/\(\s*(?:in\s+)?(?:actual|exact|ones|unscaled)\s*\)/i.test(cleaned)) return 1;
  return undefined;
}

function inferTpvScaleFromText(text: string): number | undefined {
  if (!text) return undefined;
  // RT64-04: Support optional parens & $B/$M/$MM/$T forms like "TPV ($ in billions)" or "TPV ($B)"!
  const m = text.match(/\b(?:tpv|gpv|gdv|payment\s+volume|cross[- ]?border\s+volume)\s*\(?\s*(?:in\s+)?(?:(?:US|HK|NZ|MX|C|A|R|S)\$|[$€£¥]|USD|EUR|GBP)?\s*(?:in\s+)?(trillions?|billions?|millions?|thousands?|'?000s?|actual|exact|unscaled|mm|[tbmk])\b/i);
  if (!m) return undefined;
  const u = m[1]!.toLowerCase();
  if (u === "t" || u.startsWith("tril")) return 1e12;
  if (u === "b" || u.startsWith("bil")) return 1e9;
  if (u === "m" || u === "mm" || u.startsWith("mil")) return 1e6;
  if (u === "k" || u.startsWith("th") || u.includes("000")) return 1e3;
  return 1;
}

function inferTxnScaleFromText(text: string): number | undefined {
  if (!text) return undefined;
  const m = text.match(/\b(?:transactions?|txns?|payments?\s+count)\s+in\s+(billions?|millions?|thousands?|'?000s?|actual|exact|ones|unscaled)\b/i)
    ?? text.match(/\(\s*(?:in\s+)?(billions?|millions?|thousands?|'?000s?)\s+(?:of\s+)?(?:transactions?|txns?)\s*\)/i);
  if (!m) return undefined;
  const u = m[1]!.toLowerCase();
  if (u.startsWith("b")) return 1e9;
  if (u.startsWith("m")) return 1e6;
  if (u.startsWith("th") || u.includes("000")) return 1e3;
  return 1;
}

function inferMerchantScaleFromText(text: string): number | undefined {
  if (!text) return undefined;
  const m = text.match(/\b(?:(?:active\s+)?merchants?|merchant\s+accounts?|sellers?|locations?)\s+in\s+(millions?|thousands?|'?000s?|actual|exact|ones|unscaled)\b/i)
    ?? text.match(/\(\s*(?:in\s+)?(millions?|thousands?|'?000s?)\s+(?:of\s+)?(?:active\s+)?(?:merchants?|sellers?)\s*\)/i);
  if (!m) return undefined;
  const u = m[1]!.toLowerCase();
  if (u.startsWith("m")) return 1e6;
  if (u.startsWith("th") || u.includes("000")) return 1e3;
  return 1;
}

function inferRowCountScale(label: string): number | undefined {
  if (!label) return undefined;
  if (/\(\s*(?:in\s+)?(?:billions?|b)\s*\)/i.test(label)) return 1e9;
  if (/\(\s*(?:in\s+)?(?:millions?|m|mm)\s*\)/i.test(label)) return 1e6;
  if (/\(\s*(?:in\s+)?(?:thousands?|'?000s?|k)\s*\)/i.test(label)) return 1e3;
  if (/\(\s*(?:in\s+)?(?:actual|exact|ones|unscaled)\s*\)/i.test(label)) return 1;
  return undefined;
}

function inferRowMoneyScale(label: string): number | undefined {
  if (!label) return undefined;
  const m = new RegExp(`\\(\\s*(?:${CCY_TOK}\\s*)?(?:in\\s+)?(trillions?|billions?|millions?|thousands?|'?000s?|actual|exact|ones|unscaled|mm|[TBMK])\\s*\\)`, "i").exec(label);
  if (!m) return undefined;
  const u = m[1]!.toLowerCase();
  if (u === "t" || u.startsWith("tril")) return 1e12;
  if (u === "b" || u.startsWith("bil")) return 1e9;
  if (u === "m" || u === "mm" || u.startsWith("mil")) return 1e6;
  if (u === "k" || u.startsWith("th") || u.includes("000")) return 1e3;
  return 1;
}

function stripNumFmtLiterals(nf: string): string {
  return nf.replace(/"[^"]*"/g, "").replace(/\\./g, "");
}

function cellHasRealPercentFmt(cell: XlsxCellModel | undefined): boolean {
  if (!cell) return false;
  if (cell.numFmt) return stripNumFmtLiterals(cell.numFmt).includes("%");
  return Boolean(cell.isPercentFmt);
}

function cellHasBpsFmt(cell: XlsxCellModel | undefined): boolean {
  if (!cell) return false;
  if (cell.isBpsFmt) return true;
  if (cell.numFmt && /"[^"]*(?:bps|basis\s+points?)[^"]*"/i.test(cell.numFmt)) return true;
  return false;
}

function parseNumericWithCurrency(
  cell: XlsxCellModel | undefined,
): {
  value: number | undefined;
  explicitCcy?: string;
  hadPercentSign?: boolean;
  hadBpsSign?: boolean;
  hasInlineSuffix?: boolean;
} {
  if (!cell) return { value: undefined };
  if (cell.isZeroDash) return { value: undefined }; // RT64-02: Em-dash "—" in CSV means N/A, not $0.00!
  if (cellErrorCode(cell) !== null) return { value: undefined };
  const eff = cellEffectiveValue(cell);
  if (typeof eff === "number" && Number.isFinite(eff)) {
    return {
      value: eff,
      hadBpsSign: cellHasBpsFmt(cell) || undefined,
      hasInlineSuffix: cell.inlineSuffixScaled || undefined,
    };
  }
  if (typeof eff === "string") {
    let s = eff.trim();
    if (!s || /^[-–—\u2212]+$/.test(s) || /^(?:n\/?a|nm|n\/?m|nil|none)$/i.test(s)) return { value: undefined };
    const explicitCcy = inferCurrencyFromText(s);
    const hadPercentSign = s.includes("%");
    const hadBpsSign = /\bbps\b|\bbasis\s+points?\b/i.test(s);
    s = s
      .replace(/^[\u2212\u2013]/, "-")
      .replace(/\b(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\b/gi, "")
      .replace(/CN(?=¥)/gi, "")
      .replace(/(?:US|HK|NZ|MX|C|A|R|S)\$/gi, "")
      .replace(/[$€£¥₹₩%]/g, "")
      .replace(/\bbps\b|\bbasis\s+points?\b/gi, "")
      .replace(/^[\u2212\u2013]/, "-")
      .replace(/\/\s*(?:txn|transaction|merchant|account|user|card|payment)\b/gi, "")
      .trim();

    let neg = false;
    if (/^\(.*\)$/.test(s)) {
      neg = true;
      s = s.slice(1, -1).trim();
    }
    s = s.replace(/^[\u2212\u2013]/, "-").replace(/,/g, "").trim();
    let mult = 1;
    let hasInlineSuffix = false;
    const sufM = s.match(/^([+-]?\d+(?:\.\d+)?)\s*([TBMK])$/i);
    if (sufM) {
      s = sufM[1]!;
      const u = sufM[2]!.toUpperCase();
      mult = u === "T" ? 1e12 : u === "B" ? 1e9 : u === "M" ? 1e6 : 1e3;
      hasInlineSuffix = true;
    }
    if (!/^[+-]?\d+(?:\.\d+)?$/.test(s)) return { value: undefined };
    let v = Number(s) * mult;
    if (neg) v = -Math.abs(v);
    if (!Number.isFinite(v)) return { value: undefined };
    return { value: v, explicitCcy, hadPercentSign, hadBpsSign, hasInlineSuffix };
  }
  return { value: undefined };
}

function isPeriodHeader(text: string): boolean {
  const t = text.trim();
  if (!t || t.length > 42) return false;
  if (/^(?:fy\s*)?(?:19|20)\d{2}(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:fy\s*)'?\d{2}(?:\s*[eapf])?$/i.test(t)) return true;
  if (/^(?:q[1-4]|[1-4]q)\s*(?:fy\s*)?'?(?:19|20)?\d{2}(?:\s*[eapf])?$/i.test(t)) return true;
  if (/^(?:fy\s*)?'?(?:19|20)?\d{2}\s*(?:q[1-4]|[1-4]q)$/i.test(t)) return true;
  if (/^(?:h[12]|[12]h|3m|6m|9m|ytd|ltm|ttm)\s*(?:fy\s*)?'?(?:19|20)?\d{2}$/i.test(t)) return true;
  if (/^(?:fy\s*)?(?:19|20)?\d{2}\s*(?:h[12]|[12]h|3m|6m|9m|ytd|ltm|ttm)$/i.test(t)) return true;
  if (/^(?:ltm|ttm)$/i.test(t)) return true;
  if (/^(?:(?:jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\.?\s+\d{1,2},?\s+(?:19|20)\d{2}|\d{4}-\d{2}-\d{2})$/i.test(t)) {
    return true;
  }
  return false;
}

interface PeriodKindInfo {
  kind: "FY" | "Q" | "H" | "M3" | "M6" | "M9" | "YTD" | "LTM" | "OTHER";
  year: number;
  sub: number; // Q1..Q4=1..4, H1..H2=1..2
  annualizeFactor: number;
}

function parseDateMonthDay(period: string): { year: number; month: number; day: number } | null {
  const iso = period.match(/^((?:19|20)\d{2})-(\d{2})-(\d{2})$/);
  if (iso) {
    return { year: Number(iso[1]), month: Number(iso[2]), day: Number(iso[3]) };
  }
  const mMap: Record<string, number> = {
    jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6,
    jul: 7, aug: 8, sep: 9, sept: 9, oct: 10, nov: 11, dec: 12,
  };
  const mon = period.match(/^(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\.?\s+(\d{1,2}),?\s+((?:19|20)\d{2})$/i);
  if (mon) {
    const mm = mMap[mon[1]!.toLowerCase()] ?? 0;
    if (mm > 0) return { year: Number(mon[3]), month: mm, day: Number(mon[2]) };
  }
  return null;
}

function parsePeriodInfo(period: string): PeriodKindInfo {
  const p = period.trim();
  // RT64-15: Distinguish ISO / Month-End dates from generic FY!
  const dt = parseDateMonthDay(p);
  if (dt) {
    const qSub = dt.month <= 3 ? 1 : dt.month <= 6 ? 2 : dt.month <= 9 ? 3 : 4;
    return { kind: "OTHER", year: dt.year, sub: dt.month * 100 + dt.day, annualizeFactor: qSub === 4 && dt.month === 12 ? 1 : 1 };
  }
  const yrM = p.match(/(?:19|20)\d{2}/) ?? p.match(/(?:fy|q[1-4]|[1-4]q|h[12]|[12]h|3m|6m|9m|ytd)\s*'?(\d{2})\b/i);
  let year = 0;
  if (yrM) {
    const raw = yrM[1] ?? yrM[0];
    const n = Number(raw);
    year = n < 100 ? 2000 + n : n;
  }
  if (/\b9m\b/i.test(p)) return { kind: "M9", year, sub: 3, annualizeFactor: 4 / 3 };
  if (/\b6m\b/i.test(p)) return { kind: "M6", year, sub: 2, annualizeFactor: 2 };
  if (/\b3m\b/i.test(p)) return { kind: "M3", year, sub: 1, annualizeFactor: 4 };
  if (/\bytd\b/i.test(p)) return { kind: "YTD", year, sub: 0, annualizeFactor: 1 };
  if (/\b(?:ltm|ttm)\b/i.test(p)) return { kind: "LTM", year, sub: 0, annualizeFactor: 1 };
  const qM = p.match(/(?:^|\b)(?:q([1-4])|([1-4])q)(?:\b|(?=\d))/i);
  if (qM) {
    const q = Number(qM[1] ?? qM[2]);
    return { kind: "Q", year, sub: q, annualizeFactor: 4 };
  }
  const hM = p.match(/(?:^|\b)(?:h([12])|([12])h)(?:\b|(?=\d))/i);
  if (hM) {
    const h = Number(hM[1] ?? hM[2]);
    return { kind: "H", year, sub: h, annualizeFactor: 2 };
  }
  if (year > 0) return { kind: "FY", year, sub: 0, annualizeFactor: 1 };
  return { kind: "OTHER", year: 0, sub: 0, annualizeFactor: 1 };
}

function periodChronoKey(period: string, idx: number): number {
  const dt = parseDateMonthDay(period.trim());
  if (dt) {
    return dt.year * 10000 + dt.month * 100 + dt.day + idx * 0.0001;
  }
  const info = parsePeriodInfo(period);
  if (info.year === 0) return 99990000 + idx;
  let sub = 1200;
  if (info.kind === "Q") sub = info.sub * 300;
  else if (info.kind === "H") sub = info.sub === 1 ? 600 : 1200;
  else if (info.kind === "M3") sub = 301;
  else if (info.kind === "M6") sub = 601;
  else if (info.kind === "M9") sub = 901;
  else if (info.kind === "LTM") sub = 1250;
  return info.year * 10000 + sub + idx * 0.0001;
}

function areContiguousPeriods(prevPeriod: string, nextPeriod: string): boolean {
  const dA = parseDateMonthDay(prevPeriod.trim());
  const dB = parseDateMonthDay(nextPeriod.trim());
  if (dA && dB) {
    const monthsDiff = (dB.year - dA.year) * 12 + (dB.month - dA.month);
    return monthsDiff === 3 || monthsDiff === 6 || monthsDiff === 12;
  }
  const a = parsePeriodInfo(prevPeriod);
  const b = parsePeriodInfo(nextPeriod);
  if (a.year === 0 || b.year === 0) return false;
  if (a.kind === "FY" && b.kind === "FY") return b.year === a.year + 1;
  if (a.kind === "Q" && b.kind === "Q") {
    return (b.year === a.year && b.sub === a.sub + 1) || (b.year === a.year + 1 && a.sub === 4 && b.sub === 1);
  }
  if (a.kind === "H" && b.kind === "H") {
    return (b.year === a.year && b.sub === 2 && a.sub === 1) || (b.year === a.year + 1 && a.sub === 2 && b.sub === 1);
  }
  return false;
}

type PayKey =
  | "TPV"
  | "TRANSACTIONS"
  | "AVG_TICKET"
  | "CROSS_BORDER_VOL"
  | "CROSS_BORDER_SHARE"
  | "GROSS_PROC_REV"
  | "INTERCHANGE_SCHEME_FEES"
  | "INTERCHANGE_FEES"
  | "SCHEME_FEES"
  | "NET_PROC_REV"
  | "TOTAL_NET_REV"
  | "GROSS_TAKE_RATE"
  | "NET_TAKE_RATE"
  | "PROC_DIRECT_COST"
  | "GROSS_PROFIT"
  | "GROSS_MARGIN"
  | "FRAUD_CHARGEBACK_LOSS"
  | "LOSS_RATE"
  | "BEG_MERCHANTS"
  | "ADDED_MERCHANTS"
  | "CHURNED_MERCHANTS"
  | "END_MERCHANTS"
  | "MERCHANT_CHURN"
  | "TPV_PER_MERCHANT"
  | "CUSTOMER_FUNDS"
  | "FLOAT_INCOME"
  | "FLOAT_YIELD";

interface ClassifiedPayRow {
  key: PayKey;
  priority: number;
  isBpsUnit?: boolean;
  isAnnualizedLabel?: boolean;
  isGeneric?: boolean;
}

function classifyPaymentsRow(labelRaw: string): ClassifiedPayRow | null {
  const l = labelRaw.trim().replace(/[\u2018\u2019]/g, "'").replace(/\s+/g, " ");
  if (!l || l.length > 140) return null;

  const isBpsUnit = /\bbps\b|\bbasis\s+points?\b/i.test(l);
  const hasPctMarker = /\(\s*%\s*\)|%|\bpct\b/i.test(l);
  const isAnnualizedLabel = /\bannualized\b/i.test(l);

  // Exclude variance / YoY / guidance / consensus / bps-change rows (but allow legitimate rate rows in bps!)
  if (/\b(?:guidance|consensus|budget|forecast\s+range|target\s+range|note\s+\d|yoy\s+change|variance|delta\s+vs|bps\s+change|change\s+in\s+bps)\b/i.test(l)) {
    return null;
  }

  const lClean = l
    .replace(
      /\(\s*(?:(?:(?:US|HK|NZ|MX|C|A|R|S)\$|CN¥|[$€£¥₹₩]|USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|CAD|AUD|INR)\s*(?:in\s+(?:trillions?|billions?|millions?|thousands?|actual)|[TBMK])?(?:\s*\/\s*[A-Za-z0-9_,-]+)?|in\s+(?:trillions?|billions?|millions?|thousands?|actual)|'?000s?|actual|exact|unscaled|%|bps|basis\s+points?|x|txns?|transactions?|merchants?)\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();

  const isTotal = /\b(?:total|consolidated|combined|global)\b/i.test(l);
  const isAdjusted = /\b(?:adjusted|non[- ]gaap|normalized|pro[- ]forma)\b/i.test(l);
  const prio = isAdjusted ? 1 : isTotal ? 3 : 2;
  const hasMoneyMarker = new RegExp(`\\(\\s*${CCY_TOK}|\\bin\\s+(?:trillions?|millions?|billions?|thousands?)\\b`, "i").test(l);

  // 1. TPV / GPV, Processed Transactions, Avg Ticket, Cross-Border Volume (RT64-13)
  if (
    (/\b(?:cross[- ]?border\s+(?:volume\s+)?(?:%|share|mix|pct)|cross[- ]?border\s+as\s+%\s+of)\b/i.test(lClean) ||
      (/\bcross[- ]?border\b/i.test(lClean) && hasPctMarker && !hasMoneyMarker && !/\b(?:revenue|fee|tax|margin|growth|yoy)\b/i.test(l))) &&
    !/\b(?:revenue|fee|tax|margin)\b/i.test(l)
  ) {
    return { key: "CROSS_BORDER_SHARE", priority: prio };
  }
  if (/\b(?:cross[- ]?border\s+(?:payment\s+)?volume|cross[- ]?border\s+(?:tpv|gpv|gdv))\b/i.test(lClean) && !hasPctMarker && !isBpsUnit) {
    return { key: "CROSS_BORDER_VOL", priority: prio };
  }
  if (/\b(?:(?:tpv|gpv|payment\s+volume)\s+per\s+(?:active\s+)?(?:merchant|location|seller)|volume\s+per\s+(?:active\s+)?(?:merchant|location|seller)|average\s+(?:tpv|gpv)\s+per\s+(?:merchant|location))\b/i.test(lClean)) {
    return { key: "TPV_PER_MERCHANT", priority: prio };
  }
  if (/\b(?:average\s+(?:ticket|transaction)\s+(?:size|value|amount)|avg\.?\s+ticket(?:\s+size)?|average\s+payment\s+(?:size|value)|ticket\s+size)\b/i.test(lClean) && !hasPctMarker && !isBpsUnit) {
    return { key: "AVG_TICKET", priority: prio };
  }
  if (/\b(?:(?:total\s+)?(?:processed|switched|payment|settled|card|acquiring)\s+transactions?|number\s+of\s+(?:processed|switched)?\s*transactions?|transaction\s+(?:count|volume)|payment\s+transactions?)\b/i.test(lClean) && !hasPctMarker && !isBpsUnit && !/\b(?:revenue|cost|expense|loss|fee|size|value|per\s+|average|avg)\b/i.test(l)) {
    return { key: "TRANSACTIONS", priority: prio };
  }
  if (/\b(?:(?:total|gross)\s+(?:payment|processed|acquiring|dollar)\s+volume|\btpv\b|\bgpv\b|\bgdv\b|payment\s+volume(?:\s+processed)?|processed\s+volume)\b/i.test(lClean) && !hasPctMarker && !isBpsUnit && !/\b(?:per\s+merchant|per\s+location|cross[- ]?border|growth|yoy|share|mix)\b/i.test(l)) {
    return { key: "TPV", priority: prio };
  }

  // 2. Take Rates (Gross & Net — in % or bps!)
  if (/\b(?:gross\s+take\s+rate|gross\s+(?:processing\s+)?yield|gross\s+revenue\s+(?:%|as\s+%\s+of|bps\s+of)\s*(?:tpv|gpv|volume))\b/i.test(lClean) && !hasMoneyMarker) {
    return { key: "GROSS_TAKE_RATE", priority: prio, isBpsUnit };
  }
  if (/\b(?:net\s+take\s+rate|net\s+(?:processing\s+)?yield|effective\s+take\s+rate|take\s+rate|net\s+revenue\s+(?:%|as\s+%\s+of|bps\s+of)\s*(?:tpv|gpv|volume))\b/i.test(lClean) && !hasMoneyMarker && !/\bgross\b/i.test(l)) {
    const isGeneric = /^take\s+rate$/i.test(lClean);
    return { key: "NET_TAKE_RATE", priority: /\bnet\b/i.test(l) ? prio + 1 : prio, isBpsUnit, isGeneric };
  }

  // 3. Fraud & Chargeback Loss Rate & Losses
  if (/\b(?:(?:fraud|chargeback|transaction)\s+(?:and\s+(?:fraud|chargeback)\s+)?loss\s+rate|(?:fraud|chargeback)\s+losses?\s*(?:%|as\s+%\s+of|bps\s+of)\s*(?:tpv|gpv|volume)|vamp\s+(?:rate|ratio))\b/i.test(lClean) && !hasMoneyMarker) {
    return { key: "LOSS_RATE", priority: prio, isBpsUnit };
  }
  if (/\b(?:(?:fraud|chargeback)\s+(?:and\s+(?:fraud|chargeback)\s+)?losses?|transaction\s+(?:and\s+credit\s+)?losses?|payment\s+fraud\s+losses?|chargeback\s+expenses?)\b/i.test(lClean) && !hasPctMarker && !isBpsUnit && !/\brate\b/i.test(l)) {
    const isGeneric = /\bcredit\s+losses?\b/i.test(l);
    return { key: "FRAUD_CHARGEBACK_LOSS", priority: prio, isGeneric };
  }

  // 4. Gross-to-Net Payment Waterfall: Gross Processing Rev, Interchange & Scheme Fees, Net Processing Rev
  if (/\b(?:interchange\s+(?:and|&)\s+(?:scheme|network|assessment)\s+fees?|interchange,?\s+scheme\s+(?:and|&)\s+assessment\s+fees?|pass[- ]?through\s+(?:interchange|network)\s+fees?|financial\s+institution\s+(?:and\s+network\s+)?fees?)\b/i.test(lClean) && !hasPctMarker && !isBpsUnit) {
    return { key: "INTERCHANGE_SCHEME_FEES", priority: prio };
  }
  if (/\b(?:interchange\s+(?:fees?|costs?|expenses?))\b/i.test(lClean) && !hasPctMarker && !isBpsUnit && !/\b(?:scheme|network|assessment)\b/i.test(l)) {
    return { key: "INTERCHANGE_FEES", priority: prio };
  }
  if (/\b(?:(?:card\s+)?(?:scheme|network|assessment)\s+(?:and\s+assessment\s+)?(?:fees?|costs?|expenses?))\b/i.test(lClean) && !hasPctMarker && !isBpsUnit && !/\binterchange\b/i.test(l)) {
    return { key: "SCHEME_FEES", priority: prio };
  }
  if (/\b(?:gross\s+(?:processing|payment|transaction|acquiring|merchant)\s+revenues?|gross\s+settlement\s+revenues?)\b/i.test(lClean) && !hasPctMarker && !isBpsUnit && !/\b(?:profit|margin|take\s+rate)\b/i.test(l)) {
    return { key: "GROSS_PROC_REV", priority: prio };
  }
  if (/\b(?:net\s+(?:processing|payment|transaction|acquiring|merchant)\s+revenues?|net\s+settlement\s+revenues?|transaction[- ]based\s+revenues?)\b/i.test(lClean) && !hasPctMarker && !isBpsUnit && !/\b(?:profit|margin|take\s+rate|cost|expense)\b/i.test(l)) {
    return { key: "NET_PROC_REV", priority: prio };
  }

  // 5. Processing Direct Costs, Gross Profit & Gross Margin (RT64-13: fixed dead cost-of-payment-revenue regex + added PayPal/Block 10-K labels!)
  if (
    (/\b(?:(?:transaction|payment)\s+processing\s+(?:costs?|expenses?)|direct\s+processing\s+(?:costs?|expenses?)|processing\s+(?:and|&)\s+settlement\s+(?:costs?|expenses?)|transaction[- ]based\s+(?:costs?|expenses?)|transaction\s+expenses?)\b/i.test(lClean) ||
      /\bcost\s+of\s+(?:payment|processing)\s+revenues?\b/i.test(lClean)) &&
    !hasPctMarker &&
    !isBpsUnit &&
    !/\b(?:profit|margin)\b/i.test(l)
  ) {
    return { key: "PROC_DIRECT_COST", priority: prio };
  }
  if (/\b(?:(?:processing|payment|transaction)\s+gross\s+margin|gross\s+margin)\b/i.test(lClean) && !hasMoneyMarker && !isBpsUnit) {
    const isGeneric = !/\b(?:processing|payment|transaction|acquiring|fintech)\b/i.test(l);
    return { key: "GROSS_MARGIN", priority: isGeneric ? Math.max(1, prio - 1) : prio + 1, isGeneric };
  }
  if (/\b(?:(?:processing|payment|transaction)\s+gross\s+profit|gross\s+profit)\b/i.test(lClean) && !hasPctMarker && !isBpsUnit && !/\bmargin\b/i.test(l)) {
    const isGeneric = !/\b(?:processing|payment|transaction|acquiring|fintech)\b/i.test(l);
    return { key: "GROSS_PROFIT", priority: isGeneric ? Math.max(1, prio - 1) : prio + 1, isGeneric };
  }

  // 6. Active Merchant / Location Rollforward & Churn (RT64-13: Toast Locations support!)
  if (/\b(?:(?:annualized\s+)?(?:merchant|location)\s+churn(?:\s+rate)?|(?:merchant|location)\s+attrition(?:\s+rate)?|seller\s+churn(?:\s+rate)?)\b/i.test(lClean) && !hasMoneyMarker && !isBpsUnit) {
    return { key: "MERCHANT_CHURN", priority: prio, isAnnualizedLabel };
  }
  if (/\b(?:beginning\s+(?:active\s+)?(?:merchants?|sellers?|locations?)|opening\s+(?:active\s+)?(?:merchants?|sellers?|locations?)|active\s+(?:merchants?|locations?),?\s+beginning)\b/i.test(lClean) && !hasPctMarker && !isBpsUnit) {
    return { key: "BEG_MERCHANTS", priority: prio };
  }
  if (/\b(?:new\s+(?:active\s+)?(?:merchants?|sellers?|locations?)(?:\s+added|\s+onboarded)?|(?:merchants?|sellers?|locations?)\s+(?:added|onboarded)|gross\s+(?:merchant|location)\s+additions?)\b/i.test(lClean) && !hasPctMarker && !isBpsUnit) {
    return { key: "ADDED_MERCHANTS", priority: prio };
  }
  if (/\b(?:churned\s+(?:active\s+)?(?:merchants?|sellers?|locations?)|lost\s+(?:merchants?|sellers?|locations?)|(?:merchants?|sellers?|locations?)\s+(?:churned|attrited|offboarded))\b/i.test(lClean) && !hasPctMarker && !isBpsUnit && !/\b(?:rate|%|pct)\b/i.test(l)) {
    return { key: "CHURNED_MERCHANTS", priority: prio };
  }
  if (/\b(?:ending\s+(?:active\s+)?(?:merchants?|sellers?|locations?)|closing\s+(?:active\s+)?(?:merchants?|sellers?|locations?)|active\s+(?:merchants?|locations?),?\s+ending|total\s+active\s+(?:merchants?|sellers?|locations?)|active\s+(?:merchants?|sellers?|locations?))\b/i.test(lClean) && !hasPctMarker && !isBpsUnit && !/\b(?:beginning|opening|new|added|churn|lost|per\s+merchant|per\s+location)\b/i.test(l)) {
    const isGeneric = /\b(?:sellers?|locations?)\b/i.test(l) && !/\bmerchants?\b/i.test(l);
    return { key: "END_MERCHANTS", priority: /\b(?:ending|closing)\b/i.test(l) ? prio + 1 : prio, isGeneric };
  }

  // 7. Customer Funds Float & Float Yield (RT64-15: preserve isAnnualizedLabel!)
  if (/\b(?:(?:annualized\s+)?float\s+(?:interest\s+)?yield|(?:annualized\s+)?yield\s+on\s+(?:customer\s+funds|float|client\s+balances?)|(?:annualized\s+)?customer\s+funds\s+yield)\b/i.test(lClean) && !hasMoneyMarker) {
    return { key: "FLOAT_YIELD", priority: prio, isBpsUnit, isAnnualizedLabel };
  }
  if (/\b(?:float\s+(?:and\s+)?interest\s+income|interest\s+income\s+on\s+(?:customer\s+funds|float|client\s+balances?)|customer\s+funds\s+interest\s+income|float\s+revenue)\b/i.test(lClean) && !hasPctMarker && !isBpsUnit && !/\byield\b/i.test(l)) {
    return { key: "FLOAT_INCOME", priority: prio };
  }
  if (/\b(?:(?:average\s+)?customer\s+funds(?:\s+held)?|(?:average\s+)?client\s+(?:funds|float|balances?)\s+held|settlement\s+float\s+balances?|funds\s+payable\s+to\s+customers?)\b/i.test(lClean) && !hasPctMarker && !isBpsUnit && !/\b(?:income|revenue|yield)\b/i.test(l)) {
    return { key: "CUSTOMER_FUNDS", priority: prio };
  }

  // 8. Total Net Revenue fallback (for Net Take Rate & Processing Gross Margin when Net Processing Rev isn't split)
  if (
    (/\b(?:(?:total|consolidated)\s+(?:net\s+)?revenues?|net\s+revenues?|payment\s+revenues?|network\s+revenues?)\b/i.test(lClean) ||
      /^revenues?$/i.test(lClean)) &&
    !hasPctMarker &&
    !isBpsUnit &&
    !/\b(?:gross\s+processing|net\s+processing|float|margin|take\s+rate|per\s+|cost\s+of)\b/i.test(l)
  ) {
    const isGeneric = /^revenues?$|\b(?:total\s+revenues?|net\s+revenues?)\b/i.test(lClean) && !/\b(?:payment|network|processing|acquiring|fintech)\b/i.test(l);
    return { key: "TOTAL_NET_REV", priority: /^revenues?$/i.test(lClean) ? 1 : prio, isGeneric };
  }

  return null;
}

const PCT_KEYS = new Set<PayKey>([
  "CROSS_BORDER_SHARE",
  "GROSS_TAKE_RATE",
  "NET_TAKE_RATE",
  "GROSS_MARGIN",
  "LOSS_RATE",
  "MERCHANT_CHURN",
  "FLOAT_YIELD",
]);

const MONEY_KEYS = new Set<PayKey>([
  "TPV",
  "CROSS_BORDER_VOL",
  "GROSS_PROC_REV",
  "INTERCHANGE_SCHEME_FEES",
  "INTERCHANGE_FEES",
  "SCHEME_FEES",
  "NET_PROC_REV",
  "TOTAL_NET_REV",
  "PROC_DIRECT_COST",
  "GROSS_PROFIT",
  "FRAUD_CHARGEBACK_LOSS",
  "CUSTOMER_FUNDS",
  "FLOAT_INCOME",
]);

const TPV_VOL_KEYS = new Set<PayKey>(["TPV", "CROSS_BORDER_VOL"]);
const TXN_KEYS = new Set<PayKey>(["TRANSACTIONS"]);
const MERCHANT_KEYS = new Set<PayKey>(["BEG_MERCHANTS", "ADDED_MERCHANTS", "CHURNED_MERCHANTS", "END_MERCHANTS"]);
const RATE_KEYS = new Set<PayKey>(["AVG_TICKET", "TPV_PER_MERCHANT"]);

const CORE_PAYMENTS_KEYS = new Set<PayKey>([
  "TPV",
  "TRANSACTIONS",
  "AVG_TICKET",
  "CROSS_BORDER_VOL",
  "CROSS_BORDER_SHARE",
  "GROSS_PROC_REV",
  "INTERCHANGE_SCHEME_FEES",
  "INTERCHANGE_FEES",
  "SCHEME_FEES",
  "NET_PROC_REV",
  "GROSS_TAKE_RATE",
  "NET_TAKE_RATE",
  "PROC_DIRECT_COST",
  "FRAUD_CHARGEBACK_LOSS",
  "LOSS_RATE",
  "BEG_MERCHANTS",
  "ADDED_MERCHANTS",
  "CHURNED_MERCHANTS",
  "END_MERCHANTS",
  "MERCHANT_CHURN",
  "TPV_PER_MERCHANT",
  "CUSTOMER_FUNDS",
  "FLOAT_INCOME",
  "FLOAT_YIELD",
]);

interface ExtractedRow {
  row: number;
  label: string;
  classified: ClassifiedPayRow;
  sectionMoneyScale?: number;
  sectionTpvScale?: number;
  sectionTxnScale?: number;
  sectionMerchantScale?: number;
  sectionCcy?: string;
}

function getRowString(sheet: XlsxSheetModel, row: number, col: number): string {
  const cell = sheet.cells.get(`${colToLetter(col)}${row}`);
  const v = cellEffectiveValue(cell);
  if (v === undefined || v === null) return "";
  return String(v).trim();
}

function isPureCardNetworkContext(bannerText: string, rows: ExtractedRow[]): boolean {
  const hasNetworkName = /\b(?:visa|mastercard|card\s+network|payment\s+network|network\s+assessment)\b/i.test(bannerText);
  const hasAcquirerLines = rows.some(
    (r) =>
      r.classified.key === "INTERCHANGE_SCHEME_FEES" ||
      r.classified.key === "INTERCHANGE_FEES" ||
      r.classified.key === "GROSS_PROC_REV" ||
      r.classified.key === "END_MERCHANTS" ||
      r.classified.key === "BEG_MERCHANTS",
  );
  return hasNetworkName && !hasAcquirerLines;
}

function isNonPaymentsSheet(sheetName: string, bannerText: string, rows: ExtractedRow[]): boolean {
  const coreCount = rows.filter((r) => CORE_PAYMENTS_KEYS.has(r.classified.key) && !r.classified.isGeneric).length;
  if (coreCount === 0) return true;

  // RT64-05: Strict acquiring/network anchor check so QSR/Retail, E-Commerce Marketplace, Banks & SaaS sheets are rejected!
  const strongAcquiringAnchor = rows.some(
    (r) =>
      !r.classified.isGeneric &&
      [
        "TPV",
        "GROSS_TAKE_RATE",
        "NET_TAKE_RATE",
        "INTERCHANGE_SCHEME_FEES",
        "INTERCHANGE_FEES",
        "SCHEME_FEES",
        "GROSS_PROC_REV",
        "NET_PROC_REV",
        "LOSS_RATE",
        "CROSS_BORDER_VOL",
        "TPV_PER_MERCHANT",
        "FLOAT_YIELD",
      ].includes(r.classified.key),
  );
  const merchantAnchor = rows.some(
    (r) => !r.classified.isGeneric && ["BEG_MERCHANTS", "ADDED_MERCHANTS", "CHURNED_MERCHANTS", "END_MERCHANTS", "MERCHANT_CHURN"].includes(r.classified.key),
  );
  const combined = `${sheetName} ${bannerText}`;
  const isOtherSectorBanner = /\b(?:retail|qsr|restaurant|e[- ]?commerce|marketplace|bank(?:ing)?|regional\s+bank|deposit|lending|saas|software|airline|aviation|oil\s+&\s+gas|e&p|pharma|biotech|semiconductor|wafer\s+fab|defense\s+contractor|maritime\s+shipping|class\s+i\s+rail)\b/i.test(
    combined,
  );
  if (isOtherSectorBanner) {
    const strictPayBannerAnchor = rows.some(
      (r) =>
        !r.classified.isGeneric &&
        ["TPV", "GROSS_TAKE_RATE", "INTERCHANGE_SCHEME_FEES", "INTERCHANGE_FEES", "SCHEME_FEES", "GROSS_PROC_REV", "NET_PROC_REV", "LOSS_RATE"].includes(
          r.classified.key,
        ),
    );
    if (!strictPayBannerAnchor) return true;
  }
  if (!strongAcquiringAnchor && !merchantAnchor) return true;
  return false;
}

export function runPaymentsFintechAudit(
  input: {
    pdfModel?: PdfExtractionResult;
    xlsxModel?: XlsxWorkbookModel;
  },
  opts?: PaymentsAuditOptions,
): PaymentsAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "Workbook";
  const warnings: string[] = [];
  const checks: PaymentsAuditCheck[] = [];
  const schedule: PaymentsPeriodSchedule[] = [];
  let checkSeq = 0;

  const addWarning = (w: string) => {
    if (!warnings.includes(w)) warnings.push(w);
  };

  if (!input.xlsxModel) {
    return {
      sourceName,
      currency: "USD",
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: {
        standardLabel: "ASC 606 / PCI / Visa VAMP Payments, Card Networks & Merchant Acquiring Economics",
        periodCount: 0,
      },
      schedule: [],
      checks: [],
      warnings,
    };
  }

  let workbookCurrency = opts?.currency ? opts.currency.trim().toUpperCase() : "USD";
  let currencyDetected = Boolean(opts?.currency);
  const currencyOverride = opts?.currency ? opts.currency.trim().toUpperCase() : undefined;
  const userMat = opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0 ? opts.materiality : undefined;

  for (const sheet of input.xlsxModel.sheets) {
    if (sheet.name.startsWith("_Crossfoot_")) continue;

    // 1. Scan banner (top 6 rows BEFORE headerRow ONLY! RT64-01) & locate period header row
    let bannerText = sheet.name;
    let sheetCcy: string | undefined = currencyOverride;
    let sheetMoneyScale: number | undefined;
    let sheetTpvScale: number | undefined;
    let sheetTxnScale: number | undefined;
    let sheetMerchantScale: number | undefined;

    let headerRow = -1;
    let labelCol = 1;
    let periodCols: Array<{ col: number; label: string }> = [];

    const maxScanRow = Math.min(sheet.rowCount, 18);
    const maxScanCol = Math.min(sheet.colCount, 24);

    for (let r = 1; r <= maxScanRow; r++) {
      const rowPeriodCols: Array<{ col: number; label: string }> = [];
      let rowText = "";
      for (let c = 1; c <= maxScanCol; c++) {
        const s = getRowString(sheet, r, c);
        if (!s) continue;
        rowText += " " + s;
        if (isPeriodHeader(s)) {
          rowPeriodCols.push({ col: c, label: s });
        }
      }
      if (r <= 6 && headerRow === -1 && rowPeriodCols.length === 0) {
        bannerText += " " + rowText;
        if (!sheetCcy) sheetCcy = inferCurrencyFromText(rowText);
        if (sheetMoneyScale === undefined) sheetMoneyScale = inferMoneyScaleFromText(rowText);
        if (sheetTpvScale === undefined) sheetTpvScale = inferTpvScaleFromText(rowText);
        if (sheetTxnScale === undefined) sheetTxnScale = inferTxnScaleFromText(rowText);
        if (sheetMerchantScale === undefined) sheetMerchantScale = inferMerchantScaleFromText(rowText);
      }
      if (rowPeriodCols.length >= 1 && headerRow === -1) {
        headerRow = r;
        periodCols = rowPeriodCols;
        const firstPCol = rowPeriodCols[0]!.col;
        labelCol = Math.max(1, firstPCol - 1);
        let headerLabelText = "";
        for (let c = 1; c < firstPCol; c++) {
          const s = getRowString(sheet, r, c);
          if (s) {
            if (!headerLabelText) labelCol = c;
            headerLabelText += " " + s;
          }
        }
        // RT64-01: Inspect label column text on headerRow (e.g. "Metric ($ in millions), FY2024")!
        if (headerLabelText) {
          bannerText += " " + headerLabelText;
          if (!sheetCcy) sheetCcy = inferCurrencyFromText(headerLabelText);
          if (sheetMoneyScale === undefined) sheetMoneyScale = inferMoneyScaleFromText(headerLabelText);
          if (sheetTpvScale === undefined) sheetTpvScale = inferTpvScaleFromText(headerLabelText);
          if (sheetTxnScale === undefined) sheetTxnScale = inferTxnScaleFromText(headerLabelText);
          if (sheetMerchantScale === undefined) sheetMerchantScale = inferMerchantScaleFromText(headerLabelText);
        }
        break;
      }
    }

    if (headerRow === -1 || periodCols.length === 0) continue;

    // Fallback currency from cell numFmts in period columns
    if (!sheetCcy) {
      for (let r = headerRow + 1; r <= Math.min(sheet.rowCount, headerRow + 45) && !sheetCcy; r++) {
        for (const pc of periodCols) {
          const cell = sheet.cells.get(`${colToLetter(pc.col)}${r}`);
          const nfCcy = inferCurrencyFromNumFmt(cell?.numFmt);
          if (nfCcy) {
            sheetCcy = nfCcy;
            break;
          }
        }
      }
    }
    const resolvedSheetCcy = sheetCcy ?? "USD";

    const baseMoneyScale = sheetMoneyScale ?? 1;
    const baseTpvScale = sheetTpvScale ?? baseMoneyScale;
    const baseTxnScale = sheetTxnScale ?? 1;
    const baseMerchantScale = sheetMerchantScale ?? 1;

    // 2. Scan rows & track section sub-headers (preserving active scales on non-scale section headers!)
    const extractedRows: ExtractedRow[] = [];
    let curMoneyScale = baseMoneyScale;
    let curTpvScale = baseTpvScale;
    let curTpvExplicit = sheetTpvScale !== undefined;
    let curTxnScale = baseTxnScale;
    let curMerchantScale = baseMerchantScale;
    let curSectionCcy = resolvedSheetCcy;

    for (let r = headerRow + 1; r <= sheet.rowCount; r++) {
      let label = getRowString(sheet, r, labelCol);
      if (!label && labelCol > 1) label = getRowString(sheet, r, 1);
      if (!label) continue;

      let hasAnyNumeric = false;
      for (const pc of periodCols) {
        const cell = sheet.cells.get(`${colToLetter(pc.col)}${r}`);
        if (cellErrorCode(cell) !== null || parseNumericWithCurrency(cell).value !== undefined) {
          hasAnyNumeric = true;
          break;
        }
      }

      if (!hasAnyNumeric) {
        // Section header row — update ONLY scales explicitly mentioned on this sub-header
        const subMoney = inferMoneyScaleFromText(label);
        const subTpv = inferTpvScaleFromText(label);
        const subTxn = inferTxnScaleFromText(label);
        const subMerch = inferMerchantScaleFromText(label);
        const subCcy = inferCurrencyFromText(label);
        if (subMoney !== undefined) {
          curMoneyScale = subMoney;
          if (subTpv === undefined && !curTpvExplicit) curTpvScale = subMoney;
        }
        if (subTpv !== undefined) {
          curTpvScale = subTpv;
          curTpvExplicit = true;
        }
        if (subTxn !== undefined) curTxnScale = subTxn;
        if (subMerch !== undefined) curMerchantScale = subMerch;
        if (subCcy) curSectionCcy = subCcy;
        continue;
      }

      const classified = classifyPaymentsRow(label);
      if (!classified) continue;

      extractedRows.push({
        row: r,
        label,
        classified,
        sectionMoneyScale: curMoneyScale,
        sectionTpvScale: curTpvScale,
        sectionTxnScale: curTxnScale,
        sectionMerchantScale: curMerchantScale,
        sectionCcy: curSectionCcy,
      });
    }

    if (isNonPaymentsSheet(sheet.name, bannerText, extractedRows)) continue;

    // RT64-17: Latch workbookCurrency ONLY AFTER confirming sheet is a genuine Payments sheet!
    if (!currencyDetected && sheetCcy) {
      workbookCurrency = sheetCcy;
      currencyDetected = true;
    }

    const isCardNetwork = isPureCardNetworkContext(bannerText, extractedRows);

    // 3. Majority-vote whole-percent detection across unformatted non-bps PCT_KEYS (RT64-12)
    let sheetWholePctVotes = 0;
    let sheetDecPctVotes = 0;
    const colWholePctVotes = new Map<number, number>();
    const colDecPctVotes = new Map<number, number>();
    const SMALL_RATE_KEYS = new Set<PayKey>(["GROSS_TAKE_RATE", "NET_TAKE_RATE", "LOSS_RATE", "FLOAT_YIELD"]);
    for (const pc of periodCols) {
      let cw = 0;
      let cd = 0;
      let hasAnyGt1 = false;
      for (const er of extractedRows) {
        if (!PCT_KEYS.has(er.classified.key) || er.classified.isBpsUnit) continue;
        const cell = sheet.cells.get(`${colToLetter(pc.col)}${er.row}`);
        if (!cell || cellHasRealPercentFmt(cell) || cellHasBpsFmt(cell)) continue;
        const parsed = parseNumericWithCurrency(cell);
        if (parsed.value === undefined || parsed.hadPercentSign || parsed.hadBpsSign) continue;
        if (Math.abs(parsed.value) > 1 && Math.abs(parsed.value) <= 100) hasAnyGt1 = true;
      }
      for (const er of extractedRows) {
        if (!PCT_KEYS.has(er.classified.key) || er.classified.isBpsUnit) continue;
        const cell = sheet.cells.get(`${colToLetter(pc.col)}${er.row}`);
        if (!cell || cellHasRealPercentFmt(cell) || cellHasBpsFmt(cell)) continue;
        const parsed = parseNumericWithCurrency(cell);
        if (parsed.value === undefined || parsed.hadPercentSign || parsed.hadBpsSign) continue;
        const av = Math.abs(parsed.value);
        if (av > 1 && av <= 100) {
          cw += 3;
          sheetWholePctVotes += 3;
        } else if (av > 0 && av <= 1) {
          // RT64-12: Sub-1% take/loss rates (e.g. 0.65 = 0.65%) in a whole-pct column shouldn't outvote >1 whole-pct rows!
          const w = hasAnyGt1 && SMALL_RATE_KEYS.has(er.classified.key) ? 0 : 1;
          cd += w;
          sheetDecPctVotes += w;
        }
      }
      colWholePctVotes.set(pc.col, cw);
      colDecPctVotes.set(pc.col, cd);
    }

    // 4. Sort period columns chronologically (handles reverse-chronological SEC 10-K tables!)
    const sortedPeriodCols = [...periodCols].sort(
      (a, b) => periodChronoKey(a.label, a.col) - periodChronoKey(b.label, b.col),
    );

    const sheetSchedules: PaymentsPeriodSchedule[] = [];

    for (const pc of sortedPeriodCols) {
      const cw = colWholePctVotes.get(pc.col) ?? 0;
      const cd = colDecPctVotes.get(pc.col) ?? 0;
      const colUsesWholePct = cw + cd > 0 ? cw > cd : sheetWholePctVotes > sheetDecPctVotes;

      interface ValEntry {
        value: number;
        raw: number;
        ref: PaymentsCellRef;
        priority: number;
        isBpsUnit?: boolean;
        isAnnualizedLabel?: boolean;
        localScale: number;
        rowCcy: string;
        crossCcyBlocked?: boolean;
      }

      const vals = new Map<PayKey, ValEntry>();
      const erroredKeys = new Map<PayKey, { code: string; ref: PaymentsCellRef }>();

      for (const er of extractedRows) {
        const addr = `${colToLetter(pc.col)}${er.row}`;
        const cell = sheet.cells.get(addr);
        const ref: PaymentsCellRef = { sheet: sheet.name, address: addr, label: er.label };
        const errCode = cellErrorCode(cell);
        if (errCode) {
          const prevE = erroredKeys.get(er.classified.key);
          if (!prevE) erroredKeys.set(er.classified.key, { code: errCode, ref });
          continue;
        }

        const parsed = parseNumericWithCurrency(cell);
        if (parsed.value === undefined) continue;

        const key = er.classified.key;
        const rowCcy = parsed.explicitCcy ?? inferCurrencyFromText(er.label) ?? inferCurrencyFromNumFmt(cell?.numFmt) ?? er.sectionCcy ?? resolvedSheetCcy;
        let crossCcyBlocked = false;
        // RT64-03: Compare against resolvedSheetCcy (not secCcy) so multi-currency sections cannot silently divide USD by EUR!
        if ((MONEY_KEYS.has(key) || RATE_KEYS.has(key)) && rowCcy !== resolvedSheetCcy) {
          crossCcyBlocked = true;
          addWarning(`${sheet.name}!${addr} (${er.label}) specifies currency ${rowCcy} vs sheet currency ${resolvedSheetCcy}; cross-currency proof halted.`);
        }

        let value = parsed.value;
        let localScale = er.sectionMoneyScale ?? baseMoneyScale;

        if (PCT_KEYS.has(key)) {
          const hasFmtPct = cellHasRealPercentFmt(cell);
          const hasFmtBps = cellHasBpsFmt(cell);
          if (parsed.hadPercentSign) {
            value = parsed.value / 100;
          } else if (hasFmtPct) {
            value = parsed.value;
          } else if (parsed.hadBpsSign || hasFmtBps || er.classified.isBpsUnit) {
            value = parsed.value / 10000;
          } else if (colUsesWholePct) {
            value = parsed.value / 100;
          }
          localScale = 1;
        } else if (TPV_VOL_KEYS.has(key)) {
          const rowSc = inferRowMoneyScale(er.label);
          const sc = parsed.hasInlineSuffix ? 1 : (rowSc ?? er.sectionTpvScale ?? baseTpvScale);
          value = parsed.value * sc;
          localScale = sc;
        } else if (MONEY_KEYS.has(key)) {
          const rowSc = inferRowMoneyScale(er.label);
          const sc = parsed.hasInlineSuffix ? 1 : (rowSc ?? er.sectionMoneyScale ?? baseMoneyScale);
          value = parsed.value * sc;
          localScale = sc;
        } else if (TXN_KEYS.has(key)) {
          const rowSc = inferRowCountScale(er.label);
          const sc = parsed.hasInlineSuffix ? 1 : (rowSc ?? er.sectionTxnScale ?? baseTxnScale);
          value = parsed.value * sc;
          localScale = sc;
        } else if (MERCHANT_KEYS.has(key)) {
          const rowSc = inferRowCountScale(er.label);
          const sc = parsed.hasInlineSuffix ? 1 : (rowSc ?? er.sectionMerchantScale ?? baseMerchantScale);
          value = parsed.value * sc;
          localScale = sc;
        } else if (RATE_KEYS.has(key)) {
          // AVG_TICKET & TPV_PER_MERCHANT are per-unit monetary amounts (unscaled unless explicit row suffix like ($ in thousands))
          const rowSc = inferRowMoneyScale(er.label);
          const sc = parsed.hasInlineSuffix ? 1 : (rowSc ?? 1);
          value = parsed.value * sc;
          localScale = sc;
        }

        const existing = vals.get(key);
        if (!existing || er.classified.priority > existing.priority) {
          vals.set(key, {
            value,
            raw: parsed.value,
            ref,
            priority: er.classified.priority,
            isBpsUnit: parsed.hadBpsSign || (er.classified.isBpsUnit && !cellHasRealPercentFmt(cell) && !parsed.hadPercentSign),
            isAnnualizedLabel: er.classified.isAnnualizedLabel,
            localScale,
            rowCcy,
            crossCcyBlocked,
          });
        }
      }

      // Emit formula error checks for errored cells
      for (const [ek, info] of erroredKeys.entries()) {
        checkSeq++;
        checks.push({
          id: `PAY-${checkSeq}`,
          sheet: sheet.name,
          period: pc.label,
          periodColIdx: pc.col,
          currency: resolvedSheetCcy,
          accountKey: `PAY_ERR_${ek}`,
          label: `Formula Error in ${info.ref.label ?? ek} (${pc.label})`,
          expected: "Finite Value",
          actual: info.code,
          unit: "CURRENCY",
          status: "FAIL",
          detail: `${info.ref.sheet}!${info.ref.address} (${info.ref.label ?? ek}) evaluated to Excel error ${info.code}.`,
          refs: [info.ref],
        });
      }

      const moneyTol =
        userMat !== undefined
          ? Math.max(userMat, 1e-6)
          : Math.max(0.015 * baseMoneyScale, 1e-2);
      const tpvTol =
        userMat !== undefined
          ? Math.max(userMat, 1e-6)
          : Math.max(0.015 * baseTpvScale, 1e-2);
      const pctTol = userMat === 0 ? 1e-4 : 0.0025; // 25 bps default for percentage margins
      const bpsTol = userMat === 0 ? 1e-5 : 0.00025; // 2.5 bps default for take rates & chargeback loss rates!
      const countTol = userMat === 0 ? 0.5 : Math.max(1, 0.005 * baseMerchantScale);

      const getVal = (k: PayKey): ValEntry | undefined => {
        if (erroredKeys.has(k)) return undefined;
        const v = vals.get(k);
        if (!v || v.crossCcyBlocked) return undefined;
        return v;
      };

      const tpvE = getVal("TPV");
      const txnsE = getVal("TRANSACTIONS");
      const ticketE = getVal("AVG_TICKET");
      const xbVolE = getVal("CROSS_BORDER_VOL");
      const xbShareE = getVal("CROSS_BORDER_SHARE");
      const grossProcE = getVal("GROSS_PROC_REV");
      const icSchemeE = getVal("INTERCHANGE_SCHEME_FEES");
      const icOnlyE = getVal("INTERCHANGE_FEES");
      const schemeOnlyE = getVal("SCHEME_FEES");
      const netProcE = getVal("NET_PROC_REV");
      const totalNetE = getVal("TOTAL_NET_REV");
      const grossTrE = getVal("GROSS_TAKE_RATE");
      const netTrE = getVal("NET_TAKE_RATE");
      const directCostE = getVal("PROC_DIRECT_COST");
      const gpE = getVal("GROSS_PROFIT");
      const gmE = getVal("GROSS_MARGIN");
      const lossE = getVal("FRAUD_CHARGEBACK_LOSS");
      const lossRateE = getVal("LOSS_RATE");
      const begMerchE = getVal("BEG_MERCHANTS");
      const addMerchE = getVal("ADDED_MERCHANTS");
      const churnMerchE = getVal("CHURNED_MERCHANTS");
      const endMerchE = getVal("END_MERCHANTS");
      const churnPctE = getVal("MERCHANT_CHURN");
      const tpvPerMerchE = getVal("TPV_PER_MERCHANT");
      const custFundsE = getVal("CUSTOMER_FUNDS");
      const floatIncE = getVal("FLOAT_INCOME");
      const floatYieldE = getVal("FLOAT_YIELD");

      const sched: PaymentsPeriodSchedule = {
        sheet: sheet.name,
        period: pc.label,
        periodColIdx: pc.col,
        currency: resolvedSheetCcy,
        tpv: tpvE?.value,
        transactions: txnsE?.value,
        avgTicket: ticketE?.value,
        crossBorderVol: xbVolE?.value,
        crossBorderSharePct: xbShareE?.value,
        grossProcRev: grossProcE?.value,
        interchangeSchemeFees: icSchemeE?.value,
        interchangeFees: icOnlyE?.value,
        schemeFees: schemeOnlyE?.value,
        netProcRev: netProcE?.value,
        totalNetRev: totalNetE?.value,
        grossTakeRatePct: grossTrE?.value,
        netTakeRatePct: netTrE?.value,
        procDirectCost: directCostE?.value,
        grossProfit: gpE?.value,
        grossMarginPct: gmE?.value,
        fraudChargebackLoss: lossE?.value,
        lossRatePct: lossRateE?.value,
        begMerchants: begMerchE?.value,
        addedMerchants: addMerchE?.value,
        churnedMerchants: churnMerchE?.value,
        endMerchants: endMerchE?.value,
        merchantChurnPct: churnPctE?.value,
        tpvPerMerchant: tpvPerMerchE?.value,
        customerFunds: custFundsE?.value,
        floatIncome: floatIncE?.value,
        floatYieldPct: floatYieldE?.value,
        moneyTol,
        tpvRefAddr: tpvE?.ref.address,
        grossProcRevRefAddr: grossProcE?.ref.address,
        netProcRevRefAddr: netProcE?.ref.address,
        begMerchantsRefAddr: begMerchE?.ref.address,
        endMerchantsRefAddr: endMerchE?.ref.address,
      };

      const pushCheck = (
        accountKey: string,
        label: string,
        expected: number | string,
        actual: number | string,
        unit: PaymentsCheckUnit,
        status: PaymentsCheckStatus,
        detail: string,
        refs: PaymentsCellRef[],
        variance?: number,
      ) => {
        checkSeq++;
        checks.push({
          id: `PAY-${checkSeq}`,
          sheet: sheet.name,
          period: pc.label,
          periodColIdx: pc.col,
          currency: resolvedSheetCcy,
          accountKey,
          label,
          expected,
          actual,
          variance,
          unit,
          status,
          detail,
          refs,
        });
      };

      // Domain guards
      let tpvDomainInvalid = false;
      if (tpvE && tpvE.value < 0) {
        tpvDomainInvalid = true;
        pushCheck(
          "PAY_TPV_DOMAIN_ERR",
          `Negative Payment Volume (${pc.label})`,
          ">= 0",
          tpvE.value,
          "CURRENCY",
          "FAIL",
          `Total Payment Volume (${formatPaymentsMoney(tpvE.value, resolvedSheetCcy)}) cannot be negative.`,
          [tpvE.ref],
        );
      }
      if (txnsE && txnsE.value < 0) {
        pushCheck(
          "PAY_TXNS_DOMAIN_ERR",
          `Negative Processed Transactions (${pc.label})`,
          ">= 0",
          txnsE.value,
          "COUNT",
          "FAIL",
          `Processed Transactions (${formatCount(txnsE.value)}) cannot be negative.`,
          [txnsE.ref],
        );
      }
      if (ticketE && ticketE.value < 0) {
        pushCheck(
          "PAY_TICKET_DOMAIN_ERR",
          `Negative Average Ticket Size (${pc.label})`,
          ">= 0",
          ticketE.value,
          "RATE_UNIT",
          "FAIL",
          `Average Ticket Size (${formatPaymentsMoney(ticketE.value, resolvedSheetCcy)}) cannot be negative.`,
          [ticketE.ref],
        );
      }
      if (xbVolE && xbVolE.value < 0) {
        pushCheck(
          "PAY_XB_DOMAIN_ERR",
          `Negative Cross-Border Volume (${pc.label})`,
          ">= 0",
          xbVolE.value,
          "CURRENCY",
          "FAIL",
          `Cross-Border Volume (${formatPaymentsMoney(xbVolE.value, resolvedSheetCcy)}) cannot be negative.`,
          [xbVolE.ref],
        );
      } else if (xbVolE && tpvE && tpvE.value > 0 && xbVolE.value > tpvE.value + tpvTol) {
        pushCheck(
          "PAY_XB_EXCEEDS_TPV_ERR",
          `Cross-Border Volume Exceeds TPV (${pc.label})`,
          `<= ${formatPaymentsMoney(tpvE.value, resolvedSheetCcy)}`,
          xbVolE.value,
          "CURRENCY",
          "FAIL",
          `Cross-Border Volume (${formatPaymentsMoney(xbVolE.value, resolvedSheetCcy)}) exceeds Total Payment Volume (${formatPaymentsMoney(tpvE.value, resolvedSheetCcy)}).`,
          [xbVolE.ref, tpvE.ref],
          xbVolE.value - tpvE.value,
        );
      }
      if (xbShareE && (xbShareE.value < 0 || xbShareE.value > 1 + 1e-6)) {
        pushCheck(
          "PAY_XB_SHARE_DOMAIN_ERR",
          `Cross-Border Share Out of Bounds (${pc.label})`,
          "0.00% .. 100.00%",
          xbShareE.value,
          "PERCENT",
          "FAIL",
          `Cross-Border Share (${(xbShareE.value * 100).toFixed(2)}%) must be between 0% and 100%.`,
          [xbShareE.ref],
        );
      }
      if (lossRateE && (lossRateE.value < 0 || lossRateE.value > 1 + 1e-6)) {
        pushCheck(
          "PAY_LOSS_RATE_DOMAIN_ERR",
          `Fraud / Chargeback Loss Rate Out of Bounds (${pc.label})`,
          "0.0 .. 10,000.0 bps",
          lossRateE.value,
          lossRateE.isBpsUnit ? "BPS" : "PERCENT",
          "FAIL",
          `Fraud / Chargeback Loss Rate (${formatBps(lossRateE.value)}) must be between 0% and 100%.`,
          [lossRateE.ref],
        );
      }
      if (grossTrE && (grossTrE.value < 0 || grossTrE.value > 1 + 1e-6)) {
        pushCheck(
          "PAY_GROSS_TAKE_RATE_DOMAIN_ERR",
          `Gross Take Rate Out of Bounds (${pc.label})`,
          "0.0 .. 10,000.0 bps",
          grossTrE.value,
          grossTrE.isBpsUnit ? "BPS" : "PERCENT",
          "FAIL",
          `Gross Take Rate (${formatBps(grossTrE.value)}) must be between 0% and 100%.`,
          [grossTrE.ref],
        );
      }
      if (netTrE && (netTrE.value < -0.5 || netTrE.value > 1 + 1e-6)) {
        pushCheck(
          "PAY_NET_TAKE_RATE_DOMAIN_ERR",
          `Net Take Rate Out of Bounds (${pc.label})`,
          "<= 100.00%",
          netTrE.value,
          netTrE.isBpsUnit ? "BPS" : "PERCENT",
          "FAIL",
          `Net Take Rate (${formatBps(netTrE.value)}) is outside institutional bounds.`,
          [netTrE.ref],
        );
      }
      if (endMerchE && endMerchE.value < 0) {
        pushCheck(
          "PAY_MERCHANTS_DOMAIN_ERR",
          `Negative Ending Active Merchants (${pc.label})`,
          ">= 0",
          endMerchE.value,
          "COUNT",
          "FAIL",
          `Ending Active Merchants (${formatCount(endMerchE.value)}) cannot be negative.`,
          [endMerchE.ref],
        );
      }
      // RT64-11: Complete domain guards for negative Beginning/Added Merchants, Customer Funds, TPV/Merchant & out-of-bounds % rates!
      let begMerchInvalid = false;
      if (begMerchE && begMerchE.value < 0) {
        begMerchInvalid = true;
        pushCheck(
          "PAY_BEG_MERCHANTS_DOMAIN_ERR",
          `Negative Beginning Active Merchants (${pc.label})`,
          ">= 0",
          begMerchE.value,
          "COUNT",
          "FAIL",
          `Beginning Active Merchants (${formatCount(begMerchE.value)}) cannot be negative.`,
          [begMerchE.ref],
        );
      }
      let addMerchInvalid = false;
      if (addMerchE && addMerchE.value < 0) {
        addMerchInvalid = true;
        pushCheck(
          "PAY_ADDED_MERCHANTS_DOMAIN_ERR",
          `Negative New Merchants Added (${pc.label})`,
          ">= 0",
          addMerchE.value,
          "COUNT",
          "FAIL",
          `New Merchants Added (${formatCount(addMerchE.value)}) cannot be negative; merchant rollforward halted.`,
          [addMerchE.ref],
        );
      }
      if (custFundsE && custFundsE.value < 0) {
        pushCheck(
          "PAY_CUST_FUNDS_DOMAIN_ERR",
          `Negative Customer Funds Held (${pc.label})`,
          ">= 0",
          custFundsE.value,
          "CURRENCY",
          "FAIL",
          `Customer Funds Held (${formatPaymentsMoney(custFundsE.value, resolvedSheetCcy)}) cannot be negative.`,
          [custFundsE.ref],
        );
      }
      if (tpvPerMerchE && tpvPerMerchE.value < 0) {
        pushCheck(
          "PAY_TPV_PER_MERCHANT_DOMAIN_ERR",
          `Negative TPV per Active Merchant (${pc.label})`,
          ">= 0",
          tpvPerMerchE.value,
          "RATE_UNIT",
          "FAIL",
          `TPV per Active Merchant (${formatPaymentsMoney(tpvPerMerchE.value, resolvedSheetCcy)}) cannot be negative.`,
          [tpvPerMerchE.ref],
        );
      }
      if (churnPctE && (churnPctE.value < 0 || churnPctE.value > 1 + 1e-6)) {
        pushCheck(
          "PAY_MERCHANT_CHURN_DOMAIN_ERR",
          `Merchant Churn Rate Out of Bounds (${pc.label})`,
          "0.00% .. 100.00%",
          churnPctE.value,
          "PERCENT",
          "FAIL",
          `Merchant Churn Rate (${(churnPctE.value * 100).toFixed(2)}%) must be between 0% and 100%.`,
          [churnPctE.ref],
        );
      }
      if (floatYieldE && (floatYieldE.value < -0.1 || floatYieldE.value > 1 + 1e-6)) {
        pushCheck(
          "PAY_FLOAT_YIELD_DOMAIN_ERR",
          `Customer Funds Float Yield Out of Bounds (${pc.label})`,
          "-10.00% .. 100.00%",
          floatYieldE.value,
          floatYieldE.isBpsUnit ? "BPS" : "PERCENT",
          "FAIL",
          `Customer Funds Float Yield (${(floatYieldE.value * 100).toFixed(2)}%) is outside institutional bounds.`,
          [floatYieldE.ref],
        );
      }
      if (gmE && gmE.value > 1 + 1e-6) {
        pushCheck(
          "PAY_GROSS_MARGIN_DOMAIN_ERR",
          `Processing Gross Margin Exceeds 100% (${pc.label})`,
          "<= 100.00%",
          gmE.value,
          "PERCENT",
          "FAIL",
          `Processing Gross Margin (${(gmE.value * 100).toFixed(2)}%) cannot exceed 100%.`,
          [gmE.ref],
        );
      }

      // RT64-04: Helper computing per-check scale-aware tolerance from actual cells' localScale!
      const localMoneyTol = (...entries: Array<ValEntry | undefined>): number => {
        if (userMat !== undefined) return Math.max(userMat, 1e-6);
        let maxSc = 1;
        for (const e of entries) if (e && e.localScale > maxSc) maxSc = e.localScale;
        return Math.max(0.015 * maxSc, 1e-2);
      };

      // Check 1: TPV = Transactions × Average Ticket Size
      if (tpvE && !tpvDomainInvalid && txnsE && txnsE.value >= 0 && ticketE && ticketE.value >= 0) {
        const expTpv = txnsE.value * ticketE.value;
        const diff = tpvE.value - expTpv;
        const tol = Math.max(localMoneyTol(tpvE), userMat === 0 ? 1e-4 : 0.003 * Math.max(Math.abs(expTpv), Math.abs(tpvE.value)));
        const ok = Math.abs(diff) <= tol;
        pushCheck(
          "PAY_TPV_PROOF",
          `TPV = Transactions × Avg Ticket Proof (${pc.label})`,
          expTpv,
          tpvE.value,
          "CURRENCY",
          ok ? "PASS" : "FAIL",
          `Transactions (${formatCount(txnsE.value)}) × Avg Ticket (${formatPaymentsMoney(ticketE.value, resolvedSheetCcy)}) = ${formatPaymentsMoney(expTpv, resolvedSheetCcy)} vs reported TPV ${formatPaymentsMoney(tpvE.value, resolvedSheetCcy)}.`,
          [txnsE.ref, ticketE.ref, tpvE.ref],
          diff,
        );
      }

      // Check 2: Gross-to-Net Payment Waterfall (Gross Processing Rev − Interchange & Scheme Fees = Net Processing Rev)
      // RT64-11 & RT64-13: Handle schemeOnlyE-only AND algebraic mixed signs between icOnlyE and schemeOnlyE!
      const passThroughTotal =
        icSchemeE !== undefined
          ? Math.abs(icSchemeE.value)
          : icOnlyE !== undefined && schemeOnlyE !== undefined
            ? icOnlyE.value * schemeOnlyE.value < 0
              ? Math.abs(icOnlyE.value + schemeOnlyE.value)
              : Math.abs(icOnlyE.value) + Math.abs(schemeOnlyE.value)
            : icOnlyE !== undefined
              ? Math.abs(icOnlyE.value)
              : schemeOnlyE !== undefined
                ? Math.abs(schemeOnlyE.value)
                : undefined;
      const passThroughRefs: PaymentsCellRef[] =
        icSchemeE !== undefined
          ? [icSchemeE.ref]
          : [icOnlyE?.ref, schemeOnlyE?.ref].filter((x): x is PaymentsCellRef => Boolean(x));

      if (grossProcE && passThroughTotal !== undefined && netProcE) {
        const expNet = grossProcE.value - passThroughTotal;
        const diff = netProcE.value - expNet;
        const tol = Math.max(
          localMoneyTol(grossProcE, icSchemeE, icOnlyE, schemeOnlyE, netProcE),
          userMat === 0 ? 1e-4 : 0.002 * Math.max(Math.abs(grossProcE.value), Math.abs(netProcE.value)),
        );
        const ok = Math.abs(diff) <= tol;
        pushCheck(
          "PAY_GROSS_TO_NET_PROOF",
          `Gross-to-Net Payment Revenue Waterfall (${pc.label})`,
          expNet,
          netProcE.value,
          "CURRENCY",
          ok ? "PASS" : "FAIL",
          `Gross Processing Rev (${formatPaymentsMoney(grossProcE.value, resolvedSheetCcy)}) − Interchange & Scheme Fees (${formatPaymentsMoney(passThroughTotal, resolvedSheetCcy)}) = ${formatPaymentsMoney(expNet, resolvedSheetCcy)} vs reported Net Processing Rev ${formatPaymentsMoney(netProcE.value, resolvedSheetCcy)}.`,
          [grossProcE.ref, ...passThroughRefs, netProcE.ref],
          diff,
        );
      }

      // Check 3: Gross Take Rate = Gross Processing Revenue / TPV
      if (grossProcE && tpvE && tpvE.value > 0 && grossTrE && grossTrE.value >= 0 && grossTrE.value <= 1 + 1e-6) {
        const expGtr = grossProcE.value / tpvE.value;
        const diff = grossTrE.value - expGtr;
        const ok = Math.abs(diff) <= bpsTol;
        pushCheck(
          "PAY_GROSS_TAKE_RATE_PROOF",
          `Gross Take Rate Proof (${pc.label})`,
          expGtr,
          grossTrE.value,
          grossTrE.isBpsUnit ? "BPS" : "PERCENT",
          ok ? "PASS" : "FAIL",
          `Gross Processing Rev (${formatPaymentsMoney(grossProcE.value, resolvedSheetCcy)}) / TPV (${formatPaymentsMoney(tpvE.value, resolvedSheetCcy)}) = ${formatBps(expGtr)} (${(expGtr * 100).toFixed(2)}%) vs reported ${formatBps(grossTrE.value)}.`,
          [grossProcE.ref, tpvE.ref, grossTrE.ref],
          diff,
        );
      }

      // Check 4: Net Take Rate = Net Processing Revenue (or Total Net Revenue) / TPV
      const netRevForTr = netProcE ?? totalNetE;
      if (netRevForTr && tpvE && tpvE.value > 0 && netTrE && netTrE.value >= -0.5 && netTrE.value <= 1 + 1e-6) {
        let chosenNet = netRevForTr;
        // If both Net Processing Rev and Total Net Rev exist, prefer Net Processing Rev unless Total Net Rev is exact match
        if (netProcE && totalNetE) {
          const dProc = Math.abs(netTrE.value - netProcE.value / tpvE.value);
          const dTot = Math.abs(netTrE.value - totalNetE.value / tpvE.value);
          if (dProc > bpsTol && dTot <= bpsTol) {
            chosenNet = totalNetE;
          }
        }
        sched.netTakeRateUsedTotalRev = chosenNet === totalNetE;
        sched.netRevRefAddr = chosenNet.ref.address;
        const expNtr = chosenNet.value / tpvE.value;
        const diff = netTrE.value - expNtr;
        const ok = Math.abs(diff) <= bpsTol;
        pushCheck(
          "PAY_NET_TAKE_RATE_PROOF",
          `Net Take Rate Proof (${pc.label})`,
          expNtr,
          netTrE.value,
          netTrE.isBpsUnit ? "BPS" : "PERCENT",
          ok ? "PASS" : "FAIL",
          `${chosenNet.ref.label ?? "Net Revenue"} (${formatPaymentsMoney(chosenNet.value, resolvedSheetCcy)}) / TPV (${formatPaymentsMoney(tpvE.value, resolvedSheetCcy)}) = ${formatBps(expNtr)} (${(expNtr * 100).toFixed(2)}%) vs reported ${formatBps(netTrE.value)}.`,
          [chosenNet.ref, tpvE.ref, netTrE.ref],
          diff,
        );
      }

      // Check 5: Processing Gross Profit Bridge (Net Rev − Direct Processing Costs = Gross Profit)
      const revForGp = netProcE ?? totalNetE;
      if (revForGp && directCostE && gpE) {
        const expGp = revForGp.value - Math.abs(directCostE.value);
        const diff = gpE.value - expGp;
        const tol = Math.max(
          localMoneyTol(revForGp, directCostE, gpE),
          userMat === 0 ? 1e-4 : 0.002 * Math.max(Math.abs(revForGp.value), Math.abs(gpE.value)),
        );
        const ok = Math.abs(diff) <= tol;
        pushCheck(
          "PAY_GROSS_PROFIT_PROOF",
          `Processing Gross Profit Bridge (${pc.label})`,
          expGp,
          gpE.value,
          "CURRENCY",
          ok ? "PASS" : "FAIL",
          `${revForGp.ref.label ?? "Net Revenue"} (${formatPaymentsMoney(revForGp.value, resolvedSheetCcy)}) − Processing Costs (${formatPaymentsMoney(Math.abs(directCostE.value), resolvedSheetCcy)}) = ${formatPaymentsMoney(expGp, resolvedSheetCcy)} vs reported Gross Profit ${formatPaymentsMoney(gpE.value, resolvedSheetCcy)}.`,
          [revForGp.ref, directCostE.ref, gpE.ref],
          diff,
        );
      }

      // Check 6: Processing Gross Margin = Gross Profit / Net Revenue
      if (gpE && revForGp && revForGp.value > 0 && gmE && gmE.value <= 1 + 1e-6) {
        let chosenRev = revForGp;
        if (netProcE && totalNetE && totalNetE.value > 0) {
          const dProc = Math.abs(gmE.value - gpE.value / netProcE.value);
          const dTot = Math.abs(gmE.value - gpE.value / totalNetE.value);
          if (dProc > pctTol && dTot <= pctTol) chosenRev = totalNetE;
        }
        sched.grossMarginUsedTotalRev = chosenRev === totalNetE;
        const expGm = gpE.value / chosenRev.value;
        const diff = gmE.value - expGm;
        const ok = Math.abs(diff) <= pctTol;
        pushCheck(
          "PAY_GROSS_MARGIN_PROOF",
          `Processing Gross Margin Proof (${pc.label})`,
          expGm,
          gmE.value,
          "PERCENT",
          ok ? "PASS" : "FAIL",
          `Gross Profit (${formatPaymentsMoney(gpE.value, resolvedSheetCcy)}) / ${chosenRev.ref.label ?? "Net Revenue"} (${formatPaymentsMoney(chosenRev.value, resolvedSheetCcy)}) = ${(expGm * 100).toFixed(2)}% vs reported ${(gmE.value * 100).toFixed(2)}%.`,
          [gpE.ref, chosenRev.ref, gmE.ref],
          diff,
        );
      }

      // RT64-11: Detect whether negative lossE is a chargeback recovery vs negative-expense convention
      const otherExpensesNegative =
        (icSchemeE !== undefined && icSchemeE.value < 0) ||
        (directCostE !== undefined && directCostE.value < 0);
      const lossIsRecovery = lossE !== undefined && lossE.value < 0 && !otherExpensesNegative;

      // Check 7: Fraud & Chargeback Loss Rate = Chargeback Losses / TPV
      if (lossE && !lossIsRecovery && tpvE && tpvE.value > 0 && lossRateE && lossRateE.value >= 0 && lossRateE.value <= 1 + 1e-6) {
        const absLoss = Math.abs(lossE.value);
        const expLr = absLoss / tpvE.value;
        const diff = lossRateE.value - expLr;
        const ok = Math.abs(diff) <= bpsTol;
        pushCheck(
          "PAY_LOSS_RATE_PROOF",
          `Fraud & Chargeback Loss Rate Proof (${pc.label})`,
          expLr,
          lossRateE.value,
          lossRateE.isBpsUnit ? "BPS" : "PERCENT",
          ok ? "PASS" : "FAIL",
          `Fraud & Chargeback Losses (${formatPaymentsMoney(absLoss, resolvedSheetCcy)}) / TPV (${formatPaymentsMoney(tpvE.value, resolvedSheetCcy)}) = ${formatBps(expLr)} vs reported ${formatBps(lossRateE.value)}.`,
          [lossE.ref, tpvE.ref, lossRateE.ref],
          diff,
        );
      }

      // Check 8: Active Merchant Rollforward (Beg + Added − Churned = End) (RT64-11: halted if Beg or Added negative!)
      if (begMerchE && !begMerchInvalid && addMerchE && !addMerchInvalid && churnMerchE && endMerchE && endMerchE.value >= 0) {
        const expEnd = begMerchE.value + addMerchE.value - Math.abs(churnMerchE.value);
        const diff = endMerchE.value - expEnd;
        const tol = Math.max(countTol, userMat === 0 ? 0.5 : 0.002 * Math.max(Math.abs(expEnd), Math.abs(endMerchE.value)));
        const ok = Math.abs(diff) <= tol;
        pushCheck(
          "PAY_MERCHANT_ROLLFORWARD_PROOF",
          `Active Merchant Rollforward Proof (${pc.label})`,
          expEnd,
          endMerchE.value,
          "COUNT",
          ok ? "PASS" : "FAIL",
          `Beg (${formatCount(begMerchE.value)}) + Added (${formatCount(addMerchE.value)}) − Churned (${formatCount(Math.abs(churnMerchE.value))}) = ${formatCount(expEnd)} vs reported Ending ${formatCount(endMerchE.value)}.`,
          [begMerchE.ref, addMerchE.ref, churnMerchE.ref, endMerchE.ref],
          diff,
        );
      }

      // Check 9: Merchant Churn Rate = Churned / Beginning (or Average) Active Merchants
      if (churnMerchE && churnPctE && churnPctE.value >= 0 && churnPctE.value <= 1 + 1e-6 && (begMerchE || endMerchE)) {
        const pInfo = parsePeriodInfo(pc.label);
        const annMult = churnPctE.isAnnualizedLabel && pInfo.annualizeFactor > 1 ? pInfo.annualizeFactor : 1;
        const absChurned = Math.abs(churnMerchE.value);
        const baseBeg = begMerchE && begMerchE.value > 0 ? begMerchE.value : undefined;
        const baseAvg =
          begMerchE && endMerchE && begMerchE.value + endMerchE.value > 0
            ? (begMerchE.value + endMerchE.value) / 2
            : undefined;
        const baseEnd = endMerchE && endMerchE.value > 0 ? endMerchE.value : undefined;
        const primaryBase = baseBeg ?? baseEnd;
        if (primaryBase !== undefined) {
          let expChurn = (absChurned / primaryBase) * annMult;
          let baseLabel = baseBeg ? "Beginning Merchants" : "Ending Merchants";
          const refs: PaymentsCellRef[] = [churnMerchE.ref];
          if (baseBeg) refs.push(begMerchE!.ref);
          else if (baseEnd) refs.push(endMerchE!.ref);
          if (baseAvg && Math.abs(churnPctE.value - expChurn) > pctTol) {
            const avgChurn = (absChurned / baseAvg) * annMult;
            if (Math.abs(churnPctE.value - avgChurn) <= pctTol) {
              expChurn = avgChurn;
              baseLabel = "Average Merchants";
              if (endMerchE && !refs.includes(endMerchE.ref)) refs.push(endMerchE.ref);
            }
          }
          refs.push(churnPctE.ref);
          const diff = churnPctE.value - expChurn;
          const ok = Math.abs(diff) <= pctTol;
          pushCheck(
            "PAY_MERCHANT_CHURN_PROOF",
            `Merchant Churn Rate Proof (${pc.label})`,
            expChurn,
            churnPctE.value,
            "PERCENT",
            ok ? "PASS" : "FAIL",
            `Churned (${formatCount(absChurned)}) / ${baseLabel}${annMult > 1 ? ` × ${annMult} (annualized)` : ""} = ${(expChurn * 100).toFixed(2)}% vs reported ${(churnPctE.value * 100).toFixed(2)}%.`,
            refs,
            diff,
          );
        }
      }

      // Check 10: TPV per Active Merchant = TPV / Ending (or Average) Active Merchants (RT64-14: interpolate usedM!)
      if (tpvE && !tpvDomainInvalid && tpvPerMerchE && tpvPerMerchE.value >= 0 && (endMerchE || begMerchE)) {
        const endM = endMerchE && endMerchE.value > 0 ? endMerchE.value : undefined;
        const avgM =
          begMerchE && endMerchE && begMerchE.value + endMerchE.value > 0
            ? (begMerchE.value + endMerchE.value) / 2
            : undefined;
        const primaryM = endM ?? (begMerchE && begMerchE.value > 0 ? begMerchE.value : undefined);
        if (primaryM !== undefined) {
          let usedM = primaryM;
          let expTpm = tpvE.value / primaryM;
          let mLabel = endM ? "Ending Merchants" : "Beginning Merchants";
          const tol = Math.max(userMat === 0 ? 0.01 : 1, 0.005 * Math.max(Math.abs(expTpm), Math.abs(tpvPerMerchE.value)));
          const refs: PaymentsCellRef[] = [tpvE.ref, endM ? endMerchE!.ref : begMerchE!.ref];
          if (avgM && Math.abs(tpvPerMerchE.value - expTpm) > tol) {
            const avgTpm = tpvE.value / avgM;
            if (Math.abs(tpvPerMerchE.value - avgTpm) <= tol) {
              usedM = avgM;
              expTpm = avgTpm;
              mLabel = "Average Merchants";
              if (begMerchE && !refs.includes(begMerchE.ref)) refs.push(begMerchE.ref);
            }
          }
          refs.push(tpvPerMerchE.ref);
          const diff = tpvPerMerchE.value - expTpm;
          const ok = Math.abs(diff) <= tol;
          pushCheck(
            "PAY_TPV_PER_MERCHANT_PROOF",
            `TPV per Active Merchant Proof (${pc.label})`,
            expTpm,
            tpvPerMerchE.value,
            "RATE_UNIT",
            ok ? "PASS" : "FAIL",
            `TPV (${formatPaymentsMoney(tpvE.value, resolvedSheetCcy)}) / ${mLabel} (${formatCount(usedM)}) = ${formatPaymentsMoney(expTpm, resolvedSheetCcy)} vs reported ${formatPaymentsMoney(tpvPerMerchE.value, resolvedSheetCcy)}.`,
            refs,
            diff,
          );
        }
      }

      // Check 11: Customer Funds Float Yield = Float Income / Customer Funds Held (RT64-15: enforce Annualized label!)
      if (floatIncE && custFundsE && custFundsE.value > 0 && floatYieldE && floatYieldE.value >= -0.1 && floatYieldE.value <= 1 + 1e-6) {
        const pInfo = parsePeriodInfo(pc.label);
        const annMult = pInfo.annualizeFactor > 1 ? pInfo.annualizeFactor : 1;
        const rawYield = floatIncE.value / custFundsE.value;
        let expYield = rawYield * annMult;
        if (annMult > 1 && !floatYieldE.isAnnualizedLabel && Math.abs(floatYieldE.value - rawYield) < Math.abs(floatYieldE.value - expYield)) {
          expYield = rawYield;
        }
        const diff = floatYieldE.value - expYield;
        const ok = Math.abs(diff) <= pctTol;
        pushCheck(
          "PAY_FLOAT_YIELD_PROOF",
          `Customer Funds Float Yield Proof (${pc.label})`,
          expYield,
          floatYieldE.value,
          floatYieldE.isBpsUnit ? "BPS" : "PERCENT",
          ok ? "PASS" : "FAIL",
          `Float Income (${formatPaymentsMoney(floatIncE.value, resolvedSheetCcy)}) / Customer Funds (${formatPaymentsMoney(custFundsE.value, resolvedSheetCcy)})${annMult > 1 && expYield !== rawYield ? ` × ${annMult} (annualized)` : ""} = ${(expYield * 100).toFixed(2)}% vs reported ${(floatYieldE.value * 100).toFixed(2)}%.`,
          [floatIncE.ref, custFundsE.ref, floatYieldE.ref],
          diff,
        );
      }

      // Check 12: Cross-Border Volume Share = Cross-Border Volume / TPV
      if (xbVolE && xbVolE.value >= 0 && tpvE && tpvE.value > 0 && xbShareE && xbShareE.value >= 0 && xbShareE.value <= 1 + 1e-6) {
        const expXb = xbVolE.value / tpvE.value;
        const diff = xbShareE.value - expXb;
        const ok = Math.abs(diff) <= pctTol;
        pushCheck(
          "PAY_CROSS_BORDER_SHARE_PROOF",
          `Cross-Border Volume Share Proof (${pc.label})`,
          expXb,
          xbShareE.value,
          "PERCENT",
          ok ? "PASS" : "FAIL",
          `Cross-Border Volume (${formatPaymentsMoney(xbVolE.value, resolvedSheetCcy)}) / TPV (${formatPaymentsMoney(tpvE.value, resolvedSheetCcy)}) = ${(expXb * 100).toFixed(2)}% vs reported ${(xbShareE.value * 100).toFixed(2)}%.`,
          [xbVolE.ref, tpvE.ref, xbShareE.ref],
          diff,
        );
      }

      // 5 Independent AMBER Institutional Payments / FinTech Risk Watches
      // Watch 1: Fraud / Chargeback Loss Rate >= 50 bps (Visa VAMP >= 90 bps breach!) (RT64-11: skip recovery!)
      const effectiveLossRate =
        lossRateE && lossRateE.value >= 0 && lossRateE.value <= 1
          ? lossRateE.value
          : lossE && !lossIsRecovery && tpvE && tpvE.value > 0
            ? Math.abs(lossE.value) / tpvE.value
            : undefined;
      if (effectiveLossRate !== undefined && effectiveLossRate >= 0.005) {
        const isVamp = effectiveLossRate >= 0.009;
        const refs = [lossRateE?.ref, lossE?.ref, tpvE?.ref].filter((x): x is PaymentsCellRef => Boolean(x));
        pushCheck(
          "PAY_WATCH_VAMP_LOSS",
          isVamp ? `Visa VAMP Fraud/Chargeback Breach >= 90 bps (${pc.label})` : `Elevated Fraud/Chargeback Loss Rate >= 50 bps (${pc.label})`,
          "< 50.0 bps",
          effectiveLossRate,
          "BPS",
          "WARNING",
          isVamp
            ? `Fraud & Chargeback Loss Rate (${formatBps(effectiveLossRate)}) breaches the 90 bps Visa Acquirer Monitoring Program (VAMP) enforcement threshold.`
            : `Fraud & Chargeback Loss Rate (${formatBps(effectiveLossRate)}) exceeds the 50 bps institutional underwriting watch threshold.`,
          refs,
        );
      }

      // Watch 2: Take Rate Compression (< 20 bps for Acquirers/PSPs; < 8 bps for pure Card Networks)
      const effectiveNetTr =
        netTrE && netTrE.value >= 0 && netTrE.value <= 1
          ? netTrE.value
          : netRevForTr && tpvE && tpvE.value > 0
            ? netRevForTr.value / tpvE.value
            : undefined;
      const trFloor = isCardNetwork ? 0.0008 : 0.002;
      if (effectiveNetTr !== undefined && effectiveNetTr < trFloor) {
        const refs = [netTrE?.ref, netRevForTr?.ref, tpvE?.ref].filter((x): x is PaymentsCellRef => Boolean(x));
        pushCheck(
          "PAY_WATCH_THIN_TAKE_RATE",
          `Compressed Net Take Rate < ${(trFloor * 10000).toFixed(0)} bps (${pc.label})`,
          `>= ${(trFloor * 10000).toFixed(1)} bps`,
          effectiveNetTr,
          "BPS",
          "WARNING",
          `Net Take Rate (${formatBps(effectiveNetTr)}) is below the ${(trFloor * 10000).toFixed(0)} bps ${isCardNetwork ? "card-network" : "merchant-acquiring"} spread floor — inspect enterprise pricing compression or interchange rebates.`,
          refs,
        );
      }

      // Watch 3: Elevated Merchant Churn > 15% (RT64-16: computed fallback when churn % row absent!)
      const effectiveChurn =
        churnPctE && churnPctE.value >= 0 && churnPctE.value <= 1
          ? churnPctE.value
          : churnMerchE && begMerchE && begMerchE.value > 0
            ? Math.abs(churnMerchE.value) / begMerchE.value
            : undefined;
      if (effectiveChurn !== undefined && effectiveChurn > 0.15) {
        const refs = [churnPctE?.ref, churnMerchE?.ref, begMerchE?.ref].filter((x): x is PaymentsCellRef => Boolean(x));
        pushCheck(
          "PAY_WATCH_MERCHANT_CHURN",
          `Elevated Merchant Churn > 15% (${pc.label})`,
          "<= 15.00%",
          effectiveChurn,
          "PERCENT",
          "WARNING",
          `Merchant Churn Rate (${(effectiveChurn * 100).toFixed(2)}%) exceeds the 15% institutional SMB/enterprise attrition watch threshold.`,
          refs,
        );
      }

      // Watch 4: Heavy Interchange & Scheme Pass-Through Drag (> 75% of Gross Processing Rev)
      if (grossProcE && grossProcE.value > 0 && passThroughTotal !== undefined) {
        const icShare = passThroughTotal / grossProcE.value;
        if (icShare > 0.75) {
          pushCheck(
            "PAY_WATCH_INTERCHANGE_DRAG",
            `Heavy Interchange & Scheme Pass-Through > 75% (${pc.label})`,
            "<= 75.00%",
            icShare,
            "PERCENT",
            "WARNING",
            `Interchange & Scheme Fees (${formatPaymentsMoney(passThroughTotal, resolvedSheetCcy)}) absorb ${(icShare * 100).toFixed(2)}% of Gross Processing Revenue (${formatPaymentsMoney(grossProcE.value, resolvedSheetCcy)}), leaving thin net retention.`,
            [grossProcE.ref, ...passThroughRefs],
          );
        }
      }

      // Watch 5: Low / Negative Processing Gross Margin (< 30%)
      const effectiveGm =
        gmE !== undefined
          ? gmE.value
          : gpE && revForGp && revForGp.value > 0
            ? gpE.value / revForGp.value
            : undefined;
      if (effectiveGm !== undefined && effectiveGm < 0.3) {
        const refs = [gmE?.ref, gpE?.ref, revForGp?.ref].filter((x): x is PaymentsCellRef => Boolean(x));
        pushCheck(
          "PAY_WATCH_LOW_GROSS_MARGIN",
          `Low Processing Gross Margin < 30% (${pc.label})`,
          ">= 30.00%",
          effectiveGm,
          "PERCENT",
          "WARNING",
          `Processing Gross Margin (${(effectiveGm * 100).toFixed(2)}%) is below the 30% institutional FinTech profitability threshold.`,
          refs,
        );
      }

      // Only record period schedule if at least one meaningful payments value is populated
      const hasAnyVal =
        sched.tpv !== undefined ||
        sched.grossProcRev !== undefined ||
        sched.netProcRev !== undefined ||
        sched.endMerchants !== undefined ||
        sched.customerFunds !== undefined;
      if (hasAnyVal) {
        sheetSchedules.push(sched);
        schedule.push(sched);
      }
    }

    // Check 13: Contiguous Chronological Active Merchant Carryforward (Ending[t-1] = Beginning[t])
    for (let i = 1; i < sheetSchedules.length; i++) {
      const prev = sheetSchedules[i - 1]!;
      const curr = sheetSchedules[i]!;
      if (!areContiguousPeriods(prev.period, curr.period)) continue;
      if (prev.endMerchants === undefined || curr.begMerchants === undefined) continue;
      const diff = curr.begMerchants - prev.endMerchants;
      const tol = userMat === 0 ? 0.5 : Math.max(1, 0.002 * Math.max(Math.abs(prev.endMerchants), Math.abs(curr.begMerchants)));
      const ok = Math.abs(diff) <= tol;
      // RT64-07: Populate concrete prevEnd & currBeg cell refs on PAY_MERCHANT_CARRYFORWARD_PROOF!
      const cfRefs: PaymentsCellRef[] = [];
      if (prev.endMerchantsRefAddr) cfRefs.push({ sheet: sheet.name, address: prev.endMerchantsRefAddr, label: `${prev.period} Ending Merchants` });
      if (curr.begMerchantsRefAddr) cfRefs.push({ sheet: sheet.name, address: curr.begMerchantsRefAddr, label: `${curr.period} Beginning Merchants` });
      checkSeq++;
      checks.push({
        id: `PAY-${checkSeq}`,
        sheet: sheet.name,
        period: curr.period,
        periodColIdx: curr.periodColIdx,
        currency: resolvedSheetCcy,
        accountKey: "PAY_MERCHANT_CARRYFORWARD_PROOF",
        label: `Active Merchant Carryforward (${prev.period} → ${curr.period})`,
        expected: prev.endMerchants,
        actual: curr.begMerchants,
        variance: diff,
        unit: "COUNT",
        status: ok ? "PASS" : "FAIL",
        detail: `${prev.period} Ending Active Merchants (${formatCount(prev.endMerchants)}) vs ${curr.period} Beginning Active Merchants (${formatCount(curr.begMerchants)}).`,
        refs: cfRefs,
      });
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: PaymentsAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  // Derive latest period KPIs (walking backward from most recent period)
  const sortedAll = [...schedule].sort(
    (a, b) => periodChronoKey(a.period, a.periodColIdx) - periodChronoKey(b.period, b.periodColIdx),
  );
  const latest = sortedAll[sortedAll.length - 1];
  const findLatest = <T,>(fn: (s: PaymentsPeriodSchedule) => T | undefined): T | undefined => {
    for (let i = sortedAll.length - 1; i >= 0; i--) {
      const v = fn(sortedAll[i]!);
      if (v !== undefined) return v;
    }
    return undefined;
  };
  const latestTpvSched = [...sortedAll].reverse().find((s) => s.tpv !== undefined);

  return {
    sourceName,
    currency: workbookCurrency,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      standardLabel: "ASC 606 / PCI / Visa VAMP Payments, Card Networks & Merchant Acquiring Economics",
      periodCount: schedule.length,
      latestPeriod: latest?.period,
      latestTpv: latestTpvSched?.tpv,
      latestTpvCurrency: latestTpvSched?.currency,
      latestNetTakeRatePct: findLatest((s) => s.netTakeRatePct),
      latestGrossTakeRatePct: findLatest((s) => s.grossTakeRatePct),
      latestLossRatePct: findLatest((s) => s.lossRatePct),
      latestGrossMarginPct: findLatest((s) => s.grossMarginPct),
      latestMerchantChurnPct: findLatest((s) => s.merchantChurnPct),
      latestCrossBorderSharePct: findLatest((s) => s.crossBorderSharePct),
      latestFloatYieldPct: findLatest((s) => s.floatYieldPct),
      latestActiveMerchants: findLatest((s) => s.endMerchants),
    },
    schedule,
    checks,
    warnings,
  };
}

function mdEsc(s: string): string {
  // RT64-20: Strip ANSI escape sequences & C0/C1 control chars for direct library callers!
  return s
    .replace(/\x1b\[[0-9;]*[A-Za-z]/g, "")
    .replace(/[\r\n]+/g, " ")
    .replace(/[\x00-\x1f\x7f-\x9f]/g, " ")
    .replace(/\\/g, "\\\\")
    .replace(/\|/g, "\\|")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/`/g, "\\`")
    .trim();
}

export function buildPaymentsFintechAuditMemoMarkdown(
  report: PaymentsAuditReport,
  engagement?: EngagementMetadata,
): string {
  const fmtVal = (v: number | string, u: PaymentsCheckUnit, ccy: string): string => {
    if (typeof v === "string") return mdEsc(v);
    if (u === "BPS") return formatBps(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "COUNT") return formatCount(v);
    return formatPaymentsMoney(v, ccy);
  };

  const lines: string[] = [
    `# Crossfoot Payments, FinTech & Merchant Acquiring Audit Memo`,
    ``,
    `- **Engine:** Crossfoot v${CROSSFOOT_VERSION}`,
    `- **Client / Source:** ${mdEsc(engagement?.clientName ?? report.sourceName)}`,
    ...(engagement?.engagementPeriod ? [`- **Period:** ${mdEsc(engagement.engagementPeriod)}`] : []),
    `- **Standard:** ${report.metrics.standardLabel}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
    `- **Currency:** ${report.currency} · **Periods Audited:** ${report.metrics.periodCount}`,
  ];
  if (report.metrics.latestTpv !== undefined) {
    lines.push(
      `- **Latest TPV / GPV:** ${formatPaymentsMoney(report.metrics.latestTpv, report.metrics.latestTpvCurrency ?? report.currency)}${report.metrics.latestPeriod ? ` (${report.metrics.latestPeriod})` : ""}`,
    );
  }
  if (report.metrics.latestNetTakeRatePct !== undefined) {
    lines.push(`- **Latest Net Take Rate:** ${formatBps(report.metrics.latestNetTakeRatePct)} (${(report.metrics.latestNetTakeRatePct * 100).toFixed(2)}%)`);
  }
  if (report.metrics.latestGrossTakeRatePct !== undefined) {
    lines.push(`- **Latest Gross Take Rate:** ${formatBps(report.metrics.latestGrossTakeRatePct)} (${(report.metrics.latestGrossTakeRatePct * 100).toFixed(2)}%)`);
  }
  if (report.metrics.latestLossRatePct !== undefined) {
    lines.push(`- **Latest Fraud / Chargeback Loss Rate:** ${formatBps(report.metrics.latestLossRatePct)}`);
  }
  if (report.metrics.latestGrossMarginPct !== undefined) {
    lines.push(`- **Latest Processing Gross Margin:** ${(report.metrics.latestGrossMarginPct * 100).toFixed(2)}%`);
  }
  if (report.metrics.latestActiveMerchants !== undefined) {
    lines.push(`- **Latest Active Merchants:** ${formatCount(report.metrics.latestActiveMerchants)}`);
  }
  if (report.metrics.latestFloatYieldPct !== undefined) {
    lines.push(`- **Latest Customer Funds Float Yield:** ${(report.metrics.latestFloatYieldPct * 100).toFixed(2)}%`);
  }
  lines.push(``);

  if (report.checks.length > 0) {
    lines.push(
      `## Audit Checks`,
      ``,
      `| ID | Period | Check | Expected | Actual | Cells | Status | Detail |`,
      `| --- | --- | --- | ---: | ---: | --- | :---: | --- |`,
    );
    for (const c of report.checks) {
      const cells = c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—";
      lines.push(
        `| ${c.id} | ${mdEsc(c.period)} | ${mdEsc(c.label)} | ${fmtVal(c.expected, c.unit, c.currency)} | ${fmtVal(c.actual, c.unit, c.currency)} | ${mdEsc(cells)} | **${c.status}** | ${mdEsc(c.detail)} |`,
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
