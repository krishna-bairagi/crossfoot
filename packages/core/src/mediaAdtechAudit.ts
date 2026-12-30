/**
 * Crossfoot v7.5.0 — Commercial Engine #53:
 * Institutional Media, Streaming, Gaming & Digital Advertising Economics Audit Engine.
 *
 * Audits Netflix, Disney+, Spotify, Meta, Alphabet/YouTube, The Trade Desk, AppLovin,
 * Roblox, Electronic Arts, Take-Two, Warner Bros. Discovery & institutional media/adtech models:
 *  1. Paid Subscriber Rollforward: Beginning + Gross Additions − Churned = Ending Paid Subscribers
 *  2. Net Paid Additions Proof: Ending − Beginning (or Gross Adds − Churned) = Net Paid Additions
 *  3. Contiguous Chronological Subscriber Carryforward: Ending[t-1] = Beginning[t]
 *  4. Paid Subscriber Churn Proof: Churned / Beginning (or Avg) Subscribers (monthly/period/annualized)
 *  5. Streaming ARM / ARPU Revenue Proof: Avg (or End) Paid Subs × Monthly ARM × Months = Subscription Revenue
 *  6. Digital Ad Impressions × eCPM Revenue Proof: (Ad Impressions / 1,000) × eCPM = Ad Revenue
 *  7. Digital Ad Click-Through Rate (CTR) Proof: Ad Clicks / Ad Impressions = CTR %
 *  8. Performance Ad Clicks × CPC Revenue Proof: Ad Clicks × CPC = Performance Ad Revenue
 *  9. AdTech Take Rate Proof: AdTech Net Revenue / Gross Media Spend = AdTech Take Rate %
 * 10. Platform Engagement DAU/MAU Stickiness Proof: DAU / MAU = Stickiness %
 * 11. ASC 926 Content Economics Proofs: Content Amort / Revenue % & Cash Content Spend / Content Amort (x)
 * 12. Gaming Bookings Bridge (GAAP Revenue + Δ Deferred Revenue = Gross Bookings) & Media Gross Margin %
 * + 5 Independent AMBER Institutional Media / Streaming / AdTech Risk Watches.
 */

import type {
  EngagementMetadata,
  PdfExtractionResult,
  XlsxCellModel,
  XlsxSheetModel,
  XlsxWorkbookModel,
} from "./types.ts";
import { CROSSFOOT_VERSION } from "./types.ts";

export type MediaCheckUnit = "CURRENCY" | "PERCENT" | "COUNT" | "MULTIPLE" | "RATE_UNIT";
export type MediaCheckStatus = "PASS" | "WARNING" | "FAIL";

export interface MediaCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface MediaAuditCheck {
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
  unit: MediaCheckUnit;
  status: MediaCheckStatus;
  detail: string;
  refs: MediaCellRef[];
}

export interface MediaPeriodSchedule {
  sheet: string;
  period: string;
  periodColIdx: number;
  currency: string;
  monthsInPeriod: number;
  begSubs?: number;
  grossAddSubs?: number;
  churnedSubs?: number;
  netAddSubs?: number;
  endSubs?: number;
  subChurnPct?: number;
  isMonthlyChurn?: boolean;
  /** RT65-17: True when Subscriber Churn row was labeled Annualized. */
  isAnnualizedChurn?: boolean;
  monthlyArm?: number;
  subRevenue?: number;
  adImpressions?: number;
  ecpm?: number;
  adClicks?: number;
  ctrPct?: number;
  cpc?: number;
  adRevenue?: number;
  grossMediaSpend?: number;
  adtechNetRev?: number;
  adtechTakeRatePct?: number;
  dau?: number;
  mau?: number;
  dauMauPct?: number;
  cashContentSpend?: number;
  contentAmort?: number;
  contentAmortPct?: number;
  contentCashToAmort?: number;
  gamingGaapRev?: number;
  deferredRevDelta?: number;
  grossBookings?: number;
  totalRevenue?: number;
  grossProfit?: number;
  grossMarginPct?: number;
  moneyTol: number;
  begSubsRefAddr?: string;
  endSubsRefAddr?: string;
  subRevRefAddr?: string;
  adRevRefAddr?: string;
  contentAmortUsedTotalRev?: boolean;
  grossMarginUsedSubRev?: boolean;
  /** RT65-17: True when Media Gross Margin used Ad Revenue as denominator. */
  grossMarginUsedAdRev?: boolean;
}

export interface MediaAuditMetrics {
  standardLabel: string;
  periodCount: number;
  latestPeriod?: string;
  latestEndSubs?: number;
  latestMonthlyArm?: number;
  latestArmCurrency?: string;
  latestEcpm?: number;
  latestEcpmCurrency?: string;
  latestDauMauPct?: number;
  latestAdtechTakeRatePct?: number;
  latestContentCashToAmort?: number;
  latestGrossBookings?: number;
  latestBookingsCurrency?: string;
  latestGrossMarginPct?: number;
}

export interface MediaAuditReport {
  sourceName: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: MediaAuditMetrics;
  schedule: MediaPeriodSchedule[];
  checks: MediaAuditCheck[];
  warnings: string[];
}

export interface MediaAuditOptions {
  materiality?: number;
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

export function formatMediaMoney(val: number, ccy = "USD"): string {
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
  if (abs >= 1e12) return `${sign}${(abs / 1e12).toFixed(2)}T`;
  if (abs >= 1e9) return `${sign}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${Math.round(abs).toLocaleString("en-US")}`;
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
  if (/(?<![A-Za-z])HK\$/i.test(text)) return "HKD";
  if (/(?<![A-Za-z])NZ\$/i.test(text)) return "NZD";
  if (/(?<![A-Za-z])MX\$/i.test(text)) return "MXN";
  if (/(?<![A-Za-z])C\$/i.test(text)) return "CAD";
  if (/(?<![A-Za-z])A\$/i.test(text)) return "AUD";
  if (/(?<![A-Za-z])R\$/i.test(text)) return "BRL";
  if (/(?<![A-Za-z])S\$/i.test(text)) return "SGD";
  if (/(?<![A-Za-z])US\$/i.test(text)) return "USD";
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

function parseUnitToken(u: string): number {
  const s = u.toLowerCase();
  if (s === "t" || s.startsWith("tril")) return 1e12;
  if (s === "b" || s.startsWith("bil")) return 1e9;
  if (s === "m" || s === "mm" || s.startsWith("mil")) return 1e6;
  if (s === "k" || s.startsWith("th") || s.includes("000")) return 1e3;
  return 1;
}

function inferMoneyScaleFromText(text: string): number | undefined {
  if (!text) return undefined;
  // RT65-09: Strip count/audience/membership/hours/streams/impression/click scale phrases BEFORE scanning for money scale!
  const cleaned = text
    .replace(/\b(?:(?:paid|paying)\s+)?(?:subscribers?|memberships?|members?|subs|impressions?|ad\s+impressions?|clicks?|ad\s+clicks?|dau|mau|users?|dau\/mau|viewers?|listeners?|hours?|views?|streams?|plays?|downloads?|minutes?|titles?|episodes?|accounts?)\s*\(?\s*(?:in\s+)?(?:trillions?|billions?|millions?|thousands?|'?000s?|actual|exact|ones|unscaled|mm|[tbmk])\s*\)?/gi, " ")
    .replace(/\(\s*(?:in\s+)?(?:trillions?|billions?|millions?|thousands?|'?000s?)\s+(?:of\s+)?(?:(?:paid|paying)\s+)?(?:subscribers?|memberships?|members?|subs|impressions?|clicks?|users?|dau|mau|hours?|views?|streams?|plays?|downloads?|minutes?|titles?|episodes?|accounts?)\s*\)/gi, " ")
    .replace(/(?:\/|\bper\s+)(?:1,?000|thousand)\s*(?:impressions?|views?)/gi, " ")
    .replace(/\b(?:in\s+)?(?:trillions?|billions?|millions?|thousands?)\s+(?:of\s+)?(?:(?:paid|paying)\s+)?(?:subscribers?|memberships?|members?|impressions?|clicks?|users?|hours?|views?|streams?|plays?|downloads?|minutes?|titles?|episodes?|accounts?)\b/gi, " ");

  const ccyFirst = new RegExp(`${CCY_TOK}\\s*(?:in\\s+)?(trillions?|billions?|millions?|thousands?|'?000s?|actual|exact|ones|unscaled|mm|[tbmk])\\b`, "i").exec(cleaned);
  if (ccyFirst) return parseUnitToken(ccyFirst[1]!);

  const ccyParen = new RegExp(`\\(\\s*(?:in\\s+)?(trillions?|billions?|millions?|thousands?|'?000s?|actual|exact|ones|unscaled)\\s*(?:of\\s+)?${CCY_TOK}`, "i").exec(cleaned);
  if (ccyParen) return parseUnitToken(ccyParen[1]!);

  if (/\b(?:in\s+)?trillions?\b/i.test(cleaned)) return 1e12;
  if (/\b(?:in\s+)?billions?\b|(?:[$€£¥₹₩]|\b(?:usd|eur|gbp|chf|cad|aud|sek|nok|dkk|hkd|sgd|nzd|brl|mxn|inr|cny|rmb|krw|jpy))\s*b\b/i.test(cleaned)) return 1e9;
  if (/\b(?:in\s+)?millions?\b|(?:[$€£¥₹₩]|\b(?:usd|eur|gbp|chf|cad|aud|sek|nok|dkk|hkd|sgd|nzd|brl|mxn|inr|cny|rmb|krw|jpy))\s*mm?\b/i.test(cleaned)) return 1e6;
  if (/\b(?:in\s+)?(?:thousands?|'?000s?)\b/i.test(cleaned)) return 1e3;
  if (/\(\s*(?:in\s+)?(?:actual|exact|ones|unscaled)\s*\)/i.test(cleaned)) return 1;
  return undefined;
}

function inferSubScaleFromText(text: string): number | undefined {
  if (!text) return undefined;
  // RT65-09: Support "Paid Memberships in Millions", "Paid Subscribers (000s)", and optional "in"!
  const m =
    text.match(/\b(?:(?:paid|paying)\s+)?(?:subscribers?|memberships?|members?|subs|dau|mau|users?|dau\/mau)\s*\(?\s*(?:in\s+)?(billions?|millions?|thousands?|'?000s?|actual|exact|ones|unscaled)\b/i) ??
    text.match(/\(\s*(?:in\s+)?(billions?|millions?|thousands?|'?000s?)\s+(?:of\s+)?(?:(?:paid|paying)\s+)?(?:subscribers?|memberships?|members?|subs|users?)\s*\)/i);
  return m ? parseUnitToken(m[1]!) : undefined;
}

function inferImpressionScaleFromText(text: string): number | undefined {
  if (!text) return undefined;
  const m =
    text.match(/\b(?:ad\s+)?impressions?\s*\(?\s*(?:in\s+)?(trillions?|billions?|millions?|thousands?|'?000s?|actual|exact|ones|unscaled)\b/i) ??
    text.match(/\(\s*(?:in\s+)?(trillions?|billions?|millions?|thousands?|'?000s?)\s+(?:of\s+)?(?:ad\s+)?impressions?\s*\)/i);
  return m ? parseUnitToken(m[1]!) : undefined;
}

function inferClickScaleFromText(text: string): number | undefined {
  if (!text) return undefined;
  const m =
    text.match(/\b(?:ad\s+)?clicks?\s*\(?\s*(?:in\s+)?(billions?|millions?|thousands?|'?000s?|actual|exact|ones|unscaled)\b/i) ??
    text.match(/\(\s*(?:in\s+)?(billions?|millions?|thousands?|'?000s?)\s+(?:of\s+)?(?:ad\s+)?clicks?\s*\)/i);
  return m ? parseUnitToken(m[1]!) : undefined;
}

function inferRowCountScale(label: string): number | undefined {
  if (!label) return undefined;
  const m = label.match(/\(\s*(?:in\s+)?(trillions?|billions?|millions?|thousands?|'?000s?|actual|exact|ones|unscaled|mm|[tbmk])\s*\)/i);
  return m ? parseUnitToken(m[1]!) : undefined;
}

function inferRowMoneyScale(label: string): number | undefined {
  if (!label) return undefined;
  // RT65-09: Support both "($ in M)" and "(in $M)"!
  const m = new RegExp(`\\(\\s*(?:in\\s+)?(?:${CCY_TOK}\\s*)?(?:in\\s+)?(trillions?|billions?|millions?|thousands?|'?000s?|actual|exact|ones|unscaled|mm|[TBMK])\\s*\\)`, "i").exec(label);
  return m ? parseUnitToken(m[1]!) : undefined;
}

function stripNumFmtLiterals(nf: string): string {
  return nf.replace(/"[^"]*"/g, "").replace(/\\./g, "");
}

function cellHasRealPercentFmt(cell: XlsxCellModel | undefined): boolean {
  if (!cell) return false;
  if (cell.numFmt) return stripNumFmtLiterals(cell.numFmt).includes("%");
  return Boolean(cell.isPercentFmt);
}

function parseNumericWithCurrency(
  cell: XlsxCellModel | undefined,
): {
  value: number | undefined;
  explicitCcy?: string;
  hadPercentSign?: boolean;
  hasInlineSuffix?: boolean;
} {
  if (!cell) return { value: undefined };
  if (cell.isZeroDash) return { value: undefined };
  if (cellErrorCode(cell) !== null) return { value: undefined };
  const eff = cellEffectiveValue(cell);
  if (typeof eff === "number" && Number.isFinite(eff)) {
    return {
      value: eff,
      hasInlineSuffix: cell.inlineSuffixScaled || undefined,
    };
  }
  if (typeof eff === "string") {
    let s = eff.trim();
    if (!s || /^[-–—\u2212]+$/.test(s) || /^(?:n\/?a|nm|n\/?m|nil|none)$/i.test(s)) return { value: undefined };
    const explicitCcy = inferCurrencyFromText(s);
    const hadPercentSign = s.includes("%");
    // RT65-15: Strip media unit suffixes (/member, /membership, eCPM, CPC, ARM, ARPU), support MM & scientific notation!
    s = s
      .replace(/^[\u2212\u2013]/, "-")
      .replace(/\b(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\b/gi, "")
      .replace(/CN(?=¥)/gi, "")
      .replace(/(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\$/gi, "")
      .replace(/[$€£¥₹₩%]/g, "")
      .replace(/^[\u2212\u2013]/, "-")
      .replace(/\/\s*(?:mo|month|sub|subscriber|user|member|membership|click|1,?000|e?cpm|cpc)\b/gi, "")
      .replace(/\s+\b(?:e?cpm|cpc|arm|arpu|dau|mau|imp(?:ressions?)?)\b/gi, "")
      .replace(/(?:\s|(?<=\d))x\b/gi, "")
      .trim();

    let neg = false;
    if (/^\(.*\)$/.test(s)) {
      neg = true;
      s = s.slice(1, -1).trim();
    }
    s = s.replace(/^[\u2212\u2013]/, "-").replace(/,/g, "").trim();
    let mult = 1;
    let hasInlineSuffix = false;
    const sufM = s.match(/^([+-]?\d+(?:\.\d+)?)\s*(MM|[TBMK])$/i);
    if (sufM) {
      s = sufM[1]!;
      const u = sufM[2]!.toUpperCase();
      mult = u === "T" ? 1e12 : u === "B" ? 1e9 : u === "M" || u === "MM" ? 1e6 : 1e3;
      hasInlineSuffix = true;
    }
    if (!/^[+-]?(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(s)) return { value: undefined };
    let v = Number(s) * mult;
    if (neg) v = -Math.abs(v);
    if (!Number.isFinite(v)) return { value: undefined };
    return { value: v, explicitCcy, hadPercentSign, hasInlineSuffix };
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

function parseDateMonthDay(period: string): { year: number; month: number; day: number } | null {
  const iso = period.match(/^((?:19|20)\d{2})-(\d{2})-(\d{2})$/);
  if (iso) return { year: Number(iso[1]), month: Number(iso[2]), day: Number(iso[3]) };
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

interface PeriodKindInfo {
  kind: "FY" | "Q" | "H" | "M3" | "M6" | "M9" | "YTD" | "LTM" | "OTHER";
  year: number;
  sub: number;
  months: number;
}

function parsePeriodInfo(period: string): PeriodKindInfo {
  const p = period.trim();
  const dt = parseDateMonthDay(p);
  if (dt) return { kind: "OTHER", year: dt.year, sub: dt.month * 100 + dt.day, months: 12 };
  const yrM = p.match(/(?:19|20)\d{2}/) ?? p.match(/(?:fy|q[1-4]|[1-4]q|h[12]|[12]h|3m|6m|9m|ytd)\s*'?(\d{2})\b/i);
  let year = 0;
  if (yrM) {
    const raw = yrM[1] ?? yrM[0];
    const n = Number(raw);
    year = n < 100 ? 2000 + n : n;
  }
  if (/\b9m\b/i.test(p)) return { kind: "M9", year, sub: 3, months: 9 };
  if (/\b6m\b/i.test(p)) return { kind: "M6", year, sub: 2, months: 6 };
  if (/\b3m\b/i.test(p)) return { kind: "M3", year, sub: 1, months: 3 };
  if (/\bytd\b/i.test(p)) return { kind: "YTD", year, sub: 0, months: 12 };
  if (/\b(?:ltm|ttm)\b/i.test(p)) return { kind: "LTM", year, sub: 0, months: 12 };
  const qM = p.match(/(?:^|\b)(?:q([1-4])|([1-4])q)(?:\b|(?=\d))/i);
  if (qM) return { kind: "Q", year, sub: Number(qM[1] ?? qM[2]), months: 3 };
  const hM = p.match(/(?:^|\b)(?:h([12])|([12])h)(?:\b|(?=\d))/i);
  if (hM) return { kind: "H", year, sub: Number(hM[1] ?? hM[2]), months: 6 };
  if (year > 0) return { kind: "FY", year, sub: 0, months: 12 };
  return { kind: "OTHER", year: 0, sub: 0, months: 12 };
}

function periodChronoKey(period: string, idx: number): number {
  const dt = parseDateMonthDay(period.trim());
  if (dt) return dt.year * 10000 + dt.month * 100 + dt.day + idx * 0.0001;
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

type MediaKey =
  | "BEG_SUBS"
  | "GROSS_ADD_SUBS"
  | "CHURNED_SUBS"
  | "NET_ADD_SUBS"
  | "END_SUBS"
  | "SUB_CHURN"
  | "MONTHLY_ARM"
  | "SUB_REV"
  | "AD_IMPRESSIONS"
  | "ECPM"
  | "AD_CLICKS"
  | "CTR"
  | "CPC"
  | "AD_REV"
  | "GROSS_MEDIA_SPEND"
  | "ADTECH_NET_REV"
  | "ADTECH_TAKE_RATE"
  | "DAU"
  | "MAU"
  | "DAU_MAU"
  | "CASH_CONTENT_SPEND"
  | "CONTENT_AMORT"
  | "CONTENT_AMORT_PCT"
  | "CONTENT_CASH_TO_AMORT"
  | "GAMING_GAAP_REV"
  | "DEFERRED_REV_DELTA"
  | "GROSS_BOOKINGS"
  | "TOTAL_REV"
  | "GROSS_PROFIT"
  | "GROSS_MARGIN";

interface ClassifiedMediaRow {
  key: MediaKey;
  priority: number;
  isMonthlyChurn?: boolean;
  isAnnualizedLabel?: boolean;
  isGeneric?: boolean;
}

function classifyMediaRow(labelRaw: string): ClassifiedMediaRow | null {
  const l = labelRaw.trim().replace(/[\u2018\u2019]/g, "'").replace(/\s+/g, " ");
  if (!l || l.length > 140) return null;

  if (/\b(?:guidance|consensus|budget|forecast\s+range|target\s+range|note\s+\d|yoy\s+change|variance|delta\s+vs|bps\s+change)\b/i.test(l)) {
    return null;
  }

  const hasPctMarker = /\(\s*%\s*\)|%|\bpct\b/i.test(l);
  const isMonthlyChurn = /\bmonthly\b/i.test(l);
  const isAnnualizedLabel = /\bannual(?:ized)?\b/i.test(l);

  const lClean = l
    .replace(
      /\(\s*(?:(?:(?:US|HK|NZ|MX|C|A|R|S)\$|CN¥|[$€£¥₹₩]|USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|CAD|AUD|INR)\s*(?:in\s+(?:trillions?|billions?|millions?|thousands?|actual)|mm|[TBMK])?(?:\s*\/\s*[A-Za-z0-9_,-]+)?|in\s+(?:trillions?|billions?|millions?|thousands?|actual)|'?000s?|actual|exact|unscaled|%|x|subs?|subscribers?|members?|impressions?|clicks?|dau|mau)\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();

  const isTotal = /\b(?:total|consolidated|combined|global)\b/i.test(l);
  const isAdjusted = /\b(?:adjusted|non[- ]gaap|normalized|pro[- ]forma)\b/i.test(l);
  const prio = isAdjusted ? 1 : isTotal ? 3 : 2;
  const hasMoneyMarker = new RegExp(`\\(\\s*${CCY_TOK}|\\bin\\s+(?:trillions?|millions?|billions?|thousands?)\\b`, "i").test(l);

  // 1. Streaming Paid Subscribers Rollforward, Churn & ARM (RT65-07: exact Netflix 10-K labels; RT65-08: exclude Average Paid Subscribers from END_SUBS!)
  if (/\b(?:(?:monthly\s+|annual(?:ized)?\s+)?(?:(?:paid|paying)\s+)?(?:subscriber|member|membership|streaming)\s+churn(?:\s+rate)?|(?:subscriber|member)\s+attrition(?:\s+rate)?)\b/i.test(lClean) && !hasMoneyMarker) {
    return { key: "SUB_CHURN", priority: prio, isMonthlyChurn, isAnnualizedLabel };
  }
  if (
    /\b(?:beginning\s+(?:(?:paid|paying)\s+)?(?:subscribers?|memberships?|members?|streaming\s+subscribers?)|opening\s+(?:(?:paid|paying)\s+)?(?:subscribers?|memberships?|members?)|(?:paid|paying)\s+(?:subscribers?|memberships?|members?)(?:,?\s+beginning|\s+at\s+beginning\s+of\s+period))\b/i.test(
      lClean,
    ) &&
    !hasPctMarker
  ) {
    return { key: "BEG_SUBS", priority: prio };
  }
  if (/\b(?:gross\s+(?:(?:paid|paying)\s+)?(?:subscriber|member|membership)\s+additions?|gross\s+adds?|new\s+(?:(?:paid|paying)\s+)?(?:subscribers?|memberships?|members?)(?:\s+added)?)\b/i.test(lClean) && !hasPctMarker && !/\bnet\b/i.test(l)) {
    return { key: "GROSS_ADD_SUBS", priority: prio };
  }
  if (/\b(?:churned\s+(?:(?:paid|paying)\s+)?(?:subscribers?|memberships?|members?)|lost\s+(?:(?:paid|paying)\s+)?(?:subscribers?|memberships?|members?)|(?:subscribers?|memberships?|members?)\s+(?:churned|cancelled|canceled))\b/i.test(lClean) && !hasPctMarker && !/\brate\b/i.test(l)) {
    return { key: "CHURNED_SUBS", priority: prio };
  }
  if (/\b(?:net\s+(?:(?:paid|paying)\s+)?(?:subscriber|member|membership)\s+additions?|(?:paid|paying)\s+net\s+additions?|net\s+(?:paid|paying)\s+adds?|net\s+subscriber\s+adds?)\b/i.test(lClean) && !hasPctMarker) {
    return { key: "NET_ADD_SUBS", priority: prio };
  }
  if (
    /\b(?:ending\s+(?:(?:paid|paying)\s+)?(?:subscribers?|memberships?|members?|streaming\s+subscribers?)|closing\s+(?:(?:paid|paying)\s+)?(?:subscribers?|memberships?|members?)|(?:paid|paying)\s+(?:subscribers?|memberships?|members?)(?:,?\s+ending|\s+at\s+end\s+of\s+period)|total\s+(?:paid|paying)\s+(?:subscribers?|memberships?|members?)|(?:paid|paying)\s+(?:streaming\s+)?(?:subscribers?|memberships?))\b/i.test(
      lClean,
    ) &&
    !hasPctMarker &&
    !/\b(?:beginning|opening|average|avg\.?|gross|net|churn|lost|additions?|adds?|revenue|arm|arpu)\b/i.test(l)
  ) {
    return { key: "END_SUBS", priority: /\b(?:ending|closing|at\s+end\s+of\s+period)\b/i.test(l) ? prio + 1 : prio };
  }
  if (
    /\b(?:(?:monthly\s+)?(?:streaming\s+)?(?:arm|average\s+revenue\s+per\s+(?:paying\s+)?membership)|monthly\s+(?:streaming\s+)?arpu|streaming\s+arpu|subscription\s+arpu|average\s+(?:monthly\s+)?revenue\s+per\s+(?:(?:paid|paying)\s+)?(?:subscriber|member|membership|user))\b/i.test(
      lClean,
    ) &&
    !hasPctMarker
  ) {
    return { key: "MONTHLY_ARM", priority: prio };
  }
  if (/\b(?:(?:streaming|subscription|membership)\s+revenues?|paid\s+streaming\s+revenues?|premium\s+subscription\s+revenues?)\b/i.test(lClean) && !hasPctMarker && !/\b(?:per\s+|arm|arpu|cost(?:\s+of)?|margin|amort)\b/i.test(l)) {
    return { key: "SUB_REV", priority: prio };
  }

  // 2. Digital Advertising: Impressions, eCPM, Clicks, CTR, CPC, Ad Revenue & AdTech Take Rate
  if (/\b(?:click[- ]?through\s+rate|\bctr\b|ad\s+ctr)\b/i.test(lClean) && !hasMoneyMarker) {
    return { key: "CTR", priority: prio };
  }
  if (/\b(?:effective\s+cpm|\becpm\b|average\s+cpm|\bcpm\b|cost\s+per\s+(?:thousand|1,?000)\s+impressions?|revenue\s+per\s+(?:thousand|1,?000)\s+impressions?|\brpm\b)\b/i.test(lClean) && !hasPctMarker) {
    return { key: "ECPM", priority: prio };
  }
  if (/\b(?:(?:average\s+)?cost\s+per\s+click|\bcpc\b|effective\s+cpc|\becpc\b|revenue\s+per\s+click)\b/i.test(lClean) && !hasPctMarker) {
    return { key: "CPC", priority: prio };
  }
  if (/\b(?:(?:total\s+)?(?:ad|advertising|monetizable)\s+impressions?|impressions?\s+delivered|impressions?\s+served)\b/i.test(lClean) && !hasPctMarker && !/\b(?:cpm|ecpm|per\s+|revenue|cost)\b/i.test(l)) {
    return { key: "AD_IMPRESSIONS", priority: prio };
  }
  if (/\b(?:(?:total\s+)?(?:ad|advertising|paid)\s+clicks?|billable\s+clicks?|clicks?\s+delivered)\b/i.test(lClean) && !hasPctMarker && !/\b(?:rate|ctr|cpc|cost\s+per|per\s+click|revenue)\b/i.test(l)) {
    return { key: "AD_CLICKS", priority: prio };
  }
  if (/\b(?:adtech\s+take\s+rate|media\s+take\s+rate|platform\s+take\s+rate|dsp\s+take\s+rate|ssp\s+take\s+rate|advertising\s+take\s+rate)\b/i.test(lClean) && !hasMoneyMarker) {
    return { key: "ADTECH_TAKE_RATE", priority: prio };
  }
  if (/\b(?:gross\s+(?:media|advertising|ad)\s+spend|gross\s+spend\s+on\s+platform|total\s+gross\s+media\s+spend)\b/i.test(lClean) && !hasPctMarker) {
    return { key: "GROSS_MEDIA_SPEND", priority: prio };
  }
  if (/\b(?:adtech\s+(?:net\s+)?revenues?|platform\s+net\s+revenues?|dsp\s+(?:net\s+)?revenues?|ssp\s+(?:net\s+)?revenues?)\b/i.test(lClean) && !hasPctMarker && !/\b(?:take\s+rate|margin|cost(?:\s+of)?)\b/i.test(l)) {
    return { key: "ADTECH_NET_REV", priority: prio };
  }
  if (/\b(?:(?:digital\s+|performance\s+|display\s+|video\s+)?(?:advertising|ad)\s+revenues?|ad[- ]supported\s+revenues?)\b/i.test(lClean) && !hasPctMarker && !/\b(?:per\s+|cpm|cpc|spend|margin|cost(?:\s+of)?|take\s+rate)\b/i.test(l)) {
    return { key: "AD_REV", priority: prio };
  }

  // 3. Platform Engagement: DAU, MAU, DAU/MAU Stickiness
  if (/\b(?:dau\s*\/\s*mau(?:\s+ratio|\s+stickiness)?|user\s+stickiness(?:\s+ratio)?|engagement\s+stickiness|dau\s+to\s+mau)\b/i.test(lClean) && !hasMoneyMarker) {
    return { key: "DAU_MAU", priority: prio };
  }
  if (/\b(?:daily\s+active\s+users?|\bdau\b|average\s+daus?)\b/i.test(lClean) && !hasPctMarker && !/\b(?:mau|ratio|stickiness|arpdau|revenue|per\s+)\b/i.test(l)) {
    return { key: "DAU", priority: prio };
  }
  if (/\b(?:monthly\s+active\s+users?|\bmau\b|average\s+maus?)\b/i.test(lClean) && !hasPctMarker && !/\b(?:dau|ratio|stickiness|arpu|revenue|per\s+)\b/i.test(l)) {
    return { key: "MAU", priority: prio };
  }

  // 4. ASC 926 Content Economics: Cash Content Spend, Content Amortization, Amort %, Cash-to-Amort Ratio (RT65-08!)
  if (/\b(?:content\s+cash[- ]to[- ]amort(?:ization)?(?:\s+ratio)?|cash\s+content\s+(?:spend\s+)?to\s+amort(?:ization)?(?:\s+ratio)?|content\s+spend\s*\/\s*amort(?:ization)?)\b/i.test(lClean) && !hasPctMarker) {
    return { key: "CONTENT_CASH_TO_AMORT", priority: prio };
  }
  if (
    (/\bcontent\s+amort(?:ization)?\b/i.test(lClean) &&
      (hasPctMarker || /\b(?:pct|intensity|ratio|share)\b/i.test(lClean) || /\/\s*(?:total\s+|streaming\s+)?revenues?\b/i.test(lClean))) ||
    (/\bamortization\s+of\s+(?:streaming\s+)?content\b/i.test(lClean) && (hasPctMarker || /\/\s*(?:total\s+|streaming\s+)?revenues?\b/i.test(lClean)))
  ) {
    if (!hasMoneyMarker) return { key: "CONTENT_AMORT_PCT", priority: prio };
  }
  if (/\b(?:cash\s+content\s+(?:spend|outlay|additions?|expenditures?)|additions?\s+to\s+content\s+assets?|content\s+cash\s+spend)\b/i.test(lClean) && !hasPctMarker && !/\b(?:ratio|to\s+amort)\b/i.test(l)) {
    return { key: "CASH_CONTENT_SPEND", priority: prio };
  }
  if (/\b(?:content\s+amort(?:ization)?|amortization\s+of\s+(?:streaming\s+)?content\s+assets?|programming\s+and\s+content\s+amortization)\b/i.test(lClean) && !hasPctMarker && !/\b(?:ratio|cash[- ]to|intensity|as\s+%)\b/i.test(l) && !/\//.test(lClean)) {
    return { key: "CONTENT_AMORT", priority: prio };
  }

  // 5. Gaming Bookings & Deferred Revenue Bridge (Roblox / EA / Take-Two) (RT65-08: reject Cost of Gaming Revenue!)
  if (/\b(?:(?:gross\s+|total\s+|net\s+)?gaming\s+bookings?|gross\s+bookings?)\b/i.test(lClean) && !hasPctMarker && !/\b(?:per\s+|growth|yoy)\b/i.test(l)) {
    return { key: "GROSS_BOOKINGS", priority: prio };
  }
  if (/\b(?:change\s+in\s+deferred\s+(?:gaming\s+)?revenues?|deferred\s+revenue\s+(?:change|delta|adjustment|net\s+change)|net\s+deferral\s+of\s+revenues?)\b/i.test(lClean) && !hasPctMarker) {
    return { key: "DEFERRED_REV_DELTA", priority: prio };
  }
  if (/\b(?:gaap\s+(?:gaming\s+)?revenues?|gaming\s+revenues?|interactive\s+entertainment\s+revenues?)\b/i.test(lClean) && !hasPctMarker && !/\b(?:cost(?:\s+of)?|deferred|bookings|margin)\b/i.test(l)) {
    return { key: "GAMING_GAAP_REV", priority: prio };
  }

  // 6. Total Revenue, Gross Profit & Gross Margin (RT65-08: reject Cost of Total Revenue!)
  if (/\b(?:(?:media|streaming|adtech|gaming|consolidated|total)?\s*gross\s+margin)\b/i.test(lClean) && !hasMoneyMarker) {
    const isGeneric = !/\b(?:media|streaming|adtech|gaming|advertising|content)\b/i.test(l);
    return { key: "GROSS_MARGIN", priority: isGeneric ? Math.max(1, prio - 1) : prio + 1, isGeneric };
  }
  if (/\b(?:(?:media|streaming|adtech|gaming|consolidated|total)?\s*gross\s+profit)\b/i.test(lClean) && !hasPctMarker && !/\bmargin\b/i.test(l)) {
    const isGeneric = !/\b(?:media|streaming|adtech|gaming|advertising|content)\b/i.test(l);
    return { key: "GROSS_PROFIT", priority: isGeneric ? Math.max(1, prio - 1) : prio + 1, isGeneric };
  }
  if (
    (/\b(?:(?:total|consolidated|media|platform)\s+revenues?|total\s+net\s+revenues?)\b/i.test(lClean) || /^revenues?$/i.test(lClean)) &&
    !hasPctMarker &&
    !/\b(?:cost(?:\s+of)?|streaming|subscription|advertising|ad|gaming|deferred|per\s+|margin)\b/i.test(l)
  ) {
    return { key: "TOTAL_REV", priority: /^revenues?$/i.test(lClean) ? 1 : prio, isGeneric: true };
  }

  return null;
}

const PCT_KEYS = new Set<MediaKey>([
  "SUB_CHURN",
  "CTR",
  "ADTECH_TAKE_RATE",
  "DAU_MAU",
  "CONTENT_AMORT_PCT",
  "GROSS_MARGIN",
]);

const MONEY_KEYS = new Set<MediaKey>([
  "SUB_REV",
  "AD_REV",
  "GROSS_MEDIA_SPEND",
  "ADTECH_NET_REV",
  "CASH_CONTENT_SPEND",
  "CONTENT_AMORT",
  "GAMING_GAAP_REV",
  "DEFERRED_REV_DELTA",
  "GROSS_BOOKINGS",
  "TOTAL_REV",
  "GROSS_PROFIT",
]);

const SUB_COUNT_KEYS = new Set<MediaKey>(["BEG_SUBS", "GROSS_ADD_SUBS", "CHURNED_SUBS", "NET_ADD_SUBS", "END_SUBS", "DAU", "MAU"]);
const IMP_KEYS = new Set<MediaKey>(["AD_IMPRESSIONS"]);
const CLICK_KEYS = new Set<MediaKey>(["AD_CLICKS"]);
const RATE_KEYS = new Set<MediaKey>(["MONTHLY_ARM", "ECPM", "CPC"]);
const MULT_KEYS = new Set<MediaKey>(["CONTENT_CASH_TO_AMORT"]);

const CORE_MEDIA_KEYS = new Set<MediaKey>([
  "BEG_SUBS",
  "GROSS_ADD_SUBS",
  "CHURNED_SUBS",
  "NET_ADD_SUBS",
  "END_SUBS",
  "SUB_CHURN",
  "MONTHLY_ARM",
  "SUB_REV",
  "AD_IMPRESSIONS",
  "ECPM",
  "AD_CLICKS",
  "CTR",
  "CPC",
  "AD_REV",
  "GROSS_MEDIA_SPEND",
  "ADTECH_NET_REV",
  "ADTECH_TAKE_RATE",
  "DAU",
  "MAU",
  "DAU_MAU",
  "CASH_CONTENT_SPEND",
  "CONTENT_AMORT",
  "CONTENT_AMORT_PCT",
  "CONTENT_CASH_TO_AMORT",
  "GAMING_GAAP_REV",
  "GROSS_BOOKINGS",
]);

interface ExtractedRow {
  row: number;
  label: string;
  classified: ClassifiedMediaRow;
  sectionMoneyScale?: number;
  sectionSubScale?: number;
  sectionImpScale?: number;
  sectionClickScale?: number;
  sectionCcy?: string;
}

function getRowString(sheet: XlsxSheetModel, row: number, col: number): string {
  const cell = sheet.cells.get(`${colToLetter(col)}${row}`);
  const v = cellEffectiveValue(cell);
  if (v === undefined || v === null) return "";
  return String(v).trim();
}

function isNonMediaSheet(sheetName: string, bannerText: string, rows: ExtractedRow[]): boolean {
  const coreRows = rows.filter((r) => CORE_MEDIA_KEYS.has(r.classified.key) && !r.classified.isGeneric);
  if (coreRows.length === 0) return true;

  const combined = `${sheetName} ${bannerText}`;
  // RT65-06: Strict rejection of Telecom/Wireless, B2B SaaS, Bank, Retail/E-Commerce, etc. unless unmistakable media/streaming/adtech/gaming anchors exist!
  const isOtherSectorBanner =
    /\b(?:telecom|wireless|mobile\s+carrier|postpaid|prepaid|cell\s+tower|broadband|fiber\s+isp|cable\s+mso|b2b\s+saas|enterprise\s+saas|arr\s+waterfall|ndr\b|net\s+dollar\s+retention|bank(?:ing)?|basel\s+iii|commercial\s+bank|retail|e[- ]?commerce|marketplace|reit|airline|aviation|pharma|biotech|semiconductor|wafer|defense\s+contractor|maritime|railroad|payments|merchant\s+acquiring)\b/i.test(
      combined,
    );
  const unmistakableMediaAnchor = rows.some((r) =>
    [
      "MONTHLY_ARM",
      "AD_IMPRESSIONS",
      "ECPM",
      "AD_CLICKS",
      "CTR",
      "CPC",
      "GROSS_MEDIA_SPEND",
      "ADTECH_NET_REV",
      "ADTECH_TAKE_RATE",
      "DAU",
      "MAU",
      "DAU_MAU",
      "CASH_CONTENT_SPEND",
      "CONTENT_AMORT",
      "CONTENT_AMORT_PCT",
      "CONTENT_CASH_TO_AMORT",
      "GAMING_GAAP_REV",
    ].includes(r.classified.key),
  );
  if (isOtherSectorBanner && !unmistakableMediaAnchor) return true;

  return false;
}

export function runMediaAdtechAudit(
  input: {
    pdfModel?: PdfExtractionResult;
    xlsxModel?: XlsxWorkbookModel;
  },
  opts?: MediaAuditOptions,
): MediaAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "Workbook";
  const warnings: string[] = [];
  const checks: MediaAuditCheck[] = [];
  const schedule: MediaPeriodSchedule[] = [];
  let checkSeq = 0;

  const addWarning = (w: string) => {
    if (!warnings.includes(w)) warnings.push(w);
  };

  if (!input.xlsxModel) {
    return {
      sourceName,
      currency: opts?.currency ? opts.currency.trim().toUpperCase() : "USD",
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: {
        standardLabel: "ASC 926 / ASC 606 Media, Streaming, Gaming & Digital Advertising Economics",
        periodCount: 0,
      },
      schedule: [],
      checks: [],
      warnings,
    };
  }

  const currencyOverride = opts?.currency ? opts.currency.trim().toUpperCase() : undefined;
  let workbookCurrency = currencyOverride ?? "USD";
  let currencyDetected = Boolean(currencyOverride);
  const userMat = opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0 ? opts.materiality : undefined;

  for (const sheet of input.xlsxModel.sheets) {
    if (sheet.name.startsWith("_Crossfoot_")) continue;

    // 1. Scan banner (ONLY before headerRow + headerRow label column!)
    let bannerText = sheet.name;
    let sheetCcy: string | undefined = currencyOverride;
    let sheetMoneyScale: number | undefined;
    let sheetSubScale: number | undefined;
    let sheetImpScale: number | undefined;
    let sheetClickScale: number | undefined;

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
        if (isPeriodHeader(s)) rowPeriodCols.push({ col: c, label: s });
      }
      if (r <= 6 && headerRow === -1 && rowPeriodCols.length === 0) {
        bannerText += " " + rowText;
        if (!sheetCcy) sheetCcy = inferCurrencyFromText(rowText);
        if (sheetMoneyScale === undefined) sheetMoneyScale = inferMoneyScaleFromText(rowText);
        if (sheetSubScale === undefined) sheetSubScale = inferSubScaleFromText(rowText);
        if (sheetImpScale === undefined) sheetImpScale = inferImpressionScaleFromText(rowText);
        if (sheetClickScale === undefined) sheetClickScale = inferClickScaleFromText(rowText);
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
        if (headerLabelText) {
          bannerText += " " + headerLabelText;
          if (!sheetCcy) sheetCcy = inferCurrencyFromText(headerLabelText);
          if (sheetMoneyScale === undefined) sheetMoneyScale = inferMoneyScaleFromText(headerLabelText);
          if (sheetSubScale === undefined) sheetSubScale = inferSubScaleFromText(headerLabelText);
          if (sheetImpScale === undefined) sheetImpScale = inferImpressionScaleFromText(headerLabelText);
          if (sheetClickScale === undefined) sheetClickScale = inferClickScaleFromText(headerLabelText);
        }
        break;
      }
    }

    if (headerRow === -1 || periodCols.length === 0) continue;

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
    const baseSubScale = sheetSubScale ?? 1;
    const baseImpScale = sheetImpScale ?? 1;
    const baseClickScale = sheetClickScale ?? 1;

    // 2. Scan rows & preserve active section scales
    const extractedRows: ExtractedRow[] = [];
    let curMoneyScale = baseMoneyScale;
    let curSubScale = baseSubScale;
    let curImpScale = baseImpScale;
    let curClickScale = baseClickScale;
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
        const subMoney = inferMoneyScaleFromText(label);
        const subSub = inferSubScaleFromText(label);
        const subImp = inferImpressionScaleFromText(label);
        const subClk = inferClickScaleFromText(label);
        const subCcy = inferCurrencyFromText(label);
        if (subMoney !== undefined) curMoneyScale = subMoney;
        if (subSub !== undefined) curSubScale = subSub;
        if (subImp !== undefined) curImpScale = subImp;
        if (subClk !== undefined) curClickScale = subClk;
        if (subCcy) curSectionCcy = subCcy;
        continue;
      }

      const classified = classifyMediaRow(label);
      if (!classified) continue;

      extractedRows.push({
        row: r,
        label,
        classified,
        sectionMoneyScale: curMoneyScale,
        sectionSubScale: curSubScale,
        sectionImpScale: curImpScale,
        sectionClickScale: curClickScale,
        sectionCcy: curSectionCcy,
      });
    }

    if (isNonMediaSheet(sheet.name, bannerText, extractedRows)) continue;

    // RT65-10: When banner & numFmt have no currency, scan extracted row labels for consensus currency!
    let finalSheetCcy = resolvedSheetCcy;
    if (!sheetCcy) {
      const ccyCounts = new Map<string, number>();
      for (const er of extractedRows) {
        if (!MONEY_KEYS.has(er.classified.key) && !RATE_KEYS.has(er.classified.key)) continue;
        const lc = inferCurrencyFromText(er.label);
        if (lc) ccyCounts.set(lc, (ccyCounts.get(lc) ?? 0) + 1);
      }
      if (ccyCounts.size === 1) {
        const onlyCcy = [...ccyCounts.keys()][0]!;
        sheetCcy = onlyCcy;
        finalSheetCcy = onlyCcy;
        for (const er of extractedRows) {
          if (er.sectionCcy === "USD") er.sectionCcy = onlyCcy;
        }
      }
    }

    if (!currencyDetected && sheetCcy) {
      workbookCurrency = sheetCcy;
      currencyDetected = true;
    }

    // 3. Majority-vote whole-percent detection (RT65-11: exclude CONTENT_AMORT_PCT in (1, 3] from poisoning decimal sheets!)
    let sheetWholePctVotes = 0;
    let sheetDecPctVotes = 0;
    const colWholePctVotes = new Map<number, number>();
    const colDecPctVotes = new Map<number, number>();
    const SMALL_PCT_KEYS = new Set<MediaKey>(["SUB_CHURN", "CTR"]);
    for (const pc of periodCols) {
      let cw = 0;
      let cd = 0;
      let hasGt1 = false;
      for (const er of extractedRows) {
        if (!PCT_KEYS.has(er.classified.key)) continue;
        const cell = sheet.cells.get(`${colToLetter(pc.col)}${er.row}`);
        if (!cell || cellHasRealPercentFmt(cell)) continue;
        const parsed = parseNumericWithCurrency(cell);
        if (parsed.value === undefined || parsed.hadPercentSign) continue;
        const av = Math.abs(parsed.value);
        if (er.classified.key === "CONTENT_AMORT_PCT" && av > 1 && av <= 3) continue;
        if (av > 1 && av <= 100) hasGt1 = true;
      }
      for (const er of extractedRows) {
        if (!PCT_KEYS.has(er.classified.key)) continue;
        const cell = sheet.cells.get(`${colToLetter(pc.col)}${er.row}`);
        if (!cell || cellHasRealPercentFmt(cell)) continue;
        const parsed = parseNumericWithCurrency(cell);
        if (parsed.value === undefined || parsed.hadPercentSign) continue;
        const av = Math.abs(parsed.value);
        if (er.classified.key === "CONTENT_AMORT_PCT" && av > 1 && av <= 3) continue;
        if (av > 1 && av <= 100) {
          cw += 3;
          sheetWholePctVotes += 3;
        } else if (av > 0 && av <= 1) {
          const w = hasGt1 && SMALL_PCT_KEYS.has(er.classified.key) ? 0 : 1;
          cd += w;
          sheetDecPctVotes += w;
        }
      }
      colWholePctVotes.set(pc.col, cw);
      colDecPctVotes.set(pc.col, cd);
    }

    const sortedPeriodCols = [...periodCols].sort(
      (a, b) => periodChronoKey(a.label, a.col) - periodChronoKey(b.label, b.col),
    );
    const sheetSchedules: MediaPeriodSchedule[] = [];

    for (const pc of sortedPeriodCols) {
      const cw = colWholePctVotes.get(pc.col) ?? 0;
      const cd = colDecPctVotes.get(pc.col) ?? 0;
      const colUsesWholePct = cw + cd > 0 ? cw > cd : sheetWholePctVotes > sheetDecPctVotes;
      const pInfo = parsePeriodInfo(pc.label);
      const monthsInPeriod = pInfo.months;

      interface ValEntry {
        value: number;
        ref: MediaCellRef;
        priority: number;
        isMonthlyChurn?: boolean;
        isAnnualizedLabel?: boolean;
        localScale: number;
        rowCcy: string;
        crossCcyBlocked?: boolean;
      }

      const vals = new Map<MediaKey, ValEntry>();
      const erroredKeys = new Map<MediaKey, { code: string; ref: MediaCellRef }>();

      for (const er of extractedRows) {
        const addr = `${colToLetter(pc.col)}${er.row}`;
        const cell = sheet.cells.get(addr);
        const ref: MediaCellRef = { sheet: sheet.name, address: addr, label: er.label };
        const errCode = cellErrorCode(cell);
        if (errCode) {
          if (!erroredKeys.has(er.classified.key)) erroredKeys.set(er.classified.key, { code: errCode, ref });
          continue;
        }
        const parsed = parseNumericWithCurrency(cell);
        if (parsed.value === undefined) continue;

        const key = er.classified.key;
        const rowCcy = parsed.explicitCcy ?? inferCurrencyFromText(er.label) ?? inferCurrencyFromNumFmt(cell?.numFmt) ?? er.sectionCcy ?? finalSheetCcy;
        let crossCcyBlocked = false;
        if ((MONEY_KEYS.has(key) || RATE_KEYS.has(key)) && rowCcy !== finalSheetCcy) {
          crossCcyBlocked = true;
          addWarning(`${sheet.name}!${addr} (${er.label}) specifies currency ${rowCcy} vs sheet currency ${finalSheetCcy}; cross-currency proof halted.`);
        }

        let value = parsed.value;
        let localScale = er.sectionMoneyScale ?? baseMoneyScale;

        if (PCT_KEYS.has(key)) {
          const hasFmtPct = cellHasRealPercentFmt(cell);
          if (parsed.hadPercentSign) value = parsed.value / 100;
          else if (hasFmtPct) value = parsed.value;
          else if (colUsesWholePct) value = parsed.value / 100;
          localScale = 1;
        } else if (MONEY_KEYS.has(key)) {
          const rowSc = inferRowMoneyScale(er.label);
          const sc = parsed.hasInlineSuffix ? 1 : (rowSc ?? er.sectionMoneyScale ?? baseMoneyScale);
          value = parsed.value * sc;
          localScale = sc;
        } else if (SUB_COUNT_KEYS.has(key)) {
          const rowSc = inferRowCountScale(er.label);
          const sc = parsed.hasInlineSuffix ? 1 : (rowSc ?? er.sectionSubScale ?? baseSubScale);
          value = parsed.value * sc;
          localScale = sc;
        } else if (IMP_KEYS.has(key)) {
          const rowSc = inferRowCountScale(er.label);
          const sc = parsed.hasInlineSuffix ? 1 : (rowSc ?? er.sectionImpScale ?? baseImpScale);
          value = parsed.value * sc;
          localScale = sc;
        } else if (CLICK_KEYS.has(key)) {
          const rowSc = inferRowCountScale(er.label);
          const sc = parsed.hasInlineSuffix ? 1 : (rowSc ?? er.sectionClickScale ?? baseClickScale);
          value = parsed.value * sc;
          localScale = sc;
        } else if (RATE_KEYS.has(key) || MULT_KEYS.has(key)) {
          value = parsed.value;
          localScale = 1;
        }

        const existing = vals.get(key);
        if (!existing || er.classified.priority > existing.priority) {
          vals.set(key, {
            value,
            ref,
            priority: er.classified.priority,
            isMonthlyChurn: er.classified.isMonthlyChurn,
            isAnnualizedLabel: er.classified.isAnnualizedLabel,
            localScale,
            rowCcy,
            crossCcyBlocked,
          });
        }
      }

      for (const [ek, info] of erroredKeys.entries()) {
        checkSeq++;
        checks.push({
          id: `MED-${checkSeq}`,
          sheet: sheet.name,
          period: pc.label,
          periodColIdx: pc.col,
          currency: resolvedSheetCcy,
          accountKey: `MEDIA_ERR_${ek}`,
          label: `Formula Error in ${info.ref.label ?? ek} (${pc.label})`,
          expected: "Finite Value",
          actual: info.code,
          unit: "CURRENCY",
          status: "FAIL",
          detail: `${info.ref.sheet}!${info.ref.address} (${info.ref.label ?? ek}) evaluated to Excel error ${info.code}.`,
          refs: [info.ref],
        });
      }

      const localMoneyTol = (...entries: Array<ValEntry | undefined>): number => {
        if (userMat !== undefined) return Math.max(userMat, 1e-6);
        let maxSc = 1;
        for (const e of entries) if (e && e.localScale > maxSc) maxSc = e.localScale;
        return Math.max(0.015 * maxSc, 1e-2);
      };
      const moneyTol = userMat !== undefined ? Math.max(userMat, 1e-6) : Math.max(0.015 * baseMoneyScale, 1e-2);
      const pctTol = userMat === 0 ? 1e-4 : 0.0025;
      const subTol = userMat === 0 ? 0.5 : Math.max(1, 0.005 * baseSubScale);

      const getVal = (k: MediaKey): ValEntry | undefined => {
        if (erroredKeys.has(k)) return undefined;
        const v = vals.get(k);
        if (!v || v.crossCcyBlocked) return undefined;
        return v;
      };

      const begSubsE = getVal("BEG_SUBS");
      const grossAddE = getVal("GROSS_ADD_SUBS");
      const churnSubsE = getVal("CHURNED_SUBS");
      const netAddE = getVal("NET_ADD_SUBS");
      const endSubsE = getVal("END_SUBS");
      const subChurnE = getVal("SUB_CHURN");
      const armE = getVal("MONTHLY_ARM");
      const subRevE = getVal("SUB_REV");
      const impE = getVal("AD_IMPRESSIONS");
      const ecpmE = getVal("ECPM");
      const clicksE = getVal("AD_CLICKS");
      const ctrE = getVal("CTR");
      const cpcE = getVal("CPC");
      const adRevE = getVal("AD_REV");
      const grossSpendE = getVal("GROSS_MEDIA_SPEND");
      const adtechNetE = getVal("ADTECH_NET_REV");
      const adtechTrE = getVal("ADTECH_TAKE_RATE");
      const dauE = getVal("DAU");
      const mauE = getVal("MAU");
      const dauMauE = getVal("DAU_MAU");
      const cashContentE = getVal("CASH_CONTENT_SPEND");
      const contentAmortE = getVal("CONTENT_AMORT");
      const contentAmortPctE = getVal("CONTENT_AMORT_PCT");
      const cashToAmortE = getVal("CONTENT_CASH_TO_AMORT");
      const gamingRevE = getVal("GAMING_GAAP_REV");
      const defRevDeltaE = getVal("DEFERRED_REV_DELTA");
      const bookingsE = getVal("GROSS_BOOKINGS");
      const totalRevE = getVal("TOTAL_REV");
      const gpE = getVal("GROSS_PROFIT");
      const gmE = getVal("GROSS_MARGIN");

      const sched: MediaPeriodSchedule = {
        sheet: sheet.name,
        period: pc.label,
        periodColIdx: pc.col,
        currency: finalSheetCcy,
        monthsInPeriod,
        begSubs: begSubsE?.value,
        grossAddSubs: grossAddE?.value,
        churnedSubs: churnSubsE?.value,
        netAddSubs: netAddE?.value,
        endSubs: endSubsE?.value,
        subChurnPct: subChurnE?.value,
        isMonthlyChurn: subChurnE?.isMonthlyChurn,
        isAnnualizedChurn: subChurnE?.isAnnualizedLabel,
        monthlyArm: armE?.value,
        subRevenue: subRevE?.value,
        adImpressions: impE?.value,
        ecpm: ecpmE?.value,
        adClicks: clicksE?.value,
        ctrPct: ctrE?.value,
        cpc: cpcE?.value,
        adRevenue: adRevE?.value,
        grossMediaSpend: grossSpendE?.value,
        adtechNetRev: adtechNetE?.value,
        adtechTakeRatePct: adtechTrE?.value,
        dau: dauE?.value,
        mau: mauE?.value,
        dauMauPct: dauMauE?.value,
        cashContentSpend: cashContentE?.value,
        contentAmort: contentAmortE?.value,
        contentAmortPct: contentAmortPctE?.value,
        contentCashToAmort: cashToAmortE?.value,
        gamingGaapRev: gamingRevE?.value,
        deferredRevDelta: defRevDeltaE?.value,
        grossBookings: bookingsE?.value,
        totalRevenue: totalRevE?.value,
        grossProfit: gpE?.value,
        grossMarginPct: gmE?.value,
        moneyTol,
        begSubsRefAddr: begSubsE?.ref.address,
        endSubsRefAddr: endSubsE?.ref.address,
        subRevRefAddr: subRevE?.ref.address,
        adRevRefAddr: adRevE?.ref.address,
      };

      const pushCheck = (
        accountKey: string,
        label: string,
        expected: number | string,
        actual: number | string,
        unit: MediaCheckUnit,
        status: MediaCheckStatus,
        detail: string,
        refs: MediaCellRef[],
        variance?: number,
      ) => {
        checkSeq++;
        checks.push({
          id: `MED-${checkSeq}`,
          sheet: sheet.name,
          period: pc.label,
          periodColIdx: pc.col,
          currency: finalSheetCcy,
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
      let begSubInvalid = false;
      let grossAddInvalid = false;
      let endSubInvalid = false;
      if (begSubsE && begSubsE.value < 0) {
        begSubInvalid = true;
        pushCheck("MEDIA_BEG_SUBS_DOMAIN_ERR", `Negative Beginning Paid Subscribers (${pc.label})`, ">= 0", begSubsE.value, "COUNT", "FAIL", `Beginning Subscribers (${formatCount(begSubsE.value)}) cannot be negative.`, [begSubsE.ref]);
      }
      if (grossAddE && grossAddE.value < 0) {
        grossAddInvalid = true;
        pushCheck("MEDIA_GROSS_ADDS_DOMAIN_ERR", `Negative Gross Subscriber Additions (${pc.label})`, ">= 0", grossAddE.value, "COUNT", "FAIL", `Gross Additions (${formatCount(grossAddE.value)}) cannot be negative.`, [grossAddE.ref]);
      }
      if (endSubsE && endSubsE.value < 0) {
        endSubInvalid = true;
        pushCheck("MEDIA_END_SUBS_DOMAIN_ERR", `Negative Ending Paid Subscribers (${pc.label})`, ">= 0", endSubsE.value, "COUNT", "FAIL", `Ending Subscribers (${formatCount(endSubsE.value)}) cannot be negative.`, [endSubsE.ref]);
      }
      if (subChurnE && (subChurnE.value < 0 || subChurnE.value > 1 + 1e-6)) {
        pushCheck("MEDIA_SUB_CHURN_DOMAIN_ERR", `Subscriber Churn Rate Out of Bounds (${pc.label})`, "0.00% .. 100.00%", subChurnE.value, "PERCENT", "FAIL", `Subscriber Churn Rate (${(subChurnE.value * 100).toFixed(2)}%) must be between 0% and 100%.`, [subChurnE.ref]);
      }
      if (armE && armE.value < 0) {
        pushCheck("MEDIA_ARM_DOMAIN_ERR", `Negative Monthly ARM/ARPU (${pc.label})`, ">= 0", armE.value, "RATE_UNIT", "FAIL", `Monthly ARM (${formatMediaMoney(armE.value, resolvedSheetCcy)}) cannot be negative.`, [armE.ref]);
      }
      if (impE && impE.value < 0) {
        pushCheck("MEDIA_IMP_DOMAIN_ERR", `Negative Ad Impressions (${pc.label})`, ">= 0", impE.value, "COUNT", "FAIL", `Ad Impressions (${formatCount(impE.value)}) cannot be negative.`, [impE.ref]);
      }
      if (ecpmE && ecpmE.value < 0) {
        pushCheck("MEDIA_ECPM_DOMAIN_ERR", `Negative eCPM (${pc.label})`, ">= 0", ecpmE.value, "RATE_UNIT", "FAIL", `Effective CPM (${formatMediaMoney(ecpmE.value, resolvedSheetCcy)}) cannot be negative.`, [ecpmE.ref]);
      }
      if (clicksE && clicksE.value < 0) {
        pushCheck("MEDIA_CLICKS_DOMAIN_ERR", `Negative Ad Clicks (${pc.label})`, ">= 0", clicksE.value, "COUNT", "FAIL", `Ad Clicks (${formatCount(clicksE.value)}) cannot be negative.`, [clicksE.ref]);
      }
      if (clicksE && impE && impE.value > 0 && clicksE.value > impE.value) {
        pushCheck("MEDIA_CLICKS_EXCEED_IMP_ERR", `Ad Clicks Exceed Ad Impressions (${pc.label})`, `<= ${formatCount(impE.value)}`, clicksE.value, "COUNT", "FAIL", `Ad Clicks (${formatCount(clicksE.value)}) exceed Ad Impressions (${formatCount(impE.value)}).`, [clicksE.ref, impE.ref]);
      }
      if (ctrE && (ctrE.value < 0 || ctrE.value > 1 + 1e-6)) {
        pushCheck("MEDIA_CTR_DOMAIN_ERR", `Click-Through Rate Out of Bounds (${pc.label})`, "0.00% .. 100.00%", ctrE.value, "PERCENT", "FAIL", `CTR (${(ctrE.value * 100).toFixed(2)}%) must be between 0% and 100%.`, [ctrE.ref]);
      }
      if (adtechTrE && (adtechTrE.value < 0 || adtechTrE.value > 1 + 1e-6)) {
        pushCheck("MEDIA_ADTECH_TAKE_DOMAIN_ERR", `AdTech Take Rate Out of Bounds (${pc.label})`, "0.00% .. 100.00%", adtechTrE.value, "PERCENT", "FAIL", `AdTech Take Rate (${(adtechTrE.value * 100).toFixed(2)}%) must be between 0% and 100%.`, [adtechTrE.ref]);
      }
      let dauMauDomainInvalid = false;
      if (dauE && dauE.value < 0) {
        dauMauDomainInvalid = true;
        pushCheck("MEDIA_DAU_DOMAIN_ERR", `Negative DAU (${pc.label})`, ">= 0", dauE.value, "COUNT", "FAIL", `DAU (${formatCount(dauE.value)}) cannot be negative.`, [dauE.ref]);
      }
      if (mauE && mauE.value < 0) {
        dauMauDomainInvalid = true;
        pushCheck("MEDIA_MAU_DOMAIN_ERR", `Negative MAU (${pc.label})`, ">= 0", mauE.value, "COUNT", "FAIL", `MAU (${formatCount(mauE.value)}) cannot be negative.`, [mauE.ref]);
      }
      if (dauE && mauE && mauE.value > 0 && dauE.value > mauE.value) {
        dauMauDomainInvalid = true;
        pushCheck("MEDIA_DAU_EXCEEDS_MAU_ERR", `DAU Exceeds MAU (${pc.label})`, `<= ${formatCount(mauE.value)}`, dauE.value, "COUNT", "FAIL", `DAU (${formatCount(dauE.value)}) cannot exceed MAU (${formatCount(mauE.value)}).`, [dauE.ref, mauE.ref]);
      }
      if (dauMauE && (dauMauE.value < 0 || dauMauE.value > 1 + 1e-6)) {
        pushCheck("MEDIA_DAU_MAU_DOMAIN_ERR", `DAU/MAU Stickiness Out of Bounds (${pc.label})`, "0.00% .. 100.00%", dauMauE.value, "PERCENT", "FAIL", `DAU/MAU Stickiness (${(dauMauE.value * 100).toFixed(2)}%) must be between 0% and 100%.`, [dauMauE.ref]);
      }
      if (gmE && gmE.value > 1 + 1e-6) {
        pushCheck("MEDIA_GROSS_MARGIN_DOMAIN_ERR", `Gross Margin Exceeds 100% (${pc.label})`, "<= 100.00%", gmE.value, "PERCENT", "FAIL", `Gross Margin (${(gmE.value * 100).toFixed(2)}%) cannot exceed 100%.`, [gmE.ref]);
      }
      // RT65-12: Explicit domain guards for negative CPC, negative Content Cash-to-Amort ratio & negative Ad/Streaming/Gross Media Spend!
      if (cpcE && cpcE.value < 0) {
        pushCheck("MEDIA_CPC_DOMAIN_ERR", `Negative Cost Per Click (${pc.label})`, ">= 0", cpcE.value, "RATE_UNIT", "FAIL", `Cost Per Click (${formatMediaMoney(cpcE.value, finalSheetCcy)}) cannot be negative.`, [cpcE.ref]);
      }
      if (cashToAmortE && cashToAmortE.value < 0) {
        pushCheck("MEDIA_CASH_TO_AMORT_DOMAIN_ERR", `Negative Content Cash-to-Amort Ratio (${pc.label})`, ">= 0.00x", cashToAmortE.value, "MULTIPLE", "FAIL", `Content Cash-to-Amort Ratio (${cashToAmortE.value.toFixed(2)}x) cannot be negative.`, [cashToAmortE.ref]);
      }
      if (adRevE && adRevE.value < 0) {
        pushCheck("MEDIA_AD_REV_DOMAIN_ERR", `Negative Digital Advertising Revenue (${pc.label})`, ">= 0", adRevE.value, "CURRENCY", "FAIL", `Digital Advertising Revenue (${formatMediaMoney(adRevE.value, finalSheetCcy)}) cannot be negative.`, [adRevE.ref]);
      }
      if (subRevE && subRevE.value < 0) {
        pushCheck("MEDIA_SUB_REV_DOMAIN_ERR", `Negative Streaming / Subscription Revenue (${pc.label})`, ">= 0", subRevE.value, "CURRENCY", "FAIL", `Subscription Revenue (${formatMediaMoney(subRevE.value, finalSheetCcy)}) cannot be negative.`, [subRevE.ref]);
      }
      if (grossSpendE && grossSpendE.value < 0) {
        pushCheck("MEDIA_GROSS_SPEND_DOMAIN_ERR", `Negative Gross Media Spend (${pc.label})`, ">= 0", grossSpendE.value, "CURRENCY", "FAIL", `Gross Media Spend (${formatMediaMoney(grossSpendE.value, finalSheetCcy)}) cannot be negative.`, [grossSpendE.ref]);
      }

      // Check 1: Paid Subscriber Rollforward (Beg + Gross Adds − Churned = End)
      if (begSubsE && !begSubInvalid && grossAddE && !grossAddInvalid && churnSubsE && endSubsE && !endSubInvalid) {
        const expEnd = begSubsE.value + grossAddE.value - Math.abs(churnSubsE.value);
        const diff = endSubsE.value - expEnd;
        const tol = Math.max(subTol, userMat === 0 ? 0.5 : 0.002 * Math.max(Math.abs(expEnd), Math.abs(endSubsE.value)));
        const ok = Math.abs(diff) <= tol;
        pushCheck(
          "MEDIA_SUB_ROLLFORWARD_PROOF",
          `Paid Subscriber Rollforward Proof (${pc.label})`,
          expEnd,
          endSubsE.value,
          "COUNT",
          ok ? "PASS" : "FAIL",
          `Beg (${formatCount(begSubsE.value)}) + Gross Adds (${formatCount(grossAddE.value)}) − Churned (${formatCount(Math.abs(churnSubsE.value))}) = ${formatCount(expEnd)} vs Ending ${formatCount(endSubsE.value)}.`,
          [begSubsE.ref, grossAddE.ref, churnSubsE.ref, endSubsE.ref],
          diff,
        );
      }

      // Check 2: Net Paid Additions Proof (End − Beg = Net Adds, or Gross Adds − Churned = Net Adds)
      if (netAddE) {
        if (begSubsE && !begSubInvalid && endSubsE && !endSubInvalid) {
          const expNet = endSubsE.value - begSubsE.value;
          const diff = netAddE.value - expNet;
          const tol = Math.max(subTol, userMat === 0 ? 0.5 : 0.002 * Math.max(Math.abs(expNet), Math.abs(netAddE.value)));
          const ok = Math.abs(diff) <= tol;
          pushCheck(
            "MEDIA_NET_ADDS_PROOF",
            `Net Paid Subscriber Additions Proof (${pc.label})`,
            expNet,
            netAddE.value,
            "COUNT",
            ok ? "PASS" : "FAIL",
            `Ending (${formatCount(endSubsE.value)}) − Beginning (${formatCount(begSubsE.value)}) = ${formatCount(expNet)} vs reported Net Adds ${formatCount(netAddE.value)}.`,
            [begSubsE.ref, endSubsE.ref, netAddE.ref],
            diff,
          );
        } else if (grossAddE && !grossAddInvalid && churnSubsE) {
          const expNet = grossAddE.value - Math.abs(churnSubsE.value);
          const diff = netAddE.value - expNet;
          const tol = Math.max(subTol, userMat === 0 ? 0.5 : 0.002 * Math.max(Math.abs(expNet), Math.abs(netAddE.value)));
          const ok = Math.abs(diff) <= tol;
          pushCheck(
            "MEDIA_NET_ADDS_PROOF",
            `Net Paid Subscriber Additions Proof (${pc.label})`,
            expNet,
            netAddE.value,
            "COUNT",
            ok ? "PASS" : "FAIL",
            `Gross Adds (${formatCount(grossAddE.value)}) − Churned (${formatCount(Math.abs(churnSubsE.value))}) = ${formatCount(expNet)} vs reported Net Adds ${formatCount(netAddE.value)}.`,
            [grossAddE.ref, churnSubsE.ref, netAddE.ref],
            diff,
          );
        }
      }

      // Check 3: Subscriber Churn Rate Proof (Monthly vs Period vs Annualized)
      if (churnSubsE && subChurnE && subChurnE.value >= 0 && subChurnE.value <= 1 + 1e-6 && (begSubsE || endSubsE)) {
        const absChurned = Math.abs(churnSubsE.value);
        const avgS = begSubsE && endSubsE && begSubsE.value + endSubsE.value > 0 ? (begSubsE.value + endSubsE.value) / 2 : undefined;
        const begS = begSubsE && begSubsE.value > 0 ? begSubsE.value : undefined;
        const endS = endSubsE && endSubsE.value > 0 ? endSubsE.value : undefined;
        const primaryS = avgS ?? begS ?? endS;
        if (primaryS !== undefined) {
          const divMonths = subChurnE.isMonthlyChurn ? monthsInPeriod : 1;
          const annMult = subChurnE.isAnnualizedLabel && !subChurnE.isMonthlyChurn && monthsInPeriod < 12 ? 12 / monthsInPeriod : 1;
          let expChurn = (absChurned / primaryS / divMonths) * annMult;
          let baseLabel = avgS ? "Average Subs" : begS ? "Beginning Subs" : "Ending Subs";
          const refs: MediaCellRef[] = [churnSubsE.ref];
          if (begSubsE) refs.push(begSubsE.ref);
          if (endSubsE && (avgS || !begS)) refs.push(endSubsE.ref);
          if (begS && avgS && Math.abs(subChurnE.value - expChurn) > pctTol) {
            const begChurn = (absChurned / begS / divMonths) * annMult;
            if (Math.abs(subChurnE.value - begChurn) <= pctTol) {
              expChurn = begChurn;
              baseLabel = "Beginning Subs";
            }
          }
          refs.push(subChurnE.ref);
          const diff = subChurnE.value - expChurn;
          const ok = Math.abs(diff) <= pctTol;
          pushCheck(
            "MEDIA_SUB_CHURN_PROOF",
            `${subChurnE.isMonthlyChurn ? "Monthly " : ""}Paid Subscriber Churn Proof (${pc.label})`,
            expChurn,
            subChurnE.value,
            "PERCENT",
            ok ? "PASS" : "FAIL",
            `Churned (${formatCount(absChurned)}) / ${baseLabel}${divMonths > 1 ? ` / ${divMonths} mo` : ""}${annMult > 1 ? ` × ${annMult.toFixed(1)}` : ""} = ${(expChurn * 100).toFixed(2)}% vs reported ${(subChurnE.value * 100).toFixed(2)}%.`,
            refs,
            diff,
          );
        }
      }

      // Check 4: Streaming ARM × Avg (or End) Paid Subs × Months = Subscription Revenue
      if (armE && armE.value >= 0 && subRevE && (begSubsE || endSubsE)) {
        const avgS = begSubsE && endSubsE && begSubsE.value + endSubsE.value > 0 ? (begSubsE.value + endSubsE.value) / 2 : undefined;
        const endS = endSubsE && endSubsE.value > 0 ? endSubsE.value : undefined;
        const primaryS = avgS ?? endS ?? (begSubsE && begSubsE.value > 0 ? begSubsE.value : undefined);
        if (primaryS !== undefined) {
          let usedS = primaryS;
          let expRev = primaryS * armE.value * monthsInPeriod;
          let sLabel = avgS ? "Avg Paid Subs" : endS ? "Ending Paid Subs" : "Beginning Paid Subs";
          const tol = Math.max(localMoneyTol(subRevE), userMat === 0 ? 1e-4 : 0.005 * Math.max(Math.abs(expRev), Math.abs(subRevE.value)));
          if (endS && avgS && Math.abs(subRevE.value - expRev) > tol) {
            const endRev = endS * armE.value * monthsInPeriod;
            if (Math.abs(subRevE.value - endRev) <= tol) {
              usedS = endS;
              expRev = endRev;
              sLabel = "Ending Paid Subs";
            }
          }
          const refs: MediaCellRef[] = [armE.ref];
          if (begSubsE && sLabel !== "Ending Paid Subs") refs.push(begSubsE.ref);
          if (endSubsE) refs.push(endSubsE.ref);
          refs.push(subRevE.ref);
          const diff = subRevE.value - expRev;
          const ok = Math.abs(diff) <= tol;
          pushCheck(
            "MEDIA_ARM_REV_PROOF",
            `Streaming ARM × Paid Subscribers Revenue Proof (${pc.label})`,
            expRev,
            subRevE.value,
            "CURRENCY",
            ok ? "PASS" : "FAIL",
            `${sLabel} (${formatCount(usedS)}) × Monthly ARM (${formatMediaMoney(armE.value, resolvedSheetCcy)}) × ${monthsInPeriod} mo = ${formatMediaMoney(expRev, resolvedSheetCcy)} vs Subscription Revenue ${formatMediaMoney(subRevE.value, resolvedSheetCcy)}.`,
            refs,
            diff,
          );
        }
      }

      // Check 5: Digital Ad Impressions × eCPM / 1,000 = Ad Revenue
      if (impE && impE.value >= 0 && ecpmE && ecpmE.value >= 0 && adRevE && adRevE.value >= 0) {
        const expAdRev = (impE.value / 1000) * ecpmE.value;
        const diff = adRevE.value - expAdRev;
        const tol = Math.max(localMoneyTol(adRevE), userMat === 0 ? 1e-4 : 0.005 * Math.max(Math.abs(expAdRev), Math.abs(adRevE.value)));
        const ok = Math.abs(diff) <= tol;
        pushCheck(
          "MEDIA_CPM_REV_PROOF",
          `Digital Ad Impressions × eCPM Revenue Proof (${pc.label})`,
          expAdRev,
          adRevE.value,
          "CURRENCY",
          ok ? "PASS" : "FAIL",
          `(${formatCount(impE.value)} Impressions / 1,000) × eCPM (${formatMediaMoney(ecpmE.value, finalSheetCcy)}) = ${formatMediaMoney(expAdRev, finalSheetCcy)} vs Ad Revenue ${formatMediaMoney(adRevE.value, finalSheetCcy)}.`,
          [impE.ref, ecpmE.ref, adRevE.ref],
          diff,
        );
      }

      // Check 6: Digital Ad CTR = Clicks / Impressions
      if (clicksE && clicksE.value >= 0 && impE && impE.value > 0 && clicksE.value <= impE.value && ctrE && ctrE.value >= 0 && ctrE.value <= 1 + 1e-6) {
        const expCtr = clicksE.value / impE.value;
        const diff = ctrE.value - expCtr;
        const ok = Math.abs(diff) <= pctTol;
        pushCheck(
          "MEDIA_CTR_PROOF",
          `Digital Ad Click-Through Rate (CTR) Proof (${pc.label})`,
          expCtr,
          ctrE.value,
          "PERCENT",
          ok ? "PASS" : "FAIL",
          `Ad Clicks (${formatCount(clicksE.value)}) / Ad Impressions (${formatCount(impE.value)}) = ${(expCtr * 100).toFixed(2)}% vs reported CTR ${(ctrE.value * 100).toFixed(2)}%.`,
          [clicksE.ref, impE.ref, ctrE.ref],
          diff,
        );
      }

      // Check 7: Performance Ad Clicks × CPC = Ad Revenue (RT65-05: ALWAYS evaluate when Clicks, CPC & Ad Rev exist — never mask broken CPC!)
      if (clicksE && clicksE.value >= 0 && cpcE && cpcE.value >= 0 && adRevE && adRevE.value >= 0) {
        const expCpcRev = clicksE.value * cpcE.value;
        const diff = adRevE.value - expCpcRev;
        const tol = Math.max(localMoneyTol(adRevE), userMat === 0 ? 1e-4 : 0.005 * Math.max(Math.abs(expCpcRev), Math.abs(adRevE.value)));
        const ok = Math.abs(diff) <= tol;
        pushCheck(
          "MEDIA_CPC_REV_PROOF",
          `Performance Ad Clicks × CPC Revenue Proof (${pc.label})`,
          expCpcRev,
          adRevE.value,
          "CURRENCY",
          ok ? "PASS" : "FAIL",
          `Ad Clicks (${formatCount(clicksE.value)}) × CPC (${formatMediaMoney(cpcE.value, finalSheetCcy)}) = ${formatMediaMoney(expCpcRev, finalSheetCcy)} vs Ad Revenue ${formatMediaMoney(adRevE.value, finalSheetCcy)}.`,
          [clicksE.ref, cpcE.ref, adRevE.ref],
          diff,
        );
      }

      // Check 8: AdTech Take Rate = AdTech Net Revenue / Gross Media Spend
      const adtechRevForTr = adtechNetE ?? adRevE ?? totalRevE;
      if (adtechRevForTr && grossSpendE && grossSpendE.value > 0 && adtechTrE && adtechTrE.value >= 0 && adtechTrE.value <= 1 + 1e-6) {
        const expTr = adtechRevForTr.value / grossSpendE.value;
        const diff = adtechTrE.value - expTr;
        const ok = Math.abs(diff) <= pctTol;
        pushCheck(
          "MEDIA_ADTECH_TAKE_RATE_PROOF",
          `AdTech Take Rate Proof (${pc.label})`,
          expTr,
          adtechTrE.value,
          "PERCENT",
          ok ? "PASS" : "FAIL",
          `${adtechRevForTr.ref.label ?? "AdTech Net Rev"} (${formatMediaMoney(adtechRevForTr.value, resolvedSheetCcy)}) / Gross Media Spend (${formatMediaMoney(grossSpendE.value, resolvedSheetCcy)}) = ${(expTr * 100).toFixed(2)}% vs reported ${(adtechTrE.value * 100).toFixed(2)}%.`,
          [adtechRevForTr.ref, grossSpendE.ref, adtechTrE.ref],
          diff,
        );
      }

      // Check 9: DAU / MAU Stickiness Ratio
      if (dauE && mauE && !dauMauDomainInvalid && mauE.value > 0 && dauMauE && dauMauE.value >= 0 && dauMauE.value <= 1 + 1e-6) {
        const expDm = dauE.value / mauE.value;
        const diff = dauMauE.value - expDm;
        const ok = Math.abs(diff) <= pctTol;
        pushCheck(
          "MEDIA_DAU_MAU_PROOF",
          `DAU / MAU Engagement Stickiness Proof (${pc.label})`,
          expDm,
          dauMauE.value,
          "PERCENT",
          ok ? "PASS" : "FAIL",
          `DAU (${formatCount(dauE.value)}) / MAU (${formatCount(mauE.value)}) = ${(expDm * 100).toFixed(2)}% vs reported ${(dauMauE.value * 100).toFixed(2)}%.`,
          [dauE.ref, mauE.ref, dauMauE.ref],
          diff,
        );
      }

      // Check 10: ASC 926 Content Amortization % of Revenue & Cash Content Spend / Content Amortization (x)
      const revForContent = subRevE ?? totalRevE;
      if (contentAmortE && revForContent && revForContent.value > 0 && contentAmortPctE) {
        let chosenRev = revForContent;
        if (subRevE && totalRevE && totalRevE.value > 0) {
          const dSub = Math.abs(contentAmortPctE.value - Math.abs(contentAmortE.value) / subRevE.value);
          const dTot = Math.abs(contentAmortPctE.value - Math.abs(contentAmortE.value) / totalRevE.value);
          if (dSub > pctTol && dTot <= pctTol) chosenRev = totalRevE;
        }
        sched.contentAmortUsedTotalRev = chosenRev === totalRevE;
        const expAmortPct = Math.abs(contentAmortE.value) / chosenRev.value;
        const diff = contentAmortPctE.value - expAmortPct;
        const ok = Math.abs(diff) <= pctTol;
        pushCheck(
          "MEDIA_CONTENT_AMORT_RATIO_PROOF",
          `ASC 926 Content Amortization % of Revenue Proof (${pc.label})`,
          expAmortPct,
          contentAmortPctE.value,
          "PERCENT",
          ok ? "PASS" : "FAIL",
          `Content Amortization (${formatMediaMoney(Math.abs(contentAmortE.value), resolvedSheetCcy)}) / ${chosenRev.ref.label ?? "Revenue"} (${formatMediaMoney(chosenRev.value, resolvedSheetCcy)}) = ${(expAmortPct * 100).toFixed(2)}% vs reported ${(contentAmortPctE.value * 100).toFixed(2)}%.`,
          [contentAmortE.ref, chosenRev.ref, contentAmortPctE.ref],
          diff,
        );
      }
      if (cashContentE && contentAmortE && Math.abs(contentAmortE.value) > 0 && cashToAmortE) {
        const expRatio = Math.abs(cashContentE.value) / Math.abs(contentAmortE.value);
        const diff = cashToAmortE.value - expRatio;
        const multTol = userMat === 0 ? 1e-3 : 0.02;
        const ok = Math.abs(diff) <= multTol;
        pushCheck(
          "MEDIA_CONTENT_CASH_TO_AMORT_PROOF",
          `ASC 926 Content Cash Spend-to-Amortization Ratio Proof (${pc.label})`,
          expRatio,
          cashToAmortE.value,
          "MULTIPLE",
          ok ? "PASS" : "FAIL",
          `Cash Content Spend (${formatMediaMoney(Math.abs(cashContentE.value), resolvedSheetCcy)}) / Content Amortization (${formatMediaMoney(Math.abs(contentAmortE.value), resolvedSheetCcy)}) = ${expRatio.toFixed(2)}x vs reported ${cashToAmortE.value.toFixed(2)}x.`,
          [cashContentE.ref, contentAmortE.ref, cashToAmortE.ref],
          diff,
        );
      }

      // Check 11: Gaming Bookings Bridge (GAAP Revenue + Δ Deferred Revenue = Gross Bookings)
      const gaapForBookings = gamingRevE ?? totalRevE;
      if (gaapForBookings && defRevDeltaE && bookingsE) {
        const expBookings = gaapForBookings.value + defRevDeltaE.value;
        const diff = bookingsE.value - expBookings;
        const tol = Math.max(localMoneyTol(gaapForBookings, defRevDeltaE, bookingsE), userMat === 0 ? 1e-4 : 0.002 * Math.max(Math.abs(expBookings), Math.abs(bookingsE.value)));
        const ok = Math.abs(diff) <= tol;
        pushCheck(
          "MEDIA_BOOKINGS_BRIDGE_PROOF",
          `Gaming Gross Bookings Bridge (${pc.label})`,
          expBookings,
          bookingsE.value,
          "CURRENCY",
          ok ? "PASS" : "FAIL",
          `${gaapForBookings.ref.label ?? "GAAP Revenue"} (${formatMediaMoney(gaapForBookings.value, resolvedSheetCcy)}) + Δ Deferred Rev (${formatMediaMoney(defRevDeltaE.value, resolvedSheetCcy)}) = ${formatMediaMoney(expBookings, resolvedSheetCcy)} vs Gross Bookings ${formatMediaMoney(bookingsE.value, resolvedSheetCcy)}.`,
          [gaapForBookings.ref, defRevDeltaE.ref, bookingsE.ref],
          diff,
        );
      }

      // Check 12: Media / Streaming Gross Margin Proof
      const revForGm = totalRevE ?? subRevE ?? adtechNetE ?? adRevE ?? gamingRevE;
      if (gpE && revForGm && revForGm.value > 0 && gmE && gmE.value <= 1 + 1e-6) {
        let chosenRev = revForGm;
        if (totalRevE && subRevE && subRevE.value > 0) {
          const dTot = Math.abs(gmE.value - gpE.value / totalRevE.value);
          const dSub = Math.abs(gmE.value - gpE.value / subRevE.value);
          if (dTot > pctTol && dSub <= pctTol) chosenRev = subRevE;
        }
        sched.grossMarginUsedSubRev = chosenRev === subRevE;
        sched.grossMarginUsedAdRev = chosenRev === adRevE;
        const expGm = gpE.value / chosenRev.value;
        const diff = gmE.value - expGm;
        const ok = Math.abs(diff) <= pctTol;
        pushCheck(
          "MEDIA_GROSS_MARGIN_PROOF",
          `Media Gross Margin Proof (${pc.label})`,
          expGm,
          gmE.value,
          "PERCENT",
          ok ? "PASS" : "FAIL",
          `Gross Profit (${formatMediaMoney(gpE.value, resolvedSheetCcy)}) / ${chosenRev.ref.label ?? "Revenue"} (${formatMediaMoney(chosenRev.value, resolvedSheetCcy)}) = ${(expGm * 100).toFixed(2)}% vs reported ${(gmE.value * 100).toFixed(2)}%.`,
          [gpE.ref, chosenRev.ref, gmE.ref],
          diff,
        );
      }

      // 5 Independent AMBER Institutional Media / Streaming / AdTech Risk Watches
      // Watch 1: High Paid Subscriber Churn (> 5% monthly or > 40% annualized! RT65-13: annualize sub-annual period churn!)
      const effectiveMonthlyChurn =
        subChurnE && subChurnE.isMonthlyChurn && subChurnE.value >= 0 && subChurnE.value <= 1
          ? subChurnE.value
          : undefined;
      const rawPeriodChurn =
        subChurnE && !subChurnE.isMonthlyChurn && subChurnE.value >= 0 && subChurnE.value <= 1
          ? subChurnE.value
          : !subChurnE && churnSubsE && begSubsE && begSubsE.value > 0
            ? Math.abs(churnSubsE.value) / begSubsE.value
            : undefined;
      const annualizedPeriodChurn =
        rawPeriodChurn !== undefined
          ? subChurnE?.isAnnualizedLabel || monthsInPeriod >= 12
            ? rawPeriodChurn
            : 1 - Math.pow(Math.max(0, 1 - Math.min(1, rawPeriodChurn)), 12 / monthsInPeriod)
          : undefined;
      if (effectiveMonthlyChurn !== undefined && effectiveMonthlyChurn > 0.05) {
        pushCheck(
          "MEDIA_WATCH_HIGH_CHURN",
          `Elevated Monthly Subscriber Churn > 5% (${pc.label})`,
          "<= 5.00%/mo",
          effectiveMonthlyChurn,
          "PERCENT",
          "WARNING",
          `Monthly Paid Subscriber Churn (${(effectiveMonthlyChurn * 100).toFixed(2)}%) exceeds the 5% streaming retention watch threshold.`,
          [subChurnE!.ref],
        );
      } else if (annualizedPeriodChurn !== undefined && annualizedPeriodChurn > 0.4) {
        const refs = [subChurnE?.ref, churnSubsE?.ref, begSubsE?.ref].filter((x): x is MediaCellRef => Boolean(x));
        pushCheck(
          "MEDIA_WATCH_HIGH_CHURN",
          `Elevated Paid Subscriber Churn > 40% Annualized (${pc.label})`,
          "<= 40.00%",
          annualizedPeriodChurn,
          "PERCENT",
          "WARNING",
          `Annualized Paid Subscriber Churn (${(annualizedPeriodChurn * 100).toFixed(2)}%${monthsInPeriod < 12 && !subChurnE?.isAnnualizedLabel ? ` from ${(rawPeriodChurn! * 100).toFixed(2)}% over ${monthsInPeriod}mo` : ""}) exceeds the 40% streaming attrition watch threshold.`,
          refs,
        );
      }

      // Watch 2: Heavy Content Cash Burn (Cash Content Spend / Content Amortization > 1.40x)
      const effectiveCashToAmort =
        cashToAmortE !== undefined
          ? cashToAmortE.value
          : cashContentE && contentAmortE && Math.abs(contentAmortE.value) > 0
            ? Math.abs(cashContentE.value) / Math.abs(contentAmortE.value)
            : undefined;
      if (effectiveCashToAmort !== undefined && effectiveCashToAmort > 1.4) {
        const refs = [cashToAmortE?.ref, cashContentE?.ref, contentAmortE?.ref].filter((x): x is MediaCellRef => Boolean(x));
        pushCheck(
          "MEDIA_WATCH_CONTENT_BURN",
          `Heavy Content Cash Spend Burn > 1.40x Amort (${pc.label})`,
          "<= 1.40x",
          effectiveCashToAmort,
          "MULTIPLE",
          "WARNING",
          `Cash Content Spend is ${effectiveCashToAmort.toFixed(2)}x Content Amortization (> 1.40x), signaling heavy working-capital FCF drag from original content buildout.`,
          refs,
        );
      }

      // Watch 3: Low Engagement Stickiness (DAU / MAU < 25%)
      const effectiveStickiness =
        dauMauE && dauMauE.value >= 0 && dauMauE.value <= 1
          ? dauMauE.value
          : dauE && mauE && !dauMauDomainInvalid && mauE.value > 0
            ? dauE.value / mauE.value
            : undefined;
      if (effectiveStickiness !== undefined && effectiveStickiness < 0.25) {
        const refs = [dauMauE?.ref, dauE?.ref, mauE?.ref].filter((x): x is MediaCellRef => Boolean(x));
        pushCheck(
          "MEDIA_WATCH_LOW_STICKINESS",
          `Low Platform DAU/MAU Stickiness < 25% (${pc.label})`,
          ">= 25.00%",
          effectiveStickiness,
          "PERCENT",
          "WARNING",
          `DAU/MAU Stickiness (${(effectiveStickiness * 100).toFixed(2)}%) is below the 25% consumer platform engagement floor.`,
          refs,
        );
      }

      // Watch 4: Thin AdTech Take Rate (< 10%)
      const effectiveTake =
        adtechTrE && adtechTrE.value >= 0 && adtechTrE.value <= 1
          ? adtechTrE.value
          : adtechRevForTr && grossSpendE && grossSpendE.value > 0
            ? adtechRevForTr.value / grossSpendE.value
            : undefined;
      if (effectiveTake !== undefined && effectiveTake < 0.1) {
        const refs = [adtechTrE?.ref, adtechRevForTr?.ref, grossSpendE?.ref].filter((x): x is MediaCellRef => Boolean(x));
        pushCheck(
          "MEDIA_WATCH_THIN_ADTECH_TAKE",
          `Compressed AdTech Take Rate < 10% (${pc.label})`,
          ">= 10.00%",
          effectiveTake,
          "PERCENT",
          "WARNING",
          `AdTech Take Rate (${(effectiveTake * 100).toFixed(2)}%) is below the 10% DSP/SSP platform pricing floor.`,
          refs,
        );
      }

      // Watch 5: Low Media / Streaming Gross Margin (< 35%)
      const effectiveGm =
        gmE !== undefined && gmE.value <= 1
          ? gmE.value
          : gpE && revForGm && revForGm.value > 0
            ? gpE.value / revForGm.value
            : undefined;
      if (effectiveGm !== undefined && effectiveGm < 0.35) {
        const refs = [gmE?.ref, gpE?.ref, revForGm?.ref].filter((x): x is MediaCellRef => Boolean(x));
        pushCheck(
          "MEDIA_WATCH_LOW_GROSS_MARGIN",
          `Low Media / Streaming Gross Margin < 35% (${pc.label})`,
          ">= 35.00%",
          effectiveGm,
          "PERCENT",
          "WARNING",
          `Media Gross Margin (${(effectiveGm * 100).toFixed(2)}%) is below the 35% institutional media/adtech profitability threshold.`,
          refs,
        );
      }

      // RT65-16: Include period whenever ANY media metric is populated!
      const hasAnyVal =
        sched.begSubs !== undefined ||
        sched.grossAddSubs !== undefined ||
        sched.churnedSubs !== undefined ||
        sched.netAddSubs !== undefined ||
        sched.endSubs !== undefined ||
        sched.subChurnPct !== undefined ||
        sched.monthlyArm !== undefined ||
        sched.subRevenue !== undefined ||
        sched.adRevenue !== undefined ||
        sched.adImpressions !== undefined ||
        sched.adClicks !== undefined ||
        sched.cpc !== undefined ||
        sched.dau !== undefined ||
        sched.mau !== undefined ||
        sched.gamingGaapRev !== undefined ||
        sched.grossBookings !== undefined ||
        sched.cashContentSpend !== undefined ||
        sched.contentAmort !== undefined ||
        sched.grossMediaSpend !== undefined ||
        sched.adtechNetRev !== undefined;
      if (hasAnyVal) {
        sheetSchedules.push(sched);
        schedule.push(sched);
      }
    }

    // Check 13: Contiguous Chronological Paid Subscriber Carryforward (RT65-14: group by period series so Q4 2024 | FY 2024 | Q1 2025 never skips Q4 -> Q1!)
    const seriesBuckets = new Map<string, MediaPeriodSchedule[]>();
    for (const s of sheetSchedules) {
      const pInfo = parsePeriodInfo(s.period);
      const bucketKey = parseDateMonthDay(s.period.trim()) ? "DATE" : pInfo.kind;
      const arr = seriesBuckets.get(bucketKey) ?? [];
      arr.push(s);
      seriesBuckets.set(bucketKey, arr);
    }
    for (const bucket of seriesBuckets.values()) {
      for (let i = 1; i < bucket.length; i++) {
        const prev = bucket[i - 1]!;
        const curr = bucket[i]!;
        if (!areContiguousPeriods(prev.period, curr.period)) continue;
        if (prev.endSubs === undefined || curr.begSubs === undefined) continue;
        const diff = curr.begSubs - prev.endSubs;
        const tol = userMat === 0 ? 0.5 : Math.max(1, 0.002 * Math.max(Math.abs(prev.endSubs), Math.abs(curr.begSubs)));
        const ok = Math.abs(diff) <= tol;
        const cfRefs: MediaCellRef[] = [];
        if (prev.endSubsRefAddr) cfRefs.push({ sheet: sheet.name, address: prev.endSubsRefAddr, label: `${prev.period} Ending Subscribers` });
        if (curr.begSubsRefAddr) cfRefs.push({ sheet: sheet.name, address: curr.begSubsRefAddr, label: `${curr.period} Beginning Subscribers` });
        checkSeq++;
        checks.push({
          id: `MED-${checkSeq}`,
          sheet: sheet.name,
          period: curr.period,
          periodColIdx: curr.periodColIdx,
          currency: finalSheetCcy,
          accountKey: "MEDIA_SUB_CARRYFORWARD_PROOF",
          label: `Paid Subscriber Carryforward (${prev.period} → ${curr.period})`,
          expected: prev.endSubs,
          actual: curr.begSubs,
          variance: diff,
          unit: "COUNT",
          status: ok ? "PASS" : "FAIL",
          detail: `${prev.period} Ending Paid Subscribers (${formatCount(prev.endSubs)}) vs ${curr.period} Beginning Paid Subscribers (${formatCount(curr.begSubs)}).`,
          refs: cfRefs,
        });
      }
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: MediaAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const sortedAll = [...schedule].sort(
    (a, b) => periodChronoKey(a.period, a.periodColIdx) - periodChronoKey(b.period, b.periodColIdx),
  );
  const latest = sortedAll[sortedAll.length - 1];
  const findLatest = <T,>(fn: (s: MediaPeriodSchedule) => T | undefined): T | undefined => {
    for (let i = sortedAll.length - 1; i >= 0; i--) {
      const v = fn(sortedAll[i]!);
      if (v !== undefined) return v;
    }
    return undefined;
  };
  const latestArmSched = [...sortedAll].reverse().find((s) => s.monthlyArm !== undefined);
  const latestEcpmSched = [...sortedAll].reverse().find((s) => s.ecpm !== undefined);
  const latestBookingsSched = [...sortedAll].reverse().find((s) => s.grossBookings !== undefined);

  return {
    sourceName,
    currency: workbookCurrency,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      standardLabel: "ASC 926 / ASC 606 Media, Streaming, Gaming & Digital Advertising Economics",
      periodCount: schedule.length,
      latestPeriod: latest?.period,
      latestEndSubs: findLatest((s) => s.endSubs),
      latestMonthlyArm: latestArmSched?.monthlyArm,
      latestArmCurrency: latestArmSched?.currency,
      latestEcpm: latestEcpmSched?.ecpm,
      latestEcpmCurrency: latestEcpmSched?.currency,
      latestDauMauPct: findLatest((s) => s.dauMauPct),
      latestAdtechTakeRatePct: findLatest((s) => s.adtechTakeRatePct),
      latestContentCashToAmort: findLatest((s) => s.contentCashToAmort),
      latestGrossBookings: latestBookingsSched?.grossBookings,
      latestBookingsCurrency: latestBookingsSched?.currency,
      latestGrossMarginPct: findLatest((s) => s.grossMarginPct),
    },
    schedule,
    checks,
    warnings,
  };
}

function mdEsc(s: string): string {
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

export function buildMediaAdtechAuditMemoMarkdown(
  report: MediaAuditReport,
  engagement?: EngagementMetadata,
): string {
  const fmtVal = (v: number | string, u: MediaCheckUnit, ccy: string): string => {
    if (typeof v === "string") return mdEsc(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "COUNT") return formatCount(v);
    if (u === "MULTIPLE") return `${v.toFixed(2)}x`;
    return formatMediaMoney(v, ccy);
  };

  const lines: string[] = [
    `# Crossfoot Media, Streaming, Gaming & Digital Advertising Audit Memo`,
    ``,
    `- **Engine:** Crossfoot v${CROSSFOOT_VERSION}`,
    `- **Client / Source:** ${mdEsc(engagement?.clientName ?? report.sourceName)}`,
    ...(engagement?.engagementPeriod ? [`- **Period:** ${mdEsc(engagement.engagementPeriod)}`] : []),
    `- **Standard:** ${report.metrics.standardLabel}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
    `- **Currency:** ${report.currency} · **Periods Audited:** ${report.metrics.periodCount}`,
  ];
  if (report.metrics.latestEndSubs !== undefined) {
    lines.push(`- **Latest Paid Subscribers:** ${formatCount(report.metrics.latestEndSubs)}${report.metrics.latestPeriod ? ` (${report.metrics.latestPeriod})` : ""}`);
  }
  if (report.metrics.latestMonthlyArm !== undefined) {
    lines.push(`- **Latest Monthly ARM / ARPU:** ${formatMediaMoney(report.metrics.latestMonthlyArm, report.metrics.latestArmCurrency ?? report.currency)}/mo`);
  }
  if (report.metrics.latestEcpm !== undefined) {
    lines.push(`- **Latest Digital Ad eCPM:** ${formatMediaMoney(report.metrics.latestEcpm, report.metrics.latestEcpmCurrency ?? report.currency)}`);
  }
  if (report.metrics.latestDauMauPct !== undefined) {
    lines.push(`- **Latest DAU/MAU Stickiness:** ${(report.metrics.latestDauMauPct * 100).toFixed(2)}%`);
  }
  if (report.metrics.latestAdtechTakeRatePct !== undefined) {
    lines.push(`- **Latest AdTech Take Rate:** ${(report.metrics.latestAdtechTakeRatePct * 100).toFixed(2)}%`);
  }
  if (report.metrics.latestContentCashToAmort !== undefined) {
    lines.push(`- **Latest Content Cash-to-Amort Ratio:** ${report.metrics.latestContentCashToAmort.toFixed(2)}x`);
  }
  if (report.metrics.latestGrossBookings !== undefined) {
    lines.push(`- **Latest Gaming Gross Bookings:** ${formatMediaMoney(report.metrics.latestGrossBookings, report.metrics.latestBookingsCurrency ?? report.currency)}`);
  }
  if (report.metrics.latestGrossMarginPct !== undefined) {
    lines.push(`- **Latest Media Gross Margin:** ${(report.metrics.latestGrossMarginPct * 100).toFixed(2)}%`);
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
