/**
 * Crossfoot v8.1.0 — Commercial Engine #59:
 * Institutional E-Commerce Marketplaces, Ride-Sharing, Food Delivery & Two-Sided Gig Platforms Economics Audit Engine.
 *
 * Audits Uber, DoorDash, Airbnb, Booking Holdings, Expedia, Amazon 3P, MercadoLibre, Etsy, Instacart, Grab & Deliveroo:
 *  1. GMV / Gross Bookings Volume × AOV Proof: Completed Orders / Trips / Nights × Average Order Value (AOV / GBV per Order) = GMV / Gross Bookings
 *  2. Gross Marketplace Take Rate Proof: Gross Marketplace Revenue / GMV = Gross Take Rate (%)
 *  3. Net Revenue Contra-Revenue Waterfall Proof: Gross Revenue − Driver / Courier / Consumer Incentives & Promotions = Net Revenue
 *  4. Net Take Rate Proof: Net Revenue / GMV = Net Take Rate (%)
 *  5. Buyer / Consumer Order Frequency Proof: Completed Orders / Active Consumers (MAPCs / Active Buyers) = Orders per Consumer
 *  6. Active Consumers (MAPCs / Active Buyers) Rollforward Proof: Beginning Active Consumers + New / Reactivated − Churned = Ending Active Consumers
 *  7. Active Consumers Series-Grouped Carryforward Proof: Prior Ending Active Consumers = Current Beginning Active Consumers
 *  8. Contribution Profit Bridge Proof: Net Revenue − Variable Fulfillment / Insurance / Support Costs = Contribution Profit
 *  9. Contribution Profit per Order Proof: Contribution Profit / Completed Orders = Contribution Profit per Order ($/Order)
 * 10. Contribution Margin % of GMV Proof: Contribution Profit / GMV = Contribution Margin (% of GMV)
 * 11. Sales & Marketing / CAC % of GMV Proof: Sales & Marketing Spend / GMV = S&M % of GMV
 * 12. Adjusted EBITDA Margin (% of GMV & % of Net Revenue) Proofs
 * + 5 Independent AMBER Institutional Marketplace Risk Watches (Thin Net Take Rate < 8%, Heavy Incentives > 5% of GMV or > 30% of Gross Rev,
 *   Weak Contribution Economics <= $0/order or < 2% of GMV, Elevated CAC / S&M > 6% of GMV, High Annualized Consumer Churn > 25%).
 */

import type {
  EngagementMetadata,
  PdfExtractionResult,
  XlsxCellModel,
  XlsxSheetModel,
  XlsxWorkbookModel,
} from "./types.ts";
import { CROSSFOOT_VERSION } from "./types.ts";

export type MarketplaceCheckUnit = "CURRENCY" | "PERCENT" | "UNIT_MONEY" | "COUNT" | "RATIO";
export type MarketplaceCheckStatus = "PASS" | "WARNING" | "FAIL";

export interface MarketplaceCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface MarketplaceAuditCheck {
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
  unit: MarketplaceCheckUnit;
  status: MarketplaceCheckStatus;
  detail: string;
  refs: MarketplaceCellRef[];
}

export interface MarketplacePeriodSchedule {
  sheet: string;
  period: string;
  periodColIdx: number;
  currency: string;
  monthsInPeriod: number;
  // Volume, AOV & GMV / Gross Bookings
  orders?: number;
  aov?: number;
  gmv?: number;
  // Take Rate & Contra-Revenue Waterfall
  grossRevenue?: number;
  grossTakeRatePct?: number;
  incentives?: number;
  netRevenue?: number;
  netTakeRatePct?: number;
  // Active Consumers (MAPCs / Active Buyers) & Order Frequency
  begConsumers?: number;
  newConsumers?: number;
  churnedConsumers?: number;
  endConsumers?: number;
  orderFrequency?: number;
  // Unit Economics & P&L
  variableFulfillCosts?: number;
  contributionProfit?: number;
  contribPerOrder?: number;
  contribMarginGmvPct?: number;
  contribMarginRevPct?: number;
  salesMarketing?: number;
  smGmvPct?: number;
  adjEbitda?: number;
  ebitdaGmvPct?: number;
  ebitdaRevPct?: number;
  moneyTol: number;
}

export interface MarketplaceAuditMetrics {
  standardLabel: string;
  periodCount: number;
  latestPeriod?: string;
  latestGmv?: number;
  latestOrders?: number;
  latestAov?: number;
  latestNetTakeRatePct?: number;
  latestActiveConsumers?: number;
  latestOrderFrequency?: number;
  latestContribPerOrder?: number;
  latestContribMarginGmvPct?: number;
  latestEbitdaGmvPct?: number;
  latestCurrency?: string;
}

export interface MarketplaceAuditReport {
  sourceName: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: MarketplaceAuditMetrics;
  schedule: MarketplacePeriodSchedule[];
  checks: MarketplaceAuditCheck[];
  warnings: string[];
}

export interface MarketplaceAuditOptions {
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
  CAD: "C$",
  AUD: "A$",
  HKD: "HK$",
  NZD: "NZ$",
  MXN: "MX$",
  SGD: "S$",
  BRL: "R$",
  INR: "₹",
  DKK: "DKK ",
  SEK: "SEK ",
  NOK: "NOK ",
};

const CCY_TOK =
  "(?:(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\\$|CN¥|[$€£¥₹₩]|\\b(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\\b)";

export function formatMarketplaceMoney(val: number, ccy = "USD"): string {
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

export function formatMarketplaceUnitMoney(val: number, ccy = "USD"): string {
  const sym = CCY_SYMBOLS[ccy] ?? `${ccy} `;
  const sign = val < 0 ? "-" : "";
  const abs = Math.abs(val);
  if (ccy === "JPY" || ccy === "KRW") return `${sign}${sym}${Math.round(abs).toLocaleString("en-US")}`;
  return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
}

function formatCount(val: number): string {
  const sign = val < 0 ? "-" : "";
  const abs = Math.abs(val);
  if (abs >= 1e9) return `${sign}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${Math.round(abs).toLocaleString("en-US")}`;
}

function colToLetter(col: number): string {
  let s = "";
  let c = col;
  while (c > 0) {
    const r = (c - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    c = Math.floor((c - 1) / 26);
  }
  return s;
}

function inferCurrencyFromText(text: string): string | undefined {
  const t = text;
  if (/\bEUR\b|€/i.test(t)) return "EUR";
  if (/\bGBP\b|£/i.test(t)) return "GBP";
  if (/\bCHF\b/i.test(t)) return "CHF";
  if (/\bDKK\b/i.test(t)) return "DKK";
  if (/\bSEK\b/i.test(t)) return "SEK";
  if (/\bNOK\b/i.test(t)) return "NOK";
  if (/\bKRW\b|₩/i.test(t)) return "KRW";
  if (/\b(?:CNY|RMB)\b|CN¥/i.test(t)) return "CNY";
  if (/\bJPY\b|¥/i.test(t)) return "JPY";
  if (/\bINR\b|₹/i.test(t)) return "INR";
  if (/\bCAD\b|(?<![A-Za-z])C\$/i.test(t)) return "CAD";
  if (/\bAUD\b|(?<![A-Za-z])A\$/i.test(t)) return "AUD";
  if (/\bHKD\b|(?<![A-Za-z])HK\$/i.test(t)) return "HKD";
  if (/\bNZD\b|(?<![A-Za-z])NZ\$/i.test(t)) return "NZD";
  if (/\bMXN\b|(?<![A-Za-z])MX\$/i.test(t)) return "MXN";
  if (/\bSGD\b|(?<![A-Za-z])S\$/i.test(t)) return "SGD";
  if (/\bBRL\b|(?<![A-Za-z])R\$/i.test(t)) return "BRL";
  if (/\bUSD\b|(?<![A-Za-z])US\$|\$/i.test(t)) return "USD";
  return undefined;
}

function inferCurrencyFromNumFmt(numFmt?: string): string | undefined {
  if (!numFmt) return undefined;
  const nf = numFmt.replace(/"[^"]*"/g, "");
  const br = nf.match(/\[\$([^-\]]+)/);
  if (br) {
    const tok = br[1]!;
    if (tok.includes("€")) return "EUR";
    if (tok.includes("£")) return "GBP";
    if (/CNY|RMB|CN¥/i.test(tok)) return "CNY";
    if (tok.includes("¥")) return "JPY";
    if (tok.includes("₩")) return "KRW";
    if (tok.includes("₹")) return "INR";
    if (/CHF/i.test(tok)) return "CHF";
    if (/DKK/i.test(tok)) return "DKK";
    if (/SEK/i.test(tok)) return "SEK";
    if (/NOK/i.test(tok)) return "NOK";
    if (/HKD|HK\$/i.test(tok)) return "HKD";
    if (/SGD|S\$/i.test(tok)) return "SGD";
    if (/NZD|NZ\$/i.test(tok)) return "NZD";
    if (/MXN|MX\$/i.test(tok)) return "MXN";
    if (/BRL|R\$/i.test(tok)) return "BRL";
    if (/CAD|C\$/i.test(tok)) return "CAD";
    if (/AUD|A\$/i.test(tok)) return "AUD";
    if (tok.includes("$")) return "USD";
  }
  if (nf.includes("€")) return "EUR";
  if (nf.includes("£")) return "GBP";
  if (nf.includes("¥")) return "JPY";
  if (nf.includes("₩")) return "KRW";
  if (nf.includes("₹")) return "INR";
  if (nf.includes("$")) return "USD";
  return undefined;
}

function cellHasRealPercentFmt(cell?: XlsxCellModel): boolean {
  const nf = cell?.numFmt;
  if (!nf) return false;
  const stripped = nf.replace(/"[^"]*"/g, "").replace(/\\./g, "");
  return stripped.includes("%");
}

function cellEffectiveValue(cell?: XlsxCellModel): string | number | boolean | null | undefined {
  if (!cell) return undefined;
  return cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
}

function cellErrorCode(cell?: XlsxCellModel): string | null {
  if (!cell) return null;
  if (cell.rawType === "error") return String(cell.evaluatedValue ?? cell.cachedValue ?? "#ERR");
  const v = cellEffectiveValue(cell);
  if (typeof v === "string" && /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|NULL!|CALC!|SPILL!)$/i.test(v.trim())) {
    return v.trim().toUpperCase();
  }
  return null;
}

interface ParsedCellNum {
  value?: number;
  isZeroDash?: boolean;
  hadPercentSign?: boolean;
  hadBps?: boolean;
  inlineScale?: number;
  currency?: string;
}

function parseNumericWithCurrency(cell?: XlsxCellModel): ParsedCellNum {
  if (!cell) return {};
  const v = cellEffectiveValue(cell);
  const nfCcy = inferCurrencyFromNumFmt(cell.numFmt);
  if (typeof v === "number" && Number.isFinite(v)) {
    return { value: v, currency: nfCcy };
  }
  if (typeof v === "string") {
    const trimmed = v.trim();
    if (!trimmed) return {};
    if (/^[-–—]$/.test(trimmed)) return { value: 0, isZeroDash: true, currency: nfCcy };
    const hadPercentSign = trimmed.includes("%");
    const hadBps = /\bbps\b/i.test(trimmed);
    const strCcy = inferCurrencyFromText(trimmed) ?? nfCcy;
    let s = trimmed
      .replace(/^\((.+)\)$/, "-$1")
      .replace(/CN¥/g, "")
      .replace(/(?:US|HK|NZ|MX|C|A|R|S)\$/g, "")
      .replace(/\/\s*(?:order|trip|ride|night|booking|delivery|transaction|month|mo|year|yr)\b/gi, "")
      .replace(/[$€£¥₹₩,%\s]/g, "")
      .replace(/\b(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR|bps|orders?|trips?|nights?|users?|buyers?|mapcs?)\b/gi, "")
      .replace(/(?<=\d)x$/i, "");
    let inlineScale: number | undefined;
    if (/trillions?$|tn$|t$/i.test(s)) {
      inlineScale = 1e12;
      s = s.replace(/(?:trillions?|tn|t)$/i, "");
    } else if (/billions?$|bn$|b$/i.test(s)) {
      inlineScale = 1e9;
      s = s.replace(/(?:billions?|bn|b)$/i, "");
    } else if (/millions?$|mm$|mn$|m$/i.test(s)) {
      inlineScale = 1e6;
      s = s.replace(/(?:millions?|mm|mn|m)$/i, "");
    } else if (/thousands?$|k$/i.test(s)) {
      inlineScale = 1e3;
      s = s.replace(/(?:thousands?|k)$/i, "");
    }
    if (/^[+-]?\d+(?:\.\d+)?(?:e[+-]?\d+)?$/i.test(s)) {
      const n = Number(s);
      if (Number.isFinite(n)) {
        return {
          value: inlineScale !== undefined ? n * inlineScale : n,
          hadPercentSign,
          hadBps,
          inlineScale,
          currency: strCcy,
        };
      }
    }
  }
  return {};
}

function stripNonMoneyScaleClauses(text: string): string {
  return text
    .replace(
      /\b(?:orders?|trips?|rides?|deliveries?|nights?(?:\s+(?:and|&)\s+(?:experiences?|seats?))?(?:\s+booked)?|room\s+nights?|bookings?\s+count|active\s+(?:consumers?|buyers?|users?|riders?|eaters?|guests?)|consumers?|buyers?|mapcs?|mabs?)\s*(?:\(\s*)?(?:in\s+)?(?:trillions?|billions?|millions?|thousands?|'?000s?|actuals?|exact|unscaled)(?:\s*\))?/gi,
      " ",
    )
    .replace(/\bexcept\s+per[- ](?:order|trip|ride|night|booking|delivery|share)\b/gi, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function inferMoneyScaleFromText(text: string): number | undefined {
  const t = text;
  if (/\(\s*(?:in\s+)?(?:actuals?|exact|unscaled)\s*\)|\bin\s+(?:actuals?|exact|unscaled)\b/i.test(t)) return 1;
  if (new RegExp(`\\(\\s*${CCY_TOK}\\s+in\\s+(?:actuals?|exact|unscaled)\\s*\\)`, "i").test(t)) return 1;
  if (new RegExp(`\\(\\s*${CCY_TOK}\\s*(?:in\\s+)?(?:trillions?|tn|T)\\s*\\)|\\bin\\s+trillions?\\b|\\(\\s*in\\s+trillions?\\s*\\)`, "i").test(t)) return 1e12;
  if (new RegExp(`\\(\\s*${CCY_TOK}\\s*(?:in\\s+)?(?:billions?|bn|B)\\s*\\)|\\bin\\s+billions?\\b|\\(\\s*in\\s+billions?\\s*\\)|\\b(?:USD|EUR|GBP|CAD|AUD|BRL|SGD)\\s*(?:bn|B)\\b`, "i").test(t)) return 1e9;
  if (new RegExp(`\\(\\s*${CCY_TOK}\\s*(?:in\\s+)?(?:millions?|mm|mn|M)\\s*\\)|\\bin\\s+millions?\\b|\\(\\s*in\\s+millions?\\s*\\)|\\b(?:USD|EUR|GBP|CAD|AUD|BRL|SGD)\\s*(?:mm|mn|M)\\b`, "i").test(t)) return 1e6;
  if (new RegExp(`\\(\\s*${CCY_TOK}\\s*(?:in\\s+)?(?:thousands?|'?000s?|K)\\s*\\)|\\bin\\s+thousands?\\b|\\(\\s*(?:in\\s+)?(?:thousands?|'?000s?)\\s*\\)|\\b(?:USD|EUR|GBP|CAD|AUD|BRL|SGD)\\s*(?:K|000s?)\\b`, "i").test(t)) return 1e3;
  return undefined;
}

function inferOrderScaleFromText(text: string): number | undefined {
  const m = text.match(
    /\b(?:orders?|trips?|rides?|deliveries?|nights?(?:\s+(?:and|&)\s+(?:experiences?|seats?))?(?:\s+booked)?|room\s+nights?)\s*(?:\(\s*)?(?:in\s+)?(billions?|millions?|thousands?|'?000s?|actuals?|exact|unscaled)\b/i,
  );
  if (m) {
    const u = m[1]!.toLowerCase();
    if (u.startsWith("b")) return 1e9;
    if (u.startsWith("m")) return 1e6;
    if (u.startsWith("t") || u.includes("000")) return 1e3;
    return 1;
  }
  return undefined;
}

function inferUserScaleFromText(text: string): number | undefined {
  const m = text.match(
    /\b(?:active\s+(?:consumers?|buyers?|users?|riders?|eaters?|guests?)|consumers?|buyers?|users?|mapcs?|mabs?)\s*(?:\(\s*)?(?:in\s+)?(billions?|millions?|thousands?|'?000s?|actuals?|exact|unscaled)\b/i,
  );
  if (m) {
    const u = m[1]!.toLowerCase();
    if (u.startsWith("b")) return 1e9;
    if (u.startsWith("m")) return 1e6;
    if (u.startsWith("t") || u.includes("000")) return 1e3;
    return 1;
  }
  return undefined;
}

function inferNeutralTableScale(text: string): number | undefined {
  // RT71-05: Currency-free "(in thousands, except per-order)" banner applies to both money & count rows!
  const m = text.match(/\(\s*in\s+(billions?|millions?|thousands?|'?000s?)\s*(?:,\s*except\s+per[- ](?:order|trip|ride|night|booking|delivery|share))?\s*\)/i);
  if (m && !new RegExp(CCY_TOK, "i").test(m[0]!)) {
    const u = m[1]!.toLowerCase();
    if (u.startsWith("b")) return 1e9;
    if (u.startsWith("m")) return 1e6;
    return 1e3;
  }
  return undefined;
}

function inferRowCountScale(label: string): number | undefined {
  if (/\(\s*(?:in\s+)?(?:actuals?|exact|unscaled)\s*\)/i.test(label)) return 1;
  if (/\(\s*(?:in\s+)?billions?\s*\)|\(\s*B\s*\)/i.test(label)) return 1e9;
  if (/\(\s*(?:in\s+)?millions?\s*\)|\(\s*(?:M|MM|Mn)\s*\)/i.test(label)) return 1e6;
  if (/\(\s*(?:in\s+)?(?:thousands?|'?000s?)\s*\)|\(\s*K\s*\)/i.test(label)) return 1e3;
  return undefined;
}

function isPeriodHeader(text: string): boolean {
  const t = text.trim();
  if (!t || t.length > 42) return false;
  if (/^(?:fy\s*)?(?:19|20)\d{2}(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:fy\s*)'?\d{2}(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:q[1-4]|[1-4]q)\s*(?:fy\s*)?'?(?:19|20)?\d{2}(?:\s+ytd)?(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:fy\s*)?'?(?:19|20)?\d{2}[\s-]*(?:q[1-4]|[1-4]q)(?:\s+ytd)?(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:h[12]|[12]h|3m|6m|9m|ytd|ltm|ttm)\s*(?:fy\s*)?'?(?:19|20)?\d{2}(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:fy\s*)?(?:19|20)?\d{2}[\s-]*(?:h[12]|[12]h|3m|6m|9m|ytd|ltm|ttm)(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:ltm|ttm)$/i.test(t)) return true;
  if (/^(?:(?:jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\.?\s+\d{1,2},?\s+(?:19|20)\d{2}|\d{4}-\d{2}-\d{2})$/i.test(t)) {
    return true;
  }
  return false;
}

function parseExplicitDateParts(period: string): { y: number; m: number; d: number; ms: number } | null {
  const p = period.trim();
  const iso = p.match(/^((?:19|20)\d{2})-(\d{2})-(\d{2})$/);
  if (iso) {
    const y = Number(iso[1]);
    const m = Number(iso[2]);
    const d = Number(iso[3]);
    return { y, m, d, ms: Date.UTC(y, m - 1, d) };
  }
  const mMap: Record<string, number> = {
    jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6,
    jul: 7, aug: 8, sep: 9, sept: 9, oct: 10, nov: 11, dec: 12,
  };
  const mon = p.match(/^(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\.?\s+(\d{1,2}),?\s+((?:19|20)\d{2})$/i);
  if (mon) {
    const m = mMap[mon[1]!.toLowerCase()] ?? 0;
    if (m > 0) {
      const y = Number(mon[3]);
      const d = Number(mon[2]);
      return { y, m, d, ms: Date.UTC(y, m - 1, d) };
    }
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
  const yrM =
    p.match(/(?:19|20)\d{2}/) ??
    p.match(/(?:fy|q[1-4]|[1-4]q|h[12]|[12]h|3m|6m|9m|ytd|ltm|ttm)\s*'?(\d{2})(?=$|\b|q[1-4]|[1-4]q|h[12]|[12]h|[eapf]\b|\s*\([eapf]\))/i);
  const rawY = yrM ? Number(yrM[1] ?? yrM[0]) : 0;
  const year = rawY > 0 && rawY < 100 ? 2000 + rawY : rawY;
  if (/(?:^|[\s\-_/]|(?<=\d))9m(?:$|[\s\-_/']|(?=\d))/i.test(p)) return { kind: "M9", year, sub: 3, months: 9 };
  if (/(?:^|[\s\-_/]|(?<=\d))6m(?:$|[\s\-_/']|(?=\d))/i.test(p)) return { kind: "M6", year, sub: 2, months: 6 };
  if (/(?:^|[\s\-_/]|(?<=\d))3m(?:$|[\s\-_/']|(?=\d))/i.test(p)) return { kind: "M3", year, sub: 1, months: 3 };
  if (/(?:^|[\s\-_/]|(?<=\d))ytd(?:$|[\s\-_/']|(?=\d))/i.test(p)) {
    const qYtd = p.match(/(?:^|\b|(?<=\d))(?:q([1-4])|([1-4])q)(?:\b|(?=\d)|(?=\s|$))/i);
    if (qYtd) {
      const q = Number(qYtd[1] ?? qYtd[2]);
      return { kind: "YTD", year, sub: q, months: q * 3 };
    }
    return { kind: "YTD", year, sub: 0, months: 12 };
  }
  if (/(?:^|[\s\-_/]|(?<=\d))(?:ltm|ttm)(?:$|[\s\-_/']|(?=\d))/i.test(p)) return { kind: "LTM", year, sub: 0, months: 12 };
  const qM = p.match(/(?:^|\b|(?<=\d))(?:q([1-4])|([1-4])q)(?:\b|(?=\d)|(?=\s|$))/i);
  if (qM) return { kind: "Q", year, sub: Number(qM[1] ?? qM[2]), months: 3 };
  const hM = p.match(/(?:^|\b|(?<=\d))(?:h([12])|([12])h)(?:\b|(?=\d)|(?=\s|$))/i);
  if (hM) return { kind: "H", year, sub: Number(hM[1] ?? hM[2]), months: 6 };
  if (year > 0) return { kind: "FY", year, sub: 0, months: 12 };
  return { kind: "OTHER", year: 0, sub: 0, months: 12 };
}

function periodChronoKey(period: string, idx: number): number {
  const dp = parseExplicitDateParts(period);
  if (dp) return dp.y * 10000 + dp.m * 100 + dp.d + idx * 0.0001;
  const info = parsePeriodInfo(period);
  if (info.year === 0) return 99990000 + idx;
  let sub = 1200;
  if (info.kind === "Q") sub = info.sub * 300;
  else if (info.kind === "H") sub = info.sub === 1 ? 600 : 1200;
  else if (info.kind === "M3") sub = 301;
  else if (info.kind === "M6") sub = 601;
  else if (info.kind === "M9") sub = 901;
  else if (info.kind === "YTD") sub = info.sub > 0 ? info.sub * 300 + 2 : 1150;
  return info.year * 10000 + sub + idx * 0.0001;
}

function areConsecutivePeriods(a: PeriodKindInfo, b: PeriodKindInfo): boolean {
  if (a.year === 0 || b.year === 0) return false;
  if (a.kind === "FY" && b.kind === "FY") return b.year === a.year + 1;
  if (a.kind === "Q" && b.kind === "Q") {
    return (b.year === a.year && b.sub === a.sub + 1) || (b.year === a.year + 1 && a.sub === 4 && b.sub === 1);
  }
  if (a.kind === "H" && b.kind === "H") {
    return (b.year === a.year && b.sub === a.sub + 1) || (b.year === a.year + 1 && a.sub === 2 && b.sub === 1);
  }
  return false;
}

type MarketplaceKey =
  | "ORDERS"
  | "AOV"
  | "GMV"
  | "GROSS_REV"
  | "GROSS_TAKE_RATE"
  | "INCENTIVES"
  | "NET_REV"
  | "NET_TAKE_RATE"
  | "BEG_CONSUMERS"
  | "NEW_CONSUMERS"
  | "CHURNED_CONSUMERS"
  | "END_CONSUMERS"
  | "ORDER_FREQ"
  | "ORDER_FREQ_MONTHLY"
  | "ORDER_FREQ_ANNUAL"
  | "VAR_FULFILL_COSTS"
  | "CONTRIB_PROFIT"
  | "CONTRIB_PER_ORDER"
  | "CONTRIB_GMV_PCT"
  | "CONTRIB_REV_PCT"
  | "SALES_MARKETING"
  | "SM_GMV_PCT"
  | "ADJ_EBITDA"
  | "EBITDA_GMV_PCT"
  | "EBITDA_REV_PCT";

interface ClassifiedMktRow {
  key: MarketplaceKey;
  priority: number;
  isGeneric?: boolean;
  isMonthlyFreq?: boolean;
  isAnnualizedFreq?: boolean;
}

function classifyMarketplaceRow(rawLabel: string): ClassifiedMktRow | null {
  const l = rawLabel.trim();
  if (!l || l.length > 130) return null;

  if (/\b(?:guidance|consensus|budget|forecast\s+range|target\s+range|note\s+\d|yoy|qoq|mom|bps\s+ch(?:g|ange)|delta\s+vs|variance|growth\s+rate|%\s+growth)\b/i.test(l)) {
    return null;
  }

  const hasPctMarker = /\(\s*%\s*\)|%|\bpct\b|\bbps\b/i.test(l);
  const isTotal = /\b(?:total|consolidated)\b/i.test(l);
  const isAdjusted = /\b(?:adjusted|non[- ]gaap|core)\b/i.test(l);
  const prio = isAdjusted ? 1 : isTotal ? 3 : 2;
  const hasPerOrder = /(?:\/|\bper\s+)(?:order|trip|ride|night|booking|delivery|transaction)\b/i.test(l);
  const hasMoneyScaleMarker = new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:in\\s+)?(?:trillions?|billions?|millions?|thousands?|'?000s?|tn|bn|mm|mn|[TBMK])|\\bin\\s+(?:trillions?|millions?|billions?|thousands?)\\b`, "i").test(l);

  const lClean = l
    .replace(
      /\(\s*(?:(?:(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\$|CN¥|[$€£¥₹₩]|USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\s*(?:\/(?:order|trip|ride|night|booking|delivery)|in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)|'?000s?|tn|bn|mm|mn|[TBMK])?|in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)|'?000s?|actuals?|exact|unscaled|%|bps|M|MM|Mn|B|K|orders?|trips?|nights?)\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();

  // RT71-07: Lower priority for segment-only rows (Mobility/Delivery/Freight) so Consolidated/Total always wins!
  const isSegmentPrefix = /^(?:mobility|delivery|freight|rides|eats|core\s+commerce)\s+/i.test(lClean);
  const segPrio = isSegmentPrefix ? 1 : prio;

  // 1. GMV / Gross Bookings / GMS (Etsy) / GTV (Instacart), Completed Orders / Trips / Nights, AOV / ADR
  if (
    /\b(?:gross\s+merchandise\s+(?:value|volume|sales)|gross\s+order\s+value|gross\s+transaction\s+value|gross\s+bookings?(?:\s+value)?|marketplace\s+(?:gmv|gov|gbv|gms|gtv)|\bgmv\b|\bgov\b|\bgbv\b|\bgms\b|\bgtv\b)\b/i.test(lClean) &&
    !hasPctMarker &&
    !hasPerOrder &&
    !/\b(?:per\s+|\/|%|of\s+(?:marketplace\s+)?(?:gmv|gov|gbv|gms|gtv|gross\s+bookings?)|margin|take\s+rate|share)\b/i.test(l)
  ) {
    return { key: "GMV", priority: segPrio };
  }
  if (
    /\b(?:average\s+order\s+value|average\s+basket\s+size|average\s+(?:gross\s+)?(?:booking|trip|ride|night(?:ly)?)\s+value|average\s+daily\s+rate|\badr\b|(?:gross\s+(?:bookings?|order\s+value|merchandise\s+value)|gmv|gov|gbv|gms|gtv)(?:\s*\([^)]*\))?\s*(?:per\s+|\/\s*)(?:trip|order|ride|night|booking|delivery)|\baov\b)\b/i.test(l) &&
    !hasPctMarker &&
    !hasMoneyScaleMarker
  ) {
    return { key: "AOV", priority: segPrio };
  }
  if (
    /\b(?:(?:total\s+|completed\s+)?(?:marketplace\s+)?orders?|(?:total\s+|completed\s+)?trips?|(?:total\s+)?rides?|(?:total\s+)?(?:booked\s+)?room\s+nights?|(?:total\s+)?nights?\s*(?:and|&)\s*(?:experiences?|seats?)\s+booked|(?:total\s+)?deliveries)\b/i.test(lClean) &&
    !hasPctMarker &&
    !hasPerOrder &&
    !/\b(?:cancel+ed|refunded|returned|rejected|vehicle|aircraft|truck|fleet|hardware|purchase|work|change|backlog|equipment|new|open|pending)\s+(?:orders?|deliveries)\b/i.test(lClean) &&
    !/\b(?:value|frequency|per\s+(?:consumer|buyer|user|mapc|month|year|quarter)|cost|revenue|margin|profit)\b/i.test(l)
  ) {
    return { key: "ORDERS", priority: segPrio };
  }

  // 2. Take Rates (Gross vs Net)
  if (/\b(?:gross\s+(?:marketplace\s+)?take\s+rate|gross\s+revenue\s+margin)\b/i.test(lClean) && !hasMoneyScaleMarker) {
    return { key: "GROSS_TAKE_RATE", priority: prio };
  }
  if (
    (/\b(?:(?:net\s+)?(?:marketplace\s+)?take\s+rate|revenue\s+margin(?:\s*(?:\(\s*)?(?:as\s+a\s+)?%\s+of\s+(?:marketplace\s+)?(?:gmv|gov|gbv|gms|gtv|gross\s+bookings?))?)\b/i.test(l) ||
      /\bnet\s+revenue\s*(?:\(\s*)?(?:as\s+a\s+)?%\s+of\s+(?:marketplace\s+)?(?:gmv|gov|gbv|gms|gtv|gross\s+bookings?)\b/i.test(l)) &&
    !hasMoneyScaleMarker
  ) {
    return { key: "NET_TAKE_RATE", priority: /\bnet\b/i.test(lClean) ? 3 : prio };
  }

  // 3. Contra-Revenue Incentives & Gross / Net Revenue Waterfall
  if (
    /\b(?:(?:driver|courier|dasher|partner|merchant|supplier|host|consumer|customer|shopper|rider|eater|promotional|marketplace)\s+(?:incentives?|promotions?|subsidies|discounts?)|contra[- ]revenue\s+incentives?|excess\s+driver\s+incentives?|loyalty\s+credits?)\b/i.test(lClean) &&
    !hasPctMarker &&
    !hasPerOrder &&
    !/\b(?:%|ratio|margin)\b/i.test(l)
  ) {
    return { key: "INCENTIVES", priority: prio };
  }
  if (
    /\b(?:gross\s+(?:marketplace\s+)?revenues?|gross\s+commissions?\s+and\s+fees?)\b/i.test(lClean) &&
    !hasPctMarker &&
    !hasPerOrder &&
    !/\b(?:excluding\s+incentives?|net\s+of\s+incentives?|margin|take\s+rate|profit)\b/i.test(l)
  ) {
    return { key: "GROSS_REV", priority: prio };
  }

  // 4. Active Consumers (MAPCs / Active Buyers) Rollforward & Order Frequency (RT71-03: split monthly/annual/period!)
  if (
    /\b(?:(?:annualized\s+|monthly\s+|quarterly\s+|annual\s+)?(?:order|trip|ride|booking)\s+frequency|(?:orders?|trips?|rides?)\s+per\s+(?:active\s+)?(?:consumer|buyer|user|rider|mapc|customer))\b/i.test(l) &&
    !hasPctMarker &&
    !hasMoneyScaleMarker
  ) {
    const isMonthlyFreq = /\b(?:monthly|per\s+month)\b|\/\s*mo(?:nth)?\b/i.test(l);
    const isAnnualizedFreq = /\b(?:annualized|annual|per\s+year)\b|\/\s*(?:yr|year)\b/i.test(l);
    const key: MarketplaceKey = isMonthlyFreq
      ? "ORDER_FREQ_MONTHLY"
      : isAnnualizedFreq
        ? "ORDER_FREQ_ANNUAL"
        : "ORDER_FREQ";
    return { key, priority: prio, isMonthlyFreq, isAnnualizedFreq };
  }
  const userNoun = "(?:active\\s+(?:consumers?|buyers?|users?|riders?|eaters?|customers?)|monthly\\s+active\\s+platform\\s+consumers?|mapcs?|mabs?)";
  if (new RegExp(`\\b(?:beginning|opening|starting)\\s+${userNoun}\\b`, "i").test(lClean) && !hasPctMarker) {
    return { key: "BEG_CONSUMERS", priority: prio };
  }
  if (new RegExp(`\\b(?:new|acquired|added|reactivated|new\\s+and\\s+reactivated|gross\\s+new)\\s+(?:${userNoun}|consumers?|buyers?|mapcs?)\\b`, "i").test(lClean) && !hasPctMarker) {
    return { key: "NEW_CONSUMERS", priority: prio };
  }
  if (new RegExp(`\\b(?:churned|lost|attrited|departed)\\s+(?:${userNoun}|consumers?|buyers?|mapcs?)\\b`, "i").test(lClean) && !hasPctMarker) {
    return { key: "CHURNED_CONSUMERS", priority: prio };
  }
  if (
    new RegExp(`\\b(?:(?:ending|closing|total)?\\s*${userNoun})\\b`, "i").test(lClean) &&
    !hasPctMarker &&
    !/\b(?:beginning|opening|starting|new|acquired|reactivated|churned|lost|per\s+|frequency|average|avg)\b/i.test(lClean)
  ) {
    return { key: "END_CONSUMERS", priority: /\b(?:ending|closing)\b/i.test(lClean) ? 3 : prio };
  }

  // 5. Contribution Profit, Variable Fulfillment Costs & Unit Economics (RT71-04: explicit GMV vs Net Revenue Contribution Margin!)
  if (
    /\b(?:contribution\s+(?:profit|margin)\s+per\s+(?:order|trip|ride|night|delivery|booking)|contribution\s+profit\s*\/\s*(?:order|trip|night))\b/i.test(l) &&
    !hasPctMarker &&
    !hasMoneyScaleMarker
  ) {
    return { key: "CONTRIB_PER_ORDER", priority: prio };
  }
  if (
    /\bcontribution\s+(?:profit|margin)\s*(?:\(\s*)?(?:as\s+a\s+)?%\s+of\s+(?:marketplace\s+)?(?:gmv|gov|gbv|gms|gtv|gross\s+bookings?)\b/i.test(l) &&
    !hasMoneyScaleMarker &&
    !/\b(?:revenue|sales)\b/i.test(l)
  ) {
    return { key: "CONTRIB_GMV_PCT", priority: prio };
  }
  if (
    /\bcontribution\s+margin\b/i.test(lClean) &&
    hasPctMarker &&
    !hasMoneyScaleMarker &&
    !/\b(?:gmv|gov|gbv|gms|gtv|gross\s+bookings?|gross\s+rev)\b/i.test(l)
  ) {
    return { key: "CONTRIB_REV_PCT", priority: prio };
  }
  if (
    /\b(?:variable\s+(?:fulfillment|delivery|direct|order|trip|marketplace)\s+costs?|direct\s+(?:fulfillment|delivery|insurance|support)\s+costs?|cost\s+of\s+revenue\s*\(variable\)|variable\s+costs?\s+of\s+revenue)\b/i.test(lClean) &&
    !hasPctMarker &&
    !hasPerOrder
  ) {
    return { key: "VAR_FULFILL_COSTS", priority: prio };
  }
  if (/\b(?:(?:total\s+)?contribution\s+profit)\b/i.test(lClean) && !hasPctMarker && !hasPerOrder) {
    return { key: "CONTRIB_PROFIT", priority: prio };
  }

  // 6. Sales & Marketing / CAC % of GMV & Adjusted EBITDA % of GMV / Net Revenue (RT71-07: allow parenthesized (% of GMV)!)
  if (
    /\b(?:(?:sales\s*(?:and|&)\s*marketing|s&m|marketing(?:\s*(?:and|&)\s*cac)?|consumer\s+acquisition)\s*(?:spend|cost|expense)?\s*(?:\(\s*)?(?:as\s+a\s+)?%\s+of\s+(?:marketplace\s+)?(?:gmv|gov|gbv|gms|gtv|gross\s+bookings?)|s&m\s*\/\s*(?:gmv|gov|gbv|gms|gtv))\b/i.test(l) &&
    !hasMoneyScaleMarker
  ) {
    return { key: "SM_GMV_PCT", priority: prio };
  }
  if (/\b(?:sales\s*(?:and|&)\s*marketing(?:\s+expense)?|marketing\s+and\s+consumer\s+acquisition|s&m\s+expense)\b/i.test(lClean) && !hasPctMarker && !hasPerOrder) {
    return { key: "SALES_MARKETING", priority: prio, isGeneric: true };
  }
  if (
    /\b(?:(?:adjusted\s+)?ebitda\s+(?:margin\s+)?(?:\(\s*)?(?:as\s+a\s+)?%\s+of\s+(?:marketplace\s+)?(?:gmv|gov|gbv|gms|gtv|gross\s+bookings?)|(?:adjusted\s+)?ebitda\s*\/\s*(?:gmv|gov|gbv|gms|gtv|gross\s+bookings?))\b/i.test(l) &&
    !hasMoneyScaleMarker
  ) {
    return { key: "EBITDA_GMV_PCT", priority: prio };
  }
  if (
    /\b(?:(?:adjusted\s+)?ebitda\s+margin(?:\s*(?:\(\s*)?(?:as\s+a\s+)?%\s+of\s+(?:net\s+)?rev(?:enue)?)?)\b/i.test(lClean) &&
    !hasMoneyScaleMarker &&
    !/\b(?:gmv|gov|gbv|gms|gtv|gross\s+bookings?|gross\s+rev(?:enue)?)\b/i.test(l)
  ) {
    return { key: "EBITDA_REV_PCT", priority: isAdjusted ? 3 : prio, isGeneric: true };
  }
  if (/\b(?:(?:adjusted\s+|operating\s+)?ebitda)\b/i.test(lClean) && !hasPctMarker && !hasPerOrder && !/\bmargin\b/i.test(l)) {
    return { key: "ADJ_EBITDA", priority: isAdjusted ? 3 : prio, isGeneric: true };
  }
  if (
    (/\b(?:(?:total\s+|consolidated\s+)?(?:net\s+)?(?:marketplace\s+)?revenues?|total\s+net\s+sales|gross\s+revenue\s+(?:excluding|net\s+of)\s+incentives?)\b/i.test(lClean) || /^revenues?$/i.test(lClean)) &&
    !hasPctMarker &&
    !hasPerOrder &&
    (!/\bgross\s+rev/i.test(l) || /\b(?:excluding|net\s+of)\s+incentives?\b/i.test(l)) &&
    !/\b(?:cost(?:\s+of)?|margin|ratio|growth|take\s+rate)\b/i.test(l)
  ) {
    return { key: "NET_REV", priority: /\bnet\b|excluding\s+incentives/i.test(lClean) ? 3 : prio, isGeneric: true };
  }

  return null;
}

const PCT_KEYS = new Set<MarketplaceKey>(["GROSS_TAKE_RATE", "NET_TAKE_RATE", "CONTRIB_GMV_PCT", "CONTRIB_REV_PCT", "SM_GMV_PCT", "EBITDA_GMV_PCT", "EBITDA_REV_PCT"]);
const MONEY_KEYS = new Set<MarketplaceKey>(["GMV", "GROSS_REV", "INCENTIVES", "NET_REV", "VAR_FULFILL_COSTS", "CONTRIB_PROFIT", "SALES_MARKETING", "ADJ_EBITDA"]);
const UNIT_MONEY_KEYS = new Set<MarketplaceKey>(["AOV", "CONTRIB_PER_ORDER"]);
const ORDER_COUNT_KEYS = new Set<MarketplaceKey>(["ORDERS"]);
const USER_COUNT_KEYS = new Set<MarketplaceKey>(["BEG_CONSUMERS", "NEW_CONSUMERS", "CHURNED_CONSUMERS", "END_CONSUMERS"]);
const RATIO_KEYS = new Set<MarketplaceKey>(["ORDER_FREQ", "ORDER_FREQ_MONTHLY", "ORDER_FREQ_ANNUAL"]);

const UNMISTAKABLE_MKT_KEYS = new Set<MarketplaceKey>([
  "GMV",
  "AOV",
  "ORDERS",
  "GROSS_TAKE_RATE",
  "NET_TAKE_RATE",
  "INCENTIVES",
  "BEG_CONSUMERS",
  "NEW_CONSUMERS",
  "CHURNED_CONSUMERS",
  "END_CONSUMERS",
  "ORDER_FREQ",
  "ORDER_FREQ_MONTHLY",
  "ORDER_FREQ_ANNUAL",
  "CONTRIB_PER_ORDER",
  "CONTRIB_GMV_PCT",
  "SM_GMV_PCT",
  "EBITDA_GMV_PCT",
]);

interface ExtractedRow {
  row: number;
  label: string;
  classified: ClassifiedMktRow;
  sectionMoneyScale: number;
  sectionOrderScale: number;
  sectionUserScale: number;
  sectionCcy: string;
}

function getRowString(sheet: XlsxSheetModel, row: number, col: number): string {
  const cell = sheet.cells.get(`${colToLetter(col)}${row}`);
  const v = cellEffectiveValue(cell);
  if (v === undefined || v === null) return "";
  return String(v).trim();
}

function isNonMarketplaceSheet(sheetName: string, bannerText: string, rows: ExtractedRow[], numericDataLabels = ""): boolean {
  const unmistakable = rows.some((r) => !r.classified.isGeneric && UNMISTAKABLE_MKT_KEYS.has(r.classified.key));
  const hasStrongMarketplaceRow = rows.some((r) =>
    ["GMV", "GROSS_TAKE_RATE", "NET_TAKE_RATE", "CONTRIB_PER_ORDER", "CONTRIB_GMV_PCT", "SM_GMV_PCT", "EBITDA_GMV_PCT"].includes(r.classified.key),
  );
  const combined = `${sheetName} ${bannerText}`;
  const allDataText = `${combined} ${numericDataLabels}`;
  const hasExplicitBanner =
    /\b(?:marketplace|ride[- ]?shar(?:ing|e)|food\s+delivery|gig\s+platform|two[- ]sided\s+platform|gross\s+bookings|gross\s+merchandise|gross\s+transaction\s+value|uber\b|doordash|airbnb|booking\s+holdings|expedia|mercadolibre|etsy|instacart|deliveroo|grab\s+holdings|lyft\b)\b/i.test(
      combined,
    );
  // RT71-02 & RT71-06: Strictly reject non-marketplace sectors (SaaS spelled out, Pure Payments/Acquiring, Gaming, Parcel/Freight, Retail Store Count, Auto OEM, Hotels RevPAR/Occupancy, etc.)
  // while NEVER falsely rejecting Airbnb (ADR + Nights & Experiences Booked / GBV) or MercadoLibre (GMV + TPV)!
  const isStrictOtherSector =
    /\b(?:arr\b|mrr\b|ndr\b|net\s+dollar\s+retention|saas\b|annual\s+recurring\s+revenue|monthly\s+recurring\s+revenue|software[- ]as[- ]a[- ]service|cloud\s+software|interchange\s+fees?|vamp\s+fraud|merchant\s+acquiring|same[- ]store\s+sales|\bsssg\b|comp\s+store|comparable\s+sales|store\s+count|revpar\b|hotel\s+rooms?|ecpm\b|impressions\b|asc\s*926|mobile\s+gam(?:e|ing)|\bgaming\b|roblox|\bdau\b|\bmau\b|arpdau|arppu|parcel\s+express|freight\s+logistics|trucking|ton[- ]?miles?|\bteu\b|\bfeu\b|vehicle\s+deliveries|aircraft\s+deliveries|ev\s+automotive|auto(?:motive)?\s+oem|book[- ]to[- ]bill|order\s+backlog|crack\s+spread|mbpd\b|nameplate\s+capacity|cet1\b|basel\s*iii|ffo\b|reit\b|asc\s*932|smog\b|pv[- ]?10|asm\b|prasm\b|casm\b|rate\s+base|wafer\s+asp|funded\s+backlog|medical\s+loss\s+ratio|aum\b|net\s+new\s+assets|darts\b|fleet\s+oec|crop\s+yield)\b/i.test(
      allDataText,
    );
  if (isStrictOtherSector) return true;
  // Pure TPV-only payments sheet without strong marketplace GMV/Take-Rate rows -> reject!
  if (/\b(?:tpv\b|total\s+payment\s+volume)\b/i.test(allDataText) && !hasStrongMarketplaceRow) return true;
  if (!unmistakable && !hasExplicitBanner) return true;
  return false;
}

export function runMarketplaceGigAudit(
  input: {
    pdfModel?: PdfExtractionResult;
    xlsxModel?: XlsxWorkbookModel;
  },
  opts?: MarketplaceAuditOptions,
): MarketplaceAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "Workbook";
  const warnings: string[] = [];
  const checks: MarketplaceAuditCheck[] = [];
  const schedule: MarketplacePeriodSchedule[] = [];
  let checkSeq = 0;

  const addWarning = (w: string) => {
    if (!warnings.includes(w)) warnings.push(w);
  };

  if (!input.xlsxModel) {
    addWarning("Marketplace, Ride-Sharing & Gig Platform audit requires an .xlsx, .csv, or .tsv workbook.");
    return {
      sourceName,
      currency: opts?.currency ? opts.currency.trim().toUpperCase() : "USD",
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: {
        standardLabel: "Institutional Marketplace, Ride-Sharing, Food Delivery & Two-Sided Gig Platform Economics",
        periodCount: 0,
      },
      schedule: [],
      checks: [],
      warnings,
    };
  }

  const userMat =
    opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0
      ? opts.materiality
      : undefined;
  const userCcy = opts?.currency ? opts.currency.trim().toUpperCase() : undefined;

  let workbookCurrency = userCcy ?? "USD";
  let currencyDetected = Boolean(userCcy);

  for (const sheet of input.xlsxModel.sheets) {
    if (sheet.name.startsWith("_Crossfoot_")) continue;

    let headerRow = -1;
    let labelCol = 1;
    let periodCols: Array<{ col: number; label: string }> = [];
    let headerLabelText = "";

    for (let r = 1; r <= Math.min(sheet.rowCount, 18); r++) {
      const found: Array<{ col: number; label: string }> = [];
      for (let c = 1; c <= Math.min(sheet.colCount, 28); c++) {
        const txt = getRowString(sheet, r, c);
        if (isPeriodHeader(txt)) found.push({ col: c, label: txt });
      }
      if (found.length >= 1) {
        headerRow = r;
        periodCols = found;
        const firstPCol = found[0]!.col;
        for (let c = 1; c < firstPCol; c++) {
          const t = getRowString(sheet, r, c);
          if (t) {
            labelCol = c;
            headerLabelText += " " + t;
            break;
          }
        }
        break;
      }
    }

    if (headerRow === -1 || periodCols.length === 0) continue;

    // Scan banner strictly above headerRow + headerLabelText (footnotes below never pollute!)
    let bannerText = sheet.name;
    let sheetCcy: string | undefined = userCcy;
    let sheetMoneyScale: number | undefined;
    let sheetOrderScale: number | undefined;
    let sheetUserScale: number | undefined;

    for (let r = 1; r < headerRow; r++) {
      for (let c = 1; c <= Math.min(sheet.colCount, 10); c++) {
        const txt = getRowString(sheet, r, c);
        if (!txt) continue;
        bannerText += " " + txt;
        if (!sheetCcy) sheetCcy = inferCurrencyFromText(txt);
        if (sheetOrderScale === undefined) sheetOrderScale = inferOrderScaleFromText(txt);
        if (sheetUserScale === undefined) sheetUserScale = inferUserScaleFromText(txt);
        if (sheetMoneyScale === undefined) {
          sheetMoneyScale = inferMoneyScaleFromText(stripNonMoneyScaleClauses(txt));
        }
      }
    }
    if (headerLabelText) {
      bannerText += " " + headerLabelText;
      if (!sheetCcy) sheetCcy = inferCurrencyFromText(headerLabelText);
      if (sheetOrderScale === undefined) sheetOrderScale = inferOrderScaleFromText(headerLabelText);
      if (sheetUserScale === undefined) sheetUserScale = inferUserScaleFromText(headerLabelText);
      if (sheetMoneyScale === undefined) {
        sheetMoneyScale = inferMoneyScaleFromText(stripNonMoneyScaleClauses(headerLabelText));
      }
    }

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
    const neutralScale = inferNeutralTableScale(bannerText);
    const baseMoneyScale = sheetMoneyScale ?? neutralScale ?? 1;
    const baseOrderScale = sheetOrderScale ?? neutralScale ?? 1;
    const baseUserScale = sheetUserScale ?? neutralScale ?? 1;

    const extractedRows: ExtractedRow[] = [];
    const numericDataLabels: string[] = [];
    let curMoneyScale = baseMoneyScale;
    let curOrderScale = baseOrderScale;
    let curUserScale = baseUserScale;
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
        if (/^\s*(?:note|footnote|source)\b/i.test(label)) continue;
        const subOrd = inferOrderScaleFromText(label);
        const subUsr = inferUserScaleFromText(label);
        const hasExplicitMoneyCcy = new RegExp(CCY_TOK, "i").test(label);
        const subMoney = hasExplicitMoneyCcy ? inferMoneyScaleFromText(stripNonMoneyScaleClauses(label)) : undefined;
        const isStructuralCcy = new RegExp(`\\([^)]*${CCY_TOK}[^)]*\\)|\\bin\\s+(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\\b`, "i").test(label);
        const subCcy = isStructuralCcy ? inferCurrencyFromText(label) : undefined;
        if (subOrd !== undefined) curOrderScale = subOrd;
        if (subUsr !== undefined) curUserScale = subUsr;
        if (subMoney !== undefined) curMoneyScale = subMoney;
        if (subCcy) curSectionCcy = subCcy;
        continue;
      }

      numericDataLabels.push(label);
      const classified = classifyMarketplaceRow(label);
      if (!classified) continue;

      extractedRows.push({
        row: r,
        label,
        classified,
        sectionMoneyScale: curMoneyScale,
        sectionOrderScale: curOrderScale,
        sectionUserScale: curUserScale,
        sectionCcy: curSectionCcy,
      });
    }

    if (isNonMarketplaceSheet(sheet.name, bannerText, extractedRows, numericDataLabels.join(" "))) continue;

    let finalSheetCcy = resolvedSheetCcy;
    if (!sheetCcy) {
      const ccyCounts = new Map<string, number>();
      for (const er of extractedRows) {
        const rowC = inferCurrencyFromText(er.label);
        if (rowC) ccyCounts.set(rowC, (ccyCounts.get(rowC) ?? 0) + 1);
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

    // Sheet-level whole-percent voting
    let sheetWholePctVotes = 0;
    let sheetDecPctVotes = 0;
    for (const pc of periodCols) {
      for (const er of extractedRows) {
        if (!PCT_KEYS.has(er.classified.key)) continue;
        const cell = sheet.cells.get(`${colToLetter(pc.col)}${er.row}`);
        if (!cell || cellHasRealPercentFmt(cell)) continue;
        const parsed = parseNumericWithCurrency(cell);
        if (parsed.value === undefined || parsed.isZeroDash || parsed.hadPercentSign || parsed.hadBps || /\bbps\b/i.test(er.label)) continue;
        const av = Math.abs(parsed.value);
        if (av > 1.0 && av <= 100) sheetWholePctVotes += 3;
        else if (av > 0 && av <= 1.0) sheetDecPctVotes += 2;
      }
    }
    const sheetUsesWholePct = sheetWholePctVotes > 0 && sheetWholePctVotes >= sheetDecPctVotes;

    const sortedPeriodCols = [...periodCols].sort(
      (a, b) => periodChronoKey(a.label, a.col) - periodChronoKey(b.label, b.col),
    );
    const expDateParts = sortedPeriodCols.map((c) => parseExplicitDateParts(c.label));
    const nonNullDates = expDateParts.filter((x): x is NonNullable<typeof x> => Boolean(x));
    const dateDeltas: number[] = [];
    for (let i = 1; i < expDateParts.length; i++) {
      const a = expDateParts[i - 1];
      const b = expDateParts[i];
      if (a && b) {
        const dd = Math.round((b.ms - a.ms) / 86_400_000);
        if (dd > 20 && dd < 400) dateDeltas.push(dd);
      }
    }
    const minExpDateDelta = dateDeltas.length > 0 ? Math.min(...dateDeltas) : undefined;
    const allSameMonthAnnual =
      dateDeltas.length > 0 &&
      dateDeltas.every((d) => d >= 350 && d <= 380) &&
      new Set(nonNullDates.map((x) => x.m)).size === 1;

    // Series-grouped prior ending consumers for carryforward proof
    const priorEndBySeries = new Map<string, { period: string; pInfo: PeriodKindInfo; val: number; ref: MarketplaceCellRef; scale: number }>();

    for (let pcIdx = 0; pcIdx < sortedPeriodCols.length; pcIdx++) {
      const pc = sortedPeriodCols[pcIdx]!;
      const rawPInfo = parsePeriodInfo(pc.label);
      const dp = expDateParts[pcIdx];
      let pInfo: PeriodKindInfo = rawPInfo;
      if (dp) {
        const isQuarterlyDate =
          !allSameMonthAnnual &&
          ((minExpDateDelta !== undefined && minExpDateDelta >= 75 && minExpDateDelta <= 105) ||
            (minExpDateDelta === undefined && (dp.m === 3 || dp.m === 6 || dp.m === 9)));
        const isHalfDate =
          !allSameMonthAnnual &&
          !isQuarterlyDate &&
          minExpDateDelta !== undefined &&
          minExpDateDelta >= 165 &&
          minExpDateDelta <= 200;
        if (isQuarterlyDate) pInfo = { kind: "Q", year: dp.y, sub: Math.ceil(dp.m / 3), months: 3 };
        else if (isHalfDate) pInfo = { kind: "H", year: dp.y, sub: dp.m <= 6 ? 1 : 2, months: 6 };
      }

      interface ValEntry {
        value: number;
        ref: MarketplaceCellRef;
        priority: number;
        scale: number;
        isMonthlyFreq?: boolean;
        isAnnualizedFreq?: boolean;
      }

      const vals = new Map<MarketplaceKey, ValEntry>();
      const errKeys = new Map<MarketplaceKey, { code: string; ref: MarketplaceCellRef }>();

      for (const er of extractedRows) {
        const addr = `${colToLetter(pc.col)}${er.row}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const ref: MarketplaceCellRef = { sheet: sheet.name, address: addr, label: er.label };
        const ec = cellErrorCode(cell);
        if (ec) {
          if (!errKeys.has(er.classified.key)) errKeys.set(er.classified.key, { code: ec, ref });
          continue;
        }
        const parsed = parseNumericWithCurrency(cell);
        if (parsed.value === undefined) continue;

        let v = parsed.value;
        let usedScale = 1;
        const key = er.classified.key;

        if (PCT_KEYS.has(key)) {
          if (parsed.hadBps || /\bbps\b/i.test(er.label)) {
            v = v / 10000;
          } else if (parsed.hadPercentSign) {
            v = v / 100;
          } else if (!cellHasRealPercentFmt(cell) && (sheetUsesWholePct || Math.abs(v) > 1.0)) {
            v = v / 100;
          }
        } else if (MONEY_KEYS.has(key)) {
          if (parsed.inlineScale === undefined) {
            const rowScale = inferMoneyScaleFromText(stripNonMoneyScaleClauses(er.label));
            usedScale = rowScale ?? er.sectionMoneyScale;
            v = v * usedScale;
          } else {
            usedScale = parsed.inlineScale;
          }
        } else if (ORDER_COUNT_KEYS.has(key)) {
          if (parsed.inlineScale === undefined) {
            const rowScale = inferRowCountScale(er.label);
            usedScale = rowScale ?? er.sectionOrderScale;
            v = v * usedScale;
          } else {
            usedScale = parsed.inlineScale;
          }
        } else if (USER_COUNT_KEYS.has(key)) {
          if (parsed.inlineScale === undefined) {
            const rowScale = inferRowCountScale(er.label);
            usedScale = rowScale ?? er.sectionUserScale;
            v = v * usedScale;
          } else {
            usedScale = parsed.inlineScale;
          }
        } else if (UNIT_MONEY_KEYS.has(key) || RATIO_KEYS.has(key)) {
          usedScale = 1;
        }

        const existing = vals.get(key);
        if (!existing || er.classified.priority > existing.priority) {
          vals.set(key, {
            value: v,
            ref,
            priority: er.classified.priority,
            scale: usedScale,
            isMonthlyFreq: er.classified.isMonthlyFreq,
            isAnnualizedFreq: er.classified.isAnnualizedFreq,
          });
        }
      }

      if (vals.size === 0 && errKeys.size === 0) continue;

      const pushCheck = (
        accountKey: string,
        label: string,
        expected: number | string,
        actual: number | string,
        unit: MarketplaceCheckUnit,
        status: MarketplaceCheckStatus,
        detail: string,
        refs: MarketplaceCellRef[],
        variance?: number,
      ) => {
        checkSeq++;
        checks.push({
          id: `MKT-${checkSeq}`,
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

      for (const [k, ek] of errKeys) {
        pushCheck(
          `MKT_ERR_${k}`,
          `Formula Error in ${k} (${pc.label})`,
          "Finite numeric value",
          ek.code,
          "CURRENCY",
          "FAIL",
          `Cell ${ek.ref.sheet}!${ek.ref.address} (${ek.ref.label ?? k}) evaluated to spreadsheet error ${ek.code}.`,
          [ek.ref],
        );
      }

      const ordersE = vals.get("ORDERS");
      const aovE = vals.get("AOV");
      const gmvE = vals.get("GMV");
      const grossRevE = vals.get("GROSS_REV");
      const grossTakeE = vals.get("GROSS_TAKE_RATE");
      const incE = vals.get("INCENTIVES");
      const netRevE = vals.get("NET_REV");
      const netTakeE = vals.get("NET_TAKE_RATE");
      const begUsrE = vals.get("BEG_CONSUMERS");
      const newUsrE = vals.get("NEW_CONSUMERS");
      const churnUsrE = vals.get("CHURNED_CONSUMERS");
      const endUsrE = vals.get("END_CONSUMERS");
      const freqE = vals.get("ORDER_FREQ");
      const freqMonthlyE = vals.get("ORDER_FREQ_MONTHLY");
      const freqAnnualE = vals.get("ORDER_FREQ_ANNUAL");
      const varCostE = vals.get("VAR_FULFILL_COSTS");
      const contribE = vals.get("CONTRIB_PROFIT");
      const contribPerOrdE = vals.get("CONTRIB_PER_ORDER");
      const contribGmvPctE = vals.get("CONTRIB_GMV_PCT");
      const contribRevPctE = vals.get("CONTRIB_REV_PCT");
      const smE = vals.get("SALES_MARKETING");
      const smGmvPctE = vals.get("SM_GMV_PCT");
      const ebitdaE = vals.get("ADJ_EBITDA");
      const ebitdaGmvPctE = vals.get("EBITDA_GMV_PCT");
      const ebitdaRevPctE = vals.get("EBITDA_REV_PCT");

      const moneyTol = userMat !== undefined ? Math.max(userMat, 1e-6) : Math.max(100, baseMoneyScale * 0.015);
      const localMoneyTol = (...entries: Array<ValEntry | undefined>) => {
        if (userMat !== undefined) return Math.max(userMat, 1e-6);
        const maxS = Math.max(baseMoneyScale, ...entries.map((e) => e?.scale ?? 1));
        return Math.max(100, maxS * 0.015);
      };
      const pctTol = 0.0025; // 25 bps rounding tolerance
      const unitMoneyTol = 0.05; // $0.05/order tolerance

      // Domain guards
      let ordersInvalid = false;
      let aovInvalid = false;
      let gmvInvalid = false;
      let grossTakeInvalid = false;
      let netTakeInvalid = false;
      let begUsrInvalid = false;
      let newUsrInvalid = false;
      let endUsrInvalid = false;
      let smInvalid = false;

      if (ordersE && ordersE.value < 0) {
        ordersInvalid = true;
        pushCheck("MKT_ORDERS_DOMAIN_ERR", `Negative Completed Orders / Trips (${pc.label})`, ">= 0", ordersE.value, "COUNT", "FAIL", `Completed Orders/Trips (${formatCount(ordersE.value)}) cannot be negative.`, [ordersE.ref]);
      }
      if (aovE && aovE.value < 0) {
        aovInvalid = true;
        pushCheck("MKT_AOV_DOMAIN_ERR", `Negative Average Order Value (${pc.label})`, ">= 0", aovE.value, "UNIT_MONEY", "FAIL", `AOV (${formatMarketplaceUnitMoney(aovE.value, finalSheetCcy)}) cannot be negative.`, [aovE.ref]);
      }
      if (gmvE && gmvE.value < 0) {
        gmvInvalid = true;
        pushCheck("MKT_GMV_DOMAIN_ERR", `Negative Gross Bookings / GMV (${pc.label})`, ">= 0", gmvE.value, "CURRENCY", "FAIL", `GMV / Gross Bookings (${formatMarketplaceMoney(gmvE.value, finalSheetCcy)}) cannot be negative.`, [gmvE.ref]);
      }
      if (grossTakeE && (grossTakeE.value < 0 || grossTakeE.value > 1.0)) {
        grossTakeInvalid = true;
        pushCheck("MKT_GROSS_TAKE_DOMAIN_ERR", `Gross Take Rate Out of Bounds (${pc.label})`, "0.00% .. 100.00%", grossTakeE.value, "PERCENT", "FAIL", `Gross Take Rate (${(grossTakeE.value * 100).toFixed(2)}%) is outside [0%, 100%].`, [grossTakeE.ref]);
      }
      if (netTakeE && (netTakeE.value < -0.5 || netTakeE.value > 1.0)) {
        netTakeInvalid = true;
        pushCheck("MKT_NET_TAKE_DOMAIN_ERR", `Net Take Rate Out of Bounds (${pc.label})`, "-50.00% .. 100.00%", netTakeE.value, "PERCENT", "FAIL", `Net Take Rate (${(netTakeE.value * 100).toFixed(2)}%) is outside [-50%, 100%].`, [netTakeE.ref]);
      }
      if (begUsrE && begUsrE.value < 0) {
        begUsrInvalid = true;
        pushCheck("MKT_BEG_MAPC_DOMAIN_ERR", `Negative Beginning Active Consumers (${pc.label})`, ">= 0", begUsrE.value, "COUNT", "FAIL", `Beginning Active Consumers (${formatCount(begUsrE.value)}) cannot be negative.`, [begUsrE.ref]);
      }
      if (newUsrE && newUsrE.value < 0) {
        newUsrInvalid = true;
        pushCheck("MKT_NEW_MAPC_DOMAIN_ERR", `Negative New Active Consumers (${pc.label})`, ">= 0", newUsrE.value, "COUNT", "FAIL", `New Active Consumers (${formatCount(newUsrE.value)}) cannot be negative.`, [newUsrE.ref]);
      }
      if (endUsrE && endUsrE.value < 0) {
        endUsrInvalid = true;
        pushCheck("MKT_MAPC_DOMAIN_ERR", `Negative Active Consumers / MAPCs (${pc.label})`, ">= 0", endUsrE.value, "COUNT", "FAIL", `Active Consumers (${formatCount(endUsrE.value)}) cannot be negative.`, [endUsrE.ref]);
      }
      for (const fe of [freqE, freqMonthlyE, freqAnnualE]) {
        if (fe && fe.value < 0) {
          pushCheck("MKT_FREQ_DOMAIN_ERR", `Negative Order Frequency (${pc.label})`, ">= 0", fe.value, "RATIO", "FAIL", `Order Frequency (${fe.value.toFixed(2)}x) cannot be negative.`, [fe.ref]);
        }
      }
      if (smE && smE.value < 0) {
        smInvalid = true;
        pushCheck("MKT_SM_DOMAIN_ERR", `Negative Sales & Marketing Spend (${pc.label})`, ">= 0", smE.value, "CURRENCY", "FAIL", `Sales & Marketing (${formatMarketplaceMoney(smE.value, finalSheetCcy)}) cannot be negative.`, [smE.ref]);
      }

      // 1. GMV / Gross Bookings = Orders × AOV Proof
      if (ordersE && !ordersInvalid && aovE && !aovInvalid && gmvE && !gmvInvalid) {
        const expGmv = ordersE.value * aovE.value;
        const diff = gmvE.value - expGmv;
        const tol =
          userMat !== undefined
            ? Math.max(userMat, 1e-6)
            : Math.max(localMoneyTol(gmvE), 0.005 * Math.max(Math.abs(expGmv), Math.abs(gmvE.value)));
        pushCheck(
          "MKT_GMV_ORDERS_AOV_PROOF",
          `Gross Bookings / GMV (Orders × AOV) Proof (${pc.label})`,
          expGmv,
          gmvE.value,
          "CURRENCY",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `Orders/Trips (${formatCount(ordersE.value)}) × AOV (${formatMarketplaceUnitMoney(aovE.value, finalSheetCcy)}) = ${formatMarketplaceMoney(expGmv, finalSheetCcy)} vs reported GMV ${formatMarketplaceMoney(gmvE.value, finalSheetCcy)}.`,
          [ordersE.ref, aovE.ref, gmvE.ref],
          diff,
        );
      }

      // 2. Gross Take Rate = Gross Revenue / GMV Proof
      if (grossRevE && gmvE && !gmvInvalid && gmvE.value > 0 && grossTakeE && !grossTakeInvalid) {
        const expGt = grossRevE.value / gmvE.value;
        const diff = grossTakeE.value - expGt;
        pushCheck(
          "MKT_GROSS_TAKE_RATE_PROOF",
          `Gross Marketplace Take Rate Proof (${pc.label})`,
          expGt,
          grossTakeE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Gross Revenue (${formatMarketplaceMoney(grossRevE.value, finalSheetCcy)}) / GMV (${formatMarketplaceMoney(gmvE.value, finalSheetCcy)}) = ${(expGt * 100).toFixed(2)}% vs reported ${(grossTakeE.value * 100).toFixed(2)}%.`,
          [grossRevE.ref, gmvE.ref, grossTakeE.ref],
          diff,
        );
      }

      // 3. Net Revenue Contra-Revenue Waterfall: Gross Revenue − Incentives = Net Revenue
      if (grossRevE && incE && netRevE) {
        const incMag = Math.abs(incE.value);
        const expNet = grossRevE.value - incMag;
        const diff = netRevE.value - expNet;
        const tol = localMoneyTol(grossRevE, incE, netRevE);
        pushCheck(
          "MKT_NET_REV_WATERFALL_PROOF",
          `Net Revenue Contra-Revenue Waterfall Proof (${pc.label})`,
          expNet,
          netRevE.value,
          "CURRENCY",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `Gross Revenue (${formatMarketplaceMoney(grossRevE.value, finalSheetCcy)}) − Driver/Consumer Incentives (${formatMarketplaceMoney(incMag, finalSheetCcy)}) = ${formatMarketplaceMoney(expNet, finalSheetCcy)} vs reported Net Revenue ${formatMarketplaceMoney(netRevE.value, finalSheetCcy)}.`,
          [grossRevE.ref, incE.ref, netRevE.ref],
          diff,
        );
      }

      // 4. Net Take Rate = Net Revenue / GMV Proof
      if (netRevE && gmvE && !gmvInvalid && gmvE.value > 0 && netTakeE && !netTakeInvalid) {
        const expNt = netRevE.value / gmvE.value;
        const diff = netTakeE.value - expNt;
        pushCheck(
          "MKT_NET_TAKE_RATE_PROOF",
          `Net Marketplace Take Rate Proof (${pc.label})`,
          expNt,
          netTakeE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Net Revenue (${formatMarketplaceMoney(netRevE.value, finalSheetCcy)}) / GMV (${formatMarketplaceMoney(gmvE.value, finalSheetCcy)}) = ${(expNt * 100).toFixed(2)}% vs reported ${(netTakeE.value * 100).toFixed(2)}%.`,
          [netRevE.ref, gmvE.ref, netTakeE.ref],
          diff,
        );
      }

      // 5. Buyer / Consumer Order Frequency Proof(s): Period, Monthly & Annualized (RT71-03: verify ALL present frequency rows!)
      if (ordersE && !ordersInvalid && endUsrE && !endUsrInvalid && endUsrE.value > 0) {
        const rawRatio = ordersE.value / endUsrE.value;
        for (const [fe, mode] of [
          [freqE, "PERIOD"],
          [freqMonthlyE, "MONTHLY"],
          [freqAnnualE, "ANNUAL"],
        ] as const) {
          if (!fe || fe.value < 0) continue;
          const expFreq =
            mode === "MONTHLY"
              ? rawRatio / Math.max(1, pInfo.months)
              : mode === "ANNUAL" && pInfo.months < 12
                ? rawRatio * (12 / pInfo.months)
                : rawRatio;
          const diff = fe.value - expFreq;
          const tol = Math.max(0.05, 0.015 * Math.max(Math.abs(expFreq), Math.abs(fe.value)));
          const modeLabel = mode === "MONTHLY" ? "Monthly " : mode === "ANNUAL" ? "Annualized " : "";
          pushCheck(
            "MKT_ORDER_FREQ_PROOF",
            `${modeLabel}Active Consumer Order Frequency Proof (${pc.label})`,
            expFreq,
            fe.value,
            "RATIO",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Orders (${formatCount(ordersE.value)}) / Active Consumers (${formatCount(endUsrE.value)})${mode === "MONTHLY" ? ` ÷ ${pInfo.months} mos` : mode === "ANNUAL" && pInfo.months < 12 ? ` × (12/${pInfo.months})` : ""} = ${expFreq.toFixed(2)}x vs reported ${fe.value.toFixed(2)}x.`,
            [ordersE.ref, endUsrE.ref, fe.ref],
            diff,
          );
        }
      }

      // 6. Active Consumers (MAPCs / Active Buyers) Rollforward Proof: Beg + New − Churned = End
      if (begUsrE && !begUsrInvalid && newUsrE && !newUsrInvalid && churnUsrE && endUsrE && !endUsrInvalid) {
        const churnMag = Math.abs(churnUsrE.value);
        const expEnd = begUsrE.value + newUsrE.value - churnMag;
        const diff = endUsrE.value - expEnd;
        const tol = Math.max(10, Math.max(begUsrE.scale, endUsrE.scale) * 0.015);
        pushCheck(
          "MKT_MAPC_ROLLFORWARD_PROOF",
          `Active Consumers / MAPCs Rollforward Proof (${pc.label})`,
          expEnd,
          endUsrE.value,
          "COUNT",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `Beginning (${formatCount(begUsrE.value)}) + New/Reactivated (${formatCount(newUsrE.value)}) − Churned (${formatCount(churnMag)}) = ${formatCount(expEnd)} vs Ending ${formatCount(endUsrE.value)}.`,
          [begUsrE.ref, newUsrE.ref, churnUsrE.ref, endUsrE.ref],
          diff,
        );
      }

      // 7. Series-Grouped Active Consumers Carryforward Proof: Prior Ending = Current Beginning
      const seriesKey = pInfo.kind;
      const priorEnd = priorEndBySeries.get(seriesKey);
      if (begUsrE && priorEnd && areConsecutivePeriods(priorEnd.pInfo, pInfo)) {
        const diff = begUsrE.value - priorEnd.val;
        const tol = Math.max(10, Math.max(priorEnd.scale, begUsrE.scale) * 0.015);
        pushCheck(
          "MKT_MAPC_CARRYFORWARD_PROOF",
          `Active Consumers Carryforward (${priorEnd.period} -> ${pc.label})`,
          priorEnd.val,
          begUsrE.value,
          "COUNT",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `${priorEnd.period} Ending Active Consumers (${formatCount(priorEnd.val)}) vs ${pc.label} Beginning (${formatCount(begUsrE.value)}).`,
          [priorEnd.ref, begUsrE.ref],
          diff,
        );
      }
      if (endUsrE && !endUsrInvalid && (pInfo.kind === "FY" || pInfo.kind === "Q" || pInfo.kind === "H")) {
        priorEndBySeries.set(seriesKey, { period: pc.label, pInfo, val: endUsrE.value, ref: endUsrE.ref, scale: endUsrE.scale });
      }

      // 8. Contribution Profit Bridge Proof: Net Revenue − Variable Direct Fulfillment Costs = Contribution Profit
      if (netRevE && varCostE && contribE) {
        const vcMag = Math.abs(varCostE.value);
        const expContrib = netRevE.value - vcMag;
        const diff = contribE.value - expContrib;
        const tol = localMoneyTol(netRevE, varCostE, contribE);
        pushCheck(
          "MKT_CONTRIBUTION_BRIDGE_PROOF",
          `Contribution Profit Bridge Proof (${pc.label})`,
          expContrib,
          contribE.value,
          "CURRENCY",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `Net Revenue (${formatMarketplaceMoney(netRevE.value, finalSheetCcy)}) − Variable Direct Costs (${formatMarketplaceMoney(vcMag, finalSheetCcy)}) = ${formatMarketplaceMoney(expContrib, finalSheetCcy)} vs reported ${formatMarketplaceMoney(contribE.value, finalSheetCcy)}.`,
          [netRevE.ref, varCostE.ref, contribE.ref],
          diff,
        );
      }

      // 9. Contribution Profit per Order Proof: Contribution Profit / Orders
      if (contribE && ordersE && !ordersInvalid && ordersE.value > 0 && contribPerOrdE) {
        const expCpo = contribE.value / ordersE.value;
        const diff = contribPerOrdE.value - expCpo;
        pushCheck(
          "MKT_CONTRIB_PER_ORDER_PROOF",
          `Contribution Profit per Order Proof (${pc.label})`,
          expCpo,
          contribPerOrdE.value,
          "UNIT_MONEY",
          Math.abs(diff) <= unitMoneyTol ? "PASS" : "FAIL",
          `Contribution Profit (${formatMarketplaceMoney(contribE.value, finalSheetCcy)}) / Orders (${formatCount(ordersE.value)}) = ${formatMarketplaceUnitMoney(expCpo, finalSheetCcy)}/order vs reported ${formatMarketplaceUnitMoney(contribPerOrdE.value, finalSheetCcy)}/order.`,
          [contribE.ref, ordersE.ref, contribPerOrdE.ref],
          diff,
        );
      }

      // 10. Contribution Margin (% of GMV & % of Net Revenue) Proofs
      if (contribE && gmvE && !gmvInvalid && gmvE.value > 0 && contribGmvPctE) {
        const expCmGmv = contribE.value / gmvE.value;
        const diff = contribGmvPctE.value - expCmGmv;
        pushCheck(
          "MKT_CONTRIB_GMV_PCT_PROOF",
          `Contribution Margin (% of GMV) Proof (${pc.label})`,
          expCmGmv,
          contribGmvPctE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Contribution Profit (${formatMarketplaceMoney(contribE.value, finalSheetCcy)}) / GMV (${formatMarketplaceMoney(gmvE.value, finalSheetCcy)}) = ${(expCmGmv * 100).toFixed(2)}% vs reported ${(contribGmvPctE.value * 100).toFixed(2)}%.`,
          [contribE.ref, gmvE.ref, contribGmvPctE.ref],
          diff,
        );
      }
      if (contribE && netRevE && netRevE.value > 0 && contribRevPctE) {
        const expCmRev = contribE.value / netRevE.value;
        const diff = contribRevPctE.value - expCmRev;
        pushCheck(
          "MKT_CONTRIB_REV_PCT_PROOF",
          `Contribution Margin (% of Net Revenue) Proof (${pc.label})`,
          expCmRev,
          contribRevPctE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Contribution Profit (${formatMarketplaceMoney(contribE.value, finalSheetCcy)}) / Net Revenue (${formatMarketplaceMoney(netRevE.value, finalSheetCcy)}) = ${(expCmRev * 100).toFixed(2)}% vs reported ${(contribRevPctE.value * 100).toFixed(2)}%.`,
          [contribE.ref, netRevE.ref, contribRevPctE.ref],
          diff,
        );
      }

      // 11. Sales & Marketing / CAC % of GMV Proof: S&M / GMV
      if (smE && !smInvalid && gmvE && !gmvInvalid && gmvE.value > 0 && smGmvPctE) {
        const expSmGmv = smE.value / gmvE.value;
        const diff = smGmvPctE.value - expSmGmv;
        pushCheck(
          "MKT_MKT_GMV_PCT_PROOF",
          `Sales & Marketing / CAC (% of GMV) Proof (${pc.label})`,
          expSmGmv,
          smGmvPctE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Sales & Marketing (${formatMarketplaceMoney(smE.value, finalSheetCcy)}) / GMV (${formatMarketplaceMoney(gmvE.value, finalSheetCcy)}) = ${(expSmGmv * 100).toFixed(2)}% vs reported ${(smGmvPctE.value * 100).toFixed(2)}%.`,
          [smE.ref, gmvE.ref, smGmvPctE.ref],
          diff,
        );
      }

      // 12. Adjusted EBITDA Margin (% of GMV & % of Net Revenue) Proofs
      if (ebitdaE && gmvE && !gmvInvalid && gmvE.value > 0 && ebitdaGmvPctE) {
        const expEg = ebitdaE.value / gmvE.value;
        const diff = ebitdaGmvPctE.value - expEg;
        pushCheck(
          "MKT_EBITDA_GMV_PCT_PROOF",
          `Adjusted EBITDA Margin (% of GMV) Proof (${pc.label})`,
          expEg,
          ebitdaGmvPctE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Adjusted EBITDA (${formatMarketplaceMoney(ebitdaE.value, finalSheetCcy)}) / GMV (${formatMarketplaceMoney(gmvE.value, finalSheetCcy)}) = ${(expEg * 100).toFixed(2)}% vs reported ${(ebitdaGmvPctE.value * 100).toFixed(2)}%.`,
          [ebitdaE.ref, gmvE.ref, ebitdaGmvPctE.ref],
          diff,
        );
      }
      if (ebitdaE && netRevE && netRevE.value > 0 && ebitdaRevPctE) {
        const expEr = ebitdaE.value / netRevE.value;
        const diff = ebitdaRevPctE.value - expEr;
        pushCheck(
          "MKT_EBITDA_REV_PCT_PROOF",
          `Adjusted EBITDA Margin (% of Net Revenue) Proof (${pc.label})`,
          expEr,
          ebitdaRevPctE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Adjusted EBITDA (${formatMarketplaceMoney(ebitdaE.value, finalSheetCcy)}) / Net Revenue (${formatMarketplaceMoney(netRevE.value, finalSheetCcy)}) = ${(expEr * 100).toFixed(2)}% vs reported ${(ebitdaRevPctE.value * 100).toFixed(2)}%.`,
          [ebitdaE.ref, netRevE.ref, ebitdaRevPctE.ref],
          diff,
        );
      }

      // ── 5 Independent AMBER Institutional Marketplace Risk Watches ──
      const effNetTake =
        netTakeE && !netTakeInvalid
          ? netTakeE.value
          : netRevE && gmvE && !gmvInvalid && gmvE.value > 0
            ? netRevE.value / gmvE.value
            : undefined;
      if (effNetTake !== undefined && effNetTake < 0.08) {
        const refs = netTakeE ? [netTakeE.ref] : [netRevE!.ref, gmvE!.ref];
        pushCheck(
          "MKT_WATCH_LOW_TAKE_RATE",
          `Thin Net Marketplace Take Rate Watch (< 8%) (${pc.label})`,
          ">= 8.00%",
          effNetTake,
          "PERCENT",
          "WARNING",
          `Net Take Rate (${(effNetTake * 100).toFixed(2)}%) is below 8.0% — monitor monetization power and pricing pressure.`,
          refs,
        );
      }

      const incPctGmv = incE && gmvE && !gmvInvalid && gmvE.value > 0 ? Math.abs(incE.value) / gmvE.value : undefined;
      const incPctGross = incE && grossRevE && grossRevE.value > 0 ? Math.abs(incE.value) / grossRevE.value : undefined;
      if ((incPctGmv !== undefined && incPctGmv > 0.05) || (incPctGross !== undefined && incPctGross > 0.3)) {
        const isGmvTrig = incPctGmv !== undefined && incPctGmv > 0.05;
        const metricVal = isGmvTrig ? incPctGmv! : incPctGross!;
        const refs = [incE!.ref, isGmvTrig ? gmvE!.ref : grossRevE!.ref];
        pushCheck(
          "MKT_WATCH_HIGH_INCENTIVES",
          `Elevated Driver / Consumer Incentives Watch (${pc.label})`,
          isGmvTrig ? "<= 5.00% of GMV" : "<= 30.00% of Gross Rev",
          metricVal,
          "PERCENT",
          "WARNING",
          `Contra-revenue incentives equal ${(metricVal * 100).toFixed(2)}% of ${isGmvTrig ? "GMV (>5%)" : "Gross Revenue (>30%)"} — signals subsidy-driven volume growth.`,
          refs,
        );
      }

      const effCpo =
        contribPerOrdE
          ? contribPerOrdE.value
          : contribE && ordersE && !ordersInvalid && ordersE.value > 0
            ? contribE.value / ordersE.value
            : undefined;
      const effCmGmv =
        contribGmvPctE
          ? contribGmvPctE.value
          : contribE && gmvE && !gmvInvalid && gmvE.value > 0
            ? contribE.value / gmvE.value
            : undefined;
      if ((effCpo !== undefined && effCpo <= 0) || (effCmGmv !== undefined && effCmGmv < 0.02)) {
        const cmTriggered = effCmGmv !== undefined && effCmGmv < 0.02;
        const refs: MarketplaceCellRef[] = [];
        if (!cmTriggered && contribPerOrdE) refs.push(contribPerOrdE.ref);
        else if (cmTriggered && contribGmvPctE) refs.push(contribGmvPctE.ref);
        else if (contribE) refs.push(contribE.ref);
        pushCheck(
          "MKT_WATCH_WEAK_CONTRIB",
          `Weak / Negative Order Contribution Economics Watch (${pc.label})`,
          cmTriggered ? ">= 2.00% of GMV" : "> $0.00/order",
          cmTriggered ? effCmGmv! : effCpo!,
          cmTriggered ? "PERCENT" : "UNIT_MONEY",
          "WARNING",
          `Unit contribution economics (${effCpo !== undefined ? `${formatMarketplaceUnitMoney(effCpo, finalSheetCcy)}/order` : ""}${effCpo !== undefined && effCmGmv !== undefined ? ", " : ""}${effCmGmv !== undefined ? `${(effCmGmv * 100).toFixed(2)}% of GMV` : ""}) are below institutional profitability threshold.`,
          refs,
        );
      }

      const effSmGmv =
        smGmvPctE
          ? smGmvPctE.value
          : smE && !smInvalid && gmvE && !gmvInvalid && gmvE.value > 0
            ? smE.value / gmvE.value
            : undefined;
      if (effSmGmv !== undefined && effSmGmv > 0.06) {
        const refs = smGmvPctE ? [smGmvPctE.ref] : [smE!.ref, gmvE!.ref];
        pushCheck(
          "MKT_WATCH_HIGH_CAC_GMV",
          `Elevated S&M / CAC Spend Watch (> 6% of GMV) (${pc.label})`,
          "<= 6.00% of GMV",
          effSmGmv,
          "PERCENT",
          "WARNING",
          `Sales & Marketing / CAC (${(effSmGmv * 100).toFixed(2)}% of GMV) exceeds 6.0% threshold — review LTV/CAC payback.`,
          refs,
        );
      }

      if (begUsrE && !begUsrInvalid && begUsrE.value > 0 && churnUsrE) {
        const periodChurn = Math.abs(churnUsrE.value) / begUsrE.value;
        const annChurn = pInfo.months < 12 ? periodChurn * (12 / pInfo.months) : periodChurn;
        if (annChurn > 0.25) {
          pushCheck(
            "MKT_WATCH_HIGH_CHURN",
            `Elevated Active Consumer Churn Watch (> 25% Ann.) (${pc.label})`,
            "<= 25.00% annualized",
            annChurn,
            "PERCENT",
            "WARNING",
            `Annualized consumer churn (${(annChurn * 100).toFixed(2)}%) exceeds 25.0% — watch cohort retention decay.`,
            [begUsrE.ref, churnUsrE.ref],
          );
        }
      }

      schedule.push({
        sheet: sheet.name,
        period: pc.label,
        periodColIdx: pc.col,
        currency: finalSheetCcy,
        monthsInPeriod: pInfo.months,
        orders: ordersE?.value,
        aov: aovE?.value,
        gmv: gmvE?.value,
        grossRevenue: grossRevE?.value,
        grossTakeRatePct: grossTakeE?.value,
        incentives: incE?.value,
        netRevenue: netRevE?.value,
        netTakeRatePct: effNetTake,
        begConsumers: begUsrE?.value,
        newConsumers: newUsrE?.value,
        churnedConsumers: churnUsrE?.value,
        endConsumers: endUsrE?.value,
        orderFrequency: freqE?.value ?? freqMonthlyE?.value ?? freqAnnualE?.value,
        variableFulfillCosts: varCostE?.value,
        contributionProfit: contribE?.value,
        contribPerOrder: effCpo,
        contribMarginGmvPct: effCmGmv,
        contribMarginRevPct: contribRevPctE?.value,
        salesMarketing: smE?.value,
        smGmvPct: effSmGmv,
        adjEbitda: ebitdaE?.value,
        ebitdaGmvPct: ebitdaGmvPctE?.value,
        ebitdaRevPct: ebitdaRevPctE?.value,
        moneyTol,
      });
    }
  }

  let passCount = 0;
  let warningCount = 0;
  let failCount = 0;
  for (const c of checks) {
    if (c.status === "PASS") passCount++;
    else if (c.status === "WARNING") warningCount++;
    else failCount++;
  }

  const overallStatus: MarketplaceAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const latestRow = schedule.length > 0 ? schedule[schedule.length - 1] : undefined;
  const pickLatest = <K extends keyof MarketplacePeriodSchedule>(k: K): MarketplacePeriodSchedule[K] | undefined => {
    for (let i = schedule.length - 1; i >= 0; i--) {
      if (schedule[i]![k] !== undefined) return schedule[i]![k];
    }
    return undefined;
  };

  return {
    sourceName,
    currency: workbookCurrency,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      standardLabel: "Institutional Marketplace, Ride-Sharing, Food Delivery & Two-Sided Gig Platform Economics",
      periodCount: schedule.length,
      latestPeriod: latestRow?.period,
      latestGmv: pickLatest("gmv"),
      latestOrders: pickLatest("orders"),
      latestAov: pickLatest("aov"),
      latestNetTakeRatePct: pickLatest("netTakeRatePct"),
      latestActiveConsumers: pickLatest("endConsumers"),
      latestOrderFrequency: pickLatest("orderFrequency"),
      latestContribPerOrder: pickLatest("contribPerOrder"),
      latestContribMarginGmvPct: pickLatest("contribMarginGmvPct"),
      latestEbitdaGmvPct: pickLatest("ebitdaGmvPct"),
      latestCurrency: latestRow?.currency ?? workbookCurrency,
    },
    schedule,
    checks,
    warnings,
  };
}

export function buildMarketplaceGigAuditMemoMarkdown(
  report: MarketplaceAuditReport,
  meta?: EngagementMetadata,
): string {
  const esc = (s: string) => s.replace(/\|/g, "\\|").replace(/\r?\n/g, " ");
  const ccy = report.metrics.latestCurrency ?? report.currency;
  const lines: string[] = [
    `# Crossfoot Institutional Marketplace, Ride-Sharing & Gig Platform Audit Memo`,
    ``,
    `- **Client / Source:** ${meta?.clientName ? esc(meta.clientName) : esc(report.sourceName)}`,
    ...(meta?.engagementPeriod ? [`- **Period:** ${esc(meta.engagementPeriod)}`] : []),
    ...(meta?.preparedBy ? [`- **Prepared By:** ${esc(meta.preparedBy)}`] : []),
    `- **Standard:** ${report.metrics.standardLabel}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
    `- **Currency:** ${report.currency} · **Periods Audited:** ${report.metrics.periodCount}`,
  ];
  if (report.metrics.latestGmv !== undefined) {
    lines.push(`- **Latest GMV / Gross Bookings (${report.metrics.latestPeriod ?? "Latest"}):** ${formatMarketplaceMoney(report.metrics.latestGmv, ccy)}`);
  }
  if (report.metrics.latestNetTakeRatePct !== undefined) {
    lines.push(`- **Latest Net Take Rate:** ${(report.metrics.latestNetTakeRatePct * 100).toFixed(2)}%`);
  }
  if (report.metrics.latestActiveConsumers !== undefined) {
    lines.push(`- **Latest Active Consumers / MAPCs:** ${formatCount(report.metrics.latestActiveConsumers)}`);
  }
  if (report.metrics.latestContribPerOrder !== undefined) {
    lines.push(`- **Latest Contribution Profit / Order:** ${formatMarketplaceUnitMoney(report.metrics.latestContribPerOrder, ccy)}`);
  }
  if (report.metrics.latestContribMarginGmvPct !== undefined) {
    lines.push(`- **Latest Contribution Margin (% of GMV):** ${(report.metrics.latestContribMarginGmvPct * 100).toFixed(2)}%`);
  }

  lines.push(``, `## Audit Checks`);
  if (report.checks.length === 0) {
    lines.push(`_No marketplace, ride-sharing, or gig platform schedules detected in workbook._`);
  } else {
    lines.push(`| ID | Period | Check | Expected | Actual | Cells | Status | Detail |`);
    lines.push(`| --- | --- | --- | --- | --- | --- | --- | --- |`);
    const fmt = (v: number | string, u: MarketplaceCheckUnit, c: string) => {
      if (typeof v !== "number") return esc(String(v));
      if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
      if (u === "UNIT_MONEY") return formatMarketplaceUnitMoney(v, c);
      if (u === "COUNT") return formatCount(v);
      if (u === "RATIO") return `${v.toFixed(2)}x`;
      return formatMarketplaceMoney(v, c);
    };
    for (const c of report.checks) {
      const refStr = c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ");
      lines.push(
        `| ${c.id} | ${esc(c.period)} | ${esc(c.label)} | ${fmt(c.expected, c.unit, c.currency)} | ${fmt(c.actual, c.unit, c.currency)} | ${esc(refStr)} | **${c.status}** | ${esc(c.detail)} |`,
      );
    }
  }

  lines.push(``, `_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload deterministic institutional marketplace audit)._`);
  return lines.join("\n");
}
