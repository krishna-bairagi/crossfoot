/**
 * Crossfoot v8.6.0 — Commercial Engine #64:
 * Institutional Cybersecurity, Cloud Infrastructure (IaaS/PaaS) & Consumption-Metered AI Platforms Economics Audit Engine.
 *
 * Audits Snowflake (SNOW), Datadog (DDOG), CrowdStrike (CRWD), Cloudflare (NET), Palo Alto Networks (PANW), Zscaler (ZS), MongoDB (MDB), Confluent (CFLT), Elastic (ESTC), SentinelOne (S) & AI Inference Clouds:
 *  1. Consumption / Metered Usage Revenue Proof: Compute Credits (or Token Units) × Price per Credit = Consumption Revenue (`CLD_CONSUMPTION_REV_PROOF`)
 *  2. Total Cloud Revenue Mix Bridge Proof: Consumption + Platform Subscription + Professional Services (+ Other) = Total Revenue (`CLD_REV_MIX_PROOF`)
 *  3. Remaining Performance Obligations (RPO) Rollforward Proof: Beg RPO + Bookings/Additions − Recognized Revenue = Ending RPO (`CLD_RPO_ROLLFORWARD_PROOF`)
 *  4. Series-Grouped RPO Carryforward Proof: Prior Ending RPO = Current Beginning RPO (`CLD_RPO_CARRYFORWARD_PROOF`)
 *  5. Current RPO (cRPO) Share Proof: cRPO / Total RPO = cRPO Mix (%) (`CLD_CRPO_MIX_PROOF`)
 *  6. cRPO Forward Revenue Coverage Proof: cRPO / Annualized Revenue = cRPO Coverage (×) (`CLD_CRPO_COVERAGE_PROOF`)
 *  7. Multi-Module / Platform Adoption Proof: Multi-Module Customers / Total Customers = Adoption Rate (%) (`CLD_MULTI_MODULE_PROOF`)
 *  8. Cloud Hosting / GPU Inference COGS Intensity Proof: Hosting/GPU COGS / Total Revenue = Hosting COGS % (`CLD_HOSTING_INTENSITY_PROOF`)
 *  9. Gross Profit & Gross Margin Proofs (`CLD_GROSS_PROFIT_PROOF`, `CLD_GROSS_MARGIN_PROOF`)
 * 10. Rule of 40 Proof: Revenue Growth (%) + FCF Margin (%) [or Operating/EBITDA Margin (%)] = Rule of 40 (%) (`CLD_RULE_OF_40_PROOF`)
 * 11. Free Cash Flow & FCF Margin Proofs: OCF − CapEx = FCF & FCF / Revenue = FCF Margin (%) (`CLD_FCF_PROOF`, `CLD_FCF_MARGIN_PROOF`)
 * + 5 Independent AMBER Institutional Risk Watches:
 *   - Sub-40 Rule of 40 Score (< 40%) (`CLD_WATCH_LOW_RULE_OF_40`)
 *   - Cloud / AI Gross Margin Compression (< 65%) (`CLD_WATCH_LOW_GROSS_MARGIN`)
 *   - Heavy Cloud Hosting / GPU Inference COGS (> 25% of Revenue) (`CLD_WATCH_HIGH_HOSTING_COGS`)
 *   - Thin cRPO Forward Visibility (< 0.75x Annualized Revenue) (`CLD_WATCH_THIN_CRPO_COVERAGE`)
 *   - Weak Multi-Module Platform Adoption (< 40%) (`CLD_WATCH_LOW_MULTI_MODULE`)
 */

import type {
  EngagementMetadata,
  PdfExtractionResult,
  XlsxCellModel,
  XlsxSheetModel,
  XlsxWorkbookModel,
} from "./types.ts";
import { CROSSFOOT_VERSION } from "./types.ts";

export type CloudCheckUnit = "CURRENCY" | "PERCENT" | "UNIT_MONEY" | "MULTIPLE" | "COUNT";
export type CloudCheckStatus = "PASS" | "WARNING" | "FAIL";

export interface CloudCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface CloudAuditCheck {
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
  unit: CloudCheckUnit;
  status: CloudCheckStatus;
  detail: string;
  refs: CloudCellRef[];
}

export interface CloudPeriodSchedule {
  sheet: string;
  period: string;
  periodColIdx: number;
  currency: string;
  monthsInPeriod: number;
  // Consumption & Revenue Mix
  computeCredits?: number;
  pricePerCredit?: number;
  pricePerCreditCcy?: string;
  consumptionRevenue?: number;
  consumptionRevenueCcy?: string;
  platformSubRevenue?: number;
  profServicesRevenue?: number;
  otherCloudRevenue?: number;
  totalRevenue?: number;
  revenueGrowthPct?: number;
  // RPO & cRPO
  begRpo?: number;
  rpoBookings?: number;
  endRpo?: number;
  endRpoCcy?: string;
  crpo?: number;
  crpoMixPct?: number;
  crpoCoverage?: number;
  // Multi-Module Adoption
  totalCustomers?: number;
  multiModuleCustomers?: number;
  multiModulePct?: number;
  // Hosting / GPU COGS & P&L / Rule of 40
  hostingGpuCogs?: number;
  hostingCogsPct?: number;
  costOfRevenue?: number;
  grossProfit?: number;
  grossMarginPct?: number;
  operatingIncome?: number;
  operatingMarginPct?: number;
  ocf?: number;
  capex?: number;
  fcf?: number;
  fcfMarginPct?: number;
  ruleOf40Pct?: number;
  moneyTol: number;
}

export interface CloudAuditMetrics {
  standardLabel: string;
  periodCount: number;
  latestPeriod?: string;
  latestConsumptionRevenue?: number;
  latestConsumptionRevenueCurrency?: string;
  latestPricePerCredit?: number;
  latestPricePerCreditCurrency?: string;
  latestEndRpo?: number;
  latestEndRpoCurrency?: string;
  latestCrpoCoverage?: number;
  latestMultiModulePct?: number;
  latestHostingCogsPct?: number;
  latestGrossMarginPct?: number;
  latestFcfMarginPct?: number;
  latestRuleOf40Pct?: number;
  latestCurrency?: string;
}

export interface CloudAuditReport {
  sourceName: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: CloudAuditMetrics;
  schedule: CloudPeriodSchedule[];
  checks: CloudAuditCheck[];
  warnings: string[];
}

export interface CloudAuditOptions {
  materiality?: number;
  currency?: string;
}

const CCY_SYMBOLS: Record<string, string> = {
  USD: "$",
  EUR: "€",
  GBP: "£",
  CHF: "CHF ",
  CAD: "C$",
  AUD: "A$",
  NZD: "NZ$",
  JPY: "¥",
  KRW: "₩",
  CNY: "CN¥",
  SGD: "S$",
  HKD: "HK$",
  BRL: "R$",
  MXN: "MX$",
  INR: "₹",
  DKK: "DKK ",
  SEK: "SEK ",
  NOK: "NOK ",
};

const CCY_TOK =
  "(?:(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\\$|CN¥|[$€£¥₹₩]|\\b(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\\b)";

export function formatCloudMoney(val: number, ccy = "USD"): string {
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

export function formatCloudUnitMoney(val: number, ccy = "USD"): string {
  const sym = CCY_SYMBOLS[ccy] ?? `${ccy} `;
  const sign = val < 0 ? "-" : "";
  const abs = Math.abs(val);
  if (ccy === "JPY" || ccy === "KRW") return `${sign}${sym}${Math.round(abs).toLocaleString("en-US")}`;
  return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 4 })}`;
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
  if (/\bINR\b|₹/i.test(t)) return "INR";
  if (/\bJPY\b|¥/i.test(t)) return "JPY";
  if (/\bKRW\b|₩/i.test(t)) return "KRW";
  if (/\b(?:CNY|RMB)\b|CN¥/i.test(t)) return "CNY";
  if (/\bCAD\b|(?<![A-Za-z])C\$/i.test(t)) return "CAD";
  if (/\bAUD\b|(?<![A-Za-z])A\$/i.test(t)) return "AUD";
  if (/\bSGD\b|(?<![A-Za-z])S\$/i.test(t)) return "SGD";
  if (/\bHKD\b|(?<![A-Za-z])HK\$/i.test(t)) return "HKD";
  if (/\bNZD\b|(?<![A-Za-z])NZ\$/i.test(t)) return "NZD";
  if (/\bMXN\b|(?<![A-Za-z])MX\$/i.test(t)) return "MXN";
  if (/\bBRL\b|(?<![A-Za-z])R\$/i.test(t)) return "BRL";
  if (/\bUSD\b|(?<![A-Za-z])US\$|\$/i.test(t)) return "USD";
  return undefined;
}

function inferCurrencyFromNumFmt(numFmt?: string): string | undefined {
  if (!numFmt) return undefined;
  const cleaned = numFmt.replace(/\[(?:Black|Blue|Cyan|Green|Magenta|Red|White|Yellow)\]/gi, "");
  const m = cleaned.match(/\[\$([^-\]]+)/);
  if (m) return inferCurrencyFromText(m[1]!);
  if (/€/.test(cleaned)) return "EUR";
  if (/£/.test(cleaned)) return "GBP";
  if (/¥/.test(cleaned)) return "JPY";
  if (/₹/.test(cleaned)) return "INR";
  if (/₩/.test(cleaned)) return "KRW";
  if (/\$/.test(cleaned)) return "USD";
  return undefined;
}

function cellHasRealPercentFmt(cell?: XlsxCellModel): boolean {
  if (!cell?.numFmt) return false;
  return /%/.test(cell.numFmt.replace(/"[^"]*"/g, "").replace(/\\./g, ""));
}

function cellEffectiveValue(cell?: XlsxCellModel): string | number | boolean | null | undefined {
  if (!cell) return undefined;
  return cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
}

function cellErrorCode(cell?: XlsxCellModel): string | null {
  if (!cell) return null;
  if (cell.staleCheckStatus === "EVAL_ERROR") return String(cell.evaluatedValue ?? cell.cachedValue ?? "#ERROR!");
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
    const hadBps = /(?:\b|(?<=\d))bps\b/i.test(trimmed);
    const strCcy = inferCurrencyFromText(trimmed) ?? nfCcy;
    let s = trimmed
      .replace(/^\((.+)\)$/, "-$1")
      .replace(/CN¥/g, "")
      .replace(/(?:US|HK|NZ|MX|C|A|R|S)\$/g, "")
      .replace(/\/\s*(?:(?:1\s*[mk]|m|k)\s*)?(?:credit|unit|token|gpu[- ]?hr|call|seat|host|yr|year|mo|month)s?\b/gi, "")
      .replace(/(?:\b|(?<=\d))bps\b/gi, "")
      .replace(/\b(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR|credits?|tokens?|customers?|accounts?|yrs?|years?)\b/gi, "")
      .replace(/(?<=\d)\s*[x×]\s*$/i, "")
      .replace(/[$€£¥₹₩,%\s]/g, "");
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
      /\(\s*(?:in\s+)?(?:trillions?|billions?|millions?|thousands?|'?000s?)\s+of\s+(?:credits?|tokens?|customers?|accounts?|gpu[- ]?hours?|units?)\s*\)/gi,
      " ",
    )
    .replace(
      /\b(?:in\s+)?(?:trillions?|billions?|millions?|thousands?)\s+of\s+(?:credits?|tokens?|customers?|accounts?|gpu[- ]?hours?|units?)\b/gi,
      " ",
    )
    .replace(
      /\b(?:credits?|tokens?|customers?|accounts?|gpu[- ]?hours?|units?)\s*(?:\(\s*)?(?:in\s+)?(?:trillions?|billions?|millions?|thousands?|'?000s?|actuals?|exact|unscaled|bn|mm|mn|[BMK])(?:\s*\))?/gi,
      " ",
    )
    .replace(/,?\s*\bexcept\s+[^,)]+/gi, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function inferMoneyScaleFromText(text: string): number | undefined {
  const t = text;
  if (new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:in\\s+)?(?:actuals?|exact|unscaled)\\s*\\)`, "i").test(t)) return 1;
  if (new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:in\\s+)?(?:trillions?|tn|T)\\b|\\bin\\s+trillions?\\b|\\(\\s*in\\s+trillions?\\s*\\)|\\b(?:USD|EUR|GBP|INR|CAD|AUD)\\s*(?:trillions?|tn|T)\\b`, "i").test(t)) return 1e12;
  if (new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:in\\s+)?(?:billions?|bn|B)\\b|\\bin\\s+billions?\\b|\\(\\s*in\\s+billions?\\s*\\)|\\b(?:USD|EUR|GBP|INR|CAD|AUD)\\s*(?:billions?|bn|B)\\b`, "i").test(t)) return 1e9;
  if (new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:in\\s+)?(?:millions?|mm|mn|M)\\b|\\bin\\s+millions?\\b|\\(\\s*in\\s+millions?\\s*\\)|\\b(?:USD|EUR|GBP|INR|CAD|AUD)\\s*(?:millions?|mm|mn|M)\\b`, "i").test(t)) return 1e6;
  if (new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:in\\s+)?(?:thousands?|'?000s?|K)\\b|\\bin\\s+thousands?\\b|\\(\\s*(?:in\\s+)?(?:thousands?|'?000s?)\\s*\\)|\\b(?:USD|EUR|GBP|INR|CAD|AUD)\\s*(?:thousands?|K|000s?)\\b`, "i").test(t)) return 1e3;
  if (/\(\s*(?:in\s+)?(?:actuals?|exact|unscaled)\s*\)|\bin\s+(?:actuals?|exact|unscaled)\b/i.test(t)) return 1;
  return undefined;
}

function inferUnitCountScaleFromText(text: string): number | undefined {
  const m1 = text.match(/\b(?:credits?|tokens?|customers?|accounts?|gpu[- ]?hours?|units?)\s*(?:\(\s*)?(?:in\s+)?(billions?|millions?|thousands?|'?000s?|actuals?|exact|unscaled|bn|mm|mn|[BMK])\b/i);
  if (m1) {
    const u = m1[1]!.toLowerCase();
    if (u === "b" || u === "bn" || u.startsWith("bill")) return 1e9;
    if (u === "m" || u === "mm" || u === "mn" || u.startsWith("mill")) return 1e6;
    if (u === "k" || u.startsWith("thou") || u.includes("000")) return 1e3;
    return 1;
  }
  const m2 = text.match(/\b(billions?|millions?|thousands?)\s+of\s+(?:credits?|tokens?|customers?|accounts?|gpu[- ]?hours?|units?)\b/i);
  if (m2) {
    const u = m2[1]!.toLowerCase();
    if (u.startsWith("bill")) return 1e9;
    if (u.startsWith("mill")) return 1e6;
    return 1e3;
  }
  return undefined;
}

function inferPerUnitDivisor(text: string): number {
  if (/(?:per|\/)\s*(?:1\s*b|1b|billion)\s*(?:tokens?|credits?|calls?|units?)\b/i.test(text)) return 1e9;
  if (/(?:per|\/)\s*(?:1\s*m|1m|m|million)\s*(?:tokens?|credits?|calls?|units?)\b/i.test(text)) return 1e6;
  if (/(?:per|\/)\s*(?:1\s*k|1k|k|thousand)\s*(?:tokens?|credits?|calls?|units?)\b/i.test(text)) return 1e3;
  return 1;
}

function inferRowCountScale(label: string): number | undefined {
  if (/\(\s*(?:in\s+)?(?:actuals?|exact|unscaled)\s*\)/i.test(label)) return 1;
  if (/\(\s*(?:in\s+)?billions?\s*(?:credits?|tokens?|customers?|units?)?\s*\)|\(\s*(?:B|Bn)\s*\)/i.test(label)) return 1e9;
  if (/\(\s*(?:in\s+)?millions?\s*(?:credits?|tokens?|customers?|units?)?\s*\)|\(\s*(?:M|MM|Mn)\s*\)/i.test(label)) return 1e6;
  if (/\(\s*(?:in\s+)?(?:thousands?|'?000s?)\s*(?:credits?|tokens?|customers?|units?)?\s*\)|\(\s*K\s*\)/i.test(label)) return 1e3;
  return undefined;
}

interface PeriodKindInfo {
  kind: "FY" | "Q" | "H" | "YTD" | "OTHER";
  year: number;
  sub: number;
  months: number;
}

function parseExplicitDateParts(label: string): { y: number; m: number; d: number; ms: number } | null {
  const s = label.trim();
  const iso = s.match(/\b((?:19|20)\d{2})-(\d{1,2})-(\d{1,2})\b/);
  if (iso) {
    const y = Number(iso[1]);
    const m = Number(iso[2]);
    const d = Number(iso[3]);
    if (m >= 1 && m <= 12 && d >= 1 && d <= 31) {
      const dt = new Date(Date.UTC(y, m - 1, d));
      if (dt.getUTCFullYear() === y && dt.getUTCMonth() === m - 1 && dt.getUTCDate() === d) return { y, m, d, ms: dt.getTime() };
    }
  }
  const monMap: Record<string, number> = {
    jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12,
  };
  const mdy = s.match(/\b(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?\s+(\d{1,2}),?\s+((?:19|20)\d{2})\b/i);
  if (mdy) {
    const m = monMap[mdy[1]!.toLowerCase().slice(0, 3)]!;
    const d = Number(mdy[2]);
    const y = Number(mdy[3]);
    const dt = new Date(Date.UTC(y, m - 1, d));
    if (dt.getUTCFullYear() === y && dt.getUTCMonth() === m - 1 && dt.getUTCDate() === d) return { y, m, d, ms: dt.getTime() };
  }
  return null;
}

function parsePeriodInfo(label: string): PeriodKindInfo {
  const s = label.trim();
  const q1 = s.match(/\bQ([1-4])\s*['’]?(?:FY\s*)?(\d{2,4})\b/i) ?? s.match(/\b(?:FY\s*)?(\d{2,4})\s*[-/ ]?\s*Q([1-4])\b/i);
  if (q1) {
    const isQFirst = /^Q/i.test(q1[0]);
    const q = Number(isQFirst ? q1[1] : q1[2]);
    const yRaw = Number(isQFirst ? q1[2] : q1[1]);
    const year = yRaw < 100 ? 2000 + yRaw : yRaw;
    return { kind: "Q", year, sub: q, months: 3 };
  }
  const hFirst = s.match(/\b(?:([12])H|H([12]))\s*['’]?(?:FY\s*)?(\d{2,4})\b/i);
  if (hFirst) {
    const h = Number(hFirst[1] ?? hFirst[2]);
    const yRaw = Number(hFirst[3]);
    const year = yRaw < 100 ? 2000 + yRaw : yRaw;
    return { kind: "H", year, sub: h, months: 6 };
  }
  const hSecond = s.match(/\b(?:FY\s*)?(\d{2,4})\s*[-/ ]?\s*(?:([12])H|H([12]))\b/i);
  if (hSecond) {
    const yRaw = Number(hSecond[1]);
    const h = Number(hSecond[2] ?? hSecond[3]);
    const year = yRaw < 100 ? 2000 + yRaw : yRaw;
    return { kind: "H", year, sub: h, months: 6 };
  }
  const mEnded = s.match(/\b(three|3|six|6|nine|9|twelve|12)\s*months?\s+ended\b.*?((?:19|20)\d{2})\b/i);
  if (mEnded) {
    const tok = mEnded[1]!.toLowerCase();
    const mos = tok === "three" || tok === "3" ? 3 : tok === "six" || tok === "6" ? 6 : tok === "nine" || tok === "9" ? 9 : 12;
    const year = Number(mEnded[2]);
    return { kind: mos === 3 ? "Q" : mos === 6 ? "H" : mos === 9 ? "YTD" : "FY", year, sub: mos === 12 ? 0 : 1, months: mos };
  }
  const mShort = s.match(/\b(3M|6M|9M|YTD)\s*['’]?(\d{2,4})\b/i);
  if (mShort) {
    const tok = mShort[1]!.toUpperCase();
    const yRaw = Number(mShort[2]);
    const year = yRaw < 100 ? 2000 + yRaw : yRaw;
    const mos = tok === "3M" ? 3 : tok === "6M" ? 6 : 9;
    return { kind: mos === 3 ? "Q" : mos === 6 ? "H" : "YTD", year, sub: 1, months: mos };
  }
  const fy = s.match(/\b(?:FY|CY|LTM|TTM)\s*['’]?(\d{2,4})[AEFP]?\b/i) ?? s.match(/\b((?:19|20)\d{2})[AEFP]?\b/);
  if (fy) {
    const yRaw = Number(fy[1]);
    const year = yRaw < 100 ? 2000 + yRaw : yRaw;
    return { kind: "FY", year, sub: 0, months: 12 };
  }
  return { kind: "OTHER", year: 0, sub: 0, months: 12 };
}

function periodChronoKey(label: string, fallbackCol: number): number {
  const dp = parseExplicitDateParts(label);
  if (dp) return dp.y * 10000 + dp.m * 100 + dp.d;
  const info = parsePeriodInfo(label);
  if (info.year > 0) {
    const subRank = info.kind === "Q" ? info.sub * 300 : info.kind === "H" ? info.sub * 600 : info.kind === "YTD" ? 950 : 1299;
    return info.year * 10000 + subRank;
  }
  return fallbackCol;
}

function isPeriodHeader(text: string): boolean {
  const t = text.trim();
  if (!t || t.length > 60) return false;
  if (/\b(?:note|metric|item|line|description|account|category|total|variance|change|diff|delta|yoy|qoq|bps)\b/i.test(t)) return false;
  if (/^(?:FY|CY|LTM|TTM|3M|6M|9M|YTD)\s*['’]?\d{2,4}[AEFP]?$/i.test(t)) return true;
  if (/^(?:Q[1-4]|[12]H|H[12])\s*['’]?(?:FY\s*)?\d{2,4}[AEFP]?$/i.test(t)) return true;
  if (/^(?:19|20)\d{2}[AEFP]?$/i.test(t)) return true;
  if (/^(?:FY|CY)?\s*\d{2,4}\s*[-/ ]?\s*(?:Q[1-4]|[12]H|H[12])$/i.test(t)) return true;
  if (/^(?:(?:fiscal\s+)?year|three\s+months|six\s+months|nine\s+months|twelve\s+months|quarter)\s+ended\b/i.test(t)) return true;
  if (parseExplicitDateParts(t) !== null) return true;
  return false;
}

function areConsecutivePeriods(a: PeriodKindInfo, b: PeriodKindInfo): boolean {
  if (a.kind !== b.kind) return false;
  if (a.kind === "FY") return b.year === a.year + 1;
  if (a.kind === "Q") return (b.year === a.year && b.sub === a.sub + 1) || (b.year === a.year + 1 && a.sub === 4 && b.sub === 1);
  if (a.kind === "H") return (b.year === a.year && b.sub === a.sub + 1) || (b.year === a.year + 1 && a.sub === 2 && b.sub === 1);
  return false;
}

type CloudKey =
  | "COMPUTE_CREDITS"
  | "PRICE_PER_CREDIT"
  | "CONSUMPTION_REV"
  | "PLATFORM_SUB_REV"
  | "PROF_SERV_REV"
  | "OTHER_CLOUD_REV"
  | "TOTAL_REV"
  | "REV_GROWTH_PCT"
  | "BEG_RPO"
  | "RPO_BOOKINGS"
  | "END_RPO"
  | "CRPO"
  | "CRPO_MIX_PCT"
  | "CRPO_COVERAGE"
  | "TOTAL_CUST"
  | "MULTI_MODULE_CUST"
  | "MULTI_MODULE_PCT"
  | "HOSTING_GPU_COGS"
  | "HOSTING_COGS_PCT"
  | "COST_OF_REV"
  | "GROSS_PROFIT"
  | "GROSS_MARGIN"
  | "OP_INCOME"
  | "OP_MARGIN"
  | "OCF"
  | "CAPEX"
  | "FCF"
  | "FCF_MARGIN"
  | "RULE_OF_40_PCT";

interface ClassifiedCloudRow {
  key: CloudKey;
  priority: number;
  isGeneric?: boolean;
}

function classifyCloudRow(rawLabel: string): ClassifiedCloudRow | null {
  const l = rawLabel.trim();
  if (!l || l.length > 135) return null;
  if (/\b(?:guidance|consensus|budget|forecast\s+range|target\s+range|note\s+\d|bps\s+ch(?:g|ange)|delta\s+vs|variance|intercompany|eliminations?)\b/i.test(l)) {
    return null;
  }

  const hasPctMarker = /\(\s*%\s*\)|%|\bpct\b|\bpercentage\b|\bbps\b/i.test(l);
  const isTotal = /\b(?:total|consolidated)\b/i.test(l);
  const isNonGaap = /\b(?:adjusted|non[- ]gaap)\b/i.test(l);
  // RT76-03: Give GAAP/plain P&L lines priority 2 and Non-GAAP priority 1 so Non-GAAP Margin does NOT blindly overwrite GAAP Margin when Gross Profit is GAAP!
  const prio = isNonGaap ? 1 : isTotal ? 3 : 2;
  const hasPerUnit = /(?:\/|\bper\s+)(?:(?:1\s*[mk]\s*)?(?:credit|token|unit|gpu[- ]?hr|call|share))\b/i.test(l);
  const hasMoneyScaleMarker = new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:in\\s+)?(?:trillions?|billions?|millions?|thousands?|'?000s?|tn|bn|mm|mn|[TBMK])|\\bin\\s+(?:trillions?|millions?|billions?|thousands?)\\b`, "i").test(l);

  const lClean = l
    .replace(
      /\(\s*(?:(?:(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\$|CN¥|[$€£¥₹₩]|USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\s*(?:\/(?:(?:1\s*[mk]\s*)?(?:credit|token|unit|gpu[- ]?hr))|in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)|'?000s?|tn|bn|mm|mn|[TBMK])?|in\s+(?:(?:trillions?|billions?|millions?|thousands?)\s+of\s+)?(?:credits?|tokens?|customers?|units?)|in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)(?:\s+(?:credits?|tokens?|customers?|units?))?|'?000s?|actuals?|exact|unscaled|%|bps|x|M|MM|Mn|B|K|credits?|tokens?|customers?)\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();

  // 1. Metered Consumption / AI Compute Credits & Unit Pricing (RT76-01 & RT76-03: multi-currency & $/1M tokens!)
  if (
    (new RegExp(`\\b(?:price\\s+per\\s+(?:compute\\s+)?(?:(?:1\\s*[mk]\\s*)?(?:credit|token|gpu[- ]?hr|unit))|avg\\.?\\s+credit\\s+price)|${CCY_TOK}\\s*\\/\\s*(?:(?:1\\s*[mk]\\s*)?(?:credit|tokens?|gpu[- ]?hr))`, "i").test(l)) &&
    !hasPctMarker
  ) {
    return { key: "PRICE_PER_CREDIT", priority: prio };
  }
  if (/\b(?:(?:compute|cloud|ai|inference|billed|consumed)\s+(?:credits?|tokens?|gpu[- ]?hours?|compute\s+units?)|credits?\s+consumed)\b/i.test(lClean) && !hasPctMarker && !hasPerUnit && !/\b(?:revenue|price|cost|spend)\b/i.test(l)) {
    return { key: "COMPUTE_CREDITS", priority: prio };
  }

  // 2. RPO & cRPO Rollforward, Mix & Coverage (RT76-03: exclude growth/yoy/qoq/bookings/recognized/fx/duration!)
  if (/\b(?:crpo\s+coverage|current\s+rpo\s+coverage|crpo\s*\/\s*(?:annualized\s+)?rev(?:enue)?)\b/i.test(l) && !hasMoneyScaleMarker && !/\b(?:growth|yoy|qoq|change)\b/i.test(l)) {
    return { key: "CRPO_COVERAGE", priority: prio };
  }
  if (
    (/\b(?:crpo\s*(?:%|pct|mix|share|%\s*of\s*(?:total\s+)?rpo)|current\s+rpo\s*(?:%|pct|mix|share|as\s*%\s*of\s*rpo))\b/i.test(l) ||
      (/\b(?:crpo|current\s+rpo)\b/i.test(l) && hasPctMarker)) &&
    !hasMoneyScaleMarker &&
    !/\b(?:growth|yoy|qoq|change|delta)\b/i.test(l)
  ) {
    return { key: "CRPO_MIX_PCT", priority: prio };
  }
  if (/\b(?:current\s+(?:rpo|remaining\s+performance\s+obligations?)|\bcrpo\b)\b/i.test(lClean) && !hasPctMarker && !/\b(?:coverage|mix|share|growth|yoy|qoq|bookings?|additions?|recognized|fx|duration|term)\b/i.test(l)) {
    return { key: "CRPO", priority: prio };
  }
  if (/\b(?:beginning|opening|starting)\s+(?:rpo|remaining\s+performance\s+obligations?)\b/i.test(lClean) && !hasPctMarker) {
    return { key: "BEG_RPO", priority: prio };
  }
  if (/\b(?:(?:new\s+)?(?:(?:c)?rpo\s+)?(?:bookings?|contract\s+additions?|rpo\s+additions?))\b/i.test(lClean) && !hasPctMarker && !/\b(?:gaming|gross\s+bookings|growth|yoy|qoq)\b/i.test(l)) {
    return { key: "RPO_BOOKINGS", priority: /\bcrpo\b/i.test(lClean) ? 1 : prio };
  }
  if (
    /\b(?:(?:ending|closing|total)?\s*(?:rpo|remaining\s+performance\s+obligations?))\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\b(?:beginning|opening|current|crpo|bookings?|additions?|coverage|mix|growth|yoy|qoq|recognized|fx|acquisit|duration|term|life|amort)\b/i.test(lClean)
  ) {
    return { key: "END_RPO", priority: /\b(?:ending|closing|total)\b/i.test(lClean) ? 3 : prio };
  }

  // 3. Multi-Module / Platform Adoption (RT76-03: exclude growth & $100K+ ARR cohort subsets; support Datadog 4+ Products!)
  if (
    (/\b(?:multi[- ]?module|platform\s+adoption|\d+\+\s*(?:modules?|products?))\b/i.test(l) &&
      (hasPctMarker || /\b(?:adoption|penetration|rate|share|%)\b/i.test(l))) &&
    !hasMoneyScaleMarker &&
    !/\b(?:customers?\s+count|growth|yoy|qoq|change|delta)\b/i.test(l)
  ) {
    return { key: "MULTI_MODULE_PCT", priority: prio };
  }
  if (/\b(?:multi[- ]?module\s+(?:customers?|accounts?)|customers?\s+(?:with|using)\s+\d+\+\s*(?:modules?|products?))\b/i.test(lClean) && !hasPctMarker && !/\b(?:growth|yoy|qoq)\b/i.test(l)) {
    return { key: "MULTI_MODULE_CUST", priority: prio };
  }
  if (
    /\b(?:total\s+(?:cloud\s+|enterprise\s+|active\s+)?customers?|ending\s+customers?|customer\s+count)\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\b(?:multi|module|revenue|acquisition|cost|growth|yoy|qoq|arr\b|\$\d+[kmb]\+|\d+[kmb]\+)\b/i.test(l)
  ) {
    return { key: "TOTAL_CUST", priority: prio, isGeneric: true };
  }

  // 4. Cloud Hosting / GPU Inference COGS & Rule of 40 (RT76-03: require costs/cogs/expense/spend & exclude growth/hosting-revenues while allowing "% of Revenue"!)
  if (
    /\b(?:(?:cloud\s+)?hosting|gpu\s+(?:inference|compute|cloud)|infrastructure\s+cogs)\b/i.test(l) &&
    (hasPctMarker || /\b(?:intensity|ratio)\b|%\s*of\s*rev(?:enues?)?/i.test(l)) &&
    !hasMoneyScaleMarker &&
    !/\b(?:growth|yoy|qoq|change|margin)\b/i.test(l) &&
    !/\b(?:hosting|gpu|cloud\s+hosting)\s+revenues?\b/i.test(l)
  ) {
    return { key: "HOSTING_COGS_PCT", priority: prio };
  }
  if (
    /\b(?:(?:cloud\s+)?hosting\s+(?:costs?|cogs|expense|spend)|gpu\s+(?:inference|compute|cloud)\s+(?:costs?|cogs|expense|spend)|third[- ]party\s+cloud\s+infrastructure\s+(?:costs?|cogs|expense))\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\b(?:revenues?|growth|yoy|qoq|customers?|assets?|commitments?)\b/i.test(l)
  ) {
    return { key: "HOSTING_GPU_COGS", priority: prio };
  }
  if (/\b(?:rule\s+of\s+40(?:\s+score)?)\b/i.test(lClean) && !hasMoneyScaleMarker) {
    return { key: "RULE_OF_40_PCT", priority: prio };
  }

  // 5. Cloud / AI Revenue Streams & Growth (RT76-03: exclude QoQ/Deferred/CoR/CC growth; add Product/Subscription & Support/GPU Cloud/Usage/Inference!)
  if (
    /\b(?:(?:total\s+|product\s+|cloud\s+|yoy\s+)?revenue\s+growth(?:\s+rate)?)\b/i.test(lClean) &&
    !hasMoneyScaleMarker &&
    !/\b(?:qoq|deferred|cost\s+of|subscription|services|segment|constant\s+currency|organic|pro\s+forma|crpo|rpo)\b/i.test(l)
  ) {
    return { key: "REV_GROWTH_PCT", priority: /\b(?:total|yoy)\b/i.test(lClean) ? 3 : prio, isGeneric: true };
  }
  if (/\b(?:(?:consumption|usage(?:[- ]based)?|metered|product(?:\s+consumption)?|(?:ai\s+)?inference|compute|gpu\s+cloud)\s+revenues?)\b/i.test(lClean) && !hasPctMarker && !hasPerUnit && !/\b(?:cost|growth|deferred)\b/i.test(l)) {
    return { key: "CONSUMPTION_REV", priority: prio };
  }
  if (/\b(?:(?:platform\s+)?(?:subscription(?:\s+and\s+support)?|cloud\s+subscription|security\s+subscription|saas\s+subscription)\s+revenues?)\b/i.test(lClean) && !hasPctMarker && !hasPerUnit && !/\b(?:cost|growth|deferred)\b/i.test(l)) {
    return { key: "PLATFORM_SUB_REV", priority: prio };
  }
  if (/\b(?:(?:professional\s+services|implementation|support\s+and\s+services)\s+revenues?|professional\s+services)\b/i.test(lClean) && !hasPctMarker && !hasPerUnit && !/\b(?:cost|margin|cogs|growth)\b/i.test(l)) {
    return { key: "PROF_SERV_REV", priority: prio };
  }
  if (/\b(?:other\s+(?:cloud\s+|product\s+)?revenues?)\b/i.test(lClean) && !hasPctMarker && !hasPerUnit && !/\b(?:cost|growth)\b/i.test(l)) {
    return { key: "OTHER_CLOUD_REV", priority: prio, isGeneric: true };
  }

  // 6. P&L & Free Cash Flow (RT76-03: exclude per share from FCF & separate Non-GAAP priority!)
  if (/\b(?:cost\s+of\s+(?:revenues?|sales|product\s+revenues?)|total\s+cost\s+of\s+revenues?)\b/i.test(lClean) && !hasPctMarker && !/\b(?:hosting|gpu|growth)\b/i.test(l)) {
    return { key: "COST_OF_REV", priority: prio, isGeneric: true };
  }
  if (/\b(?:(?:non[- ]gaap\s+|adjusted\s+|gaap\s+)?gross\s+(?:profit\s+)?margin)\b/i.test(lClean) && !hasMoneyScaleMarker && !/\b(?:growth|change)\b/i.test(l)) {
    return { key: "GROSS_MARGIN", priority: prio, isGeneric: true };
  }
  if (/\b(?:(?:non[- ]gaap\s+|adjusted\s+|gaap\s+)?gross\s+profit)\b/i.test(lClean) && !hasPctMarker && !/\b(?:margin|growth)\b/i.test(l)) {
    return { key: "GROSS_PROFIT", priority: prio, isGeneric: true };
  }
  if (/\b(?:(?:non[- ]gaap\s+|adjusted\s+|gaap\s+)?operating\s+(?:income\s+)?margin)\b/i.test(lClean) && !hasMoneyScaleMarker && !/\b(?:growth|change)\b/i.test(l)) {
    return { key: "OP_MARGIN", priority: prio, isGeneric: true };
  }
  if (/\b(?:(?:non[- ]gaap\s+|adjusted\s+|gaap\s+)?operating\s+income)\b/i.test(lClean) && !hasPctMarker && !/\b(?:margin|growth)\b/i.test(l)) {
    return { key: "OP_INCOME", priority: prio, isGeneric: true };
  }
  if (/\b(?:(?:adjusted\s+)?(?:free\s+cash\s+flow|fcf)\s+margin)\b/i.test(lClean) && !hasMoneyScaleMarker && !/\b(?:growth|change)\b/i.test(l)) {
    return { key: "FCF_MARGIN", priority: prio, isGeneric: true };
  }
  if (/\b(?:(?:adjusted\s+)?(?:free\s+cash\s+flow|\bfcf\b))\b/i.test(lClean) && !hasPctMarker && !hasPerUnit && !/\b(?:margin|conversion|yield|per\s+share|growth)\b/i.test(l)) {
    return { key: "FCF", priority: prio, isGeneric: true };
  }
  if (/\b(?:operating\s+cash\s+flow|cash\s+(?:flow\s+)?from\s+operating\s+activities|\bocf\b)\b/i.test(lClean) && !hasPctMarker) {
    return { key: "OCF", priority: prio, isGeneric: true };
  }
  if (/\b(?:capital\s+expenditures?|\bcapex\b|purchases?\s+of\s+property)\b/i.test(lClean) && !hasPctMarker) {
    return { key: "CAPEX", priority: prio, isGeneric: true };
  }
  if (
    (/\b(?:(?:total|consolidated)\s+(?:cloud\s+|net\s+)?revenues?|net\s+revenues?|total\s+revenues?)\b/i.test(lClean) || /^revenues?$/i.test(lClean)) &&
    !hasPctMarker &&
    !hasPerUnit &&
    !/\b(?:cost(?:\s+of)?|margin|ratio|growth|per\s+|consumption|usage|subscription|professional|deferred|recognized)\b/i.test(l)
  ) {
    return { key: "TOTAL_REV", priority: /^revenues?$/i.test(lClean) ? 1 : isTotal ? 3 : 2, isGeneric: true };
  }

  return null;
}

const PCT_KEYS = new Set<CloudKey>([
  "REV_GROWTH_PCT",
  "CRPO_MIX_PCT",
  "MULTI_MODULE_PCT",
  "HOSTING_COGS_PCT",
  "GROSS_MARGIN",
  "OP_MARGIN",
  "FCF_MARGIN",
  "RULE_OF_40_PCT",
]);
const MONEY_KEYS = new Set<CloudKey>([
  "CONSUMPTION_REV",
  "PLATFORM_SUB_REV",
  "PROF_SERV_REV",
  "OTHER_CLOUD_REV",
  "TOTAL_REV",
  "BEG_RPO",
  "RPO_BOOKINGS",
  "END_RPO",
  "CRPO",
  "HOSTING_GPU_COGS",
  "COST_OF_REV",
  "GROSS_PROFIT",
  "OP_INCOME",
  "OCF",
  "CAPEX",
  "FCF",
]);
const UNIT_MONEY_KEYS = new Set<CloudKey>(["PRICE_PER_CREDIT"]);
const COUNT_KEYS = new Set<CloudKey>(["COMPUTE_CREDITS", "TOTAL_CUST", "MULTI_MODULE_CUST"]);

const CORE_CLOUD_OPS_KEYS = new Set<CloudKey>([
  "COMPUTE_CREDITS",
  "PRICE_PER_CREDIT",
  "CONSUMPTION_REV",
  "BEG_RPO",
  "RPO_BOOKINGS",
  "END_RPO",
  "CRPO",
  "CRPO_MIX_PCT",
  "CRPO_COVERAGE",
  "MULTI_MODULE_CUST",
  "MULTI_MODULE_PCT",
  "HOSTING_GPU_COGS",
  "HOSTING_COGS_PCT",
  "RULE_OF_40_PCT",
]);

interface ExtractedRow {
  row: number;
  label: string;
  classified: ClassifiedCloudRow;
  sectionMoneyScale: number;
  sectionCountScale: number;
  sectionCcy: string;
}

function getRowString(sheet: XlsxSheetModel, row: number, col: number): string {
  const cell = sheet.cells.get(`${colToLetter(col)}${row}`);
  const v = cellEffectiveValue(cell);
  if (v === undefined || v === null) return "";
  return String(v).trim();
}

function isNonCloudSheet(sheetName: string, bannerText: string, rows: ExtractedRow[], numericDataLabels = ""): boolean {
  const hasCoreCloud = rows.some((r) => !r.classified.isGeneric && CORE_CLOUD_OPS_KEYS.has(r.classified.key));
  const combined = `${sheetName} ${bannerText}`;
  const allDataText = `${combined} ${numericDataLabels}`;
  const hasExplicitCloudBanner =
    /\b(?:snowflake|datadog|crowdstrike|cloudflare|palo\s+alto|zscaler|mongodb|confluent|elastic|sentinelone|cybersecurity|iaas\b|paas\b|cloud\s+infrastructure|consumption\s+ai|ai\s+inference|ai\s+platform|coreweave|cloud\s+platform)\b/i.test(
      combined,
    );
  const isStrictOtherSector =
    /\b(?:title\s*iv|enrollments?|tuition|tipping\s+fee|landfill|airspace|billable\s+hours?|consultant\s+utilization|crack\s+spread|mbpd\b|cet1\b|basel\s*iii|net\s+interest\s+margin|reit\b|ffo\b|asm\b|prasm\b|casm\b|medical\s+loss\s+ratio|licensed\s+beds?|aum\b|darts\b|revpar\b|table\s+games?\s+drop|albd\b|wafer\s+asp|fleet\s+oec|funded\s+backlog|trade\s+promotions?|ecpm\b|gaming\s+bookings?|tower\s+tenancy|gmv\b|mapcs?\b|tpv\b|interchange\s+fees?)\b/i.test(
      allDataText,
    );
  if (isStrictOtherSector) return true;
  if (!hasExplicitCloudBanner && /\basc\s*606\s+deferred\s+revenue\s+rollforward\b/i.test(allDataText)) return true;
  // Require core Cloud/Cyber/Consumption-AI keys (or explicit Cloud/Cyber/AI banner + subscription/revenue/FCF rows)!
  const hasCloudSupport = rows.some((r) => ["PLATFORM_SUB_REV", "PROF_SERV_REV", "TOTAL_REV", "FCF", "GROSS_PROFIT"].includes(r.classified.key));
  if (!hasCoreCloud && !(hasExplicitCloudBanner && hasCloudSupport)) return true;
  // RT76-08: Reject generic B2B SaaS ARR/Rule-of-40 or plain "Hosting Costs" P&Ls unless they have unmistakable Cloud/Cyber/AI keys or explicit Cloud banner!
  const hasUnmistakableCloudKey = rows.some(
    (r) =>
      ["COMPUTE_CREDITS", "PRICE_PER_CREDIT", "CONSUMPTION_REV", "CRPO_COVERAGE", "MULTI_MODULE_CUST", "MULTI_MODULE_PCT"].includes(r.classified.key) ||
      ((r.classified.key === "HOSTING_GPU_COGS" || r.classified.key === "HOSTING_COGS_PCT") && /\b(?:gpu|inference|hyperscaler|third[- ]party\s+cloud)\b/i.test(r.label)),
  );
  if (!hasExplicitCloudBanner && !hasUnmistakableCloudKey) return true;
  return false;
}

export function runCloudCyberAiAudit(
  input: {
    pdfModel?: PdfExtractionResult;
    xlsxModel?: XlsxWorkbookModel;
  },
  opts?: CloudAuditOptions,
): CloudAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "Workbook";
  const warnings: string[] = [];
  const checks: CloudAuditCheck[] = [];
  const schedule: CloudPeriodSchedule[] = [];

  const userMat =
    opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0
      ? opts.materiality
      : undefined;
  const userCcy = opts?.currency && /^[A-Z]{3}$/.test(opts.currency.toUpperCase()) ? opts.currency.toUpperCase() : undefined;
  let workbookCurrency = userCcy ?? "USD";
  let currencyDetected = Boolean(userCcy);

  const wb = input.xlsxModel;
  if (!wb) {
    return {
      sourceName,
      currency: workbookCurrency,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: { standardLabel: "Institutional Cybersecurity, Cloud Infrastructure & Consumption AI", periodCount: 0 },
      schedule,
      checks,
      warnings,
    };
  }

  let checkCounter = 0;

  for (const sheet of wb.sheets) {
    let maxRow = 0;
    let maxCol = 0;
    for (const c of sheet.cells.values()) {
      if (c.row > maxRow) maxRow = c.row;
      if (c.col > maxCol) maxCol = c.col;
    }
    if (maxRow === 0 || maxCol < 2) continue;

    // 1. Detect period header row
    let headerRow = -1;
    let labelCol = 1;
    let periodCols: Array<{ col: number; label: string }> = [];
    const scanMax = Math.min(maxRow, 20);
    for (let r = 1; r <= scanMax; r++) {
      const found: Array<{ col: number; label: string }> = [];
      for (let c = 1; c <= Math.min(maxCol, 40); c++) {
        const txt = getRowString(sheet, r, c);
        if (txt && isPeriodHeader(txt)) found.push({ col: c, label: txt });
      }
      if (found.length > periodCols.length) {
        periodCols = found;
        headerRow = r;
        labelCol = Math.max(1, found[0]!.col - 1);
      }
    }
    if (headerRow < 0 || periodCols.length === 0) continue;

    // 2. Gather banner text
    const bannerParts: string[] = [sheet.name];
    for (let r = 1; r <= headerRow; r++) {
      for (let c = 1; c <= Math.min(maxCol, 12); c++) {
        const s = getRowString(sheet, r, c);
        if (s) bannerParts.push(s);
      }
    }
    const bannerText = bannerParts.join(" ");
    const baseMoneyScale = inferMoneyScaleFromText(stripNonMoneyScaleClauses(bannerText)) ?? 1;
    const baseCountScale = inferUnitCountScaleFromText(bannerText) ?? 1;
    const sheetCcy = userCcy ?? inferCurrencyFromText(bannerText);

    // 3. Extract classified rows with section scale & currency tracking
    let curMoneyScale = baseMoneyScale;
    let curCountScale = baseCountScale;
    let curCcy = sheetCcy ?? "USD";
    const extractedRows: ExtractedRow[] = [];
    const numericDataLabelParts: string[] = [];

    for (let r = headerRow + 1; r <= maxRow; r++) {
      let lbl = getRowString(sheet, r, labelCol);
      if (!lbl && labelCol > 1) lbl = getRowString(sheet, r, 1);
      if (!lbl) continue;

      let hasPeriodData = false;
      for (const pc of periodCols) {
        const cell = sheet.cells.get(`${colToLetter(pc.col)}${r}`);
        if (cell && (parseNumericWithCurrency(cell).value !== undefined || cellErrorCode(cell) !== null)) {
          hasPeriodData = true;
          break;
        }
      }
      if (!hasPeriodData) {
        const secM = inferMoneyScaleFromText(stripNonMoneyScaleClauses(lbl));
        if (secM !== undefined) curMoneyScale = secM;
        const secU = inferUnitCountScaleFromText(lbl);
        if (secU !== undefined) curCountScale = secU;
        const secC = inferCurrencyFromText(lbl);
        if (secC && !userCcy) curCcy = secC;
        continue;
      }

      numericDataLabelParts.push(lbl);
      const classified = classifyCloudRow(lbl);
      if (classified) {
        extractedRows.push({
          row: r,
          label: lbl,
          classified,
          sectionMoneyScale: curMoneyScale,
          sectionCountScale: curCountScale,
          sectionCcy: curCcy,
        });
      }
    }

    if (extractedRows.length === 0) continue;
    if (isNonCloudSheet(sheet.name, bannerText, extractedRows, numericDataLabelParts.join(" "))) continue;

    // Consensus currency
    const cellCcyCounts = new Map<string, number>();
    for (const er of extractedRows) {
      for (const pc of periodCols) {
        const p = parseNumericWithCurrency(sheet.cells.get(`${colToLetter(pc.col)}${er.row}`));
        if (p.currency) cellCcyCounts.set(p.currency, (cellCcyCounts.get(p.currency) ?? 0) + 1);
      }
    }
    let consensusCcy: string | undefined;
    let bestCcyCount = 0;
    for (const [k, cnt] of cellCcyCounts) {
      if (cnt > bestCcyCount) {
        bestCcyCount = cnt;
        consensusCcy = k;
      }
    }
    const finalSheetCcy = userCcy ?? sheetCcy ?? consensusCcy ?? "USD";
    if (!currencyDetected && (sheetCcy || finalSheetCcy !== "USD")) {
      workbookCurrency = finalSheetCcy;
      currencyDetected = true;
    }

    // RT76-10: Bounded-margin-first whole-percent voting so hyper-growth AI startups (Rev Growth = 2.00, GM = 0.68) stay decimal!
    const BOUNDED_PCT_KEYS = new Set<CloudKey>(["CRPO_MIX_PCT", "MULTI_MODULE_PCT", "HOSTING_COGS_PCT", "GROSS_MARGIN", "OP_MARGIN", "FCF_MARGIN"]);
    let boundedWholeVotes = 0;
    let boundedDecVotes = 0;
    let unboundedWholeVotes = 0;
    let unboundedDecVotes = 0;
    for (const pc of periodCols) {
      for (const er of extractedRows) {
        if (!PCT_KEYS.has(er.classified.key)) continue;
        const cell = sheet.cells.get(`${colToLetter(pc.col)}${er.row}`);
        if (!cell || cellHasRealPercentFmt(cell)) continue;
        const parsed = parseNumericWithCurrency(cell);
        if (parsed.value === undefined || parsed.isZeroDash || parsed.hadPercentSign || parsed.hadBps || /\bbps\b/i.test(er.label)) continue;
        const av = Math.abs(parsed.value);
        if (BOUNDED_PCT_KEYS.has(er.classified.key)) {
          if (av > 1.5 && av <= 150) boundedWholeVotes += 4;
          else if (av > 0 && av <= 1.0) boundedDecVotes += 2;
        } else {
          if (av > 10 && av <= 500) unboundedWholeVotes += 2;
          else if (av > 0 && av <= 3.0) unboundedDecVotes += 2;
        }
      }
    }
    const sheetUsesWholePct =
      boundedWholeVotes + boundedDecVotes > 0
        ? boundedWholeVotes > 0 && boundedWholeVotes >= boundedDecVotes
        : unboundedWholeVotes > 0 && unboundedWholeVotes >= unboundedDecVotes;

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

    const priorEndRpoBySeries = new Map<string, { period: string; pInfo: PeriodKindInfo; val: number; ref: CloudCellRef; scale: number; ccy: string }>();

    for (let pcIdx = 0; pcIdx < sortedPeriodCols.length; pcIdx++) {
      const pc = sortedPeriodCols[pcIdx]!;
      const rawPInfo = parsePeriodInfo(pc.label);
      const dp = expDateParts[pcIdx];
      let pInfo: PeriodKindInfo = rawPInfo;
      const hasExplicitPeriodPrefix = /^(?:(?:fiscal\s+)?year|twelve\s+months|three\s+months|six\s+months|nine\s+months|quarter)\s+ended\b/i.test(pc.label.trim());
      if (dp && !hasExplicitPeriodPrefix) {
        const isQuarterlyDate =
          !allSameMonthAnnual && minExpDateDelta !== undefined && minExpDateDelta >= 75 && minExpDateDelta <= 105;
        const isHalfDate =
          !allSameMonthAnnual && !isQuarterlyDate && minExpDateDelta !== undefined && minExpDateDelta >= 165 && minExpDateDelta <= 200;
        if (isQuarterlyDate) pInfo = { kind: "Q", year: dp.y, sub: Math.ceil(dp.m / 3), months: 3 };
        else if (isHalfDate) pInfo = { kind: "H", year: dp.y, sub: dp.m <= 6 ? 1 : 2, months: 6 };
      }

      interface ValEntry {
        value: number;
        ref: CloudCellRef;
        priority: number;
        scale: number;
        sectionMoneyScale: number;
        ccy: string;
      }

      const vals = new Map<CloudKey, ValEntry>();
      const errKeys = new Map<CloudKey, { code: string; ref: CloudCellRef }>();

      for (const er of extractedRows) {
        const addr = `${colToLetter(pc.col)}${er.row}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const ref: CloudCellRef = { sheet: sheet.name, address: addr, label: er.label };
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
          } else if (!cellHasRealPercentFmt(cell) && sheetUsesWholePct) {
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
        } else if (COUNT_KEYS.has(key)) {
          if (parsed.inlineScale === undefined) {
            const rowScale = inferRowCountScale(er.label) ?? inferUnitCountScaleFromText(er.label);
            usedScale = rowScale ?? er.sectionCountScale;
            v = v * usedScale;
          } else {
            usedScale = parsed.inlineScale;
          }
        } else if (UNIT_MONEY_KEYS.has(key)) {
          usedScale = parsed.inlineScale ?? 1;
          const rawStr = typeof cellEffectiveValue(cell) === "string" ? String(cellEffectiveValue(cell)) : "";
          const perDiv = inferPerUnitDivisor(`${er.label} ${rawStr}`);
          if (perDiv > 1) v = v / perDiv;
        }

        const existing = vals.get(key);
        if (!existing || er.classified.priority > existing.priority) {
          const rowLabelCcy = inferCurrencyFromText(er.label);
          vals.set(key, {
            value: v,
            ref,
            priority: er.classified.priority,
            scale: usedScale,
            sectionMoneyScale: er.sectionMoneyScale,
            ccy: userCcy ?? parsed.currency ?? rowLabelCcy ?? er.sectionCcy,
          });
        }
      }

      if (vals.size === 0 && errKeys.size === 0) continue;
      const periodCcys = new Set([...vals.values()].map((ve) => ve.ccy).filter(Boolean));
      const periodCcy = periodCcys.size === 1 ? [...periodCcys][0]! : finalSheetCcy;

      const pushCheck = (
        accountKey: string,
        label: string,
        expected: number | string,
        actual: number | string,
        unit: CloudCheckUnit,
        status: CloudCheckStatus,
        detail: string,
        refs: CloudCellRef[],
        variance?: number,
      ) => {
        checkCounter++;
        checks.push({
          id: `CLD-${checkCounter}`,
          sheet: sheet.name,
          period: pc.label,
          periodColIdx: pc.col,
          currency: periodCcy,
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

      const hasCurrencyMismatch = (contextLabel: string, unit: CloudCheckUnit, entries: ValEntry[]): boolean => {
        const distinct = new Set(entries.map((e) => e.ccy).filter(Boolean));
        if (distinct.size <= 1) return false;
        const ccyList = [...distinct].join(" vs ");
        pushCheck(
          "CLD_CURRENCY_MISMATCH",
          `${contextLabel} Cross-Currency Mismatch (${pc.label})`,
          "Single consistent currency",
          ccyList,
          unit,
          "FAIL",
          `Cannot reconcile ${contextLabel} across mismatched currencies (${ccyList}) without explicit FX conversion.`,
          entries.map((e) => e.ref),
        );
        return true;
      };

      // Surface formula errors cleanly
      for (const [k, info] of errKeys) {
        pushCheck(
          `CLD_ERR_${k}`,
          `Formula Error in ${info.ref.label ?? k} (${pc.label})`,
          "Valid numeric value",
          info.code,
          "CURRENCY",
          "FAIL",
          `Cell ${info.ref.sheet}!${info.ref.address} evaluated to ${info.code}.`,
          [info.ref],
        );
      }

      const creditsE = vals.get("COMPUTE_CREDITS");
      const priceCredE = vals.get("PRICE_PER_CREDIT");
      const consRevE = vals.get("CONSUMPTION_REV");
      const platSubE = vals.get("PLATFORM_SUB_REV");
      const profServE = vals.get("PROF_SERV_REV");
      const othRevE = vals.get("OTHER_CLOUD_REV");
      const totRevE = vals.get("TOTAL_REV");
      const revGrE = vals.get("REV_GROWTH_PCT");
      const begRpoE = vals.get("BEG_RPO");
      const bookRpoE = vals.get("RPO_BOOKINGS");
      const endRpoE = vals.get("END_RPO");
      const crpoE = vals.get("CRPO");
      const crpoMixE = vals.get("CRPO_MIX_PCT");
      const crpoCovE = vals.get("CRPO_COVERAGE");
      const totCustE = vals.get("TOTAL_CUST");
      const mmCustE = vals.get("MULTI_MODULE_CUST");
      const mmPctE = vals.get("MULTI_MODULE_PCT");
      const hostCogsE = vals.get("HOSTING_GPU_COGS");
      const hostPctE = vals.get("HOSTING_COGS_PCT");
      const corE = vals.get("COST_OF_REV");
      const gpE = vals.get("GROSS_PROFIT");
      const gmE = vals.get("GROSS_MARGIN");
      const opIncE = vals.get("OP_INCOME");
      const opMgnE = vals.get("OP_MARGIN");
      const ocfE = vals.get("OCF");
      const capexE = vals.get("CAPEX");
      const fcfE = vals.get("FCF");
      const fcfMgnE = vals.get("FCF_MARGIN");
      const r40E = vals.get("RULE_OF_40_PCT");

      const periodMaxMoneyScale = Math.max(
        baseMoneyScale,
        ...[...vals.entries()].filter(([k]) => MONEY_KEYS.has(k)).map(([, ve]) => ve.scale),
      );
      const moneyTol = userMat !== undefined ? Math.max(userMat, 1e-6) : Math.max(100, periodMaxMoneyScale * 0.015);
      const localMoneyTol = (...entries: Array<ValEntry | undefined>) => {
        if (userMat !== undefined) return Math.max(userMat, 1e-6);
        const maxS = Math.max(baseMoneyScale, ...entries.map((e) => e?.scale ?? 1));
        return Math.max(100, maxS * 0.015);
      };
      const pctTol = 0.0025;

      // Domain guards
      let creditsInv = false;
      let priceCredInv = false;
      let consRevInv = false;
      let totRevInv = false;
      let begRpoInv = false;
      let endRpoInv = false;
      let crpoInv = false;
      let crpoMixInv = false;
      let crpoCovInv = false;
      let totCustInv = false;
      let mmCustInv = false;
      let mmPctInv = false;
      let hostPctInv = false;
      let gmInv = false;

      if (creditsE && creditsE.value < 0) {
        creditsInv = true;
        pushCheck("CLD_CREDITS_DOMAIN_ERR", `Negative Compute Credits (${pc.label})`, ">= 0", creditsE.value, "COUNT", "FAIL", `Compute Credits (${formatCount(creditsE.value)}) cannot be negative.`, [creditsE.ref]);
      }
      if (priceCredE && priceCredE.value < 0) {
        priceCredInv = true;
        pushCheck("CLD_PRICE_DOMAIN_ERR", `Negative Price per Credit (${pc.label})`, ">= 0", priceCredE.value, "UNIT_MONEY", "FAIL", `Price per Credit (${formatCloudUnitMoney(priceCredE.value, priceCredE.ccy)}) cannot be negative.`, [priceCredE.ref]);
      }
      if (consRevE && consRevE.value < 0) {
        consRevInv = true;
        pushCheck("CLD_CONS_REV_DOMAIN_ERR", `Negative Consumption Revenue (${pc.label})`, ">= 0", consRevE.value, "CURRENCY", "FAIL", `Consumption Revenue (${formatCloudMoney(consRevE.value, consRevE.ccy)}) cannot be negative.`, [consRevE.ref]);
      }
      if (totRevE && totRevE.value < 0) {
        totRevInv = true;
        pushCheck("CLD_REV_DOMAIN_ERR", `Negative Total Revenue (${pc.label})`, ">= 0", totRevE.value, "CURRENCY", "FAIL", `Total Revenue (${formatCloudMoney(totRevE.value, totRevE.ccy)}) cannot be negative.`, [totRevE.ref]);
      }
      if (begRpoE && begRpoE.value < 0) {
        begRpoInv = true;
        pushCheck("CLD_BEG_RPO_DOMAIN_ERR", `Negative Beginning RPO (${pc.label})`, ">= 0", begRpoE.value, "CURRENCY", "FAIL", `Beginning RPO (${formatCloudMoney(begRpoE.value, begRpoE.ccy)}) cannot be negative.`, [begRpoE.ref]);
      }
      if (endRpoE && endRpoE.value < 0) {
        endRpoInv = true;
        pushCheck("CLD_END_RPO_DOMAIN_ERR", `Negative Ending RPO (${pc.label})`, ">= 0", endRpoE.value, "CURRENCY", "FAIL", `Ending RPO (${formatCloudMoney(endRpoE.value, endRpoE.ccy)}) cannot be negative.`, [endRpoE.ref]);
      }
      if (crpoE && crpoE.value < 0) {
        crpoInv = true;
        pushCheck("CLD_CRPO_DOMAIN_ERR", `Negative Current RPO (${pc.label})`, ">= 0", crpoE.value, "CURRENCY", "FAIL", `Current RPO (${formatCloudMoney(crpoE.value, crpoE.ccy)}) cannot be negative.`, [crpoE.ref]);
      }
      if (crpoE && !crpoInv && endRpoE && !endRpoInv) {
        if (crpoE.ccy !== endRpoE.ccy) {
          crpoInv = true;
          hasCurrencyMismatch("Current RPO vs Total RPO", "CURRENCY", [crpoE, endRpoE]);
        } else if (crpoE.value > endRpoE.value * 1.0001) {
          crpoInv = true;
          pushCheck("CLD_CRPO_EXCEEDS_RPO_ERR", `Current RPO Exceeds Total RPO (${pc.label})`, `<= ${formatCloudMoney(endRpoE.value, endRpoE.ccy)}`, crpoE.value, "CURRENCY", "FAIL", `Current RPO (${formatCloudMoney(crpoE.value, crpoE.ccy)}) cannot exceed Total RPO (${formatCloudMoney(endRpoE.value, endRpoE.ccy)}).`, [crpoE.ref, endRpoE.ref]);
        }
      }
      if (crpoMixE && (crpoMixE.value < 0 || crpoMixE.value > 1.0)) {
        crpoMixInv = true;
        pushCheck("CLD_CRPO_MIX_DOMAIN_ERR", `cRPO % of Total RPO Out of Bounds (${pc.label})`, "0.00% .. 100.00%", crpoMixE.value, "PERCENT", "FAIL", `cRPO % (${(crpoMixE.value * 100).toFixed(2)}%) is outside [0%, 100%].`, [crpoMixE.ref]);
      }
      if (crpoCovE && crpoCovE.value < 0) {
        crpoCovInv = true;
        pushCheck("CLD_CRPO_COV_DOMAIN_ERR", `Negative cRPO Coverage (${pc.label})`, ">= 0.00x", crpoCovE.value, "MULTIPLE", "FAIL", `cRPO Coverage (${crpoCovE.value.toFixed(2)}x) cannot be negative.`, [crpoCovE.ref]);
      }
      if (totCustE && totCustE.value <= 0) {
        totCustInv = true;
        pushCheck("CLD_CUST_DOMAIN_ERR", `Non-Positive Total Customers (${pc.label})`, "> 0", totCustE.value, "COUNT", "FAIL", `Total Customers (${formatCount(totCustE.value)}) must be positive.`, [totCustE.ref]);
      }
      if (mmCustE && mmCustE.value < 0) {
        mmCustInv = true;
        pushCheck("CLD_MM_CUST_DOMAIN_ERR", `Negative Multi-Module Customers (${pc.label})`, ">= 0", mmCustE.value, "COUNT", "FAIL", `Multi-Module Customers (${formatCount(mmCustE.value)}) cannot be negative.`, [mmCustE.ref]);
      }
      if (mmCustE && !mmCustInv && totCustE && !totCustInv && mmCustE.value > totCustE.value) {
        mmCustInv = true;
        pushCheck("CLD_MM_EXCEEDS_CUST_ERR", `Multi-Module Customers Exceed Total Customers (${pc.label})`, `<= ${formatCount(totCustE.value)}`, mmCustE.value, "COUNT", "FAIL", `Multi-Module Customers (${formatCount(mmCustE.value)}) cannot exceed Total Customers (${formatCount(totCustE.value)}).`, [mmCustE.ref, totCustE.ref]);
      }
      if (mmPctE && (mmPctE.value < 0 || mmPctE.value > 1.0)) {
        mmPctInv = true;
        pushCheck("CLD_MM_PCT_DOMAIN_ERR", `Multi-Module Adoption Out of Bounds (${pc.label})`, "0.00% .. 100.00%", mmPctE.value, "PERCENT", "FAIL", `Multi-Module Adoption (${(mmPctE.value * 100).toFixed(2)}%) is outside [0%, 100%].`, [mmPctE.ref]);
      }
      if (hostPctE && hostPctE.value < 0) {
        hostPctInv = true;
        pushCheck("CLD_HOSTING_PCT_DOMAIN_ERR", `Negative Hosting/GPU COGS % (${pc.label})`, ">= 0.00%", hostPctE.value, "PERCENT", "FAIL", `Hosting/GPU COGS % (${(hostPctE.value * 100).toFixed(2)}%) cannot be negative.`, [hostPctE.ref]);
      }
      if (hostCogsE && corE && hostCogsE.ccy === corE.ccy && Math.abs(hostCogsE.value) > Math.abs(corE.value) + localMoneyTol(hostCogsE, corE)) {
        pushCheck("CLD_HOSTING_EXCEEDS_COGS_ERR", `Hosting/GPU COGS Exceeds Total Cost of Revenue (${pc.label})`, `<= ${formatCloudMoney(Math.abs(corE.value), corE.ccy)}`, Math.abs(hostCogsE.value), "CURRENCY", "FAIL", `Cloud Hosting / GPU COGS (${formatCloudMoney(Math.abs(hostCogsE.value), hostCogsE.ccy)}) cannot exceed Total Cost of Revenue (${formatCloudMoney(Math.abs(corE.value), corE.ccy)}).`, [hostCogsE.ref, corE.ref]);
      }
      if (gmE && gmE.value > 1.0) {
        gmInv = true;
        pushCheck("CLD_GM_DOMAIN_ERR", `Gross Margin Exceeds 100% (${pc.label})`, "<= 100.00%", gmE.value, "PERCENT", "FAIL", `Gross Margin (${(gmE.value * 100).toFixed(2)}%) cannot exceed 100%.`, [gmE.ref]);
      }

      // 1. Consumption / Metered Usage Revenue Proof: Credits × $/Credit = Consumption Revenue
      const consTargetE = consRevE && !consRevInv ? consRevE : totRevE && !totRevInv && !platSubE && !profServE && !othRevE ? totRevE : undefined;
      if (creditsE && !creditsInv && priceCredE && !priceCredInv && consTargetE) {
        if (!hasCurrencyMismatch("Consumption Revenue", "CURRENCY", [priceCredE, consTargetE])) {
          const expCons = creditsE.value * priceCredE.value;
          const diff = consTargetE.value - expCons;
          const tol =
            userMat !== undefined
              ? Math.max(userMat, 1e-6)
              : Math.max(localMoneyTol(consTargetE), 0.005 * Math.max(Math.abs(expCons), Math.abs(consTargetE.value)));
          pushCheck(
            "CLD_CONSUMPTION_REV_PROOF",
            `Metered Consumption Revenue (Credits × Price/Credit) Proof (${pc.label})`,
            expCons,
            consTargetE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Compute Credits (${formatCount(creditsE.value)}) × Price/Credit (${formatCloudUnitMoney(priceCredE.value, consTargetE.ccy)}) = ${formatCloudMoney(expCons, consTargetE.ccy)} vs reported ${formatCloudMoney(consTargetE.value, consTargetE.ccy)}.`,
            [creditsE.ref, priceCredE.ref, consTargetE.ref],
            diff,
          );
        }
      }

      // 2. Total Cloud Revenue Mix Bridge Proof (RT76-13: skip if any stream failed domain guard!)
      const mixStreams = [consRevE, platSubE, profServE, othRevE].filter((x): x is ValEntry => Boolean(x));
      if (mixStreams.length >= 2 && totRevE && !totRevInv && !consRevInv) {
        if (!hasCurrencyMismatch("Cloud Revenue Mix Bridge", "CURRENCY", [...mixStreams, totRevE])) {
          const sumMix = mixStreams.reduce((acc, x) => acc + x.value, 0);
          const diff = totRevE.value - sumMix;
          const tol = localMoneyTol(...mixStreams, totRevE);
          pushCheck(
            "CLD_REV_MIX_PROOF",
            `Cloud Revenue Mix Bridge Proof (${pc.label})`,
            sumMix,
            totRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Sum of ${mixStreams.length} Cloud Revenue Streams = ${formatCloudMoney(sumMix, totRevE.ccy)} vs Total Revenue ${formatCloudMoney(totRevE.value, totRevE.ccy)}.`,
            [...mixStreams.map((x) => x.ref), totRevE.ref],
            diff,
          );
        }
      }

      // 3. RPO Rollforward Proof: Beg RPO + Bookings − Recognized Revenue = Ending RPO
      if (begRpoE && !begRpoInv && bookRpoE && totRevE && !totRevInv && endRpoE && !endRpoInv) {
        if (!hasCurrencyMismatch("RPO Rollforward", "CURRENCY", [begRpoE, bookRpoE, totRevE, endRpoE])) {
          const expEndRpo = begRpoE.value + bookRpoE.value - totRevE.value;
          const diff = endRpoE.value - expEndRpo;
          const tol = localMoneyTol(begRpoE, bookRpoE, totRevE, endRpoE);
          pushCheck(
            "CLD_RPO_ROLLFORWARD_PROOF",
            `RPO Rollforward Proof (${pc.label})`,
            expEndRpo,
            endRpoE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Beg RPO (${formatCloudMoney(begRpoE.value, endRpoE.ccy)}) + Bookings (${formatCloudMoney(bookRpoE.value, endRpoE.ccy)}) − Revenue (${formatCloudMoney(totRevE.value, endRpoE.ccy)}) = ${formatCloudMoney(expEndRpo, endRpoE.ccy)} vs Ending RPO ${formatCloudMoney(endRpoE.value, endRpoE.ccy)}.`,
            [begRpoE.ref, bookRpoE.ref, totRevE.ref, endRpoE.ref],
            diff,
          );
        }
      }

      // 4. Series-Grouped RPO Carryforward Proof (RT76-05: flag cross-currency mismatch instead of silently skipping!)
      const seriesKey = pInfo.kind;
      const priorRpo = priorEndRpoBySeries.get(seriesKey);
      if (begRpoE && !begRpoInv && priorRpo && areConsecutivePeriods(priorRpo.pInfo, pInfo)) {
        if (priorRpo.ccy !== begRpoE.ccy) {
          pushCheck(
            "CLD_CURRENCY_MISMATCH",
            `RPO Carryforward Cross-Currency Mismatch (${priorRpo.period} -> ${pc.label})`,
            "Single consistent currency",
            `${priorRpo.ccy} vs ${begRpoE.ccy}`,
            "CURRENCY",
            "FAIL",
            `Cannot reconcile RPO Carryforward across mismatched currencies (${priorRpo.ccy} vs ${begRpoE.ccy}) without explicit FX conversion.`,
            [priorRpo.ref, begRpoE.ref],
          );
        } else {
          const diff = begRpoE.value - priorRpo.val;
          const tol =
            userMat !== undefined ? Math.max(userMat, 1e-6) : Math.max(100, Math.max(priorRpo.scale, begRpoE.scale) * 0.015);
          pushCheck(
            "CLD_RPO_CARRYFORWARD_PROOF",
            `RPO Carryforward (${priorRpo.period} -> ${pc.label})`,
            priorRpo.val,
            begRpoE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `${priorRpo.period} Ending RPO (${formatCloudMoney(priorRpo.val, begRpoE.ccy)}) vs ${pc.label} Beginning RPO (${formatCloudMoney(begRpoE.value, begRpoE.ccy)}).`,
            [priorRpo.ref, begRpoE.ref],
            diff,
          );
        }
      }
      if (endRpoE && !endRpoInv && (pInfo.kind === "FY" || pInfo.kind === "Q" || pInfo.kind === "H")) {
        priorEndRpoBySeries.set(seriesKey, { period: pc.label, pInfo, val: endRpoE.value, ref: endRpoE.ref, scale: endRpoE.scale, ccy: endRpoE.ccy });
      }

      // 5. Current RPO (cRPO) Share Proof
      if (crpoE && !crpoInv && endRpoE && !endRpoInv && endRpoE.value > 0 && crpoMixE && !crpoMixInv) {
        if (!hasCurrencyMismatch("cRPO Mix", "PERCENT", [crpoE, endRpoE])) {
          const expMix = crpoE.value / endRpoE.value;
          const diff = crpoMixE.value - expMix;
          pushCheck(
            "CLD_CRPO_MIX_PROOF",
            `Current RPO (cRPO) % of Total RPO Proof (${pc.label})`,
            expMix,
            crpoMixE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `cRPO (${formatCloudMoney(crpoE.value, endRpoE.ccy)}) / Total RPO (${formatCloudMoney(endRpoE.value, endRpoE.ccy)}) = ${(expMix * 100).toFixed(2)}% vs reported ${(crpoMixE.value * 100).toFixed(2)}%.`,
            [crpoE.ref, endRpoE.ref, crpoMixE.ref],
            diff,
          );
        }
      }

      // 6. cRPO Forward Coverage Proof (cRPO / Annualized Revenue)
      const annRev = totRevE && !totRevInv && totRevE.value > 0 ? totRevE.value * (12 / pInfo.months) : undefined;
      if (crpoE && !crpoInv && totRevE && !totRevInv && annRev && crpoCovE && !crpoCovInv) {
        if (!hasCurrencyMismatch("cRPO Coverage", "MULTIPLE", [crpoE, totRevE])) {
          const expCov = crpoE.value / annRev;
          const diff = crpoCovE.value - expCov;
          pushCheck(
            "CLD_CRPO_COVERAGE_PROOF",
            `cRPO Forward Revenue Coverage Proof (${pc.label})`,
            expCov,
            crpoCovE.value,
            "MULTIPLE",
            Math.abs(diff) <= 0.02 ? "PASS" : "FAIL",
            `cRPO (${formatCloudMoney(crpoE.value, totRevE.ccy)}) / Annualized Revenue (${formatCloudMoney(annRev, totRevE.ccy)}) = ${expCov.toFixed(2)}x vs reported ${crpoCovE.value.toFixed(2)}x.`,
            [crpoE.ref, totRevE.ref, crpoCovE.ref],
            diff,
          );
        }
      }

      // 7. Multi-Module / Platform Adoption Proof
      if (mmCustE && !mmCustInv && totCustE && !totCustInv && mmPctE && !mmPctInv) {
        const expMm = mmCustE.value / totCustE.value;
        const diff = mmPctE.value - expMm;
        pushCheck(
          "CLD_MULTI_MODULE_PROOF",
          `Multi-Module Platform Adoption Proof (${pc.label})`,
          expMm,
          mmPctE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Multi-Module Customers (${formatCount(mmCustE.value)}) / Total Customers (${formatCount(totCustE.value)}) = ${(expMm * 100).toFixed(2)}% vs reported ${(mmPctE.value * 100).toFixed(2)}%.`,
          [mmCustE.ref, totCustE.ref, mmPctE.ref],
          diff,
        );
      }

      // 8. Cloud Hosting / GPU Inference COGS Intensity Proof
      if (hostCogsE && totRevE && !totRevInv && totRevE.value > 0 && hostPctE && !hostPctInv) {
        if (!hasCurrencyMismatch("Hosting/GPU COGS Intensity", "PERCENT", [hostCogsE, totRevE])) {
          const expHost = Math.abs(hostCogsE.value) / totRevE.value;
          const diff = hostPctE.value - expHost;
          pushCheck(
            "CLD_HOSTING_INTENSITY_PROOF",
            `Cloud Hosting / GPU Inference COGS % of Revenue Proof (${pc.label})`,
            expHost,
            hostPctE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Hosting/GPU COGS (${formatCloudMoney(Math.abs(hostCogsE.value), totRevE.ccy)}) / Revenue (${formatCloudMoney(totRevE.value, totRevE.ccy)}) = ${(expHost * 100).toFixed(2)}% vs reported ${(hostPctE.value * 100).toFixed(2)}%.`,
            [hostCogsE.ref, totRevE.ref, hostPctE.ref],
            diff,
          );
        }
      }

      // 9. Gross Profit & Gross Margin Proofs
      if (totRevE && !totRevInv && corE && gpE) {
        if (!hasCurrencyMismatch("Gross Profit Bridge", "CURRENCY", [totRevE, corE, gpE])) {
          const expGp = totRevE.value - Math.abs(corE.value);
          const diff = gpE.value - expGp;
          const tol = localMoneyTol(totRevE, corE, gpE);
          pushCheck(
            "CLD_GROSS_PROFIT_PROOF",
            `Gross Profit Bridge Proof (${pc.label})`,
            expGp,
            gpE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Revenue (${formatCloudMoney(totRevE.value, totRevE.ccy)}) − Cost of Revenue (${formatCloudMoney(Math.abs(corE.value), totRevE.ccy)}) = ${formatCloudMoney(expGp, totRevE.ccy)} vs reported ${formatCloudMoney(gpE.value, totRevE.ccy)}.`,
            [totRevE.ref, corE.ref, gpE.ref],
            diff,
          );
        }
      }
      if (gpE && totRevE && !totRevInv && totRevE.value > 0 && gmE && !gmInv) {
        if (!hasCurrencyMismatch("Gross Margin", "PERCENT", [gpE, totRevE])) {
          const expGm = gpE.value / totRevE.value;
          const diff = gmE.value - expGm;
          pushCheck(
            "CLD_GROSS_MARGIN_PROOF",
            `Cloud / AI Gross Margin (%) Proof (${pc.label})`,
            expGm,
            gmE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Gross Profit (${formatCloudMoney(gpE.value, totRevE.ccy)}) / Revenue (${formatCloudMoney(totRevE.value, totRevE.ccy)}) = ${(expGm * 100).toFixed(2)}% vs reported ${(gmE.value * 100).toFixed(2)}%.`,
            [gpE.ref, totRevE.ref, gmE.ref],
            diff,
          );
        }
      }

      // 10. Free Cash Flow & FCF Margin Proofs
      if (ocfE && capexE && fcfE) {
        if (!hasCurrencyMismatch("Free Cash Flow Bridge", "CURRENCY", [ocfE, capexE, fcfE])) {
          const expFcf = ocfE.value - Math.abs(capexE.value);
          const diff = fcfE.value - expFcf;
          const tol = localMoneyTol(ocfE, capexE, fcfE);
          pushCheck(
            "CLD_FCF_PROOF",
            `Free Cash Flow (OCF − CapEx) Proof (${pc.label})`,
            expFcf,
            fcfE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `OCF (${formatCloudMoney(ocfE.value, fcfE.ccy)}) − CapEx (${formatCloudMoney(Math.abs(capexE.value), fcfE.ccy)}) = ${formatCloudMoney(expFcf, fcfE.ccy)} vs reported ${formatCloudMoney(fcfE.value, fcfE.ccy)}.`,
            [ocfE.ref, capexE.ref, fcfE.ref],
            diff,
          );
        }
      }
      if (fcfE && totRevE && !totRevInv && totRevE.value > 0 && fcfMgnE) {
        if (!hasCurrencyMismatch("FCF Margin", "PERCENT", [fcfE, totRevE])) {
          const expFcfM = fcfE.value / totRevE.value;
          const diff = fcfMgnE.value - expFcfM;
          pushCheck(
            "CLD_FCF_MARGIN_PROOF",
            `Free Cash Flow Margin (%) Proof (${pc.label})`,
            expFcfM,
            fcfMgnE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `FCF (${formatCloudMoney(fcfE.value, totRevE.ccy)}) / Revenue (${formatCloudMoney(totRevE.value, totRevE.ccy)}) = ${(expFcfM * 100).toFixed(2)}% vs reported ${(fcfMgnE.value * 100).toFixed(2)}%.`,
            [fcfE.ref, totRevE.ref, fcfMgnE.ref],
            diff,
          );
        }
      }

      // 11. Rule of 40 Proof: Revenue Growth % + FCF Margin % (or Operating Margin %) = Rule of 40 % (RT76-05: currency-safe fallbacks!)
      const fcfRevSameCcy = Boolean(fcfE && totRevE && !totRevInv && totRevE.value > 0 && fcfE.ccy === totRevE.ccy);
      const opRevSameCcy = Boolean(opIncE && totRevE && !totRevInv && totRevE.value > 0 && opIncE.ccy === totRevE.ccy);
      if (!fcfMgnE && fcfE && totRevE && !totRevInv && totRevE.value > 0 && fcfE.ccy !== totRevE.ccy && r40E) {
        hasCurrencyMismatch("Rule of 40 FCF Margin", "PERCENT", [fcfE, totRevE]);
      }
      if (!opMgnE && opIncE && totRevE && !totRevInv && totRevE.value > 0 && opIncE.ccy !== totRevE.ccy && r40E) {
        hasCurrencyMismatch("Rule of 40 Operating Margin", "PERCENT", [opIncE, totRevE]);
      }
      const effFcfMgn = fcfMgnE ? fcfMgnE.value : fcfRevSameCcy ? fcfE!.value / totRevE!.value : undefined;
      const effOpMgn = opMgnE ? opMgnE.value : opRevSameCcy ? opIncE!.value / totRevE!.value : undefined;
      if (revGrE && r40E && (effFcfMgn !== undefined || effOpMgn !== undefined)) {
        const cands: Array<{ val: number; label: string; refs: CloudCellRef[] }> = [];
        if (effFcfMgn !== undefined) {
          cands.push({
            val: revGrE.value + effFcfMgn,
            label: "FCF Margin",
            refs: fcfMgnE ? [revGrE.ref, fcfMgnE.ref, r40E.ref] : [revGrE.ref, fcfE!.ref, totRevE!.ref, r40E.ref],
          });
        }
        if (effOpMgn !== undefined) {
          cands.push({
            val: revGrE.value + effOpMgn,
            label: "Operating Margin",
            refs: opMgnE ? [revGrE.ref, opMgnE.ref, r40E.ref] : [revGrE.ref, opIncE!.ref, totRevE!.ref, r40E.ref],
          });
        }
        let best = cands[0]!;
        for (const c of cands) if (Math.abs(r40E.value - c.val) < Math.abs(r40E.value - best.val)) best = c;
        const diff = r40E.value - best.val;
        pushCheck(
          "CLD_RULE_OF_40_PROOF",
          `Rule of 40 (Revenue Growth + ${best.label}) Proof (${pc.label})`,
          best.val,
          r40E.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Revenue Growth (${(revGrE.value * 100).toFixed(2)}%) + ${best.label} (${((best.val - revGrE.value) * 100).toFixed(2)}%) = ${(best.val * 100).toFixed(2)}% vs reported ${(r40E.value * 100).toFixed(2)}%.`,
          best.refs,
          diff,
        );
      }

      // ── 5 Independent AMBER Institutional Risk Watches (RT76-05 & RT76-12: currency-safe + effOpMgn fallback!) ──
      const effR40 = r40E
        ? r40E.value
        : revGrE && effFcfMgn !== undefined
          ? revGrE.value + effFcfMgn
          : revGrE && effOpMgn !== undefined
            ? revGrE.value + effOpMgn
            : undefined;
      if (effR40 !== undefined && effR40 < 0.40) {
        const refs = r40E
          ? [r40E.ref]
          : effFcfMgn !== undefined
            ? [revGrE!.ref, ...(fcfMgnE ? [fcfMgnE.ref] : [fcfE!.ref, totRevE!.ref])]
            : [revGrE!.ref, ...(opMgnE ? [opMgnE.ref] : [opIncE!.ref, totRevE!.ref])];
        pushCheck(
          "CLD_WATCH_LOW_RULE_OF_40",
          `Sub-40 Rule of 40 Watch (< 40%) (${pc.label})`,
          ">= 40.00%",
          effR40,
          "PERCENT",
          "WARNING",
          `Rule of 40 (${(effR40 * 100).toFixed(2)}%) is below the 40.0% institutional cloud software benchmark.`,
          refs,
        );
      }

      const effGm =
        gmE && !gmInv
          ? gmE.value
          : gpE && totRevE && !totRevInv && totRevE.value > 0 && gpE.ccy === totRevE.ccy
            ? gpE.value / totRevE.value
            : undefined;
      if (effGm !== undefined && effGm < 0.65) {
        const refs = gmE && !gmInv ? [gmE.ref] : [gpE!.ref, totRevE!.ref];
        pushCheck(
          "CLD_WATCH_LOW_GROSS_MARGIN",
          `Cloud / AI Gross Margin Compression Watch (< 65%) (${pc.label})`,
          ">= 65.00%",
          effGm,
          "PERCENT",
          "WARNING",
          `Gross Margin (${(effGm * 100).toFixed(2)}%) is below 65.0% — elevated AI/GPU inference or hyperscaler infrastructure drag.`,
          refs,
        );
      }

      const effHost =
        hostPctE && !hostPctInv
          ? hostPctE.value
          : hostCogsE && totRevE && !totRevInv && totRevE.value > 0 && hostCogsE.ccy === totRevE.ccy
            ? Math.abs(hostCogsE.value) / totRevE.value
            : undefined;
      if (effHost !== undefined && effHost > 0.25) {
        const refs = hostPctE && !hostPctInv ? [hostPctE.ref] : [hostCogsE!.ref, totRevE!.ref];
        pushCheck(
          "CLD_WATCH_HIGH_HOSTING_COGS",
          `Heavy Cloud Hosting / GPU Inference COGS Watch (> 25%) (${pc.label})`,
          "<= 25.00%",
          effHost,
          "PERCENT",
          "WARNING",
          `Cloud Hosting / GPU COGS (${(effHost * 100).toFixed(2)}% of Revenue) exceeds 25.0% — monitor hyperscaler commitments & inference unit economics.`,
          refs,
        );
      }

      const effCrpoCov =
        crpoCovE && !crpoCovInv
          ? crpoCovE.value
          : crpoE && !crpoInv && annRev && totRevE && crpoE.ccy === totRevE.ccy
            ? crpoE.value / annRev
            : undefined;
      if (effCrpoCov !== undefined && effCrpoCov < 0.75) {
        const refs = crpoCovE && !crpoCovInv ? [crpoCovE.ref] : [crpoE!.ref, totRevE!.ref];
        pushCheck(
          "CLD_WATCH_THIN_CRPO_COVERAGE",
          `Thin cRPO Forward Visibility Watch (< 0.75x) (${pc.label})`,
          ">= 0.75x",
          effCrpoCov,
          "MULTIPLE",
          "WARNING",
          `cRPO Coverage (${effCrpoCov.toFixed(2)}x annualized revenue) is below 0.75x — monitor contracted backlog durability.`,
          refs,
        );
      }

      const effMm = mmPctE && !mmPctInv ? mmPctE.value : mmCustE && !mmCustInv && totCustE && !totCustInv ? mmCustE.value / totCustE.value : undefined;
      if (effMm !== undefined && effMm < 0.40) {
        const refs = mmPctE && !mmPctInv ? [mmPctE.ref] : [mmCustE!.ref, totCustE!.ref];
        pushCheck(
          "CLD_WATCH_LOW_MULTI_MODULE",
          `Weak Multi-Module Platform Adoption Watch (< 40%) (${pc.label})`,
          ">= 40.00%",
          effMm,
          "PERCENT",
          "WARNING",
          `Multi-Module Adoption (${(effMm * 100).toFixed(2)}%) is below 40.0% — elevated single-module competitive displacement risk.`,
          refs,
        );
      }

      const effCrpoMix =
        crpoMixE && !crpoMixInv
          ? crpoMixE.value
          : crpoE && !crpoInv && endRpoE && !endRpoInv && endRpoE.value > 0 && crpoE.ccy === endRpoE.ccy
            ? crpoE.value / endRpoE.value
            : undefined;

      schedule.push({
        sheet: sheet.name,
        period: pc.label,
        periodColIdx: pc.col,
        currency: periodCcy,
        monthsInPeriod: pInfo.months,
        computeCredits: creditsE?.value,
        pricePerCredit: priceCredE?.value,
        pricePerCreditCcy: priceCredE?.ccy,
        consumptionRevenue: consRevE?.value,
        consumptionRevenueCcy: consRevE?.ccy,
        platformSubRevenue: platSubE?.value,
        profServicesRevenue: profServE?.value,
        otherCloudRevenue: othRevE?.value,
        totalRevenue: totRevE?.value,
        revenueGrowthPct: revGrE?.value,
        begRpo: begRpoE?.value,
        rpoBookings: bookRpoE?.value,
        endRpo: endRpoE?.value,
        endRpoCcy: endRpoE?.ccy,
        crpo: crpoE?.value,
        crpoMixPct: effCrpoMix,
        crpoCoverage: effCrpoCov,
        totalCustomers: totCustE?.value,
        multiModuleCustomers: mmCustE?.value,
        multiModulePct: effMm,
        hostingGpuCogs: hostCogsE?.value,
        hostingCogsPct: effHost,
        costOfRevenue: corE?.value,
        grossProfit: gpE?.value,
        grossMarginPct: effGm,
        operatingIncome: opIncE?.value,
        operatingMarginPct: effOpMgn,
        ocf: ocfE?.value,
        capex: capexE?.value,
        fcf: fcfE?.value,
        fcfMarginPct: effFcfMgn,
        ruleOf40Pct: effR40,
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

  const overallStatus: CloudAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const chronoSchedule = schedule
    .map((s, idx) => ({ s, key: periodChronoKey(s.period, idx) }))
    .sort((a, b) => a.key - b.key)
    .map((x) => x.s);
  const latestRow = chronoSchedule.length > 0 ? chronoSchedule[chronoSchedule.length - 1] : undefined;
  const pickLatestRow = <K extends keyof CloudPeriodSchedule>(k: K): CloudPeriodSchedule | undefined => {
    for (let i = chronoSchedule.length - 1; i >= 0; i--) {
      if (chronoSchedule[i]![k] !== undefined) return chronoSchedule[i]!;
    }
    return undefined;
  };
  const consRow = pickLatestRow("consumptionRevenue");
  const priceRow = pickLatestRow("pricePerCredit");
  const rpoRow = pickLatestRow("endRpo");

  return {
    sourceName,
    currency: workbookCurrency,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      standardLabel: "Institutional Cybersecurity, Cloud Infrastructure & Consumption AI",
      periodCount: schedule.length,
      latestPeriod: latestRow?.period,
      latestConsumptionRevenue: consRow?.consumptionRevenue,
      latestConsumptionRevenueCurrency: consRow?.consumptionRevenueCcy ?? consRow?.currency,
      latestPricePerCredit: priceRow?.pricePerCredit,
      latestPricePerCreditCurrency: priceRow?.pricePerCreditCcy ?? priceRow?.currency,
      latestEndRpo: rpoRow?.endRpo,
      latestEndRpoCurrency: rpoRow?.endRpoCcy ?? rpoRow?.currency,
      latestCrpoCoverage: pickLatestRow("crpoCoverage")?.crpoCoverage,
      latestMultiModulePct: pickLatestRow("multiModulePct")?.multiModulePct,
      latestHostingCogsPct: pickLatestRow("hostingCogsPct")?.hostingCogsPct,
      latestGrossMarginPct: pickLatestRow("grossMarginPct")?.grossMarginPct,
      latestFcfMarginPct: pickLatestRow("fcfMarginPct")?.fcfMarginPct,
      latestRuleOf40Pct: pickLatestRow("ruleOf40Pct")?.ruleOf40Pct,
      latestCurrency: latestRow?.currency ?? workbookCurrency,
    },
    schedule,
    checks,
    warnings,
  };
}

export function buildCloudCyberAiAuditMemoMarkdown(
  report: CloudAuditReport,
  meta?: EngagementMetadata,
): string {
  const esc = (s: string) =>
    s
      .replace(/[\r\n]+/g, " ")
      .replace(/\\/g, "\\\\")
      .replace(/\|/g, "\\|")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/`/g, "\\`")
      .trim();
  const ccy = report.metrics.latestCurrency ?? report.currency;
  const lines: string[] = [
    `# Crossfoot Institutional Cybersecurity, Cloud Infrastructure & Consumption AI Audit Memo`,
    ``,
    `- **Client / Source:** ${meta?.clientName ? esc(meta.clientName) : esc(report.sourceName)}`,
    ...(meta?.engagementPeriod ? [`- **Period:** ${esc(meta.engagementPeriod)}`] : []),
    ...(meta?.preparedBy ? [`- **Prepared By:** ${esc(meta.preparedBy)}`] : []),
    ...(meta?.reviewer ? [`- **Reviewer:** ${esc(meta.reviewer)}`] : []),
    `- **Standard:** ${report.metrics.standardLabel}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
    `- **Currency:** ${esc(report.currency)} · **Periods Audited:** ${report.metrics.periodCount}`,
  ];
  if (report.metrics.latestConsumptionRevenue !== undefined) {
    lines.push(`- **Latest Consumption Revenue:** ${formatCloudMoney(report.metrics.latestConsumptionRevenue, report.metrics.latestConsumptionRevenueCurrency ?? ccy)}`);
  }
  if (report.metrics.latestPricePerCredit !== undefined) {
    lines.push(`- **Latest Price per Credit:** ${formatCloudUnitMoney(report.metrics.latestPricePerCredit, report.metrics.latestPricePerCreditCurrency ?? ccy)}`);
  }
  if (report.metrics.latestEndRpo !== undefined) {
    lines.push(`- **Latest Ending RPO:** ${formatCloudMoney(report.metrics.latestEndRpo, report.metrics.latestEndRpoCurrency ?? ccy)}`);
  }
  if (report.metrics.latestCrpoCoverage !== undefined) {
    lines.push(`- **Latest cRPO Coverage:** ${report.metrics.latestCrpoCoverage.toFixed(2)}x`);
  }
  if (report.metrics.latestMultiModulePct !== undefined) {
    lines.push(`- **Latest Multi-Module Adoption:** ${(report.metrics.latestMultiModulePct * 100).toFixed(2)}%`);
  }
  if (report.metrics.latestHostingCogsPct !== undefined) {
    lines.push(`- **Latest Hosting / GPU COGS %:** ${(report.metrics.latestHostingCogsPct * 100).toFixed(2)}%`);
  }
  if (report.metrics.latestGrossMarginPct !== undefined) {
    lines.push(`- **Latest Gross Margin:** ${(report.metrics.latestGrossMarginPct * 100).toFixed(2)}%`);
  }
  if (report.metrics.latestFcfMarginPct !== undefined) {
    lines.push(`- **Latest FCF Margin:** ${(report.metrics.latestFcfMarginPct * 100).toFixed(2)}%`);
  }
  if (report.metrics.latestRuleOf40Pct !== undefined) {
    lines.push(`- **Latest Rule of 40:** ${(report.metrics.latestRuleOf40Pct * 100).toFixed(2)}%`);
  }
  if (report.warnings.length > 0) {
    lines.push(``, `## Audit Notices & Warnings`);
    for (const w of report.warnings) lines.push(`- ${esc(w)}`);
  }

  lines.push(``, `## Audit Checks`);
  if (report.checks.length === 0) {
    lines.push(`_No cybersecurity, cloud infrastructure, or consumption-metered AI schedules detected in workbook._`);
  } else {
    lines.push(`| ID | Period | Check | Expected | Actual | Cells | Status | Detail |`);
    lines.push(`| --- | --- | --- | --- | --- | --- | --- | --- |`);
    const fmt = (v: number | string, u: CloudCheckUnit, c: string) => {
      if (typeof v !== "number") return esc(String(v));
      if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
      if (u === "MULTIPLE") return `${v.toFixed(2)}x`;
      if (u === "UNIT_MONEY") return formatCloudUnitMoney(v, c);
      if (u === "COUNT") return formatCount(v);
      return formatCloudMoney(v, c);
    };
    for (const c of report.checks) {
      const cells = c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—";
      lines.push(
        `| ${c.id} | ${esc(c.period)} | ${esc(c.label)} | ${fmt(c.expected, c.unit, c.currency)} | ${fmt(c.actual, c.unit, c.currency)} | ${esc(cells)} | **${c.status}** | ${esc(c.detail)} |`,
      );
    }
  }

  lines.push(``, `_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload cybersecurity, cloud & consumption-AI economics verifier)._`);
  return lines.join("\n");
}
