/**
 * Crossfoot v7.7.0 — Commercial Engine #55:
 * Institutional Agriculture, Timberland, Food Processing & Consumer Packaged Goods (CPG) Economics Audit Engine.
 *
 * Audits Nestlé, PepsiCo, Procter & Gamble, Unilever, Mondelez, Kraft Heinz, Coca-Cola,
 * Archer-Daniels-Midland (ADM), Bunge, Deere & Co., Weyerhaeuser, Rayonier & PotlatchDeltic:
 *  1. CPG Organic Revenue Growth Decomposition: Volume/Mix % + Price/Mix % = Organic Sales Growth %
 *  2. CPG Reported-to-Organic Growth Bridge: Organic Growth % + FX Impact % + M&A Impact % = Reported Net Sales Growth %
 *  3. Gross-to-Net Sales Waterfall: Gross Sales − Trade Promotions & Allowances = Net Sales
 *  4. Trade Promotion Intensity: Trade Promotions / Gross Sales = Trade Spend %
 *  5. Brand Advertising & Promotion (A&P) Intensity: A&P Spend / Net Sales = A&P % of Net Sales
 *  6. CPG Gross Margin & Adjusted EBITDA Margin Proofs: Gross Profit / Net Sales; EBITDA / Net Sales
 *  7. Agribusiness / Oilseed Crush Margin Proof: Crush Margin ($) / Crush Volume (bu/MT) = Crush Margin per Unit
 *  8. Crop Farming Harvest & Yield Proof: Harvested Area (Acres/Hectares) × Crop Yield = Total Crop Production
 *  9. Timberland Harvest Revenue Proof: Timber Harvest Volume (Tons/MBF) × Stumpage/Log Price = Timber Revenue
 * 10. Food / CPG Inventory Turnover & Perishable Shrinkage / Spoilage % Proofs
 * + 5 Independent AMBER Institutional Agriculture & CPG Risk Watches (Trade Promo Dependency > 22%,
 *   Brand A&P Underinvestment < 5%, Negative Organic Volume < -2%, Commodity Margin Squeeze < 25%,
 *   Perishable Shrinkage & Spoilage > 3%).
 */

import type {
  EngagementMetadata,
  PdfExtractionResult,
  XlsxCellModel,
  XlsxSheetModel,
  XlsxWorkbookModel,
} from "./types.ts";
import { CROSSFOOT_VERSION } from "./types.ts";

export type AgriCpgCheckUnit = "CURRENCY" | "PERCENT" | "COUNT" | "MULTIPLE" | "RATE_UNIT" | "YIELD_UNIT";
export type AgriCpgCheckStatus = "PASS" | "WARNING" | "FAIL";

export interface AgriCpgCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface AgriCpgAuditCheck {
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
  unit: AgriCpgCheckUnit;
  status: AgriCpgCheckStatus;
  detail: string;
  refs: AgriCpgCellRef[];
}

export interface AgriCpgPeriodSchedule {
  sheet: string;
  period: string;
  periodColIdx: number;
  currency: string;
  // CPG Growth Bridge & Brand Economics
  volumeMixGrowthPct?: number;
  priceMixGrowthPct?: number;
  organicGrowthPct?: number;
  fxImpactPct?: number;
  mnaImpactPct?: number;
  reportedGrowthPct?: number;
  grossSales?: number;
  tradePromotions?: number;
  tradePromoPct?: number;
  netSales?: number;
  apSpend?: number;
  apPct?: number;
  cogs?: number;
  grossProfit?: number;
  grossMarginPct?: number;
  ebitda?: number;
  ebitdaMarginPct?: number;
  // Agribusiness, Crop Farming & Timberland
  crushVolume?: number;
  crushMarginPerUnit?: number;
  totalCrushMargin?: number;
  harvestedArea?: number;
  cropYield?: number;
  cropProduction?: number;
  timberVolume?: number;
  stumpagePrice?: number;
  timberRevenue?: number;
  // Supply Chain, Inventory & Shrinkage
  inventory?: number;
  inventoryTurnover?: number;
  shrinkageCost?: number;
  shrinkagePct?: number;
  moneyTol: number;
  netSalesRefAddr?: string;
  grossSalesRefAddr?: string;
  tradePromoRefAddr?: string;
  grossProfitRefAddr?: string;
  organicGrowthRefAddr?: string;
}

export interface AgriCpgAuditMetrics {
  standardLabel: string;
  periodCount: number;
  latestPeriod?: string;
  latestOrganicGrowthPct?: number;
  latestTradePromoPct?: number;
  latestApPct?: number;
  latestGrossMarginPct?: number;
  latestEbitdaMarginPct?: number;
  latestCrushMarginPerUnit?: number;
  latestCrushCurrency?: string;
  latestCropYield?: number;
  latestStumpagePrice?: number;
  latestStumpageCurrency?: string;
  latestInventoryTurnover?: number;
  latestShrinkagePct?: number;
}

export interface AgriCpgAuditReport {
  sourceName: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: AgriCpgAuditMetrics;
  schedule: AgriCpgPeriodSchedule[];
  checks: AgriCpgAuditCheck[];
  warnings: string[];
}

export interface AgriCpgAuditOptions {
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

export function formatAgriCpgMoney(val: number, ccy = "USD"): string {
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

function formatQty(val: number): string {
  const sign = val < 0 ? "-" : "";
  const abs = Math.abs(val);
  if (abs >= 1e9) return `${sign}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${abs.toLocaleString("en-US", { maximumFractionDigits: 2 })}`;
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
  if (cell.formula !== undefined && cell.evaluatedValue !== undefined) {
    if (typeof cell.evaluatedValue === "string" && /^#[A-Z0-9_/!?]+$/.test(cell.evaluatedValue.trim())) {
      return cell.evaluatedValue.trim();
    }
    if (cell.staleCheckStatus === "EVAL_ERROR") return "#ERROR!";
    return null;
  }
  if (typeof cell.evaluatedValue === "string" && /^#[A-Z0-9_/!?]+$/.test(cell.evaluatedValue.trim())) {
    return cell.evaluatedValue.trim();
  }
  if (typeof cell.cachedValue === "string" && /^#[A-Z0-9_/!?]+$/.test(cell.cachedValue.trim())) {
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
  const cleaned = text
    .replace(
      /\b(?:bushels?\s*(?:crushed|harvested)?|bu\b|metric\s+tons?|tonnes?|tons?|mt\b|mbf\b|acres?|hectares?|ha\b|cases?|units?|(?:oilseed\s+|soybean\s+|canola\s+)?crush\s+volume|processing\s+volume|(?:fee\s+)?harvest(?:ed)?\s+(?:area|acres?|hectares?|volume)|planted\s+(?:area|acres?|hectares?)|(?:timber|log|harvested\s+timber)\s+(?:harvest\s+)?(?:volume|tons?)|(?:crop|grain|corn|soybean|wheat|harvest)\s+production)\s*\(?\s*(?:in\s+)?(?:trillions?|billions?|millions?|thousands?|'?000s?|actual|exact|ones|unscaled|mm|[tbmk])\s*\)?/gi,
      " ",
    )
    .replace(
      /\(\s*(?:in\s+)?(?:trillions?|billions?|millions?|thousands?|'?000s?)\s+(?:of\s+)?(?:bushels?|metric\s+tons?|tonnes?|tons?|acres?|hectares?|cases?|mbf)\s*\)/gi,
      " ",
    );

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

function inferCrushVolScaleFromText(text: string): number | undefined {
  if (!text) return undefined;
  const m =
    text.match(/\b(?:crush\s+volume|processing\s+volume|bushels?(?:\s+crushed)?|metric\s+tons?|tonnes?|\bmt\b)\s*\(?\s*(?:in\s+)?(billions?|millions?|thousands?|'?000s?|actual|exact|ones|unscaled|mm|[bmk])\b/i) ??
    text.match(/\(\s*(?:in\s+)?(billions?|millions?|thousands?|'?000s?)\s+(?:of\s+)?(?:bushels?|metric\s+tons?|tonnes?|\bmt\b)\s*\)/i);
  return m ? parseUnitToken(m[1]!) : undefined;
}

function inferAreaScaleFromText(text: string): number | undefined {
  if (!text) return undefined;
  const m =
    text.match(/\b(?:harvest(?:ed)?\s+(?:area|acres?|hectares?)|planted\s+(?:area|acres?|hectares?)|acres?|hectares?)\s*\(?\s*(?:in\s+)?(millions?|thousands?|'?000s?|actual|exact|ones|unscaled|mm|[mk])\b/i) ??
    text.match(/\(\s*(?:in\s+)?(millions?|thousands?|'?000s?)\s+(?:of\s+)?(?:acres?|hectares?)\s*\)/i);
  return m ? parseUnitToken(m[1]!) : undefined;
}

function inferTimberVolScaleFromText(text: string): number | undefined {
  if (!text) return undefined;
  const m =
    text.match(/\b(?:(?:timber|log|fee)\s+(?:harvest\s+)?volume|harvested\s+timber\s+(?:tons?|volume)|harvest\s+tons?|timber\s+tons?|mbf)\s*\(?\s*(?:in\s+)?(millions?|thousands?|'?000s?|actual|exact|ones|unscaled|mm|[mk])\b/i) ??
    text.match(/\(\s*(?:in\s+)?(millions?|thousands?|'?000s?)\s+(?:of\s+)?(?:timber\s+tons?|tons?|mbf)\s*\)/i);
  return m ? parseUnitToken(m[1]!) : undefined;
}

function inferCropProdScaleFromText(text: string): number | undefined {
  if (!text) return undefined;
  const m =
    text.match(/\b(?:(?:crop|grain|corn|soybean|wheat|harvest)\s+production|bushels?\s+harvested)\s*\(?\s*(?:in\s+)?(billions?|millions?|thousands?|'?000s?|actual|exact|ones|unscaled|mm|[bmk])\b/i) ??
    text.match(/\(\s*(?:in\s+)?(billions?|millions?|thousands?|'?000s?)\s+(?:of\s+)?(?:bushels?|crop\s+tons?)\s*\)/i);
  return m ? parseUnitToken(m[1]!) : undefined;
}

function inferRowScale(label: string): number | undefined {
  if (!label) return undefined;
  const m = new RegExp(
    `\\(\\s*(?:in\\s+)?(?:${CCY_TOK}\\s*)?(?:in\\s+)?(trillions?|billions?|millions?|thousands?|'?000s?|actual|exact|ones|unscaled|mm|[TBMK])(?:\\s+(?:of\\s+)?(?:bushels?|bu|metric\\s+tons?|tons?|tonnes?|mt|mbf|m[³3]|cbm|cords?|cases?|acres?|hectares?|ha))?\\s*\\)`,
    "i",
  ).exec(label);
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
  hadBps?: boolean;
  hasInlineSuffix?: boolean;
  isZeroDash?: boolean;
} {
  if (!cell) return { value: undefined };
  if (cellErrorCode(cell) !== null) return { value: undefined };
  // RT67-04: Accounting zero-dash represents numeric 0 (distinct from N/A or blank cell!)
  if (cell.isZeroDash) return { value: 0, isZeroDash: true };
  const eff = cellEffectiveValue(cell);
  const nfBps = Boolean(cell.isBpsFmt) || (typeof cell.numFmt === "string" && /\bbps\b/i.test(cell.numFmt));
  if (typeof eff === "number" && Number.isFinite(eff)) {
    return { value: eff, hadBps: nfBps || undefined, hasInlineSuffix: cell.inlineSuffixScaled || undefined };
  }
  if (typeof eff === "string") {
    let s = eff.trim();
    if (!s || /^(?:n\/?a|nm|n\/?m|none)$/i.test(s)) return { value: undefined };
    if (/^[-–—\u2212]+$/.test(s) || /^nil$/i.test(s)) return { value: 0, isZeroDash: true };
    const explicitCcy = inferCurrencyFromText(s);
    const hadPercentSign = s.includes("%");
    const hadBps = nfBps || /\bbps\b/i.test(s);
    s = s
      .replace(/^[\u2212\u2013]/, "-")
      .replace(/\b(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\b/gi, "")
      .replace(/CN(?=¥)/gi, "")
      .replace(/(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\$/gi, "")
      .replace(/[$€£¥₹₩%]/g, "")
      .replace(/\bbps\b/gi, "")
      .replace(/^[\u2212\u2013]/, "-")
      .replace(/\/\s*(?:bu|bushel|ton|tonne|mt|mbf|acre|hectare|ha|case|unit)\b/gi, "")
      .replace(/\s+\b(?:bu|bushels?|tons?|tonnes?|mt|mbf|acres?|hectares?|ha|x)\b/gi, "")
      .replace(/(?<=\d)x\b/gi, "")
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
    return { value: v, explicitCcy, hadPercentSign, hadBps: hadBps || undefined, hasInlineSuffix };
  }
  return { value: undefined };
}

function isPeriodHeader(text: string): boolean {
  const t = text.trim();
  if (!t || t.length > 42) return false;
  if (/^(?:fy\s*)?(?:19|20)\d{2}(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:fy\s*)'?\d{2}(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:q[1-4]|[1-4]q)\s*(?:fy\s*)?'?(?:19|20)?\d{2}(?:\s+ytd)?(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:fy\s*)?'?(?:19|20)?\d{2}\s*(?:q[1-4]|[1-4]q)(?:\s+ytd)?(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:h[12]|[12]h|3m|6m|9m|ytd|ltm|ttm)\s*(?:fy\s*)?'?(?:19|20)?\d{2}(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:fy\s*)?(?:19|20)?\d{2}\s*(?:h[12]|[12]h|3m|6m|9m|ytd|ltm|ttm)(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:ltm|ttm)$/i.test(t)) return true;
  if (/^(?:(?:jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\.?\s+\d{1,2},?\s+(?:19|20)\d{2}|\d{4}-\d{2}-\d{2})$/i.test(t)) {
    return true;
  }
  return false;
}

function periodChronoKey(period: string, idx: number): number {
  const p = period.trim();
  const iso = p.match(/^((?:19|20)\d{2})-(\d{2})-(\d{2})$/);
  if (iso) return Number(iso[1]) * 10000 + Number(iso[2]) * 100 + Number(iso[3]) + idx * 0.0001;
  // RT67-20: Parse `Mon DD, YYYY` date headers accurately
  const mMap: Record<string, number> = {
    jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6,
    jul: 7, aug: 8, sep: 9, sept: 9, oct: 10, nov: 11, dec: 12,
  };
  const mon = p.match(/^(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\.?\s+(\d{1,2}),?\s+((?:19|20)\d{2})$/i);
  if (mon) {
    const mm = mMap[mon[1]!.toLowerCase()] ?? 0;
    if (mm > 0) return Number(mon[3]) * 10000 + mm * 100 + Number(mon[2]) + idx * 0.0001;
  }
  const yrM =
    p.match(/(?:19|20)\d{2}/) ??
    p.match(/(?:fy|q[1-4]|[1-4]q|h[12]|[12]h|3m|6m|9m|ytd|ltm|ttm)\s*'?(\d{2})(?=\b|[eapf]\b|\s*\([eapf]\))/i);
  if (!yrM) return 99990000 + idx;
  const rawY = Number(yrM[1] ?? yrM[0]);
  const y = rawY < 100 ? 2000 + rawY : rawY;
  if (/\b3m\b/i.test(p)) return y * 10000 + 301 + idx * 0.0001;
  if (/\b6m\b/i.test(p)) return y * 10000 + 601 + idx * 0.0001;
  if (/\b9m\b/i.test(p)) return y * 10000 + 901 + idx * 0.0001;
  const qM = p.match(/(?:^|\b)(?:q([1-4])|([1-4])q)(?:\b|(?=\d))/i);
  if (qM) return y * 10000 + Number(qM[1] ?? qM[2]) * 300 + idx * 0.0001;
  const hM = p.match(/(?:^|\b)(?:h([12])|([12])h)(?:\b|(?=\d))/i);
  if (hM) return y * 10000 + (Number(hM[1] ?? hM[2]) === 1 ? 600 : 1200) + idx * 0.0001;
  if (/\bytd\b/i.test(p)) return y * 10000 + 1150 + idx * 0.0001;
  return y * 10000 + 1200 + idx * 0.0001;
}

function areContiguousAnnualOrQuarterly(prevPeriod: string, nextPeriod: string): boolean {
  const aYrM = prevPeriod.match(/(?:19|20)\d{2}/);
  const bYrM = nextPeriod.match(/(?:19|20)\d{2}/);
  if (!aYrM || !bYrM) return false;
  const aY = Number(aYrM[0]);
  const bY = Number(bYrM[0]);
  const aQ = prevPeriod.match(/(?:^|\b)(?:q([1-4])|([1-4])q)(?:\b|(?=\d))/i);
  const bQ = nextPeriod.match(/(?:^|\b)(?:q([1-4])|([1-4])q)(?:\b|(?=\d))/i);
  if (aQ && bQ) {
    const q1 = Number(aQ[1] ?? aQ[2]);
    const q2 = Number(bQ[1] ?? bQ[2]);
    return (bY === aY && q2 === q1 + 1) || (bY === aY + 1 && q1 === 4 && q2 === 1);
  }
  if (!aQ && !bQ && !/\b(?:h[12]|[12]h|3m|6m|9m)\b/i.test(prevPeriod) && !/\b(?:h[12]|[12]h|3m|6m|9m)\b/i.test(nextPeriod)) {
    return bY === aY + 1;
  }
  return false;
}

type AgriKey =
  | "VOL_MIX_GROWTH"
  | "PRICE_MIX_GROWTH"
  | "ORGANIC_GROWTH"
  | "FX_IMPACT_PCT"
  | "MNA_IMPACT_PCT"
  | "REPORTED_GROWTH"
  | "GROSS_SALES"
  | "TRADE_PROMO"
  | "TRADE_PROMO_PCT"
  | "NET_SALES"
  | "AP_SPEND"
  | "AP_PCT"
  | "COGS"
  | "GROSS_PROFIT"
  | "GROSS_MARGIN"
  | "EBITDA"
  | "EBITDA_MARGIN"
  | "CRUSH_VOL"
  | "CRUSH_MARGIN_UNIT"
  | "CRUSH_MARGIN_TOTAL"
  | "HARVESTED_AREA"
  | "CROP_YIELD"
  | "CROP_PRODUCTION"
  | "TIMBER_VOL"
  | "STUMPAGE_PRICE"
  | "TIMBER_REV"
  | "INVENTORY"
  | "INV_TURNOVER"
  | "SHRINKAGE_COST"
  | "SHRINKAGE_PCT";

interface ClassifiedAgriRow {
  key: AgriKey;
  priority: number;
  isGeneric?: boolean;
}

function classifyAgriCpgRow(labelRaw: string): ClassifiedAgriRow | null {
  const l = labelRaw.trim().replace(/[\u2018\u2019]/g, "'").replace(/\s+/g, " ");
  if (!l || l.length > 140) return null;

  if (/\b(?:guidance|consensus|budget|forecast\s+range|target\s+range|note\s+\d|bps\s+ch(?:g|ange)|delta\s+vs|variance)\b/i.test(l)) {
    return null;
  }

  // RT67-11: Skip YoY/QoQ/MoM/Change rows on margin/spend/ratio metrics (but allow explicit revenue growth bridge rows!)
  const isDeltaOrChangeRow = /\b(?:yoy|qoq|mom|change|chg|diff)\b/i.test(l);
  const isGrowthBridgeCandidate =
    /\b(?:organic|volume|price|pricing|mix|rig|uvg|upg|usg|fx|foreign\s+exchange|currency|m&a|acquisitions?|divestitures?|reported\s+(?:net\s+)?(?:sales|revenue)\s+growth|total\s+(?:net\s+)?(?:sales|revenue)\s+growth)\b/i.test(
      l,
    );
  if (isDeltaOrChangeRow && !isGrowthBridgeCandidate) return null;

  const hasPctMarker = /\(\s*%\s*\)|%|\bpct\b|\bbps\b/i.test(l);
  const isTotal = /\b(?:total|consolidated)\b/i.test(l);
  const isAdjusted = /\b(?:adjusted|non[- ]gaap|core|normalized)\b/i.test(l);
  const prio = isAdjusted ? 1 : isTotal ? 3 : 2;
  const hasMoneyMarker = new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK}|\\bin\\s+(?:trillions?|millions?|billions?|thousands?)\\b`, "i").test(l);

  // Per-unit rates FIRST before stripping parenthesized units! (RT67-05: support metric ton, bu/ac, mt/hectare, t/ha!)
  if (
    (/\b(?:crush\s+margin|processing\s+margin|gross\s+processing\s+margin)\b/i.test(l) &&
      /\bper\s+(?:bushel|bu|metric\s+ton|ton|tonne|mt)\b|\/\s*(?:bu|bushel|metric\s+ton|ton|tonne|mt)\b/i.test(l)) &&
    !hasPctMarker
  ) {
    return { key: "CRUSH_MARGIN_UNIT", priority: prio };
  }
  if (
    (/\b(?:crop\s+yield|grain\s+yield|corn\s+yield|soybean\s+yield|wheat\s+yield|yield\s+per\s+(?:acre|ac|hectare|ha))\b/i.test(l) ||
      (/\byield\b/i.test(l) && /\b(?:bu|bushels?|tons?|tonnes?|mt|t)\s*\/\s*(?:acre|ac|ha|hectare)\b/i.test(l))) &&
    !hasPctMarker &&
    !/\b(?:dividend|bond|treasury|earnings|fcf|passenger|cargo|freight|rtm)\b/i.test(l)
  ) {
    return { key: "CROP_YIELD", priority: prio };
  }
  if (
    (/\b(?:stumpage\s+price|(?:average\s+)?realized\s+(?:log|timber)\s+price|delivered\s+log\s+price|timber\s+price\s+per\s+(?:ton|mbf)|log\s+price)\b/i.test(l)) &&
    !hasPctMarker
  ) {
    return { key: "STUMPAGE_PRICE", priority: prio };
  }

  const lClean = l
    .replace(
      /\(\s*(?:(?:(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\$|CN¥|[$€£¥₹₩]|USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\s*(?:in\s+(?:trillions?|billions?|millions?|thousands?|actual)|mm|[TBMK])?|in\s+(?:trillions?|billions?|millions?|thousands?|actual)|'?000s?|actual|exact|unscaled|%|bps|x|bushels?|bu|metric\s+tons?|tons?|tonnes?|mt|mbf|acres?|ac|hectares?|ha)\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();

  // RT67-05: Only block rate denominators (`/bu`, `/ton`, `/acre`, `per unit`, etc.), NOT conjunction slashes like `"Advertising / Promotion"`!
  const hasRateSlash = /\bper\s+|\/\s*(?:bu|bushel|metric\s+ton|ton|tonne|mt|mbf|acre|ac|hectare|ha|case|unit|lb|kg|head|gal|yr|year|mo|month|day|share)\b/i.test(l);

  // 1. CPG Organic Revenue Growth Decomposition & Bridge (RT67-05 & RT67-06: Nestlé RIG/Pricing, Unilever USG/UVG/UPG, PepsiCo/P&G; block oilfield Drilling Rig!)
  if (
    (/\b(?:(?:organic\s+)?volume\s*(?:\/|&|and)\s*mix(?:\s+growth)?|real\s+internal\s+growth|underlying\s+volume\s+growth|\buvg\b|organic\s+volume(?:\s+growth)?)\b/i.test(
      lClean,
    ) ||
      (/\brig\b/i.test(lClean) &&
        !/\b(?:count|utilization|dayrate|drilling|fleet|offshore|active|oil|gas|jackup|floaters?)\b/i.test(l) &&
        (/\b(?:growth|volume|nestl[eé]|organic)\b/i.test(l) || hasPctMarker))) &&
    !hasMoneyMarker
  ) {
    return { key: "VOL_MIX_GROWTH", priority: prio };
  }
  if (
    (/\b(?:(?:organic\s+)?price\s*(?:\/|&|and)\s*mix(?:\s+growth)?|pricing\s+growth|organic\s+pricing(?:\s+growth)?|effective\s+net\s+pricing|underlying\s+price\s+growth|\bupg\b)\b/i.test(
      lClean,
    ) ||
      /^(?:pricing|mix)$/i.test(lClean)) &&
    !hasMoneyMarker
  ) {
    return { key: "PRICE_MIX_GROWTH", priority: prio };
  }
  if (
    /\b(?:organic\s+(?:net\s+)?(?:sales|revenue)(?:\s+growth)?|organic\s+growth|underlying\s+sales\s+growth|\busg\b)\b/i.test(lClean) &&
    !hasMoneyMarker
  ) {
    const isGenericOrg = /^organic\s+(?:revenue\s+)?growth$/i.test(lClean);
    return { key: "ORGANIC_GROWTH", priority: prio, isGeneric: isGenericOrg };
  }
  if (
    /\b(?:fx\s+impact|foreign\s+exchange(?:\s+impact)?|currency\s+translation\s+impact|fx\s+headwind|fx\s+tailwind)\b/i.test(lClean) &&
    !hasMoneyMarker
  ) {
    return { key: "FX_IMPACT_PCT", priority: prio, isGeneric: true };
  }
  if (
    (/\b(?:(?:m&a|acquisitions?\s*(?:\/|and|&)\s*divestitures?|net\s+acquisitions?)\s*(?:impact|growth)?)\b/i.test(lClean)) &&
    !hasMoneyMarker &&
    !/\b(?:cash|spend|outflow|consideration|goodwill)\b/i.test(l)
  ) {
    return { key: "MNA_IMPACT_PCT", priority: prio, isGeneric: true };
  }
  if (/\b(?:reported\s+(?:net\s+)?(?:sales|revenue)\s+growth|total\s+(?:net\s+)?(?:sales|revenue)\s+growth)\b/i.test(lClean) && !hasMoneyMarker) {
    return { key: "REPORTED_GROWTH", priority: prio, isGeneric: true };
  }

  // 2. CPG Gross-to-Net Sales, Trade Promotions & Brand A&P
  if (
    /\b(?:trade\s+(?:promotions?|promo|spend|allowances?|discounts?|deductions?)|promotional\s+allowances?)\b/i.test(lClean) &&
    (hasPctMarker || /\b(?:pct|ratio|as\s+%|%\s+of)\b/i.test(lClean)) &&
    !hasMoneyMarker
  ) {
    return { key: "TRADE_PROMO_PCT", priority: prio };
  }
  if (
    /\b(?:trade\s+(?:promotions?|promo\s+spend|spend|allowances?|discounts?|deductions?)|promotional\s+allowances?|slotting\s+fees?|coupons?\s*(?:and|&|\/)\s*rebates?|customer\s+rebates?|sales\s+incentives?)\b/i.test(
      lClean,
    ) &&
    !hasPctMarker &&
    !hasRateSlash
  ) {
    const isGenericAllowance = /\b(?:trade\s+allowances?|customer\s+rebates?|sales\s+incentives?)\b/i.test(lClean) && !/\b(?:promo|slotting|coupon)\b/i.test(lClean);
    return { key: "TRADE_PROMO", priority: prio, isGeneric: isGenericAllowance };
  }
  if (/\b(?:gross\s+(?:product\s+)?sales|gross\s+cpg\s+revenue)\b/i.test(lClean) && !hasPctMarker && !hasRateSlash && !/\b(?:margin|profit|bookings|merchandise|gmv)\b/i.test(l)) {
    return { key: "GROSS_SALES", priority: prio, isGeneric: !/\bcpg\b/i.test(l) };
  }
  if (
    /\b(?:a&p|advertising\s*(?:and|&|\/)\s*(?:promotion|marketing)|marketing\s*(?:and|&|\/)\s*advertising|brand\s+(?:marketing|advertising|investment))\b/i.test(lClean) &&
    (hasPctMarker || /\b(?:pct|ratio|intensity|as\s+%|%\s+of)\b/i.test(lClean)) &&
    !hasMoneyMarker
  ) {
    return { key: "AP_PCT", priority: prio };
  }
  if (
    /\b(?:(?:total\s+)?a&p(?:\s+(?:spend|expense|investment))?|advertising\s*(?:and|&|\/)\s*(?:promotion|marketing)(?:\s+(?:spend|expense))?|marketing\s*(?:and|&|\/)\s*advertising(?:\s+(?:spend|expense))?|brand\s+(?:marketing|advertising)(?:\s+(?:spend|expense))?)\b/i.test(
      lClean,
    ) &&
    !hasPctMarker &&
    !hasRateSlash
  ) {
    return { key: "AP_SPEND", priority: prio };
  }

  // 3. Agribusiness Crush, Crop Farming & Timberland
  if (/\b(?:(?:oilseed\s+|soybean\s+|canola\s+|corn\s*\/\s*soybean\s+|agribusiness\s+)?crush\s+volume|processing\s+volume|bushels?\s+crushed)\b/i.test(lClean) && !hasPctMarker && !hasRateSlash) {
    return { key: "CRUSH_VOL", priority: prio };
  }
  if (/\b(?:(?:total\s+|gross\s+)?(?:oilseed\s+|soybean\s+|agribusiness\s+)?crush\s+margin|(?:gross\s+)?processing\s+(?:gross\s+)?margin)\b/i.test(lClean) && !hasPctMarker && !hasRateSlash) {
    return { key: "CRUSH_MARGIN_TOTAL", priority: prio };
  }
  if (/\b(?:harvested\s+(?:area|acres?|acreage|hectares?)|planted\s+(?:acres?|acreage|hectares?))\b/i.test(lClean) && !hasPctMarker && !hasRateSlash) {
    return { key: "HARVESTED_AREA", priority: prio };
  }
  if (/\b(?:(?:total\s+)?(?:crop|grain|corn|soybean|wheat|harvest)\s+production|bushels?\s+harvested)\b/i.test(lClean) && !hasPctMarker && !hasRateSlash) {
    return { key: "CROP_PRODUCTION", priority: prio };
  }
  if (/\b(?:timber\s+(?:harvest\s+)?volume|log\s+harvest\s+volume|harvested\s+timber\s+(?:tons?|volume)|fee\s+harvest\s+volume)\b/i.test(lClean) && !hasPctMarker && !hasRateSlash) {
    return { key: "TIMBER_VOL", priority: prio };
  }
  if (/\b(?:timber(?:lands?)?\s*(?:\/\s*log\s+)?(?:harvest\s+)?revenues?|(?:delivered\s+)?log\s+(?:sales\s+)?revenues?|stumpage\s+revenues?)\b/i.test(lClean) && !hasPctMarker && !hasRateSlash) {
    return { key: "TIMBER_REV", priority: prio };
  }

  // 4. Perishable Shrinkage, Inventory Turnover & CPG P&L
  if (
    /\b(?:(?:food\s+|perishable\s+|inventory\s+)?(?:shrinkage|spoilage|waste))\b/i.test(lClean) &&
    (hasPctMarker || /\b(?:pct|rate|ratio|%\s+of)\b/i.test(lClean)) &&
    !hasMoneyMarker
  ) {
    const isFoodSpecific = /\b(?:food|perishable|spoilage)\b/i.test(l);
    return { key: "SHRINKAGE_PCT", priority: prio, isGeneric: !isFoodSpecific };
  }
  if (
    /\b(?:(?:food\s+|perishable\s+|inventory\s+)?(?:shrinkage(?:\s*\/\s*spoilage)?|spoilage|food\s+waste)(?:\s+(?:cost|expense|loss))?)\b/i.test(lClean) &&
    !hasPctMarker &&
    !hasRateSlash
  ) {
    const isFoodSpecific = /\b(?:food|perishable|spoilage)\b/i.test(l);
    return { key: "SHRINKAGE_COST", priority: prio, isGeneric: !isFoodSpecific };
  }
  if (/\b(?:inventory\s+turnover|inventory\s+turns?)\b/i.test(lClean) && !hasMoneyMarker && !hasPctMarker) {
    return { key: "INV_TURNOVER", priority: prio, isGeneric: true };
  }
  if (/\b(?:(?:ending\s+|average\s+|total\s+)?inventor(?:y|ies))\b/i.test(lClean) && !hasPctMarker && !hasRateSlash && !/\b(?:turnover|turns?|days?|shrinkage|reserve|lifo)\b/i.test(l)) {
    // RT67-11: Average Inventory (prio 4) strictly outranks Total Inventory (prio 3)!
    return { key: "INVENTORY", priority: /\baverage\b/i.test(l) ? 4 : prio, isGeneric: true };
  }
  if (/\b(?:(?:cpg\s+|food\s+|adjusted\s+)?gross\s+(?:profit\s+)?margin)\b/i.test(lClean) && !hasMoneyMarker) {
    return { key: "GROSS_MARGIN", priority: prio, isGeneric: !/\b(?:cpg|food|agri)\b/i.test(l) };
  }
  if (/\b(?:(?:adjusted\s+)?ebitda\s+margin)\b/i.test(lClean) && !hasMoneyMarker) {
    return { key: "EBITDA_MARGIN", priority: isAdjusted ? 3 : prio, isGeneric: true };
  }
  if (/\b(?:gross\s+profit)\b/i.test(lClean) && !hasPctMarker && !hasRateSlash && !/\bmargin\b/i.test(l)) {
    return { key: "GROSS_PROFIT", priority: prio, isGeneric: true };
  }
  if (/\b(?:(?:adjusted\s+)?ebitda)\b/i.test(lClean) && !hasPctMarker && !hasRateSlash && !/\bmargin\b/i.test(l)) {
    // RT67-11: Adjusted EBITDA gets priority 3 so it aligns with Adjusted EBITDA Margin (CPG standard)!
    return { key: "EBITDA", priority: isAdjusted ? 3 : prio, isGeneric: true };
  }
  if (/\b(?:cost\s+of\s+(?:goods\s+sold|sales|products\s+sold)|\bcogs\b)\b/i.test(lClean) && !hasPctMarker && !hasRateSlash) {
    return { key: "COGS", priority: prio, isGeneric: true };
  }
  if (
    /\b(?:(?:total\s+)?net\s+(?:product\s+)?sales|(?:total\s+)?net\s+(?:cpg\s+)?revenues?)\b/i.test(lClean) &&
    !hasPctMarker &&
    !hasRateSlash &&
    !/\b(?:growth|gross|cost|margin|ratio)\b/i.test(l)
  ) {
    return { key: "NET_SALES", priority: prio, isGeneric: !/\b(?:cpg|net\s+product\s+sales)\b/i.test(l) };
  }

  return null;
}

const PCT_KEYS = new Set<AgriKey>([
  "VOL_MIX_GROWTH",
  "PRICE_MIX_GROWTH",
  "ORGANIC_GROWTH",
  "FX_IMPACT_PCT",
  "MNA_IMPACT_PCT",
  "REPORTED_GROWTH",
  "TRADE_PROMO_PCT",
  "AP_PCT",
  "GROSS_MARGIN",
  "EBITDA_MARGIN",
  "SHRINKAGE_PCT",
]);

const SIGNED_PCT_KEYS = new Set<AgriKey>([
  "VOL_MIX_GROWTH",
  "PRICE_MIX_GROWTH",
  "ORGANIC_GROWTH",
  "FX_IMPACT_PCT",
  "MNA_IMPACT_PCT",
  "REPORTED_GROWTH",
]);

const MONEY_KEYS = new Set<AgriKey>([
  "GROSS_SALES",
  "TRADE_PROMO",
  "NET_SALES",
  "AP_SPEND",
  "COGS",
  "GROSS_PROFIT",
  "EBITDA",
  "CRUSH_MARGIN_TOTAL",
  "TIMBER_REV",
  "INVENTORY",
  "SHRINKAGE_COST",
]);

const RATE_KEYS = new Set<AgriKey>(["CRUSH_MARGIN_UNIT", "CROP_YIELD", "STUMPAGE_PRICE"]);
const MULT_KEYS = new Set<AgriKey>(["INV_TURNOVER"]);
const CRUSH_VOL_KEYS = new Set<AgriKey>(["CRUSH_VOL"]);
const AREA_KEYS = new Set<AgriKey>(["HARVESTED_AREA"]);
const CROP_PROD_KEYS = new Set<AgriKey>(["CROP_PRODUCTION"]);
const TIMBER_VOL_KEYS = new Set<AgriKey>(["TIMBER_VOL"]);

const UNMISTAKABLE_AGRI_CPG_KEYS = new Set<AgriKey>([
  "VOL_MIX_GROWTH",
  "PRICE_MIX_GROWTH",
  "ORGANIC_GROWTH",
  "TRADE_PROMO",
  "TRADE_PROMO_PCT",
  "AP_SPEND",
  "AP_PCT",
  "CRUSH_VOL",
  "CRUSH_MARGIN_UNIT",
  "CRUSH_MARGIN_TOTAL",
  "HARVESTED_AREA",
  "CROP_YIELD",
  "CROP_PRODUCTION",
  "TIMBER_VOL",
  "STUMPAGE_PRICE",
  "TIMBER_REV",
  "SHRINKAGE_COST",
  "SHRINKAGE_PCT",
]);

interface ExtractedRow {
  row: number;
  label: string;
  classified: ClassifiedAgriRow;
  sectionMoneyScale?: number;
  sectionCrushVolScale?: number;
  sectionAreaScale?: number;
  sectionCropProdScale?: number;
  sectionTimberVolScale?: number;
  sectionCcy?: string;
}

function getRowString(sheet: XlsxSheetModel, row: number, col: number): string {
  const cell = sheet.cells.get(`${colToLetter(col)}${row}`);
  const v = cellEffectiveValue(cell);
  if (v === undefined || v === null) return "";
  return String(v).trim();
}

function isNonAgriCpgSheet(sheetName: string, bannerText: string, rows: ExtractedRow[]): boolean {
  const unmistakable = rows.some((r) => !r.classified.isGeneric && UNMISTAKABLE_AGRI_CPG_KEYS.has(r.classified.key));
  const combined = `${sheetName} ${bannerText}`;
  const hasExplicitAgriCpgBanner =
    /\b(?:cpg|consumer\s+packaged|food\s+processing|beverage|agribusiness|agriculture|farming|crop|grain|oilseed|crush|timberland|forestry|nestl[eé]|pepsico|unilever|mondelez|kraft|adm\b|bunge|weyerhaeuser|rayonier|p&g|procter)\b/i.test(
      combined,
    );
  // RT67-06: Reject Pharma GTN, Retail, Cloud Software, Oilfield/Drilling & other non-Agri/CPG sectors!
  const isOtherSector =
    /\b(?:saas|software|cloud|subscription|arr\b|ndr\b|bank(?:ing)?|basel|reit\b|ffo\b|airline|rpk\b|ask\b|telecom|wireless|utility|rate\s+base|pharma(?:ceutical)?|biotech|gtn|gross[- ]to[- ]net|rnpv|semiconductor|wafer|defense\s+contract|maritime|shipping|payments\s+fintech|card\s+network|streaming\s+subscribers|managed\s+care|medical\s+loss\s+ratio|hospital\s+beds?|discount\s+retail|department\s+store|apparel|retail\s+&\s+grocery|drilling|oilfield|offshore\s+drilling|rig\s+count|upstream|e&p|mining)\b/i.test(
      combined,
    );
  if (isOtherSector && !hasExplicitAgriCpgBanner) return true;
  if (!unmistakable && !hasExplicitAgriCpgBanner) return true;
  return false;
}

export function runAgriCpgAudit(
  input: {
    pdfModel?: PdfExtractionResult;
    xlsxModel?: XlsxWorkbookModel;
  },
  opts?: AgriCpgAuditOptions,
): AgriCpgAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "Workbook";
  const warnings: string[] = [];
  const checks: AgriCpgAuditCheck[] = [];
  const schedule: AgriCpgPeriodSchedule[] = [];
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
        standardLabel: "Institutional Agriculture, Timberland, Food Processing & CPG Economics",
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

    let bannerText = sheet.name;
    let sheetCcy: string | undefined = currencyOverride;
    let sheetMoneyScale: number | undefined;
    let sheetCrushVolScale: number | undefined;
    let sheetAreaScale: number | undefined;
    let sheetCropProdScale: number | undefined;
    let sheetTimberVolScale: number | undefined;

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
        if (sheetCrushVolScale === undefined) sheetCrushVolScale = inferCrushVolScaleFromText(rowText);
        if (sheetAreaScale === undefined) sheetAreaScale = inferAreaScaleFromText(rowText);
        if (sheetCropProdScale === undefined) sheetCropProdScale = inferCropProdScaleFromText(rowText);
        if (sheetTimberVolScale === undefined) sheetTimberVolScale = inferTimberVolScaleFromText(rowText);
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
          if (sheetCrushVolScale === undefined) sheetCrushVolScale = inferCrushVolScaleFromText(headerLabelText);
          if (sheetAreaScale === undefined) sheetAreaScale = inferAreaScaleFromText(headerLabelText);
          if (sheetCropProdScale === undefined) sheetCropProdScale = inferCropProdScaleFromText(headerLabelText);
          if (sheetTimberVolScale === undefined) sheetTimberVolScale = inferTimberVolScaleFromText(headerLabelText);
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
    const baseCrushVolScale = sheetCrushVolScale ?? 1;
    const baseAreaScale = sheetAreaScale ?? 1;
    const baseCropProdScale = sheetCropProdScale ?? sheetCrushVolScale ?? 1;
    const baseTimberVolScale = sheetTimberVolScale ?? 1;

    const extractedRows: ExtractedRow[] = [];
    let curMoneyScale = baseMoneyScale;
    let curCrushVolScale = baseCrushVolScale;
    let curAreaScale = baseAreaScale;
    let curCropProdScale = baseCropProdScale;
    let curTimberVolScale = baseTimberVolScale;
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
        const subCrush = inferCrushVolScaleFromText(label);
        const subArea = inferAreaScaleFromText(label);
        const subCrop = inferCropProdScaleFromText(label);
        const subTimb = inferTimberVolScaleFromText(label);
        // RT67-07 & RT67-18: Only mutate curMoneyScale on non-numeric subheaders with explicit money/currency context, and support all 19 ISO currencies!
        const hasExplicitMoneyCcy = new RegExp(CCY_TOK, "i").test(label);
        const subMoney = hasExplicitMoneyCcy ? inferMoneyScaleFromText(label) : undefined;
        const isStructuralCcy = new RegExp(`\\([^)]*${CCY_TOK}[^)]*\\)|\\bin\\s+(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\\b`, "i").test(label);
        const subCcy = isStructuralCcy ? inferCurrencyFromText(label) : undefined;
        if (subMoney !== undefined) curMoneyScale = subMoney;
        if (subCrush !== undefined) curCrushVolScale = subCrush;
        if (subArea !== undefined) curAreaScale = subArea;
        if (subCrop !== undefined) curCropProdScale = subCrop;
        if (subTimb !== undefined) curTimberVolScale = subTimb;
        if (subCcy) curSectionCcy = subCcy;
        continue;
      }

      const classified = classifyAgriCpgRow(label);
      if (!classified) continue;

      extractedRows.push({
        row: r,
        label,
        classified,
        sectionMoneyScale: curMoneyScale,
        sectionCrushVolScale: curCrushVolScale,
        sectionAreaScale: curAreaScale,
        sectionCropProdScale: curCropProdScale,
        sectionTimberVolScale: curTimberVolScale,
        sectionCcy: curSectionCcy,
      });
    }

    if (isNonAgriCpgSheet(sheet.name, bannerText, extractedRows)) continue;

    let finalSheetCcy = resolvedSheetCcy;
    if (!sheetCcy) {
      const ccyCounts = new Map<string, number>();
      for (const er of extractedRows) {
        if (!MONEY_KEYS.has(er.classified.key) && er.classified.key !== "CRUSH_MARGIN_UNIT" && er.classified.key !== "STUMPAGE_PRICE") continue;
        const lc = inferCurrencyFromText(er.label);
        if (lc) ccyCounts.set(lc, (ccyCounts.get(lc) ?? 0) + 1);
        for (const pc of periodCols) {
          const cell = sheet.cells.get(`${colToLetter(pc.col)}${er.row}`);
          const p = parseNumericWithCurrency(cell);
          if (p.explicitCcy) ccyCounts.set(p.explicitCcy, (ccyCounts.get(p.explicitCcy) ?? 0) + 1);
        }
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

    // RT67-01 & RT67-02: Sheet-level whole-percent detection immune to out-of-bounds [1..2] decimal errors & FY24/FY25 column flips!
    const BOUNDED_RATIO_KEYS = new Set<AgriKey>(["TRADE_PROMO_PCT", "AP_PCT", "SHRINKAGE_PCT", "GROSS_MARGIN", "EBITDA_MARGIN"]);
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
        if (BOUNDED_RATIO_KEYS.has(er.classified.key)) {
          // Bounded [0, 1] ratios: 2.5..100 strongly indicate whole-percent; 0..1 indicate decimal; (1, 2.5] is suspicious out-of-bounds decimal (do NOT vote whole-pct!)
          if (av >= 2.5 && av <= 100) sheetWholePctVotes += 3;
          else if (av > 0 && av <= 1) sheetDecPctVotes += 2;
        } else {
          // Signed growth bridge rates (Vol/Mix, Price/Mix, Organic, FX, M&A, Reported): values in (1.0, 100] are virtually always whole-pct (100%+ CPG organic growth doesn't happen!)
          if (av > 1.0 && av <= 100) sheetWholePctVotes += 3;
          else if (av > 0 && av < 0.35) sheetDecPctVotes += 2;
        }
      }
    }
    const sheetUsesWholePct = sheetWholePctVotes > 0 && sheetWholePctVotes >= sheetDecPctVotes;

    const sortedPeriodCols = [...periodCols].sort(
      (a, b) => periodChronoKey(a.label, a.col) - periodChronoKey(b.label, b.col),
    );
    const sheetSchedules: AgriCpgPeriodSchedule[] = [];

    for (const pc of sortedPeriodCols) {
      const colUsesWholePct = sheetUsesWholePct;

      interface ValEntry {
        value: number;
        ref: AgriCpgCellRef;
        priority: number;
        localScale: number;
        rowCcy: string;
        crossCcyBlocked?: boolean;
      }

      const vals = new Map<AgriKey, ValEntry>();
      const erroredKeys = new Map<AgriKey, { code: string; ref: AgriCpgCellRef }>();

      for (const er of extractedRows) {
        const addr = `${colToLetter(pc.col)}${er.row}`;
        const cell = sheet.cells.get(addr);
        const ref: AgriCpgCellRef = { sheet: sheet.name, address: addr, label: er.label };
        const errCode = cellErrorCode(cell);
        if (errCode) {
          if (!erroredKeys.has(er.classified.key)) erroredKeys.set(er.classified.key, { code: errCode, ref });
          continue;
        }
        const parsed = parseNumericWithCurrency(cell);
        if (parsed.value === undefined) continue;

        const key = er.classified.key;
        const isMoneyRated = MONEY_KEYS.has(key) || key === "CRUSH_MARGIN_UNIT" || key === "STUMPAGE_PRICE";
        const rowCcy = parsed.explicitCcy ?? inferCurrencyFromText(er.label) ?? inferCurrencyFromNumFmt(cell?.numFmt) ?? er.sectionCcy ?? finalSheetCcy;
        let crossCcyBlocked = false;
        if (isMoneyRated && rowCcy !== finalSheetCcy) {
          crossCcyBlocked = true;
          addWarning(`${sheet.name}!${addr} (${er.label}) specifies currency ${rowCcy} vs sheet currency ${finalSheetCcy}; cross-currency proof halted.`);
        }

        let value = parsed.value;
        let localScale = er.sectionMoneyScale ?? baseMoneyScale;

        if (PCT_KEYS.has(key)) {
          const hasFmtPct = cellHasRealPercentFmt(cell);
          const isBpsLevel = Boolean(parsed.hadBps) || /\bbps\b/i.test(er.label);
          if (isBpsLevel) value = parsed.value / 10000;
          else if (parsed.hadPercentSign) value = parsed.value / 100;
          else if (hasFmtPct) value = parsed.value;
          else if (colUsesWholePct) value = parsed.value / 100;
          localScale = 1;
        } else if (MONEY_KEYS.has(key)) {
          const rowSc = inferRowScale(er.label);
          const sc = parsed.hasInlineSuffix ? 1 : (rowSc ?? er.sectionMoneyScale ?? baseMoneyScale);
          value = parsed.value * sc;
          localScale = sc;
        } else if (CRUSH_VOL_KEYS.has(key)) {
          const rowSc = inferRowScale(er.label);
          const sc = parsed.hasInlineSuffix ? 1 : (rowSc ?? er.sectionCrushVolScale ?? baseCrushVolScale);
          value = parsed.value * sc;
          localScale = sc;
        } else if (AREA_KEYS.has(key)) {
          const rowSc = inferRowScale(er.label);
          const sc = parsed.hasInlineSuffix ? 1 : (rowSc ?? er.sectionAreaScale ?? baseAreaScale);
          value = parsed.value * sc;
          localScale = sc;
        } else if (CROP_PROD_KEYS.has(key)) {
          const rowSc = inferRowScale(er.label);
          const sc = parsed.hasInlineSuffix ? 1 : (rowSc ?? er.sectionCropProdScale ?? baseCropProdScale);
          value = parsed.value * sc;
          localScale = sc;
        } else if (TIMBER_VOL_KEYS.has(key)) {
          const rowSc = inferRowScale(er.label);
          const sc = parsed.hasInlineSuffix ? 1 : (rowSc ?? er.sectionTimberVolScale ?? baseTimberVolScale);
          value = parsed.value * sc;
          localScale = sc;
        } else if (RATE_KEYS.has(key) || MULT_KEYS.has(key)) {
          value = parsed.value;
          localScale = 1;
        }

        const existing = vals.get(key);
        if (!existing || er.classified.priority > existing.priority) {
          vals.set(key, { value, ref, priority: er.classified.priority, localScale, rowCcy, crossCcyBlocked });
        }
      }

      const unitForKey = (k: AgriKey): AgriCpgCheckUnit => {
        if (PCT_KEYS.has(k)) return "PERCENT";
        if (MULT_KEYS.has(k)) return "MULTIPLE";
        if (k === "CROP_YIELD") return "YIELD_UNIT";
        if (RATE_KEYS.has(k)) return "RATE_UNIT";
        if (CRUSH_VOL_KEYS.has(k) || AREA_KEYS.has(k) || CROP_PROD_KEYS.has(k) || TIMBER_VOL_KEYS.has(k)) return "COUNT";
        return "CURRENCY";
      };

      for (const [ek, info] of erroredKeys.entries()) {
        checkSeq++;
        checks.push({
          id: `AGRI-${checkSeq}`,
          sheet: sheet.name,
          period: pc.label,
          periodColIdx: pc.col,
          currency: finalSheetCcy,
          accountKey: `AGRI_ERR_${ek}`,
          label: `Formula Error in ${info.ref.label ?? ek} (${pc.label})`,
          expected: "Finite Value",
          actual: info.code,
          unit: unitForKey(ek),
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
      const multTol = userMat === 0 ? 0.01 : 0.08;

      const getVal = (k: AgriKey): ValEntry | undefined => {
        if (erroredKeys.has(k)) return undefined;
        const v = vals.get(k);
        if (!v || v.crossCcyBlocked) return undefined;
        return v;
      };

      const volMixE = getVal("VOL_MIX_GROWTH");
      const priceMixE = getVal("PRICE_MIX_GROWTH");
      const orgGrowE = getVal("ORGANIC_GROWTH");
      const fxImpE = getVal("FX_IMPACT_PCT");
      const mnaImpE = getVal("MNA_IMPACT_PCT");
      const repGrowE = getVal("REPORTED_GROWTH");
      const grossSalesE = getVal("GROSS_SALES");
      const tradePromoE = getVal("TRADE_PROMO");
      const tradePromoPctE = getVal("TRADE_PROMO_PCT");
      const netSalesE = getVal("NET_SALES");
      const apSpendE = getVal("AP_SPEND");
      const apPctE = getVal("AP_PCT");
      const cogsE = getVal("COGS");
      const gpE = getVal("GROSS_PROFIT");
      const gmE = getVal("GROSS_MARGIN");
      const ebitdaE = getVal("EBITDA");
      const ebitdaMgnE = getVal("EBITDA_MARGIN");
      const crushVolE = getVal("CRUSH_VOL");
      const crushUnitE = getVal("CRUSH_MARGIN_UNIT");
      const crushTotE = getVal("CRUSH_MARGIN_TOTAL");
      const areaE = getVal("HARVESTED_AREA");
      const yieldE = getVal("CROP_YIELD");
      const prodE = getVal("CROP_PRODUCTION");
      const timbVolE = getVal("TIMBER_VOL");
      const stumpE = getVal("STUMPAGE_PRICE");
      const timbRevE = getVal("TIMBER_REV");
      const invE = getVal("INVENTORY");
      const invTurnE = getVal("INV_TURNOVER");
      const shrinkE = getVal("SHRINKAGE_COST");
      const shrinkPctE = getVal("SHRINKAGE_PCT");

      const sched: AgriCpgPeriodSchedule = {
        sheet: sheet.name,
        period: pc.label,
        periodColIdx: pc.col,
        currency: finalSheetCcy,
        volumeMixGrowthPct: volMixE?.value,
        priceMixGrowthPct: priceMixE?.value,
        organicGrowthPct: orgGrowE?.value,
        fxImpactPct: fxImpE?.value,
        mnaImpactPct: mnaImpE?.value,
        reportedGrowthPct: repGrowE?.value,
        grossSales: grossSalesE?.value,
        tradePromotions: tradePromoE?.value,
        tradePromoPct: tradePromoPctE?.value,
        netSales: netSalesE?.value,
        apSpend: apSpendE?.value,
        apPct: apPctE?.value,
        cogs: cogsE?.value,
        grossProfit: gpE?.value,
        grossMarginPct: gmE?.value,
        ebitda: ebitdaE?.value,
        ebitdaMarginPct: ebitdaMgnE?.value,
        crushVolume: crushVolE?.value,
        crushMarginPerUnit: crushUnitE?.value,
        totalCrushMargin: crushTotE?.value,
        harvestedArea: areaE?.value,
        cropYield: yieldE?.value,
        cropProduction: prodE?.value,
        timberVolume: timbVolE?.value,
        stumpagePrice: stumpE?.value,
        timberRevenue: timbRevE?.value,
        inventory: invE?.value,
        inventoryTurnover: invTurnE?.value,
        shrinkageCost: shrinkE?.value,
        shrinkagePct: shrinkPctE?.value,
        moneyTol,
        netSalesRefAddr: netSalesE?.ref.address,
        grossSalesRefAddr: grossSalesE?.ref.address,
        tradePromoRefAddr: tradePromoE?.ref.address,
        grossProfitRefAddr: gpE?.ref.address,
        organicGrowthRefAddr: orgGrowE?.ref.address,
      };

      const pushCheck = (
        accountKey: string,
        label: string,
        expected: number | string,
        actual: number | string,
        unit: AgriCpgCheckUnit,
        status: AgriCpgCheckStatus,
        detail: string,
        refs: AgriCpgCellRef[],
        variance?: number,
      ) => {
        checkSeq++;
        checks.push({
          id: `AGRI-${checkSeq}`,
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

      // Domain guards (RT67-16: complete Stumpage, Timber Rev, Gross < Net Sales & Gross Margin > 100% bounds!)
      let grossSalesInvalid = false;
      let netSalesInvalid = false;
      let tradePctInvalid = false;
      let apPctInvalid = false;
      let gmInvalid = false;
      let crushVolInvalid = false;
      let areaInvalid = false;
      let yieldInvalid = false;
      let prodInvalid = false;
      let timbVolInvalid = false;
      let stumpInvalid = false;
      let timbRevInvalid = false;
      let invInvalid = false;
      let invTurnInvalid = false;
      let shrinkPctInvalid = false;

      if (grossSalesE && grossSalesE.value < 0) {
        grossSalesInvalid = true;
        pushCheck("AGRI_GROSS_SALES_DOMAIN_ERR", `Negative Gross Sales (${pc.label})`, ">= 0", grossSalesE.value, "CURRENCY", "FAIL", `Gross Sales (${formatAgriCpgMoney(grossSalesE.value, finalSheetCcy)}) cannot be negative.`, [grossSalesE.ref]);
      }
      if (netSalesE && netSalesE.value < 0) {
        netSalesInvalid = true;
        pushCheck("AGRI_NET_SALES_DOMAIN_ERR", `Negative Net Sales (${pc.label})`, ">= 0", netSalesE.value, "CURRENCY", "FAIL", `Net Sales (${formatAgriCpgMoney(netSalesE.value, finalSheetCcy)}) cannot be negative.`, [netSalesE.ref]);
      }
      if (grossSalesE && !grossSalesInvalid && netSalesE && !netSalesInvalid && grossSalesE.value < netSalesE.value - localMoneyTol(grossSalesE, netSalesE)) {
        pushCheck(
          "AGRI_GROSS_LT_NET_DOMAIN_ERR",
          `Gross Sales Less Than Net Sales (${pc.label})`,
          `>= ${formatAgriCpgMoney(netSalesE.value, finalSheetCcy)}`,
          grossSalesE.value,
          "CURRENCY",
          "FAIL",
          `Gross Sales (${formatAgriCpgMoney(grossSalesE.value, finalSheetCcy)}) is below Net Sales (${formatAgriCpgMoney(netSalesE.value, finalSheetCcy)}).`,
          [grossSalesE.ref, netSalesE.ref],
        );
      }
      if (tradePromoPctE && (tradePromoPctE.value < 0 || tradePromoPctE.value > 1.0)) {
        tradePctInvalid = true;
        pushCheck("AGRI_TRADE_PROMO_PCT_DOMAIN_ERR", `Trade Promo % Out of Bounds (${pc.label})`, "0.00% .. 100.00%", tradePromoPctE.value, "PERCENT", "FAIL", `Trade Promotion % (${(tradePromoPctE.value * 100).toFixed(2)}%) is outside [0%, 100%].`, [tradePromoPctE.ref]);
      }
      if (apPctE && (apPctE.value < 0 || apPctE.value > 1.0)) {
        apPctInvalid = true;
        pushCheck("AGRI_AP_PCT_DOMAIN_ERR", `Brand A&P % Out of Bounds (${pc.label})`, "0.00% .. 100.00%", apPctE.value, "PERCENT", "FAIL", `Brand A&P % (${(apPctE.value * 100).toFixed(2)}%) is outside [0%, 100%].`, [apPctE.ref]);
      }
      if (gmE && gmE.value > 1.0) {
        gmInvalid = true;
        pushCheck("AGRI_GROSS_MARGIN_DOMAIN_ERR", `Gross Margin Exceeds 100% (${pc.label})`, "<= 100.00%", gmE.value, "PERCENT", "FAIL", `Gross Margin (${(gmE.value * 100).toFixed(2)}%) cannot exceed 100%.`, [gmE.ref]);
      }
      if (crushVolE && crushVolE.value < 0) {
        crushVolInvalid = true;
        pushCheck("AGRI_CRUSH_VOL_DOMAIN_ERR", `Negative Crush Volume (${pc.label})`, ">= 0", crushVolE.value, "COUNT", "FAIL", `Crush Volume (${formatQty(crushVolE.value)}) cannot be negative.`, [crushVolE.ref]);
      }
      if (areaE && areaE.value < 0) {
        areaInvalid = true;
        pushCheck("AGRI_AREA_DOMAIN_ERR", `Negative Harvested Area (${pc.label})`, ">= 0", areaE.value, "COUNT", "FAIL", `Harvested Area (${formatQty(areaE.value)}) cannot be negative.`, [areaE.ref]);
      }
      if (yieldE && yieldE.value < 0) {
        yieldInvalid = true;
        pushCheck("AGRI_YIELD_DOMAIN_ERR", `Negative Crop Yield (${pc.label})`, ">= 0", yieldE.value, "YIELD_UNIT", "FAIL", `Crop Yield (${yieldE.value.toFixed(2)}) cannot be negative.`, [yieldE.ref]);
      }
      if (prodE && prodE.value < 0) {
        prodInvalid = true;
        pushCheck("AGRI_PROD_DOMAIN_ERR", `Negative Crop Production (${pc.label})`, ">= 0", prodE.value, "COUNT", "FAIL", `Crop Production (${formatQty(prodE.value)}) cannot be negative.`, [prodE.ref]);
      }
      if (timbVolE && timbVolE.value < 0) {
        timbVolInvalid = true;
        pushCheck("AGRI_TIMBER_VOL_DOMAIN_ERR", `Negative Timber Harvest Volume (${pc.label})`, ">= 0", timbVolE.value, "COUNT", "FAIL", `Timber Harvest Volume (${formatQty(timbVolE.value)}) cannot be negative.`, [timbVolE.ref]);
      }
      if (stumpE && stumpE.value < 0) {
        stumpInvalid = true;
        pushCheck("AGRI_STUMPAGE_DOMAIN_ERR", `Negative Timber Stumpage Price (${pc.label})`, ">= 0", stumpE.value, "RATE_UNIT", "FAIL", `Realized Stumpage Price (${formatAgriCpgMoney(stumpE.value, finalSheetCcy)}) cannot be negative.`, [stumpE.ref]);
      }
      if (timbRevE && timbRevE.value < 0) {
        timbRevInvalid = true;
        pushCheck("AGRI_TIMBER_REV_DOMAIN_ERR", `Negative Timberland Harvest Revenue (${pc.label})`, ">= 0", timbRevE.value, "CURRENCY", "FAIL", `Timberland Harvest Revenue (${formatAgriCpgMoney(timbRevE.value, finalSheetCcy)}) cannot be negative.`, [timbRevE.ref]);
      }
      if (invE && invE.value < 0) {
        invInvalid = true;
        pushCheck("AGRI_INV_DOMAIN_ERR", `Negative Inventory (${pc.label})`, ">= 0", invE.value, "CURRENCY", "FAIL", `Inventory (${formatAgriCpgMoney(invE.value, finalSheetCcy)}) cannot be negative.`, [invE.ref]);
      }
      if (invTurnE && invTurnE.value < 0) {
        invTurnInvalid = true;
        pushCheck("AGRI_INV_TURN_DOMAIN_ERR", `Negative Inventory Turnover (${pc.label})`, ">= 0x", invTurnE.value, "MULTIPLE", "FAIL", `Inventory Turnover (${invTurnE.value.toFixed(2)}x) cannot be negative.`, [invTurnE.ref]);
      }
      if (shrinkPctE && (shrinkPctE.value < 0 || shrinkPctE.value > 1.0)) {
        shrinkPctInvalid = true;
        pushCheck("AGRI_SHRINKAGE_PCT_DOMAIN_ERR", `Shrinkage % Out of Bounds (${pc.label})`, "0.00% .. 100.00%", shrinkPctE.value, "PERCENT", "FAIL", `Shrinkage % (${(shrinkPctE.value * 100).toFixed(2)}%) is outside [0%, 100%].`, [shrinkPctE.ref]);
      }

      // 1. CPG Organic Revenue Growth Decomposition Proof (Volume/Mix + Price/Mix = Organic Growth; supports additive & compounded!)
      if (volMixE && priceMixE && orgGrowE) {
        const expAdd = volMixE.value + priceMixE.value;
        const expComp = (1 + volMixE.value) * (1 + priceMixE.value) - 1;
        const expOrg = Math.abs(orgGrowE.value - expAdd) <= pctTol ? expAdd : Math.abs(orgGrowE.value - expComp) <= pctTol ? expComp : expAdd;
        const diff = orgGrowE.value - expOrg;
        pushCheck(
          "AGRI_ORGANIC_GROWTH_PROOF",
          `CPG Organic Revenue Growth Decomposition (${pc.label})`,
          expOrg,
          orgGrowE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Volume/Mix (${(volMixE.value * 100).toFixed(2)}%) + Price/Mix (${(priceMixE.value * 100).toFixed(2)}%) = ${(expOrg * 100).toFixed(2)}% vs Organic Growth ${(orgGrowE.value * 100).toFixed(2)}%.`,
          [volMixE.ref, priceMixE.ref, orgGrowE.ref],
          diff,
        );
      }

      // 2. CPG Reported-to-Organic Growth Bridge Proof (RT67-09: supports both additive & multiplicative (1+org)*(1+fx)*(1+mna)-1!)
      if (orgGrowE && (fxImpE || mnaImpE) && repGrowE) {
        const fxVal = fxImpE?.value ?? 0;
        const mnaVal = mnaImpE?.value ?? 0;
        const expAdd = orgGrowE.value + fxVal + mnaVal;
        const expComp = (1 + orgGrowE.value) * (1 + fxVal) * (1 + mnaVal) - 1;
        const expRep = Math.abs(repGrowE.value - expAdd) <= pctTol ? expAdd : Math.abs(repGrowE.value - expComp) <= pctTol ? expComp : expAdd;
        const diff = repGrowE.value - expRep;
        const refs: AgriCpgCellRef[] = [orgGrowE.ref];
        if (fxImpE) refs.push(fxImpE.ref);
        if (mnaImpE) refs.push(mnaImpE.ref);
        refs.push(repGrowE.ref);
        pushCheck(
          "AGRI_REPORTED_GROWTH_BRIDGE_PROOF",
          `CPG Reported-to-Organic Growth Bridge (${pc.label})`,
          expRep,
          repGrowE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Organic (${(orgGrowE.value * 100).toFixed(2)}%) + FX (${(fxVal * 100).toFixed(2)}%) + M&A (${(mnaVal * 100).toFixed(2)}%) = ${(expRep * 100).toFixed(2)}% vs Reported Growth ${(repGrowE.value * 100).toFixed(2)}%.`,
          refs,
          diff,
        );
      }

      // 3. Gross-to-Net Sales Waterfall (Gross Sales - Trade Promotions = Net Sales)
      if (grossSalesE && !grossSalesInvalid && tradePromoE && netSalesE && !netSalesInvalid) {
        const expNet = grossSalesE.value - Math.abs(tradePromoE.value);
        const diff = netSalesE.value - expNet;
        const tol = Math.max(localMoneyTol(grossSalesE, tradePromoE, netSalesE), userMat === 0 ? 1e-4 : 0.001 * Math.max(Math.abs(expNet), Math.abs(netSalesE.value)));
        pushCheck(
          "AGRI_GROSS_TO_NET_PROOF",
          `CPG Gross-to-Net Sales Waterfall Proof (${pc.label})`,
          expNet,
          netSalesE.value,
          "CURRENCY",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `Gross Sales (${formatAgriCpgMoney(grossSalesE.value, finalSheetCcy)}) − Trade Promotions (${formatAgriCpgMoney(Math.abs(tradePromoE.value), finalSheetCcy)}) = ${formatAgriCpgMoney(expNet, finalSheetCcy)} vs Net Sales ${formatAgriCpgMoney(netSalesE.value, finalSheetCcy)}.`,
          [grossSalesE.ref, tradePromoE.ref, netSalesE.ref],
          diff,
        );
      }

      // 3b. RT67-03: CPG Gross Profit Bridge Proof (Net Sales - COGS = Gross Profit)
      if (netSalesE && !netSalesInvalid && cogsE && gpE) {
        const expGp = netSalesE.value - Math.abs(cogsE.value);
        const diff = gpE.value - expGp;
        const tol = Math.max(localMoneyTol(netSalesE, cogsE, gpE), userMat === 0 ? 1e-4 : 0.001 * Math.max(Math.abs(expGp), Math.abs(gpE.value)));
        pushCheck(
          "AGRI_GROSS_PROFIT_PROOF",
          `CPG Gross Profit Bridge Proof (${pc.label})`,
          expGp,
          gpE.value,
          "CURRENCY",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `Net Sales (${formatAgriCpgMoney(netSalesE.value, finalSheetCcy)}) − COGS (${formatAgriCpgMoney(Math.abs(cogsE.value), finalSheetCcy)}) = ${formatAgriCpgMoney(expGp, finalSheetCcy)} vs Gross Profit ${formatAgriCpgMoney(gpE.value, finalSheetCcy)}.`,
          [netSalesE.ref, cogsE.ref, gpE.ref],
          diff,
        );
      }

      // 4. Trade Promotion % of Gross Sales Proof
      if (tradePromoE && grossSalesE && !grossSalesInvalid && grossSalesE.value > 0 && tradePromoPctE && !tradePctInvalid) {
        const expTp = Math.abs(tradePromoE.value) / grossSalesE.value;
        const diff = tradePromoPctE.value - expTp;
        pushCheck(
          "AGRI_TRADE_PROMO_PCT_PROOF",
          `Trade Promotion Spend % of Gross Sales Proof (${pc.label})`,
          expTp,
          tradePromoPctE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Trade Promotions (${formatAgriCpgMoney(Math.abs(tradePromoE.value), finalSheetCcy)}) / Gross Sales (${formatAgriCpgMoney(grossSalesE.value, finalSheetCcy)}) = ${(expTp * 100).toFixed(2)}% vs reported ${(tradePromoPctE.value * 100).toFixed(2)}%.`,
          [tradePromoE.ref, grossSalesE.ref, tradePromoPctE.ref],
          diff,
        );
      }

      // 5. Brand A&P Marketing Intensity Proof (A&P Spend / Net Sales = A&P %)
      if (apSpendE && netSalesE && !netSalesInvalid && netSalesE.value > 0 && apPctE && !apPctInvalid) {
        const expAp = Math.abs(apSpendE.value) / netSalesE.value;
        const diff = apPctE.value - expAp;
        pushCheck(
          "AGRI_AP_INTENSITY_PROOF",
          `Brand A&P Marketing % of Net Sales Proof (${pc.label})`,
          expAp,
          apPctE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Brand A&P Spend (${formatAgriCpgMoney(Math.abs(apSpendE.value), finalSheetCcy)}) / Net Sales (${formatAgriCpgMoney(netSalesE.value, finalSheetCcy)}) = ${(expAp * 100).toFixed(2)}% vs reported ${(apPctE.value * 100).toFixed(2)}%.`,
          [apSpendE.ref, netSalesE.ref, apPctE.ref],
          diff,
        );
      }

      // 6. CPG Gross Margin & Adjusted EBITDA Margin Proofs
      if (gpE && netSalesE && !netSalesInvalid && netSalesE.value > 0 && gmE && !gmInvalid) {
        const expGm = gpE.value / netSalesE.value;
        const diff = gmE.value - expGm;
        pushCheck(
          "AGRI_GROSS_MARGIN_PROOF",
          `CPG Gross Margin Proof (${pc.label})`,
          expGm,
          gmE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Gross Profit (${formatAgriCpgMoney(gpE.value, finalSheetCcy)}) / Net Sales (${formatAgriCpgMoney(netSalesE.value, finalSheetCcy)}) = ${(expGm * 100).toFixed(2)}% vs reported ${(gmE.value * 100).toFixed(2)}%.`,
          [gpE.ref, netSalesE.ref, gmE.ref],
          diff,
        );
      }
      if (ebitdaE && netSalesE && !netSalesInvalid && netSalesE.value > 0 && ebitdaMgnE) {
        const expEm = ebitdaE.value / netSalesE.value;
        const diff = ebitdaMgnE.value - expEm;
        pushCheck(
          "AGRI_EBITDA_MARGIN_PROOF",
          `CPG Adjusted EBITDA Margin Proof (${pc.label})`,
          expEm,
          ebitdaMgnE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Adjusted EBITDA (${formatAgriCpgMoney(ebitdaE.value, finalSheetCcy)}) / Net Sales (${formatAgriCpgMoney(netSalesE.value, finalSheetCcy)}) = ${(expEm * 100).toFixed(2)}% vs reported ${(ebitdaMgnE.value * 100).toFixed(2)}%.`,
          [ebitdaE.ref, netSalesE.ref, ebitdaMgnE.ref],
          diff,
        );
      }

      // RT67-17: Dimensional unit extractors for Agribusiness, Crop Farming & Timberland!
      const detectAreaUnit = (s: string | undefined): "ACRE" | "HECTARE" | null => {
        if (!s) return null;
        if (/\b(?:hectares?|ha)\b|\/\s*(?:ha|hectare)\b/i.test(s)) return "HECTARE";
        if (/\b(?:acres?|ac)\b|\/\s*(?:ac|acre)\b/i.test(s)) return "ACRE";
        return null;
      };
      const detectMassUnit = (s: string | undefined): "BU" | "TON" | "MBF" | "M3" | null => {
        if (!s) return null;
        if (/\bmbf\b/i.test(s)) return "MBF";
        if (/\bm[³3]\b|\bcbm\b/i.test(s)) return "M3";
        if (/\b(?:bushels?|bu)\b/i.test(s)) return "BU";
        if (/\b(?:metric\s+tons?|tonnes?|tons?|mt)\b|\/\s*(?:t|mt|ton|tonne)\b/i.test(s)) return "TON";
        return null;
      };

      // 7. Agribusiness / Oilseed Crush Margin Proof (Crush Volume × Crush Margin/Unit = Total Crush Margin)
      if (crushVolE && !crushVolInvalid && crushUnitE && crushTotE) {
        const volUnit = detectMassUnit(crushVolE.ref.label);
        const rateUnit = detectMassUnit(crushUnitE.ref.label);
        if (volUnit && rateUnit && volUnit !== rateUnit) {
          pushCheck(
            "AGRI_CRUSH_UNIT_MISMATCH",
            `Crush Volume vs Margin Unit Mismatch (${pc.label})`,
            `Matching Units (${volUnit})`,
            `${volUnit} × ${rateUnit}`,
            "COUNT",
            "FAIL",
            `Crush Volume (${volUnit}) and Unit Crush Margin (${rateUnit}) use incompatible physical units.`,
            [crushVolE.ref, crushUnitE.ref, crushTotE.ref],
          );
        } else {
          const expCrush = crushVolE.value * crushUnitE.value;
          const diff = crushTotE.value - expCrush;
          const tol = Math.max(localMoneyTol(crushTotE), userMat === 0 ? 1e-4 : 0.002 * Math.max(Math.abs(expCrush), Math.abs(crushTotE.value)));
          pushCheck(
            "AGRI_CRUSH_MARGIN_PROOF",
            `Agribusiness Crush Margin Proof (${pc.label})`,
            expCrush,
            crushTotE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Crush Volume (${formatQty(crushVolE.value)}) × Unit Crush Margin (${formatAgriCpgMoney(crushUnitE.value, finalSheetCcy)}) = ${formatAgriCpgMoney(expCrush, finalSheetCcy)} vs Total Crush Margin ${formatAgriCpgMoney(crushTotE.value, finalSheetCcy)}.`,
            [crushVolE.ref, crushUnitE.ref, crushTotE.ref],
            diff,
          );
        }
      }

      // 8. Crop Farming Harvest Production & Yield Proof (Harvested Area × Crop Yield = Total Crop Production)
      if (areaE && !areaInvalid && yieldE && !yieldInvalid && prodE && !prodInvalid) {
        const aUnit = detectAreaUnit(areaE.ref.label);
        const yAreaUnit = detectAreaUnit(yieldE.ref.label);
        const yMassUnit = detectMassUnit(yieldE.ref.label);
        const pMassUnit = detectMassUnit(prodE.ref.label);
        if ((aUnit && yAreaUnit && aUnit !== yAreaUnit) || (yMassUnit && pMassUnit && yMassUnit !== pMassUnit)) {
          pushCheck(
            "AGRI_CROP_UNIT_MISMATCH",
            `Crop Area / Yield / Production Unit Mismatch (${pc.label})`,
            "Compatible Units",
            `${aUnit ?? "?"} × ${yMassUnit ?? "?"}/${yAreaUnit ?? "?"} vs ${pMassUnit ?? "?"}`,
            "COUNT",
            "FAIL",
            `Harvested Area (${aUnit ?? "untyped"}), Crop Yield (${yMassUnit ?? "?"}/${yAreaUnit ?? "?"}), and Production (${pMassUnit ?? "untyped"}) use incompatible physical units.`,
            [areaE.ref, yieldE.ref, prodE.ref],
          );
        } else {
          const expProd = areaE.value * yieldE.value;
          const diff = prodE.value - expProd;
          const tol = userMat === 0 ? 0.5 : Math.max(1, 0.002 * Math.max(Math.abs(expProd), Math.abs(prodE.value)));
          pushCheck(
            "AGRI_CROP_YIELD_PROOF",
            `Crop Harvest Yield & Production Proof (${pc.label})`,
            expProd,
            prodE.value,
            "COUNT",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Harvested Area (${formatQty(areaE.value)}) × Crop Yield (${yieldE.value.toFixed(2)}) = ${formatQty(expProd)} vs Crop Production ${formatQty(prodE.value)}.`,
            [areaE.ref, yieldE.ref, prodE.ref],
            diff,
          );
        }
      }

      // 9. Timberland Harvest Revenue Proof (Timber Harvest Volume × Realized Stumpage Price = Timber Revenue)
      if (timbVolE && !timbVolInvalid && stumpE && !stumpInvalid && timbRevE && !timbRevInvalid) {
        const tVolUnit = detectMassUnit(timbVolE.ref.label);
        const tPriceUnit = detectMassUnit(stumpE.ref.label);
        if (tVolUnit && tPriceUnit && tVolUnit !== tPriceUnit) {
          pushCheck(
            "AGRI_TIMBER_UNIT_MISMATCH",
            `Timber Volume vs Stumpage Price Unit Mismatch (${pc.label})`,
            `Matching Units (${tVolUnit})`,
            `${tVolUnit} × ${tPriceUnit}`,
            "COUNT",
            "FAIL",
            `Timber Volume (${tVolUnit}) and Stumpage Price (${tPriceUnit}) use incompatible physical units.`,
            [timbVolE.ref, stumpE.ref, timbRevE.ref],
          );
        } else {
          const expTimb = timbVolE.value * stumpE.value;
          const diff = timbRevE.value - expTimb;
          const tol = Math.max(localMoneyTol(timbRevE), userMat === 0 ? 1e-4 : 0.002 * Math.max(Math.abs(expTimb), Math.abs(timbRevE.value)));
          pushCheck(
            "AGRI_TIMBER_REV_PROOF",
            `Timberland Harvest Revenue Proof (${pc.label})`,
            expTimb,
            timbRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Timber Volume (${formatQty(timbVolE.value)}) × Stumpage Price (${formatAgriCpgMoney(stumpE.value, finalSheetCcy)}) = ${formatAgriCpgMoney(expTimb, finalSheetCcy)} vs Timber Revenue ${formatAgriCpgMoney(timbRevE.value, finalSheetCcy)}.`,
            [timbVolE.ref, stumpE.ref, timbRevE.ref],
            diff,
          );
        }
      }

      // 10. Food / CPG Inventory Turnover & Perishable Shrinkage % Proofs (RT67-10: support multi-period Average Inventory!)
      if (cogsE && invE && !invInvalid && invE.value > 0 && invTurnE && !invTurnInvalid) {
        let usedInv = invE.value;
        let invLabel = "Inventory";
        let expTurn = Math.abs(cogsE.value) / usedInv;
        const prevSched = sheetSchedules.length > 0 ? sheetSchedules[sheetSchedules.length - 1] : undefined;
        if (
          prevSched &&
          prevSched.inventory !== undefined &&
          prevSched.inventory > 0 &&
          areContiguousAnnualOrQuarterly(prevSched.period, pc.label) &&
          !/\baverage\b/i.test(invE.ref.label ?? "")
        ) {
          const avgInv = (prevSched.inventory + invE.value) / 2;
          const avgTurn = Math.abs(cogsE.value) / avgInv;
          if (Math.abs(invTurnE.value - expTurn) > multTol && Math.abs(invTurnE.value - avgTurn) <= multTol) {
            usedInv = avgInv;
            expTurn = avgTurn;
            invLabel = "Average Inventory";
          }
        }
        const diff = invTurnE.value - expTurn;
        pushCheck(
          "AGRI_INV_TURN_PROOF",
          `Food / CPG Inventory Turnover Proof (${pc.label})`,
          expTurn,
          invTurnE.value,
          "MULTIPLE",
          Math.abs(diff) <= multTol ? "PASS" : "FAIL",
          `COGS (${formatAgriCpgMoney(Math.abs(cogsE.value), finalSheetCcy)}) / ${invLabel} (${formatAgriCpgMoney(usedInv, finalSheetCcy)}) = ${expTurn.toFixed(2)}x vs reported ${invTurnE.value.toFixed(2)}x.`,
          [cogsE.ref, invE.ref, invTurnE.ref],
          diff,
        );
      }
      const shrinkBase = netSalesE && !netSalesInvalid && netSalesE.value > 0 ? netSalesE : cogsE && Math.abs(cogsE.value) > 0 ? cogsE : undefined;
      if (shrinkE && shrinkBase && shrinkPctE && !shrinkPctInvalid) {
        let chosenBase = shrinkBase;
        if (netSalesE && !netSalesInvalid && netSalesE.value > 0 && cogsE && Math.abs(cogsE.value) > 0) {
          const dNet = Math.abs(shrinkPctE.value - Math.abs(shrinkE.value) / netSalesE.value);
          const dCogs = Math.abs(shrinkPctE.value - Math.abs(shrinkE.value) / Math.abs(cogsE.value));
          if (dNet > pctTol && dCogs <= pctTol) chosenBase = cogsE;
        }
        const expShr = Math.abs(shrinkE.value) / Math.abs(chosenBase.value);
        const diff = shrinkPctE.value - expShr;
        pushCheck(
          "AGRI_SHRINKAGE_PCT_PROOF",
          `Perishable Shrinkage & Spoilage % Proof (${pc.label})`,
          expShr,
          shrinkPctE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Shrinkage (${formatAgriCpgMoney(Math.abs(shrinkE.value), finalSheetCcy)}) / ${chosenBase.ref.label ?? "Net Sales"} (${formatAgriCpgMoney(Math.abs(chosenBase.value), finalSheetCcy)}) = ${(expShr * 100).toFixed(2)}% vs reported ${(shrinkPctE.value * 100).toFixed(2)}%.`,
          [shrinkE.ref, chosenBase.ref, shrinkPctE.ref],
          diff,
        );
      }

      // ── 5 Independent AMBER Institutional Agriculture & CPG Risk Watches ──
      // Watch 1: High Trade Promotion Dependency (> 22% of Gross Sales)
      const effTradePct =
        tradePromoPctE && !tradePctInvalid
          ? tradePromoPctE.value
          : !tradePromoPctE && tradePromoE && grossSalesE && !grossSalesInvalid && grossSalesE.value > 0
            ? Math.abs(tradePromoE.value) / grossSalesE.value
            : undefined;
      if (effTradePct !== undefined && effTradePct > 0.22) {
        const refs = [tradePromoPctE?.ref, tradePromoE?.ref, grossSalesE?.ref].filter((x): x is AgriCpgCellRef => Boolean(x));
        pushCheck(
          "AGRI_WATCH_HIGH_TRADE_PROMO",
          `Elevated Trade Promotion Spend > 22% of Gross Sales (${pc.label})`,
          "<= 22.00%",
          effTradePct,
          "PERCENT",
          "WARNING",
          `Trade promotions (${(effTradePct * 100).toFixed(2)}% of Gross Sales) exceed 22% — watch private-label competition and promotional discounting dependency.`,
          refs,
        );
      }

      // Watch 2: Brand A&P Marketing Underinvestment (< 5% of Net Sales)
      const effApPct =
        apPctE && !apPctInvalid
          ? apPctE.value
          : !apPctE && apSpendE && netSalesE && !netSalesInvalid && netSalesE.value > 0
            ? Math.abs(apSpendE.value) / netSalesE.value
            : undefined;
      if (effApPct !== undefined && effApPct < 0.05) {
        const refs = [apPctE?.ref, apSpendE?.ref, netSalesE?.ref].filter((x): x is AgriCpgCellRef => Boolean(x));
        pushCheck(
          "AGRI_WATCH_LOW_AP_SUPPORT",
          `Low Brand A&P Marketing Support < 5% of Net Sales (${pc.label})`,
          ">= 5.00%",
          effApPct,
          "PERCENT",
          "WARNING",
          `Brand A&P spend (${(effApPct * 100).toFixed(2)}% of Net Sales) is below 5% — watch short-term EBITDA harvesting at the expense of brand equity.`,
          refs,
        );
      }

      // Watch 3: Organic Volume/Mix Contraction (< -2%)
      if (volMixE && volMixE.value < -0.02) {
        pushCheck(
          "AGRI_WATCH_VOLUME_DECLINE",
          `Organic Volume/Mix Contraction < -2% (${pc.label})`,
          ">= -2.00%",
          volMixE.value,
          "PERCENT",
          "WARNING",
          `Organic Volume/Mix (${(volMixE.value * 100).toFixed(2)}%) declined more than 2% — pricing-led elasticity pressure or shelf-space loss.`,
          [volMixE.ref],
        );
      }

      // Watch 4: Commodity Input Cost Squeeze (CPG Gross Margin < 25%)
      const effGm =
        gmE && !gmInvalid
          ? gmE.value
          : !gmE && gpE && netSalesE && !netSalesInvalid && netSalesE.value > 0
            ? gpE.value / netSalesE.value
            : undefined;
      if (effGm !== undefined && effGm < 0.25) {
        const refs = [gmE?.ref, gpE?.ref, netSalesE?.ref].filter((x): x is AgriCpgCellRef => Boolean(x));
        pushCheck(
          "AGRI_WATCH_THIN_GROSS_MARGIN",
          `Compressed CPG / Food Gross Margin < 25% (${pc.label})`,
          ">= 25.00%",
          effGm,
          "PERCENT",
          "WARNING",
          `Gross Margin (${(effGm * 100).toFixed(2)}%) is below 25% — watch raw agricultural commodity inflation and pass-through lag.`,
          refs,
        );
      }

      // Watch 5: Perishable Shrinkage & Spoilage Spike (> 3%)
      const effShrink =
        shrinkPctE && !shrinkPctInvalid
          ? shrinkPctE.value
          : !shrinkPctE && shrinkE && shrinkBase
            ? Math.abs(shrinkE.value) / Math.abs(shrinkBase.value)
            : undefined;
      if (effShrink !== undefined && effShrink > 0.03) {
        const refs = [shrinkPctE?.ref, shrinkE?.ref, shrinkBase?.ref].filter((x): x is AgriCpgCellRef => Boolean(x));
        pushCheck(
          "AGRI_WATCH_HIGH_SHRINKAGE",
          `Elevated Perishable Shrinkage & Spoilage > 3% (${pc.label})`,
          "<= 3.00%",
          effShrink,
          "PERCENT",
          "WARNING",
          `Shrinkage & spoilage (${(effShrink * 100).toFixed(2)}%) exceeds 3% — inspect cold-chain logistics, shelf-life turns, and inventory obsolescence.`,
          refs,
        );
      }

      // RT67-19: Retain ALL periods with any populated schedule metric (incl. forecast yield/stumpage/crush/FX/COGS/GP/EBITDA/Inv/Shrinkage!)
      const hasAnyVal =
        sched.organicGrowthPct !== undefined ||
        sched.volumeMixGrowthPct !== undefined ||
        sched.priceMixGrowthPct !== undefined ||
        sched.fxImpactPct !== undefined ||
        sched.mnaImpactPct !== undefined ||
        sched.reportedGrowthPct !== undefined ||
        sched.grossSales !== undefined ||
        sched.tradePromotions !== undefined ||
        sched.tradePromoPct !== undefined ||
        sched.netSales !== undefined ||
        sched.apSpend !== undefined ||
        sched.apPct !== undefined ||
        sched.cogs !== undefined ||
        sched.grossProfit !== undefined ||
        sched.grossMarginPct !== undefined ||
        sched.ebitda !== undefined ||
        sched.ebitdaMarginPct !== undefined ||
        sched.crushVolume !== undefined ||
        sched.crushMarginPerUnit !== undefined ||
        sched.totalCrushMargin !== undefined ||
        sched.harvestedArea !== undefined ||
        sched.cropYield !== undefined ||
        sched.cropProduction !== undefined ||
        sched.timberVolume !== undefined ||
        sched.stumpagePrice !== undefined ||
        sched.timberRevenue !== undefined ||
        sched.inventory !== undefined ||
        sched.inventoryTurnover !== undefined ||
        sched.shrinkageCost !== undefined ||
        sched.shrinkagePct !== undefined;
      if (hasAnyVal) {
        sheetSchedules.push(sched);
        schedule.push(sched);
      }
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: AgriCpgAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const sortedAll = [...schedule].sort(
    (a, b) => periodChronoKey(a.period, a.periodColIdx) - periodChronoKey(b.period, b.periodColIdx),
  );
  const latest = sortedAll[sortedAll.length - 1];
  const findLatest = <T,>(fn: (s: AgriCpgPeriodSchedule) => T | undefined): T | undefined => {
    for (let i = sortedAll.length - 1; i >= 0; i--) {
      const v = fn(sortedAll[i]!);
      if (v !== undefined) return v;
    }
    return undefined;
  };
  const latestCrushSched = [...sortedAll].reverse().find((s) => s.crushMarginPerUnit !== undefined);
  const latestStumpSched = [...sortedAll].reverse().find((s) => s.stumpagePrice !== undefined);

  return {
    sourceName,
    currency: workbookCurrency,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      standardLabel: "Institutional Agriculture, Timberland, Food Processing & CPG Economics",
      periodCount: schedule.length,
      latestPeriod: latest?.period,
      latestOrganicGrowthPct: findLatest((s) => s.organicGrowthPct),
      latestTradePromoPct: findLatest((s) => s.tradePromoPct),
      latestApPct: findLatest((s) => s.apPct),
      latestGrossMarginPct: findLatest((s) => s.grossMarginPct),
      latestEbitdaMarginPct: findLatest((s) => s.ebitdaMarginPct),
      latestCrushMarginPerUnit: latestCrushSched?.crushMarginPerUnit,
      latestCrushCurrency: latestCrushSched?.currency,
      latestCropYield: findLatest((s) => s.cropYield),
      latestStumpagePrice: latestStumpSched?.stumpagePrice,
      latestStumpageCurrency: latestStumpSched?.currency,
      latestInventoryTurnover: findLatest((s) => s.inventoryTurnover),
      latestShrinkagePct: findLatest((s) => s.shrinkagePct),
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

export function buildAgriCpgAuditMemoMarkdown(
  report: AgriCpgAuditReport,
  engagement?: EngagementMetadata,
): string {
  const fmtVal = (v: number | string, u: AgriCpgCheckUnit, ccy: string): string => {
    if (typeof v === "string") return mdEsc(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "COUNT") return formatQty(v);
    if (u === "MULTIPLE") return `${v.toFixed(2)}x`;
    if (u === "YIELD_UNIT") return v.toFixed(2);
    return formatAgriCpgMoney(v, ccy);
  };

  const lines: string[] = [
    `# Crossfoot Agriculture, Timberland, Food Processing & CPG Audit Memo`,
    ``,
    `- **Engine:** Crossfoot v${CROSSFOOT_VERSION}`,
    `- **Client / Source:** ${mdEsc(engagement?.clientName ?? report.sourceName)}`,
    ...(engagement?.engagementPeriod ? [`- **Period:** ${mdEsc(engagement.engagementPeriod)}`] : []),
    `- **Standard:** ${report.metrics.standardLabel}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
    `- **Currency:** ${mdEsc(report.currency)} · **Periods Audited:** ${report.metrics.periodCount}`,
  ];
  if (report.metrics.latestOrganicGrowthPct !== undefined) {
    lines.push(`- **Latest CPG Organic Revenue Growth:** ${(report.metrics.latestOrganicGrowthPct * 100).toFixed(2)}%`);
  }
  if (report.metrics.latestTradePromoPct !== undefined) {
    lines.push(`- **Latest Trade Promotion % of Gross Sales:** ${(report.metrics.latestTradePromoPct * 100).toFixed(2)}%`);
  }
  if (report.metrics.latestApPct !== undefined) {
    lines.push(`- **Latest Brand A&P % of Net Sales:** ${(report.metrics.latestApPct * 100).toFixed(2)}%`);
  }
  if (report.metrics.latestGrossMarginPct !== undefined) {
    lines.push(`- **Latest Gross Margin:** ${(report.metrics.latestGrossMarginPct * 100).toFixed(2)}%`);
  }
  if (report.metrics.latestCrushMarginPerUnit !== undefined) {
    lines.push(`- **Latest Crush Margin / Unit:** ${formatAgriCpgMoney(report.metrics.latestCrushMarginPerUnit, report.metrics.latestCrushCurrency ?? report.currency)}`);
  }
  if (report.metrics.latestCropYield !== undefined) {
    lines.push(`- **Latest Crop Yield:** ${report.metrics.latestCropYield.toFixed(2)}`);
  }
  if (report.metrics.latestStumpagePrice !== undefined) {
    lines.push(`- **Latest Timber Stumpage Price:** ${formatAgriCpgMoney(report.metrics.latestStumpagePrice, report.metrics.latestStumpageCurrency ?? report.currency)}`);
  }
  if (report.metrics.latestInventoryTurnover !== undefined) {
    lines.push(`- **Latest Inventory Turnover:** ${report.metrics.latestInventoryTurnover.toFixed(2)}x`);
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
