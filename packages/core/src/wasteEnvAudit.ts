/**
 * Crossfoot v8.4.0 — Commercial Engine #62:
 * Institutional Waste Management, Environmental Services, Landfills & Circular Recycling Economics Audit Engine.
 *
 * Audits Waste Management (WM), Republic Services (RSG), Waste Connections (WCN), GFL Environmental, Clean Harbors (CLH), Stericycle (SRCL), Veolia & Casella Waste:
 *  1. Organic Revenue Growth Bridge Proof: Core Price / Yield (%) + Internal Volume (%) = Organic Growth (%) (`WASTE_ORGANIC_GROWTH_PROOF`)
 *  2. Reported Revenue Growth Bridge Proof: Organic (%) + Acquisitions/M&A (%) + Commodity/Fuel (%) + FX (%) = Reported Growth (%) (`WASTE_REPORTED_GROWTH_PROOF`)
 *  3. Landfill Tipping Revenue Proof: Landfill Tons Disposed × Average Tipping Fee ($/ton) = Landfill Disposal Revenue (`WASTE_LANDFILL_REV_PROOF`)
 *  4. Collection Route Productivity Proof: Collection Routes × Revenue per Route = Collection Revenue (`WASTE_ROUTE_REV_PROOF`)
 *  5. Recycling Commodity Revenue Proof: Recycled Tons × Blended Commodity Price ($/ton) = Recycling Revenue (`WASTE_RECYCLING_REV_PROOF`)
 *  6. Waste Internalization Rate Proof: Internalized Tons / Total Collected Tons = Internalization Rate (%) (`WASTE_INTERNALIZATION_PROOF`)
 *  7. Remaining Landfill Airspace Life Proof: Remaining Permitted Airspace / Annual Disposal Volume = Remaining Life (Years) (`WASTE_AIRSPACE_LIFE_PROOF`)
 *  8. Total Revenue Mix Bridge Proof: Collection + Landfill + Transfer + Recycling + Environmental/Industrial (+ Other) = Total Revenue (`WASTE_REV_MIX_PROOF`)
 *  9. Closure & Post-Closure Liability Rollforward Proof: Beg Liability + Accretion + Additions/Revisions − Cash Outflows = Ending Liability (`WASTE_CLOSURE_ROLLFORWARD_PROOF`)
 * 10. Series-Grouped Closure Liability Carryforward Proof: Prior Ending Liability = Current Beginning Liability (`WASTE_CLOSURE_CARRYFORWARD_PROOF`)
 * 11. Gross Profit, Gross Margin & Adjusted EBITDA Margin Proofs (`WASTE_GROSS_PROFIT_PROOF`, `WASTE_GROSS_MARGIN_PROOF`, `WASTE_EBITDA_MARGIN_PROOF`)
 * 12. Free Cash Flow & FCF Conversion Proofs: OCF − CapEx = FCF (`WASTE_FCF_PROOF`), FCF / Adj EBITDA = FCF Conversion % (`WASTE_FCF_CONV_PROOF`)
 * + 5 Independent AMBER Institutional Risk Watches:
 *   - Core Price Lagging Inflation (< 2.5%) (`WASTE_WATCH_WEAK_PRICING`)
 *   - Structural Volume Contraction (< -2.0%) (`WASTE_WATCH_VOLUME_CONTRACTION`)
 *   - Low Landfill Internalization (< 55%) (`WASTE_WATCH_LOW_INTERNALIZATION`)
 *   - Short Permitted Landfill Airspace Life (< 15 years) (`WASTE_WATCH_SHORT_AIRSPACE`)
 *   - Thin Waste / Environmental EBITDA Margin (< 24% solid waste; < 18% environmental/hazmat) (`WASTE_WATCH_WEAK_EBITDA`)
 */

import type {
  EngagementMetadata,
  PdfExtractionResult,
  XlsxCellModel,
  XlsxSheetModel,
  XlsxWorkbookModel,
} from "./types.ts";
import { CROSSFOOT_VERSION } from "./types.ts";

export type WasteCheckUnit = "CURRENCY" | "PERCENT" | "UNIT_MONEY" | "VOLUME" | "YEARS";
export type WasteCheckStatus = "PASS" | "WARNING" | "FAIL";

export interface WasteCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface WasteAuditCheck {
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
  unit: WasteCheckUnit;
  status: WasteCheckStatus;
  detail: string;
  refs: WasteCellRef[];
}

export interface WastePeriodSchedule {
  sheet: string;
  period: string;
  periodColIdx: number;
  currency: string;
  monthsInPeriod: number;
  // Organic & Reported Growth Bridge
  corePricePct?: number;
  internalVolumePct?: number;
  organicGrowthPct?: number;
  acquisitionsPct?: number;
  commodityFuelPct?: number;
  fxGrowthPct?: number;
  reportedGrowthPct?: number;
  // Landfill, Routes, Recycling & Airspace
  landfillTons?: number;
  tippingFeePerTon?: number;
  landfillRevenue?: number;
  collectionRoutes?: number;
  revPerRoute?: number;
  collectionRevenue?: number;
  transferRevenue?: number;
  recycledTons?: number;
  recyclingCommodityPrice?: number;
  recyclingRevenue?: number;
  envServicesRevenue?: number;
  otherWasteRevenue?: number;
  totalRevenue?: number;
  internalizedTons?: number;
  totalCollectedTons?: number;
  internalizationRatePct?: number;
  remainingAirspace?: number;
  remainingAirspaceYears?: number;
  // Closure & Post-Closure ARO Rollforward
  begClosureLiab?: number;
  closureAccretion?: number;
  closureAdditions?: number;
  closureCashSpend?: number;
  endClosureLiab?: number;
  // P&L & Cash Flow
  operatingCosts?: number;
  grossProfit?: number;
  grossMarginPct?: number;
  adjEbitda?: number;
  ebitdaMarginPct?: number;
  ocf?: number;
  capex?: number;
  fcf?: number;
  fcfConversionPct?: number;
  moneyTol: number;
}

export interface WasteAuditMetrics {
  standardLabel: string;
  periodCount: number;
  latestPeriod?: string;
  latestCorePricePct?: number;
  latestInternalVolumePct?: number;
  latestOrganicGrowthPct?: number;
  latestTippingFee?: number;
  latestTippingFeeCurrency?: string;
  latestInternalizationPct?: number;
  latestAirspaceYears?: number;
  latestEbitdaMarginPct?: number;
  latestFcfConversionPct?: number;
  latestCurrency?: string;
}

export interface WasteAuditReport {
  sourceName: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: WasteAuditMetrics;
  schedule: WastePeriodSchedule[];
  checks: WasteAuditCheck[];
  warnings: string[];
}

export interface WasteAuditOptions {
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

export function formatWasteMoney(val: number, ccy = "USD"): string {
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

export function formatWasteUnitMoney(val: number, ccy = "USD"): string {
  const sym = CCY_SYMBOLS[ccy] ?? `${ccy} `;
  const sign = val < 0 ? "-" : "";
  const abs = Math.abs(val);
  if (ccy === "JPY" || ccy === "KRW") return `${sign}${sym}${Math.round(abs).toLocaleString("en-US")}`;
  return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
}

function formatVol(val: number): string {
  const sign = val < 0 ? "-" : "";
  const abs = Math.abs(val);
  if (abs >= 1e9) return `${sign}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${abs.toLocaleString("en-US", { maximumFractionDigits: 1 })}`;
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
  const nf = numFmt.replace(/"[^"]*"/g, "");
  const br = nf.match(/\[\$([^-\]]+)/);
  if (br) {
    const tok = br[1]!;
    if (tok.includes("€")) return "EUR";
    if (tok.includes("£")) return "GBP";
    if (tok.includes("₹")) return "INR";
    if (/CNY|RMB|CN¥/i.test(tok)) return "CNY";
    if (tok.includes("¥")) return "JPY";
    if (tok.includes("₩")) return "KRW";
    if (/CHF/i.test(tok)) return "CHF";
    if (/DKK/i.test(tok)) return "DKK";
    if (/SEK/i.test(tok)) return "SEK";
    if (/NOK/i.test(tok)) return "NOK";
    if (/SGD|S\$/i.test(tok)) return "SGD";
    if (/HKD|HK\$/i.test(tok)) return "HKD";
    if (/NZD|NZ\$/i.test(tok)) return "NZD";
    if (/MXN|MX\$/i.test(tok)) return "MXN";
    if (/BRL|R\$/i.test(tok)) return "BRL";
    if (/CAD|C\$/i.test(tok)) return "CAD";
    if (/AUD|A\$/i.test(tok)) return "AUD";
    if (tok.includes("$")) return "USD";
  }
  if (nf.includes("€")) return "EUR";
  if (nf.includes("£")) return "GBP";
  if (nf.includes("₹")) return "INR";
  if (nf.includes("¥")) return "JPY";
  if (nf.includes("₩")) return "KRW";
  if (/(?<![A-Za-z])S\$/i.test(nf)) return "SGD";
  if (/(?<![A-Za-z])HK\$/i.test(nf)) return "HKD";
  if (/(?<![A-Za-z])NZ\$/i.test(nf)) return "NZD";
  if (/(?<![A-Za-z])MX\$/i.test(nf)) return "MXN";
  if (/(?<![A-Za-z])R\$/i.test(nf)) return "BRL";
  if (/(?<![A-Za-z])C\$/i.test(nf)) return "CAD";
  if (/(?<![A-Za-z])A\$/i.test(nf)) return "AUD";
  if (nf.includes("$")) return "USD";
  return undefined;
}

function cellHasRealPercentFmt(cell?: XlsxCellModel): boolean {
  const nf = cell?.numFmt;
  if (!nf) return false;
  return nf.replace(/"[^"]*"/g, "").replace(/\\./g, "").includes("%");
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
      .replace(/\/\s*(?:ton|tonne|mt|cy|yard|route|stop|lift|yr|year)\b/gi, "")
      .replace(/[$€£¥₹₩,%\s]/g, "")
      .replace(/\b(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR|bps|tons?|tonnes?|mt|cy|yrs?|years?)\b/gi, "");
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
      /\b(?:tons?|tonnes?|volumes?|airspace|cubic\s+yards?|cu\.?\s*yds?|routes?)\s*(?:\(\s*)?(?:in\s+)?(?:trillions?|billions?|millions?|thousands?|'?000s?|actuals?|exact|unscaled)(?:\s*\))?/gi,
      " ",
    )
    // RT74-09: Strip general `except ...` clauses so "($ in thousands, except collection revenue in millions)" keeps $1K!
    .replace(/,?\s*\bexcept\s+[^,)]+/gi, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function inferMoneyScaleFromText(text: string): number | undefined {
  const t = text;
  if (new RegExp(`\\(\\s*${CCY_TOK}\\s+in\\s+(?:actuals?|exact|unscaled)\\s*\\)`, "i").test(t)) return 1;
  if (new RegExp(`\\(\\s*${CCY_TOK}\\s*(?:in\\s+)?(?:trillions?|tn|T)\\b|\\bin\\s+trillions?\\b|\\(\\s*in\\s+trillions?\\s*\\)`, "i").test(t)) return 1e12;
  if (new RegExp(`\\(\\s*${CCY_TOK}\\s*(?:in\\s+)?(?:billions?|bn|B)\\b|\\bin\\s+billions?\\b|\\(\\s*in\\s+billions?\\s*\\)|\\b(?:USD|EUR|GBP|CAD|AUD)\\s*(?:bn|B)\\b`, "i").test(t)) return 1e9;
  if (new RegExp(`\\(\\s*${CCY_TOK}\\s*(?:in\\s+)?(?:millions?|mm|mn|M)\\b|\\bin\\s+millions?\\b|\\(\\s*in\\s+millions?\\s*\\)|\\b(?:USD|EUR|GBP|CAD|AUD)\\s*(?:mm|mn|M)\\b`, "i").test(t)) return 1e6;
  if (new RegExp(`\\(\\s*${CCY_TOK}\\s*(?:in\\s+)?(?:thousands?|'?000s?|K)\\b|\\bin\\s+thousands?\\b|\\(\\s*(?:in\\s+)?(?:thousands?|'?000s?)\\s*\\)|\\b(?:USD|EUR|GBP|CAD|AUD)\\s*(?:K|000s?)\\b`, "i").test(t)) return 1e3;
  if (/\(\s*(?:in\s+)?(?:actuals?|exact|unscaled)\s*\)|\bin\s+(?:actuals?|exact|unscaled)\b/i.test(t)) return 1;
  return undefined;
}

function inferVolumeScaleFromText(text: string): number | undefined {
  // RT74-04 & RT74-09: Support both "tons (in millions)" AND "million tons" / "million cubic yards" / "mcy"!
  const m1 = text.match(/\b(?:tons?|tonnes?|volumes?|airspace|cubic\s+yards?|cu\.?\s*yds?|cy)\s*(?:\(\s*)?(?:in\s+)?(billions?|millions?|thousands?|'?000s?|actuals?|exact|unscaled)\b/i);
  if (m1) {
    const u = m1[1]!.toLowerCase();
    if (u.startsWith("b")) return 1e9;
    if (u.startsWith("m")) return 1e6;
    if (u.startsWith("t") || u.includes("000")) return 1e3;
    return 1;
  }
  const m2 = text.match(/\b(billions?|millions?|thousands?)\s+(?:of\s+)?(?:tons?|tonnes?|cubic\s+yards?|cu\.?\s*yds?|cy|m3|cubic\s+meters?)\b/i);
  if (m2) {
    const u = m2[1]!.toLowerCase();
    if (u.startsWith("b")) return 1e9;
    if (u.startsWith("m")) return 1e6;
    return 1e3;
  }
  if (/\bmcy\b/i.test(text)) return 1e6;
  return undefined;
}

function inferRowCountScale(label: string): number | undefined {
  if (/\(\s*(?:in\s+)?(?:actuals?|exact|unscaled)\s*\)/i.test(label)) return 1;
  if (/\(\s*(?:in\s+)?billions?\s*(?:of\s+)?(?:tons?|tonnes?|cubic\s+yards?|cu\.?\s*yds?|cy|m3)?\s*\)|\(\s*B\s*\)/i.test(label)) return 1e9;
  if (/\(\s*(?:in\s+)?millions?\s*(?:of\s+)?(?:tons?|tonnes?|cubic\s+yards?|cu\.?\s*yds?|cy|m3)?\s*\)|\(\s*(?:M|MM|Mn|mcy)\s*(?:tons?|tonnes?|cy)?\s*\)/i.test(label)) return 1e6;
  if (/\(\s*(?:in\s+)?(?:thousands?|'?000s?)\s*(?:of\s+)?(?:tons?|tonnes?|cubic\s+yards?|cu\.?\s*yds?|cy|m3)?\s*\)|\(\s*K\s*(?:tons?|tonnes?|cy)?\s*\)/i.test(label)) return 1e3;
  return undefined;
}

type WasteMeasureUnit = "CY" | "METRIC_TON" | "SHORT_TON" | undefined;

function inferMeasureUnit(label: string): WasteMeasureUnit {
  if (/\b(?:cubic\s+yards?|cu\.?\s*yds?|mcy|cy|cubic\s+meters?|m3)\b/i.test(label)) return "CY";
  if (/\b(?:metric\s+tons?|tonnes?|mt)\b/i.test(label)) return "METRIC_TON";
  if (/\b(?:short\s+tons?|tons?)\b/i.test(label)) return "SHORT_TON";
  return undefined;
}

function isPeriodHeader(text: string): boolean {
  const t = text.trim();
  if (!t || t.length > 56) return false;
  if (/^(?:fy\s*)?(?:19|20)\d{2}(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:fy\s*)'?\d{2}(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:q[1-4]|[1-4]q)\s*(?:fy\s*)?'?(?:19|20)?\d{2}(?:\s+ytd)?(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:fy\s*)?'?(?:19|20)?\d{2}[\s-]*(?:q[1-4]|[1-4]q)(?:\s+ytd)?(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:h[12]|[12]h|3m|6m|9m|ytd|ltm|ttm)\s*(?:fy\s*)?'?(?:19|20)?\d{2}(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:fy\s*)?(?:19|20)?\d{2}[\s-]*(?:h[12]|[12]h|3m|6m|9m|ytd|ltm|ttm)(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:ltm|ttm)$/i.test(t)) return true;
  if (
    /^(?:(?:(?:fiscal\s+)?year|twelve\s+months|three\s+months|six\s+months|nine\s+months|quarter)\s+ended\s+)?(?:(?:jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\.?\s+\d{1,2},?\s+(?:19|20)\d{2}|\d{4}-\d{2}-\d{2})$/i.test(
      t,
    )
  ) {
    return true;
  }
  return false;
}

function parseExplicitDateParts(period: string): { y: number; m: number; d: number; ms: number } | null {
  const p = period
    .trim()
    .replace(/^(?:(?:fiscal\s+)?year|twelve\s+months|three\s+months|six\s+months|nine\s+months|quarter)\s+ended\s+/i, "")
    .trim();
  const iso = p.match(/^((?:19|20)\d{2})-(\d{2})-(\d{2})$/);
  if (iso) return { y: Number(iso[1]), m: Number(iso[2]), d: Number(iso[3]), ms: Date.UTC(Number(iso[1]), Number(iso[2]) - 1, Number(iso[3])) };
  const mMap: Record<string, number> = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, sept: 9, oct: 10, nov: 11, dec: 12 };
  const mon = p.match(/^(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\.?\s+(\d{1,2}),?\s+((?:19|20)\d{2})$/i);
  if (mon) {
    const m = mMap[mon[1]!.toLowerCase()] ?? 0;
    if (m > 0) return { y: Number(mon[3]), m, d: Number(mon[2]), ms: Date.UTC(Number(mon[3]), m - 1, Number(mon[2])) };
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
  const dp = parseExplicitDateParts(p);
  if (/^three\s+months\s+ended\b|^quarter\s+ended\b/i.test(p)) {
    return { kind: "Q", year, sub: dp ? Math.ceil(dp.m / 3) : 1, months: 3 };
  }
  if (/^six\s+months\s+ended\b/i.test(p)) return { kind: "M6", year, sub: 2, months: 6 };
  if (/^nine\s+months\s+ended\b/i.test(p)) return { kind: "M9", year, sub: 3, months: 9 };
  if (/^(?:(?:fiscal\s+)?year|twelve\s+months)\s+ended\b/i.test(p)) return { kind: "FY", year, sub: 0, months: 12 };
  if (/(?:^|[\s\-_/]|(?<=\d))9m(?:$|[\s\-_/']|(?=\d))/i.test(p)) return { kind: "M9", year, sub: 3, months: 9 };
  if (/(?:^|[\s\-_/]|(?<=\d))6m(?:$|[\s\-_/']|(?=\d))/i.test(p)) return { kind: "M6", year, sub: 2, months: 6 };
  if (/(?:^|[\s\-_/]|(?<=\d))3m(?:$|[\s\-_/']|(?=\d))/i.test(p)) return { kind: "M3", year, sub: 1, months: 3 };
  if (/(?:^|[\s\-_/]|(?<=\d))ytd(?:$|[\s\-_/']|(?=\d))/i.test(p)) {
    const qYtd = p.match(/(?:q([1-4])|([1-4])q)/i);
    if (qYtd) return { kind: "YTD", year, sub: Number(qYtd[1] ?? qYtd[2]), months: Number(qYtd[1] ?? qYtd[2]) * 3 };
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
  else if (info.kind === "YTD") sub = info.sub > 0 ? info.sub * 300 + 2 : 1190;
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

type WasteKey =
  | "CORE_PRICE_PCT"
  | "INTERNAL_VOLUME_PCT"
  | "ORGANIC_GROWTH_PCT"
  | "ACQUISITIONS_PCT"
  | "COMMODITY_FUEL_PCT"
  | "FX_GROWTH_PCT"
  | "REPORTED_GROWTH_PCT"
  | "LANDFILL_TONS"
  | "TIPPING_FEE"
  | "LANDFILL_REV"
  | "COLLECTION_ROUTES"
  | "REV_PER_ROUTE"
  | "COLLECTION_REV"
  | "TRANSFER_REV"
  | "RECYCLED_TONS"
  | "RECYCLING_PRICE"
  | "RECYCLING_REV"
  | "ENV_SERVICES_REV"
  | "OTHER_WASTE_REV"
  | "TOTAL_REV"
  | "INTERNALIZED_TONS"
  | "TOTAL_COLLECTED_TONS"
  | "INTERNALIZATION_PCT"
  | "REMAINING_AIRSPACE"
  | "AIRSPACE_LIFE_YEARS"
  | "BEG_CLOSURE_LIAB"
  | "CLOSURE_ACCRETION"
  | "CLOSURE_ADDITIONS"
  | "CLOSURE_CASH_SPEND"
  | "END_CLOSURE_LIAB"
  | "OPERATING_COSTS"
  | "GROSS_PROFIT"
  | "GROSS_MARGIN"
  | "ADJ_EBITDA"
  | "EBITDA_MARGIN"
  | "OCF"
  | "CAPEX"
  | "FCF"
  | "FCF_CONVERSION_PCT";

interface ClassifiedWasteRow {
  key: WasteKey;
  priority: number;
  isGeneric?: boolean;
  isSubLine?: boolean;
}

function classifyWasteRow(rawLabel: string, inClosureSection = false): ClassifiedWasteRow | null {
  const l = rawLabel.trim();
  if (!l || l.length > 135) return null;
  if (/\b(?:guidance|consensus|budget|forecast\s+range|target\s+range|note\s+\d|bps\s+ch(?:g|ange)|delta\s+vs)\b/i.test(l)) {
    return null;
  }
  // RT74-07: Reject intercompany / elimination rows from overriding operational revenue/cost rows!
  if (/\b(?:intercompany|eliminations?)\b/i.test(l)) {
    return null;
  }

  const hasPctMarker = /\(\s*%\s*\)|%|\bpct\b|\bpercentage\b|\bbps\b/i.test(l);
  const isTotal = /\b(?:total|consolidated)\b/i.test(l);
  const isAdjusted = /\b(?:adjusted|non[- ]gaap)\b/i.test(l);
  const prio = isAdjusted ? 1 : isTotal ? 3 : 2;
  const hasPerTon = /(?:\/|\bper\s+)(?:ton|tonne|mt|cy|cubic\s+yard)\b/i.test(l);
  const hasPerRoute = /(?:\/|\bper\s+)(?:route|stop|lift|truck)\b/i.test(l);
  const hasMoneyScaleMarker = new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:in\\s+)?(?:trillions?|billions?|millions?|thousands?|'?000s?|tn|bn|mm|mn|[TBMK])|\\bin\\s+(?:trillions?|millions?|billions?|thousands?)\\b`, "i").test(l);

  const lClean = l
    .replace(
      /\(\s*(?:(?:(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\$|CN¥|[$€£¥₹₩]|USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\s*(?:\/(?:ton|tonne|mt|cy|route|lift)|in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)|'?000s?|tn|bn|mm|mn|[TBMK])?|in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)(?:\s+(?:of\s+)?(?:tons?|tonnes?|cubic\s+yards?|cu\.?\s*yds?|cy))?|(?:trillions?|billions?|millions?|thousands?)\s+(?:of\s+)?(?:tons?|tonnes?|cubic\s+yards?|cu\.?\s*yds?|cy)|'?000s?|actuals?|exact|unscaled|%|bps|M|MM|Mn|B|K|mcy|tons?|tonnes?|mt|cy|yrs?|years?)\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();

  // 1. Organic & Reported Revenue Growth Bridge (RT74-07 & RT74-15: Core Price prio 3 > Average Yield prio 2; FX requires % or impact/growth!)
  if (/\b(?:core\s+price(?:\s+growth)?|average\s+yield|collection\s+and\s+disposal\s+yield|price\s+yield)\b/i.test(lClean) && !hasMoneyScaleMarker && !hasPerTon) {
    return { key: "CORE_PRICE_PCT", priority: /\bcore\s+price\b/i.test(lClean) ? 3 : 2 };
  }
  if (/\b(?:internal\s+volume(?:\s+growth)?|solid\s+waste\s+volume(?:\s+growth)?|volume\s+growth)\b/i.test(lClean) && (hasPctMarker || /\bgrowth\b/i.test(lClean)) && !hasMoneyScaleMarker) {
    return { key: "INTERNAL_VOLUME_PCT", priority: prio };
  }
  if (/\b(?:internal\s+(?:revenue\s+)?growth|organic\s+(?:revenue\s+)?growth)\b/i.test(lClean) && !hasMoneyScaleMarker) {
    return { key: "ORGANIC_GROWTH_PCT", priority: prio };
  }
  if (/\b(?:acquisitions?(?:\s*\/\s*divestitures?)?|net\s+acquisitions?|m&a\s+(?:impact|contribution|growth))\b/i.test(lClean) && (hasPctMarker || /\b(?:impact|contribution|growth)\b/i.test(lClean)) && !hasMoneyScaleMarker) {
    return { key: "ACQUISITIONS_PCT", priority: prio };
  }
  if (/\b(?:(?:recycling\s+)?commodity(?:\s*(?:&|and|\/)\s*fuel)?(?:\s+surcharge)?(?:\s+(?:impact|growth))?|fuel\s+surcharge\s+(?:impact|growth))\b/i.test(lClean) && (hasPctMarker || /\b(?:impact|growth)\b/i.test(lClean)) && !hasMoneyScaleMarker && !hasPerTon) {
    return { key: "COMMODITY_FUEL_PCT", priority: prio };
  }
  if (/\b(?:fx|foreign\s+(?:currency|exchange))(?:\s+(?:impact|growth))?\b/i.test(lClean) && (hasPctMarker || /\b(?:impact|growth)\b/i.test(lClean)) && !hasMoneyScaleMarker) {
    return { key: "FX_GROWTH_PCT", priority: prio };
  }
  if (/\b(?:reported\s+(?:revenue\s+)?growth|total\s+revenue\s+growth)\b/i.test(lClean) && !hasMoneyScaleMarker) {
    return { key: "REPORTED_GROWTH_PCT", priority: prio };
  }

  // 2. Landfill Tipping, Airspace & Internalization (RT74-02: accept "Disposal Tons")
  if (/\b(?:(?:waste\s+|landfill\s+)?internalization(?:\s+rate)?)\b/i.test(lClean) && !hasMoneyScaleMarker) {
    return { key: "INTERNALIZATION_PCT", priority: prio };
  }
  if (/\b(?:remaining\s+(?:permitted\s+)?(?:landfill\s+)?(?:airspace\s+)?life|landfill\s+remaining\s+life|airspace\s+life)\b/i.test(lClean) && !hasPctMarker && !hasMoneyScaleMarker) {
    return { key: "AIRSPACE_LIFE_YEARS", priority: prio };
  }
  if (/\b(?:remaining\s+(?:permitted\s+)?(?:landfill\s+)?airspace|permitted\s+landfill\s+capacity|remaining\s+disposal\s+capacity)\b/i.test(lClean) && !hasPctMarker && !/\blife|years?\b/i.test(l)) {
    return { key: "REMAINING_AIRSPACE", priority: prio };
  }
  if (/\b(?:(?:average\s+|avg\.?\s+)?(?:landfill\s+)?tipping\s+fee|disposal\s+price\s+per\s+ton)\b/i.test(lClean) && !hasPctMarker && !hasMoneyScaleMarker) {
    return { key: "TIPPING_FEE", priority: prio };
  }
  if (/\b(?:internalized\s+(?:waste\s+)?(?:tons?|tonnes?|volume)|tons?\s+internalized)\b/i.test(lClean) && !hasPctMarker && !hasPerTon) {
    return { key: "INTERNALIZED_TONS", priority: prio };
  }
  if (/\b(?:total\s+collected\s+(?:waste\s+)?(?:tons?|tonnes?|volume)|collected\s+waste\s+tons?)\b/i.test(lClean) && !hasPctMarker && !hasPerTon) {
    return { key: "TOTAL_COLLECTED_TONS", priority: prio };
  }
  if (/\b(?:(?:landfill\s+)?(?:disposal\s+)?tons?\s+disposed|disposal\s+(?:tons?|tonnes?|volume)|landfill\s+(?:disposal\s+)?(?:tons?|tonnes?|volume)|annual\s+disposal\s+volume)\b/i.test(lClean) && !hasPctMarker && !hasPerTon && !/\b(?:revenue|cost|fee)\b/i.test(l)) {
    return { key: "LANDFILL_TONS", priority: prio };
  }

  // 3. Collection Routes & Recycling Commodities
  if (/\b(?:(?:average\s+|avg\.?\s+)?(?:annualized\s+|annual\s+)?revenue\s+per\s+(?:route|truck|stop|lift)|rev\s*\/\s*(?:route|lift))\b/i.test(l) && !hasPctMarker) {
    return { key: "REV_PER_ROUTE", priority: prio };
  }
  if (/\b(?:(?:active\s+|total\s+)?collection\s+(?:routes?|trucks?)|active\s+routes?)\b/i.test(lClean) && !hasPctMarker && !hasPerRoute && !/\b(?:revenue|cost|expense)\b/i.test(l)) {
    return { key: "COLLECTION_ROUTES", priority: prio };
  }
  if (/\b(?:(?:blended\s+|average\s+|avg\.?\s+)?recycling\s+(?:commodity\s+)?price|blended\s+commodity\s+price)\b/i.test(lClean) && !hasPctMarker && !hasMoneyScaleMarker) {
    return { key: "RECYCLING_PRICE", priority: prio };
  }
  if (/\b(?:recycled\s+(?:tons?|tonnes?|volume)|recycling\s+(?:tons?|tonnes?|volume)\s*(?:processed)?)\b/i.test(lClean) && !hasPctMarker && !hasPerTon && !/\b(?:revenue|price|cost)\b/i.test(l)) {
    return { key: "RECYCLED_TONS", priority: prio };
  }

  // 4. Closure & Post-Closure Environmental Liability Rollforward (RT74-02: standalone post-closure, Balance beg/end of year in closure section, environmental remediation accretion!)
  const closureNoun = "(?:(?:closure(?:\\s*(?:&|and|\\/)\\s*post[- ]?closure)?|post[- ]?closure|capping\\s*(?:&|and)\\s*closure|landfill\\s+remediation|environmental\\s+remediation)(?:\\s+(?:liability|liabilities|reserve|reserves|aro|obligations?))?)";
  if (
    (new RegExp(`\\b(?:beginning|opening|starting)\\s+${closureNoun}\\b`, "i").test(lClean) ||
      (inClosureSection && /\bbalance,?\s+beginning\s+of\s+(?:year|period)\b/i.test(lClean))) &&
    !hasPctMarker
  ) {
    return { key: "BEG_CLOSURE_LIAB", priority: prio };
  }
  if (
    (new RegExp(`\\b(?:ending|closing)\\s+${closureNoun}\\b`, "i").test(lClean) ||
      (inClosureSection && /\bbalance,?\s+end(?:ing)?\s+of\s+(?:year|period)\b/i.test(lClean))) &&
    !hasPctMarker
  ) {
    return { key: "END_CLOSURE_LIAB", priority: prio };
  }
  if (/\b(?:(?:closure|post[- ]?closure|landfill\s+aro|environmental\s+remediation)\s+accretion(?:\s+expense)?|accretion\s+of\s+(?:closure|landfill|environmental)\s+liabilit)\b/i.test(lClean) && !hasPctMarker) {
    return { key: "CLOSURE_ACCRETION", priority: prio };
  }
  if (/\b(?:(?:closure|post[- ]?closure|capping|remediation)(?:\s+liability)?\s+(?:additions?|revisions?|incurred|new\s+obligations?)|new\s+capping\s+(?:additions?|obligations?))\b/i.test(lClean) && !hasPctMarker) {
    return { key: "CLOSURE_ADDITIONS", priority: prio };
  }
  if (/\b(?:(?:closure|post[- ]?closure|capping|remediation)(?:\s+liability)?\s+(?:cash\s+)?(?:expenditures?|spend|payments?|outflows?|settlements?))\b/i.test(lClean) && !hasPctMarker) {
    return { key: "CLOSURE_CASH_SPEND", priority: prio };
  }

  // 5. Revenue Streams (RT74-02: sum Residential/Commercial/Industrial sub-collection lines & Environmental Solutions + Landfill Gas / RNG!)
  if (/\b(?:residential|commercial|industrial|roll[- ]?off)\s+collection\s+revenues?\b/i.test(lClean) && !hasPctMarker && !hasPerRoute && !hasPerTon) {
    return { key: "COLLECTION_REV", priority: 1, isSubLine: true };
  }
  if (/\b(?:(?:total\s+)?(?:solid\s+waste\s+)?collection\s+revenues?)\b/i.test(lClean) && !hasPctMarker && !hasPerRoute && !hasPerTon) {
    return { key: "COLLECTION_REV", priority: isTotal ? 4 : 3 };
  }
  if (/\b(?:(?:landfill\s+gas(?:\s*\/\s*rng)?|renewable\s+natural\s+gas|rng)\s+revenues?)\b/i.test(lClean) && !hasPctMarker && !hasPerTon) {
    return { key: "ENV_SERVICES_REV", priority: 1, isSubLine: true };
  }
  if (/\b(?:landfill\s+(?:disposal\s+)?revenues?|disposal\s+revenues?)\b/i.test(lClean) && !hasPctMarker && !hasPerTon) {
    return { key: "LANDFILL_REV", priority: prio };
  }
  if (/\b(?:transfer(?:\s+station)?\s+revenues?)\b/i.test(lClean) && !hasPctMarker && !hasPerTon) {
    return { key: "TRANSFER_REV", priority: prio };
  }
  if (/\b(?:recycling(?:\s+processing|\s+commodity)?\s+(?:revenues?|sales))\b/i.test(lClean) && !hasPctMarker && !hasPerTon) {
    return { key: "RECYCLING_REV", priority: prio };
  }
  if (/\b(?:(?:environmental(?:\s+(?:services|solutions))?|industrial|hazardous\s+waste|medical\s+waste|renewable\s+energy)\s+(?:services\s+|solutions\s+)?revenues?)\b/i.test(lClean) && !hasPctMarker && !hasPerTon) {
    return { key: "ENV_SERVICES_REV", priority: 2, isSubLine: true };
  }
  if (/\b(?:other\s+(?:waste\s+|solid\s+waste\s+|environmental\s+)?revenues?)\b/i.test(lClean) && !hasPctMarker && !hasPerTon) {
    return { key: "OTHER_WASTE_REV", priority: prio, isGeneric: true };
  }

  // 6. P&L & Cash Flow (RT74-02 & RT74-07: strict Cost of Operations != Operating Expenses; Additions to PP&E; standalone Solid Waste Revenue!)
  if (/\b(?:fcf\s+conversion|free\s+cash\s+flow\s+conversion)\b/i.test(lClean) && !hasMoneyScaleMarker) {
    return { key: "FCF_CONVERSION_PCT", priority: prio, isGeneric: true };
  }
  if (/\b(?:(?:adjusted\s+)?free\s+cash\s+flow|\bfcf\b)\b/i.test(lClean) && !hasPctMarker && !/\b(?:conversion|margin|yield)\b/i.test(l)) {
    return { key: "FCF", priority: isAdjusted ? 3 : prio, isGeneric: true };
  }
  if (/\b(?:(?:net\s+)?cash\s+(?:provided\s+by|from)\s+operating\s+activities|operating\s+cash\s+flow|\bocf\b)\b/i.test(lClean) && !hasPctMarker) {
    return { key: "OCF", priority: prio, isGeneric: true };
  }
  if (/\b(?:capital\s+(?:expenditures?|additions?)|capex|(?:purchases?\s+of|additions?\s+to)\s+property(?:,\s*plant)?\s+and\s+equipment)\b/i.test(lClean) && !hasPctMarker && !/\b(?:%|intensity|ratio)\b/i.test(l)) {
    return { key: "CAPEX", priority: prio, isGeneric: true };
  }
  if (
    (/\b(?:direct\s+operating\s+costs?|cost\s+of\s+(?:operations|revenues?|services))\b/i.test(lClean) || /^operating\s+costs?$/i.test(lClean)) &&
    !hasPctMarker &&
    !hasPerTon &&
    !/\b(?:expenses?|sg&a|selling|general|admin|lease)\b/i.test(l)
  ) {
    return { key: "OPERATING_COSTS", priority: prio, isGeneric: true };
  }
  if (/\b(?:(?:adjusted\s+)?gross\s+(?:profit\s+)?margin)\b/i.test(lClean) && !hasMoneyScaleMarker) {
    return { key: "GROSS_MARGIN", priority: prio, isGeneric: true };
  }
  if (/\b(?:gross\s+profit)\b/i.test(lClean) && !hasPctMarker && !/\bmargin\b/i.test(l)) {
    return { key: "GROSS_PROFIT", priority: prio, isGeneric: true };
  }
  if (/\b(?:(?:adjusted\s+|operating\s+)?ebitda\s+margin)\b/i.test(lClean) && !hasMoneyScaleMarker) {
    return { key: "EBITDA_MARGIN", priority: isAdjusted ? 3 : prio, isGeneric: true };
  }
  if (/\b(?:(?:adjusted\s+|operating\s+)?ebitda)\b/i.test(lClean) && !hasPctMarker && !/\bmargin\b/i.test(l)) {
    return { key: "ADJ_EBITDA", priority: isAdjusted ? 3 : prio, isGeneric: true };
  }
  if (
    (/\b(?:(?:total|consolidated)\s+(?:waste\s+|solid\s+waste\s+|environmental\s+|operating\s+|net\s+)?revenues?|solid\s+waste\s+revenues?|net\s+revenues?|total\s+revenues?)\b/i.test(lClean) || /^revenues?$/i.test(lClean)) &&
    !hasPctMarker &&
    !hasPerTon &&
    !hasPerRoute &&
    !/\b(?:cost(?:\s+of)?|margin|ratio|growth|per\s+(?:ton|route)|collection|landfill|transfer|recycling)\b/i.test(l)
  ) {
    return { key: "TOTAL_REV", priority: /^revenues?$/i.test(lClean) ? 1 : isTotal ? 3 : 2, isGeneric: true };
  }

  return null;
}

const PCT_KEYS = new Set<WasteKey>([
  "CORE_PRICE_PCT",
  "INTERNAL_VOLUME_PCT",
  "ORGANIC_GROWTH_PCT",
  "ACQUISITIONS_PCT",
  "COMMODITY_FUEL_PCT",
  "FX_GROWTH_PCT",
  "REPORTED_GROWTH_PCT",
  "INTERNALIZATION_PCT",
  "GROSS_MARGIN",
  "EBITDA_MARGIN",
  "FCF_CONVERSION_PCT",
]);
const MONEY_KEYS = new Set<WasteKey>([
  "LANDFILL_REV",
  "COLLECTION_REV",
  "TRANSFER_REV",
  "RECYCLING_REV",
  "ENV_SERVICES_REV",
  "OTHER_WASTE_REV",
  "TOTAL_REV",
  "BEG_CLOSURE_LIAB",
  "CLOSURE_ACCRETION",
  "CLOSURE_ADDITIONS",
  "CLOSURE_CASH_SPEND",
  "END_CLOSURE_LIAB",
  "OPERATING_COSTS",
  "GROSS_PROFIT",
  "ADJ_EBITDA",
  "OCF",
  "CAPEX",
  "FCF",
]);
const UNIT_MONEY_KEYS = new Set<WasteKey>(["TIPPING_FEE", "REV_PER_ROUTE", "RECYCLING_PRICE"]);
const VOLUME_KEYS = new Set<WasteKey>([
  "LANDFILL_TONS",
  "COLLECTION_ROUTES",
  "RECYCLED_TONS",
  "INTERNALIZED_TONS",
  "TOTAL_COLLECTED_TONS",
  "REMAINING_AIRSPACE",
]);
const SCALAR_KEYS = new Set<WasteKey>(["AIRSPACE_LIFE_YEARS"]);

// RT74-03: Core solid-waste/recycling operational keys (excludes generic corporate environmental remediation ARO!)
const CORE_WASTE_OPS_KEYS = new Set<WasteKey>([
  "CORE_PRICE_PCT",
  "LANDFILL_TONS",
  "TIPPING_FEE",
  "LANDFILL_REV",
  "COLLECTION_ROUTES",
  "REV_PER_ROUTE",
  "COLLECTION_REV",
  "TRANSFER_REV",
  "RECYCLED_TONS",
  "RECYCLING_PRICE",
  "RECYCLING_REV",
  "ENV_SERVICES_REV",
  "INTERNALIZED_TONS",
  "TOTAL_COLLECTED_TONS",
  "INTERNALIZATION_PCT",
  "REMAINING_AIRSPACE",
  "AIRSPACE_LIFE_YEARS",
]);

interface ExtractedRow {
  row: number;
  label: string;
  classified: ClassifiedWasteRow;
  sectionMoneyScale: number;
  sectionVolScale: number;
  sectionCcy: string;
}

function getRowString(sheet: XlsxSheetModel, row: number, col: number): string {
  const cell = sheet.cells.get(`${colToLetter(col)}${row}`);
  const v = cellEffectiveValue(cell);
  if (v === undefined || v === null) return "";
  return String(v).trim();
}

function isNonWasteSheet(sheetName: string, bannerText: string, rows: ExtractedRow[], numericDataLabels = ""): boolean {
  const coreWasteKeys = new Set(rows.filter((r) => !r.classified.isGeneric && CORE_WASTE_OPS_KEYS.has(r.classified.key)).map((r) => r.classified.key));
  const hasCoreWaste = coreWasteKeys.size > 0;
  const hasLandfillClosureRow = rows.some(
    (r) =>
      (r.classified.key === "BEG_CLOSURE_LIAB" || r.classified.key === "END_CLOSURE_LIAB") &&
      /\b(?:closure|post[- ]?closure|capping|landfill)\b/i.test(r.label),
  );
  const combined = `${sheetName} ${bannerText}`;
  const allDataText = `${combined} ${numericDataLabels}`;
  const hasExplicitWasteIssuer =
    /\b(?:waste\s+management|solid\s+waste|republic\s+services|waste\s+connections|gfl\s+environmental|clean\s+harbors|stericycle|veolia|casella)\b/i.test(
      combined,
    );
  // RT74-03: Strict unconditional non-waste sector markers (Mining, Airlines, Banks, Consulting, Oil/Gas, Utilities, CPG, SaaS, etc.)
  const isStrictOtherSector =
    /\b(?:trade\s+promotions?|brand\s+a&p|crush\s+margin|crop\s+yield|stumpage|billable\s+hours?|consultant\s+utilization|realized\s+bill\s+rate|crack\s+spread|mbpd\b|tonnes?\s+milled|aisc\b|tailings\b|arr\b|mrr\b|ndr\b|saas\b|gmv\b|mapcs?\b|take\s+rate|tpv\b|interchange\s+fees?|ecpm\b|cet1\b|basel\s*iii|net\s+interest\s+margin|tier\s*1\s+capital|loan\s+loss|reit\b|asm\b|prasm\b|casm\b|rasm\b|load\s+factor|rpm\b|medical\s+loss\s+ratio|licensed\s+beds?|darts\b|revpar\b|table\s+games?\s+drop|albd\b|wafer\s+asp|fleet\s+oec|funded\s+backlog|upstream\b|coal\s+ash|(?<!fleet\s+)(?<!capacity\s+)utilization\b)\b/i.test(
      allDataText,
    );
  if (isStrictOtherSector) return true;
  // RT74-03: Credit/utility overlap terms (`FFO`, `Rate Base`, `AUM`) only reject when sheet lacks >=2 core solid-waste operational keys!
  const isSoftOverlapOtherSector = /\b(?:ffo\b|rate\s+base|aum\b)\b/i.test(allDataText);
  if (isSoftOverlapOtherSector && coreWasteKeys.size < 2) return true;
  // RT74-03: Require actual waste operational metrics (or explicit waste issuer + landfill closure schedule) — NEVER accept generic P&L/CF just for mentioning "recycling"/"landfill"!
  if (!hasCoreWaste && !(hasExplicitWasteIssuer && hasLandfillClosureRow)) return true;
  return false;
}

export function runWasteEnvAudit(
  input: {
    pdfModel?: PdfExtractionResult;
    xlsxModel?: XlsxWorkbookModel;
  },
  opts?: WasteAuditOptions,
): WasteAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "Workbook";
  const warnings: string[] = [];
  const checks: WasteAuditCheck[] = [];
  const schedule: WastePeriodSchedule[] = [];
  let checkSeq = 0;

  const addWarning = (w: string) => {
    if (!warnings.includes(w)) warnings.push(w);
  };

  if (!input.xlsxModel) {
    addWarning("Waste Management, Environmental Services & Circular Recycling audit requires an .xlsx, .csv, or .tsv workbook.");
    return {
      sourceName,
      currency: opts?.currency ? opts.currency.trim().toUpperCase() : "USD",
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: {
        standardLabel: "Institutional Waste Management, Environmental Services & Circular Recycling Economics",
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

    let bannerText = sheet.name;
    let sheetCcy: string | undefined = userCcy;
    let sheetMoneyScale: number | undefined;
    let sheetVolScale: number | undefined;

    for (let r = 1; r < headerRow; r++) {
      for (let c = 1; c <= Math.min(sheet.colCount, 10); c++) {
        const txt = getRowString(sheet, r, c);
        if (!txt) continue;
        bannerText += " " + txt;
        if (!sheetCcy) sheetCcy = inferCurrencyFromText(txt);
        if (sheetVolScale === undefined) sheetVolScale = inferVolumeScaleFromText(txt);
        if (sheetMoneyScale === undefined) sheetMoneyScale = inferMoneyScaleFromText(stripNonMoneyScaleClauses(txt));
      }
    }
    if (headerLabelText) {
      bannerText += " " + headerLabelText;
      if (!sheetCcy) sheetCcy = inferCurrencyFromText(headerLabelText);
      if (sheetVolScale === undefined) sheetVolScale = inferVolumeScaleFromText(headerLabelText);
      if (sheetMoneyScale === undefined) sheetMoneyScale = inferMoneyScaleFromText(stripNonMoneyScaleClauses(headerLabelText));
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
    const baseMoneyScale = sheetMoneyScale ?? 1;
    const baseVolScale = sheetVolScale ?? 1;

    const extractedRows: ExtractedRow[] = [];
    const numericDataLabels: string[] = [];
    let curMoneyScale = baseMoneyScale;
    let curVolScale = baseVolScale;
    let curSectionCcy = resolvedSheetCcy;
    let inClosureSection = false;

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
        // RT74-02 & RT74-09: Track closure section headers + allow currency-less "(in millions)" section headers!
        inClosureSection = /\b(?:closure|post[- ]?closure|capping|landfill\s+aro)\b/i.test(label);
        const subVol = inferVolumeScaleFromText(label);
        const hasExplicitScaleClause =
          new RegExp(CCY_TOK, "i").test(label) ||
          /\(\s*(?:in\s+)?(?:trillions?|billions?|millions?|thousands?|actuals?|exact|unscaled)\s*\)/i.test(label);
        const subMoney = hasExplicitScaleClause ? inferMoneyScaleFromText(stripNonMoneyScaleClauses(label)) : undefined;
        const isStructuralCcy = new RegExp(`\\([^)]*${CCY_TOK}[^)]*\\)|\\bin\\s+(?:USD|EUR|GBP|CHF|CAD|AUD)\\b`, "i").test(label);
        const subCcy = isStructuralCcy ? inferCurrencyFromText(label) : undefined;
        if (subVol !== undefined) curVolScale = subVol;
        if (subMoney !== undefined) curMoneyScale = subMoney;
        if (!userCcy && subCcy) curSectionCcy = subCcy;
        continue;
      }

      numericDataLabels.push(label);
      const classified = classifyWasteRow(label, inClosureSection);
      if (!classified) continue;

      extractedRows.push({
        row: r,
        label,
        classified,
        sectionMoneyScale: curMoneyScale,
        sectionVolScale: curVolScale,
        sectionCcy: curSectionCcy,
      });
    }

    if (isNonWasteSheet(sheet.name, bannerText, extractedRows, numericDataLabels.join(" "))) continue;

    const sectionCcys = new Set(extractedRows.map((er) => er.sectionCcy).filter(Boolean));
    let finalSheetCcy = sectionCcys.size === 1 ? [...sectionCcys][0]! : resolvedSheetCcy;
    if (!sheetCcy && sectionCcys.size <= 1) {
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

    if (!currencyDetected && (sheetCcy || finalSheetCcy !== "USD")) {
      workbookCurrency = finalSheetCcy;
      currencyDetected = true;
    }

    // RT74-01: Domain-aware whole-percent voting across bounded margins & growth bridges — never mix decimal/whole units within a bridge!
    const BOUNDED_MARGIN_KEYS = new Set<WasteKey>(["GROSS_MARGIN", "EBITDA_MARGIN", "INTERNALIZATION_PCT", "FCF_CONVERSION_PCT"]);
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
        if (BOUNDED_MARGIN_KEYS.has(er.classified.key)) {
          const maxWhole = er.classified.key === "FCF_CONVERSION_PCT" ? 300 : 100;
          if (av >= 5.0 && av <= maxWhole) sheetWholePctVotes += 4;
          else if (av > 0 && av <= 1.2) sheetDecPctVotes += 4;
        } else {
          // Growth-bridge components: |v| in [1.5, 100] is unmistakably whole-% (never 150%+ solid-waste price/volume!),
          // |v| in (0, 0.50] casts decimal vote, and (0.50, 1.5) stays neutral so 1.0% M&A/Volume never votes decimal!
          if (av >= 1.5 && av <= 100) sheetWholePctVotes += 3;
          else if (av > 0 && av <= 0.50) sheetDecPctVotes += 2;
        }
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

    const priorEndClosureBySeries = new Map<string, { period: string; pInfo: PeriodKindInfo; val: number; ref: WasteCellRef; scale: number; ccy: string }>();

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
        else if (sortedPeriodCols.length === 1 && dp.m !== 12) {
          addWarning(`Single-column explicit date header "${pc.label}" on sheet "${sheet.name}" defaulted to annual (12 months); prefix with "Three Months Ended" or "Q1..Q4" for interim annualization.`);
        }
      }

      interface ValEntry {
        value: number;
        ref: WasteCellRef;
        refs: WasteCellRef[];
        priority: number;
        scale: number;
        sectionMoneyScale: number;
        ccy: string;
        measureUnit?: WasteMeasureUnit;
        isSubLine?: boolean;
      }

      const vals = new Map<WasteKey, ValEntry>();
      const errKeys = new Map<WasteKey, { code: string; ref: WasteCellRef }>();

      for (const er of extractedRows) {
        const addr = `${colToLetter(pc.col)}${er.row}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const ref: WasteCellRef = { sheet: sheet.name, address: addr, label: er.label };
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
        } else if (VOLUME_KEYS.has(key)) {
          if (parsed.inlineScale === undefined) {
            const rowScale = inferRowCountScale(er.label) ?? inferVolumeScaleFromText(er.label);
            usedScale = rowScale ?? (key === "COLLECTION_ROUTES" ? 1 : er.sectionVolScale);
            v = v * usedScale;
          } else {
            usedScale = parsed.inlineScale;
          }
        } else if (UNIT_MONEY_KEYS.has(key)) {
          if (key === "REV_PER_ROUTE" && parsed.inlineScale === undefined) {
            const rowScale = inferMoneyScaleFromText(er.label);
            usedScale = rowScale ?? 1;
            v = v * usedScale;
          } else {
            usedScale = parsed.inlineScale ?? 1;
          }
        } else if (SCALAR_KEYS.has(key)) {
          usedScale = 1;
        }

        const rowLabelCcy = inferCurrencyFromText(er.label);
        const entryCcy = userCcy ?? parsed.currency ?? rowLabelCcy ?? er.sectionCcy;
        const measureUnit = inferMeasureUnit(er.label);
        const existing = vals.get(key);
        // RT74-02: Sum distinct sub-collection lines (Residential + Commercial + Industrial) and distinct Env Solutions + Landfill Gas/RNG lines when no higher-priority Total row exists!
        if (existing && existing.isSubLine && er.classified.isSubLine && existing.ccy === entryCcy) {
          existing.value += v;
          existing.refs.push(ref);
          existing.scale = Math.max(existing.scale, usedScale);
        } else if (!existing || er.classified.priority > existing.priority) {
          vals.set(key, {
            value: v,
            ref,
            refs: [ref],
            priority: er.classified.priority,
            scale: usedScale,
            sectionMoneyScale: er.sectionMoneyScale,
            ccy: entryCcy,
            measureUnit,
            isSubLine: er.classified.isSubLine,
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
        unit: WasteCheckUnit,
        status: WasteCheckStatus,
        detail: string,
        refs: WasteCellRef[],
        variance?: number,
      ) => {
        checkSeq++;
        checks.push({
          id: `WASTE-${checkSeq}`,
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

      for (const [k, ek] of errKeys) {
        pushCheck(
          `WASTE_ERR_${k}`,
          `Formula Error in ${k} (${pc.label})`,
          "Finite numeric value",
          ek.code,
          "CURRENCY",
          "FAIL",
          `Cell ${ek.ref.sheet}!${ek.ref.address} (${ek.ref.label ?? k}) evaluated to spreadsheet error ${ek.code}.`,
          [ek.ref],
        );
      }

      const corePriceE = vals.get("CORE_PRICE_PCT");
      const intVolE = vals.get("INTERNAL_VOLUME_PCT");
      const orgGrE = vals.get("ORGANIC_GROWTH_PCT");
      const acqPctE = vals.get("ACQUISITIONS_PCT");
      const commFuelE = vals.get("COMMODITY_FUEL_PCT");
      const fxGrE = vals.get("FX_GROWTH_PCT");
      const repGrE = vals.get("REPORTED_GROWTH_PCT");
      const lfTonsE = vals.get("LANDFILL_TONS");
      const tipFeeE = vals.get("TIPPING_FEE");
      const lfRevE = vals.get("LANDFILL_REV");
      const routesE = vals.get("COLLECTION_ROUTES");
      const revRouteE = vals.get("REV_PER_ROUTE");
      const collRevE = vals.get("COLLECTION_REV");
      const transRevE = vals.get("TRANSFER_REV");
      const recTonsE = vals.get("RECYCLED_TONS");
      const recPriceE = vals.get("RECYCLING_PRICE");
      const recRevE = vals.get("RECYCLING_REV");
      const envRevE = vals.get("ENV_SERVICES_REV");
      const othRevE = vals.get("OTHER_WASTE_REV");
      const totRevE = vals.get("TOTAL_REV");
      const intTonsE = vals.get("INTERNALIZED_TONS");
      const totCollTonsE = vals.get("TOTAL_COLLECTED_TONS");
      const intPctE = vals.get("INTERNALIZATION_PCT");
      const remAirE = vals.get("REMAINING_AIRSPACE");
      const airYrsE = vals.get("AIRSPACE_LIFE_YEARS");
      const begClosE = vals.get("BEG_CLOSURE_LIAB");
      const accrClosE = vals.get("CLOSURE_ACCRETION");
      const addClosE = vals.get("CLOSURE_ADDITIONS");
      const spendClosE = vals.get("CLOSURE_CASH_SPEND");
      const endClosE = vals.get("END_CLOSURE_LIAB");
      const opCostE = vals.get("OPERATING_COSTS");
      const gpE = vals.get("GROSS_PROFIT");
      const gmE = vals.get("GROSS_MARGIN");
      const ebitdaE = vals.get("ADJ_EBITDA");
      const ebitdaMgnE = vals.get("EBITDA_MARGIN");
      const ocfE = vals.get("OCF");
      const capexE = vals.get("CAPEX");
      const fcfE = vals.get("FCF");
      const fcfConvE = vals.get("FCF_CONVERSION_PCT");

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

      // Domain guards (RT74-06 complete!)
      let lfTonsInv = false;
      let tipFeeInv = false;
      let routesInv = false;
      let revRouteInv = false;
      let recTonsInv = false;
      let intTonsInv = false;
      let totCollTonsInv = false;
      let intPctInv = false;
      let remAirInv = false;
      let airYrsInv = false;
      let begClosInv = false;
      let accrClosInv = false;
      let endClosInv = false;
      let totRevInv = false;
      let gmInv = false;
      let ebitdaMgnInv = false;

      // RT74-05: Reusable cross-currency consistency helper across ALL proofs!
      const hasCurrencyMismatch = (contextLabel: string, unit: WasteCheckUnit, entries: ValEntry[]): boolean => {
        if (userCcy) return false;
        const ccys = [...new Set(entries.map((e) => e.ccy).filter(Boolean))];
        if (ccys.length > 1) {
          pushCheck(
            "WASTE_CURRENCY_MISMATCH",
            `Cross-Currency Mismatch in ${contextLabel} (${pc.label})`,
            ccys[0]!,
            ccys.join(" vs "),
            unit,
            "FAIL",
            `${contextLabel} mixes incompatible currencies (${ccys.join(", ")}); convert to a single reporting currency before reconciling.`,
            entries.flatMap((e) => e.refs),
          );
          return true;
        }
        return false;
      };

      if (lfTonsE && lfTonsE.value < 0) {
        lfTonsInv = true;
        pushCheck("WASTE_LF_TONS_DOMAIN_ERR", `Negative Landfill Tons Disposed (${pc.label})`, ">= 0", lfTonsE.value, "VOLUME", "FAIL", `Landfill Tons (${formatVol(lfTonsE.value)}) cannot be negative.`, [lfTonsE.ref]);
      }
      if (tipFeeE && tipFeeE.value < 0) {
        tipFeeInv = true;
        pushCheck("WASTE_TIP_FEE_DOMAIN_ERR", `Negative Tipping Fee (${pc.label})`, ">= 0", tipFeeE.value, "UNIT_MONEY", "FAIL", `Tipping Fee (${formatWasteUnitMoney(tipFeeE.value, tipFeeE.ccy)}/ton) cannot be negative.`, [tipFeeE.ref]);
      }
      if (routesE && routesE.value < 0) {
        routesInv = true;
        pushCheck("WASTE_ROUTES_DOMAIN_ERR", `Negative Collection Routes (${pc.label})`, ">= 0", routesE.value, "VOLUME", "FAIL", `Collection Routes (${formatVol(routesE.value)}) cannot be negative.`, [routesE.ref]);
      }
      if (revRouteE && revRouteE.value < 0) {
        revRouteInv = true;
        pushCheck("WASTE_REV_ROUTE_DOMAIN_ERR", `Negative Revenue per Route (${pc.label})`, ">= 0", revRouteE.value, "UNIT_MONEY", "FAIL", `Revenue per Route (${formatWasteMoney(revRouteE.value, revRouteE.ccy)}) cannot be negative.`, [revRouteE.ref]);
      }
      if (recTonsE && recTonsE.value < 0) {
        recTonsInv = true;
        pushCheck("WASTE_REC_TONS_DOMAIN_ERR", `Negative Recycled Tons (${pc.label})`, ">= 0", recTonsE.value, "VOLUME", "FAIL", `Recycled Tons (${formatVol(recTonsE.value)}) cannot be negative.`, [recTonsE.ref]);
      }
      if (recPriceE && recPriceE.value < 0) {
        pushCheck("WASTE_REC_PRICE_WATCH", `Negative Blended Recycling Commodity Price (${pc.label})`, ">= 0", recPriceE.value, "UNIT_MONEY", "WARNING", `Blended Recycling Commodity Price (${formatWasteUnitMoney(recPriceE.value, recPriceE.ccy)}/ton) is negative — verify net MRF processing fees vs commodity revenue.`, [recPriceE.ref]);
      }
      if (intTonsE && intTonsE.value < 0) {
        intTonsInv = true;
        pushCheck("WASTE_INT_TONS_DOMAIN_ERR", `Negative Internalized Tons (${pc.label})`, ">= 0", intTonsE.value, "VOLUME", "FAIL", `Internalized Tons (${formatVol(intTonsE.value)}) cannot be negative.`, [intTonsE.ref]);
      }
      if (totCollTonsE && totCollTonsE.value <= 0) {
        totCollTonsInv = true;
        pushCheck("WASTE_COLL_TONS_DOMAIN_ERR", `Non-Positive Total Collected Tons (${pc.label})`, "> 0", totCollTonsE.value, "VOLUME", "FAIL", `Total Collected Tons (${formatVol(totCollTonsE.value)}) must be positive.`, [totCollTonsE.ref]);
      }
      if (intTonsE && !intTonsInv && totCollTonsE && !totCollTonsInv && intTonsE.value > totCollTonsE.value) {
        intTonsInv = true;
        pushCheck("WASTE_INT_EXCEEDS_COLL_ERR", `Internalized Tons Exceed Collected Tons (${pc.label})`, `<= ${formatVol(totCollTonsE.value)}`, intTonsE.value, "VOLUME", "FAIL", `Internalized Tons (${formatVol(intTonsE.value)}) exceed Total Collected Tons (${formatVol(totCollTonsE.value)}), implying >100% internalization.`, [intTonsE.ref, totCollTonsE.ref]);
      }
      if (intPctE && (intPctE.value < 0 || intPctE.value > 1.0)) {
        intPctInv = true;
        pushCheck("WASTE_INTERNALIZATION_DOMAIN_ERR", `Internalization Rate Out of Bounds (${pc.label})`, "0.00% .. 100.00%", intPctE.value, "PERCENT", "FAIL", `Internalization Rate (${(intPctE.value * 100).toFixed(2)}%) is outside [0%, 100%].`, [intPctE.ref]);
      }
      if (remAirE && remAirE.value < 0) {
        remAirInv = true;
        pushCheck("WASTE_AIRSPACE_DOMAIN_ERR", `Negative Remaining Airspace (${pc.label})`, ">= 0", remAirE.value, "VOLUME", "FAIL", `Remaining Airspace (${formatVol(remAirE.value)}) cannot be negative.`, [remAirE.ref]);
      }
      if (airYrsE && airYrsE.value < 0) {
        airYrsInv = true;
        pushCheck("WASTE_AIRSPACE_YRS_DOMAIN_ERR", `Negative Landfill Remaining Life (${pc.label})`, ">= 0", airYrsE.value, "YEARS", "FAIL", `Remaining Landfill Life (${airYrsE.value.toFixed(1)} yrs) cannot be negative.`, [airYrsE.ref]);
      }
      if (begClosE && begClosE.value < 0) {
        begClosInv = true;
        pushCheck("WASTE_BEG_CLOS_DOMAIN_ERR", `Negative Beginning Closure Liability (${pc.label})`, ">= 0", begClosE.value, "CURRENCY", "FAIL", `Beginning Closure Liability (${formatWasteMoney(begClosE.value, begClosE.ccy)}) cannot be negative.`, [begClosE.ref]);
      }
      if (accrClosE && accrClosE.value < 0) {
        accrClosInv = true;
        pushCheck("WASTE_CLOS_ACCRETION_DOMAIN_ERR", `Negative Closure Accretion Expense (${pc.label})`, ">= 0", accrClosE.value, "CURRENCY", "FAIL", `Closure Accretion Expense (${formatWasteMoney(accrClosE.value, accrClosE.ccy)}) must be non-negative (time-value unwinding of ARO liability).`, [accrClosE.ref]);
      }
      if (endClosE && endClosE.value < 0) {
        endClosInv = true;
        pushCheck("WASTE_END_CLOS_DOMAIN_ERR", `Negative Ending Closure Liability (${pc.label})`, ">= 0", endClosE.value, "CURRENCY", "FAIL", `Ending Closure Liability (${formatWasteMoney(endClosE.value, endClosE.ccy)}) cannot be negative.`, [endClosE.ref]);
      }
      if (totRevE && totRevE.value < 0) {
        totRevInv = true;
        pushCheck("WASTE_REV_DOMAIN_ERR", `Negative Total Revenue (${pc.label})`, ">= 0", totRevE.value, "CURRENCY", "FAIL", `Total Revenue (${formatWasteMoney(totRevE.value, totRevE.ccy)}) cannot be negative.`, [totRevE.ref]);
      }
      if (gmE && gmE.value > 1.0) {
        gmInv = true;
        pushCheck("WASTE_GM_DOMAIN_ERR", `Gross Margin Exceeds 100% (${pc.label})`, "<= 100.00%", gmE.value, "PERCENT", "FAIL", `Gross Margin (${(gmE.value * 100).toFixed(2)}%) cannot exceed 100%.`, [gmE.ref]);
      }
      if (ebitdaMgnE && ebitdaMgnE.value > 1.0) {
        ebitdaMgnInv = true;
        pushCheck("WASTE_EBITDA_MGN_DOMAIN_ERR", `Adjusted EBITDA Margin Exceeds 100% (${pc.label})`, "<= 100.00%", ebitdaMgnE.value, "PERCENT", "FAIL", `EBITDA Margin (${(ebitdaMgnE.value * 100).toFixed(2)}%) cannot exceed 100%.`, [ebitdaMgnE.ref]);
      } else if (!ebitdaMgnE && ebitdaE && totRevE && !totRevInv && totRevE.value > 0 && ebitdaE.value / totRevE.value > 1.0) {
        ebitdaMgnInv = true;
        pushCheck("WASTE_EBITDA_MGN_DOMAIN_ERR", `Implied Adjusted EBITDA Margin Exceeds 100% (${pc.label})`, "<= 100.00%", ebitdaE.value / totRevE.value, "PERCENT", "FAIL", `Implied EBITDA Margin (${((ebitdaE.value / totRevE.value) * 100).toFixed(2)}%) exceeds 100%.`, [ebitdaE.ref, totRevE.ref]);
      }

      // 1. Organic Revenue Growth Bridge: Core Price + Internal Volume = Organic Growth
      if (corePriceE && intVolE && orgGrE) {
        const expOrg = corePriceE.value + intVolE.value;
        const diff = orgGrE.value - expOrg;
        pushCheck(
          "WASTE_ORGANIC_GROWTH_PROOF",
          `Solid Waste Organic Growth (Core Price + Volume) Proof (${pc.label})`,
          expOrg,
          orgGrE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Core Price (${(corePriceE.value * 100).toFixed(2)}%) + Volume (${(intVolE.value * 100).toFixed(2)}%) = ${(expOrg * 100).toFixed(2)}% vs reported Organic Growth ${(orgGrE.value * 100).toFixed(2)}%.`,
          [corePriceE.ref, intVolE.ref, orgGrE.ref],
          diff,
        );
      }

      // 2. Reported Revenue Growth Bridge: Organic + M&A + Commodity/Fuel + FX = Reported Growth
      const baseOrgForRep = orgGrE ? orgGrE.value : corePriceE && intVolE ? corePriceE.value + intVolE.value : undefined;
      if (baseOrgForRep !== undefined && repGrE && (acqPctE || commFuelE || fxGrE)) {
        const expRep = baseOrgForRep + (acqPctE?.value ?? 0) + (commFuelE?.value ?? 0) + (fxGrE?.value ?? 0);
        const diff = repGrE.value - expRep;
        const refs: WasteCellRef[] = [];
        if (orgGrE) refs.push(orgGrE.ref);
        else {
          refs.push(corePriceE!.ref, intVolE!.ref);
        }
        if (acqPctE) refs.push(acqPctE.ref);
        if (commFuelE) refs.push(commFuelE.ref);
        if (fxGrE) refs.push(fxGrE.ref);
        refs.push(repGrE.ref);
        pushCheck(
          "WASTE_REPORTED_GROWTH_PROOF",
          `Reported Revenue Growth Bridge Proof (${pc.label})`,
          expRep,
          repGrE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Organic (${(baseOrgForRep * 100).toFixed(2)}%) + M&A/Commodity/FX = ${(expRep * 100).toFixed(2)}% vs reported ${(repGrE.value * 100).toFixed(2)}%.`,
          refs,
          diff,
        );
      }

      // 3. Landfill Tipping Revenue Proof: Tons Disposed × Tipping Fee = Landfill Revenue
      if (lfTonsE && !lfTonsInv && tipFeeE && !tipFeeInv && lfRevE) {
        if (lfTonsE.measureUnit && tipFeeE.measureUnit && lfTonsE.measureUnit !== tipFeeE.measureUnit) {
          pushCheck("WASTE_UNIT_MISMATCH", `Landfill Volume vs Tipping Fee Unit Mismatch (${pc.label})`, lfTonsE.measureUnit, tipFeeE.measureUnit, "VOLUME", "WARNING", `Landfill volume uses ${lfTonsE.measureUnit} while Tipping Fee uses ${tipFeeE.measureUnit}; align units before multiplying.`, [lfTonsE.ref, tipFeeE.ref]);
        } else if (!hasCurrencyMismatch("Landfill Tipping Revenue", "CURRENCY", [tipFeeE, lfRevE])) {
          const expLf = lfTonsE.value * tipFeeE.value;
          const diff = lfRevE.value - expLf;
          const tol =
            userMat !== undefined
              ? Math.max(userMat, 1e-6)
              : Math.max(localMoneyTol(lfRevE), 0.005 * Math.max(Math.abs(expLf), Math.abs(lfRevE.value)));
          pushCheck(
            "WASTE_LANDFILL_REV_PROOF",
            `Landfill Tipping Revenue (Tons × Tipping Fee) Proof (${pc.label})`,
            expLf,
            lfRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Landfill Tons (${formatVol(lfTonsE.value)}) × Tipping Fee (${formatWasteUnitMoney(tipFeeE.value, lfRevE.ccy)}/ton) = ${formatWasteMoney(expLf, lfRevE.ccy)} vs reported ${formatWasteMoney(lfRevE.value, lfRevE.ccy)}.`,
            [lfTonsE.ref, tipFeeE.ref, lfRevE.ref],
            diff,
          );
        }
      }

      // 4. Collection Route Productivity Proof: Routes × Rev/Route = Collection Revenue (RT74-09 scaled sheet & RT74-10 interim annualization!)
      let effRevPerRoute = revRouteE?.value;
      if (routesE && !routesInv && revRouteE && !revRouteInv && collRevE) {
        if (!hasCurrencyMismatch("Collection Route Productivity", "CURRENCY", [revRouteE, collRevE])) {
          let rprVal = revRouteE.value;
          const tol =
            userMat !== undefined
              ? Math.max(userMat, 1e-6)
              : Math.max(localMoneyTol(collRevE), 0.005 * Math.max(Math.abs(routesE.value * rprVal), Math.abs(collRevE.value)));
          // RT74-09: If unlabeled Rev/Route (`scale === 1`) inside a scaled section/sheet matches when scaled, infer section/sheet scale!
          if (revRouteE.scale === 1 && Math.abs(collRevE.value - routesE.value * rprVal) > tol) {
            const candidateScales = [...new Set([revRouteE.sectionMoneyScale, baseMoneyScale, periodMaxMoneyScale].filter((s) => s > 1))];
            for (const candS of candidateScales) {
              const scaledRpr = rprVal * candS;
              const scaledTol =
                userMat !== undefined
                  ? Math.max(userMat, 1e-6)
                  : Math.max(localMoneyTol(collRevE), 0.005 * Math.max(Math.abs(routesE.value * scaledRpr), Math.abs(collRevE.value)));
              if (
                Math.abs(collRevE.value - routesE.value * scaledRpr) <= scaledTol ||
                (pInfo.months < 12 && Math.abs(collRevE.value - routesE.value * scaledRpr * (pInfo.months / 12)) <= scaledTol)
              ) {
                rprVal = scaledRpr;
                effRevPerRoute = scaledRpr;
                break;
              }
            }
          }
          const rawExpCol = routesE.value * rprVal;
          const proratedExpCol = pInfo.months < 12 ? rawExpCol * (pInfo.months / 12) : rawExpCol;
          const isExplicitAnn = /\b(?:annualized|annual)\b|\/\s*yr\b|\bper\s+year\b/i.test(revRouteE.ref.label ?? "");
          const useProrated =
            pInfo.months < 12 && (isExplicitAnn || Math.abs(collRevE.value - proratedExpCol) < Math.abs(collRevE.value - rawExpCol));
          const expCol = useProrated ? proratedExpCol : rawExpCol;
          const diff = collRevE.value - expCol;
          const finalTol =
            userMat !== undefined
              ? Math.max(userMat, 1e-6)
              : Math.max(localMoneyTol(collRevE), 0.005 * Math.max(Math.abs(expCol), Math.abs(collRevE.value)));
          pushCheck(
            "WASTE_ROUTE_REV_PROOF",
            `Collection Route Productivity (Routes × Rev/Route) Proof (${pc.label})`,
            expCol,
            collRevE.value,
            "CURRENCY",
            Math.abs(diff) <= finalTol ? "PASS" : "FAIL",
            `Routes (${formatVol(routesE.value)}) × Rev/Route (${formatWasteMoney(rprVal, collRevE.ccy)})${useProrated ? ` × ${pInfo.months}/12` : ""} = ${formatWasteMoney(expCol, collRevE.ccy)} vs reported ${formatWasteMoney(collRevE.value, collRevE.ccy)}.`,
            [routesE.ref, revRouteE.ref, ...collRevE.refs],
            diff,
          );
        }
      }

      // 5. Recycling Commodity Revenue Proof: Recycled Tons × Blended Price = Recycling Revenue
      if (recTonsE && !recTonsInv && recPriceE && recRevE) {
        if (recTonsE.measureUnit && recPriceE.measureUnit && recTonsE.measureUnit !== recPriceE.measureUnit) {
          pushCheck("WASTE_UNIT_MISMATCH", `Recycled Volume vs Commodity Price Unit Mismatch (${pc.label})`, recTonsE.measureUnit, recPriceE.measureUnit, "VOLUME", "WARNING", `Recycled volume uses ${recTonsE.measureUnit} while Commodity Price uses ${recPriceE.measureUnit}; align units before multiplying.`, [recTonsE.ref, recPriceE.ref]);
        } else if (!hasCurrencyMismatch("Recycling Revenue", "CURRENCY", [recPriceE, recRevE])) {
          const expRec = recTonsE.value * recPriceE.value;
          const diff = recRevE.value - expRec;
          const tol =
            userMat !== undefined
              ? Math.max(userMat, 1e-6)
              : Math.max(localMoneyTol(recRevE), 0.005 * Math.max(Math.abs(expRec), Math.abs(recRevE.value)));
          pushCheck(
            "WASTE_RECYCLING_REV_PROOF",
            `Recycling Revenue (Tons × Commodity Price) Proof (${pc.label})`,
            expRec,
            recRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Recycled Tons (${formatVol(recTonsE.value)}) × Commodity Price (${formatWasteUnitMoney(recPriceE.value, recRevE.ccy)}/ton) = ${formatWasteMoney(expRec, recRevE.ccy)} vs reported ${formatWasteMoney(recRevE.value, recRevE.ccy)}.`,
            [recTonsE.ref, recPriceE.ref, recRevE.ref],
            diff,
          );
        }
      }

      // 6. Landfill Internalization Rate Proof: Internalized Tons / Total Collected Tons
      if (intTonsE && !intTonsInv && totCollTonsE && !totCollTonsInv && intPctE && !intPctInv) {
        const expInt = intTonsE.value / totCollTonsE.value;
        const diff = intPctE.value - expInt;
        pushCheck(
          "WASTE_INTERNALIZATION_PROOF",
          `Landfill Waste Internalization Rate Proof (${pc.label})`,
          expInt,
          intPctE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Internalized Tons (${formatVol(intTonsE.value)}) / Collected Tons (${formatVol(totCollTonsE.value)}) = ${(expInt * 100).toFixed(2)}% vs reported ${(intPctE.value * 100).toFixed(2)}%.`,
          [intTonsE.ref, totCollTonsE.ref, intPctE.ref],
          diff,
        );
      }

      // 7. Remaining Landfill Airspace Life Proof: Remaining Permitted Airspace / Annualized Disposal Volume (RT74-04: guard CY vs Tons unit mismatch!)
      const airspaceUnitMismatch =
        Boolean(remAirE?.measureUnit && lfTonsE?.measureUnit && remAirE.measureUnit !== lfTonsE.measureUnit);
      if (remAirE && !remAirInv && lfTonsE && !lfTonsInv && lfTonsE.value > 0 && airYrsE && !airYrsInv) {
        if (airspaceUnitMismatch) {
          pushCheck(
            "WASTE_UNIT_MISMATCH",
            `Landfill Airspace (${remAirE.measureUnit}) vs Disposal (${lfTonsE.measureUnit}) Compaction Unit Mismatch (${pc.label})`,
            remAirE.measureUnit!,
            lfTonsE.measureUnit!,
            "YEARS",
            "WARNING",
            `Remaining Airspace is measured in ${remAirE.measureUnit} while Annual Disposal is in ${lfTonsE.measureUnit}; apply landfill compaction factor (cy/ton) to verify ${airYrsE.value.toFixed(1)} yrs remaining life.`,
            [remAirE.ref, lfTonsE.ref, airYrsE.ref],
          );
        } else {
          const annTons = pInfo.months < 12 ? lfTonsE.value * (12 / pInfo.months) : lfTonsE.value;
          const expYrs = remAirE.value / annTons;
          const diff = airYrsE.value - expYrs;
          const tol = Math.max(0.25, 0.015 * Math.max(Math.abs(expYrs), Math.abs(airYrsE.value)));
          pushCheck(
            "WASTE_AIRSPACE_LIFE_PROOF",
            `Remaining Permitted Landfill Airspace Life Proof (${pc.label})`,
            expYrs,
            airYrsE.value,
            "YEARS",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Remaining Airspace (${formatVol(remAirE.value)}) / Annual Disposal (${formatVol(annTons)}/yr) = ${expYrs.toFixed(1)} yrs vs reported ${airYrsE.value.toFixed(1)} yrs.`,
            [remAirE.ref, lfTonsE.ref, airYrsE.ref],
            diff,
          );
        }
      }

      // 8. Total Revenue Mix Bridge Proof
      const revStreams = [collRevE, lfRevE, transRevE, recRevE, envRevE, othRevE].filter((x): x is ValEntry => Boolean(x));
      if (revStreams.length >= 2 && totRevE && !totRevInv) {
        if (!hasCurrencyMismatch("Waste Revenue Mix Bridge", "CURRENCY", [...revStreams, totRevE])) {
          const sumRev = revStreams.reduce((acc, x) => acc + x.value, 0);
          const diff = totRevE.value - sumRev;
          const tol = localMoneyTol(...revStreams, totRevE);
          pushCheck(
            "WASTE_REV_MIX_PROOF",
            `Waste Revenue Line-of-Business Mix Bridge Proof (${pc.label})`,
            sumRev,
            totRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Sum of ${revStreams.length} Waste Revenue Streams = ${formatWasteMoney(sumRev, totRevE.ccy)} vs Total Revenue ${formatWasteMoney(totRevE.value, totRevE.ccy)}.`,
            [...revStreams.flatMap((x) => x.refs), totRevE.ref],
            diff,
          );
        }
      }

      // 9. Closure & Post-Closure Environmental Liability Rollforward Proof (RT74-05 & RT74-06: check currency & signed accretion!)
      if (begClosE && !begClosInv && endClosE && !endClosInv && !accrClosInv && (accrClosE || addClosE || spendClosE)) {
        const closEntries = [begClosE, accrClosE, addClosE, spendClosE, endClosE].filter((x): x is ValEntry => Boolean(x));
        if (!hasCurrencyMismatch("Closure & Post-Closure Rollforward", "CURRENCY", closEntries)) {
          const accr = accrClosE ? accrClosE.value : 0;
          const add = addClosE ? addClosE.value : 0;
          const spend = spendClosE ? Math.abs(spendClosE.value) : 0;
          const expEnd = begClosE.value + accr + add - spend;
          const diff = endClosE.value - expEnd;
          const tol = localMoneyTol(begClosE, accrClosE, addClosE, spendClosE, endClosE);
          const refs: WasteCellRef[] = [begClosE.ref];
          if (accrClosE) refs.push(accrClosE.ref);
          if (addClosE) refs.push(addClosE.ref);
          if (spendClosE) refs.push(spendClosE.ref);
          refs.push(endClosE.ref);
          pushCheck(
            "WASTE_CLOSURE_ROLLFORWARD_PROOF",
            `Landfill Closure & Post-Closure Liability Rollforward Proof (${pc.label})`,
            expEnd,
            endClosE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Beg (${formatWasteMoney(begClosE.value, endClosE.ccy)}) + Accretion (${formatWasteMoney(accr, endClosE.ccy)}) + Additions (${formatWasteMoney(add, endClosE.ccy)}) − Spend (${formatWasteMoney(spend, endClosE.ccy)}) = ${formatWasteMoney(expEnd, endClosE.ccy)} vs Ending ${formatWasteMoney(endClosE.value, endClosE.ccy)}.`,
            refs,
            diff,
          );
        }
      }

      // 10. Series-Grouped Closure Liability Carryforward Proof (RT74-05: enforce same currency across periods!)
      const seriesKey = pInfo.kind;
      const priorClos = priorEndClosureBySeries.get(seriesKey);
      if (begClosE && !begClosInv && priorClos && areConsecutivePeriods(priorClos.pInfo, pInfo)) {
        if (!userCcy && priorClos.ccy !== begClosE.ccy) {
          pushCheck(
            "WASTE_CURRENCY_MISMATCH",
            `Cross-Currency Closure Carryforward (${priorClos.period} -> ${pc.label})`,
            priorClos.ccy,
            begClosE.ccy,
            "CURRENCY",
            "FAIL",
            `${priorClos.period} Ending Closure Liability (${priorClos.ccy}) and ${pc.label} Beginning (${begClosE.ccy}) use different currencies.`,
            [priorClos.ref, begClosE.ref],
          );
        } else {
          const diff = begClosE.value - priorClos.val;
          const tol = userMat !== undefined ? Math.max(userMat, 1e-6) : Math.max(100, Math.max(priorClos.scale, begClosE.scale) * 0.015);
          pushCheck(
            "WASTE_CLOSURE_CARRYFORWARD_PROOF",
            `Closure Liability Carryforward (${priorClos.period} -> ${pc.label})`,
            priorClos.val,
            begClosE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `${priorClos.period} Ending Closure Liability (${formatWasteMoney(priorClos.val, begClosE.ccy)}) vs ${pc.label} Beginning (${formatWasteMoney(begClosE.value, begClosE.ccy)}).`,
            [priorClos.ref, begClosE.ref],
            diff,
          );
        }
      }
      if (endClosE && !endClosInv && (pInfo.kind === "FY" || pInfo.kind === "Q" || pInfo.kind === "H")) {
        priorEndClosureBySeries.set(seriesKey, { period: pc.label, pInfo, val: endClosE.value, ref: endClosE.ref, scale: endClosE.scale, ccy: endClosE.ccy });
      }

      // 11. Gross Profit, Gross Margin & Adjusted EBITDA Margin Proofs (RT74-05: cross-currency checks!)
      if (totRevE && !totRevInv && opCostE && gpE) {
        if (!hasCurrencyMismatch("Gross Profit Bridge", "CURRENCY", [totRevE, opCostE, gpE])) {
          const expGp = totRevE.value - Math.abs(opCostE.value);
          const diff = gpE.value - expGp;
          const tol = localMoneyTol(totRevE, opCostE, gpE);
          pushCheck(
            "WASTE_GROSS_PROFIT_PROOF",
            `Gross Profit Bridge Proof (${pc.label})`,
            expGp,
            gpE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Total Revenue (${formatWasteMoney(totRevE.value, totRevE.ccy)}) − Operating Costs (${formatWasteMoney(Math.abs(opCostE.value), totRevE.ccy)}) = ${formatWasteMoney(expGp, totRevE.ccy)} vs reported ${formatWasteMoney(gpE.value, totRevE.ccy)}.`,
            [totRevE.ref, opCostE.ref, gpE.ref],
            diff,
          );
        }
      }
      if (gpE && totRevE && !totRevInv && totRevE.value > 0 && gmE && !gmInv) {
        if (!hasCurrencyMismatch("Gross Margin", "PERCENT", [gpE, totRevE])) {
          const expGm = gpE.value / totRevE.value;
          const diff = gmE.value - expGm;
          pushCheck(
            "WASTE_GROSS_MARGIN_PROOF",
            `Gross Margin (%) Proof (${pc.label})`,
            expGm,
            gmE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Gross Profit (${formatWasteMoney(gpE.value, totRevE.ccy)}) / Revenue (${formatWasteMoney(totRevE.value, totRevE.ccy)}) = ${(expGm * 100).toFixed(2)}% vs reported ${(gmE.value * 100).toFixed(2)}%.`,
            [gpE.ref, totRevE.ref, gmE.ref],
            diff,
          );
        }
      }
      if (ebitdaE && totRevE && !totRevInv && totRevE.value > 0 && ebitdaMgnE && !ebitdaMgnInv) {
        if (!hasCurrencyMismatch("Adjusted EBITDA Margin", "PERCENT", [ebitdaE, totRevE])) {
          const expEm = ebitdaE.value / totRevE.value;
          const diff = ebitdaMgnE.value - expEm;
          pushCheck(
            "WASTE_EBITDA_MARGIN_PROOF",
            `Adjusted EBITDA Margin (%) Proof (${pc.label})`,
            expEm,
            ebitdaMgnE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Adjusted EBITDA (${formatWasteMoney(ebitdaE.value, totRevE.ccy)}) / Revenue (${formatWasteMoney(totRevE.value, totRevE.ccy)}) = ${(expEm * 100).toFixed(2)}% vs reported ${(ebitdaMgnE.value * 100).toFixed(2)}%.`,
            [ebitdaE.ref, totRevE.ref, ebitdaMgnE.ref],
            diff,
          );
        }
      }

      // 12. Free Cash Flow & FCF Conversion Proofs
      if (ocfE && capexE && fcfE) {
        if (!hasCurrencyMismatch("Free Cash Flow Bridge", "CURRENCY", [ocfE, capexE, fcfE])) {
          const expFcf = ocfE.value - Math.abs(capexE.value);
          const diff = fcfE.value - expFcf;
          const tol = localMoneyTol(ocfE, capexE, fcfE);
          pushCheck(
            "WASTE_FCF_PROOF",
            `Free Cash Flow (OCF − CapEx) Proof (${pc.label})`,
            expFcf,
            fcfE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Operating Cash Flow (${formatWasteMoney(ocfE.value, ocfE.ccy)}) − CapEx (${formatWasteMoney(Math.abs(capexE.value), ocfE.ccy)}) = ${formatWasteMoney(expFcf, ocfE.ccy)} vs reported ${formatWasteMoney(fcfE.value, ocfE.ccy)}.`,
            [ocfE.ref, capexE.ref, fcfE.ref],
            diff,
          );
        }
      }
      if (fcfE && ebitdaE && ebitdaE.value > 0 && fcfConvE) {
        if (!hasCurrencyMismatch("FCF-to-EBITDA Conversion", "PERCENT", [fcfE, ebitdaE])) {
          const expConv = fcfE.value / ebitdaE.value;
          const diff = fcfConvE.value - expConv;
          pushCheck(
            "WASTE_FCF_CONV_PROOF",
            `FCF-to-EBITDA Conversion (%) Proof (${pc.label})`,
            expConv,
            fcfConvE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `FCF (${formatWasteMoney(fcfE.value, fcfE.ccy)}) / Adjusted EBITDA (${formatWasteMoney(ebitdaE.value, fcfE.ccy)}) = ${(expConv * 100).toFixed(2)}% vs reported ${(fcfConvE.value * 100).toFixed(2)}%.`,
            [fcfE.ref, ebitdaE.ref, fcfConvE.ref],
            diff,
          );
        }
      }

      // ── 5 Independent AMBER Institutional Risk Watches ──
      if (corePriceE && corePriceE.value < 0.025) {
        pushCheck(
          "WASTE_WATCH_WEAK_PRICING",
          `Weak Solid Waste Core Price / Yield Watch (< 2.5%) (${pc.label})`,
          ">= 2.50%",
          corePriceE.value,
          "PERCENT",
          "WARNING",
          `Core Price (${(corePriceE.value * 100).toFixed(2)}%) is below 2.5% — monitor CPI-linked pricing lag and margin squeeze.`,
          [corePriceE.ref],
        );
      }
      if (intVolE && intVolE.value < -0.02) {
        pushCheck(
          "WASTE_WATCH_VOLUME_CONTRACTION",
          `Solid Waste Internal Volume Contraction Watch (< -2.0%) (${pc.label})`,
          ">= -2.00%",
          intVolE.value,
          "PERCENT",
          "WARNING",
          `Internal Volume (${(intVolE.value * 100).toFixed(2)}%) contracted more than 2.0% — watch C&D / industrial cyclical slowdown.`,
          [intVolE.ref],
        );
      }
      const effIntPct =
        intPctE && !intPctInv
          ? intPctE.value
          : intTonsE && !intTonsInv && totCollTonsE && !totCollTonsInv
            ? intTonsE.value / totCollTonsE.value
            : undefined;
      if (effIntPct !== undefined && effIntPct < 0.55) {
        const refs = intPctE && !intPctInv ? [intPctE.ref] : [intTonsE!.ref, totCollTonsE!.ref];
        pushCheck(
          "WASTE_WATCH_LOW_INTERNALIZATION",
          `Low Landfill Internalization Watch (< 55%) (${pc.label})`,
          ">= 55.00%",
          effIntPct,
          "PERCENT",
          "WARNING",
          `Internalization Rate (${(effIntPct * 100).toFixed(2)}%) is below 55.0% — high third-party tipping fee leakage.`,
          refs,
        );
      }
      const effAirYrs =
        airYrsE && !airYrsInv
          ? airYrsE.value
          : !airspaceUnitMismatch && remAirE && !remAirInv && lfTonsE && !lfTonsInv && lfTonsE.value > 0
            ? remAirE.value / (pInfo.months < 12 ? lfTonsE.value * (12 / pInfo.months) : lfTonsE.value)
            : undefined;
      if (effAirYrs !== undefined && effAirYrs < 15) {
        const refs = airYrsE && !airYrsInv ? [airYrsE.ref] : [remAirE!.ref, lfTonsE!.ref];
        pushCheck(
          "WASTE_WATCH_SHORT_AIRSPACE",
          `Short Permitted Landfill Airspace Life Watch (< 15 yrs) (${pc.label})`,
          ">= 15.0 yrs",
          effAirYrs,
          "YEARS",
          "WARNING",
          `Remaining Landfill Life (${effAirYrs.toFixed(1)} yrs) is below 15.0 years — watch permitting & replacement CapEx cliff.`,
          refs,
        );
      }
      const effEm =
        ebitdaMgnE && !ebitdaMgnInv
          ? ebitdaMgnE.value
          : !ebitdaMgnInv && ebitdaE && totRevE && !totRevInv && totRevE.value > 0
            ? ebitdaE.value / totRevE.value
            : undefined;
      // RT74-11: Base hazmat/environmental EBITDA floor (18% vs 24%) on revenue mix (>=50% Env Services) or pure-play issuer!
      const solidWasteRev = (collRevE?.value ?? 0) + (lfRevE?.value ?? 0) + (transRevE?.value ?? 0) + (recRevE?.value ?? 0);
      const envRevVal = envRevE?.value ?? 0;
      const totalKnownMix = solidWasteRev + envRevVal;
      const isPureHazmatIssuer = /\b(?:clean\s+harbors|stericycle)\b/i.test(bannerText);
      const isHazmatEnv =
        (totalKnownMix > 0 && envRevVal / totalKnownMix >= 0.5) ||
        (isPureHazmatIssuer && solidWasteRev === 0) ||
        (Boolean(envRevE) && solidWasteRev === 0);
      const ebitdaFloor = isHazmatEnv ? 0.18 : 0.24;
      if (effEm !== undefined && effEm < ebitdaFloor) {
        const refs = ebitdaMgnE && !ebitdaMgnInv ? [ebitdaMgnE.ref] : [ebitdaE!.ref, totRevE!.ref];
        pushCheck(
          "WASTE_WATCH_WEAK_EBITDA",
          `Weak Waste / Environmental EBITDA Margin Watch (< ${(ebitdaFloor * 100).toFixed(0)}%) (${pc.label})`,
          `>= ${(ebitdaFloor * 100).toFixed(0)}.00%`,
          effEm,
          "PERCENT",
          "WARNING",
          `Adjusted EBITDA Margin (${(effEm * 100).toFixed(2)}%) is below ${(ebitdaFloor * 100).toFixed(0)}% ${isHazmatEnv ? "environmental/hazmat" : "solid waste"} benchmark.`,
          refs,
        );
      }

      const effFcfConv =
        fcfConvE ? fcfConvE.value : fcfE && ebitdaE && ebitdaE.value > 0 ? fcfE.value / ebitdaE.value : undefined;

      schedule.push({
        sheet: sheet.name,
        period: pc.label,
        periodColIdx: pc.col,
        currency: periodCcy,
        monthsInPeriod: pInfo.months,
        corePricePct: corePriceE?.value,
        internalVolumePct: intVolE?.value,
        organicGrowthPct: orgGrE?.value,
        acquisitionsPct: acqPctE?.value,
        commodityFuelPct: commFuelE?.value,
        fxGrowthPct: fxGrE?.value,
        reportedGrowthPct: repGrE?.value,
        landfillTons: lfTonsE?.value,
        tippingFeePerTon: tipFeeE?.value,
        landfillRevenue: lfRevE?.value,
        collectionRoutes: routesE?.value,
        revPerRoute: effRevPerRoute,
        collectionRevenue: collRevE?.value,
        transferRevenue: transRevE?.value,
        recycledTons: recTonsE?.value,
        recyclingCommodityPrice: recPriceE?.value,
        recyclingRevenue: recRevE?.value,
        envServicesRevenue: envRevE?.value,
        otherWasteRevenue: othRevE?.value,
        totalRevenue: totRevE?.value,
        internalizedTons: intTonsE?.value,
        totalCollectedTons: totCollTonsE?.value,
        internalizationRatePct: effIntPct,
        remainingAirspace: remAirE?.value,
        remainingAirspaceYears: effAirYrs,
        begClosureLiab: begClosE?.value,
        closureAccretion: accrClosE?.value,
        closureAdditions: addClosE?.value,
        closureCashSpend: spendClosE?.value,
        endClosureLiab: endClosE?.value,
        operatingCosts: opCostE?.value,
        grossProfit: gpE?.value,
        grossMarginPct: gmE?.value,
        adjEbitda: ebitdaE?.value,
        ebitdaMarginPct: effEm,
        ocf: ocfE?.value,
        capex: capexE?.value,
        fcf: fcfE?.value,
        fcfConversionPct: effFcfConv,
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

  const overallStatus: WasteAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const chronoSchedule = schedule
    .map((s, idx) => ({ s, key: periodChronoKey(s.period, idx) }))
    .sort((a, b) => a.key - b.key)
    .map((x) => x.s);
  const latestRow = chronoSchedule.length > 0 ? chronoSchedule[chronoSchedule.length - 1] : undefined;
  const pickLatestRow = <K extends keyof WastePeriodSchedule>(k: K): WastePeriodSchedule | undefined => {
    for (let i = chronoSchedule.length - 1; i >= 0; i--) {
      if (chronoSchedule[i]![k] !== undefined) return chronoSchedule[i]!;
    }
    return undefined;
  };
  const tipRow = pickLatestRow("tippingFeePerTon");

  return {
    sourceName,
    currency: workbookCurrency,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      standardLabel: "Institutional Waste Management, Environmental Services & Circular Recycling Economics",
      periodCount: schedule.length,
      latestPeriod: latestRow?.period,
      latestCorePricePct: pickLatestRow("corePricePct")?.corePricePct,
      latestInternalVolumePct: pickLatestRow("internalVolumePct")?.internalVolumePct,
      latestOrganicGrowthPct: pickLatestRow("organicGrowthPct")?.organicGrowthPct,
      latestTippingFee: tipRow?.tippingFeePerTon,
      latestTippingFeeCurrency: tipRow?.currency,
      latestInternalizationPct: pickLatestRow("internalizationRatePct")?.internalizationRatePct,
      latestAirspaceYears: pickLatestRow("remainingAirspaceYears")?.remainingAirspaceYears,
      latestEbitdaMarginPct: pickLatestRow("ebitdaMarginPct")?.ebitdaMarginPct,
      latestFcfConversionPct: pickLatestRow("fcfConversionPct")?.fcfConversionPct,
      latestCurrency: latestRow?.currency ?? workbookCurrency,
    },
    schedule,
    checks,
    warnings,
  };
}

export function buildWasteEnvAuditMemoMarkdown(
  report: WasteAuditReport,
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
    `# Crossfoot Institutional Waste Management, Environmental Services & Circular Recycling Audit Memo`,
    ``,
    `- **Client / Source:** ${meta?.clientName ? esc(meta.clientName) : esc(report.sourceName)}`,
    ...(meta?.engagementPeriod ? [`- **Period:** ${esc(meta.engagementPeriod)}`] : []),
    ...(meta?.preparedBy ? [`- **Prepared By:** ${esc(meta.preparedBy)}`] : []),
    ...(meta?.reviewer ? [`- **Reviewer:** ${esc(meta.reviewer)}`] : []),
    `- **Standard:** ${report.metrics.standardLabel}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
    `- **Currency:** ${esc(report.currency)} · **Periods Audited:** ${report.metrics.periodCount}`,
  ];
  if (report.metrics.latestCorePricePct !== undefined) {
    lines.push(`- **Latest Core Price / Yield:** ${(report.metrics.latestCorePricePct * 100).toFixed(2)}%`);
  }
  if (report.metrics.latestTippingFee !== undefined) {
    lines.push(`- **Latest Landfill Tipping Fee:** ${formatWasteUnitMoney(report.metrics.latestTippingFee, report.metrics.latestTippingFeeCurrency ?? ccy)}/ton`);
  }
  if (report.metrics.latestInternalizationPct !== undefined) {
    lines.push(`- **Latest Landfill Internalization Rate:** ${(report.metrics.latestInternalizationPct * 100).toFixed(2)}%`);
  }
  if (report.metrics.latestAirspaceYears !== undefined) {
    lines.push(`- **Latest Remaining Landfill Airspace Life:** ${report.metrics.latestAirspaceYears.toFixed(1)} yrs`);
  }
  if (report.metrics.latestEbitdaMarginPct !== undefined) {
    lines.push(`- **Latest Adjusted EBITDA Margin:** ${(report.metrics.latestEbitdaMarginPct * 100).toFixed(2)}%`);
  }
  if (report.metrics.latestFcfConversionPct !== undefined) {
    lines.push(`- **Latest FCF-to-EBITDA Conversion:** ${(report.metrics.latestFcfConversionPct * 100).toFixed(2)}%`);
  }
  if (report.warnings.length > 0) {
    lines.push(``, `## Audit Notices & Warnings`);
    for (const w of report.warnings) lines.push(`- ${esc(w)}`);
  }

  lines.push(``, `## Audit Checks`);
  if (report.checks.length === 0) {
    lines.push(`_No waste management, landfill, recycling, or environmental services schedules detected in workbook._`);
  } else {
    lines.push(`| ID | Period | Check | Expected | Actual | Cells | Status | Detail |`);
    lines.push(`| --- | --- | --- | --- | --- | --- | --- | --- |`);
    const fmt = (v: number | string, u: WasteCheckUnit, c: string) => {
      if (typeof v !== "number") return esc(String(v));
      if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
      if (u === "UNIT_MONEY") return formatWasteUnitMoney(v, c);
      if (u === "VOLUME") return formatVol(v);
      if (u === "YEARS") return `${v.toFixed(1)} yrs`;
      return formatWasteMoney(v, c);
    };
    for (const c of report.checks) {
      const cells = c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—";
      lines.push(
        `| ${c.id} | ${esc(c.period)} | ${esc(c.label)} | ${fmt(c.expected, c.unit, c.currency)} | ${fmt(c.actual, c.unit, c.currency)} | ${esc(cells)} | **${c.status}** | ${esc(c.detail)} |`,
      );
    }
  }

  lines.push(``, `_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload waste & environmental services economics verifier)._`);
  return lines.join("\n");
}
