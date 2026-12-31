/**
 * Crossfoot v14.5.0 — Enterprise Platform Super-Engine #23 (LANDMARK 1,580 CANONICAL FNS!):
 * Institutional Commodity Trading, Energy Hedging Basis, Mark-to-Market VaR,
 * Collateral Margin Call & ASC 815 / IFRS 9 Hedge Effectiveness Audit Engine
 *
 * Deterministic, zero-upload verification of Institutional Energy Producer Hedge Books,
 * Commodity Trading Desk Risk Reports, Utility Fuel/Power Hedge Schedules & Margin Liquidity Packs:
 *  1. Physical vs Paper Hedge Book, Basis Risk & ASC 815 Hedge Effectiveness:
 *     Hedge Ratio (%) = Hedged Volume / Forecasted Exposure Volume × 100 (Over-Hedging >100% Watch / >110% FAIL!);
 *     Unhedged Volume = Forecasted Exposure Volume − Hedged Volume;
 *     Regional Basis Differential ($/unit) = Realized Spot Price − Benchmark Index Price;
 *     Net Realized Price ($/unit) = Realized Spot Price + Hedge Settlement per Unit;
 *     ASC 815 / IFRS 9 Dollar-Offset Effectiveness Ratio (%) inside [80%, 125%] Corridor (FAIL if disqualified!);
 *     Collar / 3-Way Collar Strike Ordering Guard (Ceiling >= Floor >= Sub-Floor!)
 *  2. Mark-to-Market (MtM) P&L Bridge, Portfolio VaR & Expected Shortfall (CVaR):
 *     Total Hedge & Trading P&L = Realized Settlement P&L + Unrealized MtM Change;
 *     Net Derivative Fair Value = Derivative Assets − Derivative Liabilities (− CVA/DVA);
 *     VaR Limit Compliance Gate (Portfolio VaR <= VaR Limit — FAIL + score <= 40/F on VaR breach!);
 *     Expected Shortfall (CVaR) >= Portfolio VaR Coherence Guard (mathematically required!);
 *     Stress Test Loss vs Trading Risk Capital Guard
 *  3. Collateral Margin, Variation Margin Call & Liquidity Coverage:
 *     Total Margin Posted = Initial Margin Posted + Variation Margin Posted;
 *     Margin Coverage Ratio (×) = Available Margin Liquidity / Total Margin Posted (CRITICAL FAIL < 1.00×!);
 *     Adverse Price Shock Margin Stress Gate (Available Liquidity >= Total Margin + Shock Margin Call)
 *  4. Multi-Position Hedge Book Schedule (XLSX & PDF):
 *     Per-Position Notional / MtM / ASC 815 Effectiveness Checks + Duplicate Instrument Guard +
 *     Book-to-Portfolio Volume, Unrealized MtM & Realized P&L Aggregation Proofs
 */

import { detectScaleBanner, parseFinancialNumber } from "./decimal.ts";
import {
  CROSSFOOT_VERSION,
  type EngagementMetadata,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxSheetModel,
  type XlsxWorkbookModel,
} from "./types.ts";

export interface CommodityCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
}

export type CommodityCheckKind =
  | "CMD_EVAL_ERROR"
  | "CMD_HEDGE_BASIS"
  | "CMD_VAR_MTM"
  | "CMD_MARGIN_LIQUIDITY";

export interface CommodityAuditCheck {
  id: string;
  kind: CommodityCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PRICE" | "VOL" | "PCT" | "MULT";
  currency: string;
  status: "PASS" | "WARNING" | "FAIL";
  severity: "GREEN" | "AMBER" | "RED";
  detail: string;
  refs: CommodityCellRef[];
}

export interface CommodityHedgeRow {
  instrumentName: string;
  row: number;
  hedgeType?: string;
  volume?: number;
  fixedPrice?: number;
  marketPrice?: number;
  notionalValue?: number;
  unrealizedMtm?: number;
  realizedPnl?: number;
  effectivenessPct?: number;
  refs?: Partial<
    Record<
      "volume" | "fixedPrice" | "marketPrice" | "notionalValue" | "unrealizedMtm" | "realizedPnl" | "effectivenessPct",
      CommodityCellRef
    >
  >;
}

export interface CommodityMetrics {
  currency: string;
  // Physical vs Hedge & Basis
  forecastVolume?: number;
  hedgedVolume?: number;
  unhedgedVolume?: number;
  hedgeRatioPct?: number;
  benchmarkIndexPrice?: number;
  realizedSpotPrice?: number;
  basisDifferential?: number;
  hedgeSettlementPerUnit?: number;
  netRealizedPrice?: number;
  collarSubFloor?: number;
  collarFloor?: number;
  collarCeiling?: number;
  hedgeMtmChange?: number;
  hedgedItemFvChange?: number;
  effectivenessRatioPct?: number;
  // MtM P&L & VaR
  realizedHedgePnl?: number;
  unrealizedMtmChange?: number;
  totalHedgePnl?: number;
  derivativeAssets?: number;
  derivativeLiabilities?: number;
  cvaDvaAdjustment?: number;
  netDerivativeFairValue?: number;
  portfolioVar?: number;
  varLimit?: number;
  varUtilizationPct?: number;
  expectedShortfallCvar?: number;
  stressTestLoss?: number;
  tradingRiskCapital?: number;
  // Margin & Liquidity
  initialMarginPosted?: number;
  variationMarginPosted?: number;
  totalMarginPosted?: number;
  availableMarginLiquidity?: number;
  marginHeadroom?: number;
  marginCoverageRatio?: number;
  adverseShockMarginCall?: number;
  // Score
  commodityScore: number;
  commodityGrade: "A+" | "A" | "B" | "C" | "D" | "F";
}

export interface CommodityAuditReport {
  version: string;
  evaluatedAtIso: string;
  sourceName: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: CommodityMetrics;
  hedgeBook: CommodityHedgeRow[];
  checks: CommodityAuditCheck[];
  warnings: string[];
}

export interface CommodityAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfDoc?: PdfExtractionResult;
  sourceName?: string;
}

export interface CommodityAuditOptions {
  /** Maximum Hedge Ratio (%) before over-hedged Watch (default 100%; >110% is FAIL!) */
  maxHedgePct?: number;
  /** Minimum Margin Liquidity Coverage Ratio (x) before Watch (default 1.50x; <1.00x is CRITICAL FAIL!) */
  minMarginCov?: number;
  /** Maximum VaR Limit Utilization (%) before Watch (default 85%; >100% is CRITICAL FAIL!) */
  maxVarUtilPct?: number;
  /** Maximum Stress Loss as % of Trading Risk Capital before Watch (default 50%) */
  maxStressPct?: number;
  /** Materiality tolerance in currency units */
  materiality?: number;
  /** Optional explicit ISO-4217 currency override */
  currency?: string;
}

interface ExtractedItem {
  value: number;
  rawValue: number;
  isPctFormat: boolean;
  ref: CommodityCellRef;
  label: string;
  col: number;
  row: number;
  scale: number;
  currency?: string;
}

interface CommodityFieldMap {
  forecastVolume?: ExtractedItem;
  hedgedVolume?: ExtractedItem;
  unhedgedVolume?: ExtractedItem;
  hedgeRatioPct?: ExtractedItem;
  benchmarkIndexPrice?: ExtractedItem;
  realizedSpotPrice?: ExtractedItem;
  basisDifferential?: ExtractedItem;
  hedgeSettlementPerUnit?: ExtractedItem;
  netRealizedPrice?: ExtractedItem;
  collarSubFloor?: ExtractedItem;
  collarFloor?: ExtractedItem;
  collarCeiling?: ExtractedItem;
  hedgeMtmChange?: ExtractedItem;
  hedgedItemFvChange?: ExtractedItem;
  effectivenessRatioPct?: ExtractedItem;

  realizedHedgePnl?: ExtractedItem;
  unrealizedMtmChange?: ExtractedItem;
  totalHedgePnl?: ExtractedItem;
  derivativeAssets?: ExtractedItem;
  derivativeLiabilities?: ExtractedItem;
  cvaDvaAdjustment?: ExtractedItem;
  netDerivativeFairValue?: ExtractedItem;
  portfolioVar?: ExtractedItem;
  varLimit?: ExtractedItem;
  varUtilizationPct?: ExtractedItem;
  expectedShortfallCvar?: ExtractedItem;
  stressTestLoss?: ExtractedItem;
  tradingRiskCapital?: ExtractedItem;

  initialMarginPosted?: ExtractedItem;
  variationMarginPosted?: ExtractedItem;
  totalMarginPosted?: ExtractedItem;
  availableMarginLiquidity?: ExtractedItem;
  marginHeadroom?: ExtractedItem;
  marginCoverageRatio?: ExtractedItem;
  adverseShockMarginCall?: ExtractedItem;
}

const EXCEL_ERR_RE = /^#(?:REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!|CALC!|SPILL!|FIELD!|UNKNOWN!|GETTING_DATA)$/i;

const CMD_PCT_KEYS = new Set<keyof CommodityFieldMap>([
  "hedgeRatioPct",
  "effectivenessRatioPct",
  "varUtilizationPct",
]);

const CMD_RATIO_PCT_KEYS = new Set<keyof CommodityFieldMap>([
  "effectivenessRatioPct",
  "hedgeRatioPct",
  "varUtilizationPct",
]);

const CMD_PRICE_KEYS = new Set<keyof CommodityFieldMap>([
  "benchmarkIndexPrice",
  "realizedSpotPrice",
  "basisDifferential",
  "hedgeSettlementPerUnit",
  "netRealizedPrice",
  "collarSubFloor",
  "collarFloor",
  "collarCeiling",
]);

const CMD_VOL_KEYS = new Set<keyof CommodityFieldMap>([
  "forecastVolume",
  "hedgedVolume",
  "unhedgedVolume",
]);

const CMD_MULT_KEYS = new Set<keyof CommodityFieldMap>(["marginCoverageRatio"]);

const CMD_ANCHOR_KEYS = new Set<keyof CommodityFieldMap>([
  "hedgedVolume",
  "hedgeRatioPct",
  "basisDifferential",
  "collarFloor",
  "collarCeiling",
  "effectivenessRatioPct",
  "portfolioVar",
  "varLimit",
  "expectedShortfallCvar",
  "initialMarginPosted",
  "variationMarginPosted",
  "totalMarginPosted",
  "adverseShockMarginCall",
  "netDerivativeFairValue",
  "realizedHedgePnl",
  "unrealizedMtmChange",
]);

function isNonMoneyKey(k: keyof CommodityFieldMap): boolean {
  return CMD_PCT_KEYS.has(k) || CMD_PRICE_KEYS.has(k) || CMD_VOL_KEYS.has(k) || CMD_MULT_KEYS.has(k);
}

function normLabel(s: string): string {
  return s
    .toLowerCase()
    .replace(/[\u2010-\u2015\u2212]/g, "-")
    .replace(/\s+/g, " ")
    .trim();
}

function isIndexMarkerCell(s: string): boolean {
  const t = s.trim();
  if (!t) return true;
  if (/^\(?\d{1,3}[a-z]?\)?[.)]?$/i.test(t)) return true;
  if (/^\([a-z]\)$/i.test(t)) return true;
  if (/^[a-z]\)$/i.test(t)) return true;
  if (/^(?:i{1,3}|iv|v|vi{0,3}|ix|x)\.?$/i.test(t)) return true;
  return false;
}

function detectCurrencyFromNumFmt(fmt: string | undefined): string | undefined {
  if (!fmt) return undefined;
  const cleaned = fmt
    .replace(/\[[^\]]*\]/g, (m) => {
      if (/\[\$(?:€|EUR)/i.test(m)) return " __EUR__ ";
      if (/\[\$(?:£|GBP)/i.test(m)) return " __GBP__ ";
      if (/\[\$(?:¥|JPY)/i.test(m)) return " __JPY__ ";
      if (/\[\$(?:CNY|CN¥)/i.test(m)) return " __CNY__ ";
      if (/\[\$(?:CHF)/i.test(m)) return " __CHF__ ";
      if (/\[\$(?:CAD|C\$)/i.test(m)) return " __CAD__ ";
      if (/\[\$(?:AUD|A\$)/i.test(m)) return " __AUD__ ";
      if (/\[\$(?:NZD|NZ\$)/i.test(m)) return " __NZD__ ";
      if (/\[\$(?:HKD|HK\$)/i.test(m)) return " __HKD__ ";
      if (/\[\$(?:SGD|S\$)/i.test(m)) return " __SGD__ ";
      if (/\[\$(?:INR|₹)/i.test(m)) return " __INR__ ";
      if (/\[\$(?:KRW|₩)/i.test(m)) return " __KRW__ ";
      if (/\[\$(?:BRL|R\$)/i.test(m)) return " __BRL__ ";
      if (/\[\$(?:MXN|MX\$)/i.test(m)) return " __MXN__ ";
      if (/\[\$(?:TWD|NT\$)/i.test(m)) return " __TWD__ ";
      if (/\[\$(?:USD|US\$|\$-|\$)/i.test(m)) return " __USD__ ";
      return " ";
    })
    .replace(/"([^"]*)"/g, " $1 ");
  if (/__EUR__|€|\bEUR\b/i.test(cleaned)) return "EUR";
  if (/__GBP__|£|\bGBP\b/i.test(cleaned)) return "GBP";
  if (/__JPY__|¥|\bJPY\b/i.test(cleaned)) return "JPY";
  if (/__CNY__|\bCNY\b/i.test(cleaned)) return "CNY";
  if (/__CHF__|\bCHF\b/i.test(cleaned)) return "CHF";
  if (/__USD__|(?<![A-Za-z])US\$|\bUSD\b/i.test(cleaned)) return "USD";
  if (/__CAD__|(?<![A-Za-z])(?:CA|C)\$|\bCAD\b/i.test(cleaned)) return "CAD";
  if (/__AUD__|(?<![A-Za-z])(?:AU|A)\$|\bAUD\b/i.test(cleaned)) return "AUD";
  if (/__NZD__|(?<![A-Za-z])NZ\$|\bNZD\b/i.test(cleaned)) return "NZD";
  if (/__HKD__|(?<![A-Za-z])HK\$|\bHKD\b/i.test(cleaned)) return "HKD";
  if (/__SGD__|(?<![A-Za-z])S\$|\bSGD\b/i.test(cleaned)) return "SGD";
  if (/__INR__|₹|\bINR\b/i.test(cleaned)) return "INR";
  if (/__KRW__|₩|\bKRW\b/i.test(cleaned)) return "KRW";
  if (/__BRL__|(?<![A-Za-z])R\$|\bBRL\b/i.test(cleaned)) return "BRL";
  if (/__MXN__|(?<![A-Za-z])MX\$|\bMXN\b/i.test(cleaned)) return "MXN";
  if (/__TWD__|(?<![A-Za-z])NT\$|\bTWD\b/i.test(cleaned)) return "TWD";
  if (/__SEK__|\bSEK\b/i.test(cleaned)) return "SEK";
  if (/__NOK__|\bNOK\b/i.test(cleaned)) return "NOK";
  if (/__DKK__|\bDKK\b/i.test(cleaned)) return "DKK";
  if (/__ZAR__|\bZAR\b/i.test(cleaned)) return "ZAR";
  if (/__PLN__|\bPLN\b/i.test(cleaned)) return "PLN";
  if (/__AED__|\bAED\b/i.test(cleaned)) return "AED";
  if (/__SAR__|\bSAR\b/i.test(cleaned)) return "SAR";
  if (/(?<![A-Za-z])\$/.test(cleaned)) return "USD";
  return undefined;
}

function stripBenchmarkUnitTokens(text: string): string {
  return text.replace(
    /\b(?:USD|EUR|GBP|CAD|AUD|CHF|JPY|CNY|NOK|SEK|DKK|ZAR|PLN|AED|SAR)\s*\/\s*(?:TTF|NBP|WTI|BRENT|HH|BBL|BOE|MMBTU|MCF|MWH|KWH|MT|OZ|LB|GAL|BU|TON|GJ|DTH|THERM|T)\b/gi,
    " ",
  );
}

function detectCurrencyFromText(text: string, stripUnitBenchmarks = false): string | undefined {
  if (!text) return undefined;
  const src = stripUnitBenchmarks ? stripBenchmarkUnitTokens(text) : text;
  if (/€|\bEUR\b/i.test(src)) return "EUR";
  if (/£|\bGBP\b/i.test(src)) return "GBP";
  if (/\bJPY\b|¥(?=\s*(?:\d|in\b|mm?|bn?|k\b))/i.test(src)) return "JPY";
  if (/\bCNY\b/i.test(src)) return "CNY";
  if (/\bCHF\b/i.test(src)) return "CHF";
  if (/(?<![A-Za-z])US\$|\bUSD\b/i.test(src)) return "USD";
  if (/(?<![A-Za-z])(?:CA|C)\$|\bCAD\b/i.test(src)) return "CAD";
  if (/(?<![A-Za-z])(?:AU|A)\$|\bAUD\b/i.test(src)) return "AUD";
  if (/(?<![A-Za-z])NZ\$|\bNZD\b/i.test(src)) return "NZD";
  if (/(?<![A-Za-z])HK\$|\bHKD\b/i.test(src)) return "HKD";
  if (/(?<![A-Za-z])S\$|\bSGD\b/i.test(src)) return "SGD";
  if (/₹|\bINR\b/i.test(src)) return "INR";
  if (/₩|\bKRW\b/i.test(src)) return "KRW";
  if (/(?<![A-Za-z])R\$|\bBRL\b/i.test(src)) return "BRL";
  if (/(?<![A-Za-z])MX\$|\bMXN\b/i.test(src)) return "MXN";
  if (/(?<![A-Za-z])NT\$|\bTWD\b/i.test(src)) return "TWD";
  if (/\bSEK\b/i.test(src)) return "SEK";
  if (/\bNOK\b/i.test(src)) return "NOK";
  if (/\bDKK\b/i.test(src)) return "DKK";
  if (/\bZAR\b/i.test(src)) return "ZAR";
  if (/\bPLN\b/i.test(src)) return "PLN";
  if (/\bAED\b/i.test(src)) return "AED";
  if (/\bSAR\b/i.test(src)) return "SAR";
  if (/(?<![A-Za-z])\$/.test(src)) return "USD";
  return undefined;
}

const CCY_TOK = "(?:(?:us|ca|au|nz|hk|mx|nt|c|a|s|r)?[$€£¥₹₩]|usd|eur|gbp|cad|aud|nzd|chf|jpy|cny|hkd|sgd|inr|krw|brl|mxn|twd|sek|nok|dkk|zar|pln|aed|sar)";
const BILLION_LABEL_RE = new RegExp(
  `\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:in\\s+)?(?:billions?|bn|b)\\s*\\)|\\(\\s*(?:in\\s+)?(?:billions?|bn)\\s*\\)|\\bin\\s+(?:${CCY_TOK}\\s*)?(?:billions?|bn)\\b|\\bin\\s+${CCY_TOK}b\\b`,
  "i",
);
const MILLION_LABEL_RE = new RegExp(
  `\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:in\\s+)?(?:millions?|mm|mn|m)\\s*\\)|\\(\\s*(?:in\\s+)?(?:millions?|mm|mn)\\s*\\)|\\bin\\s+(?:${CCY_TOK}\\s*)?(?:millions?|mm|mn)\\b|\\bin\\s+${CCY_TOK}mm?\\b`,
  "i",
);
const THOUSAND_LABEL_RE = new RegExp(
  `\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:in\\s+)?(?:thousands?|'?000'?s?|k)\\s*\\)|\\(\\s*(?:in\\s+)?(?:thousands?|'?000'?s?|k)\\s*\\)|\\bin\\s+(?:${CCY_TOK}\\s*)?(?:thousands?|'?000'?s?)\\b|\\bin\\s+${CCY_TOK}k\\b`,
  "i",
);
const EXACT_CCY_LABEL_RE = new RegExp(`\\(\\s*${CCY_TOK}\\s*\\)`, "i");
const PRICE_PER_UNIT_RE = /(?:(?:us|ca|au|nz|hk|c|a|s|r)?[$€£¥]|usd|eur|gbp|cad|aud|chf|nok|sek|dkk|zar|pln|aed|sar)\s*\/\s*(?:bbl|boe|mmbtu|mcf|mwh|kwh|mt|oz|lb|gal|bu|ton|gj|dth|therm|t)\b/i;

function detectUnitScaleFromLabel(label: string): number | undefined {
  // Never scale per-unit prices (`$/bbl`, `CAD/bbl`, `C$/GJ`, `GBP/therm`, `$/MMBtu`, `$/MWh`, `$/MT`)!
  if (PRICE_PER_UNIT_RE.test(label)) return 1;
  if (BILLION_LABEL_RE.test(label)) return 1e9;
  if (MILLION_LABEL_RE.test(label)) return 1e6;
  if (THOUSAND_LABEL_RE.test(label)) return 1e3;
  // Exact-currency row marker like "Total Hedge P&L ($)" or "(USD)" overrides sheet ($M) banner!
  if (EXACT_CCY_LABEL_RE.test(label) && !/\b(?:millions?|thousands?|billions?|mm|mn|bn|k)\b/i.test(label)) return 1;
  return undefined;
}

function detectVolumeScaleFromLabel(label: string): number {
  const lo = label.toLowerCase();
  if (/\b(?:twh)\b/.test(lo)) return 1e6; // 1 TWh = 1e6 MWh
  if (/\b(?:mmbbls?|mmboe|mmcf|mmmt|mm\s*gal|bcf|million\s*(?:bbls?|boe|mmbtu|mcf|mwh|mt|oz|bu|btu|gal|gj|dth|therms?))\b|\(\s*mm\s*(?:bbl|boe|mmbtu|btu|mwh|mt|gal)\s*\)/.test(lo)) return 1e6;
  if (/\b(?:mbbls?|kbbls?|mboe|kboe|kmwh|gwh|kmt|'?000'?s?\s*(?:bbls?|boe|mwh|mt|mmbtu|mcf|oz|bu)|thousand\s*(?:bbls?|boe|mmbtu|mcf|mwh|mt|oz|bu|btu|gal|gj|dth|therms?))\b|\(\s*(?:k|m|'?000'?s?)\s*(?:bbl|boe|mmbtu|mwh|mt|gal)\s*\)/.test(lo)) return 1e3;
  return 1;
}

function normalizeSpacedWordSuffix(raw: string): { text: string; wordScale: number } {
  const strippedCcy = raw.trim().replace(/(?<![A-Za-z])(?:US|CA|AU|NZ|HK|MX|NT|C|A|S|R)\$/i, "$");
  const m = /^(.+?)\s+(billions?|bn|millions?|mn|thousands?)\s*$/i.exec(strippedCcy);
  if (!m) return { text: strippedCcy, wordScale: 1 };
  const u = m[2]!.toLowerCase();
  if (u.startsWith("b")) return { text: m[1]!.trim(), wordScale: 1e9 };
  if (u.startsWith("m")) return { text: m[1]!.trim(), wordScale: 1e6 };
  return { text: m[1]!.trim(), wordScale: 1e3 };
}

function classifyCommodityLabel(rawLabel: string): keyof CommodityFieldMap | undefined {
  const s = normLabel(rawLabel);
  if (!s || s.length > 140) return undefined;

  const sNoConfPct = s
    .replace(/\b(?:90|95|97\.5|99|99\.5|99\.9)\s*%/g, " ")
    .replace(/[+-]?\d+(?:\.\d+)?\s*%\s*(?:price\s*)?(?:shock|stress|drop|move|confidence|cl|tail|var|cvar|es|1[\s-]*day|10[\s-]*day)/gi, " ");
  const isPctHint = /(?:\(\s*%\s*\)|%|\b(?:pct|percent|ratio|utilization)\b)/i.test(sNoConfPct);
  const isPricePerUnit = PRICE_PER_UNIT_RE.test(s) || /\bper\s*(?:bbl|boe|mmbtu|mcf|mwh|kwh|mt|oz|lb|gal|bu|ton|gj|dth|therm|unit)\b/i.test(s);
  const isMoneyHint =
    !isPricePerUnit &&
    /(?:\(\s*(?:(?:us|ca|au|nz|hk|s|r|c|a)?[$€£¥₹₩]|usd|eur|gbp|cad|aud|chf|jpy|hkd|sgd|sek|nok|dkk|zar|pln|aed|sar)?\s*(?:mm?|mn|k|bn|b)?\s*\)|[$€£¥₹₩]|\b(?:dollars?|amount|p&l|pnl|notional|mtm|fair\s*value|margin|liquidity|headroom|capital|loss|assets?|liabilities|millions?|thousands?|billions?)\b)/i.test(
      s,
    );

  // 1. Physical vs Paper Hedge Book, Basis & ASC 815 Effectiveness
  if (/\b(?:forecast(?:ed)?\s*(?:production|exposure|output|consumption|volume)|total\s*(?:physical\s*)?(?:production|exposure)\s*volume|physical\s*exposure\s*volume)\b/.test(s) && !isPctHint) {
    return "forecastVolume";
  }
  if (/\b(?:unhedged\s*(?:production\s*|exposure\s*)?volume|open\s*physical\s*volume|remaining\s*unhedged\s*volume)\b/.test(s) && !isPctHint) {
    return "unhedgedVolume";
  }
  if (/\b(?:total\s*hedged\s*volume|hedged\s*(?:production\s*)?volume|volume\s*hedged)\b/.test(s) && !isPctHint) {
    return "hedgedVolume";
  }
  if (/\b(?:hedge\s*ratio|percent(?:age)?\s*hedged|hedged\s*(?:\(\s*%\s*\)|%|pct\b|percent\b))\b/.test(s) && !isMoneyHint) {
    return "hedgeRatioPct";
  }
  if (/\b(?:benchmark\s*(?:index\s*)?price|(?:wti|brent|henry\s*hub|ttf|lme|comex)\s*(?:benchmark\s*|index\s*)?price|index\s*spot\s*price)\b/.test(s)) {
    return "benchmarkIndexPrice";
  }
  if (/\b(?:net\s*realized\s*price(?:\s*after\s*hedges?)?|realized\s*price\s*(?:incl(?:uding)?|after)\s*hedges?|all[\s-]*in\s*realized\s*price|average\s*realized\s*price(?:\s*after\s*hedges?)?)\b/.test(s)) {
    return "netRealizedPrice";
  }
  if (/\b(?:realized\s*spot\s*price|regional\s*(?:hub\s*)?spot\s*price|unhedged\s*realized\s*price|physical\s*spot\s*price|hub\s*realized\s*price)\b/.test(s)) {
    return "realizedSpotPrice";
  }
  if (/\b(?:regional\s*)?basis\s*(?:differential|spread)\b/.test(s) && !isPctHint && !isMoneyHint) {
    return "basisDifferential";
  }
  if (/\b(?:(?:realized\s*)?hedge\s*settlement(?:\s*gain\s*\/\s*\(?loss\)?)?\s*(?:per\s*unit|\/)|realized\s*hedge\s*(?:gain|impact)\s*per\s*unit|unit\s*hedge\s*settlement)\b/.test(s) || (/\b(?:hedge\s*settlement|realized\s*settlement)\b/.test(s) && isPricePerUnit)) {
    return "hedgeSettlementPerUnit";
  }
  if (/\b(?:collar\s*sub[\s-]*floor|sub[\s-]*floor\s*(?:strike|price)?|short\s*put\s*strike)\b/.test(s)) {
    return "collarSubFloor";
  }
  if (/\b(?:collar\s*floor|long\s*put\s*strike|floor\s*strike(?:\s*price)?|put\s*strike(?:\s*price)?)\b/.test(s)) {
    return "collarFloor";
  }
  if (/\b(?:collar\s*ceiling|collar\s*cap|short\s*call\s*strike|ceiling\s*strike(?:\s*price)?|call\s*strike(?:\s*price)?)\b/.test(s)) {
    return "collarCeiling";
  }
  if (/\b(?:hedge\s*(?:instrument\s*)?(?:mtm|fair\s*value)\s*change|change\s*in\s*hedge\s*(?:mtm|fair\s*value))\b/.test(s) && !isPctHint) {
    return "hedgeMtmChange";
  }
  if (/\b(?:hedged\s*item\s*(?:fair\s*value|fv)\s*change|change\s*in\s*hedged\s*item\s*(?:fair\s*value|fv))\b/.test(s) && !isPctHint) {
    return "hedgedItemFvChange";
  }
  if (/\b(?:(?:asc\s*815|ifrs\s*9|dollar[\s-]*offset|prospective|retrospective|hedge\s*accounting)\s*(?:hedge\s*)?(?:effectiveness|offset)(?:\s*ratio)?|dollar[\s-]*offset\s*ratio|hedge\s*effectiveness(?:\s*ratio)?)\b/.test(s) && !isMoneyHint && !/\bineffectiveness\b/.test(s)) {
    return "effectivenessRatioPct";
  }

  // 2. MtM P&L Bridge, VaR & Expected Shortfall (CVaR)
  if (/\b(?:total\s*(?:realized\s*(?:&|and)\s*unrealized\s*)?(?:hedge|trading|derivative)\s*(?:(?:&|and)\s*(?:trading|hedge)\s*)?(?:settlement\s*)?(?:p&l|pnl|gain\s*\/\s*\(?loss\)?))\b/.test(s) && !isPctHint) {
    return "totalHedgePnl";
  }
  if (/\b(?:realized\s*(?:hedge\s*|derivative\s*|settlement\s*)?(?:p&l|pnl|settlement|gain\s*\/\s*\(?loss\)?))\b/.test(s) && !isPctHint && !isPricePerUnit) {
    return "realizedHedgePnl";
  }
  if (/\b(?:unrealized\s*(?:mtm|mark[\s-]*to[\s-]*market|hedge|derivative)\s*(?:change|p&l|pnl|gain\s*\/\s*\(?loss\)?))\b/.test(s) && !isPctHint) {
    return "unrealizedMtmChange";
  }
  // RT135-02: Classify Net Derivative Fair Value / Net Derivative Assets / (Liabilities) BEFORE gross Assets/Liabilities!
  if (/\b(?:net\s*derivative\s*(?:fair\s*value|assets?\s*\/\s*\(?liabilit(?:y|ies)\)?|liabilit(?:y|ies)\s*\/\s*\(?assets?\)?|assets?|liabilities|mtm|position)|net\s*mtm\s*(?:fair\s*)?value)\b/.test(s) && !isPctHint) {
    return "netDerivativeFairValue";
  }
  if (/\b(?:gross\s*)?(?:derivative\s*assets?|mtm\s*assets?)\b/.test(s) && !isPctHint && !/\bnet\s+(?:derivative|mtm)\b/.test(s)) {
    return "derivativeAssets";
  }
  if (/\b(?:gross\s*)?(?:derivative\s*liabilities|mtm\s*liabilities)\b/.test(s) && !isPctHint && !/\bnet\s+(?:derivative|mtm)\b/.test(s)) {
    return "derivativeLiabilities";
  }
  if (/\b(?:(?:less\s*:\s*)?cva(?:\s*\/\s*dva)?(?:\s*adjustment|\s*deduction|\s*charge|\s*reserve)?|credit\s*valuation\s*adjustment|counterparty\s*credit\s*adjustment|fva(?:\s*adjustment)?)\b/.test(s) && !isPctHint) {
    return "cvaDvaAdjustment";
  }
  if (/\b(?:var\s*(?:risk\s*)?limit|maximum\s*var|var\s*cap|value\s*at\s*risk\s*limit)\b/.test(s) && !isPctHint && !/\bcvar\b/.test(s)) {
    return "varLimit";
  }
  if (/\b(?:var\s*(?:limit\s*)?utilization|%\s*of\s*var\s*limit)\b/.test(s)) {
    return "varUtilizationPct";
  }
  if (/\b(?:expected\s*shortfall|cvar|conditional\s*var|tail\s*var)\b/.test(s) && !isPctHint && !/\b(?:limit|cap|utilization|threshold)\b/.test(s)) {
    return "expectedShortfallCvar";
  }
  if (
    (/\b(?:portfolio|commodity|desk|energy|trading|total|daily|1[\s-]*day|10[\s-]*day)\s*var\b|\bvalue[\s-]*at[\s-]*risk\b|\bvar\s*\(/.test(sNoConfPct) ||
      /\b(?:90|95|97\.5|99|99\.5|99\.9)\s*%\s*(?:daily\s*|1[\s-]*day\s*|10[\s-]*day\s*)?var\b/.test(s)) &&
    !isPctHint &&
    !/\b(?:limit|cap|utilization|cvar|conditional|tail|stressed|incremental|marginal|component)\b/.test(s)
  ) {
    return "portfolioVar";
  }
  if (/\b(?:stress\s*test\s*loss|adverse\s*scenario\s*loss|commodity\s*stress\s*loss)\b/.test(s) && !isPctHint) {
    return "stressTestLoss";
  }
  if (/\b(?:trading\s*risk\s*capital|allocated\s*risk\s*capital|desk\s*risk\s*capital)\b/.test(s) && !isPctHint) {
    return "tradingRiskCapital";
  }

  // 3. Collateral Margin & Liquidity Coverage
  if (/\b(?:initial\s*margin(?:\s*posted|\s*requirement)?|im\s*posted|independent\s*amount)\b/.test(s) && !isPctHint) {
    return "initialMarginPosted";
  }
  if (/\b(?:adverse\s*(?:price\s*)?shock\s*margin\s*call|stress\s*margin\s*call|shock\s*variation\s*margin|adverse\s*variation\s*margin\s*shock|price\s*shock\s*margin\s*call)\b/.test(s) && !isPctHint) {
    return "adverseShockMarginCall";
  }
  if (/\b(?:variation\s*margin(?:\s*posted|\s*call)?|vm\s*posted)\b/.test(s) && !isPctHint && !/\b(?:shock|stress)\b/.test(s)) {
    return "variationMarginPosted";
  }
  if (/\b(?:total\s*(?:collateral\s*)?margin(?:\s*posted)?|net\s*collateral\s*posted|total\s*collateral\s*posted)\b/.test(s) && !isPctHint) {
    return "totalMarginPosted";
  }
  if (/\b(?:available\s*margin\s*liquidity|margin\s*liquidity\s*(?:buffer|reserves?)|collateral\s*liquidity\s*available)\b/.test(s) && !isPctHint) {
    return "availableMarginLiquidity";
  }
  if (/\b(?:margin\s*(?:liquidity\s*)?headroom|excess\s*margin\s*liquidity|margin\s*buffer\s*headroom)\b/.test(s) && !isPctHint) {
    return "marginHeadroom";
  }
  if (/\b(?:margin\s*(?:liquidity\s*)?coverage(?:\s*ratio)?|collateral\s*coverage\s*ratio)\b/.test(s)) {
    return "marginCoverageRatio";
  }

  return undefined;
}

function parseCommodityCellValue(
  cell: XlsxCellModel,
  key: keyof CommodityFieldMap,
  sheetScale: number,
  rowLabel: string,
): { value: number; rawValue: number; isPctFormat: boolean; currency?: string } | undefined {
  const numFmt = cell.numFmt ?? "";
  const isPctFmt = /%/.test(numFmt) && !/["'][^"']*%[^"']*["']/.test(numFmt);
  const fmtCcy = detectCurrencyFromNumFmt(numFmt);
  const rawVal = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  const isEffPct = key === "effectivenessRatioPct";
  const isRatioPct = CMD_RATIO_PCT_KEYS.has(key);
  const labelHasPctMarker = /\(\s*%\s*\)|%/.test(rowLabel);

  if (typeof rawVal === "number" && Number.isFinite(rawVal)) {
    if (CMD_PCT_KEYS.has(key)) {
      const pctVal = isPctFmt
        ? rawVal * 100
        : isEffPct
          ? Math.abs(rawVal) > 0 && Math.abs(rawVal) <= 3.0
            ? rawVal * 100
            : rawVal
          : isRatioPct
            ? rawVal > 0 && rawVal <= (labelHasPctMarker ? 1.5 : 3.0)
              ? rawVal * 100
              : rawVal
            : Math.abs(rawVal) > 0 && Math.abs(rawVal) <= 1.0
              ? rawVal * 100
              : rawVal;
      return { value: pctVal, rawValue: rawVal, isPctFormat: isPctFmt, currency: fmtCcy };
    }
    // RT135-12: Reject percent-formatted confidence cells (e.g. 99% next to Portfolio VaR) on non-PCT rows!
    if (isPctFmt) return undefined;
    if (CMD_PRICE_KEYS.has(key) || CMD_MULT_KEYS.has(key)) {
      return { value: rawVal, rawValue: rawVal, isPctFormat: false, currency: fmtCcy };
    }
    if (CMD_VOL_KEYS.has(key)) {
      const volScale = detectVolumeScaleFromLabel(rowLabel);
      return { value: rawVal * volScale, rawValue: rawVal, isPctFormat: false };
    }
    const labelScale = detectUnitScaleFromLabel(rowLabel);
    const scale = labelScale ?? sheetScale;
    return { value: rawVal * scale, rawValue: rawVal, isPctFormat: false, currency: fmtCcy };
  }

  if (typeof rawVal === "string") {
    const t = rawVal.trim();
    if (!t || EXCEL_ERR_RE.test(t) || /^(?:—|–|-|n\/a|na|tbd|nr|none|nm)$/i.test(t)) return undefined;
    const isPctTxt = /%/.test(t);
    if (!CMD_PCT_KEYS.has(key) && (isPctTxt || isPctFmt)) return undefined;
    const txtCcy = detectCurrencyFromText(t);
    const cleaned = CMD_MULT_KEYS.has(key)
      ? t.replace(/[x×]\s*$/i, "").trim()
      : CMD_PRICE_KEYS.has(key)
        ? t.replace(/\/\s*(?:bbl|boe|mmbtu|mcf|mwh|kwh|mt|oz|lb|gal|bu|ton|gj|dth|therm|t)\b/i, "").trim()
        : t;
    const { text: normT, wordScale } = normalizeSpacedWordSuffix(cleaned);
    const parsed = parseFinancialNumber(normT, { bannerScale: 1n, allowYearLikeNumber: false });
    if (!parsed) return undefined;
    const num = Number(parsed.valueMicro) / 1_000_000;
    if (!Number.isFinite(num)) return undefined;
    if (CMD_PCT_KEYS.has(key)) {
      const val = isPctTxt
        ? num
        : isEffPct
          ? Math.abs(num) > 0 && Math.abs(num) <= 3.0
            ? num * 100
            : num
          : isRatioPct
            ? num > 0 && num <= (labelHasPctMarker ? 1.5 : 3.0)
              ? num * 100
              : num
            : Math.abs(num) > 0 && Math.abs(num) <= 1.0
              ? num * 100
              : num;
      return { value: val, rawValue: num, isPctFormat: isPctTxt, currency: txtCcy ?? fmtCcy };
    }
    if (CMD_PRICE_KEYS.has(key) || CMD_MULT_KEYS.has(key)) {
      return { value: num, rawValue: num, isPctFormat: false, currency: txtCcy ?? fmtCcy };
    }
    if (CMD_VOL_KEYS.has(key)) {
      const hasInline = parsed.scaleMultiplier > 1n || wordScale > 1;
      const volScale = hasInline ? wordScale : detectVolumeScaleFromLabel(rowLabel);
      return { value: num * volScale, rawValue: num, isPctFormat: false };
    }
    const hasInlineUnit = parsed.scaleMultiplier > 1n || wordScale > 1;
    const labelScale = detectUnitScaleFromLabel(rowLabel);
    const scale = hasInlineUnit ? wordScale : (labelScale ?? sheetScale);
    return { value: num * scale, rawValue: num, isPctFormat: false, currency: txtCcy ?? fmtCcy };
  }
  return undefined;
}

function parseGenericBookCell(
  cell: XlsxCellModel,
  kind: "MONEY" | "PRICE" | "VOL" | "PCT",
  sheetScale: number,
  colHeaderScale?: number,
  colVolScale = 1,
): { value: number; currency?: string } | undefined {
  const numFmt = cell.numFmt ?? "";
  const isPctFmt = /%/.test(numFmt) && !/["'][^"']*%[^"']*["']/.test(numFmt);
  const fmtCcy = detectCurrencyFromNumFmt(numFmt);
  const rawVal = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;

  if (typeof rawVal === "number" && Number.isFinite(rawVal)) {
    if (kind === "PCT") return { value: isPctFmt ? rawVal * 100 : Math.abs(rawVal) > 0 && Math.abs(rawVal) <= 3.0 ? rawVal * 100 : rawVal, currency: fmtCcy };
    if (isPctFmt) return undefined;
    if (kind === "PRICE") return { value: rawVal, currency: fmtCcy };
    if (kind === "VOL") return { value: rawVal * colVolScale };
    return { value: rawVal * (colHeaderScale ?? sheetScale), currency: fmtCcy };
  }
  if (typeof rawVal === "string") {
    const t = rawVal.trim();
    if (!t || EXCEL_ERR_RE.test(t) || /^(?:—|–|-|n\/a|na|tbd|nr|none|nm)$/i.test(t)) return undefined;
    const isPctTxt = /%/.test(t);
    if (kind !== "PCT" && (isPctTxt || isPctFmt)) return undefined;
    const txtCcy = detectCurrencyFromText(t);
    const cleaned = kind === "PRICE" ? t.replace(/\/\s*(?:bbl|boe|mmbtu|mcf|mwh|kwh|mt|oz|lb|gal|bu|ton|gj|dth|therm|t)\b/i, "").trim() : t;
    const { text: normT, wordScale } = normalizeSpacedWordSuffix(cleaned);
    const parsed = parseFinancialNumber(normT, { bannerScale: 1n, allowYearLikeNumber: false });
    if (!parsed) return undefined;
    const num = Number(parsed.valueMicro) / 1_000_000;
    if (!Number.isFinite(num)) return undefined;
    if (kind === "PCT") return { value: isPctTxt ? num : Math.abs(num) > 0 && Math.abs(num) <= 3.0 ? num * 100 : num, currency: txtCcy ?? fmtCcy };
    if (kind === "PRICE") return { value: num, currency: txtCcy ?? fmtCcy };
    const hasInline = parsed.scaleMultiplier > 1n || wordScale > 1;
    if (kind === "VOL") return { value: num * (hasInline ? wordScale : colVolScale) };
    return { value: num * (hasInline ? wordScale : (colHeaderScale ?? sheetScale)), currency: txtCcy ?? fmtCcy };
  }
  return undefined;
}

const EXPLICIT_CMD_SHEET_RE =
  /(?:^|[\s_-])(?:commodity|commodities|hedg\w*|mtm|collar|swap[\s_-]*book|energy[\s_-]*risk|trading[\s_-]*(?:desk|var|risk)|margin[\s_-]*(?:call|liq\w*|post\w*|collateral)|portfolio[\s_-]*var|desk[\s_-]*var|var[\s_-]*(?:report|breach|limit)|basis[\s_-]*(?:risk|swap|diff\w*)|oil[\s_-]*hedge|gas[\s_-]*hedge)(?:$|[\s_-])/i;

function sheetLooksLikeCommodity(sheet: XlsxSheetModel): boolean {
  if (EXPLICIT_CMD_SHEET_RE.test(sheet.name)) return true;
  let hits = 0;
  for (const c of sheet.cells.values()) {
    const v = c.evaluatedValue !== undefined ? c.evaluatedValue : c.cachedValue;
    if (typeof v === "string") {
      const s = v.toLowerCase();
      if (/\b(?:hedge\s*ratio|basis\s*differential|collar\s*(?:floor|ceiling)|asc\s*815|hedge\s*effectiveness|portfolio\s*var|expected\s*shortfall|cvar|initial\s*margin|variation\s*margin|margin\s*call|derivative\s*assets|unrealized\s*mtm|wti|brent|henry\s*hub|ttf)\b/.test(s)) {
        hits++;
        if (hits >= 2) return true;
      }
    }
  }
  return false;
}

function isSummaryTotalRowLabel(label: string): boolean {
  const s = normLabel(label);
  if (!s) return false;
  if (/^(?:sub[\s-]*totals?|totals?\s*(?:\(|:|$|for\b|of\b|all\b|hedge|book|positions?|derivatives?|portfolio|energy|wti|brent|crude|gas|power|swaps?|collars?|basis|volume))/i.test(s)) {
    return true;
  }
  if (/\b(?:swap|collar|put|call|futures?|basis|wti|brent|henry\s*hub|ttf|power|gas|crude|copper|gold|lng|energies)\b/i.test(s)) {
    return false;
  }
  return (
    /^(?:(?:grand|portfolio|book|sub)[\s-]*)?totals?(?:\s*\([^)]*\))?\s*:?$/i.test(s) ||
    /^(?:weighted\s*average|summary)\s*:?$/i.test(s)
  );
}

interface SheetExtractionResult {
  fields: CommodityFieldMap;
  fieldCount: number;
  anchorCount: number;
  hedgeBook: CommodityHedgeRow[];
  evalErrors: Array<{ sheet: string; address: string; code: string }>;
  currencyVotes: Map<string, number>;
  scale: number;
  sheetName: string;
  warnings: string[];
  duplicateInstruments: Array<{ name: string; ref?: CommodityCellRef }>;
  explicitSheetName: boolean;
}

function extractFromXlsxSheet(sheet: XlsxSheetModel): SheetExtractionResult {
  const fields: CommodityFieldMap = {};
  const hedgeBook: CommodityHedgeRow[] = [];
  const evalErrors: Array<{ sheet: string; address: string; code: string }> = [];
  const currencyVotes = new Map<string, number>();
  const sheetWarnings: string[] = [];
  const duplicateInstruments: Array<{ name: string; ref?: CommodityCellRef }> = [];
  const explicitSheetName = EXPLICIT_CMD_SHEET_RE.test(sheet.name);

  const byRow = new Map<number, XlsxCellModel[]>();
  let maxRow = 0;
  for (const cell of sheet.cells.values()) {
    if (cell.row > maxRow) maxRow = cell.row;
    const arr = byRow.get(cell.row);
    if (arr) arr.push(cell);
    else byRow.set(cell.row, [cell]);
    const rawStr = typeof cell.evaluatedValue === "string" ? cell.evaluatedValue.trim() : typeof cell.cachedValue === "string" ? cell.cachedValue.trim() : "";
    if (cell.rawType === "error" || cell.staleCheckStatus === "EVAL_ERROR" || (rawStr && EXCEL_ERR_RE.test(rawStr))) {
      evalErrors.push({ sheet: sheet.name, address: cell.address, code: rawStr || "#ERROR!" });
    }
  }
  for (const arr of byRow.values()) arr.sort((a, b) => a.col - b.col);

  let sheetScale = 1;
  let scaleBannerCurrency: string | undefined;
  let firstBannerCurrency: string | undefined;
  for (let r = 1; r <= Math.min(8, maxRow); r++) {
    const rowCells = byRow.get(r);
    if (!rowCells) continue;
    for (const c of rowCells) {
      const v = c.evaluatedValue !== undefined ? c.evaluatedValue : c.cachedValue;
      if (typeof v !== "string") continue;
      const sc = Number(detectScaleBanner(v));
      if (sheetScale === 1 && sc > 1) sheetScale = sc;
      // RT135-13: Strip benchmark per-unit tokens (EUR/TTF, EUR/MWh) before banner currency voting; prefer explicit scale-banner lines!
      const ccy = detectCurrencyFromText(v, true);
      if (ccy) {
        const isScaleLine = sc > 1 || BILLION_LABEL_RE.test(v) || MILLION_LABEL_RE.test(v) || THOUSAND_LABEL_RE.test(v) || EXACT_CCY_LABEL_RE.test(v);
        if (isScaleLine) {
          if (!scaleBannerCurrency) scaleBannerCurrency = ccy;
          currencyVotes.set(ccy, (currencyVotes.get(ccy) ?? 0) + 12);
        } else {
          if (!firstBannerCurrency) firstBannerCurrency = ccy;
          currencyVotes.set(ccy, (currencyVotes.get(ccy) ?? 0) + 2);
        }
      }
    }
  }

  // Also pre-vote explicit monetary cell currencies so majority wins if title lacks a scale banner
  const preCellVotes = new Map<string, number>();
  for (const cell of sheet.cells.values()) {
    const fmtCcy = cell.numFmt ? detectCurrencyFromNumFmt(cell.numFmt) : undefined;
    if (fmtCcy) preCellVotes.set(fmtCcy, (preCellVotes.get(fmtCcy) ?? 0) + 1);
    else {
      const rv = cell.evaluatedValue ?? cell.cachedValue;
      if (typeof rv === "string" && /\d/.test(rv) && !PRICE_PER_UNIT_RE.test(rv)) {
        const tc = detectCurrencyFromText(rv, true);
        if (tc) preCellVotes.set(tc, (preCellVotes.get(tc) ?? 0) + 1);
      }
    }
  }
  for (const [c, v] of preCellVotes.entries()) {
    currencyVotes.set(c, (currencyVotes.get(c) ?? 0) + v);
  }

  let sheetDominantCcy: string | undefined = scaleBannerCurrency;
  if (!sheetDominantCcy) {
    let bestV = 0;
    for (const [c, v] of currencyVotes.entries()) {
      if (v > bestV) {
        bestV = v;
        sheetDominantCcy = c;
      }
    }
    if (!sheetDominantCcy) sheetDominantCcy = firstBannerCurrency;
  }

  // Scored candidate hedge-book table detection
  interface BookColMap {
    headerRow: number;
    labelCol: number;
    hasExplicitLabel: boolean;
    score: number;
    typeCol?: number;
    volCol?: number;
    volScale: number;
    fixedCol?: number;
    mktCol?: number;
    notionalCol?: number;
    notionalScale?: number;
    mtmCol?: number;
    mtmScale?: number;
    realizedCol?: number;
    realizedScale?: number;
    effCol?: number;
  }

  const candidateBooks: BookColMap[] = [];
  for (let r = 1; r <= maxRow; r++) {
    const rowCells = byRow.get(r);
    if (!rowCells || rowCells.length < 4) continue;
    let labelCol: number | undefined;
    let hasExplicitLabel = false;
    let typeCol: number | undefined;
    let volCol: number | undefined;
    let volScale = 1;
    let fixedCol: number | undefined;
    let mktCol: number | undefined;
    let notionalCol: number | undefined;
    let notionalScale: number | undefined;
    let mtmCol: number | undefined;
    let mtmScale: number | undefined;
    let realizedCol: number | undefined;
    let realizedScale: number | undefined;
    let effCol: number | undefined;

    for (const c of rowCells) {
      const v = c.evaluatedValue !== undefined ? c.evaluatedValue : c.cachedValue;
      if (typeof v !== "string") continue;
      const h = normLabel(v);
      if (!h) continue;
      if (/\b(?:instrument|commodity|contract|position|hedge\s*id|counterparty|book)\b/.test(h) && labelCol === undefined) {
        labelCol = c.col;
        hasExplicitLabel = true;
      } else if (/\b(?:hedge\s*type|structure|type|product)\b/.test(h) && typeCol === undefined) {
        typeCol = c.col;
      } else if (/\b(?:volume|quantity|qty|bbls?|mmbbls?|mmbtu|mcf|bcf|mwh|gwh|twh|mt|contracts?)\b/.test(h) && !PRICE_PER_UNIT_RE.test(v) && volCol === undefined) {
        volCol = c.col;
        volScale = detectVolumeScaleFromLabel(v);
      } else if (/\b(?:fixed\s*price|swap\s*price|strike(?:\s*price)?|contract\s*price|hedge\s*price)\b/.test(h) && fixedCol === undefined) {
        fixedCol = c.col;
      } else if (/\b(?:forward\s*(?:curve\s*)?price|market\s*price|mark\s*price|spot\s*price|curve\s*price|mtm\s*price|mark[\s-]*to[\s-]*market\s*price)\b/.test(h) && mktCol === undefined) {
        mktCol = c.col;
      } else if (/\bnotional(?:\s*value|\s*amount)?\b/.test(h) && notionalCol === undefined) {
        notionalCol = c.col;
        notionalScale = detectUnitScaleFromLabel(v);
      } else if (/\b(?:unrealized\s*mtm|mtm(?:\s*fair\s*value|\s*value)?|fair\s*value|mark[\s-]*to[\s-]*market)\b/.test(h) && !/\bprice\b/.test(h) && !PRICE_PER_UNIT_RE.test(v) && mtmCol === undefined) {
        mtmCol = c.col;
        mtmScale = detectUnitScaleFromLabel(v);
      } else if (/\b(?:realized\s*(?:p&l|pnl|settlement|gain)|settlement\s*(?:p&l|pnl))\b/.test(h) && !PRICE_PER_UNIT_RE.test(v) && realizedCol === undefined) {
        realizedCol = c.col;
        realizedScale = detectUnitScaleFromLabel(v);
      } else if (/\b(?:effectiveness|asc\s*815|offset\s*ratio)\b/.test(h) && effCol === undefined) {
        effCol = c.col;
      }
    }

    const metricCols = [volCol, fixedCol, mktCol, notionalCol, mtmCol, realizedCol, effCol].filter((x) => x !== undefined).length;
    const hasCoreBookCol = mtmCol !== undefined || notionalCol !== undefined || (volCol !== undefined && fixedCol !== undefined);
    if (hasCoreBookCol && metricCols >= 3) {
      const score = metricCols * 3 + (hasExplicitLabel ? 25 : 0) + (typeCol !== undefined ? 10 : 0) + (mtmCol !== undefined ? 10 : 0);
      candidateBooks.push({
        headerRow: r,
        labelCol: labelCol ?? rowCells[0]!.col,
        hasExplicitLabel,
        score,
        typeCol,
        volCol,
        volScale,
        fixedCol,
        mktCol,
        notionalCol,
        notionalScale,
        mtmCol,
        mtmScale,
        realizedCol,
        realizedScale,
        effCol,
      });
    }
  }
  candidateBooks.sort((a, b) => b.score - a.score);
  const bookTable = candidateBooks[0];

  const bookRowNumbers = new Set<number>();
  if (bookTable) {
    bookRowNumbers.add(bookTable.headerRow);
    const seenInst = new Set<string>();
    const firstDataCol = Math.min(
      ...[bookTable.typeCol, bookTable.volCol, bookTable.fixedCol, bookTable.mktCol, bookTable.notionalCol, bookTable.mtmCol, bookTable.realizedCol, bookTable.effCol].filter(
        (x): x is number => x !== undefined,
      ),
    );
    let blankStreak = 0;

    for (let r = bookTable.headerRow + 1; r <= maxRow; r++) {
      const rowCells = byRow.get(r);
      if (!rowCells || rowCells.length === 0) {
        if (hedgeBook.length > 0) {
          blankStreak++;
          if (blankStreak > 1) break;
        }
        continue;
      }
      const byCol = new Map<number, XlsxCellModel>();
      for (const c of rowCells) byCol.set(c.col, c);

      let labelCell = byCol.get(bookTable.labelCol);
      let labelText =
        labelCell && typeof (labelCell.evaluatedValue ?? labelCell.cachedValue) === "string"
          ? String(labelCell.evaluatedValue ?? labelCell.cachedValue).trim()
          : "";
      if (isIndexMarkerCell(labelText)) {
        const alt = rowCells.find(
          (c) => c.col > bookTable.labelCol && c.col < firstDataCol && typeof (c.evaluatedValue ?? c.cachedValue) === "string",
        );
        if (alt) {
          labelCell = alt;
          labelText = String(alt.evaluatedValue ?? alt.cachedValue).trim();
        }
      }
      if (!labelText) {
        if (hedgeBook.length > 0) {
          blankStreak++;
          if (blankStreak > 1) break;
        }
        continue;
      }
      if (/\bsub[\s-]*totals?\b/i.test(labelText)) continue;
      if (isSummaryTotalRowLabel(labelText)) break;
      blankStreak = 0;

      const rowObj: CommodityHedgeRow = { instrumentName: labelText, row: r, refs: {} };
      const mkRef = (c: XlsxCellModel): CommodityCellRef => ({ sheet: sheet.name, address: c.address, label: labelText, sourceKind: "xlsx" });

      const acceptMoney = (c: XlsxCellModel, p: { value: number; currency?: string }): boolean => {
        if (p.currency) {
          if (!sheetDominantCcy) sheetDominantCcy = p.currency;
          else if (p.currency !== sheetDominantCcy) {
            sheetWarnings.push(`Ignored mixed-currency hedge book cell ${sheet.name}!${c.address} (${p.currency} vs ${sheetDominantCcy}).`);
            return false;
          }
          currencyVotes.set(p.currency, (currencyVotes.get(p.currency) ?? 0) + 1);
        }
        return true;
      };

      if (bookTable.typeCol !== undefined) {
        const c = byCol.get(bookTable.typeCol);
        const tv = c ? (c.evaluatedValue ?? c.cachedValue) : undefined;
        if (typeof tv === "string" && tv.trim()) rowObj.hedgeType = tv.trim();
      }
      if (bookTable.volCol !== undefined) {
        const c = byCol.get(bookTable.volCol);
        if (c) {
          const p = parseGenericBookCell(c, "VOL", sheetScale, undefined, bookTable.volScale);
          if (p) {
            rowObj.volume = p.value;
            rowObj.refs!.volume = mkRef(c);
          }
        }
      }
      if (bookTable.fixedCol !== undefined) {
        const c = byCol.get(bookTable.fixedCol);
        if (c) {
          const p = parseGenericBookCell(c, "PRICE", sheetScale);
          if (p) {
            rowObj.fixedPrice = p.value;
            rowObj.refs!.fixedPrice = mkRef(c);
          }
        }
      }
      if (bookTable.mktCol !== undefined) {
        const c = byCol.get(bookTable.mktCol);
        if (c) {
          const p = parseGenericBookCell(c, "PRICE", sheetScale);
          if (p) {
            rowObj.marketPrice = p.value;
            rowObj.refs!.marketPrice = mkRef(c);
          }
        }
      }
      if (bookTable.notionalCol !== undefined) {
        const c = byCol.get(bookTable.notionalCol);
        if (c) {
          const p = parseGenericBookCell(c, "MONEY", sheetScale, bookTable.notionalScale);
          if (p && acceptMoney(c, p)) {
            rowObj.notionalValue = p.value;
            rowObj.refs!.notionalValue = mkRef(c);
          }
        }
      }
      if (bookTable.mtmCol !== undefined) {
        const c = byCol.get(bookTable.mtmCol);
        if (c) {
          const p = parseGenericBookCell(c, "MONEY", sheetScale, bookTable.mtmScale);
          if (p && acceptMoney(c, p)) {
            rowObj.unrealizedMtm = p.value;
            rowObj.refs!.unrealizedMtm = mkRef(c);
          }
        }
      }
      if (bookTable.realizedCol !== undefined) {
        const c = byCol.get(bookTable.realizedCol);
        if (c) {
          const p = parseGenericBookCell(c, "MONEY", sheetScale, bookTable.realizedScale);
          if (p && acceptMoney(c, p)) {
            rowObj.realizedPnl = p.value;
            rowObj.refs!.realizedPnl = mkRef(c);
          }
        }
      }
      if (bookTable.effCol !== undefined) {
        const c = byCol.get(bookTable.effCol);
        if (c) {
          const p = parseGenericBookCell(c, "PCT", sheetScale);
          if (p) {
            rowObj.effectivenessPct = p.value;
            rowObj.refs!.effectivenessPct = mkRef(c);
          }
        }
      }

      const pop = [rowObj.volume, rowObj.fixedPrice, rowObj.marketPrice, rowObj.notionalValue, rowObj.unrealizedMtm, rowObj.realizedPnl, rowObj.effectivenessPct].filter(
        (x) => x !== undefined,
      ).length;
      if (pop >= 2) {
        const nk = normLabel(labelText);
        if (seenInst.has(nk)) {
          duplicateInstruments.push({ name: labelText, ref: labelCell ? mkRef(labelCell) : undefined });
        } else {
          seenInst.add(nk);
          hedgeBook.push(rowObj);
        }
        bookRowNumbers.add(r);
      } else if (hedgeBook.length > 0) {
        // RT135-10: Allow a single non-numeric section header row (e.g. "Natural Gas Hedges") inside the book!
        const hasAnyNum = rowCells.some((c) => typeof (c.evaluatedValue ?? c.cachedValue) === "number");
        if (!hasAnyNum && !classifyCommodityLabel(labelText)) {
          blankStreak++;
          if (blankStreak > 1) break;
          continue;
        }
        break;
      }
    }
  }

  // Second pass: key-value summary metrics
  for (let r = 1; r <= maxRow; r++) {
    if (bookRowNumbers.has(r)) continue;
    const rowCells = byRow.get(r);
    if (!rowCells || rowCells.length < 2) continue;

    let labelCell: XlsxCellModel | undefined;
    let labelText = "";
    for (const c of rowCells) {
      const v = c.evaluatedValue !== undefined ? c.evaluatedValue : c.cachedValue;
      if (typeof v !== "string") continue;
      const t = v.trim();
      if (!t || isIndexMarkerCell(t)) continue;
      labelCell = c;
      labelText = t;
      break;
    }
    if (!labelCell || !labelText) continue;

    const key = classifyCommodityLabel(labelText);
    if (!key) continue;

    for (const vc of rowCells) {
      if (vc.col <= labelCell.col) continue;
      const parsed = parseCommodityCellValue(vc, key, sheetScale, labelText);
      if (!parsed) continue;
      if (parsed.currency && !isNonMoneyKey(key)) {
        if (sheetDominantCcy && parsed.currency !== sheetDominantCcy) {
          sheetWarnings.push(`Ignored mixed-currency cell ${sheet.name}!${vc.address} (${parsed.currency} vs sheet currency ${sheetDominantCcy}).`);
          break;
        }
        if (!sheetDominantCcy) sheetDominantCcy = parsed.currency;
      }
      if (!fields[key]) {
        fields[key] = {
          value: parsed.value,
          rawValue: parsed.rawValue,
          isPctFormat: parsed.isPctFormat,
          ref: { sheet: sheet.name, address: vc.address, label: labelText, sourceKind: "xlsx" },
          label: labelText,
          col: vc.col,
          row: r,
          scale: sheetScale,
          currency: parsed.currency,
        };
        if (parsed.currency && !isNonMoneyKey(key)) {
          currencyVotes.set(parsed.currency, (currencyVotes.get(parsed.currency) ?? 0) + 2);
        }
      }
      break;
    }
  }

  const fieldKeys = Object.keys(fields) as Array<keyof CommodityFieldMap>;
  const anchorCount = fieldKeys.filter((k) => CMD_ANCHOR_KEYS.has(k)).length + (hedgeBook.length >= 2 ? 3 : 0);

  return {
    fields,
    fieldCount: fieldKeys.length,
    anchorCount,
    hedgeBook,
    evalErrors,
    currencyVotes,
    scale: sheetScale,
    sheetName: sheet.name,
    warnings: sheetWarnings,
    duplicateInstruments,
    explicitSheetName,
  };
}

interface PdfExtractionSummary {
  fields: CommodityFieldMap;
  fieldCount: number;
  anchorCount: number;
  hedgeBook: CommodityHedgeRow[];
  currencyVotes: Map<string, number>;
  warnings: string[];
  duplicateInstruments: Array<{ name: string; ref?: CommodityCellRef }>;
}

function extractFromPdf(pdfDoc: PdfExtractionResult, overrideCurrency?: string): PdfExtractionSummary {
  const fields: CommodityFieldMap = {};
  const hedgeBook: CommodityHedgeRow[] = [];
  const currencyVotes = new Map<string, number>();
  const warnings: string[] = [];
  const duplicateInstruments: Array<{ name: string; ref?: CommodityCellRef }> = [];
  const seenInst = new Set<string>();
  let primaryCcy: string | undefined = overrideCurrency?.toUpperCase();

  for (const tbl of pdfDoc.tables) {
    const tblScale = Number(tbl.bannerScale ?? 1n);
    const tblBannerText = [tbl.title ?? "", tbl.bannerText ?? "", ...(tbl.headers ?? [])].join(" ");
    const tblCcy = detectCurrencyFromText(tblBannerText, true);
    if (tblCcy) {
      if (!primaryCcy) primaryCcy = tblCcy;
      else if (tblCcy !== primaryCcy) {
        warnings.push(`Skipped secondary PDF table on Page ${tbl.page} denominated in ${tblCcy} (primary currency ${primaryCcy}).`);
        continue;
      }
      currencyVotes.set(tblCcy, (currencyVotes.get(tblCcy) ?? 0) + 1);
    }

    const hdrs = (tbl.headers ?? []).map((h) => normLabel(h));
    let volIdx = -1;
    let volScale = 1;
    let fixedIdx = -1;
    let mktIdx = -1;
    let notIdx = -1;
    let notColScale: number | undefined;
    let mtmIdx = -1;
    let mtmColScale: number | undefined;
    let realIdx = -1;
    let realColScale: number | undefined;
    let effIdx = -1;

    for (let i = 0; i < hdrs.length; i++) {
      const h = hdrs[i]!;
      const rawH = tbl.headers[i] ?? "";
      if (/\b(?:volume|quantity|qty|bbls?|mmbbls?|mmbtu|mcf|bcf|mwh|gwh|twh|mt)\b/.test(h) && !PRICE_PER_UNIT_RE.test(rawH) && volIdx < 0) {
        volIdx = i;
        volScale = detectVolumeScaleFromLabel(rawH);
      } else if (/\b(?:fixed\s*price|swap\s*price|strike)\b/.test(h) && fixedIdx < 0) fixedIdx = i;
      else if (/\b(?:forward\s*(?:curve\s*)?price|market\s*price|spot\s*price|mtm\s*price|mark[\s-]*to[\s-]*market\s*price)\b/.test(h) && mktIdx < 0) mktIdx = i;
      else if (/\bnotional\b/.test(h) && notIdx < 0) {
        notIdx = i;
        notColScale = detectUnitScaleFromLabel(rawH);
      } else if (/\b(?:unrealized\s*mtm|mtm|fair\s*value)\b/.test(h) && !/\bprice\b/.test(h) && !PRICE_PER_UNIT_RE.test(rawH) && mtmIdx < 0) {
        mtmIdx = i;
        mtmColScale = detectUnitScaleFromLabel(rawH);
      } else if (/\b(?:realized\s*(?:p&l|pnl|settlement)|settlement\s*(?:p&l|pnl))\b/.test(h) && !PRICE_PER_UNIT_RE.test(rawH) && realIdx < 0) {
        realIdx = i;
        realColScale = detectUnitScaleFromLabel(rawH);
      } else if (/\b(?:effectiveness|asc\s*815)\b/.test(h) && effIdx < 0) effIdx = i;
    }

    const metricCols = [volIdx, fixedIdx, mktIdx, notIdx, mtmIdx, realIdx, effIdx].filter((x) => x >= 0).length;
    const isPdfBookTable = metricCols >= 3 && (mtmIdx >= 0 || notIdx >= 0 || (volIdx >= 0 && fixedIdx >= 0));

    const parsePdfNum = (
      rawText: string,
      kind: "MONEY" | "PRICE" | "VOL" | "PCT" | "MULT",
      appliedScale?: bigint,
      volSc = 1,
      colHdrScale?: number,
    ): number | undefined => {
      const t = rawText.trim();
      if (!t || /^(?:—|–|-|n\/a|na|nr|none|nm)$/i.test(t)) return undefined;
      const isPctTxt = /%/.test(t);
      if (kind !== "PCT" && isPctTxt) return undefined;
      const cleaned =
        kind === "MULT"
          ? t.replace(/[x×]\s*$/i, "").trim()
          : kind === "PRICE"
            ? t.replace(/\/\s*(?:bbl|boe|mmbtu|mcf|mwh|kwh|mt|oz|lb|gal|bu|ton|gj|dth|therm|t)\b/i, "").trim()
            : t;
      const { text: normT, wordScale } = normalizeSpacedWordSuffix(cleaned);
      const parsed = parseFinancialNumber(normT, { bannerScale: 1n, allowYearLikeNumber: false });
      if (!parsed) return undefined;
      const num = Number(parsed.valueMicro) / 1_000_000;
      if (!Number.isFinite(num)) return undefined;
      if (kind === "PCT") return isPctTxt ? num : Math.abs(num) > 0 && Math.abs(num) <= 3.0 ? num * 100 : num;
      if (kind === "PRICE" || kind === "MULT") return num;
      const hasInline = parsed.scaleMultiplier > 1n || wordScale > 1;
      if (kind === "VOL") return num * (hasInline ? wordScale : volSc);
      const effSc = appliedScale !== undefined && appliedScale > 1n ? Number(appliedScale) : (colHdrScale ?? tblScale);
      return num * (hasInline ? wordScale : effSc);
    };

    for (let rIdx = 0; rIdx < tbl.rows.length; rIdx++) {
      const row = tbl.rows[rIdx]!;
      const label = row.label.trim();
      if (!label || isIndexMarkerCell(label)) continue;

      if (isPdfBookTable && !row.isSubtotal && !row.isTotal && !/\bsub[\s-]*totals?\b/i.test(label) && !isSummaryTotalRowLabel(label)) {
        const mkRef = (colName: string): CommodityCellRef => ({
          sheet: `PDF p.${tbl.page} (${colName})`,
          address: `R${rIdx + 1}`,
          label,
          sourceKind: "pdf",
        });
        const getCell = (idx: number) => (idx >= 0 ? row.cells.find((c) => c.colIndex === idx) : undefined);
        const checkCcy = (rawText: string): boolean => {
          const ccy = detectCurrencyFromText(rawText);
          if (!ccy) return true;
          if (!primaryCcy) {
            primaryCcy = ccy;
            currencyVotes.set(ccy, (currencyVotes.get(ccy) ?? 0) + 1);
            return true;
          }
          if (ccy !== primaryCcy) {
            warnings.push(`Ignored mixed-currency PDF hedge cell for "${label}" (${ccy} vs primary ${primaryCcy}).`);
            return false;
          }
          currencyVotes.set(ccy, (currencyVotes.get(ccy) ?? 0) + 1);
          return true;
        };

        const hr: CommodityHedgeRow = { instrumentName: label, row: rIdx + 1, refs: {} };
        const cVol = getCell(volIdx);
        if (cVol) {
          const v = parsePdfNum(cVol.rawText, "VOL", undefined, volScale);
          if (v !== undefined) {
            hr.volume = v;
            hr.refs!.volume = mkRef("Volume");
          }
        }
        const cFix = getCell(fixedIdx);
        if (cFix) {
          const v = parsePdfNum(cFix.rawText, "PRICE");
          if (v !== undefined) {
            hr.fixedPrice = v;
            hr.refs!.fixedPrice = mkRef("Fixed Price");
          }
        }
        const cMkt = getCell(mktIdx);
        if (cMkt) {
          const v = parsePdfNum(cMkt.rawText, "PRICE");
          if (v !== undefined) {
            hr.marketPrice = v;
            hr.refs!.marketPrice = mkRef("Market Price");
          }
        }
        const cNot = getCell(notIdx);
        if (cNot && checkCcy(cNot.rawText)) {
          const v = parsePdfNum(cNot.rawText, "MONEY", cNot.appliedScale, 1, notColScale);
          if (v !== undefined) {
            hr.notionalValue = v;
            hr.refs!.notionalValue = mkRef("Notional");
          }
        }
        const cMtm = getCell(mtmIdx);
        if (cMtm && checkCcy(cMtm.rawText)) {
          const v = parsePdfNum(cMtm.rawText, "MONEY", cMtm.appliedScale, 1, mtmColScale);
          if (v !== undefined) {
            hr.unrealizedMtm = v;
            hr.refs!.unrealizedMtm = mkRef("MtM");
          }
        }
        const cReal = getCell(realIdx);
        if (cReal && checkCcy(cReal.rawText)) {
          const v = parsePdfNum(cReal.rawText, "MONEY", cReal.appliedScale, 1, realColScale);
          if (v !== undefined) {
            hr.realizedPnl = v;
            hr.refs!.realizedPnl = mkRef("Realized P&L");
          }
        }
        const cEff = getCell(effIdx);
        if (cEff) {
          const v = parsePdfNum(cEff.rawText, "PCT");
          if (v !== undefined) {
            hr.effectivenessPct = v;
            hr.refs!.effectivenessPct = mkRef("Effectiveness");
          }
        }
        const pop = [hr.volume, hr.fixedPrice, hr.marketPrice, hr.notionalValue, hr.unrealizedMtm, hr.realizedPnl, hr.effectivenessPct].filter((x) => x !== undefined).length;
        if (pop >= 2) {
          const nk = normLabel(label);
          if (seenInst.has(nk)) {
            duplicateInstruments.push({ name: label, ref: mkRef("Instrument") });
          } else {
            seenInst.add(nk);
            hedgeBook.push(hr);
          }
          continue;
        }
      }

      const key = classifyCommodityLabel(label);
      if (!key || fields[key]) continue;
      for (const c of row.cells) {
        const rawText = c.rawText.trim();
        if (!rawText) continue;
        const cellCcy = detectCurrencyFromText(rawText);
        if (cellCcy && !isNonMoneyKey(key)) {
          if (!primaryCcy) primaryCcy = cellCcy;
          else if (cellCcy !== primaryCcy) {
            warnings.push(`Ignored PDF value for "${label}" in ${cellCcy} (primary currency ${primaryCcy}).`);
            break;
          }
          currencyVotes.set(cellCcy, (currencyVotes.get(cellCcy) ?? 0) + 2);
        }
        const kind = CMD_PCT_KEYS.has(key)
          ? "PCT"
          : CMD_PRICE_KEYS.has(key)
            ? "PRICE"
            : CMD_VOL_KEYS.has(key)
              ? "VOL"
              : CMD_MULT_KEYS.has(key)
                ? "MULT"
                : "MONEY";
        const labelScale = detectUnitScaleFromLabel(label);
        const appliedSc = labelScale ? BigInt(labelScale) : c.appliedScale;
        const val = parsePdfNum(rawText, kind, appliedSc, detectVolumeScaleFromLabel(label));
        if (val !== undefined && Number.isFinite(val)) {
          fields[key] = {
            value: val,
            rawValue: val,
            isPctFormat: /%/.test(rawText),
            ref: { sheet: `PDF p.${tbl.page}`, address: `R${rIdx + 1}`, label, sourceKind: "pdf" },
            label,
            col: 1,
            row: rIdx + 1,
            scale: tblScale,
            currency: cellCcy ?? tblCcy,
          };
          break;
        }
      }
    }
  }

  const fieldKeys = Object.keys(fields) as Array<keyof CommodityFieldMap>;
  const anchorCount = fieldKeys.filter((k) => CMD_ANCHOR_KEYS.has(k)).length + (hedgeBook.length >= 2 ? 3 : 0);

  return {
    fields,
    fieldCount: fieldKeys.length,
    anchorCount,
    hedgeBook,
    currencyVotes,
    warnings,
    duplicateInstruments,
  };
}

export function formatCommodityMoney(amount: number, currency = "USD"): string {
  if (!Number.isFinite(amount)) return "—";
  const sign = amount < 0 ? "-" : "";
  const abs = Math.abs(amount);
  const sym =
    currency === "EUR"
      ? "€"
      : currency === "GBP"
        ? "£"
        : currency === "JPY"
          ? "¥"
          : currency === "INR"
            ? "₹"
            : currency === "KRW"
              ? "₩"
              : currency === "CHF"
                ? "CHF "
                : currency === "USD"
                  ? "$"
                  : `${currency} `;
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(2)}K`;
  const zeroDec = /^(?:JPY|KRW|VND|CLP|IDR|HUF|ISK|TWD)$/i.test(currency);
  return `${sign}${sym}${abs.toFixed(zeroDec ? 0 : 2)}`;
}

function clampGrade(score: number): "A+" | "A" | "B" | "C" | "D" | "F" {
  if (score >= 95) return "A+";
  if (score >= 88) return "A";
  if (score >= 78) return "B";
  if (score >= 65) return "C";
  if (score >= 50) return "D";
  return "F";
}

export function runCommodityTradingVarAudit(
  input: CommodityAuditInput,
  options?: CommodityAuditOptions,
): CommodityAuditReport {
  const maxHedgePct = options?.maxHedgePct ?? 100.0;
  const minMarginCov = options?.minMarginCov ?? 1.5;
  const maxVarUtilPct = options?.maxVarUtilPct ?? 85.0;
  const maxStressPct = options?.maxStressPct ?? 50.0;
  const evaluatedAtIso = new Date().toISOString();
  const sourceName = input.sourceName || input.xlsxModel?.fileName || input.pdfDoc?.fileName || "Commodity Hedge Model";

  const warnings: string[] = [];
  const checks: CommodityAuditCheck[] = [];
  const mergedFields: CommodityFieldMap = {};
  let hedgeBook: CommodityHedgeRow[] = [];
  const allEvalErrors: Array<{ sheet: string; address: string; code: string }> = [];
  const duplicateInstruments: Array<{ name: string; ref?: CommodityCellRef }> = [];
  const currencyVotes = new Map<string, number>();
  let primarySheetName = "Commodity_Hedge";
  let totalAnchorCount = 0;

  if (input.xlsxModel && input.xlsxModel.sheets.length > 0) {
    const sheetResults: SheetExtractionResult[] = [];
    for (const sh of input.xlsxModel.sheets) {
      if (!sheetLooksLikeCommodity(sh)) continue;
      const res = extractFromXlsxSheet(sh);
      // RT135-01: Never pull zero-anchor unrelated tabs into evalErrors unless the tab has explicit commodity anchors or hedgeBook!
      const hasDomainEvidence = res.anchorCount > 0 || res.hedgeBook.length > 0;
      if (hasDomainEvidence || (res.explicitSheetName && res.fieldCount > 0)) {
        sheetResults.push(res);
      }
    }
    sheetResults.sort((a, b) => b.anchorCount + b.fieldCount + b.hedgeBook.length * 3 - (a.anchorCount + a.fieldCount + a.hedgeBook.length * 3));

    let primarySheetCcy: string | undefined = options?.currency?.toUpperCase();
    let acceptedAny = false;
    for (const sr of sheetResults) {
      let topCcy: string | undefined;
      let topVotes = 0;
      for (const [c, v] of sr.currencyVotes.entries()) {
        if (v > topVotes) {
          topVotes = v;
          topCcy = c;
        }
      }
      if (!acceptedAny) {
        if (primarySheetCcy && topCcy && topCcy !== primarySheetCcy) {
          warnings.push(`Isolated sheet "${sr.sheetName}" denominated in ${topCcy} (requested currency ${primarySheetCcy}).`);
          continue;
        }
        if (!primarySheetCcy) primarySheetCcy = topCcy ?? "__UNLABELED__";
        acceptedAny = true;
      } else {
        if (primarySheetCcy === "__UNLABELED__" && topCcy) {
          warnings.push(`Isolated secondary sheet "${sr.sheetName}" denominated in ${topCcy} from unlabeled primary sheet "${primarySheetName}".`);
          continue;
        }
        if (primarySheetCcy && primarySheetCcy !== "__UNLABELED__" && topCcy && topCcy !== primarySheetCcy) {
          warnings.push(`Isolated secondary sheet "${sr.sheetName}" denominated in ${topCcy} (primary currency ${primarySheetCcy}).`);
          continue;
        }
      }
      if (primarySheetName === "Commodity_Hedge") primarySheetName = sr.sheetName;
      for (const [c, v] of sr.currencyVotes.entries()) currencyVotes.set(c, (currencyVotes.get(c) ?? 0) + v);
      allEvalErrors.push(...sr.evalErrors);
      warnings.push(...sr.warnings);
      duplicateInstruments.push(...sr.duplicateInstruments);
      totalAnchorCount += sr.anchorCount;

      if (hedgeBook.length === 0 && sr.hedgeBook.length > 0) hedgeBook = sr.hedgeBook;
      for (const k of Object.keys(sr.fields) as Array<keyof CommodityFieldMap>) {
        const item = sr.fields[k];
        if (!item) continue;
        if (primarySheetCcy && primarySheetCcy !== "__UNLABELED__" && item.currency && !isNonMoneyKey(k) && item.currency !== primarySheetCcy) {
          warnings.push(`Ignored mixed-currency cell ${item.ref.sheet}!${item.ref.address} (${item.currency} vs primary ${primarySheetCcy}).`);
          continue;
        }
        if (!mergedFields[k]) mergedFields[k] = item;
      }
    }
  }

  // Automatic PDF fallback when XLSX has no commodity data
  if (totalAnchorCount < 2 && hedgeBook.length < 2 && allEvalErrors.length === 0 && input.pdfDoc && input.pdfDoc.tables.length > 0) {
    const pdfRes = extractFromPdf(input.pdfDoc, options?.currency);
    warnings.push(...pdfRes.warnings);
    duplicateInstruments.push(...pdfRes.duplicateInstruments);
    for (const k of Object.keys(pdfRes.fields) as Array<keyof CommodityFieldMap>) mergedFields[k] = pdfRes.fields[k];
    hedgeBook = pdfRes.hedgeBook;
    totalAnchorCount = pdfRes.anchorCount;
    for (const [c, v] of pdfRes.currencyVotes.entries()) currencyVotes.set(c, (currencyVotes.get(c) ?? 0) + v);
    primarySheetName = "PDF";
  }

  let currency = options?.currency?.toUpperCase() || "USD";
  if (!options?.currency) {
    let bestV = 0;
    for (const [c, v] of currencyVotes.entries()) {
      if (v > bestV) {
        bestV = v;
        currency = c;
      }
    }
  }

  if (totalAnchorCount < 2 && hedgeBook.length < 2 && !(allEvalErrors.length > 0 && totalAnchorCount >= 1)) {
    return {
      version: CROSSFOOT_VERSION,
      evaluatedAtIso,
      sourceName,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: { currency, commodityScore: 0, commodityGrade: "F" },
      hedgeBook: [],
      checks: [],
      warnings: [
        ...warnings,
        "No Institutional Commodity Trading, Energy Hedge Book, Basis, Mark-to-Market VaR, or Margin Liquidity schedule detected.",
      ],
    };
  }

  const scaleRef = Math.max(
    Math.abs(mergedFields.derivativeAssets?.value ?? 0),
    Math.abs(mergedFields.availableMarginLiquidity?.value ?? 0),
    Math.abs(mergedFields.varLimit?.value ?? 0),
    Math.abs(mergedFields.tradingRiskCapital?.value ?? 0),
    hedgeBook.reduce((s, r) => s + Math.abs(r.notionalValue ?? r.unrealizedMtm ?? 0), 0),
  );
  const moneyTol =
    options?.materiality !== undefined
      ? Math.max(0, options.materiality)
      : scaleRef >= 1e8
        ? 50_000
        : scaleRef >= 1e6
          ? 5_000
          : scaleRef >= 1e4
            ? 100
            : 1;
  const priceTol = 0.02;
  const pctTol = 0.15;

  let checkSeq = 1;
  const pushCheck = (c: Omit<CommodityAuditCheck, "id" | "severity" | "currency"> & { currency?: string }) => {
    const id = `CMD-${String(checkSeq++).padStart(2, "0")}`;
    const severity = c.status === "FAIL" ? "RED" : c.status === "WARNING" ? "AMBER" : "GREEN";
    checks.push({ ...c, id, severity, currency: c.currency ?? currency });
  };

  let criticalBreach = false;

  // ── 0. Fail-Closed Formula Integrity Gate ───────────────────────────────────
  const maxErrChecks = 15;
  for (let i = 0; i < Math.min(allEvalErrors.length, maxErrChecks); i++) {
    const err = allEvalErrors[i]!;
    criticalBreach = true;
    pushCheck({
      kind: "CMD_EVAL_ERROR",
      sheetName: err.sheet,
      category: "Formula Integrity Gate",
      title: `Live Formula Error at ${err.sheet}!${err.address}`,
      unit: "MULT",
      status: "FAIL",
      detail: `Cell ${err.sheet}!${err.address} evaluated to ${err.code}. Commodity VaR, hedge effectiveness, and margin liquidity cannot be certified with live formula errors.`,
      refs: [{ sheet: err.sheet, address: err.address, sourceKind: "xlsx" }],
    });
  }
  if (allEvalErrors.length > maxErrChecks) {
    warnings.push(`Formula Integrity Gate truncated at ${maxErrChecks} checks (${allEvalErrors.length - maxErrChecks} additional formula errors detected).`);
  }

  if (duplicateInstruments.length > 0) {
    const dupRefs = duplicateInstruments.map((d) => d.ref).filter((r): r is CommodityCellRef => Boolean(r));
    pushCheck({
      kind: "CMD_HEDGE_BASIS",
      sheetName: dupRefs[0]?.sheet ?? primarySheetName,
      category: "Hedge Book Integrity",
      title: "Duplicate Derivative Instrument Row Guard",
      unit: "MULT",
      status: "FAIL",
      detail: `Duplicate derivative rows detected (${Array.from(new Set(duplicateInstruments.map((d) => d.name))).join(", ")}), excluded from aggregation to prevent double-counted hedged volume and MtM.`,
      refs: dupRefs,
    });
  }

  const f = mergedFields;

  // Non-negativity domain guards
  const nonNegMoney: Array<[keyof CommodityFieldMap, string]> = [
    ["derivativeAssets", "Derivative Assets"],
    ["derivativeLiabilities", "Derivative Liabilities"],
    ["portfolioVar", "Portfolio VaR"],
    ["varLimit", "VaR Risk Limit"],
    ["expectedShortfallCvar", "Expected Shortfall (CVaR)"],
    ["stressTestLoss", "Stress Test Loss"],
    ["tradingRiskCapital", "Trading Risk Capital"],
    ["initialMarginPosted", "Initial Margin Posted"],
    ["availableMarginLiquidity", "Available Margin Liquidity"],
    ["adverseShockMarginCall", "Adverse Shock Margin Call"],
  ];
  for (const [k, label] of nonNegMoney) {
    const item = f[k];
    if (item && item.value < -1e-6) {
      if (k === "portfolioVar" || k === "expectedShortfallCvar" || k === "varLimit") criticalBreach = true;
      pushCheck({
        kind: k.includes("Margin") ? "CMD_MARGIN_LIQUIDITY" : "CMD_VAR_MTM",
        sheetName: item.ref.sheet,
        category: "Domain Integrity Guard",
        title: `Non-Negative ${label} Guard`,
        expectedValue: 0,
        actualValue: item.value,
        variance: item.value,
        unit: "MONEY",
        status: "FAIL",
        detail: `${label} is negative (${formatCommodityMoney(item.value, currency)}).`,
        refs: [item.ref],
      });
    }
  }
  for (const [k, label] of [
    ["forecastVolume", "Forecasted Exposure Volume"],
    ["hedgedVolume", "Hedged Volume"],
  ] as Array<[keyof CommodityFieldMap, string]>) {
    const item = f[k];
    if (item && item.value < -1e-6) {
      pushCheck({
        kind: "CMD_HEDGE_BASIS",
        sheetName: item.ref.sheet,
        category: "Domain Integrity Guard",
        title: `Non-Negative ${label} Guard`,
        expectedValue: 0,
        actualValue: item.value,
        variance: item.value,
        unit: "VOL",
        status: "FAIL",
        detail: `${label} is negative (${item.value.toLocaleString()}).`,
        refs: [item.ref],
      });
    }
  }

  // RT135-11: Propagate dominant volume scale if summary omits scale or book omits scale by an exact 1e3/1e6 factor
  const bookWithVolRaw = hedgeBook.filter((r) => r.volume !== undefined);
  if (bookWithVolRaw.length > 0 && f.hedgedVolume !== undefined && f.hedgedVolume.value > 0) {
    const rawSum = bookWithVolRaw.reduce((s, r) => s + (r.volume ?? 0), 0);
    if (rawSum > 0 && Number.isFinite(rawSum)) {
      const ratio = f.hedgedVolume.value / rawSum;
      for (const factor of [1e6, 1e3]) {
        if (Math.abs(ratio - factor) / factor < 0.002) {
          for (const hr of hedgeBook) {
            if (hr.volume !== undefined) hr.volume *= factor;
          }
          warnings.push(`Normalized unlabeled hedge-book volumes by ×${factor.toLocaleString()} to match summary volume units.`);
          break;
        }
      }
    }
  }

  // ── 1. Multi-Position Hedge Book Proofs & Aggregation ───────────────────────
  const bookWithVol = hedgeBook.filter((r) => r.volume !== undefined);
  const bookWithMtm = hedgeBook.filter((r) => r.unrealizedMtm !== undefined);
  const bookWithReal = hedgeBook.filter((r) => r.realizedPnl !== undefined);
  const sumBookVol = bookWithVol.reduce((s, r) => s + (r.volume ?? 0), 0);
  const sumBookMtm = bookWithMtm.reduce((s, r) => s + (r.unrealizedMtm ?? 0), 0);
  const sumBookReal = bookWithReal.reduce((s, r) => s + (r.realizedPnl ?? 0), 0);

  for (const hr of hedgeBook) {
    if (hr.volume !== undefined && hr.volume < -1e-6) {
      pushCheck({
        kind: "CMD_HEDGE_BASIS",
        sheetName: hr.refs?.volume?.sheet ?? primarySheetName,
        category: "Hedge Book Integrity",
        title: `${hr.instrumentName}: Non-Negative Contract Volume Guard`,
        expectedValue: 0,
        actualValue: hr.volume,
        variance: hr.volume,
        unit: "VOL",
        status: "FAIL",
        detail: `${hr.instrumentName} reports negative contract volume (${hr.volume}).`,
        refs: hr.refs?.volume ? [hr.refs.volume] : [],
      });
    }
    // RT135-09 + RT135-14: Check Notional on BOTH positive prices AND negative basis-swap fixed prices, with finite overflow guard!
    if (hr.volume !== undefined && hr.volume > 0 && hr.fixedPrice !== undefined && hr.fixedPrice !== 0 && hr.notionalValue !== undefined) {
      const expNotAbs = Math.abs(hr.volume * hr.fixedPrice);
      const actNotAbs = Math.abs(hr.notionalValue);
      const notFinite = Number.isFinite(expNotAbs) && Number.isFinite(actNotAbs);
      const diff = notFinite ? actNotAbs - expNotAbs : NaN;
      const notTol = notFinite ? Math.max(moneyTol, expNotAbs * 0.002) : 0;
      const pass = notFinite && !(hr.fixedPrice > 0 && hr.notionalValue < -moneyTol) && Math.abs(diff) <= notTol;
      pushCheck({
        kind: "CMD_HEDGE_BASIS",
        sheetName: hr.refs?.notionalValue?.sheet ?? primarySheetName,
        category: "Hedge Book Position Proofs",
        title: `${hr.instrumentName}: Notional === Volume × Fixed/Strike Price`,
        expectedValue: notFinite ? expNotAbs : undefined,
        actualValue: hr.notionalValue,
        variance: notFinite ? diff : undefined,
        unit: "MONEY",
        status: pass ? "PASS" : "FAIL",
        detail: !notFinite
          ? `${hr.instrumentName} Volume × Fixed Price overflowed finite precision — verify units and contract scale.`
          : pass
            ? `${hr.instrumentName} Notional ${formatCommodityMoney(hr.notionalValue, currency)} reconciles to |Volume × Fixed Price|.`
            : `${hr.instrumentName} Notional ${formatCommodityMoney(hr.notionalValue, currency)} disagrees with |Volume × Fixed Price| (${formatCommodityMoney(expNotAbs, currency)}) by ${formatCommodityMoney(diff, currency)}.`,
        refs: [hr.refs?.volume, hr.refs?.fixedPrice, hr.refs?.notionalValue].filter((r): r is CommodityCellRef => Boolean(r)),
      });
    }
    if (hr.effectivenessPct !== undefined) {
      const absEff = Math.abs(hr.effectivenessPct);
      const inCorridor = absEff >= 80 - pctTol && absEff <= 125 + pctTol;
      pushCheck({
        kind: "CMD_HEDGE_BASIS",
        sheetName: hr.refs?.effectivenessPct?.sheet ?? primarySheetName,
        category: "ASC 815 / IFRS 9 Effectiveness",
        title: `${hr.instrumentName}: ASC 815 Effectiveness Corridor (80%–125%)`,
        expectedValue: 100,
        actualValue: absEff,
        variance: absEff - 100,
        unit: "PCT",
        status: inCorridor ? "PASS" : "FAIL",
        detail: inCorridor
          ? `${hr.instrumentName} effectiveness ${hr.effectivenessPct.toFixed(1)}% (|${absEff.toFixed(1)}%|) qualifies inside the ASC 815 [80%, 125%] corridor.`
          : `HEDGE ACCOUNTING DISQUALIFIED: ${hr.instrumentName} effectiveness ${hr.effectivenessPct.toFixed(1)}% breaches the ASC 815 [80%, 125%] corridor!`,
        refs: hr.refs?.effectivenessPct ? [hr.refs.effectivenessPct] : [],
      });
    }
  }

  // Book-to-Portfolio Aggregation Footings
  if (bookWithVol.length >= 2 && bookWithVol.length === hedgeBook.length && f.hedgedVolume !== undefined) {
    const finiteVol = Number.isFinite(sumBookVol) && Number.isFinite(f.hedgedVolume.value);
    const volTol = finiteVol ? Math.max(1, Math.abs(sumBookVol) * 0.001) : 0;
    const diff = finiteVol ? f.hedgedVolume.value - sumBookVol : NaN;
    const pass = finiteVol && Math.abs(diff) <= volTol;
    pushCheck({
      kind: "CMD_HEDGE_BASIS",
      sheetName: f.hedgedVolume.ref.sheet,
      category: "Hedge Book Aggregation",
      title: "Total Hedged Volume Footing (Sum of Hedge Book)",
      expectedValue: finiteVol ? sumBookVol : undefined,
      actualValue: f.hedgedVolume.value,
      variance: finiteVol ? diff : undefined,
      unit: "VOL",
      status: pass ? "PASS" : "FAIL",
      detail: !finiteVol
        ? "Sum of hedge book volumes overflowed finite precision."
        : pass
          ? `Total Hedged Volume (${f.hedgedVolume.value.toLocaleString()}) foots across ${bookWithVol.length} derivative positions.`
          : `Total Hedged Volume (${f.hedgedVolume.value.toLocaleString()}) disagrees with sum of hedge book (${sumBookVol.toLocaleString()}).`,
      refs: [...bookWithVol.map((r) => r.refs?.volume).filter((x): x is CommodityCellRef => Boolean(x)), f.hedgedVolume.ref],
    });
  }
  const mtmFootTarget = f.unrealizedMtmChange ?? f.netDerivativeFairValue;
  const mtmFootLabel = f.unrealizedMtmChange ? "Unrealized MtM Change" : "Net Derivative Fair Value";
  if (bookWithMtm.length >= 2 && bookWithMtm.length === hedgeBook.length && mtmFootTarget !== undefined) {
    const diff = mtmFootTarget.value - sumBookMtm;
    const pass = Math.abs(diff) <= moneyTol;
    pushCheck({
      kind: "CMD_VAR_MTM",
      sheetName: mtmFootTarget.ref.sheet,
      category: "Hedge Book Aggregation",
      title: `${mtmFootLabel} Footing (Sum of Hedge Book MtM)`,
      expectedValue: sumBookMtm,
      actualValue: mtmFootTarget.value,
      variance: diff,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `${mtmFootLabel} ${formatCommodityMoney(mtmFootTarget.value, currency)} foots across ${bookWithMtm.length} derivative positions.`
        : `${mtmFootLabel} ${formatCommodityMoney(mtmFootTarget.value, currency)} disagrees with sum of book MtM (${formatCommodityMoney(sumBookMtm, currency)}) by ${formatCommodityMoney(diff, currency)}.`,
      refs: [...bookWithMtm.map((r) => r.refs?.unrealizedMtm).filter((x): x is CommodityCellRef => Boolean(x)), mtmFootTarget.ref],
    });
  }
  if (bookWithReal.length >= 2 && bookWithReal.length === hedgeBook.length && f.realizedHedgePnl !== undefined) {
    const diff = f.realizedHedgePnl.value - sumBookReal;
    const pass = Math.abs(diff) <= moneyTol;
    pushCheck({
      kind: "CMD_VAR_MTM",
      sheetName: f.realizedHedgePnl.ref.sheet,
      category: "Hedge Book Aggregation",
      title: "Realized Hedge Settlement P&L Footing (Sum of Book)",
      expectedValue: sumBookReal,
      actualValue: f.realizedHedgePnl.value,
      variance: diff,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Realized Hedge P&L ${formatCommodityMoney(f.realizedHedgePnl.value, currency)} foots across ${bookWithReal.length} positions.`
        : `Realized Hedge P&L ${formatCommodityMoney(f.realizedHedgePnl.value, currency)} disagrees with sum of book realized P&L (${formatCommodityMoney(sumBookReal, currency)}).`,
      refs: [...bookWithReal.map((r) => r.refs?.realizedPnl).filter((x): x is CommodityCellRef => Boolean(x)), f.realizedHedgePnl.ref],
    });
  }

  // ── 2. Hedge Ratio, Basis Differential, Net Realized Price, Collar & ASC 815 ─
  const effForecastVol = f.forecastVolume?.value;
  const effHedgedVol = f.hedgedVolume?.value ?? (bookWithVol.length === hedgeBook.length && hedgeBook.length > 0 ? sumBookVol : undefined);

  if (effForecastVol !== undefined && effHedgedVol !== undefined && f.unhedgedVolume !== undefined) {
    const expUnhedged = effForecastVol - effHedgedVol;
    const volTol = Math.max(1, Math.abs(effForecastVol) * 0.001);
    const diff = f.unhedgedVolume.value - expUnhedged;
    const pass = Math.abs(diff) <= volTol;
    pushCheck({
      kind: "CMD_HEDGE_BASIS",
      sheetName: f.unhedgedVolume.ref.sheet,
      category: "Physical Hedge Coverage",
      title: "Unhedged Volume Bridge (Forecast Exposure − Hedged Volume)",
      expectedValue: expUnhedged,
      actualValue: f.unhedgedVolume.value,
      variance: diff,
      unit: "VOL",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Unhedged Volume (${f.unhedgedVolume.value.toLocaleString()}) reconciles to Forecast Exposure − Hedged Volume.`
        : `Unhedged Volume (${f.unhedgedVolume.value.toLocaleString()}) disagrees with Forecast − Hedged (${expUnhedged.toLocaleString()}).`,
      refs: [f.forecastVolume?.ref, f.hedgedVolume?.ref, f.unhedgedVolume.ref].filter((r): r is CommodityCellRef => Boolean(r)),
    });
  }

  let effHedgeRatioPct = f.hedgeRatioPct?.value;
  if (effForecastVol !== undefined && effForecastVol === 0 && effHedgedVol !== undefined && effHedgedVol > 1e-6) {
    // RT135-20: Zero physical exposure with positive hedges is naked speculative exposure!
    criticalBreach = true;
    pushCheck({
      kind: "CMD_HEDGE_BASIS",
      sheetName: f.hedgedVolume?.ref.sheet ?? f.forecastVolume?.ref.sheet ?? primarySheetName,
      category: "Physical Hedge Coverage",
      title: `Over-Hedging / Speculative Exposure Gate (<= ${maxHedgePct.toFixed(1)}%)`,
      expectedValue: 0,
      actualValue: effHedgedVol,
      variance: effHedgedVol,
      unit: "VOL",
      status: "FAIL",
      detail: `NAKED SPECULATIVE EXPOSURE: Forecasted Physical Exposure is 0 while Hedged Volume is ${effHedgedVol.toLocaleString()} — derivatives lack underlying physical exposure and fail ASC 815 hedge accounting!`,
      refs: [f.forecastVolume?.ref, f.hedgedVolume?.ref].filter((r): r is CommodityCellRef => Boolean(r)),
    });
  } else if (effForecastVol !== undefined && effForecastVol > 0 && effHedgedVol !== undefined) {
    const compRatio = (effHedgedVol / effForecastVol) * 100;
    if (f.hedgeRatioPct !== undefined) {
      const diff = f.hedgeRatioPct.value - compRatio;
      const pass = Math.abs(diff) <= pctTol;
      pushCheck({
        kind: "CMD_HEDGE_BASIS",
        sheetName: f.hedgeRatioPct.ref.sheet,
        category: "Physical Hedge Coverage",
        title: "Hedge Ratio (%) Reconciliation (Hedged / Forecast Exposure)",
        expectedValue: compRatio,
        actualValue: f.hedgeRatioPct.value,
        variance: diff,
        unit: "PCT",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `Hedge Ratio ${f.hedgeRatioPct.value.toFixed(2)}% reconciles to Hedged / Forecast Exposure (${compRatio.toFixed(2)}%).`
          : `Reported Hedge Ratio ${f.hedgeRatioPct.value.toFixed(2)}% disagrees with computed ${compRatio.toFixed(2)}%.`,
        refs: [f.hedgedVolume?.ref, f.forecastVolume?.ref, f.hedgeRatioPct.ref].filter((r): r is CommodityCellRef => Boolean(r)),
      });
    } else {
      effHedgeRatioPct = compRatio;
    }
  }
  if (effHedgeRatioPct !== undefined) {
    const severeOver = effHedgeRatioPct > maxHedgePct + 10;
    const watchOver = !severeOver && effHedgeRatioPct > maxHedgePct + 0.05;
    if (severeOver) criticalBreach = true;
    pushCheck({
      kind: "CMD_HEDGE_BASIS",
      sheetName: f.hedgeRatioPct?.ref.sheet ?? f.hedgedVolume?.ref.sheet ?? primarySheetName,
      category: "Physical Hedge Coverage",
      title: `Over-Hedging / Speculative Exposure Gate (<= ${maxHedgePct.toFixed(1)}%)`,
      expectedValue: maxHedgePct,
      actualValue: effHedgeRatioPct,
      variance: effHedgeRatioPct - maxHedgePct,
      unit: "PCT",
      status: severeOver ? "FAIL" : watchOver ? "WARNING" : "PASS",
      detail: severeOver
        ? `OVER-HEDGED SPECULATIVE BREACH: Hedge Ratio ${effHedgeRatioPct.toFixed(1)}% exceeds ${maxHedgePct.toFixed(1)}% physical exposure by >10% — excess derivatives fail hedge accounting and create naked speculative exposure!`
        : watchOver
          ? `Slightly Over-Hedged (${effHedgeRatioPct.toFixed(1)}% > ${maxHedgePct.toFixed(1)}%) — verify physical production forecast and ASC 815 hedge designation.`
          : `Hedge Ratio ${effHedgeRatioPct.toFixed(1)}% is within the ${maxHedgePct.toFixed(1)}% physical exposure ceiling.`,
      refs: [f.hedgeRatioPct?.ref, f.hedgedVolume?.ref, f.forecastVolume?.ref].filter((r): r is CommodityCellRef => Boolean(r)),
    });
  }

  // Regional Basis Differential = Realized Spot − Benchmark Index
  let effBasis = f.basisDifferential?.value;
  if (f.realizedSpotPrice !== undefined && f.benchmarkIndexPrice !== undefined) {
    const compBasis = f.realizedSpotPrice.value - f.benchmarkIndexPrice.value;
    if (f.basisDifferential !== undefined) {
      const diff = f.basisDifferential.value - compBasis;
      const pass = Math.abs(diff) <= priceTol;
      pushCheck({
        kind: "CMD_HEDGE_BASIS",
        sheetName: f.basisDifferential.ref.sheet,
        category: "Basis & Realized Price Bridge",
        title: "Regional Basis Differential Proof (Realized Spot − Benchmark Index)",
        expectedValue: compBasis,
        actualValue: f.basisDifferential.value,
        variance: diff,
        unit: "PRICE",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `Basis Differential ${f.basisDifferential.value.toFixed(2)}/unit equals Realized Spot (${f.realizedSpotPrice.value.toFixed(2)}) − Benchmark Index (${f.benchmarkIndexPrice.value.toFixed(2)}).`
          : `Basis Differential ${f.basisDifferential.value.toFixed(2)}/unit disagrees with Spot − Benchmark (${compBasis.toFixed(2)}/unit).`,
        refs: [f.realizedSpotPrice.ref, f.benchmarkIndexPrice.ref, f.basisDifferential.ref],
      });
    } else {
      effBasis = compBasis;
    }
  }

  // Net Realized Price = Realized Spot + Hedge Settlement per Unit
  if (f.realizedSpotPrice !== undefined && f.hedgeSettlementPerUnit !== undefined && f.netRealizedPrice !== undefined) {
    const expNetPrice = f.realizedSpotPrice.value + f.hedgeSettlementPerUnit.value;
    const diff = f.netRealizedPrice.value - expNetPrice;
    const pass = Math.abs(diff) <= priceTol;
    pushCheck({
      kind: "CMD_HEDGE_BASIS",
      sheetName: f.netRealizedPrice.ref.sheet,
      category: "Basis & Realized Price Bridge",
      title: "Net Realized Price After Hedges Proof (Spot + Unit Hedge Settlement)",
      expectedValue: expNetPrice,
      actualValue: f.netRealizedPrice.value,
      variance: diff,
      unit: "PRICE",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Net Realized Price ${f.netRealizedPrice.value.toFixed(2)}/unit reconciles to Spot (${f.realizedSpotPrice.value.toFixed(2)}) + Hedge Settlement (${f.hedgeSettlementPerUnit.value.toFixed(2)}).`
        : `Net Realized Price ${f.netRealizedPrice.value.toFixed(2)}/unit disagrees with Spot + Hedge Settlement (${expNetPrice.toFixed(2)}/unit).`,
      refs: [f.realizedSpotPrice.ref, f.hedgeSettlementPerUnit.ref, f.netRealizedPrice.ref],
    });
  }

  // Collar / 3-Way Collar Strike Ordering Guard
  if (f.collarFloor !== undefined && f.collarCeiling !== undefined) {
    const inverted = f.collarCeiling.value < f.collarFloor.value - 1e-6;
    if (inverted) criticalBreach = true;
    pushCheck({
      kind: "CMD_HEDGE_BASIS",
      sheetName: f.collarCeiling.ref.sheet,
      category: "Collar Structure Integrity",
      title: "Collar Strike Ordering Guard (Ceiling >= Floor)",
      expectedValue: f.collarFloor.value,
      actualValue: f.collarCeiling.value,
      variance: f.collarCeiling.value - f.collarFloor.value,
      unit: "PRICE",
      status: inverted ? "FAIL" : "PASS",
      detail: inverted
        ? `INVERTED COLLAR STRIKES: Collar Ceiling (${f.collarCeiling.value.toFixed(2)}) is below Collar Floor (${f.collarFloor.value.toFixed(2)})!`
        : `Collar structure verified: Floor ${f.collarFloor.value.toFixed(2)} <= Ceiling ${f.collarCeiling.value.toFixed(2)}.`,
      refs: [f.collarFloor.ref, f.collarCeiling.ref],
    });
  }
  if (f.collarSubFloor !== undefined && f.collarFloor !== undefined) {
    const inverted = f.collarFloor.value < f.collarSubFloor.value - 1e-6;
    if (inverted) criticalBreach = true;
    pushCheck({
      kind: "CMD_HEDGE_BASIS",
      sheetName: f.collarSubFloor.ref.sheet,
      category: "Collar Structure Integrity",
      title: "3-Way Collar Sub-Floor Ordering Guard (Floor >= Sub-Floor)",
      expectedValue: f.collarSubFloor.value,
      actualValue: f.collarFloor.value,
      variance: f.collarFloor.value - f.collarSubFloor.value,
      unit: "PRICE",
      status: inverted ? "FAIL" : "PASS",
      detail: inverted
        ? `INVERTED 3-WAY COLLAR: Long Put Floor (${f.collarFloor.value.toFixed(2)}) is below Short Put Sub-Floor (${f.collarSubFloor.value.toFixed(2)})!`
        : `3-Way Collar verified: Sub-Floor ${f.collarSubFloor.value.toFixed(2)} <= Floor ${f.collarFloor.value.toFixed(2)}.`,
      refs: [f.collarSubFloor.ref, f.collarFloor.ref],
    });
  }

  // Portfolio ASC 815 Dollar-Offset Effectiveness Ratio (supports both signed -96% and unsigned +96% dollar-offset reporting!)
  let effEffectiveness = f.effectivenessRatioPct?.value;
  if (f.hedgeMtmChange !== undefined && f.hedgedItemFvChange !== undefined && Math.abs(f.hedgedItemFvChange.value) > 1e-6) {
    const compEff = (Math.abs(f.hedgeMtmChange.value) / Math.abs(f.hedgedItemFvChange.value)) * 100;
    if (f.effectivenessRatioPct !== undefined) {
      const absRep = Math.abs(f.effectivenessRatioPct.value);
      const diff = absRep - compEff;
      const pass = Number.isFinite(compEff) && Math.abs(diff) <= pctTol;
      pushCheck({
        kind: "CMD_HEDGE_BASIS",
        sheetName: f.effectivenessRatioPct.ref.sheet,
        category: "ASC 815 / IFRS 9 Effectiveness",
        title: "Dollar-Offset Effectiveness Ratio Proof (|ΔHedge MtM / ΔHedged Item FV|)",
        expectedValue: Number.isFinite(compEff) ? compEff : undefined,
        actualValue: absRep,
        variance: Number.isFinite(diff) ? diff : undefined,
        unit: "PCT",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `Effectiveness Ratio ${f.effectivenessRatioPct.value.toFixed(2)}% (|${absRep.toFixed(2)}%|) matches |ΔHedge MtM / ΔHedged Item FV| (${compEff.toFixed(2)}%).`
          : `Reported Effectiveness Ratio ${f.effectivenessRatioPct.value.toFixed(2)}% disagrees with Dollar-Offset (${compEff.toFixed(2)}%).`,
        refs: [f.hedgeMtmChange.ref, f.hedgedItemFvChange.ref, f.effectivenessRatioPct.ref],
      });
    } else {
      effEffectiveness = compEff;
    }
  }
  if (effEffectiveness !== undefined) {
    const absEff = Math.abs(effEffectiveness);
    const inCorridor = Number.isFinite(absEff) && absEff >= 80 - pctTol && absEff <= 125 + pctTol;
    pushCheck({
      kind: "CMD_HEDGE_BASIS",
      sheetName: f.effectivenessRatioPct?.ref.sheet ?? f.hedgeMtmChange?.ref.sheet ?? primarySheetName,
      category: "ASC 815 / IFRS 9 Effectiveness",
      title: "ASC 815 / IFRS 9 Highly-Effective Corridor Gate (80%–125%)",
      expectedValue: 100,
      actualValue: absEff,
      variance: absEff - 100,
      unit: "PCT",
      status: inCorridor ? "PASS" : "FAIL",
      detail: inCorridor
        ? `Portfolio Effectiveness Ratio ${effEffectiveness.toFixed(2)}% (|${absEff.toFixed(2)}%|) qualifies inside the ASC 815 [80%, 125%] corridor.`
        : `HEDGE ACCOUNTING DISQUALIFIED: Effectiveness Ratio ${effEffectiveness.toFixed(2)}% breaches the ASC 815 [80%, 125%] corridor — MtM gains/losses must flow directly to P&L!`,
      refs: [f.effectivenessRatioPct?.ref, f.hedgeMtmChange?.ref, f.hedgedItemFvChange?.ref].filter((r): r is CommodityCellRef => Boolean(r)),
    });
  }

  // ── 3. Mark-to-Market P&L Bridge, VaR & Expected Shortfall (CVaR) ───────────
  if (f.realizedHedgePnl !== undefined && f.unrealizedMtmChange !== undefined && f.totalHedgePnl !== undefined) {
    const expTot = f.realizedHedgePnl.value + f.unrealizedMtmChange.value;
    const diff = f.totalHedgePnl.value - expTot;
    const pass = Math.abs(diff) <= moneyTol;
    pushCheck({
      kind: "CMD_VAR_MTM",
      sheetName: f.totalHedgePnl.ref.sheet,
      category: "Mark-to-Market P&L Bridge",
      title: "Total Hedge & Trading P&L Footing (Realized + Unrealized MtM)",
      expectedValue: expTot,
      actualValue: f.totalHedgePnl.value,
      variance: diff,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Total Hedge P&L ${formatCommodityMoney(f.totalHedgePnl.value, currency)} reconciles to Realized (${formatCommodityMoney(f.realizedHedgePnl.value, currency)}) + Unrealized MtM (${formatCommodityMoney(f.unrealizedMtmChange.value, currency)}).`
        : `Total Hedge P&L ${formatCommodityMoney(f.totalHedgePnl.value, currency)} leaks ${formatCommodityMoney(diff, currency)} vs Realized + Unrealized (${formatCommodityMoney(expTot, currency)}).`,
      refs: [f.realizedHedgePnl.ref, f.unrealizedMtmChange.ref, f.totalHedgePnl.ref],
    });
  }

  if (f.derivativeAssets !== undefined && f.derivativeLiabilities !== undefined && f.netDerivativeFairValue !== undefined) {
    const rawCva = f.cvaDvaAdjustment?.value ?? 0;
    const cvaLbl = f.cvaDvaAdjustment?.label ?? "";
    // RT135-08: Support Big-4 "Less: CVA / DVA Adjustment" positive-deduction convention alongside signed negative CVA!
    const isDeductiveCva = /\b(?:less|deduct(?:ion)?)\s*:|\bcva\s*(?:\/\s*dva)?\s*(?:deduction|charge|reserve)\b/i.test(cvaLbl);
    const signedCva = isDeductiveCva && rawCva > 0 ? -rawCva : rawCva;
    const expNet = f.derivativeAssets.value - f.derivativeLiabilities.value + signedCva;
    const diff = f.netDerivativeFairValue.value - expNet;
    const pass = Number.isFinite(expNet) && Math.abs(diff) <= moneyTol;
    pushCheck({
      kind: "CMD_VAR_MTM",
      sheetName: f.netDerivativeFairValue.ref.sheet,
      category: "Mark-to-Market P&L Bridge",
      title: "Net Derivative Fair Value Bridge (Assets − Liabilities + CVA/DVA)",
      expectedValue: Number.isFinite(expNet) ? expNet : undefined,
      actualValue: f.netDerivativeFairValue.value,
      variance: Number.isFinite(diff) ? diff : undefined,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Net Derivative Fair Value ${formatCommodityMoney(f.netDerivativeFairValue.value, currency)} reconciles to Derivative Assets − Liabilities${signedCva !== 0 ? ` + CVA/DVA (${formatCommodityMoney(signedCva, currency)})` : ""}.`
        : `Net Derivative Fair Value ${formatCommodityMoney(f.netDerivativeFairValue.value, currency)} disagrees with Assets − Liabilities${signedCva !== 0 ? " + CVA/DVA" : ""} (${formatCommodityMoney(expNet, currency)}).`,
      refs: [f.derivativeAssets.ref, f.derivativeLiabilities.ref, f.cvaDvaAdjustment?.ref, f.netDerivativeFairValue.ref].filter((r): r is CommodityCellRef => Boolean(r)),
    });
  }

  // Portfolio VaR Limit Compliance Gate (RT135-20: also fail closed when VaR Limit === 0 and Portfolio VaR > 0!)
  let effVarUtil = f.varUtilizationPct?.value;
  if (f.portfolioVar !== undefined && f.varLimit !== undefined && f.varLimit.value === 0 && f.portfolioVar.value > moneyTol) {
    criticalBreach = true;
    pushCheck({
      kind: "CMD_VAR_MTM",
      sheetName: f.portfolioVar.ref.sheet,
      category: "Value-at-Risk (VaR) Governance",
      title: "Trading Desk VaR Limit Compliance Gate (VaR <= Limit)",
      expectedValue: 0,
      actualValue: f.portfolioVar.value,
      variance: f.portfolioVar.value,
      unit: "MONEY",
      status: "FAIL",
      detail: `VAR LIMIT BREACH (ZERO LIMIT): Portfolio VaR ${formatCommodityMoney(f.portfolioVar.value, currency)} exceeds Desk Limit of $0 — unauthorized trading exposure!`,
      refs: [f.portfolioVar.ref, f.varLimit.ref],
    });
  } else if (f.portfolioVar !== undefined && f.varLimit !== undefined && f.varLimit.value > 0) {
    const compUtil = (f.portfolioVar.value / f.varLimit.value) * 100;
    if (f.varUtilizationPct !== undefined) {
      const diff = f.varUtilizationPct.value - compUtil;
      const pass = Math.abs(diff) <= pctTol;
      pushCheck({
        kind: "CMD_VAR_MTM",
        sheetName: f.varUtilizationPct.ref.sheet,
        category: "Value-at-Risk (VaR) Governance",
        title: "VaR Limit Utilization (%) Reconciliation",
        expectedValue: compUtil,
        actualValue: f.varUtilizationPct.value,
        variance: diff,
        unit: "PCT",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `VaR Utilization ${f.varUtilizationPct.value.toFixed(2)}% reconciles to Portfolio VaR / VaR Limit (${compUtil.toFixed(2)}%).`
          : `Reported VaR Utilization ${f.varUtilizationPct.value.toFixed(2)}% disagrees with computed ${compUtil.toFixed(2)}%.`,
        refs: [f.portfolioVar.ref, f.varLimit.ref, f.varUtilizationPct.ref],
      });
    } else {
      effVarUtil = compUtil;
    }

    const breached = f.portfolioVar.value > f.varLimit.value + moneyTol;
    const highUtil = !breached && compUtil > maxVarUtilPct + 1e-6;
    if (breached) criticalBreach = true;
    pushCheck({
      kind: "CMD_VAR_MTM",
      sheetName: f.portfolioVar.ref.sheet,
      category: "Value-at-Risk (VaR) Governance",
      title: "Trading Desk VaR Limit Compliance Gate (VaR <= Limit)",
      expectedValue: f.varLimit.value,
      actualValue: f.portfolioVar.value,
      variance: f.portfolioVar.value - f.varLimit.value,
      unit: "MONEY",
      status: breached ? "FAIL" : highUtil ? "WARNING" : "PASS",
      detail: breached
        ? `VAR LIMIT BREACH: Portfolio VaR ${formatCommodityMoney(f.portfolioVar.value, currency)} exceeds Desk Limit ${formatCommodityMoney(f.varLimit.value, currency)} (${compUtil.toFixed(1)}% utilization) — immediate Risk Committee escalation & position reduction required!`
        : highUtil
          ? `HIGH VAR UTILIZATION: Portfolio VaR is at ${compUtil.toFixed(1)}% of Limit (> ${maxVarUtilPct.toFixed(0)}% early-warning threshold).`
          : `Portfolio VaR ${formatCommodityMoney(f.portfolioVar.value, currency)} is comfortably within Desk Limit ${formatCommodityMoney(f.varLimit.value, currency)} (${compUtil.toFixed(1)}% utilization).`,
      refs: [f.portfolioVar.ref, f.varLimit.ref],
    });
  }

  // Expected Shortfall (CVaR) >= Portfolio VaR Coherence Guard
  if (f.portfolioVar !== undefined && f.expectedShortfallCvar !== undefined) {
    const invalid = f.expectedShortfallCvar.value < f.portfolioVar.value - moneyTol;
    if (invalid) criticalBreach = true;
    pushCheck({
      kind: "CMD_VAR_MTM",
      sheetName: f.expectedShortfallCvar.ref.sheet,
      category: "Value-at-Risk (VaR) Governance",
      title: "Expected Shortfall (CVaR) >= Portfolio VaR Coherence Guard",
      expectedValue: f.portfolioVar.value,
      actualValue: f.expectedShortfallCvar.value,
      variance: f.expectedShortfallCvar.value - f.portfolioVar.value,
      unit: "MONEY",
      status: invalid ? "FAIL" : "PASS",
      detail: invalid
        ? `MATHEMATICALLY IMPOSSIBLE TAIL RISK: Expected Shortfall (CVaR ${formatCommodityMoney(f.expectedShortfallCvar.value, currency)}) is LESS than Portfolio VaR (${formatCommodityMoney(f.portfolioVar.value, currency)})!`
        : `Expected Shortfall (CVaR ${formatCommodityMoney(f.expectedShortfallCvar.value, currency)}) >= Portfolio VaR (${formatCommodityMoney(f.portfolioVar.value, currency)}) coherence verified.`,
      refs: [f.portfolioVar.ref, f.expectedShortfallCvar.ref],
    });
  }

  // Stress Test Loss vs Trading Risk Capital
  if (f.stressTestLoss !== undefined && f.tradingRiskCapital !== undefined && f.tradingRiskCapital.value > 0) {
    const stressPct = (f.stressTestLoss.value / f.tradingRiskCapital.value) * 100;
    const highStress = stressPct > maxStressPct + 1e-6;
    pushCheck({
      kind: "CMD_VAR_MTM",
      sheetName: f.stressTestLoss.ref.sheet,
      category: "Value-at-Risk (VaR) Governance",
      title: `Stress Test Loss vs Trading Risk Capital (<= ${maxStressPct.toFixed(0)}%)`,
      expectedValue: maxStressPct,
      actualValue: stressPct,
      variance: stressPct - maxStressPct,
      unit: "PCT",
      status: highStress ? "WARNING" : "PASS",
      detail: highStress
        ? `Adverse Commodity Stress Loss (${formatCommodityMoney(f.stressTestLoss.value, currency)}) consumes ${stressPct.toFixed(1)}% of Trading Risk Capital (> ${maxStressPct.toFixed(0)}% threshold).`
        : `Adverse Stress Loss consumes ${stressPct.toFixed(1)}% of Trading Risk Capital (within ${maxStressPct.toFixed(0)}% tolerance).`,
      refs: [f.stressTestLoss.ref, f.tradingRiskCapital.ref],
    });
  }

  // ── 4. Collateral Margin, Margin Call & Liquidity Coverage ──────────────────
  const computedTotalMargin =
    f.initialMarginPosted !== undefined && f.variationMarginPosted !== undefined
      ? f.initialMarginPosted.value + f.variationMarginPosted.value
      : f.totalMarginPosted?.value;
  const effTotalMargin = f.totalMarginPosted?.value ?? computedTotalMargin;

  if (f.initialMarginPosted !== undefined && f.variationMarginPosted !== undefined && f.totalMarginPosted !== undefined) {
    const expTotM = f.initialMarginPosted.value + f.variationMarginPosted.value;
    const diff = f.totalMarginPosted.value - expTotM;
    const pass = Math.abs(diff) <= moneyTol;
    pushCheck({
      kind: "CMD_MARGIN_LIQUIDITY",
      sheetName: f.totalMarginPosted.ref.sheet,
      category: "Margin & Collateral Liquidity",
      title: "Total Collateral Margin Footing (Initial Margin + Variation Margin)",
      expectedValue: expTotM,
      actualValue: f.totalMarginPosted.value,
      variance: diff,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Total Margin Posted ${formatCommodityMoney(f.totalMarginPosted.value, currency)} equals Initial Margin (${formatCommodityMoney(f.initialMarginPosted.value, currency)}) + Variation Margin (${formatCommodityMoney(f.variationMarginPosted.value, currency)}).`
        : `Total Margin Posted ${formatCommodityMoney(f.totalMarginPosted.value, currency)} disagrees with IM + VM (${formatCommodityMoney(expTotM, currency)}) by ${formatCommodityMoney(diff, currency)}.`,
      refs: [f.initialMarginPosted.ref, f.variationMarginPosted.ref, f.totalMarginPosted.ref],
    });
  }

  let effMarginHeadroom = f.marginHeadroom?.value;
  if (f.availableMarginLiquidity !== undefined && effTotalMargin !== undefined) {
    const compHead = f.availableMarginLiquidity.value - effTotalMargin;
    if (f.marginHeadroom !== undefined) {
      const diff = f.marginHeadroom.value - compHead;
      const pass = Math.abs(diff) <= moneyTol;
      pushCheck({
        kind: "CMD_MARGIN_LIQUIDITY",
        sheetName: f.marginHeadroom.ref.sheet,
        category: "Margin & Collateral Liquidity",
        title: "Margin Liquidity Headroom Bridge (Available Liquidity − Total Margin)",
        expectedValue: compHead,
        actualValue: f.marginHeadroom.value,
        variance: diff,
        unit: "MONEY",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `Margin Headroom ${formatCommodityMoney(f.marginHeadroom.value, currency)} reconciles to Available Liquidity − Total Margin Posted.`
          : `Margin Headroom ${formatCommodityMoney(f.marginHeadroom.value, currency)} disagrees with Available Liquidity − Total Margin (${formatCommodityMoney(compHead, currency)}).`,
        refs: [f.availableMarginLiquidity.ref, f.totalMarginPosted?.ref, f.marginHeadroom.ref].filter((r): r is CommodityCellRef => Boolean(r)),
      });
    } else {
      effMarginHeadroom = compHead;
    }
  }

  let effMarginCov = f.marginCoverageRatio?.value;
  if (f.availableMarginLiquidity !== undefined && effTotalMargin !== undefined && effTotalMargin > 0) {
    const compCov = f.availableMarginLiquidity.value / effTotalMargin;
    if (f.marginCoverageRatio !== undefined) {
      const diff = f.marginCoverageRatio.value - compCov;
      const pass = Math.abs(diff) <= 0.02;
      pushCheck({
        kind: "CMD_MARGIN_LIQUIDITY",
        sheetName: f.marginCoverageRatio.ref.sheet,
        category: "Margin & Collateral Liquidity",
        title: "Margin Coverage Ratio (×) Reconciliation",
        expectedValue: compCov,
        actualValue: f.marginCoverageRatio.value,
        variance: diff,
        unit: "MULT",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `Margin Coverage Ratio ${f.marginCoverageRatio.value.toFixed(2)}× reconciles to Available Liquidity / Total Margin (${compCov.toFixed(2)}×).`
          : `Reported Margin Coverage ${f.marginCoverageRatio.value.toFixed(2)}× disagrees with Available Liquidity / Total Margin (${compCov.toFixed(2)}×).`,
        refs: [f.availableMarginLiquidity.ref, f.totalMarginPosted?.ref, f.marginCoverageRatio.ref].filter((r): r is CommodityCellRef => Boolean(r)),
      });
    } else {
      effMarginCov = compCov;
    }
  }
  if (effMarginCov !== undefined) {
    const deficit = effMarginCov < 1.0 - 1e-6;
    const watch = !deficit && effMarginCov < minMarginCov - 1e-6;
    if (deficit) criticalBreach = true;
    pushCheck({
      kind: "CMD_MARGIN_LIQUIDITY",
      sheetName: f.marginCoverageRatio?.ref.sheet ?? f.availableMarginLiquidity?.ref.sheet ?? primarySheetName,
      category: "Margin & Collateral Liquidity",
      title: `Margin Call Liquidity Coverage Gate (>= ${minMarginCov.toFixed(2)}×)`,
      expectedValue: minMarginCov,
      actualValue: effMarginCov,
      variance: effMarginCov - minMarginCov,
      unit: "MULT",
      status: deficit ? "FAIL" : watch ? "WARNING" : "PASS",
      detail: deficit
        ? `CRITICAL MARGIN CALL LIQUIDITY DEFICIT: Margin Coverage is only ${effMarginCov.toFixed(2)}× (<1.00×) — available liquidity cannot cover posted exchange/OTC collateral!`
        : watch
          ? `Thin Margin Coverage (${effMarginCov.toFixed(2)}× < ${minMarginCov.toFixed(2)}× buffer) — verify revolving credit/LC capacity for volatility spikes.`
          : `Margin Coverage ${effMarginCov.toFixed(2)}× clears the ${minMarginCov.toFixed(2)}× liquidity threshold.`,
      refs: [f.marginCoverageRatio?.ref, f.availableMarginLiquidity?.ref, f.totalMarginPosted?.ref].filter((r): r is CommodityCellRef => Boolean(r)),
    });
  }

  // Adverse Price Shock Margin Call Stress Gate
  if (f.availableMarginLiquidity !== undefined && effTotalMargin !== undefined && f.adverseShockMarginCall !== undefined) {
    const postShockReq = effTotalMargin + f.adverseShockMarginCall.value;
    const postShockHeadroom = f.availableMarginLiquidity.value - postShockReq;
    const failsShock = !Number.isFinite(postShockReq) || postShockHeadroom < -moneyTol;
    if (failsShock) criticalBreach = true;
    pushCheck({
      kind: "CMD_MARGIN_LIQUIDITY",
      sheetName: f.adverseShockMarginCall.ref.sheet,
      category: "Margin & Collateral Liquidity",
      title: "Adverse Price-Shock Margin Call Absorption Gate",
      expectedValue: postShockReq,
      actualValue: f.availableMarginLiquidity.value,
      variance: postShockHeadroom,
      unit: "MONEY",
      status: failsShock ? "FAIL" : "PASS",
      detail: failsShock
        ? `SHOCK MARGIN LIQUIDITY SHORTFALL: Available Liquidity (${formatCommodityMoney(f.availableMarginLiquidity.value, currency)}) falls ${formatCommodityMoney(Math.abs(postShockHeadroom), currency)} short of Total Margin + Shock Call (${formatCommodityMoney(postShockReq, currency)})!`
        : `Available Margin Liquidity (${formatCommodityMoney(f.availableMarginLiquidity.value, currency)}) absorbs the ${formatCommodityMoney(f.adverseShockMarginCall.value, currency)} adverse shock margin call with ${formatCommodityMoney(postShockHeadroom, currency)} remaining headroom.`,
      refs: [f.availableMarginLiquidity.ref, f.totalMarginPosted?.ref, f.adverseShockMarginCall.ref].filter((r): r is CommodityCellRef => Boolean(r)),
    });
  }

  if (checks.length === 0) {
    return {
      version: CROSSFOOT_VERSION,
      evaluatedAtIso,
      sourceName,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: { currency, commodityScore: 0, commodityGrade: "F" },
      hedgeBook,
      checks: [],
      warnings: [...warnings, "Commodity/hedging fields detected, but insufficient paired data to execute deterministic proofs."],
    };
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: CommodityAuditReport["overallStatus"] = failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  let commodityScore = Math.max(0, Math.min(100, Math.round(100 - failCount * 16 - warningCount * 5)));
  if (criticalBreach) commodityScore = Math.min(commodityScore, 40);
  const commodityGrade = clampGrade(commodityScore);

  const metrics: CommodityMetrics = {
    currency,
    forecastVolume: effForecastVol,
    hedgedVolume: effHedgedVol,
    unhedgedVolume: f.unhedgedVolume?.value,
    hedgeRatioPct: effHedgeRatioPct,
    benchmarkIndexPrice: f.benchmarkIndexPrice?.value,
    realizedSpotPrice: f.realizedSpotPrice?.value,
    basisDifferential: effBasis,
    hedgeSettlementPerUnit: f.hedgeSettlementPerUnit?.value,
    netRealizedPrice: f.netRealizedPrice?.value,
    collarSubFloor: f.collarSubFloor?.value,
    collarFloor: f.collarFloor?.value,
    collarCeiling: f.collarCeiling?.value,
    hedgeMtmChange: f.hedgeMtmChange?.value,
    hedgedItemFvChange: f.hedgedItemFvChange?.value,
    effectivenessRatioPct: effEffectiveness,
    realizedHedgePnl: f.realizedHedgePnl?.value,
    unrealizedMtmChange: f.unrealizedMtmChange?.value,
    totalHedgePnl: f.totalHedgePnl?.value,
    derivativeAssets: f.derivativeAssets?.value,
    derivativeLiabilities: f.derivativeLiabilities?.value,
    cvaDvaAdjustment: f.cvaDvaAdjustment?.value,
    netDerivativeFairValue: f.netDerivativeFairValue?.value,
    portfolioVar: f.portfolioVar?.value,
    varLimit: f.varLimit?.value,
    varUtilizationPct: effVarUtil,
    expectedShortfallCvar: f.expectedShortfallCvar?.value,
    stressTestLoss: f.stressTestLoss?.value,
    tradingRiskCapital: f.tradingRiskCapital?.value,
    initialMarginPosted: f.initialMarginPosted?.value,
    variationMarginPosted: f.variationMarginPosted?.value,
    totalMarginPosted: effTotalMargin,
    availableMarginLiquidity: f.availableMarginLiquidity?.value,
    marginHeadroom: effMarginHeadroom,
    marginCoverageRatio: effMarginCov,
    adverseShockMarginCall: f.adverseShockMarginCall?.value,
    commodityScore,
    commodityGrade,
  };

  return {
    version: CROSSFOOT_VERSION,
    evaluatedAtIso,
    sourceName,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics,
    hedgeBook,
    checks,
    warnings,
  };
}

export function renderCommodityTradingVarMarkdown(
  report: CommodityAuditReport,
  engagement?: EngagementMetadata,
): string {
  const esc = (s: string) =>
    s
      .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u202A-\u202E\u2060-\u2069\uFEFF]/g, "")
      .replace(/[\r\n\u2028\u2029]+/g, " ")
      .replace(/\\/g, "\\\\")
      .replace(/\|/g, "\\|")
      .replace(/[`*_~<>[\]]/g, "\\$&");

  const m = report.metrics;
  const ccy = m.currency || "USD";
  const fmtM = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? formatCommodityMoney(v, ccy) : "—");
  const fmtP = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—");
  const fmtX = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}×` : "—");
  const fmtCheckVal = (v: number | undefined, unit: CommodityAuditCheck["unit"], c: string) => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (unit === "PCT") return `${v.toFixed(2)}%`;
    if (unit === "MULT") return `${v.toFixed(2)}×`;
    if (unit === "PRICE") return v.toFixed(2);
    if (unit === "VOL") return v.toLocaleString("en-US", { maximumFractionDigits: 2 });
    return formatCommodityMoney(v, c);
  };

  const lines: string[] = [
    `# Crossfoot Institutional Commodity Trading, Hedging Basis & MtM VaR Audit Memo`,
    ``,
    `- **Engine Version:** v${esc(report.version)}`,
    `- **Source:** ${esc(report.sourceName)}`,
    ...(engagement?.clientName ? [`- **Trading Desk / Producer:** ${esc(engagement.clientName)}`] : []),
    ...(engagement?.engagementPeriod ? [`- **Risk / Valuation Date:** ${esc(engagement.engagementPeriod)}`] : []),
    ...(engagement?.preparedBy ? [`- **Prepared By:** ${esc(engagement.preparedBy)}`] : []),
    ...(engagement?.reviewer ? [`- **Reviewer:** ${esc(engagement.reviewer)}`] : []),
    `- **Overall Verdict:** **${report.overallStatus}** — Commodity Risk Integrity Score **${m.commodityScore}/100 (${m.commodityGrade})** (${report.passCount} Pass / ${report.warningCount} Watch / ${report.failCount} Fail)`,
    ``,
    `## Key Hedge Coverage, Basis, MtM VaR & Margin Metrics (${esc(ccy)})`,
    ``,
    `| Metric | Value |`,
    `| --- | --- |`,
    `| Hedge Ratio (%) / ASC 815 Effectiveness | ${fmtP(m.hedgeRatioPct)} / ${fmtP(m.effectivenessRatioPct)} |`,
    `| Basis Differential / Net Realized Price | ${m.basisDifferential !== undefined && Number.isFinite(m.basisDifferential) ? `${m.basisDifferential.toFixed(2)}/unit` : "—"} / ${m.netRealizedPrice !== undefined && Number.isFinite(m.netRealizedPrice) ? `${m.netRealizedPrice.toFixed(2)}/unit` : "—"} |`,
    `| Total Hedge P&L (Realized / Unrealized MtM) | ${fmtM(m.totalHedgePnl)} (${fmtM(m.realizedHedgePnl)} / ${fmtM(m.unrealizedMtmChange)}) |`,
    `| Net Derivative Fair Value | ${fmtM(m.netDerivativeFairValue)} |`,
    `| Portfolio VaR / VaR Limit / CVaR | ${fmtM(m.portfolioVar)} / ${fmtM(m.varLimit)} (${fmtP(m.varUtilizationPct)}) / ${fmtM(m.expectedShortfallCvar)} |`,
    `| Margin Posted / Available Liquidity / Coverage | ${fmtM(m.totalMarginPosted)} / ${fmtM(m.availableMarginLiquidity)} (${fmtX(m.marginCoverageRatio)}) |`,
    ``,
  ];

  if (report.hedgeBook.length > 0) {
    lines.push(
      `## Commodity Hedge & Derivative Book (${report.hedgeBook.length} Positions)`,
      ``,
      `| Instrument | Type | Volume | Fixed/Strike | Market/Curve | Notional | Unrealized MtM | Realized P&L | Effectiveness |`,
      `| --- | --- | --- | --- | --- | --- | --- | --- | --- |`,
    );
    for (const hr of report.hedgeBook) {
      lines.push(
        `| ${esc(hr.instrumentName)} | ${esc(hr.hedgeType ?? "—")} | ${hr.volume !== undefined && Number.isFinite(hr.volume) ? hr.volume.toLocaleString("en-US", { maximumFractionDigits: 2 }) : "—"} | ${hr.fixedPrice !== undefined && Number.isFinite(hr.fixedPrice) ? hr.fixedPrice.toFixed(2) : "—"} | ${hr.marketPrice !== undefined && Number.isFinite(hr.marketPrice) ? hr.marketPrice.toFixed(2) : "—"} | ${fmtM(hr.notionalValue)} | ${fmtM(hr.unrealizedMtm)} | ${fmtM(hr.realizedPnl)} | ${fmtP(hr.effectivenessPct)} |`,
      );
    }
    lines.push(``);
  }

  lines.push(
    `## Deterministic Audit Proofs (${report.checks.length} Checks)`,
    ``,
    `| ID | Category | Proof | Expected | Actual | Status | Cells |`,
    `| --- | --- | --- | --- | --- | --- | --- |`,
  );
  for (const c of report.checks) {
    const refs =
      Array.from(new Set(c.refs.map((r) => (r.sourceKind === "pdf" ? `${r.sheet} (${r.address})` : `${r.sheet}!${r.address}`)))).join(", ") || "—";
    lines.push(
      `| ${esc(c.id)} | ${esc(c.category)} | ${esc(c.title)} | ${esc(fmtCheckVal(c.expectedValue, c.unit, c.currency))} | ${esc(fmtCheckVal(c.actualValue, c.unit, c.currency))} | **${c.status}** | ${esc(refs)} |`,
    );
  }

  if (report.warnings.length > 0) {
    lines.push(``, `## Warnings & Scope Notes`, ``);
    for (const w of report.warnings) {
      lines.push(`- ${esc(w)}`);
    }
  }

  return lines.join("\n") + "\n";
}
