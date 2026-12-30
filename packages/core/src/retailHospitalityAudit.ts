import {
  CROSSFOOT_VERSION,
  type EngagementMetadata,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxWorkbookModel,
} from "./types.ts";

/**
 * Crossfoot v6.7.0 — Commercial Engine #45:
 * Institutional Retail, E-Commerce, Marketplace & Hospitality Unit Economics Audit Engine
 * (SEC / NRF Retail · E-Commerce GMV / Take Rate / AOV · USALI / STR Hospitality RevPAR / ADR / Occupancy · IFRS).
 *
 * Independently proves:
 *   1. Store / Property Footprint & Comp Sales:
 *      - Net Store Additions = Store Openings - |Store Closings|
 *      - Ending Store Count Rollforward = Beginning Stores + Openings - |Closings| (or Beg + Net Adds)
 *      - Multi-Period Contiguous Store Count Carryforward (Beginning_t === Ending_{t-1}; never partial-year YoY!)
 *      - Average Store Count = (Beginning + Ending) / 2
 *      - Sales per Sq Ft / Sq Meter = Net Sales (annualized if interim and labeled annualized, else period) / Selling Area
 *      - Same-Store / Comp Sales Growth % = (Current Comp Sales - Prior Comp Sales) / Prior Comp Sales, OR (1 + Traffic%)*(1 + Ticket%) - 1
 *   2. E-Commerce Marketplace & USALI / STR Hospitality Unit Economics:
 *      - Marketplace Take Rate = Net Marketplace Revenue / GMV
 *      - Average Order Value (AOV) = GMV (or Net Sales) / Total Orders
 *      - Hospitality Occupancy Rate = Occupied Room Nights / Available Room Nights
 *      - Hospitality ADR = Room Revenue / Occupied Room Nights
 *      - Hospitality RevPAR = ADR × Occupancy Rate (and cross-checked vs Room Revenue / Available Room Nights)
 *   3. 4-Wall Store Profitability & Inventory Productivity:
 *      - Gross Profit = Net Sales - COGS & Gross Margin % = Gross Profit / Net Sales
 *      - 4-Wall Store EBITDA = Gross Profit - Store OpEx & 4-Wall EBITDA Margin = 4-Wall Store EBITDA / Net Sales
 *      - Inventory Turnover = Annualized COGS / Average Inventory
 *      - GMROI (Gross Margin Return on Inventory Investment) = Annualized Gross Profit / Average Inventory
 *   4. Four Independent AMBER Retail & Hospitality Risk Watches:
 *      - Watch 4A: Comp Sales Contraction (< 0%) or Net Store Contraction (Net Adds < 0 or Closings > 10% of Beg Stores)
 *      - Watch 4B: 4-Wall Margin / Take-Rate Compression (4-Wall EBITDA Margin < 10% or Marketplace Take Rate < 3%)
 *      - Watch 4C: Hospitality Occupancy / RevPAR Stress (Occupancy < 60%)
 *      - Watch 4D: Inventory Productivity Drag (Inventory Turnover < 2.0x or GMROI < 1.0x)
 *
 * 100% browser-native, zero-upload, deterministic, zero-Node dependencies.
 */

export type RetailCheckStatus = "PASS" | "WARNING" | "FAIL";

export type RetailCheckKind =
  | "RET_FOOTPRINT_PROOF"
  | "RET_ECOM_HOSP_PROOF"
  | "RET_PROFIT_INV_PROOF"
  | "RET_RISK_WATCH"
  | "RET_EVAL_ERROR";

export interface RetailCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface RetailAuditCheck {
  id: string;
  kind: RetailCheckKind;
  sheet: string;
  period?: string;
  priorPeriod?: string;
  accountKey?: string;
  title: string;
  status: RetailCheckStatus;
  expectedValue?: number;
  actualValue?: number;
  formattedExpected?: string;
  formattedActual?: string;
  detail: string;
  refs: RetailCellRef[];
}

export interface RetailPeriodSchedule {
  sheet: string;
  period: string;
  currency: string;
  monthsInPeriod: number;
  areaUnit: "SQFT" | "SQM";
  storeTol: number;
  moneyTol: number;
  begStores?: number;
  storeOpenings?: number;
  storeClosings?: number;
  netStoreAdds?: number;
  endStores?: number;
  avgStores?: number;
  sellingArea?: number;
  salesPerArea?: number;
  salesPerAreaIsAnnualized?: boolean;
  compSalesCurrent?: number;
  compSalesPrior?: number;
  compSalesGrowth?: number;
  compTrafficGrowth?: number;
  compTicketGrowth?: number;
  gmv?: number;
  takeRate?: number;
  totalOrders?: number;
  aov?: number;
  availRoomNights?: number;
  occRoomNights?: number;
  occupancyRate?: number;
  roomRevenue?: number;
  adr?: number;
  revpar?: number;
  netSales?: number;
  cogs?: number;
  grossProfit?: number;
  grossMargin?: number;
  storeOpex?: number;
  fourWallEbitda?: number;
  fourWallEbitdaMargin?: number;
  avgInventory?: number;
  invTurnover?: number;
  gmroi?: number;
}

export interface RetailAuditMetrics {
  standardLabel: string;
  periodCount: number;
  latestPeriod?: string;
  latestEndStores?: number;
  latestNetStoreAdds?: number;
  latestCompSalesGrowth?: number;
  latestSalesPerArea?: number;
  latestAreaUnit?: "SQFT" | "SQM";
  latestSalesPerAreaCurrency?: string;
  latestGmv?: number;
  latestGmvCurrency?: string;
  latestTakeRate?: number;
  latestAov?: number;
  latestAovCurrency?: string;
  latestOccupancyRate?: number;
  latestAdr?: number;
  latestAdrCurrency?: string;
  latestRevpar?: number;
  latestRevparCurrency?: string;
  latestGrossMargin?: number;
  latestFourWallEbitdaMargin?: number;
  latestInvTurnover?: number;
  latestGmroi?: number;
}

export interface RetailAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  currency: string;
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: RetailAuditMetrics;
  schedule: RetailPeriodSchedule[];
  checks: RetailAuditCheck[];
  warnings: string[];
}

export interface RetailAuditOptions {
  materiality?: number;
  currency?: string;
}

type RetKey =
  | "BEG_STORES"
  | "STORE_OPENINGS"
  | "STORE_CLOSINGS"
  | "NET_STORE_ADDS"
  | "END_STORES"
  | "AVG_STORES"
  | "SELLING_AREA"
  | "SALES_PER_AREA"
  | "COMP_SALES_CURR"
  | "COMP_SALES_PRIOR"
  | "COMP_SALES_GROWTH"
  | "COMP_TRAFFIC_GROWTH"
  | "COMP_TICKET_GROWTH"
  | "GMV"
  | "TAKE_RATE"
  | "TOTAL_ORDERS"
  | "AOV"
  | "AVAIL_ROOM_NIGHTS"
  | "OCC_ROOM_NIGHTS"
  | "OCCUPANCY_RATE"
  | "ROOM_REVENUE"
  | "ADR"
  | "REVPAR"
  | "NET_SALES"
  | "COGS"
  | "GROSS_PROFIT"
  | "GROSS_MARGIN"
  | "STORE_OPEX"
  | "FOUR_WALL_EBITDA"
  | "FOUR_WALL_EBITDA_MARGIN"
  | "AVG_INVENTORY"
  | "INV_TURNOVER"
  | "GMROI";

const PCT_KEYS = new Set<RetKey>([
  "COMP_SALES_GROWTH",
  "COMP_TRAFFIC_GROWTH",
  "COMP_TICKET_GROWTH",
  "TAKE_RATE",
  "OCCUPANCY_RATE",
  "GROSS_MARGIN",
  "FOUR_WALL_EBITDA_MARGIN",
]);

const STORE_COUNT_KEYS = new Set<RetKey>([
  "BEG_STORES",
  "STORE_OPENINGS",
  "STORE_CLOSINGS",
  "NET_STORE_ADDS",
  "END_STORES",
  "AVG_STORES",
]);

const AREA_KEYS = new Set<RetKey>(["SELLING_AREA"]);
const ORDER_COUNT_KEYS = new Set<RetKey>(["TOTAL_ORDERS"]);
const ROOM_NIGHT_KEYS = new Set<RetKey>(["AVAIL_ROOM_NIGHTS", "OCC_ROOM_NIGHTS"]);
const PER_UNIT_MONEY_KEYS = new Set<RetKey>(["SALES_PER_AREA", "AOV", "ADR", "REVPAR"]);
const MULT_KEYS = new Set<RetKey>(["INV_TURNOVER", "GMROI"]);

const CARRYFORWARD_GRANS = new Set(["YEAR", "HALF", "QUARTER", "MONTH"]);

function colIndexToLetter(colIdx: number): string {
  let n = colIdx + 1;
  let s = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function currencySymbol(ccy: string): string {
  const c = ccy.toUpperCase();
  if (c === "USD") return "$";
  if (c === "EUR") return "€";
  if (c === "GBP") return "£";
  if (c === "JPY" || c === "CNY") return "¥";
  if (c === "KRW") return "₩";
  if (c === "INR") return "₹";
  if (c === "CAD") return "C$";
  if (c === "AUD") return "A$";
  if (c === "SGD") return "S$";
  if (c === "HKD") return "HK$";
  if (c === "BRL") return "R$";
  if (c === "CHF") return "CHF ";
  return `${c} `;
}

function isZeroDecCurrency(ccy: string): boolean {
  const c = ccy.toUpperCase();
  return c === "JPY" || c === "KRW";
}

function fmtMoney(v: number, ccy: string): string {
  const sym = currencySymbol(ccy);
  const abs = Math.abs(v);
  const sign = v < 0 ? "-" : "";
  if (abs < (isZeroDecCurrency(ccy) ? 0.5 : 0.005)) return isZeroDecCurrency(ccy) ? `${sym}0` : `${sym}0.00`;
  if (abs >= 1e12) return `${sign}${sym}${(abs / 1e12).toFixed(2)}T`;
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(2)}K`;
  const fd = isZeroDecCurrency(ccy) ? 0 : 2;
  return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: fd, maximumFractionDigits: fd })}`;
}

function fmtPerUnit(v: number, ccy: string): string {
  const sym = currencySymbol(ccy);
  const sign = v < 0 ? "-" : "";
  const fd = isZeroDecCurrency(ccy) ? 0 : 2;
  return `${sign}${sym}${Math.abs(v).toLocaleString("en-US", { minimumFractionDigits: fd, maximumFractionDigits: fd })}`;
}

function fmtPct(v: number): string {
  return `${(v * 100).toFixed(2)}%`;
}

function fmtMult(v: number): string {
  return `${v.toFixed(2)}x`;
}

function fmtCount(v: number): string {
  const abs = Math.abs(v);
  const sign = v < 0 ? "-" : "";
  if (abs >= 1e9) return `${sign}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e4) return `${sign}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${abs.toLocaleString("en-US", { maximumFractionDigits: Math.abs(v - Math.round(v)) < 1e-6 ? 0 : 2 })}`;
}

function inferCurrencyFromText(text: string): string | null {
  const t = text.replace(/[\u2018\u2019]/g, "'");
  // RT57-01: Check US$ (without \b after $) BEFORE 1-letter prefixes and anchor every short prefix with (?<![A-Z])!
  if (/\bUSD\b|(?<![A-Z])US\$/i.test(t) || /\(\s*\$\s*(?:in\b|millions?|billions?|thousands?|M|B|K)?/i.test(t)) return "USD";
  if (/\bEUR\b|€/i.test(t)) return "EUR";
  if (/\bGBP\b|£/i.test(t)) return "GBP";
  if (/\bJPY\b|¥\s*(?:in\b|millions?|billions?|thousands?|\d)/i.test(t)) return "JPY";
  if (/\bKRW\b|₩/i.test(t)) return "KRW";
  if (/\bCNY\b|\bRMB\b/i.test(t)) return "CNY";
  if (/\bINR\b|₹/i.test(t)) return "INR";
  if (/\bARS\b|(?<![A-Z])ARS\$/i.test(t)) return "ARS";
  if (/\bNZD\b|(?<![A-Z])NZ\$/i.test(t)) return "NZD";
  if (/\bMXN\b|(?<![A-Z])MX\$/i.test(t)) return "MXN";
  if (/\bCAD\b|(?<![A-Z])C\$/i.test(t)) return "CAD";
  if (/\bAUD\b|(?<![A-Z])A\$/i.test(t)) return "AUD";
  if (/\bSGD\b|(?<![A-Z])S\$/i.test(t)) return "SGD";
  if (/\bHKD\b|(?<![A-Z])HK\$/i.test(t)) return "HKD";
  if (/\bBRL\b|(?<![A-Z])R\$/i.test(t)) return "BRL";
  if (/\bCHF\b/i.test(t)) return "CHF";
  if (/\$/.test(t)) return "USD";
  return null;
}

const NON_MONEY_NOUNS =
  "stores?|clubs?|warehouses?|locations?|units?|properties|hotels?|restaurants?|boutiques?|orders?|transactions?|bookings?|checkouts?|shipments?|room\\s+nights?|nights?|rooms?\\s+(?:available|sold|occupied)|sq\\.?\\s*ft\\.?|square\\s+feet|sq\\.?\\s*m\\.?|square\\s+meters?|selling\\s+area|gross\\s+sq\\.?\\s*ft\\.?|floor\\s+space";

function inferMoneyScaleFromText(text: string): number | undefined {
  const t = text.replace(/[\u2018\u2019]/g, "'");
  // RT57-02: Explicit actual/dollars/exact returns 1 (distinguished from unspecified undefined!)
  if (
    /\(\s*(?:(?:[$€£¥₹₩]|USD|EUR|GBP|CAD|AUD|JPY|KRW|CNY|INR|BRL)\s+)?(?:in\s+)?(?:actual|exact|raw|unscaled|ones|dollars?|euros?|pounds?|yen)\s*\)/i.test(
      t,
    ) ||
    /\b(?:in\s+)?(?:actual\s+)?(?:dollars?|euros?|pounds?|yen)\b/i.test(t) ||
    /(?:[$€£¥₹₩]|USD|EUR|GBP|CAD|AUD|JPY|KRW|CNY|INR|BRL)\s+(?:in\s+)?(?:actual|exact|raw|unscaled|ones)\b/i.test(t)
  ) {
    return 1;
  }
  // Monetary phrase: "$ in billions", "billions of USD", "EUR in millions", etc.
  if (
    /(?:[$€£¥₹₩]|USD|EUR|GBP|CAD|AUD|CHF|SGD|HKD|JPY|KRW|CNY|INR|BRL)\s*(?:in\s+)?(?:billions?|bn\b|B\b)/i.test(t) ||
    /\bbillions?\s+of\s+(?:USD|EUR|GBP|CAD|AUD|CHF|SGD|HKD|JPY|KRW|CNY|INR|BRL|dollars?|euros?|pounds?|yen)/i.test(t)
  ) {
    return 1e9;
  }
  if (
    /(?:[$€£¥₹₩]|USD|EUR|GBP|CAD|AUD|CHF|SGD|HKD|JPY|KRW|CNY|INR|BRL)\s*(?:in\s+)?(?:millions?|mn\b|MM\b|M\b)/i.test(t) ||
    /\bmillions?\s+of\s+(?:USD|EUR|GBP|CAD|AUD|CHF|SGD|HKD|JPY|KRW|CNY|INR|BRL|dollars?|euros?|pounds?|yen)/i.test(t)
  ) {
    return 1e6;
  }
  if (
    /(?:[$€£¥₹₩]|USD|EUR|GBP|CAD|AUD|CHF|SGD|HKD|JPY|KRW|CNY|INR|BRL)\s*(?:in\s+)?(?:thousands?|000s?|K\b)/i.test(t) ||
    /\bthousands?\s+of\s+(?:USD|EUR|GBP|CAD|AUD|CHF|SGD|HKD|JPY|KRW|CNY|INR|BRL|dollars?|euros?|pounds?|yen)/i.test(t)
  ) {
    return 1e3;
  }
  // Strip noun-qualified count/area/night scales BEFORE matching bare `(in millions|thousands|billions)`!
  const stripped = t
    .replace(
      new RegExp(
        `(?:${NON_MONEY_NOUNS})(?:\\s+(?:count|base|volume|total|space))?\\s*(?:in\\s+|\\(\\s*(?:in\\s+)?)?(?:billions?|millions?|thousands?|000s?|actual|exact|raw|unscaled|ones|units?)\\s*\\)?`,
        "gi",
      ),
      " ",
    )
    .replace(new RegExp(`\\b(?:billions?|millions?|thousands?)\\s+of\\s+(?:${NON_MONEY_NOUNS})`, "gi"), " ");
  if (/\bin\s+billions?\b|\(\s*billions?\s*\)/i.test(stripped)) return 1e9;
  if (/\bin\s+millions?\b|\(\s*millions?\s*\)/i.test(stripped)) return 1e6;
  if (/\bin\s+thousands?\b|\(\s*thousands?\s*\)|\(\s*000s?\s*\)/i.test(stripped)) return 1e3;
  return undefined;
}

function inferNounScaleFromText(text: string, nounRegex: string, isRowLabel = false): number | undefined {
  const t = text.replace(/[\u2018\u2019]/g, "'");
  const filler = "(?:\\s+(?:count|base|volume|total|space))?";
  const actualRe = new RegExp(`(?:${nounRegex})${filler}\\s*(?:in\\s+|\\(\\s*(?:in\\s+)?)?(?:actual|exact|raw|unscaled|ones|units?)\\b`, "i");
  if (actualRe.test(t)) return 1;
  if (isRowLabel && /\(\s*(?:actual|exact|raw|unscaled|ones|units?)\s*\)/i.test(t)) return 1;

  // RT57-15: Require the noun group explicitly (never optional!) so lone letters B/M/K cannot false-match!
  const bilRe = new RegExp(
    `(?:(?:${nounRegex})${filler}\\s*(?:in\\s+|\\(\\s*(?:in\\s+)?)(?:billions?|bn\\b)|(?:${nounRegex})${filler}\\s*\\(\\s*B\\s*\\)|\\bbillions?\\s+of\\s+(?:${nounRegex}))`,
    "i",
  );
  if (bilRe.test(t)) return 1e9;
  const milRe = new RegExp(
    `(?:(?:${nounRegex})${filler}\\s*(?:in\\s+|\\(\\s*(?:in\\s+)?)(?:millions?|mn\\b|MM\\b)|(?:${nounRegex})${filler}\\s*\\(\\s*M\\s*\\)|\\bmillions?\\s+of\\s+(?:${nounRegex}))`,
    "i",
  );
  if (milRe.test(t)) return 1e6;
  const thouRe = new RegExp(
    `(?:(?:${nounRegex})${filler}\\s*(?:in\\s+|\\(\\s*(?:in\\s+)?)(?:thousands?|000s?)|(?:${nounRegex})${filler}\\s*\\(\\s*K\\s*\\)|\\bthousands?\\s+of\\s+(?:${nounRegex}))`,
    "i",
  );
  if (thouRe.test(t)) return 1e3;

  if (isRowLabel) {
    if (/\(\s*(?:in\s+)?(?:billions?|bn)\s*\)|\(\s*B\s*\)/i.test(t)) return 1e9;
    if (/\(\s*(?:in\s+)?(?:millions?|mn|MM)\s*\)|\(\s*M\s*\)/i.test(t)) return 1e6;
    if (/\(\s*(?:in\s+)?(?:thousands?|000s?)\s*\)|\(\s*K\s*\)/i.test(t)) return 1e3;
  }
  return undefined;
}

const STORE_NOUN = "stores?|clubs?|warehouses?|locations?|units?|properties|hotels?|restaurants?|boutiques?";
const AREA_NOUN = "sq\\.?\\s*ft\\.?|square\\s+feet|sq\\.?\\s*m\\.?|square\\s+meters?|selling\\s+area|gross\\s+sq\\.?\\s*ft\\.?|floor\\s+space";
const ORDER_NOUN = "orders?|transactions?|bookings?|checkouts?|shipments?";
const ROOM_NIGHT_NOUN = "room\\s+nights?|nights?|rooms?\\s+(?:available|sold|occupied)";

function cellEffectiveValue(cell: XlsxCellModel | undefined): number | string | boolean | null | undefined {
  if (!cell) return undefined;
  if (cell.formula !== undefined && cell.evaluatedValue !== undefined) return cell.evaluatedValue;
  return cell.cachedValue;
}

function cellNumericValue(
  cell: XlsxCellModel | undefined,
  isPctField: boolean,
  opts?: { isMarginOrBoundedPct?: boolean; labelHasPctCue?: boolean },
): number | null {
  if (!cell) return null;
  const eff = cellEffectiveValue(cell);
  if (typeof eff === "number" && Number.isFinite(eff)) {
    const v = eff;
    if (isPctField && !cell.isPercentFmt) {
      if (opts?.labelHasPctCue) return v / 100;
      if (!opts?.isMarginOrBoundedPct && Math.abs(v) > 1.0 && Math.abs(v) <= 100) return v / 100;
    }
    return v;
  }
  if (typeof eff === "string") {
    const raw = eff.trim();
    if (!raw || raw === "-" || raw === "—" || /^#[A-Z0-9/!?]+$/i.test(raw)) return null;
    const isPctStr = raw.endsWith("%");
    const isMultStr = /x$/i.test(raw);
    // RT57-08: Support ISO + short symbol ("BRL R$(700)"), leading +/- ("-C$100"), and dotted per-unit suffixes ("/sq. ft.", "/sq. m.", "/sf", "/room night")!
    const unitSuffixRe = "(?:\\s*\\/\\s*(?:sq\\.?\\s*ft\\.?|sq\\.?\\s*m\\.?|sf|sqm|room\\s+night|order|night|room))?";
    const ccyPrefixParen =
      "(?:(?:USD|EUR|GBP|CAD|AUD|CHF|SGD|HKD|JPY|KRW|CNY|INR|BRL|ARS|NZD|MXN)(?:\\s+(?:US|CA|AU|SG|HK|ARS|NZ|MX|[CASR])\\$|\\s*[$€£¥₹₩]?)?|(?:US|CA|AU|SG|HK|ARS|NZ|MX|[CASR])\\$|[$€£¥₹₩])?";
    const isParen = new RegExp(`^\\s*${ccyPrefixParen}\\s*\\(\\s*[^()]+\\s*\\)\\s*[%xX]?${unitSuffixRe}\\s*$`, "i").test(raw);
    const cleaned = raw
      .replace(new RegExp(`${unitSuffixRe}\\s*$`, "i"), "")
      .replace(
        /^(\s*[+-]?\s*)(?:(?:USD|EUR|GBP|CAD|AUD|CHF|SGD|HKD|JPY|KRW|CNY|INR|BRL|ARS|NZD|MXN)(?:\s+(?:US|CA|AU|SG|HK|ARS|NZ|MX|[CASR])\$|\s*(?=[$€£¥₹₩(\d+-]))|(?:US|CA|AU|SG|HK|ARS|NZ|MX|[CASR])(?=\$))/i,
        "$1",
      )
      .replace(/[$€£¥₹₩,\s%xX()]/g, "");
    if (!/^[+-]?(?:\d+\.?\d*|\.\d+)$/.test(cleaned)) return null;
    let num = Number(cleaned);
    if (!Number.isFinite(num)) return null;
    if (isParen && num > 0) num = -num;
    if (isPctStr) return num / 100;
    if (isPctField && !isMultStr) {
      if (opts?.labelHasPctCue) return num / 100;
      if (!opts?.isMarginOrBoundedPct && Math.abs(num) > 1.0 && Math.abs(num) <= 100) return num / 100;
    }
    return num;
  }
  return null;
}

function cellErrorCode(cell: XlsxCellModel | undefined): string | null {
  if (!cell) return null;
  const errRe = /^#(?:DIV\/0!|REF!|VALUE!|NAME\?|N\/A|NUM!|NULL!|CALC!|SPILL!|ERROR!)$/i;
  if (typeof cell.evaluatedValue === "string" && errRe.test(cell.evaluatedValue.trim())) {
    return cell.evaluatedValue.trim().toUpperCase();
  }
  if (typeof cell.cachedValue === "string" && errRe.test(cell.cachedValue.trim())) {
    return cell.cachedValue.trim().toUpperCase();
  }
  if (cell.rawType === "error") return "#ERROR!";
  if (cell.staleCheckStatus === "EVAL_ERROR") return "#ERROR!";
  return null;
}

interface ParsedPeriodOrder {
  granularity: "YEAR" | "HALF" | "QUARTER" | "MONTH" | "YTD_Q1" | "YTD_Q2" | "YTD_Q3" | "M3" | "M6" | "M9" | "UNKNOWN";
  seq: number;
  months: number;
  endSortKey: number;
}

function parseRetPeriodOrder(label: string): ParsedPeriodOrder {
  const s = label.trim().replace(/\s+/g, " ");
  const normYr = (yRaw: number) => (yRaw < 100 ? 2000 + yRaw : yRaw);
  // RT57-07: Support 2-digit years (9M25, 6M25, 3M25, FY25 Q1, FY25 H1) and trailing YTD ("Q2 2025 YTD")!
  const nineM = s.match(/\b(?:9M(?=\d|\b)|nine\s+months?\s+ended\b)[\s'’/,-]*(?:[a-z]+\s+\d{1,2},?\s*)?((?:19|20)?\d{2})\b/i);
  if (nineM) {
    const yr = normYr(Number(nineM[1]));
    return { granularity: "M9", seq: yr, months: 9, endSortKey: yr * 100 + 9 };
  }
  const sixM = s.match(/\b(?:6M(?=\d|\b)|six\s+months?\s+ended\b)[\s'’/,-]*(?:[a-z]+\s+\d{1,2},?\s*)?((?:19|20)?\d{2})\b/i);
  if (sixM) {
    const yr = normYr(Number(sixM[1]));
    return { granularity: "M6", seq: yr, months: 6, endSortKey: yr * 100 + 6 };
  }
  const threeM = s.match(/\b(?:3M(?=\d|\b)|three\s+months?\s+ended\b)[\s'’/,-]*(?:[a-z]+\s+\d{1,2},?\s*)?((?:19|20)?\d{2})\b/i);
  if (threeM) {
    const yr = normYr(Number(threeM[1]));
    return { granularity: "M3", seq: yr, months: 3, endSortKey: yr * 100 + 3 };
  }
  const ytdQ =
    s.match(/\bYTD\s*Q([1-3])\s*(?:FY\s*)?['’]?((?:19|20)?\d{2})\b/i) ??
    s.match(/\bQ([1-3])\s*(?:FY\s*)?['’]?((?:19|20)?\d{2})\s+YTD\b/i);
  if (ytdQ) {
    const q = Number(ytdQ[1]);
    const yr = normYr(Number(ytdQ[2]));
    return {
      granularity: q === 1 ? "YTD_Q1" : q === 2 ? "YTD_Q2" : "YTD_Q3",
      seq: yr,
      months: q * 3,
      endSortKey: yr * 100 + q * 3,
    };
  }
  const qtr =
    s.match(/\bQ([1-4])\s*(?:FY\s*)?['’]?((?:19|20)?\d{2})\b/i) ??
    s.match(/\b(?:FY\s*)['’]?((?:19|20)?\d{2})\s*[-/ ]?\s*Q([1-4])\b/i) ??
    s.match(/\b((?:19|20)\d{2})\s*[-/ ]?\s*Q([1-4])\b/i);
  if (qtr) {
    const isQFirst = /^\s*Q[1-4]/i.test(qtr[0]!);
    const q = Number(isQFirst ? qtr[1] : qtr[2]);
    const yr = normYr(Number(isQFirst ? qtr[2] : qtr[1]));
    return { granularity: "QUARTER", seq: yr * 4 + (q - 1), months: 3, endSortKey: yr * 100 + q * 3 };
  }
  const half =
    s.match(/\b([12])H\s*(?:FY\s*)?['’]?((?:19|20)?\d{2})\b/i) ??
    s.match(/\bH([12])\s*(?:FY\s*)?['’]?((?:19|20)?\d{2})\b/i) ??
    s.match(/\b(?:FY\s*)['’]?((?:19|20)?\d{2})\s*[-/ ]?\s*H([12])\b/i) ??
    s.match(/\b((?:19|20)\d{2})\s*[-/ ]?\s*H([12])\b/i);
  if (half) {
    const isHFirst = /^(?:[12]H|H[12])/i.test(half[0]!);
    const h = Number(isHFirst ? half[1] : half[2]);
    const yr = normYr(Number(isHFirst ? half[2] : half[1]));
    return { granularity: "HALF", seq: yr * 2 + (h - 1), months: 6, endSortKey: yr * 100 + h * 6 };
  }
  const monthNames: Record<string, number> = {
    jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6,
    jul: 7, aug: 8, sep: 9, sept: 9, oct: 10, nov: 11, dec: 12,
  };
  const moM = s.match(/\b(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*[\s\-/,]+((?:19|20)\d{2})\b/i);
  if (moM && !/\b(?:year\s+ended|fiscal\s+year|12\s+months|twelve\s+months|ytd|ended)\b/i.test(s)) {
    const mNum = monthNames[moM[1]!.toLowerCase()] ?? 1;
    const yr = Number(moM[2]);
    return { granularity: "MONTH", seq: yr * 12 + (mNum - 1), months: 1, endSortKey: yr * 100 + mNum };
  }
  const fy =
    s.match(/\b(?:FY|CY|LTM|TTM)?\s*['’]?((?:19|20)\d{2})[EA]?\b/i) ??
    s.match(/\bFY\s*['’]?(\d{2})[EA]?\b/i);
  if (fy) {
    const yRaw = Number(fy[1]);
    const yr = yRaw < 100 ? 2000 + yRaw : yRaw;
    return { granularity: "YEAR", seq: yr, months: 12, endSortKey: yr * 100 + 12 };
  }
  return { granularity: "UNKNOWN", seq: 0, months: 12, endSortKey: 0 };
}

function isPeriodHeaderCell(raw: string): boolean {
  const s = raw.trim();
  if (!s || s.length > 48) return false;
  if (/^\d{1,3}(?:,\d{3})*(?:\.\d+)?$/.test(s)) return false;
  return (
    /\b(?:FY|CY|Q[1-4]|H[12]|[12]H|YTD|3M|6M|9M|LTM|TTM)\s*['’]?\d{2,4}[EA]?\b/i.test(s) ||
    /\b(?:19|20)\d{2}[EA]?\b/.test(s) ||
    /\b(?:three|six|nine|twelve)\s+months?\s+ended\b/i.test(s)
  );
}

interface ClassifiedRow {
  key: RetKey;
  priority: number; // 3 = Total/Consolidated/Company-wide, 2 = Unqualified, 1 = Segment/Regional/Franchise
  areaUnit?: "SQFT" | "SQM";
  isAnnualized?: boolean;
  isLeasableOnly?: boolean;
}

function classifyRetailRow(labelRaw: string): ClassifiedRow | null {
  const l = labelRaw.trim().replace(/[\u2018\u2019]/g, "'").replace(/\s+/g, " ");
  if (!l || l.length > 130) return null;
  // RT57-03: Never strip semantic parentheticals like (American Depositary Receipt), (YoY Growth), (Office Space), (Prior Year), (bps), ($)!
  // Strip ONLY pure scale/currency/unit parentheticals for core pattern matching while keeping full `l` for ALL exclusions & qualifiers!
  const lClean = l
    .replace(
      /\(\s*(?:(?:[$€£¥₹₩]|USD|EUR|GBP|CAD|AUD|JPY|KRW|CNY|INR|BRL|CHF|SGD|HKD)\s*(?:in\s+(?:billions?|millions?|thousands?|actual))?|in\s+(?:billions?|millions?|thousands?|actual|dollars?|euros?|pounds?|yen)|000s?|actual|exact|unscaled|x|sq\.?\s*ft\.?|sq\.?\s*m\.?)\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();

  // Explicit exclusions for non-KPI / guidance / bps / delta / footnote lines (tested on FULL `l`!)
  if (/\b(?:target|guidance|consensus|budget|forecast\s+range|benchmark|covenant|minimum|maximum|policy|note\s+\d)\b/i.test(l)) {
    return null;
  }
  if (/\b(?:yoy\s+change|bps|basis\s+points?|variance|delta\s+vs)\b/i.test(l)) return null;

  const isTotal = /\b(?:total|consolidated|company-?wide|system-?wide|combined|blended|all\s+stores?|all\s+hotels?|enterprise)\b/i.test(l);
  // RT57-04: Expand segment qualifiers so E-Commerce / Company-Operated / U.S. / Online NEVER tie with Total/Unqualified Net Sales!
  const isSegment =
    /\b(?:international|domestic|north\s+america|americas|u\.s\.|us\b|europe|emea|apac|latam|china|japan|uk\b|franchise|franchised|owned|leased|managed|licensed|outlet|express|specialty|e-?commerce|online|digital|dtc|direct-?to-?consumer|company-?operated|wholesale|b2b)\b/i.test(
      l,
    );
  const prio = isTotal && !isSegment ? 3 : isSegment ? 1 : 2;

  // 1. Store / Property Footprint (including "Stores at Beginning/End of Period"!)
  if (
    /\b(?:(?:total|consolidated)\s+)?(?:beginning|opening)\s+(?:store|club|warehouse|hotel|property|restaurant|boutique|unit|location)s?(?:\s+count)?\b/i.test(lClean) ||
    /\b(?:store|club|warehouse|hotel|property|restaurant|boutique|unit|location)s?(?:\s+count)?\s+at\s+(?:beginning|start|opening)\s+of\s+(?:period|year|quarter)\b/i.test(lClean)
  ) {
    return { key: "BEG_STORES", priority: prio };
  }
  if (
    /\b(?:(?:total|consolidated)\s+)?(?:ending|closing)\s+(?:store|club|warehouse|hotel|property|restaurant|boutique|unit|location)s?(?:\s+count)?\b/i.test(lClean) ||
    /\b(?:store|club|warehouse|hotel|property|restaurant|boutique|unit|location)s?(?:\s+count)?\s+at\s+(?:end|close|closing)\s+of\s+(?:period|year|quarter)\b/i.test(lClean)
  ) {
    return { key: "END_STORES", priority: prio };
  }
  if (/\b(?:(?:total|consolidated)\s+)?(?:average|avg\.?|weighted\s+average)\s+(?:store|club|warehouse|hotel|property|restaurant|boutique|unit|location)s?(?:\s+count)?\b/i.test(lClean)) {
    return { key: "AVG_STORES", priority: prio };
  }
  if (/\b(?:new\s+)?(?:store|club|warehouse|hotel|property|restaurant|boutique|unit|location)s?\s+(?:opened|openings?)\b|\b(?:new\s+)(?:store|club|hotel|unit)\s+additions?\b/i.test(lClean)) {
    return { key: "STORE_OPENINGS", priority: prio };
  }
  if (/\b(?:store|club|warehouse|hotel|property|restaurant|boutique|unit|location)s?\s+(?:closed|closings?|closures?)\b/i.test(lClean)) {
    return { key: "STORE_CLOSINGS", priority: prio };
  }
  if (/\bnet\s+(?:store|club|warehouse|hotel|property|restaurant|boutique|unit|location)s?\s+(?:additions?|adds?|openings?|change|growth)\b/i.test(lClean)) {
    return { key: "NET_STORE_ADDS", priority: prio };
  }

  // 2. Selling Area & Sales per Sq Ft / Sq Meter
  if (/\bsales\s+per\s+(?:gross\s+|net\s+|selling\s+|retail\s+)?(?:sq\.?\s*ft\.?|square\s+foot|square\s+feet|sf)\b|\brevenue\s+per\s+(?:sq\.?\s*ft\.?|square\s+foot|square\s+feet)\b/i.test(lClean)) {
    return { key: "SALES_PER_AREA", priority: prio, areaUnit: "SQFT", isAnnualized: /\bannualized\b/i.test(l) };
  }
  if (/\bsales\s+per\s+(?:gross\s+|net\s+|selling\s+|retail\s+)?(?:sq\.?\s*m\.?|square\s+meter|square\s+metre|sqm)\b|\brevenue\s+per\s+(?:sq\.?\s*m\.?|square\s+meter)\b/i.test(lClean)) {
    return { key: "SALES_PER_AREA", priority: prio, areaUnit: "SQM", isAnnualized: /\bannualized\b/i.test(l) };
  }
  if (/\b(?:total\s+|average\s+|gross\s+|net\s+|retail\s+)?(?:selling|retail|store|leasable)\s+(?:sq\.?\s*ft\.?|square\s+feet|square\s+footage|sf|area)\b|\b(?:total\s+)?(?:gross\s+)?(?:square\s+footage|selling\s+space)\b/i.test(lClean)) {
    const isSqm = /\b(?:sq\.?\s*m\.?|square\s+meters?|square\s+metres?|sqm)\b/i.test(l);
    const isLeasableOnly = /\bleasable\b/i.test(l) && !/\b(?:retail|store|selling)\b/i.test(l);
    return { key: "SELLING_AREA", priority: prio, areaUnit: isSqm ? "SQM" : "SQFT", isLeasableOnly };
  }

  // 3. Same-Store / Comparable Sales (test full `l` for Prior/Current & require %/growth for COMP_SALES_GROWTH!)
  if (/\b(?:comparable|comp|same-?store)\s+(?:store\s+)?(?:traffic|transactions?|guest\s+count)\s*(?:growth|change|%|pct)?\b/i.test(lClean)) {
    return { key: "COMP_TRAFFIC_GROWTH", priority: prio };
  }
  if (/\b(?:comparable|comp|same-?store)\s+(?:store\s+)?(?:average\s+)?(?:ticket|basket|check)\s*(?:growth|change|%|pct)?\b/i.test(lClean)) {
    return { key: "COMP_TICKET_GROWTH", priority: prio };
  }
  if (/\b(?:comparable|comp|same-?store)\s+(?:store\s+)?sales\b/i.test(l) && /\bprior(?:\s+year|\s+period)?\b/i.test(l)) {
    return { key: "COMP_SALES_PRIOR", priority: prio };
  }
  if (/\b(?:comparable|comp|same-?store)\s+(?:store\s+)?sales\b/i.test(l) && /\bcurrent(?:\s+year|\s+period)?\b/i.test(l)) {
    return { key: "COMP_SALES_CURR", priority: prio };
  }
  if (
    /\b(?:comparable|comp|same-?store|same-?restaurant|like-?for-?like|lfl)\s+(?:store\s+|restaurant\s+|club\s+)?sales\b/i.test(l) &&
    (/(?:growth|change|%|pct|rate|yoy)\b/i.test(l) || /\(\s*%\s*\)/.test(l)) &&
    !/[$€£¥₹₩]|\bin\s+(?:millions?|billions?|thousands?|dollars?)\b/i.test(l)
  ) {
    return { key: "COMP_SALES_GROWTH", priority: prio };
  }

  // 4. E-Commerce & Marketplace Unit Economics
  if (/\b(?:gross\s+merchandise\s+(?:value|volume)|gross\s+bookings?\s+value|\bgmv\b|\bgbv\b)\b/i.test(lClean) && !/\b(?:growth|yoy|%|take\s+rate|per\s+order)\b/i.test(l)) {
    return { key: "GMV", priority: prio };
  }
  if (/\b(?:marketplace\s+|platform\s+|implied\s+|blended\s+|net\s+)?take\s+rate\b|\bmonetization\s+rate\b/i.test(lClean)) {
    return { key: "TAKE_RATE", priority: prio };
  }
  if (/\b(?:average\s+order\s+value|avg\.?\s+order\s+value|average\s+basket\s+size|\baov\b)\b/i.test(lClean)) {
    return { key: "AOV", priority: prio };
  }
  if (
    /\b(?:total\s+|completed\s+|fulfilled\s+|e-?commerce\s+|marketplace\s+)?(?:orders?|transactions?|checkouts?|shipments?)(?:\s+count|\s+volume)?\b/i.test(lClean) &&
    !/\b(?:value|backlog|cancel|return|average|avg|per\s+order|growth|%|cost|gross\s+bookings?|total\s+bookings?)\b/i.test(l)
  ) {
    return { key: "TOTAL_ORDERS", priority: prio };
  }

  // 5. USALI / STR Hospitality Unit Economics (RT57-04: check REVPAR BEFORE ROOM_REVENUE & test exclusions on FULL `l`!)
  if (/\b(?:available\s+room\s+nights?|room\s+nights?\s+available|total\s+available\s+rooms?)\b/i.test(lClean)) {
    return { key: "AVAIL_ROOM_NIGHTS", priority: prio };
  }
  if (/\b(?:occupied\s+room\s+nights?|room\s+nights?\s+(?:occupied|sold|booked)|rooms?\s+sold)\b/i.test(lClean)) {
    return { key: "OCC_ROOM_NIGHTS", priority: prio };
  }
  if (
    /\b(?:system-?wide\s+|comparable\s+|hotel\s+|room\s+|average\s+)?occupancy(?:\s+rate|\s+%)?\b/i.test(lClean) &&
    !/\b(?:cost|expense|rent|lease|office|retail\s+space)\b/i.test(l)
  ) {
    return { key: "OCCUPANCY_RATE", priority: prio };
  }
  if (/\b(?:rooms?\s+revenue\s+per\s+available\s+room|revenue\s+per\s+available\s+room|\brevpar\b)\b/i.test(lClean) && !/\b(?:growth|change|%|yoy)\b/i.test(l)) {
    return { key: "REVPAR", priority: prio };
  }
  if (/\b(?:total\s+|hotel\s+|lodging\s+)?rooms?\s+revenues?\b/i.test(lClean) && !/\bper\s+available\b/i.test(l)) {
    return { key: "ROOM_REVENUE", priority: prio };
  }
  if (/\b(?:average\s+daily\s+rate|\badr\b)\b/i.test(lClean) && !/\b(?:depositary|receipt|american\s+depositary)\b/i.test(l)) {
    return { key: "ADR", priority: prio };
  }

  // 6. 4-Wall Store Profitability & Inventory Productivity
  if (/\b(?:4-?wall|four-?wall|store-?level|restaurant-?level|property-?level)\s+(?:store\s+)?(?:ebitda|operating|contribution)\s+margin\b/i.test(lClean)) {
    return { key: "FOUR_WALL_EBITDA_MARGIN", priority: prio };
  }
  if (/\b(?:4-?wall|four-?wall|store-?level|restaurant-?level|property-?level)\s+(?:store\s+)?(?:ebitda|operating\s+profit|contribution)\b/i.test(lClean)) {
    return { key: "FOUR_WALL_EBITDA", priority: prio };
  }
  if (/\b(?:store|restaurant|property|4-?wall|four-?wall)\s+(?:operating\s+expenses?|opex|operating\s+costs?)\b/i.test(lClean)) {
    return { key: "STORE_OPEX", priority: prio };
  }
  if (/\b(?:gross\s+margin\s+return\s+on\s+inventory(?:\s+investment)?|\bgmroi\b)\b/i.test(lClean)) {
    return { key: "GMROI", priority: prio };
  }
  if (/\b(?:merchandise\s+|retail\s+)?inventory\s+turnover(?:\s+ratio)?\b|\binventory\s+turns?\b/i.test(lClean)) {
    return { key: "INV_TURNOVER", priority: prio };
  }
  if (/\b(?:average|avg\.?)\s+(?:merchandise\s+|retail\s+)?inventor(?:y|ies)\b/i.test(lClean)) {
    return { key: "AVG_INVENTORY", priority: prio };
  }
  // RT57-04: "Gross Margin ($)" / "Gross Margin Dollars" is GROSS_PROFIT (monetary), NOT % GROSS_MARGIN!
  if (/\b(?:merchandise\s+|retail\s+|store\s+|4-?wall\s+)?gross\s+margin\b/i.test(l) && /(?:\(\s*[$€£¥₹₩]\s*\)|\bdollars?\b)/i.test(l) && !/%/.test(l)) {
    return { key: "GROSS_PROFIT", priority: prio };
  }
  if (/\b(?:merchandise\s+|retail\s+|store\s+|4-?wall\s+)?gross\s+(?:profit\s+)?margin\b/i.test(lClean) && !/\b(?:gmroi|return\s+on|bps|change|yoy)\b/i.test(l)) {
    return { key: "GROSS_MARGIN", priority: prio };
  }
  if (/\b(?:merchandise\s+|retail\s+|store\s+|4-?wall\s+)?gross\s+profit\b/i.test(lClean) && !/\b(?:margin|%|gmroi)\b/i.test(l)) {
    return { key: "GROSS_PROFIT", priority: prio };
  }
  if (/\b(?:cost\s+of\s+(?:goods\s+sold|sales|merchandise\s+sold|revenue)|\bcogs\b)\b/i.test(lClean) && !/\b(?:%|margin|ratio)\b/i.test(l)) {
    return { key: "COGS", priority: prio };
  }
  if (
    /\b(?:total\s+|consolidated\s+|retail\s+|merchandise\s+|marketplace\s+|e-?commerce\s+)?(?:net\s+sales|net\s+revenues?|total\s+revenues?|store\s+sales|marketplace\s+revenues?)\b/i.test(
      lClean,
    ) &&
    !/\b(?:per\s+sq|comp|comparable|same-?store|growth|%|yoy|deferred|unearned|room\s+revenue|per\s+available|per\s+order)\b/i.test(l)
  ) {
    return { key: "NET_SALES", priority: prio };
  }

  return null;
}

const ANCHOR_KEYS = new Set<RetKey>([
  "BEG_STORES",
  "STORE_OPENINGS",
  "STORE_CLOSINGS",
  "NET_STORE_ADDS",
  "END_STORES",
  "AVG_STORES",
  "SELLING_AREA",
  "SALES_PER_AREA",
  "COMP_SALES_CURR",
  "COMP_SALES_PRIOR",
  "COMP_SALES_GROWTH",
  "COMP_TRAFFIC_GROWTH",
  "COMP_TICKET_GROWTH",
  "GMV",
  "TAKE_RATE",
  "TOTAL_ORDERS",
  "AOV",
  "AVAIL_ROOM_NIGHTS",
  "OCC_ROOM_NIGHTS",
  "OCCUPANCY_RATE",
  "ROOM_REVENUE",
  "ADR",
  "REVPAR",
  "STORE_OPEX",
  "FOUR_WALL_EBITDA",
  "FOUR_WALL_EBITDA_MARGIN",
  "INV_TURNOVER",
  "GMROI",
]);

function dedupRefs(refs: RetailCellRef[]): RetailCellRef[] {
  const seen = new Set<string>();
  const out: RetailCellRef[] = [];
  for (const r of refs) {
    const k = `${r.sheet}!${r.address}`;
    if (!seen.has(k)) {
      seen.add(k);
      out.push(r);
    }
  }
  return out;
}

export function runRetailHospitalityAudit(
  input: { pdfModel?: PdfExtractionResult; xlsxModel?: XlsxWorkbookModel },
  options?: RetailAuditOptions,
): RetailAuditReport {
  const evaluatedAtIso = new Date().toISOString();
  const wb = input.xlsxModel;
  const sourceName = wb?.fileName ?? input.pdfModel?.fileName ?? "Workbook";
  const warnings: string[] = [];
  const checks: RetailAuditCheck[] = [];
  const schedule: RetailPeriodSchedule[] = [];

  const emptyMetrics: RetailAuditMetrics = {
    standardLabel: "SEC / NRF Retail & USALI Hospitality",
    periodCount: 0,
  };

  if (!wb || wb.sheets.length === 0) {
    return {
      sourceName,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      currency: options?.currency?.toUpperCase() ?? "USD",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: emptyMetrics,
      schedule,
      checks,
      warnings,
    };
  }

  let checkIdx = 1;
  const nextId = () => `RET-${checkIdx++}`;
  const detectedCurrencies = new Set<string>();
  let hasRetailSignals = false;
  let hasEcomSignals = false;
  let hasHospSignals = false;
  let hasIfrsSignals = false;

  for (const sheet of wb.sheets) {
    // Build grid by 1-indexed row index from Map<address, XlsxCellModel>
    const byRow = new Map<number, XlsxCellModel[]>();
    let maxRow = 0;
    for (const cell of sheet.cells.values()) {
      const r = cell.row;
      if (r > maxRow) maxRow = r;
      let arr = byRow.get(r);
      if (!arr) {
        arr = [];
        byRow.set(r, arr);
      }
      arr.push(cell);
    }

    // Collect banner text from top 5 rows + sheet name
    const bannerParts: string[] = [sheet.name];
    for (let r = 1; r <= Math.min(5, maxRow); r++) {
      const rowCells = byRow.get(r);
      if (!rowCells) continue;
      for (const c of rowCells) {
        const eff = cellEffectiveValue(c);
        if (typeof eff === "string" && eff.trim()) {
          bannerParts.push(eff.trim());
        }
      }
    }
    const bannerText = bannerParts.join(" | ");
    if (/\b(?:IFRS|IAS|LFL|Like-for-Like|EPRA|sq\.?\s*m\.?|square\s+meters?)\b/i.test(bannerText)) {
      hasIfrsSignals = true;
    }

    // RT57-05: Broadened non-retail exclusion guard (SaaS, Bank, Airline, Telecom, REIT, Industrial/Manufacturing, Oil & Gas, Insurance, Funds)
    const isNonRetailBanner =
      /\b(?:saas|arr|mrr|ndr|grr|basel\s+iii|cet1|ffiec|bank|banking|dot\s+form\s+41|airline|airplanes?|aviation|rasm|casm|telecom|wireless|cable|arpu|oibda|towers?|tenancy|reit|ffo|affo|noi|epra|nareit|industrial|manufacturing|aerospace|defense|semiconductor|biotech|pharma|proved\s+reserves|smog|pv-?10|fund\s+nav|carried\s+interest|asc\s+944|ifrs\s+17|combined\s+ratio)\b/i.test(
        bannerText,
      );
    const hasRetailBannerAnchor =
      /\b(?:retail|e-?commerce|marketplace|hospitality|hotel|lodging|resort|restaurant|qsr|merchandise|same-?store|comp\s+sales|gmv|take\s+rate|aov|revpar|adr|usali|nrf|str\b|4-?wall|gmroi|store\s+count|selling\s+sq)\b/i.test(
        bannerText,
      );

    // Locate period header row (1-indexed rows & cols; label col is min col < first period col)
    let headerRowIdx = -1;
    let labelColIdx = 1;
    let periodCols: Array<{ colIdx: number; period: string }> = [];
    for (let r = 1; r <= Math.min(9, maxRow); r++) {
      const rowCells = byRow.get(r);
      if (!rowCells) continue;
      const found: Array<{ colIdx: number; period: string }> = [];
      for (const c of rowCells) {
        if (c.col <= 1) continue;
        const eff = cellEffectiveValue(c);
        const s =
          typeof eff === "string"
            ? eff.trim()
            : typeof eff === "number" && eff >= 1990 && eff <= 2099 && Number.isInteger(eff)
              ? `FY ${eff}`
              : "";
        if (s && isPeriodHeaderCell(s)) {
          found.push({ colIdx: c.col, period: s });
        }
      }
      if (found.length >= 1) {
        found.sort((a, b) => a.colIdx - b.colIdx);
        headerRowIdx = r;
        periodCols = found;
        const firstPeriodCol = found[0]!.colIdx;
        const candidateLbl = rowCells.find((c) => c.col < firstPeriodCol && typeof cellEffectiveValue(c) === "string");
        labelColIdx = candidateLbl ? candidateLbl.col : 1;
        break;
      }
    }
    if (headerRowIdx < 1 || periodCols.length === 0) continue;

    const sheetCcy = options?.currency?.toUpperCase() ?? inferCurrencyFromText(bannerText) ?? "USD";
    const sheetMoneyScale = inferMoneyScaleFromText(bannerText) ?? 1;
    const sheetStoreScale = inferNounScaleFromText(bannerText, STORE_NOUN) ?? 1;
    const sheetAreaScale = inferNounScaleFromText(bannerText, AREA_NOUN) ?? 1;
    const sheetOrderScale = inferNounScaleFromText(bannerText, ORDER_NOUN) ?? 1;
    const sheetRoomNightScale = inferNounScaleFromText(bannerText, ROOM_NIGHT_NOUN) ?? 1;

    interface MappedRow {
      rowIdx: number;
      label: string;
      key: RetKey;
      priority: number;
      areaUnit?: "SQFT" | "SQM";
      isAnnualized?: boolean;
      isLeasableOnly?: boolean;
      sectionMoneyScale?: number;
      sectionStoreScale?: number;
      sectionAreaScale?: number;
      sectionOrderScale?: number;
      sectionRoomNightScale?: number;
    }

    const mappedRows: MappedRow[] = [];
    const distinctKeys = new Set<RetKey>();
    const anchorKeysFound = new Set<RetKey>();
    let hasReitRowSignals = false;
    let hasLeasableOnlyArea = false;

    let activeSectionMoneyScale: number | undefined;
    let activeSectionStoreScale: number | undefined;
    let activeSectionAreaScale: number | undefined;
    let activeSectionOrderScale: number | undefined;
    let activeSectionRoomNightScale: number | undefined;

    for (let r = headerRowIdx + 1; r <= maxRow; r++) {
      const rowCells = byRow.get(r);
      if (!rowCells || rowCells.length === 0) continue;
      const labelCell = rowCells.find((c) => c.col === labelColIdx) ?? rowCells.find((c) => c.col < periodCols[0]!.colIdx) ?? rowCells[0];
      const lblVal = cellEffectiveValue(labelCell);
      const label = typeof lblVal === "string" ? lblVal.trim() : "";
      if (!label) continue;

      if (/\b(?:ffo|affo|same-?store\s+noi|net\s+operating\s+income|cap\s+rate|epra|nareit|reit)\b/i.test(label)) {
        hasReitRowSignals = true;
      }

      const hasNumericData = periodCols.some((pc) => {
        const c = rowCells.find((rc) => rc.col === pc.colIdx);
        if (!c) return false;
        if (cellErrorCode(c) !== null || c.formula !== undefined) return true;
        const ev = cellEffectiveValue(c);
        return ev !== undefined && ev !== null && ev !== "";
      });

      if (!hasNumericData) {
        // RT57-02: Section header — update active section scales cleanly (including Hospitality/Unit Economics actual resets!)
        const secStore = inferNounScaleFromText(label, STORE_NOUN);
        const secArea = inferNounScaleFromText(label, AREA_NOUN);
        const secOrder = inferNounScaleFromText(label, ORDER_NOUN);
        const secRoom = inferNounScaleFromText(label, ROOM_NIGHT_NOUN);
        const secMoney = inferMoneyScaleFromText(label);
        const hasCountScale = secStore !== undefined || secArea !== undefined || secOrder !== undefined || secRoom !== undefined;
        const mentionsMoney =
          /[$€£¥₹₩]|\b(?:usd|eur|gbp|jpy|krw|cad|aud|brl|chf|revenue|sales|gmv|cogs|profit|ebitda|opex|inventory|hospitality|room|unit\s+economics|financials?|p&l|dollars?|euros?|pounds?|yen)\b/i.test(
            label,
          );
        if (secStore !== undefined) activeSectionStoreScale = secStore;
        if (secArea !== undefined) activeSectionAreaScale = secArea;
        if (secOrder !== undefined) activeSectionOrderScale = secOrder;
        if (secRoom !== undefined) activeSectionRoomNightScale = secRoom;
        if (secMoney !== undefined && (mentionsMoney || !hasCountScale)) {
          activeSectionMoneyScale = secMoney;
        }
        continue;
      }

      const cls = classifyRetailRow(label);
      if (!cls) continue;
      if (cls.isLeasableOnly) hasLeasableOnlyArea = true;
      distinctKeys.add(cls.key);
      if (ANCHOR_KEYS.has(cls.key)) anchorKeysFound.add(cls.key);
      mappedRows.push({
        rowIdx: r,
        label,
        key: cls.key,
        priority: cls.priority,
        areaUnit: cls.areaUnit,
        isAnnualized: cls.isAnnualized,
        isLeasableOnly: cls.isLeasableOnly,
        sectionMoneyScale: activeSectionMoneyScale,
        sectionStoreScale: activeSectionStoreScale,
        sectionAreaScale: activeSectionAreaScale,
        sectionOrderScale: activeSectionOrderScale,
        sectionRoomNightScale: activeSectionRoomNightScale,
      });
    }

    // Must have at least 1 dedicated retail/e-commerce/hospitality anchor AND >= 2 distinct keys!
    if (anchorKeysFound.size === 0 || distinctKeys.size < 2) continue;
    if (isNonRetailBanner && !hasRetailBannerAnchor) continue;
    // RT57-05: Reject REIT & commercial leasing sheets (FFO/NOI/Leasable Sq Ft + Occupancy without ADR/RevPAR/Room Nights/Store/GMV/SalesPerArea)!
    const hasHardRetailOrHospAnchor = [
      "BEG_STORES", "STORE_OPENINGS", "STORE_CLOSINGS", "NET_STORE_ADDS", "END_STORES", "AVG_STORES",
      "SALES_PER_AREA", "COMP_SALES_CURR", "COMP_SALES_PRIOR", "COMP_SALES_GROWTH", "COMP_TRAFFIC_GROWTH", "COMP_TICKET_GROWTH",
      "GMV", "TAKE_RATE", "TOTAL_ORDERS", "AOV",
      "AVAIL_ROOM_NIGHTS", "OCC_ROOM_NIGHTS", "ROOM_REVENUE", "ADR", "REVPAR",
      "STORE_OPEX", "FOUR_WALL_EBITDA", "FOUR_WALL_EBITDA_MARGIN", "GMROI",
    ].some((k) => anchorKeysFound.has(k as RetKey));
    if (
      (hasReitRowSignals || /\b(?:reit|ffo|affo|noi|cap\s+rate|epra|nareit)\b/i.test(bannerText)) &&
      !hasHardRetailOrHospAnchor
    ) {
      continue;
    }
    if (hasLeasableOnlyArea && !hasHardRetailOrHospAnchor && !hasRetailBannerAnchor) {
      continue;
    }
    // RT57-05: Pure industrial/manufacturing sheets with ONLY INV_TURNOVER (no other retail anchor and no retail banner) must NOT fire Engine #45!
    if (anchorKeysFound.size === 1 && anchorKeysFound.has("INV_TURNOVER") && !hasRetailBannerAnchor) {
      continue;
    }

    detectedCurrencies.add(sheetCcy);

    interface FieldVal {
      value: number;
      rawValue: number;
      label: string;
      localScale: number;
      areaUnit?: "SQFT" | "SQM";
      isAnnualized?: boolean;
      ref: RetailCellRef;
    }

    interface PeriodSnap {
      period: string;
      colIdx: number;
      m: Map<RetKey, FieldVal>;
      errKeys: Set<RetKey>;
      parsed: ParsedPeriodOrder;
    }

    const periodSnapshots: PeriodSnap[] = [];

    for (const pc of periodCols) {
      const m = new Map<RetKey, FieldVal>();
      const mPrio = new Map<RetKey, number>();
      const errKeys = new Set<RetKey>();

      for (const mr of mappedRows) {
        const rowCells = byRow.get(mr.rowIdx);
        const cell = rowCells?.find((c) => c.col === pc.colIdx);
        if (!cell) continue;
        const addr = cell.address || `${colIndexToLetter(pc.colIdx - 1)}${mr.rowIdx}`;
        const err = cellErrorCode(cell);
        if (err) {
          errKeys.add(mr.key);
          checks.push({
            id: nextId(),
            kind: "RET_EVAL_ERROR",
            sheet: sheet.name,
            period: pc.period,
            accountKey: `${mr.key}_ERR`,
            title: `Formula Error on ${mr.label} (${pc.period})`,
            status: "FAIL",
            formattedExpected: "Finite numeric value",
            formattedActual: err,
            detail: `Cell ${sheet.name}!${addr} (${mr.label}) evaluated to ${err} — halts dependent retail/hospitality proofs.`,
            refs: [{ sheet: sheet.name, address: addr, label: mr.label }],
          });
          continue;
        }

        const isPct = PCT_KEYS.has(mr.key);
        const labelHasPctCue = /\(\s*%\s*\)|\bin\s*%\b/i.test(mr.label);
        const isMarginOrBoundedPct =
          mr.key === "GROSS_MARGIN" ||
          mr.key === "FOUR_WALL_EBITDA_MARGIN" ||
          mr.key === "TAKE_RATE" ||
          mr.key === "OCCUPANCY_RATE";
        const rawNum = cellNumericValue(cell, isPct, { isMarginOrBoundedPct, labelHasPctCue });
        if (rawNum === null) continue;

        let localScale = 1;
        let val = rawNum;
        if (isPct || PER_UNIT_MONEY_KEYS.has(mr.key) || MULT_KEYS.has(mr.key)) {
          val = rawNum;
        } else if (STORE_COUNT_KEYS.has(mr.key)) {
          localScale = inferNounScaleFromText(mr.label, STORE_NOUN, true) ?? mr.sectionStoreScale ?? sheetStoreScale;
          val = rawNum * localScale;
        } else if (AREA_KEYS.has(mr.key)) {
          localScale = inferNounScaleFromText(mr.label, AREA_NOUN, true) ?? mr.sectionAreaScale ?? sheetAreaScale;
          val = rawNum * localScale;
        } else if (ORDER_COUNT_KEYS.has(mr.key)) {
          localScale = inferNounScaleFromText(mr.label, ORDER_NOUN, true) ?? mr.sectionOrderScale ?? sheetOrderScale;
          val = rawNum * localScale;
        } else if (ROOM_NIGHT_KEYS.has(mr.key)) {
          localScale = inferNounScaleFromText(mr.label, ROOM_NIGHT_NOUN, true) ?? mr.sectionRoomNightScale ?? sheetRoomNightScale;
          val = rawNum * localScale;
        } else {
          const rowMoneyScale = inferMoneyScaleFromText(mr.label);
          localScale = rowMoneyScale ?? mr.sectionMoneyScale ?? sheetMoneyScale;
          val = rawNum * localScale;
        }

        if (m.has(mr.key)) {
          const prevPrio = mPrio.get(mr.key) ?? 0;
          if (mr.priority > prevPrio) {
            const prevLbl = m.get(mr.key)!.label;
            warnings.push(
              `Sheet "${sheet.name}" (${pc.period}) preferred higher-priority ${mr.key} ("${mr.label}") over earlier "${prevLbl}".`,
            );
            m.set(mr.key, {
              value: val,
              rawValue: rawNum,
              label: mr.label,
              localScale,
              areaUnit: mr.areaUnit,
              isAnnualized: mr.isAnnualized,
              ref: { sheet: sheet.name, address: addr, label: mr.label },
            });
            mPrio.set(mr.key, mr.priority);
            continue;
          }
          warnings.push(
            `Sheet "${sheet.name}" (${pc.period}) has duplicate row matching ${mr.key} ("${mr.label}") — keeping first occurrence.`,
          );
          continue;
        }
        m.set(mr.key, {
          value: val,
          rawValue: rawNum,
          label: mr.label,
          localScale,
          areaUnit: mr.areaUnit,
          isAnnualized: mr.isAnnualized,
          ref: { sheet: sheet.name, address: addr, label: mr.label },
        });
        mPrio.set(mr.key, mr.priority);
      }

      periodSnapshots.push({ period: pc.period, colIdx: pc.colIdx, m, errKeys, parsed: parseRetPeriodOrder(pc.period) });
    }

    // Sort chronologically for contiguous carryforward proofs
    const orderedSnaps = [...periodSnapshots].sort((a, b) => {
      if (a.parsed.endSortKey && b.parsed.endSortKey && a.parsed.endSortKey !== b.parsed.endSortKey) {
        return a.parsed.endSortKey - b.parsed.endSortKey;
      }
      return a.colIdx - b.colIdx;
    });

    let prevSnap: PeriodSnap | null = null;

    for (const snap of orderedSnaps) {
      const { period, m, errKeys, parsed } = snap;
      const hasErr = (...keys: RetKey[]) => keys.some((k) => errKeys.has(k));

      const begStores = m.get("BEG_STORES");
      const openings = m.get("STORE_OPENINGS");
      const closings = m.get("STORE_CLOSINGS");
      const netAdds = m.get("NET_STORE_ADDS");
      const endStores = m.get("END_STORES");
      const avgStores = m.get("AVG_STORES");
      const sellingArea = m.get("SELLING_AREA");
      const salesPerArea = m.get("SALES_PER_AREA");
      const compCurr = m.get("COMP_SALES_CURR");
      const compPrior = m.get("COMP_SALES_PRIOR");
      const compGrowth = m.get("COMP_SALES_GROWTH");
      const compTraffic = m.get("COMP_TRAFFIC_GROWTH");
      const compTicket = m.get("COMP_TICKET_GROWTH");
      const gmv = m.get("GMV");
      const takeRate = m.get("TAKE_RATE");
      const totalOrders = m.get("TOTAL_ORDERS");
      const aov = m.get("AOV");
      const availNights = m.get("AVAIL_ROOM_NIGHTS");
      const occNights = m.get("OCC_ROOM_NIGHTS");
      const occupancy = m.get("OCCUPANCY_RATE");
      const roomRev = m.get("ROOM_REVENUE");
      const adr = m.get("ADR");
      const revpar = m.get("REVPAR");
      const netSales = m.get("NET_SALES");
      const cogs = m.get("COGS");
      const grossProfit = m.get("GROSS_PROFIT");
      const grossMargin = m.get("GROSS_MARGIN");
      const storeOpex = m.get("STORE_OPEX");
      const fourWallEbitda = m.get("FOUR_WALL_EBITDA");
      const fourWallMargin = m.get("FOUR_WALL_EBITDA_MARGIN");
      const avgInventory = m.get("AVG_INVENTORY");
      const invTurnover = m.get("INV_TURNOVER");
      const gmroi = m.get("GMROI");

      if (begStores || endStores || openings || closings || sellingArea || salesPerArea || compGrowth || invTurnover || gmroi || fourWallEbitda) {
        hasRetailSignals = true;
      }
      if (gmv || takeRate || aov || totalOrders) hasEcomSignals = true;
      if (revpar || adr || occupancy || availNights || occNights || roomRev) hasHospSignals = true;

      const areaUnit: "SQFT" | "SQM" = salesPerArea?.areaUnit ?? sellingArea?.areaUnit ?? "SQFT";
      const areaLabel = areaUnit === "SQM" ? "Sq M" : "Sq Ft";
      const monthsInPeriod = parsed.months;
      const annFactor = 12 / monthsInPeriod;

      const maxMoneyScale = Math.max(
        sheetMoneyScale,
        netSales?.localScale ?? 1,
        gmv?.localScale ?? 1,
        cogs?.localScale ?? 1,
        grossProfit?.localScale ?? 1,
        fourWallEbitda?.localScale ?? 1,
        avgInventory?.localScale ?? 1,
        roomRev?.localScale ?? 1,
      );
      const moneyTol =
        options?.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0
          ? options.materiality
          : Math.max(1.0, maxMoneyScale * 0.005);

      const maxStoreScale = Math.max(
        sheetStoreScale,
        begStores?.localScale ?? 1,
        endStores?.localScale ?? 1,
        openings?.localScale ?? 1,
        closings?.localScale ?? 1,
      );
      const storeTol = Math.max(0.5, maxStoreScale * 0.005);
      const pctTol = 0.0015; // 15 bps
      const perUnitFloor = isZeroDecCurrency(sheetCcy) ? 1.0 : 0.025;

      // ── Domain Guards ──
      const domainBad = new Set<RetKey>();
      const failDomain = (key: RetKey, fv: FieldVal, domainKey: string, expText: string, actText: string, detail: string) => {
        domainBad.add(key);
        checks.push({
          id: nextId(),
          kind:
            key === "GMV" || key === "TAKE_RATE" || key === "TOTAL_ORDERS" || key === "AOV" || key === "AVAIL_ROOM_NIGHTS" || key === "OCC_ROOM_NIGHTS" || key === "OCCUPANCY_RATE" || key === "ROOM_REVENUE" || key === "ADR" || key === "REVPAR"
              ? "RET_ECOM_HOSP_PROOF"
              : key === "NET_SALES" || key === "COGS" || key === "GROSS_MARGIN" || key === "AVG_INVENTORY" || key === "INV_TURNOVER" || key === "GMROI"
                ? "RET_PROFIT_INV_PROOF"
                : "RET_FOOTPRINT_PROOF",
          sheet: sheet.name,
          period,
          accountKey: domainKey,
          title: `Domain Violation: ${fv.label} (${period})`,
          status: "FAIL",
          actualValue: fv.value,
          formattedExpected: expText,
          formattedActual: actText,
          detail,
          refs: [fv.ref],
        });
      };

      if (begStores && begStores.value < 0) {
        failDomain("BEG_STORES", begStores, "BEG_STORES_DOMAIN", "≥ 0 stores", fmtCount(begStores.value), `Beginning store count (${fmtCount(begStores.value)}) cannot be negative.`);
      }
      if (endStores && endStores.value < 0) {
        failDomain("END_STORES", endStores, "END_STORES_DOMAIN", "≥ 0 stores", fmtCount(endStores.value), `Ending store count (${fmtCount(endStores.value)}) cannot be negative.`);
      }
      if (openings && openings.value < 0) {
        failDomain("STORE_OPENINGS", openings, "STORE_OPENINGS_DOMAIN", "≥ 0 stores", fmtCount(openings.value), `Store openings (${fmtCount(openings.value)}) cannot be negative.`);
      }
      if (begStores && openings && closings && !domainBad.has("BEG_STORES") && !domainBad.has("STORE_OPENINGS") && Math.abs(closings.value) > begStores.value + openings.value + storeTol) {
        failDomain(
          "STORE_CLOSINGS",
          closings,
          "STORE_CLOSINGS_EXCEED_POOL_DOMAIN",
          `≤ ${fmtCount(begStores.value + openings.value)}`,
          fmtCount(Math.abs(closings.value)),
          `Store closings (${fmtCount(Math.abs(closings.value))}) exceed Beginning Stores + Openings (${fmtCount(begStores.value + openings.value)}).`,
        );
      }
      if (sellingArea && sellingArea.value <= 0) {
        failDomain("SELLING_AREA", sellingArea, "SELLING_AREA_DOMAIN", `> 0 ${areaLabel}`, fmtCount(sellingArea.value), `Selling area must be positive.`);
      }
      if (salesPerArea && salesPerArea.value < 0) {
        failDomain("SALES_PER_AREA", salesPerArea, "SALES_PER_AREA_DOMAIN", `≥ ${fmtPerUnit(0, sheetCcy)}`, fmtPerUnit(salesPerArea.value, sheetCcy), `Sales per ${areaLabel} cannot be negative.`);
      }
      if (gmv && gmv.value <= 0) {
        failDomain("GMV", gmv, "GMV_DOMAIN", `> ${fmtMoney(0, sheetCcy)}`, fmtMoney(gmv.value, sheetCcy), `GMV must be strictly positive.`);
      }
      if (takeRate && (takeRate.value < 0 || takeRate.value > 1.0001)) {
        failDomain("TAKE_RATE", takeRate, "TAKE_RATE_DOMAIN", "0.00% .. 100.00%", fmtPct(takeRate.value), `Marketplace Take Rate (${fmtPct(takeRate.value)}) must be between 0% and 100%.`);
      }
      if (totalOrders && totalOrders.value <= 0) {
        failDomain("TOTAL_ORDERS", totalOrders, "TOTAL_ORDERS_DOMAIN", "> 0 orders", fmtCount(totalOrders.value), `Total Orders must be strictly positive.`);
      }
      if (aov && aov.value < 0) {
        failDomain("AOV", aov, "AOV_DOMAIN", `≥ ${fmtPerUnit(0, sheetCcy)}`, fmtPerUnit(aov.value, sheetCcy), `Average Order Value (AOV) cannot be negative.`);
      }
      if (availNights && availNights.value <= 0) {
        failDomain("AVAIL_ROOM_NIGHTS", availNights, "AVAIL_ROOM_NIGHTS_DOMAIN", "> 0 nights", fmtCount(availNights.value), `Available Room Nights must be strictly positive.`);
      }
      if (occNights && occNights.value < 0) {
        failDomain("OCC_ROOM_NIGHTS", occNights, "OCC_ROOM_NIGHTS_DOMAIN", "≥ 0 nights", fmtCount(occNights.value), `Occupied Room Nights cannot be negative.`);
      }
      if (availNights && occNights && !domainBad.has("AVAIL_ROOM_NIGHTS") && !domainBad.has("OCC_ROOM_NIGHTS") && occNights.value > availNights.value * 1.0001) {
        failDomain(
          "OCC_ROOM_NIGHTS",
          occNights,
          "OCC_EXCEEDS_AVAIL_DOMAIN",
          `≤ ${fmtCount(availNights.value)}`,
          fmtCount(occNights.value),
          `Occupied Room Nights (${fmtCount(occNights.value)}) exceed Available Room Nights (${fmtCount(availNights.value)}).`,
        );
      }
      if (occupancy && (occupancy.value < 0 || occupancy.value > 1.0001)) {
        failDomain("OCCUPANCY_RATE", occupancy, "OCCUPANCY_DOMAIN", "0.00% .. 100.00%", fmtPct(occupancy.value), `Occupancy Rate (${fmtPct(occupancy.value)}) must be between 0% and 100%.`);
      }
      if (roomRev && roomRev.value < 0) {
        failDomain("ROOM_REVENUE", roomRev, "ROOM_REVENUE_DOMAIN", `≥ ${fmtMoney(0, sheetCcy)}`, fmtMoney(roomRev.value, sheetCcy), `Room Revenue cannot be negative.`);
      }
      if (adr && adr.value < 0) {
        failDomain("ADR", adr, "ADR_DOMAIN", `≥ ${fmtPerUnit(0, sheetCcy)}`, fmtPerUnit(adr.value, sheetCcy), `ADR cannot be negative.`);
      }
      if (revpar && revpar.value < 0) {
        failDomain("REVPAR", revpar, "REVPAR_DOMAIN", `≥ ${fmtPerUnit(0, sheetCcy)}`, fmtPerUnit(revpar.value, sheetCcy), `RevPAR cannot be negative.`);
      }
      if (netSales && netSales.value <= 0) {
        failDomain("NET_SALES", netSales, "NET_SALES_DOMAIN", `> ${fmtMoney(0, sheetCcy)}`, fmtMoney(netSales.value, sheetCcy), `Net Sales must be strictly positive.`);
      }
      // RT57-13: Normalize negative income-statement COGS (e.g. "($700)") consistently with Store OpEx & Store Closings!
      const absCogsVal = cogs ? Math.abs(cogs.value) : undefined;
      if (cogs && cogs.value < 0) {
        warnings.push(`Sheet "${sheet.name}" (${period}) reports negative income-statement COGS (${fmtMoney(cogs.value, sheetCcy)}) — normalized using |COGS| for Gross Profit & Inventory Turnover proofs.`);
      }
      if (grossMargin && (grossMargin.value < -1.0001 || grossMargin.value > 1.0001)) {
        failDomain("GROSS_MARGIN", grossMargin, "GROSS_MARGIN_DOMAIN", "-100.00% .. 100.00%", fmtPct(grossMargin.value), `Gross Margin (${fmtPct(grossMargin.value)}) is out of valid [-100%, 100%] bounds.`);
      }
      if (avgInventory && avgInventory.value <= 0) {
        failDomain("AVG_INVENTORY", avgInventory, "AVG_INVENTORY_DOMAIN", `> ${fmtMoney(0, sheetCcy)}`, fmtMoney(avgInventory.value, sheetCcy), `Average Inventory must be strictly positive.`);
      }
      if (invTurnover && invTurnover.value < 0) {
        failDomain("INV_TURNOVER", invTurnover, "INV_TURNOVER_DOMAIN", "≥ 0.00x", fmtMult(invTurnover.value), `Inventory Turnover cannot be negative.`);
      }
      if (gmroi && gmroi.value < 0) {
        failDomain("GMROI", gmroi, "GMROI_DOMAIN", "≥ 0.00x", fmtMult(gmroi.value), `GMROI cannot be negative.`);
      }

      // ── Pillar 1: Store Footprint & Comp Sales Proofs ──
      // 1A: Net Store Additions = Openings - |Closings|
      const compNetAdds =
        !hasErr("STORE_OPENINGS", "STORE_CLOSINGS") && openings && closings && !domainBad.has("STORE_OPENINGS") && !domainBad.has("STORE_CLOSINGS")
          ? openings.value - Math.abs(closings.value)
          : undefined;
      if (compNetAdds !== undefined && netAdds && !hasErr("NET_STORE_ADDS")) {
        const pass = Math.abs(netAdds.value - compNetAdds) <= storeTol;
        checks.push({
          id: nextId(),
          kind: "RET_FOOTPRINT_PROOF",
          sheet: sheet.name,
          period,
          accountKey: "RET_NET_STORES_PROOF",
          title: `Net Store Additions Proof (${period})`,
          status: pass ? "PASS" : "FAIL",
          expectedValue: compNetAdds,
          actualValue: netAdds.value,
          formattedExpected: fmtCount(compNetAdds),
          formattedActual: fmtCount(netAdds.value),
          detail: pass
            ? `Openings (${fmtCount(openings!.value)}) − Closings (${fmtCount(Math.abs(closings!.value))}) = ${fmtCount(compNetAdds)} ties to reported Net Store Additions (${fmtCount(netAdds.value)}).`
            : `Net Store Additions Break: Openings (${fmtCount(openings!.value)}) − Closings (${fmtCount(Math.abs(closings!.value))}) = ${fmtCount(compNetAdds)} vs reported ${fmtCount(netAdds.value)}.`,
          refs: dedupRefs([openings!.ref, closings!.ref, netAdds.ref]),
        });
      }

      // 1B: Ending Store Count Rollforward = Beginning + Openings - |Closings| (or Beginning + Net Adds)
      if (!hasErr("BEG_STORES", "END_STORES") && begStores && endStores && !domainBad.has("BEG_STORES") && !domainBad.has("END_STORES")) {
        let expEnd: number | undefined;
        let rollRefs: RetailCellRef[] = [begStores.ref, endStores.ref];
        let rollFormulaDesc = "";
        if (compNetAdds !== undefined) {
          expEnd = begStores.value + compNetAdds;
          rollRefs = [begStores.ref, openings!.ref, closings!.ref, endStores.ref];
          rollFormulaDesc = `Beg (${fmtCount(begStores.value)}) + Openings (${fmtCount(openings!.value)}) − Closings (${fmtCount(Math.abs(closings!.value))})`;
        } else if (netAdds && !hasErr("NET_STORE_ADDS")) {
          expEnd = begStores.value + netAdds.value;
          rollRefs = [begStores.ref, netAdds.ref, endStores.ref];
          rollFormulaDesc = `Beg (${fmtCount(begStores.value)}) + Net Adds (${fmtCount(netAdds.value)})`;
        }
        if (expEnd !== undefined) {
          const pass = Math.abs(endStores.value - expEnd) <= storeTol;
          checks.push({
            id: nextId(),
            kind: "RET_FOOTPRINT_PROOF",
            sheet: sheet.name,
            period,
            accountKey: "RET_STORE_ROLLFORWARD_PROOF",
            title: `Store Count Rollforward Proof (${period})`,
            status: pass ? "PASS" : "FAIL",
            expectedValue: expEnd,
            actualValue: endStores.value,
            formattedExpected: fmtCount(expEnd),
            formattedActual: fmtCount(endStores.value),
            detail: pass
              ? `${rollFormulaDesc} = ${fmtCount(expEnd)} ties to Ending Store Count (${fmtCount(endStores.value)}).`
              : `Store Count Rollforward Break: ${rollFormulaDesc} = ${fmtCount(expEnd)} vs reported Ending Count ${fmtCount(endStores.value)}.`,
            refs: dedupRefs(rollRefs),
          });
        }
      }

      // 1C: Contiguous Multi-Period Store Count Carryforward (strictly contiguous full periods only!)
      if (
        prevSnap &&
        CARRYFORWARD_GRANS.has(parsed.granularity) &&
        prevSnap.parsed.granularity === parsed.granularity &&
        parsed.seq - prevSnap.parsed.seq === 1
      ) {
        const prevEnd = prevSnap.m.get("END_STORES");
        if (prevEnd && begStores && !prevSnap.errKeys.has("END_STORES") && !hasErr("BEG_STORES") && !domainBad.has("BEG_STORES")) {
          const pass = Math.abs(begStores.value - prevEnd.value) <= storeTol;
          checks.push({
            id: nextId(),
            kind: "RET_FOOTPRINT_PROOF",
            sheet: sheet.name,
            period,
            priorPeriod: prevSnap.period,
            accountKey: "RET_STORE_CARRYFORWARD_PROOF",
            title: `Store Count Carryforward (${prevSnap.period} → ${period})`,
            status: pass ? "PASS" : "FAIL",
            expectedValue: prevEnd.value,
            actualValue: begStores.value,
            formattedExpected: fmtCount(prevEnd.value),
            formattedActual: fmtCount(begStores.value),
            detail: pass
              ? `${period} Beginning Stores (${fmtCount(begStores.value)}) carries forward cleanly from ${prevSnap.period} Ending Stores (${fmtCount(prevEnd.value)}).`
              : `Store Count Carryforward Break: ${period} Beginning Stores (${fmtCount(begStores.value)}) ≠ ${prevSnap.period} Ending Stores (${fmtCount(prevEnd.value)}).`,
            refs: dedupRefs([prevEnd.ref, begStores.ref]),
          });
        }
      }

      // 1D: Average Store Count = (Beginning + Ending) / 2
      if (!hasErr("BEG_STORES", "END_STORES", "AVG_STORES") && begStores && endStores && avgStores && !domainBad.has("BEG_STORES") && !domainBad.has("END_STORES")) {
        const expAvg = (begStores.value + endStores.value) / 2;
        const pass = Math.abs(avgStores.value - expAvg) <= storeTol;
        checks.push({
          id: nextId(),
          kind: "RET_FOOTPRINT_PROOF",
          sheet: sheet.name,
          period,
          accountKey: "RET_AVG_STORES_PROOF",
          title: `Average Store Count Proof (${period})`,
          status: pass ? "PASS" : "FAIL",
          expectedValue: expAvg,
          actualValue: avgStores.value,
          formattedExpected: fmtCount(expAvg),
          formattedActual: fmtCount(avgStores.value),
          detail: pass
            ? `(${fmtCount(begStores.value)} + ${fmtCount(endStores.value)}) / 2 = ${fmtCount(expAvg)} ties to reported Average Stores (${fmtCount(avgStores.value)}).`
            : `Average Store Count Break: expected ${fmtCount(expAvg)} vs reported ${fmtCount(avgStores.value)}.`,
          refs: dedupRefs([begStores.ref, endStores.ref, avgStores.ref]),
        });
      }

      // 1E: Sales per Sq Ft / Sq Meter
      if (
        !hasErr("NET_SALES", "SELLING_AREA", "SALES_PER_AREA") &&
        netSales &&
        sellingArea &&
        salesPerArea &&
        !domainBad.has("NET_SALES") &&
        !domainBad.has("SELLING_AREA") &&
        !domainBad.has("SALES_PER_AREA")
      ) {
        const periodRate = netSales.value / sellingArea.value;
        const annRate = periodRate * annFactor;
        const useAnn = Boolean(salesPerArea.isAnnualized) || (monthsInPeriod < 12 && Math.abs(salesPerArea.value - annRate) < Math.abs(salesPerArea.value - periodRate) && Math.abs(salesPerArea.value - annRate) <= Math.max(perUnitFloor, 0.005 * Math.abs(annRate)));
        const expRate = useAnn ? annRate : periodRate;
        const tol = Math.max(perUnitFloor, 0.005 * Math.abs(expRate));
        const pass = Math.abs(salesPerArea.value - expRate) <= tol;
        checks.push({
          id: nextId(),
          kind: "RET_FOOTPRINT_PROOF",
          sheet: sheet.name,
          period,
          accountKey: "RET_SALES_PER_SQFT_PROOF",
          title: `Sales per ${areaLabel} Proof (${period})`,
          status: pass ? "PASS" : "FAIL",
          expectedValue: expRate,
          actualValue: salesPerArea.value,
          formattedExpected: fmtPerUnit(expRate, sheetCcy),
          formattedActual: fmtPerUnit(salesPerArea.value, sheetCcy),
          detail: pass
            ? `Net Sales (${fmtMoney(netSales.value, sheetCcy)})${useAnn && monthsInPeriod < 12 ? ` × ${annFactor.toFixed(2)} ann.` : ""} / Selling Area (${fmtCount(sellingArea.value)} ${areaLabel}) = ${fmtPerUnit(expRate, sheetCcy)} ties to reported ${fmtPerUnit(salesPerArea.value, sheetCcy)}.`
            : `Sales per ${areaLabel} Break: expected ${fmtPerUnit(expRate, sheetCcy)} vs reported ${fmtPerUnit(salesPerArea.value, sheetCcy)}.`,
          refs: dedupRefs([netSales.ref, sellingArea.ref, salesPerArea.ref]),
        });
      }

      // 1F: Same-Store / Comp Sales Growth Proof (Current vs Prior Comp Sales OR Traffic × Ticket decomposition)
      if (!hasErr("COMP_SALES_GROWTH") && compGrowth) {
        if (!hasErr("COMP_SALES_CURR", "COMP_SALES_PRIOR") && compCurr && compPrior && compPrior.value > 0) {
          const expComp = (compCurr.value - compPrior.value) / compPrior.value;
          const pass = Math.abs(compGrowth.value - expComp) <= pctTol;
          checks.push({
            id: nextId(),
            kind: "RET_FOOTPRINT_PROOF",
            sheet: sheet.name,
            period,
            accountKey: "RET_COMP_SALES_PROOF",
            title: `Same-Store / Comp Sales Growth Proof (${period})`,
            status: pass ? "PASS" : "FAIL",
            expectedValue: expComp,
            actualValue: compGrowth.value,
            formattedExpected: fmtPct(expComp),
            formattedActual: fmtPct(compGrowth.value),
            detail: pass
              ? `(Current Comp ${fmtMoney(compCurr.value, sheetCcy)} − Prior Comp ${fmtMoney(compPrior.value, sheetCcy)}) / Prior = ${fmtPct(expComp)} ties to reported ${fmtPct(compGrowth.value)}.`
              : `Same-Store Sales Break: computed ${fmtPct(expComp)} vs reported ${fmtPct(compGrowth.value)}.`,
            refs: dedupRefs([compCurr.ref, compPrior.ref, compGrowth.ref]),
          });
        } else if (!hasErr("COMP_TRAFFIC_GROWTH", "COMP_TICKET_GROWTH") && compTraffic && compTicket) {
          const expComp = (1 + compTraffic.value) * (1 + compTicket.value) - 1;
          const pass = Math.abs(compGrowth.value - expComp) <= pctTol;
          checks.push({
            id: nextId(),
            kind: "RET_FOOTPRINT_PROOF",
            sheet: sheet.name,
            period,
            accountKey: "RET_COMP_SALES_PROOF",
            title: `Comp Sales Traffic × Ticket Proof (${period})`,
            status: pass ? "PASS" : "FAIL",
            expectedValue: expComp,
            actualValue: compGrowth.value,
            formattedExpected: fmtPct(expComp),
            formattedActual: fmtPct(compGrowth.value),
            detail: pass
              ? `(1 + Traffic ${fmtPct(compTraffic.value)}) × (1 + Ticket ${fmtPct(compTicket.value)}) − 1 = ${fmtPct(expComp)} ties to reported Comp Sales (${fmtPct(compGrowth.value)}).`
              : `Comp Sales Decomposition Break: (1 + ${fmtPct(compTraffic.value)}) × (1 + ${fmtPct(compTicket.value)}) − 1 = ${fmtPct(expComp)} vs reported ${fmtPct(compGrowth.value)}.`,
            refs: dedupRefs([compTraffic.ref, compTicket.ref, compGrowth.ref]),
          });
        }
      }

      // ── Pillar 2: E-Commerce Marketplace & Hospitality Unit Economics Proofs ──
      // 2A: Marketplace Take Rate = Net Sales / GMV
      if (
        !hasErr("NET_SALES", "GMV", "TAKE_RATE") &&
        netSales &&
        gmv &&
        takeRate &&
        !domainBad.has("NET_SALES") &&
        !domainBad.has("GMV") &&
        !domainBad.has("TAKE_RATE")
      ) {
        const expTake = netSales.value / gmv.value;
        const pass = Math.abs(takeRate.value - expTake) <= pctTol;
        checks.push({
          id: nextId(),
          kind: "RET_ECOM_HOSP_PROOF",
          sheet: sheet.name,
          period,
          accountKey: "RET_TAKE_RATE_PROOF",
          title: `Marketplace Take Rate Proof (${period})`,
          status: pass ? "PASS" : "FAIL",
          expectedValue: expTake,
          actualValue: takeRate.value,
          formattedExpected: fmtPct(expTake),
          formattedActual: fmtPct(takeRate.value),
          detail: pass
            ? `Net Revenue (${fmtMoney(netSales.value, sheetCcy)}) / GMV (${fmtMoney(gmv.value, sheetCcy)}) = ${fmtPct(expTake)} ties to reported Take Rate (${fmtPct(takeRate.value)}).`
            : `Marketplace Take Rate Break: Net Revenue / GMV = ${fmtPct(expTake)} vs reported ${fmtPct(takeRate.value)}.`,
          refs: dedupRefs([netSales.ref, gmv.ref, takeRate.ref]),
        });
      }

      // 2B: AOV = GMV (or Net Sales when GMV absent & no GMV error/domain violation) / Total Orders (RT57-06!)
      const aovNumField =
        hasErr("GMV") || domainBad.has("GMV")
          ? undefined
          : gmv
            ? gmv
            : !hasErr("NET_SALES") && netSales && !domainBad.has("NET_SALES")
              ? netSales
              : undefined;
      if (
        aovNumField &&
        totalOrders &&
        aov &&
        !hasErr("TOTAL_ORDERS", "AOV") &&
        !domainBad.has("TOTAL_ORDERS") &&
        !domainBad.has("AOV")
      ) {
        const expAov = aovNumField.value / totalOrders.value;
        const tol = Math.max(perUnitFloor, 0.005 * Math.abs(expAov));
        const pass = Math.abs(aov.value - expAov) <= tol;
        checks.push({
          id: nextId(),
          kind: "RET_ECOM_HOSP_PROOF",
          sheet: sheet.name,
          period,
          accountKey: "RET_AOV_ORDERS_PROOF",
          title: `Average Order Value (AOV) Proof (${period})`,
          status: pass ? "PASS" : "FAIL",
          expectedValue: expAov,
          actualValue: aov.value,
          formattedExpected: fmtPerUnit(expAov, sheetCcy),
          formattedActual: fmtPerUnit(aov.value, sheetCcy),
          detail: pass
            ? `${aovNumField.label} (${fmtMoney(aovNumField.value, sheetCcy)}) / Orders (${fmtCount(totalOrders.value)}) = ${fmtPerUnit(expAov, sheetCcy)} ties to reported AOV (${fmtPerUnit(aov.value, sheetCcy)}).`
            : `AOV Break: ${aovNumField.label} / Orders = ${fmtPerUnit(expAov, sheetCcy)} vs reported AOV ${fmtPerUnit(aov.value, sheetCcy)}.`,
          refs: dedupRefs([aovNumField.ref, totalOrders.ref, aov.ref]),
        });
      }

      // 2C: Hospitality Occupancy Rate = Occupied Room Nights / Available Room Nights
      const compOcc =
        !hasErr("OCC_ROOM_NIGHTS", "AVAIL_ROOM_NIGHTS") &&
        occNights &&
        availNights &&
        !domainBad.has("OCC_ROOM_NIGHTS") &&
        !domainBad.has("AVAIL_ROOM_NIGHTS")
          ? occNights.value / availNights.value
          : undefined;
      if (compOcc !== undefined && occupancy && !hasErr("OCCUPANCY_RATE") && !domainBad.has("OCCUPANCY_RATE")) {
        const pass = Math.abs(occupancy.value - compOcc) <= pctTol;
        checks.push({
          id: nextId(),
          kind: "RET_ECOM_HOSP_PROOF",
          sheet: sheet.name,
          period,
          accountKey: "HOSP_OCCUPANCY_PROOF",
          title: `Hospitality Occupancy Rate Proof (${period})`,
          status: pass ? "PASS" : "FAIL",
          expectedValue: compOcc,
          actualValue: occupancy.value,
          formattedExpected: fmtPct(compOcc),
          formattedActual: fmtPct(occupancy.value),
          detail: pass
            ? `Occupied Room Nights (${fmtCount(occNights!.value)}) / Available Room Nights (${fmtCount(availNights!.value)}) = ${fmtPct(compOcc)} ties to reported Occupancy (${fmtPct(occupancy.value)}).`
            : `Occupancy Rate Break: Occupied / Available = ${fmtPct(compOcc)} vs reported ${fmtPct(occupancy.value)}.`,
          refs: dedupRefs([occNights!.ref, availNights!.ref, occupancy.ref]),
        });
      }

      // 2D: Hospitality ADR = Room Revenue / Occupied Room Nights
      const compAdr =
        !hasErr("ROOM_REVENUE", "OCC_ROOM_NIGHTS") &&
        roomRev &&
        occNights &&
        occNights.value > 0 &&
        !domainBad.has("ROOM_REVENUE") &&
        !domainBad.has("OCC_ROOM_NIGHTS")
          ? roomRev.value / occNights.value
          : undefined;
      if (compAdr !== undefined && adr && !hasErr("ADR") && !domainBad.has("ADR")) {
        const tol = Math.max(perUnitFloor, 0.005 * Math.abs(compAdr));
        const pass = Math.abs(adr.value - compAdr) <= tol;
        checks.push({
          id: nextId(),
          kind: "RET_ECOM_HOSP_PROOF",
          sheet: sheet.name,
          period,
          accountKey: "HOSP_ADR_PROOF",
          title: `Hospitality ADR Proof (${period})`,
          status: pass ? "PASS" : "FAIL",
          expectedValue: compAdr,
          actualValue: adr.value,
          formattedExpected: fmtPerUnit(compAdr, sheetCcy),
          formattedActual: fmtPerUnit(adr.value, sheetCcy),
          detail: pass
            ? `Room Revenue (${fmtMoney(roomRev!.value, sheetCcy)}) / Occupied Room Nights (${fmtCount(occNights!.value)}) = ${fmtPerUnit(compAdr, sheetCcy)} ties to reported ADR (${fmtPerUnit(adr.value, sheetCcy)}).`
            : `ADR Break: Room Revenue / Occupied Room Nights = ${fmtPerUnit(compAdr, sheetCcy)} vs reported ADR ${fmtPerUnit(adr.value, sheetCcy)}.`,
          refs: dedupRefs([roomRev!.ref, occNights!.ref, adr.ref]),
        });
      }

      // 2E: Hospitality RevPAR = ADR × Occupancy Rate (RT57-06 no error/domain-bad fallback + RT57-11 accurate tiesDirect detail & refs!)
      if (!hasErr("REVPAR") && revpar && !domainBad.has("REVPAR")) {
        const effOcc =
          hasErr("OCCUPANCY_RATE") || domainBad.has("OCCUPANCY_RATE")
            ? undefined
            : occupancy
              ? occupancy.value
              : compOcc;
        const effAdr =
          hasErr("ADR") || domainBad.has("ADR")
            ? undefined
            : adr
              ? adr.value
              : compAdr;
        const compRevparDirect =
          !hasErr("ROOM_REVENUE", "AVAIL_ROOM_NIGHTS") &&
          roomRev &&
          availNights &&
          !domainBad.has("ROOM_REVENUE") &&
          !domainBad.has("AVAIL_ROOM_NIGHTS")
            ? roomRev.value / availNights.value
            : undefined;

        if (effAdr !== undefined && effOcc !== undefined) {
          const expFromAdrOcc = effAdr * effOcc;
          const tol = Math.max(perUnitFloor, 0.005 * Math.abs(expFromAdrOcc));
          const tiesAdrOcc = Math.abs(revpar.value - expFromAdrOcc) <= tol;
          const tiesDirect =
            compRevparDirect !== undefined &&
            Math.abs(revpar.value - compRevparDirect) <= Math.max(perUnitFloor, 0.005 * Math.abs(compRevparDirect));
          const pass = tiesAdrOcc || tiesDirect;
          const useDirect = !tiesAdrOcc && tiesDirect && compRevparDirect !== undefined;
          const revparRefs: RetailCellRef[] = [revpar.ref];
          if (useDirect) {
            revparRefs.push(roomRev!.ref, availNights!.ref);
          } else {
            if (adr) revparRefs.push(adr.ref);
            else if (roomRev && occNights) revparRefs.push(roomRev.ref, occNights.ref);
            if (occupancy) revparRefs.push(occupancy.ref);
            else if (occNights && availNights) revparRefs.push(occNights.ref, availNights.ref);
          }
          const finalExp = useDirect ? compRevparDirect! : expFromAdrOcc;
          checks.push({
            id: nextId(),
            kind: "RET_ECOM_HOSP_PROOF",
            sheet: sheet.name,
            period,
            accountKey: "HOSP_REVPAR_PROOF",
            title: `Hospitality RevPAR Proof (${period})`,
            status: pass ? "PASS" : "FAIL",
            expectedValue: finalExp,
            actualValue: revpar.value,
            formattedExpected: fmtPerUnit(finalExp, sheetCcy),
            formattedActual: fmtPerUnit(revpar.value, sheetCcy),
            detail: useDirect
              ? `Room Revenue (${fmtMoney(roomRev!.value, sheetCcy)}) / Available Room Nights (${fmtCount(availNights!.value)}) = ${fmtPerUnit(finalExp, sheetCcy)} ties to reported RevPAR (${fmtPerUnit(revpar.value, sheetCcy)}).`
              : pass
                ? `ADR (${fmtPerUnit(effAdr, sheetCcy)}) × Occupancy (${fmtPct(effOcc)}) = ${fmtPerUnit(expFromAdrOcc, sheetCcy)} ties to reported RevPAR (${fmtPerUnit(revpar.value, sheetCcy)}).`
                : `RevPAR Break: ADR (${fmtPerUnit(effAdr, sheetCcy)}) × Occupancy (${fmtPct(effOcc)}) = ${fmtPerUnit(expFromAdrOcc, sheetCcy)} vs reported RevPAR ${fmtPerUnit(revpar.value, sheetCcy)}.`,
            refs: dedupRefs(revparRefs),
          });
        } else if (compRevparDirect !== undefined && !hasErr("ADR", "OCCUPANCY_RATE") && !domainBad.has("ADR") && !domainBad.has("OCCUPANCY_RATE")) {
          const tol = Math.max(perUnitFloor, 0.005 * Math.abs(compRevparDirect));
          const pass = Math.abs(revpar.value - compRevparDirect) <= tol;
          checks.push({
            id: nextId(),
            kind: "RET_ECOM_HOSP_PROOF",
            sheet: sheet.name,
            period,
            accountKey: "HOSP_REVPAR_PROOF",
            title: `Hospitality RevPAR Proof (${period})`,
            status: pass ? "PASS" : "FAIL",
            expectedValue: compRevparDirect,
            actualValue: revpar.value,
            formattedExpected: fmtPerUnit(compRevparDirect, sheetCcy),
            formattedActual: fmtPerUnit(revpar.value, sheetCcy),
            detail: pass
              ? `Room Revenue (${fmtMoney(roomRev!.value, sheetCcy)}) / Available Room Nights (${fmtCount(availNights!.value)}) = ${fmtPerUnit(compRevparDirect, sheetCcy)} ties to reported RevPAR (${fmtPerUnit(revpar.value, sheetCcy)}).`
              : `RevPAR Break: Room Revenue / Available Room Nights = ${fmtPerUnit(compRevparDirect, sheetCcy)} vs reported RevPAR ${fmtPerUnit(revpar.value, sheetCcy)}.`,
            refs: dedupRefs([roomRev!.ref, availNights!.ref, revpar.ref]),
          });
        }
      }

      // ── Pillar 3: 4-Wall Store Profitability & Inventory Productivity Proofs ──
      // 3A: Gross Profit = Net Sales - |COGS| (RT57-13 negative COGS convention aware!)
      const compGp =
        !hasErr("NET_SALES", "COGS") && netSales && absCogsVal !== undefined && !domainBad.has("NET_SALES")
          ? netSales.value - absCogsVal
          : undefined;
      if (compGp !== undefined && grossProfit && !hasErr("GROSS_PROFIT")) {
        const pass = Math.abs(grossProfit.value - compGp) <= moneyTol;
        checks.push({
          id: nextId(),
          kind: "RET_PROFIT_INV_PROOF",
          sheet: sheet.name,
          period,
          accountKey: "RET_GROSS_PROFIT_PROOF",
          title: `Gross Profit Proof (${period})`,
          status: pass ? "PASS" : "FAIL",
          expectedValue: compGp,
          actualValue: grossProfit.value,
          formattedExpected: fmtMoney(compGp, sheetCcy),
          formattedActual: fmtMoney(grossProfit.value, sheetCcy),
          detail: pass
            ? `Net Sales (${fmtMoney(netSales!.value, sheetCcy)}) − COGS (${fmtMoney(absCogsVal!, sheetCcy)}) = ${fmtMoney(compGp, sheetCcy)} ties to reported Gross Profit (${fmtMoney(grossProfit.value, sheetCcy)}).`
            : `Gross Profit Break: Net Sales − COGS = ${fmtMoney(compGp, sheetCcy)} vs reported ${fmtMoney(grossProfit.value, sheetCcy)}.`,
          refs: dedupRefs([netSales!.ref, cogs!.ref, grossProfit.ref]),
        });
      }

      // 3B: Gross Margin = Gross Profit / Net Sales
      const effGpVal = !hasErr("GROSS_PROFIT") && grossProfit ? grossProfit.value : !hasErr("GROSS_PROFIT") ? compGp : undefined;
      const effGpRefs = grossProfit ? [grossProfit.ref] : netSales && cogs ? [netSales.ref, cogs.ref] : [];
      if (
        effGpVal !== undefined &&
        netSales &&
        grossMargin &&
        !hasErr("NET_SALES", "GROSS_MARGIN") &&
        !domainBad.has("NET_SALES") &&
        !domainBad.has("GROSS_MARGIN")
      ) {
        const expGm = effGpVal / netSales.value;
        const pass = Math.abs(grossMargin.value - expGm) <= pctTol;
        checks.push({
          id: nextId(),
          kind: "RET_PROFIT_INV_PROOF",
          sheet: sheet.name,
          period,
          accountKey: "RET_GROSS_MARGIN_PROOF",
          title: `Gross Margin Proof (${period})`,
          status: pass ? "PASS" : "FAIL",
          expectedValue: expGm,
          actualValue: grossMargin.value,
          formattedExpected: fmtPct(expGm),
          formattedActual: fmtPct(grossMargin.value),
          detail: pass
            ? `Gross Profit (${fmtMoney(effGpVal, sheetCcy)}) / Net Sales (${fmtMoney(netSales.value, sheetCcy)}) = ${fmtPct(expGm)} ties to reported Gross Margin (${fmtPct(grossMargin.value)}).`
            : `Gross Margin Break: Gross Profit / Net Sales = ${fmtPct(expGm)} vs reported ${fmtPct(grossMargin.value)}.`,
          refs: dedupRefs([...effGpRefs, netSales.ref, grossMargin.ref]),
        });
      }

      // 3C: 4-Wall Store EBITDA = Gross Profit - |Store OpEx|
      const compFourWall =
        effGpVal !== undefined && storeOpex && !hasErr("STORE_OPEX")
          ? effGpVal - Math.abs(storeOpex.value)
          : undefined;
      if (compFourWall !== undefined && fourWallEbitda && !hasErr("FOUR_WALL_EBITDA")) {
        const pass = Math.abs(fourWallEbitda.value - compFourWall) <= moneyTol;
        checks.push({
          id: nextId(),
          kind: "RET_PROFIT_INV_PROOF",
          sheet: sheet.name,
          period,
          accountKey: "RET_FOUR_WALL_EBITDA_PROOF",
          title: `4-Wall Store EBITDA Proof (${period})`,
          status: pass ? "PASS" : "FAIL",
          expectedValue: compFourWall,
          actualValue: fourWallEbitda.value,
          formattedExpected: fmtMoney(compFourWall, sheetCcy),
          formattedActual: fmtMoney(fourWallEbitda.value, sheetCcy),
          detail: pass
            ? `Gross Profit (${fmtMoney(effGpVal!, sheetCcy)}) − Store OpEx (${fmtMoney(Math.abs(storeOpex!.value), sheetCcy)}) = ${fmtMoney(compFourWall, sheetCcy)} ties to reported 4-Wall Store EBITDA (${fmtMoney(fourWallEbitda.value, sheetCcy)}).`
            : `4-Wall Store EBITDA Break: Gross Profit − Store OpEx = ${fmtMoney(compFourWall, sheetCcy)} vs reported ${fmtMoney(fourWallEbitda.value, sheetCcy)}.`,
          refs: dedupRefs([...effGpRefs, storeOpex!.ref, fourWallEbitda.ref]),
        });
      }

      // 3D: 4-Wall Store EBITDA Margin = 4-Wall Store EBITDA / Net Sales
      const effFourWallVal = !hasErr("FOUR_WALL_EBITDA") && fourWallEbitda ? fourWallEbitda.value : !hasErr("FOUR_WALL_EBITDA") ? compFourWall : undefined;
      const effFourWallRefs = fourWallEbitda ? [fourWallEbitda.ref] : storeOpex ? [...effGpRefs, storeOpex.ref] : [];
      if (
        effFourWallVal !== undefined &&
        netSales &&
        fourWallMargin &&
        !hasErr("NET_SALES", "FOUR_WALL_EBITDA_MARGIN") &&
        !domainBad.has("NET_SALES")
      ) {
        const expMargin = effFourWallVal / netSales.value;
        const pass = Math.abs(fourWallMargin.value - expMargin) <= pctTol;
        checks.push({
          id: nextId(),
          kind: "RET_PROFIT_INV_PROOF",
          sheet: sheet.name,
          period,
          accountKey: "RET_FOUR_WALL_MARGIN_PROOF",
          title: `4-Wall Store EBITDA Margin Proof (${period})`,
          status: pass ? "PASS" : "FAIL",
          expectedValue: expMargin,
          actualValue: fourWallMargin.value,
          formattedExpected: fmtPct(expMargin),
          formattedActual: fmtPct(fourWallMargin.value),
          detail: pass
            ? `4-Wall Store EBITDA (${fmtMoney(effFourWallVal, sheetCcy)}) / Net Sales (${fmtMoney(netSales.value, sheetCcy)}) = ${fmtPct(expMargin)} ties to reported Margin (${fmtPct(fourWallMargin.value)}).`
            : `4-Wall EBITDA Margin Break: 4-Wall EBITDA / Net Sales = ${fmtPct(expMargin)} vs reported ${fmtPct(fourWallMargin.value)}.`,
          refs: dedupRefs([...effFourWallRefs, netSales.ref, fourWallMargin.ref]),
        });
      }

      // 3E: Inventory Turnover = Annualized |COGS| / Average Inventory
      if (
        !hasErr("COGS", "AVG_INVENTORY", "INV_TURNOVER") &&
        absCogsVal !== undefined &&
        avgInventory &&
        invTurnover &&
        !domainBad.has("AVG_INVENTORY") &&
        !domainBad.has("INV_TURNOVER")
      ) {
        const expTurn = (absCogsVal * annFactor) / avgInventory.value;
        const tol = Math.max(0.025, 0.005 * Math.abs(expTurn));
        const pass = Math.abs(invTurnover.value - expTurn) <= tol;
        checks.push({
          id: nextId(),
          kind: "RET_PROFIT_INV_PROOF",
          sheet: sheet.name,
          period,
          accountKey: "RET_INV_TURNOVER_PROOF",
          title: `Inventory Turnover Proof (${period})`,
          status: pass ? "PASS" : "FAIL",
          expectedValue: expTurn,
          actualValue: invTurnover.value,
          formattedExpected: fmtMult(expTurn),
          formattedActual: fmtMult(invTurnover.value),
          detail: pass
            ? `${monthsInPeriod < 12 ? `Annualized COGS (${fmtMoney(absCogsVal * annFactor, sheetCcy)})` : `COGS (${fmtMoney(absCogsVal, sheetCcy)})`} / Avg Inventory (${fmtMoney(avgInventory.value, sheetCcy)}) = ${fmtMult(expTurn)} ties to reported Inventory Turnover (${fmtMult(invTurnover.value)}).`
            : `Inventory Turnover Break: expected ${fmtMult(expTurn)} vs reported ${fmtMult(invTurnover.value)}.`,
          refs: dedupRefs([cogs!.ref, avgInventory.ref, invTurnover.ref]),
        });
      }

      // 3F: GMROI = Annualized Gross Profit / Average Inventory
      if (
        effGpVal !== undefined &&
        avgInventory &&
        gmroi &&
        !hasErr("AVG_INVENTORY", "GMROI") &&
        !domainBad.has("AVG_INVENTORY") &&
        !domainBad.has("GMROI")
      ) {
        const expGmroi = (effGpVal * annFactor) / avgInventory.value;
        const tol = Math.max(0.025, 0.005 * Math.abs(expGmroi));
        const pass = Math.abs(gmroi.value - expGmroi) <= tol;
        checks.push({
          id: nextId(),
          kind: "RET_PROFIT_INV_PROOF",
          sheet: sheet.name,
          period,
          accountKey: "RET_GMROI_PROOF",
          title: `GMROI (Gross Margin Return on Inventory) Proof (${period})`,
          status: pass ? "PASS" : "FAIL",
          expectedValue: expGmroi,
          actualValue: gmroi.value,
          formattedExpected: fmtMult(expGmroi),
          formattedActual: fmtMult(gmroi.value),
          detail: pass
            ? `${monthsInPeriod < 12 ? `Annualized Gross Profit (${fmtMoney(effGpVal * annFactor, sheetCcy)})` : `Gross Profit (${fmtMoney(effGpVal, sheetCcy)})`} / Avg Inventory (${fmtMoney(avgInventory.value, sheetCcy)}) = ${fmtMult(expGmroi)} ties to reported GMROI (${fmtMult(gmroi.value)}).`
            : `GMROI Break: expected ${fmtMult(expGmroi)} vs reported ${fmtMult(gmroi.value)}.`,
          refs: dedupRefs([...effGpRefs, avgInventory.ref, gmroi.ref]),
        });
      }

      // ── Pillar 4: 4 Independent AMBER Retail & Hospitality Risk Watches (RT57-06: zero error/domain-bad fallbacks!) ──
      // Watch 4A: Negative Comp Sales or Net Store Contraction
      const w4aReasons: string[] = [];
      const w4aRefs: RetailCellRef[] = [];
      if (compGrowth && !hasErr("COMP_SALES_GROWTH") && compGrowth.value < 0) {
        w4aReasons.push(`Negative Same-Store / Comp Sales (${fmtPct(compGrowth.value)})`);
        w4aRefs.push(compGrowth.ref);
      }
      const effNetAdds = hasErr("NET_STORE_ADDS") ? undefined : netAdds ? netAdds.value : compNetAdds;
      if (effNetAdds !== undefined && effNetAdds < 0) {
        w4aReasons.push(`Net Store Contraction (${fmtCount(effNetAdds)} net stores)`);
        if (netAdds) w4aRefs.push(netAdds.ref);
        else if (openings && closings) w4aRefs.push(openings.ref, closings.ref);
      } else if (
        begStores &&
        closings &&
        !hasErr("BEG_STORES", "STORE_CLOSINGS") &&
        !domainBad.has("BEG_STORES") &&
        !domainBad.has("STORE_CLOSINGS") &&
        begStores.value > 0 &&
        Math.abs(closings.value) / begStores.value > 0.1
      ) {
        w4aReasons.push(`Elevated Store Closings (${fmtPct(Math.abs(closings.value) / begStores.value)} of Beginning Base)`);
        w4aRefs.push(begStores.ref, closings.ref);
      }
      if (w4aReasons.length > 0) {
        checks.push({
          id: nextId(),
          kind: "RET_RISK_WATCH",
          sheet: sheet.name,
          period,
          accountKey: "RET_COMP_WATCH",
          title: `Comp Sales / Footprint Contraction Watch (${period})`,
          status: "WARNING",
          formattedExpected: "Comp ≥ 0.00% & Net Stores ≥ 0",
          formattedActual: w4aReasons.join(" · "),
          detail: `AMBER Retail Watch: ${w4aReasons.join("; ")} — review store impairment (ASC 360) and lease exit reserves.`,
          refs: dedupRefs(w4aRefs),
        });
      }

      // Watch 4B: 4-Wall EBITDA Margin < 10% or Take Rate < 3%
      const w4bReasons: string[] = [];
      const w4bRefs: RetailCellRef[] = [];
      const effFwMargin = hasErr("FOUR_WALL_EBITDA_MARGIN")
        ? undefined
        : fourWallMargin
          ? fourWallMargin.value
          : effFourWallVal !== undefined && netSales && !hasErr("NET_SALES") && !domainBad.has("NET_SALES")
            ? effFourWallVal / netSales.value
            : undefined;
      if (effFwMargin !== undefined && effFwMargin < 0.1) {
        w4bReasons.push(`Compressed 4-Wall Store EBITDA Margin (${fmtPct(effFwMargin)} < 10.00%)`);
        if (fourWallMargin) w4bRefs.push(fourWallMargin.ref);
        else if (netSales) w4bRefs.push(...effFourWallRefs, netSales.ref);
      }
      const effTake =
        hasErr("TAKE_RATE") || domainBad.has("TAKE_RATE")
          ? undefined
          : takeRate
            ? takeRate.value
            : gmv && netSales && !hasErr("GMV", "NET_SALES") && !domainBad.has("GMV") && !domainBad.has("NET_SALES")
              ? netSales.value / gmv.value
              : undefined;
      if (effTake !== undefined && effTake < 0.03) {
        w4bReasons.push(`Low Marketplace Take Rate (${fmtPct(effTake)} < 3.00%)`);
        if (takeRate) w4bRefs.push(takeRate.ref);
        else if (gmv && netSales) w4bRefs.push(gmv.ref, netSales.ref);
      }
      if (w4bReasons.length > 0) {
        checks.push({
          id: nextId(),
          kind: "RET_RISK_WATCH",
          sheet: sheet.name,
          period,
          accountKey: "RET_UNIT_ECON_WATCH",
          title: `4-Wall Margin / Marketplace Monetization Watch (${period})`,
          status: "WARNING",
          formattedExpected: "4-Wall ≥ 10.00% · Take Rate ≥ 3.00%",
          formattedActual: w4bReasons.join(" · "),
          detail: `AMBER Unit Economics Watch: ${w4bReasons.join("; ")}.`,
          refs: dedupRefs(w4bRefs),
        });
      }

      // Watch 4C: Hospitality Occupancy < 60%
      const effOccWatch =
        hasErr("OCCUPANCY_RATE") || domainBad.has("OCCUPANCY_RATE")
          ? undefined
          : occupancy
            ? occupancy.value
            : compOcc;
      if (effOccWatch !== undefined && effOccWatch < 0.6) {
        const w4cRefs: RetailCellRef[] = [];
        if (occupancy) w4cRefs.push(occupancy.ref);
        else if (occNights && availNights) w4cRefs.push(occNights.ref, availNights.ref);
        checks.push({
          id: nextId(),
          kind: "RET_RISK_WATCH",
          sheet: sheet.name,
          period,
          accountKey: "HOSP_REVPAR_WATCH",
          title: `Hospitality Occupancy Stress Watch (${period})`,
          status: "WARNING",
          formattedExpected: "Occupancy ≥ 60.00%",
          formattedActual: fmtPct(effOccWatch),
          detail: `AMBER USALI / STR Watch: Hotel occupancy (${fmtPct(effOccWatch)}) is below the 60.00% institutional break-even threshold.`,
          refs: dedupRefs(w4cRefs),
        });
      }

      // Watch 4D: Inventory Turnover < 2.0x or GMROI < 1.0x
      const w4dReasons: string[] = [];
      const w4dRefs: RetailCellRef[] = [];
      const effInvTurn =
        hasErr("INV_TURNOVER") || domainBad.has("INV_TURNOVER")
          ? undefined
          : invTurnover
            ? invTurnover.value
            : absCogsVal !== undefined && avgInventory && !hasErr("COGS", "AVG_INVENTORY") && !domainBad.has("AVG_INVENTORY")
              ? (absCogsVal * annFactor) / avgInventory.value
              : undefined;
      if (effInvTurn !== undefined && effInvTurn < 2.0) {
        w4dReasons.push(`Slow Inventory Turnover (${fmtMult(effInvTurn)} < 2.00x)`);
        if (invTurnover) w4dRefs.push(invTurnover.ref);
        else if (cogs && avgInventory) w4dRefs.push(cogs.ref, avgInventory.ref);
      }
      const effGmroi =
        hasErr("GMROI") || domainBad.has("GMROI")
          ? undefined
          : gmroi
            ? gmroi.value
            : effGpVal !== undefined && avgInventory && !hasErr("AVG_INVENTORY") && !domainBad.has("AVG_INVENTORY")
              ? (effGpVal * annFactor) / avgInventory.value
              : undefined;
      if (effGmroi !== undefined && effGmroi < 1.0) {
        w4dReasons.push(`Sub-1.0x GMROI (${fmtMult(effGmroi)} < 1.00x)`);
        if (gmroi) w4dRefs.push(gmroi.ref);
        else if (avgInventory) w4dRefs.push(...effGpRefs, avgInventory.ref);
      }
      if (w4dReasons.length > 0) {
        checks.push({
          id: nextId(),
          kind: "RET_RISK_WATCH",
          sheet: sheet.name,
          period,
          accountKey: "RET_INV_WATCH",
          title: `Inventory Productivity & GMROI Watch (${period})`,
          status: "WARNING",
          formattedExpected: "Turns ≥ 2.00x · GMROI ≥ 1.00x",
          formattedActual: w4dReasons.join(" · "),
          detail: `AMBER Inventory Watch: ${w4dReasons.join("; ")} — inspect slow-moving stock for ASC 330 LCNRV / markdown exposure.`,
          refs: dedupRefs(w4dRefs),
        });
      }

      const schedAdr = hasErr("ADR") || domainBad.has("ADR") ? undefined : adr ? adr.value : compAdr;
      const schedGm =
        hasErr("GROSS_MARGIN") || domainBad.has("GROSS_MARGIN")
          ? undefined
          : grossMargin
            ? grossMargin.value
            : effGpVal !== undefined && netSales && !hasErr("NET_SALES") && !domainBad.has("NET_SALES")
              ? effGpVal / netSales.value
              : undefined;

      schedule.push({
        sheet: sheet.name,
        period,
        currency: sheetCcy,
        monthsInPeriod,
        areaUnit,
        storeTol,
        moneyTol,
        begStores: begStores?.value,
        storeOpenings: openings?.value,
        storeClosings: closings?.value,
        netStoreAdds: effNetAdds,
        endStores: endStores?.value,
        avgStores: avgStores?.value,
        sellingArea: sellingArea?.value,
        salesPerArea: salesPerArea?.value,
        salesPerAreaIsAnnualized: salesPerArea?.isAnnualized,
        compSalesCurrent: compCurr?.value,
        compSalesPrior: compPrior?.value,
        compSalesGrowth: compGrowth?.value,
        compTrafficGrowth: compTraffic?.value,
        compTicketGrowth: compTicket?.value,
        gmv: gmv?.value,
        takeRate: effTake,
        totalOrders: totalOrders?.value,
        aov: aov?.value,
        availRoomNights: availNights?.value,
        occRoomNights: occNights?.value,
        occupancyRate: effOccWatch,
        roomRevenue: roomRev?.value,
        adr: schedAdr,
        revpar: revpar?.value,
        netSales: netSales?.value,
        cogs: absCogsVal,
        grossProfit: effGpVal,
        grossMargin: schedGm,
        storeOpex: storeOpex?.value,
        fourWallEbitda: effFourWallVal,
        fourWallEbitdaMargin: effFwMargin,
        avgInventory: avgInventory?.value,
        invTurnover: effInvTurn,
        gmroi: effGmroi,
      });

      prevSnap = snap;
    }
  }

  if (checks.length === 0) {
    return {
      sourceName,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      currency: options?.currency?.toUpperCase() ?? (detectedCurrencies.values().next().value ?? "USD"),
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: emptyMetrics,
      schedule,
      checks,
      warnings,
    };
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus = failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";
  const primaryCurrency = options?.currency?.toUpperCase() ?? (detectedCurrencies.values().next().value ?? "USD");

  const standardLabel =
    hasHospSignals && !hasRetailSignals && !hasEcomSignals
      ? hasIfrsSignals
        ? "IFRS / USALI & STR Hospitality"
        : "USALI / STR Hospitality"
      : hasEcomSignals && !hasRetailSignals && !hasHospSignals
        ? hasIfrsSignals
          ? "IFRS E-Commerce & Marketplace"
          : "SEC E-Commerce & Marketplace"
        : hasHospSignals
          ? hasIfrsSignals
            ? "IFRS Retail & USALI Hospitality"
            : "SEC Retail & USALI Hospitality"
          : hasIfrsSignals
            ? "IFRS Retail & E-Commerce"
            : "SEC / NRF Retail & E-Commerce";

  // RT57-12: Select latest* metrics chronologically across multi-sheet workbooks (not sheet insertion order!)
  const chronoSchedule = [...schedule].sort((a, b) => {
    const ka = parseRetPeriodOrder(a.period).endSortKey;
    const kb = parseRetPeriodOrder(b.period).endSortKey;
    if (ka !== kb) return ka - kb;
    return 0;
  });

  const latestOf = <T>(getter: (s: RetailPeriodSchedule) => T | undefined): { val: T; sched: RetailPeriodSchedule } | undefined => {
    for (let i = chronoSchedule.length - 1; i >= 0; i--) {
      const v = getter(chronoSchedule[i]!);
      if (v !== undefined) return { val: v, sched: chronoSchedule[i]! };
    }
    return undefined;
  };

  const lEndStores = latestOf((s) => s.endStores);
  const lNetStores = latestOf((s) => s.netStoreAdds);
  const lComp = latestOf((s) => s.compSalesGrowth);
  const lSalesArea = latestOf((s) => s.salesPerArea);
  const lGmv = latestOf((s) => s.gmv);
  const lTake = latestOf((s) => s.takeRate);
  const lAov = latestOf((s) => s.aov);
  const lOcc = latestOf((s) => s.occupancyRate);
  const lAdr = latestOf((s) => s.adr);
  const lRevpar = latestOf((s) => s.revpar);
  const lGm = latestOf((s) => s.grossMargin);
  const lFw = latestOf((s) => s.fourWallEbitdaMargin);
  const lTurn = latestOf((s) => s.invTurnover);
  const lGmroi = latestOf((s) => s.gmroi);

  const metrics: RetailAuditMetrics = {
    standardLabel,
    periodCount: schedule.length,
    latestPeriod: chronoSchedule[chronoSchedule.length - 1]?.period,
    latestEndStores: lEndStores?.val,
    latestNetStoreAdds: lNetStores?.val,
    latestCompSalesGrowth: lComp?.val,
    latestSalesPerArea: lSalesArea?.val,
    latestAreaUnit: lSalesArea?.sched.areaUnit,
    latestSalesPerAreaCurrency: lSalesArea?.sched.currency,
    latestGmv: lGmv?.val,
    latestGmvCurrency: lGmv?.sched.currency,
    latestTakeRate: lTake?.val,
    latestAov: lAov?.val,
    latestAovCurrency: lAov?.sched.currency,
    latestOccupancyRate: lOcc?.val,
    latestAdr: lAdr?.val,
    latestAdrCurrency: lAdr?.sched.currency,
    latestRevpar: lRevpar?.val,
    latestRevparCurrency: lRevpar?.sched.currency,
    latestGrossMargin: lGm?.val,
    latestFourWallEbitdaMargin: lFw?.val,
    latestInvTurnover: lTurn?.val,
    latestGmroi: lGmroi?.val,
  };

  return {
    sourceName,
    evaluatedAtIso,
    overallStatus,
    currency: primaryCurrency,
    passCount,
    warningCount,
    failCount,
    metrics,
    schedule,
    checks,
    warnings,
  };
}

export function buildRetailHospitalityAuditMemoMarkdown(
  report: RetailAuditReport,
  engagement?: EngagementMetadata,
): string {
  const esc = (s: string) => s.replace(/\|/g, "\\|").replace(/\r?\n/g, " ");
  const lines: string[] = [
    `# Crossfoot Retail, E-Commerce & Hospitality Unit Economics Audit Memo`,
    ``,
    `- **Client / Source:** ${esc(engagement?.clientName ?? report.sourceName)}`,
    ...(engagement?.engagementPeriod ? [`- **Engagement Period:** ${esc(engagement.engagementPeriod)}`] : []),
    ...(engagement?.preparedBy ? [`- **Prepared By:** ${esc(engagement.preparedBy)}`] : []),
    ...(engagement?.reviewer ? [`- **Reviewer:** ${esc(engagement.reviewer)}`] : []),
    `- **Standard:** ${report.metrics.standardLabel}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
    `- **Currency:** ${report.currency} · **Periods Audited:** ${report.metrics.periodCount}`,
  ];
  const m = report.metrics;
  if (m.latestEndStores !== undefined) {
    lines.push(
      `- **Latest Ending Store Count:** ${fmtCount(m.latestEndStores)}${m.latestNetStoreAdds !== undefined ? ` (Net Adds: ${fmtCount(m.latestNetStoreAdds)})` : ""}`,
    );
  }
  if (m.latestCompSalesGrowth !== undefined) {
    lines.push(`- **Latest Same-Store / Comp Sales Growth:** ${fmtPct(m.latestCompSalesGrowth)}`);
  }
  if (m.latestSalesPerArea !== undefined) {
    lines.push(
      `- **Latest Sales per ${m.latestAreaUnit === "SQM" ? "Sq M" : "Sq Ft"}:** ${fmtPerUnit(m.latestSalesPerArea, m.latestSalesPerAreaCurrency ?? report.currency)}`,
    );
  }
  if (m.latestGmv !== undefined || m.latestTakeRate !== undefined || m.latestAov !== undefined) {
    const parts: string[] = [];
    if (m.latestGmv !== undefined) parts.push(`GMV ${fmtMoney(m.latestGmv, m.latestGmvCurrency ?? report.currency)}`);
    if (m.latestTakeRate !== undefined) parts.push(`Take Rate ${fmtPct(m.latestTakeRate)}`);
    if (m.latestAov !== undefined) parts.push(`AOV ${fmtPerUnit(m.latestAov, m.latestAovCurrency ?? report.currency)}`);
    lines.push(`- **E-Commerce / Marketplace Unit Economics:** ${parts.join(" · ")}`);
  }
  if (m.latestRevpar !== undefined || m.latestAdr !== undefined || m.latestOccupancyRate !== undefined) {
    const parts: string[] = [];
    if (m.latestRevpar !== undefined) parts.push(`RevPAR ${fmtPerUnit(m.latestRevpar, m.latestRevparCurrency ?? report.currency)}`);
    if (m.latestAdr !== undefined) parts.push(`ADR ${fmtPerUnit(m.latestAdr, m.latestAdrCurrency ?? report.currency)}`);
    if (m.latestOccupancyRate !== undefined) parts.push(`Occupancy ${fmtPct(m.latestOccupancyRate)}`);
    lines.push(`- **Hospitality (USALI / STR) Unit Economics:** ${parts.join(" · ")}`);
  }
  if (m.latestFourWallEbitdaMargin !== undefined || m.latestInvTurnover !== undefined || m.latestGmroi !== undefined) {
    const parts: string[] = [];
    if (m.latestFourWallEbitdaMargin !== undefined) parts.push(`4-Wall EBITDA Margin ${fmtPct(m.latestFourWallEbitdaMargin)}`);
    if (m.latestInvTurnover !== undefined) parts.push(`Inventory Turnover ${fmtMult(m.latestInvTurnover)}`);
    if (m.latestGmroi !== undefined) parts.push(`GMROI ${fmtMult(m.latestGmroi)}`);
    lines.push(`- **4-Wall Profitability & Inventory Productivity:** ${parts.join(" · ")}`);
  }
  lines.push(
    ``,
    `## Audit Checks`,
    `| ID | Period | Check | Expected | Actual | Cells | Status | Detail |`,
    `| --- | --- | --- | --- | --- | --- | --- | --- |`,
  );
  for (const c of report.checks) {
    const refs = c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—";
    lines.push(
      `| ${c.id} | ${esc(c.period ?? "—")} | ${esc(c.title)} | ${esc(c.formattedExpected ?? "—")} | ${esc(c.formattedActual ?? "—")} | ${esc(refs)} | **${c.status}** | ${esc(c.detail)} |`,
    );
  }
  if (report.warnings.length > 0) {
    lines.push(``, `## Advisory Notes`);
    for (const w of report.warnings) lines.push(`- ${esc(w)}`);
  }
  lines.push(``, `_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload deterministic retail, e-commerce & hospitality unit economics verification)._`);
  return lines.join("\n");
}
