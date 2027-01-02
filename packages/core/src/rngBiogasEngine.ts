/**
 * Crossfoot Institutional Renewable Natural Gas (RNG), Landfill-Gas (LFG) &
 * Anaerobic-Digestion (AD) Biogas + EPA D3 RIN / LCFS / IRA §45Z Project-Finance Engine
 * (LANDMARK v21.0.0 — Enterprise Super-Engine #85 · 2,200 Canonical Functions!)
 *
 * Audits institutional RNG, LFG & dairy/swine anaerobic-digestion biogas project-finance
 * models (Opal Fuels, BP Archaea Energy, Montauk Renewables, Vanguard Renewables,
 * Clean Energy Fuels, Chevron / Brightmark, TotalEnergies Biogas):
 *  - Biogas Upgrading Physics: Inlet scfm × CH4% × Methane Recovery% × Uptime% -> Annual RNG MMBtu
 *    (Uptime >= 90% target; < 80% fail)
 *  - Statutory EPA RFS D3 RIN Conversion (11.727 D3 RINs / MMBtu HHV, 40 CFR §80.1426),
 *    CARB LCFS Carbon Intensity (CI gCO2e/MJ — allows negative dairy/swine AD CI down to -600!),
 *    IRA 26 U.S.C. §45Z Clean Fuel Production Credit eligibility (CI < 47.4 gCO2e/MJ) &
 *    Full Commodity + D3 RIN + LCFS + §45Z + Tipping-Fee Revenue Tie
 *  - Upgrading OpEx, Gas-Rights Royalty, EBITDA Margin (>= 40%) & CFADS Bridge
 *  - Upgrading Skid + Pipeline Interconnect CapEx, CapEx Intensity ($/MMBtu-yr) & LTC (<= 60%)
 *  - Project-Finance DSCR (>= 1.40x; fail < 1.15x) & LLCR (>= 1.50x; fail < 1.20x)
 *  - Gas-Rights Site Lease Tenor vs Debt Tenor (Zero Tail Risk >= Debt Tenor + 3 yrs),
 *    Fixed-Price Offtake WALT (>= 5.0 yrs), Fixed-Price Revenue Share (>= 50%) & DSRA (>= 6 mos)
 *  - Utility / Fuel Offtaker Credit Quality (IG >= 65%) & Subsidiary-Normalized Concentration
 *  - Fail-closed Formula Error, Stale Cache & Non-Negativity Integrity Gates
 *
 * Zero network calls. Strictly deterministic. Supports XLSX/XLSM/CSV/TSV & PDF.
 */

import { parseFinancialNumber } from "./decimal.ts";
import {
  CROSSFOOT_VERSION,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxWorkbookModel,
} from "./types.ts";

export type RngBiogasCheckStatus = "PASS" | "WATCH" | "FAIL";
export type RngBiogasOverallStatus = "PASS" | "WATCH" | "FAIL" | "INCOMPLETE";

export interface RngBiogasCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface RngOfftakerRow {
  offtaker: string;
  offtakerGroup: string;
  creditRating?: string;
  isInvestmentGrade?: boolean;
  annualMmbtu?: number;
  contractPricePerMmbtu?: number;
  sharePct?: number;
  refs: RngBiogasCellRef[];
  volumeRef?: RngBiogasCellRef;
  priceRef?: RngBiogasCellRef;
  shareRef?: RngBiogasCellRef;
}

export interface RngBiogasCheck {
  id: string;
  category: string;
  title: string;
  status: RngBiogasCheckStatus;
  expected?: string;
  actual?: string;
  detail: string;
  refs: RngBiogasCellRef[];
}

export interface RngBiogasMetrics {
  feedstockPathway?: "LFG" | "DAIRY_AD" | "FOOD_WASTE_AD" | "WWTP" | "UNKNOWN";
  rawBiogasScfm?: number;
  methaneContentPct?: number;
  methaneRecoveryPct?: number;
  plantUptimePct?: number;
  annualRngMmbtu?: number;
  carbonIntensityGco2Mj?: number;
  annualD3Rins?: number;
  d3RinPricePerRin?: number;
  commodityGasPricePerMmbtu?: number;
  commodityGasRevenue?: number;
  d3RinRevenue?: number;
  lcfsCreditRevenue?: number;
  sec45zCreditRevenue?: number;
  tippingFeeRevenue?: number;
  totalRevenue?: number;
  upgradingOpex?: number;
  gasRightsRoyaltyExpense?: number;
  gasRightsRoyaltyPct?: number;
  interconnectCompressionOpex?: number;
  totalOpex?: number;
  ebitda?: number;
  ebitdaMarginPct?: number;
  maintenanceCapex?: number;
  cashTaxes?: number;
  cfads?: number;
  upgradingCapex?: number;
  interconnectCapex?: number;
  totalProjectCapex?: number;
  capexPerMmbtuYr?: number;
  seniorDebt?: number;
  ltcPct?: number;
  annualDebtService?: number;
  dscr?: number;
  llcr?: number;
  dsraBalance?: number;
  dsraMonths?: number;
  gasRightsTenorYrs?: number;
  debtTenorYrs?: number;
  offtakeWaltYrs?: number;
  fixedPriceSharePct?: number;
  igOfftakerSharePct?: number;
  maxOfftakerSharePct?: number;
  maxOfftakerName?: string;
  rngScore: number;
  rngGrade: "A+" | "A" | "B" | "C" | "D" | "F";
}

export interface RngBiogasAuditOptions {
  /** Minimum plant uptime % (default 90.0%; fail < 80.0%) */
  minUptimePct?: number;
  /** Minimum EBITDA margin % (default 40.0%; fail < 22.0%) */
  minEbitdaMarginPct?: number;
  /** Maximum CapEx per annual MMBtu ($/MMBtu-yr, default 80; fail > 130) */
  maxCapexPerMmbtu?: number;
  /** Maximum Debt-to-Cost LTC % (default 60.0%; fail > 75.0%) */
  maxLtcPct?: number;
  /** Minimum Project DSCR (default 1.40x; fail < 1.15x) */
  minDscr?: number;
  /** Minimum Project LLCR (default 1.50x; fail < 1.20x) */
  minLlcr?: number;
  /** Minimum DSRA months (default 6.0; fail < 3.0) */
  minDsraMonths?: number;
  /** Minimum Fixed-Price Offtake WALT in years (default 5.0; fail < 2.0) */
  minOfftakeWaltYrs?: number;
  /** Minimum Fixed-Price / Contracted Revenue Share % (default 50.0%; fail < 25.0%) */
  minFixedPricePct?: number;
  /** Minimum Investment-Grade offtaker share % (default 65.0%; fail < 40.0%) */
  minIgOfftakerPct?: number;
  /** Maximum single-offtaker concentration % (default 35.0%; fail > 55.0%) */
  maxOfftakerConcPct?: number;
  /** Materiality tolerance in workbook currency (default 10000; 0 = exact) */
  materialityAbs?: number;
  /** Override currency code */
  currency?: string;
}

export interface RngBiogasAuditReport {
  engineVersion: string;
  sourceName: string;
  sourceKind: "XLSX" | "PDF";
  currency: string;
  periodLabel: string;
  overallStatus: RngBiogasOverallStatus;
  passCount: number;
  watchCount: number;
  failCount: number;
  metrics: RngBiogasMetrics;
  offtakers: RngOfftakerRow[];
  checks: RngBiogasCheck[];
  warnings: string[];
  summary: string;
}

interface ExtractedMetric {
  value: number;
  ref: RngBiogasCellRef;
  label: string;
  raw?: string;
}

type MetricKey =
  | "rawBiogasScfm"
  | "methaneContentPct"
  | "methaneRecoveryPct"
  | "plantUptimePct"
  | "annualRngMmbtu"
  | "carbonIntensityGco2Mj"
  | "annualD3Rins"
  | "d3RinPricePerRin"
  | "commodityGasPricePerMmbtu"
  | "commodityGasRevenue"
  | "d3RinRevenue"
  | "lcfsCreditRevenue"
  | "sec45zCreditRevenue"
  | "tippingFeeRevenue"
  | "totalRevenue"
  | "upgradingOpex"
  | "gasRightsRoyaltyExpense"
  | "gasRightsRoyaltyPct"
  | "interconnectCompressionOpex"
  | "totalOpex"
  | "ebitda"
  | "ebitdaMarginPct"
  | "maintenanceCapex"
  | "cashTaxes"
  | "cfads"
  | "upgradingCapex"
  | "interconnectCapex"
  | "totalProjectCapex"
  | "capexPerMmbtuYr"
  | "seniorDebt"
  | "ltcPct"
  | "annualDebtService"
  | "dscr"
  | "llcr"
  | "dsraBalance"
  | "dsraMonths"
  | "gasRightsTenorYrs"
  | "debtTenorYrs"
  | "offtakeWaltYrs"
  | "fixedPriceSharePct";

/** Statutory EPA RFS D3 RIN equivalence: 11.727 ethanol-equivalent RINs per MMBtu (HHV) RNG (40 CFR §80.1426). */
export const EPA_D3_RINS_PER_MMBTU = 11.727;

const CURRENCY_SYM: Record<string, string> = {
  USD: "$",
  EUR: "€",
  GBP: "£",
  CAD: "C$",
  AUD: "A$",
  CHF: "CHF ",
  JPY: "¥",
  KRW: "₩",
  SGD: "S$",
  HKD: "HK$",
  INR: "₹",
  CNY: "CN¥",
  MXN: "MX$",
  BRL: "R$",
  ZAR: "R",
  NZD: "NZ$",
  SEK: "SEK ",
  NOK: "NOK ",
  DKK: "DKK ",
  TWD: "NT$",
  PLN: "PLN ",
};

function ccySymbol(ccy: string): string {
  return CURRENCY_SYM[ccy.toUpperCase()] ?? `${ccy} `;
}

function fmtMoney(v: number | undefined, ccy: string): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  const sym = ccySymbol(ccy);
  const abs = Math.abs(v);
  const sign = v < 0 ? "-" : "";
  const zeroDec = ccy === "JPY" || ccy === "KRW";
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${abs.toLocaleString("en-US", { maximumFractionDigits: zeroDec ? 0 : 1 })}`;
  return `${sign}${sym}${abs.toFixed(zeroDec ? 0 : 2)}`;
}

function fmtMmbtu(v: number | undefined): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  if (Math.abs(v) >= 1e6) return `${(v / 1e6).toFixed(2)}M MMBtu`;
  return `${Math.round(v).toLocaleString("en-US")} MMBtu`;
}

function fmtPct(v: number | undefined, dec = 1): string {
  return v !== undefined && Number.isFinite(v) ? `${v.toFixed(dec)}%` : "—";
}

function fmtMult(v: number | undefined, dec = 2): string {
  return v !== undefined && Number.isFinite(v) ? `${v.toFixed(dec)}x` : "—";
}

function cleanText(raw: string): string {
  return raw
    .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "")
    .replace(/\s+/g, " ")
    .trim();
}

function mdCell(v: string | number | undefined, escapePipes = false): string {
  const s = cleanText(String(v ?? "—"));
  return escapePipes ? s.replace(/\|/g, "\\|") : s;
}

function isWorkbook(src: XlsxWorkbookModel | PdfExtractionResult): src is XlsxWorkbookModel {
  return "sheets" in src && Array.isArray((src as XlsxWorkbookModel).sheets);
}

const RNG_ANCHOR_RE =
  /(?<![a-z0-9])(?:renewable[\s_-]+natural[\s_-]+gas|biomethane|landfill[\s_-]+gas(?:[\s_-]+(?:to[\s_-]+rng|project|facility|upgrading))?|anaerobic[\s_-]+digester|anaerobic[\s_-]+digestion|biogas[\s_-]+(?:upgrading|project|facility|plant|rng)|d3[\s_-]+rins?|epa[\s_-]+d3|opal[\s_-]+fuels|archaea[\s_-]+energy|montauk[\s_-]+renewables|vanguard[\s_-]+renewables|rng[\s_-]+(?:project|facility|plant|output|production|offtake|biogas|upgrading|interconnect))(?![a-z0-9])/i;

const NEGATED_RNG_RE =
  /(?<![a-z0-9])(?:(?:not\s+(?:a\s+)?|non[-\s]?|no\s+|zero\s+|without\s+|excludes?\s+|does\s+not\s+(?:(?:own|operate|include|contain|have|produce)(?:\s+or\s+(?:own|operate|include|contain|have|produce))*\s+)(?:any\s+)?)(?:(?:dairy|swine|food[\s_-]+waste|landfill|wwtp|any|other)\s+){0,2}(?:renewable[\s_-]+natural[\s_-]+gas|rng|biomethane|landfill[\s_-]+gas(?:[\s_-]+to[\s_-]+rng)?|lfg|anaerobic[\s_-]+digest(?:er|ion)|biogas(?:[\s_-]+upgrading)?|d3[\s_-]+rins?)(?:\s+(?:facilities?|assets?|plants?|projects?|credits?|exposure|output|production|upgrading|operations?))?(?:(?:,\s*(?:or|and)\s+|\s*,\s*|\s+(?:or|and)\s+)(?:(?:dairy|swine|food[\s_-]+waste|landfill|wwtp|any|other)\s+){0,2}(?:renewable[\s_-]+natural[\s_-]+gas|rng|biomethane|landfill[\s_-]+gas(?:[\s_-]+to[\s_-]+rng)?|lfg|anaerobic[\s_-]+digest(?:er|ion)|biogas(?:[\s_-]+upgrading)?|d3[\s_-]+rins?)(?:\s+(?:facilities?|assets?|plants?|projects?|credits?|exposure|output|production|upgrading|operations?))?)*)(?![a-z0-9])/i;

const RNG_SHEET_RE =
  /(?<![a-z0-9])(?:rng\w*|biogas|biomethane|lfg|landfill[\s_]*gas|digester|rin\w*|lcfs|offtakers?|debt|cfads|summary|model|input|assumption|dashboard|overview|project)(?![a-z0-9])/i;

const UNRELATED_SHEET_RE =
  /(?<![a-z0-9])(?:cold[\s_]*storage|railcar\w*|rolling[\s_]*stock|desal\w*|swro|iwp|dac|45q|carbon[\s_]*removal|saf|biorefinery|geothermal|egs|cpace|solar|ftth|fiber|rmbs|mortgage|nuclear|smr|offshore[\s_]*wind|lng|lithium|aviation|telecom|bess|semiconductor|clearing|continuation|stadium|eca|settlement|music|litigation|msr|timber|cat[\s_]*bond|student|credit[\s_]*card|franchise|crypto|auto[\s_]*abs|gpu|pharma|shipping)(?![a-z0-9])/i;

const EXCEL_ERR_RE =
  /^#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|GETTING_DATA|SPILL!|CALC!|FIELD!|BLOCKED!|CONNECT!|UNKNOWN!|ERROR!|CYCLE!)$/i;

const RNG_DOMAIN_KEYS = new Set<MetricKey>([
  "rawBiogasScfm",
  "methaneContentPct",
  "methaneRecoveryPct",
  "plantUptimePct",
  "annualRngMmbtu",
  "carbonIntensityGco2Mj",
  "annualD3Rins",
  "d3RinPricePerRin",
  "d3RinRevenue",
  "lcfsCreditRevenue",
  "sec45zCreditRevenue",
  "gasRightsRoyaltyExpense",
  "gasRightsTenorYrs",
  "capexPerMmbtuYr",
]);

function detectCurrencyFromText(text: string): string | undefined {
  const localeMatch = text.match(/\[\$([^-\]]*)(?:-([^\]]+))?\]/);
  if (localeMatch) {
    const sym = (localeMatch[1] ?? "").trim();
    const lcid = (localeMatch[2] ?? "").trim().toUpperCase();
    if (/^(?:USD|US\$|\$)$/i.test(sym) || (sym === "" && (lcid === "409" || lcid === "0409" || lcid === "EN-US"))) return "USD";
    if (/^¥$/.test(sym) && (lcid === "804" || lcid === "0804" || lcid === "ZH-CN")) return "CNY";
    if (/^kr$/i.test(sym)) {
      if (lcid === "41D" || lcid === "041D") return "SEK";
      if (lcid === "414" || lcid === "0414" || lcid === "814") return "NOK";
      if (lcid === "406" || lcid === "0406") return "DKK";
    }
    if (/^z[lł]$/i.test(sym) || lcid === "415" || lcid === "0415") return "PLN";
    if (/^R$/i.test(sym)) return "ZAR";
  }
  const probe = localeMatch && localeMatch[1]?.trim() ? localeMatch[1]! : text;
  if (/\bEUR\b|€/i.test(probe)) return "EUR";
  if (/\bGBP\b|£/i.test(probe)) return "GBP";
  if (/\bCAD\b|C\$/i.test(probe)) return "CAD";
  if (/\bAUD\b|A\$/i.test(probe)) return "AUD";
  if (/\bNZD\b|NZ\$/i.test(probe)) return "NZD";
  if (/\bSGD\b|S\$/i.test(probe)) return "SGD";
  if (/\bHKD\b|HK\$/i.test(probe)) return "HKD";
  if (/\bMXN\b|MX\$/i.test(probe)) return "MXN";
  if (/\bBRL\b|R\$/i.test(probe)) return "BRL";
  if (/\bTWD\b|NT\$/i.test(probe)) return "TWD";
  if (/\bINR\b|₹/i.test(probe)) return "INR";
  if (/\bKRW\b|₩/i.test(probe)) return "KRW";
  if (/\bCNY\b|CN¥/i.test(probe)) return "CNY";
  if (/\bJPY\b|¥/i.test(probe)) return "JPY";
  if (/\bCHF\b/i.test(probe)) return "CHF";
  if (/\bSEK\b/i.test(probe)) return "SEK";
  if (/\bNOK\b/i.test(probe)) return "NOK";
  if (/\bDKK\b/i.test(probe)) return "DKK";
  if (/\bPLN\b|z[lł]/i.test(probe)) return "PLN";
  if (/\bZAR\b/i.test(probe)) return "ZAR";
  const cleanedForUsd = text.replace(/\[\$[^\]]*\]/g, "");
  if (/\b(?:USD|US\$)\b|\$/i.test(cleanedForUsd)) return "USD";
  return undefined;
}

function detectScaleFromHeader(text: string): number {
  const rawLow = text.toLowerCase();
  const s = rawLow.replace(/\b\d+(?:\.\d+)?\s*(?:millions?|billions?|thousands?)\s+(?:mmbtu|rins?|d3\s+rins?|scf|scfm|gallons?|tons?|tonnes?|mt|head|cows?)\b/g, " ");
  const isProse = /\b(?:invested|saves?|saving|spent|costing|generated|worth|exceeds?|upgraded?|of\s+(?:upgrades?|savings?|capex|investments?))\b/.test(s);
  const ccyPat = "(?:usd|eur|gbp|cad|aud|nzd|sgd|hkd|mxn|brl|inr|krw|cny|jpy|chf|zar|sek|nok|dkk|twd|pln|us\\$|c\\$|a\\$|nz\\$|s\\$|hk\\$|mx\\$|r\\$|nt\\$|cn¥|\\$|€|£|¥|₹|₩)";
  if (new RegExp(`\\(\\s*(?:${ccyPat}?\\s*(?:in\\s+)?(?:billions?|bn)|${ccyPat}\\s*b)\\s*\\)`).test(s)) return 1e9;
  if (new RegExp(`\\(\\s*(?:${ccyPat}?\\s*(?:in\\s+)?(?:millions?|mm|mn)|${ccyPat}\\s*m)\\s*\\)`).test(s)) return 1e6;
  if (new RegExp(`\\(\\s*(?:${ccyPat}?\\s*(?:in\\s+)?(?:thousands?|'000|000s)|${ccyPat}\\s*(?:k|'000|000s))\\s*\\)`).test(s)) return 1e3;
  if (isProse) return 1;
  if (new RegExp(`(?:^|[\\s(\\[])(?:in\\s+${ccyPat}?\\s*(?:billions?|bn)|${ccyPat}\\s*(?:in\\s+)?(?:billions?|bn|b))(?:$|[\\s)\\],;:])`).test(s)) return 1e9;
  if (new RegExp(`(?:^|[\\s(\\[])(?:in\\s+${ccyPat}?\\s*(?:millions?|mm|mn)|${ccyPat}\\s*(?:in\\s+)?(?:millions?|mm|mn|m))(?:$|[\\s)\\],;:])`).test(s)) return 1e6;
  if (new RegExp(`(?:^|[\\s(\\[])(?:in\\s+${ccyPat}?\\s*(?:thousands?|'000|000s)|${ccyPat}\\s*(?:in\\s+)?(?:thousands?|k|'000|000s))(?:$|[\\s)\\],;:])`).test(s)) return 1e3;
  return 1;
}

function isUnitMetricKey(key: MetricKey): boolean {
  return (
    key === "rawBiogasScfm" ||
    key === "methaneContentPct" ||
    key === "methaneRecoveryPct" ||
    key === "plantUptimePct" ||
    key === "annualRngMmbtu" ||
    key === "carbonIntensityGco2Mj" ||
    key === "annualD3Rins" ||
    key === "d3RinPricePerRin" ||
    key === "commodityGasPricePerMmbtu" ||
    key === "gasRightsRoyaltyPct" ||
    key === "ebitdaMarginPct" ||
    key === "capexPerMmbtuYr" ||
    key === "ltcPct" ||
    key === "dscr" ||
    key === "llcr" ||
    key === "dsraMonths" ||
    key === "gasRightsTenorYrs" ||
    key === "debtTenorYrs" ||
    key === "offtakeWaltYrs" ||
    key === "fixedPriceSharePct"
  );
}

function isPctMetricKey(key: MetricKey): boolean {
  return (
    key === "methaneContentPct" ||
    key === "methaneRecoveryPct" ||
    key === "plantUptimePct" ||
    key === "gasRightsRoyaltyPct" ||
    key === "ebitdaMarginPct" ||
    key === "ltcPct" ||
    key === "fixedPriceSharePct"
  );
}

function normalizePctValue(val: number, excelPctFmt?: string | boolean, raw?: string): number {
  if (raw && raw.includes("%")) return val;
  if (typeof excelPctFmt === "string" && /"[^"]*%[^"]*"/.test(excelPctFmt)) return val;
  let hasExcelPct = false;
  if (typeof excelPctFmt === "boolean") {
    hasExcelPct = excelPctFmt;
  } else if (typeof excelPctFmt === "string") {
    const unquoted = excelPctFmt.replace(/"[^"]*"/g, "").replace(/\\./g, "");
    hasExcelPct = unquoted.includes("%");
  }
  if (hasExcelPct) return val * 100;
  if (Math.abs(val) > 0 && Math.abs(val) <= 1.0) return val * 100;
  return val;
}

function parseFlexibleNumber(raw: string, bannerScale = 1): number | undefined {
  const s = cleanText(raw);
  if (!s || s === "-" || s === "—" || s === "–" || /^n\/?a$/i.test(s)) return undefined;
  const stripped = s
    .replace(/^(?:(?:US|MX|HK|NZ|NT|CN)\$|[ACSR]\$|CN¥|\b(?:USD|EUR|GBP|CAD|AUD|NZD|SGD|HKD|MXN|BRL|INR|KRW|CNY|JPY|CHF|ZAR|SEK|NOK|DKK|TWD|PLN)\b|R\s+|[₪₩₹$€£¥])\s*/i, "")
    .replace(/\s*(?:scfm|mmbtu(?:\s*\/\s*yr)?|d3\s*rins?|rins?(?:\s*\/\s*yr)?|gco2e?\s*\/\s*mj|kgco2e?\s*\/\s*mmbtu|\s*\/\s*rin|\s*\/\s*mmbtu(?:\s*-\s*yr|\s*\/\s*yr)?|yrs?|years?|mos?|months?|x)\s*$/i, "")
    .replace(/(\d)\s*mn\b/gi, "$1MM")
    .replace(/(\d)\s*millions?\b/gi, "$1MM")
    .replace(/(\d)\s*billions?\b/gi, "$1B")
    .replace(/(\d)\s*thousands?\b/gi, "$1K")
    .trim();
  const parsed = parseFinancialNumber(stripped, {
    bannerScale: BigInt(Math.round(bannerScale)),
  });
  if (parsed) return Number(parsed.valueMicro) / 1_000_000;
  const numMatch = stripped.match(/^([+-]?\d[\d,]*(?:\.\d+)?)$/);
  if (numMatch) {
    const n = Number(numMatch[1]!.replace(/,/g, ""));
    return Number.isFinite(n) ? n * bannerScale : undefined;
  }
  return undefined;
}

function detectFeedstockPathway(text: string): RngBiogasMetrics["feedstockPathway"] | undefined {
  const s = text.toLowerCase();
  if (/\b(?:dairy|manure|swine|livestock|digester|anaerobic\s+digestion)\b/.test(s)) return "DAIRY_AD";
  if (/\b(?:food\s+waste|organic\s+waste|source[-\s]?separated)\b/.test(s)) return "FOOD_WASTE_AD";
  if (/\b(?:wastewater|wwtp|biosolids|sludge)\b/.test(s)) return "WWTP";
  if (/\b(?:landfill|\blfg\b|msw\s+landfill)\b/.test(s)) return "LFG";
  return undefined;
}

function applyRngUnitConversion(
  key: MetricKey,
  val: number,
  unitContext: string,
  hasInlineSuffix: boolean,
): number {
  let out = val;
  if (key === "rawBiogasScfm") {
    if (/\bmmcf\s*\/\s*d(?:ay)?\b|\bmmscfd\b/i.test(unitContext)) out = (out * 1_000_000) / 1440;
    else if (/\bmcf\s*\/\s*d(?:ay)?\b|\bmscfd\b/i.test(unitContext)) out = (out * 1000) / 1440;
    else if (/\bnm[3³]\s*\/\s*h(?:r|our)?\b/i.test(unitContext)) out = (out * 35.3147) / 60;
  } else if (key === "carbonIntensityGco2Mj" && /kg\s*co2e?\s*\/\s*mmbtu/i.test(unitContext)) {
    // Exact 1 MMBtu = 1,055.05585 MJ -> 1000 / 1055.05585 = 0.94781712
    out = out * (1000 / 1055.05585);
  } else if (
    (key === "offtakeWaltYrs" || key === "gasRightsTenorYrs" || key === "debtTenorYrs") &&
    /\b(?:mos?|months?)\b/i.test(unitContext) &&
    !/\b(?:yrs?|years?)\b/i.test(unitContext)
  ) {
    out = out / 12;
  } else if ((key === "annualRngMmbtu" || key === "annualD3Rins") && !hasInlineSuffix) {
    if (
      /\(\s*(?:millions?|mm|mn)\s*(?:mmbtu|rins?|d3\s*rins?)?\s*\)/i.test(unitContext) ||
      /\b(?:mm|millions?)\s*(?:mmbtu|d3\s*rins?|rins?)\b/i.test(unitContext)
    ) {
      out = out * 1e6;
    } else if (
      /\(\s*(?:thousands?|k|'000s?|000s)\s*(?:mmbtu|rins?|d3\s*rins?)?\s*\)/i.test(unitContext) ||
      /\b(?:k\s*mmbtu|kmmbtu|k\s*rins?|thousands?\s*(?:mmbtu|d3\s*rins?|rins?))\b/i.test(unitContext)
    ) {
      out = out * 1e3;
    }
  }
  return out;
}

function classifyMetricLabel(rawLabel: string): MetricKey | undefined {
  const l = cleanText(rawLabel).toLowerCase();
  if (!l || l.length < 2) return undefined;

  if (
    /\b(?:sensitivity|downside\s+case|upside\s+case|stress\s+case|covenant|trigger\s+(?:level|threshold)|lock[-\s]?up|cash\s+sweep|target\b|minimum\s+.*required|maximum\s+.*allowed|benchmark|peer\s+avg|industry\s+avg|prior\s+year|illustrative|example)\b/.test(
      l,
    )
  ) {
    return undefined;
  }

  // Biogas Inlet, Methane %, Recovery, Uptime & RNG Output
  if (
    /\b(?:raw\s+biogas|inlet\s+(?:biogas|lfg|gas)|landfill\s+gas\s+flow|biogas\s+flow|design\s+inlet)\b/.test(l) &&
    !/\b(?:revenue|price|cost|expense|capex|tenor|pressure|%|pct|methane|ch4|share)\b/.test(l)
  ) {
    return "rawBiogasScfm";
  }
  if (/\b(?:methane|ch4)\s*(?:content|concentration|share|purity)\b/.test(l)) {
    return "methaneContentPct";
  }
  if (/\b(?:methane|ch4)\s*(?:recovery|capture\s+efficiency|yield)\b/.test(l)) {
    return "methaneRecoveryPct";
  }
  if (/\b(?:plant\s+|upgrading\s+|facility\s+)?(?:uptime|availability|on[-\s]?stream\s+(?:factor|rate))\b/.test(l)) {
    return "plantUptimePct";
  }
  if (
    /\b(?:annual\s+)?(?:rng|biomethane|pipeline\s+gas)\s*(?:output|production|volume|generation|deliveries)\b/.test(l) &&
    !/\b(?:revenue|price|cost|expense|capex|\$|€|£|per\s+mmbtu|\/\s*mmbtu|%|pct|share|growth|cagr|margin)\b/.test(l)
  ) {
    return "annualRngMmbtu";
  }
  if (
    /\b(?:carbon\s+intensity|\bci\s+score\b|\blcfs\s+ci\b|\b45z\s+ci\b)\b/.test(l) &&
    !/\b(?:revenue|credit\s+revenue|value\s*\(\$|price|%|pct|reduction|delta|change|threshold)\b/.test(l)
  ) {
    return "carbonIntensityGco2Mj";
  }

  // D3 RINs, Gas Price & Revenue Stack
  if (/\b(?:d3\s+rin|rin)\s*(?:price|realized\s+price|value\s+per\s+rin)\b/.test(l) || /\b(?:d3\s+rin)\b.*(?:\/\s*rin|per\s+rin)/.test(l)) {
    return "d3RinPricePerRin";
  }
  if (
    /\b(?:annual\s+)?(?:d3\s+rins?|epa\s+d3\s+rins?)\s*(?:generated|produced|volume|minted|output)?\b/.test(l) &&
    !/\b(?:revenue|income|price|sales|\$|€|£|\/\s*rin|%|pct|share|mix|discount)\b/.test(l)
  ) {
    return "annualD3Rins";
  }
  if (/\b(?:henry\s+hub|commodity\s+gas|brown\s+gas|natural\s+gas)\s*(?:price|realized\s+price)\b/.test(l)) {
    return "commodityGasPricePerMmbtu";
  }
  const notRevRate = /\b(?:%|pct|margin|share|mix|growth|change|yoy|cagr|price|rate|\/\s*mmbtu|\/\s*rin|\/\s*gal(?:lon)?|per\s+mmbtu|per\s+rin|per\s+gal(?:lon)?)\b/;
  if (
    (/\b(?:total)\s+(?:(?:rng|biogas|project|facility|plant|annual|gross)\s+){0,3}(?:revenue|revenues)\b/.test(l) ||
      /^(?:annual\s+)?rng\s+(?:revenue|revenues)\b/.test(l)) &&
    !notRevRate.test(l)
  ) {
    return "totalRevenue";
  }
  if (/\b(?:d3\s+rin|rin)\s*(?:revenue|revenues|income|sales|proceeds)\b/.test(l) && !notRevRate.test(l)) {
    return "d3RinRevenue";
  }
  if (/\b(?:lcfs|low\s+carbon\s+fuel)\s*(?:credit\s+)?(?:revenue|revenues|income|sales|proceeds)\b/.test(l) && !notRevRate.test(l)) {
    return "lcfsCreditRevenue";
  }
  if (/\b(?:45z|§45z|sec(?:tion)?\s*45z|clean\s+fuel\s+production\s+credit)\b.*\b(?:revenue|income|credit|value|benefit|proceeds)\b/.test(l) && !notRevRate.test(l)) {
    return "sec45zCreditRevenue";
  }
  if (/\b(?:commodity|brown\s+gas|physical\s+gas|natural\s+gas|rng\s+molecule)\s*(?:revenue|revenues|income|sales)\b/.test(l) && !notRevRate.test(l)) {
    return "commodityGasRevenue";
  }
  if (/\b(?:tipping\s+fee|host\s+fee|other\s+project|ancillary)\s*(?:revenue|revenues|income)\b/.test(l) && !notRevRate.test(l)) {
    return "tippingFeeRevenue";
  }

  // OpEx, Gas-Rights Royalty, EBITDA & CFADS
  if (/\b(?:gas\s+rights|landfill\s+royalty|host\s+royalty|royalty)\b.*(?:%|\b(?:rate|share|pct)\b)/.test(l)) {
    return "gasRightsRoyaltyPct";
  }
  if (/\b(?:ebitda)\b.*(?:%|\b(?:margin|ratio|pct)\b)/.test(l)) {
    return "ebitdaMarginPct";
  }
  if (/\b(?:gas\s+rights|landfill\s+royalty|host\s+royalty|feedstock\s+royalty)\b.*\b(?:expense|cost|fee|payment)\b/.test(l) && !/\b(?:%|pct|rate|tenor|term|yrs?)\b/.test(l)) {
    return "gasRightsRoyaltyExpense";
  }
  if (/\b(?:interconnect|pipeline\s+transport|compression|tariff)\b.*\b(?:opex|expense|cost|fee)\b/.test(l) && !/\b(?:capex|capital|%|pct)\b/.test(l)) {
    return "interconnectCompressionOpex";
  }
  if (/\b(?:total)\s*(?:annual\s+)?(?:project\s+|facility\s+|plant\s+)?(?:operating\s+expenses?|opex|operating\s+costs?)\b/.test(l) && !/\b(?:%|pct|margin|ratio|\/\s*mmbtu|upgrading)\b/.test(l)) {
    return "totalOpex";
  }
  if (/\b(?:upgrading|plant\s+o&m|o&m|operating\s*(?:&|and)\s*maint\w*|power\s*(?:&|and)\s*utilities|membrane)\b.*\b(?:opex|expense|cost|spend)\b/.test(l) && !/\b(?:capex|capital|%|pct)\b/.test(l)) {
    return "upgradingOpex";
  }
  if (/\b(?:maintenance\s+capex|sustaining\s+capex|recurring\s+capex)\b/.test(l) && !/\b(?:%|pct|ratio)\b/.test(l)) {
    return "maintenanceCapex";
  }
  if (/\b(?:cash\s+tax(?:es)?|income\s+tax(?:es)?\s+paid)\b/.test(l) && !/\b(?:%|pct|rate|credit)\b/.test(l)) {
    return "cashTaxes";
  }
  if (/\b(?:cfads|cash\s+flow\s+available\s+for\s+debt\s+service)\b/.test(l) && !/\b(?:%|pct|margin|ratio)\b/.test(l)) {
    return "cfads";
  }
  if (/\b(?:adjusted\s+|project\s+)?ebitda\b/.test(l) && !/\b(?:%|pct|margin|multiple|ratio|\/\s*mmbtu)\b/.test(l)) {
    return "ebitda";
  }

  // CapEx, CapEx Intensity & Debt Structure
  if (/\b(?:capex\s+intensity|capex\s+per\s+mmbtu|capex\s*\/\s*mmbtu)\b/.test(l)) {
    return "capexPerMmbtuYr";
  }
  if (/\b(?:ltc|loan[-\s]to[-\s]cost|debt[-\s]to[-\s](?:cost|capital)|project\s+leverage\s*%)\b/.test(l)) {
    return "ltcPct";
  }
  if (/\b(?:upgrading|gas\s+processing|digester|skid)\b.*\b(?:capex|capital\s+cost)\b/.test(l) && !/\b(?:total|per\s+mmbtu|\/\s*mmbtu|%|pct)\b/.test(l)) {
    return "upgradingCapex";
  }
  if (/\b(?:interconnect|pipeline\s+tie[-\s]?in|injection\s+station)\b.*\b(?:capex|capital\s+cost)\b/.test(l) && !/\b(?:total|per\s+mmbtu|\/\s*mmbtu|%|pct)\b/.test(l)) {
    return "interconnectCapex";
  }
  if (/\b(?:total\s+)?(?:project\s+|development\s+|installed\s+)?(?:capex|capital\s+cost)\b/.test(l) && !/\b(?:maint\w*|sustaining|recurring|per\s+mmbtu|\/\s*mmbtu|%|pct|intensity)\b/.test(l)) {
    return "totalProjectCapex";
  }
  const notDebtBal = /(?:\b(?:bad|expense|provision|allowance|write[-\s]?off|subordinated|mezzanine|ltc|ltv|yield|coupon|spread|rate|pct|service|coverage|dscr|llcr|ratio|reserve|maturity|tenor|walt)\b|%)/;
  if (/\b(?:total\s+)?(?:senior\s+|project\s+|term\s+)?(?:debt|loan\s+balance|loan\s+amount|facility\s+size)\b/.test(l) && !notDebtBal.test(l)) {
    return "seniorDebt";
  }

  // Debt Service, DSCR, LLCR, DSRA, Tenors & Offtake
  if (/\b(?:annual\s+)?(?:total\s+)?(?:debt\s+service|scheduled\s+principal\s*(?:&|and|\+)\s*interest)\b/.test(l) && !/\b(?:coverage|ratio|dscr|llcr|reserve)\b/.test(l)) {
    return "annualDebtService";
  }
  if (/\b(?:project\s+|min(?:imum)?\s+|avg\s+)?(?:dscr|debt\s+service\s+coverage\s+ratio)\b/.test(l)) {
    return "dscr";
  }
  if (/\b(?:llcr|loan\s+life\s+coverage\s+ratio)\b/.test(l)) {
    return "llcr";
  }
  if (/\b(?:dsra|debt\s+service\s+reserve)\b.*\b(?:months?|mos?|runway)\b/.test(l) && !/\bratio\b/.test(l)) {
    return "dsraMonths";
  }
  if (
    (/\b(?:dsra|debt\s+service\s+reserve)\b.*\b(?:balance|funded|amount|cash|account)\b/.test(l) || /^dsra$/i.test(l)) &&
    !/(?:\b(?:pct|months?|mos?|coverage|runway)\b|%)/.test(l)
  ) {
    return "dsraBalance";
  }
  if (/\b(?:gas\s+rights|landfill\s+lease|site\s+lease|feedstock\s+(?:agreement|lease))\b.*\b(?:tenor|term|remaining|life|years?|yrs?)\b/.test(l)) {
    return "gasRightsTenorYrs";
  }
  if (/\b(?:debt|loan|facility)\s*(?:tenor|maturity|term)\b/.test(l)) {
    return "debtTenorYrs";
  }
  if (/\b(?:fixed[\s_-]?price|contracted|hedged)\b.*\b(?:revenue\s+|offtake\s+|rng\s+)?(?:share|mix|%|pct|percent)\b/.test(l)) {
    return "fixedPriceSharePct";
  }
  if (/\b(?:offtake|dispensing|gsa|gas\s+supply)\b.*\b(?:walt|tenor|term|weighted\s+avg)\b/.test(l) || /\bofftake\s+walt\b/.test(l)) {
    return "offtakeWaltYrs";
  }

  return undefined;
}

const IG_RATINGS = new Set([
  "AAA", "AA+", "AA", "AA-", "A+", "A", "A-", "BBB+", "BBB", "BBB-",
  "AA1", "AA2", "AA3", "A1", "A2", "A3", "BAA1", "BAA2", "BAA3",
  "A-1+", "A-1", "P-1", "F1+", "F1",
]);

const HY_RATINGS = new Set([
  "BB+", "BB", "BB-", "B+", "B", "B-", "CCC+", "CCC", "CCC-", "CC", "C", "D", "SD", "RD",
  "BA1", "BA2", "BA3", "B1", "B2", "B3", "CAA1", "CAA2", "CAA3", "CA",
]);

function parseCreditRating(raw: string): { rating?: string; isIg?: boolean } {
  const clean = cleanText(raw);
  if (!clean || /^(?:—|-|n\/?a|nr|unrated|not\s*rated|tbd)$/i.test(clean)) return {};
  if (/\b(?:phase|skid|train|digester|well|cell|site|class|series|tranche|tier|stage|zone|block|grade)\s+[a-z]\d?\b/i.test(clean)) {
    return {};
  }
  const tokens = clean.split(/[\s/,;()]+/).filter(Boolean);
  for (let ti = 0; ti < tokens.length; ti++) {
    const tok = tokens[ti]!;
    const up = tok.toUpperCase();
    if (
      (up === "A" || up === "C" || up === "D") &&
      tokens.length > 1 &&
      ti > 0 &&
      !/\b(?:s&p|fitch|moody|dbrs|kbra|rating|stable|positive|negative|watch|developing|default|outlook|sovereign)\b/i.test(clean)
    ) {
      continue;
    }
    if (IG_RATINGS.has(up)) return { rating: tok, isIg: true };
    if (HY_RATINGS.has(up)) return { rating: tok, isIg: false };
  }
  return {};
}

function normalizeOfftakerGroup(name: string): string {
  const ascii = cleanText(name)
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase();
  if (/\bshell\b/.test(ascii)) return "shell";
  if (/\bbp\b|\barchaea\b/.test(ascii)) return "bp";
  if (/\bchevron\b|\bbeyond6\b/.test(ascii)) return "chevron";
  if (/\btotalenergies\b|\btotal\s+energies\b/.test(ascii)) return "totalenergies";
  if (/\bsempra\b|\bsocalgas\b|\bsouthern\s+california\s+gas\b/.test(ascii)) return "sempra";
  if (/\bsouthwest\s+gas\b/.test(ascii)) return "southwest gas";
  if (/\bugi\b/.test(ascii)) return "ugi";
  if (/\bups\b|\bunited\s+parcel\b/.test(ascii)) return "ups";
  if (/\bwaste\s+management\b/.test(ascii) && !/\b(?:district|authority|county|city|town|municipal|regional|department|board)\b/.test(ascii)) return "waste management";
  if (/\brepublic\s+services\b/.test(ascii)) return "republic services";
  if (/\bclean\s+energy\s+fuels\b/.test(ascii)) return "clean energy fuels";
  if (/\bfortisbc\b|\bfortis\b/.test(ascii)) return "fortis";
  if (/\bnational\s+grid\b/.test(ascii)) return "national grid";

  const strippedLegal = ascii
    .replace(/\b(?:inc\.?|corp\.?|corporation|llc|ltd\.?|limited|plc|company|co\.?|lp|holdings?|group|north\s+america|usa|us|europe)\b/g, " ")
    .replace(/[^a-z0-9]+/g, " ")
    .trim();
  const strippedGeneric = strippedLegal
    .replace(/\b(?:energy|gas|fuels?|trading|marketing|renewables?|power|utilities|utility)\b/g, " ")
    .replace(/\s+/g, " ")
    .trim();
  const AMBIGUOUS = /^(?:united|global|american|national|pacific|atlantic|central|western|eastern|northern|southern|first|general|standard|clean|green|apex|summit|metro)$/;
  if (strippedGeneric && !AMBIGUOUS.test(strippedGeneric)) return strippedGeneric;
  return strippedLegal || ascii;
}

function isSummaryRowLabel(text: string): boolean {
  return /^(?:total|subtotal|sub-total|grand\s+total|weighted\s+avg|weighted\s+average|average|avg|portfolio\s+total|all\s+offtakers|top\s+\d+\s+offtakers)\b/i.test(
    cleanText(text),
  );
}

function cellVal(cell: XlsxCellModel | undefined): number | string | boolean | null | undefined {
  if (!cell) return undefined;
  return cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
}

interface ParsedRngSource {
  hasAnchor: boolean;
  negatedAnchor: boolean;
  feedstockPathway: RngBiogasMetrics["feedstockPathway"];
  currency: string;
  periodLabel: string;
  metrics: Partial<Record<MetricKey, ExtractedMetric>>;
  offtakers: RngOfftakerRow[];
  relevantSheets: Set<string>;
  formulaErrors: Array<{ sheet: string; address: string; code: string }>;
  staleFormulaCells: Array<{ sheet: string; address: string }>;
  unmappedOpexLabels: string[];
  warnings: string[];
}

function parseWorkbookRng(wb: XlsxWorkbookModel, opts?: RngBiogasAuditOptions): ParsedRngSource {
  const metrics: Partial<Record<MetricKey, ExtractedMetric>> = {};
  const offtakers: RngOfftakerRow[] = [];
  const relevantSheets = new Set<string>();
  const formulaErrors: Array<{ sheet: string; address: string; code: string }> = [];
  const staleFormulaCells: Array<{ sheet: string; address: string }> = [];
  const unmappedOpexLabels: string[] = [];
  const warnings: string[] = [];

  let hasAnchor = false;
  let negatedAnchor = false;
  let pathway: RngBiogasMetrics["feedstockPathway"] | undefined;
  let detectedCcy: string | undefined = opts?.currency?.toUpperCase();
  let periodLabel = "FY2026";

  for (const sheet of wb.sheets) {
    const isUnrelated = UNRELATED_SHEET_RE.test(sheet.name);
    if (isUnrelated) continue;
    let sheetAnchored = false;
    let sheetNegated = false;
    let sheetPathway: RngBiogasMetrics["feedstockPathway"] | undefined;
    for (const cell of sheet.cells.values()) {
      const cv = cellVal(cell);
      const s = typeof cv === "string" ? cv : "";
      if (s) {
        const hasNeg = NEGATED_RNG_RE.test(s);
        if (hasNeg) sheetNegated = true;
        const stripped = hasNeg ? s.replace(new RegExp(NEGATED_RNG_RE.source, "gi"), " ") : s;
        if (RNG_ANCHOR_RE.test(stripped)) {
          hasAnchor = true;
          sheetAnchored = true;
          if (!sheetPathway) sheetPathway = detectFeedstockPathway(stripped);
        } else if (!hasNeg && !sheetPathway) {
          sheetPathway = detectFeedstockPathway(stripped);
        }
        if (!detectedCcy) detectedCcy = detectCurrencyFromText(s);
        const pm = s.match(/\b((?:FY|CY)\s*20\d{2}|Q[1-4]\s*20\d{2}|20\d{2}-\d)\b/i);
        if (pm) periodLabel = pm[1]!.replace(/\s+/g, "");
      }
      if (!detectedCcy && cell.numFmt) detectedCcy = detectCurrencyFromText(cell.numFmt);
    }
    if (RNG_ANCHOR_RE.test(sheet.name)) {
      hasAnchor = true;
      sheetAnchored = true;
    }
    if (sheetAnchored && !pathway) pathway = sheetPathway ?? detectFeedstockPathway(sheet.name);
    if (sheetNegated) negatedAnchor = true;
    if (sheetAnchored || RNG_SHEET_RE.test(sheet.name)) {
      relevantSheets.add(sheet.name);
    }
  }
  if (relevantSheets.size === 0 && hasAnchor) {
    for (const s of wb.sheets) {
      if (!UNRELATED_SHEET_RE.test(s.name)) relevantSheets.add(s.name);
    }
  }

  const ccy = detectedCcy ?? "USD";

  for (const sheet of wb.sheets) {
    if (!relevantSheets.has(sheet.name)) continue;

    const rowsMap = new Map<number, XlsxCellModel[]>();
    let sheetScale = 1;
    for (const cell of sheet.cells.values()) {
      const list = rowsMap.get(cell.row) ?? [];
      list.push(cell);
      rowsMap.set(cell.row, list);

      const errVal =
        typeof cell.evaluatedValue === "string" && EXCEL_ERR_RE.test(cell.evaluatedValue)
          ? cell.evaluatedValue
          : typeof cell.cachedValue === "string" && EXCEL_ERR_RE.test(cell.cachedValue)
            ? cell.cachedValue
            : undefined;
      if (errVal) {
        formulaErrors.push({ sheet: sheet.name, address: cell.address, code: errVal });
      } else if (cell.staleCheckStatus === "EVAL_ERROR") {
        formulaErrors.push({ sheet: sheet.name, address: cell.address, code: "#ERROR!" });
      } else if (cell.staleCheckStatus === "STALE_CACHE") {
        staleFormulaCells.push({ sheet: sheet.name, address: cell.address });
      }
    }

    const sortedRows = [...rowsMap.keys()].sort((a, b) => a - b);
    for (const r of sortedRows) {
      if (r > 6) break;
      const rCells = rowsMap.get(r) ?? [];
      if (
        rCells.some((c) => {
          const v = cellVal(c);
          return typeof v === "number" && !(Number.isInteger(v) && v >= 1990 && v <= 2099);
        })
      ) {
        continue;
      }
      for (const c of rCells) {
        const cv = cellVal(c);
        if (typeof cv !== "string" || classifyMetricLabel(cv) !== undefined) continue;
        const sc = detectScaleFromHeader(cv);
        if (sc > 1) sheetScale = sc;
      }
    }

    // Detect RNG Offtaker Schedule
    let hdrRow = -1;
    let colOfftaker = -1, colRating = -1, colVol = -1, colPrice = -1, colShare = -1;
    for (const r of sortedRows) {
      const cells = (rowsMap.get(r) ?? []).sort((a, b) => a.col - b.col);
      let cO = -1, cR = -1, cV = -1, cP = -1, cS = -1;
      for (const c of cells) {
        const cv = cellVal(c);
        if (typeof cv !== "string") continue;
        const t = cleanText(cv).toLowerCase();
        if (cO < 0 && /\b(?:offtaker|buyer|utility|counterparty|dispensing\s+partner|customer)\b/.test(t) && !/\b(?:concentration|mix|share|walt|count)\b/.test(t)) {
          cO = c.col;
        } else if (cR < 0 && /\b(?:rating|credit\s+rating|s&p|moody|fitch)\b/.test(t)) {
          cR = c.col;
        } else if (cV < 0 && /\b(?:mmbtu|volume|annual\s+rng|deliveries|quantity)\b/.test(t) && !/\b(?:price|rate|\$|€|£|share|%|type|pathway|region|state|class)\b/.test(t)) {
          cV = c.col;
        } else if (cP < 0 && /\b(?:price|rate|\/\s*mmbtu|per\s+mmbtu|fixed\s+price)\b/.test(t) && !/\b(?:share|%)\b/.test(t)) {
          cP = c.col;
        } else if (cS < 0 && /\b(?:share|weight|%|pct|percent|mix)\b/.test(t)) {
          cS = c.col;
        }
      }
      const distinctCols = new Set([cO, cR, cV, cP, cS].filter((x) => x >= 0));
      if (cO >= 0 && distinctCols.size >= 2) {
        const hasNum = cells.some((c) => {
          const cv = cellVal(c);
          return typeof cv === "number" || (typeof cv === "string" && /^\$?\d[\d.,]*\s*(?:%|x|mmbtu|yrs?|mos?)?$/i.test(cleanText(cv)));
        });
        if (!hasNum) {
          hdrRow = r;
          colOfftaker = cO; colRating = cR; colVol = cV; colPrice = cP; colShare = cS;
          break;
        }
      }
    }

    const offtakerRowsSet = new Set<number>();
    const sheetOfftakers: RngOfftakerRow[] = [];
    if (hdrRow >= 0) {
      offtakerRowsSet.add(hdrRow);
      for (const r of sortedRows) {
        if (r <= hdrRow) continue;
        const cells = rowsMap.get(r) ?? [];
        const oCell = cells.find((c) => c.col === colOfftaker);
        const oVal = cellVal(oCell);
        const oName = typeof oVal === "string" ? cleanText(oVal) : "";
        if (!oName) {
          if (sheetOfftakers.length > 0) break;
          continue;
        }
        if (sheetOfftakers.length > 0 && classifyMetricLabel(oName) !== undefined) break;
        if (isSummaryRowLabel(oName)) {
          offtakerRowsSet.add(r);
          break;
        }
        const rCell = colRating >= 0 ? cells.find((c) => c.col === colRating) : undefined;
        const vCell = colVol >= 0 ? cells.find((c) => c.col === colVol) : undefined;
        const pCell = colPrice >= 0 ? cells.find((c) => c.col === colPrice) : undefined;
        const sCell = colShare >= 0 ? cells.find((c) => c.col === colShare) : undefined;

        const getNum = (c?: XlsxCellModel): number | undefined => {
          const v = cellVal(c);
          if (typeof v === "number" && Number.isFinite(v)) return v;
          if (typeof v === "string") return parseFlexibleNumber(v, 1);
          return undefined;
        };

        const annualMmbtu = getNum(vCell);
        const contractPricePerMmbtu = getNum(pCell);
        const rawSh = getNum(sCell);
        const sStr = cellVal(sCell);
        const sharePct = rawSh !== undefined ? normalizePctValue(rawSh, sCell?.isPercentFmt ? true : sCell?.numFmt, typeof sStr === "string" ? sStr : undefined) : undefined;
        const rVal = cellVal(rCell);
        const { rating, isIg } = parseCreditRating(typeof rVal === "string" ? rVal : "");

        if (annualMmbtu === undefined && sharePct === undefined && contractPricePerMmbtu === undefined && !rating) {
          if (sheetOfftakers.length > 0) break;
          continue;
        }
        offtakerRowsSet.add(r);
        const refs: RngBiogasCellRef[] = [];
        for (const rc of [oCell, rCell, vCell, pCell, sCell]) {
          if (rc) refs.push({ sheet: sheet.name, address: rc.address, label: oName });
        }
        sheetOfftakers.push({
          offtaker: oName,
          offtakerGroup: normalizeOfftakerGroup(oName),
          creditRating: rating,
          isInvestmentGrade: isIg,
          annualMmbtu,
          contractPricePerMmbtu,
          sharePct,
          refs,
          volumeRef: vCell ? { sheet: sheet.name, address: vCell.address, label: oName } : undefined,
          priceRef: pCell ? { sheet: sheet.name, address: pCell.address, label: oName } : undefined,
          shareRef: sCell ? { sheet: sheet.name, address: sCell.address, label: oName } : undefined,
        });
      }
    }
    if (sheetOfftakers.length > 0) {
      const richness = (rows: RngOfftakerRow[]) =>
        rows.reduce((acc, o) => acc + 2 + (o.creditRating ? 1 : 0) + (o.annualMmbtu !== undefined ? 1 : 0) + (o.contractPricePerMmbtu !== undefined ? 1 : 0), 0);
      if (offtakers.length === 0 || richness(sheetOfftakers) > richness(offtakers)) {
        offtakers.length = 0;
        offtakers.push(...sheetOfftakers);
      }
    }

    // Extract KPI rows (side-by-side safe)
    for (const r of sortedRows) {
      if (offtakerRowsSet.has(r)) continue;
      const cells = (rowsMap.get(r) ?? []).sort((a, b) => a.col - b.col);
      for (let i = 0; i < cells.length; i++) {
        const labelCell = cells[i]!;
        const lv = cellVal(labelCell);
        if (typeof lv !== "string") continue;
        const label = cleanText(lv);
        const key = classifyMetricLabel(label);

        let valCell: XlsxCellModel | undefined;
        let valIdx = -1;
        let numVal: number | undefined;
        let rawValStr: string | undefined;
        for (let j = i + 1; j < cells.length; j++) {
          const cand = cells[j]!;
          const ev = cellVal(cand);
          if (typeof ev === "number" && Number.isFinite(ev)) {
            valCell = cand;
            valIdx = j;
            numVal = ev;
            break;
          }
          if (typeof ev === "string") {
            const cleanedEv = cleanText(ev);
            if (
              !cleanedEv ||
              /^\(?(?:(?:usd|eur|gbp|cad|aud|nzd|sgd|hkd|mxn|brl|inr|krw|cny|jpy|chf|zar|sek|nok|dkk|twd|pln|us\$|c\$|a\$|nz\$|s\$|hk\$|mx\$|r\$|nt\$|cn¥|[$€£¥₹₩])(?:\s*(?:m|mm|mn|k|b|\/mmbtu(?:-yr|\/yr)?|\/rin))?|scfm|mmcf\/d|mcf\/d|nm[3³]\/hr?|mm\s*mmbtu|k\s*mmbtu|kmmbtu|mmbtu(?:\/yr)?|mm\s*rins?|d3\s*rins?|rins?|gco2e?\/mj|kgco2e?\/mmbtu|%|pct|x|yrs?|years?|mos?|months?)\)?$/i.test(
                cleanedEv,
              )
            ) {
              continue;
            }
            const parsedN = parseFlexibleNumber(cleanedEv, 1);
            if (parsedN !== undefined) {
              valCell = cand;
              valIdx = j;
              numVal = parsedN;
              rawValStr = cleanedEv;
              break;
            }
            break;
          }
        }

        if (!key) {
          if (
            valCell &&
            numVal !== undefined &&
            numVal > 0 &&
            /\b(?:g&a|admin(?:istrative)?|insurance|property\s+tax|environmental\s+monitoring|compliance|legal|other\s+opex)\b/i.test(label)
          ) {
            unmappedOpexLabels.push(label);
          }
          continue;
        }
        if (!valCell || numVal === undefined) continue;

        const unitCell = cells.find((c) => {
          const uv = cellVal(c);
          return c.col > labelCell.col && c.col < valCell!.col && typeof uv === "string" && cleanText(uv).length <= 28;
        });
        const unitVal = cellVal(unitCell);
        const unitContext = `${label} ${typeof unitVal === "string" ? unitVal : ""} ${rawValStr ?? ""} ${valCell.numFmt ?? ""}`;
        const hasInlineSuffix = Boolean(
          valCell.inlineSuffixScaled ||
            (rawValStr && /(?:\d)\s*(?:mm|mn|millions?|billions?|thousands?|[kmbt])\b/i.test(rawValStr)),
        );

        let finalVal = applyRngUnitConversion(key, numVal, unitContext, hasInlineSuffix);
        if (isPctMetricKey(key)) {
          finalVal = normalizePctValue(finalVal, valCell.isPercentFmt ? true : valCell.numFmt, rawValStr);
        } else if (!isUnitMetricKey(key)) {
          const rowScale = detectScaleFromHeader(unitContext);
          if (!hasInlineSuffix) {
            const effScale = rowScale > 1 ? rowScale : sheetScale;
            finalVal = finalVal * effScale;
          }
        }

        if (!metrics[key]) {
          metrics[key] = {
            value: finalVal,
            ref: { sheet: sheet.name, address: valCell.address, label },
            label,
            raw: rawValStr,
          };
        }
        if (valIdx > i) i = valIdx;
      }
    }
  }

  return {
    hasAnchor,
    negatedAnchor,
    feedstockPathway: pathway ?? "UNKNOWN",
    currency: ccy,
    periodLabel,
    metrics,
    offtakers,
    relevantSheets,
    formulaErrors,
    staleFormulaCells,
    unmappedOpexLabels,
    warnings,
  };
}

function parsePdfRng(pdf: PdfExtractionResult, opts?: RngBiogasAuditOptions): ParsedRngSource {
  const metrics: Partial<Record<MetricKey, ExtractedMetric>> = {};
  const offtakers: RngOfftakerRow[] = [];
  const warnings: string[] = [];

  let hasAnchor = false;
  let negatedAnchor = false;
  let pathway: RngBiogasMetrics["feedstockPathway"] | undefined;
  let detectedCcy: string | undefined = opts?.currency?.toUpperCase();
  let periodLabel = "FY2026";

  for (const tbl of pdf.tables) {
    const hdrText = `${tbl.title ?? ""} ${tbl.bannerText ?? ""} ${tbl.headers.join(" ")} ${tbl.rows.map((r) => `${r.label} ${r.cells.map((c) => c.rawText).join(" ")}`).join(" ")}`;
    const hasNeg = NEGATED_RNG_RE.test(hdrText);
    if (hasNeg) negatedAnchor = true;
    const stripped = hasNeg ? hdrText.replace(new RegExp(NEGATED_RNG_RE.source, "gi"), " ") : hdrText;
    if (RNG_ANCHOR_RE.test(stripped)) hasAnchor = true;
    if (!pathway) pathway = detectFeedstockPathway(stripped);
    if (!detectedCcy) detectedCcy = detectCurrencyFromText(hdrText);
    const pm = hdrText.match(/\b((?:FY|CY)\s*20\d{2}|Q[1-4]\s*20\d{2}|20\d{2}-\d)\b/i);
    if (pm) periodLabel = pm[1]!.replace(/\s+/g, "");

    const tblScale = Math.max(1, Number(tbl.bannerScale || 1n), detectScaleFromHeader(`${tbl.title ?? ""} ${tbl.bannerText ?? ""}`));

    let colRating = -1, colVol = -1, colPrice = -1, colShare = -1;
    let isOfftakerTable = /\b(?:offtaker|buyer|dispensing|top\s+\d+\s+offtakers)\b/i.test(tbl.title ?? "");
    for (let hi = 0; hi < tbl.headers.length; hi++) {
      const t = cleanText(tbl.headers[hi] ?? "").toLowerCase();
      if (/\b(?:offtaker|buyer|utility|counterparty|customer)\b/.test(t) && !/\b(?:concentration|mix|share|walt)\b/.test(t)) {
        isOfftakerTable = true;
      } else if (colRating < 0 && /\b(?:rating|credit\s+rating)\b/.test(t)) {
        colRating = hi;
      } else if (colVol < 0 && /\b(?:mmbtu|volume|deliveries|quantity)\b/.test(t) && !/\b(?:price|rate|\$|€|£|share|%|type|pathway|region|state)\b/.test(t)) {
        colVol = hi;
      } else if (colPrice < 0 && /\b(?:price|rate|\/\s*mmbtu|per\s+mmbtu)\b/.test(t) && !/\b(?:share|%)\b/.test(t)) {
        colPrice = hi;
      } else if (colShare < 0 && /\b(?:share|weight|%|pct|mix)\b/.test(t)) {
        colShare = hi;
      }
    }

    let kpiStartRow = 0;
    if (isOfftakerTable && (colVol >= 0 || colPrice >= 0 || colShare >= 0 || colRating >= 0)) {
      const hasLeadingLabelHeader =
        tbl.headers.length > 0 && /\b(?:offtaker|buyer|utility|counterparty|customer)\b/i.test(tbl.headers[0] ?? "");
      const allCellIdxs = tbl.rows.flatMap((r) => r.cells.map((c) => c.colIndex));
      const tblUsesOneBased =
        hasLeadingLabelHeader &&
        allCellIdxs.length > 0 &&
        Math.min(...allCellIdxs) >= 1 &&
        Math.max(...allCellIdxs) === tbl.headers.length - 1;
      const tableOfftakers: RngOfftakerRow[] = [];
      let brokeAtKpi = -1;
      for (let ri = 0; ri < tbl.rows.length; ri++) {
        const row = tbl.rows[ri]!;
        const oText = cleanText(row.label ?? "");
        if (!oText || isSummaryRowLabel(oText) || row.isTotal || row.isSubtotal) continue;
        if (tableOfftakers.length > 0 && classifyMetricLabel(oText) !== undefined) {
          brokeAtKpi = ri;
          break;
        }
        const findCell = (hdrIdx: number): { rawText: string; colIdx?: number } => {
          if (hdrIdx < 0) return { rawText: "" };
          const hdrName = cleanText(tbl.headers[hdrIdx] ?? "").toLowerCase();
          if (hdrName) {
            const byHdr = row.cells.find((c) => cleanText(c.colHeader ?? "").toLowerCase() === hdrName);
            if (byHdr) return { rawText: byHdr.rawText, colIdx: byHdr.colIndex };
          }
          const targetIdx = tblUsesOneBased ? hdrIdx : hasLeadingLabelHeader && hdrIdx > 0 ? hdrIdx - 1 : hdrIdx;
          const byIdx = row.cells.find((c) => c.colIndex === targetIdx);
          if (byIdx) return { rawText: byIdx.rawText, colIdx: byIdx.colIndex };
          return { rawText: "" };
        };
        const rFound = findCell(colRating);
        const vFound = findCell(colVol);
        const pFound = findCell(colPrice);
        const sFound = findCell(colShare);
        const annualMmbtu = parseFlexibleNumber(vFound.rawText, 1);
        const contractPricePerMmbtu = parseFlexibleNumber(pFound.rawText, 1);
        const rawSh = parseFlexibleNumber(sFound.rawText, 1);
        const sharePct = rawSh !== undefined ? normalizePctValue(rawSh, undefined, sFound.rawText) : undefined;
        const { rating, isIg } = parseCreditRating(rFound.rawText);
        if (annualMmbtu === undefined && sharePct === undefined && contractPricePerMmbtu === undefined && !rating) continue;
        const rowRef = { sheet: `PDF p.${tbl.page}`, address: `R${ri + 1}`, label: oText };
        const colRef = (ci?: number) =>
          ci !== undefined ? { sheet: `PDF p.${tbl.page}`, address: `R${ri + 1}C${ci + 1}`, label: oText } : rowRef;
        tableOfftakers.push({
          offtaker: oText,
          offtakerGroup: normalizeOfftakerGroup(oText),
          creditRating: rating,
          isInvestmentGrade: isIg,
          annualMmbtu,
          contractPricePerMmbtu,
          sharePct,
          refs: [rowRef],
          volumeRef: colRef(vFound.colIdx),
          priceRef: colRef(pFound.colIdx),
          shareRef: colRef(sFound.colIdx),
        });
      }
      if (tableOfftakers.length > 0) {
        const richness = (rows: RngOfftakerRow[]) =>
          rows.reduce((acc, o) => acc + 2 + (o.creditRating ? 1 : 0) + (o.annualMmbtu !== undefined ? 1 : 0) + (o.contractPricePerMmbtu !== undefined ? 1 : 0), 0);
        if (offtakers.length === 0 || richness(tableOfftakers) > richness(offtakers)) {
          offtakers.length = 0;
          offtakers.push(...tableOfftakers);
        }
      }
      if (brokeAtKpi < 0) continue;
      kpiStartRow = brokeAtKpi;
    }

    for (let ri = kpiStartRow; ri < tbl.rows.length; ri++) {
      const row = tbl.rows[ri]!;
      const label = cleanText(row.label || "");
      const key = classifyMetricLabel(label);
      if (!key || metrics[key]) continue;
      for (let ci = 0; ci < row.cells.length; ci++) {
        const cell = row.cells[ci]!;
        const cellText = cleanText(cell.rawText);
        let finalVal = Number(cell.parsed.valueMicro) / 1_000_000;
        const pdfUnitCtx = `${label} ${cell.colHeader ?? ""} ${cellText}`;
        const hasInline = cell.scaleSource === "suffix" || /(?:\d)\s*(?:mm|mn|millions?|billions?|thousands?|[kmbt])\b/i.test(cellText);
        if (isPctMetricKey(key)) {
          finalVal = normalizePctValue(finalVal, undefined, cellText);
        } else if (isUnitMetricKey(key)) {
          if (cell.scaleSource === "banner" && cell.parsed.scaleMultiplier > 1n) {
            finalVal = Number(cell.parsed.displayedValueMicro) / 1_000_000;
          }
          finalVal = applyRngUnitConversion(key, finalVal, pdfUnitCtx, hasInline);
        } else if (cell.scaleSource === "none" && tblScale > 1) {
          finalVal = finalVal * tblScale;
        }
        metrics[key] = {
          value: finalVal,
          ref: { sheet: `PDF p.${tbl.page}`, address: `R${ri + 1}C${ci + 1}`, label },
          label,
          raw: cellText,
        };
        break;
      }
    }
  }

  for (const nc of pdf.narrativeClaims) {
    const ctxText = `${nc.label} ${nc.contextSnippet}`;
    const hasNeg = NEGATED_RNG_RE.test(ctxText);
    if (hasNeg) negatedAnchor = true;
    const stripped = hasNeg ? ctxText.replace(new RegExp(NEGATED_RNG_RE.source, "gi"), " ") : ctxText;
    if (RNG_ANCHOR_RE.test(stripped)) hasAnchor = true;
    if (!pathway) pathway = detectFeedstockPathway(stripped);
    const key = classifyMetricLabel(nc.label);
    if (!key || metrics[key]) continue;
    let finalVal = Number(nc.parsed.valueMicro) / 1_000_000;
    const ncUnitCtx = `${nc.label} ${nc.contextSnippet} ${nc.parsed.raw}`;
    const ncHasInline = nc.parsed.scaleMultiplier > 1n;
    if (isPctMetricKey(key)) {
      finalVal = normalizePctValue(finalVal, undefined, nc.parsed.raw);
    } else if (isUnitMetricKey(key)) {
      if (nc.parsed.scaleMultiplier > 1n) finalVal = Number(nc.parsed.displayedValueMicro) / 1_000_000;
      finalVal = applyRngUnitConversion(key, finalVal, ncUnitCtx, ncHasInline);
    }
    metrics[key] = {
      value: finalVal,
      ref: { sheet: `PDF p.${nc.page}`, address: "NARR", label: nc.label },
      label: nc.label,
      raw: nc.parsed.raw,
    };
  }

  return {
    hasAnchor,
    negatedAnchor,
    feedstockPathway: pathway ?? "UNKNOWN",
    currency: detectedCcy ?? "USD",
    periodLabel,
    metrics,
    offtakers,
    relevantSheets: new Set(["PDF"]),
    formulaErrors: [],
    staleFormulaCells: [],
    unmappedOpexLabels: [],
    warnings,
  };
}

export function auditRngBiogas(
  source: XlsxWorkbookModel | PdfExtractionResult,
  opts?: RngBiogasAuditOptions,
): RngBiogasAuditReport {
  const isPdf = !isWorkbook(source);
  const parsed = isPdf ? parsePdfRng(source, opts) : parseWorkbookRng(source, opts);
  const m = parsed.metrics;
  const ccy = parsed.currency;
  const isUsd = ccy === "USD";
  const warnings: string[] = [...parsed.warnings];

  const domainHitCount = [...RNG_DOMAIN_KEYS].filter((k) => m[k] !== undefined).length;
  if (!parsed.hasAnchor || (domainHitCount === 0 && parsed.offtakers.length === 0)) {
    return {
      engineVersion: CROSSFOOT_VERSION,
      sourceName: source.fileName,
      sourceKind: isPdf ? "PDF" : "XLSX",
      currency: ccy,
      periodLabel: parsed.periodLabel,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      watchCount: 0,
      failCount: 0,
      metrics: { rngScore: 0, rngGrade: "F" },
      offtakers: [],
      checks: [],
      warnings: [
        parsed.negatedAnchor && !parsed.hasAnchor
          ? "Document explicitly indicates non-RNG / non-biogas assets; RNG Biogas Project-Finance audit skipped."
          : "No Renewable Natural Gas (RNG), Landfill-Gas (LFG) or Anaerobic-Digestion Biogas anchor & domain metrics detected.",
      ],
      summary: "INCOMPLETE — No RNG / Biogas project-finance schedule detected.",
    };
  }

  const minUptimePct = opts?.minUptimePct ?? 90.0;
  const failUptimePct = Math.min(minUptimePct, Math.max(50.0, minUptimePct - 10.0));
  const minEbitdaMarginPct = opts?.minEbitdaMarginPct ?? 40.0;
  const failEbitdaMarginPct = Math.min(minEbitdaMarginPct, Math.max(10.0, minEbitdaMarginPct - 18.0));
  const maxCapexMmbtu = opts?.maxCapexPerMmbtu ?? 80;
  const failCapexMmbtu = maxCapexMmbtu + 50;
  const maxLtcPct = opts?.maxLtcPct ?? 60.0;
  const failLtcPct = Math.max(maxLtcPct, Math.min(90.0, maxLtcPct + 15.0));
  const minDscr = opts?.minDscr ?? 1.4;
  const failDscr = Math.min(minDscr, Math.max(1.0, minDscr - 0.25));
  const minLlcr = opts?.minLlcr ?? 1.5;
  const failLlcr = Math.min(minLlcr, Math.max(1.05, minLlcr - 0.3));
  const minDsraMos = opts?.minDsraMonths ?? 6.0;
  const failDsraMos = Math.min(minDsraMos, Math.max(1.0, minDsraMos - 3.0));
  const minWaltYrs = opts?.minOfftakeWaltYrs ?? 5.0;
  const failWaltYrs = Math.min(minWaltYrs, Math.max(0.5, minWaltYrs - 3.0));
  const minFixedPct = opts?.minFixedPricePct ?? 50.0;
  const failFixedPct = Math.min(minFixedPct, Math.max(15.0, minFixedPct - 25.0));
  const minIgPct = opts?.minIgOfftakerPct ?? 65.0;
  const failIgPct = Math.min(minIgPct, Math.max(20.0, minIgPct - 25.0));
  const maxConcPct = opts?.maxOfftakerConcPct ?? 35.0;
  const failConcPct = Math.max(maxConcPct, Math.min(75.0, maxConcPct + 20.0));

  const baseMat = opts?.materialityAbs ?? 10_000;
  const moneyTol = (refVal: number): number => (baseMat === 0 ? 1e-4 : Math.max(baseMat, Math.abs(refVal) * 0.01));

  const checks: RngBiogasCheck[] = [];

  // RNG-ERR
  if (parsed.formulaErrors.length > 0 || parsed.staleFormulaCells.length > 0) {
    const errRefs = parsed.formulaErrors.slice(0, 6).map((e) => ({ sheet: e.sheet, address: e.address, label: e.code }));
    const staleRefs = parsed.staleFormulaCells.slice(0, 6).map((e) => ({ sheet: e.sheet, address: e.address, label: "Stale Cache" }));
    checks.push({
      id: "RNG-ERR",
      category: "Formula & Integrity Gate",
      title: "RNG Workbook Formula Error & Stale Cache Gate",
      status: parsed.formulaErrors.length > 0 ? "FAIL" : "WATCH",
      expected: "0 formula errors & 0 stale cached formulas",
      actual: `${parsed.formulaErrors.length} error(s), ${parsed.staleFormulaCells.length} stale`,
      detail:
        parsed.formulaErrors.length > 0
          ? `Found ${parsed.formulaErrors.length} formula error(s) in RNG project sheets: ${parsed.formulaErrors.slice(0, 4).map((e) => `${e.sheet}!${e.address} (${e.code})`).join(", ")}.`
          : `Found ${parsed.staleFormulaCells.length} stale cached formula cell(s) in RNG project sheets.`,
      refs: [...errRefs, ...staleRefs].slice(0, 6),
    });
  }

  // RNG-NEG (NOTE: carbonIntensityGco2Mj is intentionally EXCLUDED — dairy/swine AD RNG is validly negative!)
  const negViolations: Array<{ label: string; value: number; ref: RngBiogasCellRef }> = [];
  const mustBeNonNeg: MetricKey[] = [
    "rawBiogasScfm",
    "methaneContentPct",
    "methaneRecoveryPct",
    "plantUptimePct",
    "annualRngMmbtu",
    "annualD3Rins",
    "d3RinPricePerRin",
    "commodityGasPricePerMmbtu",
    "commodityGasRevenue",
    "d3RinRevenue",
    "lcfsCreditRevenue",
    "sec45zCreditRevenue",
    "tippingFeeRevenue",
    "totalRevenue",
    "upgradingOpex",
    "gasRightsRoyaltyExpense",
    "gasRightsRoyaltyPct",
    "interconnectCompressionOpex",
    "totalOpex",
    "maintenanceCapex",
    "cashTaxes",
    "upgradingCapex",
    "interconnectCapex",
    "totalProjectCapex",
    "capexPerMmbtuYr",
    "seniorDebt",
    "ltcPct",
    "annualDebtService",
    "dsraBalance",
    "dsraMonths",
    "gasRightsTenorYrs",
    "debtTenorYrs",
    "offtakeWaltYrs",
    "fixedPriceSharePct",
  ];
  for (const k of mustBeNonNeg) {
    const ext = m[k];
    if (ext && ext.value < 0) negViolations.push({ label: ext.label, value: ext.value, ref: ext.ref });
  }
  for (const o of parsed.offtakers) {
    const baseRef = o.refs[0] ?? { sheet: "Offtakers", address: "A1", label: o.offtaker };
    if (o.annualMmbtu !== undefined && o.annualMmbtu < 0) negViolations.push({ label: `${o.offtaker} Volume`, value: o.annualMmbtu, ref: o.volumeRef ?? baseRef });
    if (o.contractPricePerMmbtu !== undefined && o.contractPricePerMmbtu < 0) negViolations.push({ label: `${o.offtaker} Price`, value: o.contractPricePerMmbtu, ref: o.priceRef ?? baseRef });
    if (o.sharePct !== undefined && o.sharePct < 0) negViolations.push({ label: `${o.offtaker} Share (%)`, value: o.sharePct, ref: o.shareRef ?? baseRef });
  }
  if (negViolations.length > 0) {
    checks.push({
      id: "RNG-NEG",
      category: "Formula & Integrity Gate",
      title: "Biogas Volume, Credit & Debt Non-Negativity Gate",
      status: "FAIL",
      expected: "All flow, volume, RIN, price, revenue, OpEx, CapEx & debt metrics >= 0 (CI may be negative)",
      actual: `${negViolations.length} negative metric(s)`,
      detail: `Impossible negative values detected: ${negViolations.slice(0, 4).map((v) => `${v.label} = ${v.value}`).join("; ")}.`,
      refs: negViolations.slice(0, 6).map((v) => v.ref),
    });
  }

  // RNG-01A: Biogas Upgrading Physics (scfm × CH4% × Recovery% × Uptime% -> Annual RNG MMBtu)
  const scfm = m.rawBiogasScfm?.value;
  const ch4Pct = m.methaneContentPct?.value;
  const usedDefaultRecovery = m.methaneRecoveryPct === undefined && scfm !== undefined && ch4Pct !== undefined;
  const recPct = m.methaneRecoveryPct?.value ?? (usedDefaultRecovery ? 95.0 : undefined);
  if (usedDefaultRecovery) {
    warnings.push("Assumed 95.0% methane recovery efficiency (not explicitly reported in model).");
  }
  const uptimePct = m.plantUptimePct?.value;
  const computedMmbtu =
    scfm !== undefined && ch4Pct !== undefined && recPct !== undefined && uptimePct !== undefined
      ? scfm * (ch4Pct / 100) * (recPct / 100) * (uptimePct / 100) * 525_600 * (1012 / 1_000_000)
      : undefined;
  const effMmbtu = m.annualRngMmbtu?.value ?? computedMmbtu;

  if (scfm !== undefined || effMmbtu !== undefined || uptimePct !== undefined || ch4Pct !== undefined || m.methaneRecoveryPct !== undefined) {
    const refs = [
      m.rawBiogasScfm?.ref,
      m.methaneContentPct?.ref,
      m.methaneRecoveryPct?.ref,
      m.plantUptimePct?.ref,
      m.annualRngMmbtu?.ref,
    ].filter((x): x is RngBiogasCellRef => Boolean(x));
    const issues: string[] = [];
    let status: RngBiogasCheckStatus = "PASS";

    if (computedMmbtu !== undefined && m.annualRngMmbtu !== undefined) {
      const physTol = baseMat === 0 ? 1e-4 : Math.max(2_500, computedMmbtu * 0.05);
      if (Math.abs(m.annualRngMmbtu.value - computedMmbtu) > physTol) {
        status = "FAIL";
        issues.push(`Reported RNG Output (${fmtMmbtu(m.annualRngMmbtu.value)}) ≠ Biogas Physics scfm×CH4×Recovery×Uptime (${fmtMmbtu(computedMmbtu)})`);
      }
    }
    if (ch4Pct !== undefined && (ch4Pct < 35.0 || ch4Pct > 80.0)) {
      status = "FAIL";
      issues.push(`Raw biogas methane content (${fmtPct(ch4Pct, 1)}) outside realistic 35%–80% LFG/AD band`);
    }
    if (m.methaneRecoveryPct !== undefined && (m.methaneRecoveryPct.value > 100.0 || m.methaneRecoveryPct.value < 75.0)) {
      status = "FAIL";
      issues.push(`Methane recovery efficiency (${fmtPct(m.methaneRecoveryPct.value, 1)}) outside 75%–100% upgrading bounds`);
    }
    if (uptimePct !== undefined) {
      if (uptimePct > 100.0 || uptimePct < failUptimePct) {
        status = "FAIL";
        issues.push(`Plant uptime (${fmtPct(uptimePct, 1)}) breaches project-finance availability floor (${failUptimePct.toFixed(0)}%–100%)`);
      } else if (uptimePct < minUptimePct) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Plant uptime (${fmtPct(uptimePct, 1)}) below institutional benchmark ${fmtPct(minUptimePct, 1)}`);
      }
    }

    checks.push({
      id: "RNG-01A",
      category: "Biogas Upgrading Physics, D3 RINs & Carbon Intensity",
      title: "Raw Biogas Inlet (scfm), Methane Recovery & Plant Uptime to RNG Output Proof",
      status,
      expected: `Uptime >= ${fmtPct(minUptimePct, 1)} · Output = scfm × CH4% × Recovery% × Uptime% × 525,600 × 1.012e-3`,
      actual: `${scfm !== undefined ? `${Math.round(scfm).toLocaleString("en-US")} scfm` : "—"} · CH4 ${fmtPct(ch4Pct, 1)} · Uptime ${fmtPct(uptimePct, 1)} · RNG ${fmtMmbtu(effMmbtu)}`,
      detail:
        issues.length === 0
          ? `Biogas upgrading mass balance (${fmtMmbtu(effMmbtu)}, ${fmtPct(uptimePct, 1)} uptime) reconciles cleanly.`
          : issues.join("; "),
      refs,
    });
  }

  // RNG-01B: Statutory EPA D3 RIN Conversion (11.727 RINs/MMBtu), CI Score, LCFS & §45Z Revenue Stack Tie
  const computedRins = effMmbtu !== undefined ? effMmbtu * EPA_D3_RINS_PER_MMBTU : undefined;
  const effRins = m.annualD3Rins?.value ?? computedRins;
  const computedRinRev =
    effRins !== undefined && m.d3RinPricePerRin !== undefined ? effRins * m.d3RinPricePerRin.value : undefined;
  const effRinRev = m.d3RinRevenue?.value ?? computedRinRev;
  const computedGasRev =
    effMmbtu !== undefined && m.commodityGasPricePerMmbtu !== undefined
      ? effMmbtu * m.commodityGasPricePerMmbtu.value
      : undefined;
  const effGasRev = m.commodityGasRevenue?.value ?? computedGasRev;
  const revParts = [
    effGasRev,
    effRinRev,
    m.lcfsCreditRevenue?.value,
    m.sec45zCreditRevenue?.value,
    m.tippingFeeRevenue?.value,
  ].filter((x): x is number => x !== undefined);
  const computedTotRev = revParts.length >= 2 ? revParts.reduce((a, b) => a + b, 0) : undefined;
  const effTotRev = m.totalRevenue?.value ?? (revParts.length > 0 ? revParts.reduce((a, b) => a + b, 0) : undefined);
  const ci = m.carbonIntensityGco2Mj?.value;

  if (effRins !== undefined || ci !== undefined || effTotRev !== undefined || effRinRev !== undefined) {
    const refs = [
      m.annualRngMmbtu?.ref,
      m.annualD3Rins?.ref,
      m.d3RinPricePerRin?.ref,
      m.commodityGasRevenue?.ref,
      m.d3RinRevenue?.ref,
      m.lcfsCreditRevenue?.ref,
      m.sec45zCreditRevenue?.ref,
      m.totalRevenue?.ref,
      m.carbonIntensityGco2Mj?.ref,
    ].filter((x): x is RngBiogasCellRef => Boolean(x));
    const issues: string[] = [];
    let status: RngBiogasCheckStatus = "PASS";

    if (computedRins !== undefined && m.annualD3Rins !== undefined) {
      const rinTol = baseMat === 0 ? 1e-4 : Math.max(50_000, computedRins * 0.03);
      if (Math.abs(m.annualD3Rins.value - computedRins) > rinTol) {
        status = "FAIL";
        issues.push(`Reported D3 RINs (${(m.annualD3Rins.value / 1e6).toFixed(2)}M) ≠ RNG MMBtu × ${EPA_D3_RINS_PER_MMBTU} EPA factor (${(computedRins / 1e6).toFixed(2)}M)`);
      }
    }
    if (computedRinRev !== undefined && m.d3RinRevenue !== undefined && Math.abs(m.d3RinRevenue.value - computedRinRev) > moneyTol(computedRinRev)) {
      status = "FAIL";
      issues.push(`D3 RIN Revenue (${fmtMoney(m.d3RinRevenue.value, ccy)}) ≠ D3 RINs × RIN Price (${fmtMoney(computedRinRev, ccy)})`);
    }
    if (computedGasRev !== undefined && m.commodityGasRevenue !== undefined && Math.abs(m.commodityGasRevenue.value - computedGasRev) > moneyTol(computedGasRev)) {
      status = "FAIL";
      issues.push(`Commodity Gas Revenue (${fmtMoney(m.commodityGasRevenue.value, ccy)}) ≠ RNG MMBtu × Gas Price (${fmtMoney(computedGasRev, ccy)})`);
    }
    if (m.totalRevenue !== undefined && revParts.length === 1 && revParts[0]! > m.totalRevenue.value + moneyTol(m.totalRevenue.value)) {
      status = "FAIL";
      issues.push(`Revenue component (${fmtMoney(revParts[0], ccy)}) exceeds Total Revenue (${fmtMoney(m.totalRevenue.value, ccy)})`);
    }
    if (computedTotRev !== undefined && m.totalRevenue !== undefined && Math.abs(m.totalRevenue.value - computedTotRev) > moneyTol(computedTotRev)) {
      status = "FAIL";
      issues.push(`Total Revenue (${fmtMoney(m.totalRevenue.value, ccy)}) ≠ Gas + D3 RIN + LCFS + §45Z + Tipping Stack (${fmtMoney(computedTotRev, ccy)})`);
    }
    if (ci !== undefined) {
      if (ci < -600 || ci > 100) {
        status = "FAIL";
        issues.push(`Carbon Intensity (${ci.toFixed(1)} gCO2e/MJ) outside physically valid CARB/GREET range (-600 to +100 gCO2e/MJ)`);
      }
      // 26 U.S.C. §45Z(b)(1)(A): strictly < 50 kgCO2e/MMBtu (= 47.39085 gCO2e/MJ)
      if (m.sec45zCreditRevenue !== undefined && m.sec45zCreditRevenue.value > 0 && ci >= 50 * (1000 / 1055.05585) - 1e-6) {
        status = "FAIL";
        issues.push(`IRA §45Z credit claimed (${fmtMoney(m.sec45zCreditRevenue.value, ccy)}) but CI (${ci.toFixed(2)} gCO2e/MJ) fails statutory < 50 kgCO2e/MMBtu (47.39 gCO2e/MJ) threshold`);
      }
    }

    checks.push({
      id: "RNG-01B",
      category: "Biogas Upgrading Physics, D3 RINs & Carbon Intensity",
      title: "EPA D3 RIN Conversion (11.727/MMBtu), CI Score, LCFS & §45Z Credit Stack",
      status,
      expected: `D3 RINs = MMBtu × ${EPA_D3_RINS_PER_MMBTU} · CI < 47.4 gCO2e/MJ for §45Z · Total Rev = Credit + Gas Stack`,
      actual: `RINs ${effRins !== undefined ? `${(effRins / 1e6).toFixed(2)}M` : "—"} · CI ${ci !== undefined ? `${ci.toFixed(1)} g/MJ` : "—"} · Total Rev ${fmtMoney(effTotRev, ccy)}`,
      detail:
        issues.length === 0
          ? `EPA D3 RIN conversion (${effRins !== undefined ? `${(effRins / 1e6).toFixed(2)}M RINs` : "—"}), CI (${ci !== undefined ? `${ci.toFixed(1)} gCO2e/MJ` : "—"}) and revenue stack (${fmtMoney(effTotRev, ccy)}) tie cleanly.`
          : issues.join("; "),
      refs,
    });
  }

  // RNG-02A: Upgrading OpEx, Gas-Rights Royalty, EBITDA & CFADS Bridge
  const opParts = [
    m.upgradingOpex?.value,
    m.gasRightsRoyaltyExpense?.value,
    m.interconnectCompressionOpex?.value,
  ].filter((x): x is number => x !== undefined);
  const computedOpex = opParts.length >= 2 ? opParts.reduce((a, b) => a + b, 0) : undefined;
  const effOpex = m.totalOpex?.value ?? (opParts.length > 0 ? opParts.reduce((a, b) => a + b, 0) : undefined);
  const computedEbitda = effTotRev !== undefined && effOpex !== undefined ? effTotRev - effOpex : undefined;
  const effEbitda = m.ebitda?.value ?? computedEbitda;
  const computedMargin = effEbitda !== undefined && effTotRev !== undefined && effTotRev > 0 ? (effEbitda / effTotRev) * 100 : undefined;
  const effMargin = m.ebitdaMarginPct?.value ?? computedMargin;
  const maintCapex = m.maintenanceCapex?.value ?? 0;
  const cashTax = m.cashTaxes?.value ?? 0;
  const computedCfads = effEbitda !== undefined ? effEbitda - maintCapex - cashTax : undefined;
  const effCfads = m.cfads?.value ?? computedCfads;
  const computedRoyaltyPct =
    m.gasRightsRoyaltyExpense !== undefined && effTotRev !== undefined && effTotRev > 0
      ? (m.gasRightsRoyaltyExpense.value / effTotRev) * 100
      : undefined;
  const effRoyaltyPct = m.gasRightsRoyaltyPct?.value ?? computedRoyaltyPct;

  if (effOpex !== undefined || effEbitda !== undefined || m.cfads !== undefined) {
    const refs = [
      m.upgradingOpex?.ref,
      m.gasRightsRoyaltyExpense?.ref,
      m.interconnectCompressionOpex?.ref,
      m.totalOpex?.ref,
      m.ebitda?.ref,
      m.maintenanceCapex?.ref,
      m.cfads?.ref,
    ].filter((x): x is RngBiogasCellRef => Boolean(x));
    const issues: string[] = [];
    let status: RngBiogasCheckStatus = "PASS";

    if (m.totalOpex !== undefined && opParts.length === 1 && opParts[0]! > m.totalOpex.value + moneyTol(m.totalOpex.value)) {
      status = "FAIL";
      issues.push(`OpEx component (${fmtMoney(opParts[0], ccy)}) exceeds Total OpEx (${fmtMoney(m.totalOpex.value, ccy)})`);
    }
    if (m.totalOpex !== undefined && computedOpex !== undefined) {
      if (Math.abs(m.totalOpex.value - computedOpex) > moneyTol(computedOpex)) {
        if (parsed.unmappedOpexLabels.length > 0 && m.totalOpex.value > computedOpex) {
          if (status === "PASS") status = "WATCH";
          const note = `Additional project OpEx (${parsed.unmappedOpexLabels.slice(0, 3).join(", ")}) account for ${fmtMoney(m.totalOpex.value - computedOpex, ccy)}`;
          issues.push(note);
          warnings.push(`${note}.`);
        } else {
          status = "FAIL";
          issues.push(`Total OpEx (${fmtMoney(m.totalOpex.value, ccy)}) ≠ Upgrading + Royalty + Interconnect (${fmtMoney(computedOpex, ccy)})`);
        }
      }
    }
    if (computedEbitda !== undefined && m.ebitda !== undefined && Math.abs(m.ebitda.value - computedEbitda) > moneyTol(computedEbitda)) {
      status = "FAIL";
      issues.push(`Reported EBITDA (${fmtMoney(m.ebitda.value, ccy)}) ≠ Total Revenue − Total OpEx (${fmtMoney(computedEbitda, ccy)})`);
    }
    if (computedMargin !== undefined && m.ebitdaMarginPct !== undefined && Math.abs(m.ebitdaMarginPct.value - computedMargin) > 1.0) {
      status = "FAIL";
      issues.push(`Reported EBITDA Margin (${fmtPct(m.ebitdaMarginPct.value, 1)}) ≠ EBITDA / Total Rev (${fmtPct(computedMargin, 1)})`);
    }
    if (computedCfads !== undefined && m.cfads !== undefined && Math.abs(m.cfads.value - computedCfads) > moneyTol(computedCfads)) {
      status = "FAIL";
      issues.push(`Reported CFADS (${fmtMoney(m.cfads.value, ccy)}) ≠ EBITDA − Maint CapEx − Cash Taxes (${fmtMoney(computedCfads, ccy)})`);
    }
    if (effMargin !== undefined) {
      if (effMargin < failEbitdaMarginPct) {
        status = "FAIL";
        issues.push(`EBITDA margin (${fmtPct(effMargin, 1)}) breaches RNG floor ${fmtPct(failEbitdaMarginPct, 1)}`);
      } else if (effMargin < minEbitdaMarginPct) {
        if (status === "PASS") status = "WATCH";
        issues.push(`EBITDA margin (${fmtPct(effMargin, 1)}) below ${fmtPct(minEbitdaMarginPct, 1)} institutional target`);
      }
    }
    if (effRoyaltyPct !== undefined && effRoyaltyPct > 40.0) {
      status = "FAIL";
      issues.push(`Gas-rights royalty (${fmtPct(effRoyaltyPct, 1)}) exceeds 40% host-share ceiling`);
    } else if (effRoyaltyPct !== undefined && effRoyaltyPct > 25.0) {
      if (status === "PASS") status = "WATCH";
      issues.push(`Gas-rights royalty (${fmtPct(effRoyaltyPct, 1)}) above 25% standard landfill share`);
    }

    checks.push({
      id: "RNG-02A",
      category: "OpEx/CFADS Bridge, Pipeline CapEx & Project Leverage",
      title: "Upgrading OpEx, Gas-Rights Royalty, EBITDA & CFADS Bridge",
      status,
      expected: `EBITDA = Rev − OpEx · CFADS = EBITDA − MaintCapEx − Tax · Margin >= ${fmtPct(minEbitdaMarginPct, 1)}`,
      actual: `OpEx ${fmtMoney(effOpex, ccy)} · EBITDA ${fmtMoney(effEbitda, ccy)} (${fmtPct(effMargin, 1)}) · CFADS ${fmtMoney(effCfads, ccy)}`,
      detail:
        issues.length === 0
          ? `RNG operating costs (${fmtMoney(effOpex, ccy)}), EBITDA (${fmtMoney(effEbitda, ccy)}, ${fmtPct(effMargin, 1)} margin) and CFADS (${fmtMoney(effCfads, ccy)}) reconcile cleanly.`
          : issues.join("; "),
      refs,
    });
  }

  // RNG-02B: Upgrading & Pipeline Interconnect CapEx, CapEx Intensity & Project LTC
  const capParts = [m.upgradingCapex?.value, m.interconnectCapex?.value].filter((x): x is number => x !== undefined);
  const computedCapex = capParts.length === 2 ? capParts[0]! + capParts[1]! : undefined;
  const effCapex = m.totalProjectCapex?.value ?? computedCapex;
  const computedCapexInt = effCapex !== undefined && effMmbtu !== undefined && effMmbtu > 0 ? effCapex / effMmbtu : undefined;
  const effCapexInt = m.capexPerMmbtuYr?.value ?? computedCapexInt;
  const debt = m.seniorDebt?.value;
  const computedLtc = debt !== undefined && effCapex !== undefined && effCapex > 0 ? (debt / effCapex) * 100 : undefined;
  const effLtc = m.ltcPct?.value ?? computedLtc;

  if (effCapex !== undefined || debt !== undefined || effLtc !== undefined) {
    const refs = [
      m.upgradingCapex?.ref,
      m.interconnectCapex?.ref,
      m.totalProjectCapex?.ref,
      m.capexPerMmbtuYr?.ref,
      m.seniorDebt?.ref,
      m.ltcPct?.ref,
    ].filter((x): x is RngBiogasCellRef => Boolean(x));
    const issues: string[] = [];
    let status: RngBiogasCheckStatus = "PASS";

    if (m.totalProjectCapex !== undefined && capParts.length === 1 && capParts[0]! > m.totalProjectCapex.value + moneyTol(m.totalProjectCapex.value)) {
      status = "FAIL";
      issues.push(`CapEx component (${fmtMoney(capParts[0], ccy)}) exceeds Total Project CapEx (${fmtMoney(m.totalProjectCapex.value, ccy)})`);
    }
    if (computedCapex !== undefined && m.totalProjectCapex !== undefined && Math.abs(m.totalProjectCapex.value - computedCapex) > moneyTol(computedCapex)) {
      status = "FAIL";
      issues.push(`Total Project CapEx (${fmtMoney(m.totalProjectCapex.value, ccy)}) ≠ Upgrading + Interconnect CapEx (${fmtMoney(computedCapex, ccy)})`);
    }
    if (computedCapexInt !== undefined && m.capexPerMmbtuYr !== undefined) {
      const iTol = baseMat === 0 ? 1e-4 : Math.max(2.0, computedCapexInt * 0.03);
      if (Math.abs(m.capexPerMmbtuYr.value - computedCapexInt) > iTol) {
        status = "FAIL";
        issues.push(`Reported CapEx/MMBtu-yr (${fmtMoney(m.capexPerMmbtuYr.value, ccy)}) ≠ CapEx / Annual MMBtu (${fmtMoney(computedCapexInt, ccy)})`);
      }
    }
    if (effCapexInt !== undefined && (opts?.maxCapexPerMmbtu !== undefined || isUsd || ccy === "EUR" || ccy === "GBP")) {
      if (effCapexInt > failCapexMmbtu) {
        status = "FAIL";
        issues.push(`CapEx intensity (${fmtMoney(effCapexInt, ccy)}/MMBtu-yr) breaches ${ccySymbol(ccy)}${failCapexMmbtu}/MMBtu-yr ceiling`);
      } else if (effCapexInt > maxCapexMmbtu) {
        if (status === "PASS") status = "WATCH";
        issues.push(`CapEx intensity (${fmtMoney(effCapexInt, ccy)}/MMBtu-yr) above ${ccySymbol(ccy)}${maxCapexMmbtu}/MMBtu-yr target`);
      }
    }
    if (computedLtc !== undefined && m.ltcPct !== undefined && Math.abs(m.ltcPct.value - computedLtc) > 1.0) {
      status = "FAIL";
      issues.push(`Reported LTC (${fmtPct(m.ltcPct.value, 1)}) ≠ Senior Debt / Total CapEx (${fmtPct(computedLtc, 1)})`);
    }
    if (effLtc !== undefined) {
      if (effLtc > failLtcPct) {
        status = "FAIL";
        issues.push(`Project LTC (${fmtPct(effLtc, 1)}) breaches hard leverage ceiling ${fmtPct(failLtcPct, 1)}`);
      } else if (effLtc > maxLtcPct) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Project LTC (${fmtPct(effLtc, 1)}) exceeds ${fmtPct(maxLtcPct, 1)} merchant-RIN underwriting target`);
      }
    }

    checks.push({
      id: "RNG-02B",
      category: "OpEx/CFADS Bridge, Pipeline CapEx & Project Leverage",
      title: "Upgrading & Interconnect CapEx, $/MMBtu-yr Intensity & Project LTC",
      status,
      expected: `CapEx/MMBtu-yr <= ${ccySymbol(ccy)}${maxCapexMmbtu} · LTC <= ${fmtPct(maxLtcPct, 1)}`,
      actual: `CapEx ${fmtMoney(effCapex, ccy)} (${fmtMoney(effCapexInt, ccy)}/MMBtu-yr) · Debt ${fmtMoney(debt, ccy)} · LTC ${fmtPct(effLtc, 1)}`,
      detail:
        issues.length === 0
          ? `Project CapEx (${fmtMoney(effCapex, ccy)}, ${fmtMoney(effCapexInt, ccy)}/MMBtu-yr) and leverage (${fmtPct(effLtc, 1)} LTC) clear project-finance limits.`
          : issues.join("; "),
      refs,
    });
  }

  // RNG-03A: Project DSCR & LLCR
  const computedDscr =
    effCfads !== undefined && m.annualDebtService !== undefined && m.annualDebtService.value > 0
      ? effCfads / m.annualDebtService.value
      : undefined;
  const effDscr = m.dscr?.value ?? computedDscr;
  const effLlcr = m.llcr?.value;

  if (effDscr !== undefined || effLlcr !== undefined) {
    const refs = [m.cfads?.ref, m.annualDebtService?.ref, m.dscr?.ref, m.llcr?.ref].filter(
      (x): x is RngBiogasCellRef => Boolean(x),
    );
    const issues: string[] = [];
    let status: RngBiogasCheckStatus = "PASS";

    if (computedDscr !== undefined && m.dscr !== undefined && Math.abs(m.dscr.value - computedDscr) > 0.05) {
      status = "FAIL";
      issues.push(`Reported DSCR (${fmtMult(m.dscr.value)}) ≠ CFADS / Annual Debt Service (${fmtMult(computedDscr)})`);
    }
    if (effDscr !== undefined) {
      if (effDscr < failDscr) {
        status = "FAIL";
        issues.push(`Project DSCR (${fmtMult(effDscr)}) breaches default lock-up (< ${fmtMult(failDscr)})`);
      } else if (effDscr < minDscr) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Project DSCR (${fmtMult(effDscr)}) below ${fmtMult(minDscr)} target`);
      }
    }
    if (effLlcr !== undefined) {
      if (effLlcr < failLlcr) {
        status = "FAIL";
        issues.push(`Project LLCR (${fmtMult(effLlcr)}) breaches default floor (< ${fmtMult(failLlcr)})`);
      } else if (effLlcr < minLlcr) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Project LLCR (${fmtMult(effLlcr)}) below ${fmtMult(minLlcr)} target`);
      }
    }

    checks.push({
      id: "RNG-03A",
      category: "Project DSCR/LLCR, Gas-Rights Tail Risk & DSRA",
      title: "Project-Finance DSCR & Loan Life Coverage Ratio (LLCR)",
      status,
      expected: `DSCR >= ${fmtMult(minDscr)} · LLCR >= ${fmtMult(minLlcr)}`,
      actual: `DSCR ${fmtMult(effDscr)} · LLCR ${fmtMult(effLlcr)}`,
      detail:
        issues.length === 0
          ? `Debt coverage (${fmtMult(effDscr)} DSCR, ${fmtMult(effLlcr)} LLCR) clears project-finance covenants.`
          : issues.join("; "),
      refs,
    });
  }

  // RNG-03B: Gas-Rights Tenor Tail Risk, Fixed-Price Offtake WALT & Share, and DSRA
  const impliedDsraMos =
    m.dsraBalance !== undefined && m.annualDebtService !== undefined && m.annualDebtService.value > 0
      ? m.dsraBalance.value / (m.annualDebtService.value / 12)
      : undefined;
  const effDsraMos = m.dsraMonths?.value ?? impliedDsraMos;
  if (
    effDsraMos !== undefined ||
    m.gasRightsTenorYrs !== undefined ||
    m.offtakeWaltYrs !== undefined ||
    m.fixedPriceSharePct !== undefined
  ) {
    const refs = [
      m.gasRightsTenorYrs?.ref,
      m.debtTenorYrs?.ref,
      m.offtakeWaltYrs?.ref,
      m.fixedPriceSharePct?.ref,
      m.dsraBalance?.ref,
      m.dsraMonths?.ref,
    ].filter((x): x is RngBiogasCellRef => Boolean(x));
    const issues: string[] = [];
    let status: RngBiogasCheckStatus = "PASS";

    if (m.gasRightsTenorYrs !== undefined && m.debtTenorYrs !== undefined) {
      if (m.gasRightsTenorYrs.value < m.debtTenorYrs.value) {
        status = "FAIL";
        issues.push(`Gas-rights site lease (${m.gasRightsTenorYrs.value.toFixed(1)} yrs) expires BEFORE debt maturity (${m.debtTenorYrs.value.toFixed(1)} yrs)`);
      } else if (m.gasRightsTenorYrs.value < m.debtTenorYrs.value + 3.0) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Gas-rights tail cushion (${(m.gasRightsTenorYrs.value - m.debtTenorYrs.value).toFixed(1)} yrs) below 3.0-yr project-finance buffer`);
      }
    }
    if (m.dsraMonths !== undefined && impliedDsraMos !== undefined && Math.abs(m.dsraMonths.value - impliedDsraMos) > 0.5) {
      status = "FAIL";
      issues.push(`Funded DSRA balance (${fmtMoney(m.dsraBalance?.value, ccy)}, ${impliedDsraMos.toFixed(1)} mos) ≠ reported ${m.dsraMonths.value.toFixed(1)}-mo DSRA`);
    }
    if (effDsraMos !== undefined) {
      if (effDsraMos < failDsraMos) {
        status = "FAIL";
        issues.push(`DSRA (${effDsraMos.toFixed(1)} mos) breaches ${failDsraMos.toFixed(0)}-mo floor`);
      } else if (effDsraMos < minDsraMos) {
        if (status === "PASS") status = "WATCH";
        issues.push(`DSRA (${effDsraMos.toFixed(1)} mos) below ${minDsraMos.toFixed(0)}-mo standard reserve`);
      }
    }
    if (m.offtakeWaltYrs !== undefined) {
      if (m.offtakeWaltYrs.value < failWaltYrs) {
        status = "FAIL";
        issues.push(`Fixed-price offtake WALT (${m.offtakeWaltYrs.value.toFixed(1)} yrs) below ${failWaltYrs.toFixed(1)}-yr floor`);
      } else if (m.offtakeWaltYrs.value < minWaltYrs) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Fixed-price offtake WALT (${m.offtakeWaltYrs.value.toFixed(1)} yrs) below ${minWaltYrs.toFixed(1)}-yr benchmark`);
      }
    }
    if (m.fixedPriceSharePct !== undefined) {
      if (m.fixedPriceSharePct.value < failFixedPct) {
        status = "FAIL";
        issues.push(`Fixed-price contracted share (${fmtPct(m.fixedPriceSharePct.value, 1)}) below ${fmtPct(failFixedPct, 1)} merchant-RIN exposure floor`);
      } else if (m.fixedPriceSharePct.value < minFixedPct) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Fixed-price contracted share (${fmtPct(m.fixedPriceSharePct.value, 1)}) below ${fmtPct(minFixedPct, 1)} target`);
      }
    }

    checks.push({
      id: "RNG-03B",
      category: "Project DSCR/LLCR, Gas-Rights Tail Risk & DSRA",
      title: "Gas-Rights Lease Tail Cushion, Fixed-Price Offtake WALT & DSRA Reserve",
      status,
      expected: `Gas Rights >= Debt Tenor + 3y · WALT >= ${minWaltYrs.toFixed(1)}y · Fixed >= ${fmtPct(minFixedPct, 1)} · DSRA >= ${minDsraMos.toFixed(0)} mos`,
      actual: `Rights ${m.gasRightsTenorYrs !== undefined ? `${m.gasRightsTenorYrs.value.toFixed(1)}y` : "—"} vs Debt ${m.debtTenorYrs !== undefined ? `${m.debtTenorYrs.value.toFixed(1)}y` : "—"} · WALT ${m.offtakeWaltYrs !== undefined ? `${m.offtakeWaltYrs.value.toFixed(1)}y` : "—"} · Fixed ${fmtPct(m.fixedPriceSharePct?.value, 1)} · DSRA ${effDsraMos !== undefined ? `${effDsraMos.toFixed(1)} mos` : "—"}`,
      detail:
        issues.length === 0
          ? `Gas-rights lease tail, fixed-price offtake protection (${fmtPct(m.fixedPriceSharePct?.value, 1)}) and DSRA (${effDsraMos !== undefined ? `${effDsraMos.toFixed(1)} mos` : "—"}) satisfy lender standards.`
          : issues.join("; "),
      refs,
    });
  }

  // RNG-04A: Offtaker Credit Quality (IG Mix) & Subsidiary-Normalized Concentration
  const offtakers = parsed.offtakers;
  let igOfftakerSharePct: number | undefined;
  let maxOfftakerSharePct: number | undefined;
  let maxOfftakerName: string | undefined;

  if (offtakers.length > 0) {
    const issues: string[] = [];
    let status: RngBiogasCheckStatus = "PASS";
    const refs: RngBiogasCellRef[] = [];

    const volRows = offtakers.filter((o) => o.annualMmbtu !== undefined);
    const sumVol = volRows.reduce((s, o) => s + (o.annualMmbtu ?? 0), 0);
    const shareRowsAll = offtakers.every((o) => o.sharePct !== undefined);
    const sumShare = shareRowsAll ? offtakers.reduce((s, o) => s + (o.sharePct ?? 0), 0) : 0;
    const useVolWeights = volRows.length === offtakers.length && sumVol > 0;

    const volCap = baseMat === 0 ? (effMmbtu !== undefined ? effMmbtu + 1e-4 : Infinity) : (effMmbtu !== undefined ? effMmbtu * 1.03 : Infinity);
    if (useVolWeights && effMmbtu !== undefined && sumVol > volCap) {
      status = "FAIL";
      issues.push(`Contracted offtaker volume (${fmtMmbtu(sumVol)}) exceeds plant RNG output (${fmtMmbtu(effMmbtu)})`);
    }
    if (shareRowsAll && sumShare > 101.5) {
      status = "FAIL";
      issues.push(`Offtaker schedule shares (${fmtPct(sumShare, 1)}) exceed 100.0%`);
    }

    const groups = new Map<string, { label: string; weight: number; igWeight: number; refs: RngBiogasCellRef[] }>();
    let totalWeight = 0;
    let totalIg = 0;
    let totalRated = 0;
    const baseDenom =
      shareRowsAll && sumShare > 0
        ? sumShare <= 101.5
          ? 100
          : sumShare
        : useVolWeights && effMmbtu !== undefined && effMmbtu >= sumVol
          ? effMmbtu
          : useVolWeights
            ? sumVol
            : offtakers.length;
    if (!(shareRowsAll && sumShare > 0) && useVolWeights && effMmbtu === undefined) {
      warnings.push("Total annual RNG output omitted; offtaker concentrations are weighted against listed offtaker volumes only.");
    }

    for (const o of offtakers) {
      const w =
        shareRowsAll && sumShare > 0
          ? (o.sharePct! / baseDenom) * 100
          : useVolWeights
            ? (o.annualMmbtu! / baseDenom) * 100
            : 100 / offtakers.length;
      totalWeight += w;
      const g = groups.get(o.offtakerGroup) ?? { label: o.offtaker, weight: 0, igWeight: 0, refs: [] };
      g.weight += w;
      if (o.isInvestmentGrade !== undefined) {
        totalRated += w;
        if (o.isInvestmentGrade) {
          g.igWeight += w;
          totalIg += w;
        }
      }
      g.refs.push(...o.refs);
      groups.set(o.offtakerGroup, g);
    }

    const anyRated = totalRated > 0;
    if (anyRated && totalWeight > 0) igOfftakerSharePct = (totalIg / totalWeight) * 100;

    let topGroup: { label: string; share: number; refs: RngBiogasCellRef[] } | undefined;
    for (const g of groups.values()) {
      if (!topGroup || g.weight > topGroup.share) topGroup = { label: g.label, share: g.weight, refs: g.refs };
    }

    if (topGroup) {
      maxOfftakerSharePct = topGroup.share;
      maxOfftakerName = topGroup.label;
      refs.push(...topGroup.refs.slice(0, 4));

      if (!anyRated) {
        if (status === "PASS") status = "WATCH";
        issues.push("Offtaker credit ratings missing — verify IG counterparty mix");
      } else if (igOfftakerSharePct !== undefined) {
        if (igOfftakerSharePct < failIgPct) {
          status = "FAIL";
          issues.push(`IG offtaker mix (${fmtPct(igOfftakerSharePct, 1)}) below hard floor ${fmtPct(failIgPct, 1)}`);
        } else if (igOfftakerSharePct < minIgPct) {
          if (status === "PASS") status = "WATCH";
          issues.push(`IG offtaker mix (${fmtPct(igOfftakerSharePct, 1)}) below target ${fmtPct(minIgPct, 1)}`);
        }
      }
      if (topGroup.share > failConcPct) {
        status = "FAIL";
        issues.push(`Single-offtaker group (${topGroup.label} at ${fmtPct(topGroup.share, 1)}) breaches ${fmtPct(failConcPct, 1)} concentration cap`);
      } else if (topGroup.share > maxConcPct) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Single-offtaker group (${topGroup.label} at ${fmtPct(topGroup.share, 1)}) exceeds ${fmtPct(maxConcPct, 1)} target`);
      }
    }

    checks.push({
      id: "RNG-04A",
      category: "Offtaker Credit Quality & Concentration",
      title: "Utility / Fuel Offtaker IG Mix & Subsidiary-Normalized Concentration",
      status,
      expected: `IG >= ${fmtPct(minIgPct, 1)} · Top Offtaker <= ${fmtPct(maxConcPct, 1)}`,
      actual: `IG ${igOfftakerSharePct !== undefined ? fmtPct(igOfftakerSharePct, 1) : "—"} · Top ${maxOfftakerName ?? "—"} (${fmtPct(maxOfftakerSharePct, 1)})`,
      detail:
        issues.length === 0
          ? `Bankable RNG offtaker pool (${fmtPct(igOfftakerSharePct, 1)} IG, top buyer ${maxOfftakerName ?? "—"} at ${fmtPct(maxOfftakerSharePct, 1)}) clears concentration limits.`
          : issues.join("; "),
      refs: refs.slice(0, 6),
    });
  }

  if (checks.length === 0) {
    return {
      engineVersion: CROSSFOOT_VERSION,
      sourceName: source.fileName,
      sourceKind: isPdf ? "PDF" : "XLSX",
      currency: ccy,
      periodLabel: parsed.periodLabel,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      watchCount: 0,
      failCount: 0,
      metrics: { rngScore: 0, rngGrade: "F" },
      offtakers,
      checks: [],
      warnings: ["Detected RNG / Biogas anchor but insufficient quantitative metrics to execute deterministic checks."],
      summary: "INCOMPLETE — Insufficient RNG / Biogas metrics extracted.",
    };
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const watchCount = checks.filter((c) => c.status === "WATCH").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  let score = Math.max(0, Math.min(100, 100 - failCount * 20 - watchCount * 8));
  if (failCount > 0) score = Math.min(score, 40);
  const grade: RngBiogasMetrics["rngGrade"] =
    score >= 95 ? "A+" : score >= 85 ? "A" : score >= 75 ? "B" : score >= 65 ? "C" : score >= 50 ? "D" : "F";
  const overallStatus: RngBiogasOverallStatus = failCount > 0 ? "FAIL" : watchCount > 0 ? "WATCH" : "PASS";

  const metricsOut: RngBiogasMetrics = {
    feedstockPathway: parsed.feedstockPathway,
    rawBiogasScfm: scfm,
    methaneContentPct: ch4Pct,
    methaneRecoveryPct: m.methaneRecoveryPct?.value,
    plantUptimePct: uptimePct,
    annualRngMmbtu: effMmbtu,
    carbonIntensityGco2Mj: ci,
    annualD3Rins: effRins,
    d3RinPricePerRin: m.d3RinPricePerRin?.value,
    commodityGasPricePerMmbtu: m.commodityGasPricePerMmbtu?.value,
    commodityGasRevenue: effGasRev,
    d3RinRevenue: effRinRev,
    lcfsCreditRevenue: m.lcfsCreditRevenue?.value,
    sec45zCreditRevenue: m.sec45zCreditRevenue?.value,
    tippingFeeRevenue: m.tippingFeeRevenue?.value,
    totalRevenue: effTotRev,
    upgradingOpex: m.upgradingOpex?.value,
    gasRightsRoyaltyExpense: m.gasRightsRoyaltyExpense?.value,
    gasRightsRoyaltyPct: effRoyaltyPct,
    interconnectCompressionOpex: m.interconnectCompressionOpex?.value,
    totalOpex: effOpex,
    ebitda: effEbitda,
    ebitdaMarginPct: effMargin,
    maintenanceCapex: m.maintenanceCapex?.value,
    cashTaxes: m.cashTaxes?.value,
    cfads: effCfads,
    upgradingCapex: m.upgradingCapex?.value,
    interconnectCapex: m.interconnectCapex?.value,
    totalProjectCapex: effCapex,
    capexPerMmbtuYr: effCapexInt,
    seniorDebt: debt,
    ltcPct: effLtc,
    annualDebtService: m.annualDebtService?.value,
    dscr: effDscr,
    llcr: effLlcr,
    dsraBalance: m.dsraBalance?.value,
    dsraMonths: effDsraMos,
    gasRightsTenorYrs: m.gasRightsTenorYrs?.value,
    debtTenorYrs: m.debtTenorYrs?.value,
    offtakeWaltYrs: m.offtakeWaltYrs?.value,
    fixedPriceSharePct: m.fixedPriceSharePct?.value,
    igOfftakerSharePct,
    maxOfftakerSharePct,
    maxOfftakerName,
    rngScore: score,
    rngGrade: grade,
  };

  return {
    engineVersion: CROSSFOOT_VERSION,
    sourceName: source.fileName,
    sourceKind: isPdf ? "PDF" : "XLSX",
    currency: ccy,
    periodLabel: parsed.periodLabel,
    overallStatus,
    passCount,
    watchCount,
    failCount,
    metrics: metricsOut,
    offtakers,
    checks,
    warnings,
    summary: `${overallStatus} — RNG Biogas Score ${score}/100 (${grade}) · ${passCount} Pass / ${watchCount} Watch / ${failCount} Fail · ${fmtMmbtu(effMmbtu)} (${fmtPct(uptimePct, 1)} Uptime) · CI ${ci !== undefined ? `${ci.toFixed(1)} g/MJ` : "—"} · LTC ${fmtPct(effLtc, 1)} · DSCR ${fmtMult(effDscr)}`,
  };
}

export function formatRngBiogasMarkdown(report: RngBiogasAuditReport): string {
  const m = report.metrics;
  const ccy = report.currency;
  const isZeroDec = ccy === "JPY" || ccy === "KRW";
  const lines: string[] = [
    "# Crossfoot Institutional Renewable Natural Gas (RNG) & Biogas Project-Finance Audit Memo",
    "",
    `- **Engine Version:** v${mdCell(report.engineVersion, true)}`,
    `- **Source:** ${mdCell(report.sourceName, true)} (${report.sourceKind})`,
    `- **Pathway / Period:** ${mdCell(m.feedstockPathway ?? "UNKNOWN", true)} / ${mdCell(report.periodLabel, true)}`,
    `- **Overall Verdict:** **${report.overallStatus}** — RNG Biogas Score **${m.rngScore}/100 (${m.rngGrade})** (${report.passCount} Pass / ${report.watchCount} Watch / ${report.failCount} Fail)`,
    "",
    `## Key Biogas Physics, EPA D3 RIN / LCFS / §45Z & Project-Finance Metrics (${mdCell(ccy)})`,
    "",
    "| Metric | Value |",
    "| --- | --- |",
    `| Biogas Inlet / CH4 % / Uptime / Annual RNG Output | ${m.rawBiogasScfm !== undefined ? `${Math.round(m.rawBiogasScfm).toLocaleString("en-US")} scfm` : "—"} / ${fmtPct(m.methaneContentPct, 1)} / ${fmtPct(m.plantUptimePct, 1)} / ${fmtMmbtu(m.annualRngMmbtu)} |`,
    `| Carbon Intensity (CI) / Annual D3 RINs / D3 RIN Price | ${m.carbonIntensityGco2Mj !== undefined ? `${m.carbonIntensityGco2Mj.toFixed(1)} gCO2e/MJ` : "—"} / ${m.annualD3Rins !== undefined ? `${(m.annualD3Rins / 1e6).toFixed(2)}M RINs` : "—"} / ${m.d3RinPricePerRin !== undefined ? `${fmtMoney(m.d3RinPricePerRin, ccy)}/RIN` : "—"} |`,
    `| Total Revenue / D3 RIN Rev / LCFS Rev / §45Z Credit | ${fmtMoney(m.totalRevenue, ccy)} / ${fmtMoney(m.d3RinRevenue, ccy)} / ${fmtMoney(m.lcfsCreditRevenue, ccy)} / ${fmtMoney(m.sec45zCreditRevenue, ccy)} |`,
    `| Total OpEx / EBITDA (Margin) / CFADS | ${fmtMoney(m.totalOpex, ccy)} / ${fmtMoney(m.ebitda, ccy)} (${fmtPct(m.ebitdaMarginPct, 1)}) / ${fmtMoney(m.cfads, ccy)} |`,
    `| Total CapEx (Intensity) / Senior Debt / LTC | ${fmtMoney(m.totalProjectCapex, ccy)} (${m.capexPerMmbtuYr !== undefined ? `${fmtMoney(m.capexPerMmbtuYr, ccy)}/MMBtu-yr` : "—"}) / ${fmtMoney(m.seniorDebt, ccy)} / ${fmtPct(m.ltcPct, 1)} |`,
    `| Project DSCR / LLCR / DSRA / Gas Rights vs Debt Tenor | ${fmtMult(m.dscr)} / ${fmtMult(m.llcr)} / ${m.dsraMonths !== undefined ? `${m.dsraMonths.toFixed(1)} mos` : "—"} / ${m.gasRightsTenorYrs !== undefined ? `${m.gasRightsTenorYrs.toFixed(1)}y` : "—"} vs ${m.debtTenorYrs !== undefined ? `${m.debtTenorYrs.toFixed(1)}y` : "—"} |`,
    `| Fixed-Price Offtake Share / WALT / IG Offtaker Mix | ${fmtPct(m.fixedPriceSharePct, 1)} / ${m.offtakeWaltYrs !== undefined ? `${m.offtakeWaltYrs.toFixed(1)} yrs` : "—"} / ${fmtPct(m.igOfftakerSharePct, 1)} (${mdCell(m.maxOfftakerName ?? "—", true)} ${fmtPct(m.maxOfftakerSharePct, 1)}) |`,
    "",
  ];

  if (report.offtakers.length > 0) {
    lines.push("## RNG Offtaker & Dispensing Schedule", "", `| Offtaker | Rating | IG | Annual Volume (MMBtu) | Contract Price (${ccy}/MMBtu) | Share % |`, "| --- | --- | --- | --- | --- | --- |");
    for (const o of report.offtakers) {
      const igLabel = o.isInvestmentGrade === true ? "Yes" : o.isInvestmentGrade === false ? "No" : "Unrated";
      const priceStr =
        o.contractPricePerMmbtu !== undefined
          ? `${ccySymbol(ccy)}${o.contractPricePerMmbtu.toLocaleString("en-US", { minimumFractionDigits: isZeroDec ? 0 : 2, maximumFractionDigits: isZeroDec ? 0 : 2 })}`
          : "—";
      lines.push(
        `| ${mdCell(o.offtaker, true)} | ${mdCell(o.creditRating ?? "—", true)} | ${igLabel} | ${fmtMmbtu(o.annualMmbtu)} | ${priceStr} | ${fmtPct(o.sharePct, 1)} |`,
      );
    }
    lines.push("");
  }

  lines.push(`## Deterministic Audit Proofs (${report.checks.length} Checks)`, "", "| ID | Category | Proof | Expected | Actual | Status | Cells | Detail |", "| --- | --- | --- | --- | --- | --- | --- | --- |");
  for (const ch of report.checks) {
    const refStr = ch.refs.length > 0 ? ch.refs.map((r) => `${mdCell(r.sheet, true)}!${mdCell(r.address, true)}`).join(", ") : "—";
    lines.push(
      `| ${mdCell(ch.id)} | ${mdCell(ch.category)} | ${mdCell(ch.title, true)} | ${mdCell(ch.expected ?? "—", true)} | ${mdCell(ch.actual ?? "—", true)} | **${ch.status}** | ${refStr} | ${mdCell(ch.detail, true)} |`,
    );
  }

  if (report.warnings.length > 0) {
    lines.push("", "## Warnings", "");
    for (const w of report.warnings) lines.push(`- ${mdCell(w, true)}`);
  }

  return lines.join("\n") + "\n";
}
