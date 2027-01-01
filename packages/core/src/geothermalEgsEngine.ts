/**
 * Crossfoot v20.4.0 — 79th Enterprise Super-Engine:
 * Institutional Geothermal, Enhanced-Geothermal (EGS) & District-Heating Baseload Project-Finance Engine
 * (Fervo Energy / Ormat Technologies / Sage Geosystems / Eavor / Calpine Geysers / Mercury NZ / Google 24/7 CFE PPAs).
 *
 * Deterministic geothermal & EGS baseload project-finance audit covering:
 *  - GEOT-01A/B/C/D: Gross-to-Net Electric Capacity & Parasitic Load Ceiling (<= 18%),
 *    24/7 Baseload Capacity Factor Floor (>= 88%) & Annual GWh Yield Tie (Net MWe × 8.76 × CF%),
 *    Reservoir Thermal Decline Rate Ceiling (<= 2.5%/yr) & Unit CapEx $/kWe Tie & Benchmark
 *  - GEOT-02A/B/C: 24/7 CFE PPA + IRA §45Y PTC Revenue Stack Tie,
 *    Wellfield O&M + Make-Up Well Reserve CFADS Bridge & Construction Sources = Uses + LTC Ceiling (<= 75%)
 *  - GEOT-03A/B/C: Baseload Project DSCR (>= 1.35x) & LLCR (>= 1.45x) Sizing Covenants,
 *    DSRA Runway (>= 6 mos) & PPA Remaining Tenor (WALT >= 12 yrs & >= Debt Tenor)
 *  - GEOT-04A/B: P90 Proven Geothermal Resource Confirmation (>= 100% of Nameplate MWe) & Drilling Success Rate,
 *    Injection-to-Production Well Ratio Envelope (0.40x–1.25x Reservoir Pressure Support)
 *  - GEOT-05A/B: 24/7 CFE PPA Offtaker Schedule Sum/Share Reconciliation,
 *    Investment-Grade Offtaker Mix (>= 80%) & Single-Offtaker Concentration Ceiling (<= 60%)
 *  - GEOT-ERR / GEOT-NEG: Fail-closed Formula Error / Stale Cache Gate & Physical/Thermodynamic Bounds Gate
 */

import {
  CROSSFOOT_VERSION,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxWorkbookModel,
} from "./types.ts";
import { parseFinancialNumber } from "./decimal.ts";

export type GeothermalCheckStatus = "PASS" | "WATCH" | "FAIL";
export type GeothermalOverallStatus = "PASS" | "WATCH" | "FAIL" | "INCOMPLETE";

export interface GeothermalCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface GeothermalCheck {
  id: string;
  category:
    | "Thermodynamics, Baseload Yield & Drilling CapEx"
    | "24/7 CFE PPA Revenue, §45Y PTC, CFADS & Capital Stack"
    | "Project Debt Sizing (DSCR/LLCR), DSRA & PPA Tenor"
    | "Subsurface Resource Confirmation & Wellfield Hydraulics"
    | "24/7 CFE Offtaker Credit & Concentration"
    | "Formula & Integrity Gate";
  title: string;
  status: GeothermalCheckStatus;
  expected?: string;
  actual?: string;
  delta?: string;
  detail: string;
  refs: GeothermalCellRef[];
}

export interface GeothermalOfftakerRow {
  offtaker: string;
  offtakerGroup: string;
  creditRating?: string;
  isInvestmentGrade?: boolean;
  contractedMw?: number;
  ppaStrikePerMwh?: number;
  sharePct?: number;
  refs: GeothermalCellRef[];
}

export interface GeothermalMetrics {
  grossCapacityMwe?: number;
  netCapacityMwe?: number;
  parasiticLoadPct?: number;
  capacityFactorPct?: number;
  annualNetGenGwh?: number;
  thermalDeclinePct?: number;
  drillingCapex?: number;
  surfacePlantCapex?: number;
  totalProjectCapex?: number;
  unitCapexPerKwe?: number;
  ppaStrikePerMwh?: number;
  ptcRatePerMwh?: number;
  annualPpaRevenue?: number;
  annualPtcRevenue?: number;
  totalAnnualRevenue?: number;
  annualOmExpense?: number;
  annualMakeupWellReserve?: number;
  projectCfads?: number;
  seniorProjectDebt?: number;
  taxEquityOrItcProceeds?: number;
  sponsorEquity?: number;
  totalFundingSources?: number;
  leverageLtcPct?: number;
  annualDebtService?: number;
  projectDscr?: number;
  llcr?: number;
  dsraBalance?: number;
  dsraMonths?: number;
  ppaWaltYrs?: number;
  debtTenorYrs?: number;
  p90ProvenResourceMwe?: number;
  drillingSuccessRatePct?: number;
  productionWells?: number;
  injectionWells?: number;
  injectionToProductionRatio?: number;
  igOfftakerSharePct?: number;
  maxOfftakerSharePct?: number;
  maxOfftakerName?: string;
  geothermalScore: number;
  geothermalGrade: "A+" | "A" | "B" | "C" | "D" | "F";
}

export interface GeothermalAuditOptions {
  /** Maximum parasitic auxiliary load % (default 18.0%; fail > 28.0%) */
  maxParasiticLoadPct?: number;
  /** Minimum 24/7 baseload net capacity factor % (default 88.0%; fail < 75.0%) */
  minCapacityFactorPct?: number;
  /** Maximum annual reservoir thermal/enthalpy decline %/yr (default 2.5%; fail > 5.0%) */
  maxThermalDeclinePct?: number;
  /** Maximum installed CapEx per kWe in USD/EUR/GBP (default 6,500; fail > 10,000) */
  maxCapexPerKwe?: number;
  /** Maximum project leverage LTC % (default 75.0%; fail > 85.0%) */
  maxLeverageLtcPct?: number;
  /** Minimum baseload project DSCR (default 1.35x; fail < 1.15x) */
  minDscr?: number;
  /** Minimum LLCR (default 1.45x; fail < 1.20x) */
  minLlcr?: number;
  /** Minimum DSRA runway in months (default 6.0 mos; fail < 3.0 mos) */
  minDsraMos?: number;
  /** Minimum PPA remaining tenor WALT in years (default 12.0 yrs; fail < 7.0 yrs) */
  minPpaWaltYrs?: number;
  /** Minimum wellfield drilling success rate % (default 75.0%; fail < 55.0%) */
  minDrillSuccessPct?: number;
  /** Minimum Investment-Grade offtaker share % (default 80.0%; fail < 60.0%) */
  minIgOfftakerPct?: number;
  /** Maximum single-offtaker concentration % (default 60.0%; fail > 85.0%) */
  maxSingleOfftakerPct?: number;
  /** Monetary materiality tolerance in base currency units (default 10,000; 0 = exact) */
  materiality?: number;
  /** Currency override (ISO-4217) */
  currency?: string;
}

export interface GeothermalAuditReport {
  engineVersion: string;
  sourceName: string;
  sourceKind: "XLSX" | "PDF";
  currency: string;
  periodLabel: string;
  overallStatus: GeothermalOverallStatus;
  passCount: number;
  watchCount: number;
  failCount: number;
  metrics: GeothermalMetrics;
  offtakers: GeothermalOfftakerRow[];
  checks: GeothermalCheck[];
  warnings: string[];
  summary: string;
}

const VALID_CURRENCIES = new Set([
  "USD", "EUR", "GBP", "JPY", "AUD", "CAD", "NZD", "CHF", "INR", "KRW",
  "SEK", "NOK", "DKK", "HKD", "SGD", "CNY", "ZAR", "BRL", "MXN", "TWD",
  "PLN", "AED", "SAR",
]);

function ccySymbol(ccy: string): string {
  switch (ccy) {
    case "USD": return "$";
    case "EUR": return "€";
    case "GBP": return "£";
    case "JPY": return "¥";
    case "CNY": return "CN¥";
    case "CAD": return "C$";
    case "AUD": return "A$";
    case "NZD": return "NZ$";
    case "HKD": return "HK$";
    case "SGD": return "S$";
    case "INR": return "₹";
    case "KRW": return "₩";
    case "BRL": return "R$";
    case "MXN": return "MX$";
    case "TWD": return "NT$";
    case "CHF": return "CHF ";
    default: return `${ccy} `;
  }
}

function fmtMoney(v: number | undefined, ccy: string): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  const neg = v < 0;
  const a = Math.abs(v);
  const sym = ccySymbol(ccy);
  const isZeroDec = ccy === "JPY" || ccy === "KRW";
  const body =
    a >= 1e12
      ? `${(a / 1e12).toFixed(2)}T`
      : a >= 1e9
        ? `${(a / 1e9).toFixed(2)}B`
        : a >= 1e6
          ? `${(a / 1e6).toFixed(2)}M`
          : a >= 1e3
            ? `${(a / 1e3).toFixed(2)}K`
            : isZeroDec
              ? Math.round(a).toLocaleString("en-US")
              : a.toFixed(2);
  return `${neg ? "-" : ""}${sym}${body}`;
}

function fmtPct(v: number | undefined, dec = 2): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  return `${v.toFixed(dec)}%`;
}

function fmtMult(v: number | undefined, dec = 2): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  return `${v.toFixed(dec)}x`;
}

function cleanLabel(s: string): string {
  return s
    .replace(/[\u0000-\u001f\u007f-\u009f\u200b-\u200f\u202a-\u202e\u2066-\u2069\ufeff]/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function mdCell(s: string, neutralizeFormula = false): string {
  const escaped = cleanLabel(s)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/\\/g, "\\\\")
    .replace(/\|/g, "\\|")
    .replace(/\[/g, "\\[")
    .replace(/\]/g, "\\]")
    .replace(/`/g, "\\`");
  return neutralizeFormula && /^[=+\-@\t\r]/.test(escaped) ? `'${escaped}` : escaped;
}

function detectCurrencyFromText(text: string): string | undefined {
  const t = text;
  if (/(?:CN¥|\bCNY\b|\bRMB\b)/i.test(t)) return "CNY";
  if (/\b(?:GBP|sterling|pounds?)\b|£/i.test(t)) return "GBP";
  if (/\b(?:EUR|euros?)\b|€/i.test(t)) return "EUR";
  if (/\b(?:JPY|yen)\b|¥/i.test(t)) return "JPY";
  if (/\bCAD\b|C\$(?=$|\s|\d|\)|\/|[KMBTkmbt])/i.test(t)) return "CAD";
  if (/\bAUD\b|A\$(?=$|\s|\d|\)|\/|[KMBTkmbt])/i.test(t)) return "AUD";
  if (/\bCHF\b/i.test(t)) return "CHF";
  if (/\bHKD\b|HK\$(?=$|\s|\d|\)|\/|[KMBTkmbt])/i.test(t)) return "HKD";
  if (/\bNZD\b|NZ\$(?=$|\s|\d|\)|\/|[KMBTkmbt])/i.test(t)) return "NZD";
  if (/\bSGD\b|S\$(?=$|\s|\d|\)|\/|[KMBTkmbt])/i.test(t)) return "SGD";
  if (/\bBRL\b|R\$(?=$|\s|\d|\)|\/|[KMBTkmbt])/i.test(t)) return "BRL";
  if (/\bMXN\b|MX\$(?=$|\s|\d|\)|\/|[KMBTkmbt])/i.test(t)) return "MXN";
  if (/\bTWD\b|NT\$(?=$|\s|\d|\)|\/|[KMBTkmbt])/i.test(t)) return "TWD";
  if (/\bKRW\b|₩/i.test(t)) return "KRW";
  if (/\bINR\b|₹/i.test(t)) return "INR";
  if (/\bSEK\b/i.test(t)) return "SEK";
  if (/\bNOK\b/i.test(t)) return "NOK";
  if (/\bDKK\b/i.test(t)) return "DKK";
  if (/\bZAR\b/i.test(t)) return "ZAR";
  if (/\bPLN\b/i.test(t)) return "PLN";
  if (/\bAED\b/i.test(t)) return "AED";
  if (/\bSAR\b/i.test(t)) return "SAR";
  if (/\bUSD\b|US\$(?=$|\s|\d|\)|\/|[KMBTkmbt])|\$/i.test(t)) return "USD";
  return undefined;
}

const CCY_PREFIX_RE =
  "(?:(?:\\b(?:us|ca|au|nz|hk|s|c|a|r|mx|nt|cn))?[$€£¥₹₩]|\\b(?:usd|eur|gbp|cad|aud|nzd|chf|jpy|krw|cny|inr|sgd|hkd|brl|mxn|sek|nok|dkk|zar|twd|pln|aed|sar)\\b)";

function detectBannerScaleFromText(text: string): number | undefined {
  const low = text.toLowerCase();
  if (
    new RegExp(`(?:\\bin\\s+|${CCY_PREFIX_RE}\\s*)(?:billions?|bn\\b|b\\b)`).test(low) ||
    new RegExp(`\\(\\s*(?:${CCY_PREFIX_RE}\\s*(?:billions?|bn|b)|(?:billions?|bn))\\s*\\)`).test(low)
  ) return 1e9;
  if (
    new RegExp(`(?:\\bin\\s+|${CCY_PREFIX_RE}\\s*)(?:millions?|mm\\b|mn\\b|m\\b)`).test(low) ||
    new RegExp(`\\(\\s*(?:${CCY_PREFIX_RE}\\s*(?:millions?|mm|mn|m)|(?:millions?|mm|mn))\\s*\\)`).test(low)
  ) return 1e6;
  if (
    new RegExp(`(?:\\bin\\s+|${CCY_PREFIX_RE}\\s*)(?:thousands?|'?000s?|k\\b)`).test(low) ||
    new RegExp(`\\(\\s*(?:${CCY_PREFIX_RE}\\s*(?:thousands?|'?000s?|k)|thousands?|'?000s?)\\s*\\)`).test(low)
  ) return 1e3;
  if (
    new RegExp(`\\(\\s*(?:(?:in\\s+)?(?:exact(?:\\s+dollars)?|units|whole\\s+dollars)|in\\s+(?:exact\\s+|whole\\s+)?(?:${CCY_PREFIX_RE}|dollars|euros|pounds|yen))\\s*\\)`).test(low) ||
    new RegExp(`\\bin\\s+(?:exact\\s+|whole\\s+)(?:usd|eur|gbp|cad|aud|nzd|chf|jpy|krw|cny|inr|sgd|hkd|brl|mxn|dollars|euros|pounds|yen)\\b`).test(low)
  ) return 1;
  return undefined;
}

function detectRowScaleHint(label: string): number | undefined {
  const low = label.toLowerCase();
  if (new RegExp(`\\(\\s*(?:${CCY_PREFIX_RE}\\s*(?:billions?|bn|b)|(?:billions?|bn))\\s*\\)`).test(low)) return 1e9;
  if (new RegExp(`\\(\\s*(?:${CCY_PREFIX_RE}\\s*(?:millions?|mm|mn|m)|(?:millions?|mm|mn))\\s*\\)`).test(low)) return 1e6;
  if (new RegExp(`\\(\\s*(?:${CCY_PREFIX_RE}\\s*(?:thousands?|'?000s?|k)|thousands?|'?000s?)\\s*\\)`).test(low)) return 1e3;
  if (new RegExp(`\\(\\s*(?:(?:in\\s+)?(?:exact(?:\\s+dollars)?|units|dollars|whole\\s+dollars)|in\\s+(?:exact\\s+|whole\\s+)?${CCY_PREFIX_RE})\\s*\\)`).test(low)) return 1;
  return undefined;
}

function extractGeotUnit(raw: string): string | undefined {
  const m = raw.match(/(?:(?:¢|cents?|pence|[p]|(?:us|ca|au|nz|hk|s|c|a|r|mx|nt|cn)?[$€£¥₹₩]|usd|eur|gbp|cad|aud|nzd|chf|jpy|krw|cny|inr|sgd|hkd|brl|mxn)?\s*\/\s*(?:kwe|mwe|kw|mw|mwh|kwh)\b|\b(?:gwth|mwth|kwth|gwe|mwe|kwe|twh|gwh|mwh|kwh|gw|mw|kw|years?|yrs?|months?|mos?)\b)/i);
  return m ? m[0].toLowerCase().replace(/\s+/g, "") : undefined;
}

function stripGeotUnits(raw: string): string {
  return raw
    .replace(/(?:¢|cents?|pence|[p]|(?:us|ca|au|nz|hk|s|c|a|r|mx|nt|cn)?[$€£¥₹₩])?\s*\/\s*(?:kwe|mwe|kw|mw|mwh|kwh|yr|year)\b/gi, "")
    .replace(/(\d)\s*(?:¢|cents?|pence)\b/gi, "$1")
    .replace(/(\d)\s*(?:gwth|mwth|kwth|gwe|mwe|kwe|twh|gwh|mwh|kwh|gw|mw|kw|years?|yrs?|months?|mos?|wells?)\b/gi, "$1")
    .replace(/\b(?:gwth|mwth|kwth|gwe|mwe|kwe|twh|gwh|mwh|kwh|gw|mw|kw|years?|yrs?|months?|mos?|wells?)\b/gi, "")
    .replace(/(\d)\s*x\b/gi, "$1")
    .replace(/\s+/g, " ")
    .trim();
}

function parseCellNumeric(cell: XlsxCellModel): {
  value: number;
  isPercentFmt: boolean;
  isAlreadyPctPoints: boolean;
  inlineSuffixScaled: boolean;
  rawUnit?: string;
} | undefined {
  if (cell.rawType === "empty" || cell.rawType === "boolean" || cell.rawType === "error") return undefined;
  const rawVal = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof rawVal === "number" && Number.isFinite(rawVal)) {
    const nfScale = Number(cell.numFmtScale || 1n);
    return {
      value: rawVal,
      isPercentFmt: Boolean(cell.isPercentFmt),
      isAlreadyPctPoints: false,
      inlineSuffixScaled: Boolean(cell.inlineSuffixScaled) || nfScale > 1,
    };
  }
  if (typeof rawVal === "string") {
    const trimmed = rawVal.trim();
    if (!trimmed || /^[-—–]+$/.test(trimmed)) return undefined;
    const isPct = /%/.test(trimmed);
    const rawUnit = extractGeotUnit(trimmed);
    const cleaned = stripGeotUnits(trimmed);
    const parsed = parseFinancialNumber(cleaned, { bannerScale: 1n });
    if (!parsed || parsed.isZeroDash) return undefined;
    const val = Number(parsed.valueMicro) / 1e6;
    if (!Number.isFinite(val)) return undefined;
    return {
      value: val,
      isPercentFmt: false,
      isAlreadyPctPoints: isPct || parsed.isPercent,
      inlineSuffixScaled: parsed.scaleMultiplier > 1n,
      rawUnit,
    };
  }
  return undefined;
}

function normalizePct(val: number, fromPercentFmt?: boolean, isAlreadyPctPoints?: boolean, maxDecimalCutoff = 1.0, labelHasPct = false): number {
  if (isAlreadyPctPoints) return val;
  if (fromPercentFmt) return val * 100;
  const effCut = labelHasPct && maxDecimalCutoff < 0.5 ? Math.min(maxDecimalCutoff, 0.1) : maxDecimalCutoff;
  if (Math.abs(val) > 0 && Math.abs(val) <= effCut) return val * 100;
  return val;
}

function isInvestmentGradeRating(raw: string | undefined): boolean | undefined {
  if (!raw) return undefined;
  const tokens = cleanLabel(raw)
    .toUpperCase()
    .replace(/\b(?:STABLE|POSITIVE|NEGATIVE|WATCH|DEVELOPING|OUTLOOK|CW\+|CW-|NEG|POS|S&P|MOODY'?S?|FITCH)\b/g, "")
    .replace(/[()]/g, " ")
    .trim()
    .split(/[\s/,;]+/)
    .filter(Boolean);
  if (tokens.length === 0) return false;
  let sawIg = false;
  for (const tok of tokens) {
    if (/^(?:NR|N\/R|UNRATED|NOT|RATED|NA|N\/A|—|-)$/.test(tok)) return false;
    if (/^(?:BB\+|BB|BB-|B\+|B|B-|CCC\+|CCC|CCC-|CC|C|D|SD|RD|BA1|BA2|BA3|B1|B2|B3|CAA1|CAA2|CAA3|CAA|CA)$/.test(tok)) {
      return false;
    }
    if (/^(?:AAA|AA\+|AA|AA-|A\+|A|A-|BBB\+|BBB|BBB-|AA1|AA2|AA3|A1|A2|A3|BAA1|BAA2|BAA3)$/.test(tok)) {
      sawIg = true;
    }
  }
  return sawIg;
}

function normalizeOfftakerGroup(name: string): string {
  return cleanLabel(name)
    .toLowerCase()
    .replace(/\b(?:llc|l\.l\.c\.|inc\.?|corp\.?|corporation|ltd\.?|limited|plc|co\.?|company|holdings?|group)\b/gi, "")
    .replace(/[^a-z0-9]+/g, " ")
    .trim();
}

function hasGeothermalAnchor(corpus: string): boolean {
  // RT191-08: Strip negated / comparative-exclusion geothermal phrases BEFORE checking anchors!
  const cleanedCorpus = corpus
    .toLowerCase()
    .replace(/(?:non|ex|anti)[\s-]+geothermal\b|\b(?:no|not|without|excluding|vs\.?|versus)\s+geothermal\b|\bgeothermal\s*(?::|=|permitted\s*:?|eligible\s*:?)\s*(?:no|false|n\/a|none)\b/gi, " ");
  const hasStrictGeoAnchor =
    /(?:\bgeothermal\b|enhanced\s+geothermal|\begs\b(?:\s+(?:plant|power|well|project|reservoir|baseload))|binary\s+orc|organic\s+rankine\s+cycle|flash\s+steam\s+geothermal|hydrothermal\s+reservoir|district\s+heating\s+geothermal|fervo\s+energy|ormat\s+technologies|sage\s+geosystems|calpine\s+geysers|cape\s+station\s+geothermal)/i.test(cleanedCorpus);
  const isUnrelated =
    /(?:offshore\s+wind|nuclear\s+smr|lng\s+liquefaction|ftth|fiber[\s-]+to[\s-]+the[\s-]+home|mortgage\s+warehouse|rmbs|semiconductor\s+fab|clean\s+hydrogen|§\s*45v|§\s*45q|c[\s-]*pace|commercial\s+pace|utility[\s-]+scale\s+solar|solar\s+pv|oil\s*(?:&|and)\s*gas|permian\s+basin)/i.test(cleanedCorpus) &&
    !hasStrictGeoAnchor;
  if (isUnrelated) return false;

  let hits = 0;
  if (hasStrictGeoAnchor) hits += 3;
  if (/(?:parasitic\s+load|enthalpy|thermal\s+decline|make[\s-]+up\s+well|injection\s+well|production\s+well|wellfield|drilling\s+capex|p90\s+(?:proven\s+)?resource)/i.test(cleanedCorpus)) hits += 2;
  if (/(?:net\s+(?:electric\s+)?capacity|gross\s+(?:electric\s+)?capacity|24\/7\s+cfe|baseload\s+(?:net\s+)?capacity\s+factor|§\s*45y|section\s+45y|clean\s+electricity\s+ptc)/i.test(cleanedCorpus)) hits += 2;
  if (/(?:cfads|dscr|llcr|dsra|ppa\s+strike|walt)/i.test(cleanedCorpus)) hits += 1;
  return hasStrictGeoAnchor && hits >= 4;
}

interface ExtractedMetric {
  value: number;
  ref: GeothermalCellRef;
  rawLabel: string;
}

interface ParsedGeothermalSchedule {
  currency: string;
  periodLabel: string;
  hasAnchor: boolean;
  metrics: {
    grossCapacityMwe?: ExtractedMetric;
    netCapacityMwe?: ExtractedMetric;
    parasiticLoadPct?: ExtractedMetric;
    capacityFactorPct?: ExtractedMetric;
    annualNetGenGwh?: ExtractedMetric;
    thermalDeclinePct?: ExtractedMetric;
    drillingCapex?: ExtractedMetric;
    surfacePlantCapex?: ExtractedMetric;
    totalProjectCapex?: ExtractedMetric;
    unitCapexPerKwe?: ExtractedMetric;
    ppaStrikePerMwh?: ExtractedMetric;
    ptcRatePerMwh?: ExtractedMetric;
    annualPpaRevenue?: ExtractedMetric;
    annualPtcRevenue?: ExtractedMetric;
    totalAnnualRevenue?: ExtractedMetric;
    annualOmExpense?: ExtractedMetric;
    annualMakeupWellReserve?: ExtractedMetric;
    projectCfads?: ExtractedMetric;
    seniorProjectDebt?: ExtractedMetric;
    taxEquityOrItcProceeds?: ExtractedMetric;
    sponsorEquity?: ExtractedMetric;
    totalFundingSources?: ExtractedMetric;
    leverageLtcPct?: ExtractedMetric;
    annualDebtService?: ExtractedMetric;
    projectDscr?: ExtractedMetric;
    llcr?: ExtractedMetric;
    dsraBalance?: ExtractedMetric;
    dsraMonths?: ExtractedMetric;
    ppaWaltYrs?: ExtractedMetric;
    debtTenorYrs?: ExtractedMetric;
    p90ProvenResourceMwe?: ExtractedMetric;
    drillingSuccessRatePct?: ExtractedMetric;
    productionWells?: ExtractedMetric;
    injectionWells?: ExtractedMetric;
    injectionToProductionRatio?: ExtractedMetric;
  };
  offtakers: GeothermalOfftakerRow[];
  formulaErrors: GeothermalCellRef[];
  staleCells: GeothermalCellRef[];
  warnings: string[];
}

function classifyGeothermalMetricRow(
  rawLabel: string,
  val: number,
  isPctFmt: boolean,
  isAlreadyPctPoints: boolean,
  inlineSuffixScaled: boolean,
  effectiveScale: number,
  ref: GeothermalCellRef,
  out: ParsedGeothermalSchedule["metrics"],
  rawUnit?: string,
): boolean {
  const lbl = cleanLabel(rawLabel);
  const low = lbl.toLowerCase();
  const unitLow = (rawUnit ?? "").toLowerCase();
  const rowScaleHint = detectRowScaleHint(lbl);
  const moneyScale = inlineSuffixScaled ? 1 : (rowScaleHint ?? effectiveScale);
  const moneyVal = val * moneyScale;
  const labelHasPct = /%|(?:\b(?:pct|percent)\b)/i.test(low);
  const isCovenantOrLimit = /\b(?:min(?:imum)?|max(?:imum)?|covenant|floor|ceiling|trigger|threshold|limit|cap(?!\s+rate\b)|requirement)\b|[<>]/i.test(low);

  const setIfEmpty = (key: keyof ParsedGeothermalSchedule["metrics"], v: number) => {
    if (out[key] === undefined) out[key] = { value: v, ref, rawLabel: lbl };
  };

  const toPerMwh = (v: number, uSrc: string, lblSrc: string): number => {
    const src = uSrc || lblSrc;
    if (/(?:¢|cents?|pence|(?<![a-z])p)\s*\/\s*kwh\b/i.test(src)) return v * 10;
    if (/\/\s*kwh\b/i.test(src)) return v * 1000;
    return v;
  };
  const isThermalRating = /\b[gmk]?wth\b/i.test(low) || /\b[gmk]?wth\b/i.test(unitLow);

  // 1. Thermodynamics, Baseload Yield & Drilling CapEx
  if (/(?:parasitic\s+(?:auxiliary\s+)?load|auxiliary\s+power\s+load|plant\s+parasitic)/i.test(low) && !isCovenantOrLimit && !/(?:cost|expense|penalty|bonus|reserve|amount|balance|\$|€|£|\bmwe?\b)/i.test(low)) {
    setIfEmpty("parasiticLoadPct", normalizePct(val, isPctFmt, isAlreadyPctPoints, 0.5, labelHasPct));
    return true;
  }
  if (!isThermalRating && /(?:p90\s+(?:proven\s+|confirmed\s+)?(?:geothermal\s+)?resource|proven\s+geothermal\s+resource(?:\s+capacity)?)/i.test(low) && !/(?:%|ratio|cost|capex|reserve|amount|balance|\$|€|£)/i.test(low)) {
    const unitSrc = unitLow || low;
    const mwe = /\bgwe?\b/i.test(unitSrc) ? val * 1000 : /\bkwe?\b/i.test(unitSrc) ? val / 1000 : val;
    setIfEmpty("p90ProvenResourceMwe", mwe);
    return true;
  }
  if (!isThermalRating && /(?:gross\s+(?:geothermal\s+|electric\s+|nameplate\s+|turbine\s+){0,2}capacity)/i.test(low) && !/(?:factor|%|cost|capex|\/|reserve|amount|balance|\$|€|£)/i.test(low)) {
    const unitSrc = unitLow || low;
    const mwe = /\bgwe?\b/i.test(unitSrc) ? val * 1000 : /\bkwe?\b/i.test(unitSrc) ? val / 1000 : val;
    setIfEmpty("grossCapacityMwe", mwe);
    return true;
  }
  if (!isThermalRating && /(?:net\s+(?:geothermal\s+|electric\s+|nameplate\s+|baseload\s+){0,2}capacity|nameplate\s+net\s+mwe)/i.test(low) && !/(?:factor|%|cost|capex|\/|reserve|amount|balance|\$|€|£)/i.test(low)) {
    const unitSrc = unitLow || low;
    const mwe = /\bgwe?\b/i.test(unitSrc) ? val * 1000 : /\bkwe?\b/i.test(unitSrc) ? val / 1000 : val;
    setIfEmpty("netCapacityMwe", mwe);
    return true;
  }
  if (/(?:(?:baseload\s+|geothermal\s+|plant\s+|net\s+){0,2}capacity\s+factor|geothermal\s+ncf)/i.test(low) && !isCovenantOrLimit && !/(?:cost|penalty|bonus|reserve|amount|\$|€|£)/i.test(low)) {
    setIfEmpty("capacityFactorPct", normalizePct(val, isPctFmt, isAlreadyPctPoints, 1.0, labelHasPct));
    return true;
  }
  if (/(?:annual\s+(?:net\s+)?(?:geothermal\s+|baseload\s+)?(?:generation|output|energy|production)|net\s+annual\s+generation)/i.test(low) && !/(?:revenue|cost|price|value|\$|€|£)/i.test(low)) {
    const unitSrc = unitLow || low;
    const gwh = /\btwh\b/i.test(unitSrc) ? val * 1000 : /\bmwh\b/i.test(unitSrc) ? val / 1000 : /\bkwh\b/i.test(unitSrc) ? val / 1e6 : val;
    setIfEmpty("annualNetGenGwh", gwh);
    return true;
  }
  if (/(?:(?:annual\s+)?(?:reservoir\s+|resource\s+)?(?:thermal|enthalpy|temperature)\s+decline(?:\s+rate)?)/i.test(low) && !isCovenantOrLimit && !/(?:penalty|cost|expense|loss|reserve|amount|balance|\$|€|£)/i.test(low)) {
    setIfEmpty("thermalDeclinePct", normalizePct(val, isPctFmt, isAlreadyPctPoints, 0.15, labelHasPct));
    return true;
  }
  // RT191-02 + RT191-05: Match "Unit Installed CapEx ($/kWe)", "Installed Geothermal CapEx ($/kWe)", "CapEx per kWe" while excluding "Unit CapEx Reserve ($M)"!
  if (
    /(?:(?:unit|installed|geothermal|egs|project)(?:\s+(?:unit|installed|geothermal|egs|project))?\s+capex\s*(?:\(\s*(?:(?:us|ca|au|nz|hk|s|c|a|r|mx|nt|cn)?[$€£¥₹₩]|usd|eur|gbp|cad|aud|nzd|chf|jpy|krw|cny|inr|sgd|hkd|brl|mxn|sek|nok|dkk|zar|twd|pln|aed|sar)?\s*\/\s*[km]we?\s*\)|(?:per|\/)\s*[km]we?)|capex\s*(?:per|\/)\s*[km]we?|unit\s+(?:installed\s+|geothermal\s+|egs\s+)?capex(?:\s*\(\s*[^)]*\/[km]we?\s*\))?)/i.test(low) &&
    !isCovenantOrLimit &&
    !/(?:reserve|shortfall|deficit|amount|balance|contingenc|\(\s*(?:[$€£¥₹₩]|usd|eur|gbp)?\s*(?:m|mm|mn|k|bn|b|millions?|thousands?)\s*\))/i.test(low)
  ) {
    const unitSrc = unitLow || low;
    const perKwe = /\/\s*mwe?\b|per\s+mwe?\b/i.test(unitSrc) ? val / 1000 : val;
    setIfEmpty("unitCapexPerKwe", perKwe);
    return true;
  }
  if (/(?:(?:wellfield\s+|subsurface\s+|egs\s+)?drilling\s+(?:&|and|\+)?\s*(?:stimulation\s+|completion\s+)?(?:capex|cost)|wellfield\s+capex)/i.test(low) && !/(?:per\s+|\/|kwe|mwe|%|success|rate|reserve)/i.test(low)) {
    setIfEmpty("drillingCapex", moneyVal);
    return true;
  }
  if (/(?:(?:surface\s+)?(?:power\s+)?plant\s+(?:&|and|\+)?\s*(?:gathering\s+|orc\s+)?(?:capex|cost)|surface\s+capex)/i.test(low) && !/(?:per\s+|\/|kwe|mwe|%)/i.test(low)) {
    setIfEmpty("surfacePlantCapex", moneyVal);
    return true;
  }
  if (/(?:total\s+(?:project\s+|geothermal\s+|installed\s+)?capex|total\s+project\s+(?:uses|cost))/i.test(low) && !/(?:per\s+|\/|kwe|mwe|%)/i.test(low)) {
    setIfEmpty("totalProjectCapex", moneyVal);
    return true;
  }

  // 2. 24/7 CFE PPA Revenue, §45Y PTC, O&M & CFADS
  if (/(?:(?:24\/7\s+cfe\s+|geothermal\s+|baseload\s+)?ppa\s+(?:strike(?:\s+price)?|price|tariff|rate))/i.test(low) && !isCovenantOrLimit && !/(?:escalat|indexation|growth|%|bps|revenue|amount|balance)/i.test(low)) {
    setIfEmpty("ppaStrikePerMwh", toPerMwh(val, unitLow, low));
    return true;
  }
  if (/(?:(?:ira\s+)?(?:§\s*45y|section\s+45y|clean\s+electricity)(?:\s+clean\s+electricity)?\s+(?:ptc(?:\s+rate)?|rate|credit)(?:\s*\(\s*(?:[$€£¥₹₩¢]|cents?|pence|[cp])?\s*\/\s*[mk]wh\s*\))?)/i.test(low) && !/(?:revenue|proceeds|amount|total\s+ptc|value|carryforward|discount|term|bonus|\(\s*(?:[$€£¥₹₩]|usd|eur|gbp)?\s*(?:m|mm|mn|k|bn|b|millions?|thousands?)\s*\))/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("ptcRatePerMwh", toPerMwh(val, unitLow, low));
    return true;
  }
  if (/(?:annual\s+(?:24\/7\s+cfe\s+|geothermal\s+|baseload\s+)?ppa\s+rev(?:enue)?|ppa\s+power\s+rev(?:enue)?)/i.test(low) && !/(?:%|growth|margin)/i.test(low)) {
    setIfEmpty("annualPpaRevenue", moneyVal);
    return true;
  }
  if (/(?:annual\s+(?:§\s*45y\s+|45y\s+)?ptc\s+(?:rev(?:enue)?|value|credits?)|§\s*45y\s+ptc\s+rev(?:enue)?)/i.test(low) && !/(?:%|rate|\/[mk]wh)/i.test(low)) {
    setIfEmpty("annualPtcRevenue", moneyVal);
    return true;
  }
  if (/(?:total\s+(?:annual\s+)?(?:project\s+|geothermal\s+)?rev(?:enue)?)/i.test(low) && !/(?:%|growth|margin)/i.test(low)) {
    setIfEmpty("totalAnnualRevenue", moneyVal);
    return true;
  }
  if (/(?:annual\s+(?:make[\s-]+up\s+well|makeup\s+well|wellfield\s+sustaining)\s+(?:reserve|capex|allowance)|make[\s-]+up\s+well\s+reserve)/i.test(low) && !/(?:%|bps|escalat)/i.test(low)) {
    setIfEmpty("annualMakeupWellReserve", moneyVal);
    return true;
  }
  if (/(?:annual\s+(?:(?:plant|geothermal|wellfield|surface)(?:\s*(?:&|and|\+|\/)\s*(?:plant|geothermal|wellfield|surface))?\s+)?(?:o&m|opex|operating\s+expense)|geothermal\s+o&m)/i.test(low) && !/(?:per\s+|\/|%|bps|escalat|indexation|growth)/i.test(low)) {
    setIfEmpty("annualOmExpense", moneyVal);
    return true;
  }
  if (/(?:(?:annual\s+|project\s+)?cfads|cash\s+flow\s+available\s+for\s+debt\s+service)/i.test(low) && !/(?:%|margin|dscr|shortfall|deficit|cushion|headroom)/i.test(low)) {
    setIfEmpty("projectCfads", moneyVal);
    return true;
  }

  // 3. Capital Stack, DSCR, LLCR, DSRA & PPA WALT
  if (/(?:(?:project\s+)?(?:leverage|debt[\s-]+to[\s-]+capex|loan[\s-]+to[\s-]+cost|\bltc\b)(?:\s+ratio)?)/i.test(low) && !isCovenantOrLimit && !/(?:\$|€|£|usd|amount|balance|cushion|headroom|shortfall)/i.test(low)) {
    setIfEmpty("leverageLtcPct", normalizePct(val, isPctFmt, isAlreadyPctPoints, 1.0, labelHasPct));
    return true;
  }
  if (/(?:senior\s+(?:(?:project|geothermal|term|doe\s+lpo)\s+){0,2}(?:debt|loan|facility)|doe\s+lpo\s+(?:loan|debt))/i.test(low) && !/(?:%|rate|service|dscr|tenor|maturity|spread|interest)/i.test(low)) {
    setIfEmpty("seniorProjectDebt", moneyVal);
    return true;
  }
  if (/(?:(?:tax\s+equity(?:\s*(?:\/|&|and)\s*(?:§\s*45y|§\s*48e|45y|48e|itc|ptc))?|§\s*48e\s+itc|§\s*6418\s+itc|itc\s+transfer)\s+(?:proceeds|funding|contribution|equity))/i.test(low) && !/(?:%|rate)/i.test(low)) {
    setIfEmpty("taxEquityOrItcProceeds", moneyVal);
    return true;
  }
  if (/(?:sponsor\s+(?:cash\s+)?equity|developer\s+equity)/i.test(low) && !/(?:%|irr|return|tax\s+equity)/i.test(low)) {
    setIfEmpty("sponsorEquity", moneyVal);
    return true;
  }
  if (/(?:total\s+(?:funding\s+|capital\s+|construction\s+)?sources)/i.test(low) && !/%/i.test(low)) {
    setIfEmpty("totalFundingSources", moneyVal);
    return true;
  }
  if (/(?:annual\s+(?:senior\s+|project\s+)?debt\s+service|scheduled\s+debt\s+service)/i.test(low) && !/(?:coverage|dscr|ratio|reserve)/i.test(low)) {
    setIfEmpty("annualDebtService", moneyVal);
    return true;
  }
  if (/(?:(?:project\s+|geothermal\s+|baseload\s+|min(?:imum)?\s+)?dscr|debt\s+service\s+coverage(?:\s+ratio)?)/i.test(low) && !isCovenantOrLimit && !/(?:shortfall|deficit|cure|cushion|headroom|reserve|amount|balance|\$|€|£)/i.test(low)) {
    setIfEmpty("projectDscr", val);
    return true;
  }
  if (/(?:\bllcr\b|loan[\s-]+life\s+coverage(?:\s+ratio)?)/i.test(low) && !isCovenantOrLimit && !/(?:shortfall|deficit|cure|cushion|headroom|reserve|amount|balance|\$|€|£)/i.test(low)) {
    setIfEmpty("llcr", val);
    return true;
  }
  if (/(?:(?:dsra|debt\s+service\s+reserve)\s+(?:runway|months?))/i.test(low) && !isCovenantOrLimit && !/(?:\$|€|£|usd|balance|amount|ratio|%|shortfall|cure|deficit)/i.test(low)) {
    const mos = unitLow.startsWith("yr") || unitLow.startsWith("year") || (!unitLow && /\byrs?\b|\byears?\b/i.test(low)) ? val * 12 : val;
    setIfEmpty("dsraMonths", mos);
    return true;
  }
  if (/(?:(?:dsra|debt\s+service\s+reserve)(?:\s+account)?(?:\s+balance|\s+amount)?)/i.test(low) && !/(?:months?|mos?|runway|%|ratio|coverage)/i.test(low)) {
    setIfEmpty("dsraBalance", moneyVal);
    return true;
  }
  if (/(?:(?:ppa|offtake)\s+(?:remaining\s+)?(?:term|tenor|walt)|(?:wa|weighted[\s-]+(?:average|avg\.?))\s+ppa\s+(?:term|tenor))/i.test(low) && !isCovenantOrLimit) {
    const yrs = unitLow.startsWith("mo") || (!unitLow && /\bmos?\b|\bmonths?\b/i.test(low)) ? val / 12 : val;
    setIfEmpty("ppaWaltYrs", yrs);
    return true;
  }
  if (/(?:(?:senior\s+)?debt\s+(?:term|tenor|maturity))/i.test(low) && !isCovenantOrLimit) {
    const yrs = unitLow.startsWith("mo") || (!unitLow && /\bmos?\b|\bmonths?\b/i.test(low)) ? val / 12 : val;
    setIfEmpty("debtTenorYrs", yrs);
    return true;
  }

  // 4. Subsurface Wellfield & Drilling Success
  if (/(?:(?:wellfield\s+)?drilling\s+success(?:\s+rate)?|well\s+completion\s+success(?:\s+rate)?)/i.test(low) && !isCovenantOrLimit && !/(?:bonus|cost|fee|penalty|reserve|amount|balance|\$|€|£)/i.test(low)) {
    setIfEmpty("drillingSuccessRatePct", normalizePct(val, isPctFmt, isAlreadyPctPoints, 1.0, labelHasPct));
    return true;
  }
  if (/(?:injection[\s-]+to[\s-]+production(?:\s+well)?\s+ratio|injector[\s-]+to[\s-]+producer\s+ratio)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("injectionToProductionRatio", val);
    return true;
  }
  if (/(?:(?:active\s+|number\s+of\s+)?production\s+wells?(?:\s+count)?|producer\s+wells?)/i.test(low) && !/(?:cost|capex|ratio|\/)/i.test(low)) {
    setIfEmpty("productionWells", val);
    return true;
  }
  if (/(?:(?:active\s+|number\s+of\s+)?(?:re[\s-]*)?injection\s+wells?(?:\s+count)?|injector\s+wells?)/i.test(low) && !/(?:cost|capex|ratio|\/)/i.test(low)) {
    setIfEmpty("injectionWells", val);
    return true;
  }

  return false;
}

function colNumToLetter(col: number): string {
  let n = col;
  let s = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function parseGeothermalWorkbook(wb: XlsxWorkbookModel, opts: GeothermalAuditOptions): ParsedGeothermalSchedule {
  const warnings: string[] = [];
  const formulaErrors: GeothermalCellRef[] = [];
  const staleCells: GeothermalCellRef[] = [];
  const metrics: ParsedGeothermalSchedule["metrics"] = {};
  const offtakers: GeothermalOfftakerRow[] = [];

  const corpusParts: string[] = [wb.fileName];
  const sheetFormulaErrors = new Map<string, GeothermalCellRef[]>();
  const sheetStaleCells = new Map<string, GeothermalCellRef[]>();
  const relevantSheets = new Set<string>();
  for (const sheet of wb.sheets) {
    if (sheet.hidden) continue;
    corpusParts.push(sheet.name);
    const sParts: string[] = [sheet.name];
    for (const cell of sheet.cells.values()) {
      if (
        cell.rawType === "error" ||
        cell.staleCheckStatus === "EVAL_ERROR" ||
        (typeof cell.evaluatedValue === "string" && /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|NULL!|CALC!|SPILL!)$/i.test(cell.evaluatedValue)) ||
        (typeof cell.cachedValue === "string" && /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|NULL!|CALC!|SPILL!)$/i.test(cell.cachedValue))
      ) {
        const arr = sheetFormulaErrors.get(sheet.name) ?? [];
        arr.push({ sheet: sheet.name, address: cell.address });
        sheetFormulaErrors.set(sheet.name, arr);
      } else if (cell.staleCheckStatus === "STALE_CACHE") {
        const arr = sheetStaleCells.get(sheet.name) ?? [];
        arr.push({ sheet: sheet.name, address: cell.address });
        sheetStaleCells.set(sheet.name, arr);
      }
      const v = cell.evaluatedValue ?? cell.cachedValue;
      if (typeof v === "string" && v.trim()) {
        corpusParts.push(v.trim());
        sParts.push(v.trim());
      }
    }
    if (/(?:geothermal|enhanced\s+geothermal|\begs\b|wellfield|offtaker|24\/?7\s*cfe|24x7\s*cfe|ppa)/i.test(sParts.join(" "))) {
      relevantSheets.add(sheet.name);
    }
  }
  const corpus = corpusParts.join(" | ");
  const hasAnchor = hasGeothermalAnchor(corpus);
  const currency = (opts.currency && VALID_CURRENCIES.has(opts.currency.toUpperCase())
    ? opts.currency.toUpperCase()
    : detectCurrencyFromText(corpus)) ?? "USD";

  let periodLabel = "Current Project Close";
  const periodMatch = corpus.match(/\b((?:Q[1-4]\s*20\d{2})|(?:FY\s*20\d{2})|(?:20\d{2}[-/]\d{2}[-/]\d{2}))\b/i);
  if (periodMatch) periodLabel = periodMatch[1]!;

  let capturedPrimaryOfftakers = false;

  for (const sheet of wb.sheets) {
    if (sheet.hidden) continue;
    const isBannerLikeRow = (rCells: XlsxCellModel[]) =>
      rCells.length > 0 &&
      rCells.some((c) => typeof (c.evaluatedValue ?? c.cachedValue) === "string") &&
      rCells.every((c) => {
        const v = c.evaluatedValue ?? c.cachedValue;
        return typeof v === "string" || (typeof v === "number" && Number.isInteger(v) && v >= 1990 && v <= 2100);
      });

    let sheetScale = 1;
    const topTexts: string[] = [sheet.name];
    for (let r = 1; r <= Math.min(5, sheet.rowCount); r++) {
      const rCells: XlsxCellModel[] = [];
      for (let c = 1; c <= Math.min(10, sheet.colCount); c++) {
        const cell = sheet.cells.get(`${colNumToLetter(c)}${r}`);
        if (cell && cell.rawType !== "empty") rCells.push(cell);
      }
      if (isBannerLikeRow(rCells)) {
        for (const c of rCells) {
          const v = c.evaluatedValue ?? c.cachedValue;
          if (typeof v === "string") topTexts.push(v);
        }
      }
    }
    const detectedTopScale = detectBannerScaleFromText(topTexts.join(" "));
    if (detectedTopScale !== undefined) sheetScale = detectedTopScale;

    type OfftakerColMap = { name: number; rating?: number; mw?: number; mwUnitScale?: number; strike?: number; strikeUnitMode?: "mwh" | "kwh" | "cents_kwh"; share?: number };
    let currentSectionScale = sheetScale;
    let inOfftakerTable = false;
    let oCols: OfftakerColMap | null = null;
    const sheetOfftakers: GeothermalOfftakerRow[] = [];

    for (let r = 1; r <= sheet.rowCount; r++) {
      const rowCells: XlsxCellModel[] = [];
      for (let c = 1; c <= sheet.colCount; c++) {
        const cell = sheet.cells.get(`${colNumToLetter(c)}${r}`);
        if (cell && cell.rawType !== "empty") rowCells.push(cell);
      }
      if (rowCells.length === 0) {
        if (inOfftakerTable) {
          inOfftakerTable = false;
          oCols = null;
        }
        continue;
      }
      const rowText = rowCells.map((c) => { const v = c.evaluatedValue ?? c.cachedValue; return typeof v === "string" ? v : ""; }).join(" ").trim();
      const allTextRow = rowCells.every((c) => typeof (c.evaluatedValue ?? c.cachedValue) === "string");

      if (isBannerLikeRow(rowCells)) {
        const secScale = detectBannerScaleFromText(rowText);
        if (secScale !== undefined) currentSectionScale = secScale;
      }

      // RT191-04: Require distinct name-header cell AND at least one distinct column-header cell (not a 2-col KPI row like ["Offtaker Credit Rating", "AA+"])!
      let candidateCols: OfftakerColMap | null = null;
      if (allTextRow && rowCells.length >= 2 && !/\b(?:limit|cap|covenant|max(?:imum)?|min(?:imum)?)\b/i.test(rowText)) {
        let nameCol: number | undefined;
        let ratingCol: number | undefined;
        let mwCol: number | undefined;
        let mwUnitScale = 1;
        let strikeCol: number | undefined;
        let strikeUnitMode: "mwh" | "kwh" | "cents_kwh" = "mwh";
        let shareCol: number | undefined;
        for (const c of rowCells) {
          const txt = cleanLabel(String(c.evaluatedValue ?? c.cachedValue ?? "")).toLowerCase();
          if (/(?:offtaker|ppa\s+buyer|buyer|counterparty|customer|utility)/i.test(txt) && !/(?:rating|share|%|mw|kw|gw|capacity|strike|price|\bgroup\b)/i.test(txt)) {
            if (nameCol === undefined) nameCol = c.col;
          } else if (/^(?:credit\s+)?rating$|(?:credit\s+rating|s&p|moody|fitch)/i.test(txt) && !/offtaker/i.test(txt)) {
            if (ratingCol === undefined) ratingCol = c.col;
          } else if (/(?:strike|price|tariff|\/[mk]wh)/i.test(txt)) {
            if (strikeCol === undefined) {
              strikeCol = c.col;
              if (/(?:¢|cents?|pence|(?<![a-z])p)\s*\/\s*kwh\b/i.test(txt)) strikeUnitMode = "cents_kwh";
              else if (/\/\s*kwh\b/i.test(txt)) strikeUnitMode = "kwh";
            }
          } else if (/(?:\b(?:mw|mwe|kw|kwe|gw|gwe)\b|capacity|volume|allocation)/i.test(txt) && !/%|share|price|strike/i.test(txt)) {
            if (mwCol === undefined) {
              mwCol = c.col;
              if (/\bgwe?\b/i.test(txt)) mwUnitScale = 1000;
              else if (/\bkwe?\b/i.test(txt)) mwUnitScale = 0.001;
            }
          } else if (/(?:share|mix|%|pct|weight)/i.test(txt) && !/price|strike/i.test(txt)) {
            if (shareCol === undefined) shareCol = c.col;
          }
        }
        const dataCols = [ratingCol, mwCol, strikeCol, shareCol].filter((x) => x !== undefined).length;
        if (nameCol !== undefined && dataCols >= 1) {
          candidateCols = { name: nameCol, rating: ratingCol, mw: mwCol, mwUnitScale, strike: strikeCol, strikeUnitMode, share: shareCol };
        }
      }

      if (candidateCols) {
        if (sheetOfftakers.length > 0 || capturedPrimaryOfftakers) {
          inOfftakerTable = false;
          oCols = null;
          warnings.push(`Ignored secondary geothermal offtaker schedule on sheet "${sheet.name}" (row ${r}) to avoid double-counting.`);
          continue;
        }
        inOfftakerTable = true;
        oCols = candidateCols;
        continue;
      }

      if (inOfftakerTable && oCols) {
        const nameCell = sheet.cells.get(`${colNumToLetter(oCols.name)}${r}`);
        const nameStr = cleanLabel(String(nameCell?.evaluatedValue ?? nameCell?.cachedValue ?? ""));
        const isTotalRow =
          !nameStr ||
          /^(?:(?:portfolio|project|ppa|combined|grand)\s+)?(?:totals?|subtotals?|sum)\b(?:\s*[:/]|\s*$|\s+(?:ppa|offtakers?|contracted|mw|capacity|all)\b)|^(?:all\s+offtakers|aggregate|weighted\s+(?:average|avg\.?))\b/i.test(nameStr);
        if (isTotalRow) {
          inOfftakerTable = false;
          oCols = null;
          continue;
        }
        const refs: GeothermalCellRef[] = [];
        if (nameCell) refs.push({ sheet: sheet.name, address: nameCell.address, label: nameStr });
        let creditRating: string | undefined;
        let contractedMw: number | undefined;
        let ppaStrikePerMwh: number | undefined;
        let sharePct: number | undefined;

        if (oCols.rating !== undefined) {
          const rc = sheet.cells.get(`${colNumToLetter(oCols.rating)}${r}`);
          const rv = cleanLabel(String(rc?.evaluatedValue ?? rc?.cachedValue ?? ""));
          if (rv) creditRating = rv;
        }
        if (oCols.mw !== undefined) {
          const mc = sheet.cells.get(`${colNumToLetter(oCols.mw)}${r}`);
          if (mc) {
            const p = parseCellNumeric(mc);
            if (p) {
              const cellUnit = p.rawUnit ?? "";
              const mult = /\bgwe?\b/i.test(cellUnit) ? 1000 : /\bkwe?\b/i.test(cellUnit) ? 0.001 : /\bmwe?\b/i.test(cellUnit) ? 1 : (oCols.mwUnitScale ?? 1);
              contractedMw = p.value * mult;
              refs.push({ sheet: sheet.name, address: mc.address, label: `${nameStr} MW` });
            }
          }
        }
        if (oCols.strike !== undefined) {
          const sc = sheet.cells.get(`${colNumToLetter(oCols.strike)}${r}`);
          if (sc) {
            const p = parseCellNumeric(sc);
            if (p) {
              const u = p.rawUnit ?? "";
              ppaStrikePerMwh =
                /(?:¢|cents?|pence|(?<![a-z])p)\s*\/\s*kwh\b/i.test(u)
                  ? p.value * 10
                  : /\/\s*kwh\b/i.test(u)
                    ? p.value * 1000
                    : oCols.strikeUnitMode === "cents_kwh"
                      ? p.value * 10
                      : oCols.strikeUnitMode === "kwh"
                        ? p.value * 1000
                        : p.value;
            }
          }
        }
        if (oCols.share !== undefined) {
          const shc = sheet.cells.get(`${colNumToLetter(oCols.share)}${r}`);
          if (shc) {
            const p = parseCellNumeric(shc);
            if (p) {
              sharePct = normalizePct(p.value, p.isPercentFmt, p.isAlreadyPctPoints);
              refs.push({ sheet: sheet.name, address: shc.address, label: `${nameStr} Share` });
            }
          }
        }
        if (contractedMw !== undefined || sharePct !== undefined) {
          sheetOfftakers.push({
            offtaker: nameStr,
            offtakerGroup: normalizeOfftakerGroup(nameStr) || nameStr.toLowerCase(),
            creditRating,
            isInvestmentGrade: isInvestmentGradeRating(creditRating),
            contractedMw,
            ppaStrikePerMwh,
            sharePct,
            refs,
          });
        }
        continue;
      }

      const firstTextCell = rowCells.find((c) => typeof (c.evaluatedValue ?? c.cachedValue) === "string" && cleanLabel(String(c.evaluatedValue ?? c.cachedValue)).length > 0);
      if (!firstTextCell) continue;
      const label = cleanLabel(String(firstTextCell.evaluatedValue ?? firstTextCell.cachedValue));
      const numCell = rowCells.find((c) => c.col > firstTextCell.col && parseCellNumeric(c) !== undefined);
      if (!numCell) continue;
      const parsed = parseCellNumeric(numCell);
      if (!parsed) continue;
      const colHeader = sheet.headersByCol.get(numCell.col) ?? "";
      const colHeaderScale = detectRowScaleHint(colHeader) ?? detectBannerScaleFromText(colHeader);
      const effectiveScale = colHeaderScale ?? currentSectionScale;
      classifyGeothermalMetricRow(
        label,
        parsed.value,
        parsed.isPercentFmt,
        parsed.isAlreadyPctPoints,
        parsed.inlineSuffixScaled,
        effectiveScale,
        { sheet: sheet.name, address: numCell.address, label },
        metrics,
        parsed.rawUnit,
      );
    }

    if (sheetOfftakers.length > 0) {
      if (!capturedPrimaryOfftakers) {
        offtakers.push(...sheetOfftakers);
        capturedPrimaryOfftakers = true;
      } else {
        warnings.push(`Ignored secondary geothermal offtaker schedule on sheet "${sheet.name}" (${sheetOfftakers.length} rows) to avoid double-counting.`);
      }
    }
  }

  // RT191-14: Scope GEOT-ERR formula/stale gates to geothermal-relevant or referenced sheets; unrelated sheets emit a non-blocking warning!
  for (const mVal of Object.values(metrics)) {
    if (mVal?.ref?.sheet) relevantSheets.add(mVal.ref.sheet);
  }
  for (const o of offtakers) {
    for (const ref of o.refs) relevantSheets.add(ref.sheet);
  }
  let unrelatedErrCount = 0;
  for (const [sName, errs] of sheetFormulaErrors.entries()) {
    if (relevantSheets.size === 0 || relevantSheets.has(sName)) formulaErrors.push(...errs);
    else unrelatedErrCount += errs.length;
  }
  for (const [sName, stales] of sheetStaleCells.entries()) {
    if (relevantSheets.size === 0 || relevantSheets.has(sName)) staleCells.push(...stales);
  }
  if (unrelatedErrCount > 0) {
    warnings.push(`${unrelatedErrCount} formula error cell${unrelatedErrCount === 1 ? "" : "s"} detected on unrelated non-geothermal sheet(s) (excluded from Geothermal Integrity Gate).`);
  }

  return { currency, periodLabel, hasAnchor, metrics, offtakers, formulaErrors, staleCells, warnings };
}

function parseGeothermalPdf(pdf: PdfExtractionResult, opts: GeothermalAuditOptions): ParsedGeothermalSchedule {
  const warnings: string[] = [];
  const metrics: ParsedGeothermalSchedule["metrics"] = {};
  const offtakers: GeothermalOfftakerRow[] = [];

  const corpusParts: string[] = [pdf.fileName];
  for (const t of pdf.tables) {
    corpusParts.push(t.title, t.bannerText ?? "", ...t.headers);
    for (const r of t.rows) corpusParts.push(r.label);
  }
  for (const c of pdf.narrativeClaims) corpusParts.push(c.label, c.contextSnippet);
  const corpus = corpusParts.join(" | ");
  const hasAnchor = hasGeothermalAnchor(corpus);
  const currency = (opts.currency && VALID_CURRENCIES.has(opts.currency.toUpperCase())
    ? opts.currency.toUpperCase()
    : detectCurrencyFromText(corpus)) ?? "USD";

  let periodLabel = "Current Project Close";
  const periodMatch = corpus.match(/\b((?:Q[1-4]\s*20\d{2})|(?:FY\s*20\d{2})|(?:20\d{2}[-/]\d{2}[-/]\d{2}))\b/i);
  if (periodMatch) periodLabel = periodMatch[1]!;

  // RT191-02 + RT191-06: Cover Unit Installed CapEx ($/kWe), IRA §45Y Clean Electricity PTC ($/MWh), ¢/kWh & exclude monetary cost/penalty/shortfall/capex rows from stripping!
  const isNonBannerRow = (l: string) => {
    const lowL = l.toLowerCase();
    if (/\(\s*(?:(?:us|ca|au|nz|hk|s|c|a|r|mx|nt|cn)?[$€£¥₹₩]|usd|eur|gbp|cad|aud|nzd|chf|jpy|krw|cny|inr|sgd|hkd)?\s*(?:m|mm|mn|k|bn|b|millions?|thousands?|billions?)\s*\)/i.test(lowL)) {
      return false;
    }
    if (/(?:cost|expense|penalty|bonus|shortfall|deficit|cure|cushion|headroom|reserve|amount|balance|revenue|proceeds|value)\b/i.test(lowL) && !/\/\s*(?:[km]we?|[mk]wh)\b/i.test(lowL)) {
      return false;
    }
    return /(?:parasitic|capacity\s*\(\s*[gmk]?we?|gross\s+(?:geothermal\s+|electric\s+)?capacity|net\s+(?:geothermal\s+|electric\s+)?capacity|p90\s+(?:proven\s+)?(?:geothermal\s+)?resource|capacity\s+factor|annual\s+(?:net\s+)?(?:geothermal\s+)?(?:generation|output|energy)|gwh|twh|thermal\s+decline|enthalpy\s+decline|(?:(?:unit|installed|geothermal|egs|project)(?:\s+(?:unit|installed|geothermal|egs|project))?\s+)?capex\s*(?:\([^)]*\/\s*[km]we?\s*\)|(?:per|\/)\s*[km]we?)|ppa\s+(?:strike|price|rate|tariff)|(?:§\s*45y|section\s+45y|45y)[^|]*(?:ptc|credit|rate)|\/\s*(?:mwh|kwh|kwe|mwe)\b|leverage|\bltc\b|dscr|llcr|loan[\s-]+life\s+coverage|dsra\s+(?:runway|months?)|walt|ppa\s+(?:remaining\s+)?(?:term|tenor)|debt\s+(?:term|tenor|maturity)|drilling\s+success|injection[\s-]+to[\s-]+production|^(?:(?:active|number\s+of)\s+)?(?:production|injection|re[\s-]*injection)\s+wells?(?:\s+count)?$)/i.test(lowL);
  };

  const extractPdfRating = (lbl: string): string | undefined => {
    const ratingTok = "(?:AAA|AA[+-]?|A[+-]?|BBB[+-]?|BB[+-]?|B[+-]?|CCC[+-]?|CC|C|D|Aaa|Aa[1-3]|A[1-3]|Baa[1-3]|Ba[1-3]|B[1-3]|Caa[1-3]?|Ca|NR|Unrated)";
    const paren = lbl.match(new RegExp(`\\(\\s*(${ratingTok}(?:\\s*[/,]\\s*${ratingTok})*)\\s*\\)`));
    if (paren) return paren[1];
    const trail = lbl.match(new RegExp(`(?:[-–—|:]\\s*)(${ratingTok}(?:\\s*[/,]\\s*${ratingTok})*)\\s*$`));
    if (trail) return trail[1];
    // RT191-12: Negative lookahead prevents "A-1 Power Corp" -> "A-" or "B-2B Energy" -> "B-" hijacks!
    const multi = lbl.match(/\b(AAA|AA[+-]?|A[+-]|BBB[+-]?|BB[+-]?|B[+-]|CCC[+-]?|Aaa|Aa[1-3]|A[1-3]|Baa[1-3]|Ba[1-3]|B[1-3]|Caa[1-3]?|NR|Unrated)(?![0-9A-Za-z])/);
    return multi?.[1];
  };

  let capturedPrimaryPdfOfftakers = false;

  for (const table of pdf.tables) {
    const headerStr = `${table.title} ${table.bannerText ?? ""} ${table.headers.join(" ")}`;
    const explicitBanner = table.bannerScale !== undefined ? Number(table.bannerScale) : (detectBannerScaleFromText(headerStr) ?? 1);
    const isOfftakerTable =
      /(?:offtaker|ppa\s+buyer|counterparty|customer|utility)/i.test(headerStr) &&
      /(?:mw|capacity|strike|price|share|%|rating)/i.test(headerStr);

    if (isOfftakerTable) {
      const headersLow = table.headers.map((h) => h.toLowerCase());
      const numericHeaders = headersLow.filter(
        (h) => !/(?:offtaker|buyer|counterparty|customer|utility|name|rating|s&p|moody|fitch|\bgroup\b)/i.test(h) || /(?:mw|capacity|strike|price|share|%)/i.test(h),
      );
      const mwIdx = numericHeaders.findIndex((h) => /(?:\b(?:mw|mwe|kw|kwe|gw|gwe)\b|capacity|volume|allocation)/i.test(h) && !/%|share|price/i.test(h));
      const mwHdrScale = mwIdx >= 0 && /\bgwe?\b/i.test(numericHeaders[mwIdx]!) ? 1000 : mwIdx >= 0 && /\bkwe?\b/i.test(numericHeaders[mwIdx]!) ? 0.001 : 1;
      const strikeIdx = numericHeaders.findIndex((h) => /(?:strike|price|tariff|\/[mk]wh)/i.test(h));
      const strikeHdrScale = strikeIdx >= 0 && /(?:¢|cents?|pence|(?<![a-z])p)\s*\/\s*kwh\b/i.test(numericHeaders[strikeIdx]!) ? 10 : strikeIdx >= 0 && /\/\s*kwh\b/i.test(numericHeaders[strikeIdx]!) ? 1000 : 1;
      const shareIdx = numericHeaders.findIndex((h) => /(?:share|mix|%|pct|weight)/i.test(h) && !/price|strike/i.test(h));
      const tableOfftakers: GeothermalOfftakerRow[] = [];

      for (const row of table.rows) {
        const lbl = cleanLabel(row.label);
        const isTotalRow =
          !lbl ||
          /^(?:(?:portfolio|project|ppa|combined|grand)\s+)?(?:totals?|subtotals?|sum)\b(?:\s*[:/]|\s*$|\s+(?:ppa|offtakers?|contracted|mw|capacity|all)\b)|^(?:all\s+offtakers|aggregate|weighted\s+(?:average|avg\.?))\b/i.test(lbl);
        if (isTotalRow) continue;
        const pickCell = (headerRe: RegExp, excludeRe: RegExp | null, fallbackIdx: number) => {
          const byHeader = row.cells.find((x) => {
            const ch = (x.colHeader ?? "").toLowerCase();
            return ch.length > 0 && headerRe.test(ch) && (!excludeRe || !excludeRe.test(ch));
          });
          if (byHeader) return byHeader;
          if (fallbackIdx < 0) return undefined;
          return row.cells.find((x) => x.colIndex === fallbackIdx) ?? row.cells[fallbackIdx];
        };
        const parsePdfCell = (c: typeof row.cells[number] | undefined) => {
          if (!c || c.parsed.isZeroDash) return undefined;
          let val = Number(c.parsed.valueMicro) / 1e6;
          const hasInline = c.scaleSource === "suffix" && c.parsed.scaleMultiplier > 1n;
          if (!hasInline && c.scaleSource === "banner" && c.appliedScale > 1n) val = val / Number(c.appliedScale);
          return { val, isAlreadyPct: c.parsed.isPercent, rawText: c.rawText };
        };
        const mw = parsePdfCell(pickCell(/(?:\b(?:mw|mwe|kw|kwe|gw|gwe)\b|capacity|volume|allocation)/i, /%|share|price/i, mwIdx));
        const st = parsePdfCell(pickCell(/(?:strike|price|tariff|\/[mk]wh)/i, null, strikeIdx));
        const sh = parsePdfCell(pickCell(/(?:share|mix|%|pct|weight)/i, /price|strike/i, shareIdx));
        if (mw) {
          const u = extractGeotUnit(mw.rawText) ?? "";
          mw.val *= /\bgwe?\b/i.test(u) ? 1000 : /\bkwe?\b/i.test(u) ? 0.001 : /\bmwe?\b/i.test(u) ? 1 : mwHdrScale;
        }
        if (st) {
          const u = extractGeotUnit(st.rawText) ?? "";
          st.val *= /(?:¢|cents?|pence|(?<![a-z])p)\s*\/\s*kwh\b/i.test(u) ? 10 : /\/\s*kwh\b/i.test(u) ? 1000 : strikeHdrScale;
        }
        const creditRating = extractPdfRating(lbl);
        if (mw !== undefined || sh !== undefined) {
          tableOfftakers.push({
            offtaker: lbl,
            offtakerGroup: normalizeOfftakerGroup(lbl) || lbl.toLowerCase(),
            creditRating,
            isInvestmentGrade: isInvestmentGradeRating(creditRating),
            contractedMw: mw?.val,
            ppaStrikePerMwh: st?.val,
            sharePct: sh ? normalizePct(sh.val, false, sh.isAlreadyPct) : undefined,
            refs: [{ sheet: `PDF p.${table.page}`, address: `R${row.rowIndex}`, label: lbl }],
          });
        }
      }
      if (tableOfftakers.length > 0) {
        if (!capturedPrimaryPdfOfftakers) {
          offtakers.push(...tableOfftakers);
          capturedPrimaryPdfOfftakers = true;
        } else {
          warnings.push(`Ignored secondary PDF geothermal offtaker table on page ${table.page} (${tableOfftakers.length} rows) to avoid double-counting.`);
        }
      }
      continue;
    }

    for (const row of table.rows) {
      const lbl = cleanLabel(row.label);
      if (!lbl || row.cells.length === 0) continue;
      const cell = row.cells.find((c) => !c.parsed.isZeroDash);
      if (!cell) continue;
      let val = Number(cell.parsed.valueMicro) / 1e6;
      const hasInline = cell.scaleSource === "suffix" && cell.parsed.scaleMultiplier > 1n;
      const nonBanner = isNonBannerRow(lbl);
      const rowHint = detectRowScaleHint(lbl);
      const shouldUndo = !hasInline && cell.scaleSource === "banner" && cell.appliedScale > 1n && (nonBanner || rowHint !== undefined);
      if (shouldUndo) val = val / Number(cell.appliedScale);
      const alreadyScaled = !nonBanner && !shouldUndo && (cell.parsed.scaleMultiplier > 1n || cell.appliedScale > 1n);
      classifyGeothermalMetricRow(
        lbl,
        val,
        false,
        cell.parsed.isPercent,
        alreadyScaled,
        alreadyScaled ? 1 : explicitBanner,
        { sheet: `PDF p.${table.page}`, address: `R${row.rowIndex}`, label: lbl },
        metrics,
        extractGeotUnit(cell.rawText),
      );
    }
  }

  return { currency, periodLabel, hasAnchor, metrics, offtakers, formulaErrors: [], staleCells: [], warnings };
}

export function auditGeothermalEgs(
  source: XlsxWorkbookModel | PdfExtractionResult,
  opts: GeothermalAuditOptions = {},
): GeothermalAuditReport {
  const isPdf = "tables" in source;
  const parsed = isPdf ? parseGeothermalPdf(source, opts) : parseGeothermalWorkbook(source, opts);
  const ccy = parsed.currency;
  const isBenchmarkCcy = ccy === "USD" || ccy === "EUR" || ccy === "GBP";
  const checks: GeothermalCheck[] = [];
  const warnings = [...parsed.warnings];

  const maxParasiticLoadPct = opts.maxParasiticLoadPct ?? 18.0;
  const minCapacityFactorPct = opts.minCapacityFactorPct ?? 88.0;
  const maxThermalDeclinePct = opts.maxThermalDeclinePct ?? 2.5;
  const maxCapexPerKwe = opts.maxCapexPerKwe ?? (isBenchmarkCcy ? 6500 : undefined);
  const maxLeverageLtcPct = opts.maxLeverageLtcPct ?? 75.0;
  const minDscr = opts.minDscr ?? 1.35;
  const minLlcr = opts.minLlcr ?? 1.45;
  const minDsraMos = opts.minDsraMos ?? 6.0;
  const minPpaWaltYrs = opts.minPpaWaltYrs ?? 12.0;
  const minDrillSuccessPct = opts.minDrillSuccessPct ?? 75.0;
  const minIgOfftakerPct = opts.minIgOfftakerPct ?? 80.0;
  const maxSingleOfftakerPct = opts.maxSingleOfftakerPct ?? 60.0;
  const materiality = opts.materiality !== undefined ? opts.materiality : 10_000;
  const tol = (base: number) =>
    materiality === 0 ? Math.max(1e-6, Math.abs(base) * 1e-12) : Math.max(materiality, Math.abs(base) * 1e-6);

  const m = parsed.metrics;
  const extractedCount = Object.values(m).filter((x) => x !== undefined).length;
  if (!parsed.hasAnchor || (extractedCount < 3 && parsed.offtakers.length === 0 && parsed.formulaErrors.length === 0)) {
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
      metrics: { geothermalScore: 0, geothermalGrade: "F" },
      offtakers: [],
      checks: [],
      warnings: ["No institutional Geothermal, Enhanced-Geothermal (EGS) or District-Heating Baseload Project-Finance schedule detected."],
      summary: "INCOMPLETE — Source does not contain a Geothermal / EGS Baseload Project-Finance schedule.",
    };
  }

  // ── GEOT-ERR: Fail-Closed Formula Error & Stale Cache Gate ──
  if (parsed.formulaErrors.length > 0 || parsed.staleCells.length > 0) {
    const errCount = parsed.formulaErrors.length;
    const staleCount = parsed.staleCells.length;
    checks.push({
      id: "GEOT-ERR",
      category: "Formula & Integrity Gate",
      title: "Fail-Closed Formula Error & Stale Cache Integrity Gate",
      status: errCount > 0 ? "FAIL" : "WATCH",
      expected: "0 formula errors, 0 stale cached cells",
      actual: `${errCount} formula error(s), ${staleCount} stale cell(s)`,
      detail:
        errCount > 0
          ? `Detected ${errCount} Excel formula error cell(s) (${parsed.formulaErrors.slice(0, 4).map((r) => `${r.sheet}!${r.address}`).join(", ")}) — Geothermal EGS project-finance audit fails closed.`
          : `Detected ${staleCount} stale cached formula cell(s).`,
      refs: [...parsed.formulaErrors, ...parsed.staleCells].slice(0, 6),
    });
  }

  // ── GEOT-NEG: Physical & Thermodynamic Bounds Gate ──
  const negViolations: string[] = [];
  const negRefs: GeothermalCellRef[] = [];
  const checkNonNeg = (em: ExtractedMetric | undefined, name: string) => {
    if (em && em.value < 0) {
      negViolations.push(`${name} = ${em.value}`);
      negRefs.push(em.ref);
    }
  };
  checkNonNeg(m.grossCapacityMwe, "Gross Capacity");
  checkNonNeg(m.netCapacityMwe, "Net Capacity");
  checkNonNeg(m.annualNetGenGwh, "Annual Net Gen");
  checkNonNeg(m.drillingCapex, "Drilling CapEx");
  checkNonNeg(m.surfacePlantCapex, "Surface Plant CapEx");
  checkNonNeg(m.totalProjectCapex, "Total Project CapEx");
  checkNonNeg(m.unitCapexPerKwe, "Unit CapEx $/kWe");
  checkNonNeg(m.ppaStrikePerMwh, "PPA Strike");
  checkNonNeg(m.ptcRatePerMwh, "§45Y PTC Rate");
  checkNonNeg(m.annualPpaRevenue, "Annual PPA Revenue");
  checkNonNeg(m.annualPtcRevenue, "Annual PTC Revenue");
  checkNonNeg(m.totalAnnualRevenue, "Total Annual Revenue");
  checkNonNeg(m.annualOmExpense, "Annual O&M Expense");
  checkNonNeg(m.annualMakeupWellReserve, "Make-Up Well Reserve");
  checkNonNeg(m.seniorProjectDebt, "Senior Project Debt");
  checkNonNeg(m.taxEquityOrItcProceeds, "Tax Equity / ITC Proceeds");
  checkNonNeg(m.sponsorEquity, "Sponsor Equity");
  checkNonNeg(m.totalFundingSources, "Total Funding Sources");
  checkNonNeg(m.annualDebtService, "Annual Debt Service");
  checkNonNeg(m.projectDscr, "Project DSCR");
  checkNonNeg(m.llcr, "LLCR");
  checkNonNeg(m.dsraBalance, "DSRA Balance");
  checkNonNeg(m.dsraMonths, "DSRA Months");
  checkNonNeg(m.ppaWaltYrs, "PPA WALT");
  checkNonNeg(m.debtTenorYrs, "Debt Tenor");
  checkNonNeg(m.p90ProvenResourceMwe, "P90 Proven Resource");
  checkNonNeg(m.productionWells, "Production Wells");
  checkNonNeg(m.injectionWells, "Injection Wells");
  checkNonNeg(m.injectionToProductionRatio, "Injection/Production Ratio");

  if (m.grossCapacityMwe && m.netCapacityMwe && m.netCapacityMwe.value > m.grossCapacityMwe.value + 1e-6) {
    negViolations.push(`Net Capacity (${m.netCapacityMwe.value} MWe) exceeds Gross Capacity (${m.grossCapacityMwe.value} MWe)`);
    negRefs.push(m.netCapacityMwe.ref);
  }
  if (m.parasiticLoadPct && (m.parasiticLoadPct.value < 0 || m.parasiticLoadPct.value > 60)) {
    negViolations.push(`Parasitic Load ${m.parasiticLoadPct.value}% outside [0, 60%]`);
    negRefs.push(m.parasiticLoadPct.ref);
  }
  if (m.capacityFactorPct && (m.capacityFactorPct.value < 0 || m.capacityFactorPct.value > 100)) {
    negViolations.push(`Capacity Factor ${m.capacityFactorPct.value}% outside [0, 100%]`);
    negRefs.push(m.capacityFactorPct.ref);
  }
  if (m.thermalDeclinePct && (m.thermalDeclinePct.value < 0 || m.thermalDeclinePct.value > 25)) {
    negViolations.push(`Thermal Decline ${m.thermalDeclinePct.value}% outside [0, 25%]`);
    negRefs.push(m.thermalDeclinePct.ref);
  }
  if (m.leverageLtcPct && (m.leverageLtcPct.value < 0 || m.leverageLtcPct.value > 120)) {
    negViolations.push(`Leverage LTC ${m.leverageLtcPct.value}% outside [0, 120%]`);
    negRefs.push(m.leverageLtcPct.ref);
  }
  if (m.drillingSuccessRatePct && (m.drillingSuccessRatePct.value < 0 || m.drillingSuccessRatePct.value > 100)) {
    negViolations.push(`Drilling Success ${m.drillingSuccessRatePct.value}% outside [0, 100%]`);
    negRefs.push(m.drillingSuccessRatePct.ref);
  }
  for (const o of parsed.offtakers) {
    if (o.contractedMw !== undefined && o.contractedMw < 0) {
      negViolations.push(`Offtaker ${o.offtaker} negative MW`);
      if (o.refs[0]) negRefs.push(o.refs[0]);
    }
    if (o.ppaStrikePerMwh !== undefined && o.ppaStrikePerMwh < 0) {
      negViolations.push(`Offtaker ${o.offtaker} negative PPA strike`);
      if (o.refs[0]) negRefs.push(o.refs[0]);
    }
    if (o.sharePct !== undefined && (o.sharePct < 0 || o.sharePct > 100)) {
      negViolations.push(`Offtaker ${o.offtaker} share ${o.sharePct}% outside [0, 100%]`);
      if (o.refs[0]) negRefs.push(o.refs[0]);
    }
  }
  if (negViolations.length > 0) {
    checks.push({
      id: "GEOT-NEG",
      category: "Formula & Integrity Gate",
      title: "Physical & Thermodynamic Bounds Integrity Gate",
      status: "FAIL",
      expected: "Valid non-negative balances & thermodynamic bounds",
      actual: negViolations.slice(0, 3).join("; "),
      detail: `Impossible negative or thermodynamically invalid Geothermal / EGS figures: ${negViolations.join("; ")}.`,
      refs: negRefs.slice(0, 6),
    });
  }

  // ── Category 1: Thermodynamics, Baseload Yield & Drilling CapEx ──
  const calcParasitic =
    m.grossCapacityMwe && m.netCapacityMwe && m.grossCapacityMwe.value > 0
      ? ((m.grossCapacityMwe.value - m.netCapacityMwe.value) / m.grossCapacityMwe.value) * 100
      : undefined;
  const effParasitic = m.parasiticLoadPct?.value ?? calcParasitic;
  if (effParasitic !== undefined) {
    const tieBroken = m.parasiticLoadPct && calcParasitic !== undefined && Math.abs(m.parasiticLoadPct.value - calcParasitic) > 0.5;
    const negParasitic = effParasitic < 0 || (calcParasitic !== undefined && calcParasitic < 0);
    const hardCap = Math.max(28.0, maxParasiticLoadPct + 10.0);
    const status: GeothermalCheckStatus = negParasitic || tieBroken || effParasitic > hardCap ? "FAIL" : effParasitic > maxParasiticLoadPct ? "WATCH" : "PASS";
    const refs: GeothermalCellRef[] = [];
    if (m.parasiticLoadPct) refs.push(m.parasiticLoadPct.ref);
    if (m.grossCapacityMwe) refs.push(m.grossCapacityMwe.ref);
    if (m.netCapacityMwe) refs.push(m.netCapacityMwe.ref);
    checks.push({
      id: "GEOT-01A",
      category: "Thermodynamics, Baseload Yield & Drilling CapEx",
      title: `Gross-to-Net Electric Capacity & Parasitic Load Ceiling (<= ${fmtPct(maxParasiticLoadPct, 1)})`,
      status,
      expected: calcParasitic !== undefined ? `${fmtPct(calcParasitic, 1)} (<= ${fmtPct(maxParasiticLoadPct, 1)})` : `<= ${fmtPct(maxParasiticLoadPct, 1)}`,
      actual: fmtPct(m.parasiticLoadPct?.value ?? effParasitic, 1),
      detail: negParasitic
        ? `Invalid negative parasitic load (${fmtPct(effParasitic, 1)}): Net Electric Capacity exceeds Gross Electric Capacity.`
        : tieBroken
          ? `Reported Parasitic Load (${fmtPct(m.parasiticLoadPct!.value, 1)}) breaks against (Gross − Net) / Gross MWe (${fmtPct(calcParasitic, 1)}).`
          : status === "PASS"
            ? `Auxiliary/parasitic load (${fmtPct(effParasitic, 1)}) sits within efficient ORC/flash geothermal plant tolerances.`
            : `Excessive parasitic pumping/cooling load (${fmtPct(effParasitic, 1)}) degrades net dispatchable output.`,
      refs,
    });
  }

  // GEOT-01B: 24/7 Baseload Capacity Factor & Annual GWh Yield Tie (Net MWe × 8.76 × CF% = GWh)
  if (m.netCapacityMwe && m.capacityFactorPct && m.annualNetGenGwh) {
    const expGwh = m.netCapacityMwe.value * 8.76 * (m.capacityFactorPct.value / 100);
    const actGwh = m.annualNetGenGwh.value;
    const gwhTol = materiality === 0 ? Math.max(1e-4, expGwh * 1e-4) : Math.max(0.5, expGwh * 0.005);
    const tieOk = Math.abs(actGwh - expGwh) <= gwhTol;
    const cfHard = Math.min(75.0, minCapacityFactorPct);
    const status: GeothermalCheckStatus = !tieOk || m.capacityFactorPct.value < cfHard ? "FAIL" : m.capacityFactorPct.value < minCapacityFactorPct ? "WATCH" : "PASS";
    checks.push({
      id: "GEOT-01B",
      category: "Thermodynamics, Baseload Yield & Drilling CapEx",
      title: `24/7 Baseload Capacity Factor (>= ${fmtPct(minCapacityFactorPct, 1)}) & Annual GWh Yield Tie`,
      status,
      expected: `${expGwh.toFixed(2)} GWh (CF >= ${fmtPct(minCapacityFactorPct, 1)})`,
      actual: `${actGwh.toFixed(2)} GWh (CF ${fmtPct(m.capacityFactorPct.value, 1)})`,
      detail: !tieOk
        ? `Reported Annual Net Generation (${actGwh.toFixed(2)} GWh) breaks against Net MWe × 8.76 × CF% (${expGwh.toFixed(2)} GWh).`
        : status === "PASS"
          ? `24/7 geothermal baseload yield (${actGwh.toFixed(2)} GWh at ${fmtPct(m.capacityFactorPct.value, 1)} CF) ties cleanly to net nameplate MWe.`
          : `Sub-baseload geothermal capacity factor (${fmtPct(m.capacityFactorPct.value, 1)}) signals forced outage or enthalpy shortfall risk.`,
      refs: [m.annualNetGenGwh.ref, m.netCapacityMwe.ref, m.capacityFactorPct.ref],
    });
  } else if (m.capacityFactorPct) {
    const cfHard = Math.min(75.0, minCapacityFactorPct);
    const status: GeothermalCheckStatus = m.capacityFactorPct.value < cfHard ? "FAIL" : m.capacityFactorPct.value < minCapacityFactorPct ? "WATCH" : "PASS";
    checks.push({
      id: "GEOT-01B",
      category: "Thermodynamics, Baseload Yield & Drilling CapEx",
      title: `24/7 Baseload Net Capacity Factor Floor (>= ${fmtPct(minCapacityFactorPct, 1)})`,
      status,
      expected: `>= ${fmtPct(minCapacityFactorPct, 1)}`,
      actual: fmtPct(m.capacityFactorPct.value, 1),
      detail: `Geothermal baseload capacity factor is ${fmtPct(m.capacityFactorPct.value, 1)}.`,
      refs: [m.capacityFactorPct.ref],
    });
  }

  // GEOT-01C: Reservoir Thermal / Enthalpy Decline Ceiling
  if (m.thermalDeclinePct) {
    const td = m.thermalDeclinePct.value;
    const hardCap = Math.max(5.0, maxThermalDeclinePct + 2.5);
    const status: GeothermalCheckStatus = td > hardCap ? "FAIL" : td > maxThermalDeclinePct ? "WATCH" : "PASS";
    checks.push({
      id: "GEOT-01C",
      category: "Thermodynamics, Baseload Yield & Drilling CapEx",
      title: `Annual Reservoir Thermal Decline Ceiling (<= ${fmtPct(maxThermalDeclinePct, 1)}/yr)`,
      status,
      expected: `<= ${fmtPct(maxThermalDeclinePct, 1)}/yr`,
      actual: `${fmtPct(td, 2)}/yr`,
      detail:
        status === "PASS"
          ? `Annual reservoir thermal decline (${fmtPct(td, 2)}/yr) sits within sustainable reinjection management targets.`
          : `Accelerated thermal breakthrough / enthalpy decline (${fmtPct(td, 2)}/yr) threatens make-up drilling budget and tail CFADS.`,
      refs: [m.thermalDeclinePct.ref],
    });
  }

  // GEOT-01D: Drilling + Surface Plant CapEx Sum & Unit $/kWe Benchmark
  const hasCapexParts = Boolean(m.drillingCapex && m.surfacePlantCapex);
  const sumCapex = hasCapexParts ? m.drillingCapex!.value + m.surfacePlantCapex!.value : undefined;
  const effTotalCapex = m.totalProjectCapex?.value ?? sumCapex;
  const calcPerKwe = effTotalCapex !== undefined && m.netCapacityMwe && m.netCapacityMwe.value > 0 ? effTotalCapex / (m.netCapacityMwe.value * 1000) : undefined;
  const effPerKwe = m.unitCapexPerKwe?.value ?? calcPerKwe;
  const capexSumBroken = hasCapexParts && m.totalProjectCapex !== undefined && Math.abs(m.totalProjectCapex.value - sumCapex!) > tol(Math.max(m.totalProjectCapex.value, sumCapex!));
  // RT191-11: Use relative tolerance for unit CapEx tie so JPY/KRW/INR sub-dollar rounding never false-fails!
  const perKweTol = calcPerKwe !== undefined ? (materiality === 0 ? Math.max(1e-4, Math.abs(calcPerKwe) * 1e-4) : Math.max(25, Math.abs(calcPerKwe) * 0.005)) : 25;
  const perKweTieBroken = m.unitCapexPerKwe && calcPerKwe !== undefined && Math.abs(m.unitCapexPerKwe.value - calcPerKwe) > perKweTol;

  if (capexSumBroken || perKweTieBroken || (effPerKwe !== undefined && maxCapexPerKwe !== undefined)) {
    const hardCap = maxCapexPerKwe !== undefined ? Math.max(10_000, maxCapexPerKwe + 3500) : Number.POSITIVE_INFINITY;
    const status: GeothermalCheckStatus =
      capexSumBroken || perKweTieBroken || (effPerKwe !== undefined && effPerKwe > hardCap)
        ? "FAIL"
        : effPerKwe !== undefined && maxCapexPerKwe !== undefined && effPerKwe > maxCapexPerKwe
          ? "WATCH"
          : "PASS";
    const refs: GeothermalCellRef[] = [];
    if (m.totalProjectCapex) refs.push(m.totalProjectCapex.ref);
    if (m.drillingCapex) refs.push(m.drillingCapex.ref);
    if (m.surfacePlantCapex) refs.push(m.surfacePlantCapex.ref);
    if (m.unitCapexPerKwe) refs.push(m.unitCapexPerKwe.ref);
    if (m.netCapacityMwe) refs.push(m.netCapacityMwe.ref);
    checks.push({
      id: "GEOT-01D",
      category: "Thermodynamics, Baseload Yield & Drilling CapEx",
      title: `Wellfield + Surface CapEx Sum & Unit Cost $/kWe (${maxCapexPerKwe !== undefined ? `<= ${ccySymbol(ccy)}${maxCapexPerKwe.toLocaleString("en-US")}/kWe` : "Tie"})`,
      status,
      expected: calcPerKwe !== undefined ? `${ccySymbol(ccy)}${Math.round(calcPerKwe).toLocaleString("en-US")}/kWe` : "—",
      actual: effPerKwe !== undefined ? `${ccySymbol(ccy)}${Math.round(effPerKwe).toLocaleString("en-US")}/kWe` : "—",
      detail: capexSumBroken
        ? `Total Project CapEx (${fmtMoney(m.totalProjectCapex!.value, ccy)}) breaks against Drilling + Surface Plant CapEx (${fmtMoney(sumCapex, ccy)}).`
        : perKweTieBroken
          ? `Reported Unit CapEx (${ccySymbol(ccy)}${Math.round(m.unitCapexPerKwe!.value)}/kWe) breaks against CapEx / Net kWe (${ccySymbol(ccy)}${Math.round(calcPerKwe!)}/kWe).`
          : `Installed geothermal unit CapEx is ${ccySymbol(ccy)}${Math.round(effPerKwe!).toLocaleString("en-US")}/kWe.`,
      refs,
    });
  }

  // ── Category 2: 24/7 CFE PPA Revenue, §45Y PTC, CFADS & Capital Stack ──
  const expPpaRev = m.annualNetGenGwh && m.ppaStrikePerMwh ? m.annualNetGenGwh.value * 1000 * m.ppaStrikePerMwh.value : undefined;
  const expPtcRev = m.annualNetGenGwh && m.ptcRatePerMwh ? m.annualNetGenGwh.value * 1000 * m.ptcRatePerMwh.value : undefined;
  const ppaRevBroken = expPpaRev !== undefined && m.annualPpaRevenue !== undefined && Math.abs(m.annualPpaRevenue.value - expPpaRev) > tol(Math.max(expPpaRev, m.annualPpaRevenue.value));
  const ptcRevBroken = expPtcRev !== undefined && m.annualPtcRevenue !== undefined && Math.abs(m.annualPtcRevenue.value - expPtcRev) > tol(Math.max(expPtcRev, m.annualPtcRevenue.value));
  // RT191-10: When annualPtcRevenue is omitted, include derived expPtcRev in sumRevParts; in GEOT-02B include annualPtcRevenue when totalAnnualRevenue is omitted!
  const sumRevParts =
    m.annualPpaRevenue !== undefined
      ? m.annualPpaRevenue.value + (m.annualPtcRevenue?.value ?? expPtcRev ?? 0)
      : undefined;
  const totRevBroken = sumRevParts !== undefined && m.totalAnnualRevenue !== undefined && Math.abs(m.totalAnnualRevenue.value - sumRevParts) > tol(Math.max(sumRevParts, m.totalAnnualRevenue.value));

  if ((expPpaRev !== undefined && m.annualPpaRevenue) || (expPtcRev !== undefined && m.annualPtcRevenue) || (sumRevParts !== undefined && m.totalAnnualRevenue)) {
    const ok = !ppaRevBroken && !ptcRevBroken && !totRevBroken;
    const refs: GeothermalCellRef[] = [];
    if (m.totalAnnualRevenue) refs.push(m.totalAnnualRevenue.ref);
    if (m.annualPpaRevenue) refs.push(m.annualPpaRevenue.ref);
    if (m.annualPtcRevenue) refs.push(m.annualPtcRevenue.ref);
    if (m.ppaStrikePerMwh) refs.push(m.ppaStrikePerMwh.ref);
    if (m.ptcRatePerMwh) refs.push(m.ptcRatePerMwh.ref);
    if (m.annualNetGenGwh) refs.push(m.annualNetGenGwh.ref);
    const expTot = (expPpaRev ?? m.annualPpaRevenue?.value ?? 0) + (expPtcRev ?? m.annualPtcRevenue?.value ?? 0);
    const actTot = m.totalAnnualRevenue?.value ?? ((m.annualPpaRevenue?.value ?? 0) + (m.annualPtcRevenue?.value ?? 0));
    checks.push({
      id: "GEOT-02A",
      category: "24/7 CFE PPA Revenue, §45Y PTC, CFADS & Capital Stack",
      title: "24/7 CFE PPA & IRA §45Y PTC Revenue Stack Reconciliation",
      status: ok ? "PASS" : "FAIL",
      expected: fmtMoney(expTot, ccy),
      actual: fmtMoney(actTot, ccy),
      delta: fmtMoney(actTot - expTot, ccy),
      detail: ppaRevBroken
        ? `Annual PPA Revenue (${fmtMoney(m.annualPpaRevenue!.value, ccy)}) breaks against Net GWh × PPA Strike (${fmtMoney(expPpaRev, ccy)}).`
        : ptcRevBroken
          ? `Annual §45Y PTC Revenue (${fmtMoney(m.annualPtcRevenue!.value, ccy)}) breaks against Net GWh × PTC Rate (${fmtMoney(expPtcRev, ccy)}).`
          : totRevBroken
            ? `Total Annual Revenue (${fmtMoney(m.totalAnnualRevenue!.value, ccy)}) breaks against PPA + §45Y PTC (${fmtMoney(sumRevParts, ccy)}).`
            : `Total geothermal revenue stack (${fmtMoney(actTot, ccy)}) ties cleanly to 24/7 CFE generation, PPA strike & §45Y PTC.`,
      refs,
    });
  }

  // GEOT-02B: CFADS Bridge (Total Revenue − O&M − Make-Up Well Reserve = Project CFADS)
  const effRev =
    m.totalAnnualRevenue?.value ??
    (m.annualPpaRevenue !== undefined ? m.annualPpaRevenue.value + (m.annualPtcRevenue?.value ?? 0) : undefined);
  if (effRev !== undefined && m.annualOmExpense && m.projectCfads) {
    const expCfads = effRev - m.annualOmExpense.value - (m.annualMakeupWellReserve?.value ?? 0);
    const actCfads = m.projectCfads.value;
    const delta = actCfads - expCfads;
    const ok = m.annualOmExpense.value >= 0 && (m.annualMakeupWellReserve?.value ?? 0) >= 0 && Math.abs(delta) <= tol(Math.max(Math.abs(expCfads), effRev));
    const refs = [m.projectCfads.ref, m.annualOmExpense.ref];
    if (m.totalAnnualRevenue) refs.push(m.totalAnnualRevenue.ref);
    else {
      if (m.annualPpaRevenue) refs.push(m.annualPpaRevenue.ref);
      if (m.annualPtcRevenue) refs.push(m.annualPtcRevenue.ref);
    }
    if (m.annualMakeupWellReserve) refs.push(m.annualMakeupWellReserve.ref);
    checks.push({
      id: "GEOT-02B",
      category: "24/7 CFE PPA Revenue, §45Y PTC, CFADS & Capital Stack",
      title: "Project CFADS Bridge (Revenue − O&M − Make-Up Well Reserve = CFADS)",
      status: ok ? "PASS" : "FAIL",
      expected: fmtMoney(expCfads, ccy),
      actual: fmtMoney(actCfads, ccy),
      delta: fmtMoney(delta, ccy),
      detail: ok
        ? `Project CFADS (${fmtMoney(actCfads, ccy)}) reconciles cleanly to Total Revenue minus O&M & make-up drilling reserve.`
        : `Project CFADS (${fmtMoney(actCfads, ccy)}) breaks against Revenue − O&M − Make-Up Reserve (${fmtMoney(expCfads, ccy)}) by ${fmtMoney(delta, ccy)}.`,
      refs,
    });
  }

  // GEOT-02C: Construction Sources = Uses & Leverage LTC Cap
  const hasFundParts = Boolean(m.seniorProjectDebt || m.taxEquityOrItcProceeds || m.sponsorEquity);
  const sumSources = (m.seniorProjectDebt?.value ?? 0) + (m.taxEquityOrItcProceeds?.value ?? 0) + (m.sponsorEquity?.value ?? 0);
  const calcLtc = m.seniorProjectDebt && effTotalCapex && effTotalCapex > 0 ? (m.seniorProjectDebt.value / effTotalCapex) * 100 : undefined;
  const effLtc = m.leverageLtcPct?.value ?? calcLtc;
  if ((hasFundParts && (m.totalFundingSources || effTotalCapex !== undefined)) || effLtc !== undefined) {
    const srcTieBroken = hasFundParts && m.totalFundingSources !== undefined && Math.abs(m.totalFundingSources.value - sumSources) > tol(Math.max(m.totalFundingSources.value, sumSources));
    const suActual = m.totalFundingSources?.value ?? (hasFundParts ? sumSources : undefined);
    const suBroken = suActual !== undefined && effTotalCapex !== undefined && Math.abs(suActual - effTotalCapex) > tol(Math.max(suActual, effTotalCapex));
    const ltcTieBroken = m.leverageLtcPct && calcLtc !== undefined && Math.abs(m.leverageLtcPct.value - calcLtc) > 0.3;
    const ltcHard = Math.max(85.0, maxLeverageLtcPct + 10.0);
    const ltcFail = effLtc !== undefined && effLtc > ltcHard;
    const ltcWatch = effLtc !== undefined && effLtc > maxLeverageLtcPct;
    const status: GeothermalCheckStatus = srcTieBroken || suBroken || ltcTieBroken || ltcFail ? "FAIL" : ltcWatch ? "WATCH" : "PASS";
    const refs: GeothermalCellRef[] = [];
    if (m.totalFundingSources) refs.push(m.totalFundingSources.ref);
    if (m.totalProjectCapex) refs.push(m.totalProjectCapex.ref);
    if (m.seniorProjectDebt) refs.push(m.seniorProjectDebt.ref);
    if (m.taxEquityOrItcProceeds) refs.push(m.taxEquityOrItcProceeds.ref);
    if (m.sponsorEquity) refs.push(m.sponsorEquity.ref);
    if (m.leverageLtcPct) refs.push(m.leverageLtcPct.ref);
    checks.push({
      id: "GEOT-02C",
      category: "24/7 CFE PPA Revenue, §45Y PTC, CFADS & Capital Stack",
      title: `Construction Sources = Uses Tie & Senior Leverage LTC Cap (<= ${fmtPct(maxLeverageLtcPct, 1)})`,
      status,
      expected: `${effTotalCapex !== undefined ? fmtMoney(effTotalCapex, ccy) : "—"}${effLtc !== undefined ? ` · LTC <= ${fmtPct(maxLeverageLtcPct, 1)}` : ""}`,
      actual: `${suActual !== undefined ? fmtMoney(suActual, ccy) : "—"}${effLtc !== undefined ? ` · LTC ${fmtPct(effLtc, 1)}` : ""}`,
      detail: srcTieBroken
        ? `Total Funding Sources (${fmtMoney(m.totalFundingSources!.value, ccy)}) breaks against Senior Debt + Tax Equity/ITC + Sponsor Equity (${fmtMoney(sumSources, ccy)}).`
        : suBroken
          ? `Funding Sources (${fmtMoney(suActual, ccy)}) breaks against Total Project CapEx Uses (${fmtMoney(effTotalCapex, ccy)}).`
          : ltcTieBroken
            ? `Reported Leverage LTC (${fmtPct(m.leverageLtcPct!.value, 1)}) breaks against Senior Debt / CapEx (${fmtPct(calcLtc, 1)}).`
            : status === "PASS"
              ? `Construction capital stack (${fmtMoney(suActual ?? effTotalCapex, ccy)}) & Senior LTC (${fmtPct(effLtc, 1)}) reconcile cleanly.`
              : `Elevated Senior Debt LTC (${fmtPct(effLtc, 1)}) leaves thin equity cushion for subsurface drilling risk.`,
      refs,
    });
  }

  // ── Category 3: Project Debt Sizing (DSCR/LLCR), DSRA & PPA Tenor ──
  const calcDscr = m.projectCfads && m.annualDebtService && m.annualDebtService.value > 0 ? m.projectCfads.value / m.annualDebtService.value : undefined;
  const effDscr = m.projectDscr?.value ?? calcDscr;
  if (effDscr !== undefined || m.llcr) {
    const dscrTieBroken = m.projectDscr && calcDscr !== undefined && Math.abs(m.projectDscr.value - calcDscr) > 0.03;
    const dscrHardFloor = minDscr > 1.35 ? Math.max(1.15, minDscr - 0.2) : Math.min(1.15, minDscr);
    const llcrHardFloor = minLlcr > 1.45 ? Math.max(1.2, minLlcr - 0.25) : Math.min(1.2, minLlcr);
    const dscrFail = Boolean(dscrTieBroken) || (effDscr !== undefined && effDscr < dscrHardFloor);
    const dscrWatch = effDscr !== undefined && effDscr < minDscr;
    const llcrFail = m.llcr !== undefined && m.llcr.value < llcrHardFloor;
    const llcrWatch = m.llcr !== undefined && m.llcr.value < minLlcr;
    const status: GeothermalCheckStatus = dscrFail || llcrFail ? "FAIL" : dscrWatch || llcrWatch ? "WATCH" : "PASS";
    const refs: GeothermalCellRef[] = [];
    const parts: string[] = [];
    if (effDscr !== undefined) {
      if (m.projectDscr) refs.push(m.projectDscr.ref);
      if (m.projectCfads) refs.push(m.projectCfads.ref);
      if (m.annualDebtService) refs.push(m.annualDebtService.ref);
      parts.push(`DSCR ${fmtMult(effDscr)}`);
    }
    if (m.llcr) {
      refs.push(m.llcr.ref);
      parts.push(`LLCR ${fmtMult(m.llcr.value)}`);
    }
    checks.push({
      id: "GEOT-03A",
      category: "Project Debt Sizing (DSCR/LLCR), DSRA & PPA Tenor",
      title: `Baseload Project Debt Coverage (DSCR >= ${fmtMult(minDscr)}, LLCR >= ${fmtMult(minLlcr)})`,
      status,
      expected: `DSCR >= ${fmtMult(minDscr)} · LLCR >= ${fmtMult(minLlcr)}`,
      actual: parts.join(" · "),
      detail: dscrTieBroken
        ? `Reported DSCR (${fmtMult(m.projectDscr!.value)}) breaks against CFADS / Debt Service (${fmtMult(calcDscr)}).`
        : status === "PASS"
          ? `Baseload geothermal debt coverage (${parts.join(", ")}) clears investment-grade project-finance sizing covenants.`
          : `Geothermal debt coverage shortfall (${parts.join(", ")}) breaches senior term-loan sizing covenants.`,
      refs,
    });
  }

  // GEOT-03B: DSRA Runway
  const calcDsraMos = m.dsraBalance && m.annualDebtService && m.annualDebtService.value > 0 ? (m.dsraBalance.value / m.annualDebtService.value) * 12 : undefined;
  const effDsraMos = m.dsraMonths?.value ?? calcDsraMos;
  if (effDsraMos !== undefined) {
    const tieBroken = m.dsraMonths && calcDsraMos !== undefined && Math.abs(m.dsraMonths.value - calcDsraMos) > 0.4;
    const hardFloor = Math.min(3.0, minDsraMos);
    const status: GeothermalCheckStatus = tieBroken || effDsraMos < hardFloor ? "FAIL" : effDsraMos < minDsraMos ? "WATCH" : "PASS";
    const refs: GeothermalCellRef[] = [];
    if (m.dsraMonths) refs.push(m.dsraMonths.ref);
    if (m.dsraBalance) refs.push(m.dsraBalance.ref);
    if (m.annualDebtService) refs.push(m.annualDebtService.ref);
    checks.push({
      id: "GEOT-03B",
      category: "Project Debt Sizing (DSCR/LLCR), DSRA & PPA Tenor",
      title: `Debt Service Reserve Account (DSRA) Runway (>= ${minDsraMos.toFixed(0)} mos)`,
      status,
      expected: calcDsraMos !== undefined ? `${calcDsraMos.toFixed(1)} mos (>= ${minDsraMos.toFixed(0)} mos)` : `>= ${minDsraMos.toFixed(0)} mos`,
      actual: `${(m.dsraMonths?.value ?? effDsraMos).toFixed(1)} mos`,
      detail: tieBroken
        ? `Reported DSRA runway (${m.dsraMonths!.value.toFixed(1)} mos) breaks against DSRA Balance / Debt Service (${calcDsraMos!.toFixed(1)} mos).`
        : status === "PASS"
          ? `DSRA liquidity reserve (${effDsraMos.toFixed(1)} months) satisfies senior lender project-finance covenants.`
          : `Thin DSRA liquidity (${effDsraMos.toFixed(1)} months) increases default risk during well workovers.`,
      refs,
    });
  }

  // GEOT-03C: PPA WALT vs Debt Maturity Tail
  if (m.ppaWaltYrs) {
    const walt = m.ppaWaltYrs.value;
    const tenor = m.debtTenorYrs?.value;
    const merchantTailBreach = tenor !== undefined && walt + 1e-6 < tenor;
    const hardFloor = Math.min(7.0, minPpaWaltYrs);
    const status: GeothermalCheckStatus = merchantTailBreach || walt < hardFloor ? "FAIL" : walt < minPpaWaltYrs ? "WATCH" : "PASS";
    const refs = [m.ppaWaltYrs.ref];
    if (m.debtTenorYrs) refs.push(m.debtTenorYrs.ref);
    checks.push({
      id: "GEOT-03C",
      category: "Project Debt Sizing (DSCR/LLCR), DSRA & PPA Tenor",
      title: `24/7 CFE PPA Tenor (WALT >= ${minPpaWaltYrs.toFixed(0)} yrs & >= Debt Maturity)`,
      status,
      expected: tenor !== undefined ? `>= ${Math.max(minPpaWaltYrs, tenor).toFixed(1)} yrs (Debt Tenor ${tenor.toFixed(1)} yrs)` : `>= ${minPpaWaltYrs.toFixed(0)} yrs`,
      actual: `${walt.toFixed(1)} yrs${tenor !== undefined ? ` (Debt ${tenor.toFixed(1)} yrs)` : ""}`,
      detail: merchantTailBreach
        ? `MERCHANT TAIL BREACH: PPA WALT (${walt.toFixed(1)} yrs) expires before Senior Debt Maturity (${tenor!.toFixed(1)} yrs).`
        : status === "PASS"
          ? `Contracted 24/7 CFE PPA tenor (${walt.toFixed(1)} yrs) fully covers senior project debt amortization.`
          : `Short PPA tenor (${walt.toFixed(1)} yrs) introduces refinancing & merchant power price exposure.`,
      refs,
    });
  }

  // ── Category 4: Subsurface Resource Confirmation & Wellfield Hydraulics ──
  if ((m.p90ProvenResourceMwe && m.netCapacityMwe && m.netCapacityMwe.value > 0) || m.drillingSuccessRatePct) {
    const resCovPct =
      m.p90ProvenResourceMwe && m.netCapacityMwe && m.netCapacityMwe.value > 0
        ? (m.p90ProvenResourceMwe.value / m.netCapacityMwe.value) * 100
        : undefined;
    const resFail = resCovPct !== undefined && resCovPct < 85.0;
    const resWatch = resCovPct !== undefined && resCovPct < 100.0;
    const drillFail = m.drillingSuccessRatePct !== undefined && m.drillingSuccessRatePct.value < Math.min(55.0, minDrillSuccessPct);
    const drillWatch = m.drillingSuccessRatePct !== undefined && m.drillingSuccessRatePct.value < minDrillSuccessPct;
    const status: GeothermalCheckStatus = resFail || drillFail ? "FAIL" : resWatch || drillWatch ? "WATCH" : "PASS";
    const refs: GeothermalCellRef[] = [];
    const parts: string[] = [];
    if (resCovPct !== undefined) {
      refs.push(m.p90ProvenResourceMwe!.ref, m.netCapacityMwe!.ref);
      parts.push(`P90 Resource ${fmtPct(resCovPct, 1)} of Net MWe`);
    }
    if (m.drillingSuccessRatePct) {
      refs.push(m.drillingSuccessRatePct.ref);
      parts.push(`Drill Success ${fmtPct(m.drillingSuccessRatePct.value, 1)}`);
    }
    checks.push({
      id: "GEOT-04A",
      category: "Subsurface Resource Confirmation & Wellfield Hydraulics",
      title: `P90 Proven Geothermal Resource (>= 100% Net MWe) & Drilling Success (>= ${fmtPct(minDrillSuccessPct, 1)})`,
      status,
      expected: `P90 >= 100.0% · Drill Success >= ${fmtPct(minDrillSuccessPct, 1)}`,
      actual: parts.join(" · "),
      detail:
        status === "PASS"
          ? `Independent resource confirmation & wellfield drilling execution (${parts.join(", ")}) substantiate baseload steam/brine supply.`
          : `Unproven P90 geothermal resource or poor drilling hit-rate (${parts.join(", ")}) exposes lenders to subsurface shortfall.`,
      refs,
    });
  }

  // GEOT-04B: Injection-to-Production Well Ratio (0.40x–1.25x Reservoir Pressure Support)
  const calcInjRatio = m.injectionWells && m.productionWells && m.productionWells.value > 0 ? m.injectionWells.value / m.productionWells.value : undefined;
  const zeroProdWithInj = Boolean(m.productionWells && m.productionWells.value === 0 && m.injectionWells && m.injectionWells.value > 0);
  const effInjRatio = m.injectionToProductionRatio?.value ?? calcInjRatio;
  if (effInjRatio !== undefined || zeroProdWithInj) {
    const tieBroken = m.injectionToProductionRatio && calcInjRatio !== undefined && Math.abs(m.injectionToProductionRatio.value - calcInjRatio) > 0.05;
    const status: GeothermalCheckStatus =
      zeroProdWithInj || tieBroken || (effInjRatio !== undefined && (effInjRatio < 0.25 || effInjRatio > 1.75))
        ? "FAIL"
        : effInjRatio !== undefined && (effInjRatio < 0.4 || effInjRatio > 1.25)
          ? "WATCH"
          : "PASS";
    const refs: GeothermalCellRef[] = [];
    if (m.injectionToProductionRatio) refs.push(m.injectionToProductionRatio.ref);
    if (m.injectionWells) refs.push(m.injectionWells.ref);
    if (m.productionWells) refs.push(m.productionWells.ref);
    checks.push({
      id: "GEOT-04B",
      category: "Subsurface Resource Confirmation & Wellfield Hydraulics",
      title: "Injection-to-Production Well Ratio Tie & Pressure-Support Envelope (0.40x–1.25x)",
      status,
      expected: calcInjRatio !== undefined ? `${fmtMult(calcInjRatio)} (0.40x–1.25x)` : "0.40x–1.25x",
      actual: zeroProdWithInj ? `0 Prod / ${m.injectionWells!.value} Inj` : fmtMult(m.injectionToProductionRatio?.value ?? effInjRatio),
      detail: zeroProdWithInj
        ? `Invalid wellfield hydraulics: 0 Production Wells reported alongside ${m.injectionWells!.value} Injection Wells.`
        : tieBroken
          ? `Reported Injection/Production Ratio (${fmtMult(m.injectionToProductionRatio!.value)}) breaks against Injection / Production Wells (${fmtMult(calcInjRatio)}).`
          : status === "PASS"
            ? `Wellfield reinjection ratio (${fmtMult(effInjRatio)}) sustains reservoir pressure and closed-loop EGS circulation.`
            : `Imbalanced injection-to-production well ratio (${fmtMult(effInjRatio)}) risks reservoir pressure depletion or premature thermal breakthrough.`,
      refs,
    });
  }

  // ── Category 5: 24/7 CFE Offtaker Credit & Concentration ──
  let igOfftakerSharePct: number | undefined;
  let maxOfftakerSharePct: number | undefined;
  let maxOfftakerName: string | undefined;

  if (parsed.offtakers.length > 0) {
    const sumMw = parsed.offtakers.reduce((a, b) => a + (b.contractedMw ?? 0), 0);
    const hasMw = parsed.offtakers.some((o) => o.contractedMw !== undefined);
    const allHaveMw = parsed.offtakers.every((o) => o.contractedMw !== undefined);
    const hasShare = parsed.offtakers.some((o) => o.sharePct !== undefined);
    const rowBreaks: string[] = [];
    for (const o of parsed.offtakers) {
      if (allHaveMw && o.contractedMw !== undefined && sumMw > 0) {
        const calcSh = (o.contractedMw / sumMw) * 100;
        if (o.sharePct === undefined) o.sharePct = calcSh;
        else if (Math.abs(o.sharePct - calcSh) > 0.5) rowBreaks.push(`${o.offtaker} share ${fmtPct(o.sharePct, 1)} vs ${fmtPct(calcSh, 1)}`);
      }
    }
    const allHaveShare = parsed.offtakers.every((o) => o.sharePct !== undefined);
    const sumShare = parsed.offtakers.reduce((a, b) => a + (b.sharePct ?? 0), 0);
    const mwTarget = m.netCapacityMwe?.value;
    // Allow contracted MW <= Net MWe (partial merchant sleeve), but flag if Contracted MW > Net MWe!
    const overContracted = hasMw && mwTarget !== undefined && sumMw > mwTarget * 1.005;
    const shareOk = !hasShare || Math.abs(sumShare - 100) <= 0.5;
    // RT191-12: Uniform weighting basis (all contractedMw, else all sharePct, else equal weight — NEVER mix MW with %!)
    const rowWeight = (o: GeothermalOfftakerRow) => (allHaveMw ? o.contractedMw! : allHaveShare ? o.sharePct! : 1);
    let strikeWNum = 0;
    let strikeWDen = 0;
    for (const o of parsed.offtakers) {
      if (o.ppaStrikePerMwh !== undefined) {
        const w = rowWeight(o);
        strikeWNum += o.ppaStrikePerMwh * w;
        strikeWDen += w;
      }
    }
    const waStrike = strikeWDen > 0 ? strikeWNum / strikeWDen : undefined;
    // RT191-11: Relative strike tolerance so JPY/KRW/INR sub-dollar rounding never false-fails!
    const strikeTol = m.ppaStrikePerMwh !== undefined ? Math.max(1.0, Math.abs(m.ppaStrikePerMwh.value) * 0.005) : 1.0;
    const strikeOk = waStrike === undefined || m.ppaStrikePerMwh === undefined || Math.abs(waStrike - m.ppaStrikePerMwh.value) <= strikeTol;
    const ok = !overContracted && shareOk && strikeOk && rowBreaks.length === 0;
    const breakParts: string[] = [];
    if (overContracted) breakParts.push(`Contracted MW (${sumMw.toFixed(1)} MW) exceeds Net Capacity (${mwTarget!.toFixed(1)} MW)`);
    if (!shareOk) breakParts.push(`Share sum ${fmtPct(sumShare, 1)} vs 100.0%`);
    if (!strikeOk) breakParts.push(`WA offtaker strike ${ccySymbol(ccy)}${waStrike!.toFixed(2)}/MWh vs headline ${ccySymbol(ccy)}${m.ppaStrikePerMwh!.value.toFixed(2)}/MWh`);
    if (rowBreaks.length > 0) breakParts.push(...rowBreaks.slice(0, 2));
    const verifiedDims: string[] = [];
    if (hasMw) verifiedDims.push("Net Capacity");
    if (hasShare || allHaveMw) verifiedDims.push("100% share");
    if (waStrike !== undefined && m.ppaStrikePerMwh !== undefined) verifiedDims.push("blended PPA strike");

    checks.push({
      id: "GEOT-05A",
      category: "24/7 CFE Offtaker Credit & Concentration",
      title: "24/7 CFE Offtaker PPA Schedule Capacity, Share & Weighted Strike Tie",
      status: ok ? "PASS" : "FAIL",
      expected: `${mwTarget !== undefined ? `<= ${mwTarget.toFixed(1)} MW` : "—"}${hasShare ? " (100.0%)" : ""}`,
      actual: `${hasMw ? `${sumMw.toFixed(1)} MW` : "—"}${hasShare ? ` (${fmtPct(sumShare, 1)})` : ""}`,
      detail: ok
        ? `Schedule of ${parsed.offtakers.length} 24/7 CFE PPA offtakers reconciles cleanly${verifiedDims.length > 0 ? ` to ${verifiedDims.join(", ")}` : ""}.`
        : `Offtaker schedule breaks reconciliation (${breakParts.join("; ")}).`,
      refs: parsed.offtakers.flatMap((o) => o.refs).slice(0, 6),
    });

    // GEOT-05B: Investment-Grade Offtaker Mix & Single-Offtaker Concentration
    const totalW = parsed.offtakers.reduce((a, b) => a + rowWeight(b), 0);
    const igW = parsed.offtakers.reduce((a, b) => a + (b.isInvestmentGrade === true ? rowWeight(b) : 0), 0);
    if (totalW > 0) igOfftakerSharePct = (igW / totalW) * 100;

    const byGrp = new Map<string, { label: string; share: number; refs: GeothermalCellRef[] }>();
    for (const o of parsed.offtakers) {
      const sh = totalW > 0 ? (rowWeight(o) / totalW) * 100 : 0;
      const prev = byGrp.get(o.offtakerGroup);
      if (prev) {
        prev.share += sh;
        prev.refs.push(...o.refs);
      } else {
        byGrp.set(o.offtakerGroup, { label: o.offtaker, share: sh, refs: [...o.refs] });
      }
    }
    let topOff: { label: string; share: number; refs: GeothermalCellRef[] } | undefined;
    for (const e of byGrp.values()) {
      if (!topOff || e.share > topOff.share) topOff = e;
    }
    if (topOff) {
      maxOfftakerSharePct = topOff.share;
      maxOfftakerName = topOff.label;
    }

    const igFail = igOfftakerSharePct !== undefined && igOfftakerSharePct < Math.min(60.0, minIgOfftakerPct);
    const igWatch = igOfftakerSharePct !== undefined && igOfftakerSharePct < minIgOfftakerPct;
    const concFail = maxOfftakerSharePct !== undefined && maxOfftakerSharePct > Math.max(85.0, maxSingleOfftakerPct + 25.0);
    const concWatch = maxOfftakerSharePct !== undefined && maxOfftakerSharePct > maxSingleOfftakerPct;
    const status: GeothermalCheckStatus = igFail || concFail ? "FAIL" : igWatch || concWatch ? "WATCH" : "PASS";
    checks.push({
      id: "GEOT-05B",
      category: "24/7 CFE Offtaker Credit & Concentration",
      title: `Investment-Grade Offtaker Mix (>= ${fmtPct(minIgOfftakerPct, 1)}) & Single-Buyer Cap (<= ${fmtPct(maxSingleOfftakerPct, 1)})`,
      status,
      expected: `IG >= ${fmtPct(minIgOfftakerPct, 1)} · Max Buyer <= ${fmtPct(maxSingleOfftakerPct, 1)}`,
      actual: `IG ${fmtPct(igOfftakerSharePct, 1)} · Top ${fmtPct(maxOfftakerSharePct, 1)}${maxOfftakerName ? ` (${maxOfftakerName})` : ""}`,
      detail:
        status === "PASS"
          ? `24/7 CFE offtaker book (${fmtPct(igOfftakerSharePct, 1)} IG, top buyer ${fmtPct(maxOfftakerSharePct, 1)}) provides bankable long-term revenue certainty.`
          : `Sub-IG counterparty exposure or single-offtaker concentration (${fmtPct(igOfftakerSharePct, 1)} IG, top ${fmtPct(maxOfftakerSharePct, 1)}) elevates project credit risk.`,
      refs: (topOff?.refs ?? parsed.offtakers.flatMap((o) => o.refs)).slice(0, 6),
    });
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const watchCount = checks.filter((c) => c.status === "WATCH").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: GeothermalOverallStatus =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : watchCount > 0 ? "WATCH" : "PASS";

  let score = 100 - failCount * 20 - watchCount * 8;
  if (checks.some((c) => (c.id === "GEOT-ERR" || c.id === "GEOT-NEG" || c.id === "GEOT-03A" || c.id === "GEOT-03C" || c.id === "GEOT-04A") && c.status === "FAIL")) {
    score = Math.min(score, 40);
  }
  score = Math.max(0, Math.min(100, score));
  const grade: GeothermalMetrics["geothermalGrade"] =
    score >= 95 ? "A+" : score >= 85 ? "A" : score >= 75 ? "B" : score >= 65 ? "C" : score >= 50 ? "D" : "F";

  const metricsOut: GeothermalMetrics = {
    grossCapacityMwe: m.grossCapacityMwe?.value,
    netCapacityMwe: m.netCapacityMwe?.value,
    parasiticLoadPct: effParasitic,
    capacityFactorPct: m.capacityFactorPct?.value,
    annualNetGenGwh: m.annualNetGenGwh?.value,
    thermalDeclinePct: m.thermalDeclinePct?.value,
    drillingCapex: m.drillingCapex?.value,
    surfacePlantCapex: m.surfacePlantCapex?.value,
    totalProjectCapex: effTotalCapex,
    unitCapexPerKwe: effPerKwe,
    ppaStrikePerMwh: m.ppaStrikePerMwh?.value,
    ptcRatePerMwh: m.ptcRatePerMwh?.value,
    annualPpaRevenue: m.annualPpaRevenue?.value,
    annualPtcRevenue: m.annualPtcRevenue?.value,
    totalAnnualRevenue: effRev,
    annualOmExpense: m.annualOmExpense?.value,
    annualMakeupWellReserve: m.annualMakeupWellReserve?.value,
    projectCfads: m.projectCfads?.value,
    seniorProjectDebt: m.seniorProjectDebt?.value,
    taxEquityOrItcProceeds: m.taxEquityOrItcProceeds?.value,
    sponsorEquity: m.sponsorEquity?.value,
    totalFundingSources: m.totalFundingSources?.value,
    leverageLtcPct: effLtc,
    annualDebtService: m.annualDebtService?.value,
    projectDscr: effDscr,
    llcr: m.llcr?.value,
    dsraBalance: m.dsraBalance?.value,
    dsraMonths: effDsraMos,
    ppaWaltYrs: m.ppaWaltYrs?.value,
    debtTenorYrs: m.debtTenorYrs?.value,
    p90ProvenResourceMwe: m.p90ProvenResourceMwe?.value,
    drillingSuccessRatePct: m.drillingSuccessRatePct?.value,
    productionWells: m.productionWells?.value,
    injectionWells: m.injectionWells?.value,
    injectionToProductionRatio: effInjRatio,
    igOfftakerSharePct,
    maxOfftakerSharePct,
    maxOfftakerName,
    geothermalScore: score,
    geothermalGrade: grade,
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
    offtakers: parsed.offtakers,
    checks,
    warnings,
    summary: `${overallStatus} — Geothermal EGS Score ${score}/100 (${grade}) · ${passCount} Pass / ${watchCount} Watch / ${failCount} Fail · Net ${metricsOut.netCapacityMwe !== undefined ? `${metricsOut.netCapacityMwe.toFixed(1)} MWe` : "—"} · CF ${fmtPct(metricsOut.capacityFactorPct, 1)} · DSCR ${fmtMult(effDscr)} · LLCR ${fmtMult(metricsOut.llcr)}`,
  };
}

export function formatGeothermalEgsMarkdown(report: GeothermalAuditReport): string {
  const m = report.metrics;
  const ccy = report.currency;
  const lines: string[] = [
    "# Crossfoot Institutional Geothermal & Enhanced-Geothermal (EGS) Project-Finance Audit Memo",
    "",
    `- **Engine Version:** v${mdCell(report.engineVersion, true)}`,
    `- **Source:** ${mdCell(report.sourceName, true)} (${report.sourceKind})`,
    `- **Period / Close:** ${mdCell(report.periodLabel, true)}`,
    `- **Overall Verdict:** **${report.overallStatus}** — Geothermal EGS Score **${m.geothermalScore}/100 (${m.geothermalGrade})** (${report.passCount} Pass / ${report.watchCount} Watch / ${report.failCount} Fail)`,
    "",
    `## Key Thermodynamics, Drilling CapEx & 24/7 CFE Project-Finance Metrics (${mdCell(ccy)})`,
    "",
    "| Metric | Value |",
    "| --- | --- |",
    `| Gross / Net Capacity / Parasitic Load | ${m.grossCapacityMwe !== undefined ? `${m.grossCapacityMwe.toFixed(1)} MWe` : "—"} / ${m.netCapacityMwe !== undefined ? `${m.netCapacityMwe.toFixed(1)} MWe` : "—"} / ${fmtPct(m.parasiticLoadPct, 1)} |`,
    `| 24/7 Baseload CF / Annual Net Gen / Thermal Decline | ${fmtPct(m.capacityFactorPct, 1)} / ${m.annualNetGenGwh !== undefined ? `${m.annualNetGenGwh.toFixed(1)} GWh` : "—"} / ${fmtPct(m.thermalDeclinePct, 2)}/yr |`,
    `| Total Project CapEx / Unit CapEx ($/kWe) / Senior LTC | ${fmtMoney(m.totalProjectCapex, ccy)} / ${m.unitCapexPerKwe !== undefined ? `${ccySymbol(ccy)}${Math.round(m.unitCapexPerKwe).toLocaleString("en-US")}/kWe` : "—"} / ${fmtPct(m.leverageLtcPct, 1)} |`,
    `| PPA Strike / §45Y PTC / Total Revenue / Project CFADS | ${m.ppaStrikePerMwh !== undefined ? `${ccySymbol(ccy)}${m.ppaStrikePerMwh.toFixed(2)}/MWh` : "—"} / ${m.ptcRatePerMwh !== undefined ? `${ccySymbol(ccy)}${m.ptcRatePerMwh.toFixed(2)}/MWh` : "—"} / ${fmtMoney(m.totalAnnualRevenue, ccy)} / ${fmtMoney(m.projectCfads, ccy)} |`,
    `| Project DSCR / LLCR / DSRA Runway / PPA WALT | ${fmtMult(m.projectDscr)} / ${fmtMult(m.llcr)} / ${m.dsraMonths !== undefined ? `${m.dsraMonths.toFixed(1)} mos` : "—"} / ${m.ppaWaltYrs !== undefined ? `${m.ppaWaltYrs.toFixed(1)} yrs` : "—"} |`,
    `| P90 Resource / Drill Success / Inj:Prod Ratio / IG Offtakers | ${m.p90ProvenResourceMwe !== undefined ? `${m.p90ProvenResourceMwe.toFixed(1)} MWe` : "—"} / ${fmtPct(m.drillingSuccessRatePct, 1)} / ${fmtMult(m.injectionToProductionRatio)} / ${fmtPct(m.igOfftakerSharePct, 1)} |`,
    "",
  ];

  if (report.offtakers.length > 0) {
    lines.push("## 24/7 CFE Geothermal PPA Offtaker Schedule", "", "| Offtaker | Rating | IG | Contracted MW | PPA Strike ($/MWh) | Share % |", "| --- | --- | --- | --- | --- | --- |");
    for (const o of report.offtakers) {
      lines.push(
        `| ${mdCell(o.offtaker, true)} | ${mdCell(o.creditRating ?? "—", true)} | ${o.isInvestmentGrade ? "Yes" : "No"} | ${o.contractedMw !== undefined ? `${o.contractedMw.toFixed(1)} MW` : "—"} | ${o.ppaStrikePerMwh !== undefined ? `${ccySymbol(ccy)}${o.ppaStrikePerMwh.toFixed(2)}` : "—"} | ${fmtPct(o.sharePct, 1)} |`,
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
