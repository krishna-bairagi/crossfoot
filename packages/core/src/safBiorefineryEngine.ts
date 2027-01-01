/**
 * Crossfoot v20.5.0 — LANDMARK 80th Enterprise Super-Engine:
 * Institutional Aviation Sustainable-Fuel (SAF) Biorefinery, IRA §45Z Clean-Fuel PTC & Airline Offtake Project-Finance Engine
 * (World Energy / LanzaJet / Montana Renewables / Neste SAF / DG Fuels / Gevo / Twelve E-SAF / United-Delta-IAG-DHL Offtakes).
 *
 * Deterministic SAF biorefinery & §45Z project-finance audit covering:
 *  - SAF-01A/B/C: Biorefinery Nameplate Throughput, Utilization (>= 85%) & MMgy Output Tie,
 *    Statutory IRA §45Z Clean-Fuel PTC Ceiling ($1.75 × (50 − CI) / 50) & Lifecycle CI (< 50 kg CO2e/MMBtu),
 *    Biorefinery EPC + Pre-Treatment CapEx Sum & Unit Capital Intensity ($/gal-yr) Benchmark
 *  - SAF-02A/B/C: Blended SAF Revenue Stack Tie (Jet-A + Green Premium + §45Z PTC + LCFS/RINs),
 *    Feedstock + Conversion O&M to Project CFADS Bridge & Construction Sources = Uses + Senior LTC (<= 65%)
 *  - SAF-03A/B/C: Biorefinery Project DSCR (>= 1.45x) & LLCR (>= 1.60x) Debt Sizing,
 *    DSRA Runway (>= 6 mos) & Airline Offtake WALT (>= 8 yrs & >= Senior Debt Tenor)
 *  - SAF-04A/B: Contracted Feedstock Supply Coverage (>= 80%) & Airline Take-or-Pay Offtake Coverage (>= 75%)
 *  - SAF-05A/B: Airline Offtaker Schedule Volume (MMgy), Share (100%) & Weighted Price Reconciliation,
 *    Investment-Grade Offtaker Mix (>= 70%) & Single-Offtaker Concentration Ceiling (<= 55%)
 *  - SAF-ERR / SAF-NEG: Fail-Closed Scoped Formula/Stale Gate & Physical/Statutory Bounds Gate
 */

import {
  CROSSFOOT_VERSION,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxWorkbookModel,
} from "./types.ts";
import { parseFinancialNumber } from "./decimal.ts";

export type SafCheckStatus = "PASS" | "WATCH" | "FAIL";
export type SafOverallStatus = "PASS" | "WATCH" | "FAIL" | "INCOMPLETE";

export interface SafCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface SafCheck {
  id: string;
  category:
    | "Throughput, Lifecycle CI, §45Z PTC & Biorefinery CapEx"
    | "SAF Revenue Stack, Feedstock Crush CFADS & Capital Stack"
    | "Project Debt Sizing (DSCR/LLCR), DSRA & Offtake Tenor"
    | "Feedstock Supply Security & Take-or-Pay Coverage"
    | "Airline Offtaker Credit & Concentration"
    | "Formula & Integrity Gate";
  title: string;
  status: SafCheckStatus;
  expected?: string;
  actual?: string;
  delta?: string;
  detail: string;
  refs: SafCellRef[];
}

export interface SafOfftakerRow {
  offtaker: string;
  offtakerGroup: string;
  creditRating?: string;
  isInvestmentGrade?: boolean;
  contractedMmgy?: number;
  pricePerGal?: number;
  sharePct?: number;
  refs: SafCellRef[];
}

export interface SafMetrics {
  nameplateCapacityMmgy?: number;
  utilizationPct?: number;
  annualSafOutputMmgy?: number;
  safYieldPct?: number;
  carbonIntensityScore?: number;
  statutory45zMaxPerGal?: number;
  claimed45zCreditPerGal?: number;
  epcBiorefineryCapex?: number;
  pretreatmentCapex?: number;
  totalProjectCapex?: number;
  unitCapexPerGalYr?: number;
  baseJetAPricePerGal?: number;
  safGreenPremiumPerGal?: number;
  envCreditsPerGal?: number;
  blendedSafPricePerGal?: number;
  annualFuelRevenue?: number;
  annual45zRevenue?: number;
  annualEnvCreditRevenue?: number;
  totalAnnualRevenue?: number;
  annualFeedstockExpense?: number;
  annualConversionOm?: number;
  projectCfads?: number;
  seniorProjectDebt?: number;
  doeGrantOrTaxCreditProceeds?: number;
  sponsorEquity?: number;
  totalFundingSources?: number;
  leverageLtcPct?: number;
  annualDebtService?: number;
  projectDscr?: number;
  llcr?: number;
  dsraBalance?: number;
  dsraMonths?: number;
  offtakeWaltYrs?: number;
  debtTenorYrs?: number;
  feedstockCoveragePct?: number;
  takeOrPayCoveragePct?: number;
  igOfftakerSharePct?: number;
  maxOfftakerSharePct?: number;
  maxOfftakerName?: string;
  safScore: number;
  safGrade: "A+" | "A" | "B" | "C" | "D" | "F";
}

export interface SafAuditOptions {
  /** Minimum biorefinery utilization % (default 85.0%; fail < 70.0%) */
  minUtilizationPct?: number;
  /** Maximum lifecycle Carbon Intensity in kg CO2e/MMBtu (statutory IRA §45Z cap = 50.0; default watch > 35.0, fail >= 50.0) */
  maxCarbonIntensity?: number;
  /** Maximum biorefinery unit CapEx per annual gallon in USD/EUR/GBP (default $12.00/gal-yr; fail > $20.00/gal-yr) */
  maxCapexPerGalYr?: number;
  /** Maximum senior project leverage LTC % (default 65.0%; fail > 80.0%) */
  maxLeverageLtcPct?: number;
  /** Minimum project DSCR (default 1.45x; fail < 1.20x) */
  minDscr?: number;
  /** Minimum LLCR (default 1.60x; fail < 1.30x) */
  minLlcr?: number;
  /** Minimum DSRA liquidity runway in months (default 6.0 mos; fail < 3.0 mos) */
  minDsraMos?: number;
  /** Minimum airline offtake WALT in years (default 8.0 yrs; fail < 4.0 yrs) */
  minOfftakeWaltYrs?: number;
  /** Minimum contracted feedstock supply coverage % (default 80.0%; fail < 55.0%) */
  minFeedstockCoveragePct?: number;
  /** Minimum contracted take-or-pay SAF offtake coverage % (default 75.0%; fail < 50.0%) */
  minTakeOrPayPct?: number;
  /** Minimum Investment-Grade airline/corporate offtaker share % (default 70.0%; fail < 45.0%) */
  minIgOfftakerPct?: number;
  /** Maximum single-offtaker concentration % (default 55.0%; fail > 80.0%) */
  maxSingleOfftakerPct?: number;
  /** Monetary materiality tolerance in base currency units (default 10,000; 0 = exact) */
  materiality?: number;
  /** Currency override (ISO-4217) */
  currency?: string;
}

export interface SafAuditReport {
  engineVersion: string;
  sourceName: string;
  sourceKind: "XLSX" | "PDF";
  currency: string;
  periodLabel: string;
  overallStatus: SafOverallStatus;
  passCount: number;
  watchCount: number;
  failCount: number;
  metrics: SafMetrics;
  offtakers: SafOfftakerRow[];
  checks: SafCheck[];
  warnings: string[];
  summary: string;
}

const VALID_CURRENCIES = new Set([
  "USD", "EUR", "GBP", "JPY", "AUD", "CAD", "NZD", "CHF", "INR", "KRW",
  "SEK", "NOK", "DKK", "HKD", "SGD", "CNY", "ZAR", "BRL", "MXN", "TWD",
  "PLN", "AED", "SAR",
]);

function cleanLabel(s: string): string {
  return s
    .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, " ")
    .replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "")
    .replace(/\s+/g, " ")
    .trim();
}

function mdCell(s: string, neutralizeFormula = false): string {
  const cleaned = cleanLabel(s)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/\|/g, "\\|")
    .replace(/`/g, "\\`")
    .replace(/\[/g, "\\[")
    .replace(/\]/g, "\\]");
  if (neutralizeFormula && /^[=+\-@\t\r]/.test(cleaned)) return `'${cleaned}`;
  return cleaned;
}

function ccySymbol(ccy: string): string {
  switch (ccy) {
    case "USD": return "$";
    case "EUR": return "€";
    case "GBP": return "£";
    case "JPY": return "¥";
    case "CAD": return "C$";
    case "AUD": return "A$";
    case "NZD": return "NZ$";
    case "HKD": return "HK$";
    case "SGD": return "S$";
    case "INR": return "₹";
    case "KRW": return "₩";
    case "CNY": return "CN¥";
    case "CHF": return "CHF ";
    case "BRL": return "R$";
    case "MXN": return "MX$";
    case "TWD": return "NT$";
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
    a >= 1e12 ? `${(a / 1e12).toFixed(2)}T` :
    a >= 1e9 ? `${(a / 1e9).toFixed(2)}B` :
    a >= 1e6 ? `${(a / 1e6).toFixed(2)}M` :
    a >= 1e3 ? `${(a / 1e3).toFixed(2)}K` :
    isZeroDec ? Math.round(a).toLocaleString("en-US") : a.toFixed(2);
  return `${neg ? "-" : ""}${sym}${body}`;
}

function fmtPct(v: number | undefined, dec = 1): string {
  return v !== undefined && Number.isFinite(v) ? `${v.toFixed(dec)}%` : "—";
}

function fmtMult(v: number | undefined, dec = 2): string {
  return v !== undefined && Number.isFinite(v) ? `${v.toFixed(dec)}x` : "—";
}

function detectCurrencyFromText(text: string): string | undefined {
  const mIso = text.match(/\b(USD|EUR|GBP|JPY|AUD|CAD|NZD|CHF|INR|KRW|SEK|NOK|DKK|HKD|SGD|CNY|ZAR|BRL|MXN|TWD|PLN|AED|SAR)\b/);
  if (mIso && VALID_CURRENCIES.has(mIso[1]!)) return mIso[1]!;
  if (/\bCA\$(?=$|\s|\d|\)|\/|[KMBTkmbt])|\bC\$(?=$|\s|\d|\)|\/|[KMBTkmbt])/.test(text)) return "CAD";
  if (/\bAU\$(?=$|\s|\d|\)|\/|[KMBTkmbt])|\bA\$(?=$|\s|\d|\)|\/|[KMBTkmbt])/.test(text)) return "AUD";
  if (/\bNZ\$(?=$|\s|\d|\)|\/|[KMBTkmbt])/.test(text)) return "NZD";
  if (/\bHK\$(?=$|\s|\d|\)|\/|[KMBTkmbt])/.test(text)) return "HKD";
  if (/\bS\$(?=$|\s|\d|\)|\/|[KMBTkmbt])/.test(text)) return "SGD";
  if (/\bR\$(?=$|\s|\d|\)|\/|[KMBTkmbt])/.test(text)) return "BRL";
  if (/\bMX\$(?=$|\s|\d|\)|\/|[KMBTkmbt])/.test(text)) return "MXN";
  if (/\bNT\$(?=$|\s|\d|\)|\/|[KMBTkmbt])/.test(text)) return "TWD";
  if (/\bCN[¥￥](?=$|\s|\d|\)|\/|[KMBTkmbt])/.test(text)) return "CNY";
  if (/€/.test(text)) return "EUR";
  if (/£/.test(text)) return "GBP";
  if (/¥|￥/.test(text)) return "JPY";
  if (/₹/.test(text)) return "INR";
  if (/₩/.test(text)) return "KRW";
  if (/\$/.test(text)) return "USD";
  return undefined;
}

const CCY_PREFIX_RE = "(?:(?:us|ca|au|nz|hk|s|c|a|r|mx|nt|cn)?[$€£¥₹₩]|\\b(?:usd|eur|gbp|cad|aud|nzd|chf|jpy|krw|cny|inr|sgd|hkd|brl|mxn|sek|nok|dkk|zar|twd|pln|aed|sar)\\b)";

function detectBannerScaleFromText(text: string): number | undefined {
  const low = text.toLowerCase();
  if (new RegExp(`\\bin\\s+(?:${CCY_PREFIX_RE}\\s+)?billions?\\b|\\(\\s*(?:in\\s+)?${CCY_PREFIX_RE}\\s*(?:billions?|bn|b)\\s*\\)|\\(\\s*(?:in\\s+)?billions?\\s*\\)`).test(low)) return 1e9;
  if (new RegExp(`\\bin\\s+(?:${CCY_PREFIX_RE}\\s+)?millions?\\b|\\(\\s*(?:in\\s+)?${CCY_PREFIX_RE}\\s*(?:millions?|mm|mn|m)\\s*\\)|\\(\\s*(?:in\\s+)?millions?\\s*\\)`).test(low)) return 1e6;
  if (new RegExp(`\\bin\\s+(?:${CCY_PREFIX_RE}\\s+)?(?:thousands?|'?000s?)\\b|\\(\\s*(?:in\\s+)?${CCY_PREFIX_RE}\\s*(?:thousands?|'?000s?|k)\\s*\\)|\\(\\s*(?:in\\s+)?(?:thousands?|'?000s?)\\s*\\)`).test(low)) return 1e3;
  if (new RegExp(`\\(\\s*(?:in\\s+(?:exact\\s+|whole\\s+)?(?:dollars|units|${CCY_PREFIX_RE})|exact\\s+dollars|whole\\s+dollars)\\s*\\)`).test(low)) return 1;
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

function extractSafUnit(raw: string): string | undefined {
  const m = raw.match(/(?:(?:¢|cents?|pence|(?<![a-z])p|(?:us|ca|au|nz|hk|s|c|a|r|mx|nt|cn)?[$€£¥₹₩]|usd|eur|gbp|cad|aud|nzd|chf|jpy|krw|cny|inr|sgd|hkd|brl|mxn)?\s*\/\s*(?:gal(?:lon)?(?:-yr|\/yr)?|l(?:iter|itre)?(?:-yr|\/yr)?|mt|t|tonne|bbl|mmbtu)\b|\b(?:mmgy|mgy|mgal|kgy|ktpa|mtpa|mml|kbd|bpd|gal(?:lons?)?(?:\/yr)?|kg\s*co2e?\/mmbtu|g\s*co2e?\/mj|years?|yrs?|months?|mos?)\b)/i);
  return m ? m[0].toLowerCase().replace(/\s+/g, "") : undefined;
}

function stripSafUnits(raw: string): string {
  return raw
    .replace(/(?:¢|cents?|pence|(?<![a-z])p|(?:us|ca|au|nz|hk|s|c|a|r|mx|nt|cn)?[$€£¥₹₩])?\s*\/\s*(?:gal(?:lon)?(?:-yr|\/yr)?|l(?:iter|itre)?(?:-yr|\/yr)?|mt|t|tonne|bbl|mmbtu|yr|year)\b/gi, "")
    .replace(/(\d)\s*(?:¢|cents?|pence)\b/gi, "$1")
    .replace(/\bkg\s*co2e?\s*\/\s*mmbtu\b|\bg\s*co2e?\s*\/\s*mj\b/gi, "")
    .replace(/(\d)\s*(?:mmgy|mgy|mgal|kgy|ktpa|mtpa|mml|kbd|bpd|gal(?:lons?)?|years?|yrs?|months?|mos?)\b/gi, "$1")
    .replace(/\b(?:mmgy|mgy|mgal|kgy|ktpa|mtpa|mml|kbd|bpd|gal(?:lons?)?|years?|yrs?|months?|mos?)\b/gi, "")
    .replace(/(\d)\s*x\b/gi, "$1")
    .replace(/\s+/g, " ")
    .trim();
}

/** Convert SAF volume units to MMgy (Million Gallons per Year). Jet-A/SAF density ~3.03 kg/gal => 1 ktpa ~ 0.330033 MMgy; 1 MML ~ 0.264172 MMgy; 1 kbd ~ 15.33 MMgy. */
function convertVolumeToMmgy(val: number, unitSrc: string): number {
  if (/\bmtpa\b/i.test(unitSrc)) return val * 330.033;
  if (/\bktpa\b/i.test(unitSrc)) return val * 0.330033;
  if (/\bmml\b|million\s+lit(?:er|re)s?\b/i.test(unitSrc)) return val * 0.264172;
  if (/\bkbd\b/i.test(unitSrc)) return val * 15.33;
  if (/\bbpd\b/i.test(unitSrc)) return val * 0.01533;
  if (/\bkgy\b|thousand\s+gal/i.test(unitSrc)) return val / 1000;
  if (/(?:\bgal(?:lons?)?\/yr\b|\bexact\s+gal)/i.test(unitSrc)) return val / 1e6;
  return val;
}

/** Convert per-unit fuel price ($/L, ¢/gal, $/MT, $/bbl) to $/gal. */
function convertPriceToPerGal(val: number, unitSrc: string): number {
  if (/(?:¢|cents?|pence|(?<![a-z])p)\s*\/\s*gal/i.test(unitSrc)) return val / 100;
  if (/\/\s*(?:l|liter|litre)(?:-yr|\/yr)?\b/i.test(unitSrc)) return val * 3.785411784;
  if (/\/\s*(?:mt|tonne|t)\b/i.test(unitSrc)) return val / 330.033;
  if (/\/\s*bbl\b/i.test(unitSrc)) return val / 42;
  return val;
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
    const rawUnit = extractSafUnit(trimmed);
    const cleaned = stripSafUnits(trimmed);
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
  // RT192-13: Aggregate airline subsidiaries & spelling variants ("United Airlines" + "United Cargo", "Delta Air Lines" + "Delta Airlines")!
  return cleanLabel(name)
    .toLowerCase()
    .replace(/\bair\s+lines?\b/gi, " ")
    .replace(/\b(?:llc|l\.l\.c\.|inc\.?|corp\.?|corporation|ltd\.?|limited|plc|co\.?|company|holdings?|group|airlines?|airways|aviation|cargo|express|freight|logistics|book[\s-]+and[\s-]+claim)\b/gi, " ")
    .replace(/[^a-z0-9]+/g, " ")
    .trim() || cleanLabel(name).toLowerCase();
}

function hasSafAnchor(corpus: string): boolean {
  // RT192-14: Strip negated / ineligible SAF & §45Z phrases (incl. "not a SAF", "no e-SAF", "without HEFA-SPK", "ineligible for §45Z") BEFORE checking anchors!
  const cleaned = corpus
    .toLowerCase()
    .replace(/(?:non|ex|anti)[\s-]+(?:e[\s-]*saf|saf|sustainable\s+aviation\s+fuel)\b|\b(?:no|not(?:\s+a)?|without|excluding|vs\.?|versus)\s+(?:e[\s-]*saf|saf(?:\s+(?:biorefinery|refinery|plant|production|output))?|sustainable\s+aviation\s+fuel|hefa[\s-]*spk|atj[\s-]*spk|ft[\s-]*spk)\b|\b(?:ineligible|not\s+eligible|disqualified)\s+for\s+(?:ira\s+)?(?:§\s*|section\s+)?45z\b|\b(?:no|without|excluding)\s+(?:ira\s+)?(?:§\s*|section\s+)?45z\b|\bsaf\s*(?::|=|eligible\s*:?|permitted\s*:?)\s*(?:no|false|n\/a|none)\b/gi, " ");
  const hasStrictSafAnchor =
    /(?:sustainable\s+aviation\s+fuel|\bsaf\s+(?:biorefinery|refinery|plant|facility|output|production|capacity|offtake|project|yield|green\s+premium|slate|credit|ptc|blend)|\be[\s-]*saf\b|hefa[\s-]*(?:spk|saf|biorefinery)|\bhefa\b(?=[^|]{0,40}sustainable\s+fuel)|alcohol[\s-]+to[\s-]+jet|\batj[\s-]+spk\b|\bft[\s-]+spk\b|fischer[\s-]+tropsch\s+(?:saf|ft[\s-]+spk)|§\s*45z|section\s+45z|45z\s+clean\s+fuel|lanzajet|world\s+energy\s+paramount|montana\s+renewables|dg\s+fuels|gevo\s+net[\s-]+zero|neste\s+saf)/i.test(cleaned);
  const isUnrelated =
    /(?:geothermal|enhanced\s+geothermal|offshore\s+wind|nuclear\s+smr|lng\s+liquefaction|ftth|fiber[\s-]+to[\s-]+the[\s-]+home|mortgage\s+warehouse|rmbs|semiconductor\s+fab|c[\s-]*pace|commercial\s+pace|utility[\s-]+scale\s+solar|solar\s+pv|crude\s+oil\s+refinery|conventional\s+refinery|coal[\s-]+to[\s-]+liquids|ethanol[\s-]+only)/i.test(cleaned) &&
    !hasStrictSafAnchor;
  if (isUnrelated) return false;

  let hits = 0;
  if (hasStrictSafAnchor) hits += 3;
  if (/(?:\bmmgy\b|biorefinery|carbon\s+intensity|\bci\s+score\b|co2e?\s*\/\s*mmbtu|feedstock|lcfs|\brin\b|\brins\b|jet[\s-]+a\b|green\s+premium|crush\s+(?:margin|spread)|hefa|atj|ft[\s-]+spk)/i.test(cleaned)) hits += 2;
  if (/(?:take[\s-]+or[\s-]+pay|airline\s+offtake|offtake\s+walt|nameplate|utilization|pre[\s-]*treatment)/i.test(cleaned)) hits += 1;
  if (/(?:cfads|dscr|llcr|dsra|ltc)/i.test(cleaned)) hits += 1;
  return hasStrictSafAnchor && hits >= 4;
}

interface ExtractedMetric {
  value: number;
  ref: SafCellRef;
  rawLabel: string;
}

interface ParsedSafSchedule {
  currency: string;
  periodLabel: string;
  hasAnchor: boolean;
  metrics: {
    nameplateCapacityMmgy?: ExtractedMetric;
    utilizationPct?: ExtractedMetric;
    annualSafOutputMmgy?: ExtractedMetric;
    safYieldPct?: ExtractedMetric;
    carbonIntensityScore?: ExtractedMetric;
    claimed45zCreditPerGal?: ExtractedMetric;
    epcBiorefineryCapex?: ExtractedMetric;
    pretreatmentCapex?: ExtractedMetric;
    totalProjectCapex?: ExtractedMetric;
    unitCapexPerGalYr?: ExtractedMetric;
    baseJetAPricePerGal?: ExtractedMetric;
    safGreenPremiumPerGal?: ExtractedMetric;
    envCreditsPerGal?: ExtractedMetric;
    blendedSafPricePerGal?: ExtractedMetric;
    annualFuelRevenue?: ExtractedMetric;
    annual45zRevenue?: ExtractedMetric;
    annualEnvCreditRevenue?: ExtractedMetric;
    totalAnnualRevenue?: ExtractedMetric;
    annualFeedstockExpense?: ExtractedMetric;
    annualConversionOm?: ExtractedMetric;
    projectCfads?: ExtractedMetric;
    seniorProjectDebt?: ExtractedMetric;
    doeGrantOrTaxCreditProceeds?: ExtractedMetric;
    sponsorEquity?: ExtractedMetric;
    totalFundingSources?: ExtractedMetric;
    leverageLtcPct?: ExtractedMetric;
    annualDebtService?: ExtractedMetric;
    projectDscr?: ExtractedMetric;
    llcr?: ExtractedMetric;
    dsraBalance?: ExtractedMetric;
    dsraMonths?: ExtractedMetric;
    offtakeWaltYrs?: ExtractedMetric;
    debtTenorYrs?: ExtractedMetric;
    feedstockCoveragePct?: ExtractedMetric;
    takeOrPayCoveragePct?: ExtractedMetric;
  };
  offtakers: SafOfftakerRow[];
  formulaErrors: SafCellRef[];
  staleCells: SafCellRef[];
  warnings: string[];
}

function classifySafMetricRow(
  rawLabel: string,
  val: number,
  isPctFmt: boolean,
  isAlreadyPctPoints: boolean,
  effectiveScale: number,
  inlineSuffixScaled: boolean,
  ref: SafCellRef,
  out: ParsedSafSchedule["metrics"],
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

  const setIfEmpty = (key: keyof ParsedSafSchedule["metrics"], v: number) => {
    if (out[key] === undefined) out[key] = { value: v, ref, rawLabel: lbl };
  };

  // 1. Throughput, Lifecycle CI, §45Z PTC & CapEx
  if (/(?:(?:biorefinery|plant|facility|saf)\s+utilization(?:\s+rate)?|nameplate\s+utilization)/i.test(low) && !isCovenantOrLimit && !/(?:cost|penalty|bonus|reserve|amount|shortfall|deficit|cushion|headroom|balance|\$|€|£)/i.test(low)) {
    setIfEmpty("utilizationPct", normalizePct(val, isPctFmt, isAlreadyPctPoints, 1.0, labelHasPct));
    return true;
  }
  if (/(?:(?:saf\s+(?:product\s+|slate\s+)?yield|jet\s+slate\s+yield|saf\s+selectivity))/i.test(low) && !isCovenantOrLimit && !/(?:cost|penalty|bonus|reserve|amount|shortfall|deficit|cushion|headroom|\$|€|£)/i.test(low)) {
    setIfEmpty("safYieldPct", normalizePct(val, isPctFmt, isAlreadyPctPoints, 1.0, labelHasPct));
    return true;
  }
  if (/(?:(?:nameplate|installed|design)\s+(?:saf\s+|biorefinery\s+)?capacity|biorefinery\s+nameplate(?:\s+capacity)?)/i.test(low) && !/(?:factor|%|cost|capex|\/gal|reserve|amount|\$|€|£|utilization)/i.test(low)) {
    const unitSrc = unitLow || low;
    setIfEmpty("nameplateCapacityMmgy", convertVolumeToMmgy(val, unitSrc));
    return true;
  }
  if (/(?:annual\s+(?:saf\s+)?(?:output|production|volume)|saf\s+(?:annual\s+)?(?:output|production|volume))/i.test(low) && !/(?:revenue|cost|price|value|%|share|coverage|\$|€|£)/i.test(low)) {
    const unitSrc = unitLow || low;
    setIfEmpty("annualSafOutputMmgy", convertVolumeToMmgy(val, unitSrc));
    return true;
  }
  if (/(?:(?:lifecycle\s+|greet\s+|corsia\s+)?carbon\s+intensity(?:\s+score)?|\bci\s+score\b|fuel\s+ci\b)/i.test(low) && !isCovenantOrLimit && !/(?:penalty|cost|credit|revenue|bonus|reserve|shortfall|deficit|\$|€|£)/i.test(low)) {
    const unitSrc = unitLow || low;
    // Convert g CO2e/MJ to kg CO2e/MMBtu if expressed in MJ (1 g/MJ = 1.055056 kg/MMBtu)
    const ci = /g\s*co2e?\s*\/\s*mj\b/i.test(unitSrc) ? val * 1.055056 : val;
    setIfEmpty("carbonIntensityScore", ci);
    return true;
  }
  if (/(?:(?:ira\s+)?(?:§\s*45z|section\s+45z|45z|clean\s+fuel)\s+(?:(?:clean\s+fuel\s+|saf\s+)?(?:ptc|tax\s+credit|credit)(?:\s+rate)?|rate))/i.test(low) && !isCovenantOrLimit && !/(?:revenue|proceeds|amount|total|value|carryforward|discount|term|bonus|transfer|%|pct|percent|in\s+(?:millions?|thousands?|billions?)|\(\s*(?:[$€£¥₹₩]|usd|eur|gbp)?\s*(?:m|mm|mn|k|bn|b|millions?|thousands?|billions?)\s*\))/i.test(low)) {
    const unitSrc = unitLow || low;
    setIfEmpty("claimed45zCreditPerGal", convertPriceToPerGal(val, unitSrc));
    return true;
  }
  if (
    /(?:(?:unit|installed|biorefinery|saf|project)(?:\s+(?:unit|installed|biorefinery|saf|project))?\s+capex\s*(?:\(\s*[^)]*\/\s*(?:gal(?:lon)?(?:-yr|\/yr)?|l(?:iter|itre)?(?:-yr|\/yr)?)\s*\)|(?:per|\/)\s*(?:annual\s+)?(?:gal(?:lon)?(?:-yr|\/yr)?|l(?:iter|itre)?(?:-yr|\/yr)?))|capex\s*(?:per|\/)\s*(?:annual\s+)?(?:gal(?:lon)?(?:-yr|\/yr)?|l(?:iter|itre)?(?:-yr|\/yr)?)|capital\s+intensity\s*\(\s*[^)]*\/\s*(?:gal|l))/i.test(low) &&
    !isCovenantOrLimit &&
    !/(?:reserve|shortfall|deficit|amount|balance|contingenc|\(\s*(?:[$€£¥₹₩]|usd|eur|gbp)?\s*(?:m|mm|mn|k|bn|b|millions?|thousands?)\s*\))/i.test(low)
  ) {
    const unitSrc = unitLow || low;
    setIfEmpty("unitCapexPerGalYr", convertPriceToPerGal(val, unitSrc));
    return true;
  }
  if (/(?:(?:biorefinery|core|process|isbl)\s+(?:epc\s+)?capex|epc\s+(?:biorefinery\s+)?capex)/i.test(low) && !/(?:per\s+|\/|gal|%|reserve)/i.test(low)) {
    setIfEmpty("epcBiorefineryCapex", moneyVal);
    return true;
  }
  if (/(?:(?:feedstock\s+)?pre[\s-]*treatment(?:\s*(?:&|and|\+)\s*(?:hydrogen|h2|osbl|utilities))?\s+(?:capex|cost)|osbl\s*(?:&|and|\+)?\s*(?:hydrogen|pre[\s-]*treatment)?\s*capex)/i.test(low) && !/(?:per\s+|\/|gal|%)/i.test(low)) {
    setIfEmpty("pretreatmentCapex", moneyVal);
    return true;
  }
  if (/(?:total\s+(?:project\s+|biorefinery\s+|installed\s+)?capex|total\s+project\s+(?:uses|cost))/i.test(low) && !/(?:per\s+|\/|gal|%)/i.test(low)) {
    setIfEmpty("totalProjectCapex", moneyVal);
    return true;
  }

  // 2. SAF Pricing, Revenue Stack, Feedstock Crush & CFADS
  if (/(?:(?:base\s+|benchmark\s+|conventional\s+)?jet[\s-]+a\s+(?:benchmark\s+)?(?:price|index))/i.test(low) && !isCovenantOrLimit && !/(?:escalat|growth|%|bps|revenue|amount)/i.test(low)) {
    setIfEmpty("baseJetAPricePerGal", convertPriceToPerGal(val, unitLow || low));
    return true;
  }
  if (/(?:(?:saf\s+)?green\s+premium|saf\s+offtake\s+premium)/i.test(low) && !isCovenantOrLimit && !/(?:escalat|growth|%|bps|revenue|amount|\(\s*[$€£¥]?\s*[mk]\s*\))/i.test(low)) {
    setIfEmpty("safGreenPremiumPerGal", convertPriceToPerGal(val, unitLow || low));
    return true;
  }
  if (/(?:(?:lcfs\s*(?:&|and|\+|\/)\s*rins?|rins?\s*(?:&|and|\+|\/)\s*lcfs|environmental\s+credits?|d4\s+rin)\s*(?:price|value|credit|rate)?(?:\s*\(\s*[^)]*\/\s*(?:gal|l)\s*\))?)/i.test(low) && !isCovenantOrLimit && !/(?:revenue|proceeds|amount|total|\(\s*(?:[$€£¥₹₩]|usd|eur|gbp)?\s*(?:m|mm|mn|k|bn|b|millions?|thousands?)\s*\))/i.test(low)) {
    setIfEmpty("envCreditsPerGal", convertPriceToPerGal(val, unitLow || low));
    return true;
  }
  if (/(?:(?:blended|all[\s-]+in|realized|total)\s+(?:saf\s+)?(?:selling\s+|offtake\s+|netback\s+)?price|saf\s+realized\s+price)/i.test(low) && !isCovenantOrLimit && !/(?:escalat|growth|%|bps|revenue|amount)/i.test(low)) {
    setIfEmpty("blendedSafPricePerGal", convertPriceToPerGal(val, unitLow || low));
    return true;
  }
  if (/(?:annual\s+(?:saf\s+|fuel\s+|offtake\s+)rev(?:enue)?|(?:saf|jet)\s+fuel\s+sales\s+rev(?:enue)?)/i.test(low) && !/(?:%|growth|margin|45z|ptc|lcfs|rin|credit)/i.test(low)) {
    setIfEmpty("annualFuelRevenue", moneyVal);
    return true;
  }
  if (/(?:annual\s+(?:§\s*45z\s+|45z\s+)?(?:ptc|tax\s+credit|credit)\s+(?:rev(?:enue)?|value|credits?)|§\s*45z\s+(?:ptc\s+)?rev(?:enue)?)/i.test(low) && !/(?:%|rate|\/gal|\/l)/i.test(low)) {
    setIfEmpty("annual45zRevenue", moneyVal);
    return true;
  }
  if (/(?:annual\s+(?:lcfs|rin|environmental\s+credit)(?:s|\s*(?:&|and|\+|\/)\s*rins?)?\s+rev(?:enue)?|(?:lcfs|rin)\s+credit\s+rev(?:enue)?)/i.test(low) && !/(?:%|rate|\/gal|\/l)/i.test(low)) {
    setIfEmpty("annualEnvCreditRevenue", moneyVal);
    return true;
  }
  if (/(?:total\s+(?:annual\s+)?(?:project\s+|biorefinery\s+|saf\s+)?rev(?:enue)?)/i.test(low) && !/(?:%|growth|margin)/i.test(low)) {
    setIfEmpty("totalAnnualRevenue", moneyVal);
    return true;
  }
  if (/(?:annual\s+feedstock\s+(?:cost|expense|purchases?)|total\s+feedstock\s+(?:cost|expense))/i.test(low) && !/(?:per\s+|\/|%|bps|escalat|coverage|tenor)/i.test(low)) {
    setIfEmpty("annualFeedstockExpense", moneyVal);
    return true;
  }
  if (/(?:annual\s+(?:(?:conversion|biorefinery|plant|hydrogen|h2|cash)(?:\s*(?:&|and|\+|\/)\s*(?:conversion|biorefinery|plant|hydrogen|h2|catalyst))?\s+)?(?:o&m|opex|operating\s+expense)|conversion\s+(?:&|and)\s+hydrogen\s+(?:o&m|opex)|^(?:cash\s+)?opex(?:\s*\([^)]*\))?$)/i.test(low) && !/(?:per\s+|\/|%|bps|escalat|indexation|growth)/i.test(low)) {
    setIfEmpty("annualConversionOm", moneyVal);
    return true;
  }
  if (/(?:(?:annual\s+|project\s+|biorefinery\s+)?cfads|cash\s+flow\s+available\s+for\s+debt\s+service)/i.test(low) && !/(?:%|margin|dscr|shortfall|deficit|cushion|headroom)/i.test(low)) {
    setIfEmpty("projectCfads", moneyVal);
    return true;
  }

  // 3. Capital Stack, Debt Sizing, DSRA & Offtake Tenor
  if (/(?:(?:project\s+)?(?:leverage|debt[\s-]+to[\s-]+capex|loan[\s-]+to[\s-]+cost|\bltc\b)(?:\s+ratio)?)/i.test(low) && !isCovenantOrLimit && !/(?:\$|€|£|usd|amount|balance|cushion|headroom|shortfall)/i.test(low)) {
    setIfEmpty("leverageLtcPct", normalizePct(val, isPctFmt, isAlreadyPctPoints, 1.0, labelHasPct));
    return true;
  }
  if (/(?:senior\s+(?:(?:project|biorefinery|term|doe\s+lpo)\s+){0,2}(?:debt|loan|facility)|doe\s+lpo\s+(?:title\s+17\s+)?(?:loan|debt))/i.test(low) && !/(?:%|rate|service|dscr|tenor|maturity|spread|interest)/i.test(low)) {
    setIfEmpty("seniorProjectDebt", moneyVal);
    return true;
  }
  if (/(?:(?:doe\s+grant|government\s+grant|tax\s+equity|§\s*45z\s+transfer|itc\s+transfer|grant\s*(?:&|and|\/)\s*tax\s+credit)\s+(?:proceeds|funding|contribution|equity|grant)?)/i.test(low) && !/(?:%|rate|\/gal)/i.test(low)) {
    setIfEmpty("doeGrantOrTaxCreditProceeds", moneyVal);
    return true;
  }
  if (/(?:sponsor\s+(?:cash\s+)?equity|developer\s+equity|strategic\s+airline\s+equity)/i.test(low) && !/(?:%|irr|return|tax\s+equity)/i.test(low)) {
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
  if (/(?:(?:project\s+|biorefinery\s+|saf\s+|min(?:imum)?\s+)?dscr|debt\s+service\s+coverage(?:\s+ratio)?)/i.test(low) && !isCovenantOrLimit && !/(?:shortfall|deficit|cure|cushion|headroom|reserve|amount|balance|\$|€|£)/i.test(low)) {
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
  if (/(?:(?:airline\s+)?offtake\s+(?:remaining\s+)?(?:term|tenor|walt)|(?:wa|weighted[\s-]+(?:average|avg\.?))\s+offtake\s+(?:term|tenor))/i.test(low) && !isCovenantOrLimit && !/(?:reserve|shortfall|deficit|cushion|headroom|amount|balance|\$|€|£)/i.test(low)) {
    const yrs = unitLow.startsWith("mo") || (!unitLow && /\bmos?\b|\bmonths?\b/i.test(low)) ? val / 12 : val;
    setIfEmpty("offtakeWaltYrs", yrs);
    return true;
  }
  if (/(?:(?:senior\s+)?debt\s+(?:term|tenor|maturity))/i.test(low) && !isCovenantOrLimit && !/(?:reserve|shortfall|deficit|amount|balance|\$|€|£)/i.test(low)) {
    const yrs = unitLow.startsWith("mo") || (!unitLow && /\bmos?\b|\bmonths?\b/i.test(low)) ? val / 12 : val;
    setIfEmpty("debtTenorYrs", yrs);
    return true;
  }

  // 4. Feedstock Supply & Take-or-Pay Offtake Coverage
  if (/(?:(?:contracted\s+)?feedstock\s+(?:supply\s+)?(?:coverage|secured|contracted))/i.test(low) && !isCovenantOrLimit && !/(?:cost|expense|amount|balance|shortfall|deficit|cushion|headroom|reserve|penalty|\$|€|£|tenor)/i.test(low)) {
    setIfEmpty("feedstockCoveragePct", normalizePct(val, isPctFmt, isAlreadyPctPoints, 1.0, labelHasPct));
    return true;
  }
  if (/(?:(?:contracted\s+)?(?:airline\s+)?take[\s-]+or[\s-]+pay\s+(?:offtake\s+)?(?:coverage|share|volume\s+share)|contracted\s+(?:saf\s+)?offtake\s+(?:coverage|share))/i.test(low) && !isCovenantOrLimit && !/(?:cost|expense|amount|balance|shortfall|deficit|cushion|headroom|reserve|penalty|\$|€|£|tenor)/i.test(low)) {
    setIfEmpty("takeOrPayCoveragePct", normalizePct(val, isPctFmt, isAlreadyPctPoints, 1.0, labelHasPct));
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

function parseSafWorkbook(wb: XlsxWorkbookModel, opts: SafAuditOptions): ParsedSafSchedule {
  const warnings: string[] = [];
  const formulaErrors: SafCellRef[] = [];
  const staleCells: SafCellRef[] = [];
  const metrics: ParsedSafSchedule["metrics"] = {};
  const offtakers: SafOfftakerRow[] = [];

  const corpusParts: string[] = [wb.fileName];
  const sheetFormulaErrors = new Map<string, SafCellRef[]>();
  const sheetStaleCells = new Map<string, SafCellRef[]>();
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
    // RT192-18: Scope relevantSheets strictly to SAF-specific terms (NOT generic "airline"/"feedstock" tabs like "Airline Peer Comps")!
    if (/(?:\bsaf\b|sustainable\s+aviation|biorefinery|§\s*45z|section\s+45z|\b45z\b|hefa|atj[\s-]*spk|ft[\s-]*spk|e[\s-]*saf)/i.test(sParts.join(" "))) {
      relevantSheets.add(sheet.name);
    }
  }
  const corpus = corpusParts.join(" | ");
  const hasAnchor = hasSafAnchor(corpus);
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

    type OfftakerColMap = { name: number; rating?: number; vol?: number; volUnitSrc?: string; price?: number; priceUnitSrc?: string; share?: number };
    let currentSectionScale = sheetScale;
    let inOfftakerTable = false;
    let oCols: OfftakerColMap | null = null;
    const sheetOfftakers: SafOfftakerRow[] = [];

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

      // RT192-02 + RT192-18: Require distinct name-header cell AND at least one distinct column-header cell (reject numeric-with-unit KPI values like "50.0 MMgy", exclude allocation/volume from nameCol, support bpd & $/bbl)!
      let candidateCols: OfftakerColMap | null = null;
      const hasNumericWithUnitCell = rowCells.some((c) => Boolean(parseCellNumeric(c)));
      if (allTextRow && !hasNumericWithUnitCell && rowCells.length >= 2 && !/\b(?:limit|cap|covenant|max(?:imum)?|min(?:imum)?)\b/i.test(rowText)) {
        let nameCol: number | undefined;
        let ratingCol: number | undefined;
        let volCol: number | undefined;
        let volUnitSrc = "";
        let priceCol: number | undefined;
        let priceUnitSrc = "";
        let shareCol: number | undefined;
        for (const c of rowCells) {
          const txt = cleanLabel(String(c.evaluatedValue ?? c.cachedValue ?? "")).toLowerCase();
          if (/(?:airline|offtaker|buyer|counterparty|carrier|customer|cargo)/i.test(txt) && !/(?:rating|share|%|mmgy|ktpa|mtpa|mml|kbd|bpd|volume|allocation|commitment|output|capacity|price|strike|\bgroup\b)/i.test(txt)) {
            if (nameCol === undefined) nameCol = c.col;
          } else if (/^(?:credit\s+)?rating$|(?:credit\s+rating|s&p|moody|fitch)/i.test(txt) && !/(?:airline|offtaker)/i.test(txt)) {
            if (ratingCol === undefined) ratingCol = c.col;
          } else if (/(?:price|strike|netback|\/gal|\/l\b|\/mt|\/tonne|\/bbl)/i.test(txt)) {
            if (priceCol === undefined) {
              priceCol = c.col;
              priceUnitSrc = txt;
            }
          } else if (/(?:\b(?:mmgy|mgy|ktpa|mtpa|mml|kbd|bpd|gal(?:lons?)?)\b|volume|commitment|allocation)/i.test(txt) && !/%|share|price|strike/i.test(txt)) {
            if (volCol === undefined) {
              volCol = c.col;
              volUnitSrc = txt;
            }
          } else if (/(?:share|mix|%|pct|weight)/i.test(txt) && !/price|strike/i.test(txt)) {
            if (shareCol === undefined) shareCol = c.col;
          }
        }
        const dataCols = [ratingCol, volCol, priceCol, shareCol].filter((x) => x !== undefined).length;
        if (nameCol !== undefined && dataCols >= 1) {
          candidateCols = { name: nameCol, rating: ratingCol, vol: volCol, volUnitSrc, price: priceCol, priceUnitSrc, share: shareCol };
        }
      }

      if (candidateCols) {
        if (sheetOfftakers.length > 0 || capturedPrimaryOfftakers) {
          inOfftakerTable = false;
          oCols = null;
          warnings.push(`Ignored secondary SAF offtaker schedule on sheet "${sheet.name}" (row ${r}) to avoid double-counting.`);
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
          /^(?:(?:portfolio|project|saf|airline|combined|grand)\s+)?(?:totals?|subtotals?|sum)\b(?:\s*[:/]|\s*$|\s+(?:saf|offtakers?|airlines?|contracted|mmgy|volume|all)\b)|^(?:all\s+(?:offtakers|airlines)|aggregate|weighted\s+(?:average|avg\.?))\b/i.test(nameStr);
        if (isTotalRow) {
          inOfftakerTable = false;
          oCols = null;
          continue;
        }
        const refs: SafCellRef[] = [];
        if (nameCell) refs.push({ sheet: sheet.name, address: nameCell.address, label: nameStr });
        let creditRating: string | undefined;
        let contractedMmgy: number | undefined;
        let pricePerGal: number | undefined;
        let sharePct: number | undefined;

        if (oCols.rating !== undefined) {
          const rc = sheet.cells.get(`${colNumToLetter(oCols.rating)}${r}`);
          const rv = cleanLabel(String(rc?.evaluatedValue ?? rc?.cachedValue ?? ""));
          if (rv) creditRating = rv;
        }
        if (oCols.vol !== undefined) {
          const vc = sheet.cells.get(`${colNumToLetter(oCols.vol)}${r}`);
          if (vc) {
            const p = parseCellNumeric(vc);
            if (p) {
              contractedMmgy = convertVolumeToMmgy(p.value, p.rawUnit || oCols.volUnitSrc || "");
              refs.push({ sheet: sheet.name, address: vc.address, label: `${nameStr} MMgy` });
            }
          }
        }
        if (oCols.price !== undefined) {
          const pc = sheet.cells.get(`${colNumToLetter(oCols.price)}${r}`);
          if (pc) {
            const p = parseCellNumeric(pc);
            if (p) pricePerGal = convertPriceToPerGal(p.value, p.rawUnit || oCols.priceUnitSrc || "");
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

        if (contractedMmgy !== undefined || sharePct !== undefined || pricePerGal !== undefined) {
          sheetOfftakers.push({
            offtaker: nameStr,
            offtakerGroup: normalizeOfftakerGroup(nameStr),
            creditRating,
            isInvestmentGrade: isInvestmentGradeRating(creditRating),
            contractedMmgy,
            pricePerGal,
            sharePct,
            refs,
          });
        }
        continue;
      }

      // Standard label -> numeric value row
      let labelCell: XlsxCellModel | undefined;
      for (const c of rowCells) {
        const v = c.evaluatedValue ?? c.cachedValue;
        if (typeof v === "string" && /[A-Za-z]/.test(v) && !parseCellNumeric(c)) {
          labelCell = c;
          break;
        }
      }
      if (!labelCell) continue;
      const rawLbl = String(labelCell.evaluatedValue ?? labelCell.cachedValue ?? "");
      let bestNum: { cell: XlsxCellModel; parsed: NonNullable<ReturnType<typeof parseCellNumeric>> } | undefined;
      for (const c of rowCells) {
        if (c.col <= labelCell.col) continue;
        const p = parseCellNumeric(c);
        if (p) {
          bestNum = { cell: c, parsed: p };
          break;
        }
      }
      if (!bestNum) continue;
      classifySafMetricRow(
        rawLbl,
        bestNum.parsed.value,
        bestNum.parsed.isPercentFmt,
        bestNum.parsed.isAlreadyPctPoints,
        currentSectionScale,
        bestNum.parsed.inlineSuffixScaled,
        { sheet: sheet.name, address: bestNum.cell.address, label: cleanLabel(rawLbl) },
        metrics,
        bestNum.parsed.rawUnit,
      );
    }

    if (sheetOfftakers.length > 0 && !capturedPrimaryOfftakers) {
      offtakers.push(...sheetOfftakers);
      capturedPrimaryOfftakers = true;
    }
  }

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
    warnings.push(`${unrelatedErrCount} formula error cell${unrelatedErrCount === 1 ? "" : "s"} detected on unrelated non-SAF sheet(s) (excluded from SAF Integrity Gate).`);
  }

  return { currency, periodLabel, hasAnchor, metrics, offtakers, formulaErrors, staleCells, warnings };
}

function parseSafPdf(pdf: PdfExtractionResult, opts: SafAuditOptions): ParsedSafSchedule {
  const warnings: string[] = [];
  const metrics: ParsedSafSchedule["metrics"] = {};
  const offtakers: SafOfftakerRow[] = [];

  const corpusParts: string[] = [pdf.fileName];
  for (const t of pdf.tables) {
    corpusParts.push(t.title, t.bannerText ?? "", ...t.headers);
    for (const r of t.rows) corpusParts.push(r.label);
  }
  for (const c of pdf.narrativeClaims) corpusParts.push(c.label, c.contextSnippet);
  const corpus = corpusParts.join(" | ");
  const hasAnchor = hasSafAnchor(corpus);
  const currency = (opts.currency && VALID_CURRENCIES.has(opts.currency.toUpperCase())
    ? opts.currency.toUpperCase()
    : detectCurrencyFromText(corpus)) ?? "USD";

  let periodLabel = "Current Project Close";
  const periodMatch = corpus.match(/\b((?:Q[1-4]\s*20\d{2})|(?:FY\s*20\d{2})|(?:20\d{2}[-/]\d{2}[-/]\d{2}))\b/i);
  if (periodMatch) periodLabel = periodMatch[1]!;

  const isNonBannerRow = (l: string) => {
    const lowL = l.toLowerCase();
    if (/\(\s*(?:(?:us|ca|au|nz|hk|s|c|a|r|mx|nt|cn)?[$€£¥₹₩]|usd|eur|gbp|cad|aud|nzd|chf|jpy|krw|cny|inr|sgd|hkd)?\s*(?:m|mm|mn|k|bn|b|millions?|thousands?|billions?)\s*\)/i.test(lowL)) {
      return false;
    }
    if (/(?:cost|expense|penalty|bonus|shortfall|deficit|cure|cushion|headroom|reserve|amount|balance|revenue|proceeds|value)\b/i.test(lowL) && !/\/\s*(?:gal(?:lon)?(?:-yr|\/yr)?|l(?:iter|itre)?(?:-yr|\/yr)?|mt|bbl|mmbtu|mj)\b/i.test(lowL)) {
      return false;
    }
    return /(?:utilization|saf\s+(?:product\s+|slate\s+)?yield|nameplate(?:\s+(?:saf|biorefinery))?\s+capacity|annual\s+(?:saf\s+)?(?:output|production|volume)|mmgy|ktpa|mtpa|carbon\s+intensity|\bci\s+score\b|(?:§\s*45z|section\s+45z|45z)[^|]*(?:ptc|credit|rate)|\/\s*(?:gal(?:lon)?(?:-yr|\/yr)?|l(?:iter|itre)?(?:-yr|\/yr)?|mt|bbl|mmbtu|mj)\b|jet[\s-]+a\s+(?:benchmark\s+)?price|green\s+premium|blended\s+(?:saf\s+)?price|leverage|\bltc\b|dscr|llcr|loan[\s-]+life\s+coverage|dsra\s+(?:runway|months?)|walt|offtake\s+(?:remaining\s+)?(?:term|tenor)|debt\s+(?:term|tenor|maturity)|feedstock\s+(?:supply\s+)?coverage|take[\s-]+or[\s-]+pay)/i.test(lowL);
  };

  // RT192-17: Require delimiters or end-of-string on unparenthesized fallback so "Terminal A3 Aviation" is never hijacked as Moody's "A3"!
  const extractPdfRating = (lbl: string): string | undefined => {
    const ratingTok = "(?:AAA|AA[+-]?|A[+-]?|BBB[+-]?|BB[+-]?|B[+-]?|CCC[+-]?|CC|C|D|Aaa|Aa[1-3]|A[1-3]|Baa[1-3]|Ba[1-3]|B[1-3]|Caa[1-3]?|Ca|NR|Unrated)";
    const paren = lbl.match(new RegExp(`\\(\\s*(${ratingTok}(?:\\s*[/,]\\s*${ratingTok})*)\\s*\\)`));
    if (paren) return paren[1];
    const trail = lbl.match(new RegExp(`(?:[-–—|:,]\\s*)(${ratingTok}(?:\\s*[/,]\\s*${ratingTok})*)\\s*$`));
    if (trail) return trail[1];
    const endTok = lbl.match(/\s(AAA|AA[+-]?|A[+-]|BBB[+-]?|BB[+-]?|B[+-]|CCC[+-]?|Aaa|Aa[1-3]|A[1-3]|Baa[1-3]|Ba[1-3]|B[1-3]|Caa[1-3]?|NR|Unrated)\s*$/);
    return endTok?.[1];
  };

  let capturedPrimaryPdfOfftakers = false;

  for (const table of pdf.tables) {
    const headerStr = `${table.title} ${table.bannerText ?? ""} ${table.headers.join(" ")}`;
    const explicitBanner = table.bannerScale !== undefined ? Number(table.bannerScale) : (detectBannerScaleFromText(headerStr) ?? 1);
    const isOfftakerTable =
      /(?:airline|offtaker|buyer|counterparty|carrier|cargo)/i.test(headerStr) &&
      /(?:mmgy|ktpa|mtpa|mml|kbd|bpd|volume|price|strike|\/bbl|\/tonne|share|%|rating)/i.test(headerStr);

    if (isOfftakerTable) {
      const headersLow = table.headers.map((h) => h.toLowerCase());
      const numericHeaders = headersLow.filter(
        (h) => !/(?:airline|offtaker|buyer|counterparty|carrier|customer|name|rating|s&p|moody|fitch|\bgroup\b)/i.test(h) || /(?:mmgy|ktpa|mtpa|mml|kbd|bpd|volume|price|strike|\/bbl|\/tonne|share|%)/i.test(h),
      );
      const volIdx = numericHeaders.findIndex((h) => /(?:\b(?:mmgy|mgy|ktpa|mtpa|mml|kbd|bpd|gal(?:lons?)?)\b|volume|commitment|allocation)/i.test(h) && !/%|share|price|strike/i.test(h));
      const volHdrUnit = volIdx >= 0 ? numericHeaders[volIdx]! : "";
      const priceIdx = numericHeaders.findIndex((h) => /(?:price|strike|netback|\/gal|\/l\b|\/mt|\/tonne|\/bbl)/i.test(h));
      const priceHdrUnit = priceIdx >= 0 ? numericHeaders[priceIdx]! : "";
      const shareIdx = numericHeaders.findIndex((h) => /(?:share|mix|%|pct|weight)/i.test(h) && !/price|strike/i.test(h));
      const tableOfftakers: SafOfftakerRow[] = [];

      for (const row of table.rows) {
        const lbl = cleanLabel(row.label);
        const isTotalRow =
          !lbl ||
          /^(?:(?:portfolio|project|saf|airline|combined|grand)\s+)?(?:totals?|subtotals?|sum)\b(?:\s*[:/]|\s*$|\s+(?:saf|offtakers?|airlines?|contracted|mmgy|volume|all)\b)|^(?:all\s+(?:offtakers|airlines)|aggregate|weighted\s+(?:average|avg\.?))\b/i.test(lbl);
        if (isTotalRow) continue;
        // RT192-01: Positional fallback MUST use 0-based row.cells[fallbackIdx] (NEVER colIndex === fallbackIdx because colIndex is 1-based)!
        const pickCell = (headerRe: RegExp, excludeRe: RegExp | null, fallbackIdx: number) => {
          const byHeader = row.cells.find((x) => {
            const ch = (x.colHeader ?? "").toLowerCase();
            return ch.length > 0 && headerRe.test(ch) && (!excludeRe || !excludeRe.test(ch));
          });
          if (byHeader) return byHeader;
          if (fallbackIdx < 0) return undefined;
          return row.cells[fallbackIdx];
        };
        const parsePdfCell = (c: typeof row.cells[number] | undefined) => {
          if (!c || c.parsed.isZeroDash) return undefined;
          let val = Number(c.parsed.valueMicro) / 1e6;
          const hasInline = c.scaleSource === "suffix" && c.parsed.scaleMultiplier > 1n;
          if (!hasInline && c.scaleSource === "banner" && c.appliedScale > 1n) val = val / Number(c.appliedScale);
          return { val, isAlreadyPct: c.parsed.isPercent, rawText: c.rawText };
        };
        const vol = parsePdfCell(pickCell(/(?:\b(?:mmgy|mgy|ktpa|mtpa|mml|kbd|bpd|gal(?:lons?)?)\b|volume|commitment|allocation)/i, /%|share|price|strike/i, volIdx));
        const pr = parsePdfCell(pickCell(/(?:price|strike|netback|\/gal|\/l\b|\/mt|\/tonne|\/bbl)/i, null, priceIdx));
        const sh = parsePdfCell(pickCell(/(?:share|mix|%|pct|weight)/i, /price|strike/i, shareIdx));
        const rating = extractPdfRating(lbl);
        const cleanName = lbl.replace(/\s*\([^)]*\)\s*$/, "").trim() || lbl;
        if (vol || sh || pr) {
          tableOfftakers.push({
            offtaker: cleanName,
            offtakerGroup: normalizeOfftakerGroup(cleanName),
            creditRating: rating,
            isInvestmentGrade: isInvestmentGradeRating(rating),
            contractedMmgy: vol ? convertVolumeToMmgy(vol.val, extractSafUnit(vol.rawText) || volHdrUnit) : undefined,
            pricePerGal: pr ? convertPriceToPerGal(pr.val, extractSafUnit(pr.rawText) || priceHdrUnit) : undefined,
            sharePct: sh ? normalizePct(sh.val, false, sh.isAlreadyPct) : undefined,
            refs: [{ sheet: `PDF p.${table.page}`, address: `Row ${row.rowIndex + 1}`, label: cleanName }],
          });
        }
      }
      if (tableOfftakers.length > 0) {
        if (!capturedPrimaryPdfOfftakers) {
          offtakers.push(...tableOfftakers);
          capturedPrimaryPdfOfftakers = true;
        } else {
          warnings.push(`Ignored secondary PDF SAF offtaker table on page ${table.page} to avoid double-counting.`);
        }
      }
      continue;
    }

    for (const row of table.rows) {
      const c = row.cells[0];
      if (!c || c.parsed.isZeroDash) continue;
      let rawVal = Number(c.parsed.valueMicro) / 1e6;
      const hasInlineSuffix = c.scaleSource === "suffix" && c.parsed.scaleMultiplier > 1n;
      const hasBannerApplied = !hasInlineSuffix && c.scaleSource === "banner" && c.appliedScale > 1n;
      const rowScaleHint = detectRowScaleHint(row.label);
      if (isNonBannerRow(row.label)) {
        if (hasBannerApplied) rawVal = rawVal / Number(c.appliedScale);
        classifySafMetricRow(
          row.label,
          rawVal,
          false,
          c.parsed.isPercent,
          1,
          true,
          { sheet: `PDF p.${table.page}`, address: `Row ${row.rowIndex + 1}`, label: cleanLabel(row.label) },
          metrics,
          extractSafUnit(c.rawText),
        );
      } else {
        if (hasBannerApplied && rowScaleHint !== undefined && rowScaleHint !== Number(c.appliedScale)) {
          rawVal = (rawVal / Number(c.appliedScale)) * rowScaleHint;
        }
        const effectiveScale = hasInlineSuffix || hasBannerApplied ? 1 : (rowScaleHint ?? explicitBanner);
        classifySafMetricRow(
          row.label,
          rawVal,
          false,
          c.parsed.isPercent,
          effectiveScale,
          hasInlineSuffix || hasBannerApplied,
          { sheet: `PDF p.${table.page}`, address: `Row ${row.rowIndex + 1}`, label: cleanLabel(row.label) },
          metrics,
          extractSafUnit(c.rawText),
        );
      }
    }
  }

  return { currency, periodLabel, hasAnchor, metrics, offtakers, formulaErrors: [], staleCells: [], warnings };
}

export function auditSafBiorefinery(
  source: XlsxWorkbookModel | PdfExtractionResult,
  opts: SafAuditOptions = {},
): SafAuditReport {
  const isPdf = "tables" in source;
  const parsed = isPdf ? parseSafPdf(source, opts) : parseSafWorkbook(source, opts);
  const ccy = parsed.currency;
  const m = parsed.metrics;
  const warnings = [...parsed.warnings];
  const checks: SafCheck[] = [];

  const minUtilPct = opts.minUtilizationPct ?? 85.0;
  const maxCiWatch = opts.maxCarbonIntensity ?? 35.0;
  const isLowUnitUsdLike = ccy === "USD" || ccy === "EUR" || ccy === "GBP" || ccy === "CHF" || ccy === "CAD" || ccy === "AUD" || ccy === "NZD" || ccy === "SGD";
  const maxCapexPerGalYr = opts.maxCapexPerGalYr ?? (isLowUnitUsdLike ? 12.0 : undefined);
  const maxLtcPct = opts.maxLeverageLtcPct ?? 65.0;
  const minDscr = opts.minDscr ?? 1.45;
  const minLlcr = opts.minLlcr ?? 1.60;
  const minDsraMos = opts.minDsraMos ?? 6.0;
  const minWaltYrs = opts.minOfftakeWaltYrs ?? 8.0;
  const minFeedCovPct = opts.minFeedstockCoveragePct ?? 80.0;
  const minTopCovPct = opts.minTakeOrPayPct ?? 75.0;
  const minIgPct = opts.minIgOfftakerPct ?? 70.0;
  const maxSingleOffPct = opts.maxSingleOfftakerPct ?? 55.0;
  const materiality = opts.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0 ? opts.materiality : 10_000;
  const tol = (refAmt: number) => (materiality === 0 ? Math.max(1e-4, Math.abs(refAmt) * 1e-6) : Math.max(materiality, Math.abs(refAmt) * 0.002));

  const metricCount = Object.values(m).filter((x) => x !== undefined).length;
  if (!parsed.hasAnchor || (metricCount === 0 && parsed.offtakers.length === 0)) {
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
      metrics: { safScore: 0, safGrade: "F" },
      offtakers: [],
      checks: [],
      warnings: ["No Aviation SAF Biorefinery / IRA §45Z project-finance schedule detected."],
      summary: "INCOMPLETE — No Aviation SAF Biorefinery / §45Z project-finance schedule detected.",
    };
  }

  // ── Formula & Stale-Cache Integrity Gate (SAF-ERR) ──
  if (parsed.formulaErrors.length > 0) {
    checks.push({
      id: "SAF-ERR",
      category: "Formula & Integrity Gate",
      title: "Fail-Closed Spreadsheet Formula Error Gate",
      status: "FAIL",
      expected: "0 formula errors",
      actual: `${parsed.formulaErrors.length} error cell${parsed.formulaErrors.length === 1 ? "" : "s"}`,
      detail: `Workbook contains unresolved Excel formula errors on SAF sheets (${parsed.formulaErrors.slice(0, 4).map((r) => `${r.sheet}!${r.address}`).join(", ")}).`,
      refs: parsed.formulaErrors.slice(0, 6),
    });
  } else if (parsed.staleCells.length > 0) {
    checks.push({
      id: "SAF-ERR",
      category: "Formula & Integrity Gate",
      title: "Stale Cached Formula Value Gate",
      status: "WATCH",
      expected: "0 stale cached cells",
      actual: `${parsed.staleCells.length} stale cell${parsed.staleCells.length === 1 ? "" : "s"}`,
      detail: `Detected ${parsed.staleCells.length} stale cached formula cell(s) on SAF sheets — recalculate workbook before closing.`,
      refs: parsed.staleCells.slice(0, 6),
    });
  }

  // ── Physical & Statutory Bounds Gate (SAF-NEG) ──
  const negViolations: string[] = [];
  const negRefs: SafCellRef[] = [];
  const checkNonNeg = (x: ExtractedMetric | undefined, label: string) => {
    if (x && x.value < 0) {
      negViolations.push(`${label} (${x.value})`);
      negRefs.push(x.ref);
    }
  };
  checkNonNeg(m.nameplateCapacityMmgy, "Nameplate Capacity");
  checkNonNeg(m.annualSafOutputMmgy, "Annual SAF Output");
  checkNonNeg(m.claimed45zCreditPerGal, "Claimed §45Z PTC");
  checkNonNeg(m.epcBiorefineryCapex, "Biorefinery EPC CapEx");
  checkNonNeg(m.pretreatmentCapex, "Pre-Treatment CapEx");
  checkNonNeg(m.totalProjectCapex, "Total Project CapEx");
  checkNonNeg(m.unitCapexPerGalYr, "Unit CapEx ($/gal-yr)");
  checkNonNeg(m.baseJetAPricePerGal, "Base Jet-A Price");
  checkNonNeg(m.safGreenPremiumPerGal, "SAF Green Premium");
  checkNonNeg(m.envCreditsPerGal, "Environmental Credits");
  checkNonNeg(m.blendedSafPricePerGal, "Blended SAF Price");
  checkNonNeg(m.annualFuelRevenue, "Annual Fuel Revenue");
  checkNonNeg(m.annual45zRevenue, "Annual §45Z Revenue");
  checkNonNeg(m.annualEnvCreditRevenue, "Annual Env Credit Revenue");
  checkNonNeg(m.totalAnnualRevenue, "Total Annual Revenue");
  checkNonNeg(m.annualFeedstockExpense, "Annual Feedstock Expense");
  checkNonNeg(m.annualConversionOm, "Annual Conversion O&M");
  checkNonNeg(m.seniorProjectDebt, "Senior Project Debt");
  checkNonNeg(m.doeGrantOrTaxCreditProceeds, "DOE Grant / Tax Credit Proceeds");
  checkNonNeg(m.sponsorEquity, "Sponsor Equity");
  checkNonNeg(m.totalFundingSources, "Total Funding Sources");
  checkNonNeg(m.annualDebtService, "Annual Debt Service");
  checkNonNeg(m.projectDscr, "Project DSCR");
  checkNonNeg(m.llcr, "LLCR");
  checkNonNeg(m.dsraBalance, "DSRA Balance");
  checkNonNeg(m.dsraMonths, "DSRA Months");
  checkNonNeg(m.offtakeWaltYrs, "Offtake WALT");
  checkNonNeg(m.debtTenorYrs, "Debt Tenor");

  if (m.utilizationPct && (m.utilizationPct.value < 0 || m.utilizationPct.value > 100)) {
    negViolations.push(`Utilization ${m.utilizationPct.value}% outside [0, 100%]`);
    negRefs.push(m.utilizationPct.ref);
  }
  if (m.safYieldPct && (m.safYieldPct.value < 0 || m.safYieldPct.value > 100)) {
    negViolations.push(`SAF Slate Yield ${m.safYieldPct.value}% outside [0, 100%]`);
    negRefs.push(m.safYieldPct.ref);
  }
  if (m.nameplateCapacityMmgy && m.annualSafOutputMmgy && m.annualSafOutputMmgy.value > m.nameplateCapacityMmgy.value * 1.005) {
    negViolations.push(`Annual SAF Output (${m.annualSafOutputMmgy.value.toFixed(1)} MMgy) exceeds Nameplate Capacity (${m.nameplateCapacityMmgy.value.toFixed(1)} MMgy)`);
    negRefs.push(m.annualSafOutputMmgy.ref);
  }
  if (m.carbonIntensityScore && (m.carbonIntensityScore.value < -150 || m.carbonIntensityScore.value > 150)) {
    negViolations.push(`Carbon Intensity ${m.carbonIntensityScore.value} kg CO2e/MMBtu outside [-150, 150]`);
    negRefs.push(m.carbonIntensityScore.ref);
  }
  if (m.leverageLtcPct && (m.leverageLtcPct.value < 0 || m.leverageLtcPct.value > 120)) {
    negViolations.push(`Leverage LTC ${m.leverageLtcPct.value}% outside [0, 120%]`);
    negRefs.push(m.leverageLtcPct.ref);
  }
  if (m.feedstockCoveragePct && (m.feedstockCoveragePct.value < 0 || m.feedstockCoveragePct.value > 150)) {
    negViolations.push(`Feedstock Coverage ${m.feedstockCoveragePct.value}% outside [0, 150%]`);
    negRefs.push(m.feedstockCoveragePct.ref);
  }
  if (m.takeOrPayCoveragePct && (m.takeOrPayCoveragePct.value < 0 || m.takeOrPayCoveragePct.value > 100)) {
    negViolations.push(`Take-or-Pay Coverage ${m.takeOrPayCoveragePct.value}% outside [0, 100%]`);
    negRefs.push(m.takeOrPayCoveragePct.ref);
  }
  for (const o of parsed.offtakers) {
    if (o.contractedMmgy !== undefined && o.contractedMmgy < 0) {
      negViolations.push(`Offtaker ${o.offtaker} negative MMgy`);
      if (o.refs[0]) negRefs.push(o.refs[0]);
    }
    if (o.pricePerGal !== undefined && o.pricePerGal < 0) {
      negViolations.push(`Offtaker ${o.offtaker} negative SAF price`);
      if (o.refs[0]) negRefs.push(o.refs[0]);
    }
    if (o.sharePct !== undefined && (o.sharePct < 0 || o.sharePct > 100)) {
      negViolations.push(`Offtaker ${o.offtaker} share ${o.sharePct}% outside [0, 100%]`);
      if (o.refs[0]) negRefs.push(o.refs[0]);
    }
  }
  if (negViolations.length > 0) {
    checks.push({
      id: "SAF-NEG",
      category: "Formula & Integrity Gate",
      title: "Physical & Statutory Bounds Integrity Gate",
      status: "FAIL",
      expected: "Valid non-negative balances & biorefinery physical bounds",
      actual: negViolations.slice(0, 3).join("; "),
      detail: `Impossible negative or physically invalid SAF biorefinery figures: ${negViolations.join("; ")}.`,
      refs: negRefs.slice(0, 6),
    });
  }

  // ── Category 1: Throughput, Lifecycle CI, §45Z PTC & Biorefinery CapEx ──
  // SAF-01A: Nameplate Throughput, Utilization Floor, Annual MMgy Tie & SAF Slate Yield
  const calcMmgy = m.nameplateCapacityMmgy && m.utilizationPct ? m.nameplateCapacityMmgy.value * (m.utilizationPct.value / 100) : undefined;
  const effUtil = m.utilizationPct?.value ?? (m.nameplateCapacityMmgy && m.annualSafOutputMmgy && m.nameplateCapacityMmgy.value > 0 ? (m.annualSafOutputMmgy.value / m.nameplateCapacityMmgy.value) * 100 : undefined);
  if ((m.nameplateCapacityMmgy && m.utilizationPct && m.annualSafOutputMmgy) || effUtil !== undefined || m.safYieldPct !== undefined) {
    const mmgyTol = calcMmgy !== undefined ? (materiality === 0 ? Math.max(1e-4, calcMmgy * 1e-4) : Math.max(0.25, calcMmgy * 0.005)) : 0.25;
    const tieBroken = calcMmgy !== undefined && m.annualSafOutputMmgy !== undefined && Math.abs(m.annualSafOutputMmgy.value - calcMmgy) > mmgyTol;
    const overNameplate = m.nameplateCapacityMmgy !== undefined && m.annualSafOutputMmgy !== undefined && m.annualSafOutputMmgy.value > m.nameplateCapacityMmgy.value * 1.005;
    const utilHard = minUtilPct < 85.0 ? Math.min(70.0, minUtilPct) : Math.max(70.0, minUtilPct - 15.0);
    const yieldFail = m.safYieldPct !== undefined && m.safYieldPct.value < 25.0;
    const yieldWatch = m.safYieldPct !== undefined && m.safYieldPct.value < 40.0;
    const status: SafCheckStatus =
      overNameplate || tieBroken || yieldFail || (effUtil !== undefined && effUtil < utilHard)
        ? "FAIL"
        : yieldWatch || (effUtil !== undefined && effUtil < minUtilPct)
          ? "WATCH"
          : "PASS";
    const refs: SafCellRef[] = [];
    if (m.annualSafOutputMmgy) refs.push(m.annualSafOutputMmgy.ref);
    if (m.nameplateCapacityMmgy) refs.push(m.nameplateCapacityMmgy.ref);
    if (m.utilizationPct) refs.push(m.utilizationPct.ref);
    if (m.safYieldPct) refs.push(m.safYieldPct.ref);
    const yieldSuffix = m.safYieldPct !== undefined ? ` · SAF Yield ${fmtPct(m.safYieldPct.value, 1)}` : "";
    checks.push({
      id: "SAF-01A",
      category: "Throughput, Lifecycle CI, §45Z PTC & Biorefinery CapEx",
      title: `Biorefinery Utilization (>= ${fmtPct(minUtilPct, 1)}), SAF Slate Yield & Annual Output (MMgy) Tie`,
      status,
      expected: calcMmgy !== undefined ? `${calcMmgy.toFixed(2)} MMgy (Util >= ${fmtPct(minUtilPct, 1)})` : `Util >= ${fmtPct(minUtilPct, 1)}`,
      actual: `${m.annualSafOutputMmgy !== undefined ? `${m.annualSafOutputMmgy.value.toFixed(2)} MMgy` : "—"}${effUtil !== undefined ? ` (Util ${fmtPct(effUtil, 1)})` : ""}${yieldSuffix}`,
      detail: overNameplate
        ? `Annual SAF Output (${m.annualSafOutputMmgy!.value.toFixed(2)} MMgy) exceeds Biorefinery Nameplate Capacity (${m.nameplateCapacityMmgy!.value.toFixed(2)} MMgy).`
        : tieBroken
          ? `Reported Annual SAF Output (${m.annualSafOutputMmgy!.value.toFixed(2)} MMgy) breaks against Nameplate × Utilization (${calcMmgy!.toFixed(2)} MMgy).`
          : yieldFail || yieldWatch
            ? `Low SAF slate selectivity (${fmtPct(m.safYieldPct!.value, 1)}) shifts output mix away from higher-margin jet fuel.`
            : status === "PASS"
              ? `Biorefinery throughput (${m.annualSafOutputMmgy !== undefined ? `${m.annualSafOutputMmgy.value.toFixed(2)} MMgy at ` : ""}${fmtPct(effUtil, 1)} utilization${yieldSuffix}) ties cleanly to nameplate design.`
              : `Sub-target biorefinery utilization (${fmtPct(effUtil, 1)}) erodes fixed-cost absorption and debt coverage.`,
      refs,
    });
  }

  // RT192-03: Statutory 26 U.S.C. §45Z(b)(2) & IRS Notice 2025-10: Emissions factor = max(0, round(((50 - CI) / 50) * 10) / 10);
  // USD statutory cap = $1.75 × emissions factor (only enforced in USD; non-USD enforces CI < 50 + emits FX note; CI >= 50 with $0 claimed emits WATCH not FAIL!)
  const statutory45zMaxPerGal =
    m.carbonIntensityScore !== undefined && ccy === "USD"
      ? Math.max(0, 1.75 * (Math.round(((50 - m.carbonIntensityScore.value) / 50) * 10) / 10))
      : undefined;
  if (m.carbonIntensityScore || m.claimed45zCreditPerGal) {
    const ci = m.carbonIntensityScore?.value;
    const claimed = m.claimed45zCreditPerGal?.value;
    const ciAbove50 = ci !== undefined && ci >= 50.0;
    const ciZeroClaim = ciAbove50 && claimed !== undefined && claimed <= 0;
    const ciIneligible = ciAbove50 && !ciZeroClaim;
    const ciWatch = (ci !== undefined && ci > maxCiWatch && ci < 50.0) || ciZeroClaim;
    const overStatutoryCap =
      ccy === "USD" &&
      claimed !== undefined &&
      ((statutory45zMaxPerGal !== undefined && claimed > statutory45zMaxPerGal + 0.02) ||
        (statutory45zMaxPerGal === undefined && claimed > 1.75 + 0.02));
    if (ccy !== "USD" && claimed !== undefined) {
      warnings.push(`US IRA §45Z dollar ceiling ($1.75/gal) skipped for ${ccy}-denominated model — verify FX conversion separately.`);
    }
    const status: SafCheckStatus = ciIneligible || overStatutoryCap ? "FAIL" : ciWatch ? "WATCH" : "PASS";
    const refs: SafCellRef[] = [];
    if (m.carbonIntensityScore) refs.push(m.carbonIntensityScore.ref);
    if (m.claimed45zCreditPerGal) refs.push(m.claimed45zCreditPerGal.ref);
    checks.push({
      id: "SAF-01B",
      category: "Throughput, Lifecycle CI, §45Z PTC & Biorefinery CapEx",
      title: "Statutory IRA §45Z Clean-Fuel PTC Ceiling ($1.75 × round0.1((50 − CI)/50)) & Lifecycle CI Gate (< 50 kg CO2e/MMBtu)",
      status,
      expected:
        ccy === "USD"
          ? statutory45zMaxPerGal !== undefined
            ? `CI < 50 · §45Z <= $${statutory45zMaxPerGal.toFixed(2)}/gal`
            : `CI < 50 · §45Z <= $1.75/gal`
          : `CI < 50 kg CO2e/MMBtu`,
      actual: `${ci !== undefined ? `CI ${ci.toFixed(1)}` : "CI —"}${claimed !== undefined ? ` · Claimed ${ccySymbol(ccy)}${claimed.toFixed(2)}/gal` : ""}`,
      detail: ciIneligible
        ? `STATUTORY INELIGIBILITY: Lifecycle CI (${ci!.toFixed(1)} kg CO2e/MMBtu) >= 50.0 threshold — fuel qualifies for $0.00/gal under IRA §45Z.`
        : ciZeroClaim
          ? `Lifecycle CI (${ci!.toFixed(1)} kg CO2e/MMBtu) >= 50.0 threshold with $0.00/gal §45Z claimed (compliant non-credit pathway).`
          : overStatutoryCap
            ? `STATUTORY §45Z OVERSTATEMENT: Claimed credit ($${claimed!.toFixed(2)}/gal) exceeds statutory ceiling ($${(statutory45zMaxPerGal ?? 1.75).toFixed(2)}/gal) for CI ${ci !== undefined ? ci.toFixed(1) : "—"}.`
            : status === "PASS"
              ? `Lifecycle CI (${ci !== undefined ? `${ci.toFixed(1)} kg CO2e/MMBtu` : "—"}) & claimed §45Z PTC (${claimed !== undefined ? `${ccySymbol(ccy)}${claimed.toFixed(2)}/gal` : "—"}) comply with statutory 26 U.S.C. §45Z limits.`
              : `Elevated lifecycle CI (${ci!.toFixed(1)} kg CO2e/MMBtu > ${maxCiWatch.toFixed(1)}) compresses IRA §45Z tax-credit monetization.`,
      refs,
    });
  }

  // SAF-01C: Biorefinery EPC + Pre-Treatment CapEx Sum & Unit Capital Intensity ($/gal-yr)
  const hasCapexParts = Boolean(m.epcBiorefineryCapex && m.pretreatmentCapex);
  const sumCapex = hasCapexParts ? m.epcBiorefineryCapex!.value + m.pretreatmentCapex!.value : undefined;
  const effTotalCapex = m.totalProjectCapex?.value ?? sumCapex;
  const calcPerGalYr =
    effTotalCapex !== undefined && m.nameplateCapacityMmgy && m.nameplateCapacityMmgy.value > 0
      ? effTotalCapex / (m.nameplateCapacityMmgy.value * 1e6)
      : undefined;
  const effPerGalYr = m.unitCapexPerGalYr?.value ?? calcPerGalYr;
  const capexSumBroken = hasCapexParts && m.totalProjectCapex !== undefined && Math.abs(m.totalProjectCapex.value - sumCapex!) > tol(Math.max(m.totalProjectCapex.value, sumCapex!));
  const perGalTol = calcPerGalYr !== undefined ? (materiality === 0 ? Math.max(1e-4, Math.abs(calcPerGalYr) * 1e-4) : Math.max(0.15, Math.abs(calcPerGalYr) * 0.005)) : 0.15;
  const perGalTieBroken = m.unitCapexPerGalYr && calcPerGalYr !== undefined && Math.abs(m.unitCapexPerGalYr.value - calcPerGalYr) > perGalTol;

  if (capexSumBroken || perGalTieBroken || (effPerGalYr !== undefined && maxCapexPerGalYr !== undefined)) {
    // RT192-19: Scale hardCap symmetrically with caller-supplied stricter threshold!
    const hardCap = maxCapexPerGalYr !== undefined ? (maxCapexPerGalYr < 12.0 ? maxCapexPerGalYr * 1.67 : Math.max(20.0, maxCapexPerGalYr + 8.0)) : Number.POSITIVE_INFINITY;
    const status: SafCheckStatus =
      capexSumBroken || perGalTieBroken || (effPerGalYr !== undefined && effPerGalYr > hardCap)
        ? "FAIL"
        : effPerGalYr !== undefined && maxCapexPerGalYr !== undefined && effPerGalYr > maxCapexPerGalYr
          ? "WATCH"
          : "PASS";
    const refs: SafCellRef[] = [];
    if (m.totalProjectCapex) refs.push(m.totalProjectCapex.ref);
    if (m.epcBiorefineryCapex) refs.push(m.epcBiorefineryCapex.ref);
    if (m.pretreatmentCapex) refs.push(m.pretreatmentCapex.ref);
    if (m.unitCapexPerGalYr) refs.push(m.unitCapexPerGalYr.ref);
    if (m.nameplateCapacityMmgy) refs.push(m.nameplateCapacityMmgy.ref);
    checks.push({
      id: "SAF-01C",
      category: "Throughput, Lifecycle CI, §45Z PTC & Biorefinery CapEx",
      title: `Biorefinery EPC + Pre-Treatment CapEx Sum & Capital Intensity (${maxCapexPerGalYr !== undefined ? `<= ${ccySymbol(ccy)}${maxCapexPerGalYr.toFixed(2)}/gal-yr` : "Tie"})`,
      status,
      expected: calcPerGalYr !== undefined ? `${ccySymbol(ccy)}${calcPerGalYr.toFixed(2)}/gal-yr` : "—",
      actual: effPerGalYr !== undefined ? `${ccySymbol(ccy)}${effPerGalYr.toFixed(2)}/gal-yr` : "—",
      detail: capexSumBroken
        ? `Total Project CapEx (${fmtMoney(m.totalProjectCapex!.value, ccy)}) breaks against Biorefinery EPC + Pre-Treatment CapEx (${fmtMoney(sumCapex, ccy)}).`
        : perGalTieBroken
          ? `Reported Unit CapEx (${ccySymbol(ccy)}${m.unitCapexPerGalYr!.value.toFixed(2)}/gal-yr) breaks against CapEx / Nameplate Gallons (${ccySymbol(ccy)}${calcPerGalYr!.toFixed(2)}/gal-yr).`
          : `Biorefinery unit capital intensity is ${ccySymbol(ccy)}${effPerGalYr!.toFixed(2)}/annual gal.`,
      refs,
    });
  }

  // ── Category 2: SAF Revenue Stack, Feedstock Crush CFADS & Capital Stack ──
  const hasPriceStack = m.baseJetAPricePerGal !== undefined && (m.safGreenPremiumPerGal !== undefined || m.claimed45zCreditPerGal !== undefined || m.envCreditsPerGal !== undefined);
  const sumPriceStack = hasPriceStack
    ? m.baseJetAPricePerGal!.value + (m.safGreenPremiumPerGal?.value ?? 0) + (m.claimed45zCreditPerGal?.value ?? 0) + (m.envCreditsPerGal?.value ?? 0)
    : undefined;
  const effBlendedPrice = m.blendedSafPricePerGal?.value ?? sumPriceStack;
  const priceTol = sumPriceStack !== undefined ? Math.max(0.03, Math.abs(sumPriceStack) * 0.005) : 0.03;
  const priceStackBroken = sumPriceStack !== undefined && m.blendedSafPricePerGal !== undefined && Math.abs(m.blendedSafPricePerGal.value - sumPriceStack) > priceTol;
  const expFuelRev = m.annualSafOutputMmgy && m.baseJetAPricePerGal ? m.annualSafOutputMmgy.value * 1e6 * (m.baseJetAPricePerGal.value + (m.safGreenPremiumPerGal?.value ?? 0)) : undefined;
  const exp45zRev = m.annualSafOutputMmgy && m.claimed45zCreditPerGal ? m.annualSafOutputMmgy.value * 1e6 * m.claimed45zCreditPerGal.value : undefined;
  const expEnvRev = m.annualSafOutputMmgy && m.envCreditsPerGal ? m.annualSafOutputMmgy.value * 1e6 * m.envCreditsPerGal.value : undefined;
  const expTotalRevFromBlended = m.annualSafOutputMmgy && effBlendedPrice !== undefined ? m.annualSafOutputMmgy.value * 1e6 * effBlendedPrice : undefined;
  const fuelRevBroken = expFuelRev !== undefined && m.annualFuelRevenue !== undefined && Math.abs(m.annualFuelRevenue.value - expFuelRev) > tol(Math.max(expFuelRev, m.annualFuelRevenue.value));
  const ptc45zRevBroken = exp45zRev !== undefined && m.annual45zRevenue !== undefined && Math.abs(m.annual45zRevenue.value - exp45zRev) > tol(Math.max(exp45zRev, m.annual45zRevenue.value));
  const envRevBroken = expEnvRev !== undefined && m.annualEnvCreditRevenue !== undefined && Math.abs(m.annualEnvCreditRevenue.value - expEnvRev) > tol(Math.max(expEnvRev, m.annualEnvCreditRevenue.value));
  const sumRevParts =
    m.annualFuelRevenue !== undefined
      ? m.annualFuelRevenue.value + (m.annual45zRevenue?.value ?? exp45zRev ?? 0) + (m.annualEnvCreditRevenue?.value ?? expEnvRev ?? 0)
      : undefined;
  const totRevPartsBroken = sumRevParts !== undefined && m.totalAnnualRevenue !== undefined && Math.abs(m.totalAnnualRevenue.value - sumRevParts) > tol(Math.max(sumRevParts, m.totalAnnualRevenue.value));
  const totRevBlendedBroken = expTotalRevFromBlended !== undefined && m.totalAnnualRevenue !== undefined && Math.abs(m.totalAnnualRevenue.value - expTotalRevFromBlended) > tol(Math.max(expTotalRevFromBlended, m.totalAnnualRevenue.value));

  if (priceStackBroken || (m.totalAnnualRevenue && (sumRevParts !== undefined || expTotalRevFromBlended !== undefined)) || (expFuelRev !== undefined && m.annualFuelRevenue) || (exp45zRev !== undefined && m.annual45zRevenue) || (expEnvRev !== undefined && m.annualEnvCreditRevenue)) {
    const ok = !priceStackBroken && !fuelRevBroken && !ptc45zRevBroken && !envRevBroken && !totRevPartsBroken && !totRevBlendedBroken;
    const refs: SafCellRef[] = [];
    if (m.totalAnnualRevenue) refs.push(m.totalAnnualRevenue.ref);
    if (m.annualFuelRevenue) refs.push(m.annualFuelRevenue.ref);
    if (m.annual45zRevenue) refs.push(m.annual45zRevenue.ref);
    if (m.annualEnvCreditRevenue) refs.push(m.annualEnvCreditRevenue.ref);
    if (m.blendedSafPricePerGal) refs.push(m.blendedSafPricePerGal.ref);
    if (m.annualSafOutputMmgy) refs.push(m.annualSafOutputMmgy.ref);
    const expTot = expTotalRevFromBlended ?? sumRevParts ?? ((expFuelRev ?? 0) + (exp45zRev ?? 0) + (expEnvRev ?? 0));
    const actTot = m.totalAnnualRevenue?.value ?? ((m.annualFuelRevenue?.value ?? 0) + (m.annual45zRevenue?.value ?? 0) + (m.annualEnvCreditRevenue?.value ?? 0));
    checks.push({
      id: "SAF-02A",
      category: "SAF Revenue Stack, Feedstock Crush CFADS & Capital Stack",
      title: "SAF Revenue Stack Reconciliation (Jet-A + Green Premium + §45Z PTC + LCFS/RINs)",
      status: ok ? "PASS" : "FAIL",
      expected: fmtMoney(expTot, ccy),
      actual: fmtMoney(actTot, ccy),
      delta: fmtMoney(actTot - expTot, ccy),
      detail: priceStackBroken
        ? `Blended SAF Price (${ccySymbol(ccy)}${m.blendedSafPricePerGal!.value.toFixed(2)}/gal) breaks against Jet-A + Green Premium + §45Z + LCFS/RINs (${ccySymbol(ccy)}${sumPriceStack!.toFixed(2)}/gal).`
        : fuelRevBroken
          ? `Annual Fuel Revenue (${fmtMoney(m.annualFuelRevenue!.value, ccy)}) breaks against Output × (Jet-A + Premium) (${fmtMoney(expFuelRev, ccy)}).`
          : ptc45zRevBroken
            ? `Annual §45Z Revenue (${fmtMoney(m.annual45zRevenue!.value, ccy)}) breaks against Output × §45Z PTC (${fmtMoney(exp45zRev, ccy)}).`
            : envRevBroken
              ? `Annual LCFS/RIN Revenue (${fmtMoney(m.annualEnvCreditRevenue!.value, ccy)}) breaks against Output × Env Credits (${fmtMoney(expEnvRev, ccy)}).`
              : totRevPartsBroken
                ? `Total Annual Revenue (${fmtMoney(m.totalAnnualRevenue!.value, ccy)}) breaks against Fuel + §45Z + LCFS/RINs (${fmtMoney(sumRevParts, ccy)}).`
                : totRevBlendedBroken
                  ? `Total Annual Revenue (${fmtMoney(m.totalAnnualRevenue!.value, ccy)}) breaks against Output × Blended SAF Price (${fmtMoney(expTotalRevFromBlended, ccy)}).`
                  : `Total SAF biorefinery revenue stack (${fmtMoney(actTot, ccy)}) ties cleanly to MMgy volume, Jet-A + green premium, §45Z PTC & environmental credits.`,
      refs,
    });
  }

  // SAF-02B: Feedstock + Conversion O&M to Project CFADS Bridge
  const effRev =
    m.totalAnnualRevenue?.value ??
    (m.annualFuelRevenue !== undefined
      ? m.annualFuelRevenue.value + (m.annual45zRevenue?.value ?? 0) + (m.annualEnvCreditRevenue?.value ?? 0)
      : undefined);
  if (effRev !== undefined && m.annualFeedstockExpense && m.projectCfads) {
    const expCfads = effRev - m.annualFeedstockExpense.value - (m.annualConversionOm?.value ?? 0);
    const actCfads = m.projectCfads.value;
    const delta = actCfads - expCfads;
    const ok = m.annualFeedstockExpense.value >= 0 && (m.annualConversionOm?.value ?? 0) >= 0 && Math.abs(delta) <= tol(Math.max(Math.abs(expCfads), effRev));
    // RT192-16: If conversion O&M was not extracted and actual CFADS is lower than Rev - Feedstock, emit WATCH instead of hard-FAILing assuming $0 OpEx!
    const omittedOmWatch = !ok && !m.annualConversionOm && actCfads < expCfads && actCfads >= 0;
    const refs = [m.projectCfads.ref, m.annualFeedstockExpense.ref];
    if (m.totalAnnualRevenue) refs.push(m.totalAnnualRevenue.ref);
    else {
      if (m.annualFuelRevenue) refs.push(m.annualFuelRevenue.ref);
      if (m.annual45zRevenue) refs.push(m.annual45zRevenue.ref);
      if (m.annualEnvCreditRevenue) refs.push(m.annualEnvCreditRevenue.ref);
    }
    if (m.annualConversionOm) refs.push(m.annualConversionOm.ref);
    checks.push({
      id: "SAF-02B",
      category: "SAF Revenue Stack, Feedstock Crush CFADS & Capital Stack",
      title: "Project CFADS Bridge (Total Revenue − Feedstock − Conversion/H2 O&M = CFADS)",
      status: ok ? "PASS" : omittedOmWatch ? "WATCH" : "FAIL",
      expected: fmtMoney(expCfads, ccy),
      actual: fmtMoney(actCfads, ccy),
      delta: fmtMoney(delta, ccy),
      detail: ok
        ? `Biorefinery CFADS (${fmtMoney(actCfads, ccy)}) reconciles cleanly to Total Revenue minus feedstock & conversion/H2 O&M.`
        : omittedOmWatch
          ? `Biorefinery CFADS (${fmtMoney(actCfads, ccy)}) sits ${fmtMoney(Math.abs(delta), ccy)} below Revenue − Feedstock (${fmtMoney(expCfads, ccy)}); no explicit Conversion O&M line was extracted.`
          : `Biorefinery CFADS (${fmtMoney(actCfads, ccy)}) breaks against Revenue − Feedstock − O&M (${fmtMoney(expCfads, ccy)}) by ${fmtMoney(delta, ccy)}.`,
      refs,
    });
  }

  // SAF-02C: Construction Sources = Uses Tie & Senior Debt LTC Ceiling
  const sumSources =
    m.seniorProjectDebt || m.doeGrantOrTaxCreditProceeds || m.sponsorEquity
      ? (m.seniorProjectDebt?.value ?? 0) + (m.doeGrantOrTaxCreditProceeds?.value ?? 0) + (m.sponsorEquity?.value ?? 0)
      : undefined;
  const srcPartsBroken = sumSources !== undefined && m.totalFundingSources !== undefined && Math.abs(m.totalFundingSources.value - sumSources) > tol(Math.max(sumSources, m.totalFundingSources.value));
  const suActual = m.totalFundingSources?.value ?? sumSources;
  const suBroken = effTotalCapex !== undefined && suActual !== undefined && Math.abs(suActual - effTotalCapex) > tol(Math.max(effTotalCapex, suActual));
  const calcLtc = m.seniorProjectDebt && effTotalCapex && effTotalCapex > 0 ? (m.seniorProjectDebt.value / effTotalCapex) * 100 : undefined;
  const effLtc = m.leverageLtcPct?.value ?? calcLtc;
  const ltcTieBroken = m.leverageLtcPct && calcLtc !== undefined && Math.abs(m.leverageLtcPct.value - calcLtc) > 0.5;
  if (srcPartsBroken || suBroken || effLtc !== undefined) {
    const ltcHard = maxLtcPct + 15.0;
    const status: SafCheckStatus =
      srcPartsBroken || suBroken || ltcTieBroken || (effLtc !== undefined && effLtc > ltcHard)
        ? "FAIL"
        : effLtc !== undefined && effLtc > maxLtcPct
          ? "WATCH"
          : "PASS";
    const refs: SafCellRef[] = [];
    if (m.totalFundingSources) refs.push(m.totalFundingSources.ref);
    if (m.seniorProjectDebt) refs.push(m.seniorProjectDebt.ref);
    if (m.doeGrantOrTaxCreditProceeds) refs.push(m.doeGrantOrTaxCreditProceeds.ref);
    if (m.sponsorEquity) refs.push(m.sponsorEquity.ref);
    if (m.totalProjectCapex) refs.push(m.totalProjectCapex.ref);
    if (m.leverageLtcPct) refs.push(m.leverageLtcPct.ref);
    checks.push({
      id: "SAF-02C",
      category: "SAF Revenue Stack, Feedstock Crush CFADS & Capital Stack",
      title: `Construction Sources = Uses Tie & Senior Debt LTC (<= ${fmtPct(maxLtcPct, 1)})`,
      status,
      expected: `${effTotalCapex !== undefined ? fmtMoney(effTotalCapex, ccy) : "—"} · LTC <= ${fmtPct(maxLtcPct, 1)}`,
      actual: `${suActual !== undefined ? fmtMoney(suActual, ccy) : "—"} · LTC ${fmtPct(effLtc, 1)}`,
      detail: srcPartsBroken
        ? `Total Funding Sources (${fmtMoney(m.totalFundingSources!.value, ccy)}) breaks against Senior Debt + Grants/Tax Credits + Sponsor Equity (${fmtMoney(sumSources, ccy)}).`
        : suBroken
          ? `Funding Sources (${fmtMoney(suActual, ccy)}) breaks against Total Project CapEx Uses (${fmtMoney(effTotalCapex, ccy)}).`
          : ltcTieBroken
            ? `Reported Leverage LTC (${fmtPct(m.leverageLtcPct!.value, 1)}) breaks against Senior Debt / CapEx (${fmtPct(calcLtc, 1)}).`
            : status === "PASS"
              ? `Biorefinery construction capital stack (${fmtMoney(suActual ?? effTotalCapex, ccy)}) & Senior LTC (${fmtPct(effLtc, 1)}) reconcile cleanly.`
              : `Elevated Senior Debt LTC (${fmtPct(effLtc, 1)}) leaves thin equity cushion for first-of-a-kind biorefinery ramp risk.`,
      refs,
    });
  }

  // ── Category 3: Project Debt Sizing (DSCR/LLCR), DSRA & Offtake Tenor ──
  const calcDscr = m.projectCfads && m.annualDebtService && m.annualDebtService.value > 0 ? m.projectCfads.value / m.annualDebtService.value : undefined;
  const effDscr = m.projectDscr?.value ?? calcDscr;
  if (effDscr !== undefined || m.llcr) {
    const dscrTieBroken = m.projectDscr && calcDscr !== undefined && Math.abs(m.projectDscr.value - calcDscr) > 0.03;
    const dscrHardFloor = minDscr > 1.45 ? Math.max(1.20, minDscr - 0.25) : Math.min(1.20, minDscr);
    const llcrHardFloor = minLlcr > 1.60 ? Math.max(1.30, minLlcr - 0.30) : Math.min(1.30, minLlcr);
    const dscrFail = Boolean(dscrTieBroken) || (effDscr !== undefined && effDscr < dscrHardFloor);
    const dscrWatch = effDscr !== undefined && effDscr < minDscr;
    const llcrFail = m.llcr !== undefined && m.llcr.value < llcrHardFloor;
    const llcrWatch = m.llcr !== undefined && m.llcr.value < minLlcr;
    const status: SafCheckStatus = dscrFail || llcrFail ? "FAIL" : dscrWatch || llcrWatch ? "WATCH" : "PASS";
    const refs: SafCellRef[] = [];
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
      id: "SAF-03A",
      category: "Project Debt Sizing (DSCR/LLCR), DSRA & Offtake Tenor",
      title: `Biorefinery Debt Coverage (DSCR >= ${fmtMult(minDscr)}, LLCR >= ${fmtMult(minLlcr)})`,
      status,
      expected: `DSCR >= ${fmtMult(minDscr)} · LLCR >= ${fmtMult(minLlcr)}`,
      actual: parts.join(" · "),
      detail: dscrTieBroken
        ? `Reported DSCR (${fmtMult(m.projectDscr!.value)}) breaks against CFADS / Debt Service (${fmtMult(calcDscr)}).`
        : status === "PASS"
          ? `Biorefinery debt coverage (${parts.join(", ")}) clears DOE LPO & project-finance sizing covenants.`
          : `SAF project debt coverage shortfall (${parts.join(", ")}) breaches senior term-loan sizing covenants.`,
      refs,
    });
  }

  // SAF-03B: DSRA Liquidity Runway
  const calcDsraMos = m.dsraBalance && m.annualDebtService && m.annualDebtService.value > 0 ? (m.dsraBalance.value / m.annualDebtService.value) * 12 : undefined;
  const effDsraMos = m.dsraMonths?.value ?? calcDsraMos;
  if (effDsraMos !== undefined) {
    const tieBroken = m.dsraMonths && calcDsraMos !== undefined && Math.abs(m.dsraMonths.value - calcDsraMos) > 0.4;
    const hardFloor = minDsraMos > 6.0 ? minDsraMos * 0.5 : Math.min(3.0, minDsraMos);
    const status: SafCheckStatus = tieBroken || effDsraMos < hardFloor ? "FAIL" : effDsraMos < minDsraMos ? "WATCH" : "PASS";
    const refs: SafCellRef[] = [];
    if (m.dsraMonths) refs.push(m.dsraMonths.ref);
    if (m.dsraBalance) refs.push(m.dsraBalance.ref);
    if (m.annualDebtService) refs.push(m.annualDebtService.ref);
    checks.push({
      id: "SAF-03B",
      category: "Project Debt Sizing (DSCR/LLCR), DSRA & Offtake Tenor",
      title: `Debt Service Reserve Account (DSRA) Runway (>= ${minDsraMos.toFixed(0)} mos)`,
      status,
      expected: calcDsraMos !== undefined ? `${calcDsraMos.toFixed(1)} mos (>= ${minDsraMos.toFixed(0)} mos)` : `>= ${minDsraMos.toFixed(0)} mos`,
      actual: `${(m.dsraMonths?.value ?? effDsraMos).toFixed(1)} mos`,
      detail: tieBroken
        ? `Reported DSRA runway (${m.dsraMonths!.value.toFixed(1)} mos) breaks against DSRA Balance / Debt Service (${calcDsraMos!.toFixed(1)} mos).`
        : status === "PASS"
          ? `DSRA liquidity reserve (${effDsraMos.toFixed(1)} months) covers catalyst turnarounds and feedstock working-capital swings.`
          : `Thin DSRA liquidity (${effDsraMos.toFixed(1)} months) increases default risk during hydrotreating catalyst turnarounds.`,
      refs,
    });
  }

  // SAF-03C: Airline Offtake WALT vs Senior Debt Maturity
  if (m.offtakeWaltYrs) {
    const walt = m.offtakeWaltYrs.value;
    const tenor = m.debtTenorYrs?.value;
    const merchantTailBreach = tenor !== undefined && walt + 1e-6 < tenor;
    const hardFloor = minWaltYrs > 8.0 ? minWaltYrs * 0.5 : Math.min(4.0, minWaltYrs);
    const status: SafCheckStatus = merchantTailBreach || walt < hardFloor ? "FAIL" : walt < minWaltYrs ? "WATCH" : "PASS";
    const refs = [m.offtakeWaltYrs.ref];
    if (m.debtTenorYrs) refs.push(m.debtTenorYrs.ref);
    checks.push({
      id: "SAF-03C",
      category: "Project Debt Sizing (DSCR/LLCR), DSRA & Offtake Tenor",
      title: `Airline Offtake Tenor (WALT >= ${minWaltYrs.toFixed(0)} yrs & >= Debt Maturity)`,
      status,
      expected: tenor !== undefined ? `>= ${Math.max(minWaltYrs, tenor).toFixed(1)} yrs (Debt Tenor ${tenor.toFixed(1)} yrs)` : `>= ${minWaltYrs.toFixed(0)} yrs`,
      actual: `${walt.toFixed(1)} yrs${tenor !== undefined ? ` (Debt ${tenor.toFixed(1)} yrs)` : ""}`,
      detail: merchantTailBreach
        ? `MERCHANT TAIL BREACH: Airline Offtake WALT (${walt.toFixed(1)} yrs) expires before Senior Debt Maturity (${tenor!.toFixed(1)} yrs).`
        : status === "PASS"
          ? `Contracted airline SAF offtake tenor (${walt.toFixed(1)} yrs) fully covers senior project debt amortization.`
          : `Short airline offtake tenor (${walt.toFixed(1)} yrs) exposes tail debt service to merchant SAF premium compression.`,
      refs,
    });
  }

  // ── Category 4: Feedstock Supply Security & Take-or-Pay Coverage ──
  if (m.feedstockCoveragePct) {
    const fc = m.feedstockCoveragePct.value;
    const hardFloor = Math.min(55.0, minFeedCovPct);
    const status: SafCheckStatus = fc < hardFloor ? "FAIL" : fc < minFeedCovPct ? "WATCH" : "PASS";
    checks.push({
      id: "SAF-04A",
      category: "Feedstock Supply Security & Take-or-Pay Coverage",
      title: `Contracted Feedstock Supply Coverage (>= ${fmtPct(minFeedCovPct, 0)})`,
      status,
      expected: `>= ${fmtPct(minFeedCovPct, 0)}`,
      actual: fmtPct(fc, 1),
      detail:
        status === "PASS"
          ? `Contracted low-CI feedstock supply (${fmtPct(fc, 1)} of nameplate demand) mitigates UCO/tallow/ethanol procurement squeeze.`
          : `Insufficient contracted feedstock coverage (${fmtPct(fc, 1)}) exposes biorefinery crush margin to spot lipid/ethanol spikes.`,
      refs: [m.feedstockCoveragePct.ref],
    });
  }

  if (m.takeOrPayCoveragePct) {
    const tp = m.takeOrPayCoveragePct.value;
    const hardFloor = Math.min(50.0, minTopCovPct);
    const status: SafCheckStatus = tp < hardFloor ? "FAIL" : tp < minTopCovPct ? "WATCH" : "PASS";
    checks.push({
      id: "SAF-04B",
      category: "Feedstock Supply Security & Take-or-Pay Coverage",
      title: `Airline Take-or-Pay SAF Offtake Coverage (>= ${fmtPct(minTopCovPct, 0)})`,
      status,
      expected: `>= ${fmtPct(minTopCovPct, 0)}`,
      actual: fmtPct(tp, 1),
      detail:
        status === "PASS"
          ? `Long-term airline take-or-pay coverage (${fmtPct(tp, 1)} of SAF output) anchors bankable project revenue.`
          : `Low take-or-pay airline offtake coverage (${fmtPct(tp, 1)}) leaves excessive merchant SAF volume risk.`,
      refs: [m.takeOrPayCoveragePct.ref],
    });
  }

  // ── Category 5: Airline Offtaker Credit & Concentration ──
  let igOfftakerSharePct: number | undefined;
  let maxOfftakerSharePct: number | undefined;
  let maxOfftakerName: string | undefined;

  if (parsed.offtakers.length > 0) {
    const sumMmgy = parsed.offtakers.reduce((a, b) => a + (b.contractedMmgy ?? 0), 0);
    const hasVol = parsed.offtakers.some((o) => o.contractedMmgy !== undefined);
    const allHaveVol = parsed.offtakers.every((o) => o.contractedMmgy !== undefined);
    const hasShare = parsed.offtakers.some((o) => o.sharePct !== undefined);
    const rowBreaks: string[] = [];
    for (const o of parsed.offtakers) {
      if (allHaveVol && o.contractedMmgy !== undefined && sumMmgy > 0) {
        const calcSh = (o.contractedMmgy / sumMmgy) * 100;
        if (o.sharePct === undefined) o.sharePct = calcSh;
        else if (Math.abs(o.sharePct - calcSh) > 0.5) rowBreaks.push(`${o.offtaker} share ${fmtPct(o.sharePct, 1)} vs ${fmtPct(calcSh, 1)}`);
      }
    }
    const allHaveShare = parsed.offtakers.every((o) => o.sharePct !== undefined);
    const sumShare = parsed.offtakers.reduce((a, b) => a + (b.sharePct ?? 0), 0);
    const volTarget = m.annualSafOutputMmgy?.value ?? m.nameplateCapacityMmgy?.value;
    const overContracted = hasVol && volTarget !== undefined && sumMmgy > volTarget * 1.005;
    const shareOk = !hasShare || Math.abs(sumShare - 100) <= 0.5;
    // RT192-12: Reconcile mixed MMgy/sharePct rows via volTarget instead of falling back to equal weight 1!
    const rowWeight = (o: SafOfftakerRow): number => {
      if (allHaveVol) return o.contractedMmgy!;
      if (allHaveShare) return o.sharePct!;
      if (o.sharePct !== undefined) return o.sharePct;
      if (o.contractedMmgy !== undefined && volTarget && volTarget > 0) return (o.contractedMmgy / volTarget) * 100;
      if (o.contractedMmgy !== undefined && sumMmgy > 0) return (o.contractedMmgy / sumMmgy) * 100;
      return 1;
    };
    let priceWNum = 0;
    let priceWDen = 0;
    for (const o of parsed.offtakers) {
      if (o.pricePerGal !== undefined) {
        const w = rowWeight(o);
        priceWNum += o.pricePerGal * w;
        priceWDen += w;
      }
    }
    const waPrice = priceWDen > 0 ? priceWNum / priceWDen : undefined;
    // RT192-04: Accept airline PPA WA price matching EITHER all-in blendedSafPricePerGal OR contractual fuel-only (Jet-A + Green Premium)!
    const fuelOnlyPrice = m.baseJetAPricePerGal !== undefined ? m.baseJetAPricePerGal.value + (m.safGreenPremiumPerGal?.value ?? 0) : undefined;
    const allInPrice = m.blendedSafPricePerGal?.value;
    const candidateHeadlines = [allInPrice, fuelOnlyPrice].filter((x): x is number => x !== undefined);
    const matchedHeadline =
      waPrice !== undefined && candidateHeadlines.length > 0
        ? candidateHeadlines.find((h) => Math.abs(waPrice - h) <= Math.max(0.05, Math.abs(h) * 0.005))
        : undefined;
    const primaryHeadline = allInPrice ?? fuelOnlyPrice;
    const priceOk = waPrice === undefined || candidateHeadlines.length === 0 || matchedHeadline !== undefined;
    const ok = !overContracted && shareOk && priceOk && rowBreaks.length === 0;
    const breakParts: string[] = [];
    if (overContracted) breakParts.push(`Contracted SAF (${sumMmgy.toFixed(1)} MMgy) exceeds Plant Output (${volTarget!.toFixed(1)} MMgy)`);
    if (!shareOk) breakParts.push(`Share sum ${fmtPct(sumShare, 1)} vs 100.0%`);
    if (!priceOk && primaryHeadline !== undefined) {
      breakParts.push(`WA airline price ${ccySymbol(ccy)}${waPrice!.toFixed(2)}/gal vs headline ${ccySymbol(ccy)}${primaryHeadline.toFixed(2)}/gal${fuelOnlyPrice !== undefined && allInPrice !== undefined ? ` (or fuel-only ${ccySymbol(ccy)}${fuelOnlyPrice.toFixed(2)}/gal)` : ""}`);
    }
    if (rowBreaks.length > 0) breakParts.push(...rowBreaks.slice(0, 2));
    const verifiedDims: string[] = [];
    if (hasVol) verifiedDims.push("SAF Output");
    if (hasShare || allHaveVol) verifiedDims.push("100% share");
    if (waPrice !== undefined && matchedHeadline !== undefined) {
      verifiedDims.push(fuelOnlyPrice !== undefined && allInPrice !== undefined && Math.abs(matchedHeadline - fuelOnlyPrice) < Math.abs(matchedHeadline - allInPrice) ? "contractual fuel-only price" : "blended offtake price");
    }

    checks.push({
      id: "SAF-05A",
      category: "Airline Offtaker Credit & Concentration",
      title: "Airline Offtaker Schedule Volume (MMgy), Share & Weighted Price Tie",
      status: ok ? "PASS" : "FAIL",
      expected: `${volTarget !== undefined ? `<= ${volTarget.toFixed(1)} MMgy` : "—"}${hasShare ? " (100.0%)" : ""}`,
      actual: `${hasVol ? `${sumMmgy.toFixed(1)} MMgy` : "—"}${hasShare ? ` (${fmtPct(sumShare, 1)})` : ""}`,
      detail: ok
        ? `Schedule of ${parsed.offtakers.length} airline/corporate SAF offtakers reconciles cleanly${verifiedDims.length > 0 ? ` to ${verifiedDims.join(", ")}` : ""}.`
        : `Offtaker schedule breaks reconciliation (${breakParts.join("; ")}).`,
      refs: parsed.offtakers.flatMap((o) => o.refs).slice(0, 6),
    });

    // SAF-05B: Investment-Grade Offtaker Mix & Single-Offtaker Concentration
    const anyRated = parsed.offtakers.some((o) => o.creditRating !== undefined);
    const totalW = parsed.offtakers.reduce((a, b) => a + rowWeight(b), 0);
    const igW = parsed.offtakers.reduce((a, b) => a + (b.isInvestmentGrade === true ? rowWeight(b) : 0), 0);
    if (totalW > 0 && anyRated) igOfftakerSharePct = (igW / totalW) * 100;
    if (!anyRated) warnings.push("Airline offtaker schedule omits credit ratings — IG counterparty share not scored.");

    const byGrp = new Map<string, { label: string; share: number; refs: SafCellRef[] }>();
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
    let topOff: { label: string; share: number; refs: SafCellRef[] } | undefined;
    for (const e of byGrp.values()) {
      if (!topOff || e.share > topOff.share) topOff = e;
    }
    if (topOff) {
      maxOfftakerSharePct = topOff.share;
      maxOfftakerName = topOff.label;
      const igHardFloor = minIgPct > 70.0 ? Math.max(45.0, minIgPct - 25.0) : Math.min(45.0, minIgPct);
      const igFail = anyRated && igOfftakerSharePct !== undefined && igOfftakerSharePct < igHardFloor;
      const igWatch = anyRated && igOfftakerSharePct !== undefined && igOfftakerSharePct < minIgPct;
      const concFail = topOff.share > (maxSingleOffPct < 55.0 ? maxSingleOffPct + 25.0 : Math.max(80.0, maxSingleOffPct + 25.0));
      const concWatch = topOff.share > maxSingleOffPct;
      const status: SafCheckStatus = igFail || concFail ? "FAIL" : igWatch || concWatch || !anyRated ? "WATCH" : "PASS";
      checks.push({
        id: "SAF-05B",
        category: "Airline Offtaker Credit & Concentration",
        title: `Investment-Grade Airline/Corporate Mix (>= ${fmtPct(minIgPct, 0)}) & Single-Buyer Cap (<= ${fmtPct(maxSingleOffPct, 0)})`,
        status,
        expected: `${anyRated ? `IG >= ${fmtPct(minIgPct, 0)} · ` : ""}Max Buyer <= ${fmtPct(maxSingleOffPct, 0)}`,
        actual: `${anyRated ? `IG ${fmtPct(igOfftakerSharePct, 1)} · ` : "IG Unrated · "}Top ${fmtPct(topOff.share, 1)} (${topOff.label})`,
        detail:
          status === "PASS"
            ? `Airline/corporate SAF offtaker book (${fmtPct(igOfftakerSharePct, 1)} IG, top buyer ${fmtPct(topOff.share, 1)}) provides bankable credit diversity.`
            : !anyRated && !concFail && !concWatch
              ? `Top buyer concentration (${topOff.label} at ${fmtPct(topOff.share, 1)}) clears limit, but airline credit ratings are missing.`
              : `Elevated airline counterparty risk (${anyRated ? `${fmtPct(igOfftakerSharePct, 1)} IG` : "unrated"}, top buyer ${topOff.label} at ${fmtPct(topOff.share, 1)}).`,
        refs: topOff.refs.slice(0, 4),
      });
    }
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
      metrics: { safScore: 0, safGrade: "F" },
      offtakers: parsed.offtakers,
      checks: [],
      warnings: ["Detected SAF anchor but insufficient quantitative metrics to execute deterministic checks."],
      summary: "INCOMPLETE — Insufficient Aviation SAF Biorefinery metrics extracted.",
    };
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const watchCount = checks.filter((c) => c.status === "WATCH").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  let score = Math.max(0, Math.min(100, 100 - failCount * 20 - watchCount * 8));
  if (failCount > 0) score = Math.min(score, 40);
  const grade: SafMetrics["safGrade"] =
    score >= 95 ? "A+" : score >= 85 ? "A" : score >= 75 ? "B" : score >= 65 ? "C" : score >= 50 ? "D" : "F";
  const overallStatus: SafOverallStatus = failCount > 0 ? "FAIL" : watchCount > 0 ? "WATCH" : "PASS";

  const metricsOut: SafMetrics = {
    nameplateCapacityMmgy: m.nameplateCapacityMmgy?.value,
    utilizationPct: effUtil,
    annualSafOutputMmgy: m.annualSafOutputMmgy?.value,
    safYieldPct: m.safYieldPct?.value,
    carbonIntensityScore: m.carbonIntensityScore?.value,
    statutory45zMaxPerGal,
    claimed45zCreditPerGal: m.claimed45zCreditPerGal?.value,
    epcBiorefineryCapex: m.epcBiorefineryCapex?.value,
    pretreatmentCapex: m.pretreatmentCapex?.value,
    totalProjectCapex: effTotalCapex,
    unitCapexPerGalYr: effPerGalYr,
    baseJetAPricePerGal: m.baseJetAPricePerGal?.value,
    safGreenPremiumPerGal: m.safGreenPremiumPerGal?.value,
    envCreditsPerGal: m.envCreditsPerGal?.value,
    blendedSafPricePerGal: effBlendedPrice,
    annualFuelRevenue: m.annualFuelRevenue?.value,
    annual45zRevenue: m.annual45zRevenue?.value,
    annualEnvCreditRevenue: m.annualEnvCreditRevenue?.value,
    totalAnnualRevenue: effRev,
    annualFeedstockExpense: m.annualFeedstockExpense?.value,
    annualConversionOm: m.annualConversionOm?.value,
    projectCfads: m.projectCfads?.value,
    seniorProjectDebt: m.seniorProjectDebt?.value,
    doeGrantOrTaxCreditProceeds: m.doeGrantOrTaxCreditProceeds?.value,
    sponsorEquity: m.sponsorEquity?.value,
    totalFundingSources: suActual,
    leverageLtcPct: effLtc,
    annualDebtService: m.annualDebtService?.value,
    projectDscr: effDscr,
    llcr: m.llcr?.value,
    dsraBalance: m.dsraBalance?.value,
    dsraMonths: effDsraMos,
    offtakeWaltYrs: m.offtakeWaltYrs?.value,
    debtTenorYrs: m.debtTenorYrs?.value,
    feedstockCoveragePct: m.feedstockCoveragePct?.value,
    takeOrPayCoveragePct: m.takeOrPayCoveragePct?.value,
    igOfftakerSharePct,
    maxOfftakerSharePct,
    maxOfftakerName,
    safScore: score,
    safGrade: grade,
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
    summary: `${overallStatus} — SAF Biorefinery Score ${score}/100 (${grade}) · ${passCount} Pass / ${watchCount} Watch / ${failCount} Fail · Output ${metricsOut.annualSafOutputMmgy !== undefined ? `${metricsOut.annualSafOutputMmgy.toFixed(1)} MMgy` : "—"} · CI ${metricsOut.carbonIntensityScore !== undefined ? metricsOut.carbonIntensityScore.toFixed(1) : "—"} · DSCR ${fmtMult(effDscr)} · LLCR ${fmtMult(metricsOut.llcr)}`,
  };
}

export function formatSafBiorefineryMarkdown(report: SafAuditReport): string {
  const m = report.metrics;
  const ccy = report.currency;
  const lines: string[] = [
    "# Crossfoot Institutional Aviation SAF Biorefinery & IRA §45Z Project-Finance Audit Memo",
    "",
    `- **Engine Version:** v${mdCell(report.engineVersion, true)}`,
    `- **Source:** ${mdCell(report.sourceName, true)} (${report.sourceKind})`,
    `- **Period / Close:** ${mdCell(report.periodLabel, true)}`,
    `- **Overall Verdict:** **${report.overallStatus}** — SAF Biorefinery Score **${m.safScore}/100 (${m.safGrade})** (${report.passCount} Pass / ${report.watchCount} Watch / ${report.failCount} Fail)`,
    "",
    `## Key Biorefinery Throughput, IRA §45Z PTC & Airline Offtake Metrics (${mdCell(ccy)})`,
    "",
    "| Metric | Value |",
    "| --- | --- |",
    `| Nameplate / Annual SAF Output / Utilization / SAF Yield | ${m.nameplateCapacityMmgy !== undefined ? `${m.nameplateCapacityMmgy.toFixed(1)} MMgy` : "—"} / ${m.annualSafOutputMmgy !== undefined ? `${m.annualSafOutputMmgy.toFixed(1)} MMgy` : "—"} / ${fmtPct(m.utilizationPct, 1)} / ${fmtPct(m.safYieldPct, 1)} |`,
    `| Lifecycle CI / Statutory §45Z Cap / Claimed §45Z | ${m.carbonIntensityScore !== undefined ? `${m.carbonIntensityScore.toFixed(1)} kg CO2e/MMBtu` : "—"} / ${m.statutory45zMaxPerGal !== undefined ? `${ccySymbol(ccy)}${m.statutory45zMaxPerGal.toFixed(2)}/gal` : "—"} / ${m.claimed45zCreditPerGal !== undefined ? `${ccySymbol(ccy)}${m.claimed45zCreditPerGal.toFixed(2)}/gal` : "—"} |`,
    `| Total Project CapEx / Unit CapEx ($/gal-yr) / Senior LTC | ${fmtMoney(m.totalProjectCapex, ccy)} / ${m.unitCapexPerGalYr !== undefined ? `${ccySymbol(ccy)}${m.unitCapexPerGalYr.toFixed(2)}/gal-yr` : "—"} / ${fmtPct(m.leverageLtcPct, 1)} |`,
    `| Blended SAF Price / Total Revenue / Project CFADS | ${m.blendedSafPricePerGal !== undefined ? `${ccySymbol(ccy)}${m.blendedSafPricePerGal.toFixed(2)}/gal` : "—"} / ${fmtMoney(m.totalAnnualRevenue, ccy)} / ${fmtMoney(m.projectCfads, ccy)} |`,
    `| Project DSCR / LLCR / DSRA Runway / Offtake WALT | ${fmtMult(m.projectDscr)} / ${fmtMult(m.llcr)} / ${m.dsraMonths !== undefined ? `${m.dsraMonths.toFixed(1)} mos` : "—"} / ${m.offtakeWaltYrs !== undefined ? `${m.offtakeWaltYrs.toFixed(1)} yrs` : "—"} |`,
    `| Feedstock Cov / Take-or-Pay Cov / IG Offtakers / Top Buyer | ${fmtPct(m.feedstockCoveragePct, 1)} / ${fmtPct(m.takeOrPayCoveragePct, 1)} / ${fmtPct(m.igOfftakerSharePct, 1)} / ${fmtPct(m.maxOfftakerSharePct, 1)} |`,
    "",
  ];

  if (report.offtakers.length > 0) {
    lines.push("## Airline & Corporate SAF Offtaker Schedule", "", "| Offtaker | Rating | IG | Contracted MMgy | SAF Price ($/gal) | Share % |", "| --- | --- | --- | --- | --- | --- |");
    for (const o of report.offtakers) {
      lines.push(
        `| ${mdCell(o.offtaker, true)} | ${mdCell(o.creditRating ?? "—", true)} | ${o.isInvestmentGrade ? "Yes" : "No"} | ${o.contractedMmgy !== undefined ? `${o.contractedMmgy.toFixed(1)} MMgy` : "—"} | ${o.pricePerGal !== undefined ? `${ccySymbol(ccy)}${o.pricePerGal.toFixed(2)}` : "—"} | ${fmtPct(o.sharePct, 1)} |`,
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
