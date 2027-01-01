/**
 * Crossfoot v20.2.0 — 77th Enterprise Super-Engine:
 * Institutional Utility-Scale Solar + IRA §6418 Direct Tax-Credit Transferability (§48E ITC / §45Y PTC),
 * Domestic-Content / Energy-Community Adders & Tax-Credit Bridge Loan (TCTBL) Engine
 * (Crux / Reunion / NextEra / Invenergy / AES / Lightsource bp / Cypress Creek / BofA / JPMorgan §6418 Deals).
 *
 * Deterministic utility-scale solar & IRA §6418 transferability audit covering:
 *  - SOLX-01A/B/C/D: DC/AC Inverter Loading Ratio (1.15–1.50x), P50 Net Capacity Factor & Annual GWh Yield Tie
 *    (MWdc × 8.76 × NCF = GWh), Annual PV Degradation Ceiling (<= 0.55%/yr) & EPC CapEx $/Wdc Benchmark
 *  - SOLX-02A/B/C/D: IRA §48E ITC Rate Stack Reconciliation (Base 6%/30% PWA + Energy Community 10% + Domestic Content 10%
 *    <= 50% Statutory Cap), Eligible Tax Basis & IRS FMV Step-Up Appraisal Ceiling (<= 20% over EPC Cost),
 *    Gross ITC Value Tie (Eligible Basis × Effective ITC Rate) & §6418 Net Transfer Cash Proceeds Tie
 *    (Gross Credit × Transfer Price ¢/$ − Broker & Tax-Credit Recapture Insurance Fees)
 *  - SOLX-03A/B/C: §6418 Transfer Pricing & Fee Integrity (Transfer Price >= $0.88/$1.00, Recapture Insurance + Broker <= 4.5%),
 *    Tax-Credit Transfer Bridge Loan (TCTBL) Advance Rate Ceiling (<= 90% of Net Transfer Proceeds)
 *    & Sources = Uses Construction Capital Stack Tie
 *  - SOLX-04A/B/C: Solar PPA / Merchant Revenue & CFADS Tie, P50/P90 Project DSCR & LLCR Covenants
 *    & 5-Year IRC §50 Recapture Vesting Insurance Coverage Gate
 *  - SOLX-05A/B/C: Corporate §6418 Tax-Credit Buyer Schedule Sum Tie, Investment-Grade Buyer Mix (>= 80%)
 *    & Single Corporate Buyer Concentration Ceiling (<= 50%)
 *  - SOLX-ERR / SOLX-NEG: Fail-closed Formula Error / Stale Cache Gate & Physical/Tax-Credit Bounds Gate
 */

import {
  CROSSFOOT_VERSION,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxWorkbookModel,
} from "./types.ts";
import { parseFinancialNumber } from "./decimal.ts";

export type SolarTransferCheckStatus = "PASS" | "WATCH" | "FAIL";
export type SolarTransferOverallStatus = "PASS" | "WATCH" | "FAIL" | "INCOMPLETE";

export interface SolarTransferCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface SolarTransferCheck {
  id: string;
  category:
    | "Solar PV Physics, Yield & EPC CapEx"
    | "IRA §48E/§45Y Credit Stack, FMV Step-Up & §6418 Proceeds"
    | "§6418 Pricing, Recapture Insurance & Bridge Loan"
    | "PPA Revenue, CFADS & Project Debt Coverage"
    | "§6418 Corporate Tax-Credit Buyer Credit & Concentration"
    | "Formula & Integrity Gate";
  title: string;
  status: SolarTransferCheckStatus;
  expected?: string;
  actual?: string;
  delta?: string;
  detail: string;
  refs: SolarTransferCellRef[];
}

export interface TaxCreditBuyerRow {
  buyer: string;
  buyerGroup: string;
  creditRating?: string;
  isInvestmentGrade?: boolean;
  creditAllocation?: number;
  purchasePriceCentsPerDollar?: number;
  sharePct?: number;
  refs: SolarTransferCellRef[];
}

export interface SolarTransferMetrics {
  dcCapacityMw?: number;
  acCapacityMw?: number;
  dcAcRatio?: number;
  p50CapacityFactorPct?: number;
  annualP50GenGwh?: number;
  annualDegradationPct?: number;
  epcCost?: number;
  totalProjectCapex?: number;
  epcCostPerWdc?: number;
  baseItcRatePct?: number;
  energyCommunityAdderPct?: number;
  domesticContentAdderPct?: number;
  effectiveItcRatePct?: number;
  eligibleTaxBasis?: number;
  fmvStepUpPct?: number;
  grossTaxCredit?: number;
  transferPriceCentsPerDollar?: number;
  transferFeeAndInsurancePct?: number;
  transferFeeAndInsuranceAmt?: number;
  netTransferProceeds?: number;
  taxCreditBridgeLoan?: number;
  bridgeAdvanceRatePct?: number;
  seniorTermDebt?: number;
  sponsorEquity?: number;
  totalFundingSources?: number;
  ppaStrikePerMwh?: number;
  annualSolarRevenue?: number;
  annualOmExpense?: number;
  projectCfads?: number;
  annualDebtService?: number;
  p50Dscr?: number;
  p90Dscr?: number;
  llcr?: number;
  recaptureInsuranceCoveragePct?: number;
  igBuyerSharePct?: number;
  maxBuyerSharePct?: number;
  maxBuyerName?: string;
  solarScore: number;
  solarGrade: "A+" | "A" | "B" | "C" | "D" | "F";
}

export interface SolarTransferAuditOptions {
  /** Minimum P50 solar net capacity factor % (default 20.0%; watch < 20%, fail < 13%) */
  minP50CfPct?: number;
  /** Maximum annual PV panel degradation %/yr (default 0.55%; fail > 0.85%) */
  maxDegradationPct?: number;
  /** Maximum EPC cost per Wdc in USD/EUR/GBP (default 1.35; fail > 1.85) */
  maxEpcPerWdc?: number;
  /** Maximum IRS FMV appraisal step-up % over EPC cost (default 20.0%; IRS audit fail > 30.0%) */
  maxFmvStepUpPct?: number;
  /** Minimum §6418 transfer purchase price in cents per $1 of credit (default 88.0¢/$; fail < 80.0¢/$) */
  minTransferPriceCents?: number;
  /** Maximum combined transfer broker + recapture insurance fee % of gross credit (default 4.5%; fail > 7.5%) */
  maxTransferFeePct?: number;
  /** Maximum Tax-Credit Bridge Loan advance rate % of net transfer proceeds (default 90.0%; fail > 97.5%) */
  maxBridgeAdvancePct?: number;
  /** Minimum P50 solar project DSCR (default 1.30x; fail < 1.15x) */
  minP50Dscr?: number;
  /** Minimum P90 solar project DSCR (default 1.15x; fail < 1.00x) */
  minP90Dscr?: number;
  /** Minimum LLCR (default 1.35x; fail < 1.15x) */
  minLlcr?: number;
  /** Minimum 5-year IRC §50 recapture insurance coverage % (default 100.0%; fail < 80.0%) */
  minRecaptureInsPct?: number;
  /** Minimum Investment-Grade corporate buyer share % (default 80.0%; fail < 60.0%) */
  minIgBuyerPct?: number;
  /** Maximum single corporate tax-credit buyer concentration % (default 50.0%; fail > 75.0%) */
  maxSingleBuyerPct?: number;
  /** Monetary materiality tolerance in base currency units (default 10,000; 0 = exact) */
  materiality?: number;
  /** Currency override (ISO-4217) */
  currency?: string;
}

export interface SolarTransferAuditReport {
  engineVersion: string;
  sourceName: string;
  sourceKind: "XLSX" | "PDF";
  currency: string;
  periodLabel: string;
  overallStatus: SolarTransferOverallStatus;
  passCount: number;
  watchCount: number;
  failCount: number;
  metrics: SolarTransferMetrics;
  buyers: TaxCreditBuyerRow[];
  checks: SolarTransferCheck[];
  warnings: string[];
  summary: string;
}

interface ExtractedMetric {
  value: number;
  ref: SolarTransferCellRef;
  rawLabel: string;
}

const VALID_CURRENCIES = new Set([
  "USD", "EUR", "GBP", "CAD", "AUD", "NZD", "CHF", "JPY", "KRW", "CNY", "INR", "SGD", "HKD", "BRL", "MXN",
  "SEK", "NOK", "DKK", "ZAR", "TWD", "PLN", "AED", "SAR",
]);

function ccySymbol(ccy: string): string {
  switch (ccy.toUpperCase()) {
    case "EUR": return "€";
    case "GBP": return "£";
    case "JPY": return "¥";
    case "CNY": return "CN¥";
    case "KRW": return "₩";
    case "INR": return "₹";
    case "CAD": return "C$";
    case "AUD": return "A$";
    case "NZD": return "NZ$";
    case "CHF": return "CHF ";
    case "HKD": return "HK$";
    case "SGD": return "S$";
    case "BRL": return "R$";
    case "MXN": return "MX$";
    case "SEK": return "SEK ";
    case "NOK": return "NOK ";
    case "DKK": return "DKK ";
    case "ZAR": return "ZAR ";
    case "TWD": return "NT$";
    case "PLN": return "PLN ";
    case "AED": return "AED ";
    case "SAR": return "SAR ";
    default: return "$";
  }
}

function fmtMoney(v: number | undefined, ccy: string): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  const sym = ccySymbol(ccy);
  const abs = Math.abs(v);
  const sign = v < 0 ? "-" : "";
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${sym}${abs.toFixed(ccy === "JPY" || ccy === "KRW" ? 0 : 2)}`;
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

const CCY_PREFIX_RE = "(?:(?:\\b(?:us|ca|au|nz|hk|s|c|a|r|mx|nt|cn))?[$€£¥₹₩]|\\b(?:usd|eur|gbp|cad|aud|nzd|chf|jpy|krw|cny|inr|sgd|hkd|brl|mxn|sek|nok|dkk|zar|twd|pln|aed|sar)\\b)";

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
    new RegExp(`(?:\\bin\\s+|${CCY_PREFIX_RE}\\s*)(?:thousands?|000s?|k\\b)`).test(low) ||
    new RegExp(`\\(\\s*(?:${CCY_PREFIX_RE}\\s*(?:thousands?|000s?|k)|thousands?|000s?)\\s*\\)`).test(low)
  ) return 1e3;
  if (
    new RegExp(`\\(\\s*(?:(?:in\\s+)?(?:exact|units|dollars|whole\\s+dollars|euros|pounds|yen)|(?:in\\s+(?:exact\\s+|whole\\s+)?)?${CCY_PREFIX_RE})\\s*\\)`).test(low) ||
    new RegExp(`\\bin\\s+(?:exact\\s+|whole\\s+)?(?:usd|eur|gbp|cad|aud|nzd|chf|jpy|krw|cny|inr|sgd|hkd|brl|mxn|dollars|euros|pounds|yen)\\b`).test(low)
  ) return 1;
  return undefined;
}

function detectRowScaleHint(label: string): number | undefined {
  const low = label.toLowerCase();
  if (new RegExp(`\\(\\s*(?:${CCY_PREFIX_RE}\\s*(?:billions?|bn|b)|(?:billions?|bn))\\s*\\)`).test(low)) return 1e9;
  if (new RegExp(`\\(\\s*(?:${CCY_PREFIX_RE}\\s*(?:millions?|mm|mn|m)|(?:millions?|mm|mn))\\s*\\)`).test(low)) return 1e6;
  if (new RegExp(`\\(\\s*(?:${CCY_PREFIX_RE}\\s*(?:thousands?|000s?|k)|thousands?|000s?)\\s*\\)`).test(low)) return 1e3;
  if (new RegExp(`\\(\\s*(?:(?:in\\s+)?(?:exact|units|dollars|whole\\s+dollars)|(?:in\\s+)?${CCY_PREFIX_RE})\\s*\\)`).test(low)) return 1;
  return undefined;
}

function extractInlineUnit(raw: string): string | undefined {
  const m = raw.match(/(?:\/\s*(?:kwdc|kwac|wdc|wac|kw|mw|mwh|kwh)\b|\b(?:gwdc|gwac|mwdc|mwac|kwdc|kwac|twh|gwh|mwh|kwh|gw|mw|kw|wdc|wac)\b)/i);
  return m ? m[0].toLowerCase().replace(/\s+/g, "") : undefined;
}

function stripSolarUnits(raw: string): string {
  return raw
    .replace(/¢\s*\/\s*\$?/gi, "")
    .replace(/\/\s*(?:kwdc|kwac|wdc|wac|w|kw|mw|mwh|kwh|yr|year)\b/gi, "")
    .replace(/\b(?:cents?\s*\/\s*\$?|gwdc|gwac|mwdc|mwac|kwdc|kwac|twh|gwh|mwh|kwh|gw|mw|kw|wdc|wac)\b/gi, "")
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
    const val = nfScale > 1 ? rawVal * nfScale : rawVal;
    return {
      value: val,
      isPercentFmt: Boolean(cell.isPercentFmt),
      isAlreadyPctPoints: false,
      inlineSuffixScaled: Boolean(cell.inlineSuffixScaled),
    };
  }
  if (typeof rawVal === "string") {
    const trimmed = rawVal.trim();
    if (!trimmed || /^[-—–]+$/.test(trimmed)) return undefined;
    const isPct = /%/.test(trimmed);
    const rawUnit = extractInlineUnit(trimmed);
    const cleaned = stripSolarUnits(trimmed);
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

function normalizePct(val: number, fromPercentFmt?: boolean, isAlreadyPctPoints?: boolean, _labelHasPct?: boolean, maxDecimalCutoff = 1.0): number {
  if (isAlreadyPctPoints) return val;
  if (fromPercentFmt) return Math.abs(val) <= 1.5 ? val * 100 : val;
  if (Math.abs(val) > 0 && Math.abs(val) <= maxDecimalCutoff) return val * 100;
  return val;
}

function normalizeDegradationPct(val: number, fromPercentFmt?: boolean, isAlreadyPctPoints?: boolean, _labelHasPct?: boolean): number {
  if (isAlreadyPctPoints) return val;
  if (fromPercentFmt) return Math.abs(val) <= 1.5 ? val * 100 : val;
  if (Math.abs(val) > 0 && Math.abs(val) <= 0.05) return val * 100;
  return val;
}

function normalizeTransferPriceCents(val: number, fromPercentFmt?: boolean, isAlreadyPctPoints?: boolean): number {
  if (isAlreadyPctPoints) return val;
  if (fromPercentFmt && val <= 1.5) return val * 100;
  // Standard quote formats: $0.935 / $1.00 -> 93.5¢; 93.5¢ -> 93.5¢
  if (val > 0 && val <= 1.5) return val * 100;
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
      return false; // Conservative worst-of across split ratings (e.g. "BBB- / Ba1" -> Non-IG!)
    }
    if (/^(?:AAA|AA\+|AA|AA-|A\+|A|A-|BBB\+|BBB|BBB-|AA1|AA2|AA3|A1|A2|A3|BAA1|BAA2|BAA3)$/.test(tok)) {
      sawIg = true;
    }
  }
  return sawIg;
}

function normalizeBuyerGroup(name: string): string {
  return cleanLabel(name)
    .toLowerCase()
    .replace(/\b(?:llc|l\.l\.c\.|inc\.?|corp\.?|corporation|ltd\.?|limited|plc|co\.?|company|holdings?|group|energy|capital|bank|financial|n\.a\.|na)\b/gi, "")
    .replace(/[^a-z0-9]+/g, " ")
    .trim();
}

function hasSolarTransferAnchor(corpus: string): boolean {
  const low = corpus.toLowerCase();
  const hasSolarAnchor =
    /(?:utility[\s-]+scale\s+solar|solar\s+pv|\bsolar\b|photovoltaic|dc\s*\/\s*ac\s*(?:ratio|inverter|loading)|inverter\s+loading\s+ratio|\bmwdc\b|\bmwac\b|\bkwdc\b|\bgwdc\b|epc\s+(?:unit\s+)?cost\s*(?:per|\/)\s*k?wdc|\/\s*k?wdc|pv\s+(?:module\s+|panel\s+)?degradation)/i.test(low);
  const hasStrict6418Anchor =
    /(?:§\s*6418|section\s+6418|6418\s+transfer|tax[\s-]+credit\s+transfer(?:ability)?|transferable\s+(?:itc|tax\s+credit)|direct[\s-]+pay\s+(?:§\s*6417|6417|tax\s+credit)|transfer\s+(?:purchase\s+)?price\s*\(\s*(?:¢|\$|cents)|tax[\s-]+credit\s+bridge\s+loan|\btctbl\b)/i.test(low);
  const hasGenericIraAdder =
    /(?:recapture\s+insurance|domestic\s+content\s+adder|energy\s+community\s+adder|fmv\s+step[\s-]+up)/i.test(low);

  // Exclude traditional Partnership Flip / HLBV tax equity (#44) unless explicit §6418 transferability anchors exist!
  const isPartnershipFlipOnly =
    /(?:\bhlbv\b|partnership\s+flip|rev\.?\s*proc\.?\s*2007[\s-]+65|deficit\s+restoration\s+obligation|\bdro\b|flip\s+yield|target\s+flip\s+irr)/i.test(low) &&
    !hasStrict6418Anchor;
  if (isPartnershipFlipOnly) return false;

  // Exclude dedicated non-solar infra engines (Offshore Wind, Nuclear SMR, LNG, FTTH, RMBS, Semi Fab, Clean Hydrogen, Standalone BESS) unless explicit solar PV anchors exist!
  const isUnrelatedInfra =
    /(?:offshore\s+wind|nuclear\s+smr|lng\s+liquefaction|ftth|fiber[\s-]+to[\s-]+the[\s-]+home|mortgage\s+warehouse|rmbs|semiconductor\s+fab|clean\s+hydrogen|§\s*45v|§\s*45q|standalone\s+bess)/i.test(low) &&
    !hasSolarAnchor;
  if (isUnrelatedInfra) return false;

  const hasTransferOrSolarIra = hasStrict6418Anchor || (hasSolarAnchor && hasGenericIraAdder);
  let hits = 0;
  if (hasStrict6418Anchor) hits += 3;
  else if (hasGenericIraAdder) hits += 2;
  if (hasSolarAnchor) hits += 2;
  if (/(?:§\s*48e|section\s+48e|effective\s+itc\s+rate|eligible\s+tax\s+basis|gross\s+(?:itc|tax\s+credit)|net\s+transfer\s+proceeds)/i.test(low)) hits += 2;
  if (/(?:p50\s+(?:net\s+)?capacity\s+factor|annual\s+p50\s+(?:gen|generation)|pv\s+degradation|panel\s+degradation|recapture\s+insurance)/i.test(low)) hits += 1;
  if (/(?:tax[\s-]+credit\s+buyer|corporate\s+buyer|crux|reunion)/i.test(low)) hits += 1;
  return hasTransferOrSolarIra && hits >= 4;
}

interface ParsedSolarSchedule {
  currency: string;
  periodLabel: string;
  hasAnchor: boolean;
  metrics: {
    dcCapacityMw?: ExtractedMetric;
    acCapacityMw?: ExtractedMetric;
    dcAcRatio?: ExtractedMetric;
    p50CapacityFactorPct?: ExtractedMetric;
    annualP50GenGwh?: ExtractedMetric;
    annualDegradationPct?: ExtractedMetric;
    epcCost?: ExtractedMetric;
    totalProjectCapex?: ExtractedMetric;
    epcCostPerWdc?: ExtractedMetric;
    baseItcRatePct?: ExtractedMetric;
    energyCommunityAdderPct?: ExtractedMetric;
    domesticContentAdderPct?: ExtractedMetric;
    effectiveItcRatePct?: ExtractedMetric;
    eligibleTaxBasis?: ExtractedMetric;
    fmvStepUpPct?: ExtractedMetric;
    grossTaxCredit?: ExtractedMetric;
    transferPriceCentsPerDollar?: ExtractedMetric;
    transferFeeAndInsurancePct?: ExtractedMetric;
    transferFeeAndInsuranceAmt?: ExtractedMetric;
    netTransferProceeds?: ExtractedMetric;
    taxCreditBridgeLoan?: ExtractedMetric;
    bridgeAdvanceRatePct?: ExtractedMetric;
    seniorTermDebt?: ExtractedMetric;
    sponsorEquity?: ExtractedMetric;
    totalFundingSources?: ExtractedMetric;
    ppaStrikePerMwh?: ExtractedMetric;
    annualSolarRevenue?: ExtractedMetric;
    annualOmExpense?: ExtractedMetric;
    projectCfads?: ExtractedMetric;
    annualDebtService?: ExtractedMetric;
    p50Dscr?: ExtractedMetric;
    p90Dscr?: ExtractedMetric;
    llcr?: ExtractedMetric;
    recaptureInsuranceCoveragePct?: ExtractedMetric;
  };
  buyers: TaxCreditBuyerRow[];
  formulaErrors: SolarTransferCellRef[];
  staleCells: SolarTransferCellRef[];
  warnings: string[];
}

function classifySolarMetricRow(
  rawLabel: string,
  val: number,
  isPctFmt: boolean,
  isAlreadyPctPoints: boolean,
  inlineSuffixScaled: boolean,
  effectiveScale: number,
  ref: SolarTransferCellRef,
  out: ParsedSolarSchedule["metrics"],
  rawUnit?: string,
): boolean {
  const lbl = cleanLabel(rawLabel);
  const low = lbl.toLowerCase();
  const unitLow = (rawUnit ?? "").toLowerCase();
  const rowScaleHint = detectRowScaleHint(lbl);
  const moneyScale = inlineSuffixScaled ? 1 : (rowScaleHint ?? effectiveScale);
  const moneyVal = val * moneyScale;
  const labelHasPct = /%|(?:\b(?:pct|percent)\b)/i.test(low);
  const isCovenantOrLimit = /\b(?:min(?:imum)?|max(?:imum)?|covenant|floor|ceiling|trigger|threshold|limit|cap|requirement)\b|[<>]/i.test(low);

  const setIfEmpty = (key: keyof ParsedSolarSchedule["metrics"], v: number) => {
    if (out[key] === undefined) out[key] = { value: v, ref, rawLabel: lbl };
  };

  // 1. Solar PV Physics & EPC CapEx
  if (/(?:dc\s*\/\s*ac\s*(?:ratio|loading)|inverter\s+loading\s+ratio|\bilr\b)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("dcAcRatio", val);
    return true;
  }
  if (/(?:(?:solar\s+|pv\s+|nameplate\s+|installed\s+|total\s+)?dc\s+(?:nameplate\s+|installed\s+|pv\s+|solar\s+)?capacity|capacity\s*\(\s*[gmk]?wdc\s*\)|nameplate\s+[gmk]?wdc)/i.test(low) && !/(?:\bac\b|\b[gmk]?wac\b|cost|capex|\/)/i.test(low)) {
    const unitSrc = unitLow || low;
    const mw = /\bgw(?:dc)?\b/i.test(unitSrc) ? val * 1000 : /\bkw(?:dc)?\b/i.test(unitSrc) ? val / 1000 : val;
    setIfEmpty("dcCapacityMw", mw);
    return true;
  }
  if (/(?:(?:solar\s+|pv\s+|nameplate\s+|installed\s+|total\s+|interconnection\s+)?ac\s+(?:nameplate\s+|installed\s+|interconnection\s+)?capacity|capacity\s*\(\s*[gmk]?wac\s*\)|nameplate\s+[gmk]?wac)/i.test(low) && !/(?:\bdc\b|\b[gmk]?wdc\b|cost|capex|\/)/i.test(low)) {
    const unitSrc = unitLow || low;
    const mw = /\bgw(?:ac)?\b/i.test(unitSrc) ? val * 1000 : /\bkw(?:ac)?\b/i.test(unitSrc) ? val / 1000 : val;
    setIfEmpty("acCapacityMw", mw);
    return true;
  }
  if (/(?:(?:p50\s+)?(?:net\s+)?capacity\s+factor|solar\s+(?:p50\s+)?(?:ncf|cf))/i.test(low) && !/p90/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("p50CapacityFactorPct", normalizePct(val, isPctFmt, isAlreadyPctPoints, labelHasPct));
    return true;
  }
  if (/(?:annual\s+(?:p50\s+)?(?:net\s+)?(?:solar\s+)?(?:generation|output|yield|energy)|p50\s+annual\s+(?:generation|output|yield))/i.test(low) && !/p90|revenue/i.test(low)) {
    const unitSrc = unitLow || low;
    const gwh = /\btwh\b/i.test(unitSrc) ? val * 1000 : /\bmwh\b/i.test(unitSrc) ? val / 1000 : /\bkwh\b/i.test(unitSrc) ? val / 1e6 : val;
    setIfEmpty("annualP50GenGwh", gwh);
    return true;
  }
  if (/(?:(?:annual\s+)?(?:pv|solar|panel|module)\s+degradation|degradation\s+rate)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("annualDegradationPct", normalizeDegradationPct(val, isPctFmt, isAlreadyPctPoints, labelHasPct));
    return true;
  }
  if (/(?:epc\s+(?:unit\s+)?(?:cost|capex)\s*(?:per|\/)\s*k?wdc|capex\s*(?:per|\/)\s*k?wdc|installed\s+cost\s*(?:per|\/)\s*k?wdc|epc\s+unit\s+cost)/i.test(low) && !isCovenantOrLimit) {
    const unitSrc = unitLow || low;
    const perWdc = /\/kw|per\s+kw/i.test(unitSrc) ? val / 1000 : val;
    setIfEmpty("epcCostPerWdc", perWdc);
    return true;
  }
  if (/(?:(?:total\s+)?epc\s+(?:cost|capex|contract)|hard\s+epc\s+cost)/i.test(low) && !/(?:per\s+|\/|wdc|kw|%|step[\s-]+up)/i.test(low)) {
    setIfEmpty("epcCost", moneyVal);
    return true;
  }
  if (/(?:total\s+(?:project\s+|installed\s+)?capex|total\s+project\s+uses|total\s+project\s+cost)/i.test(low) && !/(?:per\s+|\/|wdc|kw|%)/i.test(low)) {
    setIfEmpty("totalProjectCapex", moneyVal);
    return true;
  }

  // 2. IRA §48E Credit Stack, FMV Step-Up & §6418 Proceeds
  if (/(?:base\s+(?:§\s*48e\s+|48e\s+)?itc\s+rate|pwa\s+base\s+itc\s+rate|base\s+tax\s+credit\s+rate)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("baseItcRatePct", normalizePct(val, isPctFmt, isAlreadyPctPoints, labelHasPct));
    return true;
  }
  if (/(?:energy\s+community\s+(?:bonus\s+)?adder)/i.test(low) && !isCovenantOrLimit && !/(?:\$|€|£|¥|₹|₩|\busd\b|\beur\b|\bgbp\b)/i.test(low)) {
    const isAdderRate = labelHasPct || isPctFmt || isAlreadyPctPoints || /\brate\b/i.test(low) || (moneyScale <= 1 && Math.abs(val) <= 25);
    if (isAdderRate) {
      setIfEmpty("energyCommunityAdderPct", normalizePct(val, isPctFmt, isAlreadyPctPoints, labelHasPct));
      return true;
    }
  }
  if (/(?:domestic\s+content\s+(?:bonus\s+)?adder)/i.test(low) && !isCovenantOrLimit && !/(?:\$|€|£|¥|₹|₩|\busd\b|\beur\b|\bgbp\b)/i.test(low)) {
    const isAdderRate = labelHasPct || isPctFmt || isAlreadyPctPoints || /\brate\b/i.test(low) || (moneyScale <= 1 && Math.abs(val) <= 25);
    if (isAdderRate) {
      setIfEmpty("domesticContentAdderPct", normalizePct(val, isPctFmt, isAlreadyPctPoints, labelHasPct));
      return true;
    }
  }
  if (/(?:(?:effective|total|combined|all[\s-]+in)\s+(?:§\s*48e\s+|48e\s+)?itc\s+rate|total\s+tax\s+credit\s+rate)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("effectiveItcRatePct", normalizePct(val, isPctFmt, isAlreadyPctPoints, labelHasPct));
    return true;
  }
  if (/(?:eligible\s+(?:itc\s+|tax\s+)?basis|itc\s+eligible\s+basis|appraised\s+(?:fmv\s+)?tax\s+basis|gross\s+tax\s+credit\s+basis)/i.test(low) && !/(?:%|step[\s-]+up)/i.test(low)) {
    setIfEmpty("eligibleTaxBasis", moneyVal);
    return true;
  }
  if (/(?:(?:irs\s+|appraised\s+)?fmv\s+step[\s-]+up|appraisal\s+step[\s-]+up|basis\s+step[\s-]+up)/i.test(low) && !isCovenantOrLimit && !/(?:\$|€|£|usd)/i.test(low)) {
    setIfEmpty("fmvStepUpPct", normalizePct(val, isPctFmt, isAlreadyPctPoints, labelHasPct));
    return true;
  }
  if (/(?:gross\s+(?:§\s*48e\s+|§\s*6418\s+)?(?:itc|tax\s+credit)(?:\s+value|\s+amount)?|total\s+transferable\s+(?:itc|tax\s+credit))/i.test(low) && !/(?:%|rate|price|net\s+|proceeds|fee|insurance|\bbasis\b)/i.test(low)) {
    setIfEmpty("grossTaxCredit", moneyVal);
    return true;
  }
  if (/(?:(?:§\s*6418\s+)?transfer\s+(?:purchase\s+)?price|credit\s+purchase\s+price|gross\s+transfer\s+price)/i.test(low) && !isCovenantOrLimit && !/mwh|ppa/i.test(low)) {
    setIfEmpty("transferPriceCentsPerDollar", normalizeTransferPriceCents(val, isPctFmt, isAlreadyPctPoints));
    return true;
  }
  if (/(?:(?:transfer|broker|transaction)(?:\s*(?:&|and|\+|\/)\s*(?:recapture\s+)?insurance)?\s+(?:fee(?:s)?|cost(?:s)?)|(?:transfer|broker|transaction)\s+(?:fee(?:s)?|cost(?:s)?)(?:\s*(?:&|and|\+|\/)\s*(?:recapture\s+)?insurance)?|(?:recapture\s+)?insurance\s*(?:&|and|\+|\/)\s*(?:broker|transfer)\s+(?:fee(?:s)?|cost(?:s)?))/i.test(low) && !isCovenantOrLimit) {
    if (labelHasPct || isPctFmt || isAlreadyPctPoints) {
      setIfEmpty("transferFeeAndInsurancePct", normalizePct(val, isPctFmt, isAlreadyPctPoints, labelHasPct, 0.25));
    } else {
      setIfEmpty("transferFeeAndInsuranceAmt", moneyVal);
    }
    return true;
  }
  if (/(?:net\s+(?:§\s*6418\s+)?(?:tax[\s-]+credit\s+)?transfer\s+(?:cash\s+)?proceeds|net\s+itc\s+transfer\s+proceeds)/i.test(low) && !/(?:%|rate|price|advance|bridge)/i.test(low)) {
    setIfEmpty("netTransferProceeds", moneyVal);
    return true;
  }

  // 3. Bridge Loan, Capital Stack & Recapture Insurance
  if (/(?:tax[\s-]+credit\s+(?:transfer\s+)?bridge\s+loan|\btctbl\b|itc\s+bridge\s+(?:loan|debt|facility))/i.test(low) && !/(?:%|rate|advance|fee|interest)/i.test(low)) {
    setIfEmpty("taxCreditBridgeLoan", moneyVal);
    return true;
  }
  if (/(?:(?:bridge(?:\s+loan)?|tctbl)\s+advance\s+rate)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("bridgeAdvanceRatePct", normalizePct(val, isPctFmt, isAlreadyPctPoints, labelHasPct));
    return true;
  }
  if (/(?:senior\s+(?:(?:project|solar|term|construction)\s+){0,2}(?:debt|loan|facility)|permanent\s+term\s+loan|back[\s-]+leverage\s+debt)/i.test(low) && !/(?:%|rate|service|dscr|bridge)/i.test(low)) {
    setIfEmpty("seniorTermDebt", moneyVal);
    return true;
  }
  if (/(?:sponsor\s+(?:cash\s+)?equity|developer\s+equity)/i.test(low) && !/(?:%|irr|return|tax\s+equity)/i.test(low)) {
    setIfEmpty("sponsorEquity", moneyVal);
    return true;
  }
  if (/(?:total\s+(?:funding\s+)?sources|total\s+capital\s+sources|total\s+construction\s+sources)/i.test(low) && !/%/i.test(low)) {
    setIfEmpty("totalFundingSources", moneyVal);
    return true;
  }
  if (/(?:(?:5[\s-]*y(?:ea)?r\s+|§\s*50\s+)?recapture\s+insurance\s+coverage)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("recaptureInsuranceCoveragePct", normalizePct(val, isPctFmt, isAlreadyPctPoints, labelHasPct));
    return true;
  }

  // 4. PPA Revenue, CFADS & Project Debt Coverage
  if (/(?:(?:solar\s+)?ppa\s+strike(?:\s+price)?|(?:solar\s+)?ppa\s+(?:price|tariff|rate)|contracted\s+ppa\s+(?:price|rate))/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("ppaStrikePerMwh", val);
    return true;
  }
  if (/(?:annual\s+(?:(?:solar|ppa|power|project|merchant|gross)\s+){0,2}rev(?:enue)?|total\s+(?:(?:solar|ppa|power|project)\s+){0,2}rev(?:enue)?)/i.test(low) && !/(?:%|growth|margin)/i.test(low)) {
    setIfEmpty("annualSolarRevenue", moneyVal);
    return true;
  }
  if (/(?:annual\s+(?:o&m|opex|operating\s+expense)|solar\s+(?:o&m|opex)|project\s+o&m)/i.test(low) && !/(?:per\s+|\/|%)/i.test(low)) {
    setIfEmpty("annualOmExpense", moneyVal);
    return true;
  }
  if (/(?:(?:annual\s+|project\s+)?cfads|cash\s+flow\s+available\s+for\s+debt\s+service)/i.test(low) && !/(?:%|margin|dscr)/i.test(low)) {
    setIfEmpty("projectCfads", moneyVal);
    return true;
  }
  if (/(?:annual\s+(?:senior\s+|project\s+)?debt\s+service|scheduled\s+debt\s+service)/i.test(low) && !/(?:coverage|dscr|ratio|reserve)/i.test(low)) {
    setIfEmpty("annualDebtService", moneyVal);
    return true;
  }
  if (/(?:p90\s+(?:project\s+|solar\s+)?dscr)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("p90Dscr", val);
    return true;
  }
  if (/(?:(?:p50\s+|project\s+|solar\s+)?dscr|debt\s+service\s+coverage(?:\s+ratio)?)/i.test(low) && !/p90/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("p50Dscr", val);
    return true;
  }
  if (/(?:loan[\s-]+life\s+coverage(?:\s+ratio)?|\bllcr\b)/i.test(low) && !isCovenantOrLimit) {
    setIfEmpty("llcr", val);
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

function parseSolarWorkbook(wb: XlsxWorkbookModel, opts: SolarTransferAuditOptions): ParsedSolarSchedule {
  const warnings: string[] = [];
  const metrics: ParsedSolarSchedule["metrics"] = {};
  const buyers: TaxCreditBuyerRow[] = [];
  const formulaErrors: SolarTransferCellRef[] = [];
  const staleCells: SolarTransferCellRef[] = [];

  const corpusParts: string[] = [wb.fileName];
  for (const s of wb.sheets) {
    corpusParts.push(s.name);
    for (const c of s.cells.values()) {
      const v = c.evaluatedValue ?? c.cachedValue;
      if (typeof v === "string") corpusParts.push(v);
    }
  }
  const corpus = corpusParts.join(" | ");
  const hasAnchor = hasSolarTransferAnchor(corpus);
  const currency = (opts.currency && VALID_CURRENCIES.has(opts.currency.toUpperCase())
    ? opts.currency.toUpperCase()
    : detectCurrencyFromText(corpus)) ?? "USD";

  let periodLabel = "Current Financial Close";
  const periodMatch = corpus.match(/\b((?:Q[1-4]\s*20\d{2})|(?:FY\s*20\d{2})|(?:20\d{2}[-/]\d{2}[-/]\d{2}))\b/i);
  if (periodMatch) periodLabel = periodMatch[1]!;

  for (const sheet of wb.sheets) {
    if (sheet.hidden) continue;
    for (const cell of sheet.cells.values()) {
      if (cell.rawType === "error" || cell.staleCheckStatus === "EVAL_ERROR") {
        formulaErrors.push({ sheet: sheet.name, address: cell.address, label: cell.rowLabel });
      } else if (cell.staleCheckStatus === "STALE_CACHE") {
        staleCells.push({ sheet: sheet.name, address: cell.address, label: cell.rowLabel });
      }
    }
  }

  let capturedPrimaryBuyers = false;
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
      for (let c = 1; c <= Math.min(8, sheet.colCount); c++) {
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

    let currentSectionScale = sheetScale;
    let inBuyerTable = false;
    let bCols: { name: number; rating?: number; alloc?: number; price?: number; share?: number; shareHasPct?: boolean } | null = null;
    let bAllocScale = sheetScale;
    const sheetBuyers: TaxCreditBuyerRow[] = [];

    for (let r = 1; r <= sheet.rowCount; r++) {
      const rowCells: XlsxCellModel[] = [];
      for (let c = 1; c <= sheet.colCount; c++) {
        const cell = sheet.cells.get(`${colNumToLetter(c)}${r}`);
        if (cell && cell.rawType !== "empty") rowCells.push(cell);
      }
      if (rowCells.length === 0) {
        if (inBuyerTable) {
          inBuyerTable = false;
          bCols = null;
        }
        continue;
      }
      const rowText = rowCells.map((c) => { const v = c.evaluatedValue ?? c.cachedValue; return typeof v === "string" ? v : ""; }).join(" ").trim();
      const allTextRow = rowCells.every((c) => typeof (c.evaluatedValue ?? c.cachedValue) === "string");

      if (isBannerLikeRow(rowCells)) {
        const secScale = detectBannerScaleFromText(rowText);
        if (secScale !== undefined) currentSectionScale = secScale;
      }

      const looksLikeBuyerHeader =
        allTextRow &&
        rowCells.length >= 2 &&
        /(?:tax[\s-]+credit\s+buyer|transferee|corporate\s+buyer|buyer\s+name|purchaser)/i.test(rowText) &&
        /(?:rating|credit|allocation|amount|price|share|%)/i.test(rowText) &&
        !/\b(?:limit|cap|covenant|max(?:imum)?|min(?:imum)?)\b/i.test(rowText);

      if (looksLikeBuyerHeader) {
        const mapped: { name: number; rating?: number; alloc?: number; price?: number; share?: number; shareHasPct?: boolean } = { name: rowCells[0]!.col };
        bAllocScale = currentSectionScale;
        for (const c of rowCells) {
          const txt = cleanLabel(String(c.evaluatedValue ?? c.cachedValue ?? "")).toLowerCase();
          if (/(?:buyer|transferee|purchaser)/i.test(txt) && !/(?:rating|share|%|alloc|amount|price|\bgroup\b)/i.test(txt)) {
            mapped.name = c.col;
          } else if (/(?:rating|s&p|moody|fitch)/i.test(txt)) {
            mapped.rating = c.col;
          } else if (/(?:price|¢|cents)/i.test(txt)) {
            mapped.price = c.col;
          } else if (/(?:alloc|credit\s+amount|purchase\s+amount|gross\s+credit|amount|commitment)/i.test(txt) && !/%|share/i.test(txt)) {
            mapped.alloc = c.col;
            const cs = detectRowScaleHint(txt);
            if (cs !== undefined) bAllocScale = cs;
          } else if (/(?:share|mix|%|pct|weight)/i.test(txt) && !/price|¢/i.test(txt)) {
            mapped.share = c.col;
            mapped.shareHasPct = /%|pct|percent/i.test(txt);
          }
        }
        inBuyerTable = true;
        bCols = mapped;
        continue;
      }

      if (inBuyerTable && bCols) {
        const nameCell = sheet.cells.get(`${colNumToLetter(bCols.name)}${r}`);
        const nameStr = cleanLabel(String(nameCell?.evaluatedValue ?? nameCell?.cachedValue ?? ""));
        if (!nameStr || /^(?:total|subtotal|sum|all\s+buyers|all\s+transferees|aggregate|weighted\s+average|grand\s+total)\b/i.test(nameStr)) {
          inBuyerTable = false;
          bCols = null;
          continue;
        }
        const refs: SolarTransferCellRef[] = [];
        if (nameCell) refs.push({ sheet: sheet.name, address: nameCell.address, label: nameStr });
        let creditRating: string | undefined;
        let creditAllocation: number | undefined;
        let purchasePriceCentsPerDollar: number | undefined;
        let sharePct: number | undefined;

        if (bCols.rating !== undefined) {
          const rc = sheet.cells.get(`${colNumToLetter(bCols.rating)}${r}`);
          const rv = cleanLabel(String(rc?.evaluatedValue ?? rc?.cachedValue ?? ""));
          if (rv) creditRating = rv;
        }
        if (bCols.alloc !== undefined) {
          const ac = sheet.cells.get(`${colNumToLetter(bCols.alloc)}${r}`);
          if (ac) {
            const p = parseCellNumeric(ac);
            if (p) {
              creditAllocation = p.inlineSuffixScaled ? p.value : p.value * bAllocScale;
              refs.push({ sheet: sheet.name, address: ac.address, label: `${nameStr} Allocation` });
            }
          }
        }
        if (bCols.price !== undefined) {
          const pc = sheet.cells.get(`${colNumToLetter(bCols.price)}${r}`);
          if (pc) {
            const p = parseCellNumeric(pc);
            if (p) purchasePriceCentsPerDollar = normalizeTransferPriceCents(p.value, p.isPercentFmt, p.isAlreadyPctPoints);
          }
        }
        if (bCols.share !== undefined) {
          const sc = sheet.cells.get(`${colNumToLetter(bCols.share)}${r}`);
          if (sc) {
            const p = parseCellNumeric(sc);
            if (p) {
              sharePct = normalizePct(p.value, p.isPercentFmt, p.isAlreadyPctPoints, bCols.shareHasPct);
              refs.push({ sheet: sheet.name, address: sc.address, label: `${nameStr} Share` });
            }
          }
        }
        if (creditAllocation !== undefined || sharePct !== undefined) {
          sheetBuyers.push({
            buyer: nameStr,
            buyerGroup: normalizeBuyerGroup(nameStr) || nameStr.toLowerCase(),
            creditRating,
            isInvestmentGrade: isInvestmentGradeRating(creditRating),
            creditAllocation,
            purchasePriceCentsPerDollar,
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
      classifySolarMetricRow(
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

    if (sheetBuyers.length > 0) {
      if (!capturedPrimaryBuyers) {
        buyers.push(...sheetBuyers);
        capturedPrimaryBuyers = true;
      } else {
        warnings.push(`Ignored secondary §6418 buyer schedule on sheet "${sheet.name}" (${sheetBuyers.length} rows) to avoid double-counting.`);
      }
    }
  }

  return { currency, periodLabel, hasAnchor, metrics, buyers, formulaErrors, staleCells, warnings };
}

function parseSolarPdf(pdf: PdfExtractionResult, opts: SolarTransferAuditOptions): ParsedSolarSchedule {
  const warnings: string[] = [];
  const metrics: ParsedSolarSchedule["metrics"] = {};
  const buyers: TaxCreditBuyerRow[] = [];

  const corpusParts: string[] = [pdf.fileName];
  for (const t of pdf.tables) {
    corpusParts.push(t.title, t.bannerText ?? "", ...t.headers);
    for (const r of t.rows) corpusParts.push(r.label);
  }
  for (const c of pdf.narrativeClaims) corpusParts.push(c.label, c.contextSnippet);
  const corpus = corpusParts.join(" | ");
  const hasAnchor = hasSolarTransferAnchor(corpus);
  const currency = (opts.currency && VALID_CURRENCIES.has(opts.currency.toUpperCase())
    ? opts.currency.toUpperCase()
    : detectCurrencyFromText(corpus)) ?? "USD";

  let periodLabel = "Current Financial Close";
  const periodMatch = corpus.match(/\b((?:Q[1-4]\s*20\d{2})|(?:FY\s*20\d{2})|(?:20\d{2}[-/]\d{2}[-/]\d{2}))\b/i);
  if (periodMatch) periodLabel = periodMatch[1]!;

  const isNonBannerRow = (l: string) =>
    /(?:dc\s*\/\s*ac|inverter\s+loading|(?:dc|ac)\s+(?:nameplate\s+|installed\s+|total\s+)?capacity|capacity\s*\(\s*[gmk]?w|mwdc|mwac|kwdc|gwdc|capacity\s+factor|annual\s+(?:p50\s+)?(?:net\s+)?(?:solar\s+)?(?:generation|output|yield|energy)|gwh|twh|degradation|(?:per|\/)\s*k?wdc|epc\s+unit\s+cost|itc\s+rate|adder|step[\s-]+up|transfer\s+(?:purchase\s+)?price|(?:transfer|broker|transaction|insurance).*(?:%|pct|percent)|advance\s+rate|recapture\s+insurance\s+coverage|ig\s+(?:corporate\s+)?(?:tax[\s-]+credit\s+)?buyer|ppa\s+(?:strike|price|rate|tariff)|dscr|llcr)/i.test(l);

  const extractPdfRating = (lbl: string): string | undefined => {
    const ratingTok = "(?:AAA|AA[+-]?|A[+-]?|BBB[+-]?|BB[+-]?|B[+-]?|CCC[+-]?|CC|C|D|Aaa|Aa[1-3]|A[1-3]|Baa[1-3]|Ba[1-3]|B[1-3]|Caa[1-3]?|Ca|NR|Unrated)";
    const paren = lbl.match(new RegExp(`\\(\\s*(${ratingTok}(?:\\s*[/,]\\s*${ratingTok})*)\\s*\\)`));
    if (paren) return paren[1];
    const trail = lbl.match(new RegExp(`(?:[-–—|:]\\s*)(${ratingTok}(?:\\s*[/,]\\s*${ratingTok})*)\\s*$`));
    if (trail) return trail[1];
    const multi = lbl.match(/\b(AAA|AA[+-]?|A[+-]|BBB[+-]?|BB[+-]?|B[+-]|CCC[+-]?|Aaa|Aa[1-3]|A[1-3]|Baa[1-3]|Ba[1-3]|B[1-3]|Caa[1-3]?|NR|Unrated)\b/);
    return multi?.[1];
  };

  let capturedPrimaryPdfBuyers = false;

  for (const table of pdf.tables) {
    const headerStr = `${table.title} ${table.bannerText ?? ""} ${table.headers.join(" ")}`;
    const explicitBanner = table.bannerScale !== undefined ? Number(table.bannerScale) : (detectBannerScaleFromText(headerStr) ?? 1);
    const isBuyerTable =
      /(?:tax[\s-]+credit\s+buyer|transferee|corporate\s+buyer|purchaser)/i.test(headerStr) &&
      /(?:allocation|amount|price|share|%|rating)/i.test(headerStr);

    if (isBuyerTable) {
      const headersLow = table.headers.map((h) => h.toLowerCase());
      const numericOnlyHeaders = headersLow.filter(
        (h) => !/(?:buyer|transferee|purchaser|name|rating|s&p|moody|fitch|\bgroup\b)/i.test(h) || /(?:alloc|amount|share|%|price)/i.test(h),
      );
      const allocIdx = numericOnlyHeaders.findIndex((h) => /(?:alloc|amount|credit|commitment)/i.test(h) && !/%|share|price/i.test(h));
      const priceIdx = numericOnlyHeaders.findIndex((h) => /(?:price|¢|cents)/i.test(h));
      const shareIdx = numericOnlyHeaders.findIndex((h) => /(?:share|mix|%|pct|weight)/i.test(h) && !/price|¢/i.test(h));
      const shareHasPct = shareIdx >= 0 ? /%|pct|percent/i.test(numericOnlyHeaders[shareIdx]!) : false;
      const allocScale = allocIdx >= 0 ? (detectRowScaleHint(numericOnlyHeaders[allocIdx]!) ?? explicitBanner) : explicitBanner;
      const tableBuyers: TaxCreditBuyerRow[] = [];

      for (const row of table.rows) {
        const lbl = cleanLabel(row.label);
        if (!lbl || /^(?:total|subtotal|sum|all\s+buyers|all\s+transferees|aggregate|weighted\s+average|grand\s+total)\b/i.test(lbl)) continue;
        const pickCell = (headerRe: RegExp, excludeRe: RegExp | null, fallbackIdx: number) => {
          const byHeader = row.cells.find((x) => {
            const ch = (x.colHeader ?? "").toLowerCase();
            return ch.length > 0 && headerRe.test(ch) && (!excludeRe || !excludeRe.test(ch));
          });
          if (byHeader) return byHeader;
          if (fallbackIdx < 0) return undefined;
          return row.cells.find((x) => x.colIndex === fallbackIdx) ?? row.cells[fallbackIdx];
        };
        const parsePdfBuyerCell = (c: typeof row.cells[number] | undefined, undoBanner = false) => {
          if (!c || c.parsed.isZeroDash) return undefined;
          let val = Number(c.parsed.valueMicro) / 1e6;
          const hasInline = c.scaleSource === "suffix" && c.parsed.scaleMultiplier > 1n;
          if (undoBanner && !hasInline && c.scaleSource === "banner" && c.appliedScale > 1n) val = val / Number(c.appliedScale);
          return { val, isAlreadyPct: c.parsed.isPercent, scaled: !undoBanner && (c.parsed.scaleMultiplier > 1n || c.appliedScale > 1n), header: c.colHeader ?? "" };
        };
        const aCell = pickCell(/(?:alloc|amount|credit|commitment)/i, /%|share|price/i, allocIdx);
        const prCell = pickCell(/(?:price|¢|cents)/i, null, priceIdx);
        const shCell = pickCell(/(?:share|mix|%|pct|weight)/i, /price|¢/i, shareIdx);
        const a = parsePdfBuyerCell(aCell, false);
        const pr = parsePdfBuyerCell(prCell, true);
        const sh = parsePdfBuyerCell(shCell, true);
        const creditRating = extractPdfRating(lbl);
        const cellAllocScale = a ? (detectRowScaleHint(a.header) ?? allocScale) : allocScale;
        const creditAllocation = a ? (a.scaled ? a.val : a.val * cellAllocScale) : undefined;
        const sharePct = sh ? normalizePct(sh.val, false, sh.isAlreadyPct, shareHasPct || /%|pct|percent/i.test(sh.header)) : undefined;
        if (creditAllocation !== undefined || sharePct !== undefined) {
          tableBuyers.push({
            buyer: lbl,
            buyerGroup: normalizeBuyerGroup(lbl) || lbl.toLowerCase(),
            creditRating,
            isInvestmentGrade: isInvestmentGradeRating(creditRating),
            creditAllocation,
            purchasePriceCentsPerDollar: pr ? normalizeTransferPriceCents(pr.val, false, pr.isAlreadyPct) : undefined,
            sharePct,
            refs: [{ sheet: `PDF p.${table.page}`, address: `R${row.rowIndex}`, label: lbl }],
          });
        }
      }
      if (tableBuyers.length > 0) {
        if (!capturedPrimaryPdfBuyers) {
          buyers.push(...tableBuyers);
          capturedPrimaryPdfBuyers = true;
        } else {
          warnings.push(`Ignored secondary PDF §6418 buyer table on page ${table.page} (${tableBuyers.length} rows) to avoid double-counting.`);
        }
      }
      continue;
    }

    for (const row of table.rows) {
      const lbl = cleanLabel(row.label);
      if (!lbl || row.cells.length === 0) continue;
      const cell = row.cells.find((c) => !c.parsed.isZeroDash);
      if (!cell) continue;
      let rawNum = Number(cell.parsed.valueMicro) / 1e6;
      if (!Number.isFinite(rawNum)) continue;
      const hasInline = cell.scaleSource === "suffix" && cell.parsed.scaleMultiplier > 1n;
      const undoBanner = isNonBannerRow(lbl) && !hasInline && cell.scaleSource === "banner" && cell.appliedScale > 1n;
      if (undoBanner) rawNum = rawNum / Number(cell.appliedScale);
      const alreadyScaled = undoBanner ? false : (cell.parsed.scaleMultiplier > 1n || cell.appliedScale > 1n);
      const scale = alreadyScaled ? 1 : explicitBanner;
      classifySolarMetricRow(
        lbl,
        rawNum,
        false,
        cell.parsed.isPercent,
        alreadyScaled,
        scale,
        { sheet: `PDF p.${table.page}`, address: `R${row.rowIndex}`, label: lbl },
        metrics,
      );
    }
  }

  for (const claim of pdf.narrativeClaims) {
    const rawNum = Number(claim.parsed.valueMicro) / 1e6;
    if (!Number.isFinite(rawNum)) continue;
    classifySolarMetricRow(
      claim.label,
      rawNum,
      false,
      claim.parsed.isPercent,
      claim.parsed.scaleMultiplier > 1n,
      1,
      { sheet: `PDF p.${claim.page}`, address: claim.id, label: claim.label },
      metrics,
    );
  }

  return { currency, periodLabel, hasAnchor, metrics, buyers, formulaErrors: [], staleCells: [], warnings };
}

export function auditSolarTaxCreditTransfer(
  source: XlsxWorkbookModel | PdfExtractionResult,
  opts: SolarTransferAuditOptions = {},
): SolarTransferAuditReport {
  const isPdf = "tables" in source;
  const parsed = isPdf ? parseSolarPdf(source, opts) : parseSolarWorkbook(source, opts);
  const ccy = parsed.currency;
  const warnings = [...parsed.warnings];
  const checks: SolarTransferCheck[] = [];

  const isBenchmarkCcy = ccy === "USD" || ccy === "EUR" || ccy === "GBP";
  const minP50CfPct = opts.minP50CfPct ?? 20.0;
  const maxDegradationPct = opts.maxDegradationPct ?? 0.55;
  const maxEpcPerWdc = opts.maxEpcPerWdc ?? (isBenchmarkCcy ? 1.35 : undefined);
  const maxFmvStepUpPct = opts.maxFmvStepUpPct ?? 20.0;
  const minTransferPriceCents = opts.minTransferPriceCents ?? 88.0;
  const maxTransferFeePct = opts.maxTransferFeePct ?? 4.5;
  const maxBridgeAdvancePct = opts.maxBridgeAdvancePct ?? 90.0;
  const minP50Dscr = opts.minP50Dscr ?? 1.3;
  const minP90Dscr = opts.minP90Dscr ?? 1.15;
  const minLlcr = opts.minLlcr ?? 1.35;
  const minRecaptureInsPct = opts.minRecaptureInsPct ?? 100.0;
  const minIgBuyerPct = opts.minIgBuyerPct ?? 80.0;
  const maxSingleBuyerPct = opts.maxSingleBuyerPct ?? 50.0;
  const materiality = opts.materiality !== undefined ? opts.materiality : 10_000;
  const tol = (base: number) =>
    materiality === 0 ? Math.max(1e-6, Math.abs(base) * 1e-12) : Math.max(materiality, Math.abs(base) * 1e-6);

  const m = parsed.metrics;
  const extractedCount = Object.values(m).filter((x) => x !== undefined).length;
  if (!parsed.hasAnchor || (extractedCount < 3 && parsed.buyers.length === 0 && parsed.formulaErrors.length === 0)) {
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
      metrics: { solarScore: 0, solarGrade: "F" },
      buyers: [],
      checks: [],
      warnings: ["No institutional Utility-Scale Solar + IRA §6418 Direct Tax-Credit Transferability schedule detected."],
      summary: "INCOMPLETE — Source does not contain a Utility-Scale Solar + IRA §6418 Tax-Credit Transferability schedule.",
    };
  }

  // ── SOLX-ERR: Fail-Closed Formula Error & Stale Cache Gate ──
  if (parsed.formulaErrors.length > 0 || parsed.staleCells.length > 0) {
    const errCount = parsed.formulaErrors.length;
    const staleCount = parsed.staleCells.length;
    checks.push({
      id: "SOLX-ERR",
      category: "Formula & Integrity Gate",
      title: "Fail-Closed Formula Error & Stale Cache Integrity Gate",
      status: errCount > 0 ? "FAIL" : "WATCH",
      expected: "0 formula errors, 0 stale cached cells",
      actual: `${errCount} formula error(s), ${staleCount} stale cell(s)`,
      detail:
        errCount > 0
          ? `Detected ${errCount} Excel formula error cell(s) (${parsed.formulaErrors.slice(0, 4).map((r) => `${r.sheet}!${r.address}`).join(", ")}) — §6418 transfer audit fails closed.`
          : `Detected ${staleCount} stale cached formula cell(s).`,
      refs: [...parsed.formulaErrors, ...parsed.staleCells].slice(0, 6),
    });
  }

  // ── SOLX-NEG: Physical & Tax-Credit Bounds Integrity Gate ──
  const negViolations: string[] = [];
  const negRefs: SolarTransferCellRef[] = [];
  const checkNonNeg = (em: ExtractedMetric | undefined, name: string) => {
    if (em && em.value < 0) {
      negViolations.push(`${name} = ${em.value}`);
      negRefs.push(em.ref);
    }
  };
  checkNonNeg(m.dcCapacityMw, "DC Capacity");
  checkNonNeg(m.acCapacityMw, "AC Capacity");
  checkNonNeg(m.dcAcRatio, "DC/AC Ratio");
  checkNonNeg(m.annualP50GenGwh, "Annual P50 Gen");
  checkNonNeg(m.epcCost, "EPC Cost");
  checkNonNeg(m.totalProjectCapex, "Total Project CapEx");
  checkNonNeg(m.epcCostPerWdc, "EPC Cost/Wdc");
  checkNonNeg(m.eligibleTaxBasis, "Eligible Tax Basis");
  checkNonNeg(m.grossTaxCredit, "Gross Tax Credit");
  checkNonNeg(m.netTransferProceeds, "Net Transfer Proceeds");
  checkNonNeg(m.taxCreditBridgeLoan, "Tax-Credit Bridge Loan");
  checkNonNeg(m.seniorTermDebt, "Senior Term Debt");
  checkNonNeg(m.sponsorEquity, "Sponsor Equity");
  checkNonNeg(m.totalFundingSources, "Total Funding Sources");
  checkNonNeg(m.annualSolarRevenue, "Annual Solar Revenue");
  checkNonNeg(m.annualOmExpense, "Annual O&M Expense");
  checkNonNeg(m.ppaStrikePerMwh, "PPA Strike ($/MWh)");
  checkNonNeg(m.transferFeeAndInsuranceAmt, "Transfer Fees & Insurance ($)");
  checkNonNeg(m.fmvStepUpPct, "FMV Step-Up (%)");
  checkNonNeg(m.annualDebtService, "Annual Debt Service");
  checkNonNeg(m.p50Dscr, "P50 DSCR");
  checkNonNeg(m.p90Dscr, "P90 DSCR");
  checkNonNeg(m.llcr, "LLCR");
  if (m.p50CapacityFactorPct && (m.p50CapacityFactorPct.value < 0 || m.p50CapacityFactorPct.value > 50)) {
    negViolations.push(`Solar P50 CF ${m.p50CapacityFactorPct.value}% outside [0, 50%]`);
    negRefs.push(m.p50CapacityFactorPct.ref);
  }
  if (m.annualDegradationPct && (m.annualDegradationPct.value < 0 || m.annualDegradationPct.value > 10)) {
    negViolations.push(`Degradation ${m.annualDegradationPct.value}% outside [0, 10%]`);
    negRefs.push(m.annualDegradationPct.ref);
  }
  if (m.transferPriceCentsPerDollar && (m.transferPriceCentsPerDollar.value <= 0 || m.transferPriceCentsPerDollar.value > 100)) {
    negViolations.push(`§6418 Transfer Price ${m.transferPriceCentsPerDollar.value}¢/$ outside (0, 100¢]`);
    negRefs.push(m.transferPriceCentsPerDollar.ref);
  }
  if (m.transferFeeAndInsurancePct && (m.transferFeeAndInsurancePct.value < 0 || m.transferFeeAndInsurancePct.value > 100)) {
    negViolations.push(`Transfer Fees & Ins ${m.transferFeeAndInsurancePct.value}% outside [0, 100%]`);
    negRefs.push(m.transferFeeAndInsurancePct.ref);
  }
  if (m.bridgeAdvanceRatePct && (m.bridgeAdvanceRatePct.value < 0 || m.bridgeAdvanceRatePct.value > 150)) {
    negViolations.push(`Bridge Advance Rate ${m.bridgeAdvanceRatePct.value}% outside [0, 150%]`);
    negRefs.push(m.bridgeAdvanceRatePct.ref);
  }
  if (m.recaptureInsuranceCoveragePct && (m.recaptureInsuranceCoveragePct.value < 0 || m.recaptureInsuranceCoveragePct.value > 150)) {
    negViolations.push(`Recapture Insurance ${m.recaptureInsuranceCoveragePct.value}% outside [0, 150%]`);
    negRefs.push(m.recaptureInsuranceCoveragePct.ref);
  }
  if (m.baseItcRatePct && (m.baseItcRatePct.value < 0 || m.baseItcRatePct.value > 50)) {
    negViolations.push(`Base ITC Rate ${m.baseItcRatePct.value}% outside [0, 50%]`);
    negRefs.push(m.baseItcRatePct.ref);
  }
  if (m.energyCommunityAdderPct && (m.energyCommunityAdderPct.value < 0 || m.energyCommunityAdderPct.value > 20)) {
    negViolations.push(`Energy Community Adder ${m.energyCommunityAdderPct.value}% outside [0, 20%]`);
    negRefs.push(m.energyCommunityAdderPct.ref);
  }
  if (m.domesticContentAdderPct && (m.domesticContentAdderPct.value < 0 || m.domesticContentAdderPct.value > 20)) {
    negViolations.push(`Domestic Content Adder ${m.domesticContentAdderPct.value}% outside [0, 20%]`);
    negRefs.push(m.domesticContentAdderPct.ref);
  }
  if (m.effectiveItcRatePct && (m.effectiveItcRatePct.value < 0 || m.effectiveItcRatePct.value > 70)) {
    negViolations.push(`Effective ITC Rate ${m.effectiveItcRatePct.value}% outside [0, 70%]`);
    negRefs.push(m.effectiveItcRatePct.ref);
  }
  for (const b of parsed.buyers) {
    if (b.creditAllocation !== undefined && b.creditAllocation < 0) {
      negViolations.push(`Buyer ${b.buyer} negative allocation`);
      if (b.refs[0]) negRefs.push(b.refs[0]);
    }
    if (b.purchasePriceCentsPerDollar !== undefined && (b.purchasePriceCentsPerDollar <= 0 || b.purchasePriceCentsPerDollar > 100)) {
      negViolations.push(`Buyer ${b.buyer} transfer price ${b.purchasePriceCentsPerDollar}¢/$ outside (0, 100¢]`);
      if (b.refs[0]) negRefs.push(b.refs[0]);
    }
    if (b.sharePct !== undefined && (b.sharePct < 0 || b.sharePct > 100)) {
      negViolations.push(`Buyer ${b.buyer} share ${b.sharePct}% outside [0, 100%]`);
      if (b.refs[0]) negRefs.push(b.refs[0]);
    }
  }
  if (negViolations.length > 0) {
    checks.push({
      id: "SOLX-NEG",
      category: "Formula & Integrity Gate",
      title: "Physical & IRA §6418 Bounds Integrity Gate",
      status: "FAIL",
      expected: "Valid non-negative balances & physical/statutory bounds",
      actual: negViolations.slice(0, 3).join("; "),
      detail: `Impossible negative or out-of-range Solar / §6418 figures detected: ${negViolations.join("; ")}.`,
      refs: negRefs.slice(0, 6),
    });
  }

  // ── Category 1: Solar PV Physics, Yield & EPC CapEx ──
  const calcDcAc = m.dcCapacityMw && m.acCapacityMw && m.acCapacityMw.value > 0 ? m.dcCapacityMw.value / m.acCapacityMw.value : undefined;
  const effDcAc = m.dcAcRatio?.value ?? calcDcAc;
  if (effDcAc !== undefined) {
    const tieBroken = m.dcAcRatio && calcDcAc !== undefined && Math.abs(m.dcAcRatio.value - calcDcAc) > 0.03;
    const status: SolarTransferCheckStatus =
      tieBroken || effDcAc < 1.0 || effDcAc > 1.75 ? "FAIL" : effDcAc < 1.15 || effDcAc > 1.5 ? "WATCH" : "PASS";
    const refs: SolarTransferCellRef[] = [];
    if (m.dcAcRatio) refs.push(m.dcAcRatio.ref);
    if (m.dcCapacityMw) refs.push(m.dcCapacityMw.ref);
    if (m.acCapacityMw) refs.push(m.acCapacityMw.ref);
    checks.push({
      id: "SOLX-01A",
      category: "Solar PV Physics, Yield & EPC CapEx",
      title: "DC/AC Inverter Loading Ratio Tie & Engineering Envelope (1.15x–1.50x)",
      status,
      expected: calcDcAc !== undefined ? `${fmtMult(calcDcAc)} (1.15x–1.50x)` : "1.15x–1.50x",
      actual: fmtMult(m.dcAcRatio?.value ?? effDcAc),
      detail: tieBroken
        ? `Reported DC/AC ratio (${fmtMult(m.dcAcRatio!.value)}) breaks against MWdc / MWac (${fmtMult(calcDcAc)}).`
        : status === "PASS"
          ? `DC/AC inverter loading ratio (${fmtMult(effDcAc)}) sits inside standard utility-scale PV engineering range.`
          : `DC/AC ratio (${fmtMult(effDcAc)}) sits outside utility-scale PV range (1.15x–1.50x), signaling clipping or undersizing risk.`,
      refs,
    });
  }

  // SOLX-01B: P50 Capacity Factor & Annual GWh Yield Tie (MWdc × 8.76 × NCF% = GWh)
  if (m.dcCapacityMw && m.p50CapacityFactorPct && m.annualP50GenGwh) {
    const expectedGwh = m.dcCapacityMw.value * 8.76 * (m.p50CapacityFactorPct.value / 100);
    const actualGwh = m.annualP50GenGwh.value;
    const gwhTol = materiality === 0 ? Math.max(1e-4, expectedGwh * 1e-4) : Math.max(0.5, expectedGwh * 0.005);
    const tieOk = Math.abs(actualGwh - expectedGwh) <= gwhTol;
    const cfHard = Math.min(13.0, minP50CfPct);
    const status: SolarTransferCheckStatus =
      !tieOk || m.p50CapacityFactorPct.value < cfHard ? "FAIL" : m.p50CapacityFactorPct.value < minP50CfPct ? "WATCH" : "PASS";
    checks.push({
      id: "SOLX-01B",
      category: "Solar PV Physics, Yield & EPC CapEx",
      title: `P50 Solar Generation Yield Tie (MWdc × 8.76 × CF%) & Floor (>= ${fmtPct(minP50CfPct, 1)})`,
      status,
      expected: `${expectedGwh.toFixed(2)} GWh (CF >= ${fmtPct(minP50CfPct, 1)})`,
      actual: `${actualGwh.toFixed(2)} GWh (CF ${fmtPct(m.p50CapacityFactorPct.value, 1)})`,
      detail: !tieOk
        ? `Reported Annual P50 Generation (${actualGwh.toFixed(2)} GWh) breaks against MWdc × 8.76 × CF% (${expectedGwh.toFixed(2)} GWh).`
        : `Annual P50 solar yield (${actualGwh.toFixed(2)} GWh at ${fmtPct(m.p50CapacityFactorPct.value, 1)} CF) ties cleanly to nameplate MWdc.`,
      refs: [m.annualP50GenGwh.ref, m.dcCapacityMw.ref, m.p50CapacityFactorPct.ref],
    });
  } else if (m.p50CapacityFactorPct) {
    const cfHard = Math.min(13.0, minP50CfPct);
    const status: SolarTransferCheckStatus =
      m.p50CapacityFactorPct.value < cfHard ? "FAIL" : m.p50CapacityFactorPct.value < minP50CfPct ? "WATCH" : "PASS";
    checks.push({
      id: "SOLX-01B",
      category: "Solar PV Physics, Yield & EPC CapEx",
      title: `P50 Solar Net Capacity Factor Floor (>= ${fmtPct(minP50CfPct, 1)})`,
      status,
      expected: `>= ${fmtPct(minP50CfPct, 1)}`,
      actual: fmtPct(m.p50CapacityFactorPct.value, 1),
      detail: `Solar P50 net capacity factor is ${fmtPct(m.p50CapacityFactorPct.value, 1)}.`,
      refs: [m.p50CapacityFactorPct.ref],
    });
  }

  if (m.annualDegradationPct) {
    const d = m.annualDegradationPct.value;
    const hardCap = Math.max(0.85, maxDegradationPct + 0.3);
    const status: SolarTransferCheckStatus = d > hardCap ? "FAIL" : d > maxDegradationPct ? "WATCH" : "PASS";
    checks.push({
      id: "SOLX-01C",
      category: "Solar PV Physics, Yield & EPC CapEx",
      title: `Annual PV Module Degradation Ceiling (<= ${fmtPct(maxDegradationPct)}/yr)`,
      status,
      expected: `<= ${fmtPct(maxDegradationPct)}/yr`,
      actual: `${fmtPct(d)}/yr`,
      detail:
        status === "PASS"
          ? `Annual PV degradation (${fmtPct(d)}/yr) matches tier-1 N-type/TOPCon module warranties.`
          : `Elevated module degradation (${fmtPct(d)}/yr) erodes tail cash flows and LLCR.`,
      refs: [m.annualDegradationPct.ref],
    });
  }

  const calcEpcPerWdc = m.epcCost && m.dcCapacityMw && m.dcCapacityMw.value > 0 ? m.epcCost.value / (m.dcCapacityMw.value * 1e6) : undefined;
  const effEpcPerWdc = m.epcCostPerWdc?.value ?? calcEpcPerWdc;
  const epcTieBroken = m.epcCostPerWdc && calcEpcPerWdc !== undefined && Math.abs(m.epcCostPerWdc.value - calcEpcPerWdc) > 0.02;
  if ((effEpcPerWdc !== undefined && maxEpcPerWdc !== undefined) || epcTieBroken) {
    const hardCap = maxEpcPerWdc !== undefined ? Math.max(1.85, maxEpcPerWdc + 0.5) : Number.POSITIVE_INFINITY;
    const status: SolarTransferCheckStatus =
      Boolean(epcTieBroken) || (effEpcPerWdc !== undefined && effEpcPerWdc > hardCap)
        ? "FAIL"
        : effEpcPerWdc !== undefined && maxEpcPerWdc !== undefined && effEpcPerWdc > maxEpcPerWdc
          ? "WATCH"
          : "PASS";
    const refs: SolarTransferCellRef[] = [];
    if (m.epcCostPerWdc) refs.push(m.epcCostPerWdc.ref);
    if (m.epcCost) refs.push(m.epcCost.ref);
    if (m.dcCapacityMw) refs.push(m.dcCapacityMw.ref);
    checks.push({
      id: "SOLX-01D",
      category: "Solar PV Physics, Yield & EPC CapEx",
      title: `EPC Installed Unit Cost per Wdc Tie & Benchmark (${maxEpcPerWdc !== undefined ? `<= ${ccySymbol(ccy)}${maxEpcPerWdc.toFixed(2)}/Wdc` : "Tie"})`,
      status,
      expected: calcEpcPerWdc !== undefined ? `${ccySymbol(ccy)}${calcEpcPerWdc.toFixed(2)}/Wdc` : `${ccySymbol(ccy)}${maxEpcPerWdc!.toFixed(2)}/Wdc`,
      actual: effEpcPerWdc !== undefined ? `${ccySymbol(ccy)}${effEpcPerWdc.toFixed(2)}/Wdc` : "—",
      detail: epcTieBroken
        ? `Reported EPC $/Wdc (${effEpcPerWdc!.toFixed(2)}) breaks against EPC Cost / DC Watts (${calcEpcPerWdc!.toFixed(2)}).`
        : `Utility-scale solar EPC unit cost is ${ccySymbol(ccy)}${effEpcPerWdc!.toFixed(2)}/Wdc.`,
      refs,
    });
  }

  // ── Category 2: IRA §48E Credit Stack, FMV Step-Up & §6418 Proceeds ──
  const hasAdderParts = m.baseItcRatePct !== undefined && (m.energyCommunityAdderPct !== undefined || m.domesticContentAdderPct !== undefined);
  const calcItcRate = m.baseItcRatePct !== undefined
    ? m.baseItcRatePct.value + (m.energyCommunityAdderPct?.value ?? 0) + (m.domesticContentAdderPct?.value ?? 0)
    : undefined;
  const effItcRate = m.effectiveItcRatePct?.value ?? calcItcRate;
  if (effItcRate !== undefined) {
    const rateTieBroken = calcItcRate !== undefined && m.effectiveItcRatePct !== undefined && Math.abs(m.effectiveItcRatePct.value - calcItcRate) > 0.1;
    // Statutory IRA §48E utility-scale caps: Base <= 30%, Energy Community <= 10%, Domestic Content <= 10%, Total <= 50%
    const subCapBreach =
      (m.baseItcRatePct !== undefined && m.baseItcRatePct.value > 30.0 + 1e-6) ||
      (m.energyCommunityAdderPct !== undefined && m.energyCommunityAdderPct.value > 10.0 + 1e-6) ||
      (m.domesticContentAdderPct !== undefined && m.domesticContentAdderPct.value > 10.0 + 1e-6);
    const exceedsCap = effItcRate > 50.0 + 1e-6 || subCapBreach;
    const status: SolarTransferCheckStatus = rateTieBroken || exceedsCap ? "FAIL" : "PASS";
    const refs: SolarTransferCellRef[] = [];
    if (m.effectiveItcRatePct) refs.push(m.effectiveItcRatePct.ref);
    if (m.baseItcRatePct) refs.push(m.baseItcRatePct.ref);
    if (m.energyCommunityAdderPct) refs.push(m.energyCommunityAdderPct.ref);
    if (m.domesticContentAdderPct) refs.push(m.domesticContentAdderPct.ref);
    checks.push({
      id: "SOLX-02A",
      category: "IRA §48E/§45Y Credit Stack, FMV Step-Up & §6418 Proceeds",
      title: "IRA §48E ITC Rate Stack Reconciliation (Base + Energy Community + Domestic Content <= 50% Cap)",
      status,
      expected: calcItcRate !== undefined ? `${fmtPct(calcItcRate, 1)} (<= 50.0% Statutory Cap)` : "<= 50.0% Statutory Cap",
      actual: fmtPct(effItcRate, 1),
      detail: exceedsCap
        ? `STATUTORY IRA BREACH: Effective ITC stack (${fmtPct(effItcRate, 1)}) breaches §48E statutory cap (Base <= 30%, EC <= 10%, DC <= 10%, Total <= 50%).`
        : rateTieBroken
          ? `Reported Effective ITC Rate (${fmtPct(m.effectiveItcRatePct!.value, 1)}) breaks against Base${hasAdderParts ? " + Adders" : ""} sum (${fmtPct(calcItcRate, 1)}).`
          : `Effective §48E ITC rate (${fmtPct(effItcRate, 1)}) reconciles cleanly within statutory IRA limits.`,
      refs,
    });
  }

  // SOLX-02B: Eligible Tax Basis & IRS FMV Step-Up Appraisal Ceiling (<= 20% over EPC Cost)
  const calcStepUpPct =
    m.eligibleTaxBasis && m.epcCost && m.epcCost.value > 0
      ? ((m.eligibleTaxBasis.value - m.epcCost.value) / m.epcCost.value) * 100
      : undefined;
  const effStepUpPct = m.fmvStepUpPct?.value ?? calcStepUpPct;
  if (effStepUpPct !== undefined) {
    const stepTieBroken = m.fmvStepUpPct && calcStepUpPct !== undefined && Math.abs(m.fmvStepUpPct.value - calcStepUpPct) > 0.5;
    const hardCap = Math.max(30.0, maxFmvStepUpPct + 10.0);
    const status: SolarTransferCheckStatus =
      stepTieBroken || effStepUpPct > hardCap ? "FAIL" : effStepUpPct > maxFmvStepUpPct ? "WATCH" : "PASS";
    const refs: SolarTransferCellRef[] = [];
    if (m.fmvStepUpPct) refs.push(m.fmvStepUpPct.ref);
    if (m.eligibleTaxBasis) refs.push(m.eligibleTaxBasis.ref);
    if (m.epcCost) refs.push(m.epcCost.ref);
    checks.push({
      id: "SOLX-02B",
      category: "IRA §48E/§45Y Credit Stack, FMV Step-Up & §6418 Proceeds",
      title: `IRS Eligible Basis FMV Step-Up Appraisal Ceiling (<= ${fmtPct(maxFmvStepUpPct, 1)} over EPC Cost)`,
      status,
      expected: calcStepUpPct !== undefined ? `${fmtPct(calcStepUpPct, 1)} (<= ${fmtPct(maxFmvStepUpPct, 1)})` : `<= ${fmtPct(maxFmvStepUpPct, 1)}`,
      actual: fmtPct(m.fmvStepUpPct?.value ?? effStepUpPct, 1),
      detail: stepTieBroken
        ? `Reported FMV Step-Up (${fmtPct(m.fmvStepUpPct!.value, 1)}) breaks against (Eligible Basis / EPC Cost − 1) = ${fmtPct(calcStepUpPct, 1)}.`
        : status === "FAIL"
          ? `IRS BASIS AUDIT RISK: FMV step-up (${fmtPct(effStepUpPct, 1)}) exceeds aggressive ceiling (${fmtPct(hardCap, 1)}), creating tax-credit disallowance & recapture exposure.`
          : `Eligible tax basis FMV step-up (${fmtPct(effStepUpPct, 1)}) sits within defensible third-party appraisal limits.`,
      refs,
    });
  }

  // SOLX-02C: Gross Tax Credit Tie (Eligible Tax Basis × Effective ITC Rate = Gross ITC)
  if (m.eligibleTaxBasis && effItcRate !== undefined && m.grossTaxCredit) {
    const expected = m.eligibleTaxBasis.value * (effItcRate / 100);
    const actual = m.grossTaxCredit.value;
    const delta = actual - expected;
    const ok = Math.abs(delta) <= tol(Math.max(expected, actual));
    const refs = [m.grossTaxCredit.ref, m.eligibleTaxBasis.ref];
    if (m.effectiveItcRatePct) refs.push(m.effectiveItcRatePct.ref);
    checks.push({
      id: "SOLX-02C",
      category: "IRA §48E/§45Y Credit Stack, FMV Step-Up & §6418 Proceeds",
      title: "Gross §48E Tax Credit Value Tie (Eligible Tax Basis × Effective ITC Rate)",
      status: ok ? "PASS" : "FAIL",
      expected: fmtMoney(expected, ccy),
      actual: fmtMoney(actual, ccy),
      delta: fmtMoney(delta, ccy),
      detail: ok
        ? `Gross §48E Tax Credit (${fmtMoney(actual, ccy)}) ties exactly to Eligible Basis (${fmtMoney(m.eligibleTaxBasis.value, ccy)}) × ${fmtPct(effItcRate, 1)}.`
        : `Gross §48E Tax Credit (${fmtMoney(actual, ccy)}) breaks against Basis × ITC Rate (${fmtMoney(expected, ccy)}) by ${fmtMoney(delta, ccy)}.`,
      refs,
    });
  }

  // SOLX-02D: §6418 Net Transfer Cash Proceeds Tie (Gross Credit × Transfer Price ¢/$ − Fees/Insurance = Net Transfer Proceeds)
  if (m.grossTaxCredit && m.transferPriceCentsPerDollar && m.netTransferProceeds) {
    const grossCash = m.grossTaxCredit.value * (m.transferPriceCentsPerDollar.value / 100);
    const feeFromPct =
      m.transferFeeAndInsurancePct !== undefined
        ? m.grossTaxCredit.value * (m.transferFeeAndInsurancePct.value / 100)
        : undefined;
    const feeConflict =
      m.transferFeeAndInsuranceAmt !== undefined &&
      feeFromPct !== undefined &&
      Math.abs(m.transferFeeAndInsuranceAmt.value - feeFromPct) > tol(Math.max(Math.abs(m.transferFeeAndInsuranceAmt.value), Math.abs(feeFromPct)));
    const negFee =
      (m.transferFeeAndInsuranceAmt !== undefined && m.transferFeeAndInsuranceAmt.value < 0) ||
      (m.transferFeeAndInsurancePct !== undefined && m.transferFeeAndInsurancePct.value < 0);
    const feeAmt =
      m.transferFeeAndInsuranceAmt !== undefined
        ? m.transferFeeAndInsuranceAmt.value
        : (feeFromPct ?? 0);
    const expected = grossCash - feeAmt;
    const actual = m.netTransferProceeds.value;
    const delta = actual - expected;
    const ok = !feeConflict && !negFee && Math.abs(delta) <= tol(Math.max(expected, actual));
    const refs = [m.netTransferProceeds.ref, m.grossTaxCredit.ref, m.transferPriceCentsPerDollar.ref];
    if (m.transferFeeAndInsuranceAmt) refs.push(m.transferFeeAndInsuranceAmt.ref);
    if (m.transferFeeAndInsurancePct) refs.push(m.transferFeeAndInsurancePct.ref);
    checks.push({
      id: "SOLX-02D",
      category: "IRA §48E/§45Y Credit Stack, FMV Step-Up & §6418 Proceeds",
      title: "IRA §6418 Net Transfer Cash Proceeds Bridge (Gross Credit × ¢/$ − Broker & Insurance Fees)",
      status: ok ? "PASS" : "FAIL",
      expected: fmtMoney(expected, ccy),
      actual: fmtMoney(actual, ccy),
      delta: fmtMoney(delta, ccy),
      detail: negFee
        ? `Invalid negative transfer fee/insurance input (${fmtMoney(feeAmt, ccy)}) breaks §6418 proceeds bridge.`
        : feeConflict
          ? `Reported Transfer Fees (${fmtMoney(m.transferFeeAndInsuranceAmt!.value, ccy)}) conflict with Transfer Fee % × Gross Credit (${fmtMoney(feeFromPct, ccy)}).`
          : ok
            ? `Net §6418 Transfer Proceeds (${fmtMoney(actual, ccy)}) reconciles cleanly to Gross Credit (${fmtMoney(m.grossTaxCredit.value, ccy)}) × ${m.transferPriceCentsPerDollar.value.toFixed(1)}¢/$ minus Fees/Insurance (${fmtMoney(feeAmt, ccy)}).`
            : `Net §6418 Transfer Proceeds (${fmtMoney(actual, ccy)}) diverges from expected net cash (${fmtMoney(expected, ccy)}) by ${fmtMoney(delta, ccy)}.`,
      refs,
    });
  }

  // ── Category 3: §6418 Pricing, Recapture Insurance & Bridge Loan ──
  const impliedFeePct =
    m.transferFeeAndInsuranceAmt && m.grossTaxCredit && m.grossTaxCredit.value > 0
      ? (m.transferFeeAndInsuranceAmt.value / m.grossTaxCredit.value) * 100
      : undefined;
  const effFeePct =
    m.transferFeeAndInsurancePct !== undefined && impliedFeePct !== undefined
      ? (m.transferFeeAndInsurancePct.value < 0 || impliedFeePct < 0
          ? Math.min(m.transferFeeAndInsurancePct.value, impliedFeePct)
          : Math.max(m.transferFeeAndInsurancePct.value, impliedFeePct))
      : (m.transferFeeAndInsurancePct?.value ?? impliedFeePct);
  if (m.transferPriceCentsPerDollar || effFeePct !== undefined) {
    const pxHard = Math.min(80.0, minTransferPriceCents);
    const pxFail = m.transferPriceCentsPerDollar !== undefined && m.transferPriceCentsPerDollar.value < pxHard;
    const pxWatch = m.transferPriceCentsPerDollar !== undefined && m.transferPriceCentsPerDollar.value < minTransferPriceCents;
    const feeHard = Math.max(7.5, maxTransferFeePct + 3.0);
    const feeFail = effFeePct !== undefined && (effFeePct < 0 || effFeePct > feeHard);
    const feeWatch = effFeePct !== undefined && effFeePct > maxTransferFeePct;
    const status: SolarTransferCheckStatus = pxFail || feeFail ? "FAIL" : pxWatch || feeWatch ? "WATCH" : "PASS";
    const refs: SolarTransferCellRef[] = [];
    const parts: string[] = [];
    if (m.transferPriceCentsPerDollar) {
      refs.push(m.transferPriceCentsPerDollar.ref);
      parts.push(`Price ${m.transferPriceCentsPerDollar.value.toFixed(1)}¢/$`);
    }
    if (effFeePct !== undefined) {
      if (m.transferFeeAndInsurancePct) refs.push(m.transferFeeAndInsurancePct.ref);
      else if (m.transferFeeAndInsuranceAmt) refs.push(m.transferFeeAndInsuranceAmt.ref);
      parts.push(`Fees+Ins ${fmtPct(effFeePct, 2)}`);
    }
    checks.push({
      id: "SOLX-03A",
      category: "§6418 Pricing, Recapture Insurance & Bridge Loan",
      title: `§6418 Transfer Price Floor (>= ${minTransferPriceCents.toFixed(1)}¢/$) & Fee+Insurance Cap (<= ${fmtPct(maxTransferFeePct, 1)})`,
      status,
      expected: `>= ${minTransferPriceCents.toFixed(1)}¢/$ · Fees <= ${fmtPct(maxTransferFeePct, 1)}`,
      actual: parts.join(" · "),
      detail:
        status === "PASS"
          ? `§6418 transfer execution (${parts.join(", ")}) reflects institutional market clearing terms.`
          : `Sub-market §6418 pricing or excessive transaction/insurance friction (${parts.join(", ")}) dilutes sponsor equity IRR.`,
      refs,
    });
  }

  // SOLX-03B: Tax-Credit Transfer Bridge Loan (TCTBL) Advance Rate Ceiling (<= 90% of Net Transfer Proceeds)
  const calcBridgeAdv =
    m.taxCreditBridgeLoan && m.netTransferProceeds && m.netTransferProceeds.value > 0
      ? (m.taxCreditBridgeLoan.value / m.netTransferProceeds.value) * 100
      : undefined;
  const effBridgeAdv = m.bridgeAdvanceRatePct?.value ?? calcBridgeAdv;
  if (effBridgeAdv !== undefined) {
    const advTieBroken = m.bridgeAdvanceRatePct && calcBridgeAdv !== undefined && Math.abs(m.bridgeAdvanceRatePct.value - calcBridgeAdv) > 0.25;
    const hardCap = Math.max(97.5, maxBridgeAdvancePct + 7.5);
    const status: SolarTransferCheckStatus =
      advTieBroken || effBridgeAdv < 0 || effBridgeAdv > hardCap ? "FAIL" : effBridgeAdv > maxBridgeAdvancePct ? "WATCH" : "PASS";
    const refs: SolarTransferCellRef[] = [];
    if (m.bridgeAdvanceRatePct) refs.push(m.bridgeAdvanceRatePct.ref);
    if (m.taxCreditBridgeLoan) refs.push(m.taxCreditBridgeLoan.ref);
    if (m.netTransferProceeds) refs.push(m.netTransferProceeds.ref);
    checks.push({
      id: "SOLX-03B",
      category: "§6418 Pricing, Recapture Insurance & Bridge Loan",
      title: `Tax-Credit Transfer Bridge Loan (TCTBL) Advance Rate Ceiling (<= ${fmtPct(maxBridgeAdvancePct, 1)} of Net Proceeds)`,
      status,
      expected: calcBridgeAdv !== undefined ? `${fmtPct(calcBridgeAdv, 1)} (<= ${fmtPct(maxBridgeAdvancePct, 1)})` : `<= ${fmtPct(maxBridgeAdvancePct, 1)}`,
      actual: fmtPct(m.bridgeAdvanceRatePct?.value ?? effBridgeAdv, 1),
      detail: advTieBroken
        ? `Reported Bridge Advance Rate (${fmtPct(m.bridgeAdvanceRatePct!.value, 1)}) breaks against Bridge Loan / Net Transfer Proceeds (${fmtPct(calcBridgeAdv, 1)}).`
        : status === "FAIL"
          ? `OVER-ADVANCED BRIDGE LOAN: TCTBL advance (${fmtPct(effBridgeAdv, 1)}) leaves insufficient buffer for §6418 settlement timing or pricing adjustments.`
          : `Tax-credit bridge advance rate (${fmtPct(effBridgeAdv, 1)}) maintains healthy collateral cushion against committed §6418 proceeds.`,
      refs,
    });
  }

  // SOLX-03C: Construction / Permanent Sources = Uses Reconciliation
  const hasFundingParts = Boolean(m.seniorTermDebt || m.taxCreditBridgeLoan || m.netTransferProceeds || m.sponsorEquity);
  if (hasFundingParts && (m.totalFundingSources || m.totalProjectCapex)) {
    const sumPerm = (m.seniorTermDebt?.value ?? 0) + (m.netTransferProceeds?.value ?? 0) + (m.sponsorEquity?.value ?? 0);
    const sumConst = m.taxCreditBridgeLoan
      ? (m.seniorTermDebt?.value ?? 0) + m.taxCreditBridgeLoan.value + (m.sponsorEquity?.value ?? 0)
      : undefined;
    const targetRef = m.totalFundingSources?.value ?? m.totalProjectCapex?.value;
    const useConst =
      sumConst !== undefined &&
      targetRef !== undefined &&
      Math.abs(targetRef - sumConst) < Math.abs(targetRef - sumPerm);
    const sumSources = useConst ? sumConst! : sumPerm;
    const sourcesTieOk = !m.totalFundingSources || Math.abs(m.totalFundingSources.value - sumSources) <= tol(Math.max(m.totalFundingSources.value, sumSources));
    const suTarget = m.totalProjectCapex?.value;
    const suActual = m.totalFundingSources?.value ?? sumSources;
    const suOk = suTarget === undefined || Math.abs(suActual - suTarget) <= tol(Math.max(suTarget, suActual));
    const ok = sourcesTieOk && suOk;
    const refs: SolarTransferCellRef[] = [];
    if (m.totalFundingSources) refs.push(m.totalFundingSources.ref);
    if (m.totalProjectCapex) refs.push(m.totalProjectCapex.ref);
    if (m.seniorTermDebt) refs.push(m.seniorTermDebt.ref);
    if (useConst && m.taxCreditBridgeLoan) refs.push(m.taxCreditBridgeLoan.ref);
    else if (m.netTransferProceeds) refs.push(m.netTransferProceeds.ref);
    if (m.sponsorEquity) refs.push(m.sponsorEquity.ref);
    checks.push({
      id: "SOLX-03C",
      category: "§6418 Pricing, Recapture Insurance & Bridge Loan",
      title: "Construction Sources & Uses Tie (Senior Debt + Net §6418 Proceeds + Sponsor Equity = Total CapEx)",
      status: ok ? "PASS" : "FAIL",
      expected: fmtMoney(suTarget ?? sumSources, ccy),
      actual: fmtMoney(suActual, ccy),
      delta: fmtMoney(suActual - (suTarget ?? sumSources), ccy),
      detail: !sourcesTieOk
        ? `Reported Total Funding Sources (${fmtMoney(m.totalFundingSources!.value, ccy)}) breaks against Debt + §6418 Proceeds + Sponsor Equity (${fmtMoney(sumSources, ccy)}).`
        : !suOk
          ? `Funding Sources (${fmtMoney(suActual, ccy)}) breaks against Total Project CapEx Uses (${fmtMoney(suTarget, ccy)}) by ${fmtMoney(suActual - suTarget!, ccy)}.`
          : `Permanent capital stack (${fmtMoney(suActual, ccy)}) reconciles cleanly to Total Project CapEx.`,
      refs,
    });
  }

  // ── Category 4: PPA Revenue, CFADS & Project Debt Coverage ──
  const expectedPpaRev =
    m.annualP50GenGwh && m.ppaStrikePerMwh
      ? m.annualP50GenGwh.value * 1000 * m.ppaStrikePerMwh.value
      : undefined;
  const ppaRevBroken =
    expectedPpaRev !== undefined &&
    m.annualSolarRevenue !== undefined &&
    Math.abs(m.annualSolarRevenue.value - expectedPpaRev) > tol(Math.max(expectedPpaRev, m.annualSolarRevenue.value));
  if (m.annualSolarRevenue && m.annualOmExpense && m.projectCfads) {
    if (m.annualOmExpense.value < 0) warnings.push(`Annual O&M Expense (${fmtMoney(m.annualOmExpense.value, ccy)}) reported as negative outflow.`);
    const expected = m.annualSolarRevenue.value - m.annualOmExpense.value;
    const actual = m.projectCfads.value;
    const delta = actual - expected;
    const cfadsOk = m.annualOmExpense.value >= 0 && Math.abs(delta) <= tol(Math.max(Math.abs(expected), m.annualSolarRevenue.value));
    const ok = cfadsOk && !ppaRevBroken;
    const refs = [m.projectCfads.ref, m.annualSolarRevenue.ref, m.annualOmExpense.ref];
    if (m.ppaStrikePerMwh) refs.push(m.ppaStrikePerMwh.ref);
    if (m.annualP50GenGwh) refs.push(m.annualP50GenGwh.ref);
    checks.push({
      id: "SOLX-04A",
      category: "PPA Revenue, CFADS & Project Debt Coverage",
      title: "Solar PPA Revenue & Project CFADS Bridge (GWh × $/MWh & Revenue − O&M = CFADS)",
      status: ok ? "PASS" : "FAIL",
      expected: ppaRevBroken ? `Rev ${fmtMoney(expectedPpaRev, ccy)} · CFADS ${fmtMoney(expected, ccy)}` : fmtMoney(expected, ccy),
      actual: ppaRevBroken ? `Rev ${fmtMoney(m.annualSolarRevenue.value, ccy)} · CFADS ${fmtMoney(actual, ccy)}` : fmtMoney(actual, ccy),
      delta: fmtMoney(ppaRevBroken ? m.annualSolarRevenue.value - expectedPpaRev! : delta, ccy),
      detail: ppaRevBroken
        ? `Reported Annual Solar Revenue (${fmtMoney(m.annualSolarRevenue.value, ccy)}) breaks against P50 Yield × PPA Strike (${fmtMoney(expectedPpaRev, ccy)}).`
        : cfadsOk
          ? `Project CFADS (${fmtMoney(actual, ccy)}) ties cleanly to Solar Revenue (${fmtMoney(m.annualSolarRevenue.value, ccy)}) − O&M (${fmtMoney(m.annualOmExpense.value, ccy)}).`
          : `Project CFADS (${fmtMoney(actual, ccy)}) diverges from Revenue − O&M (${fmtMoney(expected, ccy)}) by ${fmtMoney(delta, ccy)}.`,
      refs,
    });
  } else if (ppaRevBroken && m.annualSolarRevenue && m.ppaStrikePerMwh && m.annualP50GenGwh) {
    checks.push({
      id: "SOLX-04A",
      category: "PPA Revenue, CFADS & Project Debt Coverage",
      title: "Solar PPA Revenue Tie (P50 Generation GWh × 1,000 × PPA Strike $/MWh)",
      status: "FAIL",
      expected: fmtMoney(expectedPpaRev, ccy),
      actual: fmtMoney(m.annualSolarRevenue.value, ccy),
      delta: fmtMoney(m.annualSolarRevenue.value - expectedPpaRev!, ccy),
      detail: `Reported Annual Solar Revenue (${fmtMoney(m.annualSolarRevenue.value, ccy)}) breaks against P50 Yield × PPA Strike (${fmtMoney(expectedPpaRev, ccy)}).`,
      refs: [m.annualSolarRevenue.ref, m.annualP50GenGwh.ref, m.ppaStrikePerMwh.ref],
    });
  }

  const calcP50Dscr =
    m.projectCfads && m.annualDebtService && m.annualDebtService.value > 0
      ? m.projectCfads.value / m.annualDebtService.value
      : undefined;
  const effP50Dscr = m.p50Dscr?.value ?? calcP50Dscr;
  if (effP50Dscr !== undefined || m.p90Dscr || m.llcr) {
    const dscrTieBroken = m.p50Dscr && calcP50Dscr !== undefined && Math.abs(m.p50Dscr.value - calcP50Dscr) > 0.03;
    const p50Fail = Boolean(dscrTieBroken) || (effP50Dscr !== undefined && effP50Dscr < Math.min(1.15, minP50Dscr));
    const p50Watch = effP50Dscr !== undefined && effP50Dscr < minP50Dscr;
    const p90Fail = m.p90Dscr !== undefined && m.p90Dscr.value < Math.min(1.0, minP90Dscr);
    const p90Watch = m.p90Dscr !== undefined && m.p90Dscr.value < minP90Dscr;
    const llcrFail = m.llcr !== undefined && m.llcr.value < Math.min(1.15, minLlcr);
    const llcrWatch = m.llcr !== undefined && m.llcr.value < minLlcr;
    const status: SolarTransferCheckStatus = p50Fail || p90Fail || llcrFail ? "FAIL" : p50Watch || p90Watch || llcrWatch ? "WATCH" : "PASS";
    const refs: SolarTransferCellRef[] = [];
    const parts: string[] = [];
    if (effP50Dscr !== undefined) {
      if (m.p50Dscr) refs.push(m.p50Dscr.ref);
      if (m.projectCfads) refs.push(m.projectCfads.ref);
      if (m.annualDebtService) refs.push(m.annualDebtService.ref);
      parts.push(`P50 DSCR ${fmtMult(effP50Dscr)}`);
    }
    if (m.p90Dscr) {
      refs.push(m.p90Dscr.ref);
      parts.push(`P90 DSCR ${fmtMult(m.p90Dscr.value)}`);
    }
    if (m.llcr) {
      refs.push(m.llcr.ref);
      parts.push(`LLCR ${fmtMult(m.llcr.value)}`);
    }
    checks.push({
      id: "SOLX-04B",
      category: "PPA Revenue, CFADS & Project Debt Coverage",
      title: `Solar Project Debt Coverage (P50 DSCR >= ${fmtMult(minP50Dscr)}, P90 DSCR >= ${fmtMult(minP90Dscr)}, LLCR >= ${fmtMult(minLlcr)})`,
      status,
      expected: `P50 >= ${fmtMult(minP50Dscr)} · P90 >= ${fmtMult(minP90Dscr)} · LLCR >= ${fmtMult(minLlcr)}`,
      actual: parts.join(" · "),
      detail: dscrTieBroken
        ? `Reported P50 DSCR (${fmtMult(m.p50Dscr!.value)}) breaks against CFADS / Debt Service (${fmtMult(calcP50Dscr)}).`
        : status === "PASS"
          ? `Project debt coverage (${parts.join(", ")}) clears investment-grade solar term-loan sizing covenants.`
          : `Solar debt coverage shortfall (${parts.join(", ")}) breaches term-loan sizing covenants.`,
      refs,
    });
  }

  if (m.recaptureInsuranceCoveragePct) {
    const cov = m.recaptureInsuranceCoveragePct.value;
    const hardFloor = Math.min(80.0, minRecaptureInsPct);
    const status: SolarTransferCheckStatus = cov < hardFloor ? "FAIL" : cov < minRecaptureInsPct ? "WATCH" : "PASS";
    checks.push({
      id: "SOLX-04C",
      category: "PPA Revenue, CFADS & Project Debt Coverage",
      title: `5-Year IRC §50 Tax-Credit Recapture Insurance Coverage (>= ${fmtPct(minRecaptureInsPct, 1)})`,
      status,
      expected: `>= ${fmtPct(minRecaptureInsPct, 1)}`,
      actual: fmtPct(cov, 1),
      detail:
        status === "PASS"
          ? `IRC §50 5-year tax-credit recapture insurance (${fmtPct(cov, 1)}) fully backstops corporate §6418 buyer indemnity.`
          : `Incomplete IRC §50 recapture insurance coverage (${fmtPct(cov, 1)}) leaves uninsured sponsor clawback exposure.`,
      refs: [m.recaptureInsuranceCoveragePct.ref],
    });
  }

  // ── Category 5: §6418 Corporate Tax-Credit Buyer Credit & Concentration ──
  let igBuyerSharePct: number | undefined;
  let maxBuyerSharePct: number | undefined;
  let maxBuyerName: string | undefined;

  if (parsed.buyers.length > 0) {
    const sumAlloc = parsed.buyers.reduce((a, b) => a + (b.creditAllocation ?? 0), 0);
    const hasAlloc = parsed.buyers.some((b) => b.creditAllocation !== undefined);
    const hasShare = parsed.buyers.some((b) => b.sharePct !== undefined);
    const rowMismatches: string[] = [];

    for (const b of parsed.buyers) {
      if (b.creditAllocation !== undefined && sumAlloc > 0) {
        const calcSh = (b.creditAllocation / sumAlloc) * 100;
        if (b.sharePct === undefined) b.sharePct = calcSh;
        else if (Math.abs(b.sharePct - calcSh) > 0.5) rowMismatches.push(`${b.buyer} share ${fmtPct(b.sharePct, 1)} vs ${fmtPct(calcSh, 1)}`);
      }
    }
    const finalSumShare = parsed.buyers.reduce((a, b) => a + (b.sharePct ?? 0), 0);

    // SOLX-05A: Buyer Schedule Sum & Weighted-Average Price Tie
    const allocTarget = m.grossTaxCredit?.value;
    const allocOk = !hasAlloc || allocTarget === undefined || Math.abs(sumAlloc - allocTarget) <= tol(Math.max(allocTarget, sumAlloc));
    const shareOk = !hasShare || Math.abs(finalSumShare - 100) <= 0.5;
    let priceWNum = 0;
    let priceWDen = 0;
    for (const b of parsed.buyers) {
      if (b.purchasePriceCentsPerDollar !== undefined) {
        const w = b.creditAllocation ?? b.sharePct ?? 1;
        priceWNum += b.purchasePriceCentsPerDollar * w;
        priceWDen += w;
      }
    }
    const buyerWeightedPrice = priceWDen > 0 ? priceWNum / priceWDen : undefined;
    const priceTieOk =
      buyerWeightedPrice === undefined ||
      m.transferPriceCentsPerDollar === undefined ||
      Math.abs(buyerWeightedPrice - m.transferPriceCentsPerDollar.value) <= 0.5;
    const ok = allocOk && shareOk && priceTieOk && rowMismatches.length === 0;
    const breakParts: string[] = [];
    if (!allocOk) breakParts.push(`Buyer allocation sum ${fmtMoney(sumAlloc, ccy)} vs Gross ITC ${fmtMoney(allocTarget, ccy)}`);
    if (!shareOk) breakParts.push(`Share sum ${fmtPct(finalSumShare, 1)} vs 100.0%`);
    if (!priceTieOk) breakParts.push(`Weighted buyer price ${buyerWeightedPrice!.toFixed(1)}¢/$ vs headline ${m.transferPriceCentsPerDollar!.value.toFixed(1)}¢/$`);
    if (rowMismatches.length > 0) breakParts.push(...rowMismatches.slice(0, 2));
    checks.push({
      id: "SOLX-05A",
      category: "§6418 Corporate Tax-Credit Buyer Credit & Concentration",
      title: "§6418 Corporate Buyer Allocation Schedule Sum Reconciliation",
      status: ok ? "PASS" : "FAIL",
      expected: `${allocTarget !== undefined ? fmtMoney(allocTarget, ccy) : "—"}${hasShare ? " (100.0%)" : ""}`,
      actual: `${hasAlloc ? fmtMoney(sumAlloc, ccy) : "—"}${hasShare ? ` (${fmtPct(finalSumShare, 1)})` : ""}`,
      detail: ok
        ? `Sum of ${parsed.buyers.length} corporate §6418 buyers reconciles cleanly to Gross Tax Credit & 100% allocation.`
        : `Corporate buyer schedule breaks reconciliation (${breakParts.join("; ")}).`,
      refs: parsed.buyers.flatMap((b) => b.refs).slice(0, 6),
    });

    // SOLX-05B: Investment-Grade Buyer Mix (unrated buyers stay in denominator!)
    const totalWeight = parsed.buyers.reduce((a, b) => a + (b.creditAllocation ?? b.sharePct ?? 1), 0);
    const igWeight = parsed.buyers.reduce((a, b) => a + (b.isInvestmentGrade === true ? (b.creditAllocation ?? b.sharePct ?? 1) : 0), 0);
    if (totalWeight > 0) {
      igBuyerSharePct = (igWeight / totalWeight) * 100;
      const hardFloor = Math.min(60.0, minIgBuyerPct);
      const status: SolarTransferCheckStatus = igBuyerSharePct < hardFloor ? "FAIL" : igBuyerSharePct < minIgBuyerPct ? "WATCH" : "PASS";
      checks.push({
        id: "SOLX-05B",
        category: "§6418 Corporate Tax-Credit Buyer Credit & Concentration",
        title: `Investment-Grade Corporate Tax-Credit Buyer Mix (>= ${fmtPct(minIgBuyerPct, 1)})`,
        status,
        expected: `>= ${fmtPct(minIgBuyerPct, 1)}`,
        actual: fmtPct(igBuyerSharePct, 1),
        detail:
          status === "PASS"
            ? `Investment-grade corporate buyers represent ${fmtPct(igBuyerSharePct, 1)} of committed §6418 transfer volume.`
            : `Sub-IG / unrated corporate buyers reduce IG credit mix to ${fmtPct(igBuyerSharePct, 1)}, elevating bridge-loan takeout risk.`,
        refs: parsed.buyers.flatMap((b) => b.refs).slice(0, 6),
      });
    }

    // SOLX-05C: Single-Buyer Concentration Cap
    const byGroup = new Map<string, { label: string; share: number; refs: SolarTransferCellRef[] }>();
    for (const b of parsed.buyers) {
      const s = b.creditAllocation !== undefined && sumAlloc > 0 ? (b.creditAllocation / sumAlloc) * 100 : (b.sharePct ?? 0);
      const prev = byGroup.get(b.buyerGroup);
      if (prev) {
        prev.share += s;
        prev.refs.push(...b.refs);
      } else {
        byGroup.set(b.buyerGroup, { label: b.buyer, share: s, refs: [...b.refs] });
      }
    }
    let topBuyer: { label: string; share: number; refs: SolarTransferCellRef[] } | undefined;
    for (const g of byGroup.values()) {
      if (!topBuyer || g.share > topBuyer.share) topBuyer = g;
    }
    if (topBuyer && topBuyer.share > 0) {
      maxBuyerSharePct = topBuyer.share;
      maxBuyerName = topBuyer.label;
      const hardCap = Math.max(75.0, maxSingleBuyerPct + 25.0);
      const status: SolarTransferCheckStatus = topBuyer.share > hardCap ? "FAIL" : topBuyer.share > maxSingleBuyerPct ? "WATCH" : "PASS";
      checks.push({
        id: "SOLX-05C",
        category: "§6418 Corporate Tax-Credit Buyer Credit & Concentration",
        title: `Single Corporate Tax-Credit Buyer Concentration Ceiling (<= ${fmtPct(maxSingleBuyerPct, 1)})`,
        status,
        expected: `<= ${fmtPct(maxSingleBuyerPct, 1)}`,
        actual: `${topBuyer.label}: ${fmtPct(topBuyer.share, 1)}`,
        detail:
          status === "PASS"
            ? `Largest §6418 buyer (${topBuyer.label} at ${fmtPct(topBuyer.share, 1)}) stays within single-counterparty settlement cap.`
            : `Single-buyer concentration (${topBuyer.label} at ${fmtPct(topBuyer.share, 1)}) exceeds diversification limit (${fmtPct(maxSingleBuyerPct, 1)}).`,
        refs: topBuyer.refs.slice(0, 4),
      });
    }
  }

  let passCount = 0;
  let watchCount = 0;
  let failCount = 0;
  for (const ch of checks) {
    if (ch.status === "PASS") passCount++;
    else if (ch.status === "WATCH") watchCount++;
    else failCount++;
  }

  let score = 100 - failCount * 18 - watchCount * 7;
  const hasCriticalFail = checks.some(
    (c) => c.status === "FAIL" && (c.id === "SOLX-ERR" || c.id === "SOLX-NEG" || c.id === "SOLX-02A" || c.id === "SOLX-02D" || c.id === "SOLX-03C"),
  );
  if (hasCriticalFail) score = Math.min(score, 40);
  score = Math.max(0, Math.min(100, Math.round(score)));

  const grade: SolarTransferMetrics["solarGrade"] =
    score >= 95 ? "A+" : score >= 85 ? "A" : score >= 75 ? "B" : score >= 65 ? "C" : score >= 50 ? "D" : "F";
  const overallStatus: SolarTransferOverallStatus =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : watchCount > 0 ? "WATCH" : "PASS";

  const metricsOut: SolarTransferMetrics = {
    dcCapacityMw: m.dcCapacityMw?.value,
    acCapacityMw: m.acCapacityMw?.value,
    dcAcRatio: effDcAc,
    p50CapacityFactorPct: m.p50CapacityFactorPct?.value,
    annualP50GenGwh: m.annualP50GenGwh?.value,
    annualDegradationPct: m.annualDegradationPct?.value,
    epcCost: m.epcCost?.value,
    totalProjectCapex: m.totalProjectCapex?.value,
    epcCostPerWdc: effEpcPerWdc,
    baseItcRatePct: m.baseItcRatePct?.value,
    energyCommunityAdderPct: m.energyCommunityAdderPct?.value,
    domesticContentAdderPct: m.domesticContentAdderPct?.value,
    effectiveItcRatePct: effItcRate,
    eligibleTaxBasis: m.eligibleTaxBasis?.value,
    fmvStepUpPct: effStepUpPct,
    grossTaxCredit: m.grossTaxCredit?.value,
    transferPriceCentsPerDollar: m.transferPriceCentsPerDollar?.value,
    transferFeeAndInsurancePct: effFeePct,
    transferFeeAndInsuranceAmt: m.transferFeeAndInsuranceAmt?.value,
    netTransferProceeds: m.netTransferProceeds?.value,
    taxCreditBridgeLoan: m.taxCreditBridgeLoan?.value,
    bridgeAdvanceRatePct: effBridgeAdv,
    seniorTermDebt: m.seniorTermDebt?.value,
    sponsorEquity: m.sponsorEquity?.value,
    totalFundingSources: m.totalFundingSources?.value,
    ppaStrikePerMwh: m.ppaStrikePerMwh?.value,
    annualSolarRevenue: m.annualSolarRevenue?.value,
    annualOmExpense: m.annualOmExpense?.value,
    projectCfads: m.projectCfads?.value,
    annualDebtService: m.annualDebtService?.value,
    p50Dscr: effP50Dscr,
    p90Dscr: m.p90Dscr?.value,
    llcr: m.llcr?.value,
    recaptureInsuranceCoveragePct: m.recaptureInsuranceCoveragePct?.value,
    igBuyerSharePct,
    maxBuyerSharePct,
    maxBuyerName,
    solarScore: score,
    solarGrade: grade,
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
    buyers: parsed.buyers,
    checks,
    warnings,
    summary: `${overallStatus} — Solar §6418 Score ${score}/100 (${grade}) · ${passCount} Pass / ${watchCount} Watch / ${failCount} Fail · ITC ${fmtPct(effItcRate, 1)} · Net Proceeds ${fmtMoney(metricsOut.netTransferProceeds, ccy)} · P50 DSCR ${fmtMult(effP50Dscr)}`,
  };
}

export function formatSolarTaxCreditTransferMarkdown(report: SolarTransferAuditReport): string {
  const m = report.metrics;
  const ccy = report.currency;
  const lines: string[] = [
    "# Crossfoot Institutional Utility-Scale Solar & IRA §6418 Tax-Credit Transferability Audit Memo",
    "",
    `- **Engine Version:** v${mdCell(report.engineVersion, true)}`,
    `- **Source:** ${mdCell(report.sourceName, true)} (${report.sourceKind})`,
    `- **Period / Financial Close:** ${mdCell(report.periodLabel, true)}`,
    `- **Overall Verdict:** **${report.overallStatus}** — Solar §6418 Score **${m.solarScore}/100 (${m.solarGrade})** (${report.passCount} Pass / ${report.watchCount} Watch / ${report.failCount} Fail)`,
    "",
    `## Key PV Physics, IRA §48E Credit Stack & §6418 Transfer Metrics (${mdCell(ccy)})`,
    "",
    "| Metric | Value |",
    "| --- | --- |",
    `| DC / AC Capacity / DC-AC Ratio | ${m.dcCapacityMw !== undefined ? `${m.dcCapacityMw.toFixed(1)} MWdc` : "—"} / ${m.acCapacityMw !== undefined ? `${m.acCapacityMw.toFixed(1)} MWac` : "—"} / ${fmtMult(m.dcAcRatio)} |`,
    `| P50 Capacity Factor / Annual P50 Yield / Degradation | ${fmtPct(m.p50CapacityFactorPct, 1)} / ${m.annualP50GenGwh !== undefined ? `${m.annualP50GenGwh.toFixed(1)} GWh` : "—"} / ${fmtPct(m.annualDegradationPct)}/yr |`,
    `| EPC Cost / Total Project CapEx / Unit EPC ($/Wdc) | ${fmtMoney(m.epcCost, ccy)} / ${fmtMoney(m.totalProjectCapex, ccy)} / ${m.epcCostPerWdc !== undefined ? `${ccySymbol(ccy)}${m.epcCostPerWdc.toFixed(2)}/Wdc` : "—"} |`,
    `| Effective §48E ITC Rate / Eligible Tax Basis / FMV Step-Up | ${fmtPct(m.effectiveItcRatePct, 1)} / ${fmtMoney(m.eligibleTaxBasis, ccy)} / ${fmtPct(m.fmvStepUpPct, 1)} |`,
    `| Gross Tax Credit / §6418 Transfer Price / Fees+Ins | ${fmtMoney(m.grossTaxCredit, ccy)} / ${m.transferPriceCentsPerDollar !== undefined ? `${m.transferPriceCentsPerDollar.toFixed(1)}¢/$` : "—"} / ${fmtPct(m.transferFeeAndInsurancePct, 2)} |`,
    `| Net §6418 Transfer Proceeds / Bridge Loan (Advance %) | ${fmtMoney(m.netTransferProceeds, ccy)} / ${fmtMoney(m.taxCreditBridgeLoan, ccy)} (${fmtPct(m.bridgeAdvanceRatePct, 1)}) |`,
    `| Solar PPA Strike / Project CFADS / P50 DSCR / P90 DSCR / LLCR | ${m.ppaStrikePerMwh !== undefined ? `${ccySymbol(ccy)}${m.ppaStrikePerMwh.toFixed(2)}/MWh` : "—"} / ${fmtMoney(m.projectCfads, ccy)} / ${fmtMult(m.p50Dscr)} / ${fmtMult(m.p90Dscr)} / ${fmtMult(m.llcr)} |`,
    `| 5-Yr §50 Recapture Insurance / IG Buyer Mix | ${fmtPct(m.recaptureInsuranceCoveragePct, 1)} / ${fmtPct(m.igBuyerSharePct, 1)} |`,
    "",
  ];

  if (report.buyers.length > 0) {
    lines.push("## Corporate §6418 Tax-Credit Buyer Schedule", "", "| Corporate Buyer | Credit Rating | IG | Credit Allocation | Price (¢/$) | Share % |", "| --- | --- | --- | --- | --- | --- |");
    for (const b of report.buyers) {
      lines.push(
        `| ${mdCell(b.buyer, true)} | ${mdCell(b.creditRating ?? "—", true)} | ${b.isInvestmentGrade ? "Yes" : "No"} | ${fmtMoney(b.creditAllocation, ccy)} | ${b.purchasePriceCentsPerDollar !== undefined ? `${b.purchasePriceCentsPerDollar.toFixed(1)}¢` : "—"} | ${fmtPct(b.sharePct, 1)} |`,
      );
    }
    lines.push("");
  }

  lines.push(`## Deterministic Audit Proofs (${report.checks.length} Checks)`, "", "| ID | Category | Proof | Expected | Actual | Status | Cells |", "| --- | --- | --- | --- | --- | --- | --- |");
  for (const ch of report.checks) {
    const refStr = ch.refs.length > 0 ? ch.refs.map((r) => `${mdCell(r.sheet, true)}!${mdCell(r.address, true)}`).join(", ") : "—";
    lines.push(
      `| ${mdCell(ch.id)} | ${mdCell(ch.category)} | ${mdCell(ch.title)} | ${mdCell(ch.expected ?? "—")} | ${mdCell(ch.actual ?? "—")} | **${ch.status}** | ${refStr} |`,
    );
  }

  if (report.warnings.length > 0) {
    lines.push("", "## Warnings", "");
    for (const w of report.warnings) lines.push(`- ${mdCell(w, true)}`);
  }

  return lines.join("\n") + "\n";
}
